// The pivot tables of an .xls, and that they are in the .xlsx that comes out. LibreOffice made pivots.xls
// of pivots.xlsx. It writes a part of what Excel does, so the rest are here as the records that Excel
// writes (MS-XLS 2.1.7.12, 2.1.7.20.3 and 2.1.7.20.5)
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');
const X = require('./xls-file');
const C = require('./chart-records');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, f64, cat, record, characters, text16, label, number, container, stream} = X;

const read = name => fs.readFileSync(path.join(__dirname, 'data/xls', name));
const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const partsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  await Promise.all(Object.keys(zip.files).map(async name => (parts[name] = await zip.files[name].async('string'))));
  return parts;
};
const isPivot = name => /pivot/i.test(name);

// a part as {tag, attributes, children}
const treeOf = xml => {
  const parser = new SaxesParser();
  const root = {children: []};
  const open = [root];
  parser.on('opentag', ({name, attributes}) => {
    const node = {tag: name, attributes, children: []};
    open[open.length - 1].children.push(node);
    open.push(node);
  });
  parser.on('closetag', () => open.pop());
  parser.on('error', error => {
    throw error;
  });
  parser.write(xml).close();
  return root.children[0];
};
const child = (node, tag) => node.children.find(one => one.tag === tag);
const childrenOf = (node, tag) => (child(node, tag) || {children: []}).children;

// the parts of the file that comes out, which are the same once it is read again
const open = async (bytes, change = () => {}) => {
  const workbook = await load(bytes);
  change(workbook);
  const saved = await workbook.xlsx.writeBuffer();
  const parts = await partsOf(saved);
  const again = await partsOf(await (await load(saved)).xlsx.writeBuffer());
  Object.keys(parts).filter(isPivot).forEach(name => expect(again[name], name).to.equal(parts[name]));
  const warnings = workbook.warnings.filter(({feature}) => /pivot|external/.test(feature)).map(({feature, count}) => [feature, count]);
  return {workbook, parts, warnings};
};
const resolve = (from, target) => path.posix.join('/', path.posix.dirname(from), target).slice(1);
const relOf = (parts, name, kind) => {
  const rels = parts[path.posix.join(path.posix.dirname(name), '_rels', `${path.posix.basename(name)}.rels`)] || '';
  const [tag] = rels.match(new RegExp(`<Relationship [^>]*/${kind}"[^>]*>`)) || [];
  return tag && resolve(name, /Target="([^"]*)"/.exec(tag)[1]);
};
// {name of a pivot table: {table, cache, records, file}}
const pivotsOf = parts => {
  const pivots = {};
  Object.keys(parts).filter(name => /pivotTables\/[^/]*\.xml$/.test(name)).forEach(name => {
    const table = treeOf(parts[name]);
    const file = relOf(parts, name, 'pivotCacheDefinition');
    const records = relOf(parts, file, 'pivotCacheRecords');
    pivots[table.attributes.name] = {
      table,
      file,
      cache: treeOf(parts[file]),
      records: records && childrenOf({children: [treeOf(parts[records])]}, 'pivotCacheRecords'),
    };
  });
  return pivots;
};

// ---------------------------------------------------------------------------------------------
// records

const NONE = 0xffff;
const NONE_32 = 0xffffffff;
const optional = text => (text === undefined ? Buffer.alloc(0) : characters(text));
const lengthOf = text => (text === undefined ? NONE : text.length);

const NIL = null;
const day = (...parts) => ({day: parts});
const wrong = code => ({code});
const value = one => {
  if (one === NIL) return record(0xcf);
  if (typeof one === 'number') return record(0xc9, f64(one));
  if (typeof one === 'boolean') return record(0xca, u16(+one));
  if (typeof one === 'string') return record(0xcd, u16(one.length), characters(one));
  if (one.code) return record(0xcb, u16(one.code));
  const [year, month, date, hour = 0, minute = 0, second = 0] = one.day;
  return record(0xce, u16(year, month), u8(date, hour, minute, second));
};

// A field of the data. `items` are those that it has once, and without them the rows have the values
const field = (name, {items, parent, base = 0, groups = [], map, range, formula, flags = 0, tail = Buffer.alloc(0)} = {}) => {
  const bits =
    flags |
    (items ? 1 : 0) |
    (parent === undefined ? 0 : 8) |
    (range ? 16 : 0) |
    (items && items.length > 255 ? 0x200 : 0) |
    (formula ? 0x8000 : 0);
  return cat(
    record(0xc7, u16(bits, parent || 0, base, 0, groups.length, map ? map.length : 0, items ? items.length : 0), text16(name)),
    record(0x1bb, u16(0)),
    formula || Buffer.alloc(0),
    ...groups.map(value),
    range || Buffer.alloc(0),
    map ? record(0xd9, u16(...map)) : Buffer.alloc(0),
    ...(items || []).map(value),
    tail
  );
};
// `rows` have positions as [indexes], and then the values of the other fields
const cacheOf = ({fields, rows = [], columns = fields.length, total = fields.length, flags = 0x21, who = 'Ana', id = 1, formulas = 0, end = X.EOF}) =>
  cat(
    record(0xc6, u32(rows.length), u16(id, flags, 0x1fff, columns, total, 0, 1, who.length), characters(who)),
    record(0x122, f64(45000.5), u32(formulas)),
    ...fields,
    ...rows.map(([indexes, ...values]) => cat(indexes.length ? record(0xc8, indexes) : Buffer.alloc(0), ...values.map(value))),
    end
  );

const addl = (kind, type, ...data) => record(0x864, u16(0x864, 0), u8(kind, type), cat(...data, Buffer.alloc(6)).subarray(0, Math.max(6, cat(...data).length)));
const own = (sheet, top, bottom, left, right) =>
  record(0x51, u16(top, bottom), u8(left, right), u16(sheet.length + 1), characters(`\u0002${sheet}`), u8(0));
const named = (name, file = '') => record(0x52, text16(name), u16(file.length), file ? characters(file) : Buffer.alloc(0));
const sourceOf = ({id = 1, kind = 1, place = own('Sheet1', 0, 3, 0, 2), more = []} = {}) =>
  cat(record(0xd5, u16(id)), record(0xe3, u16(kind)), place, ...more);

// a range in another workbook
const outside = file => record(0x51, u16(0, 3), u8(0, 2), u16(file.length), characters(file));
// ranges with the items that each of them has in the pages
const several = ({places, pages = [], items = places.map(() => []), isAuto = 0, more = []}) =>
  cat(
    record(0xd0, u16(places.length, items.length, pages.length | (isAuto << 15))),
    ...places,
    ...items.map(list => record(0xd2, u16(...list.map(item => item & 0xffff)))),
    ...pages.flatMap(names => [record(0xd1, u16(names.length)), ...names.map(value)]),
    ...more
  );
const SEVERAL = {places: [own('Sheet1', 0, 3, 0, 2), outside('\u0001[a.xls]Data')], pages: [['One', 'Two']], items: [[0], [1]]};
// a query, with its texts in records of a part each
const database = ({kind = 1, connection = [], command = [], params = [], bits = 0}) =>
  cat(
    record(0xdc, u16(kind | (connection.length ? 8 : 0) | (command.length ? 16 : 0) | bits, params.length, command.length, 0, 0, connection.length)),
    ...[...command, ...connection].map(value),
    ...params.map(([name, cell]) => cat(value(name), record(0xdc, u16(4, 2, 0, 0), u16(cell.length), cell)))
  );
// what Excel 2000 and later say of it in the pivot table
const extra = (kind, options, refreshed = 3) =>
  record(0x803, u16(0x803, 0, kind, 0, options, 0), u8(3, refreshed, 0, 0), u16(0, 1, 0, 15, 1, 0));
const ole = text => cat(record(0x80a, u16(0x80a, 0, 0, 1), u32(0)), record(0x804, u16(0x804, 0), text16(text)));

// A field as a pivot table shows it: axis is 1 for the rows, 2 for the columns, 4 for the pages, 8 for values
const shown = ({axis = 0, totals = 1, items = [], name, more = {}}) => {
  const {flags = 0x0a00141e, sort = NONE, show = NONE, format = 0, caption} = more || {};
  return cat(
    record(0xb1, u16(axis, totals ? 1 : 0, totals, items.length, lengthOf(name)), optional(name)),
    ...items.map(([kind, bits, item, text]) => record(0xb2, u16(kind, bits, item, lengthOf(text)), optional(text))),
    more === NIL ? Buffer.alloc(0) : record(0x100, u32(flags), u16(sort, show, format, lengthOf(caption)), u32(0, 0), optional(caption))
  );
};
const some = (count, bits = []) => [...Array(count).keys()].map(i => [0, bits[i] || 0, i]);
const TOTAL = [1, 0, NONE];

// a line of the rows or the columns: [same, kind, flags, items], with the items that it has in the file
const lines = (size, list) => record(0xb5, ...list.map(([same, kind, flags, items]) => u16(same, kind, items.length, flags, ...items, ...Array(size - items.length).fill(0))));
const view = ({
  name = 'Pivot',
  ref = [4, 8, 4, 6],
  start = [5, 5, 5],
  cache = 0,
  axis = 2,
  position = NONE,
  flags = 0x20b,
  format = 1,
  fields,
  rows = [],
  cols = [],
  pages = [],
  values = [],
  rowLines = [],
  colLines = [],
  counts = [fields.length, rows.length, cols.length, pages.length, values.length, rowLines.length, colLines.length],
  end = [0, NONE, NONE, NONE, 0, 1, 1, 0x200, 0x4f, NONE, NONE, NONE],
  texts = [],
  tag = [1, 0, 3, 0],
  grand = '',
  inside = [],
  more = [],
}) =>
  cat(
    record(0xb0, u16(...ref, ...start, cache, 0, axis, position, ...counts, flags, format, name.length, 4), characters(name), characters('Data')),
    ...fields,
    ...[rows, cols].filter(list => list.length).map(list => record(0xb4, u16(...list))),
    pages.length ? record(0xb6, u16(...pages.flatMap(([at, item]) => [at, item, NONE]))) : Buffer.alloc(0),
    ...values.map(([at, total, how, base, item, number_, text]) => record(0xc5, u16(at, total, how, base, item, number_, lengthOf(text)), optional(text))),
    ...(rowLines.length || colLines.length ? [lines(rows.length, rowLines), lines(cols.length, colLines)] : []),
    record(0xf1, u16(...end), ...texts.map(characters)),
    record(0x802, u16(0x802, 0, 1, tag[0]), u32(tag[1]), u8(tag[2], tag[3], 16, 0), text16(name), u16(0)),
    ...inside,
    record(0x810, u16(0x810, 0), u32(0, 0x20), u16(1), text16(grand)),
    ...more
  );

// The look of a part of a pivot table. `filters` are [field, items, not selected, totals], and `area` is
// how the rule says it: 1 for the lines, 2 for the values, 3 for all, 5 for the button of a field
const DATA_ONLY = 0x200;
const LABEL_ONLY = 0x400;
const rule = ({at = 0, field: number_ = 0xff, axis = 0, area = 1, flags = 0, filters = [], part}) =>
  cat(
    record(0xf0, u8(at, number_), u16(axis | (area << 4) | flags | (part ? 0x100 : 0), 0, filters.length), part ? u8(...part) : Buffer.alloc(0)),
    ...filters.map(([one_, items, isOut, totals = 1, side = 1]) =>
      cat(
        record(0xf2, u32((side | ((one_ & 0x3ff) << 16) | (isOut ? 0 : 0x4000000)) >>> 0), u16(totals, items.length)),
        items.length ? record(0xf5, u16(...items)) : Buffer.alloc(0)
      )
    )
  );
// letters that are bold
const BOLD = (() => {
  const font = Buffer.alloc(118);
  font.writeInt32LE(-1, 64);
  font.writeUInt16LE(700, 72);
  font.writeInt32LE(-1, 80);
  font.writeUInt32LE(0x82, 88);
  font.writeInt32LE(1, 92);
  font.writeInt32LE(1, 96);
  return cat(u32(0x043fffff), u16(0), font);
})();
const lookOf = (options, look = BOLD) =>
  cat(record(0xfb, u16(look ? 0xfff1 : 0, look ? look.length : 0)), rule(options), look ? record(0xf4, look) : Buffer.alloc(0));

// What Excel 2007 says more. A record of it is of a class: 0 is the table
const said = (kind, type, text, total = text.length) => addl(kind, type, u32(total), u16(0), text ? text16(text) : Buffer.alloc(0));
const isFor = (kind, version) => addl(kind, 1, u16(version, 0, 0));
const newField = (name, {bits, count, inside = []}) =>
  cat(
    said(0x17, 0, name),
    ...(bits === undefined ? [] : [isFor(0x17, 2), addl(0x17, 0x19, u32(bits), u16(0))]),
    ...(count === undefined ? [] : [addl(0x17, 0x37, u32(count), u16(0))]),
    ...inside,
    addl(0x17, 0xff)
  );
// how a field is sorted, by a part of the values
const newSort = ({at = 0, field: number_ = -1, area = 1, flags = 0x200, more = 0, filters = []}) =>
  cat(
    addl(0x12, 0),
    addl(0x0c, 0),
    addl(0x0c, 0x13, Buffer.alloc(6), u32((area << 4) | flags), u16(more), u8(0, 0, 0, 0), u32(filters.length, at >>> 0, number_ >>> 0)),
    ...filters.map(([one_, items, isOut]) =>
      cat(
        addl(0x0d, 0),
        addl(0x0d, 0x14, Buffer.alloc(6), u16(isOut ? 1 : 0x11, 1), u32(0, one_ >>> 0, items.length)),
        items.length ? addl(0x0d, 0x15, Buffer.alloc(6), u16(...items)) : Buffer.alloc(0),
        addl(0x0d, 0xff)
      )
    ),
    addl(0x0c, 0xff),
    addl(0x12, 0xff)
  );
// `how` has the conditions of a filter as [kind, operator, number], or its first values as {by, top, number}
const newFilter = (id, type, how, {field: number_ = 0, property = -1, measure = 0, texts = {}} = {}) => {
  const conditions = Array.isArray(how) ? how : [];
  const [one_ = [0, 0, 0], two = [0, 0, 0]] = conditions;
  const top = !Array.isArray(how) && cat(u32(how.by), u16(how.top), f64(how.number), Buffer.alloc(14));
  const data = top || cat(...[one_, two].map(([kind, operator, operand]) => cat(u8(kind, operator), f64(operand))), u32(how.isOr ? 2 : 1), u32(0));
  const textOf = (at, of) => (of in texts ? said(0x1d, at, texts[of]) : Buffer.alloc(0));
  return cat(
    addl(0x1d, 0, u32(id), u16(0)),
    addl(0x1d, 0x38, Buffer.alloc(6), u32(number_, property >>> 0, type, 0, measure >>> 0, NONE_32)),
    textOf(0x2f, 'name'),
    textOf(0x39, 'about'),
    textOf(0x3a, 'one'),
    textOf(0x3b, 'two'),
    addl(0x1d, 0x3c, Buffer.alloc(6), u32(top ? 3 : 0, conditions.length), data),
    textOf(0x3d, 'first'),
    textOf(0x3e, 'second'),
    addl(0x1d, 0xff)
  );
};

// Region, Amount and Paid, with a pivot table of the first two
const DATA = [
  ['Region', 'Amount', 'Paid'],
  ['North', 10, 1],
  ['South', 20.5, 2],
  ['North', 5, 3],
];
const cells = DATA.flatMap((row, r) => row.map((one, c) => (typeof one === 'string' ? label(r, c, one) : number(r, c, one))));
const FIELDS = [field('Region', {items: ['North', 'South']}), field('Amount'), field('Paid')];
const ROWS = [[u8(0), 10, 1], [u8(1), 20.5, 2], [u8(0), 5, 3]];
const SHOWN = [shown({axis: 1, items: [...some(2), TOTAL]}), shown({axis: 8}), shown({})];
const VIEW = {
  fields: SHOWN,
  rows: [0],
  values: [[1, 0, 0, 0, 0, 0, 'Sum of Amount']],
  rowLines: [[0, 0, 0, [0]], [0, 0, 0, [1]], [0, 13, 0xa00, [0]]],
  colLines: [[0, 0, 0, []]],
};
const bookOf = ({caches = {}, sources = [sourceOf()], views = [view(VIEW)], globals = [], names = [], records = cells} = {}) => {
  const streams = {'0001': cacheOf({fields: FIELDS, rows: ROWS}), ...caches};
  Object.keys(streams).filter(id => !streams[id]).forEach(id => delete streams[id]);
  const sheets = [{name: 'Sheet1', records: [...records, ...views]}];
  return container({
    Workbook: stream({sheets, globals: [X.font('Arial'), X.xf(), ...globals], after: [...names, ...sources]}),
    _SX_DB_CUR: streams,
  });
};
const one = async (book, change) => {
  const {parts, warnings, workbook} = await open(book, change);
  expect(warnings).to.deep.equal([]);
  return {...Object.values(pivotsOf(parts))[0], parts, workbook};
};

(engine && engine.readXls ? describe : describe.skip)('oxcel: the pivot tables of an .xls', () => {
  describe('of LibreOffice, as those of the .xlsx that it had', () => {
    let result;
    let wanted;
    before(async () => {
      result = await open(read('pivots.xls'));
      wanted = pivotsOf(await partsOf(read('pivots.xlsx')));
    });

    it('all of them are there, each in its place, and those with the same data share it', () => {
      expect(result.warnings).to.deep.equal([]);
      const pivots = pivotsOf(result.parts);
      expect(Object.keys(pivots).sort()).to.deep.equal(Object.keys(wanted).sort());
      Object.keys(wanted).forEach(name => {
        const refOf = ({table}) => child(table, 'location').attributes;
        expect(refOf(pivots[name]), name).to.deep.equal(refOf(wanted[name]));
      });
      expect(pivots['By region'].file).to.equal(pivots['Max of size'].file);
      expect(pivots['By region'].file).not.to.equal(pivots.Grouped.file);
    });

    it('their fields, items, values and pages', () => {
      const pivots = pivotsOf(result.parts);
      // what LibreOffice says in another way or not at all
      const stateOf = ({table}) => {
        const dropped = {includeNewItemsInFilter: undefined};
        const fields = childrenOf(table, 'pivotFields').map(({attributes, children}) => [
          JSON.stringify({...attributes, ...dropped}, Object.keys(attributes).sort()),
          // it gives the items of a field that is nowhere too
          attributes.axis && children[0] && children[0].children.map(item => item.attributes),
        ]);
        const attributesOf = tag => childrenOf(table, tag).map(({attributes}) => attributes);
        return {
          fields,
          rows: attributesOf('rowFields'),
          cols: attributesOf('colFields'),
          pages: attributesOf('pageFields').map(({fld}) => fld),
          // nor does it write their number formats
          values: attributesOf('dataFields').map(({numFmtId, ...others}) => others),
        };
      };
      ['By region', 'Max of size', 'By size'].forEach(name => {
        expect(stateOf(pivots[name]), name).to.deep.equal(stateOf(wanted[name]));
      });
    });

    it('their data', () => {
      const pivots = pivotsOf(result.parts);
      const rowsOf = ({cache, records}) => {
        const items = childrenOf(cache, 'cacheFields').map(one_ => childrenOf(one_, 'sharedItems'));
        return records.map(({children}) =>
          children.map((node, i) => (node.tag === 'x' ? items[i][+node.attributes.v] : node)).map(({tag, attributes}) => [tag, attributes.v])
        );
      };
      Object.keys(wanted).forEach(name => {
        expect(rowsOf(pivots[name]), name).to.deep.equal(rowsOf(wanted[name]));
        const placeOf = ({cache}) => childrenOf(cache, 'cacheSource')[0].attributes;
        expect(placeOf(pivots[name])).to.deep.equal(placeOf(wanted[name]));
      });
    });

    it('the groups of dates, of numbers and of items', () => {
      const groupsOf = ({cache}) =>
        childrenOf(cache, 'cacheFields').map(({attributes, children}) => {
          const group = children.find(({tag}) => tag === 'fieldGroup');
          if (!group) return undefined;
          const {children: [how, items = {children: []}] = [], attributes: {par, base}} = group;
          return {
            name: attributes.name,
            databaseField: attributes.databaseField,
            par,
            base: how && base,
            how: how && [how.attributes, how.children.map(node => node.attributes.v)],
            count: items.children.length,
          };
        });
      const pivots = pivotsOf(result.parts);
      expect(groupsOf(pivots.Grouped)).to.deep.equal(groupsOf(wanted.Grouped));
      expect(groupsOf(wanted.Grouped).filter(Boolean)).to.have.length(5);
    });

    it('Excel has no reason to calculate them, until their cells change', async () => {
      const definitions = parts => Object.keys(parts).filter(name => /pivotCacheDefinition\d*\.xml$/.test(name)).sort();
      const isAsked = parts => definitions(parts).filter(name => / refreshOnLoad="1"/.test(parts[name])).length;
      expect(isAsked(result.parts)).to.equal(0);
      const {parts} = await open(read('pivots.xls'), workbook => {
        workbook.getWorksheet('My data').getCell('C2').value = 11;
      });
      expect(isAsked(parts)).to.equal(1);
    });
  });

  describe('of Excel', () => {
    it('one with a row field and a value', async () => {
      const {parts, table, cache} = await one(bookOf());
      expect(table.attributes).to.deep.equal({
        xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
        name: 'Pivot',
        cacheId: '1',
        applyNumberFormats: '0',
        applyBorderFormats: '0',
        applyFontFormats: '0',
        applyPatternFormats: '0',
        applyAlignmentFormats: '0',
        applyWidthHeightFormats: '1',
        dataCaption: 'Data',
        updatedVersion: '3',
        showItems: '0',
        showMultipleLabel: '0',
        showMemberPropertyTips: '0',
        useAutoFormatting: '1',
        itemPrintTitles: '1',
        indent: '0',
        compact: '0',
        compactData: '0',
        gridDropZones: '1',
      });
      expect(child(table, 'location').attributes).to.deep.equal({
        ref: 'E5:G9', firstHeaderRow: '1', firstDataRow: '1', firstDataCol: '1', rowPageCount: '1', colPageCount: '1',
      });
      expect(parts['xl/pivotTables/pivotTable1.xml']).to.contain(
        '<rowFields count="1"><field x="0"/></rowFields><rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>' +
          '<colItems count="1"><i/></colItems>' +
          '<dataFields count="1"><dataField name="Sum of Amount" fld="1" baseField="0" baseItem="0"/></dataFields>'
      );
      expect(cache.attributes).to.include({refreshedBy: 'Ana', refreshedDate: '45000.5', recordCount: '3', upgradeOnRefresh: '1'});
      expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).to.contain(
        '<cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Sheet1"/></cacheSource><cacheFields count="3">' +
          '<cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="North"/><s v="South"/></sharedItems></cacheField>' +
          '<cacheField name="Amount" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="5" maxValue="20.5"/></cacheField>'
      );
      expect(parts['xl/pivotCache/pivotCacheRecords1.xml']).to.contain(
        'count="3"><r><x v="0"/><n v="10"/><n v="1"/></r><r><x v="1"/><n v="20.5"/><n v="2"/></r><r><x v="0"/><n v="5"/><n v="3"/></r></pivotCacheRecords>'
      );
    });

    // Excel does not open a file that says it wrong
    it('what kinds of values a field has', async () => {
      const cases = [
        [[1, 2], 'containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="2"'],
        [[1, 2.5], 'containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="1" maxValue="2.5"'],
        [[-1, NIL], 'containsString="0" containsBlank="1" containsNumber="1" containsInteger="1" minValue="-1" maxValue="-1"'],
        [['a', true], ''],
        [['a', NIL], 'containsBlank="1"'],
        [[NIL, NIL], 'containsNonDate="0" containsString="0" containsBlank="1"'],
        [[wrong(7), 3], 'containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="3" maxValue="3"'],
        [[day(2024, 2, 28), day(2024, 1, 31)], 'containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2024-01-31T00:00:00" maxDate="2024-02-29T00:00:00"'],
        [[day(2023, 12, 31), NIL], 'containsNonDate="0" containsDate="1" containsString="0" containsBlank="1" minDate="2023-12-31T00:00:00" maxDate="2024-01-01T00:00:00"'],
        [[day(2024, 5, 1, 8, 30, 5), day(1900, 1, 0, 12)], 'containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="1899-12-30T12:00:00" maxDate="2024-05-01T08:30:05"'],
        // a sheet has February 29 in 1900, and an .xlsx has the real days
        [[day(1900, 1, 1, 6), day(1900, 2, 1, 6)], 'containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="1899-12-31T06:00:00" maxDate="1900-01-31T06:00:00"'],
        [[day(1900, 2, 29, 6), day(1900, 3, 1, 6)], 'containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="1900-02-28T06:00:00" maxDate="1900-03-01T06:00:00"'],
        [['x'.repeat(256), 'b'], 'longText="1"'],
      ];
      for (const [values, wanted] of cases) {
        for (const isShared of [false, true]) {
          const fields = [field('Region', {items: values}), field('Amount', isShared ? {items: values} : {}), field('Paid')];
          const rows = values.map((v, i) => (isShared ? [u8(i, i), 1] : [u8(i), v, 1]));
          const {cache} = await one(bookOf({caches: {'0001': cacheOf({fields, rows})}}));
          const {attributes} = child(childrenOf(cache, 'cacheFields')[1], 'sharedItems');
          const text = Object.keys(attributes).filter(key => key !== 'count').map(key => `${key}="${attributes[key]}"`).join(' ');
          expect(text, wanted).to.equal(wanted);
          expect(attributes.count).to.equal(isShared ? '2' : undefined);
        }
      }
    });

    it('texts with signs of XML, and every kind of value', async () => {
      const items = ['<a> & "b"', 'line\u0001_x0041_', '', 'ação 日本', false, wrong(0x2a), NIL, 1e21];
      const fields = [field('R & <R>', {items}), field('Amount'), field('Paid')];
      const rows = items.map((_, i) => [u8(i), 1, 1]);
      const views = [view({...VIEW, fields: [shown({axis: 1, items: some(8), totals: 0, name: 'My "field"'}), ...SHOWN.slice(1)]})];
      const {parts, cache, table} = await one(bookOf({caches: {'0001': cacheOf({fields, rows})}, views}));
      expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).to.contain(
        'count="8"><s v="&lt;a&gt; &amp; &quot;b&quot;"/><s v="line_x0001__x005F_x0041_"/><s v=""/><s v="ação 日本"/><b v="0"/><e v="#N/A"/><m/><n v="1E+21"/></sharedItems>'
      );
      expect(childrenOf(cache, 'cacheFields')[0].attributes.name).to.equal('R & <R>');
      expect(childrenOf(table, 'pivotFields')[0].attributes).to.include({name: 'My "field"', defaultSubtotal: '0'});
    });

    it('a field with more than 255 items has them with two bytes', async () => {
      const items = [...Array(300).keys()].map(i => `item ${i}`);
      const fields = [field('Region', {items}), field('Amount', {items: [5]}), field('Paid')];
      const rows = [[cat(u16(299), u8(0)), 1], [cat(u16(256), u8(0)), 2]];
      const views = [view({...VIEW, fields: [shown({axis: 1, items: [...some(300), TOTAL]}), ...SHOWN.slice(1)]})];
      const {records} = await one(bookOf({caches: {'0001': cacheOf({fields, rows})}, views}));
      expect(records.map(({children}) => children.map(({attributes}) => attributes.v))).to.deep.equal([['299', '0', '1'], ['256', '0', '2']]);
    });

    it('two with the same data, and two sources', async () => {
      const place = own('Sheet1', 0, 2, 0, 2);
      const {parts, warnings} = await open(
        bookOf({
          caches: {'000A': cacheOf({fields: FIELDS, rows: ROWS.slice(0, 2), id: 10})},
          sources: [sourceOf(), sourceOf({id: 10, place})],
          views: [view(VIEW), view({...VIEW, name: 'Second', ref: [20, 24, 4, 6], start: [21, 21, 5]}), view({...VIEW, name: 'Third', ref: [30, 34, 4, 6], start: [31, 31, 5], cache: 1})],
        })
      );
      expect(warnings).to.deep.equal([]);
      const {Pivot, Second, Third} = pivotsOf(parts);
      expect(Second.file).to.equal(Pivot.file);
      expect(Third.file).not.to.equal(Pivot.file);
      expect(Third.records).to.have.length(2);
      expect(Third.table.attributes.cacheId).not.to.equal(Pivot.table.attributes.cacheId);
      expect(parts['xl/workbook.xml'].match(/<pivotCache /g)).to.have.length(2);
    });

    it('data that no pivot table shows', async () => {
      const {parts, warnings} = await open(bookOf({views: []}));
      expect(warnings).to.deep.equal([]);
      expect(parts['xl/pivotCache/pivotCacheRecords1.xml']).to.contain('<n v="20.5"/>');
      // the same with a pivot table of other data
      const second = {'0002': cacheOf({fields: FIELDS, rows: [[u8(1), 77, 1]], id: 2})};
      const both = await open(bookOf({caches: second, sources: [sourceOf(), sourceOf({id: 2})]}));
      expect(both.warnings).to.deep.equal([]);
      expect(both.parts['xl/pivotCache/pivotCacheRecords2.xml']).to.contain('<n v="77"/>');
      const without = await open(bookOf({caches: second, sources: [sourceOf(), sourceOf({id: 2, kind: 2, place: Buffer.alloc(0)})]}));
      expect(without.warnings).to.deep.equal([['pivotCaches', 1]]);
      expect(Object.keys(pivotsOf(without.parts))).to.deep.equal(['Pivot']);
    });

    // The .xlsx of Excel has `par` only in the field with the dates, and it is the last of the groups
    it('days in months, quarters and years', async () => {
      const range = period => cat(record(0xd8, u16(3 | (period << 2))), value(day(2024, 1, 1)), value(day(2025, 1, 1)), record(0xcc, u16(1)));
      const dates = (quarters, years) => [
        field('Day', {items: [day(2024, 5, 1)], groups: ['<', 'May', '>'], range: range(5), parent: quarters}),
        field('Amount'),
        field('Quarters', {groups: ['<', 'Q2', '>'], range: range(6), parent: years}),
        field('Years', {groups: ['<', '2024', '>'], range: range(7)}),
      ];
      const fieldsOf = fields => ({caches: {'0001': cacheOf({fields, columns: 2, rows: [[u8(0), 1]]})}, views: []});
      // LibreOffice says the next one, and the years may be there at once
      for (const [quarters, years] of [[2, 3], [3, undefined]]) {
        const {parts, warnings} = await open(bookOf(fieldsOf(dates(quarters, years))));
        expect(warnings).to.deep.equal([]);
        const cache = treeOf(parts['xl/pivotCache/pivotCacheDefinition1.xml']);
        const groups = childrenOf(cache, 'cacheFields').map(node => (child(node, 'fieldGroup') || {}).attributes);
        expect(groups).to.deep.equal([{par: '3', base: '0'}, undefined, {base: '0'}, {base: '0'}]);
      }
      const round = dates(2, 3);
      round[3] = field('Years', {groups: ['<', '2024', '>'], range: range(7), parent: 2});
      expect((await open(bookOf(fieldsOf(round)))).warnings).to.deep.equal([['pivotCaches', 1]]);
    });

    it('without a copy of the data', async () => {
      const {cache, records} = await one(bookOf({caches: {'0001': cacheOf({fields: FIELDS, flags: 0x24})}}));
      expect(cache.attributes).to.include({saveData: '0', refreshOnLoad: '1'});
      expect(cache.attributes).not.to.have.any.keys('r:id', 'recordCount');
      expect(records).to.equal(undefined);
    });

    const placeOf = ({cache}) => childrenOf(cache, 'cacheSource')[0].attributes;
    it('a source with a name, and one of whole columns', async () => {
      const nameOf = (text, range) =>
        record(0x18, u16(0), u8(0, text.length), u16(range.length, 0, 0), u8(0, 0, 0, 0), characters(text), range);
      const names = [
        record(0x1ae, u16(1, 0x401)),
        record(0x17, u16(1, 0, 0, 0)),
        nameOf('Sales', cat(u8(0x3b), u16(0, 0, 3, 0, 2))),
        nameOf('Lost', cat(u8(0x25), u16(0, 3, 0, 2))),
      ];
      expect(placeOf(await one(bookOf({names, sources: [sourceOf({place: named('Sales')})]})))).to.deep.equal({name: 'Sales'});
      expect(placeOf(await one(bookOf({names, sources: [sourceOf({place: named('Sales', '\u0002Sheet1')})]})))).to.deep.equal({name: 'Sales', sheet: 'Sheet1'});
      expect(placeOf(await one(bookOf({names, sources: [sourceOf({place: named('Lost')})]})))).to.deep.equal({name: 'Lost'});
      expect(placeOf(await one(bookOf({sources: [sourceOf({place: own('Sheet1', 0, 65535, 0, 2)})]})))).to.deep.equal({ref: 'A:C', sheet: 'Sheet1'});
      expect(placeOf(await one(bookOf({sources: [sourceOf({place: own('Sheet1', 0, 16383, 0, 2)})]})))).to.deep.equal({ref: 'A1:C16384', sheet: 'Sheet1'});
    });

    it('a sheet and a name that Excel cannot have, by their new ones', async () => {
      const name = record(0x18, u16(0), u8(0, 7), u16(11, 0, 0), u8(0, 0, 0, 0), characters('TAX2010'), u8(0x3b), u16(0, 0, 3, 0, 2));
      const names = [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0)), name];
      expect(placeOf(await one(bookOf({names, sources: [sourceOf({place: named('tax2010')})]})))).to.deep.equal({name: '_TAX2010'});
      const sheets = [{name: 'A[1]', records: [...cells, view(VIEW)]}];
      const after = [sourceOf({place: own('A[1]', 0, 3, 0, 2)})];
      const book = container({
        Workbook: stream({sheets, globals: [X.font('Arial'), X.xf()], after}),
        _SX_DB_CUR: {'0001': cacheOf({fields: FIELDS, rows: ROWS})},
      });
      const result = await one(book);
      const [{name: now}] = result.workbook.worksheets;
      expect(now).not.to.equal('A[1]');
      expect(placeOf(result)).to.deep.equal({ref: 'A1:C4', sheet: now});
    });

    it('GETPIVOTDATA is still a formula', async () => {
      const call = X.formula(9, 0, cat(u8(0x17), X.text8('Amount'), u8(0x44), u16(4, 4), u8(0x42, 2), u16(358)));
      const {workbook} = await one(bookOf({records: [...cells, call]}));
      expect(workbook.worksheets[0].getCell('A10').formula).to.equal('GETPIVOTDATA("Amount",$E$5)');
      expect(workbook.warnings.map(({feature}) => feature)).not.to.include('pivotFormulas');
    });

    const sourceIn = async (book, warnings = []) => {
      const {parts, warnings: found} = await open(book);
      expect(found).to.deep.equal(warnings);
      const [{file, table}] = Object.values(pivotsOf(parts));
      const rels = parts[file.replace(/([^/]*)$/, '_rels/$1.rels')];
      const targets = (rels.match(/<Relationship [^>]*TargetMode="External"[^>]*>/g) || [])
        .map(rel => [/Id="(\w+)"/.exec(rel)[1], /Type="[^"]*\/(\w+)"/.exec(rel)[1], /Target="([^"]*)"/.exec(rel)[1]]);
      return {xml: /<cacheSource.*(?:<\/cacheSource>|<cacheSource[^>]*\/>)|<cacheSource[^>]*\/>/.exec(parts[file])[0], targets, table, parts};
    };

    it('a source in another workbook', async () => {
      const cases = [
        ['\u0001[a b.xls]Data & more', 'a%20b.xls', 'Data &amp; more'],
        ['\u0001\u0001CMy files\u0003[a.xls]Data', 'file:///C:\\My%20files\\a.xls', 'Data'],
        ['\u0001\u0002One[1]\u0003[a.xls]Data', '/One[1]/a.xls', 'Data'],
        ['\u0001\u0004[a.xls]Data', '../a.xls', 'Data'],
        ['\u0001\u0005\u001ahttp://x.test/[a.xls]Data', 'http://x.test/a.xls', 'Data'],
      ];
      for (const [file, target, sheet] of cases) {
        const {xml, targets, table} = await sourceIn(bookOf({sources: [sourceOf({place: outside(file)})]}));
        expect(xml).to.equal(`<cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="${sheet}" r:id="rId2"/></cacheSource>`);
        expect(targets).to.deep.equal([['rId2', 'externalLinkPath', target]]);
        expect(table.attributes.name).to.equal('Pivot');
      }
      const book = await sourceIn(bookOf({sources: [sourceOf({place: named('Sales', '\u0001a.xls')})]}));
      expect(book.xml).to.contain('<worksheetSource name="Sales" r:id="rId2"/>');
      expect(book.targets[0][2]).to.equal('a.xls');
      const sheet = await sourceIn(bookOf({sources: [sourceOf({place: named('Sales', '\u0001[a.xls]Data')})]}));
      expect(sheet.xml).to.contain('<worksheetSource name="Sales" sheet="Data" r:id="rId2"/>');
      const nowhere = bookOf({sources: [sourceOf({place: outside('\u0001\u0005\u0001[a.xls]Data'.replace('a.xls', '\u0002'))})]});
      expect((await sourceIn(nowhere, [['externalPlaces', 1]])).targets[0][2]).to.equal('unknown');
    });

    it('a source with a name that Excel gives', async () => {
      const place = (file = '') => record(0x1b5, u8(4, 0, 0, 0), u16(file.length), file ? characters(file) : Buffer.alloc(0));
      expect((await sourceIn(bookOf({sources: [sourceOf({place: place()})]}))).xml).to.contain('<worksheetSource name="_xlnm.Database"/>');
      const {xml} = await sourceIn(bookOf({sources: [sourceOf({place: place('\u0002Sheet1')})]}));
      expect(xml).to.contain('<worksheetSource name="_xlnm.Database" sheet="Sheet1"/>');
    });

    it('a source of several ranges', async () => {
      const {xml, targets} = await sourceIn(bookOf({sources: [sourceOf({kind: 4, place: several(SEVERAL)})]}));
      expect(xml).to.equal(
        '<cacheSource type="consolidation"><consolidation autoPage="0"><pages count="1"><page count="2"><pageItem name="One"/><pageItem name="Two"/></page></pages>' +
          '<rangeSets count="2"><rangeSet i1="0" ref="A1:C4" sheet="Sheet1"/><rangeSet i1="1" ref="A1:C4" sheet="Data" r:id="rId2"/></rangeSets></consolidation></cacheSource>'
      );
      expect(targets.map(([, , target]) => target)).to.deep.equal(['a.xls']);
      const place = several({places: [own('Sheet1', 0, 16383, 0, 2), named('Sales')], pages: [['Item1', ''], ['x']], items: [[0, -1], [1, 0]], isAuto: 1});
      expect((await sourceIn(bookOf({sources: [sourceOf({kind: 4, place})]}))).xml).to.contain(
        '<consolidation><pages count="2"><page count="2"><pageItem name="Item1"/><pageItem name=""/></page><page count="1"><pageItem name="x"/></page></pages>' +
          '<rangeSets count="2"><rangeSet i1="0" ref="A:C" sheet="Sheet1"/><rangeSet i1="1" i2="0" name="Sales"/></rangeSets></consolidation>'
      );
    });

    it('a source in a database', async () => {
      const connectionsOf = parts => /<connections[^>]*>(.*)<\/connections>/.exec(parts['xl/connections.xml'])[1];
      const place = database({connection: ['DSN=mine;', 'UID=me'], command: ['SELECT a ', 'FROM b'], bits: 0x80});
      const old = await sourceIn(bookOf({sources: [sourceOf({kind: 2, place})]}));
      expect(old.xml).to.equal('<cacheSource type="external" connectionId="1"/>');
      expect(connectionsOf(old.parts)).to.equal(
        '<connection id="1" name="Connection" type="1" refreshedVersion="0" savePassword="1" saveData="1"><dbPr connection="DSN=mine;UID=me" command="SELECT a FROM b"/></connection>'
      );
      expect(old.parts['xl/_rels/workbook.xml.rels']).to.contain('connections.xml');
      // the place of an OLE DB source is in the pivot table
      const inside = [extra(5, 3), ole('Provider=x')];
      const other = database({kind: 5, command: ['Sales']});
      const newer = await sourceIn(bookOf({sources: [sourceOf({kind: 2, place: other})], views: [view({...VIEW, inside})]}));
      expect(connectionsOf(newer.parts)).to.equal(
        '<connection id="1" interval="15" name="Connection" type="5" refreshedVersion="3" saveData="1"><dbPr connection="Provider=x" command="Sales" commandType="3"/></connection>'
      );
      expect(newer.table.attributes.name).to.equal('Pivot');
    });

    it('two sources in a database, with the names that Excel 2007 gives them', async () => {
      const long = text => cat(u32(text.length), text.length ? text16(text) : Buffer.alloc(0));
      const known = (name, id) =>
        record(
          0x876, u16(0x876, 0, 1, 0x140, 0, 0, 0, 0), u8(4, 4, 1), u16(0, 1), u32(1), u8(0, 0), long(''), long(''), long(name), long(''), long(''),
          long('DSN=mine'), u16(0), u16(0), u16(0), u8(2), u16(id)
        );
      const place = database({connection: ['DSN=mine'], command: ['SELECT 1']});
      const {parts, warnings} = await open(
        bookOf({
          caches: {'0002': cacheOf({fields: FIELDS, rows: ROWS, id: 2})},
          sources: [sourceOf({kind: 2, place}), sourceOf({kind: 2, id: 2, place}), known('Second', 2), known('First', 1), known('Gone', 9)],
          views: [view({...VIEW, cache: 1})],
        })
      );
      expect(warnings).to.deep.equal([]);
      const names = [...parts['xl/connections.xml'].matchAll(/<connection id="(\d)"[^>]* name="(\w+)"/g)].map(([, id, name]) => [id, name]);
      expect(names).to.deep.equal([['1', 'Second'], ['2', 'First']]);
      expect(pivotsOf(parts).Pivot.cache.children[0].attributes).to.deep.equal({type: 'external', connectionId: '1'});
      expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).to.contain('connectionId="2"');
    });

    it('a parameter of a query with a cell of a sheet that is not known', async () => {
      const cell = cat(u8(0x44), u16(1, 0));
      const place = database({connection: ['DSN=x'], command: ['SELECT ?'], params: [['Which', cell]]});
      const {parts} = await sourceIn(bookOf({sources: [sourceOf({kind: 2, place})]}), [['pivotParts', 1]]);
      expect(parts['xl/connections.xml']).not.to.contain('<parameter');
    });

    it('its versions, and whether it can be refreshed', async () => {
      const about = [
        addl(3, 0, u32(1)),
        addl(3, 2, Buffer.alloc(6), u32(50), u8(3, 0), f64(45000), u16(0)),
        addl(3, 0x18, u8(1)),
        addl(3, 0xff),
      ];
      const {cache} = await one(bookOf({sources: [sourceOf({more: about})]}));
      expect(cache.attributes).to.include({createdVersion: '1', refreshedVersion: '3', missingItemsLimit: '50', upgradeOnRefresh: '1'});
      // the one of Excel 2007 is about both, whatever the old records say
      const real = [addl(3, 2, Buffer.alloc(6), u32(NONE), u8(3, 3)), addl(3, 0x18, u8(3)), addl(3, 0x34, u32(1))];
      const old = {'0001': cacheOf({fields: FIELDS, rows: ROWS, flags: 3})};
      const views = [view({...VIEW, tag: [2, 0, 3, 3]})];
      const newer = await one(bookOf({caches: old, views, sources: [sourceOf({more: real})]}));
      expect(newer.cache.attributes).to.include({createdVersion: '3', minRefreshableVersion: '3'});
      expect(newer.cache.attributes).not.to.have.any.keys('invalid', 'enableRefresh', 'upgradeOnRefresh');
      // a word of Excel 2007 that only says no leaves it to the old record
      const silent = [view({...VIEW, tag: [0, 0, 3, 0]})];
      expect((await one(bookOf({views: silent}))).cache.attributes).not.to.have.any.keys('enableRefresh');
      const never = await one(bookOf({views: silent, caches: {'0001': cacheOf({fields: FIELDS, rows: ROWS, flags: 1})}}));
      expect(never.cache.attributes).to.include({enableRefresh: '0'});
      // a program that did not know the last record wrote after it
      const stale = [addl(3, 2, Buffer.alloc(6), u32(NONE), u8(2, 0)), addl(3, 1, u16(2)), addl(3, 0x34, u32(1)), addl(3, 1, u16(255))];
      const older = await one(bookOf({caches: old, views, sources: [sourceOf({more: stale})]}));
      expect(older.cache.attributes).to.include({invalid: '1', enableRefresh: '0'});
    });

    it('the options of the table', async () => {
      const {table} = await one(
        bookOf({
          views: [
            view({
              ...VIEW,
              axis: 1,
              position: 2,
              flags: 0x1f0,
              format: 5,
              end: [0, 3, 2, 4, 0, 1, 1, 7, 0xf0, 2, NONE, NONE],
              texts: ['err', '--', 'note', 'S1'],
              grand: 'All',
              tag: [1, 1, 2, 0],
              more: [addl(0, 0, u32(5)), addl(0, 2, u8(2), u16(0x147), u16(0, 0))],
            }),
          ],
        })
      );
      expect(table.attributes).to.include({
        dataOnRows: '1',
        dataPosition: '2',
        autoFormatId: '5',
        applyNumberFormats: '1',
        applyBorderFormats: '1',
        applyFontFormats: '1',
        applyPatternFormats: '1',
        applyAlignmentFormats: '1',
        applyWidthHeightFormats: '0',
        grandTotalCaption: 'All',
        errorCaption: 'err',
        showError: '1',
        missingCaption: '--',
        tag: 'note',
        pageStyle: 'S1',
        editData: '1',
        disableFieldList: '1',
        showDataDropDown: '0',
        enableWizard: '0',
        enableDrill: '0',
        enableFieldProperties: '0',
        preserveFormatting: '0',
        mergeItem: '1',
        subtotalHiddenItems: '1',
        pageWrap: '3',
        pageOverThenDown: '1',
        rowGrandTotals: '0',
        colGrandTotals: '0',
        showDropZones: '0',
        createdVersion: '2',
        updatedVersion: '2',
      });
      expect(table.attributes).not.to.have.any.keys('showItems', 'showMultipleLabel', 'useAutoFormatting', 'showMissing');
    });

    it('the options of a field, and its items', async () => {
      const {table} = await one(
        bookOf({
          globals: [X.format(170, '0.0 "kg"')],
          views: [
            view({
              ...VIEW,
              fields: [
                shown({
                  axis: 1,
                  // three totals
                  totals: 0x112,
                  items: [[0, 1, 1, 'Sul'], [0, 0x12, 0], [2, 0, NONE], [5, 0, NONE], [9, 0, NONE]],
                  // no field dragged, sorted down by the value, the first 3
                  more: {flags: 0x03e05a21, sort: 0, show: 0, caption: 'Sub ?'},
                }),
                shown({axis: 8, more: {format: 170}}),
                shown({more: NIL}),
              ],
              rowLines: [[0, 0, 0, [0]], [0, 2, 0x200, [0]], [0, 13, 0xa00, [0]]],
            }),
          ],
        })
      );
      const [first, second, third] = childrenOf(table, 'pivotFields');
      expect(first.attributes).to.deep.equal({
        axis: 'axisRow',
        subtotalCaption: 'Sub ?',
        compact: '0',
        dragToRow: '0',
        dragToCol: '0',
        dragToPage: '0',
        dragToData: '0',
        dragOff: '0',
        insertBlankRow: '1',
        insertPageBreak: '1',
        autoShow: '1',
        includeNewItemsInFilter: '1',
        itemPageCount: '3',
        sortType: 'descending',
        rankBy: '0',
        defaultSubtotal: '0',
        sumSubtotal: '1',
        maxSubtotal: '1',
        stdDevSubtotal: '1',
      });
      expect(childrenOf(first, 'items').map(({attributes}) => attributes)).to.deep.equal([
        {n: 'Sul', h: '1', x: '1'},
        {sd: '0', m: '1', x: '0'},
        {t: 'sum'},
        {t: 'max'},
        {t: 'stdDev'},
      ]);
      const [area] = childrenOf(first, 'autoSortScope');
      expect(childrenOf(area, 'references')[0].attributes.field).to.equal('4294967294');
      expect(second.attributes).to.include({dataField: '1'}).and.not.to.have.any.keys('topAutoShow', 'autoShow', 'sortType');
      expect(third.attributes).to.deep.equal({compact: '0', outline: '0', subtotalTop: '0', showAll: '0', includeNewItemsInFilter: '1'});
    });

    it('its number formats have the number that they have in the file that comes out', async () => {
      const fields = [SHOWN[0], shown({axis: 8, more: {format: 170}}), SHOWN[2]];
      const values = [[1, 0, 0, 0, 0, 171, 'Sum'], [1, 2, 0, 0, 0, 4, 'Mean'], [1, 1, 0, 0, 0, 500, 'Count']];
      const {table, parts} = await one(bookOf({
        globals: [X.format(170, '0.0 "kg"'), X.format(171, '0.000')],
        views: [view({...VIEW, fields, values, cols: [0xfffe], colLines: [0, 1, 2].map(i => [0, 0, i * 2, [i]])})],
      }));
      const codes = Object.fromEntries([...parts['xl/styles.xml'].matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map(([, id, code]) => [id, code]));
      expect(codes[childrenOf(table, 'pivotFields')[1].attributes.numFmtId]).to.equal('0.0 &quot;kg&quot;');
      const [sum, mean, count] = childrenOf(table, 'dataFields').map(({attributes}) => attributes);
      expect(codes[sum.numFmtId]).to.equal('0.000');
      expect(mean.numFmtId).to.equal('4');
      expect(count.numFmtId).to.equal(undefined);
      expect([sum.subtotal, mean.subtotal, count.subtotal]).to.deep.equal([undefined, 'average', 'count']);
      expect(childrenOf(table, 'colFields')[0].attributes.x).to.equal('-2');
      expect(parts['xl/pivotTables/pivotTable1.xml']).to.contain('<colItems count="3"><i><x/></i><i i="1"><x v="1"/></i><i i="2"><x v="2"/></i></colItems>');
    });

    it('the looks that a user gave to its parts', async () => {
      const cases = [
        [{area: 3}, 'type="all" dataOnly="0" outline="0" fieldPosition="0"/>'],
        [{flags: DATA_ONLY}, 'outline="0" fieldPosition="0"/>'],
        [{area: 2, flags: DATA_ONLY}, 'type="data" outline="0" fieldPosition="0"/>'],
        [{area: 4}, 'type="origin" dataOnly="0" outline="0" fieldPosition="0"/>'],
        [{area: 6, flags: LABEL_ONLY}, 'type="topRight" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"/>'],
        [{area: 5, field: 0, axis: 1, flags: LABEL_ONLY}, 'field="0" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisRow" fieldPosition="0"/>'],
        [{area: 5, field: 2, at: 0xff, flags: LABEL_ONLY}, 'field="2" type="button" dataOnly="0" labelOnly="1" outline="0"/>'],
        [{area: 5, field: 0xfe, at: 1, axis: 2, flags: LABEL_ONLY}, 'field="-2" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisCol" fieldPosition="1"/>'],
        [{flags: LABEL_ONLY | 0x800}, 'dataOnly="0" labelOnly="1" grandRow="1" outline="0" fieldPosition="0"/>'],
        [{flags: DATA_ONLY | 0x1000}, 'grandCol="1" outline="0" fieldPosition="0"/>'],
        [{flags: LABEL_ONLY | 0x800, part: [0, 0, 255, 255]}, 'dataOnly="0" labelOnly="1" grandRow="1" outline="0" offset="IV1" fieldPosition="0"/>'],
        [{flags: LABEL_ONLY, part: [1, 2, 255, 255]}, 'dataOnly="0" labelOnly="1" outline="0" offset="IV2:IV3" fieldPosition="0"/>'],
        [
          {flags: DATA_ONLY, filters: [[-2, [0], true, 1, 2], [0, [0, 1]]]},
          'outline="0" fieldPosition="0"><references count="2"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference>' +
            '<reference field="0" count="2"><x v="0"/><x v="1"/></reference></references></pivotArea>',
        ],
        [
          {flags: LABEL_ONLY, filters: [[0, [], false, 2]]},
          'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"><references count="1"><reference field="0" count="0" defaultSubtotal="1"/></references></pivotArea>',
        ],
        [
          {flags: DATA_ONLY, filters: [[0, [1], true, 0x1004]]},
          'outline="0" fieldPosition="0"><references count="1"><reference field="0" count="1" selected="0" sumSubtotal="1" varPSubtotal="1"><x v="1"/></reference></references></pivotArea>',
        ],
        [
          {flags: DATA_ONLY | 0x4000, filters: [[0, [1, 0x7fff]]]},
          'cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference field="0" count="2"><x v="1"/><x v="1048832"/></reference></references></pivotArea>',
        ],
      ];
      const looks = cases.map(([options]) => lookOf(options));
      // a selection is not a look
      const selection = cat(record(0xf7, Buffer.alloc(26)), rule({area: 3}));
      const {parts} = await one(bookOf({views: [view({...VIEW, inside: [selection, ...looks, selection, lookOf({area: 3}, null)]})]}));
      const table = parts['xl/pivotTables/pivotTable1.xml'];
      const [, count, formats] = /<\/dataFields><formats count="(\d+)">(.*)<\/formats><pivotTableStyleInfo/.exec(table);
      expect(count).to.equal(String(cases.length + 1));
      const found = formats.match(/<format.*?<\/format>/g);
      cases.forEach(([, wanted], i) => expect(found[i]).to.equal(`<format dxfId="0"><pivotArea ${wanted}</format>`));
      expect(found[cases.length]).to.equal('<format action="blank"><pivotArea type="all" dataOnly="0" outline="0" fieldPosition="0"/></format>');
      expect(/<dxfs.*<.dxfs>/.exec(parts['xl/styles.xml'])[0]).to.equal('<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>');
    });

    it('a look that is damaged is lost, and not its table', async () => {
      const bad = [
        cat(record(0xfb, u16(1, 0))),
        lookOf({area: 7}),
        lookOf({area: 5, field: 3}),
        lookOf({area: 5, field: 3, flags: 0x4000}),
        lookOf({part: [2, 1, 0, 0]}),
        lookOf({filters: [[3, []]]}),
        lookOf({filters: [[0, [3]]]}),
        lookOf({filters: [[-2, [1]]]}),
        lookOf({filters: [[0, [2]]], flags: 0x4000}),
        lookOf({filters: [[3, []]], flags: 0x4000}),
        cat(record(0xfb, u16(1, 0)), record(0xf0, u8(0, 0xff), u16(0x10, 0, 1))),
        cat(record(0xfb, u16(1, 0)), record(0xf0, u8(0, 0xff), u16(0x10, 0, 1)), record(0xf2, u32(1), u16(1, 2)), record(0xf5, u16(0))),
        cat(record(0xfb, u16(1, 0)), record(0xf0, u8(0, 0xff), u16(0x10, 0, 1)), record(0xf2, u32(1), u16(1, 2))),
        cat(record(0xfb, u16(1, 0)), record(0xf0, u8(0, 0xff))),
      ];
      const inside = [...bad, lookOf({area: 3})];
      const {parts, warnings} = await open(bookOf({views: [view({...VIEW, inside})]}));
      expect(warnings).to.deep.equal([['pivotParts', bad.length]]);
      expect(parts['xl/pivotTables/pivotTable1.xml']).to.contain('<formats count="1"><format dxfId="0"><pivotArea type="all"');
    });

    describe('what Excel 2007 says more', () => {
      const tableOf = async more => {
        const {parts, warnings} = await open(bookOf({views: [view({...VIEW, more: [cat(...more)]})]}));
        const xml = parts['xl/pivotTables/pivotTable1.xml'];
        return {xml, table: treeOf(xml), warnings};
      };

      it('the options and the style of the table', async () => {
        const {table, warnings} = await tableOf([
          isFor(0, 2),
          addl(0, 0x19, u32(0x8bf005ff), u16(0)),
          addl(0, 0x1e, Buffer.alloc(6), u16(0x4a), text16('PivotStyleMedium9').subarray(0, 2), Buffer.from('PivotStyleMedium9', 'utf16le')),
          said(0, 0x21, 'My "rows"'),
          said(0, 0x22, 'My ', 10),
          said(0, 0x22, 'columns', 0),
          addl(0, 0xff),
        ]);
        expect(warnings).to.deep.equal([]);
        expect(table.attributes).to.include({
          indent: '11',
          outline: '1',
          outlineData: '1',
          published: '1',
          immersive: '0',
          multipleFieldFilters: '0',
          fieldListSortAscending: '1',
          customListSort: '0',
          showDrill: '0',
          printDrill: '1',
          showDataTips: '0',
          showHeaders: '0',
          rowHeaderCaption: 'My "rows"',
          colHeaderCaption: 'My columns',
        });
        expect(table.attributes).not.to.have.any.keys('compact', 'compactData', 'gridDropZones', 'showMemberPropertyTips');
        expect(child(table, 'pivotTableStyleInfo').attributes).to.deep.equal({
          name: 'PivotStyleMedium9',
          showRowHeaders: '0',
          showColHeaders: '0',
          showRowStripes: '0',
          showColStripes: '1',
          showLastColumn: '1',
        });
      });

      it('the options of a field, with its name', async () => {
        const {table, warnings} = await tableOf([
          newField('Region', {bits: 0x38, count: 25}),
          newField('Paid', {bits: 0x08}),
          newField('Nobody', {bits: 0x38}),
          said(1, 0, 'Region'),
          addl(1, 2, u32(1), u16(0)),
          addl(1, 0xff),
        ]);
        expect(warnings).to.deep.equal([]);
        const [region, amount, paid] = childrenOf(table, 'pivotFields').map(({attributes}) => attributes);
        expect(region).to.include({showDropDowns: '0', nonAutoSortDefault: '1', itemPageCount: '25'});
        expect(region).not.to.have.any.keys('compact', 'includeNewItemsInFilter');
        expect(amount).to.include({compact: '0', includeNewItemsInFilter: '1'}).and.not.to.have.any.keys('showDropDowns', 'itemPageCount');
        expect(paid).to.include({includeNewItemsInFilter: '1'}).and.not.to.have.any.keys('compact', 'nonAutoSortDefault');
      });

      it('not what an older program made wrong', async () => {
        const {table, warnings} = await tableOf([
          isFor(0, 3),
          addl(0, 0x19, u32(0x0040001f), u16(0)),
          newField('Paid', {bits: 0x08}),
          newFilter(1, 1, {by: 1, top: 1, number: 2}),
          isFor(0, 0xff),
          said(0, 0x21, 'Rows'),
          said(0x17, 0, 'Region'),
          isFor(0x17, 3),
          addl(0x17, 0x19, u32(0x38), u16(0)),
          isFor(0x17, 0xff),
          addl(0x17, 0x37, u32(7), u16(0)),
          isFor(0x17, 3),
          addl(0x17, 0x37, u32(8), u16(0)),
          addl(0x17, 0xff),
          newField('Amount', {bits: 0x08}),
        ]);
        expect(warnings).to.deep.equal([]);
        expect(table.attributes).to.include({compact: '0', gridDropZones: '1', rowHeaderCaption: 'Rows'});
        expect(child(table, 'filters')).to.equal(undefined);
        const [region, amount, paid] = childrenOf(table, 'pivotFields').map(({attributes}) => attributes);
        expect(region).to.include({compact: '0', itemPageCount: '7', includeNewItemsInFilter: '1'});
        expect(amount).not.to.have.any.keys('compact');
        expect(paid).to.include({compact: '0'});
      });

      it('a sort by a part of the values', async () => {
        const sorted = shown({axis: 1, items: [...some(2), TOTAL], more: {flags: 0x0a00161e, sort: 0}});
        const scope = newSort({more: 2, flags: 0x10200, filters: [[-2, [0], true], [2, [NONE >> 1]]]});
        const {parts} = await one(bookOf({
          views: [view({...VIEW, fields: [sorted, ...SHOWN.slice(1)], more: [newField('Region', {inside: [scope]})]})],
        }));
        expect(/<autoSortScope>.*<.autoSortScope>/.exec(parts['xl/pivotTables/pivotTable1.xml'])[0]).to.equal(
          '<autoSortScope><pivotArea collapsedLevelsAreSubtotals="1" fieldPosition="0"><references count="2">' +
            '<reference field="4294967294" count="1" selected="0"><x v="0"/></reference>' +
            '<reference field="2" count="1"><x v="1048832"/></reference></references></pivotArea></autoSortScope>'
        );
      });

      it('the filters of a field', async () => {
        const IS = 2;
        const TEXT = 6;
        const VALUE = 4;
        const cases = [
          [newFilter(1, 1, {by: 1, top: 1, number: 3}), 'type="count" evalOrder="-1" id="1" iMeasureFld="0"', '<top10 val="3" filterVal="3"/>'],
          [newFilter(2, 2, {by: 2, top: 0, number: 12.5}), 'type="percent" evalOrder="-1" id="2" iMeasureFld="0"', '<top10 top="0" percent="1" val="12.5" filterVal="12.5"/>'],
          [newFilter(3, 3, {by: 3, top: 1, number: 1000}), 'type="sum" evalOrder="-1" id="3" iMeasureFld="0"', '<top10 val="1000" filterVal="1000"/>'],
          [
            newFilter(4, 4, [[TEXT, IS, 0]], {property: 2, texts: {name: 'N & "1"', about: 'Why', one: 'North', first: 'North'}}),
            'mpFld="2" type="captionEqual" evalOrder="-1" id="4" name="N &amp; &quot;1&quot;" description="Why" stringValue1="North"',
            '<filters><filter val="North"/></filters>',
          ],
          [
            newFilter(5, 6, [[TEXT, IS, 0]], {texts: {one: 'No', first: 'No*'}}),
            'type="captionBeginsWith" evalOrder="-1" id="5" stringValue1="No"',
            '<customFilters><customFilter val="No*"/></customFilters>',
          ],
          [
            newFilter(6, 0x11, Object.assign([[TEXT, 1, 0], [TEXT, 4, 0]], {isOr: true}), {texts: {one: 'B', two: 'D', first: 'B', second: 'D'}}),
            'type="captionNotBetween" evalOrder="-1" id="6" stringValue1="B" stringValue2="D"',
            '<customFilters><customFilter operator="lessThan" val="B"/><customFilter operator="greaterThan" val="D"/></customFilters>',
          ],
          [
            newFilter(7, 0x18, [[VALUE, 6, 1.5], [VALUE, 3, 9]]),
            'type="valueBetween" evalOrder="-1" id="7" iMeasureFld="0"',
            '<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="1.5"/><customFilter operator="lessThanOrEqual" val="9"/></customFilters>',
          ],
          [
            newFilter(8, 0x1b, [[VALUE, 1, 45000]], {field: 2}),
            'type="dateOlderThan" evalOrder="-1" id="8"',
            '<customFilters><customFilter operator="lessThan" val="45000"/></customFilters>',
          ],
          [newFilter(9, 0x1e, []), 'type="tomorrow" evalOrder="-1" id="9"', '<dynamicFilter type="tomorrow"/>'],
          [newFilter(10, 0x2d, []), 'type="yearToDate" evalOrder="-1" id="10"', '<dynamicFilter type="yearToDate"/>'],
          [newFilter(11, 0x2e, []), 'type="Q1" evalOrder="-1" id="11"', '<dynamicFilter type="Q1"/>'],
          [newFilter(12, 0x3d, []), 'type="M12" evalOrder="-1" id="12"', '<dynamicFilter type="M12"/>'],
          [
            newFilter(13, 0x3e, [[VALUE, 5, 45000]]),
            'type="dateNotEqual" evalOrder="-1" id="13"',
            '<customFilters><customFilter operator="notEqual" val="45000"/></customFilters>',
          ],
          [
            newFilter(14, 0x41, Object.assign([[VALUE, 1, 1], [VALUE, 4, 2]], {isOr: true})),
            'type="dateNotBetween" evalOrder="-1" id="14"',
            '<customFilters><customFilter operator="lessThan" val="1"/><customFilter operator="greaterThan" val="2"/></customFilters>',
          ],
        ];
        const {xml, warnings} = await tableOf(cases.map(([records]) => records));
        expect(warnings).to.deep.equal([]);
        const [, count, filters] = /<pivotTableStyleInfo[^>]*><filters count="(\d+)">(.*)<\/filters><\/pivotTableDefinition>/.exec(xml);
        expect(count).to.equal(String(cases.length));
        const found = filters.match(/<filter fld.*?<\/autoFilter><\/filter>/g);
        cases.forEach(([, attributes, inside], i) =>
          expect(found[i]).to.equal(
            `<filter fld="${i === 7 ? 2 : 0}" ${attributes}><autoFilter ref="A1"><filterColumn colId="0">${inside}</filterColumn></autoFilter></filter>`
          ));
      });

      it('what is damaged is lost, and not the table', async () => {
        const good = newFilter(1, 1, {by: 1, top: 1, number: 3});
        const bad = [
          newFilter(2, 1, {by: 1, top: 1, number: NaN}),
          newFilter(3, 0, []),
          newFilter(4, 0x42, [[4, 2, 1]]),
          newFilter(5, 4, []),
          newFilter(6, 0x12, [[4, 7, 1]]),
          // it has no end
          good.subarray(0, -16),
        ];
        const {xml, warnings} = await tableOf([
          ...bad,
          good,
          newField('Region', {inside: [newSort({filters: [[0, [3]]]})]}),
          newField('Paid', {inside: [newSort({field: 3})]}),
          record(0x864, u16(0x864, 0), u8(0, 0x19)),
          // conditional formats that go with the table
          addl(0x1b, 0x35, Buffer.alloc(6)),
          addl(0x19, 0x77),
          addl(0x1a, 0),
          addl(0x1a, 0xff),
        ]);
        expect(xml).to.contain('<filters count="1"><filter fld="0" type="count"');
        expect(warnings).to.deep.equal([['pivotParts', bad.length + 5]]);
      });
    });

    it('how a value is shown', async () => {
      const values = [[1, 0, 1, 0, 0x7ffb], [1, 5, 2, 0, 0x7ffc], [1, 6, 3, 0, 1], [1, 10, 4, 0, 9], [1, 9, 8, NONE, NONE]].map((v, i) => [...v, 0, `V${i}`]);
      const {table} = await one(bookOf({views: [view({...VIEW, values, axis: 1, rows: [0, 0xfffe], rowLines: [[0, 0, 0, [0, 0]], [1, 0, 8, [0, 4]], [0, 1, 0x200, [0]], [1, 14, 0, [0, 0]], [0, 0, 0, [1, 0x7fff]]]})]}));
      expect(childrenOf(table, 'dataFields').map(({attributes: {subtotal, showDataAs, baseField, baseItem}}) => [subtotal, showDataAs, baseField, baseItem])).to.deep.equal([
        [undefined, 'difference', '0', '1048828'],
        ['product', 'percent', '0', '1048829'],
        ['countNums', 'percentDiff', '0', '1'],
        ['varp', 'runTotal', '0', '9'],
        ['var', 'index', '-1', '32767'],
      ]);
      const linesOf = childrenOf(table, 'rowItems').map(({attributes, children}) => [attributes, children.map(x => x.attributes.v)]);
      expect(linesOf).to.deep.equal([
        [{}, [undefined, undefined]],
        [{r: '1', i: '4'}, ['4']],
        [{t: 'default'}, [undefined]],
        [{t: 'blank', r: '1'}, [undefined]],
        [{}, ['1', '1048832']],
      ]);
    });

    it('a formula of a user as a field', async () => {
      // 'Unit price'*Paid-It''s gone
      const name = at => record(0xf6, u16(0, at, NONE, 0));
      const sx = at => cat(u8(0x18, 0x1d), u32(at));
      const tokens = cat(sx(0), sx(1), u8(5), sx(2), u8(4));
      const formula = cat(record(0xf9, u16(tokens.length, 3), tokens), name(1), name(2), name(NONE));
      const fields = [FIELDS[0], field('Unit\'s price'), FIELDS[2], field('Total', {formula})];
      const views = [view({...VIEW, fields: [SHOWN[0], shown({}), shown({}), shown({axis: 8, more: {flags: 0x0a00341e}})], values: [[3, 0, 0, 0, 0, 0, 'Sum']]})];
      const {cache} = await one(bookOf({caches: {'0001': cacheOf({fields, rows: ROWS, columns: 3})}, views}));
      expect(childrenOf(cache, 'cacheFields')[3]).to.deep.include({
        attributes: {name: 'Total', numFmtId: '0', formula: '\'Unit\'\'s price\'*Paid-#NAME?', databaseField: '0'},
        children: [],
      });
    });

    describe('a chart that shows it', () => {
      const BAR = C.group(0x1017, u16(0, 150, 0));
      const CELLS = {name: 'It\'s 1', records: cells};
      const chartOf = ({name = 'Pivot', place = [4, 8, 4, 6], bits = 0}) => [
        record(0x858, u16(0x858, 0, 0), u8(name.length, 0), Buffer.from(name)),
        bits === undefined ? Buffer.alloc(0) : record(0x859, u16(0x859, 0, bits, 0, 0, 0)),
        place ? record(0x1048, u16(...place)) : Buffer.alloc(0),
        ...C.chart({groups: [BAR]}),
      ];
      const read_ = async (options, {change, others = [], views = [view(VIEW)]} = {}) => {
        const book = X.container({
          Workbook: X.stream({
            globals: [X.font('Arial'), X.xf()],
            after: [...C.LINKS, sourceOf({place: own(CELLS.name, 0, 3, 0, 2)})],
            sheets: [
              {...CELLS, records: [...cells, X.drawing([C.shape(chartOf(options))]), ...views]},
              ...others,
              {name: 'Alone', kind: 2, bof: 0x20, records: chartOf(options)},
            ],
          }),
          _SX_DB_CUR: {'0001': cacheOf({fields: FIELDS, rows: ROWS})},
        });
        const workbook = await load(book);
        if (change) change(workbook);
        const parts = await partsOf(await workbook.xlsx.writeBuffer());
        const charts = Object.keys(parts).filter(one_ => /charts\/chart\d+\.xml$/.test(one_)).map(one_ => parts[one_].replace(/&apos;/g, '\''));
        const sourcesOf = xml => (/<c:pivotSource>.*<.c:pivotSource>/.exec(xml) || [])[0];
        return {charts, sources: charts.map(sourcesOf), warnings: workbook.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count])};
      };
      const sourceAt = place => `<c:pivotSource><c:name>${place}</c:name><c:fmtId val="0"/></c:pivotSource>`;

      it('stays with it', async () => {
        const {charts, sources, warnings} = await read_({});
        expect(warnings).to.deep.equal([]);
        const wanted = sourceAt('\'[Book1.xlsx]It\'\'s 1\'!Pivot');
        expect(sources).to.deep.equal([wanted, wanted]);
        charts.forEach(xml => {
          expect(xml).to.contain(`${wanted}<c:chart>`);
          expect(xml).to.contain('<c14:dropZonesVisible val="1"/></c14:pivotOptions></c:ext></c:extLst></c:chartSpace>');
        });
        const hidden = await read_({bits: 1});
        expect(hidden.sources).to.deep.equal(sources);
        hidden.charts.forEach(xml => expect(xml).not.to.contain('c:extLst'));
        const renamed = await read_({}, {change: workbook => (workbook.worksheets[0].name = 'New')});
        expect(renamed.sources[0]).to.contain('New\'!Pivot</c:name>');
      });

      it('finds the one of two with the same name by its place', async () => {
        const others = [{name: 'Other', records: [view({...VIEW, ref: [20, 24, 4, 6], start: [21, 21, 5]})]}];
        const {sources, warnings} = await read_({place: [20, 24, 4, 6]}, {others});
        expect(warnings).to.deep.equal([]);
        expect(sources).to.deep.equal([sourceAt('[Book1.xlsx]Other!Pivot'), sourceAt('[Book1.xlsx]Other!Pivot')]);
        const unknown = await read_({}, {others: [{...others[0], records: [view(VIEW)]}]});
        expect(unknown.sources).to.deep.equal([undefined, undefined]);
        expect(unknown.warnings).to.deep.equal([['chartParts', 'It\'s 1', 1], ['chartParts', 'Alone', 1]]);
      });

      it('is a chart of its cells if it is not known', async () => {
        const {charts, sources, warnings} = await read_({name: 'Nobody'});
        expect(sources).to.deep.equal([undefined, undefined]);
        charts.forEach(xml => expect(xml).to.contain('<c:barChart>'));
        expect(warnings).to.deep.equal([['chartParts', 'It\'s 1', 1], ['chartParts', 'Alone', 1]]);
      });
    });

    describe('formulas of a user as items', () => {
      const CACHE = 0x4000 | DATA_ONLY;
      const plus = u8(3);
      const nameAt = at => cat(u8(0x18, 0x1d), u32(at));
      // `names` are [field, item, flags], and `made` is the field of the item
      const formulaOf = ({tokens = cat(nameAt(0), nameAt(1), plus), names = [[0, 0], [0, 1]], made = 0, options}) =>
        cat(
          record(0xf9, u16(tokens.length, names.length), tokens),
          ...names.map(([at, item, bits = 0]) => cat(record(0xf6, u16(0, NONE, NONE, 1)), record(0xf8, u16(at, item, 0, bits)))),
          rule({flags: CACHE, field: made === NONE ? 0xff : made, ...options}),
          record(0x103, u16(0, made))
        );
      const items = ['North', 'It\'s "S"', 'Both'];
      const region = shown({axis: 1, items: [...some(3, [0, 0, 8]), TOTAL]});
      const load_ = (formulas, change = {}) => {
        const list = [field('My region', {items}), field('Year', {items: [2004, 1.5, true, NIL, day(2004, 1, 5)]}), FIELDS[2]];
        const rows = [[u8(0, 0), 1], [u8(1, 1), 2]];
        const views = [view({...VIEW, fields: [region, shown({}), shown({axis: 8})], values: [[2, 0, 0, 0, 0, 0, 'Sum']]})];
        return open(bookOf({
          caches: {'0001': cat(cacheOf({fields: [...formulas, ...list], rows, formulas: formulas.length, columns: 3, total: 3, ...change}))},
          views,
        }));
      };
      const itemsIn = parts => /<calculatedItems.*<.calculatedItems>/.exec(parts['xl/pivotCache/pivotCacheDefinition1.xml'])[0];

      it('stay formulas', async () => {
        const {parts, warnings} = await load_([formulaOf({options: {filters: [[0, [2], true]]}})]);
        expect(warnings).to.deep.equal([]);
        const xml = parts['xl/pivotCache/pivotCacheDefinition1.xml'];
        expect(xml).to.contain('<s v="It\'s &quot;S&quot;"/><s v="Both" f="1"/></sharedItems>');
        expect(xml).to.contain(
          '</cacheFields><calculatedItems count="1"><calculatedItem field="0" formula="&apos;My region&apos;[North]+&apos;My region&apos;[&apos;It&apos;&apos;s &quot;S&quot;&apos;]">' +
            '<pivotArea field="0" cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference field="0" count="1" selected="0"><x v="2"/></reference></references>' +
            '</pivotArea></calculatedItem></calculatedItems></pivotCacheDefinition>'
        );
        expect(parts['xl/pivotTables/pivotTable1.xml']).to.contain('<item f="1" x="2"/>');
      });

      it('with the items of other fields, and with the places of items', async () => {
        const names = [[1, 0], [1, 1], [1, 2], [1, 3], [0, 0, 8], [0, 0xffff, 0x18], [0, 1, 0x18]];
        const tokens = cat(...names.map((_, i) => cat(nameAt(i), i ? plus : Buffer.alloc(0))));
        const {parts, warnings} = await load_([formulaOf({names, tokens, options: {filters: [[0, [2]]]}})]);
        expect(warnings).to.deep.equal([]);
        const {formula} = treeOf(itemsIn(parts)).children[0].attributes;
        expect(formula).to.equal(
          'Year[\'2004\']+Year[\'1.5\']+Year[\'TRUE\']+Year[\'(blank)\']+\'My region\'[1]+\'My region\'[-1]+\'My region\'[+1]'
        );
      });

      it('one for a part of an item, that does not say its field', async () => {
        const part = formulaOf({made: NONE, options: {filters: [[0, [2]], [1, [0]]]}});
        const whole = formulaOf({options: {filters: [[0, [2]]]}});
        const {parts, warnings} = await load_([part, whole]);
        expect(warnings).to.deep.equal([]);
        const found = treeOf(itemsIn(parts)).children;
        expect(found.map(({attributes}) => attributes.field)).to.deep.equal([undefined, '0']);
        expect(childrenOf(found[0].children[0], 'references').map(({attributes}) => attributes.field)).to.deep.equal(['0', '1']);
      });

      // each of them is a few bytes in the file, and could be thousands in memory
      const LONG = 'x'.repeat(8000);
      const MANY = 30000;
      const growthOf = async run => {
        const before = process.resourceUsage().maxRSS;
        await run();
        return (process.resourceUsage().maxRSS - before) / 1024;
      };

      it('many names of a long item do not fill the memory', async () => {
        const names = Array.from({length: MANY}, () => [0, 0]);
        const formula = formulaOf({names, tokens: nameAt(0), options: {filters: [[0, [1]]]}});
        const list = [field('Region', {items: [LONG, 'Made']}), FIELDS[1], FIELDS[2]];
        const book = bookOf({caches: {'0001': cacheOf({fields: [formula, ...list], rows: ROWS, formulas: 1, columns: 3, total: 3})}});
        let result;
        const growth = await growthOf(async () => (result = await open(book)));
        expect(result.warnings).to.deep.equal([]);
        expect(itemsIn(result.parts)).to.contain(`formula="Region[${LONG}]"`);
        expect(growth).to.be.below(150);
      });

      it('nor do many names of a field with a long name', async () => {
        const name = record(0xf6, u16(0, 0, NONE, 0));
        const formula = cat(record(0xf9, u16(6, MANY), nameAt(0)), ...Array(MANY).fill(name));
        const fields = [field(LONG, {items: ['North', 'South']}), FIELDS[1], FIELDS[2], field('Total', {formula})];
        const views = [view({...VIEW, fields: [...SHOWN, shown({})]})];
        const book = bookOf({caches: {'0001': cacheOf({fields, rows: ROWS, columns: 3})}, views});
        let result;
        const growth = await growthOf(async () => (result = await open(book)));
        expect(result.warnings).to.deep.equal([]);
        expect(result.parts['xl/pivotCache/pivotCacheDefinition1.xml']).to.contain(`formula="${LONG}"`);
        expect(growth).to.be.below(150);
      });

      it('what is damaged has a warning', async () => {
        const good = {options: {filters: [[0, [2]]]}};
        const cases = {
          'no such item': [formulaOf({...good, names: [[0, 0], [0, 3]]})],
          'no such field': [formulaOf({...good, names: [[0, 0], [3, 0]]})],
          'the text of a date': [formulaOf({...good, names: [[0, 0], [1, 4]]})],
          'a place before the first': [formulaOf({...good, names: [[0, 0], [0, 0xffff, 8]]})],
          'the item is not there': [formulaOf({options: {filters: [[0, [3]]]}})],
          'nobody knows the item': [formulaOf({made: NONE, options: {filters: [[0, [2]], [1, [0]]]}})],
          'no item': [formulaOf({})],
          'items of a table': [formulaOf({options: {flags: DATA_ONLY, filters: [[0, [2]]]}})],
          'a scope that is not there': [formulaOf({options: {filters: [[0, [2]], [1, [9]]]}})],
          'the field is not there': [formulaOf({made: 3, options: {filters: [[3, [2]]]}})],
        };
        for (const [name, formulas] of Object.entries(cases)) {
          const {parts, warnings} = await load_(formulas); // eslint-disable-line no-await-in-loop
          expect(warnings, name).to.deep.equal([['pivotTables', 1]]);
          expect(Object.keys(parts).filter(isPivot), name).to.deep.equal([]);
        }
        const {warnings} = await load_([formulaOf(good)], {formulas: 0xffffffff});
        expect(warnings).to.deep.equal([['pivotTables', 1]]);
      });
    });

    it('in a sheet with another name, and in one that has more rows', async () => {
      const {table, cache} = await one(bookOf(), workbook => {
        const sheet = workbook.getWorksheet('Sheet1');
        sheet.name = 'New';
        sheet.spliceRows(1, 0, [], []);
        sheet.getCell('A1').value = 'x';
      });
      expect(child(table, 'location').attributes.ref).to.equal('E7:G11');
      expect(childrenOf(cache, 'cacheSource')[0].attributes).to.deep.equal({ref: 'A3:C6', sheet: 'New'});
    });
  });

  describe('where something does not fit, the cells are there and a warning says it', () => {
    const isLost = async (parts, count = 1) => {
      const {workbook, warnings, parts: out} = await open(bookOf(parts));
      expect(warnings).to.deep.equal([['pivotTables', count]]);
      expect(Object.keys(out).filter(isPivot)).to.deep.equal([]);
      expect(workbook.getWorksheet('Sheet1').getCell('B3').value).to.equal(20.5);
    };
    const withCache = more => ({caches: {'0001': cacheOf({fields: FIELDS, rows: ROWS, ...more})}});
    const withView = more => ({views: [view({...VIEW, ...more})]});

    it('the data', async () => {
      await isLost({caches: {'0001': null, '0002': cacheOf({fields: FIELDS})}});
      await isLost(withCache({end: Buffer.alloc(0)}));
      await isLost(withCache({rows: [[u8(2), 1, 1]]}));
      await isLost(withCache({rows: [[u8(0, 0), 1, 1]]}));
      await isLost(withCache({rows: [[u8(0), 1]]}));
      await isLost(withCache({total: 4}));
      await isLost(withCache({columns: 4}));
      await isLost(withCache({formulas: 1}));
      await isLost(withCache({fields: [FIELDS[0], field('Day', {items: [day(2024, 13, 1)]}), FIELDS[2]]}));
      await isLost(withCache({fields: [FIELDS[0], field('A', {parent: 9, items: [1]}), FIELDS[2]]}));
      // a group with one item more than the field has
      await isLost(withCache({fields: [field('Region', {items: ['a', 'b'], parent: 2}), FIELDS[1], field('Group', {groups: ['x'], map: [0, 0, 0]})], columns: 2, rows: []}));
      await isLost(withCache({fields: [field('Region', {items: ['a', 'b'], parent: 2}), FIELDS[1], field('Group', {groups: ['x'], map: [0, 1]})], columns: 2, rows: []}));
    });

    it('its source', async () => {
      await isLost({sources: []});
      await isLost({sources: [sourceOf({kind: 2, place: Buffer.alloc(0)})]});
      await isLost({sources: [sourceOf({place: Buffer.alloc(0)})]});
      await isLost({sources: [sourceOf({place: own('Other', 0, 3, 0, 2)})]});
      await isLost({sources: [sourceOf({place: cat(own('Sheet1', 0, 3, 0, 2), own('Sheet1', 5, 6, 0, 2))})]});
      // in another workbook, but nobody knows in which sheet
      await isLost({sources: [sourceOf({place: outside('\u0001a.xls')})]});
      await isLost({sources: [sourceOf({kind: 0x10, place: Buffer.alloc(0)})]});
      const ranges = (change = {}) => isLost({sources: [sourceOf({kind: 4, place: several({...SEVERAL, ...change})})]});
      await ranges({items: [[0], [2]]});
      await ranges({items: [[0], [-2]]});
      await ranges({items: [[0]]});
      await ranges({items: [[0], [0, 0]]});
      await ranges({places: []});
      await ranges({places: [own('Sheet1', 0, 3, 0, 2), own('Other', 0, 3, 0, 2)]});
      await ranges({pages: Array(5).fill(['a']), items: [Array(5).fill(0), Array(5).fill(0)]});
      await ranges({more: [own('Sheet1', 0, 3, 0, 2)]});
      // a cube
      const place = database({kind: 5});
      await isLost({sources: [sourceOf({kind: 2, place})], views: [view({...VIEW, inside: [extra(5, 1), ole('Provider=x')]})]});
      await isLost({sources: [sourceOf({kind: 2, place: record(0xdc, u16(9, 0, 0, 0, 0, 1))})]});
    });

    it('the table', async () => {
      await isLost(withView({fields: SHOWN.slice(1), rows: [], rowLines: [], colLines: []}));
      await isLost(withView({fields: [...SHOWN, shown({})]}));
      await isLost(withView({counts: [4, 1, 0, 0, 1, 3, 1]}));
      await isLost(withView({counts: [3, 1, 0, 0, 1, 4, 1]}));
      await isLost(withView({cache: 1}));
      await isLost(withView({fields: [shown({axis: 1, items: some(3)}), ...SHOWN.slice(1)]}));
      await isLost(withView({rows: [0, 0]}));
      await isLost(withView({rows: [2]}));
      await isLost(withView({rows: [7]}));
      await isLost(withView({rowLines: [[0, 0, 0, [3]]]}));
      await isLost(withView({rowLines: [[2, 0, 0, [0]]]}));
      await isLost(withView({rowLines: [[0, 15, 0, [0]]]}));
      await isLost(withView({rowLines: [[0, 0, 2, [0]]]}));
      await isLost(withView({values: [[1, 11, 0, 0, 0, 0, 'x']]}));
      await isLost(withView({values: [[1, 0, 1, 5, 0, 0, 'x']]}));
      await isLost(withView({ref: [8, 4, 4, 6]}));
      await isLost(withView({start: [2, 5, 5]}));
      await isLost(withView({name: ''}));
      const page = [shown({axis: 4, items: some(2)}), ...SHOWN.slice(1)];
      await isLost(withView({fields: page, rows: [], pages: [[0, 2]], rowLines: [], colLines: []}));
    });

    it('only the bad one of two is lost', async () => {
      const {parts, warnings} = await open(bookOf({views: [view({...VIEW, name: 'Bad', rows: [2]}), view(VIEW), view(VIEW)]}));
      // the last has the name of the one before
      expect(warnings).to.deep.equal([['pivotTables', 2]]);
      expect(Object.keys(pivotsOf(parts))).to.deep.equal(['Pivot']);
    });

    it('of Excel 95', async () => {
      const records = [X.number(0, 0, 1), record(0xb0, Buffer.alloc(60))];
      const workbook = await load(container({Book: stream({version: 0x500, globals: [], sheets: [{name: 'Sheet1', records}]})}));
      expect(workbook.warnings.map(({feature}) => feature)).to.include('pivotTables');
    });

    it('many of them in a small file do not fill the memory', async () => {
      const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
      process.env.OXCEL_MAX_UNPACKED_MB = '1';
      try {
        const views = Array.from({length: 2000}, (_, i) => view({...VIEW, name: `P${i}`}));
        let error;
        await load(bookOf({views})).catch(one_ => (error = one_));
        expect(error && error.message).to.match(/OXCEL_MAX_UNPACKED_MB/);
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
    });
  });
});
