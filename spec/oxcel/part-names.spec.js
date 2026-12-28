// The names of the parts of a file are free. What a part is says the rel that goes to it, so a file with
// other names has the same model.
const {Readable} = require('stream');
const path = require('path');
const JSZip = require('jszip');
const x = require('./package');
const {everything, pack} = require('./everything');
const {load, write, features} = require('./kept');
const {lostOf} = require('./lost');

const ExcelJS = verquire('exceljs');
const {build, crc32} = verquire('engine/zip');

const DRAWINGS = 'http://schemas.openxmlformats.org/drawingml/2006';
const textOf = part => (Array.isArray(part) ? part[0] : part);
const withText = (part, text) => (Array.isArray(part) ? [text, part[1]] : text);
const relative = (from, to) => path.posix.relative(path.posix.dirname(`/${from}`), `/${to}`);

// How a rel says where its part is
const STYLES = {
  relative: (base, name) => relative(base, name),
  absolute: (base, name) => `/${name}`,
  'with a ./': (base, name) => `./${relative(base, name)}`,
  'in capitals': (base, name) => relative(base, name).toUpperCase(),
  'with the numbers of the letters': (base, name) => encodeURI(relative(base, name)).replace(/o/g, '%6F'),
};

// the same file as a "Strict Open XML" one
const HYPHENS = {'extended-properties': 'extendedProperties', 'custom-properties': 'customProperties'};
const strict = parts =>
  Object.fromEntries(
    Object.entries(parts).map(([name, part]) => {
      const text = textOf(part);
      if (typeof text !== 'string') return [name, part];
      const own = text
        .replace(
          /(["'])http:\/\/schemas\.openxmlformats\.org\/(spreadsheetml|drawingml|officeDocument)\/2006\/([^"']*)/g,
          (_all, quote, kind, rest) =>
            `${quote}http://purl.oclc.org/ooxml/${kind}/${rest.replace(/[a-z]+-properties$/, end => HYPHENS[end] || end)}`
        )
        .replace(/(<a:(?:alpha|lumMod|lumOff|shade|tint|satMod) val=")(\d+)"/g, (_all, start, value) => `${start}${value / 1000}%"`)
        .replace(/(<c:gapWidth val=")(\d+)"/g, '$1$2%"');
      return [name, withText(part, own)];
    })
  );
// `pack`, as some programs for Windows write a zip
const packWithBackslashes = async parts => {
  const [zip, other] = [await JSZip.loadAsync(await pack(parts)), new JSZip()];
  for (const name of Object.keys(zip.files).filter(item => !zip.files[item].dir)) {
    other.file(name.replace(/\//g, '\\'), await zip.file(name).async('nodebuffer'));
  }
  return other.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

// Gives the parts new names: `rename(name)`. All rels and types follow
const renamed = (parts, rename, style = STYLES.relative) => {
  const result = {};
  const isRels = name => name.endsWith('.rels');
  const nameOf = name => (isRels(name) || parts[name] === undefined ? name : rename(name) || name);
  Object.keys(parts).forEach(name => {
    if (!isRels(name)) {
      result[nameOf(name)] = parts[name];
      return;
    }
    const base = name.replace(/_rels\/([^/]*)\.rels$/, '$1');
    const newBase = base && nameOf(base);
    const text = textOf(parts[name]).replace(/<Relationship [^>]*>/g, tag => {
      if (tag.includes('TargetMode="External"')) return tag;
      return tag.replace(/Target="([^"]*)"/, (all, target) => {
        const old = path.posix.resolve(path.posix.dirname(`/${base}`), target).slice(1);
        return parts[old] === undefined ? all : `Target="${style(newBase, nameOf(old)).replace(/&/g, '&amp;')}"`;
      });
    });
    result[base ? newBase.replace(/[^/]*$/, '_rels/$&.rels') : name] = withText(parts[name], text);
  });
  return result;
};

const SIMPLE = ['A', 'B'];
const simple = () => ({
  sheets: SIMPLE.map((name, i) => ({name, drawing: i ? undefined : '../drawings/drawing1.xml'})),
  parts: {
    'xl/drawings/drawing1.xml': [x.drawing(x.anchor([3, 1], x.picture(2, 'rId1'))), 'application/vnd.openxmlformats-officedocument.drawing+xml'],
    'xl/drawings/_rels/drawing1.xml.rels': x.rels({rId1: ['image', '../media/image1.png']}),
    'xl/media/image1.png': x.PNG,
  },
});

// {name: [content, type]} of a file, as `pack` wants it
const unpack = async buffer => {
  const zip = await JSZip.loadAsync(buffer);
  const parts = {};
  const types = await zip.file('[Content_Types].xml').async('string');
  for (const name of Object.keys(zip.files)) {
    if (!zip.files[name].dir && name !== '[Content_Types].xml') {
      const [, type] = new RegExp(`PartName="/${name}" ContentType="([^"]*)"`).exec(types) || [];
      const data = await zip.file(name).async('nodebuffer');
      const content = /\.(xml|rels|vml)$/.test(name) ? data.toString() : data;
      parts[name] = type ? [content, type] : content;
    }
  }
  return parts;
};

// A name with no meaning, in a folder with no meaning. The kind of a part is not to be seen
const strange = (start = 'Datos/hoja') => {
  const names = new Map();
  return name => {
    if (!names.has(name)) names.set(name, `${start} ${names.size + 1}-x${path.posix.extname(name)}`);
    return names.get(name);
  };
};

// the model without the names of the parts, for these may differ
const modelOf = wb => {
  const {worksheets, media, views, definedNames, creator, company, properties, themes} = wb.model;
  const clean = JSON.parse(
    JSON.stringify({worksheets, views, definedNames, creator, company, properties, themes: Object.values(themes || {})}, (key, value) =>
      ['preserved', 'tables', 'name'].includes(key) && typeof value === 'object' ? undefined : value
    )
  );
  return {
    ...clean,
    media: media.map(({buffer, type}) => `${type} ${buffer.toString('base64')}`).sort(),
    tables: wb.worksheets.map(sheet => sheet.getTables().map(item => (Array.isArray(item) ? item[0] : item)).map(table => [table.name, table.ref])),
    images: wb.worksheets.map(sheet => sheet.getImages().map(({range: {tl}, imageId}) => [tl.nativeCol, tl.nativeRow, media[imageId].buffer.length])),
  };
};

describe('the names of the parts of a file', function() {
  this.timeout(60000);

  const same = async (parts, {before = everything(), more = [], packed = pack} = {}) => {
    const [old, now] = [await load(await pack(before)), await load(await packed(parts))];
    expect(modelOf(now)).to.deep.equal(modelOf(old));
    expect(features(now)).to.deep.equal([...more, ...features(old)]);
    const [oldFile, newFile] = [await write(old), await write(now)];
    expect(lostOf(oldFile, newFile)).to.deep.equal([]);
    expect(lostOf(newFile, oldFile)).to.deep.equal([]);
    return now;
  };

  describe('may be any, for each part of a file with everything', () => {
    Object.keys(everything())
      .filter(name => !name.endsWith('.rels'))
      .forEach(name => {
        it(name, async () => {
          const rename = strange();
          await same(renamed(everything(), other => (other === name ? rename(other) : undefined)));
        });
      });
  });

  Object.keys(STYLES).forEach(style => {
    it(`may be any for all of them at once, and the rels are ${style}`, async () => {
      const all = everything();
      const own = strange();
      await same(renamed(all, own, STYLES[style]));
      await same(renamed(all, name => name, STYLES[style]));
    });
  });

  ['hoja.xml', 'Sheet1.xml', 'sheet.xml', 'sheet-1.xml', 'sheet1.XML'].forEach(name => {
    it(`may be ${name} for a sheet`, async () => {
      const parts = await unpack(await x.build(simple()));
      const wb = await load(await pack(renamed(parts, other => (other === 'xl/worksheets/sheet1.xml' ? `xl/worksheets/${name}` : undefined))));
      expect(wb.warnings).to.deep.equal([]);
      expect(wb.worksheets.map(sheet => [sheet.name, sheet.getCell('B4').value])).to.deep.equal([['A', 20], ['B', 20]]);
      expect(wb.worksheets[0].getImages()).to.have.length(1);
      const file = await write(wb);
      expect(file.names).to.include.members(['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']);
    });
  });

  // most sheets have no rels, and the code does not look for those of each one
  ['xl/worksheets/_rels/SHEET1.xml.rels', 'xl/worksheets/_RELS/sheet1.XML.RELS', 'XL/Worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/_rels/sheet%31.xml.rels', 'xl/worksheets/%5Frels/sheet1.xml%2Erels'].forEach(name => {
    it(`may be ${name} for the rels of a sheet`, async () => {
      const {'xl/worksheets/_rels/sheet1.xml.rels': rels, ...parts} = await unpack(await x.build(simple()));
      const wb = await load(await pack({...parts, [name]: rels}));
      expect(wb.warnings).to.deep.equal([]);
      expect(wb.worksheets.map(sheet => sheet.getImages().length)).to.deep.equal([1, 0]);
    });
  });

  it('may have letters of any language', async () => {
    const parts = renamed(await unpack(await x.build(simple())), name => name.replace('sheet1.xml', 'Лист1.xml'));
    const zip = await JSZip.loadAsync(await pack(parts));
    const entries = [];
    for (const name of Object.keys(zip.files).filter(item => !zip.files[item].dir)) {
      const data = await zip.file(name).async('nodebuffer');
      entries.push({name, method: 0, crc: crc32(data), size: data.length, data: [data]});
    }
    // JSZip writes such names in a way that only the original code reads
    const wb = await load(build(entries));
    expect(wb.worksheets.map(({name}) => name)).to.deep.equal(SIMPLE);
  });

  it('may be the usual ones of other parts', async () => {
    const all = everything();
    const cycle = [
      'xl/worksheets/sheet1.xml',
      'xl/styles.xml',
      'xl/sharedStrings.xml',
      'xl/workbook.xml',
      'xl/theme/theme1.xml',
      'xl/drawings/drawing1.xml',
      'docProps/core.xml',
      'xl/metadata.xml',
    ];
    await same(renamed(all, name => cycle[(cycle.indexOf(name) + 1) % cycle.length] && (cycle.includes(name) ? cycle[(cycle.indexOf(name) + 1) % cycle.length] : undefined)));
  });

  it('may have others with the usual names that nobody points to', async () => {
    const parts = renamed(everything(), strange());
    ['xl/workbook.xml', 'xl/styles.xml', 'xl/worksheets/sheet1.xml', 'xl/sharedStrings.xml', 'docProps/core.xml'].forEach(name => {
      parts[name] = '<nothing/>';
    });
    parts['xl/_rels/workbook.xml.rels'] = '<nothing/>';
    // these are what no rel goes to, and that is said as for any other part
    await same(parts, {more: ['parts']});
  });

  it('are found by the type if there is no rel to the workbook', async () => {
    const parts = await unpack(await x.build(simple()));
    const other = renamed(parts, name => (name === 'xl/workbook.xml' ? 'xl/libro.xml' : undefined));
    delete other['_rels/.rels'];
    const wb = await load(await pack(other));
    expect(wb.worksheets.map(({name}) => name)).to.deep.equal(SIMPLE);
  });

  it('may be any in the strict form of the format', async () => {
    const parts = renamed(await unpack(await x.build(simple())), strange());
    Object.keys(parts).filter(name => name.endsWith('.rels')).forEach(name => {
      parts[name] = textOf(parts[name]).replace(
        /http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships/g,
        'http://purl.oclc.org/ooxml/officeDocument/relationships'
      );
    });
    const wb = await load(await pack(parts));
    expect(wb.worksheets.map(sheet => [sheet.name, sheet.getCell('B4').value])).to.deep.equal([['A', 20], ['B', 20]]);
  });

  it('and those of the namespaces may be the ones of the strict form, and nothing is lost', async () => {
    const parts = strict(everything());
    expect(Object.values(parts).filter(part => String(textOf(part)).includes('http://purl.oclc.org/ooxml/'))).to.have.length.above(30);
    await same(parts);
    await same(renamed(parts, strange()));
  });

  it('and a percentage of the strict form is a number in the new file', async () => {
    const parts = everything();
    const chart = Object.keys(parts).find(name => /^xl\/charts\/chart\d+\.xml$/.test(name));
    parts[chart] = withText(
      parts[chart],
      `<c:chartSpace xmlns:c="${DRAWINGS}/chart" xmlns:a="${DRAWINGS}/main"><c:chart><c:plotArea><c:barChart><c:gapWidth val="150%"/><c:overlap val='-12.5%'/></c:barChart>` +
        '<c:spPr><a:lumMod val="40%"/><a:gs pos="7.125%"/></c:spPr></c:plotArea><c:t>100% of "5%"</c:t></c:chart></c:chartSpace>'
    );
    const file = await write(await load(await pack(strict(parts))));
    const text = file.names.map(name => (/charts\/chart\d+\.xml$/.test(name) ? file.text(name) : '')).join('');
    expect(text).to.include('<c:gapWidth val="150"/><c:overlap val=\'-12.5\'/>').and.include('<a:lumMod val="40000"/><a:gs pos="7125"/>').and.include('<c:t>100% of "5%"</c:t>');
  });

  it('may have a \\ in the place of each /', async () => {
    await same(everything(), {packed: packWithBackslashes});
    await same(renamed(everything(), strange()), {packed: packWithBackslashes});
    const parts = everything();
    parts['xl/drawings/drawing1.xml'] = withText(parts['xl/drawings/drawing1.xml'], '<broken');
    const wb = await load(await packWithBackslashes(parts));
    expect(wb.warnings.some(({message}) => message.startsWith('xl\\drawings\\drawing1.xml '))).to.equal(true);
  });

  it('are in the warnings and the errors as they are in the file', async () => {
    const parts = await unpack(await x.build(simple()));
    const other = renamed(parts, name => name.replace('sheet1.xml', 'hoja.xml').replace('drawing1.xml', 'dibujo-1.xml'));
    other['xl/drawings/dibujo-1.xml'][0] = '<broken';
    const wb = await load(await pack(other));
    expect(wb.warnings.map(({worksheet, message}) => [worksheet, message.split(' ')[0]])).to.deep.equal([['A', 'xl/drawings/dibujo-1.xml']]);
    other['xl/worksheets/hoja.xml'][0] = '<broken';
    const error = await load(await pack(other)).then(() => undefined, problem => problem);
    expect(error.part).to.equal('xl/worksheets/hoja.xml');
    expect(error.message).to.include('xl/worksheets/hoja.xml');
  });

  it('cannot get out of the file', async () => {
    const parts = await unpack(await x.build(simple()));
    parts['xl/_rels/workbook.xml.rels'] = textOf(parts['xl/_rels/workbook.xml.rels']).replace('worksheets/sheet1.xml', '../../../etc/passwd');
    const wb = await load(await pack(parts));
    expect(wb.worksheets.map(({name}) => name)).to.deep.equal(['B']);
    expect(wb.warnings).to.have.length.above(0);
  });

  it('do not take away the limit of what comes out of the zip', async () => {
    const before = process.env.OXCEL_MAX_UNPACKED_MB;
    process.env.OXCEL_MAX_UNPACKED_MB = 16;
    try {
      const parts = everything();
      const chart = Object.keys(parts).find(name => /^xl\/charts\/chart\d+\.xml$/.test(name));
      parts[chart] = withText(parts[chart], `${textOf(parts[chart])}${' '.repeat(20 * 1024 * 1024)}`);
      for (const all of [parts, renamed(parts, strange())]) {
        const error = await load(await pack(all)).then(() => undefined, problem => problem);
        expect(error && error.message).to.match(/OXCEL_MAX_UNPACKED_MB changes the limit/);
      }
    } finally {
      if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = before;
    }
  });

  it('are found in a moment, however many there are', async () => {
    const parts = await unpack(await x.build(simple()));
    const other = renamed(parts, strange());
    const rels = '_rels/.rels';
    other[rels] = textOf(other[rels]).replace('<Relationship ', () => `${'<Relationship '.repeat(100000)}/><!--${'<!-'.repeat(100000)}--><Relationship `);
    for (let i = 0; i < 3000; i++) other[`xl/worksheets/sheet${i + 1}.xml`] = '<worksheet/>';
    const start = Date.now();
    await load(await pack(other)).catch(() => {});
    expect(Date.now() - start).to.be.below(20000);
  });

  describe('of a file that another process reads', () => {
    const {listSheets, readRows} = ExcelJS;
    const options = {memoryMB: 400};
    // [[name, id, state, rows]]
    const rowsOf = async (file, sheets) => {
      const all = new Map();
      for await (const {sheet, rows} of readRows(file, {...options, sheets})) {
        if (!all.has(sheet.name)) all.set(sheet.name, [sheet.name, sheet.id, sheet.state, []]);
        all.get(sheet.name)[3].push(...rows.map(({number, values}) => [number, JSON.stringify(values)]));
      }
      return [...all.values()];
    };
    const files = {
      'the usual ones': parts => parts,
      ...Object.keys(STYLES).reduce((all, style) => ({...all, [`any, and the rels are ${style}`]: parts => renamed(parts, strange(), STYLES[style])}), {}),
      'with a \\ in the place of each /': parts => parts,
      'any, and those of the namespaces are the ones of the strict form': parts => strict(renamed(parts, strange())),
      'any with a &': parts => renamed(parts, strange('R&D')),
      'any, with others that have the usual ones': parts => ({
        ...renamed(parts, strange()),
        'xl/workbook.xml': '<nothing/>',
        'xl/_rels/workbook.xml.rels': '<nothing/>',
        'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><v>666</v></c></row></sheetData></worksheet>',
      }),
    };

    Object.keys(files).forEach(kind => {
      it(`may be ${kind}`, async () => {
        const usual = everything();
        const macros = '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="code.bin"/>';
        const buffer = await (kind.startsWith('with a \\') ? packWithBackslashes : pack)(files[kind](usual));
        const wb = await load(buffer);
        const list = wb.worksheets.map(({id, name, state}) => ({id, name, state}));
        expect(list).to.have.length(2);
        const before = await rowsOf(await pack(usual));
        const {sheets} = await listSheets(buffer, options);
        expect(sheets).to.deep.equal([
          ...list.map(sheet => ({...sheet, type: 'worksheet'})),
          {id: 3, name: 'Macro1', state: 'hidden', type: 'macrosheet'},
          {id: 4, name: 'Dialog1', state: 'visible', type: 'dialogsheet'},
        ]);
        expect(await rowsOf(buffer)).to.deep.equal(before);
        // the other sheets are taken out of the file before the read
        for (const [i, {name}] of list.entries()) expect(await rowsOf(buffer, [name])).to.deep.equal([before[i]]);

        const rels = 'xl/_rels/workbook.xml.rels';
        const unsafe = {...usual, [rels]: withText(usual[rels], textOf(usual[rels]).replace('</Relationships>', `${macros}</Relationships>`))};
        expect((await listSheets(await pack(files[kind](unsafe)), options)).hasMacros).to.equal(true);
      });
    });
  });

  describe('of a stream', () => {
    const readAll = async (buffer, options) => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {
        sharedStrings: 'cache',
        styles: 'cache',
        hyperlinks: 'emit',
        worksheets: 'emit',
        ...options,
      });
      const sheets = [];
      const links = [];
      for await (const {eventType, value} of reader.parse()) {
        if (eventType === 'worksheet') {
          const rows = [];
          for await (const row of value) rows.push([row.number, JSON.stringify(row.values), JSON.stringify(row.getCell(1).style)]);
          sheets.push([value.name, value.id, value.state, rows]);
        } else if (eventType === 'hyperlinks') {
          links.push(eventType);
        }
      }
      const of = isParts => reader.warnings.filter(({feature}) => (feature === 'parts') === isParts).map(({message}) => message);
      // `leftOut` is what a stream does not give, see stream-warnings.spec.js
      return {sheets: sheets.sort(([a], [b]) => (a < b ? -1 : 1)), links, warnings: of(true), leftOut: of(false)};
    };
    // the parts in another order
    const reordered = async (parts, isFirst) => {
      const zip = await JSZip.loadAsync(await pack(parts));
      const other = new JSZip();
      const names = Object.keys(zip.files).filter(name => !zip.files[name].dir);
      for (const name of [...names.filter(isFirst), ...names.filter(item => !isFirst(item))]) other.file(name, await zip.file(name).async('nodebuffer'));
      return other.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
    };
    const isRoot = name => name === '_rels/.rels';
    const ORDERS = {
      'the types come first and the first rels last': name => /^\[Content/.test(name) || (/\.rels$/.test(name) && !isRoot(name)),
      'what says it comes first': name => /^\[Content|^_rels\/|\.rels$/.test(name),
      'what says it comes last': name => !/^\[Content|\.rels$/.test(name),
      'the types come first': name => /^\[Content/.test(name),
      'the types come last': name => !/^\[Content/.test(name),
    };

    Object.keys(ORDERS).forEach(order => {
      Object.keys(STYLES).forEach(style => {
        it(`may be any if ${order}, and the rels are ${style}`, async () => {
          const usual = await readAll(await pack(everything()));
          expect(usual.sheets.map(([name]) => name)).to.have.length(2);
          const parts = renamed(everything(), strange(), STYLES[style]);
          expect(await readAll(await reordered(parts, ORDERS[order]))).to.deep.equal(usual);
        });
      });
    });

    it('may have a \\ in the place of each /, also in the strict form', async () => {
      const usual = await readAll(await pack(everything()));
      expect(await readAll(await packWithBackslashes(everything()))).to.deep.equal(usual);
      expect(await readAll(await packWithBackslashes(strict(everything())))).to.deep.equal(usual);
    });

    // only the types say what the workbook and its rels are when these come
    it('may be any if the first rels come last, or are not there', async () => {
      const usual = await readAll(await pack(everything()));
      const {'_rels/.rels': root, ...parts} = renamed(everything(), strange());
      const isFirst = name => /^\[Content|\.rels$/.test(name);
      // and only they know the ribbon
      const leftOut = usual.leftOut.filter(message => !message.includes('ribbon'));
      expect(leftOut).to.have.length(usual.leftOut.length - 1);
      expect(await readAll(await reordered(parts, isFirst))).to.deep.equal({...usual, leftOut});
      expect(await readAll(await reordered({...parts, '_rels/.rels': root}, name => !isRoot(name)))).to.deep.equal(usual);
    });

    // the rows are there, as in ExcelJS, but nobody has to find out alone that they are not of the workbook
    it('give a warning for a sheet that the workbook does not have', async () => {
      const parts = await unpack(await x.build(simple()));
      parts['xl/worksheets/sheet7.xml'] = parts['xl/worksheets/sheet1.xml'];
      const {sheets, warnings} = await readAll(await pack(parts));
      expect(sheets).to.have.length(3);
      expect(warnings).to.deep.equal(['xl/worksheets/sheet7.xml is read as a sheet, but the workbook has no such sheet']);
      expect((await readAll(await pack(parts), {worksheets: 'ignore'})).warnings).to.deep.equal([]);
    });

    it('give a warning for a wrong workbook that comes before the first rels', async () => {
      const parts = renamed(await unpack(await x.build(simple())), name => (name === 'xl/workbook.xml' ? 'xl/libro.xml' : undefined));
      parts['xl/workbook.xml'] = [textOf(parts['xl/libro.xml']).replace(/<sheet .*?\/>/, ''), 'application/xml'];
      const read = first => reordered(parts, first).then(buffer => readAll(buffer));
      const [warning, ...others] = (await read(name => name === 'xl/workbook.xml')).warnings;
      expect(warning).to.include('xl/workbook.xml was read as the workbook');
      expect(others).to.deep.equal([]);
      expect((await read(name => name === '_rels/.rels')).warnings).to.deep.equal([]);
    });

    it('may be the usual ones, with a list of the types that is damaged', async () => {
      const parts = await unpack(await x.build(simple()));
      const {sheets} = await readAll(await pack(parts));
      const zip = await JSZip.loadAsync(await pack(parts));
      zip.file('[Content_Types].xml', 'nothing');
      expect((await readAll(await zip.generateAsync({type: 'nodebuffer'}))).sheets).to.deep.equal(sheets);
    });
  });
});
