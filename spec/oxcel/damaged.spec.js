// Files with a part that is missing, cut, empty or something else. Without some parts there is no data,
// or it would be other data: then the error says which part it is. All others only give a warning, and
// the workbook has its data and can be written.
const fs = require('fs');
const path = require('path');
const {Readable} = require('stream');
const JSZip = require('jszip');
const {everything, pack} = require('./everything');
const {check} = require('./package');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

const CLEAR = /^The file is damaged: (\[Content_Types\]|_rels|docProps|xl)\S* (is|has|ends|cannot) /;
const INTERNAL = /undefined|null|not a function|not iterable|\[object/;

const load = async buffer => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return wb;
};
const failure = async buffer => {
  try {
    await load(buffer);
  } catch (error) {
    return error;
  }
  throw new Error('it opens');
};

// {name: content}, as `everything` gives it
const partsOf = async buffer => {
  const zip = await JSZip.loadAsync(buffer);
  const names = Object.keys(zip.files).filter(name => !zip.files[name].dir);
  const contents = await Promise.all(names.map(name => zip.file(name).async('nodebuffer')));
  return Object.fromEntries(names.map((name, i) => [name, contents[i]]));
};
const zipOf = parts => {
  const zip = new JSZip();
  Object.keys(parts).forEach(name => zip.file(name, parts[name]));
  return zip.generateAsync({type: 'nodebuffer', compression: 'STORE'});
};
// a part that is `undefined` is missing
const change = (parts, changes) =>
  zipOf(Object.fromEntries(Object.entries({...parts, ...changes}).filter(([, content]) => content !== undefined)));

const text = part => part.toString();
const DAMAGES = {
  'is missing': () => undefined,
  'is empty': () => '',
  'is cut in a tag': part => `${text(part).slice(0, text(part).length / 2)}<a b`,
  // a parser finds nothing wrong here
  'is cut after a tag': part => {
    const xml = text(part);
    const root = xml.search(/<[^?!]/);
    const at = xml.lastIndexOf('><', xml.length * 0.7) + 1;
    return xml.slice(0, Math.max(at, xml.indexOf('>', root) + 1)).replace(/\/>$/, '>');
  },
  'has another end': part => text(part).replace(/<\/[^<]*$/, '</nope>'),
  'is a page of the web': () => '<!DOCTYPE html><html><body>Not found</body></html>',
};

const BOOK = 'xl/workbook.xml';
const BOOK_RELS = 'xl/_rels/workbook.xml.rels';
const STRINGS = 'xl/sharedStrings.xml';
const STYLES = 'xl/styles.xml';
const SHEET = 'xl/worksheets/sheet1.xml';

const valuesOf = wb => JSON.stringify(wb.worksheets.map(ws => [ws.name, ws.getSheetValues()]));

describe('damaged files', function() {
  this.timeout(60000);
  const {strict} = engines;
  let all;
  let plain;
  before(async () => {
    // an engine may leave these to the original code
    engines.strict = false;
    all = await partsOf(await pack(everything()));

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('First');
    ws.addRow(['a', 1, new Date('2024-02-03T00:00:00Z')]);
    ws.addRow([{richText: [{font: {bold: true}, text: 'b'}]}, {text: 'link', hyperlink: 'https://example.com/'}]);
    ws.getCell('A1').note = 'a note';
    ws.addTable({name: 'T', ref: 'F1', columns: [{name: 'x'}], rows: [[1]]});
    const image = wb.addImage({buffer: Buffer.from('a picture'), extension: 'png'});
    ws.addImage(image, 'H1:I3');
    wb.addWorksheet('Second').addRow(['c', 2]);
    plain = await partsOf(await wb.xlsx.writeBuffer());
  });
  after(() => {
    engines.strict = strict;
  });

  const withPlain = changes => change(plain, changes);

  describe('a part with data', () => {
    const LOUD = Object.keys(DAMAGES).filter(name => name !== 'is missing');
    [SHEET, BOOK, STRINGS, STYLES].forEach(name => {
      LOUD.forEach(damage => {
        it(`gives an error with the name of ${name} if it ${damage}`, async () => {
          const error = await failure(await withPlain({[name]: DAMAGES[damage](plain[name])}));
          expect(error.message).to.match(CLEAR);
          expect(error.message).to.not.match(INTERNAL);
          expect(error.message).to.contain(name);
          expect(error.part).to.equal(name);
        });
      });
    });

    it('gives an error if the texts of the cells are missing', async () => {
      const {message} = await failure(await withPlain({[STRINGS]: undefined}));
      expect(message).to.equal('The file is damaged: xl/sharedStrings.xml is missing');
    });

    it('has the words and the error of the parser, that say the place', async () => {
      const {message, cause} = await failure(await withPlain({[SHEET]: DAMAGES['has another end'](plain[SHEET])}));
      expect(message).to.match(/^The file is damaged: xl\/worksheets\/sheet1\.xml ends too early \(\d+:\d+: .*\)$/);
      expect(message).to.contain(cause.message);
    });

    it('opens if no cell needs a text or a style that is not there', async () => {
      const cells = '<row r="1"><c r="A1"><v>5</v></c><c r="B1" t="s"><v>0</v></c></row>';
      const sheet = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${cells}</sheetData></worksheet>`;
      const strings = text(plain[STRINGS]);
      const parts = {[STRINGS]: strings.slice(0, strings.indexOf('</si>') + 5), [STYLES]: '<styleSheet>'};
      const second = 'xl/worksheets/sheet2.xml';
      const buffer = await withPlain({...parts, [SHEET]: sheet, [second]: sheet});
      const wb = await load(buffer);
      expect(wb.worksheets[0].getRow(1).values).to.deep.equal([undefined, 5, 'a']);
      const messages = wb.warnings.map(({message}) => message).join('\n');
      [STRINGS, STYLES].forEach(name => expect(messages).to.contain(`${name} ends too early`));
      // the next one is not there
      const {message} = await failure(await withPlain({...parts, [SHEET]: sheet.replace('<v>0', '<v>1'), [second]: sheet}));
      expect(message).to.contain(STRINGS);
    });

    it('opens without styles, as ExcelJS does, and says so', async () => {
      const wb = await load(await withPlain({[STYLES]: undefined}));
      expect(wb.worksheets[0].getCell('A1').value).to.equal('a');
      expect(wb.warnings.map(({message}) => message).join()).to.contain('xl/styles.xml is missing');
    });

    it('opens without a sheet that is not there, as ExcelJS does, and says so', async () => {
      for (const name of [SHEET, BOOK_RELS]) {
        const xml = text(plain[BOOK_RELS]).replace(/<Relationship [^>]*sheet1\.xml"[^>]*>/, '');
        const wb = await load(await withPlain({[name]: name === SHEET ? undefined : xml}));
        expect(wb.worksheets.map(ws => ws.name)).to.deep.equal(['Second']);
        const [{feature, worksheet, count, message}] = wb.warnings;
        expect({feature, worksheet, count}).to.deep.equal({feature: 'parts', worksheet: 'First', count: 1});
        expect(message).to.contain('The sheet is not in the workbook').and.to.contain(name);
        await check(await wb.xlsx.writeBuffer());
      }
    });

    it('opens without xl/workbook.xml, as ExcelJS does, says so, and writes', async () => {
      const wb = await load(await withPlain({[BOOK]: undefined}));
      expect(wb.worksheets).to.deep.equal([]);
      expect(wb.warnings.map(({message}) => message).join()).to.contain('xl/workbook.xml is missing');
      wb.addWorksheet('new').getCell('A1').value = 1;
      expect((await load(await wb.xlsx.writeBuffer())).getWorksheet('new').getCell('A1').value).to.equal(1);
    });

    it('knows which file is the only sheet, and does not guess with more', async () => {
      const one = await partsOf(
        await (() => {
          const wb = new ExcelJS.Workbook();
          wb.addWorksheet('One').getCell('A1').value = 'x';
          return wb.xlsx.writeBuffer();
        })()
      );
      for (const damage of Object.values(DAMAGES)) {
        const wb = await load(await change(one, {[BOOK_RELS]: damage(one[BOOK_RELS])}));
        expect(valuesOf(wb)).to.equal('[["One",[null,[null,"x"]]]]');
        expect(wb.warnings.map(({message}) => message).join()).to.contain(BOOK_RELS);
      }
      for (const damage of ['is missing', 'is empty']) {
        const wb = await load(await withPlain({[BOOK_RELS]: DAMAGES[damage]()}));
        expect(wb.worksheets).to.deep.equal([]);
        expect(wb.warnings.map(({worksheet}) => worksheet)).to.include.members(['First', 'Second']);
      }
      const error = await failure(await withPlain({[BOOK_RELS]: DAMAGES['is cut in a tag'](plain[BOOK_RELS])}));
      expect(error.part).to.equal(BOOK_RELS);
    });
  });

  describe('a file that ends too early', () => {
    const {crc32, build, list} = require('../../lib/engine/zip');
    // `book` with the workbook `inner` in it, and the place where that ends
    const withInner = (book, inner, before = '') => {
      const entries = list(book).map(entry => ({...entry, data: [entry.data]}));
      const part = {name: 'xl/embeddings/a.xlsx', method: 0, crc: crc32(inner), size: inner.length, data: [inner]};
      const bytes = Buffer.concat([Buffer.from(before), build([...entries.slice(0, 4), part, ...entries.slice(4)])]);
      return {bytes, end: bytes.indexOf(inner) + inner.length};
    };
    const book = async name => {
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet(name).addRow([name]);
      return Buffer.from(await wb.xlsx.writeBuffer());
    };

    it('does not open as the workbook that is inside it', async () => {
      const {bytes, end} = withInner(await book('outer'), await book('inner'));
      expect((await load(bytes)).worksheets[0].name).to.equal('outer');
      for (const more of [0, 1, 20, 300]) {
        const cut = bytes.subarray(0, end + more);
        expect((await failure(cut)).message, more).to.match(/^Corrupted zip/);
        // eslint-disable-next-line no-await-in-loop
        const error = await ExcelJS.listSheets(cut).then(() => 'it opens', ({message}) => message);
        expect(error, more).to.match(/Corrupted zip/);
      }
    });

    it('opens if it is whole and has something before it', async () => {
      if (engines.strict) return;
      const {bytes} = withInner(await book('outer'), await book('inner'), 'MZ and a program');
      expect((await load(bytes)).worksheets[0].name).to.equal('outer');
    });
  });

  describe('any other part', () => {
    const DATA = /^xl\/(workbook|styles|sharedStrings|_rels\/workbook\.xml|worksheets\/sheet\d+)\.(xml|rels)$/;
    // a cell gets its picture from these
    const OF_CELLS = /^xl\/(metadata\.xml|richData\/)/;
    // oxcel does not keep these, or nobody uses them
    const QUIET = /^(_xmlsignatures\/|xl\/calcChain\.xml$|xl\/persons\/)/;
    // if these are missing, nothing in the file says that they were there
    const UNSAID = /^(xl\/(tables|pivotTables)|customXml|customUI)\/_rels\//;

    // the others end like these
    const WRITTEN = ['is missing', 'is cut after a tag'];

    it('opens with its data and a warning, and writes a good file', async () => {
      const usual = await load(await zipOf(all));
      const values = valuesOf(usual);
      const names = Object.keys(all).filter(name => /\.(xml|rels|vml)$/.test(name) && !DATA.test(name));
      expect(names.length).to.be.above(30);
      for (const name of names) {
        for (const [damage, makeDamage] of Object.entries(DAMAGES)) {
          const what = `${name} ${damage}`;
          const content = makeDamage(all[name]);
          // a part with only one tag has no other end
          if (content === text(all[name])) continue; // eslint-disable-line no-continue
          const wb = await load(await change(all, {[name]: content}));
          if (!OF_CELLS.test(name)) expect(valuesOf(wb), what).to.equal(values);
          const isUnsaid = damage === 'is missing' && UNSAID.test(name);
          const isKnown = damage !== 'is a page of the web' && !QUIET.test(name) && !isUnsaid;
          const isNew = ({message}) => usual.warnings.every(other => other.message !== message);
          if (isKnown) expect(wb.warnings.filter(isNew), what).to.not.deep.equal([]);
          wb.warnings.forEach(({feature, count, message}) => {
            expect(feature, what).to.be.a('string');
            expect(count, what).to.be.above(0);
            expect(message, what).to.not.match(INTERNAL);
            expect(message, what).to.not.contain('What oxcel does not model');
          });
          if (!WRITTEN.includes(damage)) continue; // eslint-disable-line no-continue
          try {
            await check(await wb.xlsx.writeBuffer());
          } catch (error) {
            error.message = `${what}: ${error.message}`;
            throw error;
          }
        }
      }
    });

    it('finds an error in the middle of a part that it only keeps', async () => {
      for (const name of ['xl/charts/chart1.xml', 'xl/pivotTables/pivotTable1.xml', 'xl/slicers/slicer1.xml']) {
        const broken = text(all[name]).replace(/(<[^?!][^<]*)</, '$1</nope><');
        const {warnings} = await load(await change(all, {[name]: broken}));
        expect(warnings.map(({message}) => message).join()).to.contain(`${name} cannot be read`);
      }
    });

    // it takes time, so only the start and the end of these count if nobody asks
    it('finds an error in the middle of the theme and of a big part with `checkParts`', async () => {
      const PIVOT = 'xl/pivotCache/pivotCacheRecords1.xml';
      const theme = text(all['xl/theme/theme1.xml']).replace(/(<[^?!][^<]*)</, '$1</nope><');
      const big = text(all[PIVOT]).replace(/<\/(\w+:)?pivotCacheRecords>/, end => `${' '.repeat(1100000)}</nope>${end}`);
      const buffer = await change(all, {'xl/theme/theme1.xml': theme, [PIVOT]: big});
      const damaged = ({warnings}) => warnings.filter(({feature}) => feature === 'parts');
      expect(damaged(await load(buffer))).to.deep.equal([]);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer, {checkParts: true});
      const messages = wb.warnings.map(({message}) => message).join();
      expect(messages).to.contain('xl/theme/theme1.xml cannot be read').and.to.contain(`${PIVOT} cannot be read`);
      const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
      for (const name of Object.keys(zip.files)) expect(await zip.files[name].async('string'), name).not.to.contain('</nope>');
      // and nothing is wrong with a good file
      const good = new ExcelJS.Workbook();
      await good.xlsx.load(await zipOf(all), {checkParts: true});
      expect(damaged(good)).to.deep.equal([]);
    });

    it('says the same of a chart that addChart made', async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sales');
      ws.addRows([['Month', 'Total'], ['Jan', 10], ['Feb', 30]]);
      ws.addChart({type: 'column', data: 'A1:B3'}, 'D2:J12');
      ws.addChart({type: 'line', data: 'A1:B3'}, 'D14:J24');
      const made = await partsOf(await wb.xlsx.writeBuffer());
      const name = 'xl/charts/chart1.xml';
      expect((await load(await zipOf(made))).warnings).to.deep.equal([]);
      for (const damage of Object.keys(DAMAGES)) {
        const read = await load(await change(made, {[name]: DAMAGES[damage](made[name])}));
        expect(read.worksheets[0].getCell('B3').value, damage).to.equal(30);
        const [warning] = read.warnings.filter(({feature}) => feature === 'parts');
        expect(warning && warning.message, damage).to.contain(name);
        const file = await check(await read.xlsx.writeBuffer());
        // the other one is still there
        expect(file.names.filter(part => part.startsWith('xl/charts/')).length, damage).to.equal(1);
      }
    });

    it('opens if a part cannot be unpacked', async () => {
      const {build, chart, chartFrame, anchor, drawing, rels, types} = require('./package'); // eslint-disable-line global-require
      const buffer = await build({
        sheets: [{name: 'Data'}, {name: 'Chart', chartsheet: true, drawing: '../drawings/drawing1.xml'}],
        parts: {
          'xl/drawings/drawing1.xml': [drawing(anchor([3, 1], chartFrame(2, 'rId1'))), types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
          'xl/charts/chart1.xml': [chart(), types.chart],
        },
      });
      const spoil = name => {
        const copy = Buffer.from(buffer);
        const at = copy.indexOf(name);
        // the first block of the data has a type that does not exist
        copy.fill(0xff, at + name.length, at + name.length + 20);
        return copy;
      };
      const names = ['xl/chartsheets/sheet1.xml', 'xl/chartsheets/sheet2.xml', 'xl/drawings/drawing1.xml', 'xl/charts/chart1.xml'];
      const present = names.filter(name => buffer.includes(name));
      expect(present.length).to.equal(3);
      for (const name of present) {
        const wb = await load(spoil(name));
        expect(wb.worksheets[0].getCell('B2').value, name).to.equal(10);
        expect(wb.warnings.map(({message}) => message).join(), name).to.contain(name);
        await check(await wb.xlsx.writeBuffer());
      }
      const error = await failure(spoil('xl/worksheets/sheet1.xml'));
      expect(error.part).to.equal('xl/worksheets/sheet1.xml');
    });

    it('says the name of the part and of its sheet', async () => {
      const see = async name => (await load(await withPlain({[name]: ''}))).warnings;
      const message = name => `${name} is empty, so the workbook may not have all of it`;
      for (const name of ['xl/comments1.xml', 'xl/tables/table1.xml', 'xl/drawings/drawing1.xml']) {
        expect(await see(name)).to.deep.include({feature: 'parts', worksheet: 'First', count: 1, message: message(name)});
      }
      const core = 'docProps/core.xml';
      expect(await see(core)).to.deep.equal([{feature: 'parts', count: 1, message: message(core)}]);
    });

    it('takes nothing that is wrong for damaged', async () => {
      // the first has no styles for its cells, and the others do not open
      const BAD = ['test-issue-771.xlsx', 'invalid-xml.xlsx', 'missing-bits.xlsx', 'huge.xlsx'];
      const folder = path.join(__dirname, '../integration/data');
      const files = fs.readdirSync(folder).filter(name => /\.xls[xm]$/.test(name) && !BAD.includes(name));
      for (const name of files) {
        const buffer = fs.readFileSync(path.join(folder, name));
        const {warnings} = await load(buffer);
        expect(warnings.filter(({feature}) => feature === 'parts'), name).to.deep.equal([]);
        expect((await stream(buffer)).warnings, name).to.deep.equal([]);
      }
    });
  });

  // -------------------------------------------------------------------------------------------

  const OPTIONS = {worksheets: 'emit', sharedStrings: 'cache', hyperlinks: 'cache', styles: 'cache', entries: 'emit'};
  const stream = async buffer => {
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), OPTIONS);
    const rows = [];
    for await (const ws of reader) for await (const row of ws) rows.push(row.values);
    return {rows, warnings: reader.warnings.filter(({feature}) => feature === 'parts').map(({message}) => message)};
  };

  describe('in a stream', () => {
    it('gives the rows that are there, and says what is not', async () => {
      const {rows} = await stream(await zipOf(plain));
      expect(rows.length).to.equal(3);
      const sheet = DAMAGES['is cut after a tag'](plain[SHEET]);
      const cut = await stream(await withPlain({[SHEET]: sheet}));
      expect(cut.rows.length).to.be.above(1);
      expect(cut.warnings).to.deep.equal([`${SHEET} ends too early, so the workbook may not have all of it`]);

      const second = rows.slice(2);
      const empty = await stream(await withPlain({[SHEET]: ''}));
      expect(empty).to.deep.equal({rows: second, warnings: [`${SHEET} is empty, so the workbook may not have all of it`]});
      const gone = await stream(await withPlain({[SHEET]: undefined}));
      expect(gone).to.deep.equal({rows: second, warnings: [`The sheet is not in the workbook, because ${SHEET} is missing`]});
    });

    it('says that the texts of the cells are not there', async () => {
      for (const damage of ['is missing', 'is empty', 'is cut after a tag']) {
        const {rows, warnings} = await stream(await withPlain({[STRINGS]: DAMAGES[damage](plain[STRINGS])}));
        expect(rows.length).to.equal(3);
        expect(warnings.join(), damage).to.contain(STRINGS);
      }
    });

    it('gives an error with the name of the part', async () => {
      for (const name of [SHEET, BOOK, BOOK_RELS, STRINGS, STYLES]) {
        const buffer = await withPlain({[name]: DAMAGES['is cut in a tag'](plain[name])});
        const error = await stream(buffer).then(() => undefined, e => e);
        expect(error && error.message, name).to.match(CLEAR);
        expect(error.part).to.equal(name);
      }
      const failureOf = async changes => stream(await withPlain(changes)).then(() => undefined, e => e);
      expect((await failureOf({[STYLES]: ''})).message).to.equal('The file is damaged: xl/styles.xml is empty');
      for (const damage of Object.keys(DAMAGES).filter(name => name !== 'is missing')) {
        const error = await failureOf({[BOOK]: DAMAGES[damage](plain[BOOK])});
        expect(error && error.part, damage).to.equal(BOOK);
      }
    });
  });

  // -------------------------------------------------------------------------------------------

  describe('broken at random', () => {
    const VALUES = ['', '-1', '99999999999', 'x', 'A1:XFD1048576', 'rId999', '__proto__', 'NaN'];
    // the same numbers each time
    const random = seed => limit => {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      return Math.floor((seed / 0x80000000) * limit);
    };
    const alter = (xml, next) => {
      const pick = pattern => {
        const found = [...xml.matchAll(pattern)];
        return found[next(found.length)] || {index: 0, 0: ''};
      };
      const put = ({index, 0: old}, content) => xml.slice(0, index) + content + xml.slice(index + old.length);
      const at = next(xml.length);
      switch (next(6)) {
        case 0:
          return undefined;
        case 1:
          return xml.slice(0, at);
        case 2:
          return xml.slice(0, at) + xml.slice(at + next(40));
        case 3:
          return put(pick(/="[^"]*"/g), `="${VALUES[next(VALUES.length)]}"`);
        case 4:
          return put(pick(/ [\w:]+="[^"]*"/g), '');
        default: {
          const tag = pick(/<(\w+:)?\w+[^>]*\/>/g);
          return put(tag, tag[0].repeat(next(3) * 2));
        }
      }
    };

    const fuzz = async (parts, seeds) => {
      const names = Object.keys(parts).filter(name => /\.(xml|rels|vml)$/.test(name));
      const found = {workbooks: 0, errors: 0, bad: []};
      for (const seed of seeds) {
        const next = random(seed * 7919);
        next(2);
        const name = names[next(names.length)];
        const buffer = await change(parts, {[name]: alter(text(parts[name]), next)});
        let step = 'load';
        try {
          const wb = await load(buffer);
          if (wb.warnings.some(({message}) => message.startsWith('What oxcel does not model'))) throw new Error('all is lost');
          step = 'write';
          await load(await wb.xlsx.writeBuffer());
          found.workbooks++;
        } catch (error) {
          if (step === 'load' && error.part && CLEAR.test(error.message) && !INTERNAL.test(error.message)) found.errors++;
          else found.bad.push(`${seed} ${name} ${step}: ${error.message}`);
        }
      }
      return found;
    };
    const range = (first, count) => Array.from({length: count}, (_, i) => first + i);

    it('100 files with everything give a workbook that can be written, or a clear error', async () => {
      const {workbooks, errors, bad} = await fuzz(all, range(1, 100));
      expect(bad).to.deep.equal([]);
      expect(workbooks).to.be.above(80);
      expect(errors).to.be.above(1);
    });

    it('200 usual files give a workbook that can be written, or a clear error', async () => {
      const {workbooks, errors, bad} = await fuzz(plain, range(1001, 200));
      expect(bad).to.deep.equal([]);
      expect(workbooks).to.be.above(100);
      expect(errors).to.be.above(20);
    });
  });
});
