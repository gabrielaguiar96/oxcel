// What an .xls has around its cells: comments, pictures, rules, filters, the page... and that it is
// in the .xlsx that comes out.
//
// The files in data/xls were made with XlsxWriter, and LibreOffice made an .xls of each. What
// LibreOffice does not write is here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');
const colCache = verquire('utils/col-cache');

const {u8, u16, u32, f64, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const read = name => load(fs.readFileSync(path.join(DATA, name)));

// the parts of a file as text
const partsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  await Promise.all(
    Object.keys(zip.files).map(async name => {
      parts[name] = await zip.files[name].async(/\.(xml|rels|vml)$/.test(name) ? 'string' : 'nodebuffer');
    })
  );
  return parts;
};
const find = (text, tag) => (text && (new RegExp(`<${tag}[ />](?:[^>]*/>|[^]*?</${tag}>|[^>]*>)`).exec(text) || [])[0]) || undefined;
const plain = value => JSON.parse(JSON.stringify(value));

// the .xls, the .xlsx that comes of it, that one read again, and the original
const roundTrip = async name => {
  const workbook = await read(`${name}.xls`);
  const bytes = await workbook.xlsx.writeBuffer();
  return {
    workbook,
    parts: await partsOf(bytes),
    saved: await load(bytes),
    original: await read(`${name}.xlsx`),
    originalParts: await partsOf(fs.readFileSync(path.join(DATA, `${name}.xlsx`))),
  };
};

const save = async (records, more) => {
  const workbook = await load(X.file(records, more));
  const parts = await partsOf(await workbook.xlsx.writeBuffer());
  return {workbook, sheet: workbook.worksheets[0], parts, xml: parts['xl/worksheets/sheet1.xml']};
};

const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);

describe('what an .xls has around its cells', () => {
  if (!engine || engine.name !== 'rust') return;

  describe('comments and pictures of LibreOffice', () => {
    let files;
    before(async () => {
      files = await roundTrip('objects');
    });

    it('there is nothing to warn about', () => {
      expect(files.workbook.warnings).to.deep.equal([]);
    });

    it('comments have their text, their author and their size', () => {
      const textOf = note => note.texts.map(({text}) => text).join('');
      [['B2', 'Ana'], ['D4', 'Zé'], ['F10', '']].forEach(([address, author]) => {
        const {note} = files.workbook.getWorksheet('Notes').getCell(address);
        const text = textOf(files.original.getWorksheet('Notes').getCell(address).note);
        expect(textOf(note)).to.equal(text);
        expect(note.author || '').to.equal(author);
        expect(textOf(files.saved.getWorksheet('Notes').getCell(address).note)).to.equal(text);
      });
      const {size} = files.workbook.getWorksheet('Notes').getCell('D4').note;
      const {size: small} = files.workbook.getWorksheet('Notes').getCell('B2').note;
      expect(size.width / small.width).to.be.closeTo(3, 0.1);
      expect(size.height / small.height).to.be.closeTo(2, 0.1);
      expect(files.workbook.getWorksheet('Notes').getCell('D4').note.visible).to.equal(true);
    });

    it('pictures have their bytes and their place', () => {
      const look = workbook =>
        workbook
          .getWorksheet('Pictures')
          .getImages()
          .map(({imageId, range: {tl, br}}) => ({
            from: [tl.nativeCol, tl.nativeRow],
            to: [br.nativeCol, br.nativeRow],
            data: Buffer.from(workbook.getImage(imageId).buffer).toString('hex'),
          }));
      const expected = look(files.original);
      expect(expected).to.have.length(4);
      expect(look(files.workbook).map(({from, data}) => [from, data])).to.deep.equal(expected.map(({from, data}) => [from, data]));
      expect(look(files.saved)).to.deep.equal(look(files.workbook));
      // the same picture is there once
      expect(files.workbook.model.media).to.have.length(3);
      expect(files.workbook.getWorksheet('Pictures').getImages()[2].range.hyperlinks.hyperlink).to.equal('https://example.com/x');
    });
  });

  describe('rules of LibreOffice', () => {
    let files;
    before(async () => {
      files = await roundTrip('rules');
    });

    it('all the data validations are those of the original', () => {
      const rulesOf = workbook => {
        const {model} = workbook.getWorksheet('DV').dataValidations;
        const rules = {};
        Object.keys(model).forEach(range => {
          const {type, operator = 'between', formulae = [], errorStyle = 'stop', ...rule} = plain(model[range]);
          const values = formulae.map(value => (/^\d{4}-/.test(value) ? value : String(value).replace(/^=/, '')));
          const {top, left, bottom, right} = colCache.decode(range.includes(':') ? range : `${range}:${range}`);
          for (let row = top; row <= bottom; row++) {
            for (let col = left; col <= right; col++) {
              rules[colCache.encodeAddress(row, col)] = {type, operator, values, errorStyle, prompt: rule.prompt, error: rule.error};
            }
          }
        });
        return rules;
      };
      const expected = rulesOf(files.original);
      expect(Object.keys(expected).length).to.be.above(10);
      expect(rulesOf(files.workbook)).to.deep.equal(expected);
      expect(rulesOf(files.saved)).to.deep.equal(expected);
    });

    it('conditional formats have their formulas and looks', () => {
      const rulesOf = (workbook, ref) => {
        const {rules} = workbook.getWorksheet('CF').conditionalFormattings.find(({ref: own}) => own === ref);
        return rules.map(({type, operator, formulae, style}) => ({type, operator, formulae: formulae.map(String), style: plain(style)}));
      };
      ['A1:A10', 'B1:B10'].forEach(ref => {
        const [one, two, three] = [files.workbook, files.saved, files.original].map(workbook => rulesOf(workbook, ref));
        expect(one.map(({type, operator, formulae}) => [type, operator, formulae])).to.deep.equal(
          three.map(({type, operator, formulae}) => [type, operator, formulae])
        );
        expect(two).to.deep.equal(one);
        expect(one[0].style.font.bold).to.equal(true);
        expect(one[0].style.font.color).to.deep.equal({argb: 'FF9C0006'});
        expect(one[0].style.fill.bgColor).to.deep.equal({argb: 'FFFFC7CE'});
      });
    });
  });

  describe('filters and the page of LibreOffice', () => {
    let files;
    before(async () => {
      files = await roundTrip('page');
    });

    it('there is nothing to warn about', () => {
      expect(files.workbook.warnings).to.deep.equal([]);
    });

    it('breaks, titles, headers and the area to print', () => {
      const look = workbook => {
        const {rowBreaks, headerFooter, pageSetup} = workbook.getWorksheet('Print');
        const {printArea, printTitlesRow, printTitlesColumn, orientation, paperSize, fitToHeight, horizontalCentered} = pageSetup;
        const {margins, showRowColHeaders} = pageSetup;
        return {
          rows: rowBreaks.map(({id}) => id),
          header: headerFooter.oddHeader,
          setup: {printArea, printTitlesRow, printTitlesColumn, orientation, paperSize, fitToHeight, horizontalCentered},
          margins,
          showRowColHeaders,
        };
      };
      const expected = look(files.original);
      expect(expected.rows).to.deep.equal([5, 9]);
      expect(look(files.workbook)).to.deep.equal(expected);
      expect(look(files.saved)).to.deep.equal(expected);
    });

    it('title, author and the properties of the user', () => {
      ['title', 'subject', 'creator', 'keywords', 'description'].forEach(name => {
        expect(files.workbook[name]).to.equal(files.original[name]);
        expect(files.saved[name]).to.equal(files.original[name]);
      });
    });
  });
});
