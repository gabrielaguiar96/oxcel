// Notes of cells: where their parts are in a file, and what of them is read and written.
const {check} = require('./package');
const {load, patchFile, streamed} = require('./patch-file');

const ExcelJS = verquire('exceljs');
const {noteOf} = verquire('xls/drawing');

const SHEET_RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const COMMENTS = 'xl/comments1.xml';
const VML = 'xl/drawings/vmlDrawing1.vml';

const write = async wb => check(await wb.xlsx.writeBuffer());

const margins = inset => ({insetmode: 'custom', inset: [inset, inset, inset, inset]});

// a file with a table, a link, and two notes of which each has margins of its own
const file = async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 1;
  ws.getCell('B9').value = 2;
  ws.getCell('A1').note = {texts: [{text: 'one'}, {text: '!'}], margins: margins(0.1)};
  ws.getCell('B9').note = {texts: [{text: 'two'}, {text: '!'}], margins: margins(0.2)};
  ws.getCell('A3').value = {text: 'link', hyperlink: 'https://example.com'};
  ws.addTable({name: 'T', ref: 'D1', columns: [{name: 'x'}], rows: [[1]]});
  return wb.xlsx.writeBuffer();
};

const partsOf = async buffer => (await check(buffer)).text;

describe('the parts of a note', () => {
  it('can be anywhere in the file', async () => {
    const buffer = await file();
    const text = await partsOf(buffer);
    const move = (comments, vml, table, order = xml => xml) =>
      patchFile(buffer, {
        [COMMENTS]: null,
        [VML]: null,
        'xl/tables/table1.xml': null,
        [comments.replace(/^\//, '')]: text(COMMENTS),
        [vml.replace(/^\//, '')]: text(VML),
        [table.replace(/^\//, '')]: text('xl/tables/table1.xml'),
        [SHEET_RELS]: xml =>
          order(xml.replace('../comments1.xml', comments).replace('../drawings/vmlDrawing1.vml', vml).replace('../tables/table1.xml', table)),
      });
    const reverse = xml => {
      const all = xml.match(/<Relationship [^>]*>/g);
      return xml.replace(all.join(''), all.reverse().join(''));
    };
    const files = [
      // openpyxl
      await move('/xl/comments/comment1.xml', '/xl/drawings/commentsDrawing1.vml', '/xl/tables/table1.xml'),
      await move('/xl/comments1.xml', '/xl/drawings/vmlDrawing1.vml', '/xl/tables/my-table.xml'),
      await move('/xl/worksheets/notes.xml', '/a/b.vml', '/t.xml', reverse),
    ];
    for (const moved of files) {
      const wb = await load(moved);
      const ws = wb.worksheets[0];
      expect(ws.getCell('A1').note.texts).to.deep.equal([{text: 'one'}, {text: '!'}]);
      expect(ws.getCell('A1').note.margins).to.deep.equal(margins(0.1));
      expect(ws.getCell('B9').note.margins).to.deep.equal(margins(0.2));
      expect(Object.keys(ws.tables)).to.deep.equal(['T']);
      expect((await write(wb)).text(COMMENTS)).to.equal(text(COMMENTS));
    }
  });

  it('can be missing', async () => {
    const buffer = await file();
    const read = async changes => {
      const wb = await load(await patchFile(buffer, changes));
      await write(wb);
      return wb.worksheets[0];
    };
    expect((await read({[COMMENTS]: null})).getCell('A1').note).to.equal(undefined);
    expect((await read({[VML]: null})).getCell('A1').note.texts).to.have.length(2);
    expect((await read({[COMMENTS]: '<comments/>'})).getCell('A1').note).to.equal(undefined);
    expect((await read({[VML]: '<xml/>'})).getCell('A1').note.texts).to.have.length(2);
    expect((await read({'xl/tables/table1.xml': null})).tables).to.deep.equal({});
    const none = await read({[SHEET_RELS]: null});
    expect(none.getCell('A1').note).to.equal(undefined);
    expect(none.tables).to.deep.equal({});
    const odd = await read({[SHEET_RELS]: xml => xml.replace('../comments1.xml', 'constructor').replace('../tables/table1.xml', '__proto__')});
    expect(odd.getCell('A1').note).to.equal(undefined);
    expect(odd.tables).to.deep.equal({});
  });

  it('can have the shapes in another order, or shapes of something else', async () => {
    const buffer = await patchFile(await file(), {
      [VML]: xml => {
        const [one, two] = xml.match(/<v:shape .*?<\/v:shape>/g);
        const logo = '<v:shape id="LH"><v:imagedata/></v:shape>';
        return xml.replace(one + two, logo + two + one);
      },
    });
    const ws = (await load(buffer)).worksheets[0];
    expect(ws.getCell('A1').note.margins).to.deep.equal(margins(0.1));
    expect(ws.getCell('B9').note.margins).to.deep.equal(margins(0.2));
  });
});

it('reads the note of a cell that is not in the file', async () => {
  const buffer = await patchFile(await file(), {
    'xl/worksheets/sheet1.xml': xml => xml.replace(/<row r="9".*?<\/row>/, ''),
    [COMMENTS]: xml => {
      const [note] = xml.match(/<comment .*?<\/comment>/);
      const at = ref => note.replace('ref="A1"', `ref="${ref}"`);
      return xml.replace('</commentList>', `${['B1', 'C40', 'A0', 'A1048577', 'ZZZ1', '', 'A1:B2'].map(at).join('')}</commentList>`);
    },
  });
  const wb = await load(buffer);
  await write(wb);
  const again = await load(await wb.xlsx.writeBuffer());
  [wb, again].forEach(({worksheets: [ws]}) => {
    const notes = [];
    ws.eachRow({includeEmpty: true}, row => row.eachCell({includeEmpty: true}, cell => cell.note && notes.push(cell.address)));
    expect(notes).to.deep.equal(['A1', 'B1', 'B9', 'C40']);
    expect(ws.getCell('B9').value).to.equal(null);
    expect(ws.getCell('B9').note.texts[0].text).to.equal('two');
  });
});

it('reads the note of a cell that has nothing else', async () => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('S').getCell('C3').note = 'on nothing';
  const ws = (await load(await write(wb).then(() => wb.xlsx.writeBuffer()))).worksheets[0];
  expect(ws.getCell('C3').note).to.equal('on nothing');
});

it('reads the text of a note that has no parts', async () => {
  const buffer = await patchFile(await file(), {
    [COMMENTS]: xml =>
      xml
        .replace(/<text>.*?<\/text>/, '<text><t xml:space="preserve"> a &amp;\nb</t></text>')
        .replace(/<text><r>.*?<\/text>/, '<text><r><t>x</t></r><rPh sb="0" eb="1"><t>no</t></rPh></text>'),
  });
  const ws = (await load(buffer)).worksheets[0];
  expect(ws.getCell('A1').note).to.equal(' a &\nb');
  expect(ws.getCell('B9').note).to.equal('x');
});

describe('the size of a note', () => {
  // [anchor, width in pt, height in pt] of each note
  const sizes = ({text}) =>
    [...text(VML).matchAll(/width:([\d.]+)pt;height:([\d.]+)pt.*?<x:Anchor>(.*?)<\/x:Anchor>/g)].map(([, width, height, anchor]) => [
      anchor,
      +width,
      +height,
    ]);
  const SMALL = 'a, b';

  it('is what the user says, in pixels', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(4).width = 20.7109375;
    ws.getRow(5).height = 75;
    const note = size => ({texts: [{text: SMALL}], size});
    ws.getCell('B3').note = SMALL;
    ws.getCell('B4').note = note({width: 300, height: 200});
    ws.getCell('XFD9').note = note({width: 128, height: 20});
    ws.getCell('A1048576').note = note({width: 64});
    const written = await write(wb);
    expect(sizes(written)).to.deep.equal([
      ['2, 6, 1, 14, 4, 2, 5, 16', 97.8, 59.1],
      // from 6 in C: 58, 145 in D, 64 in E and 33. From 14 in 3: 6, 20, 100, 60 and 14
      ['2, 6, 2, 14, 5, 33, 8, 14', 225, 150],
      ['16382, 0, 7, 14, 16383, 64, 8, 14', 96, 15],
      ['1, 6, 1048571, 18, 2, 6, 1048575, 20', 48, 61.5],
    ]);
    const again = await load(await wb.xlsx.writeBuffer());
    // a note that is only text is a string, and it still has its size
    expect(again.worksheets[0].getCell('B4').note).to.equal(SMALL);
    expect(sizes(await write(again))).to.deep.equal(sizes(written));
  });

  it('is there after load when the note is more than text', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    const texts = [{text: 'a'}, {text: 'b'}];
    ws.getCell('A1').note = {texts, size: {width: 300, height: 200}};
    ws.getCell('A2').note = {texts};
    const sheet = (await load(await wb.xlsx.writeBuffer())).worksheets[0];
    expect(sheet.getCell('A1').note.size).to.deep.equal({width: 300, height: 200});
    expect(sheet.getCell('A2').note).not.to.have.property('size');
  });

  it('is there in a streaming writer', async () => {
    const buffer = await streamed(wb => {
      const ws = wb.addWorksheet('S');
      for (let i = 1; i < 20; i++) ws.addRow([i]).commit();
      const row = ws.addRow([1]);
      row.height = 75;
      row.getCell(1).note = {texts: [{text: SMALL}], size: {width: 128, height: 100}};
      row.commit();
    });
    expect(sizes(await check(buffer))).to.deep.equal([['1, 6, 18, 14, 3, 6, 19, 94', 96, 75]]);
  });

  it('of an .xls is only there when it can be written', async () => {
    const sizeOf = size => {
      const grid = {rangeOf: () => ({editAs: 'twoCell'}), sizeOf: () => size};
      return noteOf([0, 0, 0, 1], {text: 'x', anchor: Array(9).fill(0)}, grid, {}).size;
    };
    expect(sizeOf({width: 100, height: 50})).to.deep.equal({width: 100, height: 50});
    // over hidden rows, or in a file that is broken
    [{width: 100, height: 0}, {width: 0, height: 50}, {width: 1e6, height: 50}, {width: NaN, height: 50}].forEach(size =>
      expect(sizeOf(size)).to.equal(undefined)
    );
  });

  it('has to be a number', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    for (const size of [{width: 'a'}, {height: -1}, {width: NaN}, {width: Infinity}]) {
      ws.getCell('A1').note = {texts: [{text: SMALL}], size};
      let message;
      // eslint-disable-next-line no-loop-func
      await wb.xlsx.writeBuffer().catch(error => ({message} = error));
      expect(message).to.equal('The width and the height of the note of A1 must be numbers of pixels above 0');
    }
  });
});

describe('the author of a note', () => {
  const authors = ({text}) => {
    const all = [...text(COMMENTS).matchAll(/<author>(.*?)<\/author>/g)].map(([, name]) => name);
    return [all, [...text(COMMENTS).matchAll(/authorId="(\d+)"/g)].map(([, id]) => all[id])];
  };
  const fill = ws => {
    const texts = [{text: 'a'}, {text: 'b'}];
    [1, 2, 3, 4].forEach(n => ws.addRow([n]));
    ws.getCell('A1').note = 'x';
    ws.getCell('A2').note = {texts, author: 'Ana & Bia'};
    ws.getCell('A3').note = {texts: [{text: 'y'}], author: 'Rui'};
    ws.getCell('A4').note = {texts, author: 'Ana & Bia'};
  };
  const EXPECTED = [['Author', 'Ana &amp; Bia', 'Rui'], ['Author', 'Ana &amp; Bia', 'Rui', 'Ana &amp; Bia']];

  it('is there after load and write', async () => {
    const wb = new ExcelJS.Workbook();
    fill(wb.addWorksheet('S'));
    expect(authors(await write(wb))).to.deep.equal(EXPECTED);
    const again = await load(await wb.xlsx.writeBuffer());
    const ws = again.worksheets[0];
    expect(ws.getCell('A1').note).to.equal('x');
    expect(ws.getCell('A2').note.author).to.equal('Ana & Bia');
    expect(ws.getCell('A3').note).to.equal('y');
    expect(authors(await write(again))).to.deep.equal(EXPECTED);
  });

  it('is there in a streaming writer', async () => {
    const buffer = await streamed(wb => {
      const ws = wb.addWorksheet('S');
      fill(ws);
      ws.commit();
    });
    expect(authors(await check(buffer))).to.deep.equal(EXPECTED);
  });

  it('can be missing in a file', async () => {
    const buffer = await patchFile(await file(), {
      [COMMENTS]: xml => xml.replace(/<authors>.*<\/authors>/, '<authors><author/><author>Z</author></authors>').replace('authorId="0"', 'authorId="7"'),
    });
    const again = await load(buffer);
    expect(again.worksheets[0].getCell('A1').note).not.to.have.property('author');
    expect(again.worksheets[0].getCell('B9').note).not.to.have.property('author');
    expect(authors(await write(again))).to.deep.equal([['Author'], ['Author', 'Author']]);
  });
});

it('a streaming writer writes the note of a cell that has nothing else', async () => {
  const buffer = await streamed(wb => {
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').note = 'x';
    ws.getRow(2).commit();
    ws.getCell('A3').value = 1;
    ws.getCell('C3').note = 'y';
    ws.commit();
  });
  await check(buffer);
  const ws = (await load(buffer)).worksheets[0];
  expect([ws.getCell('B2').note, ws.getCell('C3').note]).to.deep.equal(['x', 'y']);
});

describe('the shapes of a sheet that are not notes', () => {
  const HEADER_VML = 'xl/drawings/vmlDrawing2.vml';
  const HEAD =
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">';
  const logo = '<v:shape id="LH" type="#_x0000_t75" style="position:absolute;width:15pt;height:15pt"><v:imagedata o:title="r"/></v:shape>';
  const box =
    '<v:shape id="_x0000_s1099" type="#_x0000_t201" style="width:33pt;height:33pt"><x:ClientData ObjectType="Checkbox"><x:Anchor>1, 1, 1, 1, 2, 2, 2, 2</x:Anchor><x:Locked>False</x:Locked></x:ClientData></v:shape>';
  const rel =
    '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing2.vml"/>';
  const withoutCells = xml => xml.replace(/<x:(Row|Column)>\d+<\/x:\1>/g, '');

  // as XlsxWriter does it, with the rel of the header first or last
  const withHeader = async (change, isFirst) =>
    patchFile(await file(), {
      [VML]: change,
      [HEADER_VML]: `${HEAD}${logo}${logo}</xml>`,
      [SHEET_RELS]: xml =>
        isFirst ? xml.replace('<Relationship ', `${rel}<Relationship `) : xml.replace('</Relationships>', `${rel}</Relationships>`),
      'xl/worksheets/sheet1.xml': xml => xml.replace(/(<legacyDrawing [^>]*>)/, '$1<legacyDrawingHF r:id="rId77"/>'),
    });

  it('do not change the notes, as a picture in the header', async () => {
    const before = await partsOf(await file());
    for (const change of [xml => xml, withoutCells]) {
      for (const isFirst of [false, true]) {
        const wb = await load(await withHeader(change, isFirst));
        const {note} = wb.worksheets[0].getCell('A1');
        expect(note.margins).to.deep.equal(margins(0.1));
        expect(note).not.to.have.property('size');
        expect((await write(wb)).text(VML)).to.equal(before(VML));
      }
    }
  });

  it('are not looked for when the sheet has only one drawing, whatever the prefix of its id is', async () => {
    const buffer = await patchFile(await file(), {
      'xl/worksheets/sheet1.xml': xml => xml.replace(/<legacyDrawing r:id/, '<legacyDrawing xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" rel:id'),
    });
    expect((await load(buffer)).worksheets[0].getCell('A1').note.margins).to.deep.equal(margins(0.1));
  });

  it('do not change the notes, as a control', async () => {
    const before = await partsOf(await file());
    for (const change of [xml => xml, withoutCells]) {
      const buffer = await patchFile(await file(), {[VML]: xml => change(xml).replace('<v:shape ', `${box}<v:shape `)});
      const notesOf = xml => xml.split('<v:shape ').filter(shape => shape.includes('ObjectType="Note"')).map(shape => shape.replace(/<\/xml>$/, ''));
      const written = (await write(await load(buffer))).text(VML);
      expect(notesOf(written)).to.deep.equal(notesOf(before(VML)));
      // and the control is still there
      expect(written).to.include(' id="_x0000_s1099"').and.to.include('ObjectType="Checkbox"');
    }
  });
});

it('a note whose parts are null gets the usual ones', async () => {
  const texts = [{text: 'a'}, {text: 'b'}];
  const vmlOf = async note => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').note = note;
    const fromStream = await streamed(stream => {
      stream.addWorksheet('S').getCell('A1').note = note;
    });
    return [(await write(wb)).text(VML), (await check(fromStream)).text(VML)];
  };
  const usual = await vmlOf({texts});
  expect(await vmlOf({texts, protection: null, margins: null, editAs: null})).to.deep.equal(usual);
  expect(await vmlOf({texts, protection: {locked: null}, margins: {inset: null}})).to.deep.equal(usual);
});

describe('the margins of a note', () => {
  // `inset` as in the file => what is read, and what is written
  const read = async inset => {
    const attribute = inset === undefined ? '' : ` inset="${inset}"`;
    const wb = await load(await patchFile(await file(), {[VML]: xml => xml.replace(/ inset="[^"]*"/, attribute)}));
    return [wb.worksheets[0].getCell('A1').note.margins.inset, (await write(wb)).text(VML).match(/ inset="([^"]*)"/)[1]];
  };

  it('can be missing in a file', async () => {
    const usual = '1.3mm,1.3mm,2.5mm,2.5mm';
    expect(await read()).to.deep.equal([undefined, usual]);
    expect(await read('')).to.deep.equal([undefined, usual]);
    expect(await read('x,y')).to.deep.equal([undefined, usual]);
    // what the format says for the ones that are not there
    expect(await read('1mm')).to.deep.equal([[0.1, 0.127, 0.254, 0.127], '1mm,1.27mm,2.54mm,1.27mm']);
    expect(await read(',,3mm,')).to.deep.equal([[0.254, 0.127, 0.3, 0.127], '2.54mm,1.27mm,3mm,1.27mm']);
  });

  it('can have any unit', async () => {
    expect(await read('.1in,7.2pt,1cm,0')).to.deep.equal([[0.254, 0.254, 1, 0], '2.54mm,2.54mm,10mm,0mm']);
    expect(await read('1.3mm,0.7mm,2.5mm,2.5mm')).to.deep.equal([[0.13, 0.07, 0.25, 0.25], '1.3mm,0.7mm,2.5mm,2.5mm']);
  });

  it('are numbers in the file, whatever the user gives', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').note = {texts: [{text: 'a'}, {text: 'b'}], margins: {inset: [NaN, undefined, 'x', 0.3]}};
    expect((await write(wb)).text(VML)).to.include(' inset="1.3mm,1.3mm,2.5mm,3mm"');
  });
});

describe('a note that is only text', () => {
  const REST = {margins: margins(0.4), protection: {locked: 'False', lockText: 'False'}, editAs: 'oneCells'};

  it('keeps its margins, its lock and where it goes with the cells', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').note = {texts: [{text: 'one'}], ...REST};
    ws.getCell('B2').note = {texts: [{text: 'two'}]};
    const vml = (await write(wb)).text(VML);
    expect(vml).to.include('inset="4mm,4mm,4mm,4mm"');
    expect(vml).to.include('<x:Locked>False</x:Locked>');

    const again = await load(await wb.xlsx.writeBuffer());
    const [sheet] = again.worksheets;
    expect(['A1', 'B2'].map(address => sheet.getCell(address).note)).to.deep.equal(['one', 'two']);
    expect((await write(again)).text(VML)).to.equal(vml);

    const other = new ExcelJS.Workbook();
    other.addWorksheet('S').model = sheet.model;
    expect((await write(other)).text(VML)).to.equal(vml);

    // a new note has nothing of the old one
    sheet.getCell('A1').note = 'new';
    expect((await write(again)).text(VML)).not.to.include('4mm');
  });

  it('does not get the lock of the note before it', async () => {
    const texts = [{text: 'a'}, {text: 'b'}];
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').note = {texts, ...REST};
    ws.getCell('B2').note = {texts};
    const buffer = await patchFile(await wb.xlsx.writeBuffer(), {
      [VML]: xml => xml.replace(/<x:(Locked|LockText)>True<\/x:\1>/g, ''),
    });
    const [sheet] = (await load(buffer)).worksheets;
    expect(sheet.getCell('A1').note.protection).to.deep.equal(REST.protection);
    expect(Object.values(sheet.getCell('B2').note.protection).filter(Boolean)).to.deep.equal([]);
  });
});

describe('a note that is always visible', () => {
  const shapesOf = xml => xml.match(/<v:shape [^]*?<\/v:shape>/g).map(shape => [/visibility:(\w+)/.exec(shape)[1], shape.includes('<x:Visible/>')]);

  it('stays so, and the others stay hidden', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').note = {texts: [{text: 'only text'}], visible: true};
    ws.getCell('A2').note = {texts: [{text: 'a'}, {text: 'b'}], visible: true};
    ws.getCell('A3').note = 'hidden';
    ws.getCell('A4').note = {texts: [{text: 'a'}, {text: 'b'}], visible: false};
    const expected = [['visible', true], ['visible', true], ['hidden', false], ['hidden', false]];
    const first = await write(wb);
    expect(shapesOf(first.text(VML))).to.deep.equal(expected);
    const again = await load(await wb.xlsx.writeBuffer());
    expect(again.worksheets[0].getCell('A2').note.visible).to.equal(true);
    expect(again.worksheets[0].getCell('A4').note).not.to.have.property('visible');
    expect(shapesOf((await write(again)).text(VML))).to.deep.equal(expected);
  });

  it('can say it as other programs do', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').note = {texts: [{text: 'a'}, {text: 'b'}], visible: true};
    const read = async text => {
      const file_ = await patchFile(await wb.xlsx.writeBuffer(), {[VML]: xml => xml.replace('<x:Visible/>', text)});
      return !!(await load(file_)).worksheets[0].getCell('A1').note.visible;
    };
    expect(await read('<x:Visible></x:Visible>')).to.equal(true);
    expect(await read('<x:Visible>True</x:Visible>')).to.equal(true);
    expect(await read('<x:Visible>False</x:Visible>')).to.equal(false);
    expect(await read('')).to.equal(false);
  });
});
