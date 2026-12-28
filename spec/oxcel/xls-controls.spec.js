// The form controls of an .xls, like buttons and lists, and that they are in the .xlsx that comes out.
//
// LibreOffice made controls.xls from controls.xlsx. What it does not write is here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;
const read = name => fs.readFileSync(path.join(__dirname, 'data/xls', name));

// the attributes of all the elements with this name, and what is in them
const all = (xml, name) => {
  const found = [];
  const open = [];
  const parser = new SaxesParser({xmlns: false});
  parser.on('error', error => {
    throw error;
  });
  parser.on('opentag', node => {
    const one = {...node.attributes, inside: {}, text: ''};
    if (node.name === name) found.push(one);
    if (open.length) {
      const {inside} = open[open.length - 1];
      (inside[node.name] = inside[node.name] || []).push(one);
    }
    open.push(one);
  });
  parser.on('text', text => open.length && (open[open.length - 1].text += text));
  parser.on('closetag', () => open.pop());
  parser.write(xml).close();
  return found;
};

// Each control of the first sheet by its name, from its four places
const controlsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const textOf = async pattern => {
    const name = Object.keys(zip.files).find(one => pattern.test(one));
    return name ? zip.files[name].async('string') : '<none/>';
  };
  const sheet = await textOf(/worksheets\/sheet1\.xml$/);
  const rels = all(await textOf(/worksheets\/_rels\/sheet1\.xml\.rels$/), 'Relationship');
  const shapes = all(await textOf(/\.vml$/), 'v:shape');
  const drawing = await textOf(/drawings\/drawing1\.xml$/);
  const types = await textOf(/Content_Types/);
  const controls = {};
  for (const {name, shapeId, 'r:id': id, inside} of all(sheet, 'control')) {
    const {Target, Type} = rels.find(({Id}) => Id === id);
    expect(Type).to.match(/relationships\/ctrlProp$/);
    const file = Target.replace(/^(\.\.|\/xl)/, 'xl');
    expect(types).to.include(`PartName="/${file}" ContentType="application/vnd.ms-excel.controlproperties+xml"`);
    // eslint-disable-next-line no-await-in-loop
    const xml = await zip.files[file].async('string');
    const [{xmlns, inside: more, text, ...does}] = all(xml, 'formControlPr');
    const [about] = inside.controlPr;
    const [place] = about.inside.anchor;
    const corner = ({inside: {'xdr:col': [col], 'xdr:row': [row]}}) => [col, row].map(one => Number(one.text));
    const shape = shapes.find(one => one.id === `_x0000_s${shapeId}`);
    const vml = shape.inside['x:ClientData'][0];
    controls[name] = {
      does,
      items: more.itemLst && more.itemLst[0].inside.item.map(({val}) => val),
      about,
      place: [...corner(place.inside.from[0]), ...corner(place.inside.to[0])],
      moves: [place.moveWithCells, place.sizeWithCells],
      shape,
      vml,
      saysOf: key => vml.inside[`x:${key}`] && vml.inside[`x:${key}`].map(one => one.text.trim()).join(),
      isInDrawing: drawing.includes(`<a14:compatExt spid="_x0000_s${shapeId}"/>`),
      id: shapeId,
    };
  }
  return {controls, zip, sheet, drawing, shapes, list: Object.values(controls)};
};

const open = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const save = async (shapes, more) => {
  const workbook = await open(X.file([X.drawing(shapes)], more));
  return {workbook, warnings: warningsOf(workbook), ...(await controlsOf(await workbook.xlsx.writeBuffer()))};
};

const anchor = [2, 1, 512, 2, 128, 3, 0, 6, 0];
const wide = text => Buffer.from(`${text}\0`, 'utf16le');
const part = (kind, ...data) => {
  const bytes = cat(...data);
  return cat(u16(kind, bytes.length), bytes);
};
// a formula has its size, four bytes for nothing and its tokens, and an even number of bytes
const formula = (...tokens) => cat(u16(tokens.length), u32(0), u8(...tokens), u8(...(tokens.length % 2 ? [0] : [])));
const A5 = formula(0x24, 4, 0, 0, 0);
const scroll = (...numbers) => part(0x0c, u32(0), u16(...numbers));
const controlOf = (kind, id, more = [], rest = {}) => {
  const {flags, ...shape} = rest;
  return {type: 201, anchor, object: X.object(kind, id, {more, flags}), ...shape};
};
// the last part of a list: [items it has, the one that is selected, flags], and what comes after that
const listOf = (range, numbers, ...more) =>
  cat(u16(0x13, 0x1fee), range ? cat(u16(range.length), range) : u16(0), u16(...numbers, 0), ...more);
const itemOf = text => cat(u16(text.length), u8(0), Buffer.from(text, 'latin1'));

(engine && engine.name === 'rust' ? describe : describe.skip)('the form controls of an .xls', () => {
  describe('from an .xlsx, by LibreOffice', () => {
    let original;
    let after;
    let workbook;
    before(async () => {
      original = await controlsOf(read('controls.xlsx'));
      workbook = await open(read('controls.xls'));
      after = await controlsOf(await workbook.xlsx.writeBuffer());
    });

    it('are all there, without a warning', () => {
      expect(workbook.warnings).to.deep.equal([]);
      expect(original.list).to.have.length(11);
      expect(after.list.map(({does}) => does.objectType)).to.deep.equal(original.list.map(({does}) => does.objectType));
      after.list.forEach(({isInDrawing}) => expect(isInDrawing).to.equal(true));
    });

    it('do the same', () => {
      // LibreOffice does not write the third state of a box, what the cell of a list or of a bar has now,
      // and that the text has a lock. It has a width of its own for the bars, and a spinner that lies
      const known = ({checked, sel, val, dx, horiz, lockText, ...does}) => ({
        ...does,
        ...(checked && {checked: 'Checked'}),
        ...(does.objectType === 'Scroll' && {horiz}),
      });
      expect(after.list.map(({does}) => known(does))).to.deep.equal(original.list.map(({does}) => known(does)));
    });

    it('say it again in VML', () => {
      const linked = {Button: undefined, CheckBox: '$A$1', Radio: '$A$2', List: '$A$3', Drop: '$A$4', Scroll: '$A$5', Spin: '$A$6'};
      Object.entries(linked).forEach(([type, cell]) => {
        const {does, saysOf} = after.list.find(one => one.does.objectType === type);
        expect(does.fmlaLink).to.equal(cell);
        expect(saysOf('FmlaLink')).to.equal(cell);
        expect(saysOf('FmlaRange')).to.equal(does.fmlaRange);
      });
      const {saysOf} = after.list.find(one => one.does.objectType === 'Drop');
      expect([saysOf('DropStyle'), saysOf('DropLines')]).to.deep.equal(['Combo', '5']);
    });

    it('are in the same cells, with the same text', () => {
      const textOf = ({shape}) => {
        const words = ({text, inside}) => text + Object.values(inside).flat().map(words).join('');
        return (shape.inside['v:textbox'] || []).map(words).join('').trim();
      };
      after.list.forEach((control, i) => {
        control.place.forEach((cell, j) => expect(Math.abs(cell - original.list[i].place[j])).to.be.at.most(1));
        expect(textOf(control)).to.equal(textOf(original.list[i]));
      });
      expect(after.list.map(textOf)).to.include.members(['Press me', 'Agreed', 'Just a label']);
    });

    it('stay when the .xlsx is opened and saved, and their cells follow new rows and a new name', async () => {
      const again = await open(await workbook.xlsx.writeBuffer());
      again.worksheets[0].spliceRows(1, 0, [], []);
      again.worksheets[1].name = 'New name';
      const moved = await controlsOf(await again.xlsx.writeBuffer());
      expect(moved.list).to.have.length(11);
      moved.list.forEach(({place, does}, i) => {
        const {place: same, does: old} = after.list[i];
        // LibreOffice says that they do not move
        expect(place).to.deep.equal(same);
        const isOther = /^Other!/.test(old.fmlaLink);
        const down = text => text && text.replace(/\$(\d+)/g, (_all, row) => `$${Number(row) + 2}`);
        expect(does.fmlaLink).to.equal(isOther ? old.fmlaLink.replace('Other', '\'New name\'') : down(old.fmlaLink));
        expect(does.fmlaRange).to.equal(down(old.fmlaRange));
      });
    });
  });

  describe('that LibreOffice does not write', () => {
    it('a button with a macro, that the user may not use', async () => {
      const names = [record(0x18, u16(0x0e), u8(0, 3), u16(0, 0, 0), u8(0, 0, 0, 0), X.characters('Run'))];
      const button = controlOf(7, 1, [part(4, formula(0x23, 1, 0, 0, 0))], {
        flags: 0x80,
        props: [[385, 0x8000043], [896, wide('Go & "see"')], [897, wide('For the blind')]],
        text: X.boxText('Go & <see>', [[0, 0], [10, 0]], 0x24),
      });
      const {controls, warnings, drawing} = await save([button], {globals: [X.font('Arial'), X.xf()], after: names});
      expect(warnings.filter(([name]) => name === 'controlParts')).to.deep.equal([]);
      const {does, about, shape, saysOf} = controls['Go & "see"'];
      expect(does).to.deep.equal({objectType: 'Button'});
      expect(about).to.include({macro: '[0]!Run', locked: '0', print: '0', disabled: '1', autoFill: '0', autoLine: '0', altText: 'For the blind'});
      expect(shape).to.include({'o:button': 't', fillcolor: 'buttonFace [67]', alt: 'For the blind'});
      expect(saysOf('FmlaMacro')).to.equal('[0]!Run');
      expect(['Locked', 'PrintObject', 'LockText'].map(saysOf)).to.deep.equal(['False', 'False', 'False']);
      expect(saysOf('TextHAlign')).to.equal('Center');
      // the one in the drawing does nothing itself
      expect(drawing).to.include('<xdr:sp macro="" textlink="">').and.to.include('<a:t>Go &amp; &lt;see&gt;</a:t>');
    });

    it('boxes and option buttons, with their groups', async () => {
      const {list, warnings} = await save([
        controlOf(11, 1, [part(0x12, u16(2, 0, 0, 1)), part(0x14, A5)]),
        controlOf(12, 2, [part(0x12, u16(1, 0, 0, 0)), part(0x14, A5), part(0x11, u16(3, 1))]),
        controlOf(12, 3, [part(0x12, u16(0, 0, 0, 0)), part(0x11, u16(2, 0))]),
        controlOf(19, 4, [part(0x0f, u16(0, 0, 1))]),
      ]);
      expect(warnings).to.deep.equal([]);
      expect(list.map(({does}) => does)).to.deep.equal([
        {objectType: 'CheckBox', checked: 'Mixed', fmlaLink: '$A$5', noThreeD: '1'},
        {objectType: 'Radio', checked: 'Checked', firstButton: '1', fmlaLink: '$A$5'},
        {objectType: 'Radio'},
        {objectType: 'GBox', noThreeD: '1'},
      ]);
      expect(list.map(({saysOf}) => saysOf('Checked'))).to.deep.equal(['2', '1', undefined, undefined]);
    });

    it('bars, with numbers that an .xlsx may have', async () => {
      const {list} = await save([
        controlOf(17, 1, [scroll(20, 5, 50, 2, 7, 1, 16, 9)]),
        controlOf(16, 2, [scroll(0xffff, 0x8000, 0x7fff, 1, 10, 0, 16, 1)]),
      ]);
      expect(list.map(({does}) => does)).to.deep.equal([
        {objectType: 'Scroll', dx: '16', horiz: '1', inc: '2', max: '50', min: '5', noThreeD: '1', page: '7', val: '20'},
        {objectType: 'Spin', dx: '16', inc: '1', max: '30000', min: '0', page: '10', val: '0'},
      ]);
    });

    it('lists with their own items, and more than one that is selected', async () => {
      const items = [itemOf('one'), cat(u16(3), u8(1), Buffer.from('d\u00e9<', 'utf16le')), itemOf('three')];
      const {list, warnings} = await save([
        controlOf(18, 1, [scroll(0, 0, 1, 1, 6, 0, 16, 0), listOf(null, [3, 0, 0x2a], ...items, u8(1, 0, 1))]),
        controlOf(20, 2, [scroll(0, 0, 1, 1, 6, 0, 16, 0), listOf(formula(0x25, 0, 0, 2, 0, 3, 0, 3, 0), [3, 2, 0], u16(1, 8, 90), itemOf('two'))]),
      ]);
      expect(warnings).to.deep.equal([]);
      expect(list[0].does).to.deep.equal({objectType: 'List', dx: '16', noThreeD2: '1', sel: '0', seltype: 'extended', multiSel: '1,3', val: '0'});
      expect(list[0].items).to.deep.equal(['one', 'd\u00e9<', 'three']);
      expect(list[0].saysOf('MultiSel')).to.equal('1,3');
      expect(list[1].does).to.deep.equal({objectType: 'Drop', dropLines: '8', dropStyle: 'comboedit', dx: '16', fmlaRange: '$D$1:$D$3', sel: '2', val: '0', widthMin: '90'});
    });

    it('a list that goes on in the next records', async () => {
      const items = Array.from({length: 900}, (_, i) => itemOf(`item number ${i}`));
      const {object} = controlOf(18, 1, [listOf(null, [900, 5, 2])]);
      // without the end of the record
      const start = Buffer.from(object.subarray(0, object.length - 4));
      start.writeUInt16LE(start.length - 4, 2);
      const list = {type: 201, anchor, object: cat(start, record(0x3c, ...items.slice(0, 400)), record(0x3c, ...items.slice(400)))};
      const {list: [one], warnings} = await save([list, controlOf(14, 2)]);
      expect(warnings).to.deep.equal([]);
      expect(one.items).to.have.length(900);
      expect(one.items[899]).to.equal('item number 899');
    });

    it('a text field of a dialog', async () => {
      const {list, warnings} = await save([controlOf(13, 1, [part(0x10, u16(1, 1, 1, 0))], {text: X.boxText('x', undefined, 0x8212)})]);
      expect(warnings).to.deep.equal([]);
      expect(list[0].does).to.deep.equal({objectType: 'EditBox', editVal: 'integer', lockText: '1', multiLine: '1', verticalBar: '1', passwordEdit: '1'});
      expect(['VTEdit', 'EditValid', 'SecretEdit'].map(list[0].saysOf)).to.deep.equal(['1', undefined, '']);
    });

    it('how they move with the cells, and if they are hidden', async () => {
      const {list} = await save([0, 2, 3].map((how, i) => controlOf(14, i + 1, [], {anchor: [how, ...anchor.slice(1)], props: i ? [] : [[959, 0x20002]]})));
      expect(list.map(({moves}) => moves)).to.deep.equal([['1', '1'], ['1', undefined], [undefined, undefined]]);
      expect(list.map(({saysOf}) => ['MoveWithCells', 'SizeWithCells'].map(saysOf))).to.deep.equal([[undefined, undefined], [undefined, ''], ['', '']]);
      expect(list.map(({shape}) => /visibility:hidden/.test(shape.style))).to.deep.equal([true, false, false]);
    });

    it('move with the rows, in all their places', async () => {
      const workbook = await open(X.file([X.number(0, 0, 1), X.number(8, 0, 1), X.drawing([controlOf(11, 1, [part(0x14, A5)])])]));
      const rowsOf = async one => {
        const {list: [{place, vml}], drawing} = await controlsOf(await one.xlsx.writeBuffer());
        const box = vml.inside['x:Anchor'][0].text.split(',').map(Number);
        const drawn = [...drawing.matchAll(/<xdr:row>(\d+)/g)].map(([, row]) => Number(row));
        return [[place[1], place[3]], [box[2], box[6]], drawn];
      };
      expect(await rowsOf(workbook)).to.deep.equal([[2, 6], [2, 6], [2, 6]]);
      workbook.worksheets[0].spliceRows(1, 0, [], []);
      const moved = [[4, 8], [4, 8], [4, 8]];
      expect(await rowsOf(workbook)).to.deep.equal(moved);
      expect(await rowsOf(await open(await workbook.xlsx.writeBuffer()))).to.deep.equal(moved);
    });

    it('beside a note, a shape and a picture of the sheet', async () => {
      const shapes = [
        controlOf(11, 1),
        {type: 1, anchor, object: X.object(2, 2)},
        {type: 202, anchor, object: X.object(25, 3), text: X.boxText('Look')},
      ];
      const note = record(0x1c, u16(1, 1, 0, 3), u16(2), u8(0), Buffer.from('Me'), u8(0));
      const workbook = await open(X.file([X.drawing(shapes), note]));
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(workbook.worksheets[0].getCell('B2').note).to.not.equal(undefined);
      const {shapes: drawn, list, drawing} = await controlsOf(await workbook.xlsx.writeBuffer());
      expect(drawn).to.have.length(2);
      expect(new Set(drawn.map(({id}) => id)).size).to.equal(2);
      expect(list).to.have.length(1);
      expect(list[0].does.objectType).to.equal('CheckBox');
      expect(drawing.match(/<xdr:twoCellAnchor/g)).to.have.length(2);
    });
  });

  describe('that are not in the .xlsx as they were', () => {
    const shape = (id, child) => ({type: 1, child, flags: 0xa02, object: X.object(2, id), props: [[896, wide(`Shape ${id}`)]]});
    const inGroup = (kind, id, child) => ({...controlOf(kind, id), anchor: undefined, child, flags: 0xa02});
    const saveGroup = children =>
      save([{children, box: [0, 0, 100, 100], anchor: [0, 0, 0, 0, 0, 4, 0, 8, 0], object: X.object(0, 1)}]);

    it('are out of their group, in the same place', async () => {
      const {list, warnings, drawing} = await saveGroup([shape(2, [0, 0, 100, 50]), inGroup(7, 3, [50, 50, 100, 100])]);
      expect(warnings).to.deep.equal([['controlParts', 1]]);
      expect(list).to.have.length(1);
      expect(list[0].place).to.deep.equal([2, 4, 4, 8]);
      // it was in front of the shape
      expect(drawing.indexOf('</xdr:grpSp>')).to.be.within(0, drawing.indexOf('compatExt'));
      expect(drawing.slice(0, drawing.indexOf('</xdr:grpSp>'))).to.include('name="Shape 2"');
    });

    it('are behind the group if they were behind all in it', async () => {
      const members = [inGroup(7, 2, [0, 0, 100, 100]), shape(3, [25, 25, 75, 75]), inGroup(11, 4, [0, 0, 50, 50]), shape(5, [0, 0, 10, 10])];
      const {drawing, warnings} = await saveGroup(members);
      expect(warnings).to.deep.equal([['controlParts', 2]]);
      const order = ['name="Button 2"', '<xdr:grpSp>', 'name="Shape 3"', 'name="Shape 5"', '</xdr:grpSp>', 'name="Check Box 4"'];
      const places = order.map(text => drawing.indexOf(text));
      expect(places[0]).to.be.above(0);
      expect(places).to.deep.equal([...places].sort((one, two) => one - two));
    });

    it('leave no empty group', async () => {
      const {list, drawing} = await saveGroup([inGroup(12, 2, [0, 0, 100, 50]), inGroup(12, 3, [0, 50, 100, 100])]);
      expect(list.map(({place}) => place)).to.deep.equal([[0, 0, 4, 4], [0, 4, 4, 8]]);
      expect(drawing).not.to.include('grpSp');
    });

    it('have no cell or macro if it is not known, and a warning', async () => {
      const unknown = formula(0x3a, 9, 0, 4, 0, 0, 0);
      const {list, warnings} = await save([
        controlOf(11, 1, [part(0x12, u16(1, 0, 0, 0)), part(0x14, unknown)]),
        controlOf(7, 2, [part(4, unknown)]),
        controlOf(18, 3, [listOf(unknown, [3, 1, 0])]),
        // it says that it has nine items, and has one
        controlOf(18, 4, [listOf(null, [9, 1, 2], itemOf('one'))]),
      ]);
      expect(warnings).to.deep.equal([['controlParts', 4]]);
      expect(list).to.have.length(4);
      expect(list.map(({does}) => does.fmlaLink || does.fmlaRange)).to.deep.equal([undefined, undefined, undefined, undefined]);
      expect(list[0].does.checked).to.equal('Checked');
    });

    it('are in the warnings if they are the frame of a dialog, and are not there for a filter', async () => {
      const {list, warnings, sheet} = await save([controlOf(15, 1), controlOf(20, 2, [], {flags: 0x2101})]);
      expect(warnings).to.deep.equal([['formControls', 1]]);
      expect(list).to.have.length(0);
      expect(sheet).not.to.include('controls');
    });
  });

  describe('of hostile files', () => {
    it('that are cut anywhere open, or say why not', async () => {
      const items = [itemOf('one'), itemOf('two')];
      const whole = [scroll(0, 0, 1, 1, 6, 0, 16, 0), part(0x0e, A5), listOf(formula(0x25, 0, 0, 2, 0, 3, 0, 3, 0), [2, 0, 0x12], u16(1, 8, 90), itemOf('t'), ...items, u8(1, 1))];
      const bytes = X.object(20, 1, {more: whole});
      for (let size = 22; size < bytes.length - 4; size += 3) {
        const object = record(0x5d, bytes.subarray(4, size));
        // eslint-disable-next-line no-await-in-loop
        const {workbook} = await save([{type: 201, anchor, object}]);
        expect(workbook.worksheets).to.have.length(1);
      }
    });

    it('that say to have many items of nothing need no memory for them', async () => {
      const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
      process.env.OXCEL_MAX_UNPACKED_MB = '16';
      try {
        const empty = Buffer.alloc(8100);
        const {object} = controlOf(18, 1, [listOf(null, [0xffff, 0, 2])]);
        const long = cat(object, ...Array.from({length: 30}, () => record(0x3c, empty)));
        const shapes = Array.from({length: 4}, () => ({type: 201, anchor, object: long}));
        const message = await save(shapes).then(() => 'no error', error => error.message);
        expect(message).to.match(/OXCEL_MAX_UNPACKED_MB changes the limit/);
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
    });
  });
});
