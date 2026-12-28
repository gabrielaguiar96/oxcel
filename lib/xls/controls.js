// The form controls of an .xls, like buttons, check boxes and lists. An .xlsx has each one in four
// places: what it does (ctrlProps), where it is (the <controls> of the sheet), how it looks in VML,
// that Excel draws, and once more in the drawing, that says what is behind it.
/* eslint-disable no-bitwise, no-mixed-operators */
const utils = require('../utils/utils');
const RelType = require('../xlsx/rel-type');
const {element} = require('./xml');
const {propsOf, flagOf, piecesOf, frameOf} = require('./shapes');
const {embed} = require('./embedded');

const MAIN = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const OFFICE_DRAWING = 'http://schemas.microsoft.com/office/drawing/2010/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SHEET_DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CONTENT_TYPE = 'application/vnd.ms-excel.controlproperties+xml';

const BUTTON = 7;
const RADIO = 12;
const EDIT = 13;
const FRAME = 15;
const LIST = 18;
const DROP = 20;
// what Excel calls them: in the properties, in VML, and for the user
const TYPES = {
  [BUTTON]: ['Button', 'Button', 'Button'],
  11: ['CheckBox', 'Checkbox', 'Check Box'],
  [RADIO]: ['Radio', 'Radio', 'Option Button'],
  [EDIT]: ['EditBox', 'Edit', 'Edit Box'],
  14: ['Label', 'Label', 'Label'],
  [FRAME]: ['Dialog', 'Dialog', 'Dialog Frame'],
  16: ['Spin', 'Spin', 'Spinner'],
  17: ['Scroll', 'Scroll', 'Scroll Bar'],
  [LIST]: ['List', 'List', 'List Box'],
  19: ['GBox', 'GBox', 'Group Box'],
  [DROP]: ['Drop', 'Drop', 'Drop Down'],
};
// the frame of a dialog is only in a sheet that is one
const isKnownControl = (kind, isDialog) => !!TYPES[kind] && (kind !== FRAME || !!isDialog);

const CHECKS = [undefined, 'Checked', 'Mixed'];
const DROPS = ['combo', 'comboedit', 'simple'];
const VML_DROPS = ['Combo', 'ComboEdit', 'Simple'];
const SELECTS = ['single', 'multi', 'extended'];
const EDITS = ['text', 'integer', 'number', 'reference', 'formula'];
const ALIGNS = [undefined, 'Left', 'Center', 'Right', 'Justify', undefined, undefined, 'Distributed'];
const PLACES = [undefined, 'Top', 'Center', 'Bottom', 'Justify', undefined, undefined, 'Distributed'];
const MAX = 30000;

const numberIn = value => Math.min(Math.max(value, 0), MAX);
const capital = text => text && text[0].toUpperCase() + text.slice(1);

// What a button of a dialog does, and the letter that is as good as a click. Nowhere else has it a meaning
const dialogOf = (kind, {check = [], box = []}, [does, letter]) => {
  const names = kind === BUTTON ? ['Default', 'Help', 'Cancel', 'Dismiss'].filter((_, bit) => does & (1 << bit)) : [];
  const code = ([BUTTON, 11, RADIO, 14].includes(kind) && letter) || check[2] || box[1];
  return [...names.map(name => `<x:${name}/>`), code && `<x:Accel>${code}</x:Accel>`];
};

// What a control does, as the attributes of an .xlsx, as the elements of VML, and its items
const doingOf = (kind, control, textFlags = 0, button) => {
  const {check = [], box = [], radio = [], scroll, link, range, list, drop, items, selected = [], edit} = control;
  const isList = kind === LIST || kind === DROP;
  const has = (value, name) => value && {[name]: value};
  // a text that the user may not change
  const isLocked = textFlags & 0x200;
  const own = {
    ...has(CHECKS[check[0]], 'checked'),
    ...(drop && {dropLines: numberIn(drop[1]), dropStyle: DROPS[drop[0] & 3]}),
    ...(scroll && {dx: numberIn(scroll[6])}),
    ...has(edit && EDITS[edit[0]], 'editVal'),
    ...has(radio[1] ? 1 : 0, 'firstButton'),
    ...has(link, 'fmlaLink'),
    ...has(range, 'fmlaRange'),
    ...(scroll && !isList && {...has(scroll[5] ? 1 : 0, 'horiz'), inc: numberIn(scroll[3])}),
    ...has(isLocked ? 1 : 0, 'lockText'),
    ...(scroll && !isList && {max: numberIn(scroll[2]), min: numberIn(scroll[1])}),
    ...has(edit && edit[1] ? 1 : 0, 'multiLine'),
  };
  const kindOfList = isList && list ? (list[2] >> 4) & 3 : 0;
  // one for all, and what lists call it
  if ((check[1] | box[0]) & 1 || (scroll && !isList && scroll[7] & 8)) own.noThreeD = 1;
  if (isList && list && list[2] & 8) own.noThreeD2 = 1;
  if (scroll && !isList) own.page = numberIn(scroll[4]);
  if (list) own.sel = numberIn(list[1]);
  if (kindOfList && SELECTS[kindOfList]) {
    own.seltype = SELECTS[kindOfList];
    if (selected.length) own.multiSel = selected.join(',');
  }
  if (scroll) own.val = numberIn(scroll[0]);
  if (edit && edit[2]) own.verticalBar = 1;
  if (edit && textFlags & 0x8000) own.passwordEdit = 1;
  if (drop && drop[2]) own.widthMin = numberIn(drop[2]);

  const line = (name, value) => value !== undefined && `<x:${name}>${utils.xmlEncode(String(value))}</x:${name}>`;
  const flag = (name, is) => is && `<x:${name}/>`;
  const vml = [
    line('Checked', check[0] || undefined),
    line('FmlaLink', link || undefined),
    flag('NoThreeD', own.noThreeD),
    flag('FirstButton', own.firstButton),
    ...(scroll
      ? [
        ...['Val', 'Min', 'Max', 'Inc', 'Page'].map((name, i) => line(name, numberIn(scroll[i]))),
        flag('Horiz', scroll[5]),
        line('Dx', numberIn(scroll[6])),
      ]
      : []),
    line('FmlaRange', range || undefined),
    ...(items || []).map(item => line('ListItem', item)),
    line('Sel', own.sel),
    flag('NoThreeD2', own.noThreeD2),
    isList && line('SelType', capital(own.seltype || 'single')),
    line('MultiSel', own.multiSel),
    isList && line('LCT', 'Normal'),
    line('DropStyle', drop && VML_DROPS[drop[0] & 3]),
    line('DropLines', own.dropLines),
    line('WidthMin', own.widthMin),
    line('VTEdit', edit && edit[0] && EDITS[edit[0]] ? edit[0] : undefined),
    flag('MultiLine', own.multiLine),
    flag('VScroll', own.verticalBar),
    flag('SecretEdit', own.passwordEdit),
    ...(button ? dialogOf(kind, control, button) : []),
  ];
  return {attributes: own, vml, items};
};

const SYSTEM = {64: 'windowText', 65: 'window', 66: 'windowFrame', 67: 'buttonFace', 80: 'infoBackground', 81: 'infoText'};

const TURNS = [
  undefined,
  ';layout-flow:vertical;mso-layout-flow-alt:top-to-bottom',
  ';layout-flow:vertical;mso-layout-flow-alt:bottom-to-top',
  ';layout-flow:vertical',
];

const pointsOf = emu => Math.round((emu / 12700) * 100) / 100;

// The text in VML, that has the tags of old HTML
const htmlOf = ({text, runs, textFlags = 0, textRotation}, styles) => {
  const pieces = piecesOf(text, runs).map(({font: index, text: letters}) => {
    const {name = 'Tahoma', size = 8, bold, italic, underline, strike, color} = styles.font(index) || {};
    const face = {face: name, size: Math.round(size * 20), color: color && color.argb ? `#${color.argb.slice(2)}` : 'auto'};
    let html = letters
      .split(/\r\n?|\n/)
      .map(line => utils.xmlEncode(line))
      .join('<br/>');
    if (strike) html = `<s>${html}</s>`;
    if (underline) html = `<u>${html}</u>`;
    if (italic) html = `<i>${html}</i>`;
    if (bold) html = `<b>${html}</b>`;
    return element('font', face, html);
  });
  const align = (ALIGNS[(textFlags >> 1) & 7] || 'Left').toLowerCase();
  return element(
    'v:textbox',
    {style: `mso-direction-alt:auto${TURNS[textRotation] || ''}`, 'o:singleclick': 'f'},
    element('div', {style: `text-align:${align}`}, pieces)
  );
};

const VML_TYPE = {
  id: '_x0000_t201',
  xml:
    '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">' +
    '<v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>' +
    '<o:lock v:ext="edit" shapetype="t"/></v:shapetype>',
};

const anchorOf = ({tl, br, editAs}, cornerOf) =>
  element(
    'anchor',
    {moveWithCells: editAs === 'absolute' ? undefined : 1, sizeWithCells: editAs === 'twoCell' ? 1 : undefined},
    cornerOf('from', tl),
    cornerOf('to', br)
  );

// in the drawing: Excel shows the one of VML
const markOf = own =>
  element(
    'a:extLst',
    {},
    element('a:ext', {uri: '{63B3BB69-23CF-44E3-9099-C40C66FF867C}'}, element('a14:compatExt', {spid: `_x0000_s${own}`}))
  );

// The controls of a sheet
class Controls {
  // `looks` is the ShapeLooks of the drawing
  constructor(styles, looks, {isDialog, isVml} = {}) {
    this.isDialog = isDialog;
    this.isVml = isVml;
    this.styles = styles;
    this.looks = looks;
    this.list = [];
  }

  // The XML of it in the drawing, in a box of the sheet. `place` is a range of cells, and `cornerOf`
  // and `about` give the parts that all the shapes have
  add(shape, {box, place, macro, cornerOf, about}) {
    const {kind, flags = 17, control, own, id, text, textFlags = 0} = shape;
    const props = propsOf(shape);
    const [objectType, vmlType, usual] = TYPES[kind];
    const name = props.get(896) || `${usual} ${id || own}`;
    // LibreOffice does not say which one is the first of a group
    const isFirst = kind === RADIO && !control.radio && !this.list.some(one => one.kind === RADIO);
    const doing = isFirst ? {...control, radio: [0, 1]} : control;
    const {button = []} = shape;
    const ownFlags = text === undefined ? undefined : textFlags;
    const {attributes, vml, items} = doingOf(kind, doing, ownFlags, this.isDialog && button);
    const what = {xmlns: MAIN, objectType, ...attributes};
    const data = element(
      'formControlPr',
      what,
      items && items.length > 0 && element('itemLst', {}, items.map(val => element('item', {val})))
    );
    const number = this.list.length + 1;
    const Id = `rIdC${number}`;
    const isOff = bit => (flags & bit ? undefined : 0);
    this.list.push({
      kind,
      tag: 'control',
      vmlType: VML_TYPE,
      rels: [{
        Id,
        Type: RelType.ControlProperties,
        part: {
          name: `xl/ctrlProps/ctrlProp${number}.xml`,
          contentType: CONTENT_TYPE,
          data: Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${data}`),
          rels: [],
        },
      }],
      xml: element(
        'control',
        {shapeId: own, 'r:id': Id, name},
        element(
          'controlPr',
          {
            locked: isOff(1),
            defaultSize: 0,
            print: isOff(16),
            disabled: flags & 0x80 ? 1 : undefined,
            autoFill: isOff(0x2000),
            autoLine: isOff(0x4000),
            autoPict: 0,
            macro: macro || undefined,
            altText: props.get(897) || undefined,
          },
          anchorOf(place, cornerOf)
        )
      ),
      vml: {
        id: `_x0000_s${own}`,
        xml: this._vml(shape, props, {box, place, macro, vmlType, vml, number}),
      },
    });

    return element(
      'xdr:sp',
      {macro: '', textlink: ''},
      element('xdr:nvSpPr', {}, about(name, markOf(own)), element('xdr:cNvSpPr')),
      element(
        'xdr:spPr',
        {bwMode: 'auto'},
        frameOf(box, {}),
        element('a:prstGeom', {prst: 'rect'}, element('a:avLst')),
        this.looks.fillOf(props).xml,
        this.looks.lineOf(props).xml
      ),
      text !== undefined && this.looks.textOf(shape, props)
    );
  }

  _color(props, id, usual) {
    const value = props.get(id) === undefined ? usual : props.get(id);
    const system = value & 0x8000000 ? SYSTEM[value & 0xff] : undefined;
    return system ? `${system} [${value & 0xff}]` : `#${this.looks.propertyColor(value, 'FFFFFF').toLowerCase()}`;
  }

  // Without the other places of a control, its name is here as in Excel 2007
  _ids(own, name) {
    const id = `_x0000_s${own}`;
    if (!this.isVml || !name) return {id};
    const code = letter => `_x${letter.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`;
    return {id: name.replace(/[^\w.-]/g, code), 'o:spid': id};
  }

  _vml(shape, props, {box, place, macro, vmlType, vml, number}) {
    const {text, textFlags = 0} = shape;
    const [across, down] = [ALIGNS[(textFlags >> 1) & 7], PLACES[(textFlags >> 4) & 7]];
    return this._frame(
      shape,
      props,
      {
        box,
        place,
        number,
        macro,
        objectType: vmlType,
        look: {
          type: '#_x0000_t201',
          'o:button': vmlType === 'Button' ? 't' : undefined,
          filled: flagOf(props, 447, 4, true) ? undefined : 'f',
          stroked: flagOf(props, 511, 3, true) ? undefined : 'f',
        },
      },
      [
        element('v:path', {shadowok: 't', strokeok: 't', fillok: 't'}),
        element('o:lock', {'v:ext': 'edit', rotation: 't'}),
        text !== undefined && htmlOf(shape, this.styles),
      ],
      [
        text !== undefined && across && across !== 'Left' && `<x:TextHAlign>${across}</x:TextHAlign>`,
        text !== undefined && down && down !== 'Top' && `<x:TextVAlign>${down}</x:TextVAlign>`,
        text !== undefined && !(textFlags & 0x200) && '<x:LockText>False</x:LockText>',
        vml,
      ]
    );
  }

  // A shape of VML with `inside`, and with `more` of what Excel says about it
  _frame(shape, props, {box, place: {tl, br, editAs}, number, macro, objectType, look}, inside, more) {
    const {flags = 17} = shape;
    const {type, 'o:button': button, filled, stroked} = look;
    const at = {'margin-left': box.x, 'margin-top': box.y, width: box.cx, height: box.cy};
    const style = [
      'position:absolute',
      ...Object.keys(at).map(key => `${key}:${pointsOf(at[key])}pt`),
      `z-index:${number}`,
      flagOf(props, 959, 1) && 'visibility:hidden',
    ];
    const line = props.get(459);
    const pixels = ({nativeCol, nativeColOff, nativeRow, nativeRowOff}) =>
      [nativeCol, nativeColOff / 9525, nativeRow, nativeRowOff / 9525].map(Math.round);
    const no = (name, is) => !is && `<x:${name}>False</x:${name}>`;
    return element(
      'v:shape',
      {
        ...this._ids(shape.own, props.get(896)),
        type,
        alt: props.get(897) || undefined,
        style: style.filter(Boolean).join(';'),
        'o:button': button,
        filled,
        fillcolor: this._color(props, 385, 0x8000041),
        stroked,
        strokecolor: this._color(props, 448, 0x8000040),
        strokeweight: line === undefined ? undefined : `${pointsOf(line)}pt`,
        'o:insetmode': 'auto',
      },
      inside,
      element(
        'x:ClientData',
        {ObjectType: objectType},
        editAs === 'absolute' && '<x:MoveWithCells/>',
        editAs !== 'twoCell' && '<x:SizeWithCells/>',
        `<x:Anchor>${[tl, br].flatMap(pixels).join(', ')}</x:Anchor>`,
        no('Locked', flags & 1),
        no('PrintObject', flags & 16),
        flags & 0x80 && '<x:Disabled/>',
        no('AutoFill', flags & 0x2000),
        no('AutoLine', flags & 0x4000),
        macro && `<x:FmlaMacro>${utils.xmlEncode(macro)}</x:FmlaMacro>`,
        more
      )
    );
  }

  // The same as `add`, for a picture with a document of another program or an ActiveX control in it.
  // `bytes` is that, or `source` where it is, and `image` the part of the picture
  addObject(shape, {box, place, macro, cornerOf, about, bytes, source, image}) {
    const number = this.list.length + 1;
    const one = embed(shape, {
      box,
      number,
      macro,
      bytes,
      source,
      image,
      looks: this.looks,
      anchor: anchorOf(place, cornerOf),
      about: name => about(name, markOf(shape.own)),
      frame: (props, look, inside, more) =>
        this._frame(shape, props, {box, place, number, macro, objectType: 'Pict', look}, inside, more),
    });
    this.list.push(one);
    return one.shape;
  }

  // What the sheet has of them, as for `preserved`, or undefined
  get preserved() {
    if (!this.list.length) return undefined;
    const spaces = {'xmlns:mc': COMPATIBILITY, 'xmlns:xdr': SHEET_DRAWING, 'xmlns:x14': MAIN, 'xmlns:r': RELATIONSHIPS};
    const choice = (attributes, inside, fallback) =>
      element(
        'mc:AlternateContent',
        attributes,
        element('mc:Choice', {Requires: 'x14'}, inside),
        fallback && element('mc:Fallback', {}, fallback)
      );
    const group = (tag, name) => {
      const list = this.list.filter(one => one.tag === tag);
      if (!list.length) return undefined;
      const all = list.map(({xml, fallback}) => choice({'xmlns:mc': COMPATIBILITY}, xml, fallback)).join('');
      // an Excel that does not know the form controls has nothing to show
      return list.some(({fallback}) => fallback) ? element(name, spaces, all) : choice(spaces, element(name, {}, all));
    };
    const vmlRels = this.list.flatMap(one => one.vmlRels || []);
    return {
      elements: [group('oleObject', 'oleObjects'), group('control', 'controls')].filter(Boolean),
      rels: this.list.flatMap(({rels}) => rels),
      vml: {
        types: [...new Set(this.list.map(({vmlType}) => vmlType))],
        shapes: this.list.map(({vml}) => vml),
        ...(vmlRels.length && {rels: vmlRels}),
      },
    };
  }
}

// An anchor of the drawing with a control in it
const wrap = anchor =>
  element(
    'mc:AlternateContent',
    {'xmlns:mc': COMPATIBILITY},
    element('mc:Choice', {'xmlns:a14': OFFICE_DRAWING, Requires: 'a14'}, anchor),
    element('mc:Fallback')
  );

module.exports = {Controls, isKnownControl, wrap};
