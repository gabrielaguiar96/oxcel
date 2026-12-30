/* eslint-disable max-classes-per-file */

const BaseXform = require('../base-xform');
const StaticXform = require('../static-xform');
const lazy = require('../../../utils/lazy')({
  Enums: () => require('../../../doc/enums'),
  Cell: () => require('../../../doc/cell'),
  XmlStream: () => require('../../../utils/xml-stream'),
  ListXform: () => require('../list-xform'),
  FontXform: () => require('./font-xform'),
  FillXform: () => require('./fill-xform'),
  BorderXform: () => require('./border-xform'),
  NumFmtXform: () => require('./numfmt-xform'),
  StyleXform: () => require('./style-xform'),
  CellStyleXform: () => require('./cell-style-xform'),
  DxfXform: () => require('./dxf-xform'),
  Styles: () => require('../../keep/styles'),
  DefaultFont: () => require('../../../doc/default-font'),
});

// custom numfmt ids start here
const NUMFMT_BASE = 164;

const PARTS = ['numFmt', 'font', 'border', 'fill', 'alignment', 'protection'];

const isEmptyBorder = border => !border || !Object.keys(border).some(edge => border[edge]);
const isEmptyFill = fill => !fill || (fill.type === 'pattern' && (fill.pattern || 'none') === 'none');
// An element of a list may be in two forms: <mc:Choice Requires="x"> for the programs that know x, and <mc:Fallback>
const BRANCH = /:(?:AlternateContent|Choice|Fallback)$/;
const OFFICE = 'http://schemas.microsoft.com/office/';
const NO_STYLE = {numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0};

const Children = BaseXform.lazyMap({
  numFmts: () => new lazy.ListXform({tag: 'numFmts', count: true, childXform: new lazy.NumFmtXform()}),
  fonts: () => new lazy.ListXform({
    tag: 'fonts',
    count: true,
    childXform: new lazy.FontXform(),
    $: {'x14ac:knownFonts': 1},
  }),
  fills: () => new lazy.ListXform({tag: 'fills', count: true, childXform: new lazy.FillXform()}),
  borders: () => new lazy.ListXform({tag: 'borders', count: true, childXform: new lazy.BorderXform({onlyLines: true})}),
  cellStyleXfs: () => new lazy.ListXform({
    tag: 'cellStyleXfs',
    count: true,
    childXform: new lazy.StyleXform({isNamed: true}),
  }),
  cellXfs: () => new lazy.ListXform({
    tag: 'cellXfs',
    count: true,
    childXform: new lazy.StyleXform({xfId: true}),
  }),
  // most files have the list, and nothing in it
  dxfs: () => new lazy.ListXform({tag: 'dxfs', always: true, count: true, makeChild: () => new lazy.DxfXform()}),

  // for style manager
  numFmt: () => new lazy.NumFmtXform(),
  font: () => new lazy.FontXform(),
  fill: () => new lazy.FillXform(),
  border: () => new lazy.BorderXform(),
  style: () => new lazy.StyleXform({xfId: true}),

  cellStyles: () => new lazy.ListXform({tag: 'cellStyles', count: true, childXform: new lazy.CellStyleXform()}),
  tableStyles: ({constructor}) => constructor.STATIC_XFORMS.tableStyles,
  extLst: ({constructor}) => constructor.STATIC_XFORMS.extLst,
});

// A style that is only these four parts has a number for them, or undefined if one is too big for its place. The most
// of the styles are like this, and to look for a number takes less than for a text
const numberOf = style => {
  if (style.xfId || style.apply || style.alignment || style.protection) return undefined;
  if (style.pivotButton || style.quotePrefix || style.complement) return undefined;
  const {numFmtId = 0, fontId = 0, fillId = 0, borderId = 0} = style;
  if (numFmtId > 0xffff || fontId > 0xffff || fillId > 0x3ff || borderId > 0x3ff) return undefined;
  return (((((fillId * 0x400) + borderId) * 0x10000) + numFmtId) * 0x10000) + fontId;
};

const placeOf = (xml, places, list) => {
  let place = places.get(xml);
  if (place === undefined) {
    place = list.length;
    places.set(xml, place);
    list.push(xml);
  }
  return place;
};

// =============================================================================
// StylesXform is used to generate and parse the styles.xml file
// it manages the collections of fonts, number formats, alignments, etc
class StylesXform extends BaseXform {
  constructor(initialise) {
    super();

    this.map = new Children(this);

    if (initialise) {
      // StylesXform also acts as style manager and is used to build up styles-model during worksheet processing
      this.init();
    }
  }

  // The place of each XML in its list, and the id of each format. As names of an object these texts take longer
  initIndex() {
    this.index = {
      style: new Map(),
      plainStyle: new Map(),
      numFmt: new Map(),
      font: new Map(),
      border: new Map(),
      fill: new Map(),
    };
  }

  init() {
    // Prepare for Style Manager role
    this.model = {
      styles: [],
      numFmts: [],
      fonts: [],
      borders: [],
      fills: [],
      dxfs: [],
    };

    this.initIndex();

    // default (zero) border
    this._addBorder({});

    // add default (all zero) style
    this._addStyle(NO_STYLE);

    // add default fills
    this._addFill({type: 'pattern', pattern: 'none'});
    this._addFill({type: 'pattern', pattern: 'gray125'});

    this.weakMap = new WeakMap();
    this.xfIds = new Map();
  }

  render(xmlStream, model) {
    model = model || this.model;
    //
    //   <fonts count="2" x14ac:knownFonts="1">
    xmlStream.openXml(lazy.XmlStream.StdDocAttributes);

    xmlStream.openNode('styleSheet', StylesXform.STYLESHEET_ATTRIBUTES);

    if (this.index) {
      // model has been built by style manager role (contains xml)
      if (!model.fonts.length) this._start();
      if (model.numFmts && model.numFmts.length) {
        xmlStream.openNode('numFmts', {count: model.numFmts.length});
        xmlStream.writeXml(model.numFmts.join(''));
        xmlStream.closeNode();
      }

      xmlStream.openNode('fonts', {count: model.fonts.length, 'x14ac:knownFonts': 1});
      xmlStream.writeXml(model.fonts.join(''));
      xmlStream.closeNode();

      xmlStream.openNode('fills', {count: model.fills.length});
      xmlStream.writeXml(model.fills.join(''));
      xmlStream.closeNode();

      xmlStream.openNode('borders', {count: model.borders.length});
      xmlStream.writeXml(model.borders.join(''));
      xmlStream.closeNode();

      this.map.cellStyleXfs.render(xmlStream, this.namedXfs || [NO_STYLE]);

      xmlStream.openNode('cellXfs', {count: model.styles.length});
      xmlStream.writeXml(model.styles.join(''));
      xmlStream.closeNode();
    } else {
      // model is plain JSON and needs to be xformed
      this.map.numFmts.render(xmlStream, model.numFmts);
      this.map.fonts.render(xmlStream, model.fonts);
      this.map.fills.render(xmlStream, model.fills);
      this.map.borders.render(xmlStream, model.borders);
      this.map.cellStyleXfs.render(xmlStream, [NO_STYLE]);
      this.map.cellXfs.render(xmlStream, model.styles);
    }

    if (this.namedXfs && this.file.names.length) this.map.cellStyles.render(xmlStream, this.file.names);
    else StylesXform.STATIC_XFORMS.cellStyles.render(xmlStream);

    this.map.dxfs.render(xmlStream, model.dxfs);

    StylesXform.STATIC_XFORMS.tableStyles.render(xmlStream);
    StylesXform.STATIC_XFORMS.extLst.render(xmlStream);

    xmlStream.closeNode();
  }

  // True if this is one of `BRANCH`. All that is in the other branch is left out
  _openBranch({name, attributes}) {
    if (!BRANCH.test(name)) return false;
    if (name.endsWith(':AlternateContent')) {
      this._branches = [...(this._branches || []), {attributes, isDone: false}];
      return true;
    }
    if (!this._branches || !this._branches.length) return false;
    const top = this._branches[this._branches.length - 1];
    const spaces = {...this._spaces, ...top.attributes, ...attributes};
    const isKnown = prefix => (spaces[`xmlns:${prefix}`] || '').startsWith(OFFICE);
    const isWanted =
      !top.isDone && (name.endsWith(':Fallback') || (attributes.Requires || '').trim().split(/\s+/).every(isKnown));
    if (isWanted) top.isDone = true;
    else this._skipped = 1;
    return true;
  }

  parseOpen(node) {
    if (this.parser) {
      if (this._skipped) {
        this._skipped++;
        return true;
      }
      if (!this.parser.parser && node.name.includes(':') && this._openBranch(node)) return true;
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case 'styleSheet':
        this._spaces = node.attributes;
        this.initIndex();
        return true;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        return true;
    }
  }

  parseText(text) {
    if (this.parser && !this._skipped) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (this._skipped) {
        this._skipped--;
        return true;
      }
      if (this._branches && !this.parser.parser && BRANCH.test(name)) {
        if (name.endsWith(':AlternateContent')) this._branches.pop();
        return true;
      }
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case 'styleSheet': {
        this.model = {};
        const add = (propName, child = propName) => {
          const model = BaseXform.modelIn(this.map, child);
          if (model && model.length) {
            this.model[propName] = model;
          }
        };
        add('numFmts');
        add('fonts');
        add('fills');
        add('borders');
        add('styles', 'cellXfs');
        add('dxfs');

        // index numFmts
        this.index = {
          model: [],
          numFmt: [],
        };
        if (this.model.numFmts) {
          const numFmtIndex = this.index.numFmt;
          this.model.numFmts.forEach(numFmt => {
            numFmtIndex[numFmt.id] = numFmt.formatCode;
          });
        }

        return false;
      }
      default:
        // not quite sure how we get here!
        return true;
    }
  }

  // add a cell's style model to the collection
  // each style property is processed and cross-referenced, etc.
  // the styleId is returned. Note: cellType is used when numFmt not defined
  addStyleModel(model, cellType) {
    if (!model) {
      return 0;
    }

    // if we have seen this style object before, assume it has the same styleId
    if (this.weakMap && this.weakMap.has(model)) {
      return this.weakMap.get(model);
    }

    const styleId = this.addNewStyle(model, cellType);
    // an empty one can have another id with another type of cell, see below
    const isSure = !(this.file && this.file.base && lazy.Cell.isEmptyStyle(model));
    if (this.weakMap && isSure) this.weakMap.set(model, styleId);
    return styleId;
  }

  // the same for a style object that is not in `weakMap`, for who puts it there or needs no place for it
  addNewStyle(model, cellType) {
    // if we have no default font, add it here now
    if (!this.model.fonts.length) this._start();
    const {base} = this.file || {};
    if (base && lazy.Cell.isEmptyStyle(model)) {
      if (cellType !== lazy.Enums.ValueType.Date) return 0;
      return this._addStyle(this._idsOf({...base, numFmt: undefined}, cellType));
    }
    return this._addStyle(this._idsOf(model, cellType));
  }

  // the places of the parts of a style in their lists
  _idsOf(model, cellType) {
    const style = {};
    cellType = cellType || lazy.Enums.ValueType.Number;

    if (model.numFmt) {
      style.numFmtId = this._addNumFmtStr(model.numFmt);
    } else {
      switch (cellType) {
        case lazy.Enums.ValueType.Number:
          style.numFmtId = this._addNumFmtStr('General');
          break;
        case lazy.Enums.ValueType.Date:
          style.numFmtId = this._addNumFmtStr('mm-dd-yy');
          break;
        default:
          break;
      }
    }

    if (model.font) {
      style.fontId = this._addFont(model.font);
    }

    if (model.border) {
      style.borderId = this._addBorder(model.border);
    }

    if (model.fill) {
      style.fillId = this._addFill(model.fill);
    }

    if (model.alignment) {
      style.alignment = model.alignment;
    }

    if (model.protection) {
      style.protection = model.protection;
    }

    if (model.pivotButton) {
      style.pivotButton = true;
    }

    if (model.quotePrefix) {
      style.quotePrefix = true;
    }

    // without the part that it is a number of, Excel cannot open the file
    if (this.hasComplements && model.complement) {
      style.complement = model.complement;
    }

    // a part that is still the one of the file is as important as it was there
    const named = model[lazy.Cell.NAMED];
    const xfId = named && this.xfIds.get(named.xf);
    if (xfId > 0) {
      style.xfId = xfId;
      style.apply = {};
      PARTS.forEach(part => {
        const isOld = lazy.Cell.isStillNamed(model, part) && (part !== 'numFmt' || model.numFmt || !style.numFmtId);
        style.apply[part] = isOld ? named.apply[part] : '1';
      });
    }
    return style;
  }

  // a file may have no styles, or something else in their place
  static orEmpty(styles) {
    if (styles && styles.model) return styles;
    const empty = new StylesXform();
    empty.parseOpen({name: 'styleSheet'});
    empty.parseClose('styleSheet');
    return empty;
  }

  // =========================================================================
  // What a file has besides the styles of its cells: the font and the style of the cells without
  // one, and the styles with a name
  fileStyles() {
    const {styles = [], fonts = []} = this.model;
    const base = this._partsOf(styles[0] || NO_STYLE, {});
    const {numFmt, font = fonts[0], border, fill, alignment, protection, quotePrefix} = base;
    const isPlain = !(numFmt || alignment || protection || quotePrefix) && isEmptyBorder(border) && isEmptyFill(fill);
    const xfs = this._namedXfs();
    return {
      font,
      base: isPlain ? undefined : base,
      xfs,
      names: (BaseXform.modelIn(this.map, 'cellStyles') || []).filter(({xfId}) => xfs[Number(xfId)]),
    };
  }

  _namedXfs() {
    if (!this.xfs) {
      this.xfs = (BaseXform.modelIn(this.map, 'cellStyleXfs') || []).map(xf => ({parts: this._partsOf(xf, {}), apply: xf.apply}));
    }
    return this.xfs;
  }

  // `file` has `defaultFont` and the `fileStyles` of the file that it came from
  useFile(file) {
    this.owner = file;
    this.file = file.fileStyles;
    if (this.file) this.xfIds = new Map(this.file.xfs.map((xf, i) => [xf, i]));
  }

  // The first font, and what came with a file
  _start() {
    const {defaultFont} = this.owner || {};
    const isOfFile = defaultFont && this.file && this.file.font === defaultFont;
    this._addFont(isOfFile ? defaultFont : lazy.DefaultFont.defaultFontOf(defaultFont));
    if (!this.file) return;
    const {xfs, base} = this.file;
    if (xfs.length) {
      this.namedXfs = xfs.map(({parts, apply}) => ({...this._idsOf(parts), apply}));
    }
    if (base) {
      // others have the style without anything now
      this.index.style = new Map();
      this.index.plainStyle = new Map();
      this.model.styles = [];
      this._addStyle(this._idsOf(base));
    }
  }

  // given a styleId (i.e. s="n"), get the cell's style model
  // objects are shared where possible.
  getStyleModel(id) {
    // if the style doesn't exist return null
    const {styles = []} = this.model;
    const style = styles[id];
    if (!style) return null;

    // have we built this model before?
    let model = this.index.model[id];
    if (model) return model;

    // build a new model
    model = this.index.model[id] = this._partsOf(style, lazy.Cell.markFileStyle({}));
    const xf = style.xfId > 0 && this._namedXfs()[style.xfId];
    if (xf) model[lazy.Cell.NAMED] = {xf, apply: style.apply, parts: {...model}};
    return model;
  }

  // The style of a cell with a value that says none, or undefined. It is the first one of the file, and only its
  // format matters here: without it a date would be a number. ExcelJS never looked at it
  get zeroStyle() {
    const {index} = this;
    // these are not of a file
    if (!index || !index.model) return undefined;
    // many cells ask for it
    if (index.zeroStyle === undefined) index.zeroStyle = this._makeZeroStyle();
    return index.zeroStyle || undefined;
  }

  _makeZeroStyle() {
    const {numFmt} = this.getStyleModel(0) || {};
    return !!numFmt && !/^general$/i.test(numFmt) && lazy.Cell.markFileStyle({numFmt});
  }

  // the parts of a style of a file, from its places in the lists
  _partsOf(style, model) {
    const {fonts = [], borders = [], fills = []} = this.model;

    // -------------------------------------------------------
    // number format
    if (style.numFmtId) {
      const numFmt = this.index.numFmt[style.numFmtId] || lazy.NumFmtXform.getDefaultFmtCode(style.numFmtId);
      if (numFmt) {
        model.numFmt = numFmt;
      }
    } else if (this.index.numFmt[0] && !/^general$/i.test(this.index.numFmt[0])) {
      // some programs count their own formats from 0
      [model.numFmt] = this.index.numFmt;
    }

    function addStyle(name, group, styleId) {
      if (styleId || styleId === 0) {
        const part = group[styleId];
        if (part) {
          model[name] = part;
        }
      }
    }

    addStyle('font', fonts, style.fontId);
    addStyle('border', borders, style.borderId);
    addStyle('fill', fills, style.fillId);

    // -------------------------------------------------------
    // alignment
    if (style.alignment) {
      model.alignment = style.alignment;
    }

    // -------------------------------------------------------
    // protection
    if (style.protection) {
      model.protection = style.protection;
    }

    if (style.pivotButton) {
      model.pivotButton = true;
    }

    if (style.quotePrefix) {
      model.quotePrefix = true;
    }

    if (style.complement) {
      model.complement = style.complement;
    }

    return model;
  }

  // The list of a file, as it is: others look for a format by its position. See ../../keep/styles.js
  useDxfs(list) {
    this.model.dxfs = list.map(({xml}) => ({xml}));
    this.index.dxf = new Map();
    this.index.dxfItems = new Map(list.map((item, i) => [item, i]));
    list.forEach(({key}, i) => this.index.dxf.has(key) || this.index.dxf.set(key, i));
  }

  addDxfNumFmt(style) {
    if (style.numFmt) {
      // register numFmtId to use it during dxf-xform rendering
      // the style of a file has {id, formatCode}
      style.numFmtId = this._addNumFmtStr(style.numFmt.formatCode || style.numFmt);
    }
  }

  addDxfStyle(style) {
    const origin = lazy.Styles.originOf(style);
    if (this.index && this.index.dxf) {
      const {dxf, dxfItems} = this.index;
      // two of them may be the same in the model, and not in the file
      const known = dxfItems.has(origin) ? dxfItems.get(origin) : dxf.get(lazy.Styles.dxfKey(style));
      if (known !== undefined) return known;
    }
    this.addDxfNumFmt(style);
    this.model.dxfs.push(style);
    return this.model.dxfs.length - 1;
  }

  getDxfStyle(id) {
    return this.model.dxfs && this.model.dxfs[id];
  }

  // =========================================================================
  // Private Interface
  _addStyle(style) {
    const {index, model} = this;
    const number = numberOf(style);
    if (number === undefined) return placeOf(this.map.style.toXml(style), index.style, model.styles);
    let place = index.plainStyle.get(number);
    if (place === undefined) {
      place = model.styles.length;
      index.plainStyle.set(number, place);
      model.styles.push(this.map.style.toXml(style));
    }
    return place;
  }

  // =========================================================================
  // Number Formats
  _addNumFmtStr(formatCode) {
    // check if default format
    let index = lazy.NumFmtXform.getDefaultFmtId(formatCode);
    if (index !== undefined) return index;

    // check if already in
    index = this.index.numFmt.get(formatCode);
    if (index !== undefined) return index;

    index = NUMFMT_BASE + this.model.numFmts.length;
    this.index.numFmt.set(formatCode, index);
    const xml = this.map.numFmt.toXml({id: index, formatCode});
    this.model.numFmts.push(xml);
    return index;
  }

  // =========================================================================
  // Fonts
  // for who has a font and no cell: the first font is the one of the file
  addFont(font) {
    if (!this.model.fonts.length) this._start();
    return this._addFont(font);
  }

  _addFont(font) {
    // the default font of the file, also if there is another one now
    if (this.file && font === this.file.font && this.model.fonts.length) return 0;
    const xml = this.map.font.toXml(font);
    return placeOf(xml, this.index.font, this.model.fonts);
  }

  // =========================================================================
  // Borders
  _addBorder(border) {
    const xml = this.map.border.toXml(border);
    return placeOf(xml, this.index.border, this.model.borders);
  }

  // =========================================================================
  // Fills
  _addFill(fill) {
    const xml = this.map.fill.toXml(fill);
    return placeOf(xml, this.index.fill, this.model.fills);
  }

  // =========================================================================
}

StylesXform.STYLESHEET_ATTRIBUTES = {
  xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  'mc:Ignorable': 'x14ac x16r2',
  'xmlns:x14ac': 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
  'xmlns:x16r2': 'http://schemas.microsoft.com/office/spreadsheetml/2015/02/main',
};
StylesXform.STATIC_XFORMS = {
  cellStyles: new StaticXform({
    tag: 'cellStyles',
    $: {count: 1},
    c: [{tag: 'cellStyle', $: {name: 'Normal', xfId: 0, builtinId: 0}}],
  }),
  dxfs: new StaticXform({tag: 'dxfs', $: {count: 0}}),
  tableStyles: new StaticXform({
    tag: 'tableStyles',
    $: {count: 0, defaultTableStyle: 'TableStyleMedium2', defaultPivotStyle: 'PivotStyleLight16'},
  }),
  extLst: new StaticXform({
    tag: 'extLst',
    c: [
      {
        tag: 'ext',
        $: {
          uri: '{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}',
          'xmlns:x14': 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
        },
        c: [{tag: 'x14:slicerStyles', $: {defaultSlicerStyle: 'SlicerStyleLight1'}}],
      },
      {
        tag: 'ext',
        $: {
          uri: '{9260A510-F301-46a8-8635-F512D64BE5F5}',
          'xmlns:x15': 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main',
        },
        c: [{tag: 'x15:timelineStyles', $: {defaultTimelineStyle: 'TimeSlicerStyleLight1'}}],
      },
    ],
  }),
};

// the stylemanager mock acts like StyleManager except that it always returns 0 or {} for a cell
class StylesXformMock extends StylesXform {
  constructor() {
    super();

    this.model = {
      styles: [{numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0}],
      numFmts: [],
      fonts: [{size: 11, color: {theme: 1}, name: 'Calibri', family: 2, scheme: 'minor'}],
      borders: [{}],
      fills: [
        {type: 'pattern', pattern: 'none'},
        {type: 'pattern', pattern: 'gray125'},
      ],
      dxfs: [],
    };
    this._numFmtIds = new Map();
  }

  // =========================================================================
  // Style Manager Interface

  useFile(file) {
    this.owner = file;
  }

  // A rule or a table is nothing without its style, so these are written: they are not of a cell
  _addNumFmtStr(formatCode) {
    const known = lazy.NumFmtXform.getDefaultFmtId(formatCode);
    if (known !== undefined) return known;
    if (!this._numFmtIds.has(formatCode)) {
      const id = NUMFMT_BASE + this.model.numFmts.length;
      this._numFmtIds.set(formatCode, id);
      this.model.numFmts.push({id, formatCode});
    }
    return this._numFmtIds.get(formatCode);
  }

  render(xmlStream, model) {
    if (this.owner) this.model.fonts[0] = lazy.DefaultFont.defaultFontOf(this.owner.defaultFont);
    super.render(xmlStream, model);
  }

  // override normal behaviour - consume and dispose
  parseStream(stream) {
    stream.autodrain();
    return Promise.resolve();
  }

  // add a cell's style model to the collection
  // each style property is processed and cross-referenced, etc.
  // the styleId is returned. Note: cellType is used when numFmt not defined
  addStyleModel(model, cellType) {
    switch (cellType) {
      case lazy.Enums.ValueType.Date:
        return this.dateStyleId;
      default:
        return 0;
    }
  }

  addNewStyle(model, cellType) {
    return this.addStyleModel(model, cellType);
  }

  get dateStyleId() {
    if (!this._dateStyleId) {
      const dateStyle = {
        numFmtId: lazy.NumFmtXform.getDefaultFmtId('mm-dd-yy'),
      };
      this._dateStyleId = this.model.styles.length;
      this.model.styles.push(dateStyle);
    }
    return this._dateStyleId;
  }

  // given a styleId (i.e. s="n"), get the cell's style model
  // objects are shared where possible.
  getStyleModel(/* id */) {
    return {};
  }
}

StylesXform.Mock = StylesXformMock;

module.exports = StylesXform;
