const utils = require('../../../utils/utils');
const {linkOf} = require('../../hyperlinks');
const BaseXform = require('../base-xform');
const Cell = require('../../../doc/cell');
const Enums = require('../../../doc/enums');
const colCache = require('../../../utils/col-cache');

const lazy = require('../../../utils/lazy')({
  Range: () => require('../../../doc/range'),
  SharedFormula: () => require('../../../utils/shared-formula'),
  RichTextXform: () => require('../strings/rich-text-xform'),
  UnknownXform: () => require('../unknown-xform'),
  FilledCells: () => require('../../filled-cells'),
});

const {EMPTY_TEXT} = Cell;

function getValueType(v) {
  if (v === null || v === undefined) {
    return Enums.ValueType.Null;
  }
  if (v instanceof String || typeof v === 'string') {
    return Enums.ValueType.String;
  }
  if (typeof v === 'number') {
    return Enums.ValueType.Number;
  }
  if (typeof v === 'boolean') {
    return Enums.ValueType.Boolean;
  }
  if (v instanceof Date) {
    return Enums.ValueType.Date;
  }
  if (v.text && v.hyperlink) {
    return Enums.ValueType.Hyperlink;
  }
  if (v.formula) {
    return Enums.ValueType.Formula;
  }
  if (v.error) {
    return Enums.ValueType.Error;
  }
  throw new Error('I could not understand type of value');
}

const isSharedText = ({type, ssId, extras, formula, sharedFormula}) =>
  ssId !== undefined &&
  !extras &&
  !formula &&
  !sharedFormula &&
  (type === Enums.ValueType.Hyperlink || type === Enums.ValueType.RichText || type === Enums.ValueType.String);

// A link can be in a cell with a number, a date, true or an error, and that value stays what it is
const isLinkedValue = ({type, text, formula, sharedFormula}) =>
  type === Enums.ValueType.Hyperlink &&
  !formula &&
  !sharedFormula &&
  (typeof text === 'number' || typeof text === 'boolean' || text instanceof Date || !!(text && text.error));

function getEffectiveCellType(cell) {
  if (isLinkedValue(cell)) return getValueType(cell.text);
  switch (cell.type) {
    case Enums.ValueType.Formula:
      return getValueType(cell.result);
    default:
      return cell.type;
  }
}

const isThere = value => value !== undefined && value !== null;

// the result of a formula has no fonts
const textOf = value => (value && value.richText ? value.richText.map(({text}) => text).join('') : value);

// Excel has no such numbers, and does not open a file with them
const isNoNumber = value =>
  (typeof value === 'number' && !Number.isFinite(value)) ||
  (value instanceof Date && Number.isNaN(utils.dateToExcel(value)));

// the attributes of a what-if data table: where its inputs are, and which way it goes
const DATA_TABLE = ['dt2D', 'dtr', 'del1', 'del2', 'r1', 'r2', 'ca'];

// If the streaming writer already gave the row of `master` away. Then nothing changes its range
const isWritten = (master, address) =>
  colCache.decodeAddress(master.address).row < colCache.decodeAddress(address).row;

const isInRange = ({shareType, ref}, address) => {
  if (shareType !== 'shared' || !ref) return false;
  const {row, col} = colCache.decodeAddress(address);
  const range = new lazy.Range(ref);
  return row >= range.top && row <= range.bottom && col >= range.left && col <= range.right;
};

// The formula in the file, if it is another one: a sheet has a new name, or is gone. The model is the one of the
// cell, and the user can see it
const IN_FILE = Symbol('the formula in the file');

// True for a cell that the formula of another one fills. Its text is not a shared one, and has no fonts. The model
// is the one of the cell, so its value stays. See ../../filled-cells.js
const FILLED = Symbol('filled by the formula of another cell');
const lookIfFilled = (model, {filled}) => {
  if (model[FILLED]) delete model[FILLED];
  if (!filled) return false;
  const {row, col} = colCache.decodeAddress(model.address);
  if (!filled.has(row, col)) return false;
  model.ssId = undefined;
  model[FILLED] = true;
  return true;
};

// a date without a format gets the usual one
const formatOf = ({style}) => (style && style.numFmt) || utils.DATE_FORMAT;

// a cell whose formula is that of another one
const isSharedNumber = ({type, sharedFormula, formula, shareType, si, extras, result, [IN_FILE]: inFile}) =>
  type === Enums.ValueType.Formula &&
  !!sharedFormula &&
  !formula &&
  !shareType &&
  si !== undefined &&
  !extras &&
  !inFile &&
  typeof result === 'number' &&
  Number.isFinite(result);

// the text of a <v> or an <f>
const leafText = (xmlStream, name, attributes, text) => {
  if (typeof text !== 'string') xmlStream.leafNode(name, attributes, text);
  else {
    const all = utils.isSpaced(text) ? {...attributes, 'xml:space': 'preserve'} : attributes;
    xmlStream.leafNode(name, all, utils.escapeCodes(text));
  }
};

class CellXform extends BaseXform {
  // few files have one
  get richTextXForm() {
    if (!this._richTextXForm) this._richTextXForm = new lazy.RichTextXform();
    return this._richTextXForm;
  }

  get tag() {
    return 'c';
  }

  prepare(model, options) {
    const styleId = options.styles.addStyleModel(model.style || {}, getEffectiveCellType(model));
    if (styleId) {
      model.styleId = styleId;
    }

    if (model.comment) {
      options.comments.push({...model.comment, ref: model.address});
    }

    switch (model.type) {
      case Enums.ValueType.String:
      case Enums.ValueType.RichText:
        if (!lookIfFilled(model, options) && options.sharedStrings) {
          model.ssId = options.sharedStrings.add(model.value);
        }
        break;

      case Enums.ValueType.Date:
      case Enums.ValueType.Error:
        this.prepareValue(model, model, options);
        break;

      case Enums.ValueType.Hyperlink:
        // the text of a formula is its result
        if (model.formula || model.sharedFormula) this.prepareFormula(model, options);
        else if (isLinkedValue(model)) {
          this.prepareValue(model, {type: getValueType(model.text), value: model.text}, options);
        } else if (!lookIfFilled(model, options) && options.sharedStrings && isThere(model.text)) {
          model.ssId = options.sharedStrings.add(model.text);
        }
        options.hyperlinks.push({
          address: model.address,
          target: options.isStream && options.sheetNames ? options.sheetNames.link(model.hyperlink) : model.hyperlink,
          tooltip: model.tooltip,
        });
        break;

      case Enums.ValueType.Merge:
        options.merges.add(model);
        if (model.covered) {
          model.inner = {...model.covered, address: model.address, style: model.style};
          this.prepare(model.inner, options);
        }
        break;

      case Enums.ValueType.Formula:
        this.prepareFormula(model, options);
        break;

      default:
        break;
    }
  }

  // of a date or an error
  prepareValue(model, {type, value}, options) {
    if (type === Enums.ValueType.Date && options.date1904) model.date1904 = true;
    if (type === Enums.ValueType.Error) {
      // a picture in the cell, see ../../cell-pictures.js. The streaming writer has none
      const isKept = !!model.extras && !!model.extras.vm;
      const vm = options.cellPictures && !isKept ? options.cellPictures.add(value) : undefined;
      if (vm || model.vm) model.vm = vm;
    }
  }

  prepareFormula(model, options) {
    if (options.lostFormulas && this._prepareLost(model, options)) return;
    this._prepareFormula(model, options);
    if (model[IN_FILE]) delete model[IN_FILE];
    const {sheetNames, written} = options;
    const found = sheetNames && model.formula ? sheetNames.look(model.formula) : undefined;
    if (written && !written.hasNames) written.add(found ? found.text : model.formula);
    if (!sheetNames) return;
    if (model.formula) {
      if (found.text !== model.formula) model[IN_FILE] = found;
    } else {
      // its formula is that of another cell
      const {isLost} = (options.formulae[model.sharedFormula] || {})[IN_FILE] || {};
      if (isLost) model[IN_FILE] = {isLost};
    }
  }

  // True if the file has only the last value, or a formula that can no longer be shared.
  // See ../../keep/lost-formulas.js
  _prepareLost(model, options) {
    const {formulae} = options;
    const master = model.formula ? undefined : formulae[model.sharedFormula];
    if (master && !(master[IN_FILE] && master[IN_FILE].isValue)) return false;
    const {address} = model;
    const text = master ? lazy.SharedFormula.slideFormula(master.formula, master.address, address) : model.formula;
    if (!text) return false;
    const known = model.type === Enums.ValueType.Hyperlink ? model.text : model.result;
    const value = known === undefined && model[EMPTY_TEXT] ? '' : known;
    // nothing is there in place of the formula
    if (value === undefined || value === null) {
      if (!master) return false;
      model.si = undefined;
      model[IN_FILE] = {text: options.sheetNames ? options.sheetNames.formula(text) : text};
      return true;
    }
    if (!CellXform.isLost(text, options)) return false;
    const inner = {address, style: model.style, type: getValueType(value), value};
    this.prepare(inner, options);
    CellXform.loseFormula(model, options, inner);
    options.lostFormulas.add(address, text);
    return true;
  }

  _prepareFormula(model, options) {
    if (options.date1904) {
      // in case valueType is date
      model.date1904 = true;
    }

    // see ../../dynamic-arrays.js. Who has no list cannot write one
    model.cm = undefined;
    if (model.isDynamic && model.shareType === 'array' && options.dynamicArrays) {
      model.cm = options.dynamicArrays.use();
    }

    if (model.shareType === 'array' || model.shareType === 'dataTable') lazy.FilledCells.note(model, options);

    // the model may have the number of the last time
    model.si = model.shareType === 'shared' ? options.siFormulae++ : undefined;

    if (model.formula) {
      options.formulae[model.address] = model;
    } else if (model.sharedFormula) {
      const master = options.formulae[model.sharedFormula];
      if (!master) {
        throw new Error(
          `Shared Formula master must exist above and or left of clone for cell ${model.address}`
        );
      }
      if (options.isStream && isWritten(master, model.address) && !isInRange(master, model.address)) {
        // it cannot take part in the formula of the master, so it gets one of its own
        model.formula = lazy.SharedFormula.slideFormula(master.formula, master.address, model.address);
        return;
      }
      if (master.si === undefined) {
        master.shareType = 'shared';
        master.si = options.siFormulae++;
        master.range = new lazy.Range(master.address, model.address);
      } else if (master.range) {
        master.range.expandToAddress(model.address);
      }
      model.si = master.si;
    }
  }

  renderFormula(xmlStream, model) {
    let attrs = null;
    switch (model.shareType) {
      case 'shared':
        attrs = {
          t: 'shared',
          ref: model.ref || model.range.range,
          si: model.si,
        };
        break;

      case 'array':
        attrs = {
          t: 'array',
          ref: model.ref,
        };
        if (model.cm && !(model.extras && model.extras.cm)) xmlStream.addAttribute('cm', model.cm);
        break;

      case 'dataTable':
        attrs = {t: 'dataTable', ref: model.ref, ...model.dataTable};
        break;

      default:
        if (model.si !== undefined) {
          attrs = {
            t: 'shared',
            si: model.si,
          };
        }
        break;
    }

    const {text: formula, isLost} = model[IN_FILE] || {text: model.formula};
    const isEmptyText = model[EMPTY_TEXT] && model.result === undefined;
    const known = isEmptyText ? '' : model.result;
    const result = isLost ? undefined : known;
    // without a result, Excel finds it
    switch (isNoNumber(result) ? Enums.ValueType.Null : getValueType(result)) {
      case Enums.ValueType.Null: // ?
        leafText(xmlStream, 'f', attrs, formula);
        break;

      case Enums.ValueType.String:
        // oddly, formula results don't ever use shared strings
        xmlStream.addAttribute('t', 'str');
        leafText(xmlStream, 'f', attrs, formula);
        leafText(xmlStream, 'v', null, result);
        break;

      case Enums.ValueType.Number:
        leafText(xmlStream, 'f', attrs, formula);
        xmlStream.leafNode('v', null, model.result);
        break;

      case Enums.ValueType.Boolean:
        xmlStream.addAttribute('t', 'b');
        leafText(xmlStream, 'f', attrs, formula);
        xmlStream.leafNode('v', null, model.result ? 1 : 0);
        break;

      case Enums.ValueType.Error:
        xmlStream.addAttribute('t', 'e');
        leafText(xmlStream, 'f', attrs, formula);
        xmlStream.leafNode('v', null, model.result.error);
        break;

      case Enums.ValueType.Date:
        leafText(xmlStream, 'f', attrs, formula);
        xmlStream.leafNode('v', null, utils.toNumber(model.result, model.date1904, formatOf(model)));
        break;

      // case Enums.ValueType.Hyperlink: // ??
      // case Enums.ValueType.Formula:
      default:
        throw new Error('I could not understand type of value');
    }
  }

  // The XML of most of the ones that come here, made at once, or undefined: a link or a text with formats, and a
  // number of a shared formula
  quickXml(model) {
    if (isLinkedValue(model)) return undefined;
    const {address, styleId} = model;
    const style = styleId ? ` s="${styleId}"` : '';
    if (isSharedText(model)) return `<c r="${address}"${style} t="s"><v>${model.ssId}</v></c>`;
    if (!isSharedNumber(model)) return undefined;
    return `<c r="${address}"${style}><f t="shared" si="${model.si}"/><v>${model.result}</v></c>`;
  }

  render(xmlStream, model) {
    if (model.type === Enums.ValueType.Merge && model.inner) {
      this.render(xmlStream, {...model.inner, extras: model.extras});
      return;
    }
    if (model[IN_FILE] && model[IN_FILE].isValue) {
      this.render(xmlStream, {...model[IN_FILE].inner, extras: model.extras});
      return;
    }
    if (isLinkedValue(model)) {
      this.render(xmlStream, {...model, type: getValueType(model.text), value: model.text});
      return;
    }
    if (model.type === Enums.ValueType.Null && !model.styleId) {
      // if null and no style, exit
      return;
    }

    const quick = this.quickXml(model);
    if (quick) {
      xmlStream.writeXml(quick);
      return;
    }

    xmlStream.openNode('c');
    xmlStream.addAttribute('r', model.address);

    if (model.styleId) {
      xmlStream.addAttribute('s', model.styleId);
    }
    // what came with a file. See ../../keep/cells.js
    if (model.extras) xmlStream.addAttributes(model.extras);

    if (isNoNumber(model.value)) {
      xmlStream.addAttribute('t', 'e');
      xmlStream.leafNode('v', null, '#NUM!');
      xmlStream.closeNode();
      return;
    }

    switch (model.type) {
      case Enums.ValueType.Null:
        break;

      case Enums.ValueType.Number:
        xmlStream.leafNode('v', null, model.value);
        break;

      case Enums.ValueType.Boolean:
        xmlStream.addAttribute('t', 'b');
        xmlStream.leafNode('v', null, model.value ? '1' : '0');
        break;

      case Enums.ValueType.Error:
        xmlStream.addAttribute('t', 'e');
        if (model.vm) xmlStream.addAttribute('vm', model.vm);
        xmlStream.leafNode('v', null, model.value.error);
        break;

      case Enums.ValueType.String:
      case Enums.ValueType.RichText:
        if (model.ssId !== undefined) {
          xmlStream.addAttribute('t', 's');
          xmlStream.leafNode('v', null, model.ssId);
        } else if (model.value && model.value.richText && !model[FILLED]) {
          xmlStream.addAttribute('t', 'inlineStr');
          xmlStream.openNode('is');
          model.value.richText.forEach(text => {
            this.richTextXForm.render(xmlStream, text);
          });
          xmlStream.closeNode('is');
        } else {
          xmlStream.addAttribute('t', 'str');
          leafText(xmlStream, 'v', null, textOf(model.value));
        }
        break;

      case Enums.ValueType.Date:
        xmlStream.leafNode('v', null, utils.toNumber(model.value, model.date1904, formatOf(model)));
        break;

      case Enums.ValueType.Hyperlink:
        if (model.formula || model.sharedFormula) {
          this.renderFormula(xmlStream, {...model, result: model.text});
        } else if (model.ssId !== undefined) {
          xmlStream.addAttribute('t', 's');
          xmlStream.leafNode('v', null, model.ssId);
        } else {
          xmlStream.addAttribute('t', 'str');
          leafText(xmlStream, 'v', null, textOf(model.text));
        }
        break;

      case Enums.ValueType.Formula:
        this.renderFormula(xmlStream, model);
        break;

      case Enums.ValueType.Merge:
        // nothing to add
        break;

      default:
        break;
    }

    xmlStream.closeNode(); // </c>
  }

  parseOpen(node) {
    if (this.unknown) {
      this.unknown.parseOpen(node);
      return true;
    }
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case 'c':
        // const address = colCache.decodeAddress(node.attributes.r);
        this.model = {
          address: node.attributes.r,
        };
        this.t = node.attributes.t;
        this.cm = node.attributes.cm;
        this.hasValue = false;
        if (node.attributes.s) {
          this.model.styleId = parseInt(node.attributes.s, 10);
        }
        return true;

      case 'f':
        this.currentNode = 'f';
        this.model.si = node.attributes.si;
        this.model.shareType = node.attributes.t;
        this.model.ref = node.attributes.ref;
        if (this.cm && node.attributes.t === 'array') this.model.cm = +this.cm;
        if (node.attributes.t === 'dataTable') {
          this.model.dataTable = {};
          DATA_TABLE.forEach(name => {
            if (node.attributes[name] !== undefined) this.model.dataTable[name] = node.attributes[name];
          });
        }
        return true;

      case 'v':
        this.currentNode = 'v';
        this.hasValue = true;
        return true;

      case 't':
        this.currentNode = 't';
        return true;

      case 'r':
        this.parser = this.richTextXForm;
        this.parser.parseOpen(node);
        return true;

      case 'is':
        return true;

      default:
        // phonetic text, extensions
        this.unknown = new lazy.UnknownXform();
        this.unknown.parseOpen(node);
        return true;
    }
  }

  parseText(text) {
    if (this.unknown) return;
    if (this.parser) {
      this.parser.parseText(text);
      return;
    }
    switch (this.currentNode) {
      case 'f':
        this.model.formula = this.model.formula ? this.model.formula + text : text;
        break;
      case 'v':
      case 't':
        if (this.model.value && this.model.value.richText) {
          this.model.value.richText.text = this.model.value.richText.text
            ? this.model.value.richText.text + text
            : text;
        } else {
          this.model.value = this.model.value ? this.model.value + text : text;
        }
        break;
      default:
        break;
    }
  }

  parseClose(name) {
    if (this.unknown) {
      if (!this.unknown.parseClose(name)) this.unknown = undefined;
      return true;
    }
    switch (name) {
      case 'c': {
        const {model} = this;

        // first guess on cell type
        if (model.formula || model.shareType) {
          model.type = Enums.ValueType.Formula;
          if (model.formula) model.formula = utils.decodeCodes(model.formula);
          if (model.value) {
            if (this.t === 'str') {
              model.result = utils.decodeCodes(model.value);
            } else if (this.t === 'b') {
              model.result = utils.parseCellBoolean(model.value);
            } else if (this.t === 'e') {
              model.result = {error: model.value};
            } else if (this.t === 'd') {
              model.result = utils.parseIsoDate(model.value);
            } else if (this.t === 's') {
              // Excel does not write this. See reconcile
              model.ssId = parseInt(model.value, 10);
            } else if (this.t === 'inlineStr') {
              const {value} = model;
              model.result = typeof value === 'string' ? utils.decodeCodes(value) : textOf(value);
            } else {
              model.result = parseFloat(model.value);
            }
            model.value = undefined;
          } else if (this.t === 'str' && this.hasValue) {
            if (Cell.keepsEmptyResults) model.result = '';
            else model[EMPTY_TEXT] = true;
          }
        } else if (model.value !== undefined) {
          switch (this.t) {
            case 's':
              model.type = Enums.ValueType.String;
              model.value = parseInt(model.value, 10);
              break;
            case 'str':
              model.type = Enums.ValueType.String;
              model.value = utils.decodeCodes(model.value);
              break;
            case 'inlineStr':
              model.type = Enums.ValueType.String;
              if (typeof model.value === 'string') model.value = utils.decodeCodes(model.value);
              break;
            case 'b':
              model.type = Enums.ValueType.Boolean;
              model.value = utils.parseCellBoolean(model.value);
              break;
            case 'e':
              model.type = Enums.ValueType.Error;
              model.value = {error: model.value};
              break;
            case 'd':
              model.value = utils.parseIsoDate(model.value);
              model.type = getValueType(model.value);
              break;
            default:
              model.type = Enums.ValueType.Number;
              model.value = parseFloat(model.value);
              break;
          }
        } else if (model.styleId) {
          model.type = Enums.ValueType.Null;
        } else {
          model.type = Enums.ValueType.Merge;
        }
        return false;
      }

      case 'f':
      case 'v':
      case 'is':
        this.currentNode = undefined;
        return true;

      case 't':
        if (this.parser) {
          this.parser.parseClose(name);
          return true;
        }
        this.currentNode = undefined;
        return true;

      case 'r':
        // there may be a <t> before
        if (typeof this.model.value === 'string') {
          this.model.value = {richText: [{text: this.model.value}]};
        }
        this.model.value = this.model.value || {};
        this.model.value.richText = this.model.value.richText || [];
        this.model.value.richText.push(this.parser.model);
        this.parser = undefined;
        this.currentNode = undefined;
        return true;

      default:
        if (this.parser) {
          this.parser.parseClose(name);
          return true;
        }
        return false;
    }
  }

  reconcile(model, options) {
    const {styleId, type} = model;
    let style;
    if (styleId) {
      style = options.styles && options.styles.getStyleModel(styleId);
    } else if (options.zeroStyle && type !== Enums.ValueType.Null && type !== Enums.ValueType.Merge) {
      style = options.zeroStyle;
    }
    if (style) {
      model.style = style;
    }
    if (model.styleId !== undefined) {
      model.styleId = undefined;
    }

    switch (model.type) {
      case Enums.ValueType.String:
        if (typeof model.value === 'number') {
          if (options.sharedStrings) {
            model.value = options.sharedStrings.getString(model.value);
          }
        }
        if (model.value.richText) {
          model.type = Enums.ValueType.RichText;
        }
        break;

      case Enums.ValueType.Number:
        if (style && utils.isDateFmt(style.numFmt)) {
          model.type = Enums.ValueType.Date;
          model.value = utils.toDate(model.value, options.date1904, style.numFmt);
        }
        break;

      case Enums.ValueType.Formula:
        if (model.cm !== undefined) {
          if (options.dynamicArrays && options.dynamicArrays.has(model.cm)) model.isDynamic = true;
          model.cm = undefined;
        }
        if (model.ssId !== undefined) {
          if (options.sharedStrings) model.result = textOf(options.sharedStrings.getString(model.ssId, true));
          model.ssId = undefined;
        }
        if (typeof model.result === 'number' && style && utils.isDateFmt(style.numFmt)) {
          model.result = utils.toDate(model.result, options.date1904, style.numFmt);
        }
        if (model.shareType === 'shared') {
          if (model.ref) {
            // master
            options.formulae[model.si] = model.address;
          } else {
            // slave
            model.sharedFormula = options.formulae[model.si];
            if (!model.sharedFormula && !model.formula && options.damage) {
              options.damage.loseFormulas('formulas.shared', options.sheetName);
            }
            delete model.shareType;
          }
          delete model.si;
        }
        break;

      default:
        break;
    }

    // look for hyperlink
    const link = linkOf(options, model.address, model.type);
    if (link) {
      if (model.type === Enums.ValueType.Formula) {
        model.text = model.result;
        model.result = undefined;
      } else {
        model.text = model.value;
        model.value = undefined;
      }
      model.type = Enums.ValueType.Hyperlink;
      model.hyperlink = link.hyperlink;
      if (link.tooltip) model.tooltip = link.tooltip;
    }

    const comment = options.commentsMap && options.commentsMap[model.address];
    if (comment) {
      model.comment = comment;
    }
  }
}

// True if the file cannot have this formula. See ../../keep/lost-formulas.js
CellXform.isLost = (text, {sheetNames, lostFormulas}) => {
  const {unsure} = sheetNames ? sheetNames.count : {};
  const isLost = lostFormulas.has(sheetNames ? sheetNames.formula(text) : text);
  // who looks at it again counts it
  if (sheetNames) sheetNames.count.unsure = unsure;
  return isLost;
};

// The cells that have the same formula have to know
CellXform.loseFormula = (model, {formulae}, inner) => {
  model[IN_FILE] = {isValue: true, inner};
  formulae[model.address] = model;
};

module.exports = CellXform;
