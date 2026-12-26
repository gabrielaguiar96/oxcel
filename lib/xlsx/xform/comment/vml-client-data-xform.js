const colCache = require('../../../utils/col-cache');
const BaseXform = require('../base-xform');

const VmlAnchorXform = require('./vml-anchor-xform');
const VmlProtectionXform = require('./style/vml-protection-xform');
const VmlPositionXform = require('./style/vml-position-xform');

const POSITION_TYPE = ['twoCells', 'oneCells', 'absolute'];

class VmlClientDataXform extends BaseXform {
  constructor() {
    super();
    this.map = {
      'x:Anchor': new VmlAnchorXform(),
      'x:Locked': new VmlProtectionXform({tag: 'x:Locked'}),
      'x:LockText': new VmlProtectionXform({tag: 'x:LockText'}),
      'x:SizeWithCells': new VmlPositionXform({tag: 'x:SizeWithCells'}),
      'x:MoveWithCells': new VmlPositionXform({tag: 'x:MoveWithCells'}),
      // where the note is
      'x:Visible': new VmlProtectionXform({tag: 'x:Visible'}),
      'x:Row': new VmlProtectionXform({tag: 'x:Row'}),
      'x:Column': new VmlProtectionXform({tag: 'x:Column'}),
    };
    this._all = Object.values(this.map);
  }

  reset() {
    this.model = null;
    // the shape before it may have had them
    for (const xform of this._all) {
      xform.model = null;
      if (xform instanceof VmlProtectionXform) xform.text = undefined;
    }
    this.map['x:Anchor'].text = undefined;
  }

  get tag() {
    return 'x:ClientData';
  }

  render(xmlStream, model) {
    const {editAs, visible} = model.note;
    const protection = model.note.protection || {};
    xmlStream.openNode(this.tag, {ObjectType: 'Note'});
    this.map['x:MoveWithCells'].render(xmlStream, editAs, POSITION_TYPE);
    this.map['x:SizeWithCells'].render(xmlStream, editAs, POSITION_TYPE);
    this.map['x:Anchor'].render(xmlStream, model);
    this.map['x:Locked'].render(xmlStream, protection.locked);
    xmlStream.leafNode('x:AutoFill', null, 'False');
    this.map['x:LockText'].render(xmlStream, protection.lockText);
    xmlStream.leafNode('x:Row', null, model.refAddress.row - 1);
    xmlStream.leafNode('x:Column', null, model.refAddress.col - 1);
    if (visible) xmlStream.leafNode('x:Visible');
    xmlStream.closeNode();
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.reset();
        this.model = {
          isNote: node.attributes.ObjectType === 'Note',
          anchor: [],
          protection: {},
          editAs: '',
        };
        break;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        break;
    }
    return true;
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        this.normalizeModel();
        return false;
      default:
        return true;
    }
  }

  normalizeModel() {
    const position = Object.assign(
      {},
      this.map['x:MoveWithCells'].model,
      this.map['x:SizeWithCells'].model
    );
    const len = Object.keys(position).length;
    const [row, column] = ['x:Row', 'x:Column'].map(tag => parseInt(this.map[tag].text, 10));
    if (row >= 0 && row < 1048576 && column >= 0 && column < 16384) {
      this.model.cell = colCache.encodeAddress(row + 1, column + 1);
    }
    const visible = this.map['x:Visible'].text;
    if (visible !== undefined && !/^(f|false|0)$/i.test(visible.trim())) this.model.visible = true;
    this.model.editAs = POSITION_TYPE[len];
    this.model.anchor = this.map['x:Anchor'].text;
    this.model.protection.locked = this.map['x:Locked'].text;
    this.model.protection.lockText = this.map['x:LockText'].text;
  }
}

module.exports = VmlClientDataXform;
