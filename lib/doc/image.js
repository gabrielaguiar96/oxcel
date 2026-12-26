const lazy = require('../utils/lazy')({
  colCache: () => require('../utils/col-cache'),
  Anchor: () => require('./anchor'),
});

class Image {
  constructor(worksheet, model) {
    this.worksheet = worksheet;
    this.model = model;
  }

  get model() {
    const model = this._model;
    // the picture itself, for a sheet of another workbook. See Worksheet._adoptMedia
    const {workbook} = this.worksheet || {};
    const medium = workbook && workbook.media && workbook.media[this.imageId];
    if (this.look && this.look.svgId !== undefined && workbook && workbook.media) {
      Object.defineProperty(model, 'svg', {value: workbook.media[this.look.svgId]});
    }
    return medium ? Object.defineProperty(model, 'medium', {value: medium}) : model;
  }

  get _model() {
    switch (this.type) {
      case 'background':
        return {
          type: this.type,
          imageId: this.imageId,
        };
      case 'image': {
        const {br, ext} = this.range;
        // a size that changed since the file was read counts more than the end
        const isResized =
          br && this._size && ext && (ext.width !== this._size.width || ext.height !== this._size.height);
        const model = {
          type: this.type,
          imageId: this.imageId,
          hyperlinks: this.range.hyperlinks,
          range: {
            tl: this.range.tl.model,
            br: isResized ? undefined : br && br.model,
            ext: this.range.ext,
            editAs: this.range.editAs,
          },
        };
        if (this.isInShape) model.isInShape = true;
        if (this.macro) model.macro = this.macro;
        if (this.look) model.look = this.look;
        return model;
      }
      default:
        throw new Error('Invalid Image Type');
    }
  }

  set model({type, imageId, range, hyperlinks, isInShape, macro, look}) {
    this.type = type;
    this.imageId = imageId;
    // a part of a group or another shape that is kept as it is, so it is not written on its own
    if (isInShape) this.isInShape = true;
    if (macro) this.macro = macro;
    // how the file shows it: its name and text, how it is turned and cut, its border
    if (look) this.look = look;

    if (type === 'image') {
      if (typeof range === 'string') {
        const decoded = lazy.colCache.decode(range);
        this.range = {
          tl: new lazy.Anchor(this.worksheet, {col: decoded.left, row: decoded.top}, -1),
          br: new lazy.Anchor(this.worksheet, {col: decoded.right, row: decoded.bottom}, 0),
          editAs: 'oneCell',
        };
      } else {
        this.range = {
          tl: new lazy.Anchor(this.worksheet, range.tl, 0),
          br: range.br && new lazy.Anchor(this.worksheet, range.br, 0),
          ext: range.ext,
          editAs: range.editAs,
          hyperlinks: hyperlinks || range.hyperlinks,
        };
        if (range.br && range.ext) this._size = {width: range.ext.width, height: range.ext.height};
      }
    }
  }
}

module.exports = Image;
