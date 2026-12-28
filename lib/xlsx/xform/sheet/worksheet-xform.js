const BaseXform = require('../base-xform');
const lazy = require('../../../utils/lazy')({
  RelType: () => require('../../rel-type'),
  findMedium: () => require('../../find-medium'),
  Hyperlinks: () => require('../../hyperlinks'),
  ListXform: () => require('../list-xform'),
  RowXform: () => require('./row-xform'),
  ColXform: () => require('./col-xform'),
  DimensionXform: () => require('./dimension-xform'),
  HyperlinkXform: () => require('./hyperlink-xform'),
  MergeCellXform: () => require('./merge-cell-xform'),
  DataValidationsXform: () => require('./data-validations-xform'),
  Rules: () => require('./cf/rules'),
  SheetPropertiesXform: () => require('./sheet-properties-xform'),
  SheetFormatPropertiesXform: () => require('./sheet-format-properties-xform'),
  SheetViewXform: () => require('./sheet-view-xform'),
  SheetProtectionXform: () => require('./sheet-protection-xform'),
  PageMarginsXform: () => require('./page-margins-xform'),
  PageSetupXform: () => require('./page-setup-xform'),
  PrintOptionsXform: () => require('./print-options-xform'),
  AutoFilterXform: () => require('./auto-filter-xform'),
  PictureXform: () => require('./picture-xform'),
  DrawingXform: () => require('./drawing-xform'),
  TablePartXform: () => require('./table-part-xform'),
  RowBreaksXform: () => require('./row-breaks-xform'),
  HeaderFooterXform: () => require('./header-footer-xform'),
  ConditionalFormattingsXform: () => require('./cf/conditional-formattings-xform'),
  ExtListXform: () => require('./ext-lst-xform'),
  Writer: () => require('./worksheet-writer'),
});

const isAny = list => !!list && list.length > 0;

// by address, for a sheet without links or notes
const NO_CELLS = Object.freeze(Object.create(null));

const mergeRule = (rule, extRule) => {
  Object.keys(extRule).forEach(key => {
    const value = rule[key];
    const extValue = extRule[key];
    if (value === undefined && extValue !== undefined) {
      rule[key] = extValue;
    }
  });
  if (rule.type === 'dataBar') {
    // Excel takes the lengths of the extensions, and only they know a limit that Excel finds
    const {cfvo, minLength, maxLength} = extRule;
    Object.assign(rule, {minLength, maxLength});
    if (cfvo && cfvo.some(lazy.Rules.isAuto)) rule.cfvo = cfvo;
  }
};

const mergeConditionalFormattings = (model, extModel) => {
  // conditional formattings are rendered in worksheet.conditionalFormatting and also in
  // worksheet.extLst.ext.x14:conditionalFormattings
  // some (e.g. dataBar) are even spread across both!
  if (!extModel || !extModel.length) {
    return model;
  }
  if (!model || !model.length) {
    return extModel;
  }

  // index model rules by x14Id
  // the keys are text from the file: one like __proto__ must not find what all objects have
  const cfMap = Object.create(null);
  const ruleMap = Object.create(null);
  model.forEach(cf => {
    cfMap[cf.ref] = cf;
    cf.rules.forEach(rule => {
      const {x14Id} = rule;
      if (x14Id) {
        ruleMap[x14Id] = rule;
      }
    });
  });

  extModel.forEach(extCf => {
    extCf.rules.forEach(extRule => {
      const rule = ruleMap[extRule.x14Id];
      if (rule) {
        // merge with matching rule
        mergeRule(rule, extRule);
      } else if (cfMap[extCf.ref]) {
        // reuse existing cf ref
        cfMap[extCf.ref].rules.push(extRule);
      } else {
        // create new cf
        model.push({
          ref: extCf.ref,
          rules: [extRule],
        });
      }
    });
  });

  // need to cope with rules in extModel that don't exist in model
  return model;
};

// Gives each note the shape that is for its cell. The drawing has the controls of the sheet too
const addShapes = (comments, all) => {
  const byCell = new Map();
  const shapes = all.filter(({isNote}) => isNote);
  shapes.forEach(shape => shape.cell && byCell.set(shape.cell, shape));
  comments.forEach((comment, index) => {
    // shapes that do not say their cell are in the order of the notes
    const shape = byCell.size ? byCell.get(comment.ref) : shapes[index];
    if (!shape) return;
    comment.note = {...comment.note};
    for (const key of Object.keys(shape)) {
      if (key !== 'isNote' && key !== 'cell') comment.note[key] = shape[key];
    }
  });
};

// what a picture of a file has and the API does not know. It is written again
const LOOK = ['name', 'descr', 'title', 'decorative', 'hidden', 'rot', 'flipH', 'flipV', 'shape', 'crop', 'effects', 'clientData', 'fPublished'];

const Children = BaseXform.lazyMap({
  sheetPr: () => new lazy.SheetPropertiesXform(),
  dimension: () => new lazy.DimensionXform(),
  sheetViews: () => new lazy.ListXform({
    tag: 'sheetViews',
    count: false,
    childXform: new lazy.SheetViewXform(),
  }),
  sheetFormatPr: () => new lazy.SheetFormatPropertiesXform(),
  cols: () => new lazy.ListXform({tag: 'cols', count: false, childXform: new lazy.ColXform()}),
  sheetData: ({maxRows, maxCols}) => new lazy.ListXform({
    tag: 'sheetData',
    count: false,
    empty: true,
    childXform: new lazy.RowXform({maxItems: maxCols}),
    maxItems: maxRows,
  }),
  autoFilter: () => new lazy.AutoFilterXform(),
  mergeCells: () => new lazy.ListXform({tag: 'mergeCells', count: true, childXform: new lazy.MergeCellXform()}),
  rowBreaks: () => new lazy.RowBreaksXform(),
  hyperlinks: () => new lazy.ListXform({
    tag: 'hyperlinks',
    count: false,
    childXform: new lazy.HyperlinkXform(),
  }),
  pageMargins: () => new lazy.PageMarginsXform(),
  dataValidations: ({validationBudget}) => new lazy.DataValidationsXform(validationBudget),
  pageSetup: () => new lazy.PageSetupXform(),
  headerFooter: () => new lazy.HeaderFooterXform(),
  printOptions: () => new lazy.PrintOptionsXform(),
  picture: () => new lazy.PictureXform(),
  drawing: () => new lazy.DrawingXform(),
  legacyDrawing: () => new lazy.DrawingXform({tag: 'legacyDrawing'}),
  sheetProtection: () => new lazy.SheetProtectionXform(),
  tableParts: () => new lazy.ListXform({tag: 'tableParts', count: true, childXform: new lazy.TablePartXform()}),
  conditionalFormatting: () => new lazy.ConditionalFormattingsXform(),
  extLst: ({validationBudget}) => new lazy.ExtListXform({validationBudget}),
});
// what a sheet without any of them has
const NOTHING = {
  sheetPr: null,
  dimension: null,
  sheetViews: null,
  sheetFormatPr: null,
  cols: null,
  sheetData: null,
  autoFilter: null,
  mergeCells: null,
  rowBreaks: null,
  hyperlinks: null,
  pageMargins: null,
  dataValidations: null,
  pageSetup: null,
  headerFooter: null,
  printOptions: null,
  picture: null,
  drawing: null,
  legacyDrawing: null,
  sheetProtection: null,
  tableParts: null,
  conditionalFormatting: null,
  extLst: null,
};

class WorkSheetXform extends BaseXform {
  constructor(options) {
    super();

    const {maxRows, maxCols, ignoreNodes, validationBudget} = options || {};

    this.maxRows = maxRows;
    this.maxCols = maxCols;
    this.validationBudget = validationBudget;
    this.ignoreNodes = ignoreNodes || [];

    // most sheets need few of them
    this.map = new Children(this);
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    if (node.name === 'worksheet') {
      this._isReset = true;
      Object.values(BaseXform.madeIn(this.map)).forEach(xform => xform.reset());
      return true;
    }

    if (this.map[node.name] && !this.ignoreNodes.includes(node.name)) {
      this.parser = this.map[node.name];
      this.parser.parseOpen(node);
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
    // not quite sure how we get here with another one!
    if (name !== 'worksheet') return true;
    this._makeModel();
    return false;
  }

  // Not in `parseClose`, that each element of a sheet calls. And the models are taken at once: with a call for each of
  // them here, the engine of JavaScript took a long time to compile this, in a file with many sheets
  _makeModel() {
    const made = BaseXform.madeIn(this.map);
    const found = {...NOTHING};
    Object.keys(made).forEach(name => {
      found[name] = made[name].model;
    });

    const properties = found.sheetFormatPr || {};
    const {tabColor, outlineProperties, pageSetup: {fitToPage} = {}} = found.sheetPr || {};
    if (tabColor) properties.tabColor = tabColor;
    if (outlineProperties) properties.outlineProperties = outlineProperties;
    const start = lazy.PageSetupXform.startOf(fitToPage || false, found.pageMargins, found.pageSetup);
    const pageSetup = lazy.PageSetupXform.follow(found.pageSetup, Object.assign(start, found.printOptions));
    const extensions = found.extLst || {};
    let {dataValidations} = found;
    if (extensions['x14:dataValidations'] && !this.ignoreNodes.includes('dataValidations')) {
      dataValidations = {...dataValidations, ...extensions['x14:dataValidations']};
    }
    const conditionalFormattings = mergeConditionalFormattings(
      found.conditionalFormatting || [],
      extensions['x14:conditionalFormattings']
    );
    (conditionalFormattings || []).forEach(({rules}) => rules.forEach(lazy.Rules.completeBar));
    this.model = {
      dimensions: found.dimension,
      cols: found.cols,
      rows: found.sheetData,
      mergeCells: found.mergeCells,
      hyperlinks: found.hyperlinks,
      dataValidations,
      properties,
      views: found.sheetViews,
      pageSetup,
      headerFooter: found.headerFooter,
      background: found.picture,
      drawing: found.drawing,
      tables: found.tableParts,
      conditionalFormattings,
    };

    if (found.legacyDrawing) this.model.legacyDrawing = found.legacyDrawing;
    if (isAny(found.rowBreaks)) this.model.rowBreaks = found.rowBreaks;
    if (found.autoFilter) this.model.autoFilter = found.autoFilter;
    if (found.sheetProtection) this.model.sheetProtection = found.sheetProtection;
    if (made.sheetPr && made.sheetPr.codeName) this.model.codeName = made.sheetPr.codeName;
  }

  reconcile(model, options) {
    // options.merges = new Merges();
    // options.merges.reconcile(model.mergeCells, model.rows);
    // a sheet with many links has one for each
    const rels = new Map();
    (model.relationships || []).forEach(rel => rels.set(rel.Id, rel));
    // the files that these need may be missing, or have nothing in them
    const partsOf = (type, parts = {}) =>
      (model.relationships || []).filter(({Type}) => Type === type).map(({Target}) => parts[Target] || {});
    partsOf(lazy.RelType.Comments, options.comments).forEach(({comments}) => {
      if (comments) model.comments = comments;
    });
    // a sheet has a drawing like this for the pictures of its header too
    const vmlRels = (model.relationships || []).filter(({Type}) => Type === lazy.RelType.VmlDrawing);
    // the id may have another prefix
    const shapesRel =
      (model.legacyDrawing && rels.get(model.legacyDrawing.rId)) || (vmlRels.length === 1 ? vmlRels[0] : undefined);
    if (model.comments && model.comments.length && shapesRel) {
      const {comments: shapes = []} = (options.vmlDrawings || {})[shapesRel.Target] || {};
      addShapes(model.comments, shapes);
    }
    delete model.legacyDrawing;
    options.commentsMap = isAny(model.comments)
      ? model.comments.reduce((h, comment) => {
          if (comment.ref) {
            h[comment.ref] = comment;
          }
          return h;
        }, Object.create(null))
      : NO_CELLS;
    options.linkRanges = undefined;
    options.tooltips = isAny(model.hyperlinks) ? Object.create(null) : NO_CELLS;
    let hasTips = false;
    options.hyperlinkMap = !isAny(model.hyperlinks) ? NO_CELLS : model.hyperlinks.reduce((h, hyperlink) => {
      const {address, rId, target: location, tooltip} = hyperlink;
      const rel = rId && rels.get(rId);
      // the rel may be missing
      if (rId && !rel) return h;
      const target = lazy.Hyperlinks.hyperlinkOf(rel ? rel.Target : undefined, location);
      if (rId && !address.includes(':')) {
        h[address] = target;
        // most links have none, but one before it for the same cell can have one
        if (tooltip !== undefined || (hasTips && options.tooltips[address] !== undefined)) {
          options.tooltips[address] = tooltip;
          hasTips = true;
        }
      } else if (target) {
        if (!options.linkRanges) options.linkRanges = new lazy.Hyperlinks.LinkRanges();
        options.linkRanges.add(address, target, tooltip);
      }
      return h;
    }, Object.create(null));
    options.formulae = Object.create(null);

    // compact the rows and cells
    model.rows = (model.rows && model.rows.filter(Boolean)) || [];
    model.rows.forEach(row => {
      row.cells = (row.cells && row.cells.filter(Boolean)) || [];
    });

    this.map.cols.reconcile(model.cols, options);
    this.map.sheetData.reconcile(model.rows, options);
    if (isAny(model.conditionalFormattings))
      this.map.conditionalFormatting.reconcile(model.conditionalFormattings, options);
    if (isAny(Object.keys(model.dataValidations || {})))
      this.map.dataValidations.reconcile(model.dataValidations, options);

    model.media = [];
    if (model.drawing) {
      const drawingRel = rels.get(model.drawing.rId);
      const match = drawingRel && drawingRel.Target.match(/\/drawings\/([a-zA-Z0-9]+)[.][a-zA-Z]{3,4}$/);
      const drawing = match && options.drawings[match[1]];
      if (drawing) {
        drawing.anchors.forEach(anchor => {
          if (anchor.medium) {
            const image = {
              type: 'image',
              imageId: anchor.medium.index,
              range: anchor.range,
              hyperlinks: anchor.picture.hyperlinks,
            };
            if (anchor.isInShape) image.isInShape = true;
            if (anchor.picture.macro) image.macro = anchor.picture.macro;
            const {picture} = anchor;
            for (const key of LOOK) {
              if (picture[key]) {
                if (!image.look) image.look = {};
                image.look[key] = picture[key];
              }
            }
            // the first picture has 0
            if (picture.svgId !== undefined) image.look = {...image.look, svgId: picture.svgId};
            model.media.push(image);
          }
        });
      }
    }

    const backgroundRel = model.background && rels.get(model.background.rId);
    if (backgroundRel) {
      const imageId = lazy.findMedium(backgroundRel.Target, options.mediaIndex);
      if (imageId !== undefined) {
        model.media.push({
          type: 'background',
          imageId,
        });
      }
    }

    model.tables = (model.tables || [])
      .map(({rId}) => rels.has(rId) && options.tables[rels.get(rId).Target])
      .filter(Boolean);

    delete model.relationships;
    delete model.hyperlinks;
    // the rows have the notes of their cells. The file may have no cell where a note is
    if (model.comments && model.comments.length) {
      Object.defineProperty(model, 'notes', {value: model.comments, configurable: true});
    }
    delete model.comments;
    delete model.codeName;
  }
}

WorkSheetXform.WORKSHEET_ATTRIBUTES = {
  xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  'mc:Ignorable': 'x14ac',
  'xmlns:x14ac': 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
};

// What makes a file. A program that only reads does not load it
['prepare', 'render'].forEach(name => {
  const value = function(...args) {
    return lazy.Writer[name].apply(this, args);
  };
  Object.defineProperty(WorkSheetXform.prototype, name, {value, configurable: true, writable: true});
});

module.exports = WorkSheetXform;
