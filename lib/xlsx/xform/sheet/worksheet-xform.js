const BaseXform = require('../base-xform');
const lazy = require('../../../utils/lazy')({
  _: () => require('../../../utils/under-dash'),
  colCache: () => require('../../../utils/col-cache'),
  XmlStream: () => require('../../../utils/xml-stream'),
  RelType: () => require('../../rel-type'),
  SheetSizes: () => require('../../../utils/sheet-sizes'),
  Parts: () => require('../../chart/parts'),
  setNotePlace: () => require('../../note-place'),
  findMedium: () => require('../../find-medium'),
  Hyperlinks: () => require('../../hyperlinks'),
  Merges: () => require('./merges'),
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

// Where a picture is on the sheet and how big it is, in EMU. Excel uses the cells, but others do not
const boxOf = ({range: {tl, br, ext}, look = {}}, {columns, rows}) => {
  const x = columns.positionOf(tl.nativeCol, tl.nativeColOff);
  const y = rows.positionOf(tl.nativeRow, tl.nativeRowOff);
  const cx = br ? columns.positionOf(br.nativeCol, br.nativeColOff) - x : lazy.SheetSizes.toEmu(ext.width);
  const cy = br ? rows.positionOf(br.nativeRow, br.nativeRowOff) - y : lazy.SheetSizes.toEmu(ext.height);
  // when a picture lies on its side, the cells say the place that it takes, and this is without the turn
  const isOnSide = Math.floor((((look.rot / 60000) || 0) + 45) / 90) % 2 !== 0;
  const round = size => Math.max(0, Math.round(size) || 0);
  if (!isOnSide) return {x: round(x), y: round(y), cx: round(cx), cy: round(cy)};
  return {x: round(x + ((cx - cy) / 2)), y: round(y + ((cy - cx) / 2)), cx: round(cy), cy: round(cx)};
};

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

  prepare(model, options) {
    options.merges = new lazy.Merges();
    (model.wideMerges || []).forEach(range => options.merges.addRange(range));
    model.hyperlinks = options.hyperlinks = [];
    model.comments = options.comments = [];

    options.formulae = {};
    options.siFormulae = 0;
    model.date1904 = options.date1904;
    if (options.lost) options.lostFormulas = options.lost.forSheet(model);
    options.keep = model.keep;
    this.map.cols.prepare(model.cols, options);
    this.map.sheetData.prepare(model.rows, options);
    if (isAny(model.conditionalFormattings))
      this.map.conditionalFormatting.prepare(model.conditionalFormattings, options);

    model.mergeCells = options.merges.mergeCells;

    // prepare relationships
    const rels = (model.rels = []);

    // what comes from a file has its ids already. See ../../preserve-write.js
    const {keep} = model;
    if (keep && keep.followLinks) model.hyperlinks = keep.followLinks(model.hyperlinks);
    const {sheetNames} = options;
    if (sheetNames) model.hyperlinks.forEach(link => (link.target = link.target && sheetNames.link(link.target)));
    const keptIds = new Set(keep ? keep.relIds : []);
    function nextRid(r) {
      if (!keep) return `rId${r.length + 1}`;
      let count = r.length + 1;
      while (keptIds.has(`rId${count}`)) count++;
      keptIds.add(`rId${count}`);
      return `rId${count}`;
    }

    model.hyperlinks.forEach(hyperlink => {
      // a place in this workbook is not a file
      if (!hyperlink.target || lazy.Hyperlinks.locationOf(hyperlink.target)) return;
      const rId = nextRid(rels);
      hyperlink.rId = rId;
      rels.push({
        Id: rId,
        Type: lazy.RelType.Hyperlink,
        Target: hyperlink.target,
        TargetMode: 'External',
      });
    });

    // prepare comment relationships
    if (model.comments.length > 0) {
      const comment = {
        Id: nextRid(rels),
        Type: lazy.RelType.Comments,
        Target: `../comments${model.id}.xml`,
      };
      rels.push(comment);
      const vmlDrawing = {
        Id: nextRid(rels),
        Type: lazy.RelType.VmlDrawing,
        Target: `../drawings/vmlDrawing${model.id}.vml`,
      };
      rels.push(vmlDrawing);

      model.comments.forEach(item => {
        item.refAddress = lazy.colCache.decodeAddress(item.ref);
        lazy.setNotePlace(item, model.sizes);
      });

      options.commentRefs.push({
        commentName: `comments${model.id}`,
        vmlDrawing: `vmlDrawing${model.id}`,
      });
      model.legacyDrawing = vmlDrawing.Id;
    } else if (keep && keep.vml && keep.vml.shapes.length) {
      // the controls live there too
      model.legacyDrawing = nextRid(rels);
      rels.push({
        Id: model.legacyDrawing,
        Type: lazy.RelType.VmlDrawing,
        Target: `../drawings/vmlDrawing${model.id}.vml`,
      });
    }

    // the rel of each picture in the drawing
    const imageRids = new Map();
    let bookImage;
    const addDrawing = () => {
      const drawing = (model.drawing = {
        rId: nextRid(rels),
        name: `drawing${++options.drawingsCount}`,
        anchors: [],
        rels: [],
      });
      options.drawings.push(drawing);
      rels.push({
        Id: drawing.rId,
        Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
        Target: `../drawings/${drawing.name}.xml`,
      });
      return drawing;
    };
    // shapes that came with the file. They keep their ids, and get their rels when the parts have names
    const preserved = keep && keep.drawing;
    const takenIds = new Set(preserved ? preserved.rels.map(({Id}) => Id) : []);
    const nextDrawingRid = drawing => {
      let count = drawing.rels.length + 1;
      while (takenIds.has(`rId${count}`)) count++;
      takenIds.add(`rId${count}`);
      return `rId${count}`;
    };
    if (preserved) addDrawing();
    const ridOf = (imageId, drawing) => {
      let rId = imageRids.get(imageId);
      if (!rId) {
        const {name, extension} = options.media[imageId];
        rId = nextDrawingRid(drawing);
        imageRids.set(imageId, rId);
        drawing.rels.push({Id: rId, Type: lazy.RelType.Image, Target: `../media/${name}.${extension}`});
      }
      return rId;
    };
    model.media.forEach(medium => {
      // the shape brings it
      if (preserved && medium.isInShape) return;
      bookImage = options.media[medium.imageId];
      if (!bookImage) {
        throw new Error(
          `The sheet "${model.name}" has an image with the id ${medium.imageId}, and the workbook has no such image`
        );
      }

      if (medium.type === 'background') {
        const rId = nextRid(rels);
        rels.push({
          Id: rId,
          Type: lazy.RelType.Image,
          Target: `../media/${bookImage.name}.${bookImage.extension}`,
        });
        model.background = {
          rId,
        };
        model.image = options.media[medium.imageId];
      } else if (medium.type === 'image') {
        const drawing = model.drawing || addDrawing();

        const anchor = {
          picture: {
            rId: ridOf(medium.imageId, drawing),
          },
          range: lazy.SheetSizes.placeOf(medium.range, model.sizes || new lazy.SheetSizes.SheetSizes()),
        };
        if (medium.macro) anchor.picture.macro = medium.macro;
        if (medium.look) {
          const {svgId, ...look} = medium.look;
          Object.assign(anchor.picture, look);
          if (options.media[svgId]) anchor.picture.svgRId = ridOf(svgId, drawing);
        }
        if (model.sizes) anchor.picture.box = boxOf(medium, model.sizes);
        if (medium.hyperlinks && medium.hyperlinks.hyperlink) {
          const rIdHyperLink = nextDrawingRid(drawing);
          anchor.picture.hyperlinks = {
            tooltip: medium.hyperlinks.tooltip,
            rId: rIdHyperLink,
          };
          drawing.rels.push({
            Id: rIdHyperLink,
            Type: lazy.RelType.Hyperlink,
            Target: sheetNames ? sheetNames.link(medium.hyperlinks.hyperlink) : medium.hyperlinks.hyperlink,
            TargetMode: 'External',
          });
        }
        drawing.anchors.push(anchor);
      }
    });
    if (preserved) {
      // each shape after as many pictures as in the file
      const pictures = model.drawing.anchors;
      const anchors = (model.drawing.anchors = []);
      let done = 0;
      preserved.anchors.forEach(({xml, ids, after}) => {
        while (done < after && done < pictures.length) anchors.push(pictures[done++]);
        anchors.push({xml, ids});
      });
      anchors.push(...pictures.slice(done));
    }

    // over all the others, for they are new
    (model.charts || []).forEach(({options: about, range}) => {
      const drawing = model.drawing || addDrawing();
      const Target = `../charts/${options.charts.add(about, model)}`;
      const rId = nextDrawingRid(drawing);
      drawing.rels.push({Id: rId, Type: lazy.RelType.Chart, Target});
      drawing.anchors.push(lazy.Parts.anchorOf({options: about, range}, rId, model.sizes));
    });

    // prepare tables
    model.tables.forEach(table => {
      // relationships
      const rId = nextRid(rels);
      table.rId = rId;
      rels.push({
        Id: rId,
        Type: lazy.RelType.Table,
        Target: `../tables/${table.target}`,
      });

      // dynamic styles
      table.columns.forEach(column => {
        const {style, filter} = column;
        if (style) {
          column.dxfId = options.styles.addDxfStyle(style);
        }
        if (filter && filter.style) {
          filter.attributes.dxfId = options.styles.addDxfStyle(filter.style);
        }
      });
    });

    // prepare pivot tables
    if ((model.pivotTables || []).length) {
      rels.push({
        Id: nextRid(rels),
        Type: lazy.RelType.PivotTable,
        Target: '../pivotTables/pivotTable1.xml',
      });
    }

    // prepare ext items
    if (isAny(model.conditionalFormattings)) this.map.extLst.prepare(model, options);
  }

  render(xmlStream, model) {
    xmlStream.openXml(lazy.XmlStream.StdDocAttributes);
    xmlStream.openNode('worksheet', WorkSheetXform.WORKSHEET_ATTRIBUTES);

    const sheetFormatPropertiesModel = model.properties
      ? {
          defaultRowHeight: model.properties.defaultRowHeight,
          autoRowHeight: model.properties.autoRowHeight,
          dyDescent: model.properties.dyDescent,
          outlineLevelCol: model.properties.outlineLevelCol,
          outlineLevelRow: model.properties.outlineLevelRow,
        }
      : undefined;
    if (model.properties && (model.properties.defaultColWidth || model.properties.defaultColWidth === 0)) {
      sheetFormatPropertiesModel.defaultColWidth = model.properties.defaultColWidth;
    }
    const sheetPropertiesModel = {
      codeName: model.codeName,
      outlineProperties: model.properties && model.properties.outlineProperties,
      tabColor: model.properties && model.properties.tabColor,
      pageSetup:
        model.pageSetup && model.pageSetup.fitToPage
          ? {
              fitToPage: model.pageSetup.fitToPage,
            }
          : undefined,
    };
    const pageMarginsModel = model.pageSetup && model.pageSetup.margins;
    const printOptionsModel = {
      showRowColHeaders: model.pageSetup && model.pageSetup.showRowColHeaders,
      showGridLines: model.pageSetup && model.pageSetup.showGridLines,
      horizontalCentered: model.pageSetup && model.pageSetup.horizontalCentered,
      verticalCentered: model.pageSetup && model.pageSetup.verticalCentered,
    };
    const sheetProtectionModel = model.sheetProtection;

    this.map.sheetPr.render(xmlStream, sheetPropertiesModel);
    this.map.dimension.render(xmlStream, model.dimensions);
    if (model.views) this.map.sheetViews.render(xmlStream, model.views);
    this.map.sheetFormatPr.render(xmlStream, sheetFormatPropertiesModel);
    if (model.cols) this.map.cols.render(xmlStream, model.cols);
    this.map.sheetData.render(xmlStream, model.rows);
    if (sheetProtectionModel) this.map.sheetProtection.render(xmlStream, sheetProtectionModel); // Note: must be after sheetData and before autoFilter
    if (model.autoFilter) this.map.autoFilter.render(xmlStream, model.autoFilter);
    if (isAny(model.mergeCells)) this.map.mergeCells.render(xmlStream, model.mergeCells);
    if (isAny(model.conditionalFormattings))
      this.map.conditionalFormatting.render(xmlStream, model.conditionalFormattings); // Note: must be before dataValidations
    const validations = Object.keys(model.dataValidations || {});
    if (isAny(validations))
      this.map.dataValidations.renderKeys(xmlStream, model.dataValidations, validations, model.date1904);

    // For some reason hyperlinks have to be after the data validations
    if (isAny(model.hyperlinks)) this.map.hyperlinks.render(xmlStream, model.hyperlinks);

    this.map.printOptions.render(xmlStream, printOptionsModel); // Note: must be before pageMargins
    if (pageMarginsModel) this.map.pageMargins.render(xmlStream, pageMarginsModel);
    if (model.pageSetup) this.map.pageSetup.render(xmlStream, model.pageSetup);
    if (model.headerFooter) this.map.headerFooter.render(xmlStream, model.headerFooter);
    if (isAny(model.rowBreaks)) this.map.rowBreaks.render(xmlStream, model.rowBreaks);
    if (model.drawing) this.map.drawing.render(xmlStream, model.drawing); // Note: must be after rowBreaks
    if (model.rels) {
      // add a <legacyDrawing /> node for each comment. Note: must be between drawing and picture
      model.rels.forEach(rel => {
        // the pictures of a header are such a drawing too, and came with the file
        const isKept = !!model.keep && model.keep.relIds.has(rel.Id);
        const isOwn = model.legacyDrawing ? rel.Id === model.legacyDrawing : !isKept;
        if (rel.Type === lazy.RelType.VmlDrawing && isOwn) {
          xmlStream.leafNode('legacyDrawing', {'r:id': rel.Id});
        }
      });
    }
    if (model.background) this.map.picture.render(xmlStream, model.background); // Note: must be after drawing
    if (isAny(model.tables)) this.map.tableParts.render(xmlStream, model.tables);

    if (isAny(model.conditionalFormattings)) this.map.extLst.render(xmlStream, model);

    xmlStream.closeNode();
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
    const rels = (model.relationships || []).reduce((h, rel) => {
      h[rel.Id] = rel;
      return h;
    }, Object.create(null));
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
      (model.legacyDrawing && rels[model.legacyDrawing.rId]) || (vmlRels.length === 1 ? vmlRels[0] : undefined);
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
    options.hyperlinkMap = !isAny(model.hyperlinks) ? NO_CELLS : model.hyperlinks.reduce((h, hyperlink) => {
      const {address, rId, target: location, tooltip} = hyperlink;
      // the rel may be missing
      if (rId && !rels[rId]) return h;
      const target = lazy.Hyperlinks.hyperlinkOf(rId ? rels[rId].Target : undefined, location);
      if (rId && !address.includes(':')) {
        h[address] = target;
        options.tooltips[address] = tooltip;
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
      const drawingRel = rels[model.drawing.rId];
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

    const backgroundRel = model.background && rels[model.background.rId];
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
      .map(({rId}) => rels[rId] && options.tables[rels[rId].Target])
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

module.exports = WorkSheetXform;
