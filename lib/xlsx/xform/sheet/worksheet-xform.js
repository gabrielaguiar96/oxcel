const _ = require('../../../utils/under-dash');

const colCache = require('../../../utils/col-cache');
const XmlStream = require('../../../utils/xml-stream');

const RelType = require('../../rel-type');
const {EMU_PER_PIXEL, SheetSizes} = require('../../../utils/sheet-sizes');
const setNotePlace = require('../../note-place');
const findMedium = require('../../find-medium');

const {locationOf, hyperlinkOf, LinkRanges} = require('../../hyperlinks');
const Merges = require('./merges');

const BaseXform = require('../base-xform');
const ListXform = require('../list-xform');
const RowXform = require('./row-xform');
const ColXform = require('./col-xform');
const DimensionXform = require('./dimension-xform');
const HyperlinkXform = require('./hyperlink-xform');
const MergeCellXform = require('./merge-cell-xform');
const DataValidationsXform = require('./data-validations-xform');
const {isAuto, completeBar} = require('./cf/rules');
const SheetPropertiesXform = require('./sheet-properties-xform');
const SheetFormatPropertiesXform = require('./sheet-format-properties-xform');
const SheetViewXform = require('./sheet-view-xform');
const SheetProtectionXform = require('./sheet-protection-xform');
const PageMarginsXform = require('./page-margins-xform');
const PageSetupXform = require('./page-setup-xform');
const PrintOptionsXform = require('./print-options-xform');
const AutoFilterXform = require('./auto-filter-xform');
const PictureXform = require('./picture-xform');
const DrawingXform = require('./drawing-xform');
const TablePartXform = require('./table-part-xform');
const RowBreaksXform = require('./row-breaks-xform');
const HeaderFooterXform = require('./header-footer-xform');
const ConditionalFormattingsXform = require('./cf/conditional-formattings-xform');
const ExtListXform = require('./ext-lst-xform');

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
    if (cfvo && cfvo.some(isAuto)) rule.cfvo = cfvo;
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
  const shapes = all.filter(({isNote}) => isNote).map(({isNote, cell, ...shape}) => {
    if (cell) byCell.set(cell, shape);
    return shape;
  });
  comments.forEach((comment, index) => {
    // shapes that do not say their cell are in the order of the notes
    const shape = byCell.size ? byCell.get(comment.ref) : shapes[index];
    if (shape) comment.note = Object.assign({}, comment.note, shape);
  });
};

// what a picture of a file has and the API does not know. It is written again
const LOOK = ['name', 'descr', 'title', 'decorative', 'hidden', 'rot', 'flipH', 'flipV', 'shape', 'crop', 'effects'];

// Only an anchor of two cells can say that a picture stays where it is, or that it changes its size. So
// a picture with one cell and a size gets the cell where it ends
const placeOf = (range, {columns, rows}) => {
  const {tl, br, ext, editAs} = range;
  if (br || !ext || (editAs !== 'absolute' && editAs !== 'twoCell')) return range;
  const right = columns.at(columns.positionOf(tl.nativeCol, tl.nativeColOff) + Math.floor(ext.width * EMU_PER_PIXEL));
  const bottom = rows.at(rows.positionOf(tl.nativeRow, tl.nativeRowOff) + Math.floor(ext.height * EMU_PER_PIXEL));
  return Object.assign({}, range, {
    br: {nativeCol: right.index, nativeColOff: right.offset, nativeRow: bottom.index, nativeRowOff: bottom.offset},
  });
};

// Where a picture is on the sheet and how big it is, in EMU. Excel uses the cells, but others do not
const boxOf = ({range: {tl, br, ext}, look = {}}, {columns, rows}) => {
  const x = columns.positionOf(tl.nativeCol, tl.nativeColOff);
  const y = rows.positionOf(tl.nativeRow, tl.nativeRowOff);
  const cx = br ? columns.positionOf(br.nativeCol, br.nativeColOff) - x : Math.floor(ext.width * EMU_PER_PIXEL);
  const cy = br ? rows.positionOf(br.nativeRow, br.nativeRowOff) - y : Math.floor(ext.height * EMU_PER_PIXEL);
  // when a picture lies on its side, the cells say the place that it takes, and this is without the turn
  const isOnSide = Math.floor((((look.rot / 60000) || 0) + 45) / 90) % 2 !== 0;
  const box = isOnSide ? {x: x + ((cx - cy) / 2), y: y + ((cy - cx) / 2), cx: cy, cy: cx} : {x, y, cx, cy};
  Object.keys(box).forEach(key => (box[key] = Math.max(0, Math.round(box[key]) || 0)));
  return box;
};

class WorkSheetXform extends BaseXform {
  constructor(options) {
    super();

    const {maxRows, maxCols, ignoreNodes, validationBudget} = options || {};

    this.ignoreNodes = ignoreNodes || [];

    this.map = {
      sheetPr: new SheetPropertiesXform(),
      dimension: new DimensionXform(),
      sheetViews: new ListXform({
        tag: 'sheetViews',
        count: false,
        childXform: new SheetViewXform(),
      }),
      sheetFormatPr: new SheetFormatPropertiesXform(),
      cols: new ListXform({tag: 'cols', count: false, childXform: new ColXform()}),
      sheetData: new ListXform({
        tag: 'sheetData',
        count: false,
        empty: true,
        childXform: new RowXform({maxItems: maxCols}),
        maxItems: maxRows,
      }),
      autoFilter: new AutoFilterXform(),
      mergeCells: new ListXform({tag: 'mergeCells', count: true, childXform: new MergeCellXform()}),
      rowBreaks: new RowBreaksXform(),
      hyperlinks: new ListXform({
        tag: 'hyperlinks',
        count: false,
        childXform: new HyperlinkXform(),
      }),
      pageMargins: new PageMarginsXform(),
      dataValidations: new DataValidationsXform(validationBudget),
      pageSetup: new PageSetupXform(),
      headerFooter: new HeaderFooterXform(),
      printOptions: new PrintOptionsXform(),
      picture: new PictureXform(),
      drawing: new DrawingXform(),
      legacyDrawing: new DrawingXform({tag: 'legacyDrawing'}),
      sheetProtection: new SheetProtectionXform(),
      tableParts: new ListXform({tag: 'tableParts', count: true, childXform: new TablePartXform()}),
      conditionalFormatting: new ConditionalFormattingsXform(),
      extLst: new ExtListXform({validationBudget}),
    };
  }

  prepare(model, options) {
    options.merges = new Merges();
    (model.wideMerges || []).forEach(range => options.merges.addRange(range));
    model.hyperlinks = options.hyperlinks = [];
    model.comments = options.comments = [];

    options.formulae = {};
    options.siFormulae = 0;
    options.keep = model.keep;
    this.map.cols.prepare(model.cols, options);
    this.map.sheetData.prepare(model.rows, options);
    this.map.conditionalFormatting.prepare(model.conditionalFormattings, options);

    model.mergeCells = options.merges.mergeCells;

    // prepare relationships
    const rels = (model.rels = []);

    // what comes from a file has its ids already. See ../../preserve-write.js
    const {keep} = model;
    if (keep && keep.followLinks) model.hyperlinks = keep.followLinks(model.hyperlinks);
    const keptIds = new Set(keep ? keep.relIds : []);
    function nextRid(r) {
      let count = r.length + 1;
      while (keptIds.has(`rId${count}`)) count++;
      if (keep) keptIds.add(`rId${count}`);
      return `rId${count}`;
    }

    model.hyperlinks.forEach(hyperlink => {
      // a place in this workbook is not a file
      if (locationOf(hyperlink.target)) return;
      const rId = nextRid(rels);
      hyperlink.rId = rId;
      rels.push({
        Id: rId,
        Type: RelType.Hyperlink,
        Target: hyperlink.target,
        TargetMode: 'External',
      });
    });

    // prepare comment relationships
    if (model.comments.length > 0) {
      const comment = {
        Id: nextRid(rels),
        Type: RelType.Comments,
        Target: `../comments${model.id}.xml`,
      };
      rels.push(comment);
      const vmlDrawing = {
        Id: nextRid(rels),
        Type: RelType.VmlDrawing,
        Target: `../drawings/vmlDrawing${model.id}.vml`,
      };
      rels.push(vmlDrawing);

      model.comments.forEach(item => {
        item.refAddress = colCache.decodeAddress(item.ref);
        setNotePlace(item, model.sizes);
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
        Type: RelType.VmlDrawing,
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
          Type: RelType.Image,
          Target: `../media/${bookImage.name}.${bookImage.extension}`,
        });
        model.background = {
          rId,
        };
        model.image = options.media[medium.imageId];
      } else if (medium.type === 'image') {
        const drawing = model.drawing || addDrawing();
        let rIdImage = imageRids.get(medium.imageId);
        if (!rIdImage) {
          rIdImage = nextDrawingRid(drawing);
          imageRids.set(medium.imageId, rIdImage);
          drawing.rels.push({
            Id: rIdImage,
            Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
            Target: `../media/${bookImage.name}.${bookImage.extension}`,
          });
        }

        const anchor = {
          picture: {
            rId: rIdImage,
          },
          range: placeOf(medium.range, model.sizes || new SheetSizes()),
        };
        if (medium.macro) anchor.picture.macro = medium.macro;
        Object.assign(anchor.picture, medium.look);
        if (model.sizes) anchor.picture.box = boxOf(medium, model.sizes);
        if (medium.hyperlinks && medium.hyperlinks.hyperlink) {
          const rIdHyperLink = nextDrawingRid(drawing);
          anchor.picture.hyperlinks = {
            tooltip: medium.hyperlinks.tooltip,
            rId: rIdHyperLink,
          };
          drawing.rels.push({
            Id: rIdHyperLink,
            Type: RelType.Hyperlink,
            Target: medium.hyperlinks.hyperlink,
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
      drawing.rels.push({Id: rId, Type: RelType.Chart, Target});
      drawing.anchors.push({
        chart: {rId, name: about.name, descr: about.altText},
        range: placeOf(range, model.sizes || new SheetSizes()),
      });
    });

    // prepare tables
    model.tables.forEach(table => {
      // relationships
      const rId = nextRid(rels);
      table.rId = rId;
      rels.push({
        Id: rId,
        Type: RelType.Table,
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
        Type: RelType.PivotTable,
        Target: '../pivotTables/pivotTable1.xml',
      });
    }

    // prepare ext items
    this.map.extLst.prepare(model, options);
  }

  render(xmlStream, model) {
    xmlStream.openXml(XmlStream.StdDocAttributes);
    xmlStream.openNode('worksheet', WorkSheetXform.WORKSHEET_ATTRIBUTES);

    const sheetFormatPropertiesModel = model.properties
      ? {
          defaultRowHeight: model.properties.defaultRowHeight,
          dyDescent: model.properties.dyDescent,
          outlineLevelCol: model.properties.outlineLevelCol,
          outlineLevelRow: model.properties.outlineLevelRow,
        }
      : undefined;
    if (model.properties && model.properties.defaultColWidth) {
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
    this.map.sheetViews.render(xmlStream, model.views);
    this.map.sheetFormatPr.render(xmlStream, sheetFormatPropertiesModel);
    this.map.cols.render(xmlStream, model.cols);
    this.map.sheetData.render(xmlStream, model.rows);
    this.map.sheetProtection.render(xmlStream, sheetProtectionModel); // Note: must be after sheetData and before autoFilter
    this.map.autoFilter.render(xmlStream, model.autoFilter);
    this.map.mergeCells.render(xmlStream, model.mergeCells);
    this.map.conditionalFormatting.render(xmlStream, model.conditionalFormattings); // Note: must be before dataValidations
    this.map.dataValidations.render(xmlStream, model.dataValidations);

    // For some reason hyperlinks have to be after the data validations
    this.map.hyperlinks.render(xmlStream, model.hyperlinks);

    this.map.printOptions.render(xmlStream, printOptionsModel); // Note: must be before pageMargins
    this.map.pageMargins.render(xmlStream, pageMarginsModel);
    this.map.pageSetup.render(xmlStream, model.pageSetup);
    this.map.headerFooter.render(xmlStream, model.headerFooter);
    this.map.rowBreaks.render(xmlStream, model.rowBreaks);
    this.map.drawing.render(xmlStream, model.drawing); // Note: must be after rowBreaks
    if (model.rels) {
      // add a <legacyDrawing /> node for each comment. Note: must be between drawing and picture
      model.rels.forEach(rel => {
        // the pictures of a header are such a drawing too, and came with the file
        const isKept = !!model.keep && model.keep.relIds.has(rel.Id);
        const isOwn = model.legacyDrawing ? rel.Id === model.legacyDrawing : !isKept;
        if (rel.Type === RelType.VmlDrawing && isOwn) {
          xmlStream.leafNode('legacyDrawing', {'r:id': rel.Id});
        }
      });
    }
    this.map.picture.render(xmlStream, model.background); // Note: must be after drawing
    this.map.tableParts.render(xmlStream, model.tables);

    this.map.extLst.render(xmlStream, model);

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    if (node.name === 'worksheet') {
      _.each(this.map, xform => {
        xform.reset();
      });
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
    switch (name) {
      case 'worksheet': {
        const properties = this.map.sheetFormatPr.model || {};
        if (this.map.sheetPr.model && this.map.sheetPr.model.tabColor) {
          properties.tabColor = this.map.sheetPr.model.tabColor;
        }
        if (this.map.sheetPr.model && this.map.sheetPr.model.outlineProperties) {
          properties.outlineProperties = this.map.sheetPr.model.outlineProperties;
        }
        const sheetProperties = {
          fitToPage:
            (this.map.sheetPr.model &&
              this.map.sheetPr.model.pageSetup &&
              this.map.sheetPr.model.pageSetup.fitToPage) ||
            false,
          margins: this.map.pageMargins.model,
        };
        const pageSetup = PageSetupXform.follow(
          this.map.pageSetup.model,
          Object.assign(sheetProperties, this.map.pageSetup.model, this.map.printOptions.model)
        );
        const extensions = this.map.extLst.model || {};
        let dataValidations = this.map.dataValidations.model;
        if (extensions['x14:dataValidations'] && !this.ignoreNodes.includes('dataValidations')) {
          dataValidations = {...dataValidations, ...extensions['x14:dataValidations']};
        }
        const conditionalFormattings = mergeConditionalFormattings(
          this.map.conditionalFormatting.model,
          extensions['x14:conditionalFormattings']
        );
        (conditionalFormattings || []).forEach(({rules}) => rules.forEach(completeBar));
        this.model = {
          dimensions: this.map.dimension.model,
          cols: this.map.cols.model,
          rows: this.map.sheetData.model,
          mergeCells: this.map.mergeCells.model,
          hyperlinks: this.map.hyperlinks.model,
          dataValidations,
          properties,
          views: this.map.sheetViews.model,
          pageSetup,
          headerFooter: this.map.headerFooter.model,
          background: this.map.picture.model,
          drawing: this.map.drawing.model,
          tables: this.map.tableParts.model,
          conditionalFormattings,
        };

        if (this.map.legacyDrawing.model) this.model.legacyDrawing = this.map.legacyDrawing.model;
        const breaks = this.map.rowBreaks.model;
        if (breaks && breaks.length) this.model.rowBreaks = breaks;
        if (this.map.autoFilter.model) {
          this.model.autoFilter = this.map.autoFilter.model;
        }
        if (this.map.sheetProtection.model) {
          this.model.sheetProtection = this.map.sheetProtection.model;
        }
        if (this.map.sheetPr.codeName) {
          this.model.codeName = this.map.sheetPr.codeName;
        }

        return false;
      }

      default:
        // not quite sure how we get here!
        return true;
    }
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
    partsOf(RelType.Comments, options.comments).forEach(({comments}) => {
      if (comments) model.comments = comments;
    });
    // a sheet has a drawing like this for the pictures of its header too
    const vmlRels = (model.relationships || []).filter(({Type}) => Type === RelType.VmlDrawing);
    // the id may have another prefix
    const shapesRel =
      (model.legacyDrawing && rels[model.legacyDrawing.rId]) || (vmlRels.length === 1 ? vmlRels[0] : undefined);
    if (model.comments && model.comments.length && shapesRel) {
      const {comments: shapes = []} = (options.vmlDrawings || {})[shapesRel.Target] || {};
      addShapes(model.comments, shapes);
    }
    delete model.legacyDrawing;
    options.commentsMap = (model.comments || []).reduce((h, comment) => {
      if (comment.ref) {
        h[comment.ref] = comment;
      }
      return h;
    }, Object.create(null));
    options.linkRanges = new LinkRanges();
    options.tooltips = Object.create(null);
    options.hyperlinkMap = (model.hyperlinks || []).reduce((h, hyperlink) => {
      const {address, rId, target: location, tooltip} = hyperlink;
      // the rel may be missing
      if (rId && !rels[rId]) return h;
      const target = hyperlinkOf(rId ? rels[rId].Target : undefined, location);
      if (rId && !address.includes(':')) {
        h[address] = target;
        options.tooltips[address] = tooltip;
      } else if (target) {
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
    this.map.conditionalFormatting.reconcile(model.conditionalFormattings, options);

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
            LOOK.forEach(key => {
              if (anchor.picture[key]) image.look = Object.assign(image.look || {}, {[key]: anchor.picture[key]});
            });
            model.media.push(image);
          }
        });
      }
    }

    const backgroundRel = model.background && rels[model.background.rId];
    if (backgroundRel) {
      const imageId = findMedium(backgroundRel.Target, options.mediaIndex);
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
