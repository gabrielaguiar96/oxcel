// How WorkSheetXform of worksheet-xform.js makes the XML of a sheet. Its methods are those of WorkSheetXform
const lazy = require('../../../utils/lazy')({
  colCache: () => require('../../../utils/col-cache'),
  XmlStream: () => require('../../../utils/xml-stream'),
  RelType: () => require('../../rel-type'),
  SheetSizes: () => require('../../../utils/sheet-sizes'),
  Parts: () => require('../../chart/parts'),
  setNotePlace: () => require('../../note-place'),
  Hyperlinks: () => require('../../hyperlinks'),
  Merges: () => require('./merges'),
});

const isAny = list => !!list && list.length > 0;
// What a sheet does not have needs no xform, and most sheets have few of these
const isAnyOf = (model, names) => names.some(name => model[name]);
const SHEET_PR = ['codeName', 'outlineProperties', 'tabColor', 'pageSetup'];
const PRINT = ['showRowColHeaders', 'showGridLines', 'horizontalCentered', 'verticalCentered'];
// two are true when nobody says it
const hasHeader = ({scaleWithDoc, alignWithMargins, ...others}) =>
  scaleWithDoc === false || alignWithMargins === false || Object.values(others).some(Boolean);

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

class WorksheetWriter {
  prepare(model, options) {
    options.merges = new lazy.Merges();
    (model.wideMerges || []).forEach(range => options.merges.addRange(range));
    model.hyperlinks = options.hyperlinks = [];
    model.comments = options.comments = [];

    options.formulae = {};
    options.siFormulae = 0;
    options.filled = undefined;
    model.date1904 = options.date1904;
    if (options.lost) options.lostFormulas = options.lost.forSheet(model);
    options.keep = model.keep;
    if (isAny(model.cols)) this.map.cols.prepare(model.cols, options);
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
    xmlStream.openNode('worksheet', this.constructor.WORKSHEET_ATTRIBUTES);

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

    if (isAnyOf(sheetPropertiesModel, SHEET_PR)) this.map.sheetPr.render(xmlStream, sheetPropertiesModel);
    this.map.dimension.render(xmlStream, model.dimensions);
    if (isAny(model.views)) this.map.sheetViews.render(xmlStream, model.views);
    this.map.sheetFormatPr.render(xmlStream, sheetFormatPropertiesModel);
    if (isAny(model.cols)) this.map.cols.render(xmlStream, model.cols);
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

    // Note: must be before pageMargins
    if (isAnyOf(printOptionsModel, PRINT)) this.map.printOptions.render(xmlStream, printOptionsModel);
    if (pageMarginsModel) this.map.pageMargins.render(xmlStream, pageMarginsModel);
    if (model.pageSetup) this.map.pageSetup.render(xmlStream, model.pageSetup);
    if (model.headerFooter && hasHeader(model.headerFooter))
      this.map.headerFooter.render(xmlStream, model.headerFooter);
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
}

module.exports = WorksheetWriter.prototype;
