const BaseXform = require('../base-xform');
const lazy = require('../../../utils/lazy')({
  XmlStream: () => require('../../../utils/xml-stream'),
  Xml: () => require('../../chart/xml'),
});

// the pictures whose type is not the extension
const IMAGE_TYPES = {emf: 'image/x-emf', svg: 'image/svg+xml', wmf: 'image/x-wmf'};

// these say the type of other parts, so a picture with such a name has its type for itself
const OTHERS = ['rels', 'vml', 'xml'];

// used for rendering the [Content_Types].xml file
// not used for parsing
// of these a file can have many
const SHEET = ' ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"';
const TABLE = ' ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"';

class ContentTypesXform extends BaseXform {
  render(xmlStream, model) {
    xmlStream.openXml(lazy.XmlStream.StdDocAttributes);

    xmlStream.openNode('Types', ContentTypesXform.PROPERTY_ATTRIBUTES);

    const mediaHash = {};
    const types = new Map(model.mediaTypes);
    (model.media || []).forEach(medium => {
      if (medium.type === 'image') {
        // of `png` and `PNG` only one can be there
        const imageType = String(medium.extension).toLowerCase();
        if (model.mediaTypes && OTHERS.includes(imageType)) {
          const name = `xl/media/${medium.name}.${medium.extension}`;
          if (!types.has(name)) types.set(name, `image/${imageType}`);
        } else if (!mediaHash[imageType]) {
          mediaHash[imageType] = true;
          xmlStream.leafNode('Default', {Extension: imageType, ContentType: IMAGE_TYPES[imageType] || `image/${imageType}`});
        }
      }
    });

    xmlStream.leafNode('Default', {
      Extension: 'rels',
      ContentType: 'application/vnd.openxmlformats-package.relationships+xml',
    });
    xmlStream.leafNode('Default', {Extension: 'xml', ContentType: 'application/xml'});

    xmlStream.leafNode('Override', {
      PartName: '/xl/workbook.xml',
      ContentType:
        model.mainType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    });

    model.worksheets.forEach(worksheet => {
      xmlStream.leafNode('Override', ` PartName="/xl/worksheets/sheet${worksheet.id}.xml"${SHEET}`);
    });

    if ((model.pivotTables || []).length) {
      // Note(2023-10-06): assuming at most one pivot table for now.
      xmlStream.leafNode('Override', {
        PartName: '/xl/pivotCache/pivotCacheDefinition1.xml',
        ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
      });
      xmlStream.leafNode('Override', {
        PartName: '/xl/pivotCache/pivotCacheRecords1.xml',
        ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml',
      });
      xmlStream.leafNode('Override', {
        PartName: '/xl/pivotTables/pivotTable1.xml',
        ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
      });
    }

    xmlStream.leafNode('Override', {
      PartName: '/xl/theme/theme1.xml',
      ContentType: 'application/vnd.openxmlformats-officedocument.theme+xml',
    });
    xmlStream.leafNode('Override', {
      PartName: '/xl/styles.xml',
      ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
    });

    const hasSharedStrings = model.sharedStrings && model.sharedStrings.count;
    if (hasSharedStrings) {
      xmlStream.leafNode('Override', {
        PartName: '/xl/sharedStrings.xml',
        ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
      });
    }

    if (model.metadata && model.metadata.length) {
      xmlStream.leafNode('Override', {
        PartName: '/xl/metadata.xml',
        ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
      });
    }

    if (model.tables) {
      model.tables.forEach(table => {
        const name = xmlStream.attribute('PartName', `/xl/tables/${table.target}`);
        xmlStream.leafNode('Override', name + TABLE);
      });
    }

    if (model.drawings) {
      model.drawings.forEach(drawing => {
        xmlStream.leafNode('Override', {
          PartName: `/xl/drawings/${drawing.name}.xml`,
          ContentType: 'application/vnd.openxmlformats-officedocument.drawing+xml',
        });
      });
    }

    (model.charts || []).forEach(({name}) => {
      xmlStream.leafNode('Override', {PartName: `/xl/charts/${name}`, ContentType: lazy.Xml.CHART_TYPE});
    });

    if (model.commentRefs) {
      xmlStream.leafNode('Default', {
        Extension: 'vml',
        ContentType: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
      });

      model.commentRefs.forEach(({commentName}) => {
        xmlStream.leafNode('Override', {
          PartName: `/xl/${commentName}.xml`,
          ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
        });
      });
    }

    // what came with the file and is not in the models
    (model.preservedParts || []).forEach(({name, contentType}) => {
      xmlStream.leafNode('Override', {PartName: `/${name}`, ContentType: contentType});
    });
    types.forEach((contentType, name) => {
      const extension = name.split('.').pop();
      if (contentType !== `image/${extension}` || OTHERS.includes(extension.toLowerCase())) {
        xmlStream.leafNode('Override', {PartName: `/${name}`, ContentType: contentType});
      }
    });

    xmlStream.leafNode('Override', {
      PartName: '/docProps/core.xml',
      ContentType: 'application/vnd.openxmlformats-package.core-properties+xml',
    });
    xmlStream.leafNode('Override', {
      PartName: '/docProps/app.xml',
      ContentType: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
    });

    xmlStream.closeNode();
  }

  parseOpen() {
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

ContentTypesXform.PROPERTY_ATTRIBUTES = {
  xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types',
};

module.exports = ContentTypesXform;
