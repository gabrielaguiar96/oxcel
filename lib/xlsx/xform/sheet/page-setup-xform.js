const _ = require('../../../utils/under-dash');
const Hidden = require('../../../utils/hidden');
const BaseXform = require('../base-xform');

function booleanToXml(model) {
  return model ? '1' : undefined;
}
function pageOrderToXml(model) {
  switch (model) {
    case 'overThenDown':
      return model;
    default:
      return undefined;
  }
}
function cellCommentsToXml(model) {
  switch (model) {
    case 'atEnd':
    case 'asDisplayed':
      return model;
    // the only name that ExcelJS writes
    case 'asDisplyed':
      return 'asDisplayed';
    default:
      return undefined;
  }
}
function errorsToXml(model) {
  switch (model) {
    case 'dash':
    case 'blank':
    case 'NA':
      return model;
    default:
      return undefined;
  }
}
function numberToModel(value, usual) {
  const number = parseInt(value, 10);
  return Number.isNaN(number) ? usual : number;
}
const isThere = value => value !== undefined && value !== null;

// What a file says: {attributes, values}, by model. The model has a value for each attribute, also for
// those that the file does not have, and they must not be in the next file: `firstPageNumber` changes
// the numbers of the pages
const files = new Hidden('file');

class PageSetupXform extends BaseXform {
  // the same for another sheet, that can change on its own
  static copy(model) {
    const copy = {...model};
    const file = files.get(model);
    if (file) files.set(copy, file);
    return copy;
  }

  get tag() {
    return 'pageSetup';
  }

  render(xmlStream, model) {
    if (model) {
      const attributes = {
        paperSize: model.paperSize,
        orientation: model.orientation,
        horizontalDpi: model.horizontalDpi,
        verticalDpi: model.verticalDpi,
        pageOrder: pageOrderToXml(model.pageOrder),
        blackAndWhite: booleanToXml(model.blackAndWhite),
        draft: booleanToXml(model.draft),
        cellComments: cellCommentsToXml(model.cellComments),
        errors: errorsToXml(model.errors),
        scale: model.scale,
        fitToWidth: model.fitToWidth,
        fitToHeight: model.fitToHeight,
        firstPageNumber: model.firstPageNumber,
        useFirstPageNumber: booleanToXml(
          isThere(model.useFirstPageNumber) ? model.useFirstPageNumber : isThere(model.firstPageNumber)
        ),
        usePrinterDefaults: booleanToXml(model.usePrinterDefaults),
        copies: model.copies,
      };
      const file = files.get(model);
      if (file) {
        const isSame = name => Object.is(model[name], file.values[name]);
        Object.keys(attributes).forEach(name => {
          if (isSame(name)) attributes[name] = file.attributes[name];
        });
        // a number that the user gives is in use
        if (isSame('useFirstPageNumber') && !isSame('firstPageNumber')) {
          attributes.useFirstPageNumber = booleanToXml(isThere(model.firstPageNumber));
        }
      }
      if (_.some(attributes, value => value !== undefined)) {
        xmlStream.leafNode(this.tag, attributes);
      }
    }
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.model = {
          paperSize: numberToModel(node.attributes.paperSize),
          orientation: node.attributes.orientation || 'portrait',
          horizontalDpi: numberToModel(node.attributes.horizontalDpi, 4294967295),
          verticalDpi: numberToModel(node.attributes.verticalDpi, 4294967295),
          pageOrder: node.attributes.pageOrder || 'downThenOver',
          blackAndWhite: BaseXform.toBoolValue(node.attributes.blackAndWhite, false),
          draft: BaseXform.toBoolValue(node.attributes.draft, false),
          cellComments: node.attributes.cellComments || 'None',
          errors: node.attributes.errors || 'displayed',
          scale: numberToModel(node.attributes.scale, 100),
          fitToWidth: numberToModel(node.attributes.fitToWidth, 1),
          fitToHeight: numberToModel(node.attributes.fitToHeight, 1),
          firstPageNumber: numberToModel(node.attributes.firstPageNumber, 1),
          useFirstPageNumber: BaseXform.toBoolValue(node.attributes.useFirstPageNumber, false),
          usePrinterDefaults: BaseXform.toBoolValue(node.attributes.usePrinterDefaults, false),
          copies: numberToModel(node.attributes.copies, 1),
        };
        files.set(this.model, {attributes: node.attributes, values: {...this.model}});
        return true;
      default:
        return false;
    }
  }

  // The page setup of a sheet: these two, and what `model` has. With Object.assign V8 makes a table of so many
  // properties, that takes more memory for each sheet and is slower
  static startOf(fitToPage, margins, model) {
    if (!model) return {fitToPage, margins};
    return {
      fitToPage,
      margins,
      paperSize: model.paperSize,
      orientation: model.orientation,
      horizontalDpi: model.horizontalDpi,
      verticalDpi: model.verticalDpi,
      pageOrder: model.pageOrder,
      blackAndWhite: model.blackAndWhite,
      draft: model.draft,
      cellComments: model.cellComments,
      errors: model.errors,
      scale: model.scale,
      fitToWidth: model.fitToWidth,
      fitToHeight: model.fitToHeight,
      firstPageNumber: model.firstPageNumber,
      useFirstPageNumber: model.useFirstPageNumber,
      usePrinterDefaults: model.usePrinterDefaults,
      copies: model.copies,
    };
  }

  // `to` has what `from` has, and more
  static follow(from, to) {
    const file = files.get(from);
    if (file) files.set(to, file);
    return to;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = PageSetupXform;
