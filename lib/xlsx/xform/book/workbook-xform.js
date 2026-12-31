const BaseXform = require('../base-xform');
const StaticXform = require('../static-xform');
const lazy = require('../../../utils/lazy')({
  _: () => require('../../../utils/under-dash'),
  XmlStream: () => require('../../../utils/xml-stream'),
  PrintRanges: () => require('../../print-ranges'),
  ListXform: () => require('../list-xform'),
  DefinedNameXform: () => require('./defined-name-xform'),
  SheetXform: () => require('./sheet-xform'),
  WorkbookViewXform: () => require('./workbook-view-xform'),
  WorkbookPropertiesXform: () => require('./workbook-properties-xform'),
  WorkbookProtectionXform: () => require('./workbook-protection-xform'),
  WorkbookCalcPropertiesXform: () => require('./workbook-calc-properties-xform'),
  WorkbookPivotCacheXform: () => require('./workbook-pivot-cache-xform'),
  ExternalReferenceXform: () => require('./external-reference-xform'),
  AutoFilterXform: () => require('../sheet/auto-filter-xform'),
  Range: () => require('../../../doc/range'),
});

// a print area can be a formula, like OFFSET(...)
const isCalculated = ({ranges, formula}) =>
  !ranges.length || (formula !== undefined && formula.replace(/'[^']*'/g, '').includes('('));

const FILTER_NAME = '_xlnm._FilterDatabase';

const isHidden = sheet => !!sheet && (sheet.state === 'hidden' || sheet.state === 'veryHidden');

// Excel shows the active sheet, hidden or not. So another one must be active
const viewsOf = ({views, sheets}) => {
  const first = sheets.findIndex(sheet => sheet && !isHidden(sheet));
  if (first < 0) return views;
  const list = views && views.length ? views : [{}];
  if (!list.some(({activeTab}) => isHidden(sheets[activeTab || 0]))) return views;
  return list.map(view => (isHidden(sheets[view.activeTab || 0]) ? {...view, activeTab: first} : view));
};

const Children = BaseXform.lazyMap({
  fileVersion: ({constructor}) => constructor.STATIC_XFORMS.fileVersion,
  workbookPr: () => new lazy.WorkbookPropertiesXform(),
  workbookProtection: () => new lazy.WorkbookProtectionXform(),
  bookViews: () => new lazy.ListXform({
    tag: 'bookViews',
    count: false,
    childXform: new lazy.WorkbookViewXform(),
  }),
  sheets: () => new lazy.ListXform({tag: 'sheets', count: false, childXform: new lazy.SheetXform()}),
  externalReferences: () => new lazy.ListXform({
    tag: 'externalReferences',
    count: false,
    childXform: new lazy.ExternalReferenceXform(),
  }),
  definedNames: () => new lazy.ListXform({
    tag: 'definedNames',
    count: false,
    childXform: new lazy.DefinedNameXform({keepFormula: true}),
  }),
  calcPr: () => new lazy.WorkbookCalcPropertiesXform(),
  pivotCaches: () => new lazy.ListXform({
    tag: 'pivotCaches',
    count: false,
    childXform: new lazy.WorkbookPivotCacheXform(),
  }),
});

// The id of a sheet is its place in a list, and Excel gives them up to 65,534. With one of some billions, each walk
// through that list would take a minute
const MAX_ID = 1e6;
const renumber = sheets => {
  const known = new Set(sheets.map(({id}) => id));
  let next = 1;
  sheets.forEach(sheet => {
    if (sheet.id <= MAX_ID) return;
    while (known.has(next)) next++;
    known.add(next);
    sheet.id = next;
  });
};

class WorkbookXform extends BaseXform {
  constructor() {
    super();

    this.map = new Children(this);
  }

  prepare(model) {
    // with the chart sheets, if there are some
    model.sheets = model.sheetList || model.worksheets;
    model.views = viewsOf(model);
    model.definedNames = this._prepareNames(model);

    // collate all the print areas from all of the sheets and add them to the defined names
    const hasFilterName = place =>
      (model.definedNames || []).some(({name, localSheetId}) => name === FILTER_NAME && localSheetId === place);
    const printAreas = [];
    let index = 0; // sheets is sparse array - calc index manually
    model.sheets.forEach(sheet => {
      const {printArea, printTitlesColumn, printTitlesRow} = sheet.pageSetup || {};
      const add = (name, ranges, attributes) => {
        const text = lazy.PrintRanges.toFile(sheet.name, ranges);
        if (text) printAreas.push({name, ranges: [text], localSheetId: index, attributes});
      };
      // one name with all the areas: of two, Excel knows only the last
      if (printArea) add('_xlnm.Print_Area', printArea);
      if (printTitlesColumn || printTitlesRow) {
        add('_xlnm.Print_Titles', [printTitlesColumn, printTitlesRow].filter(Boolean));
      }
      // Excel looks for this one when a person sorts with the filter
      const filter = lazy.AutoFilterXform.refOf(sheet.autoFilter);
      if (filter && !hasFilterName(index)) add(FILTER_NAME, filter, {hidden: '1'});
      index++;
    });
    if (printAreas.length) {
      const key = ({name, localSheetId}) => `${name} ${localSheetId}`;
      const keys = new Set(printAreas.map(key));
      model.definedNames = model.definedNames.filter(name => !keys.has(key(name))).concat(printAreas);
    }

    (model.media || []).forEach((medium, i) => {
      // assign name
      medium.name = medium.type + (i + 1);
    });
  }

  // the names that this file can have, with the places of their sheets in it
  _prepareNames({definedNames, sheetList, worksheets, macros, preserved, plan}) {
    if (!definedNames) return undefined;
    const {externalLinks, macros: ownMacros} = preserved || {};
    const losesMacros = !!ownMacros && !macros;
    const isPlain = !!plan && !plan.hasMacros;
    const names = definedNames
      .filter(name => {
        if (!isPlain || !lazy.DefinedNameXform.hasMacroFunction(name)) return true;
        plan.warnings.add('macros.names');
        return false;
      })
      .filter(name => externalLinks || !lazy.DefinedNameXform.isOfOtherFile(name))
      .filter(name => !losesMacros || !lazy.DefinedNameXform.isMacro(name))
      .filter(name => {
        // sheets of Excel 4 macros may be lost, and Excel repairs a file with a name of no sheet
        const sheetName = lazy.DefinedNameXform.macroSheetOf(name);
        if (!sheetName) return true;
        return (sheetList || worksheets).some(sheet => sheet.name.toLowerCase() === sheetName.toLowerCase());
      })
      .map(name => {
        if (name.localSheetId === undefined) return name;
        const sheet = worksheets[name.localSheetId];
        const ranges = name.name === FILTER_NAME && sheet ? this._filterRanges(name, sheet) : name.ranges;
        const localSheetId = sheetList ? sheetList.indexOf(sheet) : name.localSheetId;
        return {...name, ranges, localSheetId, formula: ranges === name.ranges ? name.formula : undefined};
      });
    (sheetList || []).forEach(({definedNames: own = []}, localSheetId) =>
      own
        .filter(name => externalLinks || !lazy.DefinedNameXform.isOfOtherFile(name))
        .forEach(name => names.push({...name, ranges: [], localSheetId, formula: plan.formulaOf(name.formula)}))
    );
    return names;
  }

  // Excel keeps the range of the filter of a sheet in a hidden name too
  _filterRanges({ranges}, {name, autoFilter}) {
    const ref = lazy.AutoFilterXform.refOf(autoFilter);
    // Excel leaves the name when the filter goes away
    if (!ref) return ranges;
    const range = new lazy.Range(ref);
    range.sheetName = name;
    const isSame = ranges.length === 1 && new lazy.Range(ranges[0]).$range === range.$range;
    return isSame ? ranges : [range.$range];
  }

  render(xmlStream, model) {
    xmlStream.openXml(lazy.XmlStream.StdDocAttributes);
    xmlStream.openNode('workbook', WorkbookXform.WORKBOOK_ATTRIBUTES);

    this.map.fileVersion.render(xmlStream);
    this.map.workbookPr.render(xmlStream, model.properties);
    if (model.workbookProtection) this.map.workbookProtection.render(xmlStream, model.workbookProtection);
    // without one, the list needs no xform
    const renderList = (name, list) => {
      if (list && list.length) this.map[name].render(xmlStream, list);
    };
    renderList('bookViews', model.views);
    renderList('sheets', model.sheets);
    renderList('externalReferences', model.externalReferences);
    renderList('definedNames', model.definedNames);
    const {fullCalcOnLoad = model.hasOldResults} = model.calcProperties || {};
    this.map.calcPr.render(xmlStream, {...model.calcProperties, fullCalcOnLoad});
    renderList('pivotCaches', (model.pivotTables || []).concat(model.pivotCaches || []));

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case 'workbook':
        return true;
      default:
        // not in the model, that people see: only preserve-read.js wants to know
        if (node.name === 'workbookPr') this.codeName = node.attributes.codeName;
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        return true;
    }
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
      case 'workbook':
        this.model = {
          sheets: this._found('sheets'),
          properties: this._found('workbookPr') || {},
          views: this._found('bookViews'),
          calcProperties: {},
        };
        ['workbookProtection', 'definedNames'].forEach(child => {
          const model = this._found(child);
          if (model) this.model[child] = model;
        });
        return false;
      default:
        // not quite sure how we get here!
        return true;
    }
  }

  _found(name) {
    return BaseXform.modelIn(this.map, name);
  }

  // The file of a sheet. If rel.Target start with `[space]/xl/` or `/xl/` , then it will be replaced with
  // `''` and spliced behind `xl/`, otherwise it will be spliced directly behind `xl/`
  static pathOf({Target}) {
    return `xl/${Target.replace(/^(\s|\/xl\/)+/, '')}`;
  }

  reconcile(model) {
    const rels = (model.workbookRels || []).reduce((map, rel) => {
      map[rel.Id] = rel;
      return map;
    }, Object.create(null));

    // reconcile sheet ids, rIds and names
    // by their place in the file, where chart sheets have one too. `localSheetId` is this place
    const worksheets = [];
    let worksheet;

    renumber(model.sheets || []);
    (model.sheets || []).forEach((sheet, index) => {
      const rel = rels[sheet.rId];
      if (!rel) {
        return;
      }
      worksheet = model.worksheetHash[WorkbookXform.pathOf(rel)];
      // If there are "chartsheets" in the file, rel.Target will
      // come out as chartsheets/sheet1.xml or similar here, and
      // that won't be in model.worksheetHash. See ../../preserve-read.js
      if (worksheet) {
        worksheet.name = sheet.name;
        worksheet.id = sheet.id;
        worksheet.state = sheet.state;
        worksheets[index] = worksheet;
      }
    });

    // reconcile print areas
    const definedNames = [];
    lazy._.each(model.definedNames, definedName => {
      if (definedName.name === '_xlnm.Print_Area' && !isCalculated(definedName)) {
        worksheet = worksheets[definedName.localSheetId];
        if (worksheet) {
          if (!worksheet.pageSetup) {
            worksheet.pageSetup = {};
          }
          const areas = definedName.ranges.map(lazy.PrintRanges.fromFile).filter(Boolean);
          // ExcelJS writes a name for each area
          if (worksheet.pageSetup.printArea) areas.unshift(worksheet.pageSetup.printArea);
          if (areas.length) worksheet.pageSetup.printArea = areas.join('&&');
        }
      } else if (definedName.name === '_xlnm.Print_Titles') {
        worksheet = worksheets[definedName.localSheetId];
        if (worksheet) {
          if (!worksheet.pageSetup) {
            worksheet.pageSetup = {};
          }

          // Excel writes $1:$2, and other programs 1:2
          const titles = definedName.ranges.map(lazy.PrintRanges.fromFile);
          const row = titles.find(range => /^\d+:\d+$/.test(range));
          const column = titles.find(range => /^[A-Z]+:[A-Z]+$/.test(range));
          if (row) worksheet.pageSetup.printTitlesRow = row;
          if (column) worksheet.pageSetup.printTitlesColumn = column;
        }
      } else {
        definedNames.push(definedName);
      }
    });
    model.definedNames = definedNames;

    // used by sheets to build their image models
    model.media.forEach((media, i) => {
      media.index = i;
    });
  }
}

WorkbookXform.WORKBOOK_ATTRIBUTES = {
  xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  'mc:Ignorable': 'x15',
  'xmlns:x15': 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main',
};
WorkbookXform.STATIC_XFORMS = {
  fileVersion: new StaticXform({
    tag: 'fileVersion',
    $: {appName: 'xl', lastEdited: 5, lowestEdited: 5, rupBuild: 9303},
  }),
};

module.exports = WorkbookXform;
