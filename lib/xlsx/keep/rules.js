// What oxcel writes itself in the parts of a file. All the rest is kept, so this is the list to
// change when a model learns something new.
//
// A rule is about one element:
//  known     attributes that are in the model. The model wins
//  written   attributes that oxcel writes with a fixed value. That value is not worth keeping
//  soft      attributes that the model may set, but does not read: they stay if it does not
//  keys      known attributes that tell which element of the new file is the same. If there is none,
//            nothing is kept: the user took it away or changed it
//  isRange   its keys are the first and the last of some columns, and it may be in pieces now
//  text      a value that oxcel writes. Another one takes its place
//  isAlone   it comes back even if oxcel writes no such element
//  order     its children in the order of the format
//  children  {name: rule}. A child without a rule is kept as it is
// OWN is an element that is all in the model. DROP is one that must not come back
const OWN = 'own';
const DROP = 'drop';

const list = text => text.split(' ');

// the uri of an `ext` that is in the model
const OWN_EXTENSIONS = new Set([
  '{78C0D931-6437-407D-A8EE-F0AAD7539E65}', // conditional formats
  '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}', // data validations
]);

// the styles of slicers and timelines that oxcel writes. Those of a file take their place
const PLAIN_STYLES = [
  'slicerStyles defaultSlicerStyle="SlicerStyleLight1"',
  'timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1"',
];
const PLAIN_EXTENSION = new RegExp(`^\\s*<x1[45]:(?:${PLAIN_STYLES.join('|')})\\s*/>\\s*$`);

const worksheet = {
  isAlone: true,
  order: list(
    'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst'
  ),
  children: {
    sheetPr: {
      isAlone: true,
      known: ['codeName'],
      order: list('tabColor outlinePr pageSetUpPr'),
      children: {
        // the rest is about this color
        tabColor: {keys: list('rgb theme indexed auto')},
        outlinePr: {isAlone: true, known: ['summaryBelow', 'summaryRight']},
        pageSetUpPr: {isAlone: true, known: ['fitToPage']},
      },
    },
    dimension: OWN,
    sheetViews: {
      order: list('sheetView extLst'),
      children: {
        sheetView: {
          keys: ['workbookViewId'],
          known: list(
            'workbookViewId rightToLeft showRuler showRowColHeaders showGridLines zoomScale zoomScaleNormal view'
          ),
          soft: ['tabSelected'],
          order: list('pane selection pivotSelection extLst'),
          // `selection` stays only with the panes that it was made for. See selectionsOf
          children: {pane: OWN, selection: OWN, pivotSelection: DROP},
        },
      },
    },
    sheetFormatPr: {
      known: list('defaultRowHeight outlineLevelRow outlineLevelCol x14ac:dyDescent defaultColWidth'),
      soft: ['customHeight'],
    },
    cols: {
      children: {
        col: {
          keys: ['min', 'max'],
          isRange: true,
          known: list('min max width style hidden outlineLevel collapsed customWidth'),
        },
      },
    },
    sheetData: OWN,
    sheetProtection: {
      known: list(
        'sheet selectLockedCells selectUnlockedCells formatCells formatColumns formatRows insertColumns insertRows insertHyperlinks deleteColumns deleteRows sort autoFilter pivotTables algorithmName hashValue saltValue spinCount objects scenarios password'
      ),
    },
    autoFilter: {keys: ['ref'], known: ['ref']},
    mergeCells: OWN,
    conditionalFormatting: OWN,
    dataValidations: {known: ['count'], children: {dataValidation: OWN}},
    hyperlinks: {children: {hyperlink: {keys: ['ref'], known: list('ref r:id tooltip location')}}},
    printOptions: {isAlone: true, known: list('headings gridLines horizontalCentered verticalCentered')},
    pageMargins: OWN,
    rowBreaks: OWN,
    pageSetup: {
      isAlone: true,
      known: list(
        'paperSize orientation horizontalDpi verticalDpi pageOrder blackAndWhite draft cellComments errors scale fitToWidth fitToHeight firstPageNumber useFirstPageNumber usePrinterDefaults copies'
      ),
    },
    headerFooter: {
      // how the texts of a page that has none yet will be
      isAlone: true,
      known: ['differentFirst', 'differentOddEven'],
      children: {
        oddHeader: OWN,
        oddFooter: OWN,
        evenHeader: OWN,
        evenFooter: OWN,
        firstHeader: OWN,
        firstFooter: OWN,
      },
    },
    drawing: OWN,
    legacyDrawing: OWN,
    picture: OWN,
    tableParts: OWN,
  },
};

const workbook = {
  isAlone: true,
  order: list(
    'fileVersion fileSharing workbookPr AlternateContent workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst'
  ),
  children: {
    fileVersion: {
      isAlone: true,
      written: {appName: 'xl', lastEdited: '5', lowestEdited: '5', rupBuild: '9303'},
      // the numbers of a program without a name are not those of an Excel: 4 and 3820 are a beta, and Excel does not
      // open a file of that one
      needs: 'appName',
    },
    workbookPr: {
      isAlone: true,
      known: ['date1904', 'codeName'],
      written: {defaultThemeVersion: '164011', filterPrivacy: '1'},
    },
    // where the file was, and which version of it this was in a cloud. Both are wrong from now on
    AlternateContent: DROP,
    revisionPtr: DROP,
    workbookProtection: OWN,
    bookViews: {
      children: {
        workbookView: {known: list('xWindow yWindow windowWidth windowHeight firstSheet activeTab visibility')},
      },
    },
    sheets: OWN,
    externalReferences: OWN,
    definedNames: OWN,
    // Excel calculates again what an older version saved, and it must: a formula may have an old result
    calcPr: {isAlone: true, known: ['calcId'], soft: ['fullCalcOnLoad']},
    pivotCaches: OWN,
  },
};

const table = {
  isAlone: true,
  known: list('id name displayName ref totalsRowCount headerRowCount'),
  // another value says that there was never a row of totals
  written: {totalsRowShown: '1'},
  order: list('autoFilter sortState tableColumns tableStyleInfo extLst'),
  children: {
    autoFilter: OWN,
    tableColumns: {
      known: ['count'],
      children: {
        tableColumn: {
          known: list('name totalsRowLabel totalsRowFunction dataDxfId dxfId'),
          order: list('calculatedColumnFormula totalsRowFormula xmlColumnPr extLst'),
          children: {calculatedColumnFormula: OWN, totalsRowFormula: OWN},
        },
      },
    },
    tableStyleInfo: OWN,
  },
};

// `table` for a quick look. The ids of its columns are not in the model, but almost always they are 1, 2, 3...
const {tableColumns} = table.children;
const {tableColumn} = tableColumns.children;
const usualTable = {
  ...table,
  children: {
    ...table.children,
    tableColumns: {
      ...tableColumns,
      children: {tableColumn: {...tableColumn, known: [...tableColumn.known, 'id']}},
    },
  },
};

const styleSheet = {
  isAlone: true,
  order: list('numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst'),
  children: {
    numFmts: OWN,
    fonts: OWN,
    fills: OWN,
    borders: OWN,
    cellStyleXfs: OWN,
    cellXfs: OWN,
    cellStyles: OWN,
    dxfs: OWN,
    tableStyles: {
      isAlone: true,
      written: {count: '0', defaultTableStyle: 'TableStyleMedium2', defaultPivotStyle: 'PivotStyleLight16'},
    },
  },
};

const app = {
  main: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  isAlone: true,
  order: list(
    'Template TotalTime Application DocSecurity ScaleCrop HeadingPairs TitlesOfParts Company Manager HLinks LinksUpToDate SharedDoc HyperlinkBase HyperlinksChanged AppVersion'
  ),
  children: {
    HeadingPairs: OWN,
    TitlesOfParts: OWN,
    Company: OWN,
    Manager: OWN,
    // of the signature that is gone
    DigSig: DROP,
    // the links and their places are in the sheets
    HLinks: DROP,
    Application: OWN,
    // a program may take the defaults of a chart from the version of Excel
    AppVersion: {text: '16.0300'},
    DocSecurity: {text: '0'},
    ScaleCrop: {text: 'false'},
    LinksUpToDate: {text: 'false'},
    SharedDoc: {text: 'false'},
    HyperlinksChanged: {text: 'false'},
  },
};

const core = {
  isAlone: true,
  order: [],
  children: Object.fromEntries(
    list(
      'creator title subject description language keywords category lastModifiedBy lastPrinted revision contentStatus created modified'
    ).map(name => [name, OWN])
  ),
};

module.exports = {
  OWN,
  DROP,
  OWN_EXTENSIONS,
  PLAIN_EXTENSION,
  worksheet,
  workbook,
  table,
  usualTable,
  styleSheet,
  app,
  core,
};
