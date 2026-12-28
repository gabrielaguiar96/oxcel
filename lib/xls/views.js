// The views that a user made of an .xls. An .xlsx has a list of them, and each sheet says how it looks
// in each one: the same numbers as in the sheet itself, in other places
/* eslint-disable no-bitwise */
const colCache = require('../utils/col-cache');
const PageMarginsXform = require('../xlsx/xform/sheet/page-margins-xform');
const PrintOptionsXform = require('../xlsx/xform/sheet/print-options-xform');
const PageSetupXform = require('../xlsx/xform/sheet/page-setup-xform');
const HeaderFooterXform = require('../xlsx/xform/sheet/header-footer-xform');
const {element} = require('./xml');
const {breaksOf, viewFilterOf} = require('./elements');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PANES = ['bottomRight', 'topRight', 'bottomLeft', 'topLeft'];
const STATES = [undefined, 'hidden', 'veryHidden'];
const NOWHERE = 0xffff;

const xforms = {
  margins: new PageMarginsXform(),
  options: new PrintOptionsXform(),
  setup: new PageSetupXform(),
  texts: new HeaderFooterXform(),
};

const addressOf = (row, col) => colCache.encodeAddress(Math.min(row, 65535) + 1, Math.min(col, 255) + 1);

// all of a column or of a row is more in an .xlsx
const rangeOf = ([top, bottom, left, right]) => {
  const last = [
    top === 0 && bottom >= 65535 ? 1048576 : Math.max(top, bottom) + 1,
    left === 0 && right >= 255 ? 16384 : Math.max(left, right) + 1,
  ];
  const [from, to] = [addressOf(top, left), colCache.encodeAddress(...last)];
  return from === to ? from : `${from}:${to}`;
};

const flagsOf = flags => bit => (flags & (1 << bit) ? 1 : undefined);

// The views of the workbook. `idOf` takes the number of a sheet in them. MS-XLS 2.4.333
const workbookViews = (views, idOf) => {
  const known = new Set();
  const list = views
    .filter(([guid]) => !known.has(guid) && known.add(guid))
    .map(([guid, sheet, x, y, width, height, ratio, flags, more, minutes, name]) => {
      const has = flagsOf(flags);
      const isOff = bit => (has(bit) ? undefined : 0);
      const isPersonal = more & 1;
      return element('customWorkbookView', {
        name,
        guid,
        autoUpdate: has(13),
        mergeInterval: isPersonal ? minutes : undefined,
        changesSavedWin: has(13) && has(14),
        onlySync: has(15),
        personalView: isPersonal ? 1 : undefined,
        includePrintSettings: isOff(10),
        includeHiddenRowCol: isOff(11),
        maximized: has(7),
        minimized: more & 2 ? 1 : undefined,
        showHorizontalScroll: isOff(4),
        showVerticalScroll: isOff(5),
        showSheetTabs: isOff(6),
        xWindow: x || undefined,
        yWindow: y || undefined,
        windowWidth: Math.max(width, 0),
        windowHeight: Math.max(height, 0),
        tabRatio: ratio === 600 ? undefined : Math.min(ratio, 1000),
        activeSheetId: idOf(has(12) ? undefined : sheet),
        showFormulaBar: isOff(0),
        showStatusbar: isOff(1),
        showComments: {0: 'commNone', 2: 'commIndAndComment'}[(flags >> 2) & 3],
        showObjects: {1: 'placeholders', 2: 'none'}[(flags >> 8) & 3],
      });
    });
  return element('customWorkbookViews', {}, list);
};

const paneOf = ({first, split, rest, pane}, has) => {
  // these are columns and rows, also if they are not frozen. MS-OI29500 2.1.640
  const [x, y] = [has(17) && split[0], has(18) && split[1]];
  if (!(x > 0) && !(y > 0)) return undefined;
  const placeOf = (isSplit, number, usual) => (isSplit && number !== NOWHERE ? number : usual);
  return element('pane', {
    xSplit: x > 0 ? x : undefined,
    ySplit: y > 0 ? y : undefined,
    topLeftCell: addressOf(placeOf(y > 0, rest[1], first[0]), placeOf(x > 0, rest[0], first[1])),
    activePane: PANES[pane & 3],
    state: has(15) ? (has(16) && 'frozen') || 'frozenSplit' : undefined,
  });
};

const selectionOf = ({selections, pane}) => {
  const list = selections.filter(([where]) => where === pane);
  if (!list.length) return undefined;
  const [[, row, col, index]] = list;
  const ranges = list.flatMap(one => one.slice(4));
  return element('selection', {
    pane: pane === 3 ? undefined : PANES[pane & 3],
    activeCell: addressOf(row, col),
    activeCellId: index && index < ranges.length ? index : undefined,
    sqref: ranges.length ? ranges.map(rangeOf).join(' ') : addressOf(row, col),
  });
};

// How a sheet is in each view, as {element, rels, lost}. `known` are the views of the workbook, and
// `page` gives the model of the paper: {setup, texts, printer, ofChart}, with a rel for the printer, and
// all of it as elements for a chart.
// `filterRange` finds the range of a filter by the view
const sheetViews = (views, {known, isChart, page, filterRange, looks}) => {
  const rels = [];
  const seen = new Set();
  let lost = 0;
  const list = views.map(view => {
    const {guid, scale, color, flags, first} = view;
    if (!known.has(guid) || seen.has(guid)) {
      lost++;
      return undefined;
    }
    seen.add(guid);
    const has = flagsOf(flags);
    const isOff = bit => (has(bit) ? undefined : 0);
    // MS-XLS says that `state` is only for a chart, but MS-XLSB has it at the same place for each sheet
    const about = {
      guid,
      scale: scale === 100 ? undefined : Math.min(Math.max(scale, 10), 400),
      state: STATES[(flags >> 22) & 3],
    };

    const {setup, texts, printer, ofChart} = page(view, `rIdView${rels.length + 1}`);
    if (printer) rels.push(printer);
    if (isChart) {
      const own = {...about, zoomToFit: has(30)};
      return element('customSheetView', own, ofChart);
    }
    const setupXml = xforms.setup.toXml(view.paper && setup);
    const pageXml = [
      xforms.margins.toXml(setup.margins),
      xforms.options.toXml({
        showRowColHeaders: has(8),
        showGridLines: has(9),
        horizontalCentered: has(6) || setup.horizontalCentered,
        verticalCentered: has(7) || setup.verticalCentered,
      }),
      printer
        ? setupXml.replace(/^<pageSetup/, () => `<pageSetup xmlns:r="${RELATIONSHIPS}" r:id="${printer.Id}"`)
        : setupXml,
      xforms.texts.toXml(texts),
    ];
    let filter;
    if (has(13) || has(14) || view.filters.length || view.newFilters.length || view.sorts.length) {
      const ref = filterRange(guid);
      const {xml, lost: some} = ref ? viewFilterOf(ref, view, looks) : {lost: 1};
      filter = xml;
      lost += some;
    }
    const isLayout = has(27);
    return element(
      'customSheetView',
      {
        ...about,
        colorId: color < 64 ? color : undefined,
        showPageBreaks: has(0),
        showFormulas: has(1),
        showGridLines: isOff(2),
        showRowCol: isOff(3),
        outlineSymbols: isOff(4),
        zeroValues: isOff(5),
        fitToPage: has(10),
        printArea: has(11),
        // these need a range, and it may be gone
        filter: filter && has(13),
        showAutoFilter: filter && has(14),
        hiddenRows: (flags >> 19) & 3 ? 1 : undefined,
        hiddenColumns: has(21),
        filterUnique: filter && has(25),
        view: (isLayout && 'pageLayout') || (has(26) && 'pageBreakPreview') || undefined,
        showRuler: isLayout ? isOff(29) : undefined,
        topLeftCell: first[0] || first[1] ? addressOf(...first) : undefined,
      },
      paneOf(view, has),
      selectionOf(view),
      view.rowBreaks && breaksOf('rowBreaks', view.rowBreaks, 16383, 3),
      view.colBreaks && breaksOf('colBreaks', view.colBreaks, 1048575, 3),
      pageXml,
      filter
    );
  });
  const kept = list.filter(Boolean);
  return {element: kept.length > 0 && element('customSheetViews', {}, kept), rels, lost};
};

module.exports = {workbookViews, sheetViews};
