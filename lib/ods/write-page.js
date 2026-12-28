// How the sheets are on paper and on the screen, for an .ods
const {element, xmlEncode} = require('./xml');
const {encodeText} = require('./write-texts');
const {PAPERS} = require('./page');
const {inches} = require('./units');
const {parseArea, parseAreas} = require('../doc/data-validations');

// ---------------------------------------------------------------------------------------------
// Headers and footers, from the codes of Excel

const CODES =
  /&(?:([LCR])|([PNDTAFG])([+-]\d+)?|(Z&F|Z)|([BIUESXY])|"([^"]*)"|(\d+) ?|K([0-9A-F]{6}|\d\d[+-]\d{3})|(&))/gi;
const FIELDS = {
  N: ['text:page-count', undefined, '1'],
  D: ['text:date', undefined, ''],
  T: ['text:time', undefined, ''],
  A: ['text:sheet-name', undefined, ''],
  F: ['text:file-name', {'text:display': 'name-and-extension'}, ''],
  Z: ['text:file-name', {'text:display': 'path'}, ''],
  'Z&F': ['text:file-name', {'text:display': 'full'}, ''],
};
const fieldOf = (code, adjust) => {
  if (code === 'P') {
    const by = adjust ? `${+adjust}` : undefined;
    return element('text:page-number', {'text:page-adjust': by}, '1');
  }
  const [name, attributes, text] = FIELDS[code];
  return element(name, attributes, text) + (adjust ? xmlEncode(adjust) : '');
};
const TOGGLES = {B: 'bold', I: 'italic', U: 'underline', E: 'underline', S: 'strike'};

// {L, C, R}, each with lines of [{xml, font}]
const regionsOf = (code, warn) => {
  const regions = {};
  let region = 'C';
  let font = {};
  const add = xml => {
    if (!xml) return;
    if (!regions[region]) regions[region] = [[]];
    const lines = regions[region];
    lines[lines.length - 1].push({xml, font});
  };
  const addText = text =>
    text.split(/\r\n|\r|\n/).forEach((line, i) => {
      if (i) {
        if (!regions[region]) regions[region] = [[]];
        regions[region].push([]);
      }
      add(encodeText(line));
    });
  let at = 0;
  for (const found of `${code}`.matchAll(CODES)) {
    const [all, side, field, adjust, path, toggle, name, size, color, and] = found;
    addText(code.slice(at, found.index));
    at = found.index + all.length;
    if (side) {
      region = side.toUpperCase();
      font = {};
    } else if (/^g$/i.test(field)) {
      warn('headerPictures');
    } else if (field || path) {
      add(fieldOf((field || path).toUpperCase(), adjust));
    } else if (toggle) {
      const key = toggle.toUpperCase();
      const value = {X: 'superscript', Y: 'subscript'}[key];
      if (value) font = {...font, vertAlign: font.vertAlign === value ? undefined : value};
      else {
        const usual = key === 'E' ? 'double' : true;
        font = {...font, [TOGGLES[key]]: font[TOGGLES[key]] ? undefined : usual};
      }
    } else if (name !== undefined) {
      const [face, look = ''] = name.split(',');
      font = {...font, bold: /bold/i.test(look), italic: /italic|oblique/i.test(look)};
      if (face && face !== '-') font.name = face;
    } else if (size) {
      font = {...font, size: +size};
    } else if (color) {
      font = {
        ...font,
        color: color.length === 6 && !/[+-]/.test(color) ? {argb: `FF${color}`} : undefined,
      };
    } else if (and) {
      add('&amp;');
    }
  }
  addText(`${code}`.slice(at));
  return regions;
};

const headerXml = (tag, code, styles, warn) => {
  const regions = regionsOf(code || '', warn);
  const children = ['L', 'C', 'R'].map(key => {
    const lines = regions[key];
    if (!lines) return undefined;
    const name = {L: 'left', C: 'center', R: 'right'}[key];
    const paragraphs = lines.map(line =>
      element(
        'text:p',
        undefined,
        // LibreOffice has another usual font here than in the cells
        line.map(({xml, font}) => {
          const {name: usual, size} = styles.defaultFont;
          const own = {name: usual, size, ...font};
          return element('text:span', {'text:style-name': styles.spanOf(own)}, xml);
        })
      )
    );
    return element(`style:region-${name}`, undefined, paragraphs);
  });
  return element(tag, undefined, children);
};

// {layout, master} with the elements of the page of a sheet. `styles` are those of the headers
const pageOf = (sheet, number, {styles, warn}) => {
  const {name, pageSetup: setup = {}, headerFooter = {}} = sheet;
  const margins = {left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, ...setup.margins};
  const paper = PAPERS.find(([id]) => id === +(setup.paperSize || 1)) || PAPERS[0];
  const [short, long] = [paper[1], paper[2]].map(size => inches(size / 25.4));
  const isWide = setup.orientation === 'landscape';
  const has = end => ['odd', 'even', 'first'].some(kind => headerFooter[`${kind}${end}`]);
  const outside = (tag, end, side) =>
    has(end) && margins[tag] < margins[side] ? margins[tag] : margins[side];
  const [top, bottom] = [outside('header', 'Header', 'top'), outside('footer', 'Footer', 'bottom')];
  const {scale, fitToPage, fitToWidth, fitToHeight} = setup;
  const isFit = fitToPage !== undefined ? fitToPage : !!(fitToWidth || fitToHeight) && !scale;
  const pages = value => (value === undefined ? 1 : +value || undefined);
  const centered = [
    setup.horizontalCentered && 'horizontal',
    setup.verticalCentered && 'vertical',
  ].filter(Boolean);
  const printed = [
    'objects charts drawings zero-values',
    setup.showGridLines && 'grid',
    setup.showRowColHeaders && 'headers',
    /^(?:asDisplayed|atEnd)$/.test(setup.cellComments) && 'annotations',
  ];
  const properties = element('style:page-layout-properties', {
    'fo:page-width': isWide ? long : short,
    'fo:page-height': isWide ? short : long,
    'style:print-orientation': isWide ? 'landscape' : 'portrait',
    'fo:margin-top': inches(top),
    'fo:margin-bottom': inches(bottom),
    'fo:margin-left': inches(margins.left),
    'fo:margin-right': inches(margins.right),
    'style:print-page-order': setup.pageOrder === 'overThenDown' ? 'ltr' : 'ttb',
    'style:first-page-number': setup.firstPageNumber || 'continue',
    'style:scale-to': isFit ? undefined : `${scale || 100}%`,
    'style:scale-to-X': isFit ? pages(fitToWidth) : undefined,
    'style:scale-to-Y': isFit ? pages(fitToHeight) : undefined,
    'style:table-centering': centered.length === 2 ? 'both' : centered[0] || 'none',
    'style:print': printed.filter(Boolean).join(' '),
    'style:writing-mode': 'lr-tb',
  });
  // How far the text is from the cells. The height has both
  const gapOf = (end, size) => {
    const lines = ['odd', 'even', 'first'].map(
      kind => `${headerFooter[`${kind}${end}`] || ''}`.split('\n').length
    );
    return Math.max(0, size - ((Math.max(...lines) * styles.defaultFont.size) / 72));
  };
  const area = (tag, end, size) =>
    has(end)
      ? element(
          `style:${tag}-style`,
          undefined,
          element('style:header-footer-properties', {
            'fo:min-height': inches(Math.max(0, size)),
            'fo:margin-left': '0in',
            'fo:margin-right': '0in',
            [`fo:margin-${tag === 'header' ? 'bottom' : 'top'}`]: inches(gapOf(end, size)),
          })
        )
      : element(`style:${tag}-style`);
  const layoutName = `pm${number}`;
  const layout = element('style:page-layout', {'style:name': layoutName}, [
    properties,
    area('header', 'Header', margins.top - top),
    area('footer', 'Footer', margins.bottom - bottom),
  ]);
  const parts = [
    ['header', 'Header'],
    ['footer', 'Footer'],
  ].map(([tag, end]) => {
    if (!has(end)) return element(`style:${tag}`, {'style:display': 'false'});
    const xml = (suffix, kind) =>
      headerXml(`style:${tag}${suffix}`, headerFooter[`${kind}${end}`], styles, warn);
    return [
      xml('', 'odd'),
      headerFooter.differentOddEven && xml('-left', 'even'),
      headerFooter.differentFirst && xml('-first', 'first'),
    ];
  });
  const masterName = `mp${number}`;
  const master = element(
    'style:master-page',
    {
      'style:name': masterName,
      'style:display-name': `PageStyle_${name}`,
      'style:page-layout-name': layoutName,
    },
    parts
  );
  return {name: masterName, layout, master};
};

// the areas of a sheet that are printed
const printAreasOf = ({pageSetup: {printArea} = {}}) =>
  printArea
    ? `${printArea}`
        .split(/&&|,/)
        .map(text => parseArea(text.trim().replace(/^.*!/, '')))
        .filter(Boolean)
    : [];

// ---------------------------------------------------------------------------------------------
// The settings of the program

const TYPES = {boolean: 'boolean', number: 'int', string: 'string'};
const itemsXml = items =>
  Object.keys(items)
    .filter(name => items[name] !== undefined)
    .map(name =>
      element(
        'config:config-item',
        {
          'config:name': name,
          'config:type': /SplitMode$|ZoomType$/.test(name) ? 'short' : TYPES[typeof items[name]],
        },
        xmlEncode(`${items[name]}`)
      )
    );
const entryXml = (name, ...children) =>
  element('config:config-item-map-entry', {'config:name': name}, children);

const viewOf = ({views, name}) => {
  const [view = {}] = views || [];
  const {state, xSplit = 0, ySplit = 0, topLeftCell, activeCell, zoomScale} = view;
  const isFrozen = state === 'frozen' && (xSplit || ySplit);
  const [place] = topLeftCell ? parseAreas(`${topLeftCell}`) : [];
  const [cursor] = activeCell ? parseAreas(`${activeCell}`) : [];
  const [left, top] = place ? [place.left - 1, place.top - 1] : [xSplit, isFrozen ? ySplit : 0];
  // 0 is no split, 1 one that moves, and 2 one that does not
  const [across, down] = isFrozen ? [xSplit && 2, ySplit && 2] : [0, 0];
  return entryXml(
    name,
    itemsXml({
      CursorPositionX: cursor ? cursor.left - 1 : 0,
      CursorPositionY: cursor ? cursor.top - 1 : 0,
      HorizontalSplitMode: across || 0,
      VerticalSplitMode: down || 0,
      HorizontalSplitPosition: across ? xSplit : 0,
      VerticalSplitPosition: down ? ySplit : 0,
      // the part that has the cursor
      ActiveSplitRange: across ? 3 : 2,
      PositionLeft: across || !place ? 0 : left,
      PositionRight: across ? left : 0,
      PositionTop: 0,
      PositionBottom: top,
      ZoomType: 0,
      ZoomValue: zoomScale || 100,
      PageViewZoomValue: 60,
      ShowGrid: view.showGridLines !== false,
      HasColumnRowHeaders: view.showRowColHeaders !== false,
    })
  );
};

const settingsXml = (workbook, sheets) => {
  const [{activeTab = 0} = {}] = workbook.views || [];
  const isShown = sheet => sheet && !/^(?:very)?hidden$/i.test(sheet.state);
  const active = isShown(sheets[activeTab]) ? sheets[activeTab] : sheets.find(isShown);
  const [view = {}] = (active && active.views) || [];
  const book = itemsXml({
    ActiveTable: active ? active.name : undefined,
    HasSheetTabs: true,
    ShowPageBreakPreview: view.style === 'pageBreakPreview',
    ShowGrid: true,
    HasColumnRowHeaders: true,
  });
  const tables = element(
    'config:config-item-map-named',
    {'config:name': 'Tables'},
    sheets.map(viewOf)
  );
  return element(
    'config:config-item-set',
    {'config:name': 'ooo:view-settings'},
    element(
      'config:config-item-map-indexed',
      {'config:name': 'Views'},
      element('config:config-item-map-entry', undefined, itemsXml({ViewId: 'view1'}), tables, book)
    )
  );
};

module.exports = {pageOf, printAreasOf, settingsXml};
