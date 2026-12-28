// How the sheets of an .ods are on paper and on the screen
const {childrenOf, childOf, find, textOf} = require('./xml');
const {paragraphsOf, walk} = require('./texts');
const {fontOf} = require('./styles');
const {toPoints, toInches, round, isTrue} = require('./units');
const {splitAt, areaOf, UnknownFormula} = require('./formulas');
const colCache = require('../utils/col-cache');

// the numbers that Excel has for the sizes of paper, in millimeters
const PAPERS = [
  [1, 215.9, 279.4],
  [3, 279.4, 431.8],
  [5, 215.9, 355.6],
  [6, 139.7, 215.9],
  [7, 184.2, 266.7],
  [8, 297, 420],
  [9, 210, 297],
  [11, 148, 210],
  [12, 257, 364],
  [13, 182, 257],
  [20, 104.8, 241.3],
  [27, 110, 220],
  [28, 162, 229],
  [34, 176, 125],
  [37, 98.4, 190.5],
  [66, 420, 594],
  [70, 105, 148],
];

// if the file does not say it
const MARGIN = '2cm';

const paperOf = (width, height) => {
  const [short, long] = [Math.min(width, height), Math.max(width, height)].map(
    points => (points * 25.4) / 72
  );
  const paper = PAPERS.find(
    ([, a, b]) => Math.abs(Math.min(a, b) - short) < 1.5 && Math.abs(Math.max(a, b) - long) < 1.5
  );
  return paper && paper[0];
};

// ---------------------------------------------------------------------------------------------
// Headers and footers, as the codes of Excel

const FIELDS = {
  'text:page-number': '&P',
  'text:page-count': '&N',
  'text:date': '&D',
  'text:time': '&T',
  'text:sheet-name': '&A',
  'text:file-name': '&F',
  'text:title': '&F',
};
const styleName = ({bold, italic}) =>
  [bold && 'Bold', italic && 'Italic'].filter(Boolean).join(' ') || 'Regular';

const fontCode = (font, before) => {
  let code = '';
  if (font.name && (font.name !== before.name || styleName(font) !== styleName(before))) {
    code += `&"${font.name.replace(/"/g, '')},${styleName(font)}"`;
  } else if (styleName(font) !== styleName(before)) {
    code += `&"-,${styleName(font)}"`;
  }
  if (font.size && font.size !== before.size) code += `&${Math.round(font.size)}`;
  ['underline', 'strike'].forEach(key => {
    if (!!font[key] !== !!before[key]) code += {underline: '&U', strike: '&S'}[key];
  });
  const color = font.color && font.color.argb !== 'FF000000' ? font.color.argb.slice(2) : '';
  const last = before.color && before.color.argb !== 'FF000000' ? before.color.argb.slice(2) : '';
  if (color !== last) code += `&K${color || '000000'}`;
  return code;
};

const codeOfRegion = (item, styles) => {
  let code = '';
  let before = {size: styles.baseFont.size, name: styles.baseFont.name};
  paragraphsOf(item).forEach((paragraph, i) => {
    if (i) code += '\n';
    // a field has a text, and its code takes the place of it
    const withFields = parent => ({
      ...parent,
      children: parent.children.map(child => {
        if (typeof child === 'string') return child.replace(/&/g, '&&');
        const field = FIELDS[child.name];
        if (!field) return withFields(child);
        const isPath =
          child.name === 'text:file-name' &&
          ['full', 'path'].includes(child.attributes['text:display']);
        return isPath ? '&Z&F' : field;
      }),
    });
    walk(withFields(paragraph), (text, names) => {
      if (!text) return;
      const own = names.map(name => styles.propertiesOf('text', name, 'style:text-properties'));
      const font = {
        ...before,
        ...(own.length && {
          bold: undefined,
          italic: undefined,
          underline: undefined,
          strike: undefined,
          color: undefined,
        }),
        ...fontOf(Object.assign({}, ...own), styles.faces),
      };
      const change = fontCode(font, before);
      // the digits of a text would be a part of the size
      code += change + (/\d$/.test(change) && /^\d/.test(text) ? ' ' : '') + text;
      before = font;
    });
  });
  return code;
};

const headerOf = (item, styles) => {
  if (!item || item.attributes['style:display'] === 'false') return undefined;
  const regions = ['left', 'center', 'right'].map(side => childOf(item, `style:region-${side}`));
  if (!regions.some(Boolean)) {
    const code = codeOfRegion(item, styles);
    return code ? `&C${code}` : undefined;
  }
  const codes = regions.map((region, i) => {
    const code = region && codeOfRegion(region, styles);
    return code ? `&${'LCR'[i]}${code}` : '';
  });
  return codes.join('') || undefined;
};

// what is in the page of a style of a sheet
const setPage = (sheet, name, ofFile) => {
  const styles = ofFile.forPages();
  const root = find(styles.roots[1], 'office:master-styles');
  const page = childrenOf(root, 'style:master-page').find(
    ({attributes}) => attributes['style:name'] === name
  );
  if (!page) return;
  const layout = styles.find('style:page-layout', page.attributes['style:page-layout-name']);
  const {attributes = {}} = childOf(layout, 'style:page-layout-properties') || {};
  const {pageSetup, headerFooter} = sheet;
  const isShown = tag =>
    ['', '-left', '-first'].some(end => {
      const item = childOf(page, `style:${tag}${end}`);
      return item && item.attributes['style:display'] !== 'false';
    });
  const margin = side => {
    const own = attributes[`fo:margin-${side}`];
    return toInches(own || attributes['fo:margin'] || MARGIN);
  };
  const margins = {...pageSetup.margins};
  ['left', 'right', 'top', 'bottom'].forEach(side => {
    margins[side] = round(margin(side) || 0, 4);
  });
  [
    ['header', 'top'],
    ['footer', 'bottom'],
  ].forEach(([tag, side]) => {
    if (!isShown(tag)) return;
    // the header is under the margin here, and in it for Excel
    const own = find(layout, `style:${tag}-style`, 'style:header-footer-properties');
    const height = own
      ? toInches(own.attributes['fo:min-height'] || own.attributes['svg:height']) || 0
      : 0;
    margins[tag] = margins[side];
    margins[side] = round(margins[side] + height, 4);
  });
  pageSetup.margins = margins;
  const [width, height] = [
    toPoints(attributes['fo:page-width']),
    toPoints(attributes['fo:page-height']),
  ];
  if (width && height) {
    const paper = paperOf(width, height);
    if (paper) pageSetup.paperSize = paper;
    pageSetup.orientation = width > height ? 'landscape' : 'portrait';
  }
  if (attributes['style:print-orientation'])
    pageSetup.orientation = attributes['style:print-orientation'];
  const scale = parseInt(attributes['style:scale-to'], 10);
  if (scale >= 10 && scale <= 400) pageSetup.scale = scale;
  const number = key => {
    const own = attributes[`style:${key}`] || attributes[`loext:${key}`] || '';
    return /^\d+$/.test(own) ? +own : undefined;
  };
  const [across, down] = [number('scale-to-X'), number('scale-to-Y')];
  const all = number('scale-to-pages');
  if (across !== undefined || down !== undefined) {
    Object.assign(pageSetup, {fitToPage: true, fitToWidth: across || 0, fitToHeight: down || 0});
  } else if (all) {
    Object.assign(pageSetup, {fitToPage: true, fitToWidth: 1, fitToHeight: all});
  }
  if (attributes['style:print-page-order'] === 'ltr') pageSetup.pageOrder = 'overThenDown';
  const first = number('first-page-number');
  if (first) pageSetup.firstPageNumber = first;
  const centering = attributes['style:table-centering'];
  if (centering === 'both' || centering === 'horizontal') pageSetup.horizontalCentered = true;
  if (centering === 'both' || centering === 'vertical') pageSetup.verticalCentered = true;
  const printed = (attributes['style:print'] || '').split(/\s+/);
  if (printed.includes('grid')) pageSetup.showGridLines = true;
  if (printed.includes('headers')) pageSetup.showRowColHeaders = true;
  if (printed.includes('annotations')) pageSetup.cellComments = 'atEnd';

  [
    ['Header', 'header'],
    ['Footer', 'footer'],
  ].forEach(([end, tag]) => {
    const codes = [
      ['odd', ''],
      ['even', '-left'],
      ['first', '-first'],
    ].map(([kind, suffix]) => [kind, headerOf(childOf(page, `style:${tag}${suffix}`), styles)]);
    codes.forEach(([kind, code]) => {
      if (code) headerFooter[`${kind}${end}`] = code;
    });
    if (codes[1][1]) headerFooter.differentOddEven = true;
    if (codes[2][1]) headerFooter.differentFirst = true;
  });
  // the pages without one of their own have the one of all
  ['Header', 'Footer'].forEach(end => {
    if (headerFooter.differentOddEven && !headerFooter[`even${end}`])
      headerFooter[`even${end}`] = headerFooter[`odd${end}`];
  });
};

// 'Data.A1:Data.F20 Data.H1:Data.J2'
const printAreaOf = (text, rename) => {
  try {
    return splitAt(text.trim(), ' ')
      .filter(Boolean)
      .map(range => {
        const {top, left, bottom, right} = areaOf(range, rename);
        return `${colCache.n2l(left)}${top}:${colCache.n2l(right)}${bottom}`;
      })
      .join('&&');
  } catch (error) {
    if (error instanceof UnknownFormula) return undefined;
    throw error;
  }
};

// ---------------------------------------------------------------------------------------------
// The settings of the program

const itemsOf = item => {
  const items = {};
  childrenOf(item, 'config:config-item').forEach(
    child => (items[child.attributes['config:name']] = textOf(child))
  );
  return items;
};
const named = (parent, tag, name) =>
  ((parent && childrenOf(parent, tag)) || []).find(
    ({attributes}) => attributes['config:name'] === name
  );

const FROZEN = '2';
// `sheets` has the worksheets by the names of the file
const setViews = (workbook, settings, sheets) => {
  const all = find(settings, 'office:document-settings', 'office:settings');
  const own = named(all, 'config:config-item-set', 'ooo:view-settings');
  const [view] = childrenOf(
    named(own, 'config:config-item-map-indexed', 'Views'),
    'config:config-item-map-entry'
  );
  if (!view) return;
  const book = itemsOf(view);
  const tables = childrenOf(
    named(view, 'config:config-item-map-named', 'Tables'),
    'config:config-item-map-entry'
  );
  tables.forEach(entry => {
    const sheet = sheets.get(entry.attributes['config:name']);
    if (!sheet) return;
    const items = itemsOf(entry);
    const number = key => Math.max(0, parseInt(items[key], 10) || 0);
    const [xSplit, ySplit] = [
      ['Horizontal', 'Right'],
      ['Vertical', 'Bottom'],
    ].map(([axis]) => (items[`${axis}SplitMode`] === FROZEN ? number(`${axis}SplitPosition`) : 0));
    const place = (col, row) =>
      `${colCache.n2l(Math.min(col, 16383) + 1)}${Math.min(row, 1048575) + 1}`;
    const target = {...sheet.views[0]};
    if (xSplit || ySplit) {
      Object.assign(target, {
        state: 'frozen',
        xSplit,
        ySplit,
        topLeftCell: place(
          Math.max(xSplit, xSplit ? number('PositionRight') : 0),
          Math.max(ySplit, number('PositionBottom'))
        ),
      });
    } else {
      target.state = 'normal';
      const [left, top] = [number('PositionLeft'), number('PositionBottom')];
      if (left || top) target.topLeftCell = place(left, top);
    }
    target.activeCell = place(number('CursorPositionX'), number('CursorPositionY'));
    const zoom = parseInt(items.ZoomValue, 10);
    if (zoom >= 10 && zoom <= 400 && zoom !== 100) {
      target.zoomScale = zoom;
      target.zoomScaleNormal = zoom;
    }
    const isShown = key => (items[key] === undefined ? book[key] : items[key]) !== 'false';
    if (!isShown('ShowGrid')) target.showGridLines = false;
    if (!isShown('HasColumnRowHeaders')) target.showRowColHeaders = false;
    if (isTrue(book.ShowPageBreakPreview)) target.style = 'pageBreakPreview';
    sheet.views = [target];
  });
  const active = sheets.get(book.ActiveTable);
  const activeTab = Math.max(0, workbook.worksheets.indexOf(active));
  workbook.views = [
    {x: 0, y: 0, width: 10000, height: 20000, firstSheet: 0, activeTab, visibility: 'visible'},
  ];
};

module.exports = {setPage, printAreaOf, setViews, PAPERS};
