// A chart of an .xls as the part of an .xlsx that has it. The engine gives the records as a tree
// (native/src/xls_chart.rs), and MS-XLS 2.1.7.20.1 says what is in each. The order of the elements is
// that of the schema, for Excel does not open a file with another one.
/* eslint-disable no-bitwise, no-mixed-operators, max-classes-per-file */
const utils = require('../utils/utils');
const lazy = require('../utils/lazy')({Theme: () => require('./theme')});
const RelType = require('../xlsx/rel-type');
const {CHART_TYPE, element, c, val, flag, textOf, chartSpace, chartFrame, chartsheetPart} = require('../xlsx/chart/xml');
const {KINDS, Record, Looks, turnOf, clamp, noLine, CONTENT_TYPES, HAIR, SINGLE, DOUBLE} = require('./chart-looks');

const K = {
  ...KINDS,
  pivot: 0x0858,
  pivotOptions: 0x0859,
  pivotPlace: 0x1048,
  chart: 0x1002,
  series: 0x1003,
  format: 0x1006,
  explode: 0x100b,
  attached: 0x100c,
  seriesText: 0x100d,
  group: 0x1014,
  legend: 0x1015,
  bar: 0x1017,
  lines: 0x1018,
  pie: 0x1019,
  areas: 0x101a,
  scatter: 0x101b,
  axis: 0x101d,
  tick: 0x101e,
  values: 0x101f,
  categories: 0x1020,
  defaultText: 0x1024,
  text: 0x1025,
  font: 0x1026,
  link: 0x1027,
  frame: 0x1032,
  plotArea: 0x1035,
  view3d: 0x103a,
  dropBar: 0x103d,
  radar: 0x103e,
  surface: 0x103f,
  filledRadar: 0x1040,
  axes: 0x1041,
  exception: 0x1043,
  properties: 0x1044,
  toGroup: 0x1045,
  parent: 0x104a,
  trend: 0x104b,
  number: 0x104e,
  position: 0x104f,
  runs: 0x1050,
  source: 0x1051,
  errorBar: 0x105b,
  seriesFormat: 0x105d,
  barShape: 0x105f,
  split: 0x1061,
  dates: 0x1062,
  table: 0x1063,
  ownSplit: 0x1067,
  categoryLabels: 0x0856,
  units: 0x0857,
  labelContents: 0x086b,
  layout: 0x089d,
  plotLayout: 0x08a7,
};

// How a chart measures: 4000 parts of its width or height. A chart in a sheet has a border of 4 points
// at each side that is not a part of them, and one that is a sheet has none. In the same files, Excel
// 2007 has 0.3141 and 0.3718 for a place of 1244 and a width of 1506 in a chart of 559.5 points
const PARTS = 4000;
const BORDER = 4;
const EMU_PER_POINT = 12700;
// what Excel 2010 adds to a chart
const CHART_2010 = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const PIVOT_OPTIONS = '{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}';

// which records say what kind of chart a group is, and the start of the name of its element
const GROUPS = [
  [K.bar, 'bar'],
  [K.lines, 'line'],
  [K.pie, 'pie'],
  [K.areas, 'area'],
  [K.scatter, 'scatter'],
  [K.radar, 'radar'],
  [K.filledRadar, 'radar'],
  [K.surface, 'surface'],
  [K.split, 'ofPie'],
];
const NO_AXES = new Set(['pie', 'doughnut', 'ofPie']);
// those that are drawn with a line and not with an area
const LINES = new Set(['line', 'scatter']);

const SYMBOLS = ['none', 'square', 'diamond', 'triangle', 'x', 'star', 'dot', 'dash', 'circle', 'plus'];
const AUTO_SYMBOLS = [2, 1, 3, 4, 5, 8, 9, 6, 7];
const AUTO_NAMES = [0, 2, 1, 3, 4, 5, 6, 7, 8, 9];
const EMPTY_CELLS = ['gap', 'zero', 'span'];

const LABEL_PLACES = [undefined, 'outEnd', 'inEnd', 'ctr', 'inBase', 't', 'b', 'l', 'r', 'bestFit'];
const PLACES_OF = {
  bar: ['outEnd', 'inEnd', 'ctr', 'inBase'],
  stacked: ['inEnd', 'ctr', 'inBase'],
  line: ['ctr', 't', 'b', 'l', 'r'],
  scatter: ['ctr', 't', 'b', 'l', 'r'],
  bubble: ['ctr', 't', 'b', 'l', 'r'],
  pie: ['bestFit', 'outEnd', 'inEnd', 'ctr'],
  ofPie: ['bestFit', 'outEnd', 'inEnd', 'ctr'],
};

const BAR_SHAPES = [
  ['box', 'pyramid', 'pyramidToMax'],
  ['cylinder', 'cone', 'coneToMax'],
];
const TICKS = ['none', 'in', 'out', 'cross'];
const TICK_LABELS = ['none', 'low', 'high', 'nextTo'];
const TIME_UNITS = ['days', 'months', 'years'];
const LEGEND_PLACES = ['b', 'tr', 't', 'r', 'l'];
const DISPLAY_UNITS = [
  undefined,
  'hundreds',
  'thousands',
  'tenThousands',
  'hundredThousands',
  'millions',
  'tenMillions',
  'hundredMillions',
  'billions',
  'trillions',
];
const TRENDS = ['poly', 'exp', 'log', 'power', 'movingAvg'];
const ERROR_VALUES = [undefined, 'percentage', 'fixedVal', 'stdDev', 'cust', 'stdErr'];

// The slices of a pie that has no colors of its own. More than these are not to be seen
const MAX_AUTO_POINTS = 256;

const MAX_SERIES = 4096;
// and all the charts of a file together, in characters
const MAX_TEXT = 1 << 27;

const EMPTY = new Record([0, '', null]);

// A formula as an .xlsx has it in a chart
const formulaOf = text => {
  const plain = text.replace(/'(?:[^']|'')*'/g, '');
  // a name of the workbook
  if (/^[^!,:()#]+$/.test(plain)) return `[0]!${text}`;
  return plain.includes(',') && !text.startsWith('(') ? `(${text})` : text;
};

// what Excel 2007 adds to the records, by its number. MS-XLS 2.5.300 to 2.5.341
const ADDED = {
  logBase: 0x00,
  style: 0x03,
  symbol: 0x22,
  noGroups: 0x2e,
  overlay: 0x2f,
  theme: 0x33,
  colorMap: 0x34,
  backWall: 0x35,
  floor: 0x36,
  perspective: 0x4d,
  rotX: 0x4e,
  rotY: 0x4f,
  labelSkip: 0x51,
  markSkip: 0x52,
  majorUnit: 0x53,
  minorUnit: 0x54,
  max: 0x55,
  min: 0x56,
  labelsOverMax: 0x5b,
  baseTimeUnit: 0x5f,
  height: 0x65,
  empty: 0x66,
  majorTimeUnit: 0x6a,
  minorTimeUnit: 0x6b,
  language: 0x76,
  formatCode: 0x64,
};
// These say in another way what is known, or are not to be seen: the turn of the axes is in the old
// record, and so is that there is a pie with others
const USED = new Set([...Object.values(ADDED), 0x50, 0x5e]);

const THEME_TYPE = 'application/vnd.openxmlformats-officedocument.themeOverride+xml';

const isError = value => typeof value === 'string' && /^#(?:N\/A|REF!|VALUE!|NAME\?|NUM!|NULL!|DIV\/0!)$/.test(value);

// whether an axis goes to the left or down
const isReversed = (values, categories) => (values ? values.has(40, 6) : !!categories && categories.has(6, 2));

class TooLong extends Error {}

class Chart {
  // `room` is {left}, how much text all the charts of a file may still have
  // `draw` takes the size of the chart, and gives the part with what the user drew in it. `page` is an element
  constructor({tree, values, unknown = 0, theme, colorMap}, context) {
    const {styles, fonts, date1904, isText, pivotIn, room, draw, page, isSheet} = context;
    this.draw = draw;
    this.page = page;
    // the name of the sheet with a pivot table
    this.pivotIn = pivotIn;
    // how many things of it are not known
    this.lost = unknown;
    this.styles = styles;
    this.room = room;
    // whether the first cell of a formula has a text
    this.isText = isText;
    this.date1904 = date1904;
    // those that only this chart has. See readThemes
    this.theme = theme;
    this.colorMap = colorMap;
    this.rels = [];
    this.pictures = new Map();
    this.looks = new Looks(styles, fonts, picture => this._addPicture(picture));
    // the chart, and what is about its sheet
    this.root = new Record([0, '', null, tree]);
    this.chart = this.root.first(K.chart) || EMPTY;
    // how much of its width and of its height the border is
    this.border = [8, 12].map(at => {
      const points = this.chart.u32(at) / 65536;
      return isSheet || points < BORDER * 4 ? 0 : BORDER / points;
    });
    // the last results of the cells, by what they are for
    this.cache = new Map();
    values.forEach(([kind, series, place, value]) => {
      const key = `${kind} ${series}`;
      const list = this.cache.get(key);
      if (list) list.push([place, value]);
      else this.cache.set(key, [[place, value]]);
    });
    this.slices = new Map();
    // Excel wants them in order, and each place once
    this.cache.forEach((list, key) => {
      if (!list.some(([place], i) => i && place <= list[i - 1][0])) return;
      this.cache.set(
        key,
        Array.from(new Map(list)).sort((a, b) => a[0] - b[0])
      );
    });
  }

  // One look may be that of thousands of points, so a small file could make a very long text
  _spend(xml) {
    this.room.left -= xml.length;
    if (this.room.left < 0) throw new TooLong();
    return xml;
  }

  _addPicture(picture) {
    const known = this.pictures.get(picture);
    if (known) return known;
    const {extension, data} = picture;
    const Id = `rId${this.rels.length + 1}`;
    const contentType = `image/${CONTENT_TYPES[extension] || extension}`;
    const name = `xl/media/chartImage${this.rels.length + 1}.${extension}`;
    this.pictures.set(picture, Id);
    this.rels.push({Id, Type: RelType.Image, part: {name, contentType, data: Buffer.from(data, 'hex'), rels: []}});
    return Id;
  }

  // The XML, or undefined if there is nothing in it that Excel can show
  get xml() {
    const {chart} = this;
    this.groups = [];
    chart.all(K.axes).forEach((axes, side) => {
      if (side < 2) axes.all(K.group).forEach(group => this._addGroup(group, side));
    });
    if (!this.groups.length) return undefined;
    this.is3d = this.groups.some(({view}) => view);
    this._readTexts();
    this._readSeries();

    const properties = chart.first(K.properties) || EMPTY;
    const title = this.titles.get(1);
    const isDeleted = !title || title.has(24, 6);
    const added = chart.additions;
    const empty = {0x67: 'gap', 0x69: 'span'}[added.get(ADDED.empty)] || EMPTY_CELLS[properties.u8(2)] || 'gap';
    const about = this.root.additions;
    const style = about.get(ADDED.style);
    const language = about.get(ADDED.language);
    this._countUnknown(this.root);
    const frame = chart.first(K.frame);
    const pivot = this._pivot();
    const parts = [
      val('date1904', this.date1904 ? 1 : undefined),
      /^[a-z]{2,3}(-[A-Za-z0-9]{2,8})*$/.test(language) && val('lang', language),
      flag('roundedCorners', false),
      style >= 1 && style <= 48 && val('style', style),
      this._ownTheme(),
      pivot,
      c(
        'chart',
        !isDeleted && this._title(title),
        flag('autoTitleDeleted', isDeleted),
        this._view(),
        this._walls(),
        this._plotArea(properties),
        this._legend(),
        flag('plotVisOnly', properties.has(0, 1)),
        val('dispBlanksAs', empty),
        added.has(ADDED.labelsOverMax) && flag('showDLblsOverMax', added.get(ADDED.labelsOverMax))
      ),
      frame ? this.looks.frame(frame, 'FFFFFF') : c('spPr', element('a:noFill'), noLine()),
      this._defaultText(),
      this.page,
      this._userShapes(),
      pivot && this._pivotButtons(),
    ];
    return chartSpace(parts);
  }

  // The pivot table that the chart shows. Excel does not care about the name of the workbook
  _pivot() {
    const link = this.root.first(K.pivot);
    if (!link) return undefined;
    const place = this.root.first(K.pivotPlace);
    const name = link.extra || '';
    const sheet = this.pivotIn(name, place && [0, 2, 4, 6].map(at => place.u16(at)));
    if (sheet === undefined) {
      this.lost++;
      return undefined;
    }
    const isPlain = /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheet);
    const from = isPlain ? `[Book1.xlsx]${sheet}` : `'[Book1.xlsx]${sheet.replace(/'/g, '\'\'')}'`;
    return c('pivotSource', textOf('name', `${from}!${name}`), val('fmtId', 0));
  }

  // The buttons of its fields. Without a word an .xlsx does not show them
  _pivotButtons() {
    const options = this.root.first(K.pivotOptions);
    if (!options || options.has(4, 0)) return undefined;
    const buttons = ['Filter', 'Categories', 'Data', 'Series'].map(name => `dropZone${name}`);
    return c('extLst', element('c:ext', {uri: PIVOT_OPTIONS, 'xmlns:c14': CHART_2010},
      element('c14:pivotOptions', {}, [...buttons, 'dropZonesVisible'].map(name => element(`c14:${name}`, {val: 1})))));
  }

  _userShapes() {
    // in points, with 16 bits after the point
    const size = at => (this.chart.u32(at) / 65536) * EMU_PER_POINT;
    const part = this.draw && this.draw({cx: size(8), cy: size(12)});
    if (!part) return '';
    const Id = `rId${this.rels.length + 1}`;
    this.rels.push({Id, Type: RelType.ChartUserShapes, part});
    return element('c:userShapes', {'r:id': Id});
  }

  // The theme of the chart is a part, and what its colors are for is an element
  _ownTheme() {
    const {theme, colorMap} = this;
    if (theme === null || (theme && theme.isPart)) this.lost++;
    if (colorMap === null) this.lost++;
    if (theme) {
      const {xml, rels} = theme;
      const part = {name: 'xl/theme/themeOverride1.xml', contentType: THEME_TYPE, data: Buffer.from(xml), rels};
      this.rels.push({Id: `rId${this.rels.length + 1}`, Type: RelType.ThemeOverride, part});
    }
    return colorMap || '';
  }

  // What Excel 2007 adds and is not in the new file
  _countUnknown(node) {
    if (node.first(K.additions)) {
      node.additions.forEach((value, name) => {
        if (!USED.has(name)) this.lost++;
      });
    }
    node.children.forEach(child => this._countUnknown(child));
  }

  _addGroup(node, side) {
    const [kind, name] = GROUPS.find(([own]) => node.first(own)) || [];
    if (!kind) return;
    const type = node.first(kind);
    let tag = name;
    if (name === 'pie' && type.u16(2)) tag = 'doughnut';
    if (name === 'scatter' && type.has(4, 0)) tag = 'bubble';
    const group = {
      node,
      side,
      type,
      tag,
      view: node.first(K.view3d),
      // how all its series look, if they do not say it
      format: node.first(K.format) || EMPTY,
      isVaried: node.has(16, 0),
      series: [],
    };
    if (tag === 'bar')
      Object.assign(group, {isAcross: type.has(4, 0), isStacked: type.has(4, 1), isPercent: type.has(4, 2)});
    if (tag === 'line' || tag === 'area') Object.assign(group, {isStacked: type.has(0, 0), isPercent: type.has(0, 1)});
    this.groups.push(group);
  }

  // The titles of the chart by what they are for, and the labels of each series
  _readTexts() {
    this.titles = new Map();
    this.labels = new Map();
    this.chart.all(K.text).forEach(text => {
      const link = text.first(K.link);
      if (!link) return;
      const what = link.u16(0);
      if (what !== 4) {
        if (!this.titles.has(what)) this.titles.set(what, text);
        return;
      }
      const series = link.u16(2);
      let labels = this.labels.get(series);
      if (!labels) this.labels.set(series, (labels = {points: new Map()}));
      const point = link.u16(4);
      if (point === 0xffff) labels.all = labels.all || text;
      else if (!labels.points.has(point)) labels.points.set(point, text);
    });
  }

  // A trendline and the bars of an error are series too, with the number of the one they are for
  _readSeries() {
    const nodes = this.chart.all(K.series);
    // Excel has at most 255
    if (nodes.length > MAX_SERIES) throw new TooLong();
    const list = nodes.map((node, index) => {
      const formats = node.all(K.format);
      const format = formats.find(own => own.u16(0) === 0xffff) || EMPTY;
      const points = new Map();
      formats.forEach(own => {
        const point = own.u16(0);
        if (point !== 0xffff && !points.has(point)) points.set(point, own);
      });
      const sources = [];
      node.children.forEach((child, i) => {
        if (child.kind !== K.source || sources[child.u8(0)]) return;
        const next = node.children[i + 1];
        const text = next && next.kind === K.seriesText ? next.extra : null;
        sources[child.u8(0)] = {
          formula: child.u8(1) === 1 && child.extra === null ? null : child.extra,
          text,
          isLinked: child.u8(1) === 2,
        };
      });
      // what gives it its color: the place that it had when it was new
      const place = format === EMPTY ? index : format.u16(4);
      return {node, index, format, points, sources, place, trends: [], errors: []};
    });
    this.series = [];
    list.forEach(series => {
      const {node} = series;
      const parent = node.first(K.parent);
      if (!parent) {
        const group = this.groups[(node.first(K.toGroup) || EMPTY).u16(0)] || this.groups[0];
        this.series.push(series);
        group.series.push(series);
        series.group = group;
        return;
      }
      const of = list[parent.u16(0) - 1];
      if (!of) return;
      if (node.first(K.trend)) of.trends.push(series);
      else if (node.first(K.errorBar)) of.errors.push(series);
    });
    // each has a number of its own in the file
    this.series
      .slice()
      .sort((a, b) => a.place - b.place || a.index - b.index)
      .forEach((series, order) => {
        series.order = order;
      });
    this.groups.forEach(group => group.series.sort((a, b) => a.order - b.order));
  }

  // --- texts

  _fontOf(text) {
    const font = text.first(K.font);
    return font ? font.u16(0) : 0;
  }

  // [c:txPr or what is in it, the font of its parts]
  _textLook(text, {across = text.u8(0), down = text.u8(1)} = {}) {
    const index = this._fontOf(text);
    // Excel 5.0 knows four of them
    const turn = text.bytes.length < 32 ? [0, 255, 90, 180][(text.u16(24) >> 8) & 7] : text.u16(30);
    const order = (text.u16(28) >> 14) & 3;
    const own = this.looks.textXml(text, index, text.color(4), [turn, across, down, order]);
    const isAuto = text.has(24, 0);
    return {own, index, color: isAuto ? undefined : text.color(4), turn};
  }

  _textXml({own, index, color, turn}) {
    if (own) return own;
    const body = turn === undefined ? {} : turnOf(turn);
    return c(
      'txPr',
      element('a:bodyPr', body),
      element('a:lstStyle'),
      element('a:p', {}, element('a:pPr', {}, this.looks.font(index, color)), element('a:endParaRPr', {lang: 'en-US'}))
    );
  }

  _defaultText() {
    const {children} = this.chart;
    const at = children.findIndex(({kind}) => kind === K.defaultText);
    const text = at < 0 ? undefined : children[at + 1];
    if (!text || text.kind !== K.text || !text.first(K.font)) return '';
    // the XML of the texts of a chart is in the chart
    const index = this._fontOf(text);
    const own = this.looks.textXml(this.chart, index, text.color(4), [text.u16(30), 0, 0, 0]);
    return this._textXml({own, index, color: text.has(24, 0) ? undefined : text.color(4)});
  }

  // A text that the user wrote, with its fonts
  _rich(text, string, look) {
    const own = this.looks.richXml(text, string);
    if (own) return own;
    const runs = text.first(K.runs);
    const parts = [];
    const count = runs ? Math.min(runs.u16(0), 256) : 0;
    let from = 0;
    let font = look.index;
    for (let i = 0; i < count; i++) {
      const at = clamp(runs.u16(2 + i * 4), from, string.length);
      if (at > from) parts.push([string.slice(from, at), font]);
      from = at;
      font = runs.u16(4 + i * 4);
    }
    if (from < string.length) parts.push([string.slice(from), font]);
    const [body] = (look.own && /<a:bodyPr\b.*?<\/a:bodyPr>/.exec(look.own)) || [
      element('a:bodyPr', turnOf(look.turn)),
    ];
    const [first] = (look.own && /<a:defRPr\b.*?<\/a:defRPr>/.exec(look.own)) || [
      this.looks.font(look.index, look.color),
    ];
    const lines = [[]];
    parts.forEach(([own_, index]) =>
      own_.split(/\r\n|[\r\n]/).forEach((line, i) => {
        if (i) lines.push([]);
        const isPlain = look.own && index === look.index;
        const properties = isPlain
          ? first.replace(/^<a:defRPr/, '<a:rPr lang="en-US"').replace(/<\/a:defRPr>$/, '</a:rPr>')
          : this.looks.font(index, look.color, 'a:rPr', {lang: 'en-US'});
        if (line) lines[lines.length - 1].push(element('a:r', {}, properties, `<a:t>${utils.xmlEncode(line)}</a:t>`));
      })
    );
    const algn = {1: 'l', 3: 'r', 4: 'just', 7: 'dist'}[text.u8(0)];
    return c(
      'rich',
      body,
      element('a:lstStyle'),
      lines.map(line => element('a:p', {}, element('a:pPr', {algn}, first), line))
    );
  }

  // The formula or the words of a text
  _words(text) {
    const at = text.children.findIndex(({kind}) => kind === K.source);
    const source = text.children[at] || EMPTY;
    const next = text.children[at + 1];
    const string = next && next.kind === K.seriesText ? next.extra : null;
    return {formula: source.u8(1) === 2 ? source.extra : null, string, source};
  }

  _reference(formula, points, isText, count = 0, code = undefined) {
    const kind = isText ? 'str' : 'num';
    const list = (points || []).map(([place, value]) => element('c:pt', {idx: place}, textOf('v', value)));
    const size = Math.max(count, list.length && points[points.length - 1][0] + 1);
    const inside = [!isText && textOf('formatCode', code || 'General'), val('ptCount', size), list];
    if (formula === null) return list.length ? c(`${kind}Lit`, inside) : '';
    return c(`${kind}Ref`, textOf('f', formulaOf(formula)), list.length > 0 && c(`${kind}Cache`, inside));
  }

  _title(text, layout = this._titleLayout(text)) {
    const look = this._textLook(text);
    const {formula, string} = this._words(text);
    let words = '';
    if (formula) words = c('tx', this._reference(formula, string ? [[0, string]] : [], true));
    else if (string) words = c('tx', this._rich(text, string, look));
    return c(
      'title',
      words,
      layout,
      flag('overlay', text.additions.get(ADDED.overlay)),
      this.looks.frame(text.first(K.frame)),
      !(words && !formula) && this._textXml(look)
    );
  }

  _titleLayout(text) {
    const own = this._ownLayout(text);
    if (own !== undefined) return own;
    const position = text.first(K.position);
    if (!position) return '';
    return this._moved(this._part(position.i16(4), 0), this._part(position.i16(8), 1));
  }

  // a length as a part of the whole width, or of the whole height if `side` is 1
  _part(length, side) {
    return (length / PARTS) * (1 - 2 * this.border[side]);
  }

  // from where Excel would put it
  _moved(x, y) {
    return x || y ? c('layout', c('manualLayout', val('x', clamp(x, -1, 1)), val('y', clamp(y, -1, 1)))) : '';
  }

  // What Excel 2007 says about the place of a text, or undefined
  _ownLayout(text) {
    const layout = text.first(K.layout);
    const position = text.first(K.position);
    if (!layout || !position) return undefined;
    // the old records are the same still
    const isUsual = (text.u16(28) & 15) === 10 ? 0 : 1;
    const sums = [0, 1].map(usual => ((position.i16(4) ^ position.i16(8) ^ usual) & 0xffff) >>> 0);
    if (layout.u16(12) !== sums[isUsual] && layout.u16(12) !== sums[1 - isUsual]) return undefined;
    return this._layout(layout, 18, 26);
  }

  _layout(layout, modes, numbers, inside) {
    const mode = i => ['auto', 'factor', 'edge'][layout.u16(modes + i * 2)] || 'auto';
    const number = i => clamp(layout.f64(numbers + i * 8), -1, 1);
    const names = ['x', 'y', 'w', 'h'];
    const known = names.map((_, i) => mode(i) !== 'auto');
    if (!known.some(Boolean)) return '';
    return c(
      'layout',
      c(
        'manualLayout',
        inside !== undefined && val('layoutTarget', inside ? 'inner' : 'outer'),
        names.map((name, i) => (known[i] && mode(i) === 'edge' ? val(`${name}Mode`, 'edge') : '')),
        names.map((name, i) => (known[i] ? val(name, number(i)) : ''))
      )
    );
  }

  // --- the series

  // a record that a series has, or all of its group
  _of(series, kind, format = series.format) {
    return format.first(kind) || series.format.first(kind) || series.group.format.first(kind);
  }

  // where the record is: the XML of Excel 2007 is next to it
  _nodeOf(series, kind, format = series.format) {
    return [format, series.format, series.group.format].find(node => node.first(kind)) || format;
  }

  _shapeOf(series, format, index) {
    const {group} = series;
    const line = this._of(series, K.line, format);
    const color = this.looks.autoLine(index);
    if (LINES.has(group.tag) && !group.view) {
      const node = this._nodeOf(series, K.line, format);
      return this.looks.stroke(node, line, {color, width: SINGLE}, 0, node.first(K.area));
    }
    if (group.tag === 'radar' && group.type.kind === K.radar) {
      const node = this._nodeOf(series, K.line, format);
      return this.looks.stroke(node, line, {color, width: SINGLE}, 0, node.first(K.area));
    }
    const node = this._nodeOf(series, K.area, format);
    return this.looks.shape(node, {
      line,
      area: node.first(K.area),
      autoFill: this.looks.autoFill(index),
      autoLine: {width: SINGLE},
    });
  }

  _hasMarkers({tag, view, type}) {
    return (LINES.has(tag) && !view) || (tag === 'radar' && type.kind === K.radar);
  }

  _marker(series, format, index) {
    if (!this._hasMarkers(series.group)) return '';
    const node = this._nodeOf(series, K.marker, format);
    const marker = node.first(K.marker);
    const isAuto = !marker || marker.has(10, 0);
    // the names of the symbols are the numbers after 0x23
    const added = AUTO_NAMES[node.additions.get(ADDED.symbol) - 0x23];
    let kind = isAuto ? AUTO_SYMBOLS[index % AUTO_SYMBOLS.length] : marker.u16(8);
    if (isAuto && added !== undefined) kind = added;
    const symbol = SYMBOLS[kind] || 'square';
    if (symbol === 'none') return c('marker', val('symbol', 'none'));
    const size = marker && marker.u32(16) ? clamp(Math.round(marker.u32(16) / 20), 2, 72) : 5;
    return c(
      'marker',
      val('symbol', symbol),
      val('size', size),
      this.looks.markerShape(node, marker, this.looks.autoLine(index))
    );
  }

  _points(series) {
    const {group, points, format} = series;
    const {tag} = group;
    const isVaried = this._isVaried(group);
    const all = new Map(points);
    const area = this._of(series, K.area);
    // each slice has the next color. Excel 2007 says so in its XML
    if (isVaried && !this._hasMarkers(group) && (!area || area.has(10, 0)) && !format.first(K.shapeXml)) {
      const count = Math.min(series.node.u16(6), MAX_AUTO_POINTS);
      for (let i = 0; i < count; i++) if (!all.has(i)) all.set(i, format);
    }
    return Array.from(all)
      .sort((a, b) => a[0] - b[0])
      .map(([point, own]) => {
        // only the label of the point is another one
        const hasLook =
          own === format || [K.line, K.area, K.marker, K.explode, K.shapeXml].some(kind => own.first(kind));
        if (!hasLook) return '';
        const index = isVaried ? point : series.place;
        const explode = this._of(series, K.explode, own);
        const isPie = NO_AXES.has(tag);
        return this._spend(
          c(
            'dPt',
            val('idx', point),
            (tag === 'bar' || tag === 'bubble') && flag('invertIfNegative', this._isInverted(series, own)),
            this._marker(series, own, index),
            tag === 'bubble' && flag('bubble3D', this._is3dBubble(series)),
            isPie && explode && explode.u16(0) > 0 && val('explosion', explode.u16(0)),
            this._shapeOf(series, own, index)
          )
        );
      });
  }

  _isVaried({isVaried, series, tag}) {
    return isVaried && (series.length === 1 || NO_AXES.has(tag)) && tag !== 'area' && tag !== 'surface';
  }

  _isInverted(series, format) {
    const area = this._of(series, K.area, format);
    return !!area && area.has(10, 1);
  }

  _is3dBubble(series) {
    return (this._of(series, K.seriesFormat) || EMPTY).has(0, 1);
  }

  _data(series, name, kind, isCategory) {
    const source = series.sources[kind] || {};
    // the numbers of the cache are 1 for the values, 2 for the categories and 3 for the bubbles
    const points = this.cache.get(`${kind} ${series.index}`);
    const formula = source.isLinked && source.formula ? source.formula : null;
    let isText = false;
    if (isCategory) {
      if (points) isText = points.some(([, value]) => typeof value === 'string' && !isError(value));
      else isText = series.node.u16(0) === 3 || (!!formula && this.isText(formula));
      const [, first, last] = /!\$([A-Z]+)\$\d+:\$([A-Z]+)\$\d+$/.exec(formula || '') || [];
      const [, top, bottom] = /\$(\d+):\$[A-Z]+\$(\d+)$/.exec(formula || '') || [];
      // more than one row and column of them: groups of categories
      if (first !== last && top !== bottom && name === 'cat') {
        return c(name, c('multiLvlStrRef', textOf('f', formulaOf(formula))));
      }
    }
    if (formula === null && !points) return '';
    const count = series.node.u16([0, 6, 4, 10][kind]);
    return c(name, this._reference(formula, points, isText, points && count));
  }

  _name({sources}) {
    const {formula, text, isLinked} = sources[0] || {};
    if (isLinked && formula && !isError(formula))
      return c('tx', this._reference(formula, text ? [[0, text]] : [], true));
    return text ? c('tx', textOf('v', text)) : '';
  }

  _seriesXml(series) {
    const {group, format, place} = series;
    const {tag} = group;
    const isXY = tag === 'scatter' || tag === 'bubble';
    const smooth = (this._of(series, K.seriesFormat) || EMPTY).has(0, 0);
    const explode = this._of(series, K.explode);
    const start = [
      val('idx', series.order),
      val('order', series.order),
      this._name(series),
      this._shapeOf(series, format, place),
    ];
    const end = isXY
      ? [this._data(series, 'xVal', 2, true), this._data(series, 'yVal', 1)]
      : [this._data(series, 'cat', 2, true), this._data(series, 'val', 1)];
    if (tag === 'surface') return c('ser', start, end);
    const barShape = this._of(series, K.barShape);
    return c(
      'ser',
      start,
      (tag === 'bar' || tag === 'bubble') && flag('invertIfNegative', this._isInverted(series)),
      this._marker(series, format, place),
      NO_AXES.has(tag) && explode && explode.u16(0) > 0 && val('explosion', explode.u16(0)),
      this._pictureOptions(series),
      this._points(series),
      this._labels(series),
      !NO_AXES.has(tag) &&
        tag !== 'radar' &&
        !group.view && [series.trends.map(trend => this._trend(trend)), this._errors(series)],
      end,
      tag === 'bar' &&
        group.view &&
        barShape &&
        val('shape', (BAR_SHAPES[barShape.u8(0)] || BAR_SHAPES[0])[barShape.u8(1)] || 'box'),
      (tag === 'scatter' || (tag === 'line' && !group.view)) && flag('smooth', smooth),
      tag === 'bubble' && [this._data(series, 'bubbleSize', 3), flag('bubble3D', this._is3dBubble(series))]
    );
  }

  // A picture in the bars may be there more than once, one on the other
  _pictureOptions({group, format}) {
    const gel = format.first(K.gel);
    if (!gel || !gel.extra || !gel.extra[1] || (group.tag !== 'bar' && group.tag !== 'area')) return '';
    const picture = gel.first(K.picture) || EMPTY;
    const how = [undefined, 'stretch', 'stack', 'stackScale'][picture.u16(0)];
    return how
      ? c(
          'pictureOptions',
          val('pictureFormat', how),
          how === 'stackScale' && picture.f64(6) > 0 && val('pictureStackUnit', picture.f64(6))
        )
      : '';
  }

  // --- labels of the data

  _shown(text, {tag}) {
    const contents = text.first(K.labelContents);
    if (contents) {
      const size = contents.u16(14);
      const isWide = contents.u8(16) & 1;
      const separator = size
        ? contents.bytes.toString(isWide ? 'utf16le' : 'latin1', 17, 17 + size * (isWide ? 2 : 1))
        : undefined;
      return {
        key: text.has(24, 1),
        value: contents.has(12, 2),
        category: contents.has(12, 1),
        name: contents.has(12, 0),
        percent: contents.has(12, 3),
        size: contents.has(12, 4),
        separator,
      };
    }
    const both = text.has(24, 11);
    const label = text.has(24, 14);
    return {
      key: text.has(24, 1),
      value: text.has(24, 2),
      category: both || (label && tag !== 'area'),
      name: label && tag === 'area',
      percent: both || text.has(24, 12),
      size: text.has(24, 13),
    };
  }

  // the same in the format of a series, that says nothing about how they look
  _attached(format, {tag}) {
    const attached = format && format.first(K.attached);
    if (!attached || !attached.u16(0)) return undefined;
    const both = attached.has(0, 2);
    const label = attached.has(0, 4);
    return {
      value: attached.has(0, 0),
      category: both || (label && tag !== 'area'),
      name: attached.has(0, 6) || (label && tag === 'area'),
      percent: both || attached.has(0, 1),
      size: attached.has(0, 5),
    };
  }

  _shownXml({key, value, category, name, percent, size, separator}) {
    return [
      flag('showLegendKey', key),
      flag('showVal', value),
      flag('showCatName', category),
      flag('showSerName', name),
      flag('showPercent', percent),
      flag('showBubbleSize', size),
      separator && textOf('separator', separator),
    ];
  }

  _labelLook(text, group) {
    const place = LABEL_PLACES[text.u16(28) & 15];
    const known = PLACES_OF[group.tag === 'bar' && group.isStacked ? 'stacked' : group.tag] || [];
    const {source} = this._words(text);
    const isOwn = source.has(2, 0);
    return [
      isOwn && element('c:numFmt', {formatCode: this._code(source.u16(4)), sourceLinked: 0}),
      this.looks.frame(text.first(K.frame)),
      text.first(K.font) && this._textXml(this._textLook(text)),
      place && known.includes(place) && !group.view && val('dLblPos', place),
    ];
  }

  _labels(series) {
    const {group, format, points} = series;
    const {all, points: own} = this.labels.get(series.index) || {points: new Map()};
    const usual = all
      ? this._shown(all, group)
      : this._attached(format, group) || (format.first(K.attached) ? undefined : this._attached(group.format, group));
    const places = new Set(own.keys());
    points.forEach((node, point) => {
      if (node.first(K.attached)) places.add(point);
    });
    const list = Array.from(places)
      .sort((a, b) => a - b)
      .map(point => {
        const text = own.get(point);
        const shown = text ? this._shown(text, group) : this._attached(points.get(point), group);
        const isDeleted = text ? text.has(24, 6) : !shown;
        if (isDeleted) return usual ? c('dLbl', val('idx', point), flag('delete', true)) : '';
        // as those of all the series
        if (!text && all) return '';
        const {string} = text ? this._words(text) : {};
        const look = string ? this._textLook(text) : undefined;
        return this._spend(
          c(
            'dLbl',
            val('idx', point),
            text && this._labelLayout(text, series, point),
            string && c('tx', this._rich(text, string, look)),
            text && this._labelLook(text, group),
            this._shownXml(shown)
          )
        );
      });
    if (!usual && !list.some(Boolean)) return '';
    const isPie = group.tag === 'pie' || group.tag === 'ofPie';
    const leader = this._crtLine(group, 3);
    return c(
      'dLbls',
      list,
      all && this._labelLook(all, group),
      this._shownXml(usual || {}),
      isPie && [
        flag('showLeaderLines', group.type.has(group.tag === 'pie' ? 4 : 18, 1) || !!leader),
        leader && c('leaderLines', leader),
      ]
    );
  }

  // Where each slice of a pie starts and how big it is, and all of them together
  _slicesOf(index) {
    let slices = this.slices.get(index);
    if (!slices) {
      slices = {all: 0, places: new Map()};
      (this.cache.get(`1 ${index}`) || []).forEach(([place, value]) => {
        const size = Math.abs(Number(value)) || 0;
        slices.places.set(place, [slices.all, size]);
        slices.all += size;
      });
      this.slices.set(index, slices);
    }
    return slices;
  }

  // The middle of the ring of a series of a doughnut, as a part of its radius
  _ringOf({tag, type, series}, index) {
    if (tag !== 'doughnut') return undefined;
    const hole = Math.min(type.u16(2), 90) / 100;
    const at = series.findIndex(one => one.index === index);
    return hole + ((1 - hole) * (Math.max(at, 0) + 0.5)) / Math.max(series.length, 1);
  }

  _goesBack(side, kind) {
    const axis = this.chart
      .all(K.axes)
      [side].all(K.axis)
      .find(one => one.u16(0) === kind);
    return !!axis && isReversed(axis.first(K.values), axis.first(K.categories));
  }

  // Where the user moved a label to, from where Excel would put it
  _labelLayout(text, {group, index, node}, point) {
    const own = this._ownLayout(text);
    if (own !== undefined) return own;
    const position = text.first(K.position);
    const size = this.chart.all(K.axes)[group.side].first(K.position);
    if (!position || !(position.i16(4) || position.i16(8))) return '';
    const [right, down] = [position.i16(4) / 1000, position.i16(8) / 1000];
    const [width, height] = [12, 16].map((at, side) => (size ? this._part(size.i16(at), side) : 0));
    const [w, h] = [8, 12].map(at => this.chart.u32(at));
    if (width > 0 && height > 0 && w && h) {
      const radius = Math.min(width * w, height * h) / 2;
      if (group.tag === 'pie' || group.tag === 'doughnut') {
        // degrees, and a part of the radius
        const {all, places} = this._slicesOf(index);
        const [before, slice] = places.get(point) || [];
        if (all > 0 && slice !== undefined) {
          const from = this._ringOf(group, index) || {2: 0.85, 3: 0.5}[text.u16(28) & 15] || 1.1;
          const angle = ((group.type.u16(0) + ((before + slice / 2) / all) * 360) * Math.PI) / 180;
          const to = angle + (position.i16(4) * Math.PI) / 180;
          const x = (from + down) * Math.sin(to) - from * Math.sin(angle);
          const y = from * Math.cos(angle) - (from + down) * Math.cos(to);
          this.looks.near++;
          return this._moved((x * radius) / w, (y * radius) / h);
        }
      } else if (group.tag === 'radar') {
        return this._moved((right * radius) / w, (down * radius) / h);
      } else if (!NO_AXES.has(group.tag) && node) {
        // along the axis of the categories, and against that of the values
        const [across, up] = [0, 1].map(kind => (this._goesBack(group.side, kind) ? -1 : 1));
        if (group.isAcross) {
          // the only chart of Excel that has both places moves its labels three times as far to the side as
          // MS-XLS says
          if (down) this.lost++;
          return this._moved(-down * up * width, -right * across * height);
        }
        return this._moved(right * across * width, down * up * height);
      }
    }
    this.lost++;
    return '';
  }

  _trend(series) {
    const trend = series.node.first(K.trend);
    const order = trend.u8(1);
    const kind = TRENDS[trend.u8(0)] || 'poly';
    // a line is a polynomial of the first order
    const isLinear = kind === 'poly' && order < 2;
    const cut = trend.bytes.length >= 10 && trend.u16(8) !== 0xffff ? trend.f64(2) : undefined;
    const isAverage = kind === 'movingAvg';
    const text = (this.labels.get(series.index) || {}).all;
    const {string} = text ? this._words(text) : {};
    const {format} = series;
    const name = (series.sources[0] || {}).text;
    const hasLabel = !isAverage && (trend.u8(10) || trend.u8(11));
    return c(
      'trendline',
      name && textOf('name', name),
      this.looks.stroke(format, format.first(K.line), {width: DOUBLE}, 0, format.first(K.area)),
      val('trendlineType', isLinear ? 'linear' : kind),
      kind === 'poly' && !isLinear && val('order', clamp(order, 2, 6)),
      isAverage && val('period', Math.max(order, 2)),
      !isAverage && trend.f64(12) > 0 && val('forward', trend.f64(12)),
      !isAverage && trend.f64(20) > 0 && val('backward', trend.f64(20)),
      cut !== undefined && ['poly', 'exp'].includes(kind) && val('intercept', cut),
      flag('dispRSqr', !isAverage && trend.u8(11)),
      flag('dispEq', !isAverage && trend.u8(10)),
      hasLabel &&
        text &&
        c(
          'trendlineLbl',
          this._ownLayout(text),
          string && c('tx', this._rich(text, string, this._textLook(text))),
          !string &&
            element('c:numFmt', {
              formatCode: this._words(text).source.has(2, 0) ? this._code(this._words(text).source.u16(4)) : 'General',
              sourceLinked: 0,
            }),
          this.looks.frame(text.first(K.frame)),
          !string && this._textXml(this._textLook(text))
        )
    );
  }

  // The two directions of a bar are two series in an .xls, and one element in an .xlsx
  _errors(series) {
    const {tag, isAcross} = series.group;
    return [
      [1, 2, 'x'],
      [3, 4, 'y'],
    ].map(([plus, minus, direction]) => {
      const find = kind => series.errors.find(({node}) => node.first(K.errorBar).u8(0) === kind);
      const [up, down] = [find(plus), find(minus)];
      const any = up || down;
      if (!any) return '';
      const bar = any.node.first(K.errorBar);
      const kind = ERROR_VALUES[bar.u8(1)] || 'fixedVal';
      let which = 'both';
      if (!down) which = 'plus';
      if (!up) which = 'minus';
      const {format} = any;
      const isXY = tag === 'scatter' || tag === 'bubble';
      return c(
        'errBars',
        // the bars of a chart that lies on its side are along its values too
        isXY ? val('errDir', direction) : !isAcross && val('errDir', 'y'),
        val('errBarType', which),
        val('errValType', kind),
        flag('noEndCap', !bar.u8(2)),
        kind === 'cust' && [up && this._data(up, 'plus', 1), down && this._data(down, 'minus', 1)],
        kind !== 'cust' && kind !== 'stdErr' && val('val', bar.f64(4)),
        this.looks.stroke(format, format.first(K.line), {width: SINGLE}, 0, format.first(K.area))
      );
    });
  }

  // --- the groups

  // the lines from one point to another: 0 is down to the axis, 1 from the highest to the lowest, 2
  // from one series to the next, and 3 from a slice to its label
  _crtLine({node}, id) {
    const line = node.after(K.crtLine, id);
    if (!line || line.kind !== K.line) return undefined;
    return this.looks.stroke(node, line, {width: HAIR}, [0, 1, 3, 2][id]);
  }

  _dropBars({node}) {
    const bars = node.all(K.dropBar);
    if (!bars.length) return '';
    const shape = (bar, autoFill) => bar && this.looks.shape(bar, {autoFill});
    return c(
      'upDownBars',
      val('gapWidth', clamp(bars[0].u16(0), 0, 500)),
      c('upBars', shape(bars[0], 'FFFFFF')),
      bars[1] && c('downBars', shape(bars[1], '000000'))
    );
  }

  _groupXml(group) {
    const {tag, type, view, isStacked, isPercent, isAcross, side, series} = group;
    const list = series.map(own => this._spend(this._seriesXml(own)));
    const varied = flag('varyColors', this._isVaried(group));
    const lines = id => {
      const shape = this._crtLine(group, id);
      return shape && c(['dropLines', 'hiLowLines', 'serLines'][id], shape);
    };
    const depth = view && val('gapDepth', clamp(view.u16(10), 0, 500));
    const hasDepth = this._hasDepth(group);
    // Excel wants three if there are three dimensions
    const axes = [
      val('axId', this._axisId(side, 0)),
      val('axId', this._axisId(side, 1)),
      (view || hasDepth) && val('axId', hasDepth ? this._axisId(side, 2) : 0),
    ];
    let grouping = 'standard';
    if (isStacked) grouping = isPercent ? 'percentStacked' : 'stacked';
    const name = `${tag}${view && !['doughnut', 'ofPie', 'radar', 'scatter', 'bubble'].includes(tag) ? '3D' : ''}Chart`;

    switch (tag) {
      case 'bar': {
        const shape = group.format.first(K.barShape);
        if (!isStacked && !(view && !view.has(12, 1))) grouping = 'clustered';
        return c(
          name,
          val('barDir', isAcross ? 'bar' : 'col'),
          val('grouping', grouping),
          varied,
          list,
          val('gapWidth', clamp(type.u16(2), 0, 500)),
          !view && type.i16(0) !== 0 && val('overlap', clamp(-type.i16(0), -100, 100)),
          !view && lines(2),
          depth,
          view && shape && val('shape', (BAR_SHAPES[shape.u8(0)] || BAR_SHAPES[0])[shape.u8(1)] || 'box'),
          axes
        );
      }
      case 'line':
        if (this._isStock(group)) {
          return c('stockChart', list, lines(0), lines(1), this._dropBars(group), axes);
        }
        return c(
          name,
          val('grouping', grouping),
          varied,
          list,
          lines(0),
          !view && [lines(1), this._dropBars(group), flag('marker', true)],
          depth,
          axes
        );
      case 'area':
        return c(name, val('grouping', grouping), varied, list, lines(0), depth, axes);
      case 'scatter':
        return c(name, val('scatterStyle', 'lineMarker'), varied, list, axes);
      case 'bubble':
        return c(
          name,
          varied,
          list,
          val('bubbleScale', clamp(type.u16(0), 0, 300)),
          flag('showNegBubbles', type.has(4, 1)),
          val('sizeRepresents', type.u16(2) === 2 ? 'w' : 'area'),
          axes
        );
      case 'radar':
        return c(name, val('radarStyle', type.kind === K.radar ? 'marker' : 'filled'), varied, list, axes);
      case 'surface':
        return c(
          this._isFlat(view) ? 'surfaceChart' : 'surface3DChart',
          flag('wireframe', !type.has(0, 0)),
          list,
          axes
        );
      case 'doughnut':
        return c(
          name,
          varied,
          list,
          val('firstSliceAng', type.u16(0) % 361),
          val('holeSize', clamp(type.u16(2), 1, 90))
        );
      case 'ofPie':
        return c(name, val('ofPieType', type.u8(0) === 2 ? 'bar' : 'pie'), varied, list, this._split(group), lines(2));
      default:
        return c(name, varied, list, !view && val('firstSliceAng', type.u16(0) % 361));
    }
  }

  // The prices of a day are lines that are not to be seen, with one from the highest to the lowest
  _isStock(group) {
    const {series, view, isStacked} = group;
    if (view || isStacked || series.length < 3 || series.length > 4 || !this._crtLine(group, 1)) return false;
    return series.every(own => (this._of(own, K.line) || EMPTY).u16(4) === 5);
  }

  _split({node, type}) {
    const isAuto = type.u8(1) === 1;
    const how = ['pos', 'val', 'percent', 'cust'][type.u16(2)] || 'pos';
    const own = node.first(K.ownSplit);
    const places = [];
    if (how === 'cust' && own) {
      // one bit for each point and one more, and the first point is the highest that is used
      const count = own.u16(0);
      const bytes = own.bytes.subarray(2);
      const start = bytes.length * 8 - count;
      for (let i = 0; i + 1 < count && start >= 0; i++) {
        const at = start + i;
        if (bytes[at >> 3] & (128 >> (at & 7))) places.push(i);
      }
    }
    const where = {pos: type.i16(4), val: type.f64(12), percent: type.i16(6)}[how];
    return [
      val('gapWidth', clamp(type.u16(10), 0, 500)),
      !isAuto && [
        val('splitType', how),
        where !== undefined && val('splitPos', where),
        how === 'cust' &&
          c(
            'custSplit',
            places.map(place => val('secondPiePt', place))
          ),
      ],
      val('secondPieSize', clamp(type.u16(8), 5, 200)),
    ];
  }

  // --- the axes

  _axisId(side, kind) {
    return 50000001 + side * 10 + kind;
  }

  // one series behind the other
  _hasDepth({tag, view, isStacked}) {
    if (tag === 'surface') return true;
    if (!view || isStacked || NO_AXES.has(tag)) return false;
    return tag !== 'bar' || !view.has(12, 1);
  }

  _isFlat(view) {
    return !view || view.i16(2) === 90;
  }

  _code(id) {
    return this.styles.formatOf(id).numFmt || 'General';
  }

  _axisText(axis, tick, labels) {
    const font = axis.first(K.font);
    if (!font) return '';
    const flags = tick.u16(24);
    const turn = [tick.u16(28), 255, 90, 180][(flags >> 2) & 7];
    const isAuto = !!(flags & 1);
    const color = tick.color(4);
    const across = labels ? labels.u16(6) : 0;
    const own = this.looks.textXml(axis, font.u16(0), color, [tick.u16(28), across, 0, 0]);
    const isTurned = !(flags & 32);
    return this._textXml({
      own,
      index: font.u16(0),
      color: isAuto ? undefined : color,
      turn: isTurned ? turn : undefined,
    });
  }

  // where this axis is on the other one: the other one says it
  _crosses(other, isValues) {
    const values = isValues && other && other.first(K.values);
    const categories = !isValues && other && other.first(K.categories);
    if (values) {
      if (values.has(40, 7)) return val('crosses', 'max');
      if (values.has(40, 4)) return val('crosses', 'autoZero');
      return val('crossesAt', this._scaled(values, values.f64(32)));
    }
    if (categories) {
      if (categories.has(6, 1)) return val('crosses', 'max');
      const dates = other.first(K.dates);
      if (dates && this._isDates(dates) && !dates.has(16, 6)) return val('crossesAt', dates.u16(14));
      const at = categories.i16(0);
      return at > 1 ? val('crossesAt', at) : val('crosses', 'autoZero');
    }
    return val('crosses', 'autoZero');
  }

  // the numbers of a logarithmic axis are exponents of 10
  _scaled(values, number) {
    return values.has(40, 5) ? 10 ** clamp(number, -300, 300) : number;
  }

  // An axis may take dates if there are some. It has them for sure if a number of it is a date
  _isDates(dates) {
    if (!dates.has(16, 4)) return false;
    return !dates.has(16, 7) || [0, 1, 2, 3, 5].some(bit => !dates.has(16, bit));
  }

  _axes(axes, side) {
    const groups = this.groups.filter(group => group.side === side && !NO_AXES.has(group.tag));
    if (!groups.length) return '';
    const own = [];
    axes.all(K.axis).forEach(axis => {
      own[axis.u16(0)] = own[axis.u16(0)] || axis;
    });
    const [group] = groups;
    const titles = new Map();
    axes.all(K.text).forEach(text => {
      const link = text.first(K.link);
      if (link && !titles.has(link.u16(0))) titles.set(link.u16(0), text);
    });
    // columns and points in one chart are on an axis with categories
    const isXY = groups.every(({tag}) => tag === 'scatter' || tag === 'bubble');
    const hasValues = own[0] && own[0].first(K.values) && !own[0].first(K.categories);
    const isAcross = groups.some(({isAcross: is}) => is);
    const places = isAcross ? ['l', side ? 't' : 'b'] : ['b', side ? 'r' : 'l'];
    const isValues = [isXY && (!own[0] || hasValues), true, false];
    const list = [0, 1].map(kind =>
      this._axis({
        axis: own[kind],
        other: own[1 - kind],
        kind,
        side,
        isValues: isValues[kind],
        otherHasValues: isValues[1 - kind],
        place: places[kind],
        title: titles.get([3, 2][kind]),
        group,
        axes,
      })
    );
    if (groups.some(one => this._hasDepth(one))) {
      list.push(
        this._axis({
          axis: own[2],
          other: own[1],
          kind: 2,
          side,
          isValues: false,
          otherHasValues: true,
          place: 'b',
          title: titles.get(7),
          group,
          axes,
        })
      );
    }
    return list;
  }

  _axis({axis, other, kind, side, isValues, otherHasValues, place, title, axes}) {
    const isThere = !!axis;
    axis = axis || EMPTY;
    const values = isValues ? axis.first(K.values) : undefined;
    const categories = isValues ? undefined : axis.first(K.categories);
    const dates = kind === 0 && !isValues ? axis.first(K.dates) : undefined;
    const isDates = !!dates && this._isDates(dates);
    const labels = axis.first(K.categoryLabels);
    const tick = axis.first(K.tick);
    const number = axis.first(K.number);
    const isLog = !!values && values.has(40, 5);
    const isBackwards = isReversed(values, categories);
    const added = axis.additions;
    const base10 = added.get(ADDED.logBase);
    const limit = (bit, at, name) => {
      if (!values || values.has(40, bit)) return '';
      const own = isLog ? added.get(ADDED[name]) : undefined;
      return val(name, Number.isFinite(own) ? own : this._scaled(values, values.f64(at)));
    };
    const dateLimit = (bit, at, name) => isDates && !dates.has(16, bit) && val(name, dates.u16(at));
    const line = axis.after(K.axisLine, 0);
    // Excel hides the labels too when a bit of the line is off, and there is no line or it is the
    // second axis of categories; any other axis keeps them
    const isExtra = side === 1 && kind === 0 && !isValues;
    const isBare = !!line && line.kind === K.line && !line.has(8, 2) && (isExtra || line.u16(4) === 5);
    const lines = id => {
      const own = axis.after(K.axisLine, id);
      return own && own.kind === K.line
        ? c(['', 'majorGridlines', 'minorGridlines'][id], this.looks.stroke(axis, own, {}, id))
        : '';
    };
    const base = [
      val('axId', this._axisId(side, kind)),
      c(
        'scaling',
        isLog && val('logBase', base10 >= 2 && base10 <= 1000 ? base10 : 10),
        val('orientation', isBackwards ? 'maxMin' : 'minMax'),
        limit(1, 8, 'max') || dateLimit(1, 2, 'max'),
        limit(0, 0, 'min') || dateLimit(0, 0, 'min')
      ),
      flag('delete', !isThere),
      val('axPos', place),
      lines(1),
      lines(2),
      title && !title.has(24, 6) && this._title(title, this._axisTitleLayout(title, axes)),
      element('c:numFmt', {
        formatCode: number ? this._code(number.u16(0)) : added.get(ADDED.formatCode) || 'General',
        sourceLinked: number ? 0 : 1,
      }),
      val('majorTickMark', tick ? TICKS[tick.u8(0)] || 'out' : 'out'),
      val('minorTickMark', tick ? TICKS[tick.u8(1)] || 'none' : 'none'),
      val('tickLblPos', isBare ? 'none' : (tick && TICK_LABELS[tick.u8(2)]) || 'nextTo'),
      line && line.kind === K.line && this.looks.stroke(axis, line, {}, 0),
      tick && this._axisText(axis, tick, labels),
      val('crossAx', this._axisId(side, kind === 1 ? 0 : 1)),
      this._crosses(other, otherHasValues),
    ];
    if (isValues) {
      const between = other && other.first(K.categories);
      return c(
        'valAx',
        base,
        val('crossBetween', between && between.has(6, 0) ? 'between' : 'midCat'),
        // the step of a logarithmic axis is an exponent too
        limit(2, 16, 'majorUnit'),
        limit(3, 24, 'minorUnit'),
        this._units(axis)
      );
    }
    if (kind === 2) return c('serAx', base, this._skips(categories, labels, added));
    const offset = labels ? clamp(labels.u16(4), 0, 1000) : 100;
    if (isDates) {
      // [the bit that says that Excel chooses it, how many of them, of what], and Excel 2007 may know more
      const step = (bit, at, unitAt, size) => {
        if (!dates.has(16, bit)) {
          return dates.u16(at) > 0 && [dates.u16(at), TIME_UNITS[dates.u16(unitAt)] || 'days'];
        }
        const own = added.get(ADDED[`${size}Unit`]);
        return (
          own > 0 && Number.isFinite(own) && [own, TIME_UNITS[added.get(ADDED[`${size}TimeUnit`]) - 0x60] || 'days']
        );
      };
      const [major, minor] = [step(2, 4, 6, 'major'), step(3, 8, 10, 'minor')];
      const smallest = dates.has(16, 5) ? added.get(ADDED.baseTimeUnit) - 0x60 : dates.u16(12);
      return c(
        'dateAx',
        base,
        flag('auto', dates.has(16, 7)),
        val('lblOffset', offset),
        val('baseTimeUnit', TIME_UNITS[smallest] || (dates.has(16, 5) ? undefined : 'days')),
        major && [val('majorUnit', major[0]), val('majorTimeUnit', major[1])],
        minor && [val('minorUnit', minor[0]), val('minorTimeUnit', minor[1])]
      );
    }
    return c(
      'catAx',
      base,
      flag('auto', !dates || dates.has(16, 7)),
      val('lblAlgn', (labels && [undefined, 'l', 'ctr', 'r'][labels.u16(6)]) || 'ctr'),
      val('lblOffset', offset),
      this._skips(categories, labels, added),
      flag('noMultiLvlLbl', added.get(ADDED.noGroups))
    );
  }

  _skips(categories, labels, added) {
    if (!categories) return '';
    const [label, mark] = [added.get(ADDED.labelSkip), added.get(ADDED.markSkip)];
    if (label > 0 || mark > 0) return [label > 0 && val('tickLblSkip', label), mark > 0 && val('tickMarkSkip', mark)];
    const isAuto = labels ? labels.has(8, 0) : categories.i16(2) <= 1;
    return [
      !isAuto && categories.i16(2) > 0 && val('tickLblSkip', categories.i16(2)),
      categories.i16(4) > 1 && val('tickMarkSkip', categories.i16(4)),
    ];
  }

  // the place of the title of an axis is a part of the length of the axis
  _axisTitleLayout(title, axes) {
    const own = this._ownLayout(title);
    if (own !== undefined) return own;
    const position = title.first(K.position);
    const size = axes.first(K.position);
    if (!position || !size) return '';
    const [width, height] = [this._part(size.i16(12), 0), this._part(size.i16(16), 1)];
    return this._moved((position.i16(4) / 1000) * width, (position.i16(8) / 1000) * height);
  }

  _units(axis) {
    const units = axis.first(K.units);
    if (!units) return '';
    const kind = units.i16(4);
    const name = DISPLAY_UNITS[kind];
    if (!name && !(kind === -1 && units.f64(6) > 0)) return '';
    const text = axis.first(K.text);
    const look = text && this._textLook(text);
    const {string} = text ? this._words(text) : {};
    return c(
      'dispUnits',
      name ? val('builtInUnit', name) : val('custUnit', units.f64(6)),
      units.has(14, 1) &&
        c(
          'dispUnitsLbl',
          text && this._titleLayout(text),
          string && c('tx', this._rich(text, string, look)),
          text && this.looks.frame(text.first(K.frame)),
          text && !string && this._textXml(look)
        )
    );
  }

  // --- the rest

  _view() {
    const {view, tag, type} = this.groups.find(group => group.view) || {};
    if (!view) return '';
    const isPie = tag === 'pie';
    const isTall = !isPie && !view.has(12, 2);
    const added = this.chart.additions;
    const number = (name, usual, least, most) => {
      const own = added.get(ADDED[name]);
      return clamp(own === undefined || !Number.isFinite(own) ? usual : Math.round(own), least, most);
    };
    return c(
      'view3D',
      val('rotX', number('rotX', view.i16(2), -90, 90)),
      isTall && val('hPercent', number('height', view.u16(6), 5, 500)),
      val('rotY', isPie ? type.u16(0) % 361 : number('rotY', view.u16(0) % 361, 0, 360)),
      !isPie && val('depthPercent', clamp(view.i16(8), 20, 2000)),
      flag('rAngAx', !isPie && !view.has(12, 0)),
      (isPie || view.has(12, 0)) && val('perspective', number('perspective', view.i16(4), 0, 240))
    );
  }

  // The first axis has the walls of a chart with three dimensions, and the second the floor
  _walls() {
    const axes = this.chart.first(K.axes);
    if (!this.is3d || !axes) return '';
    const side = (kind, names, autoFill) => {
      const axis = axes.all(K.axis).find(own => own.u16(0) === kind);
      const line = axis && axis.after(K.axisLine, 3);
      if (!line || line.kind !== K.line) return '';
      const area = axis.first(K.area);
      const thickness = this.chart.additions.get(ADDED[kind ? 'floor' : 'backWall']) || 0;
      return names.map(name =>
        c(
          name,
          val('thickness', name === 'sideWall' ? 0 : clamp(thickness, 0, 100)),
          this.looks.shape(axis, {line, area, autoFill, context: 3})
        )
      );
    };
    return [side(1, ['floor'], undefined), side(0, ['sideWall', 'backWall'], undefined)];
  }

  _plotArea(properties) {
    const sides = this.chart.all(K.axes).slice(0, 2);
    const [first] = sides;
    const at = first.children.findIndex(({kind}) => kind === K.plotArea);
    const frame = at < 0 ? undefined : first.children[at + 1];
    const table = this.chart.first(K.table);
    return c(
      'plotArea',
      this._plotLayout(first, properties) || c('layout'),
      this.groups.map(group => this._groupXml(group)),
      sides.map((axes, side) => this._axes(axes, side)),
      table && this.groups.some(({tag}) => !NO_AXES.has(tag)) && this._table(table),
      frame && frame.kind === K.frame ? this.looks.frame(frame, 'FFFFFF') : c('spPr', element('a:noFill'), noLine())
    );
  }

  _plotLayout(axes, properties) {
    const [isOwn, isUsed] = [properties.has(0, 3), properties.has(0, 4)];
    const layout = this.chart.first(K.plotLayout);
    if (layout && layout.u32(12) === (isOwn === isUsed ? 1 : 0)) return this._layout(layout, 26, 34, layout.has(16, 0));
    const position = axes.first(K.position);
    if (!isUsed || !position) return '';
    return this._box(
      [4, 8, 12, 16].map((at, i) => this._part(position.i16(at), i % 2)),
      'outer'
    );
  }

  // `x` and `y` are without the border
  _box([x, y, w, h], target) {
    const [left, top] = this.border;
    const part = value => clamp(value, 0, 1);
    return c(
      'layout',
      c(
        'manualLayout',
        val('layoutTarget', target),
        val('xMode', 'edge'),
        val('yMode', 'edge'),
        val('x', part(left + x)),
        val('y', part(top + y)),
        w > 0 && val('w', part(w)),
        h > 0 && val('h', part(h))
      )
    );
  }

  _table(table) {
    const legend = table.first(K.legend);
    const text = legend && legend.first(K.text);
    return c(
      'dTable',
      flag('showHorzBorder', table.has(0, 0)),
      flag('showVertBorder', table.has(0, 1)),
      flag('showOutline', table.has(0, 2)),
      flag('showKeys', table.has(0, 3)),
      legend &&
        legend.first(K.frame) &&
        this.looks.stroke(legend.first(K.frame), legend.first(K.frame).first(K.line), {}),
      text && text.first(K.font) && this._textXml({...this._textLook(text), turn: undefined})
    );
  }

  _legend() {
    const legend = this.groups.map(({node}) => node.first(K.legend)).find(Boolean);
    if (!legend) return '';
    const place = LEGEND_PLACES[legend.u8(16)] || 'r';
    const text = legend.first(K.text);
    let xml = '';
    if (text && text.first(K.font)) {
      const index = this._fontOf(text);
      // the XML of the text of a legend is in the legend
      const own = this.looks.textXml(legend, index, text.color(4), [text.u16(30), 0, 0, 0]);
      xml = this._textXml({own, index, color: text.has(24, 0) ? undefined : text.color(4)});
    }
    return c(
      'legend',
      val('legendPos', place),
      this._legendEntries(),
      this._legendLayout(legend),
      flag('overlay', legend.additions.get(ADDED.overlay)),
      this.looks.frame(legend.first(K.frame)),
      xml
    );
  }

  _legendLayout(legend) {
    const layout = legend.first(K.layout);
    const position = legend.first(K.position);
    const isAuto = legend.has(18, 0);
    if (layout && isAuto) return this._layout(layout, 18, 26);
    if (isAuto || !position) return '';
    // its size is in points
    const points = at => this.chart.u32(at) / 65536;
    const [width, height] = [points(8), points(12)];
    const frame = legend.first(K.frame);
    const hasSize = position.u16(2) === 1 && !(frame && frame.has(2, 0));
    const size = hasSize && width > 0 && height > 0 ? [position.i16(12) / width, position.i16(16) / height] : [0, 0];
    return this._box([this._part(position.i16(4), 0), this._part(position.i16(8), 1), ...size]);
  }

  // The entries that the user deleted, or that look another way
  _legendEntries() {
    const entries = new Map();
    const count = this.series.length;
    let trends = 0;
    this.series
      .slice()
      .sort((a, b) => a.order - b.order)
      .forEach(series => {
        this._exceptions(series.node, series.order, entries);
        // those of the trendlines are after all the series
        series.trends.forEach(trend => this._exceptions(trend.node, count + trends++, entries));
      });
    return Array.from(entries)
      .sort((a, b) => a[0] - b[0])
      .map(([, xml]) => xml);
  }

  _exceptions(node, order, entries) {
    node.all(K.exception).forEach(exception => {
      const own = exception.u16(0);
      const at = own === 0xffff ? order : own;
      if (entries.has(at)) return;
      const text = exception.first(K.text);
      if (exception.has(2, 0)) entries.set(at, c('legendEntry', val('idx', at), flag('delete', true)));
      else if (text && text.first(K.font))
        entries.set(at, c('legendEntry', val('idx', at), this._textXml({...this._textLook(text), turn: undefined})));
    });
  }
}

// Finds the sheet with a pivot table. A chart only knows its name and its range, and two sheets may have
// one with the same name. `sheets` are [name, pivot tables]
const pivotFinder = sheets => {
  const byName = new Map();
  sheets.forEach(([sheet, pivots]) =>
    pivots.forEach(({name, ref}) => {
      // the name of a table comes after the last !
      if (name.includes('!')) return;
      if (!byName.has(name)) byName.set(name, []);
      byName.get(name).push({sheet, ref});
    }));
  return (name, place) => {
    const found = byName.get(name) || [];
    if (found.length < 2 || !place) return found.length === 1 ? found[0].sheet : undefined;
    const [top, bottom, left, right] = place;
    const same = found.filter(({ref}) => ref[0] <= bottom && ref[2] >= top && ref[1] <= right && ref[3] >= left);
    return same.length === 1 ? same[0].sheet : undefined;
  };
};

// Makes the parts of all the charts of a file
class Charts {
  // `context` is {styles, fonts, date1904, isText, pivotIn}
  constructor(context) {
    this.context = {...context, room: {left: MAX_TEXT}};
    this.count = 0;
    this.sheets = 0;
  }

  // The part of a chart, how much of it is not known and how much is only close, or undefined if it cannot be shown
  // `draw` makes its shapes, and `page` is the element for when it is printed
  part(file, {draw, page, isSheet = false}) {
    let chart;
    let xml;
    try {
      chart = new Chart(file, {...this.context, draw, page, isSheet});
      ({xml} = chart);
    } catch (error) {
      if (error instanceof TooLong) return undefined;
      throw error;
    }
    if (!xml) return undefined;
    const name = `xl/charts/chart${++this.count}.xml`;
    const part = {name, contentType: CHART_TYPE, data: Buffer.from(xml), rels: chart.rels};
    return {part, lost: chart.lost, near: chart.looks.near};
  }

  // A sheet that is only a chart. `tabColor`, `protection` and `page` are elements
  sheet(file, looks, draw) {
    const {part, lost, near} = this.part(file, {draw, isSheet: true}) || {};
    if (!part) return undefined;
    const number = ++this.sheets;
    const own = chartsheetPart(number, part, looks);
    return {part: own, lost, near};
  }
}

// A theme that only one chart has is in a package, so it takes its time. `room` is that of theme.js
const readThemes = async (sheets, room) => {
  for (const {more} of sheets) {
    for (const file of (more && more.charts) || []) {
      const added = file.tree.filter(([kind]) => kind === K.additions || kind === K.moreAdditions);
      const {additions} = new Record([0, '', null, added]);
      const blobOf = name => additions.get(name).blob || Buffer.alloc(0);
      // eslint-disable-next-line no-await-in-loop
      if (additions.has(ADDED.theme)) file.theme = (await lazy.Theme.chartThemeOf(blobOf(ADDED.theme), room)) || null;
      // eslint-disable-next-line no-await-in-loop
      if (additions.has(ADDED.colorMap)) file.colorMap = await lazy.Theme.colorMapOf(blobOf(ADDED.colorMap), room);
    }
  }
};

module.exports = {Charts, pivotFinder, chartFrame, readThemes};
