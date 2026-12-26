// What the user can say about a chart. All the public names are here: each option, its values and what they
// are in the file. `normalize` gives a copy of the options with a ChartReference in the place of each
// reference, or an error that says where the mistake is.
const lazy = require('../utils/lazy')({
  ChartReference: () => require('./chart-reference'),
});

const GROUPINGS = {stacked: 'stacked', percentStacked: 'percentStacked'};
const LEGEND_PLACES = {right: 'r', left: 'l', top: 't', bottom: 'b', topRight: 'tr'};
const LABEL_PLACES = {
  center: 'ctr',
  insideEnd: 'inEnd',
  insideBase: 'inBase',
  outsideEnd: 'outEnd',
  bestFit: 'bestFit',
  above: 't',
  below: 'b',
  left: 'l',
  right: 'r',
};
const AROUND = ['center', 'above', 'below', 'left', 'right'];
const DASHES = {
  solid: 'solid',
  roundDot: 'sysDot',
  squareDot: 'sysDash',
  dash: 'dash',
  dashDot: 'dashDot',
  longDash: 'lgDash',
  longDashDot: 'lgDashDot',
  longDashDotDot: 'lgDashDotDot',
};
const SYMBOLS = {
  auto: 'auto',
  none: 'none',
  circle: 'circle',
  square: 'square',
  diamond: 'diamond',
  triangle: 'triangle',
  x: 'x',
  star: 'star',
  dot: 'dot',
  dash: 'dash',
  plus: 'plus',
};
const TICKS = {none: 'none', inside: 'in', outside: 'out', cross: 'cross'};
const TICK_LABELS = {nextTo: 'nextTo', low: 'low', high: 'high', none: 'none'};
const TIME_UNITS = {days: 'days', months: 'months', years: 'years'};
const EMPTY_CELLS = {gap: 'gap', zero: 'zero', connect: 'span'};
const RADAR_STYLES = {standard: 'marker', marker: 'marker', filled: 'filled'};
const TRENDS = {
  linear: 'linear',
  exponential: 'exp',
  logarithmic: 'log',
  power: 'power',
  polynomial: 'poly',
  movingAverage: 'movingAvg',
};
const ERROR_TYPES = {
  fixed: 'fixedVal',
  percentage: 'percentage',
  standardDeviation: 'stdDev',
  standardError: 'stdErr',
  custom: 'cust',
};
const ERROR_DIRECTIONS = {both: 'both', plus: 'plus', minus: 'minus'};
const CROSSES = {auto: 'autoZero', min: 'min', max: 'max'};

// `mix` are the types that can be in one chart. `labels` are the places of the labels, `usualLabel` the one
// that they have if nobody says it, and `lines` is true for what is drawn with a line and not with an area.
// A series with `trends` can have a trendline and error bars, and one with `isSolid` turns its colors around for
// values below 0, if nobody says no
const MIX = ['column', 'line', 'area'];
const TYPES = {
  column: {isSolid: true, mix: MIX, trends: true, isGrouped: true, labels: ['outsideEnd', 'insideEnd', 'center', 'insideBase'], usualLabel: 'outsideEnd'},
  bar: {isSolid: true, trends: true, isGrouped: true, labels: ['outsideEnd', 'insideEnd', 'center', 'insideBase'], usualLabel: 'outsideEnd'},
  line: {mix: MIX, trends: true, isGrouped: true, lines: true, smooth: true, labels: AROUND, usualLabel: 'above'},
  area: {mix: MIX, trends: true, isGrouped: true, labels: []},
  pie: {isRound: true, labels: ['bestFit', 'outsideEnd', 'insideEnd', 'center'], usualLabel: 'bestFit'},
  doughnut: {isRound: true, labels: []},
  scatter: {isXY: true, trends: true, lines: true, smooth: true, labels: AROUND, usualLabel: 'right'},
  bubble: {isSolid: true, isXY: true, trends: true, labels: AROUND, usualLabel: 'right'},
  radar: {lines: true, labels: []},
  stock: {trends: true, lines: true, labels: AROUND, usualLabel: 'right'},
};

const fail = (path, text) => {
  throw new Error(`Chart: ${path ? `${path} ` : ''}${text}`);
};
const list = names => names.map(name => `'${name}'`).join(', ');
const show = value => {
  if (typeof value === 'string') return `'${value.length > 60 ? `${value.slice(0, 60)}...` : value}'`;
  if (value instanceof Date) return 'a date';
  if (Array.isArray(value)) return 'a list';
  return typeof value === 'object' && value ? 'an object' : String(value);
};
const isObject = value => typeof value === 'object' && value !== null && !Array.isArray(value) && !isDate(value);
const isDate = value => Object.prototype.toString.call(value) === '[object Date]';

// ---------------------------------------------------------------------------------------------
// A kind of value is a function (value, path, context) that gives the value for the model

const boolean = (value, path) => (typeof value === 'boolean' ? value : fail(path, `must be true or false, not ${show(value)}`));

const text = (value, path) => {
  if (typeof value !== 'string') fail(path, `must be a text, not ${show(value)}`);
  return value;
};

const number = (min, max, isWhole) => (value, path) => {
  const isGood = typeof value === 'number' && Number.isFinite(value) && (!isWhole || Number.isInteger(value));
  if (isGood && value >= min && value <= max) return value;
  const kind = isWhole ? 'a whole number' : 'a number';
  const limits = Number.isFinite(max) ? ` from ${min} to ${max}` : ` of at least ${min}`;
  return fail(path, `must be ${kind}${Number.isFinite(min) ? limits : ''}, not ${show(value)}`);
};
const anyNumber = number(-Infinity, Infinity);
const positive = (value, path) => {
  if (!(anyNumber(value, path) > 0)) fail(path, `must be more than 0, not ${value}`);
  return value;
};

const oneOf = values => (value, path) => {
  if (typeof value === 'string' && Object.prototype.hasOwnProperty.call(values, value)) return value;
  return fail(path, `must be one of ${list(Object.keys(values))}, not ${show(value)}`);
};

const object = fields => (value, path, context) => {
  if (!isObject(value)) fail(path || 'the first argument', `must be an object, not ${show(value)}`);
  const result = {};
  Object.keys(value).forEach(name => {
    if (value[name] === undefined) return;
    const own = path ? `${path}.${name}` : name;
    if (!Object.prototype.hasOwnProperty.call(fields, name)) {
      fail(own, `is not an option. There are ${list(Object.keys(fields))}`);
    }
    result[name] = fields[name](value[name], own, context);
  });
  return result;
};

const arrayOf = kind => (value, path, context) => {
  if (!Array.isArray(value)) fail(path, `must be a list, not ${show(value)}`);
  return Array.from(value, (item, i) => kind(item, `${path}[${i}]`, context));
};

// `true` and `false` or an object
const switchOr = kind => (value, path, context) => (typeof value === 'boolean' ? value : kind(value, path, context));
const falseOr = kind => (value, path, context) => (value === false ? value : kind(value, path, context));

// --- how it looks

const HEX = /^#?([0-9a-f]{6}|[0-9a-f]{8})$/i;
const colorFields = object({argb: text, theme: number(0, 11, true), tint: number(-1, 1)});
// `#RRGGBB`, or as in the style of a cell
const color = (value, path) => {
  const {argb, theme, tint} = typeof value === 'string' ? {argb: value} : colorFields(value, path);
  if (argb !== undefined) {
    const [, hex] = HEX.exec(argb) || [];
    if (!hex) fail(path, `must be a color like '#C00000' or {argb: 'FFC00000'}, not ${show(argb)}`);
    return {argb: hex.toUpperCase().padStart(8, 'F')};
  }
  if (theme === undefined) fail(path, 'needs argb or theme');
  return tint ? {theme, tint} : {theme};
};

const line = falseOr(object({color, width: number(0, 1584), dash: oneOf(DASHES)}));

// That of a cell can be given, and a chart has no place for the rest
const FONT = {
  name: text,
  size: number(1, 400),
  color,
  bold: boolean,
  italic: boolean,
  strike: boolean,
  underline: (value, path) => (typeof value === 'boolean' ? value : text(value, path)),
};
const NOT_IN_FONT = ['family', 'charset', 'scheme', 'outline', 'vertAlign'];
const font = (value, path, context) => {
  if (!isObject(value)) return object(FONT)(value, path, context);
  const own = {...value};
  NOT_IN_FONT.forEach(name => delete own[name]);
  return object(FONT)(own, path, context);
};

// --- texts and cells

const reference = (value, path, context) => {
  const found = new lazy.ChartReference(text(value, path), context);
  if (found.isWrong) fail(path, `must be cells like 'A2:A9', 'Sheet!A2:A9' or 'Table[Column]', not ${show(value)}`);
  if (found.isWithoutSheet) fail(path, `needs the name of the sheet, like 'Sheet!A2:A9', not ${show(value)}`);
  return found;
};

const cellsOfOneLine = (value, path, context) => {
  const found = reference(value, path, context);
  if (found.table && found.column === undefined) fail(path, `needs a column, like '${found.table}[Column]'`);
  if (found.area && found.rows > 1 && found.columns > 1) {
    fail(path, `must be in one column or one row, and ${show(value)} has ${found.columns} columns`);
  }
  return found;
};

const cell = (value, path, context) => {
  const found = reference(value, path, context);
  if (found.table || (found.area && (found.rows > 1 || found.columns > 1))) {
    fail(path, `must be one cell, not ${show(value)}`);
  }
  return found;
};

const richText = arrayOf(object({text, font}));

// a text, or {formula} for that of a cell, or {richText}, as in the value of a cell
const words = more => (value, path, context) => {
  if (typeof value === 'string') return more ? {text: value} : value;
  const result = object({text, formula: cell, richText, ...more})(value, path, context);
  const given = ['text', 'formula', 'richText'].filter(name => result[name] !== undefined);
  if (given.length !== 1) fail(path, 'needs one of \'text\', \'formula\' or \'richText\'');
  return result;
};

const title = falseOr(words({font, overlay: boolean}));

// --- the parts of a chart

const LABELS = {
  value: boolean,
  category: boolean,
  series: boolean,
  percent: boolean,
  size: boolean,
  legendKey: boolean,
  separator: text,
  position: oneOf(LABEL_PLACES),
  numFmt: text,
  font,
  fill: color,
  border: line,
};
const labels = switchOr(object(LABELS));

const MARKER = {symbol: oneOf(SYMBOLS), size: number(2, 72, true), color, line};
const marker = switchOr(object(MARKER));

const POINT = {
  index: number(0, 1048575, true),
  color,
  line,
  marker,
  explosion: number(0, 400, true),
};

const TRENDLINE = {
  type: oneOf(TRENDS),
  order: number(2, 6, true),
  period: number(2, 255, true),
  forward: number(0, Infinity),
  backward: number(0, Infinity),
  intercept: anyNumber,
  equation: boolean,
  rSquared: boolean,
  name: text,
  line,
};

const ERROR_BARS = {
  type: oneOf(ERROR_TYPES),
  value: number(0, Infinity),
  plus: cellsOfOneLine,
  minus: cellsOfOneLine,
  direction: oneOf(ERROR_DIRECTIONS),
  endCap: boolean,
  line,
};
const errorBars = object(ERROR_BARS);

const SERIES = {
  name: words(),
  categories: cellsOfOneLine,
  values: cellsOfOneLine,
  sizes: cellsOfOneLine,
  type: oneOf(TYPES),
  axis: oneOf({primary: 1, secondary: 1}),
  color,
  line: (value, path) => (value === true ? {} : line(value, path)),
  marker,
  smooth: boolean,
  labels,
  points: arrayOf(object(POINT)),
  explosion: number(0, 400, true),
  trendline: object(TRENDLINE),
  errorBars,
  xErrorBars: errorBars,
};

const limit = (value, path) =>
  isDate(value) && !Number.isNaN(value.getTime()) ? new Date(value.getTime()) : anyNumber(value, path);

const AXIS = {
  title,
  min: limit,
  max: limit,
  majorUnit: positive,
  minorUnit: positive,
  numFmt: text,
  logBase: number(2, 1000),
  reverse: boolean,
  dates: boolean,
  baseTimeUnit: oneOf(TIME_UNITS),
  majorTimeUnit: oneOf(TIME_UNITS),
  minorTimeUnit: oneOf(TIME_UNITS),
  gridlines: switchOr(line),
  minorGridlines: switchOr(line),
  line,
  font,
  textRotation: number(-90, 90),
  tickLabels: oneOf(TICK_LABELS),
  majorTicks: oneOf(TICKS),
  minorTicks: oneOf(TICKS),
  labelInterval: number(1, 32767, true),
  crosses: (value, path) => (typeof value === 'number' ? anyNumber(value, path) : oneOf(CROSSES)(value, path)),
  hidden: boolean,
};
const axis = object(AXIS);

const LEGEND = {position: oneOf(LEGEND_PLACES), overlay: boolean, font};
const legendFields = object(LEGEND);
const legend = (value, path, context) => {
  if (typeof value === 'boolean') return value;
  if (typeof value === 'string') return {position: oneOf(LEGEND_PLACES)(value, path)};
  return legendFields(value, path, context);
};

const CHART = {
  type: oneOf(TYPES),
  grouping: oneOf(GROUPINGS),
  data: reference,
  seriesIn: oneOf({columns: 1, rows: 1}),
  series: arrayOf(object(SERIES)),
  title,
  legend,
  xAxis: axis,
  yAxis: axis,
  x2Axis: axis,
  y2Axis: axis,
  labels,
  font,
  fill: falseOr(color),
  border: line,
  plotFill: falseOr(color),
  gapWidth: number(0, 500, true),
  overlap: number(-100, 100, true),
  holeSize: number(10, 90, true),
  firstSliceAngle: number(0, 360, true),
  bubbleScale: number(0, 300, true),
  radarStyle: oneOf(RADAR_STYLES),
  emptyCells: oneOf(EMPTY_CELLS),
  showHiddenCells: boolean,
  name: text,
  altText: text,
};

// of a sheet that is only a chart
const chartsheetOptions = object({
  state: oneOf({visible: 1, hidden: 1, veryHidden: 1}),
  properties: object({tabColor: color}),
});

// by the names of the types in index.d.ts
const OPTIONS = {
  ChartOptions: CHART,
  ChartSeries: SERIES,
  ChartAxis: AXIS,
  ChartLegend: LEGEND,
  ChartLabels: LABELS,
  ChartMarker: MARKER,
  ChartPoint: POINT,
  ChartTrendline: TRENDLINE,
  ChartErrorBars: ERROR_BARS,
};

// ---------------------------------------------------------------------------------------------
// What does not go together

// the options of a series or a chart that only some types have
const ONLY = {
  grouping: type => TYPES[type].isGrouped,
  gapWidth: type => type === 'column' || type === 'bar',
  overlap: type => type === 'column' || type === 'bar',
  holeSize: type => type === 'doughnut',
  firstSliceAngle: type => TYPES[type].isRound,
  explosion: type => TYPES[type].isRound,
  bubbleScale: type => type === 'bubble',
  sizes: type => type === 'bubble',
  radarStyle: type => type === 'radar',
  trendline: type => TYPES[type].trends,
  errorBars: type => TYPES[type].trends,
  xErrorBars: type => TYPES[type].isXY,
  smooth: type => TYPES[type].smooth,
  marker: type => TYPES[type].lines,
};
const checkOnly = (options, types, path) => {
  Object.keys(ONLY).forEach(name => {
    if (options[name] === undefined || types.some(ONLY[name])) return;
    fail(`${path}${name}`, `is not for a chart of the type ${list(types)}`);
  });
};

// true if the values of the series are on top of each other. A series with a type of its own is not
const isStackedType = (type, {type: usual, grouping}) => !!grouping && type === usual;

const checkLabels = ({position, percent, size}, type, chart, path) => {
  if (size && type !== 'bubble') fail(`${path}.size`, `is not for a chart of the type '${type}'`);
  if (percent && !TYPES[type].isRound) fail(`${path}.percent`, `is not for a chart of the type '${type}'`);
  if (!position) return;
  const isStacked = isStackedType(type, chart) && ONLY.gapWidth(type);
  const places = TYPES[type].labels.filter(place => !(isStacked && place === 'outsideEnd'));
  if (places.includes(position)) return;
  const kind = `a${isStacked ? ' stacked' : ''} chart of the type '${type}'`;
  if (!places.length) fail(`${path}.position`, `is not for ${kind}`);
  fail(`${path}.position`, `must be one of ${list(places)} in ${kind}, not ${show(position)}`);
};

const checkTrendline = (trendline, path) => {
  const {type, order, period, intercept} = trendline;
  if (!type) fail(`${path}.type`, `is missing. There are ${list(Object.keys(TRENDS))}`);
  if (order !== undefined && type !== 'polynomial') fail(`${path}.order`, 'is only for the type \'polynomial\'');
  if (period !== undefined && type !== 'movingAverage') fail(`${path}.period`, 'is only for the type \'movingAverage\'');
  if (type === 'movingAverage') {
    const wrong = ['forward', 'backward', 'equation', 'rSquared'].find(name => trendline[name]);
    if (wrong) fail(`${path}.${wrong}`, 'is not for the type \'movingAverage\'');
  }
  if (intercept === undefined) return;
  if (!['linear', 'exponential', 'polynomial'].includes(type)) fail(`${path}.intercept`, `is not for the type '${type}'`);
  if (type === 'exponential' && !(intercept > 0)) fail(`${path}.intercept`, 'must be more than 0 for the type \'exponential\'');
};

const checkErrorBars = ({type, value, plus, minus, direction = 'both'}, path) => {
  if (!type) fail(`${path}.type`, `is missing. There are ${list(Object.keys(ERROR_TYPES))}`);
  const isCustom = type === 'custom';
  const needsValue = !isCustom && type !== 'standardError';
  if (needsValue && value === undefined) fail(`${path}.value`, `is missing. The type '${type}' needs it`);
  if (!needsValue && value !== undefined) fail(`${path}.value`, `is not for the type '${type}'`);
  [['plus', plus], ['minus', minus]].forEach(([name, cells]) => {
    if (!isCustom && cells) fail(`${path}.${name}`, 'is only for the type \'custom\'');
    if (isCustom && !cells && (direction === 'both' || direction === name)) fail(`${path}.${name}`, 'is missing');
  });
};

const checkSeries = (series, type, chart, path) => {
  checkOnly(series, [type], `${path}.`);
  if (series.labels) checkLabels(series.labels, type, chart, `${path}.labels`);
  const {trendline} = series;
  if (trendline) {
    if (isStackedType(type, chart)) fail(`${path}.trendline`, 'is not for series on top of each other');
    checkTrendline(trendline, `${path}.trendline`);
  }
  ['errorBars', 'xErrorBars'].forEach(name => series[name] && checkErrorBars(series[name], `${path}.${name}`));
  const seen = new Set();
  (series.points || []).forEach((own, i) => {
    const place = `${path}.points[${i}]`;
    if (own.index === undefined) fail(place, 'needs an index. The first point is 0');
    if (seen.has(own.index)) fail(`${place}.index`, `is ${own.index}, and another point has it`);
    seen.add(own.index);
    checkOnly(own, [type], `${place}.`);
  });
  if (series.axis === 'secondary' && TYPES[type].isRound) fail(`${path}.axis`, `is not for a chart of the type '${type}'`);
};

// The series of a table are known only when the file is written. So what is about all the series is said
// with `refuse`, that knows which chart it is
const checkMix = (used, refuse) => {
  const types = [...new Set(used.map(({type}) => type))];
  types.forEach(type =>
    types.forEach(other => {
      if (type === other || (TYPES[type].mix || []).includes(other)) return;
      const isOnOwnAxes = [[type, other], [other, type]].some(
        ([one, two]) => (one === 'scatter' && TYPES[two].mix) || (one === 'stock' && two === 'column')
      );
      if (!isOnOwnAxes) refuse(`cannot have the types '${type}' and '${other}' in one chart`);
      const axes = own => new Set(used.filter(one => one.type === own).map(one => one.axis));
      const [mine, others] = [axes(type), axes(other)];
      if ([...mine].some(own => others.has(own))) {
        refuse(`with the types '${type}' and '${other}' need axes of their own: give one of them axis: 'secondary'`);
      }
    })
  );
};

const checkCount = (used, refuse) => {
  if (used.length > 1 && used.every(({type}) => type === 'pie')) {
    refuse('of a chart of the type \'pie\' can only be one. A \'doughnut\' can have more');
  }
  const stock = used.filter(({type}) => type === 'stock');
  if (!stock.length) return;
  if (stock.length !== 3 && stock.length !== 4) {
    const good = 'three (high, low, close) or four (open, high, low, close)';
    refuse(`of the type 'stock' must be ${good}, not ${stock.length}`);
  }
  if (new Set(stock.map(({axis: side}) => side)).size > 1) refuse('of the type \'stock\' must be on the same axis');
};

const checkAll = (used, refuse) => {
  checkMix(used, refuse);
  checkCount(used, refuse);
  if (!used.some(({axis: place}) => place === 'primary')) refuse('needs one that is not on axis: \'secondary\'');
};

const TIME = ['baseTimeUnit', 'majorTimeUnit', 'minorTimeUnit'];

const checkAxis = (options, path, {isValues, isRadar, grouping}) => {
  if (isRadar && options.title) fail(`${path}.title`, 'is not for a chart of the type \'radar\'');
  const {min, max, logBase, dates, labelInterval} = options;
  const time = TIME.filter(name => options[name] !== undefined);
  if (isValues) {
    time.concat(dates === undefined ? [] : 'dates', labelInterval === undefined ? [] : 'labelInterval').forEach(name => fail(`${path}.${name}`, 'is only for an axis of categories'));
    if (logBase !== undefined && grouping === 'percentStacked') fail(`${path}.logBase`, 'does not go with grouping: \'percentStacked\'');
  } else {
    if (logBase !== undefined) fail(`${path}.logBase`, 'is only for an axis of values');
    const needs = ['min', 'max', 'majorUnit', 'minorUnit'].filter(name => options[name] !== undefined).concat(time);
    if (isRadar && (needs.length || dates)) fail(`${path}.${needs[0] || 'dates'}`, 'is not for a chart of the type \'radar\'');
    if (needs.length && dates === undefined) options.dates = true;
    if (needs.length && dates === false) fail(`${path}.${needs[0]}`, 'is only for an axis of values or dates');
  }
  if (logBase !== undefined) {
    [['min', min], ['max', max]].forEach(([name, value]) => {
      if (value !== undefined && !(value > 0)) fail(`${path}.${name}`, 'must be more than 0 with logBase');
    });
  }
  if (min !== undefined && max !== undefined && !(+min < +max)) fail(`${path}.min`, 'must be less than max');
};

const AXES = {xAxis: ['primary', 0], yAxis: ['primary', 1], x2Axis: ['secondary', 0], y2Axis: ['secondary', 1]};

const checkAxes = (options, used) => {
  Object.keys(AXES).forEach(name => {
    if (options[name] === undefined) return;
    const [side, kind] = AXES[name];
    const own = used.filter(({axis: place}) => place === side);
    if (used.every(({type}) => TYPES[type].isRound)) fail(name, `is not for a chart of the type '${used[0].type}'`);
    if (!own.length) fail(name, `needs a series with axis: '${side}'`);
    checkAxis(options[name], name, {
      isValues: kind === 1 || own.every(({type}) => TYPES[type].isXY),
      isRadar: own.every(({type}) => type === 'radar'),
      grouping: options.grouping,
    });
  });
};

// ---------------------------------------------------------------------------------------------
// The series of a range with names in the first row and categories in the first column. With `isBubble`
// the others are in pairs: the values and the sizes

const seriesOfRange = (data, seriesIn, path, isBubble) => {
  const {top, left, bottom, right} = data.area;
  const isRows = seriesIn === 'rows';
  // counted along the names, and then along the values
  const [first, last] = isRows ? [top, bottom] : [left, right];
  const [start, end] = isRows ? [left, right] : [top, bottom];
  if (start === end) {
    fail(path, `needs a ${isRows ? 'column' : 'row'} with the names and at least one more with the values`);
  }
  const cells = (from, to, place) =>
    data.withArea(
      isRows ? {top: place, left: from, bottom: place, right: to} : {top: from, left: place, bottom: to, right: place}
    );
  if (isBubble && (last - first < 2 || (last - first) % 2)) {
    fail(path, `needs a ${isRows ? 'row' : 'column'} with X, and then two for each series: Y and the sizes`);
  }
  // one column has no categories
  const hasCategories = last > first;
  if (last - first > 255) fail(path, 'has more than 255 series');
  const series = [];
  for (let place = first + (hasCategories ? 1 : 0); place <= last; place += isBubble ? 2 : 1) {
    const own = {name: {formula: cells(start, start, place)}, values: cells(start + 1, end, place)};
    if (hasCategories) own.categories = cells(start + 1, end, first);
    if (isBubble) own.sizes = cells(start + 1, end, place + 1);
    series.push(own);
  }
  return series;
};

// What the user says about each series is more than what the range says
const addToSeries = (found, own = [], path = 'series') => {
  if (own.length > found.length) fail(path, `has ${own.length} series, and data only ${found.length}`);
  return found.map((series, i) => ({...series, ...own[i]}));
};

// ---------------------------------------------------------------------------------------------

const typeOf = (series, options) => series.type || options.type;
const usedBy = options =>
  (options.series || []).map(series => ({type: typeOf(series, options), axis: series.axis || 'primary'}));

const normalize = (value, context) => {
  const options = object(CHART)(value, '', context);
  if (!options.type) fail('type', `is missing. There are ${list(Object.keys(TYPES))}`);
  const {data} = options;
  if (data && data.column !== undefined) fail('data', `must be a range or a table, like '${data.table}'`);
  if (options.seriesIn && !data) fail('seriesIn', 'needs data');
  if (data) {
    (options.series || []).forEach(({values}, i) => {
      if (values) fail(`series[${i}].values`, 'does not go with data. Leave out one of them');
    });
  }
  if (data && data.table) {
    if (options.seriesIn) fail('seriesIn', 'is not for a table');
  } else if (data && data.area) {
    options.series = addToSeries(seriesOfRange(data, options.seriesIn, 'data', options.type === 'bubble'), options.series);
    delete options.data;
    delete options.seriesIn;
  }
  if (!options.data && !(options.series && options.series.length)) fail('series', 'or data is missing');
  if (options.series && options.series.length > 255) fail('series', 'cannot be more than 255');
  if (!options.data) {
    options.series.forEach((series, i) => {
      if (!series.values) fail(`series[${i}].values`, 'is missing');
      if (TYPES[typeOf(series, options)].isXY && !series.categories) {
        fail(`series[${i}].categories`, 'is missing. They are the values of X');
      }
      if (typeOf(series, options) === 'bubble' && !series.sizes) fail(`series[${i}].sizes`, 'is missing');
    });
  }
  const used = usedBy(options);
  const refuse = problem => fail('series', problem);
  if (options.data) checkMix(used, refuse);
  else checkAll(used, refuse);
  // the series of a table that the user says nothing about
  if (options.data) used.push({type: options.type, axis: 'primary'});
  used.forEach(({type}, i) => {
    if (options.series && options.series[i]) checkSeries(options.series[i], type, options, `series[${i}]`);
  });
  const types = [...new Set(used.map(({type}) => type))];
  const {grouping, ...others} = options;
  checkOnly(others, types, '');
  checkOnly({grouping}, [options.type], '');
  if (options.labels) types.forEach(type => checkLabels(options.labels, type, options, 'labels'));
  checkAxes(options, used);
  return options;
};

// The options with something else in the place of each reference
const mapReferences = (value, change) => {
  if (value instanceof lazy.ChartReference) return change(value);
  if (Array.isArray(value)) return value.map(item => mapReferences(item, change));
  if (!isObject(value)) return isDate(value) ? new Date(value.getTime()) : value;
  const result = {};
  Object.keys(value).forEach(name => {
    result[name] = mapReferences(value[name], change);
  });
  return result;
};

module.exports = {
  OPTIONS,
  TYPES,
  LEGEND_PLACES,
  LABEL_PLACES,
  DASHES,
  TICKS,
  TICK_LABELS,
  TIME_UNITS,
  EMPTY_CELLS,
  CROSSES,
  SYMBOLS,
  RADAR_STYLES,
  TRENDS,
  ERROR_TYPES,
  fail,
  normalize,
  mapReferences,
  typeOf,
  isStackedType,
  usedBy,
  checkAll,
  chartsheetOptions,
  seriesOfRange,
  addToSeries,
};
