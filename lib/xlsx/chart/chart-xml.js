// A chart of `addChart` as the part of the file that has it. The order of the elements is that of the
// schema, for Excel does not open a file with another one.
//
// What a new chart looks like is as in Excel. XlsxWriter of John McNamara was a help to know what Excel
// takes, and there is no code of it here.
const Names = require('../../doc/chart-options');
const Looks = require('./looks');
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
  Xml: () => require('./xml'),
});

const {TYPES, typeOf, isStackedType} = Names;
const {TEXT, GRID, WHITE, autoColor, fillXml, lineXml, shapeXml, fontXml, bodyXml, textXml} = Looks;

// what is in front of what, as Excel draws it
const ORDER = ['area', 'column', 'bar', 'pie', 'doughnut', 'radar', 'line', 'stock', 'scatter', 'bubble'];
// The slices of a pie that get a color in the file. More than these are not to be seen
const MAX_SLICES = 256;
const SIDES = ['primary', 'secondary'];

const THIN = 0.75;
const LINE = 2.25;
const DOT = 1.5;
// one can see the bubbles behind a bubble
const BUBBLE = 0.75;

const isError = value => typeof value === 'object' && value !== null;

const wordsOf = value => {
  if (isError(value)) return value.error;
  return typeof value === 'boolean' ? String(value).toUpperCase() : String(value);
};
// a text in the values of a chart is 0 for Excel
const numberOf = value => {
  if (isError(value)) return value.error;
  return typeof value === 'number' ? value : Number(value === true);
};

class ChartXml {
  // `options` are those of `normalize`, with {formula, cells, text} in the place of each reference: `cells`
  // are CellValues, or undefined if nobody knows them. See parts.js
  constructor(options, {date1904}) {
    this.options = options;
    this.date1904 = date1904;
    this.font = {size: 9, color: TEXT, ...options.font};
    this.series = options.series.map((series, index) => ({
      ...series,
      index,
      type: typeOf(series, options),
      axis: series.axis || 'primary',
    }));
    this.groups = this._makeGroups();
    this.isRound = this.series.every(({type}) => TYPES[type].isRound);
    this._setUsual();
  }

  // what a type has and the user did not say
  _setUsual() {
    this.groups.forEach(({type, series}) => {
      if (type === 'radar') series.forEach(own => (own.isFilled = this.options.radarStyle === 'filled'));
      if (type !== 'stock') return;
      // only the lines between the prices are to be seen, and a mark where the last one is
      series.forEach((own, i) => {
        if (own.line === undefined) own.line = false;
        if (own.marker !== undefined) return;
        own.marker = series.length === 3 && i === 2 && {symbol: 'dot', size: 6, color: own.color || TEXT};
      });
    });
  }

  // true if a series is drawn with a line, and not with an area
  _isLine({type, isFilled}) {
    return !!TYPES[type].lines && !isFilled;
  }

  _makeGroups() {
    const groups = [];
    this.series.forEach(series => {
      const {type, axis} = series;
      let group = groups.find(own => own.type === type && own.axis === axis);
      if (!group) {
        const isStacked = isStackedType(type, this.options);
        group = {type, axis, isStacked, isPercent: isStacked && this.options.grouping === 'percentStacked', series: []};
        groups.push(group);
      }
      group.series.push(series);
    });
    const rank = ({type, axis}) => (axis === 'primary' ? 0 : ORDER.length) + ORDER.indexOf(type);
    return groups.sort((a, b) => rank(a) - rank(b));
  }

  get xml() {
    const {options, font} = this;
    const {emptyCells = 'gap', fill, border, plotFill, showHiddenCells} = options;
    const title = this._title();
    return lazy.Xml.chartSpace(
      lazy.Xml.val('date1904', this.date1904 ? 1 : undefined),
      lazy.Xml.flag('roundedCorners', false),
      lazy.Xml.c(
        'chart',
        title,
        lazy.Xml.flag('autoTitleDeleted', !title),
        lazy.Xml.c(
          'plotArea',
          lazy.Xml.c('layout'),
          this.groups.map(group => this._group(group)),
          this.isRound ? '' : SIDES.map(side => this._axes(side)),
          shapeXml(fillXml(plotFill), lineXml(false))
        ),
        this._legend(),
        lazy.Xml.flag('plotVisOnly', !showHiddenCells),
        lazy.Xml.val('dispBlanksAs', Names.EMPTY_CELLS[emptyCells])
      ),
      shapeXml(fill === undefined ? fillXml(WHITE) : fillXml(fill), lineXml(border, {color: GRID, width: THIN})),
      textXml(font)
    );
  }

  // --- texts

  // {text}, {richText} or {formula}, that is {formula, cells} here
  _words(words, font, rotation) {
    if (words.formula) return lazy.Xml.c('tx', this._strings(words.formula));
    const parts = words.richText || [{text: words.text}];
    // a line of its own after each break
    const lines = [[]];
    parts.forEach(({text, font: own}) =>
      text.split(/\r\n|[\r\n]/).forEach((line, i) => {
        if (i) lines.push([]);
        const look = fontXml({...font, ...own}, 'a:rPr', {lang: 'en-US'});
        if (line) lines[lines.length - 1].push(lazy.Xml.element('a:r', {}, look, `<a:t>${lazy.utils.xmlEncode(line)}</a:t>`));
      })
    );
    return lazy.Xml.c(
      'tx',
      lazy.Xml.c(
        'rich',
        bodyXml(rotation),
        lazy.Xml.element('a:lstStyle'),
        lines.map(line => lazy.Xml.element('a:p', {}, lazy.Xml.element('a:pPr', {}, fontXml(font)), line))
      )
    );
  }

  _titleXml(title, usual, rotation) {
    const words = typeof title === 'string' ? {text: title} : title;
    const font = {...usual, ...words.font};
    return lazy.Xml.c(
      'title',
      this._words(words, font, rotation),
      lazy.Xml.flag('overlay', words.overlay),
      words.formula && textXml(font, rotation)
    );
  }

  _title() {
    const {title, font} = this.options;
    if (title === false) return '';
    // the name of the only series, as in Excel
    const own = title === undefined && this.series.length === 1 ? this.series[0].name : title;
    if (own === undefined || own === '') return '';
    return this._titleXml(own, {...this.font, size: Math.max(14, (font && font.size) || 0)});
  }

  get _needsLegend() {
    // the prices of a stock chart have no colors
    return this.isRound || this.series.filter(({type}) => type !== 'stock').length > 1;
  }

  _legend() {
    const {legend} = this.options;
    const isUsual = legend === undefined || legend === true;
    if (legend === false || (legend === undefined && !this._needsLegend)) return '';
    const {position = 'bottom', overlay, font} = isUsual ? {} : legend;
    return lazy.Xml.c(
      'legend',
      lazy.Xml.val('legendPos', Names.LEGEND_PLACES[position]),
      lazy.Xml.flag('overlay', overlay),
      font && textXml({...this.font, ...font})
    );
  }

  // --- the cells

  _strings({formula, cells}) {
    const points = [];
    if (cells) cells.each((value, idx) => points.push(lazy.Xml.element('c:pt', {idx}, lazy.Xml.textOf('v', wordsOf(value)))), true);
    return lazy.Xml.c('strRef', lazy.Xml.textOf('f', formula), cells && lazy.Xml.c('strCache', lazy.Xml.val('ptCount', cells.count), points));
  }

  _numbers({formula, cells}) {
    const points = [];
    if (cells) cells.each((value, idx) => points.push(lazy.Xml.element('c:pt', {idx}, lazy.Xml.textOf('v', numberOf(value)))));
    return lazy.Xml.c(
      'numRef',
      lazy.Xml.textOf('f', formula),
      cells && lazy.Xml.c('numCache', lazy.Xml.textOf('formatCode', cells.formatCode || 'General'), lazy.Xml.val('ptCount', cells.count), points)
    );
  }

  _categories(tag, reference) {
    if (!reference) return '';
    const {cells} = reference;
    const isNumbers = cells ? cells.formatCode !== undefined && !cells.isText : tag === 'xVal';
    return lazy.Xml.c(tag, isNumbers ? this._numbers(reference) : this._strings(reference));
  }

  // --- the series

  _name({name}) {
    if (name === undefined) return '';
    return lazy.Xml.c('tx', name.formula ? this._strings(name.formula) : lazy.Xml.textOf('v', this._plain(name)));
  }

  _plain(name) {
    if (typeof name === 'string') return name;
    return name.text === undefined ? name.richText.map(({text}) => text).join('') : name.text;
  }

  _colorOf({color, index, type}) {
    return color || autoColor(index, type === 'bubble' ? BUBBLE : undefined);
  }

  // the line of a series that is drawn with one, or the border of one that is not
  _shape(series, own = series) {
    const color = own.color || this._colorOf(series);
    if (this._isLine(series)) {
      let {line} = own;
      // only the points
      if (line === undefined && series.type === 'scatter') line = series.smooth ? {} : false;
      return shapeXml(lineXml(line, {color, width: series.type === 'scatter' ? DOT : LINE, isRound: true}));
    }
    const border = own.line || (own.line === undefined && this.isRound ? {color: WHITE, width: DOT} : false);
    return shapeXml(fillXml(color), lineXml(border, {color: border && own.line ? color : WHITE, width: THIN}));
  }

  _marker(series, own = series) {
    if (!this._isLine(series)) return '';
    let {marker} = own;
    // points without a line are to be seen
    if (marker === undefined) {
      const {type, smooth, line} = series;
      marker = (type === 'scatter' && !smooth && !line) || (type === 'radar' && this.options.radarStyle === 'marker');
    }
    if (!marker || marker.symbol === 'none') return lazy.Xml.c('marker', lazy.Xml.val('symbol', 'none'));
    const {symbol = 'circle', size = 5, color = own.color || this._colorOf(series), line} = marker;
    return lazy.Xml.c(
      'marker',
      lazy.Xml.val('symbol', symbol),
      lazy.Xml.val('size', size),
      shapeXml(fillXml(color), lineXml(line, {color, width: THIN}))
    );
  }

  _points(series) {
    const points = new Map((series.points || []).map(point => [point.index, point]));
    if (this.isRound) {
      const {cells} = series.values;
      const count = Math.min(cells ? cells.count : 0, MAX_SLICES);
      for (let index = 0; index < count; index++) if (!points.has(index)) points.set(index, {index});
    }
    const {type} = series;
    return Array.from(points.values())
      .sort((a, b) => a.index - b.index)
      .map(point => {
        const own = {...point};
        if (this.isRound) {
          own.color = point.color || series.color || autoColor(point.index);
          if (own.line === undefined) own.line = series.line;
        } else {
          ['color', 'line', 'marker'].forEach(name => {
            if (own[name] === undefined) own[name] = series[name];
          });
        }
        return lazy.Xml.c(
          'dPt',
          lazy.Xml.val('idx', point.index),
          TYPES[type].isSolid && lazy.Xml.flag('invertIfNegative', false),
          this._marker(series, own),
          type === 'bubble' && lazy.Xml.flag('bubble3D', false),
          lazy.Xml.val('explosion', point.explosion),
          this._shape(series, own)
        );
      });
  }

  _labels(series, isStacked) {
    const labels = series.labels === undefined ? this.options.labels : series.labels;
    if (!labels) return '';
    const own = labels === true ? {} : labels;
    const {category, series: name, percent, size, legendKey, separator, numFmt, font, fill, border} = own;
    const {labels: places, usualLabel} = TYPES[series.type];
    const isOnTop = isStacked && usualLabel === 'outsideEnd';
    const position = own.position || (isOnTop ? 'center' : usualLabel);
    const value = own.value === undefined ? !(category || name || percent || size) : own.value;
    const hasShape = fill || border !== undefined;
    return lazy.Xml.c(
      'dLbls',
      numFmt !== undefined && lazy.Xml.element('c:numFmt', {formatCode: numFmt, sourceLinked: 0}),
      hasShape && shapeXml(fillXml(fill), lineXml(border || false, {color: GRID, width: THIN})),
      font && textXml({...this.font, ...font}),
      places.length > 0 && lazy.Xml.val('dLblPos', Names.LABEL_PLACES[position]),
      lazy.Xml.flag('showLegendKey', legendKey),
      lazy.Xml.flag('showVal', value),
      lazy.Xml.flag('showCatName', category),
      lazy.Xml.flag('showSerName', name),
      lazy.Xml.flag('showPercent', percent),
      lazy.Xml.flag('showBubbleSize', size),
      separator !== undefined && lazy.Xml.textOf('separator', separator),
      series.type === 'pie' && lazy.Xml.flag('showLeaderLines', true)
    );
  }

  // --- what is calculated of a series

  _trendline(series) {
    const {trendline} = series;
    if (!trendline) return '';
    const {type, name, order = 2, period = 2, forward, backward, intercept, rSquared, equation, line} = trendline;
    const color = series.color || autoColor(series.index);
    return lazy.Xml.c(
      'trendline',
      name !== undefined && lazy.Xml.textOf('name', name),
      shapeXml('', lineXml(line, {color, width: DOT, dash: 'roundDot', isRound: true})),
      lazy.Xml.val('trendlineType', Names.TRENDS[type]),
      type === 'polynomial' && lazy.Xml.val('order', order),
      type === 'movingAverage' && lazy.Xml.val('period', period),
      lazy.Xml.val('forward', forward),
      lazy.Xml.val('backward', backward),
      lazy.Xml.val('intercept', intercept),
      lazy.Xml.flag('dispRSqr', rSquared),
      lazy.Xml.flag('dispEq', equation)
    );
  }

  // `side` is 'y', or 'x' for those that lie on their side
  _errorBars({type: own}, bars, side) {
    if (!bars) return '';
    const {type, value, plus, minus, direction = 'both', endCap, line} = bars;
    // a custom one has both, and what is not to be seen is zero
    const cells = (name, reference) =>
      lazy.Xml.c(name, reference ? this._numbers(reference) : lazy.Xml.c('numLit', lazy.Xml.val('ptCount', 1), lazy.Xml.element('c:pt', {idx: 0}, lazy.Xml.textOf('v', 0))));
    return lazy.Xml.c(
      'errBars',
      own !== 'column' && own !== 'bar' && lazy.Xml.val('errDir', side),
      lazy.Xml.val('errBarType', direction),
      lazy.Xml.val('errValType', Names.ERROR_TYPES[type]),
      lazy.Xml.flag('noEndCap', endCap === false),
      type === 'custom' && [cells('plus', plus), cells('minus', minus)],
      lazy.Xml.val('val', value),
      shapeXml('', lineXml(line, {color: TEXT, width: THIN}))
    );
  }

  _series(series, group) {
    const {type, index, explosion, categories, values, sizes, smooth} = series;
    const {isXY, isRound} = TYPES[type];
    return lazy.Xml.c(
      'ser',
      lazy.Xml.val('idx', index),
      lazy.Xml.val('order', index),
      this._name(series),
      !isRound && this._shape(series),
      TYPES[type].isSolid && lazy.Xml.flag('invertIfNegative', false),
      this._marker(series),
      lazy.Xml.val('explosion', explosion),
      this._points(series),
      this._labels(series, group.isStacked),
      this._trendline(series),
      this._errorBars(series, series.xErrorBars, 'x'),
      this._errorBars(series, series.errorBars, 'y'),
      this._categories(isXY ? 'xVal' : 'cat', categories),
      lazy.Xml.c(isXY ? 'yVal' : 'val', this._numbers(values)),
      sizes && [lazy.Xml.c('bubbleSize', this._numbers(sizes)), lazy.Xml.flag('bubble3D', false)],
      TYPES[type].smooth && lazy.Xml.flag('smooth', smooth)
    );
  }

  // --- the groups: all the series of one type on the same axes

  _group(group) {
    const {type, axis, isStacked, isPercent} = group;
    const {options} = this;
    const series = group.series.map(own => this._series(own, group));
    const axes = [0, 1].map(kind => lazy.Xml.val('axId', this._axisId(axis, kind)));
    let grouping = 'standard';
    if (isStacked) grouping = isPercent ? 'percentStacked' : 'stacked';
    switch (type) {
      case 'column':
      case 'bar': {
        const {gapWidth = isStacked ? 100 : 150, overlap = isStacked ? 100 : -10} = options;
        return lazy.Xml.c(
          'barChart',
          lazy.Xml.val('barDir', type === 'bar' ? 'bar' : 'col'),
          lazy.Xml.val('grouping', isStacked ? grouping : 'clustered'),
          lazy.Xml.flag('varyColors', false),
          series,
          lazy.Xml.val('gapWidth', gapWidth),
          lazy.Xml.val('overlap', overlap),
          axes
        );
      }
      case 'line':
        return lazy.Xml.c('lineChart', lazy.Xml.val('grouping', grouping), lazy.Xml.flag('varyColors', false), series, lazy.Xml.flag('marker', true), axes);
      case 'area':
        return lazy.Xml.c('areaChart', lazy.Xml.val('grouping', grouping), lazy.Xml.flag('varyColors', false), series, axes);
      case 'scatter':
        return lazy.Xml.c('scatterChart', lazy.Xml.val('scatterStyle', 'lineMarker'), lazy.Xml.flag('varyColors', false), series, axes);
      case 'bubble': {
        const {bubbleScale = 100} = options;
        return lazy.Xml.c(
          'bubbleChart',
          lazy.Xml.flag('varyColors', false),
          series,
          lazy.Xml.val('bubbleScale', bubbleScale),
          lazy.Xml.flag('showNegBubbles', false),
          axes
        );
      }
      case 'radar':
        return lazy.Xml.c(
          'radarChart',
          lazy.Xml.val('radarStyle', Names.RADAR_STYLES[options.radarStyle || 'standard']),
          lazy.Xml.flag('varyColors', false),
          series,
          axes
        );
      case 'stock': {
        const line = shapeXml('', lineXml(undefined, {color: TEXT, width: THIN}));
        const bars = (name, color) =>
          lazy.Xml.c(name, shapeXml(fillXml(color), lineXml(undefined, {color: TEXT, width: THIN})));
        return lazy.Xml.c(
          'stockChart',
          series,
          lazy.Xml.c('hiLowLines', line),
          series.length === 4 && lazy.Xml.c('upDownBars', lazy.Xml.val('gapWidth', 150), bars('upBars', WHITE), bars('downBars', TEXT)),
          axes
        );
      }
      default:
        return lazy.Xml.c(
          `${type}Chart`,
          lazy.Xml.flag('varyColors', true),
          series,
          lazy.Xml.val('firstSliceAng', options.firstSliceAngle || 0),
          type === 'doughnut' && lazy.Xml.val('holeSize', options.holeSize || 60)
        );
    }
  }

  // --- the axes

  _axisId(side, kind) {
    return (side === 'primary' ? 50000001 : 50000011) + kind;
  }

  _axes(side) {
    const groups = this.groups.filter(({axis}) => axis === side);
    if (!groups.length) return '';
    const isSecond = side === 'secondary';
    const [x, y] = isSecond ? ['x2Axis', 'y2Axis'] : ['xAxis', 'yAxis'];
    const isXY = groups.every(({type}) => TYPES[type].isXY);
    const isAcross = groups.some(({type}) => type === 'bar');
    const isRadar = groups.every(({type}) => type === 'radar');
    const about = {side, isSecond, isXY, isAcross, isRadar, groups};
    return [this._xAxis(this.options[x], about), this._yAxis(this.options[y] || {}, about)];
  }

  _xAxis(given, about) {
    const {side, isSecond, isXY, isAcross, isRadar, groups} = about;
    // the second one is there only for those who ask for it
    const axis = {hidden: isSecond && !given, crosses: isSecond && given ? 'max' : 'auto', ...given};
    const {cells} = (groups[0].series.find(({categories}) => categories) || {}).categories || {};
    const base = this._axis(axis, {
      id: this._axisId(side, 0),
      other: this._axisId(side, 1),
      place: isAcross ? ['l', 'r'] : ['b', 't'],
      isVertical: isAcross,
      isSecond: isSecond && !axis.hidden,
      cells,
      gridlines: (isXY || isRadar) && !isSecond,
      hasLine: true,
    });
    if (isXY) return lazy.Xml.c('valAx', base, lazy.Xml.val('crossBetween', 'midCat'), this._units(axis));
    const {dates, baseTimeUnit, majorUnit, minorUnit, majorTimeUnit = 'days', minorTimeUnit = 'days', labelInterval} = axis;
    const isDates = dates === undefined ? !isRadar && !!cells && cells.isDates && !cells.isText : dates;
    if (isDates) {
      return lazy.Xml.c(
        'dateAx',
        base,
        lazy.Xml.flag('auto', dates === undefined),
        lazy.Xml.val('lblOffset', 100),
        lazy.Xml.val('baseTimeUnit', baseTimeUnit),
        majorUnit !== undefined && [lazy.Xml.val('majorUnit', majorUnit), lazy.Xml.val('majorTimeUnit', majorTimeUnit)],
        minorUnit !== undefined && [lazy.Xml.val('minorUnit', minorUnit), lazy.Xml.val('minorTimeUnit', minorTimeUnit)]
      );
    }
    return lazy.Xml.c(
      'catAx',
      base,
      lazy.Xml.flag('auto', dates === undefined),
      lazy.Xml.val('lblAlgn', 'ctr'),
      lazy.Xml.val('lblOffset', 100),
      lazy.Xml.val('tickLblSkip', labelInterval),
      lazy.Xml.flag('noMultiLvlLbl', false)
    );
  }

  _yAxis(given, {side, isSecond, isXY, isAcross, isRadar, groups}) {
    const axis = {crosses: isSecond ? 'max' : 'auto', ...given};
    const isPercent = groups.some(own => own.isPercent);
    const {cells} = groups[0].series[0].values;
    const base = this._axis(axis, {
      id: this._axisId(side, 1),
      other: this._axisId(side, 0),
      place: isAcross ? ['b', 't'] : ['l', 'r'],
      isVertical: !isAcross,
      isSecond,
      cells: isPercent ? {formatCode: '0%'} : cells,
      gridlines: !isSecond,
      hasLine: isXY || isRadar,
    });
    // an area begins on the axis, and a column needs room on both sides
    const isAtEdge = isXY || groups.every(({type}) => type === 'area');
    return lazy.Xml.c('valAx', base, lazy.Xml.val('crossBetween', isAtEdge ? 'midCat' : 'between'), this._units(axis));
  }

  _units({majorUnit, minorUnit}) {
    return [lazy.Xml.val('majorUnit', majorUnit), lazy.Xml.val('minorUnit', minorUnit)];
  }

  // The elements that all axes have
  _axis(axis, {id, other, place, isVertical, isSecond, cells, gridlines, hasLine}) {
    const {min, max, logBase, reverse, hidden, title, numFmt, line, font, textRotation, crosses} = axis;
    const {majorTicks = 'none', minorTicks = 'none', tickLabels = 'nextTo'} = axis;
    const limit = value =>
      value instanceof Date ? lazy.utils.dateToExcel(value, this.date1904, cells && cells.formatCode) : value;
    const lines = (tag, own, isUsual) => {
      const is = own === undefined ? isUsual : own;
      if (!is) return '';
      return lazy.Xml.c(tag, shapeXml(lineXml(is === true ? {} : is, {color: GRID, width: THIN})));
    };
    const format = {formatCode: (cells && cells.formatCode) || 'General', sourceLinked: 1};
    return [
      lazy.Xml.val('axId', id),
      lazy.Xml.c(
        'scaling',
        lazy.Xml.val('logBase', logBase),
        lazy.Xml.val('orientation', reverse ? 'maxMin' : 'minMax'),
        lazy.Xml.val('max', limit(max)),
        lazy.Xml.val('min', limit(min))
      ),
      lazy.Xml.flag('delete', hidden),
      lazy.Xml.val('axPos', place[Number(isSecond)]),
      lines('majorGridlines', axis.gridlines, gridlines),
      lines('minorGridlines', axis.minorGridlines, false),
      title && this._titleXml(title, {...this.font, size: Math.max(10, this.font.size)}, isVertical ? 90 : undefined),
      lazy.Xml.element('c:numFmt', numFmt === undefined ? format : {formatCode: numFmt, sourceLinked: 0}),
      lazy.Xml.val('majorTickMark', Names.TICKS[majorTicks]),
      lazy.Xml.val('minorTickMark', Names.TICKS[minorTicks]),
      lazy.Xml.val('tickLblPos', Names.TICK_LABELS[tickLabels]),
      shapeXml(lineXml(line === undefined && !hasLine ? false : line, {color: GRID, width: THIN})),
      (font || textRotation !== undefined) && textXml({...this.font, ...font}, textRotation),
      lazy.Xml.val('crossAx', other),
      typeof crosses === 'number' ? lazy.Xml.val('crossesAt', crosses) : lazy.Xml.val('crosses', Names.CROSSES[crosses]),
    ];
  }
}

module.exports = {ChartXml};
