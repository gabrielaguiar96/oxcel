// The lines of a shape that the user drew in an .xls, as those of an .xlsx
/* eslint-disable no-bitwise, no-mixed-operators */
const {clamp} = require('./chart-looks');
const {element} = require('./xml');

const ONE = 65536;
const TURN = 21600000;

const POINTS = {move: 'a:moveTo', line: 'a:lnTo', curve: 'a:cubicBezTo', square: 'a:quadBezTo'};
// a point may have the number of a formula and not a place, and there are 128 of them
const FORMULA = -0x80000000;
const MAX_FORMULAS = 128;
const DEGREE = Math.PI / 180;
// a pixel in EMU
const PIXEL = 9525;

// What the formulas of a shape are, one after another. MS-ODRAW 2.2.58
const CALCULATE = [
  (a, b, c) => a + b - c,
  (a, b, c) => (c ? (a * b) / c : 0),
  (a, b) => (a + b) / 2,
  a => Math.abs(a),
  (a, b) => Math.min(a, b),
  (a, b) => Math.max(a, b),
  (a, b, c) => (a > 0 ? b : c),
  (a, b, c) => Math.hypot(a, b, c),
  (a, b) => (Math.atan2(b, a) / DEGREE) * ONE,
  (a, b) => a * Math.sin((b / ONE) * DEGREE),
  (a, b) => a * Math.cos((b / ONE) * DEGREE),
  (a, b, c) => a * Math.cos(Math.atan2(c, b)),
  (a, b, c) => a * Math.sin(Math.atan2(c, b)),
  a => Math.sqrt(Math.max(a, 0)),
  (a, b, c) => a + (b + c) * ONE,
  (a, b, c) => (b ? c * Math.sqrt(Math.max(1 - (a / b) ** 2, 0)) : 0),
  (a, b) => a * Math.tan((b / ONE) * DEGREE),
];

// how far the points of a curve are from its ends to look like a part of a circle
const ROUND = 0.5522847498;

// The lines of a shape that the user drew, from its points and how they are joined. MS-ODRAW 2.3.6
class Path {
  // `box` is the size of the shape in EMU
  constructor(props, {cx, cy}) {
    this.left = this._number(props, 320, 0);
    this.top = this._number(props, 321, 0);
    this.width = this._number(props, 322, 21600) - this.left;
    this.height = this._number(props, 323, 21600) - this.top;
    this.points = Array.isArray(props.get(325)) ? props.get(325) : [];
    this.next = 0;
    this.last = [0, 0];
    this.paths = [];
    this.isLost = false;
    this.results = this._calculate(props, cx, cy);
    const parts = props.get(326);
    if (Array.isArray(parts) && parts.length) this._read(parts);
    else this._readSimple(this._number(props, 324, 1));
    this._end();
  }

  _number(props, id, usual) {
    const value = props.get(id);
    return typeof value === 'number' ? value : usual;
  }

  // the results of the formulas. Each one may use those before it
  _calculate(props, cx, cy) {
    const formulas = Array.isArray(props.get(342)) ? props.get(342) : [];
    const results = [];
    const known = {
      0x140: this.left + this.width / 2,
      0x141: this.top + this.height / 2,
      0x142: this.width,
      0x143: this.height,
      0x153: this._number(props, 0x153, 0),
      0x154: this._number(props, 0x154, 0),
      0x1fc: 1,
      0x4f7: this._number(props, 459, PIXEL) / PIXEL,
      0x4f8: cx / PIXEL,
      0x4f9: cy / PIXEL,
      0x4fc: cx,
      0x4fd: cy,
      0x4fe: cx / 2,
      0x4ff: cy / 2,
    };
    const valueOf = number => {
      const id = number & 0xffff;
      if (id >= 0x147 && id < 0x151) return this._number(props, id, 0);
      return id >= 0x400 && id < 0x400 + MAX_FORMULAS ? results[id - 0x400] : known[id];
    };
    for (let i = 0; i + 4 <= Math.min(formulas.length, MAX_FORMULAS * 4); i += 4) {
      const [how, ...parts] = formulas.slice(i, i + 4);
      const values = parts.map((part, k) => (how & (0x2000 << k) ? valueOf(part) : part & 0xffff));
      const calculate = CALCULATE[how & 0x1fff];
      const result = calculate && !values.includes(undefined) ? calculate(...values) : undefined;
      results.push(Number.isFinite(result) ? result : undefined);
    }
    return results;
  }

  _place(value) {
    if (value >= FORMULA + MAX_FORMULAS) return value;
    const result = this.results[value - FORMULA];
    if (result === undefined) this.isLost = true;
    return result || 0;
  }

  _start() {
    if (!this.path) {
      this.path = {list: [], hasFill: true, hasLine: true};
      this.paths.push(this.path);
    }
    return this.path;
  }

  _end() {
    this.path = undefined;
  }

  // The next point, or undefined if there are no more
  _take() {
    if (this.next + 2 > this.points.length) {
      this.isLost = true;
      return undefined;
    }
    const [x, y] = this.points.slice(this.next, this.next + 2);
    this.next += 2;
    return [this._place(x) - this.left, this._place(y) - this.top];
  }

  _add(kind, ...points) {
    if (points.includes(undefined)) return;
    const {list} = this._start();
    // a path starts with a place
    if (!list.length && kind !== 'move') list.push(this._xml('move', [this.last]));
    list.push(this._xml(kind, points));
    this.last = points[points.length - 1];
  }

  _xml(kind, points) {
    return element(POINTS[kind], {}, points.map(([x, y]) => element('a:pt', {x: Math.round(x), y: Math.round(y)})));
  }

  _close() {
    const {list} = this._start();
    if (list.length) list.push(element('a:close'));
  }

  _readSimple(kind) {
    const isCurve = kind === 2 || kind === 3;
    this._add('move', this._take());
    while (this.next + (isCurve ? 6 : 2) <= this.points.length) {
      if (isCurve) this._add('curve', this._take(), this._take(), this._take());
      else this._add('line', this._take());
    }
    if (kind === 1 || kind === 3) this._close();
  }

  _read(parts) {
    for (const part of parts) {
      const count = part & 0x1fff;
      const kind = (part >> 13) & 7;
      const left = (this.points.length - this.next) >> 1;
      if (kind === 0) for (let i = 0; i < Math.min(count, left); i++) this._add('line', this._take());
      else if (kind === 1) {
        for (let i = 0; i < Math.min(count, left); i++) this._add('curve', this._take(), this._take(), this._take());
      } else if (kind === 2) this._add('move', this._take());
      else if (kind === 3) this._close();
      else if (kind === 4) this._end();
      else if (kind === 5) this._escape((part >> 8) & 31, Math.min(part & 255, left));
      else this.isLost = true;
    }
  }

  _escape(code, count) {
    if (code === 1 || code === 2) for (let i = 0; i + 3 <= count; i += 3) this._angles(code === 1);
    else if (code >= 3 && code <= 6) for (let i = 0; i + 4 <= count; i += 4) this._arc(code % 2 === 1, code > 4);
    else if (code === 7 || code === 8) this._quadrants(count, code === 7);
    else if (code === 9) this._squares(count);
    else if (code === 10) this._start().hasFill = false;
    else if (code === 11) this._start().hasLine = false;
    // from 12 to 21 they are for who changes the shape, and the others are colors
    else if (code === 0 || code > 21) this.isLost = true;
  }

  // A part of the edge of an ellipse. The angles are those that one sees
  _curve([x, y], width, height, start, sweep, isJoined) {
    const wide = Math.abs(width);
    const high = Math.abs(height);
    const far = Math.hypot(Math.cos(start) * high, Math.sin(start) * wide) || 1;
    const reach = (wide * high) / far;
    this._add(isJoined ? 'line' : 'move', [x + Math.cos(start) * reach, y + Math.sin(start) * reach]);
    const angle = value => Math.round((value * TURN) / 2 / Math.PI);
    const {list} = this._start();
    list.push(
      element('a:arcTo', {
        wR: Math.round(wide),
        hR: Math.round(high),
        stAng: ((angle(start) % TURN) + TURN) % TURN,
        swAng: clamp(angle(sweep), -TURN, TURN),
      })
    );
  }

  // the middle, the size, and where it starts and how far it goes
  _angles(isJoined) {
    const [middle, size, angles] = [this._take(), this._take(), this._take()];
    if (!angles) return;
    const [start, sweep] = [angles[0] + this.left, angles[1] + this.top].map(value => (-value / ONE / 180) * Math.PI);
    // which way they go is not clear, and only a whole ellipse is the same both ways
    if (Math.abs(sweep) < 2 * Math.PI) this.isLost = true;
    this._curve(middle, size[0] + this.left, size[1] + this.top, start, sweep, isJoined);
  }

  // the box of the whole ellipse, and the points where it starts and ends
  _arc(isJoined, isClockwise) {
    const [one, two, from, to] = [this._take(), this._take(), this._take(), this._take()];
    if (!to) return;
    const middle = [(one[0] + two[0]) / 2, (one[1] + two[1]) / 2];
    const angle = ([x, y]) => Math.atan2(y - middle[1], x - middle[0]);
    const start = angle(from);
    let sweep = angle(to) - start;
    if (isClockwise && sweep <= 0) sweep += 2 * Math.PI;
    if (!isClockwise && sweep >= 0) sweep -= 2 * Math.PI;
    this._curve(middle, (two[0] - one[0]) / 2, (two[1] - one[1]) / 2, start, sweep, isJoined);
    this.last = to;
  }

  // A quarter of an ellipse to each point: one starts along x, and the next along y
  _quadrants(count, isFlat) {
    for (let i = 0; i < count; i++) {
      const [x, y] = this.last;
      const to = this._take();
      if (!to) return;
      const near = (from, end) => from + (end - from) * ROUND;
      const far = (from, end) => end - (end - from) * ROUND;
      if (isFlat === (i % 2 === 0)) this._add('curve', [near(x, to[0]), y], [to[0], far(y, to[1])], to);
      else this._add('curve', [x, near(y, to[1])], [far(x, to[0]), to[1]], to);
    }
  }

  // The points pull the line, and it goes through the middle between two of them
  _squares(count) {
    const points = Array.from({length: count}, () => this._take()).filter(Boolean);
    for (let i = 0; i + 1 < points.length; i++) {
      const [a, b] = [points[i], points[i + 1]];
      const end = i + 2 === points.length ? b : [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
      this._add('square', a, end);
    }
  }

  get xml() {
    const paths = this.paths
      .filter(({list}) => list.length)
      .map(({list, hasFill, hasLine}) =>
        element(
          'a:path',
          {w: this.width, h: this.height, fill: hasFill ? undefined : 'none', stroke: hasLine ? undefined : 0},
          list
        )
      );
    // LibreOffice writes no size for a shape that comes from an .xlsx, and cuts the numbers of its
    // formulas. Nobody can tell what it was
    if (!paths.length || this.width <= 0 || this.height <= 0) return undefined;
    return element(
      'a:custGeom',
      {},
      ['avLst', 'gdLst', 'ahLst', 'cxnLst'].map(name => element(`a:${name}`)),
      element('a:rect', {l: 0, t: 0, r: 'r', b: 'b'}),
      element('a:pathLst', {}, paths)
    );
  }
}

module.exports = Path;
