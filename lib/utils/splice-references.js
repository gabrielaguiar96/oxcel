// How a formula changes when rows or columns come or go: that of a cell, of a name or of a rule.
// A change is {axis, start, removed, inserted}. Here it has only one of `removed` and `inserted`. With `row` only the
// cells of that row move
const {MAX, parse} = require('./references');

// Rows that get other values are the same rows for all that points to them. What is left is new or gone.
// Undefined if nothing moves. `isCopy`: the new rows are copies of the one above them, and `copies` is how many
const netChange = ({axis, start, removed, inserted, isCopy, row}) => {
  const replaced = Math.min(removed, inserted);
  const net = {axis, start: start + replaced, removed: removed - replaced, inserted: inserted - replaced};
  if (isCopy) net.copies = net.inserted;
  if (row !== undefined) net.row = row;
  return (net.removed || net.inserted) && net.start <= MAX[axis] ? net : undefined;
};

// Two changes, one after the other, as one, or undefined. Many scripts insert the rows one by one
const joinChanges = (one, two) => {
  if (one.axis !== two.axis || one.row !== two.row || one.isTail !== two.isTail) return undefined;
  if (one.copies || two.copies) return undefined;
  if (one.inserted && two.inserted && two.start >= one.start && two.start <= one.start + one.inserted) {
    return {...one, inserted: one.inserted + two.inserted};
  }
  // the second one is there or around it
  if (one.removed && two.removed && two.start <= one.start && one.start <= two.start + two.removed) {
    return {...two, removed: one.removed + two.removed};
  }
  return undefined;
};

// Adds a change to those that the rules of a sheet wait for: {change, sheet, isOwn}
const addChange = (changes, {change, sheet, isOwn}) => {
  const last = changes[changes.length - 1];
  const both = last && last.sheet === sheet && last.isOwn === isOwn && joinChanges(last.change, change);
  if (both) last.change = both;
  else changes.push({change, sheet, isOwn});
};

// `sheet` is the sheet that changes: its name in small letters, or {hasRef(name, formula)} if there are old names.
// See ../doc/former-names.js
const isNameOf = (name, sheet, formula) =>
  typeof sheet === 'string' ? name === sheet : name !== undefined && sheet.hasRef(name, formula);

// `isOwn` is true if the formula is in the sheet that changes
const pointsTo = (ref, sheet, isOwn, formula) =>
  ref.sheet === undefined ? isOwn : isNameOf(ref.sheet, sheet, formula);

// true if some of the rows or columns from `first` to `last` go away, or there are new ones between them
const isCut = (first, last, {start, removed, inserted}) =>
  (removed > 0 && last >= start && first < start + removed) || (inserted > 0 && first < start && last >= start);

// true if it has other cells after the change. With `by` this is for a cell so many rows below the one of the formula
const getsOtherCells = (ref, change, by = 0) => {
  const {axis} = change;
  const [a = 1, b = MAX[axis], $a, $b] = ref.ends(axis);
  const isWhole = a === 1 && b === MAX[axis];
  const [first, last] = isWhole ? [a, b] : [$a ? a : a + by, $b ? b : b + by];
  return isWhole || isCut(Math.min(first, last), Math.max(first, last), change);
};

// For many formulas and one change. `splice(formula)` gives the new one, and then `isOther` is true if that one
// looks at other cells now: some are new, or went away
const cellSplicer = (change, sheet, isOwn) => {
  const {axis, start, removed, inserted} = change;
  const isRow = axis === 'row';
  const move = inserted - removed;
  // the last place that can move and still be in the sheet
  const last = MAX[axis] - Math.max(move, 0);
  let formula;
  let splicer;
  const spliceRef = ref => {
    if (!pointsTo(ref, sheet, isOwn, formula)) return ref;
    const a = isRow ? ref.row : ref.col;
    const b = isRow ? ref.endRow : ref.endCol;
    // most of them are all before the change or all after it. This is false for A:A, which has no rows
    if (a < start && b < start) return ref;
    if (a >= start + removed && b >= start + removed && a <= last && b <= last) {
      return ref.withEnds(axis, a + move, b + move);
    }
    if (getsOtherCells(ref, change)) splicer.isOther = true;
    return ref.splice(change);
  };
  splicer = {
    isOther: false,
    splice(parsed) {
      formula = parsed;
      splicer.isOther = false;
      return parsed.map(spliceRef);
    },
  };
  return splicer;
};

// One end of a range with a $
const spliceEnd = (place, isLast, {axis, start, removed, inserted}) => {
  const end = start + removed;
  let next;
  if (isLast) next = place >= end ? place + inserted - removed : Math.min(place, start - 1);
  else next = place < start ? place : Math.max(place, end) + inserted - removed;
  return next < 1 || next > MAX[axis] ? undefined : next;
};

// A reference where the ends without a $ go another way: `relative(place, axis)` gives their new place
const spliceEnds = (ref, axis, change, relative) => {
  const [a, b, $a, $b] = ref.ends(axis);
  if (a === undefined) return ref;
  const isHere = change && change.axis === axis;
  if ($a && $b) return isHere ? ref.splice(change) : ref;
  if (ref.isRange && a === 1 && b === MAX[axis]) return ref;
  const absolute = (place, isLast) => (isHere ? spliceEnd(place, isLast, change) : place);
  const first = $a ? absolute(a, a > b) : relative(a, axis);
  let last = first;
  if (ref.isRange) last = $b ? absolute(b, b >= a) : relative(b, axis);
  if (first === undefined || last === undefined) return undefined;
  return first === a && last === b ? ref : ref.withEnds(axis, first, last);
};

// In a name, a place without a $ is one that depends on the cell with the formula
const spliceNameFormula = (formula, change, sheet) =>
  formula.map(ref =>
    isNameOf(ref.sheet, sheet, formula) ? spliceEnds(ref, change.axis, change, place => place) : ref
  );

const wrap = (place, max) => ((((place - 1) % max) + max) % max) + 1;

const AXES = ['row', 'column'];

// How much further from its cell a reference must point after the change, when it is `distance` rows below
// the cell: a Map of drift => for how many of the cells in `spans` that is right. The drift is undefined
// if the target is gone
const findDrifts = (distance, spans, {start, removed, inserted}, isOwn, isTarget) => {
  const end = start + removed;
  const move = inserted - removed;
  const cells = isOwn ? [[-Infinity, start - 1, 0], [end, Infinity, move]] : [[-Infinity, Infinity, 0]];
  const targets = isTarget
    ? [[-Infinity, start - 1, 0], [start, end - 1, undefined], [end, Infinity, move]]
    : [[-Infinity, Infinity, 0]];
  const counts = new Map();
  cells.forEach(([top, bottom, cellMove]) =>
    targets.forEach(([first, last, targetMove]) => {
      const drift = targetMove === undefined ? undefined : targetMove - cellMove;
      spans.forEach(([from, to, weight]) => {
        const n = Math.min(bottom, to, last - distance) - Math.max(top, from, first - distance) + 1;
        if (n > 0) counts.set(drift, (counts.get(drift) || 0) + (n * weight));
      });
    })
  );
  return counts;
};

const spansOf = (areas, axis) =>
  areas.map(({top, left, bottom, right}) =>
    axis === 'row' ? [top, bottom, right - left + 1] : [left, right, bottom - top + 1]
  );

// A rule has one formula for many cells, so this is what is right for the most of them: only some near
// the change can be wrong
const mostCommon = counts => {
  let best = 0;
  counts.forEach((n, drift) => {
    if (n > (counts.get(best) || 0)) best = drift;
  });
  return best;
};

// true if the formula of the cell `base` can be the one of all the cells of `areas` after the change
const isSameForAll = (formula, change, {areas, base, sheet, isOwn}) => {
  const {axis} = change;
  return formula.refs.every(ref => {
    const isTarget = pointsTo(ref, sheet, isOwn, formula);
    if (!isOwn && !isTarget) return true;
    const [a, b, $a, $b] = ref.ends(axis);
    if (a === undefined) return true;
    const spans = spansOf(areas, axis);
    return [[a, $a], [b, $b]].every(([place, isAbsolute]) => {
      if (isAbsolute) return true;
      const drifts = [...findDrifts(place - base[axis], spans, change, isOwn, isTarget).keys()];
      return drifts.length === 1 && drifts[0] !== undefined;
    });
  });
};

// Where the cells of a rule start to need another formula, if the rule and a reference are in two sheets and only one of
// them moves. Then one formula could be wrong for the half of the cells
const cutsOf = (formula, {axis, start, removed}, {base, sheet, isOwn}) =>
  formula.refs.flatMap(ref => {
    if (pointsTo(ref, sheet, isOwn, formula) === isOwn) return [];
    const [a, b, $a, $b] = ref.ends(axis);
    if (a === undefined || (ref.isRange && a === 1 && b === MAX[axis])) return [];
    const places = $a ? [] : [a];
    if (ref.isRange && !$b) places.push(b);
    if (!places.length) return [];
    if (isOwn) return [start];
    return [start - Math.max(...places), start + removed - Math.min(...places)].map(cut => cut + base[axis]);
  });

// a rule has no more parts than this
const MAX_PARTS = 500;

const EDGES = {row: ['top', 'bottom', 'left', 'right'], column: ['left', 'right', 'top', 'bottom']};

// The parts of `areas` that need formulas of their own after a change, each a list of areas, or undefined if one is
// enough. The formulas are written for `base`
const splitAreas = (formulas, change, {areas, base, sheet, isOwn}) => {
  if (change.isTail) return undefined;
  const {axis} = change;
  const [first, last] = EDGES[axis];
  const isInside = cut => areas.some(area => area[first] < cut && cut <= area[last]);
  const all = new Set(formulas.flatMap(formula => cutsOf(formula, change, {base, sheet, isOwn})));
  const cuts = [...all].filter(isInside).sort((a, b) => a - b);
  if (!cuts.length) return undefined;
  return [1, ...cuts]
    .map((from, i) => {
      const to = i < cuts.length ? cuts[i] - 1 : MAX[axis];
      return areas
        .map(area => ({...area, [first]: Math.max(area[first], from), [last]: Math.min(area[last], to)}))
        .filter(area => area[first] <= area[last]);
    })
    .filter(own => own.length);
};

// The change for each part of a rule. What is new between two of them belongs to the first one, as in the middle of a
// range. `parts` have {areas}
const changesOf = (parts, change, isOwn) => {
  const {axis, start, inserted, isTail} = change;
  if (!isOwn || isTail || !inserted || parts.length < 2) return parts.map(() => change);
  const [first, last, from, to] = EDGES[axis];
  const after = parts.flatMap(({areas}) => areas).filter(area => area[first] === start);
  const isBefore = area =>
    area[last] === start - 1 && after.some(next => next[from] <= area[to] && area[from] <= next[to]);
  const longer = {...change, copies: change.copies || inserted};
  return parts.map(({areas}) => (areas.some(isBefore) ? longer : change));
};

// A rule and its parts after some changes. `split(part, entry)` gives a list of {areas}, and `splice` gives the part after
// the change, or undefined. `warn` is called if there would be too many
const spliceParts = (rule, changes, warn, {split, splice}) =>
  changes.reduce((parts, entry) => {
    const {change, isOwn} = entry;
    let next = parts.flatMap(part => split(part, entry));
    if (next.length > MAX_PARTS && next.length > parts.length) {
      warn();
      next = parts.flatMap(part => split(part, {...entry, change: {...change, isTail: true}}));
    }
    const own = changesOf(next, change, isOwn);
    return next.map((part, i) => splice(part, {...entry, change: own[i]})).filter(Boolean);
  }, rule);

// false for a place that has other rows than the only one that moves
const isInRow = ({row, endRow}, {row: only}) => only === undefined || (row === only && endRow === only);

// The formula of a rule for all the cells of `areas`. It is written for the cell `base`, and after the
// change for `nextBase`. Both are {row, column}. With `change.isTail` the rule stays with its cells, and so
// do the references without a $
const spliceRuleFormula = (formula, change, {areas, base, nextBase, sheet, isOwn}) =>
  formula.map(ref => {
    if (change.isTail) {
      return pointsTo(ref, sheet, isOwn, formula) ? spliceEnds(ref, change.axis, change, place => place) : ref;
    }
    const isTarget = pointsTo(ref, sheet, isOwn, formula) && isInRow(ref, change);
    const relative = (place, axis) => {
      const distance = place - base[axis];
      let drift = 0;
      if (axis === change.axis && (isOwn || isTarget)) {
        drift = mostCommon(findDrifts(distance, spansOf(areas, axis), change, isOwn, isTarget));
      }
      return drift === undefined ? undefined : wrap(nextBase[axis] + distance + drift, MAX[axis]);
    };
    return AXES.reduce(
      (next, axis) => next && spliceEnds(next, axis, isTarget ? change : undefined, relative),
      ref
    );
  });

// the same formula, written for another cell
const shiftFormula = (formula, rows, columns) =>
  rows || columns
    ? formula.map(ref =>
        AXES.reduce(
          (next, axis) =>
            spliceEnds(next, axis, undefined, place => wrap(place + (axis === 'row' ? rows : columns), MAX[axis])),
          ref
        )
      )
    : formula;

// A place in the sheet, or some: 'A1:B2 C3'. If a row is copied, what has it has the copies too
const splicePlace = (ref, change) => {
  const {axis, start, copies} = change;
  const next = ref.splice(change);
  if (!copies || !next) return next;
  const [first, last] = next.ends(axis);
  const end = Math.min(start - 1 + copies, MAX[axis]);
  return first < start && last >= start - 1 && last < end ? next.withEnds(axis, first, end) : next;
};

// Gives undefined if nothing is left, and the same text if it is not a list of places
const splicePlaces = (text, change) => {
  const list = parse(text);
  const isList = list.refs.length && list.texts.every(part => /^[\s,;&]*$/.test(part));
  if (!isList) return text;
  const next = list.mapList(ref => splicePlace(ref, change));
  return next === list ? text : next && next.text;
};

module.exports = {
  netChange,
  addChange,
  cellSplicer,
  spliceNameFormula,
  spliceRuleFormula,
  splitAreas,
  spliceParts,
  isSameForAll,
  isCut,
  getsOtherCells,
  pointsTo,
  shiftFormula,
  splicePlace,
  splicePlaces,
};
