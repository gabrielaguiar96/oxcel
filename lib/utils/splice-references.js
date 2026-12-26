// How a formula changes when rows or columns come or go: that of a cell, of a name or of a rule.
// A change is {axis, start, removed, inserted}. Here it has only one of `removed` and `inserted`
const {MAX, parse} = require('./references');

// Rows that get other values are the same rows for all that points to them. What is left is new or gone.
// Undefined if nothing moves
const netChange = ({axis, start, removed, inserted}) => {
  const replaced = Math.min(removed, inserted);
  const net = {axis, start: start + replaced, removed: removed - replaced, inserted: inserted - replaced};
  return (net.removed || net.inserted) && net.start <= MAX[axis] ? net : undefined;
};

// Two changes, one after the other, as one, or undefined. Many scripts insert the rows one by one
const joinChanges = (one, two) => {
  if (one.axis !== two.axis || one.isCopy || two.isCopy) return undefined;
  if (one.inserted && two.inserted && two.start >= one.start && two.start <= one.start + one.inserted) {
    return {...one, inserted: one.inserted + two.inserted};
  }
  if (one.removed && two.removed && one.start === two.start) return {...one, removed: one.removed + two.removed};
  return undefined;
};

// `sheet` is the sheet that changes, in small letters, and `isOwn` is true if the formula is in it
const pointsTo = (ref, sheet, isOwn) => (ref.sheet === undefined ? isOwn : ref.sheet === sheet);

const spliceCellFormula = (formula, change, sheet, isOwn) =>
  formula.map(ref => (pointsTo(ref, sheet, isOwn) ? ref.splice(change) : ref));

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
  formula.map(ref => (ref.sheet === sheet ? spliceEnds(ref, change.axis, change, place => place) : ref));

const wrap = (place, max) => ((((place - 1) % max) + max) % max) + 1;

const AXES = ['row', 'column'];

// How much further from its cell a reference must point, when it is `distance` rows below the cell and
// the cells are in `spans`. A rule has one formula for many cells, so this is what is right for the most
// of them: only some near the change can be wrong. Undefined if the target is gone
const findDrift = (distance, spans, {start, removed, inserted}, isOwn, isTarget) => {
  const end = start + removed;
  const move = inserted - removed;
  const cells = isOwn ? [[-Infinity, start - 1, 0], [end, Infinity, move]] : [[-Infinity, Infinity, 0]];
  const targets = isTarget
    ? [[-Infinity, start - 1, 0], [start, end - 1, undefined], [end, Infinity, move]]
    : [[-Infinity, Infinity, 0]];
  const counts = new Map([[0, 0]]);
  cells.forEach(([top, bottom, cellMove]) =>
    targets.forEach(([first, last, targetMove]) => {
      const drift = targetMove === undefined ? undefined : targetMove - cellMove;
      spans.forEach(([from, to, weight]) => {
        const n = Math.min(bottom, to, last - distance) - Math.max(top, from, first - distance) + 1;
        if (n > 0) counts.set(drift, (counts.get(drift) || 0) + (n * weight));
      });
    })
  );
  let best = 0;
  counts.forEach((n, drift) => {
    if (n > counts.get(best)) best = drift;
  });
  return best;
};

// The formula of a rule for all the cells of `areas`. It is written for the cell `base`, and after the
// change for `nextBase`. Both are {row, column}
const spliceRuleFormula = (formula, change, {areas, base, nextBase, sheet, isOwn}) =>
  formula.map(ref => {
    const isTarget = pointsTo(ref, sheet, isOwn);
    const relative = (place, axis) => {
      const distance = place - base[axis];
      let drift = 0;
      if (axis === change.axis && (isOwn || isTarget)) {
        const spans = areas.map(({top, left, bottom, right}) =>
          axis === 'row' ? [top, bottom, right - left + 1] : [left, right, bottom - top + 1]
        );
        drift = findDrift(distance, spans, change, isOwn, isTarget);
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

// A place in the sheet, or some: 'A1:B2 C3'. If a row is copied, what ends there has the copies too
const splicePlace = (ref, change) => {
  const {axis, start, inserted, isCopy} = change;
  const [first, last] = ref.ends(axis);
  if (isCopy && last === start - 1 && first <= last) {
    return ref.withEnds(axis, first, Math.min(last + inserted, MAX[axis]));
  }
  return ref.splice(change);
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
  joinChanges,
  spliceCellFormula,
  spliceNameFormula,
  spliceRuleFormula,
  shiftFormula,
  splicePlace,
  splicePlaces,
};
