'use strict';

// What is not in the cells of a sheet but knows their addresses, after its rows or columns came or went:
// names, rules, the filter and what is printed. The merges and the rest are in splice.js, for they
// belong to the cells.
//
// What a user or another sheet may have too is never changed: it gets a new object in its place
const {parse} = require('../utils/references');
const Chart = require('./chart');
const {
  splicePlace,
  splicePlaces,
  spliceRuleFormula,
  splitAreas,
  spliceParts,
  shiftFormula,
} = require('../utils/splice-references');
const colCache = require('../utils/col-cache');

// ref of a conditional formatting => its places
const parsedRefs = new WeakMap();

// rule => a Map of text => formula
const parsedFormulas = new WeakMap();

const areaOf = ({row = 1, col = 1, endRow = 1048576, endCol = 16384}) => ({
  top: Math.min(row, endRow),
  left: Math.min(col, endCol),
  bottom: Math.max(row, endRow),
  right: Math.max(col, endCol),
});
const baseOf = ({top, left}) => ({row: top, column: left});

// The rule with `spliceFormula(formula)` for each of its formulas, or the same one
const spliceRule = (rule, spliceFormula) => {
  let next = rule;
  const set = values => {
    next = {...next, ...values};
  };
  const change = formula => (typeof formula === 'string' ? spliceFormula(formula) : formula);
  const changeAll = list => {
    const result = list.map(change);
    return result.some((formula, i) => formula !== list[i]) ? result : list;
  };
  if (Array.isArray(rule.formulae)) {
    const formulae = changeAll(rule.formulae);
    if (formulae !== rule.formulae) set({formulae});
  }
  // the limits of bars, colors and icons can be formulas
  if (Array.isArray(rule.cfvo)) {
    const values = rule.cfvo.map(limit => limit && limit.value);
    const changed = changeAll(values);
    if (changed !== values) {
      set({cfvo: rule.cfvo.map((limit, i) => (changed[i] === values[i] ? limit : {...limit, value: changed[i]}))});
    }
  }
  return next;
};

// After some changes, each {change, sheet, isOwn}. Gives undefined if all its cells are gone
const spliceFormatting = (formatting, changes) => {
  if (!formatting || !Array.isArray(formatting.rules)) return formatting;
  const text = `${formatting.ref}`;
  let known = parsedRefs.get(formatting);
  if (!known || known.text !== text) {
    const list = parse(text);
    const isList = list.refs.length > 0 && list.texts.every(part => /^[\s,]*$/.test(part));
    known = {text, list: isList ? list : undefined};
    parsedRefs.set(formatting, known);
  }
  const {list} = known;
  if (!list) return formatting;

  // the formulas of each rule, by their text: {before, after}
  const formulas = formatting.rules.map(rule => {
    const own = new Map();
    if (!rule || !(rule.formulae || rule.cfvo)) return own;
    const parsed = parsedFormulas.get(rule) || new Map();
    spliceRule(rule, formula => {
      const before = parsed.get(formula) || parse(formula);
      own.set(formula, {before, after: before});
      return formula;
    });
    return own;
  });
  const hasFormula = formulas.some(own => own.size > 0);

  let places = list;
  for (const {change, sheet, isOwn} of changes) {
    const next = isOwn && !change.isTail ? places.mapList(ref => splicePlace(ref, change)) : places;
    if (!next) return undefined;
    if (hasFormula) {
      const areas = places.refs.map(areaOf);
      // the formulas are written for the first cell
      const options = {areas, base: baseOf(areas[0]), nextBase: baseOf(areaOf(next.refs[0])), sheet, isOwn};
      formulas.forEach(own =>
        own.forEach(formula => {
          formula.after = spliceRuleFormula(formula.after, change, options);
        })
      );
    }
    places = next;
  }

  let {rules} = formatting;
  const changed = rules.map((rule, i) => {
    if (!formulas[i].size) return rule;
    const now = new Map();
    const result = spliceRule(rule, formula => {
      const {before, after} = formulas[i].get(formula);
      const changedText = after === before ? formula : after.text;
      now.set(changedText, after);
      return changedText;
    });
    parsedFormulas.set(result, now);
    return result;
  });
  if (changed.some((rule, i) => rule !== rules[i])) rules = changed;
  if (places === list && rules === formatting.rules) return formatting;
  const result = {...formatting, ref: places === list ? formatting.ref : places.text, rules};
  parsedRefs.set(result, {text: `${result.ref}`, list: places});
  return result;
};

const encodeArea = ({top, left, bottom, right}) => colCache.encode(top, left, bottom, right);

// the formula of a rule, that may be known from the last change
const parseOf = (rule, text) => (parsedFormulas.get(rule) || new Map()).get(text) || parse(`${text}`);

// true if a rule can need another formula for some of its cells: it has a place without a $ in another sheet. Rules
// without `formulae` look at all their cells together
const canSplit = rule =>
  !!rule &&
  !rule.cfvo &&
  Array.isArray(rule.formulae) &&
  rule.formulae.some(text => {
    if (!`${text}`.includes('!')) return false;
    return parseOf(rule, text).refs.some(ref => ref.sheet !== undefined && ref.isRelative);
  });

// The parts of a formatting that need other formulas after a change, or only this one: [{formatting, areas}]
const splitFormatting = (formatting, {change, sheet, isOwn}) => {
  const areas = parse(`${formatting.ref}`).refs.map(areaOf);
  const rules = formatting.rules.filter(canSplit);
  if (!areas.length || !rules.length) return [{formatting, areas}];
  const base = baseOf(areas[0]);
  const formulas = rules.flatMap(rule => rule.formulae.map(text => parseOf(rule, text)));
  const parts = splitAreas(formulas, change, {areas, base, sheet, isOwn});
  if (!parts) return [{formatting, areas}];
  const others = formatting.rules.filter(rule => !canSplit(rule));
  const whole = others.length ? [{formatting: {...formatting, rules: others}, areas}] : [];
  return whole.concat(
    parts.map(own => {
      const [rows, columns] = [own[0].top - base.row, own[0].left - base.column];
      const shift = text => shiftFormula(parse(text), rows, columns).text;
      const next = rules.map(rule => ({...spliceRule(rule, shift)}));
      return {formatting: {...formatting, ref: own.map(encodeArea).join(' '), rules: next}, areas: own};
    })
  );
};

// `all` is the array of the sheet, and the changes are those of `addChange`. `warn` is called if a rule would need
// too many parts
const spliceFormattings = (all, changes, warn) => {
  const next = all.flatMap(formatting => {
    const hasParts = !!formatting && `${formatting.ref}`.includes(':') && Array.isArray(formatting.rules);
    if (!hasParts || !formatting.rules.some(canSplit)) {
      return spliceFormatting(formatting, changes) || [];
    }
    return spliceParts([formatting], changes, warn, {
      split: splitFormatting,
      splice: ({formatting: part}, entry) => spliceFormatting(part, [entry]),
    });
  });
  all.length = 0;
  next.forEach(formatting => all.push(formatting));
};

// 'A1:C9', or {from, to} where each is 'A1' or {row, column}
const spliceFilter = (filter, change) => {
  if (!filter || typeof filter === 'string') return filter ? splicePlaces(filter, change) || null : filter;
  const {from, to} = filter;
  const toText = place => {
    if (typeof place === 'string') return place;
    const {row, column} = place || {};
    return typeof row === 'number' && typeof column === 'number' ? {row, column} : undefined;
  };
  const [first, last] = [from, to].map(toText);
  if (!first || !last) return filter;
  const [a, b] = [first, last].map(place => (typeof place === 'string' ? parse(place).refs[0] : place));
  if (!a || !b) return filter;
  const {axis, start} = change;
  const ends = [a, b].map(place => (axis === 'row' ? place.row : place.column || place.col));
  if (ends.some(end => !end) || Math.max(...ends) < start) return filter;
  const probe = parse(axis === 'row' ? `${ends[0]}:${ends[1]}` : 'A:A').refs[0];
  const next = probe && probe.withEnds(axis, ends[0], ends[1]).splice(change);
  if (!next) return null;
  const places = next.ends(axis);
  const put = (place, i) => {
    if (typeof place !== 'string') return {...(i ? to : from), [axis]: places[i]};
    return parse(place).refs[0].withEnds(axis, places[i], places[i]).text;
  };
  return {...filter, from: put(first, 0), to: put(last, 1)};
};

const splicePrinting = ({pageSetup}, change) => {
  if (!pageSetup) return;
  ['printArea', 'printTitlesRow', 'printTitlesColumn'].forEach(name => {
    const text = pageSetup[name];
    if (typeof text === 'string' && text) pageSetup[name] = splicePlaces(text, change);
  });
};

const followSplice = (worksheet, change) => {
  const {workbook, name} = worksheet;
  const sheet = workbook._keyOfSheet(worksheet);
  workbook.definedNames.splice(name, change, !!workbook.moveFormulas);
  // the rules of the other sheets can look at this one
  workbook.worksheets.forEach(other => {
    const isOwn = other === worksheet;
    other._spliceFormattings({change, sheet, isOwn});
    const {dataValidations} = other;
    if (!dataValidations) return;
    dataValidations.splice(change, sheet, isOwn);
    if (dataValidations._changes && !dataValidations.warn) dataValidations.warn = () => other._warnOfRules();
  });
  // the copies of a row have its rules, and no more
  const plain = {...change, copies: undefined};
  worksheet.autoFilter = spliceFilter(worksheet.autoFilter, plain);
  splicePrinting(worksheet, plain);
  Chart.spliceAll(worksheet, plain);
};

// Only empty cells moved (see isAtEnd), and all that is around the cells stays, also in the other sheets.
// The copies of a row have its rules. With workbook.moveFormulas the formulas of rules follow the cells that
// they name with a $
const followTail = (worksheet, net) => {
  const {workbook, name} = worksheet;
  const sheet = workbook._keyOfSheet(worksheet);
  workbook.definedNames.splice(name, net, !!workbook.moveFormulas);
  if (net.copies) {
    const change = {...net, inserted: 0};
    worksheet._spliceFormattings({change, sheet, isOwn: true});
    if (worksheet.dataValidations) worksheet.dataValidations.splice(change, sheet, true);
  }
  if (!workbook.moveFormulas) return;
  const change = {...net, isTail: true};
  workbook.worksheets.forEach(other => {
    const isOwn = other === worksheet;
    other._spliceFormattings({change, sheet, isOwn});
    if (other.dataValidations) other.dataValidations.splice(change, sheet, isOwn);
  });
};

module.exports = {followSplice, followTail, spliceFormattings, changeRule: spliceRule};
