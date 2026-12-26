'use strict';

// What is not in the cells of a sheet but knows their addresses, after its rows or columns came or went:
// names, rules, the filter and what is printed. The merges and the rest are in splice.js, for they
// belong to the cells.
//
// What a user or another sheet may have too is never changed: it gets a new object in its place
const {parse} = require('../utils/references');
const {splicePlace, splicePlaces, spliceRuleFormula} = require('../utils/splice-references');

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

// Gives undefined if all its cells are gone
const spliceFormatting = (formatting, change, sheet, isOwn) => {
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
  const next = isOwn ? list.mapList(ref => splicePlace(ref, change)) : list;
  if (!next) return undefined;

  let {rules} = formatting;
  const hasFormula = rules.some(rule => rule && (rule.formulae || rule.cfvo));
  if (hasFormula) {
    const areas = list.refs.map(areaOf);
    // the formulas are written for the first cell
    const options = {areas, base: baseOf(areas[0]), nextBase: baseOf(areaOf(next.refs[0])), sheet, isOwn};
    const changed = rules.map(rule => {
      if (!rule) return rule;
      const parsed = parsedFormulas.get(rule) || new Map();
      const now = new Map();
      const result = spliceRule(rule, formula => {
        const before = parsed.get(formula) || parse(formula);
        const after = spliceRuleFormula(before, change, options);
        const changedText = after === before ? formula : after.text;
        now.set(changedText, after);
        return changedText;
      });
      parsedFormulas.set(result, now);
      return result;
    });
    if (changed.some((rule, i) => rule !== rules[i])) rules = changed;
  }
  if (next === list && rules === formatting.rules) return formatting;
  const result = {...formatting, ref: next === list ? formatting.ref : next.text, rules};
  parsedRefs.set(result, {text: `${result.ref}`, list: next});
  return result;
};

const spliceFormattings = (worksheet, change, sheet, isOwn) => {
  const {conditionalFormattings: all} = worksheet;
  if (!all || !all.length) return;
  let n = 0;
  for (let i = 0; i < all.length; i++) {
    const next = spliceFormatting(all[i], change, sheet, isOwn);
    if (next) all[n++] = next;
  }
  all.length = n;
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
  const sheet = name.toLowerCase();
  workbook.definedNames.splice(name, change, !!workbook.moveFormulas);
  // the rules of the other sheets can look at this one
  workbook.worksheets.forEach(other => {
    const isOwn = other === worksheet;
    spliceFormattings(other, change, sheet, isOwn);
    if (other.dataValidations) other.dataValidations.splice(change, sheet, isOwn);
  });
  worksheet.autoFilter = spliceFilter(worksheet.autoFilter, change);
  splicePrinting(worksheet, change);
};

module.exports = {followSplice};
