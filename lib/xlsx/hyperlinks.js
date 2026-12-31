'use strict';

// Links in the file and in `cell.value.hyperlink`. A link to a place in the same workbook is
// '#Sheet2!A1' for the user, and only a `location` without the # in the file. A link to another
// file or a page can have a `location` too: that is the part after the #
const colCache = require('../utils/col-cache');
const Enums = require('../doc/enums');
const lazy = require('../utils/lazy')({
  RangeIndex: () => require('../utils/range-index'),
});

// ExcelJS takes Sheet2!A1 as well
const PLACE = /^[^!:/\\?*[\]#]+![$]?[a-z]+[$]?\d+(?::[$]?[a-z]+[$]?\d+)?$/i;

// the `location` of a link inside the workbook, or undefined for any other
const locationOf = target => {
  if (typeof target !== 'string') return undefined;
  if (target.length > 1 && target.startsWith('#')) return target.slice(1);
  return target.includes('!') && PLACE.test(target) ? target : undefined;
};

// what the user gets. ExcelJS writes a link inside the workbook twice, as a target and a location
const hyperlinkOf = (target, location) => {
  if (!location) return target;
  const place = location.replace(/^#/, '');
  if (!target || target.replace(/^#/, '') === place) return `#${place}`;
  return target.endsWith(`#${place}`) ? target : `${target}#${place}`;
};

const REF = /^[A-Z]{1,3}\d{1,7}(?::[A-Z]{1,3}\d{1,7})?$/;

const LETTER = 64;

// The number of the column where `address` has a letter at `start`
const columnAt = (address, start) => {
  let col = 0;
  for (let i = start; address.charCodeAt(i) > LETTER; i++) col = (col * 26) + address.charCodeAt(i) - LETTER;
  return col;
};

// The number of its row from `start` to `end`, or 0 for an address that is not like B12
const rowAt = (address, start, end) => {
  let i = start;
  for (let c = address.charCodeAt(i); c > LETTER && c <= 90; c = address.charCodeAt(++i));
  if (i === start || i === end) return 0;
  let row = 0;
  for (; i < end; i++) {
    const digit = address.charCodeAt(i) - 48;
    if (digit < 0 || digit > 9) return 0;
    row = (row * 10) + digit;
  }
  return row;
};

// True if a link is for a column after XFD, or for no cell at all. Only three letters can be after XFD
const isOutside = ({address}) => {
  if (!address) return true;
  if (address.charCodeAt(2) > LETTER && columnAt(address, 0) > 16384) return true;
  // the shortest is A1:XFE1. A search in each address takes time that shows
  if (address.length < 7) return false;
  const colon = address.indexOf(':');
  return colon > 0 && columnAt(address, colon + 1) > 16384;
};

// Takes the links that are outside of the sheet out of the ones of a file, and gives how many these are
const dropOutside = worksheet => {
  const {hyperlinks} = worksheet;
  if (!hyperlinks.some(isOutside)) return 0;
  worksheet.hyperlinks = hyperlinks.filter(link => !isOutside(link));
  return hyperlinks.length - worksheet.hyperlinks.length;
};

// Links for many cells, or that ExcelJS does not know. A formula cannot have a link here, so these
// leave it alone
class LinkRanges {
  constructor() {
    this._index = new lazy.RangeIndex();
  }

  add(ref, hyperlink, tooltip) {
    if (!REF.test(ref)) return;
    // with no objects in between: a sheet may have many thousands of links
    const colon = ref.indexOf(':');
    const row = rowAt(ref, 0, colon < 0 ? ref.length : colon);
    const col = columnAt(ref, 0);
    const lastRow = colon < 0 ? row : rowAt(ref, colon + 1, ref.length);
    const lastCol = colon < 0 ? col : columnAt(ref, colon + 1);
    this._index.add({
      top: Math.min(row, lastRow),
      left: Math.min(col, lastCol),
      bottom: Math.max(row, lastRow),
      right: Math.max(col, lastCol),
      hyperlink,
      tooltip,
    });
  }

  hasRow(row) {
    return this._index.has(row, 1, row, 16384);
  }

  // the link of a cell with this type. An empty cell has it only if it is the first one
  find(address, type) {
    if (!this._index.size || type === Enums.ValueType.Formula) return undefined;
    let row = rowAt(address, 0, address.length);
    let col = columnAt(address, 0);
    // of a file, with a $ or so
    if (!row) ({row, col} = colCache.decodeAddress(address));
    const range = this._index.findAt(row, col);
    if (!range) return undefined;
    const isEmpty = type === Enums.ValueType.Null || type === Enums.ValueType.Merge;
    return isEmpty && (range.top !== row || range.left !== col) ? undefined : range;
  }
}

// The {hyperlink, tooltip} of a cell, or undefined. `options` has what WorksheetXform.reconcile found
const linkOf = ({hyperlinkMap, tooltips, linkRanges}, address, type) => {
  const hyperlink = hyperlinkMap[address];
  if (hyperlink) return {hyperlink, tooltip: tooltips && tooltips[address]};
  return linkRanges && linkRanges.find(address, type);
};

module.exports = {locationOf, hyperlinkOf, linkOf, dropOutside, LinkRanges};
