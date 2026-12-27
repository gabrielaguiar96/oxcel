'use strict';

// Links in the file and in `cell.value.hyperlink`. A link to a place in the same workbook is
// '#Sheet2!A1' for the user, and only a `location` without the # in the file. A link to another
// file or a page can have a `location` too: that is the part after the #
const colCache = require('../utils/col-cache');
const RangeIndex = require('../utils/range-index');
const Enums = require('../doc/enums');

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

// Links for many cells, or that ExcelJS does not know. A formula cannot have a link here, so these
// leave it alone
class LinkRanges {
  constructor() {
    this._index = new RangeIndex();
  }

  add(ref, hyperlink, tooltip) {
    if (!REF.test(ref)) return;
    const [first, last = first] = ref.split(':').map(address => colCache.decodeAddress(address));
    this._index.add({
      top: Math.min(first.row, last.row),
      left: Math.min(first.col, last.col),
      bottom: Math.max(first.row, last.row),
      right: Math.max(first.col, last.col),
      hyperlink,
      tooltip,
    });
  }

  hasRow(row) {
    return !!this._index.find({top: row, left: 1, bottom: row, right: 16384});
  }

  // the link of a cell with this type. An empty cell has it only if it is the first one
  find(address, type) {
    if (!this._index.size || type === Enums.ValueType.Formula) return undefined;
    const {row, col} = colCache.decodeAddress(address);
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

module.exports = {locationOf, hyperlinkOf, linkOf, LinkRanges};
