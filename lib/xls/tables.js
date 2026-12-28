// The tables of an .xls as those of an .xlsx. The engine gives what native/src/xls_tables.rs says.
//
// Their cells are those of the sheet: a table only says what is where. What ExcelJS has no place for
// goes to `preserved`, as in ../xlsx/keep/read-sheet.js
/* eslint-disable no-bitwise */
const colCache = require('../utils/col-cache');
const {moveFormula} = require('../utils/move-formula');
const LoadedTable = require('../doc/loaded-table');
const {criteriaOf, newCriteriaOf, isEmpty, sortOf, placeOf, IN_TABLE} = require('./elements');
const {element} = require('./xml');

const FUNCTIONS = [undefined, 'average', 'count', 'countNums', 'max', 'min', 'sum', 'stdDev', 'var', 'custom'];
// the looks of the parts of a table, in the order of the file
const LOOKS = ['headerRowDxfId', 'dataDxfId', 'totalsRowDxfId', 'tableBorderDxfId', 'headerRowBorderDxfId', 'totalsRowBorderDxfId'];

// the style of cells of a look, or undefined if it changes nothing
const styleOf = (look, styles) => {
  const style = look ? styles.differential(Buffer.from(look, 'hex')) : {};
  return Object.keys(style).length ? style : undefined;
};

// Puts in a column what it shows
const setFilter = (column, criteria, style) => {
  if (criteria.tag === 'customFilters') {
    column.customFilters = criteria.children.map(({attributes: {val, operator}}) => ({val, operator}));
    if (criteria.attributes.and) column.customFiltersAnd = true;
  } else {
    column.filter = criteria;
    if (style) column.filter.style = style;
  }
};

// where the data of a table come from
const QUERY = 3;

// {model, area, calculated, fields, lost}. `calculated` has the positions of the columns with a formula in all of
// their cells: the file says that there is one, and not which one. `fields` has the columns of a query,
// and which ones they are here, and is undefined if there is no query
const modelOf = (record, more, {styles, dxfOf, lookOf}) => {
  const [, id, flags, area, header, totals, name, source, list] = record;
  const {look = [], style, names = [], filters, sorts} = more;
  const [top, left, bottom, right] = area;
  const has = bit => (flags & (1 << bit)) !== 0;
  let lost = 0;
  const calculated = [];
  const fields = source === QUERY ? new Map() : undefined;
  const columns = list.map((values, i) => {
    const [columnId, caption, aggregate, bits, totalsLook, dataLook, filter, formula, label, ...rest] = values;
    const [headerLook, field] = rest;
    const column = {name: caption};
    if (label !== null) column.totalsRowLabel = label;
    if (FUNCTIONS[aggregate]) column.totalsRowFunction = FUNCTIONS[aggregate];
    if (aggregate === 9 && formula) {
      column.totalsRowFormula = formula;
      if (bits & 0x100) column.totalsRowArray = true;
    }
    const dataStyle = styleOf(dataLook, styles);
    if (dataStyle) column.style = dataStyle;
    if (has(1)) column.filterButton = !(bits & 2);
    if (filter) {
      const criteria = criteriaOf(filter);
      if (criteria) setFilter(column, criteria);
      else lost++;
    }
    if (bits & 0x800) calculated.push(i);
    const attributes = {
      id: columnId,
      queryTableFieldId: fields && field ? field : undefined,
      headerRowDxfId: dxfOf(headerLook),
      totalsRowDxfId: dxfOf(totalsLook),
    };
    if (fields) fields.set(field, columnId);
    column.preserved = element('tableColumn', attributes);
    return column;
  });
  // Excel 2007 says it again if Excel 2003 does not have such a filter
  filters.forEach(filter => {
    const column = columns[filter[1]];
    let color;
    const criteria = newCriteriaOf(filter, bytes => {
      color = styleOf(bytes, styles) || {};
      return 0;
    });
    if (column && criteria && has(1)) {
      delete column.customFilters;
      delete column.customFiltersAnd;
      setFilter(column, criteria, color);
    } else if (!(column && isEmpty(filter))) lost++;
    if (column && filter[2]) column.filterButton = false;
  });

  const [displayName, comment] = names;
  const model = {
    name: name || displayName,
    displayName: displayName || name,
    tableRef: colCache.encode(top + 1, left + 1, bottom + 1, right + 1),
    totalsRow: !!totals,
    headerRow: !!header,
    columns,
  };
  if (header && has(1)) model.autoFilterRef = colCache.encode(top + 1, left + 1, bottom + 1 - totals, right + 1);
  if (style) {
    const [shows, theme] = style;
    model.style = {
      theme: theme || null,
      showFirstColumn: !!(shows & 1),
      showLastColumn: !!(shows & 2),
      showRowStripes: !!(shows & 4),
      showColumnStripes: !!(shows & 8),
    };
  }
  const attributes = {
    tableType: fields && 'queryTable',
    // there was never a row of totals
    totalsRowShown: totals || has(6) ? undefined : 0,
    comment: comment || undefined,
  };
  LOOKS.forEach((key, i) => (attributes[key] = dxfOf(look[i])));
  const elements = [element('table', attributes)];
  const sort = sorts.map(order => sortOf(order, lookOf)).find(Boolean);
  if (sort) elements.push(sort);
  model.preserved = {id, name: model.displayName, elements};
  return {model, area, calculated, fields, lost};
};

// {tables, lost}: the tables of a sheet before its cells are there. `dxfOf` keeps a look and gives
// its number, or undefined if there is none, and `lookOf` does it for one of the list of the workbook
const tablesOf = ({tables: records, newFilters, sorts}, context) => {
  const tables = [];
  const rest = new Map();
  records.forEach(record => {
    const [what, id, ...values] = record;
    if (what === 'table') {
      const more = {filters: [], sorts: []};
      rest.set(id, more);
      tables.push({record, more});
    } else if (rest.has(id)) {
      rest.get(id)[{look: 'look', style: 'style', name: 'names'}[what]] = values;
    }
  });
  let lost = 0;
  newFilters.forEach(filter => rest.has(filter[0]) && rest.get(filter[0]).filters.push(filter));
  sorts.forEach(sort => placeOf(sort[0]) === IN_TABLE && rest.has(sort[1]) && rest.get(sort[1]).sorts.push(sort));
  const models = tables.map(({record, more}) => {
    const table = modelOf(record, more, context);
    lost += table.lost;
    return table;
  });
  return {tables: models, lost};
};

// the text of a cell, or undefined if it has none
const textOf = cell => {
  const value = cell && cell.value;
  if (typeof value === 'string') return value;
  return value && (value.richText || value.hyperlink) ? cell.text : undefined;
};

// Excel repairs a file if the names of the columns are not in the first row, each of them once
const nameColumns = (worksheet, {columns}, [top, left]) => {
  const names = new Set();
  return columns.every((column, i) => {
    const text = textOf(worksheet.findCell(top + 1, left + 1 + i));
    if (!text || names.has(text.toLowerCase())) return false;
    names.add(text.toLowerCase());
    column.name = text;
    return true;
  });
};

// The formula that a column has in all of its cells, as it is in the first one. A cell may have another
// or none, so it is the one that two cells have, if there are two
const setFormula = (worksheet, column, col, first, last) => {
  const seen = new Set();
  const rows = [...new Set([first, first + 1, first + 2, last])].filter(row => row <= last);
  return rows.some(row => {
    const cell = worksheet.findCell(row, col);
    if (!cell || !cell.formula) return false;
    const formula = moveFormula(cell.formula, first - row, 0);
    if (rows.length > 1 && !seen.has(formula)) {
      seen.add(formula);
      return false;
    }
    column.calculatedColumnFormula = formula;
    if (cell.value.shareType === 'array') column.calculatedColumnArray = true;
    return true;
  });
};

const setTotal = (worksheet, column, row, col) => {
  const cell = worksheet.findCell(row, col);
  if (!column.totalsRowFunction) {
    // Excel 2003 has the text only in the cell
    const text = textOf(cell);
    if (text) column.totalsRowLabel = text;
    else delete column.totalsRowLabel;
  } else if (column.totalsRowFunction === 'custom' && !column.totalsRowFormula) {
    if (!cell || !cell.formula) {
      delete column.totalsRowFunction;
      return false;
    }
    column.totalsRowFormula = cell.formula;
    if (cell.value.shareType === 'array') column.totalsRowArray = true;
  }
  return true;
};

// Two tables cannot share a cell. They are in order from top to bottom, and there are few columns
const placer = () => {
  let open = [];
  return ([top, left, bottom, right]) => {
    open = open.filter(area => area[2] >= top);
    if (open.some(area => area[1] <= right && area[3] >= left)) return false;
    open.push([top, left, bottom, right]);
    return true;
  };
};

// Puts the tables in a sheet that has its cells. `hasCells` is false if the user does not want them.
// {tables, parts}: the tables and how many of their parts are lost
const addTables = (worksheet, tables, hasCells) => {
  const lost = {tables: [], parts: 0};
  const isFree = placer();
  [...tables]
    .sort((a, b) => a.area[0] - b.area[0])
    .forEach(table => {
      const {model, area, calculated} = table;
      const [top, left, bottom] = area;
      const isKnown = !hasCells || !model.headerRow || nameColumns(worksheet, model, area);
      const isTaken = Object.prototype.hasOwnProperty.call(worksheet.tables, model.name);
      if (!model.name || isTaken || !isKnown || !LoadedTable.canLoad(model) || !isFree(area)) {
        lost.tables.push(table);
        return;
      }
      if (hasCells) {
        const first = top + 1 + (model.headerRow ? 1 : 0);
        const last = bottom + 1 - (model.totalsRow ? 1 : 0);
        model.columns.forEach((column, i) => {
          const col = left + 1 + i;
          if (model.totalsRow && !setTotal(worksheet, column, bottom + 1, col)) lost.parts++;
          if (calculated.includes(i) && !setFormula(worksheet, column, col, first, last)) lost.parts++;
        });
      }
      worksheet.tables[model.name] = new LoadedTable(worksheet, model);
    });
  return lost;
};

module.exports = {tablesOf, addTables};
