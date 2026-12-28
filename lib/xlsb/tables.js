// The tables, and the cells that are connected to XML
const {eachRecord, Fields} = require('./records');
const {UnknownFormula, cellOf, rangeOf} = require('./formula');
const {Filters} = require('./rules');
const {idOf} = require('./styles');
const {element, encodeText, HEAD, MAIN} = require('./xml');

const BEGIN_LIST = 343;
const END_LIST = 344;
const BEGIN_COLUMN = 347;
const BEGIN_XML = 349;
const COLUMN_FORMULA = 351;
const TOTAL_FORMULA = 352;
const STYLE = 513;
const ALT_TEXT = 1111;

const yes = value => (value ? 1 : undefined);
const KINDS = [undefined, undefined, 'xml', 'queryTable'];
const TOTALS = [
  undefined,
  'average',
  'count',
  'countNums',
  'max',
  'min',
  'sum',
  'stdDev',
  'var',
  'custom',
];
const XML_TYPES = [
  'string',
  'string',
  'normalizedString',
  'token',
  'byte',
  'unsignedByte',
  'base64Binary',
  'hexBinary',
  'integer',
  'positiveInteger',
  'negativeInteger',
  'nonPositiveInteger',
  'nonNegativeInteger',
  'int',
  'unsignedInt',
  'long',
  'unsignedLong',
  'short',
  'unsignedShort',
  'decimal',
  'float',
  'double',
  'boolean',
  'time',
  'dateTime',
  'duration',
  'date',
  'gMonth',
  'gYear',
  'gYearMonth',
  'gDay',
  'gMonthDay',
  'Name',
  'QName',
  'NCName',
  'anyURI',
  'language',
  'ID',
  'IDREF',
  'IDREFS',
  'ENTITY',
  'ENTITIES',
  'NOTATION',
  'NMTOKEN',
  'NMTOKENS',
  'anyType',
];

const copyOf = fields => new Fields(fields.bytes, fields.at, fields.end);

// The tables of a part: most have one. Their formulas are read later, for they may be about a table that comes after
const readTables = bytes => {
  const list = [];
  let table;
  let column;
  eachRecord(bytes, (type, fields) => {
    switch (type) {
      case BEGIN_LIST: {
        const range = fields.range();
        const [kind, id, header, totals, flags] = [0, 0, 0, 0, 0].map(() => fields.u32());
        const [headerLook, dataLook, totalsLook, border, headerBorder, totalsBorder] = [
          0, 0, 0, 0, 0, 0,
        ].map(() => idOf(fields.u32()));
        const connectionId = fields.u32() || undefined;
        const [name, displayName, comment] = [
          fields.textOrNone(),
          fields.textOrNone(),
          fields.textOrNone(),
        ];
        const [headerStyle, dataStyle, totalsStyle] = [0, 0, 0].map(() =>
          fields.left >= 4 ? fields.textOrNone() : undefined
        );
        table = {
          id,
          name: displayName || name,
          range,
          columns: [],
          filters: new Filters(),
          attributes: {
            id,
            name: name || undefined,
            displayName: displayName || name,
            comment: comment || undefined,
            ref: rangeOf(range),
            tableType: KINDS[kind],
            headerRowCount: header === 1 ? undefined : header,
            insertRow: yes(flags & 4),
            insertRowShift: yes(flags & 8),
            totalsRowCount: totals || undefined,
            totalsRowShown: flags & 1 ? undefined : 0,
            published: yes(flags & 16),
            headerRowDxfId: headerLook,
            dataDxfId: dataLook,
            totalsRowDxfId: totalsLook,
            headerRowBorderDxfId: headerBorder,
            tableBorderDxfId: border,
            totalsRowBorderDxfId: totalsBorder,
            headerRowCellStyle: headerStyle,
            dataCellStyle: dataStyle,
            totalsRowCellStyle: totalsStyle,
            connectionId,
          },
        };
        list.push(table);
        break;
      }
      case END_LIST:
        table = undefined;
        break;
      case BEGIN_COLUMN: {
        if (!table) break;
        const [id, total] = [fields.u32(), fields.u32()];
        const [headerLook, dataLook, totalsLook] = [0, 0, 0].map(() => idOf(fields.u32()));
        const queryTableFieldId = fields.u32() || undefined;
        const [uniqueName, name, totalsLabel, headerStyle, dataStyle, totalsStyle] = [
          0, 0, 0, 0, 0, 0,
        ].map(() => (fields.left >= 4 ? fields.textOrNone() : undefined));
        column = {
          name: name === undefined ? uniqueName || '' : name,
          uniqueName,
          attributes: {
            id,
            uniqueName,
            name: name === undefined ? uniqueName || '' : name,
            totalsRowFunction: TOTALS[total],
            totalsRowLabel: totalsLabel,
            queryTableFieldId,
            headerRowDxfId: headerLook,
            dataDxfId: dataLook,
            totalsRowDxfId: totalsLook,
            headerRowCellStyle: headerStyle,
            dataCellStyle: dataStyle,
            totalsRowCellStyle: totalsStyle,
          },
        };
        table.columns.push(column);
        break;
      }
      case BEGIN_XML: {
        if (!table || !column) break;
        const [mapId, flags, kind] = [fields.u32(), fields.u32(), fields.u32()];
        const attributes = {
          mapId,
          xpath: fields.text(),
          denormalized: yes(flags & 2),
          xmlDataType: XML_TYPES[kind] || 'string',
        };
        column.xml = attributes;
        break;
      }
      case COLUMN_FORMULA:
        if (table && column) column.formula = copyOf(fields);
        break;
      case TOTAL_FORMULA:
        if (table && column) column.total = copyOf(fields);
        break;
      case STYLE: {
        if (!table) break;
        const flags = fields.u16();
        table.style = element('tableStyleInfo', {
          name: fields.textOrNone(),
          showFirstColumn: flags & 1,
          showLastColumn: (flags >> 1) & 1,
          showRowStripes: (flags >> 2) & 1,
          showColumnStripes: (flags >> 3) & 1,
        });
        break;
      }
      case ALT_TEXT: {
        fields.u32();
        const [altText, altTextSummary] = [fields.textOrNone(), fields.textOrNone()];
        if (table && (altText || altTextSummary))
          table.alt = {
            altText: altText || undefined,
            altTextSummary: altTextSummary || undefined,
          };
        break;
      }
      default:
        if (table) table.filters.take(type, fields);
    }
  });
  return list;
};

const ALT_ID = '{504A1905-F514-4f6f-8877-14C23A59335A}';
const NEW = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';

const tableXml = (table, {formulas, onLost}) => {
  const {attributes, range, columns, filters, style, alt} = table;
  // from the first cell with data
  const anchor = [range[0] + (attributes.headerRowCount === 0 ? 0 : 1), range[2]];
  const formula = (tag, fields, i) => {
    if (!fields) return undefined;
    const isArray = fields.u8() & 2;
    try {
      const text = formulas.read(fields, [anchor[0], anchor[1] + i]);
      return `<${tag}${isArray ? ' array="1"' : ''}>${encodeText(text)}</${tag}>`;
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      onLost('formulas');
      return undefined;
    }
  };
  const {filter, sort} = filters.toXml();
  return (
    HEAD +
    element(
      'table',
      {xmlns: MAIN, ...attributes},
      filter,
      sort,
      element(
        'tableColumns',
        {count: columns.length},
        columns.map((column, i) =>
          element(
            'tableColumn',
            column.attributes,
            formula('calculatedColumnFormula', column.formula, i),
            formula('totalsRowFormula', column.total, i),
            column.xml && element('xmlColumnPr', column.xml)
          )
        )
      ),
      style,
      alt &&
        element(
          'extLst',
          undefined,
          `<ext uri="${ALT_ID}" xmlns:x14="${NEW}">${element('x14:table', alt)}</ext>`
        )
    )
  );
};

// A part with cells that are connected to XML, each of them as a table of one cell
const singleCellsXml = tables =>
  HEAD +
  element(
    'singleXmlCells',
    {xmlns: MAIN},
    tables
      .filter(({columns}) => columns.length && columns[0].xml)
      .map(
        ({id, range, columns: [{attributes, uniqueName, xml}], attributes: {connectionId = 0}}) =>
          element(
            'singleXmlCell',
            {id, r: cellOf(range[0], range[2]), connectionId},
            element(
              'xmlCellPr',
              {id: attributes.id, uniqueName},
              element('xmlPr', {
                mapId: xml.mapId,
                xpath: xml.xpath,
                xmlDataType: xml.xmlDataType,
              })
            )
          )
      )
  );

module.exports = {readTables, tableXml, singleCellsXml, XML_TYPES};
