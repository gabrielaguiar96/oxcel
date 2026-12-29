// An .ods made by hand, with only what a test needs
const JSZip = require('jszip');

const OASIS = 'urn:oasis:names:tc:opendocument:xmlns:';
const NAMESPACES = {
  office: 'office',
  style: 'style',
  text: 'text',
  table: 'table',
  draw: 'drawing',
  fo: 'xsl-fo-compatible',
  number: 'datastyle',
  svg: 'svg-compatible',
  config: 'config',
  meta: 'meta',
};
const namespaces = [
  ...Object.entries(NAMESPACES).map(([prefix, name]) => `xmlns:${prefix}="${OASIS}${name}:1.0"`),
  `xmlns:of="${OASIS}of:1.2"`,
  'xmlns:xlink="http://www.w3.org/1999/xlink"',
  'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"',
].join(' ');

const MIME = 'application/vnd.oasis.opendocument.spreadsheet';

const documentOf = (name, inside) => `<?xml version="1.0"?><office:document-${name} ${namespaces}>${inside}</office:document-${name}>`;

// `sheets` is {name: the XML of its rows}, or all that is in the element of the workbook
const odsFile = async ({sheets = {}, styles = '', numbers = '', book = '', after = '', parts = {}, mime = MIME, isLast = false} = {}) => {
  const tables =
    typeof sheets === 'string'
      ? sheets
      : Object.entries(sheets)
          .map(([name, rows]) => `<table:table table:name="${name}">${rows}</table:table>`)
          .join('');
  const all = {
    'content.xml': documentOf(
      'content',
      `<office:automatic-styles>${numbers}${styles}</office:automatic-styles>` +
        `<office:body><office:spreadsheet>${book}${tables}${after}</office:spreadsheet></office:body>`
    ),
    ...parts,
  };
  const zip = new JSZip();
  if (mime && !isLast) zip.file('mimetype', mime, {compression: 'STORE'});
  Object.entries(all).forEach(([name, content]) => zip.file(name, content));
  if (mime && isLast) zip.file('mimetype', mime);
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

const attributesOf = attributes =>
  Object.entries(attributes)
    .map(([name, value]) => ` ${name}="${value}"`)
    .join('');
const row = (...cells) => `<table:table-row>${cells.join('')}</table:table-row>`;
const cell = (attributes, inside = '') => `<table:table-cell${attributesOf(attributes)}>${inside}</table:table-cell>`;
const number = (value, more = {}) => cell({'office:value-type': 'float', 'office:value': value, ...more});
const text = (inside, more = {}) => cell({'office:value-type': 'string', ...more}, `<text:p>${inside}</text:p>`);
const formula = (value, result = 1) =>
  number(result, {
    'table:formula': value.replace(/"/g, '&quot;').replace(/</g, '&lt;'),
  });

module.exports = {
  odsFile,
  documentOf,
  row,
  cell,
  number,
  text,
  formula,
  MIME,
};
