// What a file is that is no Excel file, for the error. A person who sends one often does not know
const {piecesOf} = require('./csv');

const HEAD = 4096;

const AGAIN = 'Open it in Excel, save it as .xlsx and try again';
const MESSAGES = {
  empty: 'The file is empty',
  ods: `This is an OpenDocument file (.ods). ${AGAIN}`,
  xlsb: `This is a binary workbook (.xlsb). ${AGAIN}`,
  html: `This is a web page (HTML), whatever the name of the file says. ${AGAIN}`,
  xml: `This is an XML Spreadsheet 2003, whatever the name of the file says. ${AGAIN}`,
  text: "This is a text and not an Excel file. If it is a CSV, readRows needs the option format: 'csv'",
};

const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
const XLSB = 'xl/workbook.bin';

// The names in a zip are not compressed, and it has them twice
const has = (source, name) => {
  let last = Buffer.alloc(0);
  for (const piece of piecesOf(source)) {
    const all = Buffer.concat([last, piece]);
    if (all.includes(name)) return true;
    last = all.slice(-name.length);
  }
  return false;
};

const textOf = head => {
  if (head[0] === 0xff && head[1] === 0xfe) return head.toString('utf16le', 2);
  // the swap needs whole letters
  if (head[0] === 0xfe && head[1] === 0xff) return Buffer.from(head.slice(2, head.length - (head.length % 2))).swap16().toString('utf16le');
  return head.toString('latin1').replace(/^\xef\xbb\xbf/, '');
};

const kindOf = source => {
  const {value} = piecesOf(source).next();
  if (!value) return 'empty';
  const head = value.slice(0, HEAD);
  if (head.toString('latin1', 0, 2) === 'PK') {
    // it is the first part, and not compressed
    if (head.includes(ODS)) return 'ods';
    return has(source, XLSB) ? 'xlsb' : undefined;
  }
  const text = textOf(head);
  if (/^\s*</.test(text)) {
    if (/<(?:html|head|body|table)[\s>]/i.test(text)) return 'html';
    return text.includes('urn:schemas-microsoft-com:office:spreadsheet') ? 'xml' : undefined;
  }
  // eslint-disable-next-line no-control-regex
  return /[\x00-\x08\x0e-\x1f]|^(?:%PDF|\{\\rtf)/.test(text) ? undefined : 'text';
};

// `error` is that of the reader, and `source` a path or the bytes
const explain = (error, source) => {
  // it says already what is wrong
  if (!error || error.code || error.part) return error;
  const kind = kindOf(source);
  return kind ? new Error(MESSAGES[kind]) : error;
};

module.exports = {explain};
