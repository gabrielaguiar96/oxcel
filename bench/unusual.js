// More work for speed.js, that the other libraries of cases.js do not do: zips and XML that no engine takes, streams, and CSV
const {Readable, Writable} = require('stream');
const {read} = require('./cases');
const {ROWS, headers, asText, asValues} = require('./data');

const generate = async (ExcelJS, rows, options) => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  rows.forEach(row => sheet.addRow(row));
  return book.xlsx.writeBuffer(options);
};

module.exports = {
  // What no engine does, but zip-builder.js: an option that only it knows
  zipWrite: {
    prepare: () => asValues().slice(0, ROWS / 4),
    run: (ExcelJS, rows) => generate(ExcelJS, rows, {zip: {comment: 'x'}}),
  },

  // and zip-reader.js: a file with something before the zip
  zipRead: {
    prepare: async ExcelJS => Buffer.concat([Buffer.from('before'), await generate(ExcelJS, asValues().slice(0, ROWS / 4))]),
    run: async (ExcelJS, bytes) => {
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(bytes);
      if (book.worksheets[0].rowCount !== ROWS / 4) throw new Error('not all rows');
      return book;
    },
  },

  // The file of `read` with a comment in each part, as if another program wrote it. The engines and the fast parser
  // leave it to the parser that reads all XML
  comments: {
    prepare: async (ExcelJS, bytes) => {
      // the package.json of this folder is only for the other libraries
      // eslint-disable-next-line node/no-extraneous-require
      const zip = await require('jszip').loadAsync(bytes);
      for (const {name} of zip.file(/(?:sheet1|sharedStrings|styles)\.xml$/)) {
        const xml = await zip.file(name).async('string'); // eslint-disable-line no-await-in-loop
        zip.file(name, xml.replace(/<(?:sheetData|sst|styleSheet)\b[^>]*>/, '$&<!-- x -->'));
      }
      return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
    },
    run: read.run,
  },

  streamWrite: {
    prepare: asValues,
    run: async (ExcelJS, rows) => {
      let size = 0;
      const stream = new Writable({
        write(chunk, encoding, callback) {
          size += chunk.length;
          setImmediate(callback);
        },
      });
      const book = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      const sheet = book.addWorksheet('Data');
      for (const row of rows) {
        if (sheet.addRow(row).commit() === false) await book.waitForDrain(); // eslint-disable-line no-await-in-loop
      }
      await book.commit();
      return size;
    },
  },

  streamRead: {
    prepare: ExcelJS => generate(ExcelJS, asValues()),
    run: async (ExcelJS, bytes) => {
      const chunks = [];
      for (let i = 0; i < bytes.length; i += 65536) chunks.push(bytes.subarray(i, i + 65536));
      let count = 0;
      for await (const sheet of new ExcelJS.stream.xlsx.WorkbookReader(Readable.from(chunks))) {
        for await (const row of sheet) count += row.cellCount ? 1 : 0;
      }
      if (count !== ROWS) throw new Error(`${count} rows`);
      return count;
    },
  },

  // Texts, numbers and dates, some in quotes, in pieces as those of a file
  csvRead: {
    prepare: () => {
      const inQuotes = text => (text.includes('e') ? `"${text}"` : text);
      const text = Buffer.from([headers, ...asText()].map(row => row.map(inQuotes).join(',')).join('\r\n'));
      return Array.from({length: Math.ceil(text.length / 65536)}, (_, i) => text.slice(i * 65536, (i + 1) * 65536));
    },
    run: async (ExcelJS, pieces) => {
      const sheet = await new ExcelJS.Workbook().csv.read(Readable.from(pieces));
      if (sheet.rowCount !== ROWS + 1) throw new Error(`${sheet.rowCount} rows`);
      return sheet;
    },
  },

  // the first lap also makes the workbook
  csvWrite: {
    prepare: () => ({rows: asValues()}),
    run: async (ExcelJS, input) => {
      if (!input.book) {
        input.book = new ExcelJS.Workbook();
        input.book.addWorksheet('Data').addRows(input.rows);
      }
      return input.book.csv.writeBuffer();
    },
  },
};
