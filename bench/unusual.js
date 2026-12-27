// More work for speed.js, that the other libraries of cases.js do not do: zips that no engine takes, and streams
const {Readable, Writable} = require('stream');
const {ROWS, asValues} = require('./data');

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
};
