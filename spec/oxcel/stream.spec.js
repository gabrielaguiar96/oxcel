const fs = require('fs');
const os = require('os');
const path = require('path');

const ExcelJS = verquire('exceljs');

describe('WorkbookReader', () => {
  // The original loses the entries after the first sheet when the zip parser ends while the
  // reader is still busy. It depends on timing, so this repeats it.
  it('reads the shared strings that come after the sheets', async function() {
    this.timeout(20000);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-'));
    for (let i = 0; i < 25; i++) {
      const filename = path.join(dir, `${i}.xlsx`);
      const writer = new ExcelJS.stream.xlsx.WorkbookWriter({filename, useSharedStrings: true});
      writer.addWorksheet('data').addRow(['a', 'b']);
      await writer.commit();

      const rows = [];
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(filename, {
        sharedStrings: 'cache',
        worksheets: 'emit',
      });
      for await (const worksheet of reader) {
        for await (const row of worksheet) rows.push(row.values.slice(1));
      }
      expect(rows).to.deep.equal([['a', 'b']]);
    }
  });
});
