// Many rich texts in a row: the Rust engine once dropped them before they were packed, and then the
// original code had to write the file.
const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

describe('many rich texts', () => {
  const font = {name: 'Arial Unicode MS', size: 11, family: 2, charset: 1, color: {argb: 'FF102030'}};
  // short texts with long fonts
  const richText = i => ({richText: ['Row', ` ${i}`, ' é', ' 日', '本', ' 😀'].map(text => ({font, text}))});

  // all rich, and rich ones between normal ones
  [1, 7].forEach(step =>
    it(`are written by the engine, one in ${step}`, async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('a');
      const count = 6000 * step;
      for (let i = 1; i <= count; i++) sheet.addRow([i % step ? `Text ${i}` : richText(i)]);
      let failed;
      const pack = engine && engine.write;
      if (pack) {
        engine.write = (...args) =>
          pack.apply(engine, args).catch(error => {
            failed = error;
            throw error;
          });
      }
      let buffer;
      try {
        buffer = await workbook.xlsx.writeBuffer();
      } finally {
        if (pack) engine.write = pack;
      }
      expect(failed).to.equal(undefined);
      const copy = new ExcelJS.Workbook();
      await copy.xlsx.load(buffer);
      const read = copy.getWorksheet('a');
      for (let i = 1; i <= count; i += 97) {
        const {value} = read.getCell(i, 1);
        expect(value.richText ? value.richText.map(({text}) => text).join('') : value).to.equal(
          i % step ? `Text ${i}` : `Row ${i} é 日本 😀`
        );
      }
    }).timeout(20000)
  );
});
