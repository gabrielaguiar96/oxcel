const fs = require('fs');

const exists = path => new Promise(resolve => fs.exists(path, resolve));

describe('ExcelJS', () => {
  describe('dist folder', () => {
    it('should include LICENSE', async () => {
      expect(await exists('./dist/LICENSE')).to.be.true()
    });
    it('should include exceljs.js', async () => {
      expect(await exists('./dist/exceljs.js')).to.be.true()
    });
    it('should include exceljs.min.js', async () => {
      expect(await exists('./dist/exceljs.min.js')).to.be.true()
    });
    it('should include exceljs.bare.js', async () => {
      expect(await exists('./dist/exceljs.bare.js')).to.be.true()
    });
    it('should include exceljs.bare.min.js', async () => {
      expect(await exists('./dist/exceljs.bare.min.js')).to.be.true()
    });
    it('should include exceljs.formats.min.js, that also has the .ods and the .xlsb', async () => {
      expect(await exists('./dist/exceljs.formats.min.js')).to.be.true()
      const files = ['ods/libreoffice.ods', `xlsb/${fs.readdirSync('./spec/oxcel/data/xlsb').find(name => name.endsWith('.xlsb'))}`];
      for (const file of files.map(name => fs.readFileSync(`./spec/oxcel/data/${name}`))) {
        const load = async name => {
          const {Workbook} = require(`../../dist/${name}`); // eslint-disable-line import/no-dynamic-require
          const workbook = new Workbook();
          await workbook.xlsx.load(file);
          return workbook.worksheets.length;
        };
        expect(await load('exceljs.formats.min.js')).to.be.above(0);
        const {message} = await load('exceljs.min.js').catch(error => error);
        expect(message).to.include('exceljs.formats.min.js does');
      }
    });
    it('should include es5/index', async () => {
      expect(await exists('./dist/es5/index.js')).to.be.true()
    });
  });
});