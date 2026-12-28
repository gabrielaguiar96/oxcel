/* global ExcelJS, Blob */
// ExcelJS is a global injected by `./dist/exceljs.js` during jasmine's setup

'use strict';

function unexpectedError(done) {
  return function(error) {
    // eslint-disable-next-line no-console
    console.error('Error Caught', error.message, error.stack);
    expect(true).toEqual(false);
    done();
  };
}

describe('ExcelJS', () => {
  it('should read and write xlsx via binary buffer', done => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');

    ws.getCell('A1').value = 'Hello, World!';
    ws.getCell('A2').value = 7;

    wb.xlsx
      .writeBuffer()
      .then(buffer => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.load(buffer).then(() => {
          const ws2 = wb2.getWorksheet('blort');
          expect(ws2).toBeTruthy();

          expect(ws2.getCell('A1').value).toEqual('Hello, World!');
          expect(ws2.getCell('A2').value).toEqual(7);
          done();
        });
      })
      .catch(error => {
        throw error;
      })
      .catch(unexpectedError(done));
  });
  it('should read and write xlsx via base64 buffer', done => {
    const options = {
      base64: true,
    };
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');

    ws.getCell('A1').value = 'Hello, World!';
    ws.getCell('A2').value = 7;

    wb.xlsx
      .writeBuffer(options)
      .then(buffer => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.load(buffer.toString('base64'), options).then(() => {
          const ws2 = wb2.getWorksheet('blort');
          expect(ws2).toBeTruthy();

          expect(ws2.getCell('A1').value).toEqual('Hello, World!');
          expect(ws2.getCell('A2').value).toEqual(7);
          done();
        });
      })
      .catch(error => {
        throw error;
      })
      .catch(unexpectedError(done));
  });
  it('should write csv via buffer', done => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');

    ws.getCell('A1').value = 'Hello, World!';
    ws.getCell('B1').value = 'What time is it?';
    ws.getCell('A2').value = 7;
    ws.getCell('B2').value = '12pm';

    wb.csv
      .writeBuffer()
      .then(buffer => {
        expect(buffer.toString()).toEqual(
          '"Hello, World!",What time is it?\n7,12pm'
        );
        done();
      })
      .catch(error => {
        throw error;
      })
      .catch(unexpectedError(done));
  });

  // a small PNG
  const PNG =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  const full = () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');
    for (let row = 1; row < 2000; row++) ws.addRow([`text ${row} é 😀`, row, new Date(Date.UTC(2020, 0, row))]);
    ws.getCell('A1').note = 'a note';
    ws.getCell('A2').font = {bold: true};
    ws.addImage(wb.addImage({base64: `data:image/png;base64,${PNG}`, extension: 'png'}), 'E2:F4');
    return wb;
  };
  const check = async (data, options) => {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(data, options);
    const ws = wb.getWorksheet('blort');
    expect(ws.rowCount).toEqual(1999);
    expect(ws.getCell('A1999').value).toEqual('text 1999 é 😀');
    expect(ws.getCell('C1999').value).toEqual(new Date(Date.UTC(2020, 0, 1999)));
    expect(ws.getCell('A1').note).toBeTruthy();
    expect(ws.getCell('A2').font.bold).toEqual(true);
    expect(ws.getImages().length).toEqual(1);
    expect(wb.getImage(0).buffer.toString('base64')).toEqual(PNG);
  };

  it('should keep a note, a picture and a style', done => {
    full()
      .xlsx.writeBuffer()
      .then(check)
      .then(done)
      .catch(unexpectedError(done));
  });
  it('should take the options of the zip', done => {
    const all = [
      {compression: 'STORE'},
      {compression: 'DEFLATE', compressionOptions: {level: 9}},
      {compression: 'DEFLATE', streamFiles: true, comment: 'mine', platform: 'UNIX'},
    ];
    Promise.all(
      all.map(zip =>
        full()
          .xlsx.writeBuffer({zip})
          .then(check)
      )
    )
      .then(() => done())
      .catch(unexpectedError(done));
  });
  it('should read an ArrayBuffer and a Blob', done => {
    full()
      .xlsx.writeBuffer()
      .then(buffer => {
        const bytes = new Uint8Array(buffer);
        return check(bytes.buffer).then(() => check(new Blob([bytes])));
      })
      .then(done)
      .catch(unexpectedError(done));
  });
  it('should give an error for what is no zip', done => {
    new ExcelJS.Workbook().xlsx
      .load(new Uint8Array([1, 2, 3, 4]).buffer)
      .then(() => 'no error', error => error.message)
      .then(message => {
        expect(message).toContain('Can\'t find end of central directory : is this a zip file ?');
        done();
      });
  });
  it('should stop at the size that a file says, also if it is a lie', done => {
    full()
      .xlsx.writeBuffer()
      .then(buffer => {
        // 100 bytes for each part, in the directory
        const bytes = new Uint8Array(buffer);
        for (let i = 0; i < bytes.length - 46; i++) {
          if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 1 && bytes[i + 3] === 2) {
            bytes.set([100, 0, 0, 0], i + 24);
          }
        }
        return new ExcelJS.Workbook().xlsx.load(bytes.buffer);
      })
      .then(() => 'no error', error => error.message)
      .then(message => {
        expect(message).toContain('uncompressed data size mismatch');
        done();
      });
  });
});
