// The `buffer` of the files in dist/ gives what the one of Node gives
const {expect} = require('chai');
const {Buffer: Bytes} = require('../../scripts/browser-buffer');

const TEXTS = ['', 'a', 'São Paulo', '\ufeffwith a mark', '€ and 😀', 'half \ud83d of one', '<c r="A1"><v>1</v></c>', 'x'.repeat(5000), 'é😀'.repeat(3000)];

describe('the buffer of a browser', () => {
  it('writes and reads a text as Node does', () => {
    TEXTS.forEach(text => {
      const good = Buffer.from(text);
      const bytes = Bytes.from(text);
      expect(Bytes.isBuffer(bytes)).to.equal(true);
      expect(good.equals(bytes)).to.equal(true);
      [undefined, 'utf8', 'utf-8', 'latin1', 'hex', 'base64'].forEach(encoding => {
        [[], [1], [1, 9], [0, 1e6], [5, 2]].forEach(range => {
          expect(bytes.toString(encoding, ...range), `${encoding} ${range}`).to.equal(good.toString(encoding, ...range));
        });
      });
      expect(bytes.utf8Slice()).to.equal(good.toString());
      expect(bytes.latin1Slice()).to.equal(good.toString('latin1'));
      expect(bytes.latin1Slice(1, 4)).to.equal(good.toString('latin1', 1, 4));
    });
    expect(Buffer.from('e1e9', 'hex').equals(Bytes.from('e1e9', 'hex'))).to.equal(true);
    expect([...Bytes.from([1, 2])]).to.deep.equal([1, 2]);
  });

  it('reads bytes that are not UTF-8 as Node does', () => {
    [[0xff], [0xc3], [65, 0xe2, 0x82], [0xed, 0xa0, 0x80, 66], [0xf0, 0x9f, 0x98], [0xc0, 0x80]].forEach(list => {
      const long = [...list, ...new Array(40).fill(97)];
      [list, long].forEach(all => expect(Bytes.from(all).toString()).to.equal(Buffer.from(all).toString()));
    });
  });

  it('finds a text as Node does', () => {
    const text = '</si><si></is><sheetData></c><c></sheetData</sheetData><xhi></sheetData>';
    const good = Buffer.from(text);
    const bytes = Bytes.from(text);
    ['</si>', '</is>', '</c>', '</sheetData>', '<sheetData', 'xhi', '<', 'hh', 'more', `${text}h`].forEach(value => {
      for (let from = 0; from <= text.length + 1; from++) {
        expect(bytes.indexOf(value, from, 'latin1'), `${value} ${from}`).to.equal(good.indexOf(value, from, 'latin1'));
      }
      expect(bytes.indexOf(value)).to.equal(good.indexOf(value));
      expect(bytes.lastIndexOf(value, text.length - 1, 'latin1')).to.equal(good.lastIndexOf(value, text.length - 1, 'latin1'));
    });
    expect(bytes.indexOf(62, 9)).to.equal(good.indexOf(62, 9));
  });
});
