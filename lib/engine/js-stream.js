/* eslint-disable max-classes-per-file */
// Reads a sheet or the shared strings of a zip while the bytes come. The JavaScript engine has
// the same rules as native/src/stream.rs. See types.js for the blocks that it gives.
const zlib = require('zlib');
const {readRows, readStrings, prefixOf} = require('./js-read');
const {Refusal} = require('./types');

const NOTHING = Buffer.alloc(0);

// Bytes to unpack at a time: they can become 1000 times as many
const INPUT = 1 << 16;
// XML that may wait for the end of a row or string. A longer one goes to the parser of ExcelJS
const MOST = 1 << 25;

// zlib that says how many bytes it took: only this tells where some files in a zip end
class Inflater {
  constructor(isStored) {
    this.isStored = isStored;
    this.chunks = [];
    if (isStored) return;
    this.zlib = zlib.createInflateRaw({chunkSize: 1 << 17});
    this.zlib.on('data', chunk => this.chunks.push(chunk));
    this.zlib.on('error', error => this.settle(error));
    this.zlib.on('end', () => {
      this.isEnd = true;
      this.settle();
    });
  }

  settle(error) {
    const {waiting} = this;
    this.waiting = null;
    if (waiting) waiting(error);
  }

  // `bytes` without a byte says that there are no more. Gives {used, isEnd, data}
  async read(bytes) {
    if (this.isStored) return {used: bytes.length, isEnd: !bytes.length, data: bytes};
    bytes = bytes.subarray(0, INPUT);
    const before = this.zlib.bytesWritten;
    await new Promise((resolve, reject) => {
      this.waiting = error => (error ? reject(error) : resolve());
      if (bytes.length) this.zlib.write(bytes, () => this.settle());
      else this.zlib.end();
    });
    const data = this.chunks.length === 1 ? this.chunks[0] : Buffer.concat(this.chunks);
    this.chunks = [];
    return {used: this.zlib.bytesWritten - before, isEnd: !!this.isEnd, data};
  }
}

// for a file that no engine reads: all of it is `after`
class TextReader {
  constructor(isStored) {
    this.inflater = new Inflater(isStored);
  }

  async read(bytes) {
    const {used, isEnd, data} = await this.inflater.read(bytes);
    return {used, isEnd, after: data};
  }

  stop() {}
}

const isSpace = byte => byte === 32 || (byte >= 9 && byte <= 13);
const endsName = byte => byte === undefined || isSpace(byte) || byte === 62 || byte === 47;

class Reader {
  constructor(isSheet, isStored) {
    this.isSheet = isSheet;
    this.inflater = new Inflater(isStored);
    this.place = 'head'; // then 'items' and 'text', or 'nowhere'
    this.xml = NOTHING;
    this.seen = 0; // no item ends before this place in `xml`
    this.lastRow = 0;
  }

  async read(bytes) {
    const {used, isEnd, data} = await this.inflater.read(bytes);
    if (this.place === 'nowhere') return {used, isEnd};
    this.xml = this.xml.length ? Buffer.concat([this.xml, data]) : data;
    const block = {used, isEnd, before: null, sheet: null, strings: null, xml: null, after: null};
    if (this.place === 'head') this.head(block);
    if (this.place === 'items') this.items(block);
    if (this.xml.length > MOST) this.place = 'text';
    if (this.place === 'text' || isEnd) block.after = this.take(this.xml.length);
    return block;
  }

  // nobody wants the blocks any more
  stop() {
    this.place = 'nowhere';
    this.xml = NOTHING;
  }

  take(count) {
    const bytes = this.xml.subarray(0, count);
    this.xml = this.xml.subarray(count);
    return bytes.length ? bytes : null;
  }

  head(block) {
    const {xml, isSheet} = this;
    const isXml = xml[0] === 60 || (xml[0] === 0xef && xml[3] === 60);
    if (!isXml) {
      if (xml.length > 3) this.place = 'text';
      return;
    }
    const tag = isSheet ? '<sheetData' : '<si';
    let at = -1;
    do {
      at = xml.indexOf(tag, at + 1, 'latin1');
    } while (at >= 0 && !endsName(xml[at + tag.length]));
    const odd = xml.indexOf('<!', 0, 'latin1');
    if (odd >= 0 && (at < 0 || odd < at)) {
      this.place = 'text';
      return;
    }
    if (at < 0) {
      if (prefixOf(xml, tag.slice(1))) {
        this.place = 'text';
        return;
      }
      // a tag may be cut
      block.before = this.take(xml.lastIndexOf(60));
      return;
    }
    if (isSheet) {
      const end = xml.indexOf(62, at);
      if (end < 0) return;
      // <sheetData/> or something else that is not for us
      if (!xml.subarray(at + tag.length, end).every(isSpace)) {
        this.place = 'text';
        return;
      }
      at = end + 1;
    }
    block.before = this.take(at);
    this.place = 'items';
  }

  // takes all the rows or strings that are complete
  items(block) {
    const {xml, isSheet} = this;
    const item = isSheet ? '</row>' : '</si>';
    const end = isSheet ? '</sheetData>' : '</sst>';
    // these may be cut at the end of the last block
    const from = Math.max(0, this.seen - end.length);
    const last = xml.indexOf(end, from, 'latin1');
    let to = last;
    if (last < 0) {
      to = xml.lastIndexOf(item, undefined, 'latin1');
      if (to < from) {
        this.seen = xml.length;
        return;
      }
      to += item.length;
    }
    try {
      if (isSheet) {
        block.sheet = readRows(xml, 0, to, {isStream: true, after: this.lastRow});
        const {rows} = block.sheet;
        if (rows.length) this.lastRow = rows[rows.length - 1];
      } else {
        const strings = readStrings(xml.toString('utf8', 0, to));
        if (/\S/.test(strings.head + strings.tail)) throw new Refusal('text between the strings');
        block.strings = strings.strings;
        block.xml = strings.xml;
      }
    } catch (error) {
      if (!(error instanceof Refusal)) throw error;
      this.place = 'text';
      return;
    }
    this.take(to);
    this.seen = this.xml.length;
    if (last >= 0) this.place = 'text';
  }
}

module.exports = (isSheet, isStored) => new Reader(isSheet, isStored);
module.exports.Inflater = Inflater;
module.exports.TextReader = TextReader;
