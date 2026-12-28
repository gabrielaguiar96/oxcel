// The parts of an .xlsb are lists of records: a number, the size, and the bytes. MS-XLSB 2.1.4
// the Buffer of a browser is slow with these
const decoder =
  process.browser && typeof TextDecoder !== 'undefined'
    ? new TextDecoder('utf-16le', {ignoreBOM: true})
    : undefined;
const textOf = (bytes, from, to) =>
  decoder ? decoder.decode(bytes.subarray(from, to)) : bytes.toString('utf16le', from, to);

class BadRecord extends Error {}

// The fields of a record, one after the other. Some programs leave out the last ones, and then they are empty:
// a field that is only half there is an error
class Fields {
  constructor(bytes, from = 0, to = bytes.length) {
    this.bytes = bytes;
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
    this.at = from;
    this.end = to;
  }

  take(size) {
    const {at} = this;
    if (size > this.end - at) throw new BadRecord('a record is cut');
    this.at = at + size;
    return at;
  }

  get left() {
    return this.end - this.at;
  }

  u8() {
    return this.at === this.end ? 0 : this.bytes[this.take(1)];
  }

  u16() {
    // the first versions of the format had some of them in one byte
    if (this.left < 2) return this.u8();
    return this.view.getUint16(this.take(2), true);
  }

  i16() {
    return this.at === this.end ? 0 : this.view.getInt16(this.take(2), true);
  }

  u32() {
    return this.at === this.end ? 0 : this.view.getUint32(this.take(4), true);
  }

  // how many things of at least `size` bytes come next. A wrong number must not take all of the memory
  count(size) {
    const count = this.u32();
    if (count * size > this.left) throw new BadRecord('a record is cut');
    return count;
  }

  i32() {
    return this.at === this.end ? 0 : this.view.getInt32(this.take(4), true);
  }

  f64() {
    return this.at === this.end ? 0 : this.view.getFloat64(this.take(8), true);
  }

  // `count` characters of two bytes
  chars(count) {
    const from = this.take(count * 2);
    return textOf(this.bytes, from, from + count * 2);
  }

  text() {
    return this.chars(this.u32());
  }

  // undefined if there is none, which is not the same as an empty one. `after` is for the last fields of a record
  textOrNone() {
    if (this.at === this.end) return undefined;
    const count = this.u32();
    return count === 0xffffffff ? undefined : this.chars(count);
  }

  guid() {
    const hex = (value, size) => value.toString(16).toUpperCase().padStart(size, '0');
    const start = [hex(this.u32(), 8), hex(this.u16(), 4), hex(this.u16(), 4)];
    const rest = Array.from({length: 8}, () => hex(this.u8(), 2)).join('');
    return `{${start.join('-')}-${rest.slice(0, 4)}-${rest.slice(4)}}`;
  }

  // [first row, last row, first column, last column], from 0
  range() {
    return [this.u32(), this.u32(), this.u32(), this.u32()];
  }

  slice(size) {
    const from = this.take(size);
    return this.bytes.subarray(from, from + size);
  }
}

// Calls `call(type, fields)` for each record. All of them get the same `fields`
const eachRecord = (bytes, call) => {
  const fields = new Fields(bytes);
  const {length} = bytes;
  for (let at = 0; at < length; ) {
    let type = bytes[at++];
    if (type > 127) type = (type & 127) | ((bytes[at++] & 127) << 7);
    let size = 0;
    for (let shift = 0; shift < 28; shift += 7) {
      const byte = bytes[at++];
      size |= (byte & 127) << shift;
      if (byte < 128) break;
    }
    // `at` is over the end too if the number is cut
    if (at + size > length) throw new BadRecord('a record is cut');
    fields.at = at;
    fields.end = at + size;
    call(type, fields);
    at += size;
  }
};

module.exports = {Fields, eachRecord, BadRecord};
