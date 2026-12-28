/* eslint-disable no-mixed-operators */
// The container of the old Office files (MS-CFB), a small disk in a file. A workbook with a password is in one too.
// Rust reads the one of an .xls. This is for the few streams of such a workbook, also in a browser
const MAGIC = Buffer.from('d0cf11e0a1b11ae1', 'hex');
const END = 0xfffffffe;
const FREE = 0xffffffff;
const FAT = 0xfffffffd;
const DIFAT = 0xfffffffc;
const SECTOR = 512;
const MINI = 64;
// a shorter stream is in a stream that many share
const CUTOFF = 4096;
const ENTRY = 128;
const IN_HEADER = 109;
const PER_SECTOR = SECTOR / 4;

const damaged = () => new Error('The file is damaged: its container ends too early or is not in order');

// {name: function that gives the bytes}, of the streams that are not in a folder
const read = bytes => {
  const u32 = at => {
    if (at + 4 > bytes.length) throw damaged();
    return bytes.readUInt32LE(at);
  };
  if (bytes.length < SECTOR || !bytes.slice(0, 8).equals(MAGIC)) throw damaged();
  const shift = bytes.readUInt16LE(30);
  if (shift !== 9 && shift !== 12) throw damaged();
  const size = 2 ** shift;
  const count = Math.ceil(bytes.length / size);
  const sector = id => bytes.slice((id + 1) * size, (id + 2) * size);

  // where the sectors of the FAT are
  const places = [];
  for (let i = 0; i < IN_HEADER; i++) places.push(u32(76 + i * 4));
  let next = u32(68);
  for (let i = u32(72); i > 0 && next < count; i--) {
    if (places.length > count + IN_HEADER) throw damaged();
    const at = (next + 1) * size;
    for (let k = 0; k < size / 4 - 1; k++) places.push(u32(at + k * 4));
    next = u32(at + size - 4);
  }
  const nextOf = id => {
    const place = places[Math.floor(id / (size / 4))];
    if (place === undefined || place >= count) throw damaged();
    return u32((place + 1) * size + (id % (size / 4)) * 4);
  };
  const chain = (start, following, most) => {
    const list = [];
    for (let id = start; id !== END; id = following(id)) {
      if (id >= most || list.length >= most) throw damaged();
      list.push(id);
    }
    return list;
  };
  const whole = start => Buffer.concat(chain(start, nextOf, count).map(sector));

  const folder = whole(u32(48));
  const entries = [];
  for (let at = 0; at + ENTRY <= folder.length; at += ENTRY) {
    const length = Math.min(folder.readUInt16LE(at + 64), 64);
    entries.push({
      name: folder.toString('utf16le', at, at + Math.max(length - 2, 0)),
      type: folder[at + 66],
      left: folder.readUInt32LE(at + 68),
      right: folder.readUInt32LE(at + 72),
      child: folder.readUInt32LE(at + 76),
      start: folder.readUInt32LE(at + 116),
      size: folder.readUInt32LE(at + 120),
    });
  }
  const [root] = entries;
  if (!root) throw damaged();

  let mini;
  const take = ({start, size: length}) => {
    if (!length) return Buffer.alloc(0);
    if (length > bytes.length) throw damaged();
    let all;
    if (length >= CUTOFF) {
      all = whole(start);
    } else {
      if (!mini) mini = {data: whole(root.start), table: whole(u32(60))};
      const {data, table} = mini;
      const most = Math.min(data.length / MINI, table.length / 4);
      const ids = chain(start, id => table.readUInt32LE(id * 4), most);
      all = Buffer.concat(ids.map(id => data.slice(id * MINI, (id + 1) * MINI)));
    }
    if (all.length < length) throw damaged();
    return all.slice(0, length);
  };

  const streams = new Map();
  const seen = new Set();
  const waiting = [root.child];
  while (waiting.length) {
    const id = waiting.pop();
    const entry = entries[id];
    if (entry && !seen.has(id)) {
      seen.add(id);
      if (entry.type === 2) streams.set(entry.name, () => take(entry));
      waiting.push(entry.left, entry.right);
    }
  }
  return streams;
};

const roundUp = (size, unit) => Math.ceil(size / unit);

// A container with some streams, whose names must come in order: the shorter one first
const write = streams => {
  const small = streams.filter(({data}) => data.length < CUTOFF);
  const big = streams.filter(({data}) => data.length >= CUTOFF);
  const miniTable = [];
  small.forEach(stream => {
    const length = roundUp(stream.data.length, MINI);
    stream.start = length ? miniTable.length : END;
    for (let i = 1; i <= length; i++) miniTable.push(i === length ? END : miniTable.length + 1);
  });
  const parts = {
    folder: roundUp((streams.length + 1) * ENTRY, SECTOR),
    miniTable: roundUp(miniTable.length * 4, SECTOR),
    mini: roundUp(miniTable.length * MINI, SECTOR),
  };
  const data = big.reduce((sum, stream) => sum + roundUp(stream.data.length, SECTOR), 0);
  const others = parts.folder + parts.miniTable + parts.mini + data;
  let fats = 0;
  let difats = 0;
  for (;;) {
    const needed = roundUp(others + fats + difats, PER_SECTOR);
    const more = roundUp(Math.max(needed - IN_HEADER, 0), PER_SECTOR - 1);
    if (needed === fats && more === difats) break;
    fats = needed;
    difats = more;
  }

  const out = Buffer.alloc((1 + fats + difats + others) * SECTOR);
  const at = id => (id + 1) * SECTOR;
  let used = 0;
  // the next `length` sectors, as a chain in the FAT
  const mark = (id, value) => out.writeUInt32LE(value, at(Math.floor(id / PER_SECTOR)) + (id % PER_SECTOR) * 4);
  const reserve = (length, sign) => {
    const start = used;
    for (let i = 1; i <= length; i++, used++) mark(used, sign || (i === length ? END : used + 1));
    return length ? start : END;
  };
  reserve(fats, FAT);
  const difatAt = reserve(difats, DIFAT);
  const folderAt = reserve(parts.folder);
  const miniTableAt = reserve(parts.miniTable);
  const miniAt = reserve(parts.mini);
  big.forEach(stream => {
    stream.start = reserve(roundUp(stream.data.length, SECTOR));
    stream.data.copy(out, at(stream.start));
  });
  for (let id = used; id < fats * PER_SECTOR; id++) mark(id, FREE);

  MAGIC.copy(out);
  out.writeUInt16LE(0x3e, 24);
  out.writeUInt16LE(3, 26);
  out.writeUInt16LE(0xfffe, 28);
  out.writeUInt16LE(9, 30);
  out.writeUInt16LE(6, 32);
  out.writeUInt32LE(fats, 44);
  out.writeUInt32LE(folderAt, 48);
  out.writeUInt32LE(CUTOFF, 56);
  out.writeUInt32LE(miniTableAt, 60);
  out.writeUInt32LE(parts.miniTable, 64);
  out.writeUInt32LE(difats ? difatAt : END, 68);
  out.writeUInt32LE(difats, 72);
  for (let i = 0; i < IN_HEADER; i++) out.writeUInt32LE(i < fats ? i : FREE, 76 + i * 4);
  for (let i = 0; i < difats; i++) {
    const start = at(difatAt + i);
    for (let k = 0; k < PER_SECTOR - 1; k++) {
      const id = IN_HEADER + i * (PER_SECTOR - 1) + k;
      out.writeUInt32LE(id < fats ? id : FREE, start + k * 4);
    }
    out.writeUInt32LE(i === difats - 1 ? END : difatAt + i + 1, start + SECTOR - 4);
  }

  // each stream is on the right of the one before it
  const entry = (i, name, type, right, child, start, size) => {
    const from = at(folderAt) + i * ENTRY;
    out.write(name, from, 'utf16le');
    if (name) out.writeUInt16LE((name.length + 1) * 2, from + 64);
    out[from + 66] = type;
    out[from + 67] = 1;
    out.writeUInt32LE(FREE, from + 68);
    out.writeUInt32LE(right, from + 72);
    out.writeUInt32LE(child, from + 76);
    out.writeUInt32LE(start, from + 116);
    out.writeUInt32LE(size, from + 120);
  };
  entry(0, 'Root Entry', 5, FREE, 1, miniAt, miniTable.length * MINI);
  streams.forEach(({name, start, data: {length}}, i) =>
    entry(i + 1, name, 2, i + 1 < streams.length ? i + 2 : FREE, FREE, start, length)
  );
  for (let i = streams.length + 1; i < (parts.folder * SECTOR) / ENTRY; i++) entry(i, '', 0, FREE, FREE, 0, 0);
  miniTable.forEach((next, i) => out.writeUInt32LE(next, at(miniTableAt) + i * 4));
  const room = parts.miniTable * PER_SECTOR;
  for (let i = miniTable.length; i < room; i++) out.writeUInt32LE(FREE, at(miniTableAt) + i * 4);
  small.forEach(stream => stream.data.copy(out, at(miniAt) + stream.start * MINI));
  return out;
};

module.exports = {read, write};
