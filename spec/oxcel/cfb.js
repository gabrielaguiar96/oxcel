// Reads a compound file as strictly as the specification says ([MS-CFB]), to test the one that oxcel
// writes. A name is looked for in the tree, as other programs do
const FREE = 0xffffffff;
const END = 0xfffffffe;

const check = (isTrue, message) => {
  if (!isTrue) throw new Error(`compound file: ${message}`);
};

const compare = (a, b) => {
  if (a.length !== b.length) return a.length - b.length;
  const [x, y] = [a.toUpperCase(), b.toUpperCase()];
  if (x === y) return 0;
  return x < y ? -1 : 1;
};

module.exports = bytes => {
  const word = at => bytes.readUInt32LE(at);
  check(bytes.toString('hex', 0, 8) === 'd0cf11e0a1b11ae1', 'the start');
  check(bytes.readUInt16LE(26) === 3 && bytes.readUInt16LE(30) === 9 && bytes.readUInt16LE(32) === 6, 'the version');
  check(bytes.length % 512 === 0, 'the size');
  const count = bytes.length / 512 - 1;
  const sector = id => {
    check(id < count, `sector ${id} is not there`);
    return bytes.subarray((id + 1) * 512, (id + 2) * 512);
  };
  const words = data => Array.from({length: data.length / 4}, (_, i) => data.readUInt32LE(i * 4));

  const places = words(bytes.subarray(76, 512));
  let lists = 0;
  const ofLists = [];
  for (let id = word(68); id !== END; lists++) {
    const list = words(sector(id));
    ofLists.push(id);
    id = list.pop();
    places.push(...list);
  }
  check(lists === word(72), 'the number of lists');
  const tables = places.filter(id => id !== FREE);
  check(tables.length === word(44), 'the number of tables');
  const fat = [].concat(...tables.map(id => words(sector(id))));
  check(tables.every(id => fat[id] === 0xfffffffd), 'the sectors of the table');
  check(ofLists.every(id => fat[id] === 0xfffffffc), 'the sectors of the list');
  check(fat.length >= count && fat.slice(count).every(next => next === FREE), 'the end of the table');

  const used = new Set([...tables, ...ofLists]);
  const chain = (start, table, seen, get) => {
    const parts = [];
    for (let id = start; id !== END; id = table[id]) {
      check(!seen.has(id) && id < table.length, `the chain at ${id}`);
      seen.add(id);
      parts.push(get(id));
    }
    return Buffer.concat(parts);
  };
  const read = start => chain(start, fat, used, sector);
  const directory = read(word(48));
  const small = word(64) ? words(read(word(60))) : [];
  const entries = [];
  for (let at = 0; at < directory.length; at += 128) {
    const entry = directory.subarray(at, at + 128);
    const size = entry.readUInt16LE(64);
    entries.push({
      name: entry.toString('utf16le', 0, Math.max(0, size - 2)),
      kind: entry[66],
      isBlack: entry[67] === 1,
      left: entry.readUInt32LE(68),
      right: entry.readUInt32LE(72),
      child: entry.readUInt32LE(76),
      about: entry.toString('hex', 80, 116),
      start: entry.readUInt32LE(116),
      size: entry.readUInt32LE(120),
    });
  }
  const [root] = entries;
  check(root.kind === 5 && root.name === 'Root Entry', 'the root');
  const smallStream = read(root.start);
  check(Math.ceil(root.size / 512) * 512 === smallStream.length, 'the small sectors');
  const usedSmall = new Set();
  const data = ({start, size}) => {
    const isSmall = size < 4096;
    const all = isSmall ? chain(start, small, usedSmall, id => smallStream.subarray(id * 64, id * 64 + 64)) : read(start);
    check(all.length === Math.ceil(size / (isSmall ? 64 : 512)) * (isSmall ? 64 : 512), 'the size of a stream');
    return all.subarray(0, size);
  };

  const files = {};
  const abouts = {};
  let found = 1;
  // gives how many black ones each way down has
  const walk = (id, isRed, low, high, path) => {
    if (id === FREE) return 0;
    const entry = entries[id];
    found++;
    check(entry && (entry.kind === 1 || entry.kind === 2), 'an entry');
    check(!(isRed && !entry.isBlack), 'two red ones');
    check((!low || compare(low, entry.name) < 0) && (!high || compare(entry.name, high) < 0), `the order of ${entry.name}`);
    const [a, b] = [
      walk(entry.left, !entry.isBlack, low, entry.name, path),
      walk(entry.right, !entry.isBlack, entry.name, high, path),
    ];
    check(a === b, 'the balance of the tree');
    const name = path + entry.name;
    abouts[name] = entry.about;
    if (entry.kind === 2) files[name] = data(entry);
    else walk(entry.child, false, undefined, undefined, `${name}/`);
    return a + (entry.isBlack ? 1 : 0);
  };
  walk(root.child, false, undefined, undefined, '');
  check(found === entries.filter(({kind}) => kind).length, 'an entry that nobody has');
  for (let id = 0; id < count; id++) check(used.has(id) === (fat[id] !== FREE), `sector ${id} is not of anybody`);
  return {files, abouts, root};
};
