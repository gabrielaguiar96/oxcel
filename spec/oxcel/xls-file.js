// Writes a small .xls, only for the tests: records of BIFF8 or BIFF5 in a compound file.
// Every part can be wrong on purpose.
const u8 = (...list) => Buffer.from(list.map(n => n & 255));
const u16 = (...list) => Buffer.concat(list.map(n => u8(n, n >> 8)));
const u32 = (...list) => Buffer.concat(list.map(n => u8(n, n >> 8, n >> 16, n >>> 24)));
const f64 = value => {
  const buffer = Buffer.alloc(8);
  buffer.writeDoubleLE(value);
  return buffer;
};
const cat = (...parts) => Buffer.concat(parts);

const record = (kind, ...parts) => {
  const data = cat(...parts);
  return cat(u16(kind, data.length), data);
};

// texts of BIFF8, with one or two bytes for the length
const isLatin = text => /^[\0-\xff]*$/.test(text);
const characters = text => cat(u8(isLatin(text) ? 0 : 1), Buffer.from(text, isLatin(text) ? 'latin1' : 'utf16le'));
const text8 = text => cat(u8(text.length), characters(text));
const text16 = text => cat(u16(text.length), characters(text));

const BOF = (kind, version = 0x600) => record(0x809, u16(version, kind, 0x1faa, 0x7cd), u32(0, 6));
const EOF = record(0x0a);

const font = (name, {height = 200, flags = 0, color = 0x7fff, weight = 400, underline = 0} = {}) =>
  record(0x31, u16(height, flags, color, weight, 0), u8(underline, 0, 0, 0), text8(name));
const format = (id, text) => record(0x41e, u16(id), text16(text));
const xf = ({font: id = 0, format: number = 0, flags = 1, align = 0x20, indent = 0, lines = [0, 0, 0]} = {}) =>
  record(0xe0, u16(id, number, flags), u16(align), u8(indent, 0), u32(lines[0], lines[1]), u16(lines[2]));

const cell = (row, col, style = 0) => u16(row, col, style);
const number = (row, col, value, style) => record(0x203, cell(row, col, style), f64(value));
const label = (row, col, text, style) => record(0x204, cell(row, col, style), text16(text));
const shared = (row, col, index, style) => record(0xfd, cell(row, col, style), u32(index));
// `result` is a number, or the eight bytes of another one
const formula = (row, col, tokens, {result = 0, style, extra = Buffer.alloc(0)} = {}) =>
  record(0x06, cell(row, col, style), typeof result === 'number' ? f64(result) : result, u16(0), u32(0), u16(tokens.length), tokens, extra);

// A compound file, with these streams: {Workbook: bytes}
const SECTOR = 512;
const FREE = 0xffffffff;
const END = 0xfffffffe;

// `{name: its bytes, or null for an empty folder, or an object like this one for a folder}`
const container = streams => {
  const fat = [];
  const sectors = [];
  // a stream that is shorter would be in another place
  const add = (data, least) => {
    const padded = Buffer.alloc(Math.ceil(Math.max(data.length, least) / SECTOR) * SECTOR);
    data.copy(padded);
    const start = sectors.length;
    for (let at = 0; at < padded.length; at += SECTOR) {
      sectors.push(padded.subarray(at, at + SECTOR));
      fat.push(sectors.length);
    }
    fat[fat.length - 1] = END;
    return start;
  };
  // those in a folder have their size, and are in small sectors if they are short
  const small = [];
  const smallFat = [];
  const addSmall = data => {
    const start = smallFat.length;
    const count = Math.ceil(data.length / 64);
    for (let i = 1; i <= count; i++) smallFat.push(i < count ? start + i : END);
    small.push(data, Buffer.alloc(count * 64 - data.length));
    return count ? start : END;
  };
  const entry = (name, kind, {child = FREE, right = FREE, start = 0, size = 0}) => {
    const bytes = Buffer.alloc(128);
    bytes.write(name, 'utf16le');
    u16(name.length * 2 + 2).copy(bytes, 64);
    u8(kind, 1).copy(bytes, 66);
    u32(FREE, right, child).copy(bytes, 68);
    u32(start, size).copy(bytes, 116);
    return bytes;
  };
  const entries = [null];
  const addFolder = (folder, isRoot) => {
    const names = Object.keys(folder);
    const first = entries.length;
    entries.length += names.length;
    names.forEach((name, i) => {
      const data = folder[name];
      const right = i + 1 < names.length ? first + i + 1 : FREE;
      const isFolder = !Buffer.isBuffer(data);
      const child = isFolder && data && Object.keys(data).length ? entries.length : FREE;
      if (child !== FREE) addFolder(data);
      if (isFolder) entries[first + i] = entry(name, 1, {right, child});
      else if (isRoot) entries[first + i] = entry(name, 2, {right, start: add(data, 4096), size: Math.max(data.length, 4096)});
      else entries[first + i] = entry(name, 2, {right, start: data.length < 4096 ? addSmall(data) : add(data, 0), size: data.length});
    });
  };
  addFolder(streams, true);
  const smallSize = cat(...small).length;
  entries[0] = entry('Root Entry', 5, {child: 1, start: smallSize ? add(cat(...small), 0) : END, size: smallSize});
  const smallTable = smallSize ? add(u32(...smallFat, ...Array(-smallFat.length & 127).fill(FREE)), 0) : END;
  const directory = add(cat(...entries), 0);
  const tables = [];
  while (tables.length * 128 < fat.length + tables.length) tables.push(fat.length + tables.length);
  tables.forEach(() => fat.push(0xfffffffd));
  while (fat.length % 128) fat.push(FREE);
  const head = Buffer.alloc(SECTOR, 255);
  cat(Buffer.from('d0cf11e0a1b11ae1', 'hex'), Buffer.alloc(16), u16(0x3e, 3, 0xfffe, 9, 6), Buffer.alloc(10)).copy(head);
  u32(tables.length, directory, 0, 4096, smallTable, Math.ceil(smallFat.length / 128), END, 0, ...tables).copy(head, 44);
  return cat(head, ...sectors, u32(...fat));
};

// The stream of a workbook. `sheets` is a list of {name, records, state, kind, bof}, and `globals`
// the records between the start and the list of the sheets
const stream = ({sheets, globals = [font('Arial'), xf()], after = [], version}) => {
  const start = cat(BOF(5, version), ...globals);
  const name = sheet => (version === 0x500 ? cat(u8(sheet.name.length), Buffer.from(sheet.name, 'latin1')) : text8(sheet.name));
  const bounds = at => sheets.map((sheet, i) => record(0x85, u32(at ? at[i] : 0), u8(sheet.state || 0, sheet.kind || 0), name(sheet)));
  const end = cat(...after, EOF);
  let size = start.length + cat(...bounds()).length + end.length;
  const at = [];
  const bodies = sheets.map(sheet => {
    const body = cat(BOF(sheet.bof || 0x10, version), ...sheet.records, EOF);
    at.push(sheet.at === undefined ? size : sheet.at);
    size += body.length;
    return body;
  });
  return cat(start, ...bounds(at), end, ...bodies);
};

// the records of a file of another program: a stream of 4096 bytes or more
const workbookOf = bytes => {
  const sector = id => bytes.subarray((id + 1) * SECTOR, (id + 2) * SECTOR);
  const word = at => bytes.readUInt32LE(at);
  const fat = [].concat(
    ...Array.from({length: word(44)}, (_, i) => sector(word(76 + i * 4))).map(list => Array.from({length: SECTOR / 4}, (_, i) => list.readUInt32LE(i * 4)))
  );
  const read = start => {
    const parts = [];
    for (let id = start; id !== END; id = fat[id]) parts.push(sector(id));
    return cat(...parts);
  };
  const directory = read(word(48));
  const at = directory.indexOf(Buffer.from('Workbook\0', 'utf16le'));
  return read(directory.readUInt32LE(at + 116)).subarray(0, directory.readUInt32LE(at + 120));
};

// one sheet with these records
const file = (records, more = {}) => container({Workbook: stream({sheets: [{name: 'Sheet1', records}], ...more})});

// A drawing. `anchor` is 0 to 3 for how it moves, and then its first column, the part of it in 1024,
// its first row, the part in 256, and the same for the last ones
const art = (kind, instance, version, ...data) => {
  const all = cat(...data);
  return cat(u16((instance << 4) | version, kind), u32(all.length), all);
};
// a value that is not a number comes after all the numbers
const options = props =>
  art(
    0xf00b,
    props.length,
    3,
    ...props.map(([id, value]) => (Buffer.isBuffer(value) ? cat(u16(id | 0x8000), u32(value.length)) : cat(u16(id), u32(value)))),
    ...props.map(([, value]) => (Buffer.isBuffer(value) ? value : Buffer.alloc(0)))
  );
const object = (kind, id, {flags = 0x6011, more = []} = {}) =>
  record(0x5d, u16(0x15, 18, kind, id, flags), Buffer.alloc(12), ...more, u32(0));
const boxText = (text, runs = [[0, 0], [text.length, 0]], flags = 0x212) =>
  cat(
    record(0x1b6, u16(flags, 0, 0, 0, 0, text.length, runs.length * 8), u32(0)),
    record(0x3c, characters(text)),
    record(0x3c, ...runs.map(([at, id]) => u16(at, id, 0, 0)))
  );
// The rules of the lines that hold on to other shapes: {line, from: [shape, point], to: [shape, point]}
const connections = rules =>
  art(
    0xf005,
    rules.length,
    15,
    ...rules.map(({line, from, to}, i) => art(0xf012, 0, 1, u32(i + 1, from[0], to[0], line, from[1], to[1])))
  );
// `shapes` is a list of {type, flags, id, props, anchor or child, object, text}. One with `children` is a
// group, and `box` is its size for them. What is for Excel is in records of its own, that cut the drawing
const drawing = (shapes, rules) => {
  let last = 1024;
  // each part is some bytes, or {record}
  const join = (kind, instance, version, parts) => {
    const size = parts.reduce((sum, {record: own, length}) => sum + (own ? 0 : length), 0);
    return [cat(u16((instance << 4) | version, kind), u32(size)), ...parts];
  };
  const shapeOf = shape => {
    const {type = 75, props = [], more = [], anchor, child, object: own, text, children, box} = shape;
    const {flags = children ? 0x201 : 0xa00, id = ++last} = shape;
    const parts = join(0xf004, 0, 15, [
      ...(children ? [art(0xf009, 0, 1, u32(...box))] : []),
      art(0xf00a, children ? 0 : type, 2, u32(id, flags)),
      options(props),
      ...more,
      child ? art(0xf00f, 0, 0, u32(...child)) : art(0xf010, 0, 0, u16(...anchor)),
      art(0xf011, 0, 0),
      {record: own},
      ...(text ? [art(0xf00d, 0, 0), {record: text}] : []),
    ]);
    return children ? join(0xf003, 0, 15, [...parts, ...children.flatMap(shapeOf)]) : parts;
  };
  const root = art(0xf004, 0, 15, art(0xf009, 0, 1, u32(0, 0, 0, 0)), art(0xf00a, 0, 2, u32(1024, 5)));
  const pieces = shapes.flatMap(shapeOf);
  const info = art(0xf008, 1, 0, u32(last - 1023, last));
  const all = join(0xf002, 0, 15, [
    info,
    ...join(0xf003, 0, 15, [root, ...pieces]),
    ...(rules ? [connections(rules)] : []),
  ]);
  const records = [];
  let bytes = [];
  const flush = () => {
    if (bytes.length) records.push(record(0xec, ...bytes));
    bytes = [];
  };
  all.forEach(part => {
    if (!part.record) {
      bytes.push(part);
      return;
    }
    flush();
    records.push(part.record);
  });
  flush();
  return cat(...records);
};
// What all the shapes of the workbook look like if they do not say it
const usualShape = props => record(0xeb, art(0xf000, 0, 15, options(props)));
// a list in a property
const list = (each, ...values) =>
  cat(u16(values.length / (each === 8 ? 2 : 1), values.length, each), ...values.map(value => (each === 2 ? u16(value) : u32(value))));
// the pictures of the workbook. Each is {kind, instance, data}
const pictures = blips =>
  record(
    0xeb,
    art(
      0xf000,
      0,
      15,
      art(
        0xf001,
        blips.length,
        15,
        ...blips.map(({kind, instance, data}) => {
          const blip = art(kind, instance, 0, data);
          return art(0xf007, 6, 2, u8(6, 6), Buffer.alloc(16), u16(255), u32(blip.length, 1, 0), u8(0, 0, 0, 0), blip);
        })
      )
    )
  );

module.exports = {
  art,
  object,
  boxText,
  drawing,
  usualShape,
  list,
  pictures,
u8, u16, u32, f64, cat, record, characters, text8, text16, BOF, EOF, font, format, xf, number, label, shared, formula, container, workbookOf, stream, file};
