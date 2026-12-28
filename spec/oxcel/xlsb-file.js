// An .xlsb made by hand with what the workbooks of other people do not show: each record is written as [MS-XLSB] says.
// Excel opens it without a repair
const {rawZip} = require('./raw-zip');

const number = (method, size) => value => {
  const bytes = Buffer.alloc(size);
  bytes[method](value);
  return bytes;
};
const u8 = number('writeUInt8', 1);
const u16 = number('writeUInt16LE', 2);
const u32 = number('writeUInt32LE', 4);
const i32 = number('writeInt32LE', 4);
const f64 = number('writeDoubleLE', 8);
const chars = text => Buffer.from(text, 'utf16le');
const str = text => Buffer.concat([u32(text.length), chars(text)]);
const NONE = u32(0xffffffff);
const hex = text => Buffer.from(text.replace(/\s/g, ''), 'hex');
// [first row, last row, first column, last column]
const range = (...list) => Buffer.concat(list.map(u32));
const ranges = (...list) => Buffer.concat([u32(list.length), ...list.map(item => range(...item))]);
const repeat = (count, value) => Array.from({length: count}, () => u32(value));

const record = (type, ...fields) => {
  const data = Buffer.concat(fields);
  const head = type > 127 ? [(type & 127) | 128, type >> 7] : [type];
  let size = data.length;
  do {
    head.push((size & 127) | (size > 127 ? 128 : 0));
    size >>= 7;
  } while (size);
  return Buffer.concat([Buffer.from(head), data]);
};

const color = argb => hex(`05ff0000${argb.slice(2)}${argb.slice(0, 2)}`);
const theme = (id, tint = 0) => Buffer.concat([u8(0x07), u8(id), number('writeInt16LE', 2)(tint), hex('000000ff')]);

// tokens of formulas
const ref = (row, col, isRelative = true) => Buffer.concat([u8(0x44), u32(row), u16(col | (isRelative ? 0xc000 : 0))]);
const area = (row, lastRow, col, lastCol) => Buffer.concat([u8(0x25), u32(row), u32(lastRow), u16(col), u16(lastCol)]);
const area3d = (sheet, row, lastRow, col, lastCol) =>
  Buffer.concat([u8(0x3b), u16(sheet), u32(row), u32(lastRow), u16(col), u16(lastCol)]);
const int = value => Buffer.concat([u8(0x1e), u16(value)]);
const string = text => Buffer.concat([u8(0x17), u16(text.length), chars(text)]);
const MORE = u8(0x0d);
const TIMES = u8(0x05);
const callAny = (count, id) => Buffer.concat([u8(0x42), u8(count), u16(id)]);
const formula = (...tokens) => {
  const all = Buffer.concat(tokens);
  return Buffer.concat([u32(all.length), all, u32(0)]);
};
const NO_FORMULA = Buffer.concat([u32(0), u32(0)]);

// the start of a record of Excel 2010
const header = ({refs, formulas, relId}) => {
  const parts = [u32((refs ? 2 : 0) | (formulas ? 4 : 0) | (relId ? 8 : 0))];
  if (refs) parts.push(u32(refs.length), ...refs.map(list => Buffer.concat([u32(2), ranges(...list)])));
  if (formulas) {
    parts.push(u32(formulas.length));
    formulas.forEach(tokens => parts.push(u32(2), u32(tokens.length), u32(0), tokens));
  }
  if (relId) parts.push(u16(relId.length), chars(relId));
  return Buffer.concat(parts);
};
const future = (version, ...records) => Buffer.concat([record(35, hex(version)), ...records, record(36)]);
const V2010 = '020e0000';

const PACKAGE = 'http://schemas.openxmlformats.org/package/2006/';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const rels = list =>
  `<Relationships xmlns="${PACKAGE}relationships">${list
    .map(([id, type, target, mode = '']) => `<Relationship Id="${id}" Type="${OFFICE}${type}" Target="${target}"${mode}/>`)
    .join('')}</Relationships>`;

const cell = (col, style = 0) => Buffer.concat([u32(col), u32(style)]);
const row = (at, {style = 0, height = 300, thick = 0, flags = 0} = {}) =>
  record(0, u32(at), u32(style), u16(height), u8(thick), u8(flags), u8(0), u32(0));

const workbook = () => [
  record(131),
  record(128, Buffer.alloc(16), str('xl'), str('7'), str('7'), str('27932')),
  record(153, hex('200001003c160300'), u32(0)),
  record(135),
  record(158, i32(0), i32(0), u32(28800), u32(15000), u32(600), u32(0), u32(0), u8(0x78)),
  record(136),
  record(143),
  record(156, u32(0), u32(1), str('rId1'), str('Data')),
  record(156, u32(0), u32(2), str('rId2'), str("It's 2")),
  record(156, u32(1), u32(5), str('rId3'), str('Hidden')),
  record(144),
  record(353),
  record(357),
  // Data, It's 2, and both
  record(362, u32(3), u32(0), i32(0), i32(0), u32(0), i32(1), i32(1), u32(0), i32(0), i32(1)),
  record(354),
  record(39, u32(0), u8(0), i32(-1), str('Rate'), formula(area3d(1, 0, 0, 1, 1)), NONE),
  record(39, u32(0x21), u8(0), i32(0), str('_FilterDatabase'), formula(area3d(0, 0, 9, 0, 3)), NONE),
  record(39, u32(1), u8(0), i32(0), str('Local'), formula(string('a "b"')), str('What it is')),
  record(157, u32(191029), u32(1), u32(100), f64(0.001), u32(1), u16(0x6a)),
  record(132),
];

const FONT = (size, flags, weight, name, tail = '0002 00 00') =>
  record(43, u16(size * 20), u16(flags), u16(weight), u16(0), hex(tail), theme(1), u8(name === 'Calibri' ? 2 : 0), str(name));
const FILL = (pattern, front, back) => record(45, u32(pattern), front, back, u32(0), ...Array.from({length: 5}, () => f64(0)), u32(0));
const FRONT = hex('03400000000000ff');
const BACK = hex('03410000ffffffff');
const NO_LINE = hex('0000 0100000000000000');
const XF = (parent, format, font, fill, more = '0000 1010 0000') =>
  record(47, u16(parent), u16(format), u16(font), u16(fill), u16(0), hex(more));
const property = (type, data) => Buffer.concat([u16(type), u16(data.length + 4), data]);
const dxf = (...properties) => Buffer.concat([u16(0x8000), u16(0), u16(properties.length), ...properties]);

const styles = () => [
  record(278),
  record(615, u32(1)),
  record(44, u16(164), str('0.0" kg"')),
  record(616),
  record(611, u32(2)),
  FONT(11, 0, 400, 'Calibri'),
  FONT(14, 2, 700, 'Arial'),
  record(612),
  record(603, u32(3)),
  FILL(0, FRONT, BACK),
  FILL(17, FRONT, BACK),
  FILL(1, color('FFFFCC00'), BACK),
  record(604),
  record(613, u32(1)),
  record(46, u8(0), NO_LINE, NO_LINE, NO_LINE, NO_LINE, NO_LINE),
  record(614),
  record(626, u32(1)),
  XF(0xffff, 0, 0, 0),
  record(627),
  record(617, u32(4)),
  XF(0, 0, 0, 0),
  XF(0, 164, 1, 2, '0000 1010 0700'),
  XF(0, 14, 0, 0, '0000 1010 0100'),
  XF(0, 10, 0, 0, '0000 1010 0100'),
  record(618),
  record(619, u32(1)),
  record(48, u32(0), u16(1), u8(0), u8(0), str('Normal')),
  record(620),
  record(505, u32(1)),
  record(507, dxf(property(0, u8(1)), property(2, color('FFFF0000')))),
  record(506),
  record(508, u32(0), str('TableStyleMedium2'), str('PivotStyleLight16')),
  record(509),
  future(
    V2010,
    record(1131),
    record(1142, u32(0), str('SlicerStyleLight1')),
    record(1143),
    record(1132)
  ),
  future(
    V2010,
    record(1172, u32(0), u32(1)),
    record(1171, u32(0), dxf(property(0, u8(1)), property(2, color('FF00FF00')))),
    record(1173)
  ),
  record(279),
];

const strings = () => [
  record(159, u32(4), u32(4)),
  record(19, u8(0), str('Name')),
  record(19, u8(0), str(' two  spaces ')),
  // the second part has the second font
  record(19, u8(1), str('ab cd'), u32(1), u16(3), u16(1)),
  record(19, u8(0), str('a_x0041_\u0001')),
  record(160),
];

const cells = () => [
  record(145),
  row(0, {style: 1, height: 480, flags: 0x60}),
  record(7, cell(0, 1), u32(0)),
  record(6, cell(1), str('Sum')),
  record(7, cell(2), u32(2)),
  record(7, cell(3), u32(3)),
  row(1),
  record(7, cell(0), u32(1)),
  // 12345 and 123.45 as integers, 1.5 as the high half of a double
  record(2, cell(1), i32((12345 << 2) | 2)),
  record(2, cell(2, 1), i32((12345 << 2) | 3)),
  record(2, cell(3), hex('0000f83f')),
  row(2, {flags: 0x11, thick: 3}),
  record(5, cell(0, 2), f64(46000.25)),
  record(4, cell(1), u8(1)),
  record(3, cell(2), u8(0x07)),
  record(1, cell(3, 1)),
  // the same formula in three rows
  row(3),
  record(9, cell(0), f64(24690), u16(0), u32(5), u8(1), u32(3), u32(4), u32(0)),
  record(427, range(3, 5, 0, 0), formula(Buffer.concat([u8(0x4c), i32(-2), u16(0xc001)]), int(2), TIMES)),
  row(4),
  record(9, cell(0), f64(2), u16(0), u32(5), u8(1), u32(3), u32(4), u32(0)),
  record(8, cell(1), str('x\ny'), u16(0), formula(string('x\ny'))),
  row(5, {flags: 0x08}),
  record(9, cell(0), f64(0), u16(2), u32(5), u8(1), u32(3), u32(4), u32(0)),
  record(10, cell(1), u8(1), u16(0), formula(ref(1, 1), int(5), MORE)),
  record(11, cell(2), u8(0x2a), u16(0), formula(u8(0x1c), u8(0x2a))),
  // an array over two cells
  row(6),
  record(9, cell(0), f64(5), u16(0), u32(5), u8(1), u32(6), u32(4), u32(0)),
  record(426, range(6, 6, 0, 1), u8(0), formula(area(0, 0, 0, 1))),
  record(9, cell(1), f64(6), u16(0), u32(5), u8(1), u32(6), u32(4), u32(0)),
  // a data table, whose cells have no formula
  row(7),
  record(5, cell(1), f64(7)),
  record(428, range(7, 8, 1, 1), u32(1), u32(1), u32(0), u32(0), u8(0)),
  row(8),
  record(5, cell(1), f64(8)),
  record(146),
];

const rule = ({kind, template = 0, look = 0xffffffff, priority, parameter = 0, flags = 0, sizes = [0, 0, 0], text}) => [
  u32(kind),
  u32(template),
  u32(look),
  i32(priority),
  u32(parameter),
  u32(0),
  u32(0),
  u16(flags),
  ...sizes.map(u32),
  text === undefined ? NONE : str(text),
];
const rule14 = ({formulas, guid, ...options}) => {
  const all = rule(options);
  const last = all.pop();
  return [header({formulas}), ...all, u32(0), guid || Buffer.alloc(16), u32(guid ? 1 : 0), last];
};
const limit = (type, value = 0, isEqual = 1) => record(471, u32(type), f64(value), u32(1), u32(isEqual), u32(0));
const limit14 = (type, value = 0) => record(1050, u32(0), u32(type), f64(value), u32(1), u32(1), u32(0));
const BAR = hex('111111112222333344 44555555555555');

// NOT(ISERROR(SEARCH("ab",B2)))
const call = id => Buffer.concat([u8(0x41), u16(id)]);
const HAS_TEXT = formula(string('ab'), ref(1, 1), callAny(2, 82), call(3), call(38));

const formats = () => [
  record(461, u32(2), u32(0), ranges([1, 8, 1, 1])),
  record(463, ...rule({kind: 1, look: 0, priority: 1, parameter: 5, flags: 2, sizes: [3, 0, 0]}), formula(int(100))),
  record(464),
  record(463, ...rule({kind: 2, template: 8, look: 0, priority: 2, sizes: [24, 0, 0], text: 'ab'}), HAS_TEXT),
  record(464),
  record(462),
  record(461, u32(1), u32(0), ranges([1, 8, 2, 2])),
  record(463, ...rule({kind: 3, template: 2, priority: 3})),
  record(469),
  limit(2),
  limit(5, 50),
  limit(3),
  record(564, color('FFF8696B')),
  record(564, color('FFFFEB84')),
  record(564, color('FF63BE7B')),
  record(470),
  record(464),
  record(462),
  record(461, u32(1), u32(0), ranges([1, 8, 3, 3])),
  record(463, ...rule({kind: 4, template: 3, priority: 4})),
  record(467, u8(10), u8(90), u8(1)),
  limit(2),
  limit(3),
  record(564, color('FF638EC6')),
  record(468),
  future(V2010, record(1146, u32(0), BAR)),
  record(464),
  record(462),
  record(461, u32(1), u32(0), ranges([1, 8, 4, 4])),
  record(463, ...rule({kind: 6, template: 4, priority: 5})),
  record(465, u32(3), u16(4)),
  limit(4),
  limit(4, 33),
  limit(4, 67, 0),
  record(466),
  record(464),
  record(462),
  record(461, u32(1), u32(0), ranges([1, 8, 5, 5])),
  record(463, ...rule({kind: 5, template: 5, look: 0, priority: 6, parameter: 10, flags: 0x18})),
  record(464),
  record(462),
];

const check = ({kind, operator = 0, flags = 0x100 | 0x40000 | 0x80000}) => u32((kind | flags | (operator << 20)) >>> 0);
const checks = () => [
  record(573, u16(0), u32(0), u32(0), u32(0), u32(2)),
  // 1 to 10, with all of the texts
  record(64, check({kind: 1}), ranges([1, 5, 6, 6], [7, 7, 6, 6]), str('No'), str('Wrong'), str('Hint'), str('1 to 10'), formula(int(1)), formula(int(10))),
  // the items of a list have a 0 between them
  record(64, check({kind: 3}), ranges([1, 5, 7, 7]), NONE, NONE, NONE, NONE, formula(string('a\0b\0c')), NO_FORMULA),
  record(574),
];

const page = () => [
  record(494, range(1, 1, 0, 0), NONE, str("'It''s 2'!A1"), str('Go'), str('Name')),
  record(494, range(2, 2, 0, 0), str('rId5'), str(''), str(''), str('')),
  record(477, u16(3)),
  record(476, ...[0.5, 0.5, 1, 1, 0.3, 0.3].map(f64)),
  record(478, u32(9), u32(80), u32(600), u32(600), u32(1), i32(3), u32(1), u32(0), u16(0x82), NONE),
  record(479, u16(0xd), str('&LLeft'), str('&P'), str('&REven'), NONE, NONE, NONE),
  record(480),
  record(392, u32(1), u32(1)),
  record(396, u32(5), u32(0), u32(16383), u32(1), u32(0)),
  record(393),
  record(605),
  record(607, u32(0), u32(1)),
  record(606),
  record(648),
  record(649, u32(4), ranges([1, 1, 0, 0])),
  record(650),
];

// the cells of a sheet of Excel 2010: rules about another sheet, and small charts
const news = () => [
  future(
    V2010,
    record(1135),
    // the rest of the bar of `formats`
    record(1046, header({refs: [[[1, 8, 3, 3]]]}), u32(1), u32(0)),
    record(1048, ...rule14({kind: 4, template: 3, priority: -1, guid: BAR})),
    record(1051, u32(0), u8(0), u8(100), u8(1), u8(1), u8(1), u16(0xd)),
    limit14(8),
    limit14(9),
    record(1055, u32(0), color('FF111111')),
    record(1055, u32(0), color('FFFF0000')),
    record(1055, u32(0), color('FF222222')),
    record(1055, u32(0), color('FF000000')),
    record(1156),
    record(1049),
    record(1047),
    record(1046, header({refs: [[[1, 8, 1, 1]]]}), u32(1), u32(0)),
    record(1048, ...rule14({kind: 1, look: 0, priority: 7, parameter: 5, sizes: [19, 0, 0], formulas: [area3d(1, 0, 0, 1, 1)], guid: hex('99999999222233334444555555555555')})),
    record(1049),
    record(1047),
    record(1046, header({refs: [[[1, 8, 8, 8]]]}), u32(1), u32(0)),
    record(1048, ...rule14({kind: 6, template: 4, priority: 8, guid: hex('88888888222233334444555555555555')})),
    record(1052, u32(0), u32(3), u16(3)),
    limit14(4),
    limit14(4, 33),
    limit14(4, 67),
    record(1112, u32(0), u32(0xffffffff), u32(0)),
    record(1112, u32(0), u32(17), u32(1)),
    record(1112, u32(0), u32(19), u32(4)),
    record(1155),
    record(1049),
    record(1047),
    record(1136)
  ),
  future(
    V2010,
    record(1054, u32(0), u16(0), u32(0), u32(0), u32(0), u32(1)),
    record(1053, header({refs: [[[1, 5, 8, 8]]], formulas: [area3d(1, 0, 3, 0, 0)]}), u32(0x010c0103), NONE, NONE, NONE, NONE),
    record(1154)
  ),
  future(
    V2010,
    record(1058),
    record(1041, header({}), u16(0x1a10), ...'12345678'.split('').map(i => color(`FF${i.repeat(6)}`)), f64(0), f64(0), f64(1.5), u32(1)),
    record(1056),
    record(1043, header({refs: [[[1, 1, 9, 9]]], formulas: [area3d(0, 1, 1, 1, 3)]})),
    record(1057),
    record(1042),
    record(1059)
  ),
];

const table = () => [
  record(343, range(10, 13, 0, 1), u32(0), u32(1), u32(1), u32(1), u32(1), ...repeat(6, 0xffffffff), u32(0), str('Items'), str('Items'), str('What there is'), NONE, NONE, NONE),
  record(161, range(10, 12, 0, 1)),
  record(163, u32(0), u16(0)),
  record(165, u32(1), u32(0)),
  record(167, str('b')),
  record(166),
  record(164),
  record(163, u32(1), u16(0)),
  record(172, u32(1)),
  record(174, u8(4), u8(6), f64(2)),
  record(174, u8(4), u8(1), f64(50)),
  record(173),
  record(164),
  record(162),
  record(530, u16(0), range(11, 12, 0, 1)),
  record(532, u16(1), range(11, 12, 1, 1), u32(0xffffffff), u32(0xffffffff), NONE),
  record(533),
  record(531),
  record(345, u32(2)),
  record(347, u32(1), u32(0), ...repeat(3, 0xffffffff), u32(0), NONE, str('Kind'), str('All'), NONE, NONE, NONE),
  record(348),
  record(347, u32(2), u32(6), ...repeat(3, 0xffffffff), u32(0), NONE, str('How many'), NONE, NONE, NONE, NONE),
  record(351, u8(0), formula(int(3), int(4), TIMES)),
  record(348),
  record(346),
  record(513, u16(0x15), str('TableStyleMedium2')),
  record(344),
];
const tableCells = () => [
  row(10),
  record(6, cell(0), str('Kind')),
  record(6, cell(1), str('How many')),
  row(11),
  record(6, cell(0), str('a')),
  record(9, cell(1), f64(12), u16(0), formula(int(3), int(4), TIMES)),
  row(12),
  record(6, cell(0), str('b')),
  record(9, cell(1), f64(12), u16(0), formula(int(3), int(4), TIMES)),
  row(13),
  record(6, cell(0), str('All')),
  // SUBTOTAL(109,Items[How many])
  record(9, cell(1), f64(24), u16(0), formula(int(109), hex('18 19 0000 0100 01000000 0100 0100'), callAny(2, 344))),
];

// `change` gets the parts, as {name: [records] or text}
const xlsbFile = change => {
  const data = [
    record(129),
    record(147, hex('c90403'), color('FF00B050'), NONE, NONE, str('Sheet1')),
    record(148, range(0, 13, 0, 9)),
    record(133),
    record(137, u16(0x03dc), u32(0), u32(0), u32(0), u8(64), u8(0), u16(0), u16(120), u16(0), u16(0), u16(0), u32(0)),
    record(151, f64(1), f64(1), u32(1), u32(1), u32(0), u8(3)),
    record(152, u32(1), u32(0), u32(1), u32(0), ranges([0, 0, 1, 1])),
    record(152, u32(2), u32(1), u32(0), u32(0), ranges([1, 1, 0, 0])),
    record(152, u32(0), u32(1), u32(1), u32(0), ranges([1, 2, 1, 1], [4, 4, 1, 1])),
    record(138),
    record(134),
    record(485, NONE, u16(8), u16(300), u16(0), u8(1), u8(1)),
    record(390),
    record(60, u32(0), u32(0), u32(20 * 256), u32(0), u16(2)),
    record(60, u32(2), u32(3), u32(12.5 * 256), u32(1), u16(0x0103)),
    record(391),
    ...cells().slice(0, -1),
    ...tableCells(),
    record(146),
    record(535, u16(0xcc1a), u32(1), ...[0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1].map(u32)),
    record(536, u16(0), ranges([1, 3, 1, 1]), str('Open'), u32(0)),
    record(500, u16(0), u16(0), ranges([5, 5, 0, 0])),
    record(502, u16(1), u32(1), u32(0), str('Best'), str('A comment'), str('Somebody')),
    record(504, u32(1), u32(1), u32(0), u32(0), u16(0), str('99')),
    record(503),
    record(501),
    record(161, range(0, 9, 0, 3)),
    record(162),
    record(177, u32(1)),
    record(176, range(9, 9, 0, 2)),
    record(178),
    ...formats(),
    ...checks(),
    ...page(),
    record(660, u32(1)),
    record(661, str('rId1')),
    record(662),
    ...news(),
    record(130),
  ];
  const small = [record(129), record(145), row(0), record(2, cell(1), i32((7 << 2) | 2)), record(146), record(130)];
  const parts = {
    '[Content_Types].xml': `<Types xmlns="${PACKAGE}content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[
      ['worksheets/sheet1', 'worksheet'],
      ['worksheets/sheet2', 'worksheet'],
      ['worksheets/sheet3', 'worksheet'],
      ['styles', 'styles'],
      ['sharedStrings', 'sharedStrings'],
      ['tables/table1', 'table'],
    ]
      .map(([name, type]) => `<Override PartName="/xl/${name}.bin" ContentType="application/vnd.ms-excel.${type}"/>`)
      .join('')}</Types>`,
    '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.bin']]),
    'xl/_rels/workbook.bin.rels': rels([
      ['rId1', 'worksheet', 'worksheets/sheet1.bin'],
      ['rId2', 'worksheet', 'worksheets/sheet2.bin'],
      ['rId3', 'worksheet', 'worksheets/sheet3.bin'],
      ['rId4', 'styles', 'styles.bin'],
      ['rId5', 'sharedStrings', 'sharedStrings.bin'],
    ]),
    'xl/worksheets/_rels/sheet1.bin.rels': rels([
      ['rId1', 'table', '../tables/table1.bin'],
      ['rId5', 'hyperlink', 'https://example.com/', ' TargetMode="External"'],
    ]),
    'xl/workbook.bin': workbook(),
    'xl/styles.bin': styles(),
    'xl/sharedStrings.bin': strings(),
    'xl/worksheets/sheet1.bin': data,
    'xl/worksheets/sheet2.bin': small,
    'xl/worksheets/sheet3.bin': [...small],
    'xl/tables/table1.bin': table(),
  };
  if (change) change(parts);
  return rawZip(
    Object.keys(parts)
      .filter(name => parts[name] !== undefined)
      .map(name => ({name, data: Array.isArray(parts[name]) ? Buffer.concat(parts[name]) : parts[name]}))
  );
};

module.exports = {
  xlsbFile,
  record,
  row,
  cell,
  u8,
  u16,
  u32,
  i32,
  f64,
  str,
  hex,
  range,
  ranges,
  color,
  NONE,
  ref,
  area3d,
  int,
  string,
  formula,
  header,
  future,
  rels,
};
