// Charts of an .xls as records, only for the tests. MS-XLS 2.1.7.20.1 says which come after which
const X = require('./xls-file');

const {u8, u16, u32, f64, cat, record} = X;

// a record, and those between its Begin and its End
const box = (kind, data, ...children) =>
  children.length ? cat(record(kind, data), record(0x1033), ...children.flat(9).filter(Boolean), record(0x1034)) : record(kind, data);
const nothing = size => Buffer.alloc(size);

// the first of the links of a workbook: every sheet of the file itself
const LINKS = [record(0x1ae, u16(2, 0x401)), record(0x17, u16(1, 0, 0, 0))];
const area = (top, left, bottom = top, right = left) => cat(u8(0x3b), u16(0, top, bottom, left, right));
const link = (what, tokens) => record(0x1051, u8(what, tokens ? 2 : 1), u16(0, 0, tokens ? tokens.length : 0), tokens || u8());

const format = (point, place, ...children) => box(0x1006, u16(point, place, place, 0), ...children);
// `more` goes to the series, and `looks` to its format
const series = (place, {looks = [], more = [], group = 0, kind = 1, count = 3, bubbles} = {}) =>
  box(
    0x1003,
    u16(kind, 1, count, count, 1, bubbles ? count : 0),
    link(0, area(0, place + 1)),
    link(1, area(1, place + 1, count)),
    link(2, area(1, 0, count)),
    link(3, bubbles && area(1, 3, count)),
    format(0xffff, place, ...looks),
    more,
    record(0x1045, u16(group))
  );
const group = (kind, data, ...more) => box(0x1014, cat(nothing(16), u16(0, 0)), record(kind, data), record(0x1022, nothing(10)), ...more);

const categories = (...more) => box(0x101d, cat(u16(0), nothing(16)), record(0x1020, u16(1, 1, 1, 1)), ...more);
const values = ({min = 0, max = 0, major = 0, minor = 0, cross = 0, flags = 0x11f} = {}, ...more) =>
  box(0x101d, cat(u16(1), nothing(16)), record(0x101f, f64(min), f64(max), f64(major), f64(minor), f64(cross), u16(flags)), ...more);
const depth = (...more) => box(0x101d, cat(u16(2), nothing(16)), record(0x1020, u16(1, 1, 1, 0)), ...more);
const position = (...numbers) => record(0x104f, u16(2, 2), u32(...numbers));

// a text of the chart. `what` is 1 for the title, 2 and 3 for the axes, 4 for the labels of a series
const text = (what, words, {place = [0, 0], one = 0, two = 0, flags = 0, more = []} = {}) =>
  box(
    0x1025,
    cat(u8(2, 2), u16(1), u32(0), nothing(16), u16(flags, 0x4d, 0, 0)),
    position(...place, 0, 0),
    record(0x1026, u16(0)),
    link(0),
    words && record(0x100d, u16(0), X.text8(words)),
    record(0x1027, u16(what, one, two)),
    more
  );

// All of the records between the BOF and the EOF. `sides` has one or two lists of groups
const chart = ({list = [series(0)], groups, axes = [categories(), values()], more = [], after = [], blanks = 0, size = [400, 300], flags = 2}) => [
  box(
    0x1002,
    u32(0, 0, size[0] * 65536, size[1] * 65536),
    ...list,
    record(0x1044, u16(flags), u8(blanks, 0)),
    box(0x1041, nothing(18), position(400, 400, 3200, 3200), ...axes, ...groups),
    ...more
  ),
  ...after,
];

const ANCHOR = [0, 1, 0, 2, 0, 9, 0, 20, 0];
// a chart in a sheet
const shape = (records, {id = 1, anchor = ANCHOR, props = []} = {}) => ({
  type: 201,
  props,
  anchor,
  object: cat(X.object(5, id), X.BOF(0x20), ...records, X.EOF),
});
// what Excel 2007 adds to a record: a list of [type, name, value]
const added = (parent, ...list) => {
  const items = list.map(([type, name, value]) => {
    const data = {2: () => u8(value, 0), 3: () => cat(u32(0), f64(value)), 4: () => u32(value), 6: () => u16(value), 7: () => cat(u32(value.length), value)}[type];
    return cat(u8(type, 0), u16(name), data ? data() : u8());
  });
  const chain = cat(u8(0, 0), u16(parent), ...items);
  return record(0x89e, u16(0x89e, 0), nothing(8), u32(chain.length), chain, u32(0x7ffcb422));
};

module.exports = {box, nothing, LINKS, area, link, format, series, group, categories, values, depth, position, text, chart, shape, added};
