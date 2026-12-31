//! Packed sheets to xlsx. The XML is the same, byte for byte, as the XML that ExcelJS writes.
use crate::kinds::*;
use crate::pack::{Mark, Packer};
use crate::zip::{self, Piece};
use rayon::prelude::*;
use std::collections::HashMap;

pub struct RowAttributes<'a> {
    pub row: u32,
    pub before: &'a str,
    pub middle: &'a str,
    pub after: &'a str,
}

pub struct Sheet<'a> {
    pub head: &'a str,
    pub tail: &'a str,
    pub rows: &'a [u32],
    pub ends: &'a [u32],
    pub spans: &'a [u32],
    pub attributes: Vec<RowAttributes<'a>>,
    pub cols: &'a [u16],
    pub types: &'a [u8],
    pub values: &'a [f64],
    pub styles: &'a [u32],
    pub xml: Vec<&'a str>,
    pub strings: Vec<&'a str>,
    pub formulas: Vec<&'a str>,
}

pub struct Strings<'a> {
    pub count: u32,
    /// where the texts of the list are, in the same order. There is always one
    pub pieces: Vec<&'a str>,
    /// `list` may have a text more than once
    pub has_repeats: bool,
    pub list: Vec<&'a str>,
    /// index and XML of the ones with format
    pub rich: Vec<(usize, &'a str)>,
}

pub enum Data<'a> {
    Bytes(&'a [u8]),
    Sheet(Sheet<'a>),
    Strings(Strings<'a>),
}

/// may be more than a copy
fn is_special(byte: u8) -> bool {
    byte < 32 || matches!(byte, b'"' | b'&' | b'\'' | b'<' | b'>' | 127 | 0xef)
}

fn escape(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    // The ends of lines and the tabs stay as they are, and many texts have some.
    // No early end, so the compiler can look at many bytes at a time
    let changes = |byte: u8| is_special(byte) & !matches!(byte, b'\t' | b'\n' | b'\r');
    if !bytes.iter().fold(false, |found, byte| found | changes(*byte)) {
        return out.extend_from_slice(bytes);
    }
    let mut last = 0;
    for (i, byte) in bytes.iter().enumerate() {
        let new: &[u8] = match byte {
            b'"' => b"&quot;",
            b'&' => b"&amp;",
            b'\'' => b"&apos;",
            b'<' => b"&lt;",
            b'>' => b"&gt;",
            0..=8 | 11 | 12 | 14..=31 | 127 => b"",
            // U+FFFE and U+FFFF
            0xef if bytes[i + 1] == 0xbf && bytes[i + 2] >= 0xbe => {
                out.extend_from_slice(&bytes[last..i]);
                last = i + 3;
                continue;
            }
            _ => continue,
        };
        out.extend_from_slice(&bytes[last..i]);
        out.extend_from_slice(new);
        last = i + 1;
    }
    out.extend_from_slice(&bytes[last..]);
}

/// In a `<t>`, a `<v>` and an `<f>`, `_x000D_` is the character with that number. A text that looks like that needs another
/// escape for its first character
fn escape_text(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    let mut last = 0;
    for at in memchr::memchr_iter(b'_', bytes) {
        if let [b'_', b'x', digits @ .., b'_'] = &bytes[at..bytes.len().min(at + 7)] {
            if digits.len() == 4 && digits.iter().all(u8::is_ascii_hexdigit) {
                escape(out, &text[last..at]);
                out.extend_from_slice(b"_x005F_");
                last = at + 1;
            }
        }
    }
    escape(out, &text[last..]);
}

/// Says of the parts of a long text, one after the other, if all their bytes are good. Most are, so to
/// look at the long text is much faster than to look at each part
pub struct Good<'a, F> {
    text: &'a [u8],
    is_good: F,
    /// all is good from `start` to `end`
    start: usize,
    end: usize,
    /// before this there is something else, or nobody knows
    next: usize,
}

impl<'a, F: Fn(u8) -> bool> Good<'a, F> {
    const STEP: usize = 64;

    pub fn new(text: &'a str, is_good: F) -> Self {
        let text = text.as_bytes();
        Good {
            text,
            is_good,
            start: 0,
            end: 0,
            next: 0,
        }
    }

    /// where a part of the long text begins, if this is one of its parts
    #[inline(always)]
    fn place(&self, part: &str) -> Option<usize> {
        let from = (part.as_ptr() as usize).wrapping_sub(self.text.as_ptr() as usize);
        (from <= self.text.len() && part.len() <= self.text.len() - from).then_some(from)
    }

    /// false if it is not known
    #[inline(always)]
    pub fn has(&mut self, from: usize, to: usize) -> bool {
        (self.start <= from && to <= self.end) || (from >= self.next && self.look(from, to))
    }

    fn look(&mut self, from: usize, to: usize) -> bool {
        self.start = from;
        self.end = from;
        self.next = from + Self::STEP;
        for bytes in self.text[from..].chunks_exact(Self::STEP).take(64) {
            // no early end, so the compiler can look at many bytes at a time
            if !bytes.iter().fold(true, |good, byte| good & (self.is_good)(*byte)) {
                break;
            }
            self.end += Self::STEP;
            self.next = self.end;
        }
        to <= self.end
    }
}

fn put_integer(out: &mut Vec<u8>, n: impl itoa::Integer) {
    out.extend_from_slice(itoa::Buffer::new().format(n).as_bytes());
}

/// The absolute value times 100, if two digits after the point say all about it. Money is like this,
/// and it is faster than the shortest text of any number. Up to 2^43 no two of these numbers are the
/// same f64, and no shorter text gives the same one
fn to_cents(n: f64) -> Option<u64> {
    let n = n.abs();
    if !(0.01..8e12).contains(&n) {
        return None;
    }
    let cents = (n * 100.0 + 0.5) as u64;
    (cents as f64 / 100.0 == n).then_some(cents)
}

/// as String(n) in JavaScript
fn put_number(out: &mut Vec<u8>, n: f64) {
    if n.abs() < 1e15 && n as i64 as f64 == n {
        put_integer(out, n as i64);
    } else if let Some(cents) = to_cents(n) {
        if n.is_sign_negative() {
            out.push(b'-');
        }
        put_integer(out, cents / 100);
        let (ten, one) = (cents / 10 % 10, cents % 10);
        out.extend_from_slice(&[b'.', b'0' + ten as u8]);
        if one > 0 {
            out.push(b'0' + one as u8);
        }
    } else {
        out.extend_from_slice(ryu_js::Buffer::new().format(n).as_bytes());
    }
}

/// \s in JavaScript
fn is_js_space(c: char) -> bool {
    c == '\u{feff}' || (c.is_whitespace() && c != '\u{85}')
}

fn letters(mut col: u32) -> Vec<u8> {
    let mut out = vec![];
    while col > 0 {
        out.insert(0, b'A' + ((col - 1) % 26) as u8);
        col = (col - 1) / 26;
    }
    out
}

/// The level of ExcelJS if the user gives none
const DEFAULT_LEVEL: u32 = 6;

/// What one piece may have if there is only one thread: about 32 MB of XML
const MAX_CELLS: usize = 800_000;

/// `count` things in ranges of `min` or more. `cells` says how much XML they are
fn ranges(count: usize, min: usize, cells: usize) -> Vec<std::ops::Range<usize>> {
    let step = match rayon::current_num_threads() {
        1 if cells <= MAX_CELLS => count.max(1),
        1 => (count / cells.div_ceil(MAX_CELLS)).max(1),
        // small enough to keep little XML in memory
        n => (count / (n * 2)).clamp(min, min * 16),
    };
    (0..count.div_ceil(step).max(1))
        .map(|k| k * step..((k + 1) * step).min(count))
        .collect()
}

/// A short text that is in many cells. To copy a fixed number of bytes and take back the last ones
/// is much faster than to copy as many as there are
struct Short {
    bytes: [u8; 32],
    length: usize,
}

impl Short {
    /// `text` has 32 bytes at most
    fn new(text: &[u8]) -> Self {
        let mut bytes = [0; 32];
        bytes[..text.len()].copy_from_slice(text);
        Short {
            bytes,
            length: text.len(),
        }
    }

    #[inline(always)]
    fn put(&self, out: &mut Vec<u8>) {
        let length = out.len() + self.length;
        out.extend_from_slice(&self.bytes);
        out.truncate(length);
    }
}

/// What the cells of a sheet have in common
struct Common<'a> {
    /// `<c r="A` for each column
    opens: Vec<Short>,
    /// `" s="1" t="s"><v>` for each style and each of the first four kinds, and then for texts
    tags: Vec<Short>,
    /// the final indexes of the shared strings
    ids: Option<&'a [u32]>,
}

/// Where the next row starts in the lists of the sheet
struct Cursor {
    attribute: usize,
    cell: usize,
    formula: usize,
}

/// How to compress a file, or a part of it
#[derive(Clone, Copy)]
pub struct Packing {
    pub level: u32,
    /// The fastest level: `Packer` is better for that
    pub quick: bool,
    /// if nothing comes after this
    pub is_last: bool,
}

impl Packing {
    fn whole(level: u32) -> Self {
        Packing {
            level,
            quick: level == 1,
            is_last: true,
        }
    }

    fn pack(&self, bytes: Vec<u8>, first: bool, last: bool) -> Piece {
        let level = if self.quick { 1 } else { self.level };
        zip::pack(bytes, level, first, last && self.is_last)
    }
}

/// Without `xml:space`, Excel takes away the spaces around the text of a `<v>` or an `<f>`
fn is_spaced(text: &str) -> bool {
    let is_space = |byte: Option<&u8>| byte.is_some_and(|byte| *byte <= b' ');
    is_space(text.as_bytes().first()) || is_space(text.as_bytes().last())
}

/// In the place of the `>` at the end of `out`
fn keep_spaces(out: &mut Vec<u8>) {
    out.pop();
    out.extend_from_slice(b" xml:space=\"preserve\">");
}

const TAGS: [&str; 5] = ["/>", "><v>", " t=\"s\"><v>", " t=\"b\"><v>", " t=\"str\"><v>"];

impl Sheet<'_> {
    /// `Packer` is for the level that nobody asks for, and for cells that it knows
    fn is_plain(&self, packing: Packing) -> bool {
        let others = self
            .types
            .iter()
            .filter(|kind| **kind >= XML && **kind != RESULT)
            .count();
        packing.quick || (packing.level == DEFAULT_LEVEL && others <= self.types.len() / 16)
    }

    fn pack(&self, packing: Packing, ids: Option<&[u32]>) -> Vec<Piece> {
        if self.rows.is_empty() {
            return vec![packing.pack([self.head, self.tail].concat().into_bytes(), true, true)];
        }
        let max_col = self.cols.iter().max().copied().unwrap_or(0) as u32;
        let max_style = self.styles.iter().max().copied().unwrap_or(0);
        let common = Common {
            opens: (0..=max_col)
                .map(|col| Short::new(&[b"<c r=\"", &letters(col)[..]].concat()))
                .collect(),
            tags: (0..=max_style)
                .flat_map(|style| TAGS.map(|end| (style, end)))
                .map(|(style, end)| match style {
                    0 => Short::new(format!("\"{end}").as_bytes()),
                    _ => Short::new(format!("\" s=\"{style}\"{end}").as_bytes()),
                })
                .collect(),
            ids,
        };
        let plain = self.is_plain(packing);
        // `Packer` does not need the whole XML in memory
        let ranges = ranges(self.rows.len(), 512, if plain { 0 } else { self.cols.len() });
        // which formula is the first one of each range
        let mut formula = 0;
        let mut cell = 0;
        let starts: Vec<Cursor> = ranges
            .iter()
            .map(|range| {
                let first = if range.start == 0 {
                    0
                } else {
                    self.ends[range.start - 1] as usize
                };
                formula += self.types[cell..first]
                    .iter()
                    .filter(|kind| **kind & FORMULA != 0)
                    .count();
                cell = first;
                Cursor {
                    attribute: self
                        .attributes
                        .partition_point(|a| (a.row as usize) < range.start),
                    cell,
                    formula,
                }
            })
            .collect();
        let last = ranges.len() - 1;
        ranges
            .into_par_iter()
            .zip(starts)
            .enumerate()
            .map(|(k, (range, mut cursor))| {
                let cells = self.ends[range.end - 1] as usize - cursor.cell;
                let head = |out: &mut Vec<u8>| {
                    if k == 0 {
                        out.extend_from_slice(self.head.as_bytes());
                    }
                };
                let tail = |out: &mut Vec<u8>| {
                    if k == last {
                        out.extend_from_slice(self.tail.as_bytes());
                    }
                };
                if plain {
                    let mut packer = Packer::new(cells * 5 + range.len() * 8 + 1024, max_col as usize);
                    head(&mut packer.xml);
                    packer.text();
                    let mut marks = vec![];
                    for r in range {
                        let start = packer.xml.len();
                        marks.clear();
                        self.render::<true>(&mut packer.xml, r, &mut cursor, &common, &mut marks);
                        packer.row(start, &marks);
                    }
                    tail(&mut packer.xml);
                    packer.text();
                    return packer.finish(k == last && packing.is_last);
                }
                let mut out = Vec::with_capacity(cells * 40 + range.len() * 64 + 1024);
                head(&mut out);
                for r in range {
                    self.render::<false>(&mut out, r, &mut cursor, &common, &mut vec![]);
                }
                tail(&mut out);
                packing.pack(out, k == 0, k == last)
            })
            .collect()
    }

    /// Adds a row to `out`, and with `MARK` says where its cells are
    #[inline(always)]
    fn render<const MARK: bool>(
        &self,
        out: &mut Vec<u8>,
        r: usize,
        cursor: &mut Cursor,
        common: &Common,
        marks: &mut Vec<Mark>,
    ) {
        let number = Short::new(itoa::Buffer::new().format(self.rows[r]).as_bytes());
        let attributes = self
            .attributes
            .get(cursor.attribute)
            .filter(|a| a.row as usize == r);
        if attributes.is_some() {
            cursor.attribute += 1;
        }
        out.extend_from_slice(b"<row r=\"");
        number.put(out);
        out.push(b'"');
        if let Some(a) = attributes {
            out.extend_from_slice(a.before.as_bytes());
        }
        if self.spans[r * 2] > 0 {
            out.extend_from_slice(b" spans=\"");
            put_integer(out, self.spans[r * 2]);
            out.push(b':');
            put_integer(out, self.spans[r * 2 + 1]);
            out.push(b'"');
        }
        if let Some(a) = attributes {
            out.extend_from_slice(a.middle.as_bytes());
        }
        out.extend_from_slice(b" x14ac:dyDescent=\"0.25\"");
        if let Some(a) = attributes {
            out.extend_from_slice(a.after.as_bytes());
        }

        let empty = out.len();
        out.push(b'>');
        for i in cursor.cell..self.ends[r] as usize {
            let (kind, value) = (self.types[i], self.values[i]);
            let mut mark = Mark {
                col: self.cols[i] as u32,
                number: out.len(),
                more: 0,
                value: 0,
                end: 0,
                is_text: kind == RESULT,
            };
            if kind == XML {
                out.extend_from_slice(self.xml[value as usize].as_bytes());
                if MARK {
                    marks.push(mark);
                }
                continue;
            }
            common.opens[self.cols[i] as usize].put(out);
            mark.number = out.len();
            number.put(out);
            mark.more = out.len();
            if kind < XML || kind == RESULT {
                let tag = if kind == RESULT { 4 } else { kind as usize };
                common.tags[self.styles[i] as usize * TAGS.len() + tag].put(out);
                let is_spaced = kind == RESULT && is_spaced(self.strings[value as usize]);
                if is_spaced {
                    keep_spaces(out);
                }
                mark.value = out.len();
                match (kind, common.ids) {
                    (EMPTY, _) => {}
                    (RESULT, _) => escape_text(out, self.strings[value as usize]),
                    (SHARED, Some(ids)) => put_integer(out, ids[value as usize]),
                    (SHARED, None) => put_integer(out, value as u32),
                    _ => put_number(out, value),
                }
                // the packer does not know this tag
                mark.end = if is_spaced { 0 } else { out.len() };
                if kind != EMPTY {
                    out.extend_from_slice(b"</v></c>");
                }
                if MARK {
                    marks.push(mark);
                }
                continue;
            }
            // a cell with a formula. The packer does not know its parts
            out.push(b'"');
            if self.styles[i] > 0 {
                out.extend_from_slice(b" s=\"");
                put_integer(out, self.styles[i]);
                out.push(b'"');
            }
            let result = kind & !FORMULA;
            out.extend_from_slice(match result {
                BOOLEAN => b" t=\"b\"><f>",
                RESULT => b" t=\"str\"><f>",
                _ => b"><f>",
            });
            if is_spaced(self.formulas[cursor.formula]) {
                keep_spaces(out);
            }
            escape_text(out, self.formulas[cursor.formula]);
            out.extend_from_slice(b"</f>");
            cursor.formula += 1;
            if result != EMPTY {
                out.extend_from_slice(b"<v>");
                if result == RESULT {
                    if is_spaced(self.strings[value as usize]) {
                        keep_spaces(out);
                    }
                    escape_text(out, self.strings[value as usize]);
                } else {
                    put_number(out, value);
                }
                out.extend_from_slice(b"</v>");
            }
            out.extend_from_slice(b"</c>");
            if MARK {
                marks.push(mark);
            }
        }
        cursor.cell = self.ends[r] as usize;
        if out.len() == empty + 1 {
            out.truncate(empty);
            out.extend_from_slice(b"/>");
        } else {
            out.extend_from_slice(b"</row>");
        }
    }
}

impl Strings<'_> {
    /// Leaves each text in the list only once. Gives the new index for each old one
    fn unique(&mut self) -> Vec<u32> {
        let mut found =
            HashMap::with_capacity_and_hasher(self.list.len(), foldhash::fast::RandomState::default());
        let mut rich = self.rich.iter_mut().peekable();
        let mut n = 0;
        (0..self.list.len())
            .map(|i| {
                let text = self.list[i];
                let id = match rich.next_if(|(index, _)| *index == i) {
                    Some((index, _)) => {
                        *index = n;
                        n
                    }
                    None => *found.entry(text).or_insert(n),
                };
                if id == n {
                    self.list[n] = text;
                    n += 1;
                }
                if i + 1 == self.list.len() {
                    self.list.truncate(n);
                }
                id as u32
            })
            .collect()
    }

    fn pack(&self, packing: Packing) -> Vec<Piece> {
        let ranges = ranges(self.list.len(), 1024, self.list.len());
        // `Packer` is for the level that nobody asks for. In long texts a real search finds more
        let size: usize = self.list.iter().map(|text| text.len()).sum();
        let is_short = (packing.quick || packing.level == DEFAULT_LEVEL) && size <= self.list.len() * 48;
        let last = ranges.len() - 1;
        ranges
            .into_par_iter()
            .enumerate()
            .map(|(k, range)| {
                let mut packer = is_short.then(|| Packer::new(range.len() * 8 + 256, 0));
                let mut plain = Vec::with_capacity(if packer.is_some() { 0 } else { range.len() * 48 + 256 });
                if k == 0 {
                    let head = format!(
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{}\" uniqueCount=\"{}\">",
                        self.count,
                        self.list.len()
                    );
                    packer.as_mut().map_or(&mut plain, |p| &mut p.xml).extend_from_slice(head.as_bytes());
                }
                let mut places = vec![];
                let is_plain = |byte: u8| !is_special(byte) & (byte != b'_');
                let mut piece = 0;
                let mut good = Good::new(self.pieces[0], is_plain);
                let mut rich = self.rich.partition_point(|(index, _)| *index < range.start);
                for i in range {
                    let out = packer.as_mut().map_or(&mut plain, |p| &mut p.xml);
                    if self.rich.get(rich).is_some_and(|(index, _)| *index == i) {
                        out.extend_from_slice(self.rich[rich].1.as_bytes());
                        rich += 1;
                        continue;
                    }
                    let text = self.list[i];
                    let mut from = good.place(text);
                    while from.is_none() && piece + 1 < self.pieces.len() {
                        piece += 1;
                        good = Good::new(self.pieces[piece], is_plain);
                        from = good.place(text);
                    }
                    let is_good = from.is_some_and(|from| good.has(from, from + text.len()));
                    // a space of one byte that is good
                    let has_space = |byte: Option<&u8>| byte.is_some_and(|byte| *byte == b' ');
                    let is_ascii = |byte: Option<&u8>| byte.is_none_or(u8::is_ascii);
                    let (first, end) = (text.as_bytes().first(), text.as_bytes().last());
                    let preserve = if is_good && is_ascii(first) && is_ascii(end) {
                        has_space(first) || has_space(end)
                    } else {
                        text.starts_with(is_js_space) || text.ends_with(is_js_space) || text.contains('\n')
                    };
                    out.extend_from_slice(if preserve { b"<si><t xml:space=\"preserve\">" } else { b"<si><t>" });
                    let start = out.len();
                    if is_good {
                        out.extend_from_slice(text.as_bytes());
                    } else {
                        escape_text(out, text);
                    }
                    let end = out.len();
                    out.extend_from_slice(b"</t></si>");
                    if let Some(packer) = &mut packer {
                        // many at once: a match can go on into the next string
                        places.push((start, end));
                        if places.len() == 256 {
                            packer.strings(&places);
                            places.clear();
                        }
                    }
                }
                let out = packer.as_mut().map_or(&mut plain, |p| &mut p.xml);
                if k == last {
                    out.extend_from_slice(b"</sst>");
                }
                match packer {
                    Some(mut packer) => {
                        packer.strings(&places);
                        packer.text();
                        packer.finish(k == last && packing.is_last)
                    }
                    None => packing.pack(plain, k == 0, k == last),
                }
            })
            .collect()
    }
}

/// A part of a file: `Data` that `packing` says how to compress
pub fn piece(data: Data, packing: Packing) -> Piece {
    let mut pieces = match data {
        Data::Bytes(bytes) => vec![packing.pack(bytes.to_vec(), true, true)],
        Data::Sheet(sheet) => sheet.pack(packing, None),
        Data::Strings(strings) => strings.pack(packing),
    }
    .into_iter();
    let mut all = pieces.next().expect("a piece");
    for piece in pieces {
        all.crc.combine(&piece.crc);
        all.size += piece.size;
        all.data.extend(piece.data);
    }
    all
}

pub fn write(mut parts: Vec<(String, Data)>, level: u32) -> Result<Vec<u8>> {
    let ids = parts.iter_mut().find_map(|(_, data)| match data {
        Data::Strings(strings) if strings.has_repeats => Some(strings.unique()),
        _ => None,
    });
    let files = parts
        .into_par_iter()
        .map(|(name, data)| {
            let pieces = match data {
                Data::Bytes(bytes) => vec![zip::pack(bytes.to_vec(), level, true, true)],
                Data::Sheet(sheet) => sheet.pack(Packing::whole(level), ids.as_deref()),
                Data::Strings(strings) => strings.pack(Packing::whole(level)),
            };
            (name, pieces)
        })
        .collect();
    zip::build(files, level)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn random(state: &mut u64) -> u64 {
        *state ^= *state << 13;
        *state ^= *state >> 7;
        *state ^= *state << 17;
        *state
    }

    #[test]
    fn numbers_are_as_in_javascript() {
        let mut state = 0x9e37_79b9_7f4a_7c15;
        let mut check = |n: f64| {
            let mut out = vec![];
            put_number(&mut out, n);
            assert_eq!(
                std::str::from_utf8(&out).unwrap(),
                ryu_js::Buffer::new().format(n)
            );
        };
        for i in 0..3_000_000u64 {
            let bits = random(&mut state);
            let cents = (bits >> (12 + i % 50)) as f64 / 100.0;
            for n in [
                cents,
                f64::from_bits(cents.to_bits() + 1),
                f64::from_bits(cents.to_bits().max(1) - 1),
            ] {
                check(n);
                check(-n);
            }
            let n = f64::from_bits(bits);
            if n.is_finite() {
                check(n);
            }
        }
        for n in [
            0.0,
            -0.0,
            0.01,
            0.001,
            0.009999999999999998,
            8e12,
            7999999999999.99,
            8000000000000.01,
            1e15,
            1e21,
            1e-7,
        ] {
            // ryu_js says 0 for -0 too
            check(n);
        }
    }

    /// It may say that it does not know, but never that a bad part is good
    #[test]
    fn good_parts_have_no_bad_bytes() {
        let mut state = 0x9e37_79b9_7f4a_7c15;
        for rare in [2, 50, 400, 5000] {
            let text: String = (0..40_000)
                .map(|_| if random(&mut state) % rare == 0 { '&' } else { 'a' })
                .collect();
            let mut good = Good::new(&text, |byte| byte != b'&');
            let (mut from, mut found) = (0, 0);
            while from < text.len() {
                let to = (from + random(&mut state) as usize % 30).min(text.len());
                if good.has(from, to) {
                    found += 1;
                    assert!(!text[from..to].contains('&'));
                }
                from = to + 1;
            }
            assert!(rare < 5000 || found > 2000, "{found}");
        }
    }
}
