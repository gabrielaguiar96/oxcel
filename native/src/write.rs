//! Packed sheets to xlsx. The XML is the same, byte for byte, as the XML that ExcelJS writes.
use crate::kinds::*;
use crate::pack::{Mark, Packer};
use crate::zip::{self, Piece};
use crate::WriteRowAttributes;
use rayon::prelude::*;
use std::collections::HashMap;

pub struct Sheet<'a> {
    pub head: &'a str,
    pub tail: &'a str,
    pub rows: &'a [u32],
    pub ends: &'a [u32],
    pub spans: &'a [u32],
    pub attributes: &'a [WriteRowAttributes],
    pub cols: &'a [u32],
    pub types: &'a [u8],
    pub values: &'a [f64],
    pub styles: &'a [u32],
    pub xml: Vec<&'a str>,
    pub strings: Vec<&'a str>,
    pub formulas: Vec<&'a str>,
}

pub struct Strings<'a> {
    pub count: u32,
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
    byte < 32 || matches!(byte, b'"' | b'&' | b'\'' | b'<' | b'>' | 127)
}

fn escape(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    // no early end, so the compiler can look at many bytes at a time
    if !bytes.iter().fold(false, |found, byte| found | is_special(*byte)) {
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
            _ => continue,
        };
        out.extend_from_slice(&bytes[last..i]);
        out.extend_from_slice(new);
        last = i + 1;
    }
    out.extend_from_slice(&bytes[last..]);
}

fn put_integer(out: &mut Vec<u8>, n: impl itoa::Integer) {
    out.extend_from_slice(itoa::Buffer::new().format(n).as_bytes());
}

/// as String(n) in JavaScript
fn put_number(out: &mut Vec<u8>, n: f64) {
    if n.fract() == 0.0 && n.abs() < 1e15 {
        put_integer(out, n as i64);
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

/// Where the next row starts in the lists of the sheet
struct Cursor {
    attribute: usize,
    cell: usize,
    formula: usize,
}

impl Sheet<'_> {
    /// `Packer` is for the level that nobody asks for, and for cells that it knows
    fn is_plain(&self, level: u32) -> bool {
        let others = self.types.iter().filter(|kind| **kind >= XML).count();
        level == DEFAULT_LEVEL && others <= self.types.len() / 16
    }

    /// `ids` are the final indexes of the shared strings
    fn pack(&self, level: u32, ids: Option<&[u32]>) -> Vec<Piece> {
        if self.rows.is_empty() {
            return vec![zip::pack(
                format!("{}<sheetData/>{}", self.head, self.tail).into_bytes(),
                level,
                true,
                true,
            )];
        }
        let max_col = self.cols.iter().max().copied().unwrap_or(0);
        let opens: Vec<Vec<u8>> = (0..=max_col)
            .map(|col| [b"<c r=\"", &letters(col)[..]].concat())
            .collect();
        let plain = self.is_plain(level);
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
                        out.extend_from_slice(b"<sheetData>");
                    }
                };
                let tail = |out: &mut Vec<u8>| {
                    if k == last {
                        out.extend_from_slice(b"</sheetData>");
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
                        self.render::<true>(&mut packer.xml, r, &mut cursor, &opens, ids, &mut marks);
                        packer.row(start, &marks);
                    }
                    tail(&mut packer.xml);
                    packer.text();
                    return packer.finish(k == last);
                }
                let mut out = Vec::with_capacity(cells * 40 + range.len() * 64 + 1024);
                head(&mut out);
                for r in range {
                    self.render::<false>(&mut out, r, &mut cursor, &opens, ids, &mut vec![]);
                }
                tail(&mut out);
                zip::pack(out, level, k == 0, k == last)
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
        opens: &[Vec<u8>],
        ids: Option<&[u32]>,
        marks: &mut Vec<Mark>,
    ) {
        let mut buffer = itoa::Buffer::new();
        let number = buffer.format(self.rows[r]).as_bytes();
        let attributes = self
            .attributes
            .get(cursor.attribute)
            .filter(|a| a.row as usize == r);
        if attributes.is_some() {
            cursor.attribute += 1;
        }
        out.extend_from_slice(b"<row r=\"");
        out.extend_from_slice(number);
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
                col: self.cols[i],
                number: out.len(),
                more: 0,
                value: 0,
                end: 0,
            };
            if kind == XML {
                out.extend_from_slice(self.xml[value as usize].as_bytes());
                if MARK {
                    marks.push(mark);
                }
                continue;
            }
            out.extend_from_slice(&opens[self.cols[i] as usize]);
            mark.number = out.len();
            out.extend_from_slice(number);
            mark.more = out.len();
            out.push(b'"');
            if self.styles[i] > 0 {
                out.extend_from_slice(b" s=\"");
                put_integer(out, self.styles[i]);
                out.push(b'"');
            }
            if kind == EMPTY {
                out.extend_from_slice(b"/>");
                if MARK {
                    mark.value = out.len();
                    mark.end = out.len();
                    marks.push(mark);
                }
                continue;
            }
            let result = kind & !FORMULA;
            out.extend_from_slice(match result {
                SHARED => b" t=\"s\">",
                BOOLEAN => b" t=\"b\">",
                RESULT => b" t=\"str\">",
                _ => b">",
            });
            if kind & FORMULA != 0 {
                out.extend_from_slice(b"<f>");
                escape(out, self.formulas[cursor.formula]);
                out.extend_from_slice(b"</f>");
                cursor.formula += 1;
            }
            if result != EMPTY {
                out.extend_from_slice(b"<v>");
                mark.value = out.len();
                if let (SHARED, Some(ids)) = (result, ids) {
                    put_integer(out, ids[value as usize]);
                } else if result == RESULT {
                    escape(out, self.strings[value as usize]);
                } else {
                    put_number(out, value);
                }
                // of a cell with a formula or a text nothing is known
                if kind < XML {
                    mark.end = out.len();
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

    fn pack(&self, level: u32) -> Vec<Piece> {
        let ranges = ranges(self.list.len(), 1024, self.list.len());
        // `Packer` is for the level that nobody asks for. In long texts a real search finds more
        let size: usize = self.list.iter().map(|text| text.len()).sum();
        let is_short = level == DEFAULT_LEVEL && size <= self.list.len() * 48;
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
                let mut rich = self.rich.partition_point(|(index, _)| *index < range.start);
                for i in range {
                    let out = packer.as_mut().map_or(&mut plain, |p| &mut p.xml);
                    if self.rich.get(rich).is_some_and(|(index, _)| *index == i) {
                        out.extend_from_slice(self.rich[rich].1.as_bytes());
                        rich += 1;
                        continue;
                    }
                    let text = self.list[i];
                    let preserve = text.starts_with(is_js_space) || text.ends_with(is_js_space) || text.contains('\n');
                    out.extend_from_slice(if preserve { b"<si><t xml:space=\"preserve\">" } else { b"<si><t>" });
                    let start = out.len();
                    escape(out, text);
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
                        packer.finish(k == last)
                    }
                    None => zip::pack(plain, level, k == 0, k == last),
                }
            })
            .collect()
    }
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
                Data::Sheet(sheet) => sheet.pack(level, ids.as_deref()),
                Data::Strings(strings) => strings.pack(level),
            };
            (name, pieces)
        })
        .collect();
    zip::build(files, level)
}
