//! Packed sheets to xlsx. The XML is the same, byte for byte, as the XML that ExcelJS writes.
use crate::kinds::*;
use crate::zip::{self, Piece};
use crate::WriteRowAttributes;
use rayon::prelude::*;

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
    pub list: Vec<&'a str>,
    /// index and XML of the ones with format
    pub rich: Vec<(usize, &'a str)>,
}

pub enum Data<'a> {
    Bytes(&'a [u8]),
    Sheet(Sheet<'a>),
    Strings(Strings<'a>),
}

fn escape(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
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

impl Sheet<'_> {
    fn pack(&self, level: u32) -> Vec<Piece> {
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
        // which formula is the first one of each range
        let ranges = ranges(self.rows.len(), 512, self.cols.len());
        let mut formula = 0;
        let mut cell = 0;
        let starts: Vec<usize> = ranges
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
                formula
            })
            .collect();
        let last = ranges.len() - 1;
        ranges
            .into_par_iter()
            .enumerate()
            .map(|(k, range)| {
                let mut out = Vec::with_capacity(range.len() * 512);
                if k == 0 {
                    out.extend_from_slice(self.head.as_bytes());
                    out.extend_from_slice(b"<sheetData>");
                }
                self.render(&mut out, range, starts[k], &opens);
                if k == last {
                    out.extend_from_slice(b"</sheetData>");
                    out.extend_from_slice(self.tail.as_bytes());
                }
                zip::pack(out, level, k == 0, k == last)
            })
            .collect()
    }

    fn render(&self, out: &mut Vec<u8>, rows: std::ops::Range<usize>, mut formula: usize, opens: &[Vec<u8>]) {
        let mut attribute = self.attributes.partition_point(|a| (a.row as usize) < rows.start);
        let mut i = if rows.start == 0 {
            0
        } else {
            self.ends[rows.start - 1] as usize
        };
        for r in rows {
            let mut buffer = itoa::Buffer::new();
            let number = buffer.format(self.rows[r]).as_bytes();
            let attributes = self.attributes.get(attribute).filter(|a| a.row as usize == r);
            if attributes.is_some() {
                attribute += 1;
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
            while i < self.ends[r] as usize {
                let (kind, value) = (self.types[i], self.values[i]);
                if kind == XML {
                    out.extend_from_slice(self.xml[value as usize].as_bytes());
                    i += 1;
                    continue;
                }
                out.extend_from_slice(&opens[self.cols[i] as usize]);
                out.extend_from_slice(number);
                out.push(b'"');
                if self.styles[i] > 0 {
                    out.extend_from_slice(b" s=\"");
                    put_integer(out, self.styles[i]);
                    out.push(b'"');
                }
                i += 1;
                if kind == EMPTY {
                    out.extend_from_slice(b"/>");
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
                    escape(out, self.formulas[formula]);
                    out.extend_from_slice(b"</f>");
                    formula += 1;
                }
                if result != EMPTY {
                    out.extend_from_slice(b"<v>");
                    if result == RESULT {
                        escape(out, self.strings[value as usize]);
                    } else {
                        put_number(out, value);
                    }
                    out.extend_from_slice(b"</v>");
                }
                out.extend_from_slice(b"</c>");
            }
            if out.len() == empty + 1 {
                out.truncate(empty);
                out.extend_from_slice(b"/>");
            } else {
                out.extend_from_slice(b"</row>");
            }
        }
    }
}

impl Strings<'_> {
    fn pack(&self, level: u32) -> Vec<Piece> {
        let ranges = ranges(self.list.len(), 1024, self.list.len());
        let last = ranges.len() - 1;
        ranges
            .into_par_iter()
            .enumerate()
            .map(|(k, range)| {
                let mut out = Vec::with_capacity(range.len() * 48 + 256);
                if k == 0 {
                    out.extend_from_slice(
                        format!(
                            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{}\" uniqueCount=\"{}\">",
                            self.count,
                            self.list.len()
                        )
                        .as_bytes(),
                    );
                }
                let mut rich = self.rich.partition_point(|(index, _)| *index < range.start);
                for i in range {
                    if self.rich.get(rich).is_some_and(|(index, _)| *index == i) {
                        out.extend_from_slice(self.rich[rich].1.as_bytes());
                        rich += 1;
                        continue;
                    }
                    let text = self.list[i];
                    let preserve = text.starts_with(is_js_space) || text.ends_with(is_js_space) || text.contains('\n');
                    out.extend_from_slice(if preserve { b"<si><t xml:space=\"preserve\">" } else { b"<si><t>" });
                    escape(&mut out, text);
                    out.extend_from_slice(b"</t></si>");
                }
                if k == last {
                    out.extend_from_slice(b"</sst>");
                }
                zip::pack(out, level, k == 0, k == last)
            })
            .collect()
    }
}

pub fn write(parts: Vec<(String, Data)>, level: u32) -> Result<Vec<u8>> {
    let files = parts
        .into_par_iter()
        .map(|(name, data)| {
            let pieces = match data {
                Data::Bytes(bytes) => vec![zip::pack(bytes.to_vec(), level, true, true)],
                Data::Sheet(sheet) => sheet.pack(level),
                Data::Strings(strings) => strings.pack(level),
            };
            (name, pieces)
        })
        .collect();
    zip::build(files, level)
}
