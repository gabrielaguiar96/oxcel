//! xlsx to packed sheets. Same rules as lib/engine/js-read.js: it knows the XML that spreadsheets
//! really have. What it does not know it refuses, or it gives the text of the cell for ExcelJS.
use crate::kinds::*;
use memchr::memmem::Finder;
use memchr::{memchr, memmem};
use rayon::prelude::*;
use std::borrow::Cow;
use std::collections::HashMap;

/// Many strings as one, with the UTF-16 position where each one ends
#[derive(Default)]
pub struct Texts {
    pub text: String,
    pub ends: Vec<u32>,
    /// what comes after `text`, when all of it is too long for a string of JavaScript. See `cut`
    pub more: Vec<String>,
    at: u32,
}

impl Texts {
    pub fn push(&mut self, text: &str) -> usize {
        self.at += if text.is_ascii() {
            text.len()
        } else {
            // UTF-16 units: one for each character, two for the ones of 4 bytes
            text.bytes()
                .map(|b| usize::from(b & 0xc0 != 0x80) + usize::from(b >= 0xf0))
                .sum::<usize>()
        } as u32;
        self.text.push_str(text);
        self.ends.push(self.at);
        self.ends.len() - 1
    }

    /// a text of `units` UTF-16 units
    fn push_known(&mut self, text: &str, units: usize) {
        self.at += units as u32;
        self.text.push_str(text);
        self.ends.push(self.at);
    }

    /// Moves what a string of JavaScript has no room for to `more`. No text is in two pieces
    fn cut(&mut self, max: usize) -> Result<()> {
        if self.at as usize <= max {
            return Ok(());
        }
        let (mut from, mut start, mut next) = (0, 0u32, 0);
        let mut pieces = Vec::new();
        while next < self.ends.len() {
            let count = self.ends[next..].partition_point(|end| (end - start) as usize <= max);
            if count == 0 {
                return Err(Fail::TooBig(0));
            }
            next += count;
            let end = self.ends[next - 1];
            let to = from + bytes_of(&self.text.as_bytes()[from..], (end - start) as usize);
            pieces.push(self.text[from..to].to_string());
            (from, start) = (to, end);
        }
        self.text = pieces.remove(0);
        self.more = pieces;
        Ok(())
    }

    /// all of them, before `cut`
    #[allow(dead_code)] // only for oxcel-rows
    pub fn iter(&self) -> impl Iterator<Item = &str> {
        let (mut from, mut start) = (0, 0);
        self.ends.iter().map(move |end| {
            let to = from + bytes_of(&self.text.as_bytes()[from..], (end - start) as usize);
            let text = &self.text[from..to];
            (from, start) = (to, *end);
            text
        })
    }

    fn append(&mut self, other: Texts) {
        self.text.push_str(&other.text);
        let at = self.at;
        self.ends.extend(other.ends.iter().map(|end| end + at));
        self.at += other.at;
    }
}

/// how many bytes the first `units` UTF-16 units of this UTF-8 text have
pub fn bytes_of(text: &[u8], units: usize) -> usize {
    // only this text decides, not the ones around it
    if text.get(..units).is_some_and(<[u8]>::is_ascii) {
        return units;
    }
    let (mut at, mut left) = (0, units);
    while left > 0 {
        let (bytes, units) = match text[at] {
            0..=0x7f => (1, 1),
            0x80..=0xdf => (2, 1),
            0xe0..=0xef => (3, 1),
            _ => (4, 2),
        };
        at += bytes;
        left -= units;
    }
    at
}

/// The t, si and ref in the tag of a formula
pub type Share<'a> = [Option<&'a [u8]>; 3];

/// The formulas with a `Share`. One object for each of them would take longer than all the rest: a sheet may have
/// thousands
#[derive(Default)]
pub struct Shares {
    /// four numbers for each: the one of the formula, and then t, si and ref as places in `names`, from 1 on. 0 is for
    /// one that is not there
    pub data: Vec<u32>,
    pub names: Vec<String>,
    numbers: HashMap<String, u32>,
    /// the last t and the last si: most formulas have the ones of the formula before
    last: [u32; 2],
}

impl Shares {
    pub fn push(&mut self, formula: u32, [kind, si, reference]: Share) {
        let kind = self.number(kind, 0);
        let si = self.number(si, 1);
        // each one is another
        let reference = reference.map_or(0, |text| self.add(lossy(text)));
        self.data.extend([formula, kind, si, reference]);
    }

    fn add(&mut self, name: String) -> u32 {
        self.names.push(name);
        self.names.len() as u32
    }

    fn number(&mut self, text: Option<&[u8]>, which: usize) -> u32 {
        let Some(text) = text else {
            return 0;
        };
        let last = self.last[which];
        if last > 0 && self.names[last as usize - 1].as_bytes() == text {
            return last;
        }
        self.last[which] = self.number_of(text);
        self.last[which]
    }

    fn number_of(&mut self, text: &[u8]) -> u32 {
        let text = text_of(text);
        if let Some(number) = self.numbers.get(text.as_ref()) {
            return *number;
        }
        let number = self.add(text.to_string());
        self.numbers.insert(text.into_owned(), number);
        number
    }

    fn append(&mut self, other: Shares, formulas: u32) {
        let names = self.names.len() as u32;
        self.data.extend(other.data.iter().enumerate().map(|(i, number)| match number {
            _ if i % 4 == 0 => number + formulas,
            0 => 0,
            _ => number + names,
        }));
        self.names.extend(other.names);
    }
}

/// Texts of some of the rows or strings, and the places of these in the list of all. An object for each of them would
/// take longer than all the rest
#[derive(Default)]
pub struct Placed {
    pub places: Vec<u32>,
    pub texts: Texts,
}

impl Placed {
    fn push(&mut self, place: usize, text: &[u8]) {
        self.places.push(place as u32);
        self.texts.push(&text_of(text));
    }

    /// `before` is how many rows or strings come before the first one of `other`
    fn append(&mut self, other: Placed, before: u32) {
        self.places.extend(other.places.iter().map(|place| place + before));
        self.texts.append(other.texts);
    }
}

#[derive(Default)]
pub struct Sheet {
    pub rows: Vec<u32>,
    pub ends: Vec<u32>,
    /// the tags of the rows that have more than a number
    pub attributes: Placed,
    pub cols: Vec<u32>,
    pub types: Vec<u8>,
    pub values: Vec<f64>,
    pub styles: Vec<u32>,
    pub strings: Texts,
    pub formulas: Texts,
    pub shares: Shares,
    pub xml: Texts,
}

pub struct SheetFile {
    pub head: String,
    pub tail: String,
    pub sheet: Option<Sheet>,
}

#[derive(Default)]
pub struct Strings {
    pub head: String,
    pub tail: String,
    pub strings: Texts,
    pub xml: Placed,
}

pub enum Content {
    Bytes(Vec<u8>),
    Sheet(Box<SheetFile>),
    Strings(Strings),
}

#[derive(Clone, Copy, Default)]
pub struct Limits {
    pub max_rows: usize,
    pub max_cols: usize,
    pub max_total: usize,
    pub max_file: usize,
    /// lib/isolated has it
    pub filled: Option<MaxFilled>,
    /// for WorksheetReader. It has rules of its own for formulas, and for texts without characters
    /// or with white space around them. The cells where it matters it gets as text
    pub is_stream: bool,
    /// the number of the row before the first one
    pub after: u32,
}

fn lossy(bytes: &[u8]) -> String {
    text_of(bytes).into_owned()
}

fn is_space(byte: u8) -> bool {
    matches!(byte, b' ' | b'\n' | b'\r' | b'\t')
}

pub fn ends_name(byte: u8) -> bool {
    is_space(byte) || byte == b'>' || byte == b'/'
}

fn is_control(byte: u8) -> bool {
    byte < b' ' && !is_space(byte)
}

/// if there is something that XML does not allow in a text
fn is_bad(bytes: &[u8]) -> bool {
    bytes.iter().fold(false, |bad, byte| bad | is_control(*byte))
        || (memchr(b']', bytes).is_some() && memmem::find(bytes, b"]]>").is_some())
        || (memchr(0xef, bytes).is_some()
            && memmem::find_iter(bytes, b"\xef\xbf").any(|at| bytes.get(at + 2).is_some_and(|b| *b >= 0xbe)))
}

/// refuses if there is anything but white space
fn check_gap(bytes: &[u8]) -> Result<()> {
    if bytes.iter().all(|b| is_space(*b)) {
        Ok(())
    } else {
        refuse("text between the tags")
    }
}

/// If a text is as it is in the file: nothing but ASCII, and no entity or character that asks for a closer look
fn is_plain(bytes: &[u8]) -> bool {
    bytes
        .iter()
        .fold(true, |plain, byte| plain & matches!(byte, b' '..=b'~') & !matches!(byte, b'&' | b']'))
}

/// As `String::from_utf8_lossy`, that looks at one byte at a time. Nearly all texts are right, and these need less
fn text_of(bytes: &[u8]) -> Cow<'_, str> {
    if bytes.is_ascii() {
        // SAFETY: ASCII is UTF-8
        return Cow::Borrowed(unsafe { std::str::from_utf8_unchecked(bytes) });
    }
    std::str::from_utf8(bytes).map_or_else(|_| String::from_utf8_lossy(bytes), Cow::Borrowed)
}

/// text of an XML node
pub fn decode(bytes: &[u8]) -> Result<Cow<'_, str>> {
    if is_plain(bytes) {
        // SAFETY: ASCII is UTF-8
        return Ok(Cow::Borrowed(unsafe { std::str::from_utf8_unchecked(bytes) }));
    }
    if is_bad(bytes) {
        return refuse("bad character");
    }
    let mut text = text_of(bytes);
    if memchr(b'\r', bytes).is_some() {
        text = Cow::Owned(text.replace("\r\n", "\n").replace('\r', "\n"));
    }
    if memchr(b'&', bytes).is_none() {
        return Ok(text);
    }
    let mut out = String::with_capacity(text.len());
    let mut rest: &str = &text;
    while let Some(at) = rest.find('&') {
        out.push_str(&rest[..at]);
        rest = &rest[at + 1..];
        let Some(end) = rest.find(';') else {
            return refuse("unknown entity");
        };
        let name = &rest[..end];
        out.push(match name {
            "amp" => '&',
            "lt" => '<',
            "gt" => '>',
            "quot" => '"',
            "apos" => '\'',
            _ => {
                let Some(number) = name.strip_prefix('#') else {
                    return refuse("unknown entity");
                };
                let (digits, radix) = match number.strip_prefix('x') {
                    Some(hex) => (hex, 16),
                    None => (number, 10),
                };
                let clean = !digits.is_empty() && digits.bytes().all(|b| (b as char).is_digit(radix));
                match u32::from_str_radix(digits, radix)
                    .ok()
                    .filter(|n| {
                        clean && (*n >= 32 || matches!(n, 9 | 10 | 13)) && !matches!(n, 0xfffe | 0xffff)
                    })
                    .and_then(char::from_u32)
                {
                    Some(c) => c,
                    None => return refuse("unknown entity"),
                }
            }
        });
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    Ok(Cow::Owned(out))
}

/// Calls `f` with the name and the value of each attribute. `tag` is what comes after the name of
/// the element. It refuses all that is not ` name="simple text"`
fn attributes<'a>(tag: &'a [u8], mut f: impl FnMut(&'a [u8], &'a [u8]) -> Result<()>) -> Result<()> {
    let mut seen: [&[u8]; 16] = [b""; 16];
    let mut count = 0;
    let mut i = 0;
    loop {
        let from = i;
        while i < tag.len() && is_space(tag[i]) {
            i += 1;
        }
        if i == tag.len() || (tag[i] == b'/' && i + 1 == tag.len()) {
            return Ok(());
        }
        let start = i;
        while i < tag.len() && (tag[i].is_ascii_alphanumeric() || matches!(tag[i], b'_' | b':' | b'.' | b'-'))
        {
            i += 1;
        }
        let name = &tag[start..i];
        if start == from
            || name.is_empty()
            || !(name[0].is_ascii_alphabetic() || matches!(name[0], b'_' | b':'))
            || i + 2 > tag.len()
            || tag[i] != b'='
            || !matches!(tag[i + 1], b'"' | b'\'')
            || count == seen.len()
            || seen[..count].contains(&name)
        {
            return refuse("unusual attribute");
        }
        seen[count] = name;
        count += 1;

        let quote = tag[i + 1];
        let from = i + 2;
        i = from;
        while i < tag.len() && tag[i] != quote {
            if tag[i] < b' ' || tag[i] == b'<' || tag[i] == b'&' {
                return refuse("unusual attribute");
            }
            i += 1;
        }
        if i == tag.len() {
            return refuse("cut attribute");
        }
        f(name, &tag[from..i])?;
        i += 1;
    }
}

pub fn to_integer(bytes: &[u8]) -> Option<u32> {
    if bytes.is_empty() || bytes.len() > 9 {
        return None;
    }
    let mut n = 0;
    for byte in bytes {
        if !byte.is_ascii_digit() {
            return None;
        }
        n = n * 10 + (byte - b'0') as u32;
    }
    Some(n)
}

/// a number that parseFloat reads in the same way
pub fn to_number(bytes: &[u8]) -> Option<f64> {
    if bytes.len() < 16 && bytes.iter().all(u8::is_ascii_digit) {
        return Some(bytes.iter().fold(0u64, |n, byte| n * 10 + (byte - b'0') as u64) as f64);
    }
    if !bytes
        .iter()
        .all(|b| b.is_ascii_digit() || matches!(b, b'-' | b'+' | b'.' | b'e' | b'E'))
    {
        return None;
    }
    std::str::from_utf8(bytes).ok()?.parse().ok()
}

/// position of the > of the tag that starts at i
fn tag_end(bytes: &[u8], i: usize) -> Result<usize> {
    match memchr(b'>', &bytes[i..]) {
        Some(at) => Ok(i + at),
        None => refuse("cut tag"),
    }
}

/// `<v>text</v>` or `<f>text</f>` whose tag ends at `close`: where the text ends, and if it is
/// only text
fn text_end(bytes: &[u8], close: usize, name: u8) -> Result<(usize, bool)> {
    let mut to = close + 1;
    while to < bytes.len() && bytes[to] != b'<' {
        to += 1;
    }
    if to + 4 > bytes.len() {
        return refuse("cut value");
    }
    Ok((
        to,
        bytes[to + 1] == b'/' && bytes[to + 2] == name && bytes[to + 3] == b'>',
    ))
}

/// The number at the start of `bytes`, and how long it is. Only numbers that need no rounding: the
/// digits and the power of ten are exact, so the division gives the nearest number
fn short_number(bytes: &[u8]) -> Option<(f64, usize)> {
    const POWERS: [f64; 16] = [
        1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15,
    ];
    let negative = bytes.first() == Some(&b'-');
    let from = usize::from(negative);
    let mut n = 0u64;
    let mut i = from;
    let mut point = None;
    // 15 digits, and the point
    for byte in bytes[from..].iter().take(17) {
        let digit = byte.wrapping_sub(b'0');
        if digit < 10 {
            n = n * 10 + u64::from(digit);
        } else if *byte == b'.' && point.is_none() {
            point = Some(i);
        } else {
            break;
        }
        i += 1;
    }
    let digits = i - from - usize::from(point.is_some());
    if digits == 0 || digits > 15 {
        return None;
    }
    let mut value = n as f64;
    if let Some(point) = point {
        value /= POWERS[i - point - 1];
    }
    Some((if negative { -value } else { value }, i))
}

struct QuickCell {
    end: usize,
    col: u32,
    style: u32,
    kind: u8,
    value: f64,
}

/// The start of a cell with an address and perhaps a style, as most programs write it: `<c r="A1" s="1"`.
/// Gives the column, the style and what comes next. `digits` is the number of the row
#[inline(always)]
fn cell_start<'a>(bytes: &'a [u8], start: usize, digits: &[u8]) -> Option<(u32, u32, &'a [u8])> {
    let mut rest = bytes[start..].strip_prefix(b"<c r=\"")?;
    let mut col = 0;
    let mut letters = 0;
    while let [letter @ b'A'..=b'Z', after @ ..] = rest {
        col = col * 26 + u32::from(letter - b'A') + 1;
        letters += 1;
        rest = after;
        if letters > 3 {
            return None;
        }
    }
    rest = rest.strip_prefix(digits)?.strip_prefix(b"\"")?;
    if col == 0 || col > 16384 {
        return None;
    }
    let mut style = 0;
    if let Some(mut after) = rest.strip_prefix(b" s=\"") {
        let mut n = 0;
        while let [digit @ b'0'..=b'9', next @ ..] = after {
            style = style * 10 + u32::from(digit - b'0');
            n += 1;
            after = next;
            if n > 9 {
                return None;
            }
        }
        if n == 0 {
            return None;
        }
        rest = after.strip_prefix(b"\"")?;
    }
    Some((col, style, rest))
}

/// The cells that nearly every file is made of: `<c r="A1" s="1" t="s"><v>1</v></c>` with a number
/// or a shared string, or without a value. None for all others
fn quick_cell(bytes: &[u8], start: usize, digits: &[u8]) -> Option<QuickCell> {
    let (col, style, mut rest) = cell_start(bytes, start, digits)?;
    let mut kind = NUMBER;
    if let Some(after) = rest.strip_prefix(b" t=\"s\"") {
        kind = SHARED;
        rest = after;
    } else if let Some(after) = rest.strip_prefix(b" t=\"n\"") {
        rest = after;
    }
    let mut value = 0.0;
    if let Some(after) = rest.strip_prefix(b"/>") {
        kind = EMPTY;
        rest = after;
    } else {
        let text = rest.strip_prefix(b"><v>")?;
        let (number, length) = short_number(text)?;
        if kind == SHARED && (length > 9 || !text[..length].iter().all(u8::is_ascii_digit)) {
            return None;
        }
        value = number;
        rest = text[length..].strip_prefix(b"</v></c>")?;
    }
    Some(QuickCell {
        end: bytes.len() - rest.len(),
        col,
        style,
        kind,
        value,
    })
}

/// A formula with a number: `<c r="A1" s="1"><f>B1+1</f><v>2</v></c>`. Puts it in `s` and gives where it ends, or
/// gives None for all others
fn quick_formula(bytes: &[u8], start: usize, digits: &[u8], s: &mut Sheet) -> Result<Option<usize>> {
    let Some((col, style, rest)) = cell_start(bytes, start, digits) else {
        return Ok(None);
    };
    let Some(text) = rest.strip_prefix(b"><f>") else {
        return Ok(None);
    };
    let length = memchr(b'<', text).unwrap_or(0);
    let Some(after) = text[length..].strip_prefix(b"</f><v>") else {
        return Ok(None);
    };
    let Some((value, digits)) = short_number(after) else {
        return Ok(None);
    };
    let Some(rest) = after[digits..].strip_prefix(b"</v></c>") else {
        return Ok(None);
    };
    if length == 0 {
        return Ok(None);
    }
    s.formulas.push(&decode(&text[..length])?);
    s.cols.push(col);
    s.types.push(NUMBER | FORMULA);
    s.values.push(value);
    s.styles.push(style);
    Ok(Some(bytes.len() - rest.len()))
}

#[derive(PartialEq, Clone, Copy)]
enum T {
    Number,
    Shared,
    Boolean,
    Str,
    Error,
    Inline,
    /// a date as text
    Date,
}

/// Finds the end of a cell that ExcelJS will parse
fn skip_cell(bytes: &[u8], i: usize) -> Result<usize> {
    match memmem::find(&bytes[i..], b"</c>") {
        Some(at) => Ok(i + at + 4),
        None => refuse("cut cell"),
    }
}

const NO_NUMBER: &str = "row without a number";

/// `last` is the number of the row before, if somebody knows it
fn parse_rows(bytes: &[u8], limits: Limits, mut last: Option<u32>) -> Result<Sheet> {
    let mut s = Sheet::default();
    let guess = bytes.len() / 32;
    s.cols.reserve(guess);
    s.types.reserve(guess);
    s.values.reserve(guess);
    s.styles.reserve(guess);
    let mut row = 0;
    let mut digits: &[u8] = b"";
    let mut cells_in_row = 0;
    let mut filled = limits.filled.map(Filled::new);
    let mut i = 0;

    while i < bytes.len() {
        if bytes[i] != b'<' {
            if !is_space(bytes[i]) {
                return refuse("text between the tags");
            }
            i += 1;
            continue;
        }
        let rest = &bytes[i..];

        if rest.starts_with(b"<row") && rest.len() > 4 && ends_name(rest[4]) && row == 0 {
            let close = tag_end(bytes, i)?;
            let tag = &bytes[i + 4..close];
            let mut number = last.map(|n| n + 1);
            digits = b"?";
            let mut keep = false;
            attributes(tag, |name, value| {
                match name {
                    b"r" => {
                        number = to_integer(value);
                        digits = value;
                    }
                    b"ht" | b"hidden" | b"s" | b"outlineLevel" | b"collapsed" => keep = true,
                    // not in the model. See lib/xlsx/keep/cells.js
                    b"ph" | b"thickTop" | b"thickBot" => keep = true,
                    _ => {}
                }
                Ok(())
            })?;
            row = match number {
                Some(n) if n > 0 => n,
                _ => return refuse(NO_NUMBER),
            };
            last = number;
            cells_in_row = 0;
            if keep {
                s.attributes.push(s.rows.len(), tag);
            }
            s.rows.push(row);
            i = close + 1;
            if !tag.ends_with(b"/") {
                continue;
            }
        } else if rest.starts_with(b"</row>") && row > 0 {
            i += 6;
        } else if rest.len() > 2 && rest[1] == b'c' && ends_name(rest[2]) && row > 0 {
            if let Some(cell) = quick_cell(bytes, i, digits) {
                s.cols.push(cell.col);
                s.types.push(cell.kind);
                s.values.push(cell.value);
                s.styles.push(cell.style);
                i = cell.end;
            } else if let Some(end) = quick_formula(bytes, i, digits, &mut s)? {
                i = end;
            } else {
                i = parse_cell(bytes, i, row, cells_in_row > 0, &limits, &mut s)?;
            }
            if let (Some(filled), Some(col), Some(kind)) = (&mut filled, s.cols.last(), s.types.last()) {
                filled.add(row, *col, *kind)?;
            }
            cells_in_row += 1;
            if limits.max_cols > 0 && cells_in_row > limits.max_cols {
                return Err(Fail::Error(format!(
                    "Max column count ({}) exceeded",
                    limits.max_cols
                )));
            }
            continue;
        } else {
            return refuse("unknown element in the rows");
        }

        // a row ends here
        s.ends.push(s.cols.len() as u32);
        row = 0;
        if limits.max_rows > 0 && s.rows.len() > limits.max_rows {
            return Err(Fail::Error(format!(
                "Max row count ({}) exceeded",
                limits.max_rows
            )));
        }
    }
    if s.ends.len() != s.rows.len() {
        return refuse("cut row");
    }
    Ok(s)
}

/// Parses the <c> that starts at `start`. Gives where it ends
fn parse_cell(
    bytes: &[u8],
    start: usize,
    row: u32,
    has_left: bool,
    limits: &Limits,
    s: &mut Sheet,
) -> Result<usize> {
    let is_stream = limits.is_stream;
    let close = tag_end(bytes, start)?;
    let tag = &bytes[start + 2..close];
    // a cell without an address comes after the last one
    let next = match s.cols.last() {
        Some(col) if has_left => col + 1,
        _ => 1,
    };
    let (mut col, mut style, mut t, mut has_metadata) = (next, 0, T::Number, false);
    attributes(tag, |name, value| {
        match name {
            b"r" => {
                let letters = value.iter().take_while(|b| b.is_ascii_uppercase()).count();
                if letters == 0 || letters > 3 || to_integer(&value[letters..]) != Some(row) {
                    return refuse("unusual address");
                }
                col = value[..letters]
                    .iter()
                    .fold(0, |n, b| n * 26 + (b - b'A') as u32 + 1);
            }
            b"s" => match to_integer(value) {
                Some(n) => style = n,
                None => return refuse("unusual style"),
            },
            b"t" => {
                t = match value {
                    b"s" => T::Shared,
                    b"b" => T::Boolean,
                    b"str" => T::Str,
                    b"e" => T::Error,
                    b"inlineStr" => T::Inline,
                    b"d" => T::Date,
                    _ => T::Number,
                }
            }
            b"cm" => has_metadata = true,
            _ => {}
        }
        Ok(())
    })?;
    if col == 0 || col > 16384 {
        return refuse("cell without an address");
    }

    let mut kind = EMPTY;
    let mut value = 0.0;
    let mut i = close + 1;
    if !tag.ends_with(b"/") {
        let mut known = true;
        let mut text: Option<&[u8]> = None;
        let mut inline: Option<Cow<str>> = None;
        let mut formula: Option<Cow<str>> = None;
        let mut share: Option<Share> = None;
        loop {
            let from = i;
            while i < bytes.len() && is_space(bytes[i]) {
                i += 1;
            }
            if i < bytes.len() && bytes[i] != b'<' {
                return refuse("text between the tags");
            }
            if is_stream && i > from && from > close + 1 {
                i = skip_cell(bytes, i)?;
                known = false;
                break;
            }
            if i + 3 >= bytes.len() {
                return refuse("cut cell");
            }
            let (c, next) = (bytes[i + 1], bytes[i + 2]);
            if c == b'/' {
                if next == b'c' && bytes[i + 3] == b'>' {
                    i += 4;
                    break;
                }
                return refuse("unusual end of a cell");
            }
            if c == b'v' && (next == b'>' || next == b' ') && text.is_none() && inline.is_none() {
                let close = if next == b'>' { i + 2 } else { tag_end(bytes, i)? };
                attributes(&bytes[i + 2..close], |_, _| Ok(()))?;
                if bytes[close - 1] == b'/' {
                    known = limits.filled.is_some();
                    text = Some(b"");
                    if known {
                        i = close + 1;
                    }
                } else {
                    let (to, only_text) = text_end(bytes, close, b'v')?;
                    known = only_text;
                    text = Some(&bytes[close + 1..to]);
                    if known {
                        i = to + 4;
                    }
                }
            } else if c == b'f' && (next == b'>' || next == b' ' || next == b'/') && formula.is_none() {
                let close = tag_end(bytes, i)?;
                let empty = bytes[close - 1] == b'/';
                let tag = &bytes[i + 2..if empty { close - 1 } else { close }];
                if !tag.is_empty() {
                    let mut new: Share = [None; 3];
                    attributes(tag, |name, value| {
                        match name {
                            b"t" => new[0] = Some(value),
                            b"si" => new[1] = Some(value),
                            b"ref" => new[2] = Some(value),
                            _ => {}
                        }
                        Ok(())
                    })?;
                    share = Some(new);
                }
                if empty {
                    formula = Some(Cow::Borrowed(""));
                    i = close + 1;
                } else {
                    let (to, only_text) = text_end(bytes, close, b'f')?;
                    known = only_text;
                    formula = Some(decode(&bytes[close + 1..to])?);
                    if known {
                        i = to + 4;
                    }
                }
            } else if bytes[i..].starts_with(b"<is>") && text.is_none() && inline.is_none() && t == T::Inline
            {
                let Some(at) = memmem::find(&bytes[i..], b"</is>") else {
                    return refuse("cut string");
                };
                let content = &bytes[i + 4..i + at];
                match simple_text(content) {
                    Some(text) => inline = Some(decode(text)?),
                    None => known = false,
                }
                i += at + 5;
            } else {
                known = false;
            }
            if !known {
                i = skip_cell(bytes, i)?;
                break;
            }
        }

        if is_stream {
            known &= text != Some(b"") && inline.as_deref() != Some("");
        }
        let has_formula = (is_stream && formula.is_some())
            || formula.as_deref().is_some_and(|f| !f.is_empty())
            || share.and_then(|share| share[0]).is_some_and(|kind| !kind.is_empty());
        // a text without characters is a result too, of =IF(A1="","",A1)
        let text = text.filter(|text| !text.is_empty() || (t == T::Str && has_formula));
        let inline = inline.filter(|text| !text.is_empty());
        if let (true, Some(text)) = (known, text) {
            let number = match t {
                T::Shared if !has_formula => {
                    kind = SHARED;
                    to_integer(text).map(f64::from)
                }
                T::Boolean => {
                    kind = BOOLEAN;
                    to_integer(text)
                        .filter(|n| *n < 2 || !is_stream)
                        .map(|n| if n == 0 { 0.0 } else { 1.0 })
                }
                T::Str | T::Error => {
                    kind = if t == T::Str { RESULT } else { ERROR };
                    Some(s.strings.push(&decode(text)?) as f64)
                }
                // a shared string may be the result of a formula too
                T::Inline | T::Date | T::Shared => None,
                _ => {
                    kind = NUMBER;
                    to_number(text)
                }
            };
            match number {
                Some(number) => value = number,
                None => known = false,
            }
        } else if let (true, Some(text)) = (known, inline) {
            kind = STRING;
            if formula.is_some() || has_code(text.as_bytes()) {
                known = false;
            } else {
                value = s.strings.push(&text) as f64;
            }
        }

        // the text of _x000D_ is not in the bytes
        known &= !text.is_some_and(|text| t == T::Str && has_code(text));
        known &= !formula.as_deref().is_some_and(|formula| has_code(formula.as_bytes()));

        // attributes that a cell without a formula keeps
        known &= share.is_none() || has_formula;
        // more attributes than a Share has: a data table, or an array that may be dynamic
        if let (false, Some(kind)) = (is_stream, share.and_then(|share| share[0])) {
            known &= kind != b"dataTable" && !(has_metadata && kind == b"array");
        }

        if !known {
            kind = XML;
            value = s.xml.push(&text_of(&bytes[start..i])) as f64;
        } else if has_formula {
            kind |= FORMULA;
            let text = formula.as_deref().unwrap_or("");
            let shared = share
                .filter(|share| is_stream && share[0] == Some(b"shared"))
                .filter(|share| text.is_empty() || share[2].is_some_and(|area| !area.is_empty()));
            let at = match shared {
                Some([_, si, reference]) => {
                    let (si, reference) = (decode(si.unwrap_or_default())?, decode(reference.unwrap_or_default())?);
                    // see lib/engine/types.js
                    s.formulas.push(&format!("\0{si}\0{reference}\0{text}"))
                }
                None => s.formulas.push(text),
            } as u32;
            if let Some(share) = share.filter(|_| !is_stream) {
                s.shares.push(at, share);
            }
        }
    }

    s.cols.push(col);
    s.types.push(kind);
    s.values.push(value);
    s.styles.push(style);
    Ok(i)
}

/// If a text has a character that is written as its number: `_x000D_`
pub fn has_code(text: &[u8]) -> bool {
    memchr::memchr_iter(b'_', text).any(|at| {
        matches!(&text[at..text.len().min(at + 7)], [b'_', b'x', digits @ .., b'_'] if digits.len() == 4 && digits.iter().all(u8::is_ascii_hexdigit))
    })
}

/// the text of `<t>text</t>`, or None if there is anything else
fn simple_text(content: &[u8]) -> Option<&[u8]> {
    let content = content
        .strip_prefix(b"<t>")
        .or_else(|| content.strip_prefix(b"<t xml:space=\"preserve\">"))?
        .strip_suffix(b"</t>")?;
    if memchr(b'<', content).is_some() {
        return None;
    }
    Some(content)
}

/// Cuts the bytes in pieces that start with `tag`
fn split<'a>(bytes: &'a [u8], tag: &[u8], count: usize) -> Vec<&'a [u8]> {
    let step = (bytes.len() / count).max(1 << 16);
    let finder = memmem::Finder::new(tag);
    let mut pieces = Vec::with_capacity(count + 1);
    let mut from = 0;
    let mut p = step;
    while p < bytes.len() {
        let Some(at) = finder.find(&bytes[p..]) else {
            break;
        };
        pieces.push(&bytes[from..p + at]);
        from = p + at;
        p = from + step;
    }
    pieces.push(&bytes[from..]);
    pieces
}

fn pieces() -> usize {
    match rayon::current_num_threads() {
        1 => 1,
        n => n * 2,
    }
}

/// Where the first <name> starts. Not another element with a longer name
fn find_tag(bytes: &[u8], tag: &[u8]) -> Option<usize> {
    memmem::find_iter(bytes, tag).find(|at| bytes.get(at + tag.len()).is_some_and(|b| ends_name(*b)))
}

/// `x:` if the first <name> is <x:name>. `tag` is `:name`
pub fn prefix_of<'a>(bytes: &'a [u8], tag: &[u8]) -> Option<&'a [u8]> {
    memmem::find_iter(bytes, tag).find_map(|at| {
        // stops at `:` too, so no byte is seen two times
        let is_name = |b: &u8| *b > b' ' && !b"<>/:=\"'".contains(b);
        let length = bytes[..at].iter().rev().take_while(|b| is_name(b)).count();
        let from = at - length;
        let is_tag = length > 0
            && bytes[..from].ends_with(b"<")
            && bytes.get(at + tag.len()).is_some_and(|b| ends_name(*b));
        is_tag.then(|| &bytes[from..=at])
    })
}

/// Some programs write <x:row>: gives the same XML with <row>, if there is no <name> without a prefix
pub fn without_prefix<'a>(bytes: &'a [u8], name: &str) -> Result<Cow<'a, [u8]>> {
    if find_tag(bytes, format!("<{name}").as_bytes()).is_some() {
        return Ok(Cow::Borrowed(bytes));
    }
    let Some(prefix) = prefix_of(bytes, format!(":{name}").as_bytes()) else {
        return Ok(Cow::Borrowed(bytes));
    };
    if memmem::find(bytes, b"<!").is_some() {
        return refuse("a comment in a file with prefixes");
    }
    let mut plain = Vec::with_capacity(bytes.len());
    let mut from = 0;
    for at in memmem::find_iter(bytes, prefix) {
        if bytes[..at].ends_with(b"<") || bytes[..at].ends_with(b"</") {
            plain.extend_from_slice(&bytes[from..at]);
            from = at + prefix.len();
        }
    }
    plain.extend_from_slice(&bytes[from..]);
    Ok(Cow::Owned(plain))
}

pub fn read_sheet(bytes: &[u8], limits: Limits) -> Result<SheetFile> {
    if !bytes.starts_with(b"<") && !bytes.starts_with(b"\xef\xbb\xbf<") {
        return refuse("not utf8");
    }
    let bytes = &*without_prefix(bytes, "sheetData")?;
    let Some(open) = find_tag(bytes, b"<sheetData") else {
        return Ok(SheetFile {
            head: lossy(bytes),
            tail: String::new(),
            sheet: None,
        });
    };
    let from = tag_end(bytes, open)? + 1;
    attributes(&bytes[open + 10..from - 1], |_, _| refuse("unusual sheet"))?;
    let (mut end, mut after) = (from, from);
    if bytes[from - 2] != b'/' {
        let Some(at) = memmem::find(&bytes[from..], b"</sheetData>") else {
            return refuse("cut sheet");
        };
        end = from + at;
        after = end + 12;
    }
    Ok(SheetFile {
        head: lossy(&bytes[..open]),
        tail: lossy(&bytes[after..]),
        sheet: Some(read_rows(&bytes[from..end], limits)?),
    })
}

/// What is in <sheetData>, or some rows of it
pub fn read_rows(body: &[u8], limits: Limits) -> Result<Sheet> {
    let count = if limits.max_rows > 0 || limits.max_cols > 0 {
        1
    } else {
        pieces()
    };
    let parts = split(body, b"<row", count)
        .into_par_iter()
        .enumerate()
        .map(|(i, piece)| parse_rows(piece, limits, (i == 0).then_some(limits.after)))
        .collect::<Result<Vec<_>>>();
    let mut parts = match parts {
        // it needs the number of the row before, that is in another piece
        Err(Fail::Refused(why)) if why == NO_NUMBER && count > 1 => {
            vec![parse_rows(body, limits, Some(limits.after))?]
        }
        parts => parts?,
    }
    .into_iter();
    let mut all = parts.next().expect("split gives one piece or more");
    for part in parts {
        let cells = all.cols.len() as u32;
        let rows = all.rows.len() as u32;
        let strings = all.strings.ends.len() as f64;
        let formulas = all.formulas.ends.len() as u32;
        let xml = all.xml.ends.len() as f64;
        all.values.extend(
            part.values
                .iter()
                .zip(&part.types)
                .map(|(value, kind)| match kind & !FORMULA {
                    RESULT | STRING | ERROR => value + strings,
                    XML => value + xml,
                    _ => *value,
                }),
        );
        all.rows.extend(part.rows);
        all.ends.extend(part.ends.iter().map(|end| end + cells));
        all.attributes.append(part.attributes, rows);
        all.cols.extend(part.cols);
        all.types.extend(part.types);
        all.styles.extend(part.styles);
        all.strings.append(part.strings);
        all.formulas.append(part.formulas);
        all.shares.append(part.shares, formulas);
        all.xml.append(part.xml);
    }
    Ok(all)
}

/// The strings that nearly every file is made of, from `i` on: `<si><t>text</t></si>`, one after
/// the other, with a text that needs no change. Gives where they end
fn quick_strings(xml: &str, mut i: usize, out: &mut Texts) -> usize {
    let bytes = xml.as_bytes();
    loop {
        let Some(rest) = bytes[i..].strip_prefix(b"<si><t") else {
            return i;
        };
        let Some(rest) = rest
            .strip_prefix(b">")
            .or_else(|| rest.strip_prefix(b" xml:space=\"preserve\">"))
        else {
            return i;
        };
        let from = bytes.len() - rest.len();
        let Some(length) = memchr(b'<', rest) else {
            return i;
        };
        if !rest[length..].starts_with(b"</t></si>") {
            return i;
        }
        let text = &rest[..length];
        // controls, entities, ]]>, U+FFFE and _x000D_: maybe there is nothing, but `decode` knows
        let odd = text.iter().fold(false, |odd, b| {
            odd | (*b < b' ') | (*b == b'&') | (*b == b']') | (*b == b'_') | (*b == 0xef)
        });
        if odd {
            return i;
        }
        let more = text.iter().fold(0u32, |n, b| n + u32::from(b & 0xc0 == 0x80));
        let units = match more {
            0 => length,
            _ => length - more as usize + text.iter().filter(|b| **b >= 0xf0).count(),
        };
        out.push_known(&xml[from..from + length], units);
        i = from + length + 9;
    }
}

fn parse_strings(bytes: &[u8]) -> Result<Strings> {
    let xml = std::str::from_utf8(bytes).ok();
    let mut out = Strings::default();
    let mut i = 0;
    let (open_tag, close_tag, code) = (Finder::new("<si"), Finder::new("</si>"), Finder::new("_x"));
    loop {
        if let Some(xml) = xml {
            i = quick_strings(xml, i, &mut out.strings);
        }
        let Some(at) = open_tag.find(&bytes[i..]) else {
            break;
        };
        if i == 0 {
            out.head = lossy(&bytes[..at]);
        } else {
            check_gap(&bytes[i..i + at])?;
        }
        i += at;
        let open = tag_end(bytes, i)?;
        if !ends_name(bytes[i + 3]) {
            return refuse("unusual shared strings");
        }
        if bytes[open - 1] == b'/' {
            let index = out.strings.push("");
            out.xml.push(index, &bytes[i..=open]);
            i = open + 1;
            continue;
        }
        let Some(at) = close_tag.find(&bytes[open..]) else {
            return refuse("cut shared strings");
        };
        let close = open + at;
        // almost always <si><t>text</t></si>
        match simple_text(&bytes[open + 1..close]).filter(|text| open == i + 3 && code.find(text).is_none()) {
            Some(text) => {
                out.strings.push(&decode(text)?);
            }
            None => {
                let index = out.strings.push("");
                out.xml.push(index, &bytes[i..close + 5]);
            }
        }
        i = close + 5;
    }
    out.tail = lossy(&bytes[i..]);
    Ok(out)
}

pub fn read_strings(bytes: &[u8]) -> Result<Strings> {
    let from = if bytes.starts_with(b"<?xml ") { 2 } else { 0 };
    if memmem::find(bytes, b"<!").is_some() || memmem::find(&bytes[from..], b"<?").is_some() {
        return refuse("unusual shared strings");
    }
    let mut parts = split(bytes, b"<si>", pieces())
        .into_par_iter()
        .map(parse_strings)
        .collect::<Result<Vec<_>>>()?
        .into_iter();
    let mut all = parts.next().expect("split gives one piece or more");
    for part in parts {
        // what is between two pieces
        check_gap(all.tail.as_bytes())?;
        all.tail = part.tail;
        let count = all.strings.ends.len() as u32;
        all.strings.append(part.strings);
        all.xml.append(part.xml, count);
    }
    Ok(all)
}

/// xl/worksheets/sheet1.xml, as the regular expression of ExcelJS finds it
fn is_sheet(name: &str) -> bool {
    name.match_indices("xl/worksheets/sheet").any(|(at, tag)| {
        let rest = &name[at + tag.len()..];
        let digits = rest.bytes().take_while(u8::is_ascii_digit).count();
        digits > 0 && rest[digits..].starts_with(".xml")
    })
}

/// The parts that JavaScript gets as many strings. The others that it reads must be one
fn is_cut(name: &str) -> bool {
    is_sheet(name) || name == "xl/sharedStrings.xml" || name.contains("xl/media/")
}

/// For the texts that go to JavaScript as they are
fn check_texts<'a>(mut texts: impl Iterator<Item = &'a String>, max: usize) -> Result<()> {
    // most of them have as many UTF-16 units as bytes, and none has more
    if texts.any(|text| text.len() > max && text.encode_utf16().count() > max) {
        return Err(Fail::TooBig(0));
    }
    Ok(())
}

/// ExcelJS unpacks the other files only to find out if they are broken
fn is_used(name: &str) -> bool {
    const FILES: [&str; 5] = [
        "_rels/.rels",
        "docProps/app.xml",
        "docProps/core.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
    ];
    const FOLDERS: [&str; 8] = [
        "xl/_rels/",
        "xl/worksheets/",
        "xl/theme/",
        "xl/media/",
        "xl/drawings/",
        "xl/comments",
        "xl/tables/",
        "xl/richData/_rels/",
    ];
    FILES.contains(&name) || FOLDERS.iter().any(|folder| name.contains(folder))
}

pub struct File {
    pub name: String,
    pub content: Content,
    /// if it has other bytes than the ones that somebody packed
    pub is_changed: bool,
    /// The crc of a picture. Pictures can be big, so nobody looks at it here. Who writes them again has to
    /// calculate it anyway
    pub sum: Option<u32>,
}

pub fn read(bytes: &[u8], limits: Limits) -> Result<Vec<File>> {
    let entries = crate::zip::list(bytes)?;
    let total = entries
        .iter()
        .map(|entry| entry.size)
        .sum::<usize>()
        .saturating_sub(bytes.len());
    let max = limits.max_file;
    let is_too_long = |name: &str, size| size > max && is_used(name) && !is_cut(name);
    if total > limits.max_total || entries.iter().any(|entry| is_too_long(&entry.name, entry.size)) {
        return Err(Fail::TooBig(total));
    }
    entries
        .into_par_iter()
        .map(|entry| {
            let data = entry.unpack()?;
            let is_picture = entry.name.contains("xl/media/");
            let is_changed = !is_picture && entry.is_changed(&data);
            let sum = if is_picture { entry.sum() } else { None };
            let content = if is_sheet(&entry.name) {
                let mut file = read_sheet(&data, limits)?;
                check_texts([&file.head, &file.tail].into_iter(), max)?;
                if let Some(sheet) = &mut file.sheet {
                    sheet.xml.cut(max)?;
                    sheet.strings.cut(max)?;
                    sheet.formulas.cut(max)?;
                    sheet.attributes.texts.cut(max)?;
                }
                Content::Sheet(Box::new(file))
            } else if entry.name == "xl/sharedStrings.xml" {
                let mut strings = read_strings(&without_prefix(&data, "si")?)?;
                strings.xml.texts.cut(max)?;
                strings.strings.cut(max)?;
                Content::Strings(strings)
            } else {
                Content::Bytes(if is_used(&entry.name) { data } else { Vec::new() })
            };
            Ok(File {
                name: entry.name,
                content,
                is_changed,
                sum,
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn short_numbers_are_the_nearest_ones() {
        let mut state = 0x9e37_79b9_7f4a_7c15u64;
        for i in 0..5_000_000u64 {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            let digits = (state % 10u64.pow(1 + (i % 17) as u32)).to_string();
            let point = (state >> 40) as usize % (digits.len() + 2);
            let sign = if state & 64 == 0 { "" } else { "-" };
            let text = match point <= digits.len() {
                true => format!("{sign}{}.{}", &digits[..point], &digits[point..]),
                false => format!("{sign}{digits}"),
            };
            if let Some((n, length)) = short_number(format!("{text}<").as_bytes()) {
                assert_eq!(length, text.len(), "{text}");
                assert_eq!(n.to_bits(), text.parse::<f64>().unwrap().to_bits(), "{text}");
            } else {
                assert!(digits.len() > 15 || digits.is_empty(), "{text}");
            }
        }
        for text in ["", "-", ".", "-.", "+1", "a", "<"] {
            assert!(short_number(text.as_bytes()).is_none(), "{text}");
        }
        assert_eq!(short_number(b"1e5<").map(|(_, length)| length), Some(1));
    }
}
