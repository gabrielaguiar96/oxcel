//! xlsx to packed sheets. Same rules as lib/engine/js-read.js: it knows the XML that spreadsheets
//! really have. What it does not know it refuses, or it gives the text of the cell for ExcelJS.
use crate::kinds::*;
use memchr::{memchr, memmem};
use rayon::prelude::*;
use std::borrow::Cow;

/// Many strings as one, with the UTF-16 position where each one ends
#[derive(Default)]
pub struct Texts {
    pub text: String,
    pub ends: Vec<u32>,
    at: u32,
}

impl Texts {
    fn push(&mut self, text: &str) -> usize {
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

    fn append(&mut self, other: Texts) {
        self.text.push_str(&other.text);
        let at = self.at;
        self.ends.extend(other.ends.iter().map(|end| end + at));
        self.at += other.at;
    }
}

pub struct Share {
    pub at: u32,
    pub cell: u32,
    pub kind: Option<String>,
    pub si: Option<String>,
    pub reference: Option<String>,
}

#[derive(Default)]
pub struct Sheet {
    pub rows: Vec<u32>,
    pub ends: Vec<u32>,
    pub attributes: Vec<(u32, String)>,
    pub cols: Vec<u32>,
    pub types: Vec<u8>,
    pub values: Vec<f64>,
    pub styles: Vec<u32>,
    pub strings: Texts,
    pub formulas: Texts,
    pub shares: Vec<Share>,
    pub xml: Vec<String>,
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
    pub xml: Vec<(u32, String)>,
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
    /// for WorksheetReader. It has rules of its own for formulas, and for texts without characters
    /// or with white space around them. The cells where it matters it gets as text
    pub is_stream: bool,
}

fn lossy(bytes: &[u8]) -> String {
    String::from_utf8_lossy(bytes).into_owned()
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

/// text of an XML node
fn decode(bytes: &[u8]) -> Result<Cow<'_, str>> {
    if is_bad(bytes) {
        return refuse("bad character");
    }
    let mut text = String::from_utf8_lossy(bytes);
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

fn to_integer(bytes: &[u8]) -> Option<u32> {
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
fn to_number(bytes: &[u8]) -> Option<f64> {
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

#[derive(PartialEq, Clone, Copy)]
enum T {
    Number,
    Shared,
    Boolean,
    Str,
    Error,
    Inline,
}

/// Finds the end of a cell that ExcelJS will parse
fn skip_cell(bytes: &[u8], i: usize) -> Result<usize> {
    match memmem::find(&bytes[i..], b"</c>") {
        Some(at) => Ok(i + at + 4),
        None => refuse("cut cell"),
    }
}

fn parse_rows(bytes: &[u8], limits: Limits) -> Result<Sheet> {
    let mut s = Sheet::default();
    let guess = bytes.len() / 32;
    s.cols.reserve(guess);
    s.types.reserve(guess);
    s.values.reserve(guess);
    s.styles.reserve(guess);
    let mut row = 0;
    let mut cells_in_row = 0;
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
            let mut number = None;
            let mut keep = false;
            attributes(tag, |name, value| {
                match name {
                    b"r" => number = to_integer(value),
                    b"ht" | b"hidden" | b"s" | b"outlineLevel" => keep = true,
                    _ => {}
                }
                Ok(())
            })?;
            row = match number {
                Some(n) if n > 0 => n,
                _ => return refuse("row without a number"),
            };
            cells_in_row = 0;
            if keep {
                s.attributes.push((s.rows.len() as u32, lossy(tag)));
            }
            s.rows.push(row);
            i = close + 1;
            if !tag.ends_with(b"/") {
                continue;
            }
        } else if rest.starts_with(b"</row>") && row > 0 {
            i += 6;
        } else if rest.len() > 2 && rest[1] == b'c' && ends_name(rest[2]) && row > 0 {
            i = parse_cell(bytes, i, row, limits.is_stream, &mut s)?;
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
fn parse_cell(bytes: &[u8], start: usize, row: u32, is_stream: bool, s: &mut Sheet) -> Result<usize> {
    let close = tag_end(bytes, start)?;
    let tag = &bytes[start + 2..close];
    let (mut col, mut style, mut t) = (0u32, 0, T::Number);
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
                    _ => T::Number,
                }
            }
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
                    known = false;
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
                    let mut new = Share {
                        at: 0,
                        cell: 0,
                        kind: None,
                        si: None,
                        reference: None,
                    };
                    attributes(tag, |name, value| {
                        let field = match name {
                            b"t" => &mut new.kind,
                            b"si" => &mut new.si,
                            b"ref" => &mut new.reference,
                            _ => return Ok(()),
                        };
                        *field = Some(lossy(value));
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
            || share
                .as_ref()
                .and_then(|share| share.kind.as_ref())
                .is_some_and(|kind| !kind.is_empty());
        let text = text.filter(|text| !text.is_empty());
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
                T::Inline => None,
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
            if formula.is_some() {
                known = false;
            } else {
                value = s.strings.push(&text) as f64;
            }
        }

        // attributes that a cell without a formula keeps
        known &= share.is_none() || has_formula;

        if !known {
            kind = XML;
            value = s.xml.len() as f64;
            s.xml.push(lossy(&bytes[start..i]));
        } else if has_formula {
            kind |= FORMULA;
            let at = s.formulas.push(formula.as_deref().unwrap_or("")) as u32;
            if let Some(share) = share.filter(|_| !is_stream) {
                s.shares.push(Share {
                    at,
                    cell: s.cols.len() as u32,
                    ..share
                });
            }
        }
    }

    s.cols.push(col);
    s.types.push(kind);
    s.values.push(value);
    s.styles.push(style);
    Ok(i)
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
        let Some(at) = finder.find(&bytes[p..]) else { break };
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

fn read_sheet(bytes: &[u8], limits: Limits) -> Result<SheetFile> {
    if !bytes.starts_with(b"<") && !bytes.starts_with(b"\xef\xbb\xbf<") {
        return refuse("not utf8");
    }
    let open =
        memmem::find_iter(bytes, b"<sheetData").find(|at| bytes.get(at + 10).is_some_and(|b| ends_name(*b)));
    let Some(open) = open else {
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
    let mut parts = split(body, b"<row", count)
        .into_par_iter()
        .map(|piece| parse_rows(piece, limits))
        .collect::<Result<Vec<_>>>()?
        .into_iter();
    let mut all = parts.next().expect("split gives one piece or more");
    for part in parts {
        let cells = all.cols.len() as u32;
        let rows = all.rows.len() as u32;
        let strings = all.strings.ends.len() as f64;
        let formulas = all.formulas.ends.len() as u32;
        let xml = all.xml.len() as f64;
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
        all.attributes
            .extend(part.attributes.into_iter().map(|(row, text)| (row + rows, text)));
        all.cols.extend(part.cols);
        all.types.extend(part.types);
        all.styles.extend(part.styles);
        all.strings.append(part.strings);
        all.formulas.append(part.formulas);
        all.shares.extend(part.shares.into_iter().map(|share| Share {
            at: share.at + formulas,
            cell: share.cell + cells,
            ..share
        }));
        all.xml.extend(part.xml);
    }
    Ok(all)
}

fn parse_strings(bytes: &[u8]) -> Result<Strings> {
    let mut out = Strings::default();
    let mut i = 0;
    while let Some(at) = memmem::find(&bytes[i..], b"<si") {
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
            let index = out.strings.push("") as u32;
            out.xml.push((index, lossy(&bytes[i..=open])));
            i = open + 1;
            continue;
        }
        let Some(at) = memmem::find(&bytes[open..], b"</si>") else {
            return refuse("cut shared strings");
        };
        let close = open + at;
        // almost always <si><t>text</t></si>
        match simple_text(&bytes[open + 1..close])
            .filter(|text| open == i + 3 && memmem::find(text, b"_x").is_none())
        {
            Some(text) => {
                out.strings.push(&decode(text)?);
            }
            None => {
                let index = out.strings.push("") as u32;
                out.xml.push((index, lossy(&bytes[i..close + 5])));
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
        all.xml
            .extend(part.xml.into_iter().map(|(index, text)| (index + count, text)));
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

/// ExcelJS unpacks the other files only to find out if they are broken
fn is_used(name: &str) -> bool {
    const FILES: [&str; 5] = [
        "_rels/.rels",
        "docProps/app.xml",
        "docProps/core.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
    ];
    const FOLDERS: [&str; 7] = [
        "xl/_rels/",
        "xl/worksheets/",
        "xl/theme/",
        "xl/media/",
        "xl/drawings/",
        "xl/comments",
        "xl/tables/",
    ];
    FILES.contains(&name) || FOLDERS.iter().any(|folder| name.contains(folder))
}

pub fn read(bytes: &[u8], limits: Limits) -> Result<Vec<(String, Content)>> {
    let entries = crate::zip::list(bytes)?;
    let total = entries
        .iter()
        .map(|entry| entry.size)
        .sum::<usize>()
        .saturating_sub(bytes.len());
    if total > limits.max_total || entries.iter().any(|entry| entry.size > limits.max_file) {
        return Err(Fail::TooBig(total));
    }
    entries
        .into_par_iter()
        .map(|entry| {
            let data = entry.unpack()?;
            let content = if is_sheet(&entry.name) {
                Content::Sheet(Box::new(read_sheet(&data, limits)?))
            } else if entry.name == "xl/sharedStrings.xml" {
                Content::Strings(read_strings(&data)?)
            } else {
                Content::Bytes(if is_used(&entry.name) { data } else { Vec::new() })
            };
            Ok((entry.name, content))
        })
        .collect()
}
