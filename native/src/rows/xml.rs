//! A small parser for the parts of a file that are not rows: the workbook, the styles, what is around the rows. It
//! knows the XML that spreadsheets really have, and refuses all other. Then the reader in JavaScript says what is wrong
use crate::kinds::*;
use crate::read::decode;
use memchr::{memchr, memmem};
use std::borrow::Cow;

/// No spreadsheet has more elements in each other
const MAX_DEPTH: usize = 256;

pub enum Event<'a> {
    /// an element, and what its tag has after the name
    Open(&'a str, &'a [u8]),
    /// also for one like `<a/>`
    Close,
    Text(Cow<'a, str>),
}

pub struct Xml<'a> {
    bytes: &'a [u8],
    at: usize,
    open: Vec<&'a str>,
    /// the last tag was one like `<a/>`
    is_empty: bool,
    has_root: bool,
}

fn is_space(byte: u8) -> bool {
    matches!(byte, b' ' | b'\n' | b'\r' | b'\t')
}

fn is_name(byte: u8) -> bool {
    byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b':' | b'.' | b'-')
}

/// The name without `x:`
pub fn local(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

/// `version="1.0"`, and then what may come after it, in this order
fn is_declaration(bytes: &[u8]) -> bool {
    let mut names = [("version", &["1.0"][..]), ("encoding", &["utf-8"]), ("standalone", &["yes", "no"])].into_iter();
    let mut rest = bytes;
    loop {
        let start = rest.trim_ascii_start();
        if start.is_empty() {
            return names.len() < 3;
        }
        // there is a space before each of them
        if start.len() == rest.len() {
            return false;
        }
        let Some(at) = memchr(b'=', start) else {
            return false;
        };
        let (name, value) = (&start[..at], &start[at + 1..]);
        let is_known = |(known, values): (&str, &[&str])| {
            let quote = value.first().filter(|quote| matches!(quote, b'"' | b'\''))?;
            let end = memchr(*quote, &value[1..])? + 1;
            let is_right = known.as_bytes() == name && values.iter().any(|one| one.as_bytes().eq_ignore_ascii_case(&value[1..end]));
            is_right.then_some(end + 1)
        };
        let end = match name {
            b"version" => names.next().and_then(is_known),
            _ if names.len() == 3 => None,
            _ => names.find_map(is_known),
        };
        match end {
            Some(end) => rest = &value[end..],
            None => return false,
        }
    }
}

fn text_of(bytes: &[u8]) -> Result<&str> {
    match std::str::from_utf8(bytes) {
        Ok(text) => Ok(text),
        Err(_) => refuse("not UTF-8"),
    }
}

impl<'a> Xml<'a> {
    pub fn new(bytes: &'a [u8]) -> Result<Self> {
        let mut bytes = bytes.strip_prefix(b"\xef\xbb\xbf").unwrap_or(bytes);
        if let Some(rest) = bytes.strip_prefix(b"<?xml") {
            let Some(end) = memmem::find(rest, b"?>") else {
                return refuse("cut XML");
            };
            if !is_declaration(&rest[..end]) {
                return refuse("unusual declaration");
            }
            bytes = &rest[end + 2..];
        }
        Ok(Xml {
            bytes,
            at: 0,
            open: Vec::new(),
            is_empty: false,
            has_root: false,
        })
    }

    /// How many elements are open
    pub fn depth(&self) -> usize {
        self.open.len()
    }

    fn close(&mut self) -> Result<Option<Event<'a>>> {
        match self.open.pop() {
            Some(_) => Ok(Some(Event::Close)),
            None => refuse("an end without a start"),
        }
    }

    /// Nothing at the end of a file that is whole
    pub fn next(&mut self) -> Result<Option<Event<'a>>> {
        if std::mem::take(&mut self.is_empty) {
            return self.close();
        }
        loop {
            let rest = &self.bytes[self.at..];
            let Some(first) = rest.first() else {
                return match self.open.is_empty() && self.has_root {
                    true => Ok(None),
                    false => refuse("cut XML"),
                };
            };
            if *first != b'<' {
                let length = memchr(b'<', rest).unwrap_or(rest.len());
                self.at += length;
                if !self.open.is_empty() {
                    return Ok(Some(Event::Text(decode(&rest[..length])?)));
                }
                if !rest[..length].iter().all(|byte| is_space(*byte)) {
                    return refuse("text outside of the elements");
                }
                continue;
            }
            if rest.starts_with(b"<!--") {
                let Some(length) = memmem::find(&rest[4..], b"--") else {
                    return refuse("cut comment");
                };
                if rest.get(4 + length + 2) != Some(&b'>') {
                    return refuse("unusual comment");
                }
                self.at += 4 + length + 3;
                continue;
            }
            if let (Some(data), false) = (rest.strip_prefix(b"<![CDATA["), self.open.is_empty()) {
                let Some(length) = memmem::find(data, b"]]>") else {
                    return refuse("cut text");
                };
                self.at += 9 + length + 3;
                let text = text_of(&data[..length])?;
                if text.bytes().any(|byte| byte < b' ' && byte != b'\n' && byte != b'\t') {
                    return refuse("bad character");
                }
                return Ok(Some(Event::Text(Cow::Borrowed(text))));
            }
            return self.tag(rest);
        }
    }

    fn tag(&mut self, rest: &'a [u8]) -> Result<Option<Event<'a>>> {
        let is_end = rest.get(1) == Some(&b'/');
        let from = if is_end { 2 } else { 1 };
        let length = rest[from..].iter().take_while(|byte| is_name(**byte)).count();
        let name = text_of(&rest[from..from + length])?;
        if name.is_empty() || !(name.as_bytes()[0].is_ascii_alphabetic() || name.starts_with('_')) {
            return refuse("unusual tag");
        }
        let start = from + length;
        if is_end {
            let spaces = rest[start..].iter().take_while(|byte| is_space(**byte)).count();
            if rest.get(start + spaces) != Some(&b'>') || self.open.last() != Some(&name) {
                return refuse("an end of another element");
            }
            self.at += start + spaces + 1;
            return self.close();
        }
        if self.open.is_empty() && self.has_root {
            return refuse("two roots");
        }
        // a > may be in a value
        let mut end = start;
        let mut quote = 0;
        loop {
            match rest.get(end) {
                None => return refuse("cut tag"),
                Some(byte) if quote != 0 => {
                    if *byte == quote {
                        quote = 0;
                    } else if *byte == b'<' {
                        return refuse("unusual attribute");
                    }
                }
                Some(byte @ (b'"' | b'\'')) => quote = *byte,
                Some(b'>') => break,
                Some(b'<') => return refuse("unusual tag"),
                Some(_) => {}
            }
            end += 1;
        }
        self.at += end + 1;
        self.is_empty = rest[end - 1] == b'/';
        let tag = &rest[start..if self.is_empty { end - 1 } else { end }];
        attributes(tag, |_, value| match memchr(b'&', value) {
            // it may be half of a character
            Some(_) => value_of(value).map(|_| ()),
            None => Ok(()),
        })?;
        if self.open.len() == MAX_DEPTH {
            return refuse("too many elements in each other");
        }
        self.has_root = true;
        self.open.push(name);
        Ok(Some(Event::Open(name, tag)))
    }

    /// Goes on after the end of the element that was opened last
    pub fn skip(&mut self) -> Result<()> {
        let depth = self.open.len();
        while self.open.len() >= depth {
            self.next()?;
        }
        Ok(())
    }
}

/// Calls `f` with the name and the value of each attribute in a tag
pub fn attributes<'a>(tag: &'a [u8], mut f: impl FnMut(&'a str, &'a [u8]) -> Result<()>) -> Result<()> {
    let mut seen: Vec<&[u8]> = Vec::new();
    let mut i = 0;
    loop {
        let from = i;
        i += tag[i..].iter().take_while(|byte| is_space(**byte)).count();
        if i == tag.len() {
            return Ok(());
        }
        let start = i;
        i += tag[i..].iter().take_while(|byte| is_name(**byte)).count();
        let name = &tag[start..i];
        if from == start || name.is_empty() || seen.len() == 64 || seen.contains(&name) {
            return refuse("unusual attribute");
        }
        seen.push(name);
        i += tag[i..].iter().take_while(|byte| is_space(**byte)).count();
        if tag.get(i) != Some(&b'=') {
            return refuse("unusual attribute");
        }
        i += 1;
        i += tag[i..].iter().take_while(|byte| is_space(**byte)).count();
        let Some(quote @ (b'"' | b'\'')) = tag.get(i) else {
            return refuse("unusual attribute");
        };
        let Some(length) = memchr(*quote, &tag[i + 1..]) else {
            return refuse("cut attribute");
        };
        f(text_of(name)?, &tag[i + 1..i + 1 + length])?;
        i += length + 2;
    }
}

/// The value of an attribute
pub fn attribute(tag: &[u8], wanted: &str) -> Result<Option<String>> {
    let mut found = None;
    attributes(tag, |name, value| {
        if name == wanted {
            found = Some(value_of(value)?);
        }
        Ok(())
    })?;
    Ok(found)
}

/// White space in it would be another one for a parser
pub fn value_of(value: &[u8]) -> Result<String> {
    if value.iter().any(|byte| *byte < b' ') {
        return refuse("white space in an attribute");
    }
    Ok(decode(value)?.into_owned())
}

/// The id of a rel: `r:id`, whatever its prefix is
pub fn rel_id(tag: &[u8]) -> Result<Option<String>> {
    let mut found = None;
    attributes(tag, |name, value| {
        if name.ends_with(":id") && !name.starts_with("xmlns:") && (found.is_none() || name == "r:id") {
            found = Some(value_of(value)?);
        }
        Ok(())
    })?;
    Ok(found)
}
