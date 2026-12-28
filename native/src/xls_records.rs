// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.
// From calamine 0.41.0 (src/xls.rs), https://github.com/tafia/calamine. Changed for oxcel.

//! The records of an .xls: a number that says the kind, a length, and the bytes. MS-XLS 2.1.4
use crate::xls_cfb::{u16_at, u32_at};
use crate::xls_text::{latin1, utf16, CodePage};

pub const CONTINUE: u16 = 0x003c;

pub struct Record<'a> {
    pub kind: u16,
    pub data: &'a [u8],
    /// a record has at most 8 KB, so a long one goes on in others
    more: Vec<&'a [u8]>,
}

pub struct Records<'a> {
    pub stream: &'a [u8],
    pub at: usize,
}

impl<'a> Records<'a> {
    fn take(&mut self) -> Option<(u16, &'a [u8])> {
        let kind = u16_at(self.stream, self.at)?;
        let from = self.at + 4;
        let data = self.stream.get(from..from + usize::from(u16_at(self.stream, self.at + 2)?))?;
        self.at = from + data.len();
        Some((kind, data))
    }
}

/// It ends where the stream ends, or where a record is not complete
impl<'a> Iterator for Records<'a> {
    type Item = Record<'a>;

    fn next(&mut self) -> Option<Record<'a>> {
        let (kind, data) = self.take()?;
        let mut more = Vec::new();
        while u16_at(self.stream, self.at) == Some(CONTINUE) {
            let Some((_, data)) = self.take() else {
                break;
            };
            more.push(data);
        }
        Some(Record { kind, data, more })
    }
}

impl<'a> Record<'a> {
    /// bytes from another place
    pub fn of(data: &'a [u8]) -> Self {
        Record {
            kind: 0,
            data,
            more: Vec::new(),
        }
    }

    pub fn u8(&self, at: usize) -> Option<u8> {
        self.data.get(at).copied()
    }

    pub fn u16(&self, at: usize) -> Option<u16> {
        u16_at(self.data, at)
    }

    pub fn u32(&self, at: usize) -> Option<u32> {
        u32_at(self.data, at)
    }

    pub fn f64(&self, at: usize) -> Option<f64> {
        Some(f64::from_le_bytes(self.data.get(at..at + 8)?.try_into().ok()?))
    }

    /// the records where this one goes on
    pub fn more(&self) -> &[&'a [u8]] {
        &self.more
    }

    /// all the bytes from a position on
    pub fn whole(&self, at: usize) -> Vec<u8> {
        let mut bytes = self.data.get(at..).unwrap_or(b"").to_vec();
        self.more.iter().for_each(|more| bytes.extend_from_slice(more));
        bytes
    }

    /// Reads from a position on, also in the records where this one goes on
    pub fn reader(&self, at: usize) -> Reader<'a, '_> {
        Reader {
            now: self.data.get(at..).unwrap_or(b""),
            more: self.more.iter(),
        }
    }
}

pub struct Reader<'a, 'r> {
    pub now: &'a [u8],
    more: std::slice::Iter<'r, &'a [u8]>,
}

impl<'a> Reader<'a, '_> {
    /// false at the end
    fn go_on(&mut self) -> bool {
        match self.more.next() {
            Some(next) => {
                self.now = next;
                true
            }
            None => false,
        }
    }

    /// Leaves the rest of this record
    pub fn next_record(&mut self) -> Option<()> {
        self.go_on().then_some(())
    }

    /// how many records come after this one
    pub fn left(&self) -> usize {
        self.more.len()
    }

    pub fn is_end(&mut self) -> bool {
        while self.now.is_empty() {
            if !self.go_on() {
                return true;
            }
        }
        false
    }

    pub fn u8(&mut self) -> Option<u8> {
        if self.is_end() {
            return None;
        }
        let (first, rest) = self.now.split_first()?;
        self.now = rest;
        Some(*first)
    }

    pub fn u16(&mut self) -> Option<u16> {
        Some(u16::from_le_bytes([self.u8()?, self.u8()?]))
    }

    pub fn u32(&mut self) -> Option<u32> {
        Some(u32::from(self.u16()?) | u32::from(self.u16()?) << 16)
    }

    pub fn skip(&mut self, mut count: usize) -> Option<()> {
        while count > 0 {
            if self.is_end() {
                return None;
            }
            let here = count.min(self.now.len());
            self.now = &self.now[here..];
            count -= here;
        }
        Some(())
    }

    /// The next bytes, also from the records where this one goes on
    pub fn bytes(&mut self, count: usize) -> Option<Vec<u8>> {
        let mut out = Vec::new();
        while out.len() < count {
            if self.is_end() {
                return None;
            }
            let (here, rest) = self.now.split_at((count - out.len()).min(self.now.len()));
            out.extend_from_slice(here);
            self.now = rest;
        }
        Some(out)
    }

    /// `units` UTF-16 units, with one or two bytes for each. Where the text goes on in another
    /// record, there is a byte that says it again. Two halves of a character may be in two records
    pub fn wide(&mut self, mut units: usize, mut is_wide: bool, out: &mut String) -> Option<()> {
        let mut parts: Vec<u8> = Vec::new();
        loop {
            let here = units.min(if is_wide { self.now.len() / 2 } else { self.now.len() });
            let bytes;
            (bytes, self.now) = self.now.split_at(if is_wide { here * 2 } else { here });
            units -= here;
            if is_wide && units == 0 && parts.is_empty() {
                utf16(bytes, out);
                return Some(());
            }
            if is_wide {
                parts.extend_from_slice(bytes);
            } else {
                utf16(&parts, out);
                parts.clear();
                latin1(bytes, out);
            }
            if units == 0 {
                utf16(&parts, out);
                return Some(());
            }
            if !self.go_on() {
                return None;
            }
            // a record with nothing in it does not have the byte
            if let Some((flags, rest)) = self.now.split_first() {
                is_wide = flags & 1 != 0;
                self.now = rest;
            }
        }
    }

    /// one byte for each character, before Excel 97
    pub fn narrow(&mut self, mut count: usize, page: &CodePage, out: &mut String) -> Option<Known> {
        let mut bytes: Vec<u8> = Vec::new();
        while count > 0 {
            if self.is_end() {
                return None;
            }
            let here;
            (here, self.now) = self.now.split_at(count.min(self.now.len()));
            bytes.extend_from_slice(here);
            count -= here.len();
        }
        Some(match page.decode(&bytes) {
            Some(text) => {
                out.push_str(&text);
                Known::Yes
            }
            None => Known::No,
        })
    }
}

/// if there is a table for the characters
#[derive(PartialEq)]
pub enum Known {
    Yes,
    No,
}

/// Bytes that end where the record ends
pub struct Bytes<'a>(pub &'a [u8]);

impl<'a> Bytes<'a> {
    pub fn take(&mut self, count: usize) -> Option<&'a [u8]> {
        let (taken, rest) = self.0.split_at_checked(count)?;
        self.0 = rest;
        Some(taken)
    }

    pub fn u8(&mut self) -> Option<u8> {
        Some(self.take(1)?[0])
    }

    pub fn u16(&mut self) -> Option<u16> {
        u16_at(self.take(2)?, 0)
    }

    pub fn u32(&mut self) -> Option<u32> {
        u32_at(self.take(4)?, 0)
    }

    pub fn f64(&mut self) -> Option<f64> {
        Some(f64::from_le_bytes(self.take(8)?.try_into().ok()?))
    }

    pub fn sized(&mut self) -> Option<&'a [u8]> {
        let size = self.u16()?;
        self.take(usize::from(size))
    }

    /// a text of Excel 97 and later, with its length before it
    pub fn text(&mut self) -> Option<String> {
        let count = usize::from(self.u16()?);
        let mut text = String::new();
        if self.u8()? & 1 != 0 {
            utf16(self.take(count * 2)?, &mut text);
        } else {
            latin1(self.take(count)?, &mut text);
        }
        Some(text)
    }
}
