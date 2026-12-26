// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.
// From calamine 0.41.0 (src/xls.rs), https://github.com/tafia/calamine. Changed for oxcel.

//! The records of an .xls: a number that says the kind, a length, and the bytes. MS-XLS 2.1.4
use crate::xls_cfb::{u16_at, u32_at};
use crate::xls_text::{latin1, utf16, CodePage};

pub const CONTINUE: u16 = 0x003c;
/// no record that Excel writes is longer
const LONGEST: usize = 8224;
/// how many good records there are after a place, if a record starts there
const ENOUGH: usize = 6;
/// how many records with a wrong length a file may have. Each one costs time
const MAX_REPAIRS: usize = 16;

pub struct Record<'a> {
    pub kind: u16,
    pub data: &'a [u8],
    /// a record has at most 8 KB, so a long one goes on in others
    more: Vec<&'a [u8]>,
}

pub struct Records<'a> {
    pub stream: &'a [u8],
    pub at: usize,
    /// how many had a wrong length
    pub repairs: usize,
}

impl<'a> Records<'a> {
    pub fn new(stream: &'a [u8], at: usize) -> Self {
        Records { stream, at, repairs: 0 }
    }

    fn take(&mut self) -> Option<(u16, &'a [u8])> {
        let kind = u16_at(self.stream, self.at)?;
        let from = self.at + 4;
        let mut end = from + usize::from(u16_at(self.stream, self.at + 2)?);
        if end - from > LONGEST && self.repairs < MAX_REPAIRS && !self.is_start(end, usize::MAX) {
            // the length is wrong, and the next record is the first place that looks like one
            self.repairs += 1;
            end = (from..=from + LONGEST).find(|at| self.is_start(*at, LONGEST)).unwrap_or(end);
        }
        let data = self.stream.get(from..end)?;
        self.at = from + data.len();
        Some((kind, data))
    }

    /// If some records start here, one after the other. Some programs write long ones
    fn is_start(&self, mut at: usize, longest: usize) -> bool {
        for _ in 0..ENOUGH {
            if at == self.stream.len() {
                return true;
            }
            let (Some(kind), Some(size)) = (u16_at(self.stream, at), u16_at(self.stream, at + 2)) else {
                return false;
            };
            at += 4 + usize::from(size);
            if !(1..0x1100).contains(&kind) || usize::from(size) > longest || at > self.stream.len() {
                return false;
            }
        }
        true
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

/// How many bytes a record has at least, in the files of Excel and of other programs. Not for those
/// of the cells, nor for those that say it themselves
pub fn least(kind: u16, is_biff8: bool) -> usize {
    let of = |new, old| if is_biff8 { new } else { old };
    match kind {
        // how a sheet looks and calculates
        0x000c | 0x000d | 0x000f | 0x0011..=0x0013 | 0x0019 | 0x0022 | 0x002a | 0x002b | 0x0055 | 0x005f | 0x0063 => 2,
        0x0081 | 0x0083 | 0x0084 | 0x0099 | 0x00dd => 2,
        0x0010 | 0x0026..=0x0029 => 8,
        0x001d => 9,
        0x003d | 0x0041 | 0x023e => 10,
        0x00a0 | 0x0225 | 0x0293 => 4,
        0x00a1 => 34,
        0x00ae => 6,
        0x0862 => 20,
        0x0867 => 19,
        0x088b => 16,
        // charts
        0x086b => 16,
        0x100b | 0x100c | 0x1018 | 0x101a | 0x101c | 0x1021 | 0x1024 | 0x1026 | 0x103f | 0x1045 | 0x1046 | 0x104a => 2,
        0x104e | 0x105d | 0x105f | 0x1065 => 2,
        0x1032 => 4,
        0x1027 => 6,
        0x1017 => 6,
        0x1019 => of(6, 4),
        0x101b => of(6, 0),
        0x1006 | 0x1020 | 0x1051 | 0x1064 => 8,
        0x1003 => of(12, 8),
        0x1007 => of(12, 10),
        0x1009 | 0x100a => of(16, 12),
        0x1060 => 10,
        0x103a | 0x105b => 14,
        0x1002 => 16,
        0x101d | 0x1041 | 0x1062 => 18,
        0x1014 | 0x1015 | 0x104f | 0x1061 => 20,
        0x101e => of(30, 26),
        0x1025 => of(32, 26),
        0x104b => 28,
        0x101f => 42,
        0x1044 => of(4, 3),
        _ => 0,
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
