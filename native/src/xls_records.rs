// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.
// From calamine 0.41.0 (src/xls.rs), https://github.com/tafia/calamine. Changed for oxcel.

//! The records of an .xls: a number that says the kind, a length, and the bytes. MS-XLS 2.1.4
use crate::xls::LAST_KIND;
use crate::xls_cfb::{u16_at, u32_at};
use crate::xls_text::{latin1, utf16, CodePage};

pub const CONTINUE: u16 = 0x003c;
/// no record that Excel writes is longer
const LONGEST: usize = 8224;
/// how many good records there are after a place, if a record starts there
const ENOUGH: usize = 6;

pub struct Record<'a> {
    pub kind: u16,
    pub data: &'a [u8],
    /// a record has at most 8 KB, so a long one goes on in others
    more: Vec<&'a [u8]>,
}

pub struct Records<'a> {
    pub stream: &'a [u8],
    pub at: usize,
    pub is_biff8: bool,
    /// how many had a wrong length, and it is known what the right one is
    pub repairs: usize,
    /// It stopped at a record with a wrong length. There may be anything in it
    pub is_broken: bool,
    /// there was no other record
    pub is_over: bool,
}

/// What is known of the records with a low number: the size, if it is always the same, and whether it
/// is one of the rows and the cells
const IS_OF_CELLS: u8 = 0x80;
static ABOUT: [u8; 0x500] = {
    let mut about = [0; 0x500];
    // the formulas, their texts and the lists of cells have any size
    let of_cells = [
        0x0006, 0x0021, 0x00bd, 0x00be, 0x00d6, 0x00d7, 0x00fd, 0x0200, 0x0201, 0x0203, 0x0204, 0x0205, 0x0206, 0x0207, 0x0208, 0x0221,
        0x0236, 0x027e, 0x0406, 0x04bc,
    ];
    let mut i = 0;
    while i < of_cells.len() {
        about[of_cells[i]] = IS_OF_CELLS;
        i += 1;
    }
    about[0x00e0] = 20;
    about[0x0208] |= 16;
    about[0x0203] |= 14;
    about[0x027e] |= 10;
    about[0x00fd] |= 10;
    about[0x0205] |= 8;
    about[0x0201] |= 6;
    about
};

fn about(kind: u16) -> u8 {
    ABOUT.get(usize::from(kind)).copied().unwrap_or(0)
}

/// The rows and the cells of a sheet, what belongs to them, and the record before them
pub fn is_of_cells(kind: u16) -> bool {
    about(kind) & IS_OF_CELLS != 0
}

/// The size of a record that has always the same one
pub fn size_of(kind: u16, is_biff8: bool) -> Option<usize> {
    match about(kind) & !IS_OF_CELLS {
        0 => None,
        20 if !is_biff8 => Some(16),
        size => Some(size.into()),
    }
}

impl<'a> Records<'a> {
    pub fn new(stream: &'a [u8], at: usize, is_biff8: bool) -> Self {
        Records {
            stream,
            at,
            is_biff8,
            repairs: 0,
            is_broken: false,
            is_over: false,
        }
    }

    /// If the bytes end before the next record does, and nothing else is wrong with it
    pub fn is_at_end(&self) -> bool {
        let (Some(kind), Some(size)) = (u16_at(self.stream, self.at), u16_at(self.stream, self.at + 2)) else {
            return true;
        };
        let size = usize::from(size);
        let is_good = size <= LONGEST && kind <= LAST_KIND && size_of(kind, self.is_biff8).is_none_or(|right| right == size);
        is_good && self.at + 4 + size > self.stream.len()
    }

    /// The next one, if it is a row or a cell that has always the same size, and has it. Most records
    /// are, and nothing else has to be known of them
    #[inline(always)]
    pub fn plain(&mut self) -> Option<Record<'a>> {
        let kind = u16_at(self.stream, self.at)?;
        let size = match kind {
            0x0203 => 14,
            0x00fd | 0x027e => 10,
            0x0201 => 6,
            0x0205 => 8,
            0x0208 => 16,
            _ => return None,
        };
        let end = self.at + 4 + size;
        if u16_at(self.stream, self.at + 2) != Some(size as u16) || u16_at(self.stream, end) == Some(CONTINUE) {
            return None;
        }
        let data = self.stream.get(self.at + 4..end)?;
        self.at = end;
        Some(Record { kind, data, more: Vec::new() })
    }

    fn take(&mut self) -> Option<(u16, &'a [u8])> {
        let kind = u16_at(self.stream, self.at)?;
        let from = self.at + 4;
        let size = usize::from(u16_at(self.stream, self.at + 2)?);
        let mut end = from + size;
        let right = size_of(kind, self.is_biff8);
        // that of a text or a formula is known only in part
        if right != Some(size) && (right.is_some() || size > LONGEST || is_of_cells(kind)) {
            end = self.right_end(kind, from, size, right)?;
        }
        let data = self.stream.get(from..end)?;
        self.at = from + data.len();
        Some((kind, data))
    }

    /// Where a record ends that may have a wrong length. Nothing if nobody knows
    fn right_end(&mut self, kind: u16, from: usize, size: usize, right: Option<usize>) -> Option<usize> {
        let end = from + size;
        if let Some(right) = right {
            // some programs write one byte more for a boolean
            if (kind, size) == (0x0205, 9) {
                return Some(end);
            }
            // A longer one may have the records after it inside. If not, and if a shorter one is only
            // cut, the next record is where it says
            let is_good = self.is_start(end, usize::MAX);
            if (size > right || !is_good) && self.is_start(from + right, LONGEST) {
                self.repairs += 1;
                return Some(from + right);
            }
            self.is_broken = size > right && (!is_good || kind != 0x00e0);
        } else if self.has_cell(kind, from, size) {
            self.repairs += 1;
            return Some(from + self.own_size(kind, from));
        } else {
            self.is_broken = size > LONGEST && !self.is_start(end, usize::MAX);
        }
        (!self.is_broken).then_some(end)
    }

    /// How long a cell with a formula or a text says that it is, without what may come after them
    fn own_size(&self, kind: u16, from: usize) -> usize {
        let size = |at: usize| u16_at(self.stream, from + at).map(usize::from);
        match kind {
            0x0006 | 0x0206 | 0x0406 => size(20).map(|tokens| 22 + tokens),
            0x0204 if self.is_biff8 => size(6).zip(self.stream.get(from + 8)).map(|(count, flags)| 9 + count * (1 + usize::from(flags & 1))),
            0x0204 => size(6).map(|count| 8 + count),
            0x0207 if self.is_biff8 => size(0).zip(self.stream.get(from + 2)).map(|(count, flags)| 3 + count * (1 + usize::from(flags & 1))),
            _ => None,
        }
        .unwrap_or(usize::MAX)
    }

    /// If a cell with a formula or a text has another one inside. What may come after a formula never
    /// starts like a cell: there the first row of a range would be after the last one
    fn has_cell(&self, kind: u16, from: usize, size: usize) -> bool {
        let own = self.own_size(kind, from);
        if size <= own {
            return false;
        }
        let at = from + own;
        let next = u16_at(self.stream, at).zip(u16_at(self.stream, at + 2));
        next.is_some_and(|(next, size)| {
            // nothing comes after a text
            matches!(kind, 0x0204 | 0x0207)
                || size_of(next, self.is_biff8) == Some(size.into())
                || next == 0x0006 && self.own_size(next, at + 4) == size.into()
        }) && self.is_start(at, LONGEST)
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
        let Some((kind, data)) = self.take() else {
            self.is_over = true;
            return None;
        };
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

/// If no record of a workbook has this number: MS-XLS 2.3, and those of older programs. The newer
/// ones say their number once more
pub fn is_strange(r: &Record) -> bool {
    !is_known(r.kind) && !((0x0800..0x0900).contains(&r.kind) && r.u16(0) == Some(r.kind))
}

fn is_known(kind: u16) -> bool {
    matches!(
        kind,
        0x0003..=0x0004 | 0x0006 | 0x000a | 0x000c..=0x001d | 0x0021..=0x0023 | 0x0026..=0x002b | 0x002f | 0x0031
            | 0x0033..=0x0034 | 0x003c..=0x003e | 0x0040..=0x0042 | 0x004d | 0x0050..=0x0052 | 0x0055
            | 0x0059..=0x0061 | 0x0063 | 0x007d | 0x007f..=0x0086 | 0x008c..=0x008d | 0x0090 | 0x0092 | 0x0094
            | 0x0097..=0x009e | 0x00a0..=0x00a1 | 0x00a9 | 0x00ab | 0x00ae..=0x00b2 | 0x00b4..=0x00b6
            | 0x00b8..=0x00b9 | 0x00bd..=0x00c1 | 0x00c5..=0x00d3 | 0x00d5..=0x00da | 0x00dc..=0x00de
            | 0x00e0..=0x00e3 | 0x00e5 | 0x00e9..=0x00ed | 0x00ef..=0x00f2 | 0x00f4..=0x00f9 | 0x00fb..=0x00fd
            | 0x00ff..=0x0100 | 0x0103 | 0x0122 | 0x0137..=0x0138 | 0x013b | 0x013d..=0x0140 | 0x014a..=0x014b
            | 0x014d..=0x0154 | 0x015f..=0x0161 | 0x0191..=0x0198 | 0x01a9..=0x01b2 | 0x01b5..=0x01be
            | 0x01c0..=0x01c2 | 0x0200..=0x0201 | 0x0203..=0x0208 | 0x020b | 0x0221 | 0x0225 | 0x0236 | 0x023e
            | 0x027e | 0x0293 | 0x02ac | 0x0406 | 0x0418 | 0x041e | 0x043c | 0x04bc | 0x0800..=0x0810
            | 0x0812..=0x0813 | 0x0850..=0x085a | 0x0862..=0x0868 | 0x086a..=0x086c | 0x0871..=0x0872
            | 0x0874..=0x087f | 0x0884..=0x0890 | 0x0892..=0x089f | 0x08a3..=0x08a7
            | 0x1001..=0x1003 | 0x1006..=0x1007 | 0x1009..=0x100d | 0x1014..=0x1022 | 0x1024..=0x1027
            | 0x1032..=0x1035 | 0x103a | 0x103c..=0x1041 | 0x1043..=0x1046 | 0x1048 | 0x104a..=0x104b
            | 0x104e..=0x1055 | 0x1057..=0x1058 | 0x105b..=0x105d | 0x105f..=0x1068
    )
}

/// If a record after a cell cannot be what it says. It may be a cell with a wrong number
pub fn is_impossible(r: &Record) -> bool {
    // these are in the workbook, in a chart, in a pivot table or in a drawing, or have two bytes
    let is_of_others = matches!(
        r.kind,
        0x0017 | 0x0018 | 0x0031 | 0x0042 | 0x005c | 0x0085 | 0x008c | 0x0092 | 0x00c5..=0x00d3 | 0x00d5 | 0x00e0..=0x00e3
            | 0x00eb | 0x00ed | 0x00f0..=0x00f9 | 0x00fb | 0x00fc | 0x00ff | 0x0293 | 0x041e | 0x1001..=0x1064
    );
    r.data.len() >= 6 && (is_strange(r) || is_of_others || least(r.kind, true) == 2)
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
