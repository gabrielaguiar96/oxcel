//! The container of an .xls: a compound file (OLE2, MS-CFB), which is a small file system. Every
//! number in it may be a lie, so a chain has no more sectors than the file, and a table has no more
//! entries than the file has sectors.
use std::borrow::Cow;
use std::collections::HashSet;
use std::ops::Range;

pub const MAGIC: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const HEADER: usize = 512;
/// from here on the numbers of sectors have a special meaning: free, end of a chain...
const SPECIAL: u32 = 0xffff_fffa;
const LAST: u32 = 0xffff_fffe;
const MINI_SHIFT: u32 = 6;
const STORAGE: u8 = 1;
const STREAM: u8 = 2;
const ROOT: u8 = 5;

pub fn u16_at(bytes: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(bytes.get(at..at + 2)?.try_into().ok()?))
}

pub fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(bytes.get(at..at + 4)?.try_into().ok()?))
}

pub struct Entry {
    pub name: String,
    kind: u8,
    left: u32,
    right: u32,
    child: u32,
    start: u32,
    pub size: usize,
    /// the program it belongs to, what that says of it, and two dates
    pub about: [u8; 36],
}

pub struct Container<'a> {
    bytes: &'a [u8],
    shift: u32,
    count: usize,
    table: Table,
    mini_fat: Vec<u32>,
    mini_stream: Cow<'a, [u8]>,
    mini_cutoff: usize,
    /// the list of the streams has all its sectors
    pub is_listed: bool,
    /// and the file has all the sectors that it says
    pub is_whole: bool,
    /// what is in the root: not what is in the folders, because a document in a cell has a
    /// workbook of its own
    pub entries: Vec<usize>,
    all: Vec<Entry>,
    /// Streams that were in another one, because of a password. Empty: it is not there, or damaged
    pub others: Vec<(&'static str, Vec<u8>)>,
}

impl Entry {
    pub fn is_folder(&self) -> bool {
        self.kind == STORAGE
    }
}

/// Follows a chain and gives the bytes, without a copy if they are together in the file. What is
/// missing is missing: the records in the stream tell if it matters
fn chain<'a>(bytes: &'a [u8], first: usize, shift: u32, fat: &[u32], start: u32, size: usize) -> Cow<'a, [u8]> {
    let sector = 1usize << shift;
    let part = |from: u32, sectors: usize, size: usize| -> &'a [u8] {
        let at = first + ((from as usize) << shift);
        let end = (at + (sectors << shift).min(size)).min(bytes.len());
        bytes.get(at..end).unwrap_or(b"")
    };
    let most = bytes.len() / sector + 1;
    let mut out: Vec<u8> = Vec::new();
    let mut left = size;
    let (mut from, mut together) = (start, 0usize);
    let mut next = start;
    let mut seen = 0;
    while next < SPECIAL && seen < most && together << shift < left {
        if next as usize != from as usize + together {
            let run = part(from, together, left);
            out.extend_from_slice(run);
            // what comes later is not in the place of what is missing
            if run.len() < (together << shift).min(left) {
                return Cow::Owned(out);
            }
            left -= (together << shift).min(left);
            (from, together) = (next, 0);
        }
        together += 1;
        seen += 1;
        next = fat.get(next as usize).copied().unwrap_or(SPECIAL);
    }
    let last = if together > 0 { part(from, together, left) } else { b"" };
    if out.is_empty() {
        return Cow::Borrowed(last);
    }
    out.extend_from_slice(last);
    Cow::Owned(out)
}

/// If all the sectors of a chain are in the file, and its end is known
fn has_all(bytes: &[u8], shift: u32, fat: &[u32], start: u32) -> bool {
    let mut next = start;
    for _ in 0..=bytes.len() >> shift {
        if next >= SPECIAL {
            return next == LAST;
        }
        if (next as usize + 2) << shift > bytes.len() {
            return false;
        }
        next = fat.get(next as usize).copied().unwrap_or(SPECIAL);
    }
    false
}

fn numbers(bytes: &[u8]) -> impl Iterator<Item = u32> + '_ {
    bytes.chunks_exact(4).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
}

/// Where each chain goes on
struct Table {
    shift: u32,
    /// how many sectors the file has. The header takes the place of one
    count: usize,
    fat: Vec<u32>,
    /// the sectors of the table itself
    own: Vec<u32>,
    /// the parts of `fat` that are not in the file
    missing: Vec<Range<usize>>,
}

impl Table {
    fn of(bytes: &[u8]) -> Option<Self> {
        let head = bytes.get(..HEADER)?;
        if head[..8] != MAGIC {
            return None;
        }
        let shift = u32::from(u16_at(head, 30)?);
        if shift != 9 && shift != 12 {
            return None;
        }
        let sector = 1usize << shift;
        let count = bytes.len().div_ceil(sector).saturating_sub(1);
        let sector_at = |n: u32| -> &[u8] {
            let at = (n as usize + 1) << shift;
            bytes.get(at..(at + sector).min(bytes.len())).unwrap_or(b"")
        };

        // where the table of the chains is: a list in the header, that goes on in other sectors
        let mut table = Table { shift, count, fat: Vec::new(), own: Vec::new(), missing: Vec::new() };
        let mut add = |list: &[u8]| {
            for n in numbers(list).filter(|n| *n < SPECIAL) {
                table.own.push(n);
                if table.fat.len() >= count {
                    return;
                }
                let full = table.fat.len() + sector / 4;
                table.fat.extend(numbers(sector_at(n)));
                if table.fat.len() < full {
                    table.missing.push(table.fat.len()..full);
                }
                table.fat.resize(full, SPECIAL);
            }
        };
        add(&head[76..]);
        let mut next = u32_at(head, 68)?;
        let mut lists = Vec::new();
        for _ in 0..count {
            if next >= SPECIAL {
                break;
            }
            lists.push(next);
            let list = sector_at(next);
            if list.len() < sector {
                break;
            }
            add(&list[..sector - 4]);
            next = u32_at(list, sector - 4)?;
        }
        table.own.extend(lists);
        Some(table)
    }

    /// The table where the parts that are missing say that a chain goes on in the next sector, as Excel
    /// writes it. That is not a sector of the table, and a list that starts there is something else
    fn guess(&self, bytes: &[u8]) -> Vec<u32> {
        // 1 for those of the table, 2 for the others that somebody has looked at
        let mut known = vec![0u8; self.count + 1];
        for n in &self.own {
            if let Some(place) = known.get_mut(*n as usize) {
                *place = 1;
            }
        }
        let mut is_table = |n: u32| {
            let Some(place) = known.get_mut(n as usize) else {
                return false;
            };
            if *place == 0 {
                let at = (n as usize + 1) << self.shift;
                // Excel leaves an old one where it was: almost all the numbers are one more than the one before
                let list = || numbers(bytes.get(at..at + (1 << self.shift)).unwrap_or(b""));
                let is_usual = |(one, next): &(u32, u32)| *next >= SPECIAL || *next == one.wrapping_add(1);
                let usual = list().zip(list().skip(1)).filter(is_usual).count();
                *place = if usual > 0 && usual * 4 >= list().count() * 3 { 1 } else { 2 };
            }
            *place == 1
        };
        let lists = [u32_at(bytes, 48), u32_at(bytes, 60)];
        let mut fat = self.fat.clone();
        for part in &self.missing {
            // the next one that is not of the table
            let mut next = part.end as u32;
            while is_table(next) {
                next += 1;
            }
            for i in part.clone().rev() {
                fat[i] = if lists.contains(&Some(next)) { SPECIAL } else { next };
                if !is_table(i as u32) {
                    next = i as u32;
                }
            }
        }
        fat
    }
}

impl<'a> Container<'a> {
    pub fn open(bytes: &'a [u8]) -> Option<Self> {
        let table = Table::of(bytes)?;
        let head = &bytes[..HEADER];
        let Table { shift, count, fat, missing, .. } = &table;
        let (shift, count) = (*shift, *count);
        let sector = 1usize << shift;

        let whole = bytes.len();
        let directory = chain(bytes, sector, shift, fat, u32_at(head, 48)?, whole);
        let all: Vec<Entry> = directory.chunks_exact(128).filter_map(|e| entry(e, shift)).collect();
        let root = all.first().filter(|root| root.kind == ROOT)?;

        let is_listed = has_all(bytes, shift, fat, u32_at(head, 48)?);
        // all the sectors that are in use
        let is_there = |n: usize| (n + 1) << shift < bytes.len();
        let is_whole = is_listed && missing.is_empty() && fat.iter().rposition(|next| *next < SPECIAL || *next == LAST).is_none_or(is_there);

        let mini_fat = numbers(&chain(bytes, sector, shift, fat, u32_at(head, 60)?, whole)).collect();
        let mini_stream = chain(bytes, sector, shift, fat, root.start, root.size);

        let mut entries = inside(&all, root);
        // some programs write a wrong tree, and then the order of the list is what is left
        if entries.is_empty() {
            entries = (0..all.len()).collect();
        }
        entries.retain(|id| all[*id].kind == STORAGE || all[*id].kind == STREAM);
        Some(Container {
            bytes,
            shift,
            count,
            table,
            mini_fat,
            mini_stream,
            mini_cutoff: u32_at(head, 56)? as usize,
            is_listed,
            is_whole,
            entries,
            all,
            others: Vec::new(),
        })
    }

    pub fn root(&self) -> impl Iterator<Item = &Entry> {
        self.entries.iter().map(|id| &self.all[*id])
    }

    pub fn find(&self, name: &str) -> Option<&Entry> {
        self.root().find(|entry| entry.name.eq_ignore_ascii_case(name))
    }

    /// the bytes of a stream with this name
    pub fn stream(&self, name: &str) -> Option<Cow<'_, [u8]>> {
        match self.others.iter().find(|(other, bytes)| *other == name && !bytes.is_empty()) {
            Some((_, bytes)) => Some(Cow::Borrowed(bytes)),
            None => Some(self.read(self.find(name)?)),
        }
    }

    /// what is in a folder
    pub fn folder(&self, folder: &Entry) -> impl Iterator<Item = &Entry> {
        let ids = inside(&self.all, folder);
        let entries = ids.into_iter().map(|id| &self.all[id]);
        entries.filter(|entry| entry.kind == STORAGE || entry.kind == STREAM)
    }

    pub fn read(&self, entry: &Entry) -> Cow<'_, [u8]> {
        if entry.size < self.mini_cutoff {
            return chain(&self.mini_stream, 0, MINI_SHIFT, &self.mini_fat, entry.start, entry.size);
        }
        let size = entry.size.min(self.count << self.shift);
        chain(self.bytes, 1 << self.shift, self.shift, &self.table.fat, entry.start, size)
    }

    /// The same if a part of the table is not in the file
    pub fn read_left(&self, entry: &Entry) -> Cow<'_, [u8]> {
        if entry.size < self.mini_cutoff || self.table.missing.is_empty() {
            return self.read(entry);
        }
        let size = entry.size.min(self.count << self.shift);
        chain(self.bytes, 1 << self.shift, self.shift, &self.table.guess(self.bytes), entry.start, size)
    }

    /// If the list of the streams is not there: the one that starts with the only sector that
    /// `is_start` takes
    pub fn search(bytes: &'a [u8], is_start: impl Fn(&[u8]) -> bool) -> Option<Cow<'a, [u8]>> {
        let table = Table::of(bytes)?;
        let sector = 1usize << table.shift;
        let mut found = (0..table.count as u32).filter(|n| is_start(&bytes[(*n as usize + 1) * sector..]));
        let first = found.next()?;
        // one of them may be that of a document in a cell
        if found.next().is_some() {
            return None;
        }
        Some(chain(bytes, sector, table.shift, &table.guess(bytes), first, bytes.len()))
    }
}

/// The names in a folder are a tree. In the order of the file
fn inside(all: &[Entry], folder: &Entry) -> Vec<usize> {
    let mut seen = HashSet::new();
    let mut waiting = vec![folder.child];
    while let Some(id) = waiting.pop() {
        if let Some(entry) = all.get(id as usize) {
            if seen.insert(id as usize) {
                waiting.extend([entry.left, entry.right]);
            }
        }
    }
    let mut ids: Vec<usize> = seen.into_iter().collect();
    ids.sort_unstable();
    ids
}

/// one of 128 bytes in the directory
fn entry(e: &[u8], shift: u32) -> Option<Entry> {
    let length = usize::from(u16_at(e, 64)?).clamp(2, 64) / 2 - 1;
    let name = char::decode_utf16(e[..length * 2].chunks_exact(2).map(|b| u16::from_le_bytes([b[0], b[1]])))
        .map(|c| c.unwrap_or(char::REPLACEMENT_CHARACTER))
        .collect();
    let high = if shift == 12 { u32_at(e, 124)? as usize } else { 0 };
    Some(Entry {
        name,
        kind: e[66],
        left: u32_at(e, 68)?,
        right: u32_at(e, 72)?,
        child: u32_at(e, 76)?,
        start: u32_at(e, 116)?,
        // the other half has nothing in small sectors, or some rubbish
        about: e.get(80..116)?.try_into().ok()?,
        size: if high > 0 { usize::MAX } else { u32_at(e, 120)? as usize },
    })
}
