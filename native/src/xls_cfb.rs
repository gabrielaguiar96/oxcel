//! The container of an .xls: a compound file (OLE2, MS-CFB), which is a small file system. Every
//! number in it may be a lie, so a chain has no more sectors than the file, and a table has no more
//! entries than the file has sectors.
use std::borrow::Cow;
use std::collections::HashSet;

pub const MAGIC: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const HEADER: usize = 512;
/// from here on the numbers of sectors have a special meaning: free, end of a chain...
const SPECIAL: u32 = 0xffff_fffa;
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
    fat: Vec<u32>,
    mini_fat: Vec<u32>,
    mini_stream: Cow<'a, [u8]>,
    mini_cutoff: usize,
    /// what is in the root: not what is in the folders, because a document in a cell has a
    /// workbook of its own
    pub entries: Vec<usize>,
    all: Vec<Entry>,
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

fn numbers(bytes: &[u8]) -> impl Iterator<Item = u32> + '_ {
    bytes.chunks_exact(4).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
}

impl<'a> Container<'a> {
    pub fn open(bytes: &'a [u8]) -> Option<Self> {
        let head = bytes.get(..HEADER)?;
        if head[..8] != MAGIC {
            return None;
        }
        let shift = u32::from(u16_at(head, 30)?);
        if shift != 9 && shift != 12 {
            return None;
        }
        let sector = 1usize << shift;
        // the header takes the place of a sector
        let count = bytes.len().div_ceil(sector).saturating_sub(1);
        let sector_at = |n: u32| -> &'a [u8] {
            let at = (n as usize + 1) << shift;
            bytes.get(at..(at + sector).min(bytes.len())).unwrap_or(b"")
        };

        // where the table of the chains is: a list in the header, that goes on in other sectors
        let mut fat: Vec<u32> = Vec::new();
        let mut add = |list: &[u8]| {
            for n in numbers(list).filter(|n| *n < SPECIAL) {
                if fat.len() >= count {
                    return;
                }
                let full = fat.len() + sector / 4;
                fat.extend(numbers(sector_at(n)));
                fat.resize(full, SPECIAL);
            }
        };
        add(&head[76..]);
        let mut next = u32_at(head, 68)?;
        for _ in 0..count {
            if next >= SPECIAL {
                break;
            }
            let list = sector_at(next);
            if list.len() < sector {
                break;
            }
            add(&list[..sector - 4]);
            next = u32_at(list, sector - 4)?;
        }

        let whole = bytes.len();
        let directory = chain(bytes, sector, shift, &fat, u32_at(head, 48)?, whole);
        let all: Vec<Entry> = directory.chunks_exact(128).filter_map(|e| entry(e, shift)).collect();
        let root = all.first().filter(|root| root.kind == ROOT)?;

        let mini_fat = numbers(&chain(bytes, sector, shift, &fat, u32_at(head, 60)?, whole)).collect();
        let mini_stream = chain(bytes, sector, shift, &fat, root.start, root.size);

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
            fat,
            mini_fat,
            mini_stream,
            mini_cutoff: u32_at(head, 56)? as usize,
            entries,
            all,
        })
    }

    pub fn root(&self) -> impl Iterator<Item = &Entry> {
        self.entries.iter().map(|id| &self.all[*id])
    }

    pub fn find(&self, name: &str) -> Option<&Entry> {
        self.root().find(|entry| entry.name.eq_ignore_ascii_case(name))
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
        chain(self.bytes, 1 << self.shift, self.shift, &self.fat, entry.start, size)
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
