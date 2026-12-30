//! The zip container
use crate::kinds::{refuse, Result};
use memchr::memmem;
use std::cell::RefCell;

// To make these takes longer than to use them for a small file, so each thread keeps its own
thread_local! {
    static INFLATE: RefCell<libdeflater::Decompressor> = RefCell::new(libdeflater::Decompressor::new());
    /// with its level
    static DEFLATE: RefCell<Option<(u32, libdeflater::Compressor)>> = const { RefCell::new(None) };
}

pub struct Entry<'a> {
    pub name: String,
    pub size: usize,
    crc: usize,
    stored: bool,
    data: &'a [u8],
}

fn u16_at(bytes: &[u8], at: usize) -> usize {
    u16::from_le_bytes([bytes[at], bytes[at + 1]]) as usize
}

fn u32_at(bytes: &[u8], at: usize) -> usize {
    u32::from_le_bytes([bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]]) as usize
}

const MAX: usize = 0xffff_ffff;

/// deflate cannot make more than this many bytes from one
const MAX_RATIO: usize = 1032;

fn is_unusual(name: &str) -> bool {
    let mut parts = name.split('/').peekable();
    while let Some(part) = parts.next() {
        if parts.peek().is_some() && matches!(part, "" | "." | "..") {
            return true;
        }
    }
    false
}

/// The extra fields of a file: none is cut, and none is another name for the file
fn is_usual_extra(mut fields: &[u8]) -> bool {
    while fields.len() >= 4 {
        let size = 4 + u16_at(fields, 2);
        if size > fields.len() || u16_at(fields, 0) == 0x7075 {
            return false;
        }
        fields = &fields[size..];
    }
    true
}

/// The files in a zip, in the order of the directory
pub fn list(bytes: &[u8]) -> Result<Vec<Entry<'_>>> {
    if bytes.len() < 22 {
        return refuse("not a zip");
    }
    let Some(end) = memmem::rfind(&bytes[..bytes.len() - 18], b"PK\x05\x06") else {
        return refuse("not a zip");
    };
    let count = u16_at(bytes, end + 10);
    let length = u32_at(bytes, end + 12);
    let mut p = u32_at(bytes, end + 16);
    // no zip64, no parts in other disks, nothing before the first file
    if count == 0xffff
        || end + 22 + u16_at(bytes, end + 20) != bytes.len()
        || p + length != end
        || u16_at(bytes, end + 8) != count
    {
        return refuse("unusual zip");
    }

    let mut names = std::collections::HashSet::new();
    let mut entries = Vec::with_capacity(count);
    for _ in 0..count {
        if p + 46 > end || &bytes[p..p + 4] != b"PK\x01\x02" {
            return refuse("bad directory");
        }
        let flags = u16_at(bytes, p + 8);
        let method = u16_at(bytes, p + 10);
        let crc = u32_at(bytes, p + 16);
        let packed = u32_at(bytes, p + 20);
        let size = u32_at(bytes, p + 24);
        let name_end = p + 46 + u16_at(bytes, p + 28);
        let offset = u32_at(bytes, p + 42);
        if name_end > end {
            return refuse("bad directory");
        }
        let raw_name = &bytes[p + 46..name_end];
        let name = String::from_utf8_lossy(raw_name);
        let name = name.strip_prefix('/').unwrap_or(&name).to_string();
        let extra_end = name_end + u16_at(bytes, p + 30);
        if extra_end > end || !is_usual_extra(&bytes[name_end..extra_end]) {
            return refuse("unusual extra fields");
        }
        let is_folder = bytes[p + 38] & 0x10 != 0;
        p = name_end + u16_at(bytes, p + 30) + u16_at(bytes, p + 32);

        if flags & 1 != 0 || !matches!(method, 0 | 8) || size == MAX || packed == MAX || offset == MAX {
            return refuse("unusual zip entry");
        }
        // without the flag the name is not utf8
        if (flags & 0x800 == 0 && !name.is_ascii())
            || is_unusual(&name)
            || (is_folder && !name.ends_with('/'))
            || !names.insert(name.clone())
        {
            return refuse("unusual name");
        }
        if offset + 30 > end || &bytes[offset..offset + 4] != b"PK\x03\x04" {
            return refuse("bad offset");
        }
        if !bytes[offset + 30..end].starts_with(raw_name) || u16_at(bytes, offset + 26) != raw_name.len() {
            return refuse("two names for a file");
        }
        let start = offset + 30 + u16_at(bytes, offset + 26) + u16_at(bytes, offset + 28);
        if start + packed > end || (method == 0 && packed != size) || size > packed * MAX_RATIO + 64 {
            return refuse("bad size");
        }
        if !name.ends_with('/') {
            entries.push(Entry {
                name,
                size,
                crc,
                stored: method == 0,
                data: &bytes[start..start + packed],
            });
        }
    }
    if p != end {
        return refuse("bad directory");
    }
    Ok(entries)
}

impl<'a> Entry<'a> {
    /// The bytes in the zip, and if they are not compressed
    #[allow(dead_code)] // only for oxcel-rows
    pub fn packed(&self) -> (&'a [u8], bool) {
        (self.data, self.stored)
    }

    /// if `content` is what was packed
    pub fn is_same(&self, content: &[u8]) -> bool {
        crc32fast::hash(content) as usize == self.crc
    }

    /// The crc, if the program that wrote it gave one
    pub fn sum(&self) -> Option<u32> {
        (self.crc != 0).then_some(self.crc as u32)
    }

    /// If `content` has other bytes. Some programs write a zero in place of the crc, and then nobody knows
    pub fn is_changed(&self, content: &[u8]) -> bool {
        // for one long piece this one is faster than crc32fast
        self.crc != 0 && libdeflater::crc32(content) as usize != self.crc
    }

    pub fn unpack(&self) -> Result<Vec<u8>> {
        if self.stored {
            return Ok(self.data.to_vec());
        }
        let mut content = Vec::new();
        // without memory this is an error, and `vec!` ends the process
        if content.try_reserve_exact(self.size).is_err() {
            return Err(crate::kinds::Fail::TooBig(self.size));
        }
        // SAFETY: these bytes are of `content`, and libdeflate only writes to them. To fill them with zeros first took
        // as long as a tenth of all that is done to read a file
        let room = unsafe { std::slice::from_raw_parts_mut(content.as_mut_ptr(), self.size) };
        match INFLATE.with_borrow_mut(|inflate| inflate.deflate_decompress(self.data, room)) {
            Ok(size) if size == self.size => {
                // SAFETY: it has written all of them
                unsafe { content.set_len(size) };
                Ok(content)
            }
            _ => refuse("cannot inflate"),
        }
    }
}

/// Part of the content of a file, compressed on its own
pub struct Piece {
    pub data: Vec<u8>,
    pub crc: crc32fast::Hasher,
    pub size: usize,
}

/// Level 0 stores. The pieces of a file go one after the other, so all but the last end with a
/// sync flush. libdeflate is faster and packs better, but it can only do a file in one piece
pub fn pack(bytes: Vec<u8>, level: u32, first: bool, last: bool) -> Piece {
    let mut crc = crc32fast::Hasher::new();
    crc.update(&bytes);
    let size = bytes.len();
    if level == 0 {
        return Piece {
            data: bytes,
            crc,
            size,
        };
    }
    if last && first {
        let data = DEFLATE.with_borrow_mut(|kept| {
            if kept.as_ref().is_none_or(|(of, _)| *of != level) {
                let level_of = libdeflater::CompressionLvl::new(level as i32).expect("a level from 1 to 9");
                *kept = Some((level, libdeflater::Compressor::new(level_of)));
            }
            let (_, deflate) = kept.as_mut().expect("a compressor");
            let mut data = vec![0; deflate.deflate_compress_bound(size)];
            let packed = deflate.deflate_compress(&bytes, &mut data).expect("deflate");
            data.truncate(packed);
            data.shrink_to_fit();
            data
        });
        return Piece { data, crc, size };
    }
    let mut deflate = flate2::Compress::new(flate2::Compression::new(level), false);
    let mut data = Vec::with_capacity(size / 4 + 256);
    let flush = if last {
        flate2::FlushCompress::Finish
    } else {
        flate2::FlushCompress::Sync
    };
    loop {
        let used = deflate.total_in() as usize;
        let status = deflate
            .compress_vec(&bytes[used..], &mut data, flush)
            .expect("deflate");
        let all_in = deflate.total_in() as usize == size;
        if status == flate2::Status::StreamEnd || (!last && all_in && data.len() < data.capacity()) {
            break;
        }
        data.reserve(data.capacity() / 2 + 1024);
    }
    Piece { data, crc, size }
}

pub fn build(files: Vec<(String, Vec<Piece>)>, level: u32) -> Result<Vec<u8>> {
    let total: usize = files
        .iter()
        .map(|(n, ps)| 200 + n.len() * 2 + ps.iter().map(|p| p.data.len()).sum::<usize>())
        .sum();
    let mut out = Vec::with_capacity(total);
    let mut directory = Vec::new();
    let Ok(count) = u16::try_from(files.len()) else {
        return Err(crate::kinds::Fail::Error(
            "Too many files for a zip without zip64".into(),
        ));
    };
    for (name, pieces) in files {
        let offset = out.len();
        let mut crc = crc32fast::Hasher::new();
        let (mut packed, mut size) = (0, 0);
        for piece in &pieces {
            crc.combine(&piece.crc);
            packed += piece.data.len();
            size += piece.size;
        }
        if offset + packed + 1024 > MAX || size >= MAX {
            return Err(crate::kinds::Fail::Error(
                "The file is too big for a zip without zip64".into(),
            ));
        }

        // the fields that the local header and the directory have in common
        let mut common = Vec::with_capacity(26);
        for field in [
            20,
            if name.is_ascii() { 0 } else { 0x800 },
            if level == 0 { 0 } else { 8 },
            0,
            0x21u16,
        ] {
            common.extend(field.to_le_bytes());
        }
        for field in [crc.finalize(), packed as u32, size as u32] {
            common.extend(field.to_le_bytes());
        }
        common.extend((name.len() as u16).to_le_bytes());
        common.extend([0, 0]);

        out.extend(b"PK\x03\x04");
        out.extend(&common);
        out.extend(name.as_bytes());
        for piece in pieces {
            out.extend(piece.data);
        }

        directory.extend(b"PK\x01\x02\x14\0");
        directory.extend(&common);
        directory.extend([0; 10]);
        directory.extend((offset as u32).to_le_bytes());
        directory.extend(name.as_bytes());
    }
    let offset = out.len() as u32;
    out.extend(&directory);
    out.extend(b"PK\x05\x06\0\0\0\0");
    out.extend(count.to_le_bytes());
    out.extend(count.to_le_bytes());
    out.extend((directory.len() as u32).to_le_bytes());
    out.extend(offset.to_le_bytes());
    out.extend([0, 0]);
    Ok(out)
}
