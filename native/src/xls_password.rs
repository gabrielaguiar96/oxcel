//! Excel encrypts an .xls if its workbook is protected, with a password that it tries by itself on each
//! file: nobody is asked for one. Only that password is known here. MS-XLS 2.2.10, MS-OFFCRYPTO 2.3.5
//! to 2.3.7
use crate::xls_cfb::{u16_at, u32_at};
use std::collections::BTreeSet;

const PASSWORD: &[u8; 15] = b"VelvetSweatshop";
/// the two numbers that the oldest way makes from it
const XOR_KEY: u16 = 0xb359;
const XOR_CHECK: u16 = 0x9a0a;

const BOF: u16 = 0x0809;
const FILE_PASS: u16 = 0x002f;
/// The end of something that is empty in every file. It takes the place of what says that there is a
/// password, because nothing may move
const NOTHING: u16 = 0x00e2;
/// each part of the stream has a key of its own
const BLOCK: usize = 1024;

/// The stream without its password
pub struct Open {
    pub stream: Vec<u8>,
    /// what opens the other streams
    pub key: Option<Key>,
}

pub enum Key {
    /// 40 bits: since Excel 97
    Old([u8; 5]),
    /// Up to 128 bits, since Excel 2002: what the parts of the key come from, its size in bytes, and if
    /// the properties are not where they always are
    New([u8; 20], usize, bool),
}

impl Key {
    fn block(&self, number: u32) -> Rc4 {
        match self {
            Key::Old(start) => Rc4::new(&md5(&[&start[..], &number.to_le_bytes()].concat())),
            Key::New(start, size, _) => {
                let mut key = [0; 16];
                key[..*size].copy_from_slice(&sha1(&[&start[..], &number.to_le_bytes()].concat())[..*size]);
                // the shortest one has zeros after it, and the others end there
                Rc4::new(if *size == 5 { &key } else { &key[..*size] })
            }
        }
    }

    /// A stream of the properties. With the newer way, they and some more are together in one with
    /// this name
    pub fn properties(&self, all: &[u8], name: &str) -> Option<Vec<u8>> {
        let (at, size) = (u32_at(all, 0)? as usize, u32_at(all, 4)? as usize);
        let mut list = all.get(at..)?.get(..size)?.to_vec();
        self.block(0).run(&mut list);
        let mut at = 4;
        for _ in 0..u32_at(&list, 0)? {
            let (from, size, block) = (u32_at(&list, at)? as usize, u32_at(&list, at + 4)? as usize, u16_at(&list, at + 8)?);
            let end = at + 16 + usize::from(*list.get(at + 10)?) * 2;
            let own = list.get(at + 16..end)?.chunks_exact(2).map(|b| u16::from_le_bytes([b[0], b[1]]));
            if own.eq(name.encode_utf16()) {
                let mut data = all.get(from..)?.get(..size)?.to_vec();
                self.block(block.into()).run(&mut data);
                return data.starts_with(&[0xfe, 0xff]).then_some(data);
            }
            at = end + 2;
        }
        None
    }
}

/// What the start of a workbook says about its password. Nothing if there is none
fn file_pass(stream: &[u8]) -> Option<usize> {
    if u16_at(stream, 0)? != BOF {
        return None;
    }
    let mut at = 0;
    // it is the second, or the third if the file asks to open it only to read
    for _ in 0..4 {
        if u16_at(stream, at)? == FILE_PASS {
            return Some(at);
        }
        at += 4 + usize::from(u16_at(stream, at + 2)?);
    }
    None
}

/// Nothing if the workbook has no password, or another one
pub fn open(stream: &[u8]) -> Option<Open> {
    let at = file_pass(stream)?;
    let about = stream.get(at + 4..)?.get(..usize::from(u16_at(stream, at + 2)?))?;
    let (kind, major) = (u16_at(about, 0)?, u16_at(about, 2)?);
    let key = match about.len() {
        // Excel 5.0 and 95 say nothing but the two numbers
        4 if is_xor(kind, major) => None,
        6 if kind == 0 && is_xor(major, u16_at(about, 4)?) => None,
        _ if kind != 1 => return None,
        _ if major == 1 => Some(old_key(about.get(6..54)?)?),
        _ => Some(new_key(about.get(6..)?)?),
    };
    let mut stream = stream.to_vec();
    each_record(&mut stream, Cipher::new(key.as_ref()));
    stream[at..at + 2].copy_from_slice(&NOTHING.to_le_bytes());
    Some(Open { stream, key })
}

fn is_xor(key: u16, check: u16) -> bool {
    key == XOR_KEY && check == XOR_CHECK
}

fn wide() -> Vec<u8> {
    PASSWORD.iter().flat_map(|c| [*c, 0]).collect()
}

/// the salt, and then something with its hash, to know if it is the password
fn old_key(about: &[u8]) -> Option<Key> {
    let one = [&md5(&wide())[..5], &about[..16]].concat();
    let key = Key::Old(md5(&one.repeat(16))[..5].try_into().ok()?);
    let mut check = about[16..48].to_vec();
    key.block(0).run(&mut check);
    (md5(&check[..16])[..] == check[16..]).then_some(key)
}

fn new_key(about: &[u8]) -> Option<Key> {
    let head = about.get(8..)?.get(..u32_at(about, 4)? as usize)?;
    let bits = match u32_at(head, 16)? {
        0 => 40,
        bits => bits as usize,
    };
    if bits % 8 != 0 || !(40..=128).contains(&bits) {
        return None;
    }
    let about = about.get(8 + head.len()..)?.get(..60)?;
    if u32_at(about, 0)? != 16 || u32_at(about, 36)? != 20 {
        return None;
    }
    let key = Key::New(sha1(&[&about[4..20], &wide()].concat()), bits / 8, u32_at(head, 0)? & 8 == 0);
    let mut check = [&about[20..36], &about[40..60]].concat();
    key.block(0).run(&mut check);
    (sha1(&check[..16])[..] == check[16..]).then_some(key)
}

/// Goes through the stream once. The kinds and the sizes of the records are there to read
fn each_record(stream: &mut [u8], mut cipher: Cipher) {
    let mut sheets = BTreeSet::new();
    let mut at = 0;
    while let (Some(kind), Some(size)) = (u16_at(stream, at), u16_at(stream, at + 2)) {
        let size = usize::from(size);
        let mut end = (at + 4 + size).min(stream.len());
        // if a size is wrong, the next sheet is still in its place
        if let Some(sheet) = sheets.range(at + 1..end).next() {
            end = *sheet;
        }
        let from = (at + 4).min(end);
        // what is in use, who uses it, and where a sheet is
        let clear = match kind {
            BOF | FILE_PASS | 0x00e1 | 0x0138 | 0x0194..=0x0196 => end,
            0x0085 => (from + 4).min(end),
            _ => from,
        };
        if let (0x0085, Some(sheet)) = (kind, u32_at(stream, from)) {
            let sheet = sheet as usize;
            if u16_at(stream, sheet) == Some(BOF) && matches!(u16_at(stream, sheet + 2), Some(4..=16)) {
                sheets.insert(sheet);
            }
        }
        cipher.run(&mut stream[clear..end], clear, size);
        at = end;
    }
}

enum Cipher<'k> {
    Xor([u8; 16]),
    Rc4 { key: &'k Key, block: Option<usize>, at: usize, now: Rc4 },
}

impl<'k> Cipher<'k> {
    fn new(key: Option<&'k Key>) -> Self {
        let Some(key) = key else {
            let mut list = [0; 16];
            // one more than the password has
            for (i, c) in PASSWORD.iter().chain(&[0xbb]).enumerate() {
                list[i] = (c ^ XOR_KEY.to_le_bytes()[i & 1]).rotate_left(2);
            }
            return Cipher::Xor(list);
        };
        Cipher::Rc4 { key, block: None, at: 0, now: Rc4::new(&[0]) }
    }

    /// `at` is where they are in the stream, and `size` what their record says
    fn run(&mut self, mut bytes: &mut [u8], mut at: usize, size: usize) {
        match self {
            Cipher::Xor(list) => {
                for (i, byte) in bytes.iter_mut().enumerate() {
                    *byte = byte.rotate_left(3) ^ list[(at + i + size) & 15];
                }
            }
            Cipher::Rc4 { key, block, at: done, now } => {
                while !bytes.is_empty() {
                    if *block != Some(at / BLOCK) {
                        *block = Some(at / BLOCK);
                        *done = at / BLOCK * BLOCK;
                        *now = key.block((at / BLOCK) as u32);
                    }
                    // what is there to read uses up its part of the key too
                    (*done..at).for_each(|_| _ = now.next());
                    let (part, rest) = bytes.split_at_mut((BLOCK - at % BLOCK).min(bytes.len()));
                    now.run(part);
                    at += part.len();
                    *done = at;
                    bytes = rest;
                }
            }
        }
    }
}

struct Rc4 {
    state: [u8; 256],
    i: u8,
    j: u8,
}

impl Rc4 {
    fn new(key: &[u8]) -> Self {
        let mut state = std::array::from_fn(|i| i as u8);
        let mut j = 0u8;
        for i in 0..256 {
            j = j.wrapping_add(state[i]).wrapping_add(key[i % key.len()]);
            state.swap(i, j.into());
        }
        Rc4 { state, i: 0, j: 0 }
    }

    #[inline]
    fn next(&mut self) -> u8 {
        self.i = self.i.wrapping_add(1);
        let one = self.state[usize::from(self.i)];
        self.j = self.j.wrapping_add(one);
        let other = self.state[usize::from(self.j)];
        self.state[usize::from(self.i)] = other;
        self.state[usize::from(self.j)] = one;
        self.state[usize::from(one.wrapping_add(other))]
    }

    fn run(&mut self, bytes: &mut [u8]) {
        bytes.iter_mut().for_each(|byte| *byte ^= self.next());
    }
}

/// The bytes, a one, and zeros up to eight bytes before the end of a block
fn padded(bytes: &[u8], size: [u8; 8]) -> Vec<u8> {
    let mut all = bytes.to_vec();
    all.push(0x80);
    all.resize((all.len() + 8).next_multiple_of(64) - 8, 0);
    all.extend(size);
    all
}

/// RFC 1321
fn md5(bytes: &[u8]) -> [u8; 16] {
    const TURNS: [[u32; 4]; 4] = [[7, 12, 17, 22], [5, 9, 14, 20], [4, 11, 16, 23], [6, 10, 15, 21]];
    let sines: [u32; 64] = std::array::from_fn(|i| (((i + 1) as f64).sin().abs() * 4_294_967_296.0) as u32);
    let mut hash = [0x6745_2301u32, 0xefcd_ab89, 0x98ba_dcfe, 0x1032_5476];
    for block in padded(bytes, (bytes.len() as u64 * 8).to_le_bytes()).chunks_exact(64) {
        let word = |i: usize| u32_at(block, i * 4).unwrap_or(0);
        let [mut a, mut b, mut c, mut d] = hash;
        for i in 0..64 {
            let (mixed, place) = match i / 16 {
                0 => (b & c | !b & d, i),
                1 => (d & b | !d & c, i * 5 + 1),
                2 => (b ^ c ^ d, i * 3 + 5),
                _ => (c ^ (b | !d), i * 7),
            };
            let sum = a.wrapping_add(mixed).wrapping_add(sines[i]).wrapping_add(word(place % 16));
            (a, d, c) = (d, c, b);
            b = b.wrapping_add(sum.rotate_left(TURNS[i / 16][i % 4]));
        }
        for (old, new) in hash.iter_mut().zip([a, b, c, d]) {
            *old = old.wrapping_add(new);
        }
    }
    let mut out = [0; 16];
    out.chunks_exact_mut(4).zip(hash).for_each(|(part, word)| part.copy_from_slice(&word.to_le_bytes()));
    out
}

/// RFC 3174
fn sha1(bytes: &[u8]) -> [u8; 20] {
    let mut hash = [0x6745_2301u32, 0xefcd_ab89, 0x98ba_dcfe, 0x1032_5476, 0xc3d2_e1f0];
    for block in padded(bytes, (bytes.len() as u64 * 8).to_be_bytes()).chunks_exact(64) {
        let mut words = [0u32; 80];
        for i in 0..80 {
            words[i] = match i {
                0..=15 => u32_at(block, i * 4).unwrap_or(0).swap_bytes(),
                _ => (words[i - 3] ^ words[i - 8] ^ words[i - 14] ^ words[i - 16]).rotate_left(1),
            };
        }
        let [mut a, mut b, mut c, mut d, mut e] = hash;
        for (i, word) in words.iter().enumerate() {
            let (mixed, more) = match i / 20 {
                0 => (b & c | !b & d, 0x5a82_7999),
                1 => (b ^ c ^ d, 0x6ed9_eba1),
                2 => (b & c | b & d | c & d, 0x8f1b_bcdc),
                _ => (b ^ c ^ d, 0xca62_c1d6u32),
            };
            let sum = a.rotate_left(5).wrapping_add(mixed).wrapping_add(e).wrapping_add(more).wrapping_add(*word);
            (e, d, c, b, a) = (d, c, b.rotate_left(30), a, sum);
        }
        for (old, new) in hash.iter_mut().zip([a, b, c, d, e]) {
            *old = old.wrapping_add(new);
        }
    }
    let mut out = [0; 20];
    out.chunks_exact_mut(4).zip(hash).for_each(|(part, word)| part.copy_from_slice(&word.to_be_bytes()));
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn hex(bytes: &[u8]) -> String {
        bytes.iter().map(|b| format!("{b:02x}")).collect()
    }

    #[test]
    fn the_hashes_are_those_of_the_standards() {
        assert_eq!(hex(&md5(b"")), "d41d8cd98f00b204e9800998ecf8427e");
        assert_eq!(hex(&md5(b"abcdefghijklmnopqrstuvwxyz")), "c3fcd3d76192e4007dfb496cca67e13b");
        assert_eq!(hex(&md5(&b"1234567890".repeat(8))), "57edf4a22be3c955ac49da2e2107b67a");
        assert_eq!(hex(&sha1(b"abc")), "a9993e364706816aba3e25717850c26c9cd0d89d");
        let long = b"abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq";
        assert_eq!(hex(&sha1(long)), "84983e441c3bd26ebaae4aa1f95129e5e54670f1");
    }
}
