//! Compresses the XML of a sheet while it is made. A normal compressor searches for bytes that
//! were there before. Here it is known where they are: a cell looks like the one above it, and
//! like the last one of the same kind in its row. So this looks only there, which is about 5 times
//! as fast as the search and gives a file of about the same size.
use crate::deflate::Deflate;
use crate::zip::Piece;
use std::cell::RefCell;

/// how far back a match may be
const FAR: usize = 32768;
/// what stays in memory of the XML that is packed
const KEEP: usize = 40_000;
const FULL: usize = KEEP + (1 << 18);

/// Where the parts of a cell are in the XML: `<c r="A` `12` `" t="s"><v>` `345` `</v></c>`
pub struct Mark {
    pub col: u32,
    /// the row number
    pub number: usize,
    /// what comes after the row number
    pub more: usize,
    /// the value, or the end of the cell if it has none
    pub value: usize,
    /// what comes after the value. 0 if the cell is not like this: nothing is known about it then
    pub end: usize,
    pub is_text: bool,
}

/// Places in the XML, counted from its start. 0 is no place
#[derive(Clone, Default)]
struct Column {
    number: usize,
    end: usize,
}

/// The memory of a packer. For a small sheet, to get it and to clear it takes longer than all the rest, so each thread
/// keeps one for the next sheet
#[derive(Default)]
struct Room {
    xml: Vec<u8>,
    tokens: Vec<u32>,
    one: Vec<usize>,
    two: Vec<usize>,
    seen: Vec<usize>,
    starts: Vec<usize>,
    /// What is in the tables up to here is of the sheets before
    old: usize,
}

thread_local! {
    static ROOM: RefCell<Option<Room>> = const { RefCell::new(None) };
}

/// Puts a place in a table and gives the one that was there, or 0
#[inline(always)]
fn swap(table: &mut [usize], slot: usize, place: usize, old: usize) -> usize {
    std::mem::replace(&mut table[slot], old + place).saturating_sub(old)
}

pub struct Packer {
    /// The end of the XML. The caller adds to it
    pub xml: Vec<u8>,
    /// how much is gone from the start of `xml`
    base: usize,
    /// all before this is packed. A place in the whole XML, as all the others
    at: usize,
    crc: crc32fast::Hasher,
    deflate: Deflate,
    row: usize,
    columns: Vec<Column>,
    /// By the last character of a value and the column of the next cell: where that character is.
    /// The match goes on up to the name of that column. The tables add `old` to each place
    one: Vec<usize>,
    /// by the two last characters
    two: Vec<usize>,
    /// how much of these two there is for so many columns
    sizes: [usize; 2],
    /// by the first bytes: where they were
    seen: Vec<usize>,
    /// by the first characters: where the last string that starts so is
    starts: Vec<usize>,
    old: usize,
    /// where the last two strings end
    ends: [usize; 2],
}

/// how many bytes are the same from `a` and from `b` on (a < b), 258 at most
#[inline(always)]
fn common(bytes: &[u8], a: usize, b: usize) -> usize {
    let max = 258.min(bytes.len() - b);
    let (x, y) = (&bytes[a..a + max], &bytes[b..b + max]);
    let mut n = 0;
    for (x, y) in x.chunks_exact(8).zip(y.chunks_exact(8)) {
        let different = u64::from_le_bytes(x.try_into().unwrap()) ^ u64::from_le_bytes(y.try_into().unwrap());
        if different != 0 {
            return n + (different.trailing_zeros() / 8) as usize;
        }
        n += 8;
    }
    while n < max && x[n] == y[n] {
        n += 1;
    }
    n
}

impl Packer {
    pub fn new(expected: usize, columns: usize) -> Self {
        let room = ROOM.take().unwrap_or_default();
        let (mut xml, mut one, mut two, mut seen, mut starts) = (room.xml, room.one, room.two, room.seen, room.starts);
        xml.clear();
        xml.reserve(FULL + (1 << 16));
        let sizes = [
            (columns * 16).next_power_of_two().clamp(1 << 8, 1 << 15),
            (columns * 256).next_power_of_two().clamp(1 << 12, 1 << 15),
        ];
        one.resize(one.len().max(sizes[0]), 0);
        two.resize(two.len().max(sizes[1]), 0);
        seen.resize(1 << 12, 0);
        starts.resize(1 << 12, 0);
        Packer {
            xml,
            base: 0,
            at: 0,
            crc: crc32fast::Hasher::new(),
            deflate: Deflate::new(expected, room.tokens),
            row: 0,
            columns: vec![Column::default(); columns + 1],
            one,
            two,
            sizes,
            seen,
            starts,
            old: room.old,
            ends: [0; 2],
        }
    }

    #[inline(always)]
    fn byte(&self, place: usize) -> u8 {
        self.xml[place - self.base]
    }

    /// the 8 bytes at `i` of `xml`, with 0 for what is after its end
    #[inline(always)]
    fn eight(&self, i: usize) -> u64 {
        match self.xml.get(i..i + 8) {
            Some(bytes) => u64::from_le_bytes(bytes.try_into().unwrap()),
            None => (0..8).fold(0, |n, k| {
                n | (*self.xml.get(i + k).unwrap_or(&0) as u64) << (k * 8)
            }),
        }
    }

    /// how long the match from `from` to here is, or 0 if there is none
    #[inline(always)]
    fn length(&self, from: usize) -> usize {
        // place 0 is never a match, also when the XML starts there
        if from == 0 || from < self.base || from >= self.at || self.at - from > FAR {
            return 0;
        }
        common(&self.xml, from - self.base, self.at - self.base)
    }

    #[inline(always)]
    fn literal(&mut self) {
        self.deflate.literal(self.byte(self.at));
        self.at += 1;
    }

    #[inline(always)]
    fn matched(&mut self, length: usize, from: usize) {
        self.deflate.matched(length, self.at - from);
        self.at += length;
    }

    /// Packs up to `stop`, or a bit more, and knows nothing about it
    fn search(&mut self, stop: usize, least: usize) {
        while self.at < stop {
            let i = self.at - self.base;
            let Some(four) = self.xml.get(i..i + 4) else {
                self.literal();
                continue;
            };
            let four = u32::from_le_bytes(four.try_into().unwrap());
            let slot = (four.wrapping_mul(0x9E37_79B1) >> 20) as usize;
            let from = swap(&mut self.seen, slot, self.at, self.old);
            let length = self.length(from);
            if length >= least {
                self.matched(length, from);
            } else {
                self.literal();
            }
            self.deflate.check();
        }
    }

    /// Packs up to `stop`, or a bit more. It should be the same as what is at `from`
    #[inline(always)]
    fn follow(&mut self, stop: usize, mut from: usize) {
        while self.at < stop {
            let length = self.length(from);
            if length >= 4 {
                self.matched(length, from);
                from += length;
            } else if from == 0 || stop - self.at > 24 {
                return self.search(stop, 4);
            } else {
                self.literal();
                from += 1;
            }
        }
    }

    /// Packs all that is in `xml`
    pub fn text(&mut self) {
        self.search(self.base + self.xml.len(), 4);
    }

    /// Packs a row that starts at `start` in `xml` and goes to its end. What comes after the last
    /// cell waits for the next row, as it is one match with the start of that
    pub fn row(&mut self, start: usize, marks: &[Mark]) {
        let base = self.base;
        let start = base + start;
        let stop = base + self.xml.len();
        let first = marks.first().map_or(stop, |mark| base + mark.number);
        // `at` may be before the start, in `</row>`
        let above = if self.row > 0 {
            self.row + self.at - start
        } else {
            0
        };
        self.follow(first, above);
        self.row = start;

        // The last cells of this row, by what comes after the row number, and by this and the first
        // two digits: where the row number is
        let mut kinds = [0; 16];
        let mut alike = [0; 32];
        // `<row r="` is as long as this
        let mut left = start + 8;
        let mut left_end = 0;
        for (i, mark) in marks.iter().enumerate() {
            let next = marks.get(i + 1).map_or(stop, |mark| base + mark.number);
            if mark.end == 0 {
                self.search(next, 4);
                left_end = 0;
                continue;
            }
            let (number, more) = (base + mark.number, base + mark.more);
            let (value, end) = (base + mark.value, base + mark.end);
            let column = self.columns[mark.col as usize].clone();

            let kind = (self.eight(mark.more).wrapping_mul(0x9E37_79B9_7F4A_7C15) >> 60) as usize;
            let digit = |place: usize| (*self.xml.get(place).unwrap_or(&0)) as usize;
            let near = (digit(mark.value) * 5 ^ digit(mark.value + 1) * 3 ^ (end - value) ^ kind * 11) & 31;

            // the row number and all up to the value
            if self.at < value {
                let mut from = if alike[near] > 0 { alike[near] } else { kinds[kind] };
                if from > 0 && self.at >= number {
                    from += self.at - number;
                    let length = self.length(from);
                    if length >= 4 && self.at + length >= value {
                        self.matched(length, from);
                    }
                }
                // or the number from the cell on the left, and the rest from the one above
                if self.at < more {
                    self.follow(more, (left + self.at).saturating_sub(number));
                }
                if self.at < value {
                    let from = if column.number > 0 {
                        column.number + self.at - number
                    } else {
                        0
                    };
                    self.follow(value, from);
                }
            }
            kinds[kind] = number;
            alike[near] = number;
            left = number;

            if end > value {
                let next_col = marks.get(i + 1).map_or(0, |mark| mark.col as usize);
                if mark.is_text {
                    let same = self.same_start(value);
                    self.text_value(value, end, same, left_end);
                } else {
                    self.value(value, end, left_end, next_col);
                }
                left_end = end;
            } else {
                left_end = 0;
            }
            // The end of this cell and the start of the next one. If only the name of the column is
            // missing, a match for it would cut the one that comes after it
            if next - self.at.min(next) <= 2 {
                while self.at < next {
                    self.literal();
                }
            } else if i + 1 < marks.len() {
                let from = if column.end > 0 {
                    column.end + self.at - end
                } else {
                    0
                };
                self.follow(next, from);
            }
            self.columns[mark.col as usize] = Column { number, end };
        }
        self.deflate.check();
        if self.xml.len() > FULL {
            self.forget();
        }
    }

    /// how many of the last characters of the value are the same as before `other`, a place
    #[inline(always)]
    fn same_end(&self, end: usize, other: usize) -> usize {
        if other <= self.base || other >= end || end - other > FAR {
            return 0;
        }
        let most = (end - self.at).min(other - self.base);
        let mut n = 0;
        if other - self.base >= 8 {
            let different = self.eight(end - 8 - self.base) ^ self.eight(other - 8 - self.base);
            n = most.min(different.leading_zeros() as usize / 8);
            if n < 8 {
                return n;
            }
        }
        while n < most && self.byte(end - 1 - n) == self.byte(other - 1 - n) {
            n += 1;
        }
        n
    }

    /// Packs a value. A match goes on after it, up to the name of the next column
    #[inline(always)]
    fn value(&mut self, value: usize, end: usize, left_end: usize, next_col: usize) {
        let last = self.byte(end - 1) as usize;
        let one = (last ^ next_col * 16) & (self.sizes[0] - 1);
        // before a value of one character is a `>`
        let two = (last * 16 ^ self.byte(end - 2) as usize ^ next_col * 256) & (self.sizes[1] - 1);
        let same_one = swap(&mut self.one, one, end, self.old);
        let same_two = swap(&mut self.two, two, end, self.old);
        if self.at >= end {
            return;
        }
        // digits as in 1/3 or in a time may be there again, but not at the same place.
        // A digit takes less than 4 bits, so a short match is no gain
        if end - value > 9 {
            self.search(end - 1, 7);
            if self.at >= end {
                return;
            }
        }
        // the cell on the left often ends in the same way, as in 1.50 and 2.50
        let (mut n, mut from) = (self.same_end(end, left_end), left_end);
        for other in [same_two, same_one] {
            if n < 2 {
                let same = self.same_end(end, other);
                if same > n {
                    (n, from) = (same, other);
                }
            }
        }
        while self.at < end - n {
            self.literal();
        }
        if n > 0 {
            let length = self.length(from - n);
            if length >= 4 {
                self.matched(length, from - n);
            }
        }
    }

    /// Where the last text is that starts like the one at `start`, or 0
    #[inline(always)]
    fn same_start(&mut self, start: usize) -> usize {
        let at = start - self.base;
        let hash = (self.eight(at) << 16).wrapping_mul(0x9E37_79B9_7F4A_7C15);
        swap(&mut self.starts, (hash >> 52) as usize, start, self.old)
    }

    /// Packs a text. `same` is where one starts like it, and `other` is the end of the one before
    #[inline(always)]
    fn text_value(&mut self, start: usize, end: usize, same: usize, other: usize) {
        if self.at < end && same > 0 {
            let from = same + self.at - start;
            let length = self.length(from);
            if length >= 4 {
                self.matched(length, from);
            }
        }
        if self.at < end {
            // the text before this one often ends in the same way
            let n = self.same_end(end, other);
            if end - n - self.at > 3 {
                self.search(end - n, 4);
            }
            while self.at < end - n {
                self.literal();
            }
            if self.at < end {
                let from = other + self.at - end;
                let length = self.length(from);
                if length >= 4 {
                    self.matched(length, from);
                }
            }
        }
    }

    /// Packs shared strings. Each one is from `start` to `end` in `xml`. What comes after the last
    /// one waits for more
    pub fn strings(&mut self, places: &[(usize, usize)]) {
        let base = self.base;
        for (start, end) in places {
            let (start, end) = (base + start, base + end);
            let same = self.same_start(start);
            let [before, left_end] = self.ends;
            self.ends = [left_end, end];
            if self.at < start {
                let from = if before > 0 {
                    before + self.at - left_end
                } else {
                    0
                };
                self.follow(start, from);
            }
            self.text_value(start, end, same, left_end);
            self.deflate.check();
        }
        if self.xml.len() > FULL {
            self.forget();
        }
    }

    /// drops what is too far back for a match
    fn forget(&mut self) {
        let n = self.xml.len() - KEEP;
        // rich texts are not in the places that `strings` gets, and there may be nothing else
        self.search(self.base + n, 4);
        self.crc.update(&self.xml[..n]);
        self.xml.drain(..n);
        self.base += n;
    }

    /// The caller must pack all before
    pub fn finish(mut self, last: bool) -> Piece {
        self.crc.update(&self.xml);
        let size = self.base + self.xml.len();
        let (data, tokens) = self.deflate.finish(last);
        // a very long row is no reason to keep so much
        if self.xml.capacity() <= FULL * 4 {
            ROOM.set(Some(Room {
                xml: self.xml,
                tokens,
                one: self.one,
                two: self.two,
                seen: self.seen,
                starts: self.starts,
                old: self.old + size,
            }));
        }
        Piece {
            data,
            crc: self.crc,
            size,
        }
    }
}
