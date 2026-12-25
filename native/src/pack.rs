//! Compresses the XML of a sheet while it is made. A normal compressor searches for bytes that
//! were there before. Here it is known where they are: a cell looks like the one above it, and
//! like the last one of the same kind in its row. So this looks only there, which is about 5 times
//! as fast as the search and gives a file of about the same size.
use crate::deflate::Deflate;
use crate::zip::Piece;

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
}

/// Places in the XML, counted from its start. 0 is no place
#[derive(Clone, Default)]
struct Column {
    number: usize,
    end: usize,
    /// by the last character: the last value that ended so
    endings: [usize; 16],
    /// by the two last characters
    values: [usize; 16],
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
    /// by the first bytes: where they were
    seen: Vec<usize>,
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
        Packer {
            xml: Vec::with_capacity(FULL + (1 << 16)),
            base: 0,
            at: 0,
            crc: crc32fast::Hasher::new(),
            deflate: Deflate::new(expected),
            row: 0,
            columns: vec![Column::default(); columns + 1],
            seen: vec![0; 1 << 12],
        }
    }

    #[inline(always)]
    fn byte(&self, place: usize) -> u8 {
        self.xml[place - self.base]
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
    fn search(&mut self, stop: usize) {
        while self.at < stop {
            let i = self.at - self.base;
            let Some(four) = self.xml.get(i..i + 4) else {
                self.literal();
                continue;
            };
            let four = u32::from_le_bytes(four.try_into().unwrap());
            let slot = (four.wrapping_mul(0x9E37_79B1) >> 20) as usize;
            let from = std::mem::replace(&mut self.seen[slot], self.at);
            let length = self.length(from);
            if length >= 4 {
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
                return self.search(stop);
            } else {
                self.literal();
                from += 1;
            }
        }
    }

    /// Packs all that is in `xml`
    pub fn text(&mut self) {
        self.search(self.base + self.xml.len());
    }

    /// Packs a row that starts at `start` in `xml` and goes to its end. What comes after the last
    /// cell waits for the next row, as it is one match with the start of that
    pub fn row(&mut self, start: usize, marks: &[Mark]) {
        let base = self.base;
        let start = base + start;
        let stop = base + self.xml.len();
        let first = marks.first().map_or(stop, |mark| base + mark.number);
        // `at` may be before the start, in `</row>`
        let above = if self.row > 0 { self.row + self.at - start } else { 0 };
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
                self.search(next);
                left_end = 0;
                continue;
            }
            let (number, more) = (base + mark.number, base + mark.more);
            let (value, end) = (base + mark.value, base + mark.end);
            let mut column = std::mem::take(&mut self.columns[mark.col as usize]);

            let eight: [u8; 8] = std::array::from_fn(|i| *self.xml.get(mark.more + i).unwrap_or(&0));
            let kind = (u64::from_le_bytes(eight).wrapping_mul(0x9E37_79B9_7F4A_7C15) >> 60) as usize;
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
                    let from = if column.number > 0 { column.number + self.at - number } else { 0 };
                    self.follow(value, from);
                }
            }
            kinds[kind] = number;
            alike[near] = number;
            left = number;

            if end > value {
                let last = self.byte(end - 1);
                let ending = last as usize & 15;
                let hash = (last as usize + self.byte(end - 2) as usize * 7) & 15;
                self.value(value, end, left_end, column.values[hash], column.endings[ending]);
                column.values[hash] = value;
                column.endings[ending] = end - 1;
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
                let from = if column.end > 0 { column.end + self.at - end } else { 0 };
                self.follow(next, from);
            }
            column.end = end;
            column.number = number;
            self.columns[mark.col as usize] = column;
        }
        self.deflate.check();
        if self.xml.len() > FULL {
            self.forget();
        }
    }

    /// Packs a value. A match goes on after it, up to the name of the next column
    #[inline(always)]
    fn value(&mut self, value: usize, end: usize, left_end: usize, same: usize, ending: usize) {
        if self.at >= end {
            return;
        }
        // the same value in this column
        if self.at == value && end - value >= 2 {
            let length = self.length(same);
            if length > end - value {
                return self.matched(length, same);
            }
        }
        // the same end as the cell on the left, as in 1.50 and 2.50
        if left_end > 0 {
            let mut n = 0;
            while n < end - self.at && self.byte(end - 1 - n) == self.byte(left_end - 1 - n) {
                n += 1;
            }
            if n >= 2 {
                while self.at < end - n {
                    self.literal();
                }
                let from = left_end - n;
                let length = self.length(from);
                if length >= 4 {
                    return self.matched(length, from);
                }
            }
        }
        while self.at < end - 1 {
            self.literal();
        }
        if self.at < end {
            let length = self.length(ending);
            if length >= 4 {
                self.matched(length, ending);
            } else {
                self.literal();
            }
        }
    }

    /// drops what is too far back for a match
    fn forget(&mut self) {
        let n = self.xml.len() - KEEP;
        self.crc.update(&self.xml[..n]);
        self.xml.drain(..n);
        self.base += n;
    }

    /// The caller must pack all before
    pub fn finish(mut self, last: bool) -> Piece {
        self.crc.update(&self.xml);
        Piece {
            data: self.deflate.finish(last),
            crc: self.crc,
            size: self.base + self.xml.len(),
        }
    }
}
