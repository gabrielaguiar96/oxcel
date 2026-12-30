//! Reads a sheet or the shared strings of a zip while the bytes come. lib/engine/js-stream.js does
//! the same in JavaScript.
use crate::kinds::*;
use crate::read::{ends_name, prefix_of, read_rows, read_strings, Limits, Sheet, Strings};
use flate2::{Decompress, FlushDecompress, Status};
use memchr::{memchr, memmem, memrchr};
use std::panic::{catch_unwind, AssertUnwindSafe};

/// how much XML one block may have, if a single row does not have more
const FULL: usize = 1 << 22;

/// How somebody reads
#[derive(Clone, Copy)]
pub struct Way {
    /// for the cells
    pub limits: Limits,
    /// as `FULL`
    pub full: usize,
    /// if somebody asks for the crc of what was read
    pub has_sum: bool,
}

const USUAL: Way = Way {
    limits: LIMITS,
    full: FULL,
    has_sum: false,
};

/// XML that may wait for the end of a row or string. A longer one goes to the parser of ExcelJS
const MOST: usize = 1 << 25;

#[derive(Default)]
pub struct Block {
    pub used: usize,
    pub is_end: bool,
    pub before: Vec<u8>,
    pub sheet: Option<Sheet>,
    pub strings: Option<Strings>,
    pub after: Vec<u8>,
}

#[derive(PartialEq)]
enum Place {
    /// before the first row or string
    Head,
    Items,
    /// after them, or in a file that this does not know: all is for the parser of ExcelJS
    Text,
    /// nobody wants the blocks
    Nowhere,
}

pub struct Reader {
    is_sheet: bool,
    /// None if the file is not compressed
    inflate: Option<Decompress>,
    place: Place,
    /// XML that waits for more
    xml: Vec<u8>,
    /// there is no end of an item before this place in `xml`
    seen: usize,
    last_row: u32,
    way: Way,
    sum: crc32fast::Hasher,
    size: usize,
    /// if all the rows or strings came as such, up to their end
    is_whole: bool,
}

const LIMITS: Limits = Limits {
    max_rows: 0,
    max_cols: 0,
    max_total: 0,
    filled: None,
    max_file: 0,
    is_stream: true,
    after: 0,
};

impl Reader {
    pub fn new(is_sheet: bool, is_stored: bool) -> Self {
        Reader::with(is_sheet, is_stored, USUAL)
    }

    pub fn with(is_sheet: bool, is_stored: bool, way: Way) -> Self {
        Reader {
            is_sheet,
            inflate: (!is_stored).then(|| Decompress::new(false)),
            place: Place::Head,
            xml: vec![],
            seen: 0,
            last_row: 0,
            way,
            sum: crc32fast::Hasher::new(),
            size: 0,
            is_whole: false,
        }
    }

    /// The crc and the size of all that was unpacked
    #[allow(dead_code)] // only for oxcel-rows
    pub fn sum(self) -> (u32, usize) {
        (self.sum.finalize(), self.size)
    }

    /// The size of what was unpacked until now
    #[allow(dead_code)] // only for oxcel-rows
    pub fn size(&self) -> usize {
        self.size
    }

    #[allow(dead_code)] // only for oxcel-rows
    pub fn is_whole(&self) -> bool {
        self.is_whole
    }

    pub fn stop(&mut self) {
        self.place = Place::Nowhere;
    }

    /// `input` without bytes says that there are no more
    pub fn read(&mut self, input: &[u8]) -> Result<Block> {
        let mut block = Block::default();
        let before = self.xml.len();
        self.unpack(input, &mut block)?;
        self.size += self.xml.len() - before;
        if self.way.has_sum {
            self.sum.update(&self.xml[before..]);
        }
        if self.place == Place::Nowhere {
            self.xml.clear();
        }
        if self.place == Place::Head {
            self.head(&mut block);
        }
        if self.place == Place::Items {
            self.items(&mut block);
        }
        if self.xml.len() > MOST {
            self.place = Place::Text;
        }
        if self.place == Place::Text || block.is_end {
            block.after.append(&mut self.xml);
        }
        Ok(block)
    }

    fn unpack(&mut self, input: &[u8], block: &mut Block) -> Result<()> {
        let Some(inflate) = &mut self.inflate else {
            self.xml.extend_from_slice(input);
            block.used = input.len();
            block.is_end = input.is_empty();
            return Ok(());
        };
        let start = inflate.total_in();
        let full = self.xml.len() + self.way.full;
        self.xml.reserve((input.len() * 8).min(self.way.full));
        loop {
            let used = (inflate.total_in() - start) as usize;
            let made = inflate.total_out();
            let status = inflate.decompress_vec(&input[used..], &mut self.xml, FlushDecompress::None);
            block.used = (inflate.total_in() - start) as usize;
            match status {
                Err(_) => return Err(Fail::Error("invalid compressed data".into())),
                Ok(Status::StreamEnd) => {
                    block.is_end = true;
                    return Ok(());
                }
                Ok(_) => {}
            }
            if self.xml.len() == self.xml.capacity() {
                if self.xml.len() >= full {
                    return Ok(());
                }
                self.xml.reserve((1 << 18).min(self.way.full));
            } else if block.used == input.len() {
                if input.is_empty() {
                    return Err(Fail::Error("unexpected end of file".into()));
                }
                return Ok(());
            } else if block.used == used && inflate.total_out() == made {
                return Err(Fail::Error("invalid compressed data".into()));
            }
        }
    }

    /// looks for the first row or string
    fn head(&mut self, block: &mut Block) {
        let xml = &self.xml;
        let is_known = |xml: &[u8]| memmem::find(xml, b"<!").is_none();
        let (tag, name): (&[u8], usize) = if self.is_sheet { (b"<sheetData", 10) } else { (b"<si", 3) };
        let found =
            memmem::find_iter(xml, tag).find(|at| xml.get(at + name).is_none_or(|byte| ends_name(*byte)));
        let start = xml.starts_with(b"<") || xml.starts_with(b"\xef\xbb\xbf<");
        if !start && xml.len() > 3 {
            self.place = Place::Text;
            return;
        }
        let Some(at) = found else {
            // a tag may be cut
            let to = memrchr(b'<', xml).unwrap_or(0);
            let prefixed: &[u8] = if self.is_sheet { b":sheetData" } else { b":si" };
            // the start of a comment may be there and its end not yet
            if !is_known(xml) || prefix_of(xml, prefixed).is_some() {
                self.place = Place::Text;
            } else if to > 0 {
                block.before = self.xml.drain(..to).collect();
                // from now on the start is good
            }
            return;
        };
        if !is_known(&xml[..at]) {
            self.place = Place::Text;
            return;
        }
        let end = if self.is_sheet {
            let Some(end) = memchr(b'>', &xml[at..]) else {
                return;
            };
            // <sheetData/> or something else that is not for us
            if xml[at + name..at + end].iter().any(|byte| !byte.is_ascii_whitespace()) {
                self.place = Place::Text;
                return;
            }
            at + end + 1
        } else {
            at
        };
        block.before = self.xml.drain(..end).collect();
        self.place = Place::Items;
        self.seen = 0;
    }

    /// takes all the rows or strings that are complete
    fn items(&mut self, block: &mut Block) {
        let (item, end): (&[u8], &[u8]) = if self.is_sheet {
            (b"</row>", b"</sheetData>")
        } else {
            (b"</si>", b"</sst>")
        };
        // these may be cut at the end of the last block
        let from = self.seen.saturating_sub(end.len());
        let is_last = memmem::find(&self.xml[from..], end).map(|at| from + at);
        let to = match is_last {
            Some(at) => at,
            None => match memmem::rfind(&self.xml[from..], item) {
                Some(at) => from + at + item.len(),
                None => {
                    self.seen = self.xml.len();
                    return;
                }
            },
        };
        let mut parse = || {
            if self.is_sheet {
                let limits = Limits {
                    after: self.last_row,
                    ..self.way.limits
                };
                return read_rows(&self.xml[..to], limits).map(|sheet| block.sheet = Some(sheet));
            }
            // what is around the strings of this block must be white space
            read_strings(&self.xml[..to])
                .and_then(|strings| {
                    if strings.head.trim().is_empty() && strings.tail.trim().is_empty() {
                        Ok(strings)
                    } else {
                        refuse("text between the strings")
                    }
                })
                .map(|strings| block.strings = Some(strings))
        };
        // ExcelJS may do what this could not, and that goes for a panic too
        if !matches!(catch_unwind(AssertUnwindSafe(&mut parse)), Ok(Ok(()))) {
            self.place = Place::Text;
            return;
        }
        if let Some(row) = block.sheet.as_ref().and_then(|sheet| sheet.rows.last()) {
            self.last_row = *row;
        }
        self.xml.drain(..to);
        self.seen = self.xml.len();
        if is_last.is_some() {
            self.place = Place::Text;
            self.is_whole = true;
        }
    }
}
