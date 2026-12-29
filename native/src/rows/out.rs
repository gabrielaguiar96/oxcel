//! What the server gets. lib/isolated/protocol.js has the other side of it, and the same numbers
use crate::cell::*;
use crate::limits::Limits;
use crate::package::{Book, List};
use crate::sheet::{Area, Block, Sheet};
use std::io::Write;

const SHEET: u8 = 2;
const ERROR_KIND: u8 = 4;
const END: u8 = 5;
const WARNINGS: u8 = 6;
/// only the first one: who asked has to use the reader in JavaScript
const REFUSED: u8 = 8;
const PLAIN_ROWS: u8 = 9;

/// Before the rows in a frame. The head of it has 5 bytes, and then the number of formulas without a result comes
const ROOM: usize = 32;
const MB: usize = 1 << 20;
const BLOCK: usize = MB;
const BLOCK_ROWS: usize = 1000;
const MAX_ROW: usize = 32 * MB;
const MAX_FRAME: usize = 3 * MAX_ROW;

/// A cell of a merged area without a value
const NULL: u8 = 100;
/// The same, but the cell has a link
const LINK: u8 = 101;

const NO_LIMIT: &str = "The system refused to limit the memory of the process that reads the file. Only that process looks at its memory, every 5 ms";

pub struct Failure {
    pub code: &'static str,
    pub message: String,
}

#[derive(Clone, Copy)]
struct Slot {
    col: u32,
    kind: u8,
    value: f64,
    /// which block has its text
    block: usize,
}

pub struct Out {
    frame: Vec<u8>,
    max_result: f64,
    limits: Limits,
    /// how much all the rows have
    total: f64,
    cells: f64,
    rows: f64,
    /// how much the rows of the frame have, and how many they are
    size: usize,
    count: usize,
    no_result: usize,
    /// Where the dates of the frame are, that it has as numbers: the row in it, and the column. And the same for the
    /// errors, that it has as texts, and for what is not a number
    dates: Vec<u8>,
    others: Vec<u8>,
}

/// How long a text is for JavaScript
fn units(text: &str) -> usize {
    match text.is_ascii() {
        true => text.len(),
        false => text.encode_utf16().count(),
    }
}

/// The server counts the `[` of a frame, and wants no `{`. So one in a text is not written as it is
fn is_special(byte: u8) -> bool {
    byte < b' ' || matches!(byte, b'"' | b'\\' | b'[' | b'{')
}

fn put_text(frame: &mut Vec<u8>, text: &str) {
    frame.push(b'"');
    let bytes = text.as_bytes();
    let mut from = 0;
    if bytes.iter().any(|byte| is_special(*byte)) {
        for (i, byte) in bytes.iter().enumerate() {
            if !is_special(*byte) {
                continue;
            }
            frame.extend_from_slice(&bytes[from..i]);
            from = i + 1;
            match byte {
                b'"' | b'\\' => frame.extend_from_slice(&[b'\\', *byte]),
                b'\n' => frame.extend_from_slice(b"\\n"),
                _ => frame.extend_from_slice(format!("\\u{byte:04x}").as_bytes()),
            }
        }
    }
    frame.extend_from_slice(&bytes[from..]);
    frame.push(b'"');
}

fn put_integer(frame: &mut Vec<u8>, number: i64) {
    frame.extend_from_slice(itoa::Buffer::new().format(number).as_bytes());
}

fn put_number(frame: &mut Vec<u8>, number: f64) {
    if number.fract() == 0.0 && number.abs() < 1e15 && !(number == 0.0 && number.is_sign_negative()) {
        return put_integer(frame, number as i64);
    }
    if number.is_finite() && number != 0.0 {
        return frame.extend_from_slice(ryu_js::Buffer::new().format_finite(number).as_bytes());
    }
    // JSON.parse makes the same number of it
    frame.extend_from_slice(match number {
        n if n == 0.0 => b"-0",
        n if n > 0.0 => b"1e999",
        _ => b"-1e999",
    });
}

/// Adds the place of the cell that comes next to a list
fn put_place(list: &mut Vec<u8>, row: usize, col: u32) {
    put_integer(list, row as i64);
    list.push(b',');
    put_integer(list, i64::from(col));
    list.push(b',');
}

fn text_of<'a>(texts: &'a List, value: f64) -> &'a str {
    texts.get(value as usize).unwrap_or_default()
}

/// Waits until the server takes the bytes, so a slow server never has a lot of rows in memory
fn write(bytes: &[u8]) {
    let mut out = std::io::stdout().lock();
    if out.write_all(bytes).and_then(|()| out.flush()).is_err() {
        crate::system::exit(crate::system::NO_PARENT);
    }
}

pub fn send_text(kind: u8, body: &str) {
    let mut frame = (body.len() as u32).to_le_bytes().to_vec();
    frame.push(kind);
    frame.extend_from_slice(body.as_bytes());
    write(&frame);
}

pub fn refuse(why: &str) {
    let mut body = Vec::new();
    put_text(&mut body, why);
    send_text(REFUSED, &String::from_utf8_lossy(&body));
}

pub fn fail(failure: &Failure) {
    let mut body = b"{\"code\":".to_vec();
    put_text(&mut body, failure.code);
    body.extend_from_slice(b",\"message\":");
    put_text(&mut body, &failure.message);
    body.push(b'}');
    send_text(ERROR_KIND, &String::from_utf8_lossy(&body));
}

pub fn end() {
    send_text(END, "null");
}

fn memory(message: String) -> Failure {
    Failure { code: "OXCEL_MEMORY", message }
}

pub fn over(limits: &Limits, name: &str) -> Failure {
    Failure { code: "OXCEL_LIMIT", message: limits.message(name) }
}

impl Out {
    pub fn new(max_result: f64, limits: Limits) -> Self {
        Out {
            frame: vec![0; ROOM],
            max_result,
            limits,
            total: 0.0,
            cells: 0.0,
            rows: 0.0,
            size: 0,
            count: 0,
            no_result: 0,
            dates: Vec::new(),
            others: Vec::new(),
        }
    }

    /// The warning that there is no limit for the memory
    pub fn no_limit(&mut self) -> Result<(), Failure> {
        // as `sizeOf` counts it
        self.grow(8 + 8 + "feature".len() + "memory".len() + "count".len() + 8 + "message".len() + NO_LIMIT.len())?;
        send_text(WARNINGS, &format!("[{{\"feature\":\"memory\",\"count\":1,\"message\":\"{NO_LIMIT}\"}}]"));
        Ok(())
    }

    fn grow(&mut self, size: usize) -> Result<(), Failure> {
        self.total += size as f64;
        if self.total <= self.max_result {
            return Ok(());
        }
        let megabytes = (self.max_result / MB as f64).floor();
        Err(memory(format!("The rows of the file have more than {megabytes} MB. maxResultMB changes the limit")))
    }

    pub fn sheet(&mut self, id: u32, name: &str, state: &str) -> Result<(), Failure> {
        self.rows = 0.0;
        self.grow(100 + units(name))?;
        let mut body = b"[".to_vec();
        put_integer(&mut body, i64::from(id));
        body.push(b',');
        put_text(&mut body, name);
        body.extend_from_slice(format!(",\"{state}\",\"worksheet\"]").as_bytes());
        send_text(SHEET, &String::from_utf8_lossy(&body));
        Ok(())
    }

    /// `row` has the cells of a row in their order, and none that is empty
    fn row(&mut self, number: u32, row: &[Slot], blocks: &[Block], strings: &List) -> Result<(), Failure> {
        let Some(last) = row.last() else {
            return Ok(());
        };
        let mut own = (last.col as usize + 1) * 8;
        for slot in row {
            own += match slot.kind {
                NULL => continue,
                TEXT => units(text_of(&blocks[slot.block].texts, slot.value)),
                SHARED => units(text_of(strings, slot.value)),
                ERROR => 8 + 5 + units(text_of(&blocks[slot.block].texts, slot.value)),
                _ => 8,
            };
            self.cells += 1.0;
        }
        self.rows += 1.0;
        if self.cells > self.limits.cells {
            return Err(over(&self.limits, "maxCells"));
        }
        if self.rows > self.limits.rows {
            return Err(over(&self.limits, "maxRows"));
        }
        if f64::from(last.col) > self.limits.cols {
            return Err(over(&self.limits, "maxCols"));
        }
        self.grow(own)?;
        if own > MAX_ROW {
            return Err(memory(format!("Row {number} has more than {} MB", MAX_ROW / MB)));
        }
        if self.size + own > BLOCK {
            self.flush()?;
        }
        self.size += own;
        self.count += 1;

        let frame = &mut self.frame;
        frame.push(b',');
        put_integer(frame, i64::from(number));
        // the hole before column A
        frame.extend_from_slice(b",[null");
        let mut next = 1;
        for slot in row {
            for _ in next..slot.col {
                frame.extend_from_slice(b",null");
            }
            next = slot.col + 1;
            frame.push(b',');
            match slot.kind {
                NUMBER if slot.value.is_nan() => {
                    put_place(&mut self.others, self.count - 1, slot.col);
                    frame.extend_from_slice(b"null");
                }
                NUMBER => put_number(frame, slot.value),
                SHARED => put_text(frame, text_of(strings, slot.value)),
                TEXT => put_text(frame, text_of(&blocks[slot.block].texts, slot.value)),
                DATE => {
                    put_place(&mut self.dates, self.count - 1, slot.col);
                    match slot.value.is_nan() {
                        true => frame.extend_from_slice(b"null"),
                        false => put_integer(frame, slot.value as i64),
                    }
                }
                TRUE => frame.extend_from_slice(b"true"),
                FALSE => frame.extend_from_slice(b"false"),
                ERROR => {
                    put_place(&mut self.others, self.count - 1, slot.col);
                    put_text(frame, text_of(&blocks[slot.block].texts, slot.value));
                }
                kind => {
                    self.no_result += usize::from(kind == NO_RESULT);
                    frame.extend_from_slice(b"null");
                }
            }
        }
        frame.push(b']');
        if self.count == BLOCK_ROWS {
            self.flush()?;
        }
        Ok(())
    }

    fn flush(&mut self) -> Result<(), Failure> {
        if self.count == 0 {
            return Ok(());
        }
        for list in [&mut self.dates, &mut self.others] {
            // after the last place there is a comma too
            list.pop();
            self.frame.extend_from_slice(b",[");
            self.frame.append(list);
            self.frame.push(b']');
        }
        self.frame.push(b']');
        let mut first = b"[".to_vec();
        put_integer(&mut first, self.no_result as i64);
        let length = first.len() + self.frame.len() - ROOM;
        if length > MAX_FRAME {
            return Err(memory("A row or a name in the file is too big".into()));
        }
        let mut head = (length as u32).to_le_bytes().to_vec();
        head.push(PLAIN_ROWS);
        head.extend_from_slice(&first);
        let start = ROOM - head.len();
        self.frame[start..ROOM].copy_from_slice(&head);
        write(&self.frame[start..]);
        self.frame.truncate(ROOM);
        self.size = 0;
        self.count = 0;
        self.no_result = 0;
        Ok(())
    }

    /// All the rows of a sheet that have something. A block that the server has is not here any longer: both need
    /// memory at the same time
    pub fn rows(&mut self, sheet: &mut Sheet, book: &Book, repeats: bool) -> Result<(), Failure> {
        let mut blocks = std::mem::take(&mut sheet.blocks);
        let sheet = &*sheet;
        let mut row: Vec<Slot> = Vec::new();
        let mut covers = Covers { merges: &sheet.merges, next: 0, open: Vec::new(), last: 0, repeats };
        let mut kept = 0;
        for at in 0..blocks.len() {
            let block = &blocks[at];
            let (mut start, mut value) = (0, 0);
            for (number, end) in block.rows.iter().zip(&block.ends) {
                while let Some(before) = covers.next_row().filter(|before| before < number) {
                    row.clear();
                    covers.cover(before, &mut row);
                    self.row(before, &row, &blocks, &book.strings)?;
                }
                row.clear();
                let has_links = sheet.has_links(*number);
                for i in std::mem::replace(&mut start, *end as usize)..*end as usize {
                    let (col, mut kind) = (u32::from(block.cols[i]), block.kinds[i]);
                    if has_links {
                        kind = sheet.with_link(*number, col, kind);
                    }
                    let mut slot = Slot { col, kind, value: 0.0, block: at };
                    if (NUMBER..NULL).contains(&kind) {
                        slot.value = block.values[value];
                        value += 1;
                    }
                    if kind != EMPTY {
                        row.push(slot);
                    }
                }
                covers.cover(*number, &mut row);
                self.row(*number, &row, &blocks, &book.strings)?;
            }
            // an open area may repeat a text of a block before
            if !repeats || covers.open.is_empty() {
                blocks[kept..=at].fill_with(Block::default);
                kept = at + 1;
            }
        }
        while let Some(number) = covers.next_row() {
            row.clear();
            covers.cover(number, &mut row);
            self.row(number, &row, &blocks, &book.strings)?;
        }
        self.flush()
    }
}

impl Sheet {
    fn has_links(&self, row: u32) -> bool {
        let is_in = |list: &[(u32, u32)]| {
            let at = list.partition_point(|(other, _)| *other < row);
            list.get(at).is_some_and(|(other, _)| *other == row)
        };
        is_in(&self.links) || is_in(&self.starts)
    }

    /// A cell with a link is there, even if it has nothing else
    fn with_link(&self, row: u32, col: u32, kind: u8) -> u8 {
        let is_in = |list: &[(u32, u32)]| list.binary_search(&(row, col)).is_ok();
        match kind {
            // a link for more cells leaves formulas alone
            NO_RESULT if is_in(&self.links) => LINK,
            EMPTY if is_in(&self.links) || is_in(&self.starts) => LINK,
            _ => kind,
        }
    }
}

/// The merged areas, while the rows pass
struct Covers<'a> {
    merges: &'a [Area],
    next: usize,
    /// with their first cell
    open: Vec<(Area, Slot)>,
    /// the row before
    last: u32,
    repeats: bool,
}

impl Covers<'_> {
    /// The next row that has cells of a merged area, if these get a value
    fn next_row(&self) -> Option<u32> {
        if !self.repeats {
            return None;
        }
        // `cover` has left only those that go on
        let open = (!self.open.is_empty()).then_some(self.last + 1);
        let new = self.merges.get(self.next).map(|area| area.top);
        match (open, new) {
            (Some(open), Some(new)) => Some(open.min(new)),
            (open, new) => open.or(new),
        }
    }

    /// Puts the cells of merged areas in a row. All of them have the value of the first one, or none
    fn cover(&mut self, number: u32, row: &mut Vec<Slot>) {
        self.last = number;
        if self.open.is_empty() && self.merges.get(self.next).is_none_or(|area| area.top > number) {
            return;
        }
        while let Some(area) = self.merges.get(self.next).filter(|area| area.top <= number) {
            self.next += 1;
            let mut first = Slot { col: area.left, kind: NULL, value: 0.0, block: 0 };
            if area.top == number {
                if let Ok(at) = row.binary_search_by_key(&area.left, |slot| slot.col) {
                    first = row[at];
                }
            }
            self.open.push((*area, first));
        }
        let mut covered = Vec::new();
        for (area, first) in &self.open {
            if area.bottom < number {
                continue;
            }
            let from = area.left + u32::from(area.top == number);
            row.retain(|slot| slot.col < from || slot.col > area.right);
            if self.repeats {
                covered.extend((from..=area.right).map(|col| Slot { col, ..*first }));
            }
        }
        if !covered.is_empty() {
            row.extend(covered);
            row.sort_unstable_by_key(|slot| slot.col);
        }
        self.open.retain(|(area, _)| area.bottom > number);
    }
}
