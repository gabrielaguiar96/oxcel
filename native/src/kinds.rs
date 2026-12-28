//! The same numbers as lib/engine/types.js
pub const EMPTY: u8 = 0;
pub const NUMBER: u8 = 1;
pub const SHARED: u8 = 2;
pub const BOOLEAN: u8 = 3;
pub const XML: u8 = 4;
pub const RESULT: u8 = 5;
pub const STRING: u8 = 6;
pub const ERROR: u8 = 7;
pub const FORMULA: u8 = 16;

pub enum Fail {
    /// the original ExcelJS code may do it
    Refused(String),
    /// an error for the user
    Error(String),
    /// the same, for a part of an .xls that is not whole. Who asked for it may go on without it
    Damaged(Box<Damage>),
    /// what comes out of the zip has this many bytes more than the zip
    TooBig(usize),
    /// more than the caller wants. The text is the name of the limit
    Over(&'static str),
}

/// What is wrong with an .xls, and where
#[derive(Default)]
pub struct Damage {
    pub what: String,
    /// row and column, from zero, if it is known and is not that of the last record
    pub cell: Option<(u16, u16)>,
    /// the name of the stream, or of a sheet in it
    pub part: Option<String>,
}

/// How much of a file may have a value, for lib/isolated. 0 is no limit
#[derive(Clone, Copy, Default)]
pub struct MaxFilled {
    /// in a piece of a sheet
    pub rows: usize,
    /// the number of the last column
    pub cols: usize,
    /// in a piece of a sheet, or in all of an .xls
    pub cells: usize,
}

/// Stops before a file with too much takes the memory. It never counts more than there is, so what
/// passes here still has to be counted at the end
#[derive(Default)]
pub struct Filled {
    max: MaxFilled,
    rows: usize,
    cells: usize,
    row: u32,
}

impl Filled {
    pub fn new(max: MaxFilled) -> Self {
        Filled { max, ..Filled::default() }
    }

    /// The rows have to come in order. The kind XML may turn out to be an empty cell
    #[inline]
    pub fn add(&mut self, row: u32, col: u32, kind: u8) -> Result<()> {
        if kind == EMPTY || kind == XML {
            return Ok(());
        }
        self.cells += 1;
        self.rows += usize::from(row != self.row);
        self.row = row;
        let is_over = |count: usize, max: usize| max > 0 && count > max;
        if is_over(col as usize, self.max.cols) {
            return Err(Fail::Over("maxCols"));
        }
        if is_over(self.rows, self.max.rows) {
            return Err(Fail::Over("maxRows"));
        }
        if is_over(self.cells, self.max.cells) {
            return Err(Fail::Over("maxCells"));
        }
        Ok(())
    }
}

pub type Result<T> = std::result::Result<T, Fail>;

pub fn refuse<T>(why: &str) -> Result<T> {
    Err(Fail::Refused(why.to_string()))
}
