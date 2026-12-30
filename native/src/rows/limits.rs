//! The limits of the options, that stop a file before its rows take the memory. See `filledCounter` in
//! lib/engine/limits.js
use crate::kinds::*;

/// Infinity for one that nobody set
#[derive(Clone, Copy)]
pub struct Limits {
    pub sheets: f64,
    pub rows: f64,
    pub cols: f64,
    pub cells: f64,
}

impl Limits {
    /// The error for the limit with this name
    pub fn message(&self, name: &str) -> String {
        match name {
            "maxSheets" => format!("The file has more than {} sheets", self.sheets),
            "maxRows" => format!("A sheet has more than {} rows", self.rows),
            "maxCols" => format!("A sheet has more than {} columns", self.cols),
            _ => format!("The file has more than {} cells", self.cells),
        }
    }
}

pub struct Counter {
    max: Limits,
    rows: f64,
    cells: f64,
    is_new_row: bool,
}

impl Counter {
    pub fn new(max: Limits) -> Self {
        Counter { max, rows: 0.0, cells: 0.0, is_new_row: false }
    }

    pub fn sheet(&mut self) {
        self.rows = 0.0;
    }

    pub fn row(&mut self) {
        self.is_new_row = true;
    }

    /// One with a value
    #[inline]
    pub fn cell(&mut self, col: u32) -> Result<()> {
        self.cells += 1.0;
        if std::mem::take(&mut self.is_new_row) {
            self.rows += 1.0;
        }
        if f64::from(col) > self.max.cols {
            return Err(Fail::Over("maxCols"));
        }
        if self.rows > self.max.rows {
            return Err(Fail::Over("maxRows"));
        }
        if self.cells > self.max.cells {
            return Err(Fail::Over("maxCells"));
        }
        Ok(())
    }
}
