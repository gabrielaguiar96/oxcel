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
    /// what comes out of the zip has this many bytes more than the zip
    TooBig(usize),
}

pub type Result<T> = std::result::Result<T, Fail>;

pub fn refuse<T>(why: &str) -> Result<T> {
    Err(Fail::Refused(why.to_string()))
}
