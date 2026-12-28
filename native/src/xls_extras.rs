//! What Excel 2002 and later put beside the old records of an .xls: exact colors, the theme, ranges
//! with their own password, errors to ignore, cells to watch and how a range is sorted. The numbers
//! of the file as JSON for lib/xls
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_formula::Context;
use crate::xls_records::{Reader, Record};
use crate::xls_text::{hex, quote};
use std::fmt::Write;

const RECORD_SIZE: usize = 500;

fn separate(out: &mut String) {
    if !out.is_empty() {
        out.push(',');
    }
}

/// The exact colors and gradients of the cell formats. An old Excel that changes the formats keeps
/// these as they are, so they are good only while a sum of all the formats is the same
#[derive(Default)]
pub struct Looks {
    sum: u32,
    count: u16,
    is_good: bool,
    json: String,
}

impl Looks {
    /// MS-OSHARED 2.4.3
    pub fn format(&mut self, r: &Record) {
        self.count = self.count.wrapping_add(1);
        for byte in r.data {
            let mut value = ((self.sum >> 24) ^ u32::from(*byte)) << 24;
            for _ in 0..8 {
                value = (value << 1) ^ if value >> 31 == 1 { 0xaf } else { 0 };
            }
            self.sum = (self.sum << 8) ^ (value & 0xffff);
        }
    }

    pub fn check(&mut self, r: &Record) {
        self.is_good = r.u16(14) == Some(self.count) && r.u32(16) == Some(self.sum);
    }

    /// `[number of the format,"bytes"]`
    pub fn add(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        let (true, Some(id), Some(bytes)) = (self.is_good, r.u16(14), r.data.get(12..)) else {
            return Ok(());
        };
        budget.spend(RECORD_SIZE + bytes.len() * 3)?;
        separate(&mut self.json);
        let _ = write!(self.json, "[{id},\"");
        hex(bytes, &mut self.json);
        self.json.push_str("\"]");
        Ok(())
    }

    pub fn json(&self) -> &str {
        &self.json
    }
}

/// The same for one sheet. All are lists with commas, but without the brackets around them
#[derive(Default)]
pub struct Extras {
    /// `["protected",password,has users,name,[range...]]`, `["ignored",flags,[range...]]`
    pub features: String,
    /// `[row,column]`
    pub watches: String,
    /// `[flags,parent,range,[flags,range,icon set or look,icon,"list"]...]`, with a range as its first and last row
    /// and its first and last column. The parent is the number of a table, if the flags say so
    pub sorts: String,
    /// how many records come with the conditions of the last one
    left: u32,
}

fn four(reader: &mut Reader, is_wide: bool) -> Option<String> {
    let mut next = || if is_wide { reader.u32() } else { reader.u16().map(u32::from) };
    Some(format!("[{},{},{},{}]", next()?, next()?, next()?, next()?))
}

impl Extras {
    /// False if some of it is lost, or the kind is not known
    pub fn feature(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        budget.spend(RECORD_SIZE + r.data.len() * 8)?;
        let mut reader = r.reader(12);
        let mut read = || {
            let kind = reader.u16()?;
            reader.skip(5)?;
            let count = reader.u16()?;
            reader.skip(6)?;
            let mut ranges = String::new();
            for _ in 0..count {
                separate(&mut ranges);
                ranges.push_str(&four(&mut reader, false)?);
            }
            Some(match kind {
                2 => {
                    let (flags, password, size) = (reader.u32()?, reader.u32()?, reader.u16()?);
                    let mut title = String::new();
                    context.characters(&mut reader, usize::from(size), &mut title).ok()?;
                    let mut name = String::new();
                    quote(&title, &mut name);
                    format!("[\"protected\",{password},{},{name},[{ranges}]]", flags & 1)
                }
                3 => format!("[\"ignored\",{},[{ranges}]]", reader.u32()?),
                _ => return None,
            })
        };
        let Some(out) = read() else {
            return Ok(false);
        };
        separate(&mut self.features);
        self.features.push_str(&out);
        Ok(true)
    }

    pub fn watch(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        budget.spend(RECORD_SIZE)?;
        if let (Some(row), Some(col)) = (r.u16(4), r.u16(8)) {
            separate(&mut self.watches);
            let _ = write!(self.watches, "[{row},{col}]");
        }
        Ok(())
    }

    pub fn sort(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        budget.spend(RECORD_SIZE)?;
        self.left = 0;
        let mut reader = r.reader(12);
        let mut read = || Some((reader.u16()?, four(&mut reader, true)?, reader.u32()?, reader.u32()?));
        if let Some((flags, range, count, parent)) = read() {
            separate(&mut self.sorts);
            let _ = write!(self.sorts, "[{flags},{parent},{range}]");
            self.left = count;
        }
        Ok(())
    }

    /// A condition of the last sort. False if the record is not one
    pub fn go_on(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        if self.left == 0 {
            return Ok(false);
        }
        self.left -= 1;
        budget.spend(RECORD_SIZE + r.data.len() * 3)?;
        let mut reader = r.reader(12);
        let mut read = || {
            let (flags, range) = (reader.u16()?, four(&mut reader, true)?);
            let (set, icon, size) = (reader.u32()?, reader.u32()?, reader.u32()?);
            let mut list = String::new();
            if size > 0 {
                context.characters(&mut reader, size as usize, &mut list).ok()?;
            }
            let mut text = String::new();
            quote(&list, &mut text);
            Some(format!("[{flags},{range},{},{icon},{text}]", set as i32))
        };
        // before the bracket
        self.sorts.pop();
        match read() {
            Some(out) => {
                let _ = write!(self.sorts, ",{out}]");
            }
            None => self.sorts.push_str(",null]"),
        }
        Ok(true)
    }
}
