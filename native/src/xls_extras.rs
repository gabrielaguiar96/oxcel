//! What Excel 2002 and later put beside the old records of an .xls: exact colors, the theme, ranges
//! with their own password, errors to ignore, cells to watch and how a range is sorted. The numbers
//! of the file as JSON for lib/xls
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_formula::{built_in_name, Context};
use crate::xls_pivots::place_of;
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

/// `place_of` in Excel 5.0, that has other texts
fn old_place(context: &Context, r: &Record) -> Option<String> {
    let mut reader = r.reader(0);
    let mut place = String::from(if r.kind == 0x0051 { "[\"ref\"," } else { "[\"name\"," });
    match r.kind {
        0x0051 => {
            let (top, bottom, left, right) = (reader.u16()?, reader.u16()?, reader.u8()?, reader.u8()?);
            let _ = write!(place, "[{top},{bottom},{left},{right}]");
        }
        0x0052 => quote(&context.string(&mut reader, true).ok()?, &mut place),
        _ => {
            let name = built_in_name(&char::from(reader.u8()?).to_string())?;
            reader.skip(3)?;
            quote(&format!("_xlnm.{name}"), &mut place);
        }
    }
    let file = context.string(&mut reader, true).ok()?;
    place.push(',');
    // a sheet of the same workbook has another byte before it
    quote(&file.strip_prefix('\u{3}').map_or(file.clone(), |sheet| format!("\u{2}{sheet}")), &mut place);
    place.push(']');
    Some(place)
}

/// The same for one sheet. All are lists with commas, but without the brackets around them
#[derive(Default)]
pub struct Extras {
    /// `["protected",password,has users,name,"bytes about the users",[range...]]`, `["ignored",flags,[range...]]`
    pub features: String,
    /// `[row,column]`
    pub watches: String,
    /// `[flags,parent,range,[flags,range,icon set or look,icon,"list"]...]`, with a range as its first and last row
    /// and its first and last column. The parent is the number of a table, if the flags say so
    pub sorts: String,
    /// where the data comes from that the sheet consolidates, as in xls_pivots.rs
    pub sources: String,
    pub consolidates: bool,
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
                    // who changes it without the password
                    let (flags, password, size) = (reader.u32()?, reader.u32()?, reader.u16()?);
                    let mut title = String::new();
                    context.characters(&mut reader, usize::from(size), &mut title).ok()?;
                    let mut name = String::new();
                    quote(&title, &mut name);
                    let mut users = String::new();
                    if flags & 1 != 0 {
                        // the size may be a wrong one, and then the text is not whole
                        let size = reader.u32().unwrap_or(0) as usize;
                        let bytes: Vec<u8> = (0..size).map_while(|_| reader.u8()).collect();
                        hex(&bytes, &mut users);
                    }
                    format!("[\"protected\",{password},{},{name},\"{users}\",[{ranges}]]", flags & 1)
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

    /// Where the data comes from that a sheet consolidates. False if it is not known, or if it is damaged
    pub fn source(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        budget.spend(RECORD_SIZE + r.data.len() * 8)?;
        if !self.consolidates {
            return Ok(false);
        }
        let place = if context.is_biff8 { place_of(r) } else { old_place(context, r) };
        if let Some(place) = &place {
            separate(&mut self.sources);
            self.sources.push_str(place);
        }
        Ok(place.is_some())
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
