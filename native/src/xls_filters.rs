//! What a filter leaves out, and the scenarios of a sheet: the numbers of the file as JSON for
//! lib/xls/elements.js
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_formula::{error_text, Context};
use crate::xls_records::{Reader, Record};
use crate::xls_text::{hex, quote};
use std::fmt::Write;

const RECORD_SIZE: usize = 500;

#[derive(Default)]
pub struct Filters {
    /// `[column,flags,[operator,value],[operator,value]]`, and for one of Excel 2007
    /// `[column,flags,kind,moment,icon set,icon,"look",value...]`. See `go_on` for a value
    pub old: String,
    pub new: String,
    /// how many records come with the values of the last one, and with its dates after them
    left: u32,
    dates: u32,
    pub scenarios: String,
}

/// the ten bytes of a value to compare with. The texts come after
enum Operand {
    Nothing,
    /// as JSON
    Value(u8, String),
    Text(u8, usize),
}

fn operand(reader: &mut Reader) -> Option<Operand> {
    let (kind, operator) = (reader.u8()?, reader.u8()?);
    let mut bytes = [0u8; 8];
    for byte in &mut bytes {
        *byte = reader.u8()?;
    }
    let value = match kind {
        2 => crate::xls::compact(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])).to_string(),
        4 => {
            let number = f64::from_le_bytes(bytes);
            if !number.is_finite() {
                return None;
            }
            number.to_string()
        }
        6 => return Some(Operand::Text(operator, usize::from(bytes[4]))),
        8 if bytes[1] == 0 => (bytes[0] != 0).to_string(),
        8 => {
            let mut text = String::new();
            quote(error_text(bytes[0]), &mut text);
            text
        }
        // blank, and not blank
        12 | 14 => return Some(Operand::Value(kind, "null".to_string())),
        _ => return Some(Operand::Nothing),
    };
    Some(Operand::Value(operator, value))
}

fn finish(context: &Context, operand: Operand, reader: &mut Reader, out: &mut String) -> Option<()> {
    match operand {
        Operand::Nothing => out.push_str(",null"),
        Operand::Value(operator, value) => {
            let _ = write!(out, ",[{operator},{value}]");
        }
        Operand::Text(operator, count) => {
            let mut text = String::new();
            context.characters(reader, count, &mut text).ok()?;
            let _ = write!(out, ",[{operator},");
            quote(&text, out);
            out.push(']');
        }
    }
    Some(())
}

fn date(r: &Record, out: &mut String) -> Option<()> {
    let word = |at: usize| r.u16(12 + at);
    let _ = write!(
        out,
        ",[{},{},{},{},{},{},{}]",
        r.u32(32)?,
        word(0)?,
        word(2)?,
        r.u32(16)?,
        word(8)?,
        word(10)?,
        word(12)?
    );
    Some(())
}

fn separate(out: &mut String) {
    if !out.is_empty() {
        out.push(',');
    }
}

impl Filters {
    pub fn old(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        budget.spend(RECORD_SIZE + r.data.len())?;
        let mut reader = r.reader(0);
        let mut read = || {
            let mut out = format!("[{},{}", reader.u16()?, reader.u16()?);
            let (one, two) = (operand(&mut reader)?, operand(&mut reader)?);
            finish(context, one, &mut reader, &mut out)?;
            finish(context, two, &mut reader, &mut out)?;
            Some(out)
        };
        let Some(out) = read() else {
            return Ok(false);
        };
        separate(&mut self.old);
        self.old.push_str(&out);
        self.old.push(']');
        Ok(true)
    }

    /// `kind` is 0 for a list of values and for moments like "last week". The others are colors and
    /// icons
    pub fn new_one(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        budget.spend(RECORD_SIZE)?;
        (self.left, self.dates) = (0, 0);
        let mut reader = r.reader(12);
        let mut read = || {
            let column = reader.u16()?;
            let _hides_arrow = reader.u32()?;
            let (kind, moment) = (reader.u32()?, reader.u32()?);
            let (values, dates) = (reader.u32()?, reader.u32()?);
            let flags = reader.u16()?;
            let _unused = reader.u32()?;
            let list = reader.u32()?;
            Some((column, kind, moment, values, dates, flags, list))
        };
        let Some((column, kind, moment, values, dates, flags, list)) = read() else {
            return Ok(());
        };
        // that of a table is no filter of the sheet
        if list != u32::MAX {
            return Ok(());
        }
        let icon = [60, 64].map(|at| r.u32(at).map_or(-1, |n| i64::from(n as i32)));
        separate(&mut self.new);
        let _ = write!(self.new, "[{column},{flags},{kind},{moment},{},{},\"", icon[0], icon[1]);
        // a color, as in a conditional format
        if let (1 | 2, Some(look)) = (kind, r.data.get(60..)) {
            budget.spend(look.len() * 2)?;
            hex(look, &mut self.new);
        }
        self.new.push_str("\"]");
        if kind == 0 {
            (self.left, self.dates) = (values, dates);
        }
        Ok(())
    }

    /// a value of the last one: `[operator,value]`, or a date as `[unit,year,month,day,hour...]`
    pub fn go_on(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<()> {
        let is_date = self.left == 0;
        let left = if is_date { &mut self.dates } else { &mut self.left };
        if *left == 0 {
            return Ok(());
        }
        *left -= 1;
        budget.spend(RECORD_SIZE + r.data.len())?;
        // [column,...]
        let len = self.new.len();
        self.new.truncate(len - 1);
        let mut value = String::new();
        let done = if is_date {
            date(r, &mut value)
        } else {
            let mut reader = r.reader(12);
            operand(&mut reader).and_then(|operand| finish(context, operand, &mut reader, &mut value))
        };
        self.new.push_str(if done.is_some() { &value } else { ",null" });
        self.new.push(']');
        Ok(())
    }

    /// `[locked,hidden,name,comment,user,[row,column,text]...]`
    pub fn scenario(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        budget.spend(RECORD_SIZE + r.data.len() * 20)?;
        let mut reader = r.reader(0);
        let mut read = || {
            let count = usize::from(reader.u16()?);
            let (locked, hidden) = (reader.u8()?, reader.u8()?);
            let sizes = [reader.u8()?, reader.u8()?, reader.u8()?].map(usize::from);
            let text = |reader: &mut Reader, size: usize| -> Option<String> {
                let mut text = String::new();
                if size > 0 {
                    context.characters(reader, size, &mut text).ok()?;
                }
                let mut out = String::new();
                quote(&text, &mut out);
                Some(out)
            };
            let name = text(&mut reader, sizes[0])?;
            // the name of the user has its size once more
            let mut user = String::from("\"\"");
            if sizes[2] > 0 {
                let size = usize::from(reader.u16()?);
                user = text(&mut reader, size)?;
            }
            let mut comment = String::from("\"\"");
            if sizes[1] > 0 {
                let size = usize::from(reader.u16()?);
                comment = text(&mut reader, size)?;
            }
            let mut out = format!("[{locked},{hidden},{name},{comment},{user}");
            let mut cells = Vec::new();
            for _ in 0..count.min(32) {
                cells.push((reader.u16()?, reader.u16()?));
            }
            for (row, col) in cells {
                let size = usize::from(reader.u16()?);
                let _ = write!(out, ",[{row},{col},{}]", text(&mut reader, size)?);
            }
            out.push(']');
            Some(out)
        };
        let Some(out) = read() else {
            return Ok(false);
        };
        separate(&mut self.scenarios);
        self.scenarios.push_str(&out);
        Ok(true)
    }
}
