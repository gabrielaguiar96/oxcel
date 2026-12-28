//! The tables of a sheet: LIST of Excel 2003 (Feature11), those that only Excel 2007 knows (Feature12)
//! and what both say about their looks (List12). The numbers of the file as JSON for
//! lib/xls/tables.js. MS-XLS 2.5.266
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_filters::criteria;
use crate::xls_formula::{self as formula, Context};
use crate::xls_records::{Bytes, Record};
use crate::xls_text::{hex, quote};
use std::fmt::Write;

/// About what a table and a column need in JavaScript
const TABLE_SIZE: usize = 4000;
const COLUMN_SIZE: usize = 1500;

/// where the data of a table come from
const SHAREPOINT: u32 = 1;
const XML: u32 = 2;
const QUERY: u32 = 3;

#[derive(Default)]
pub struct Tables {
    /// `["table",id,flags,range,header,totals,"name",source,[column...]]`, and what other records say of it:
    /// `["look",id,"header","data","totals","border","header border","totals border"]`,
    /// `["style",id,flags,"name"]` and `["name",id,"name","comment"]`. See `column` for a column
    pub json: String,
    /// the bytes of the last one, that may go on in other records
    open: Option<Vec<u8>>,
    pub lost: usize,
    /// what the tables have and does not go to the workbook
    pub parts: usize,
}

impl Tables {
    pub fn start(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<()> {
        self.finish(context, budget)?;
        let bytes = r.whole(12);
        budget.spend(TABLE_SIZE + bytes.len())?;
        self.open = Some(bytes);
        Ok(())
    }

    pub fn go_on(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        if let Some(open) = &mut self.open {
            let bytes = r.whole(12);
            budget.spend(bytes.len())?;
            open.extend_from_slice(&bytes);
        }
        Ok(())
    }

    /// No more records come for the last table
    pub fn finish(&mut self, context: &Context, budget: &mut Budget) -> Result<()> {
        let Some(bytes) = self.open.take() else {
            return Ok(());
        };
        budget.spend(bytes.len() * 3)?;
        let mut out = String::new();
        match table(context, &mut Bytes(&bytes), &mut out, budget)? {
            Some(parts) => {
                self.parts += parts;
                self.add(&out);
            }
            None => self.lost += 1,
        }
        Ok(())
    }

    /// what Excel 2007 says about the look of a table
    pub fn more(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<()> {
        self.finish(context, budget)?;
        budget.spend(TABLE_SIZE + r.data.len() * 3)?;
        let bytes = r.whole(12);
        let mut out = String::new();
        match more(context, &mut Bytes(&bytes), &mut out) {
            Some(()) => self.add(&out),
            None => self.parts += 1,
        }
        Ok(())
    }

    fn add(&mut self, text: &str) {
        if !self.json.is_empty() {
            self.json.push(',');
        }
        self.json.push_str(text);
    }
}

fn text(text: &str, out: &mut String) {
    out.push(',');
    quote(text, out);
}

fn look(bytes: &[u8], out: &mut String) {
    out.push_str(",\"");
    hex(bytes, out);
    out.push('"');
}

/// None if it is damaged, or how many of its parts are lost
fn table(context: &Context, bytes: &mut Bytes, out: &mut String, budget: &mut Budget) -> Result<Option<usize>> {
    let mut start = || {
        // the kind of the feature, and a list of ranges with only one
        bytes.take(7)?;
        let count = usize::from(bytes.u16()?);
        bytes.take(6)?;
        let range = [bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?];
        bytes.take(count.checked_sub(1)? * 8)?;
        let (source, id, header, totals) = (bytes.u32()?, bytes.u32()?, bytes.u32()?, bytes.u32()?);
        // the next column, a size and a version
        bytes.take(12)?;
        let flags = bytes.u32()?;
        bytes.take(32)?;
        let name = bytes.text()?;
        let columns = bytes.u16()?;
        // the program that knows the password, and the number once more
        for bit in [14, 20] {
            if flags >> bit & 1 != 0 {
                bytes.text()?;
            }
        }
        Some((range, source, id, header, totals, flags, name, columns))
    };
    let Some(([top, bottom, left, right], source, id, header, totals, flags, name, columns)) = start() else {
        return Ok(None);
    };
    let is_good = bottom >= top && right >= left && right - left < 256 && columns == right - left + 1;
    // one cell with a value of an XML file is no table
    if !is_good || flags >> 9 & 1 != 0 {
        return Ok(None);
    }
    let _ = write!(out, "[\"table\",{id},{flags},[{top},{left},{bottom},{right}],{},{}", header.min(1), totals.min(1));
    text(&context.table_name(name), out);
    let _ = write!(out, ",{source},[");
    let known = Known {
        source,
        has_header: header != 0,
        has_filter: flags >> 1 & 1 != 0,
        left,
        last: bottom,
    };
    let mut lost = 0;
    for i in 0..columns {
        budget.spend(COLUMN_SIZE)?;
        if i > 0 {
            out.push(',');
        }
        let Some(parts) = column(context, bytes, &known, i, out) else {
            return Ok(None);
        };
        lost += parts;
    }
    out.push_str("]]");
    // a list of a server
    Ok(Some(lost + usize::from(source == SHAREPOINT)))
}

struct Known {
    source: u32,
    has_header: bool,
    has_filter: bool,
    left: u16,
    /// the row of the totals
    last: u16,
}

/// `[id,"name",function,flags,"totals","data",filter,formula,label,"header",query]`. The looks are
/// bytes. A filter, a formula and a label may be null, and a formula that is not known is 0. The last
/// one is the number of the column in the query of the table.
///
/// None if it is damaged, or how many of its parts are lost
fn column(context: &Context, bytes: &mut Bytes, table: &Known, at: u16, out: &mut String) -> Option<usize> {
    let mut lost = 0;
    let id = bytes.u32()?;
    bytes.take(8)?;
    let (function, totals_size) = (bytes.u32()?, bytes.u32()? as usize);
    bytes.take(4)?;
    let (flags, data_size) = (bytes.u32()?, bytes.u32()? as usize);
    bytes.take(4)?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    // the name of its source, and the one that the cell has
    bytes.text()?;
    let _ = write!(out, "[{id}");
    text(&bytes.text()?, out);
    let _ = write!(out, ",{function},{flags}");
    look(bytes.take(totals_size)?, out);
    look(bytes.take(data_size)?, out);

    let mut filter = None;
    if table.has_filter {
        let size = bytes.u32()? as usize;
        bytes.take(2)?;
        let bytes = bytes.take(size)?;
        if size > 0 {
            filter = criteria(context, &mut Record::of(bytes).reader(0));
            lost += usize::from(filter.is_none());
        }
    }
    let _ = write!(out, ",{}", filter.as_deref().unwrap_or("null"));

    // the place in an XML file
    if has(2) {
        for _ in 0..bytes.u16()? {
            bytes.take(8)?;
            bytes.text()?;
        }
        lost += usize::from(table.source == XML);
    }
    // a formula of the server
    if has(3) {
        bytes.sized()?;
    }
    if has(7) {
        let cell = (table.last, table.left.saturating_add(at));
        let tokens = bytes.sized()?;
        let result = if has(8) {
            // nothing says how long its constants are
            let (result, rest) = formula::decode_some(context, tokens, bytes.0, cell).ok()?;
            bytes.0 = rest;
            Some(result)
        } else {
            formula::decode(context, tokens, b"", cell).ok()
        };
        match result {
            Some(result) => text(&result, out),
            None => out.push_str(",0"),
        }
    } else {
        out.push_str(",null");
    }
    if has(10) {
        text(&bytes.text()?, out);
    } else {
        out.push_str(",null");
    }
    let mut query = 0;
    match table.source {
        SHAREPOINT => server(bytes)?,
        QUERY => query = bytes.u32()?,
        _ => {}
    }
    if table.has_header {
        out.push_str(",\"\"");
    } else {
        let size = bytes.u32()? as usize;
        look(bytes.take(size)?, out);
        // the name of a style
        if has(9) {
            bytes.text()?;
        }
    }
    let _ = write!(out, ",{query}]");
    Some(lost)
}

/// What a server knows about a column. MS-XLS 2.5.119
fn server(bytes: &mut Bytes) -> Option<()> {
    bytes.take(12)?;
    let (flags, kind) = (bytes.u8()?, bytes.u8()?);
    bytes.take(2)?;
    if flags >> 4 & 1 != 0 {
        match kind {
            1 => {
                bytes.text()?;
            }
            2 => {
                bytes.take(4)?;
            }
            3 => {
                bytes.take(8)?;
            }
            _ => {}
        }
    }
    if flags >> 6 & 1 != 0 {
        bytes.text()?;
    }
    bytes.take(4).map(|_| ())
}

fn more(context: &Context, bytes: &mut Bytes, out: &mut String) -> Option<()> {
    let (kind, id) = (bytes.u16()?, bytes.u32()?);
    match kind {
        0 => {
            let _ = write!(out, "[\"look\",{id}");
            let mut sizes = [0; 6];
            for (i, size) in sizes.iter_mut().enumerate() {
                *size = bytes.u32()? as usize;
                // the number of a style of cells
                if i < 3 {
                    bytes.take(4)?;
                }
            }
            for size in sizes {
                look(bytes.take(size)?, out);
            }
        }
        1 => {
            let _ = write!(out, "[\"style\",{id},{}", bytes.u16()?);
            text(&bytes.text()?, out);
        }
        2 => {
            let _ = write!(out, "[\"name\",{id}");
            text(&context.table_name(bytes.text()?), out);
            text(&bytes.text().unwrap_or_default(), out);
        }
        _ => return None,
    }
    out.push(']');
    Some(())
}
