//! The charts of an .xls. A chart is a tree of records, and lib/xls/chart.js makes the XML of it. What
//! needs the workbook is done here: the formulas and the texts. MS-XLS 2.1.7.20.1
use crate::kinds::*;
use crate::xls::{compact, Budget};
use crate::xls_drawing;
use crate::xls_formula::{self as formula, error_text, Context, Why};
use crate::xls_records::{least, Record};
use crate::xls_text::{hex, quote};
use std::fmt::Write;

const BEGIN: u16 = 0x1033;
const END: u16 = 0x1034;
/// boxes in boxes. A chart of Excel has 7, and JSON.parse must not run out of stack
const MAX_DEPTH: usize = 32;
/// About what a record and a value of a cell need in JavaScript
const RECORD_SIZE: usize = 300;
const VALUE_SIZE: usize = 100;

/// the name of the pivot table that a chart shows
const PIVOT: u16 = 0x0858;

/// `[kind, "bytes", extra, [children]]`, where `extra` is a formula, a text or properties, or null
#[derive(Default)]
pub struct Chart {
    tree: String,
    /// what is open. The last record of each level is, for its children may come
    depth: usize,
    is_open: bool,
    /// too deep, so these are not here
    skipped: usize,
    /// `[kind, series, place, value]`, the last results of the cells
    values: String,
    kind: u16,
    /// a formula that uses another workbook
    pub external: usize,
    /// or that is not known
    unknown: usize,
    /// how it is printed alone, if it is in a sheet: what `xls_views::page` says
    pub page: String,
    pub margins: [Option<f64>; 4],
}

impl Chart {
    fn close(&mut self) {
        if self.is_open {
            self.tree.push(']');
            self.is_open = false;
        }
    }

    /// False if the record is not one of a chart
    pub fn add(&mut self, context: &Context, record: &Record, budget: &mut Budget) -> Result<bool> {
        match record.kind {
            BEGIN if self.skipped > 0 || !self.is_open || self.depth >= MAX_DEPTH => self.skipped += 1,
            BEGIN => {
                self.tree.push_str(",[");
                self.depth += 1;
                self.is_open = false;
            }
            END if self.skipped > 0 => self.skipped -= 1,
            END if self.depth > 0 => {
                self.close();
                self.tree.push(']');
                self.depth -= 1;
                self.is_open = true;
            }
            END => {}
            // the marks around what is new in Excel 2000 and later, and around a list
            0x0850 | 0x0852..=0x0855 => {}
            // and a record in another
            0x0851 => {
                let (Some(kind), Some(data)) = (record.u16(4), record.data.get(8..)) else {
                    return Ok(true);
                };
                let mut inner = Record::of(data);
                inner.kind = kind;
                if kind != 0x0851 {
                    return self.add(context, &inner, budget);
                }
            }
            0x1065 => self.kind = record.u16(0).unwrap_or(0),
            0x0203 | 0x027e | 0x0204 | 0x00d6 | 0x0205 if self.kind > 0 => self.value(context, record, budget)?,
            0x1000..=0x10ff | 0x0856..=0x0859 | 0x086a | 0x086b | 0x089d..=0x08a7 => self.record(context, record, budget)?,
            // how big its texts are if the chart grows
            0x00a0 if self.depth > 0 => {}
            _ => return Ok(false),
        }
        Ok(true)
    }

    fn record(&mut self, context: &Context, record: &Record, budget: &mut Budget) -> Result<()> {
        if self.skipped > 0 {
            return Ok(());
        }
        if record.data.len() < least(record.kind, context.is_biff8) {
            self.unknown += 1;
        }
        self.close();
        let from = self.tree.len();
        if self.tree.ends_with(']') {
            self.tree.push(',');
        }
        let _ = write!(self.tree, "[{},\"", record.kind);
        let is_formula = record.kind == 0x1051;
        // the pictures and gradients come as properties
        let whole;
        let bytes = match record.kind {
            0x1066 | PIVOT => b"",
            0x1051 => record.data.get(..6).unwrap_or(b""),
            _ if record.more().is_empty() => record.data,
            _ => {
                whole = record.whole(0);
                &whole
            }
        };
        budget.spend(RECORD_SIZE + bytes.len() * 2)?;
        hex(bytes, &mut self.tree);
        self.tree.push_str("\",");
        if is_formula {
            self.formula(context, record);
        } else if record.kind == 0x100d || record.kind == PIVOT {
            let at = if record.kind == PIVOT { 6 } else { 2 };
            match context.string(&mut record.reader(at), true) {
                Ok(text) => quote(&text, &mut self.tree),
                Err(_) => {
                    self.unknown += 1;
                    self.tree.push_str("null");
                }
            }
        } else if record.kind == 0x1066 {
            let whole = record.whole(0);
            budget.spend(whole.len())?;
            if xls_drawing::is_cut(&whole) {
                self.unknown += 1;
            }
            xls_drawing::looks(&whole, &mut self.tree, budget)?;
        } else {
            self.tree.push_str("null");
        }
        self.is_open = true;
        budget.spend(self.tree.len() - from)
    }

    fn formula(&mut self, context: &Context, record: &Record) {
        let size = usize::from(record.u16(6).unwrap_or(0));
        let tokens = record.data.get(8..).unwrap_or(b"");
        if size > tokens.len() {
            self.unknown += 1;
        }
        let (tokens, extra) = tokens.split_at(size.min(tokens.len()));
        let text = if tokens.is_empty() { Err(Why::Unknown) } else { formula::decode(context, tokens, extra, (0, 0)) };
        match text {
            Ok(text) => quote(&text, &mut self.tree),
            Err(why) => {
                match why {
                    Why::External => self.external += 1,
                    _ if !tokens.is_empty() => self.unknown += 1,
                    _ => {}
                }
                self.tree.push_str("null");
            }
        }
    }

    fn value(&mut self, context: &Context, record: &Record, budget: &mut Budget) -> Result<()> {
        let (Some(place), Some(series)) = (record.u16(0), record.u16(2)) else {
            return Ok(());
        };
        budget.spend(VALUE_SIZE)?;
        let mut json = String::new();
        match record.kind {
            0x0203 => match record.f64(6).filter(|value| value.is_finite()) {
                Some(value) => json = value.to_string(),
                None => return Ok(()),
            },
            0x027e => match record.u32(6) {
                Some(value) => json = compact(value).to_string(),
                None => return Ok(()),
            },
            0x0205 => {
                let value = record.u8(6).unwrap_or(0);
                if record.u8(7) == Some(0) {
                    json = value.min(1).to_string();
                } else {
                    quote(error_text(value), &mut json);
                }
            }
            _ => match context.string(&mut record.reader(6), false) {
                Ok(text) => quote(&text, &mut json),
                Err(_) => return Ok(()),
            },
        }
        budget.spend(json.len())?;
        if !self.values.is_empty() {
            self.values.push(',');
        }
        let _ = write!(self.values, "[{},{series},{place},{json}]", self.kind);
        Ok(())
    }

    /// The end of the records
    pub fn json(mut self) -> String {
        self.close();
        for _ in 0..self.depth {
            self.tree.push_str("]]");
        }
        let mut json = format!("\"unknown\":{},\"tree\":[{}],\"values\":[{}]", self.unknown, self.tree, self.values);
        if !self.page.is_empty() || self.margins.iter().any(Option::is_some) {
            json.push_str(",\"page\":{\"margins\":[");
            json.push_str(&self.margins.map(|size| size.map_or("null".into(), |size| size.to_string())).join(","));
            let _ = write!(json, "]{}}}", self.page);
        }
        json
    }
}
