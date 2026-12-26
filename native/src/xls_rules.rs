//! What a sheet says about groups of its cells: data validations (DV) and conditional formats
//! (CONDFMT and CF, those of Excel 2007 in CONDFMT12 and CF12, and CFEX for what the old ones do not
//! have). lib/xls/rules.js gets the numbers of the file and the texts of the formulas.
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_cfb::{u16_at, u32_at};
use crate::xls_formula::{self as formula, Context};
use crate::xls_records::{Reader, Record};
use crate::xls_text::quote;
use std::collections::HashMap;
use std::fmt::Write;

/// About what a rule and a range need in JavaScript
const RULE_SIZE: usize = 2000;
const RANGE_SIZE: usize = 100;

/// Bytes that end where the record ends
struct Bytes<'a>(&'a [u8]);

impl<'a> Bytes<'a> {
    fn take(&mut self, count: usize) -> Option<&'a [u8]> {
        let (taken, rest) = self.0.split_at_checked(count)?;
        self.0 = rest;
        Some(taken)
    }

    fn u8(&mut self) -> Option<u8> {
        Some(self.take(1)?[0])
    }

    fn u16(&mut self) -> Option<u16> {
        u16_at(self.take(2)?, 0)
    }

    fn u32(&mut self) -> Option<u32> {
        u32_at(self.take(4)?, 0)
    }

    fn f64(&mut self) -> Option<f64> {
        Some(f64::from_le_bytes(self.take(8)?.try_into().ok()?))
    }

    fn sized(&mut self) -> Option<&'a [u8]> {
        let size = self.u16()?;
        self.take(usize::from(size))
    }
}

/// The cells of a rule.
///
/// The relative parts of a formula count from the cell that the rule looks at. An .xlsx has a text,
/// for the first cell. Which one that is, is only sure if one of the ranges starts at the top and at
/// the left of all. If not, there is a text for each range.
struct Area {
    ranges: Vec<[u16; 4]>,
    firsts: Vec<(u16, u16)>,
}

impl Area {
    /// `is_apart`: a text for each range, in any case
    fn new(bytes: &mut Bytes, is_apart: bool, budget: &mut Budget) -> Result<Option<Self>> {
        let Some(list) = bytes.u16().and_then(|count| bytes.take(usize::from(count) * 8)) else {
            return Ok(None);
        };
        budget.spend(list.len() / 8 * RANGE_SIZE)?;
        let mut ranges = Vec::with_capacity(list.len() / 8);
        for range in list.chunks_exact(8) {
            let word = |at: usize| u16::from_le_bytes([range[at], range[at + 1]]);
            let (top, bottom, left, right) = (word(0), word(2), word(4), word(6));
            if bottom < top || right < left {
                return Ok(None);
            }
            ranges.push([top, left, bottom, right]);
        }
        let top = ranges.iter().map(|range| range[0]).min();
        let left = ranges.iter().map(|range| range[1]).min();
        let (Some(top), Some(left)) = (top, left) else {
            return Ok(None);
        };
        let firsts = match ranges.iter().position(|range| (range[0], range[1]) == (top, left)) {
            Some(at) if !is_apart => {
                ranges.swap(0, at);
                vec![(top, left)]
            }
            _ => ranges.iter().map(|range| (range[0], range[1])).collect(),
        };
        Ok(Some(Area { ranges, firsts }))
    }

    /// `[top,left,bottom,right,...]` from zero
    fn json(&self, out: &mut String) {
        out.push('[');
        for (i, [top, left, bottom, right]) in self.ranges.iter().enumerate() {
            let _ = write!(out, "{}{top},{left},{bottom},{right}", if i > 0 { "," } else { "" });
        }
        out.push(']');
    }

    /// `[[formula,formula]]`, or one of these for each range. None if a formula is not known
    fn formulas(&self, context: &Context, tokens: [&[u8]; 2], out: &mut String, budget: &mut Budget) -> Result<Option<()>> {
        let pair = |first: (u16, u16)| -> Option<String> {
            let mut pair = String::from("[");
            text(context, tokens[0], first, &mut pair)?;
            text(context, tokens[1], first, &mut pair)?;
            pair.push(']');
            Some(pair)
        };
        let is_same = self.firsts.len() > 1 && pair((0, 0)) == pair((1, 1));
        let count = if is_same { 1 } else { self.firsts.len() };
        out.push_str(",[");
        for first in &self.firsts[..count] {
            budget.spend((tokens[0].len() + tokens[1].len()) * 8)?;
            let Some(pair) = pair(*first) else {
                return Ok(None);
            };
            budget.spend(pair.len() * 2)?;
            comma(out);
            out.push_str(&pair);
        }
        out.push(']');
        Ok(Some(()))
    }
}

fn comma(out: &mut String) {
    if !out.is_empty() && !out.ends_with('[') {
        out.push(',');
    }
}

/// The text of a formula, null if there is none, or None if it is not known
fn text(context: &Context, tokens: &[u8], first: (u16, u16), out: &mut String) -> Option<()> {
    comma(out);
    if tokens.is_empty() {
        out.push_str("null");
        return Some(());
    }
    quote(&formula::decode(context, tokens, b"", first).ok()?, out);
    Some(())
}

fn hex(bytes: &[u8], out: &mut String) {
    comma(out);
    out.push('"');
    crate::xls_text::hex(bytes, out);
    out.push('"');
}

/// The rules of a sheet, each as the text of an array
#[derive(Default)]
pub struct Rules {
    pub validations: String,
    /// `["group",id,ranges]`, and after each its rules
    pub conditions: String,
    areas: HashMap<u16, Area>,
    /// the group of the next rule
    now: Option<u16>,
    /// how many rules the groups should have and do not
    pub missing: usize,
    /// and the last one of them
    expected: usize,
}

impl Rules {
    /// `[flags,promptTitle,errorTitle,prompt,error,ranges,[[formula,formula]]]`. False if it is lost
    pub fn validation(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        budget.spend(RULE_SIZE + r.data.len() * 3)?;
        let from = self.validations.len();
        let bytes = r.whole(0);
        let is_good = validation(context, &bytes, &mut self.validations, budget)?;
        if !is_good {
            self.validations.truncate(from);
        }
        Ok(is_good)
    }

    pub fn group(&mut self, r: &Record, is_new: bool, budget: &mut Budget) -> Result<()> {
        budget.spend(RULE_SIZE)?;
        self.now = None;
        let bytes = r.whole(if is_new { 12 } else { 0 });
        let mut bytes = Bytes(&bytes);
        // LibreOffice says how many there are, and then does not write those that it cannot
        self.expected = bytes.u16().unwrap_or(0).into();
        self.missing += self.expected;
        // the number, and the range around all
        let Some(id) = bytes.u16().filter(|_| bytes.take(8).is_some()) else {
            return Ok(());
        };
        let Some(area) = Area::new(&mut bytes, false, budget)? else {
            return Ok(());
        };
        let id = id >> 1;
        self.now = Some(id);
        separate(&mut self.conditions);
        let _ = write!(self.conditions, "[\"group\",{id},");
        area.json(&mut self.conditions);
        self.conditions.push(']');
        self.areas.insert(id, area);
        Ok(())
    }

    /// `["rule",id,kind,operator,[[formula,formula]],look]`, and for a new one also
    /// `priority,flags,template,parameters,values`
    pub fn rule(&mut self, context: &Context, r: &Record, is_new: bool, budget: &mut Budget) -> Result<bool> {
        budget.spend(RULE_SIZE + r.data.len() * 4)?;
        if self.expected > 0 {
            self.expected -= 1;
            self.missing -= 1;
        }
        let Some((id, area)) = self.now.and_then(|id| Some((id, self.areas.get(&id)?))) else {
            return Ok(false);
        };
        let mut out = format!("[\"rule\",{id}");
        let bytes = r.whole(if is_new { 12 } else { 0 });
        let done = if is_new {
            new_rule(context, &mut Bytes(&bytes), area, &mut out, budget)?
        } else {
            old_rule(context, &mut Bytes(&bytes), area, &mut out, budget)?
        };
        if done.is_some() {
            separate(&mut self.conditions);
            self.conditions.push_str(&out);
            self.conditions.push(']');
        }
        Ok(done.is_some())
    }

    /// `["more",id,index,priority,flags,template,parameters,look]`: more about an old rule
    pub fn more(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        budget.spend(RULE_SIZE + r.data.len() * 4)?;
        let bytes = r.whole(12);
        let mut out = String::from("[\"more\"");
        let mut bytes = Bytes(&bytes);
        let (Some(is_new), Some(id)) = (bytes.u32(), bytes.u16()) else {
            return Ok(());
        };
        // here the number has no other bit before it, as in a group
        if is_new != 0 {
            self.now = Some(id);
            self.expected = 0;
        } else if more(&mut bytes, id, &mut out).is_some() {
            separate(&mut self.conditions);
            self.conditions.push_str(&out);
            self.conditions.push(']');
        }
        Ok(())
    }
}

fn separate(out: &mut String) {
    if !out.is_empty() {
        out.push(',');
    }
}

fn validation(context: &Context, bytes: &[u8], out: &mut String, budget: &mut Budget) -> Result<bool> {
    let record = Record::of(bytes);
    let mut reader = record.reader(0);
    let Some(flags) = reader.u32() else {
        return Ok(false);
    };
    separate(out);
    let _ = write!(out, "[{flags}");
    for _ in 0..4 {
        out.push(',');
        // a text that is not there is a character with nothing in it
        match long_text(&mut reader) {
            Some(text) => quote(if text == "\0" { "" } else { &text }, out),
            None => return Ok(false),
        }
    }
    let mut rest = Bytes(reader.now);
    let formulas: Option<Vec<&[u8]>> = (0..2)
        .map(|_| {
            let size = rest.u16()?;
            rest.take(2)?;
            rest.take(usize::from(size))
        })
        .collect();
    let (Some(formulas), Some(area)) = (formulas, Area::new(&mut rest, true, budget)?) else {
        return Ok(false);
    };
    out.push(',');
    area.json(out);
    let done = area.formulas(context, [formulas[0], formulas[1]], out, budget)?;
    out.push(']');
    Ok(done.is_some())
}

fn long_text(reader: &mut Reader) -> Option<String> {
    let count = usize::from(reader.u16()?);
    let mut text = String::new();
    let flags = reader.u8()?;
    reader.wide(count, flags & 1 != 0, &mut text)?;
    Some(text)
}

fn old_rule(context: &Context, bytes: &mut Bytes, area: &Area, out: &mut String, budget: &mut Budget) -> Result<Option<()>> {
    let mut parts = || {
        let (kind, operator) = (bytes.u8()?, bytes.u8()?);
        let (one, two) = (usize::from(bytes.u16()?), usize::from(bytes.u16()?));
        let look = bytes.take(bytes.0.len().checked_sub(one + two)?)?;
        Some((kind, operator, look, [bytes.take(one)?, bytes.take(two)?]))
    };
    let Some((kind, operator, look, tokens)) = parts() else {
        return Ok(None);
    };
    let _ = write!(out, ",{kind},{operator}");
    let done = area.formulas(context, tokens, out, budget)?;
    hex(look, out);
    Ok(done)
}

/// how the cells look, or nothing
fn look<'a>(bytes: &mut Bytes<'a>) -> Option<&'a [u8]> {
    let size = bytes.u32()? as usize;
    if size == 0 {
        bytes.take(2)?;
    }
    bytes.take(size)
}

fn new_rule(context: &Context, bytes: &mut Bytes, area: &Area, out: &mut String, budget: &mut Budget) -> Result<Option<()>> {
    let mut parts = || {
        let (kind, operator) = (bytes.u8()?, bytes.u8()?);
        let (one, two) = (usize::from(bytes.u16()?), usize::from(bytes.u16()?));
        let look = look(bytes)?;
        Some((kind, operator, look, [bytes.take(one)?, bytes.take(two)?]))
    };
    let Some((kind, operator, look, tokens)) = parts() else {
        return Ok(None);
    };
    let _ = write!(out, ",{kind},{operator}");
    if area.formulas(context, tokens, out, budget)?.is_none() {
        return Ok(None);
    }
    hex(look, out);
    Ok(values(context, bytes, kind, area.firsts[0], out))
}

/// what comes after the formulas
fn values(context: &Context, bytes: &mut Bytes, kind: u8, first: (u16, u16), out: &mut String) -> Option<()> {
    // when it is active
    bytes.sized()?;
    let (flags, priority, template) = (bytes.u8()?, bytes.u16()?, bytes.u16()?);
    let _ = write!(out, ",{priority},{flags},{template}");
    let size = usize::from(bytes.u8()?);
    hex(bytes.take(size)?, out);
    match kind {
        3 => {
            bytes.take(3)?;
            let (count, colors) = (bytes.u8()?, bytes.u8()?);
            let _ = write!(out, ",[{}", bytes.u8()?);
            for _ in 0..count {
                value(context, bytes, first, out)?;
                bytes.take(8)?;
            }
            for _ in 0..colors {
                bytes.take(8)?;
                hex(bytes.take(16)?, out);
            }
        }
        4 => {
            bytes.take(3)?;
            let _ = write!(out, ",[{},{},{}", bytes.u8()?, bytes.u8()?, bytes.u8()?);
            hex(bytes.take(16)?, out);
            value(context, bytes, first, out)?;
            value(context, bytes, first, out)?;
        }
        5 => {
            bytes.take(3)?;
            let _ = write!(out, ",[{},{}", bytes.u8()?, bytes.u16()?);
        }
        6 => {
            bytes.take(3)?;
            let count = bytes.u8()?;
            let _ = write!(out, ",[{},{}", bytes.u8()?, bytes.u8()?);
            for _ in 0..count {
                value(context, bytes, first, out)?;
                let _ = write!(out, ",{}", bytes.u8()?);
                bytes.take(4)?;
            }
        }
        _ => out.push_str(",["),
    }
    out.push(']');
    Some(())
}

/// Where a color or an icon starts: `[kind,formula,number]`
fn value(context: &Context, bytes: &mut Bytes, first: (u16, u16), out: &mut String) -> Option<()> {
    let kind = bytes.u8()?;
    let tokens = bytes.sized()?;
    let _ = write!(out, ",[{kind}");
    text(context, tokens, first, out)?;
    // the least and the most have no number
    if tokens.is_empty() && kind != 2 && kind != 3 {
        let number = bytes.f64()?;
        let _ = write!(out, ",{}", if number.is_finite() { number } else { 0.0 });
    }
    out.push(']');
    Some(())
}

fn more(bytes: &mut Bytes, id: u16, out: &mut String) -> Option<()> {
    let index = bytes.u16()?;
    bytes.take(1)?;
    let (template, priority, flags, has_look) = (bytes.u8()?, bytes.u16()?, bytes.u8()?, bytes.u8()?);
    let look = if has_look != 0 { look(bytes)? } else { b"" };
    let size = usize::from(bytes.u8()?);
    let _ = write!(out, ",{id},{index},{priority},{flags},{template}");
    hex(bytes.take(size)?, out);
    hex(look, out);
    Some(())
}
