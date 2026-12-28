//! What an OBJ record of an .xls says about a form control, like a button or a list. MS-XLS 2.4.181.
//! lib/xls/controls.js gets it as JSON.
use crate::kinds::Result;
use crate::xls::Budget;
use crate::xls_drawing::formula;
use crate::xls_formula::Context;
use crate::xls_records::{Reader, Record};
use crate::xls_text::quote;
use std::fmt::Write;

/// about what an item of a list needs in JavaScript
const ITEM_SIZE: usize = 200;

pub fn is_control(kind: u16) -> bool {
    kind == 7 || (0x0b..=0x14).contains(&kind)
}

fn numbers<T: std::fmt::Display>(out: &mut String, name: &str, list: impl IntoIterator<Item = T>) {
    let _ = write!(out, ",\"{name}\":[");
    for (i, number) in list.into_iter().enumerate() {
        let _ = write!(out, "{}{number}", if i > 0 { "," } else { "" });
    }
    out.push(']');
}

/// a formula, or null for one that is not known
fn reference(out: &mut String, name: &str, text: Option<String>) {
    let _ = write!(out, ",\"{name}\":");
    match text {
        Some(text) => quote(&text, out),
        None => out.push_str("null"),
    }
}

/// The control as an object of JSON, and how many of the records after this one it needs
pub fn control(context: &Context, record: &Record, budget: &mut Budget) -> Result<(String, usize)> {
    let mut out = String::from("{\"type\":");
    let _ = write!(out, "{}", record.u16(4).unwrap_or(0));
    let mut used = 0;
    let mut at = 0;
    let mut parts = 0;
    while let (Some(kind), Some(size)) = (record.u16(at), record.u16(at + 2)) {
        parts += 1;
        if kind == 0 || parts > 32 {
            break;
        }
        let word = |i: usize| record.u16(at + 4 + i * 2).unwrap_or(0);
        let number = |i: usize| word(i) as i16;
        match (kind, size) {
            // the cell that has the value
            (0x0e | 0x14, 1..) => {
                let text = formula(context, record, at + 4, budget)?;
                reference(&mut out, "link", text);
            }
            // LibreOffice gives another number to the second of these
            (0x12, _) | (0x0a, 8) => numbers(&mut out, "check", [word(0), word(3), word(1)]),
            (0x0f, _) => numbers(&mut out, "box", [word(2), word(0)]),
            (0x10, _) => numbers(&mut out, "edit", [word(0), word(1), word(2), word(3)]),
            (0x11, _) => numbers(&mut out, "radio", [word(0), word(1)]),
            (0x0c, _) => numbers(&mut out, "scroll", (2..10).map(number)),
            // its size is not true, and it is the last one
            (0x13, 1..) => {
                let mut reader = record.reader(at + 4);
                let text = &mut String::new();
                let whole = list(context, record, at + 4, &mut reader, text, budget)?;
                out.push_str(text);
                match whole {
                    Some(()) => used = record.more().len() - reader.left(),
                    None => out.push_str(",\"isCut\":true"),
                }
                break;
            }
            _ => {}
        }
        at += 4 + usize::from(size);
    }
    out.push('}');
    budget.spend(out.len())?;
    Ok((out, used))
}

/// The items of a list and those that are selected. Nothing if it is cut
fn list(
    context: &Context,
    record: &Record,
    at: usize,
    reader: &mut Reader,
    out: &mut String,
    budget: &mut Budget,
) -> Result<Option<()>> {
    let Some(size) = reader.u16() else {
        return Ok(None);
    };
    if size > 0 {
        reference(out, "range", formula(context, record, at + 2, budget)?);
    }
    let mut take = || {
        reader.skip(usize::from(size))?;
        Some([reader.u16()?, reader.u16()?, reader.u16()?, reader.u16()?])
    };
    let Some([count, selected, flags, edit]) = take() else {
        return Ok(None);
    };
    numbers(out, "list", [count, selected, flags, edit]);
    if record.u16(4) == Some(0x14) {
        let mut drop = || Some([reader.u16()?, reader.u16()?, reader.u16()?]);
        let Some(words) = drop() else {
            return Ok(None);
        };
        numbers(out, "drop", words);
        // what it shows now, with a byte more if its size is odd
        let Some(size) = string(reader, &mut String::new()) else {
            return Ok(None);
        };
        if size % 2 == 1 && reader.skip(1).is_none() {
            return Ok(Some(()));
        }
    }
    if flags & 2 != 0 {
        out.push_str(",\"items\":[");
        for i in 0..count {
            let mut text = String::new();
            let there = string(reader, &mut text).is_some();
            budget.spend(ITEM_SIZE + text.len())?;
            if there {
                out.push_str(if i > 0 { "," } else { "" });
                quote(&text, out);
            } else {
                out.push(']');
                return Ok(None);
            }
        }
        out.push(']');
    }
    if flags & 0x30 != 0 {
        let mut all = Vec::new();
        for i in 1..=count {
            match reader.u8() {
                Some(0) => {}
                Some(_) => all.push(i),
                None => return Ok(None),
            }
        }
        budget.spend(all.len() * 16)?;
        numbers(out, "selected", all);
    }
    Ok(Some(()))
}

/// A text with its length, and how many bytes it has
fn string(reader: &mut Reader, out: &mut String) -> Option<usize> {
    let count = usize::from(reader.u16()?);
    let wide = reader.u8()? & 1 != 0;
    reader.wide(count, wide, out)?;
    Some(3 + if wide { count * 2 } else { count })
}
