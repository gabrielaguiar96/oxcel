//! An .xls. ../xls.rs reads it, and here is only what makes rows of it. As lib/xls/workbook.js
use crate::kinds::{refuse, Fail, MaxFilled, Result};
use crate::limits::Counter;
use crate::package::{look_of, Book, Look, SheetOf};
use crate::read::Limits;
use crate::sheet::{Area, Maker, Sheet};
use crate::xls::{self, Dates, Wish};
use crate::xlsx::choose;
use crate::{File, Request};
use std::collections::HashMap;

/// The longest string of JavaScript. See lib/engine/limits.js
const MAX_TEXT: usize = 0x1fff_ffe8;
const STATES: [&str; 3] = ["visible", "hidden", "veryHidden"];
/// What a cell may lack, or the name of a sheet
const OF_CELLS: [&str; 3] = ["styles", "mergedCells", "sheetNames"];

/// The formats that a file does not have to say. Some of them change with its country. As lib/xls/formats.js
fn usual_look(id: u16, country: u16) -> Look {
    let is_time = match country {
        81 | 82 => matches!(id, 32 | 33),
        86 => matches!(id, 32..=35 | 55 | 56),
        886 | 852 => matches!(id, 32..=35 | 52 | 53 | 55 | 56),
        _ => false,
    };
    match id {
        18..=21 | 45..=47 => Look::Time,
        _ if is_time => Look::Time,
        14..=17 | 22 | 27..=36 | 50..=58 => Look::Day,
        _ => Look::Number,
    }
}

/// A format cut in pieces: a text in quotes, something in brackets, a character that only fills, and the others
fn pieces(format: &str) -> Vec<&str> {
    let mut list = Vec::new();
    let mut rest = format;
    while let Some(first) = rest.chars().next() {
        let until = |end: char| rest[1..].find(end).map_or(rest.len(), |at| at + 2);
        let starts = |word: &str| rest.get(..word.len()).is_some_and(|start| start.eq_ignore_ascii_case(word));
        let length = match first {
            '"' => until('"'),
            '[' => until(']'),
            '\\' | '_' | '*' => 1 + rest[1..].chars().next().map_or(0, char::len_utf8),
            _ => match ["general", "am/pm", "a/p", "e+", "e-"].iter().find(|word| starts(word)) {
                Some(word) => word.len(),
                None => first.len_utf8(),
            },
        };
        let (piece, after) = rest.split_at(length);
        list.push(piece);
        rest = after;
    }
    list
}

/// `[h]`, `[mm]` or `[SS]`
fn is_duration(piece: &str) -> bool {
    let inner = piece.strip_prefix('[').and_then(|piece| piece.strip_suffix(']')).unwrap_or_default().as_bytes();
    let first = inner.first().map_or(0, u8::to_ascii_lowercase);
    matches!(first, b'h' | b'm' | b's') && inner.iter().all(|byte| byte.eq_ignore_ascii_case(&first))
}

fn has_date(section: &[&str]) -> bool {
    // the digits after a point may be a part of a second: ss.00
    let mut is_after_point = false;
    let mut has_digits = false;
    for piece in section {
        let is_digit = matches!(*piece, "0" | "#" | "?");
        is_after_point = *piece == "." || (is_after_point && is_digit);
        has_digits |= is_digit && !is_after_point;
    }
    let is_one_of = |piece: &str, letters: &str| {
        piece.len() == 1 && letters.contains(piece.to_ascii_lowercase().as_str())
    };
    let has = |test: &dyn Fn(&str) -> bool| section.iter().any(|piece| test(piece));
    !has_digits
        && (has(&is_duration)
            || has(&|piece| is_one_of(piece, "ymdhs"))
            || has(&|piece| piece.eq_ignore_ascii_case("am/pm") || piece.eq_ignore_ascii_case("a/p"))
            || (has(&|piece| is_one_of(piece, "gebna")) && !has(&|piece| piece == "@")))
}

/// What a number is with a format of the file. Only the first part of it says if it is a date
fn own_look(format: &str) -> Look {
    let pieces = pieces(format);
    let sections: Vec<&[&str]> = pieces.split(|piece| *piece == ";").collect();
    if !has_date(sections[0]) {
        return Look::Number;
    }
    let mut out = String::new();
    for (i, section) in sections.iter().enumerate() {
        if i > 0 {
            out.push(';');
        }
        let is_date = has_date(section);
        for piece in *section {
            let bytes = piece.as_bytes();
            match bytes[0] {
                // a text, or what is only as wide as a character
                b'"' | b'\\' | b'_' => {}
                _ if piece.len() == 1 && bytes[0].is_ascii_alphabetic() => {
                    let c = char::from(bytes[0]);
                    if is_date {
                        out.push(if matches!(c, 'Y' | 'D' | 'H' | 'S') { c.to_ascii_lowercase() } else { c });
                    }
                }
                _ => out.push_str(piece),
            }
        }
    }
    match look_of(&out) {
        Look::Day => Look::Day,
        _ => Look::Time,
    }
}

/// The styles of the cells are from 1 on, and 0 is none
fn looks_of(dates: &Dates) -> Vec<Look> {
    let own: HashMap<u16, Look> = dates.formats.iter().map(|(id, format)| (*id, own_look(format))).collect();
    let of_styles = dates.of_styles.iter().map(|id| own.get(id).copied().unwrap_or(usual_look(*id, dates.country)));
    std::iter::once(Look::Number).chain(of_styles).collect()
}

fn most(limit: f64) -> usize {
    if limit.is_finite() {
        limit as usize
    } else {
        0
    }
}

pub fn read(request: &Request) -> Result<File> {
    let filled = MaxFilled {
        rows: most(request.limits.rows),
        cols: most(request.limits.cols),
        cells: most(request.limits.cells),
    };
    let limits = Limits {
        max_total: request.max_total as usize,
        max_file: MAX_TEXT,
        filled: Some(filled),
        ..Limits::default()
    };
    let mut only = None;
    if !request.sheets.is_empty() || request.limits.sheets.is_finite() {
        // which they are, before somebody reads the cells
        let (names, _) = xls::sheets(&request.bytes, limits, false)?;
        let mut book = Book { has_others: names.iter().any(|sheet| sheet.kind != 0), ..Book::default() };
        book.sheets = names
            .into_iter()
            .filter(|sheet| sheet.kind == 0)
            .map(|sheet| SheetOf { id: sheet.index, name: sheet.name, state: String::new(), part: 0 })
            .collect();
        choose(&mut book, &request.sheets)?;
        if book.sheets.len() as f64 > request.limits.sheets {
            return Err(Fail::Over("maxSheets"));
        }
        if !request.sheets.is_empty() {
            only = Some(book.sheets.iter().map(|sheet| sheet.id).collect::<Vec<_>>());
        }
    }
    let wish = Wish {
        only: only.as_deref(),
        may_lack: false,
        is_only_cells: true,
    };
    let workbook = xls::read(&request.bytes, limits, wish)?;
    if workbook.lost.iter().any(|what| OF_CELLS.contains(what)) {
        return refuse("damaged");
    }
    let mut book = Book {
        is_1904: workbook.dates.is_1904,
        looks: Some(looks_of(&workbook.dates)),
        ..Book::default()
    };
    book.strings.append(&workbook.strings)?;
    drop(workbook.strings);
    let mut counter = Counter::new(request.limits);
    let mut sheets = Vec::new();
    let mut id = 0;
    for (index, sheet) in workbook.sheets.into_iter().enumerate() {
        if sheet.is_renamed {
            return refuse("another name of a sheet");
        }
        if sheet.kind != 0 || sheet.is_dialog {
            continue;
        }
        id += 1;
        if only.as_ref().is_some_and(|only| !only.contains(&(index as u32))) {
            continue;
        }
        let state = STATES[usize::from(sheet.state) % 3];
        book.sheets.push(SheetOf { id, name: sheet.name, state: state.to_string(), part: 0 });
        counter.sheet();
        let mut own = Sheet::default();
        own.blocks.push(Maker::new(&book, false).make(sheet.cells, &mut counter)?);
        own.merges = sheet
            .merges
            .chunks_exact(4)
            .map(|area| Area { top: area[0], left: area[1], bottom: area[2], right: area[3] })
            .collect();
        own.links = sheet.links.chunks_exact(3).map(|link| (link[0], link[1])).collect();
        own.links.sort_unstable();
        sheets.push(own);
    }
    if sheets.is_empty() {
        return refuse("no worksheet");
    }
    Ok(File { book, sheets })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_format_is_a_day_or_a_time() {
        let is = |format, look| assert!(own_look(format) == look, "{format}");
        ["General", "0.00", "0 \\d\\i\\a\\s", "\"day\"0", "0;dd", "[Red]0", "@ g", ""].map(|f| is(f, Look::Number));
        ["h:mm", "[h]:mm:ss", "mm:ss.00", "[SS]", "d h:mm", "h AM/PM", "e"].map(|f| is(f, Look::Time));
        ["dd/mm/yyyy", "D-MMM", "m\\-d", "yyyy", "[$-409]d\\-mmm;@"].map(|f| is(f, Look::Day));
    }
}
