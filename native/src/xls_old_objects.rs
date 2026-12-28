//! The objects of Excel 5.0 and 95, that have no OfficeArt: all about one is in its OBJ record. Some
//! programs still write them in a workbook of Excel 97. The Developer's Kit of Office 97 has them
//! under "OBJ: Describes a Graphic Object", with places that count the four bytes before the data.
//!
//! lib/xls/old-objects.js makes of them what the other shapes are.
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_cfb::u16_at;
use crate::xls_drawing::{bitmap, formula, Medium, LINE_SIZE, MAX_DEPTH, NUMBER_SIZE, RUN_SIZE, SHAPE_SIZE};
use crate::xls_embedded::{self as embedded, Embedded, Stores};
use crate::xls_formula::Context;
use crate::xls_records::{Known, Record};
use crate::xls_text::quote;
use std::fmt::Write;

const GROUP: u16 = 0;
const LINE: u16 = 1;
const ARC: u16 = 4;
const CHART: u16 = 5;
const TEXT: u16 = 6;
const PICTURE: u16 = 8;
const POLYGON: u16 = 9;
const BUTTON: u16 = 7;
const CHECK: u16 = 0x0b;
const RADIO: u16 = 0x0c;
const EDIT: u16 = 0x0d;
const LABEL: u16 = 0x0e;
const FRAME: u16 = 0x0f;
const SPIN: u16 = 0x10;
const SCROLL: u16 = 0x11;
const LIST: u16 = 0x12;
const GROUP_BOX: u16 = 0x13;
const DROP: u16 = 0x14;
/// as one of Excel 97 has it: it is filled, and it has a line
const FILLED: u16 = 0x6000;

/// One of Excel 97 starts with a part that has this number and this size
pub fn is_old(record: &Record) -> bool {
    record.u16(0) != Some(0x15) || record.u16(2) != Some(0x12)
}

/// Those of one drawing
#[derive(Default)]
pub struct OldObjects {
    /// they are one after another, and those in a group are in it
    json: String,
    /// for each group that is not at its end, the number of the object that comes after it
    groups: Vec<u16>,
    /// the last one goes on: the kind of it
    last: Option<u16>,
    /// where the last one starts
    start: usize,
    /// if it is the background of the sheet, and not a picture in it
    is_background: bool,
    seen: i32,
    /// what is not read, as for `NotRead`
    pub lost: Vec<&'static str>,
}

impl OldObjects {
    fn end(&mut self) {
        if self.last.take().is_some_and(|kind| kind != GROUP) {
            self.json.push('}');
        }
    }

    pub fn add(&mut self, context: &Context, record: &Record, stores: &Stores, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<()> {
        budget.spend(SHAPE_SIZE)?;
        self.seen += 1;
        self.end();
        let (Some(kind), Some(id)) = (record.u16(4), record.u16(6)) else {
            self.lost.push("shapes");
            return Ok(());
        };
        if let Some(at) = self.groups.iter().position(|next| *next == id) {
            (at..self.groups.len()).for_each(|_| self.json.push_str("]}"));
            self.groups.truncate(at);
        }
        let lost = match kind {
            // a comment is in its cell once more, and Excel makes the arrow of a filter again
            0x19 => return Ok(()),
            DROP if is_arrow(record) => return Ok(()),
            GROUP..=POLYGON | CHECK..=DROP => "",
            _ => "shapes",
        };
        if !lost.is_empty() {
            self.lost.push(lost);
            return Ok(());
        }
        if kind == GROUP && self.groups.len() == MAX_DEPTH {
            // those in it are in the group around it
            self.lost.push("shapes");
            return Ok(());
        }
        let from = self.json.len();
        self.start = from;
        if from > 0 && !self.json.ends_with('[') {
            self.json.push(',');
        }
        let whole = record.whole(0);
        budget.spend(whole.len())?;
        let is_inside = !self.groups.is_empty();
        let is_read = object(context, record, &Record::of(&whole), kind, is_inside, &mut self.json, budget)?;
        let Some(source) = is_read else {
            self.json.truncate(from);
            self.lost.push(if is_control(kind) { "formControls" } else { "shapes" });
            return Ok(());
        };
        if let Some(source) = source {
            source.json(stores, &mut self.json, media, budget)?;
        }
        budget.spend(self.json.len() - from)?;
        if kind == CHART {
            let _ = write!(self.json, ",\"object\":{}", self.number());
        }
        if kind == GROUP {
            self.json.push_str(",\"children\":[");
            self.groups.push(record.u16(34 + 4).unwrap_or(0));
        }
        self.last = Some(kind);
        self.is_background = kind == PICTURE && self.json[from..].contains("\"props\":[[896,\"__BkgndObj\"],[959,");
        Ok(())
    }

    /// The image of the picture before this record. It goes to `media`, but for the background of the
    /// sheet, that is the result
    pub fn image(&mut self, record: &Record, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<Option<Medium>> {
        if self.last != Some(PICTURE) {
            return Ok(None);
        }
        let Some(image) = image(record, budget)? else {
            // the picture stays without one, and that gives a warning
            self.end();
            return Ok(None);
        };
        if self.is_background {
            self.json.truncate(self.start);
            self.last = None;
            return Ok(Some(image));
        }
        let _ = write!(self.json, ",\"medium\":{}", media.len());
        media.push(image);
        self.end();
        Ok(None)
    }

    /// The number of the last one. Those of Excel 97 are not less than zero, and -1 is none
    pub fn number(&self) -> i32 {
        -1 - self.seen
    }

    /// The points of the polygon before this record
    pub fn points(&mut self, record: &Record, budget: &mut Budget) -> Result<()> {
        if self.last != Some(POLYGON) {
            return Ok(());
        }
        let bytes = record.whole(0);
        budget.spend(bytes.len() / 2 * NUMBER_SIZE)?;
        let numbers = bytes.chunks_exact(4).flat_map(|point| [u16_at(point, 0), u16_at(point, 2)]).flatten();
        add(&mut self.json, "points", numbers);
        self.end();
        Ok(())
    }

    /// All of them, with commas between them
    pub fn finish(&mut self) -> &str {
        self.end();
        self.groups.drain(..).for_each(|_| self.json.push_str("]}"));
        &self.json
    }
}

/// What is in an IMDATA record, as a file of its own. Nothing if it is of a kind that is not known
fn image(record: &Record, budget: &mut Budget) -> Result<Option<Medium>> {
    let (Some(format), Some(system), Some(size)) = (record.u16(0), record.u16(2), record.u32(4)) else {
        return Ok(None);
    };
    let mut bytes = record.whole(8);
    bytes.truncate(size as usize);
    budget.spend(bytes.len() * 2)?;
    Ok(match (format, system) {
        (2, 2) => pict(&bytes).map(|data| Medium { extension: "pict", data }),
        (2, _) => metafile(&bytes).map(|data| Medium { extension: "wmf", data }),
        (9, _) => bitmap(&bytes).map(|data| Medium { extension: "bmp", data }),
        _ => None,
    })
}

/// A picture of a Macintosh: a size, a box, and the first or the second version
fn pict(bytes: &[u8]) -> Option<Vec<u8>> {
    if !matches!(bytes.get(10..12)?, [0x11, 1] | [0, 0x11]) {
        return None;
    }
    // the first bytes of the file have nothing in them
    let mut data = vec![0; 512];
    data.extend_from_slice(bytes);
    Some(data)
}

/// The picture comes after its size, and a file needs that at its start
fn metafile(bytes: &[u8]) -> Option<Vec<u8>> {
    let data = bytes.get(8..)?;
    if !matches!(u16_at(data, 0)?, 1 | 2) || u16_at(data, 2)? != 9 {
        return None;
    }
    let sides = [u16_at(bytes, 2)?, u16_at(bytes, 4)?];
    // in 1/100 of a millimeter. A size that is not one gets 1 inch
    let [wide, high] = if sides.iter().all(|side| (1..0x8000).contains(side)) { sides } else { [2540; 2] };
    let mut words = vec![0xcdd7, 0x9ac6, 0, 0, 0, wide, high, 2540, 0, 0];
    words.push(words.iter().fold(0, |sum, word| sum ^ word));
    let mut out: Vec<u8> = words.into_iter().flat_map(u16::to_le_bytes).collect();
    out.extend_from_slice(data);
    Some(out)
}

/// The arrow of a filter. A list that the user put there shows what is selected
fn is_arrow(record: &Record) -> bool {
    let style = || {
        let mut at = 110;
        if record.u16(30)? > 0 {
            at += 1 + usize::from(record.u8(at)?);
            at += at % 2;
        }
        // the macro, the cell and the items
        for _ in 0..3 {
            at += 2 + usize::from(record.u16(at)?);
        }
        record.u16(at + 8)
    };
    record.u16(8).is_some_and(|flags| flags & 0x8000 != 0) || style().is_some_and(|style| style & 3 == 2)
}

fn add<T: std::fmt::Display>(out: &mut String, name: &str, numbers: impl IntoIterator<Item = T>) {
    let _ = write!(out, ",\"{name}\":[");
    for (i, number) in numbers.into_iter().enumerate() {
        let _ = write!(out, "{}{number}", if i > 0 { "," } else { "" });
    }
    out.push(']');
}

/// What Excel 97 has in the flags: if it is locked (1), and if it is printed (16)
fn flags_of(old: u16) -> u16 {
    (old >> 4) & 1 | (old >> 6) & 16
}

/// How it moves with the cells: 0 with its size, 2 only its place, and 3 not
fn moves_of(old: u16) -> u16 {
    match old & 6 {
        0 => 3,
        4 => 2,
        _ => 0,
    }
}

/// Without its last `}`, and with what a picture is from. Nothing if it is cut
fn object(
    context: &Context,
    record: &Record,
    whole: &Record,
    kind: u16,
    is_inside: bool,
    out: &mut String,
    budget: &mut Budget,
) -> Result<Option<Option<Embedded>>> {
    let mut words = [0; 10];
    for (i, word) in words.iter_mut().enumerate() {
        match whole.u16(8 + i * 2) {
            Some(value) => *word = value,
            None => return Ok(None),
        }
    }
    let flags = words[0];
    let is_control = is_control(kind);
    // what each kind has before its name
    let fixed = match kind {
        GROUP => 56,
        LINE => 42,
        CHART => 62,
        TEXT | BUTTON | EDIT | LABEL | FRAME => 70,
        SPIN | SCROLL => 64,
        CHECK => 76,
        GROUP_BOX => 82,
        LIST | RADIO => 88,
        DROP => 110,
        PICTURE => 60,
        POLYGON => 66,
        _ => 44,
    };
    // the short charts of some programs have no more than the place
    if kind != CHART && whole.data.len() < fixed {
        return Ok(None);
    }
    let bytes = |from: usize| (from..from + 4).map(|at| whole.u8(at).unwrap_or(0));
    let word = |at: usize| whole.u16(at).unwrap_or(0);

    let mut at = fixed;
    let mut name = String::new();
    let mut is_known = true;
    if whole.u16(30).unwrap_or(0) > 0 && whole.data.len() > at {
        let size = usize::from(whole.data[at]);
        match whole.reader(at + 1).narrow(size, &context.page, &mut name) {
            Some(known) => is_known = known == Known::Yes,
            None => name.clear(),
        }
        at += 1 + size;
        at += at % 2;
    }
    // those of a control that has more formulas have their size before them
    let macro_size = if !is_control || is_text(kind) {
        usize::from(words[9])
    } else {
        at += 2;
        usize::from(word(at - 2))
    };
    let action = if macro_size > 0 { formula(context, whole, at, budget)? } else { None };
    at += macro_size;

    // the color and the line that Excel picks, as Excel 97 says it
    let picks = |at: usize, bit: u16| if kind == PICTURE && word(at) & 0x100 != 0 { bit } else { 0 };
    let new_flags = flags_of(flags) | picks(36, 0x2000) | picks(40, 0x4000) | if is_control { FILLED } else { 0 };
    let _ = write!(out, "{{\"kind\":{kind},\"id\":{},\"flags\":{new_flags}", word(6));
    // what Excel 97 has in parts: a macro, and what the picture is from
    let has_source = kind == PICTURE && word(50) > 0;
    let place = (at, usize::from(word(50)));
    let source = if has_source { embedded::old(context, whole, place, word(54), word(44), budget)? } else { None };
    add(out, "has", [(macro_size > 0).then_some(4), has_source.then_some(9)].iter().flatten());
    out.push_str(",\"props\":[");
    if !name.is_empty() {
        out.push_str("[896,");
        quote(&name, out);
        out.push(']');
    }
    if flags & 0x100 != 0 {
        let comma = if name.is_empty() { "" } else { "," };
        let _ = write!(out, "{comma}[959,{}]", 0x20002);
    }
    out.push(']');
    if let Some(action) = action {
        out.push_str(",\"action\":");
        quote(&action, out);
    }
    // the place of one in a group is in cells too
    add(out, if is_inside { "cells" } else { "anchor" }, std::iter::once(&moves_of(flags)).chain(&words[1..9]));

    if kind == TEXT || is_text(kind) {
        is_known &= text(context, record, whole, at, out, budget)?;
    }
    if is_control {
        is_known &= control(context, whole, kind, at, out, budget)?;
    }
    out.push_str(",\"old\":{\"isKnown\":");
    let _ = write!(out, "{is_known}");
    match kind {
        GROUP | CHART => {}
        // all those of a kind look the same
        _ if is_control => {}
        LINE => {
            add(out, "line", bytes(34));
            let _ = write!(out, ",\"ends\":{},\"start\":{}", word(38), word(40) & 0xff);
        }
        _ => {
            add(out, "fill", bytes(34));
            add(out, "line", bytes(38));
            // an arc has here which quarter it is
            let _ = match kind {
                ARC => write!(out, ",\"start\":{}", word(42) & 0xff),
                POLYGON => write!(out, ",\"frame\":{},\"state\":{}", word(42), word(44)),
                _ => write!(out, ",\"frame\":{}", word(42)),
            };
        }
    }
    out.push('}');
    Ok(Some(source))
}

fn is_control(kind: u16) -> bool {
    kind == BUTTON || (CHECK..=DROP).contains(&kind)
}

/// if its text is in the same place as that of a box
fn is_text(kind: u16) -> bool {
    matches!(kind, BUTTON | LABEL | FRAME)
}

/// What a control does, as in xls_controls.rs. `at` is after its macro. False if its text is not known
fn control(context: &Context, whole: &Record, kind: u16, at: usize, out: &mut String, budget: &mut Budget) -> Result<bool> {
    let mut is_known = true;
    let word = |at: usize| whole.u16(at).unwrap_or(0);
    let mut end = at;
    let mut json = String::new();
    // a formula with its size before it
    let mut reference = |name: &str, at: &mut usize, budget: &mut Budget| -> Result<()> {
        let size = usize::from(word(*at));
        if size > 0 {
            let text = formula(context, whole, *at + 2, budget)?;
            let _ = write!(json, ",\"{name}\":");
            match text {
                Some(text) => quote(&text, &mut json),
                None => json.push_str("null"),
            }
        }
        *at += 2 + size;
        Ok(())
    };
    if matches!(kind, CHECK | RADIO | SPIN..=LIST | DROP) {
        reference("link", &mut end, budget)?;
    }
    if matches!(kind, LIST | DROP) {
        reference("range", &mut end, budget)?;
    }
    if matches!(kind, CHECK | RADIO | GROUP_BOX | EDIT) {
        let count = usize::from(word(end));
        let letters = whole.data.get(end + 2..end + 2 + count).unwrap_or(b"");
        let mut text = String::new();
        let known = Record::of(letters).reader(0).narrow(letters.len(), &context.page, &mut text);
        is_known = letters.len() == count && known == Some(Known::Yes);
        let lines = letters.iter().filter(|byte| matches!(byte, b'\n' | b'\r')).count();
        budget.spend(text.len() + lines * LINE_SIZE)?;
        out.push_str(",\"text\":");
        quote(&text, out);
        let _ = write!(out, ",\"textFlags\":{}", word(54));
        end += 2 + count;
        end += end % 2;
    }
    let numbers = |from: usize, order: &[usize]| order.iter().map(|i| word(from + i * 2)).collect::<Vec<_>>();
    if matches!(kind, SPIN..=LIST | DROP) {
        add(&mut json, "scroll", numbers(48, &[0, 1, 2, 3, 4, 5, 6, 7]).into_iter().map(|number| number as i16));
    }
    let size = match kind {
        CHECK | RADIO => {
            add(&mut json, "check", numbers(end, &[0, 3, 1]));
            if kind == RADIO {
                add(&mut json, "radio", numbers(end, &[4, 5]));
            }
            if kind == RADIO { 12 } else { 8 }
        }
        GROUP_BOX => {
            add(&mut json, "box", numbers(end, &[2, 0]));
            6
        }
        EDIT => {
            add(&mut json, "edit", numbers(end, &[0, 1, 2, 3]));
            8
        }
        LIST => {
            let list = numbers(end, &[0, 1, 2, 3]);
            let count = if list[2] & 0x30 == 0 { 0 } else { usize::from(list[0]) };
            add(&mut json, "list", list);
            let marks = whole.data.get(end + 8..).unwrap_or(b"");
            budget.spend(count.min(marks.len()) * 16)?;
            if count > 0 {
                let selected = marks.iter().take(count).enumerate().filter(|(_, mark)| **mark != 0);
                add(&mut json, "selected", selected.map(|(i, _)| i + 1));
            }
            8 + count
        }
        DROP => {
            // the third one has no meaning for these
            add(&mut json, "list", [word(end), word(end + 2), word(end + 4), 0]);
            add(&mut json, "drop", numbers(end + 8, &[0, 1, 2]));
            14
        }
        BUTTON => {
            add(out, "button", numbers(64, &[0, 1]));
            0
        }
        _ => 0,
    };
    budget.spend(json.len())?;
    let is_cut = end + size > whole.data.len();
    let _ = write!(out, ",\"control\":{{\"type\":{kind}{json}{}}}", if is_cut { ",\"isCut\":true" } else { "" });
    Ok(is_known)
}

/// The text of a box, with the cell that it is from and its fonts. False if a part of it is not known
fn text(
    context: &Context,
    record: &Record,
    whole: &Record,
    at: usize,
    out: &mut String,
    budget: &mut Budget,
) -> Result<bool> {
    let word = |at: usize| usize::from(whole.u16(at).unwrap_or(0));
    let kind = whole.u16(4).unwrap_or(0);
    let bytes = whole.data;
    let (count, mut runs_size) = (word(44), word(48));
    let link_size = if kind == TEXT { word(60) } else { 0 };
    if runs_size == 0 && matches!(kind, LABEL | FRAME) {
        // the font of these is there also if nothing says so
        runs_size = bytes.len().saturating_sub(at + count + count % 2).min(16);
    }
    let mut is_known = true;

    // after the text come the formula of its cell and its fonts
    let after = at + count;
    let link_at = after + after % 2;
    let runs_at = link_at + link_size;
    let is_end = |runs: &[u8]| runs.len() >= 8 && u16_at(runs, runs.len() - 8) == Some(count as u16);
    let mut letters = bytes.get(at..after).unwrap_or(b"").to_vec();
    let mut runs = bytes.get(runs_at..runs_at + runs_size).unwrap_or(b"");
    if runs_size > 0 && !is_end(runs) {
        // if only the text does not have place in the record, the fonts are at the end of it, and
        // the text goes on in the next one
        let end = record.data.len();
        let other = end.checked_sub(runs_size).filter(|from| *from >= at && *from < after);
        match other.map(|from| (from, &bytes[from..end])).filter(|(_, other)| is_end(other)) {
            Some((from, other)) => {
                runs = other;
                letters = bytes[at..from].iter().chain(&bytes[end..]).take(count).copied().collect();
            }
            None => {
                runs = b"";
                is_known = false;
            }
        }
    }
    is_known &= letters.len() == count;

    let mut text = String::new();
    let long = Record::of(&letters);
    is_known &= long.reader(0).narrow(letters.len(), &context.page, &mut text) == Some(Known::Yes);
    let lines = letters.iter().filter(|byte| matches!(byte, b'\n' | b'\r')).count();
    budget.spend(text.len() + lines * LINE_SIZE + runs.len() / 8 * RUN_SIZE)?;
    out.push_str(",\"text\":");
    quote(&text, out);
    let _ = write!(out, ",\"textFlags\":{},\"textRotation\":{}", word(54), word(56));
    if runs.is_empty() {
        // the font of a text that has no other
        add(out, "runs", [0, word(50), count, 0]);
    } else {
        add(out, "runs", runs.chunks_exact(8).flat_map(|run| [u16_at(run, 0), u16_at(run, 2)]).flatten());
    }
    if link_size > 0 {
        out.push_str(",\"link\":");
        match formula(context, whole, link_at, budget)? {
            Some(link) => quote(&link, out),
            None => out.push_str("null"),
        }
    }
    Ok(is_known)
}
