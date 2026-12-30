// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.
// The start of this was calamine 0.41.0 (src/xls.rs), https://github.com/tafia/calamine. It is
// changed for oxcel.

//! The .xls of Excel 5.0 to 2003 (BIFF5 and BIFF8, MS-XLS) to packed sheets, as `read` makes them.
//! The rest of the workbook goes to lib/xls as JSON, mostly with the numbers that the file has.
//!
//! The file may be hostile. All that comes out of it is counted, so a small file cannot fill the
//! memory, and all that is read more than once has a limit.
use crate::kinds::*;
use crate::read::{self, Limits, Texts};
use crate::xls_cfb::{u16_at, Container, MAGIC};
use crate::xls_chart::Chart;
use crate::xls_drawing::{self as drawing, Drawing, Medium};
use crate::xls_extras::{Extras, Looks};
use crate::xls_filters::Filters;
use crate::xls_embedded::{count_copies, Stores};
use crate::xls_formula::{self as formula, error_text, Context, Why};
use crate::xls_links::Links;
use crate::xls_macros;
use crate::xls_password;
use crate::xls_pivots::{self, Cache, Sources, Views};
use crate::xls_props;
use crate::xls_queries::{self as queries, Queries};
use crate::xls_records::{is_impossible, is_of_cells, is_strange, least, size_of, Known, Reader, Record, Records};
use crate::xls_rules::Rules;
use crate::xls_tables::Tables;
use crate::xls_text::{hex, quote, utf16, CodePage};
use crate::xls_views;
use std::collections::{HashMap, HashSet, VecDeque};
use std::fmt::Write;

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000a;
/// the points of a shape of Excel 5.0
const COORDINATES: u16 = 0x00a9;
/// No record has a higher number. An old program may have one below it that nobody knows
pub const LAST_KIND: u16 = 0x10ff;
/// and the image of a picture
const IMAGE: u16 = 0x007f;
/// as many as an .xlsx has
const MAX_COLS: u16 = 16384;

/// About what each thing needs in memory, here and later in JavaScript
const CELL_SIZE: usize = 32;
const ROW_SIZE: usize = 64;
const MERGED_CELL_SIZE: usize = 200;
const LINK_SIZE: usize = 200;
const SHEET_SIZE: usize = 64 << 10;

#[allow(dead_code)] // `dates` and `lost` are only for oxcel-rows
pub struct Workbook {
    pub meta: String,
    pub strings: Texts,
    /// index of the string, count, and then a position and a font for each run
    pub runs: Vec<u32>,
    pub sheets: Vec<Sheet>,
    /// the pictures that the shapes use
    pub media: Vec<Medium>,
    /// the data of the pivot tables
    pub caches: Vec<Cache>,
    /// a package, as in MS-XLS 2.4.326, or nothing
    pub theme: Vec<u8>,
    /// what an .xlsm has as `vbaProject.bin`, or nothing
    pub macros: Vec<u8>,
    pub signature: Vec<u8>,
    /// XML that a program put in the file: each one, and what is said about it
    pub attached: Vec<Vec<u8>>,
    /// what `meta` says too, for a program without JavaScript
    pub dates: Dates,
    /// the names of what is not read
    pub lost: Vec<&'static str>,
}

/// What says which numbers are dates
#[derive(Default)]
pub struct Dates {
    pub is_1904: bool,
    pub country: u16,
    /// the number formats of the file. Of two with a number, the last one counts
    pub formats: Vec<(u16, String)>,
    /// the number format of each cell format
    pub of_styles: Vec<u16>,
}

#[allow(dead_code)] // what `meta` says too is only for oxcel-rows
pub struct Sheet {
    /// as in `SheetName`
    pub kind: u8,
    /// its place among all the sheets
    pub index: u32,
    pub name: String,
    pub state: u8,
    pub is_dialog: bool,
    /// if the name in the file is another one
    pub is_renamed: bool,
    pub meta: String,
    /// what can be long: the shapes and the comments
    pub more: String,
    pub background: Option<Medium>,
    /// what Windows says about its printer
    pub printer: Vec<u8>,
    /// the pictures of the shapes that Excel 2007 wrote once more
    pub media: Vec<Medium>,
    pub cells: read::Sheet,
    /// position in `cells.rows`, height, flags and style
    pub rows: Vec<u32>,
    /// top, left, bottom, right
    pub merges: Vec<u32>,
    /// row, column, position in the `links` of `meta`
    pub links: Vec<u32>,
}

pub fn damaged<T>(what: &str) -> Result<T> {
    Err(Fail::Damaged(Box::new(Damage {
        what: what.to_string(),
        ..Damage::default()
    })))
}

pub fn need<T>(value: Option<T>, what: &str) -> Result<T> {
    match value {
        Some(value) => Ok(value),
        None => damaged(what),
    }
}

fn damaged_at<T>(what: &str, cell: (u16, u16)) -> Result<T> {
    Err(Fail::Damaged(Box::new(Damage {
        what: what.to_string(),
        cell: Some(cell),
        part: None,
    })))
}

/// The next record. There is always one until the end of a sheet and of the workbook
fn next<'a>(records: &mut Records<'a>, what: &str) -> Result<Record<'a>> {
    let record = records.next();
    need(record, if records.is_broken { "a record has a wrong length" } else { what })
}

fn error<T>(message: &str) -> Result<T> {
    Err(Fail::Error(message.to_string()))
}

/// How much comes out of the file
pub struct Budget {
    file: usize,
    used: usize,
    max: usize,
    max_text: usize,
    filled: Option<Filled>,
}

impl Budget {
    pub fn spend(&mut self, bytes: usize) -> Result<()> {
        self.used = self.used.saturating_add(bytes);
        if self.used > self.max {
            return Err(Fail::TooBig(self.used - self.file));
        }
        Ok(())
    }

    fn push(&mut self, texts: &mut Texts, text: &str) -> Result<f64> {
        self.spend(text.len() + 16)?;
        // JavaScript cannot have a longer string
        if texts.text.len() + text.len() > self.max_text {
            return Err(Fail::TooBig(texts.text.len()));
        }
        Ok(texts.push(text) as f64)
    }
}

/// what is in the file and does not go to the workbook, and how many of it
#[derive(Default)]
pub struct NotRead(Vec<(&'static str, usize)>);

impl NotRead {
    pub fn add(&mut self, what: &'static str, count: usize) {
        match self.0.iter_mut().find(|known| known.0 == what) {
            Some(known) => known.1 += count,
            None if count > 0 => self.0.push((what, count)),
            None => {}
        }
    }

    /// What is damaged is left out, and the rest of the file is there
    pub fn or<T>(&mut self, result: Result<T>, what: &'static str) -> Result<Option<T>> {
        match result {
            Ok(value) => Ok(Some(value)),
            Err(Fail::Damaged(_)) => {
                self.add(what, 1);
                Ok(None)
            }
            Err(other) => Err(other),
        }
    }

    fn json(&self, out: &mut String) {
        out.push_str(",\"notRead\":[");
        for (i, (what, count)) in self.0.iter().enumerate() {
            let _ = write!(out, "{}[\"{what}\",{count}]", if i > 0 { "," } else { "" });
        }
        out.push(']');
    }
}

/// adds `,"name":[1,2]`
pub fn list<T: std::fmt::Display>(out: &mut String, name: &str, numbers: impl IntoIterator<Item = T>) {
    let _ = write!(out, ",\"{name}\":[");
    for (i, number) in numbers.into_iter().enumerate() {
        let _ = write!(out, "{}{number}", if i > 0 { "," } else { "" });
    }
    out.push(']');
}

pub fn words<'r>(record: &'r Record, count: usize) -> impl Iterator<Item = u16> + 'r {
    (0..count).map_while(|i| record.u16(i * 2))
}

fn separate(out: &mut String) {
    if !out.is_empty() {
        out.push(',');
    }
}

struct Bound {
    at: usize,
    state: u8,
    kind: u8,
}

struct Name<'a> {
    is_hidden: bool,
    is_built_in: bool,
    /// what it is for macros: 2 for a function, 4 for one of VBA, 8 for all of these and the
    /// commands, and from the sixth bit on in which list Excel shows it
    flags: u16,
    /// the key that starts the macro, or zero
    key: u8,
    comment: String,
    /// from 1. Zero is the whole workbook
    sheet: u16,
    tokens: &'a [u8],
    extra: &'a [u8],
}

struct Globals<'a> {
    context: Context,
    bounds: Vec<Bound>,
    /// where the sheets start, and each of them
    end: usize,
    places: Vec<usize>,
    names: Vec<Name<'a>>,
    strings: Texts,
    runs: Vec<u32>,
    phonetics: String,
    not_read: NotRead,
    dates: Dates,
    /// what the sheets lack
    lost: Vec<&'static str>,
    /// how many cell formats there are, and which of them may be those of others
    styles: u32,
    doubts: HashSet<u32>,
    is_bare: bool,
    is_only_cells: bool,
    drawings: Vec<u8>,
    /// the same for the pictures of the headers, that have numbers of their own
    header_drawings: Vec<u8>,
    /// a package with the theme of Excel 2007
    theme: Vec<u8>,
    pivots: Sources<'a>,
    meta: String,
}

/// a picture of a header or footer: MS-XLS 2.4.138
const HEADER_PICTURE: u16 = 0x0866;
const HEADER_START: usize = 14;
const NO_TABLE: &str = "The .xls file is from a Chinese, Japanese or Korean Excel 5.0 or 95, and oxcel does not know its characters. Save it with a newer program and try again";

impl Context {
    /// A text with its length before it: two bytes in most places, or one
    pub fn string(&self, reader: &mut Reader, is_short: bool) -> Result<String> {
        let mut text = String::new();
        let count = if is_short {
            reader.u8().map(usize::from)
        } else {
            reader.u16().map(usize::from)
        };
        let count = need(count, "a text ends too early")?;
        self.characters(reader, count, &mut text)?;
        Ok(text)
    }

    pub fn characters(&self, reader: &mut Reader, count: usize, text: &mut String) -> Result<()> {
        if !self.is_biff8 {
            return match need(reader.narrow(count, &self.page, text), "a text ends too early")? {
                Known::Yes => Ok(()),
                Known::No => error(NO_TABLE),
            };
        }
        // some programs write no more than the length if there is no text
        let flags = match reader.u8() {
            Some(flags) => flags,
            None if count == 0 => 0,
            None => return damaged("a text ends too early"),
        };
        need(reader.wide(count, flags & 1 != 0, text), "a text ends too early")
    }
}

/// What somebody wants of a file
#[derive(Clone, Copy, Default)]
pub struct Wish<'a> {
    /// the places of some sheets. The others are there without cells
    pub only: Option<&'a [u32]>,
    /// the file may lack some of its cells, and then the sheets say what is not there
    pub may_lack: bool,
    /// Only the values of the cells, their styles, merges and links. What is wrong with something else does
    /// not matter then
    pub is_only_cells: bool,
}

/// The workbook of these bytes
pub fn read(input: &[u8], limits: Limits, wish: Wish) -> Result<Workbook> {
    let Wish { only, may_lack, .. } = wish;
    if may_lack {
        return with_stream(input, true, |stream, container| {
            let workbook = workbook(stream, container, limits, wish, true, &mut budget(input, limits))?;
            need(workbook, "a sheet is not where the file says")
        });
    }
    with_stream(input, false, |stream, container| {
        // Where all the sheets start costs time. If all of them are read, each one ends where the next
        // one starts, and only if not, they are read once more
        let read = |is_careful| workbook(stream, container, limits, wish, is_careful, &mut budget(input, limits));
        if only.is_none() {
            match read(false) {
                Ok(Some(workbook)) => return Ok(workbook),
                Ok(None) | Err(Fail::Damaged(_)) => {}
                Err(other) => return Err(other),
            }
        }
        need(read(true)?, "a sheet is not where the file says")
    })
}

pub struct SheetName {
    /// its place among all the sheets, for `only` of `read`
    pub index: u32,
    pub name: String,
    pub state: u8,
    /// 0 for a worksheet, 1 for the macros of Excel 4.0, 2 for a chart, 3 for a dialog
    pub kind: u8,
}

/// Whether a sheet is a dialog, which only its options say. They are near its start
fn is_dialog(stream: &[u8], bound: &Bound) -> bool {
    let mut at = bound.at;
    let mut next = || {
        let head = stream.get(at..at.checked_add(6)?)?;
        let word = |i: usize| u16::from_le_bytes([head[i], head[i + 1]]);
        at += 4 + usize::from(word(2));
        Some((word(0), word(4)))
    };
    let options = std::iter::from_fn(|| next()).take(64).find(|(kind, _)| matches!(*kind, 0x0081 | EOF));
    bound.kind == 0 && matches!(options, Some((0x0081, options)) if options & 16 != 0)
}

/// The sheets that Excel shows, and whether there are macros. It reads no cell, and none of their texts
pub fn sheets(input: &[u8], limits: Limits, may_lack: bool) -> Result<(Vec<SheetName>, bool)> {
    let mut budget = budget(input, limits);
    with_stream(input, may_lack, |stream, container| {
        let mut globals = globals(stream, container.is_none(), Part::Sheets, true, may_lack, &mut budget)?;
        // those of Excel 4.0 are in a sheet, and those of Excel 95 have one too
        let has_macros = globals.bounds.iter().any(|bound| !matches!(bound.kind, 0 | 2))
            || container.is_some_and(|container| MACROS.iter().any(|name| is_folder(container, name)));
        let names = std::mem::take(&mut globals.context.sheets);
        let sheets = (0..).zip(names).zip(&globals.bounds).filter(|(_, bound)| bound.kind <= 2);
        let sheets = sheets.map(|((index, name), bound)| SheetName {
            index,
            name,
            state: bound.state,
            kind: if is_dialog(stream, bound) { 3 } else { bound.kind },
        });
        Ok((sheets.collect(), has_macros))
    })
}

const MACROS: [&str; 3] = ["_VBA_PROJECT_CUR", "_VBA_PROJECT", "VBA"];

fn is_folder(container: &Container, name: &str) -> bool {
    container.find(name).is_some_and(|entry| entry.is_folder())
}

fn budget(input: &[u8], limits: Limits) -> Budget {
    Budget {
        file: input.len(),
        used: 0,
        max: limits.max_total.saturating_add(input.len()),
        max_text: limits.max_file,
        // the rows of an .xls may come in any order
        filled: limits.filled.map(|max| Filled::new(MaxFilled { rows: 0, ..max })),
    }
}

/// `work` gets the records of the workbook, and the container if there is one
fn with_stream<T>(input: &[u8], may_lack: bool, work: impl FnOnce(&[u8], Option<&Container>) -> Result<T>) -> Result<T> {
    if !input.starts_with(&MAGIC) {
        // some old programs write the records without a container, and only one sheet
        let open = xls_password::open(input);
        return work(open.as_ref().map_or(input, |open| &open.stream), None).map_err(|fail| in_stream(fail, "Workbook"));
    }
    let mut container = match Container::open(input) {
        Some(container) => container,
        None => return without_list(input, may_lack, work, "the list of its parts is wrong"),
    };
    let Some((name, entry)) = ["Workbook", "Book"].iter().find_map(|name| Some((name, container.find(name)?))) else {
        if container.find("EncryptedPackage").is_some() {
            return error("The file has a password. Remove the password and try again");
        }
        if !container.is_listed {
            return without_list(input, may_lack, work, "the list of its parts is cut");
        }
        return error("The file is not a workbook of Excel. It may be a document of another old Office program");
    };
    let stream = if may_lack { container.read_left(entry) } else { container.read(entry) };
    let Some(open) = xls_password::open(&stream) else {
        return work(&stream, Some(&container)).map_err(|fail| in_stream(fail, name));
    };
    container.others = open.key.map_or(Vec::new(), |key| xls_props::hidden(&container, &key));
    work(&open.stream, Some(&container)).map_err(|fail| in_stream(fail, name))
}

/// The list of the parts is often at the end of the file, and the workbook before it
fn without_list<T>(input: &[u8], may_lack: bool, work: impl FnOnce(&[u8], Option<&Container>) -> Result<T>, why: &str) -> Result<T> {
    let search = || {
        // a file for old programs too has the same in the way of Excel 95
        let newest = Container::search(input, |stream| is_workbook(stream) && u16_at(stream, 4) == Some(0x0600));
        newest.or_else(|| Container::search(input, is_workbook))
    };
    match may_lack.then(search).flatten() {
        Some(stream) => {
            let open = xls_password::open(&stream);
            work(open.as_ref().map_or(&stream, |open| &open.stream), None).map_err(|fail| in_stream(fail, "Workbook"))
        }
        None => damaged(why),
    }
}

/// If the first record is that of a workbook with a list of sheets
fn is_workbook(stream: &[u8]) -> bool {
    is_sheet(stream, 0) && u16_at(stream, 6) == Some(5)
}

/// The part with the damage is the stream, or a sheet in it
fn in_stream(mut fail: Fail, name: &str) -> Fail {
    if let Fail::Damaged(damage) = &mut fail {
        damage.part = Some(match &damage.part {
            Some(sheet) => format!("{name}/{sheet}"),
            None => name.to_string(),
        });
    }
    fail
}

/// The error says which sheet it is, and which cell. `at` is where the sheet starts
fn in_sheet(mut fail: Fail, name: &str, at: usize, records: &Records) -> Fail {
    if let Fail::Damaged(damage) = &mut fail {
        let place = match (damage.cell, last_cell(at, records)) {
            (Some(cell), _) => format!("in the cell {} of", address(cell)),
            (_, Some((cell, true))) => format!("in the cell {} of", address(cell)),
            (_, Some((cell, false))) => format!("after the cell {} of", address(cell)),
            _ => "in".to_string(),
        };
        let _ = write!(damage.what, ", {place} the sheet \"{name}\"");
        damage.part = Some(name.to_string());
    }
    fail
}

/// The last cell that was read, and if the last record is about it. Only an error needs it, so the
/// records are read again
fn last_cell(at: usize, until: &Records) -> Option<((u16, u16), bool)> {
    let mut records = Records::new(until.stream, at, until.is_biff8);
    let (mut last, mut depth) = (None, 0usize);
    while records.at < until.at {
        let Some(r) = records.next() else {
            break;
        };
        let is_last = records.at >= until.at && !until.is_over;
        match r.kind {
            BOF => depth += 1,
            EOF => depth = depth.saturating_sub(1),
            _ if depth != 1 => {}
            // the text of a formula
            0x0207 => last = last.map(|(cell, _)| (cell, is_last)),
            0x0006 | 0x00bd | 0x00be | 0x00d6 | 0x00fd | 0x0201 | 0x0203..=0x0206 | 0x027e | 0x0406 => {
                last = match (r.u16(0), r.u16(2)) {
                    (Some(row), Some(col)) => Some(((row, col), is_last)),
                    _ => last.map(|(cell, _)| (cell, false)),
                };
            }
            _ => last = last.map(|(cell, _)| (cell, false)),
        }
    }
    last
}

/// a sheet that nobody wants: where it starts, and where it ends
const NO_SHEET: [u8; 16] = [0x09, 0x08, 8, 0, 0, 6, 0x10, 0, 0, 0, 0, 0, 0x0a, 0, 0, 0];

fn workbook(
    stream: &[u8],
    container: Option<&Container>,
    limits: Limits,
    Wish { only, may_lack, is_only_cells }: Wish,
    is_careful: bool,
    budget: &mut Budget,
) -> Result<Option<Workbook>> {
    let what = if is_only_cells { Part::Cells } else { Part::All };
    let mut globals = globals(stream, container.is_none(), what, is_careful, may_lack, budget)?;
    let mut macros = None;
    let mut signature = None;
    let mut attached = Vec::new();
    if let Some(container) = container.filter(|_| !is_only_cells) {
        if ["User Names", "Revision Log"].iter().any(|name| container.find(name).is_some()) {
            globals.not_read.add("sharedWorkbook", 1);
        }
        macros = xls_macros::project(container, budget)?;
        if macros.is_some() {
            // those of Excel 95 may be there too, once more
            signature = xls_props::signature(container);
            budget.spend(signature.as_ref().map_or(0, Vec::len))?;
        } else if MACROS.iter().any(|name| is_folder(container, name)) {
            globals.not_read.add("macros", 1);
        }
        globals.not_read.add("externalDocuments", count_copies(container));
        attached = xls_props::attached(container, budget)?;
        globals.not_read.add("properties", container.others.iter().filter(|(_, bytes)| bytes.is_empty()).count());
    }
    let stores = Stores::new(container);
    let mut sheets = Vec::new();
    // each sheet has a part of the stream for itself. If they say something else, the same bytes
    // could be read again for each of many thousands of sheets
    let mut left = stream.len() * 2 + (64 << 10);
    let bounds = std::mem::take(&mut globals.bounds);
    let globals_are_bare = globals.is_bare;
    let Some(starts) = starts(&bounds, stream, is_careful, may_lack, &mut globals)? else {
        return Ok(None);
    };
    let known: HashSet<usize> = starts.iter().copied().collect();
    let is_lost = |at: usize| !is_careful && !globals_are_bare && is_shown(stream, at) && !known.contains(&at);
    if is_lost(globals.end) {
        return Ok(None);
    }
    // the names of those that are not read, for the formulas about them
    let mut gone = String::new();
    // for the same: most workbooks have only worksheets, and need no list
    if bounds.iter().any(|bound| bound.kind != 0 || is_dialog(stream, bound)) {
        globals.context.used.sheets.resize(globals.context.sheets.len(), Default::default());
        globals.context.used.names.resize(globals.context.names.len(), Default::default());
    }
    for (index, bound) in bounds.iter().enumerate() {
        match bound.kind {
            0..=2 => {}
            // it is not read, so nobody knows where it ends
            _ if !is_careful => return Ok(None),
            _ => {
                globals.not_read.add("macroSheets", 1);
                gone.push(if gone.is_empty() { '[' } else { ',' });
                quote(&globals.context.sheets[index], &mut gone);
                budget.spend(globals.context.sheets[index].len())?;
                continue;
            }
        }
        budget.spend(SHEET_SIZE)?;
        if only.is_some_and(|only| !only.contains(&(index as u32))) {
            if bound.kind == 0 && !is_dialog(stream, bound) {
                let mut records = Records::new(&NO_SHEET, 0, true);
                sheets.push(sheet(&mut globals, &stores, &mut records, index, bound, limits, None, budget)?);
            }
            continue;
        }
        let at = starts[index];
        let mut records = Records::new(stream, at, globals.context.is_biff8);
        let is_guess = container.is_none_or(|container| !container.is_whole);
        let mut lost = may_lack.then(|| Lost { is_guess, ..Lost::default() });
        // those of a sheet with macros do not count
        let of_others = (bound.kind != 0).then(|| std::mem::take(&mut globals.context.used));
        let result = sheet(&mut globals, &stores, &mut records, index, bound, limits, lost.as_mut(), budget);
        let sheet = match result {
            // nobody knows what the rest of it is
            Err(Fail::Damaged(_)) if may_lack => {
                let mut lost = Lost { others: 1, ..Lost::default() };
                let mut empty = Records::new(&NO_SHEET, 0, true);
                sheet(&mut globals, &stores, &mut empty, index, bound, limits, Some(&mut lost), budget)?
            }
            result => result.map_err(|fail| in_sheet(fail, &globals.context.sheets[index], at, &records))?,
        };
        if let Some(used) = of_others {
            globals.context.used = used;
        }
        if is_lost(records.at) {
            return Ok(None);
        }
        globals.not_read.add("repairs", records.repairs);
        let used = records.at.saturating_sub(at);
        left = need(left.checked_sub(used), "two sheets are in the same place")?;
        sheets.push(sheet);
    }
    if sheets.is_empty() {
        return error("The .xls file has no sheet that oxcel can read");
    }

    let caches = std::mem::take(&mut globals.pivots).read(&globals.context, container, budget)?;
    let kinds = (0..=i16::MAX).zip(&bounds);
    globals.context.gone = kinds.filter(|(_, bound)| !matches!(bound.kind, 0..=2)).map(|(index, _)| index).collect();
    let mut meta = std::mem::take(&mut globals.meta);
    let used = std::mem::take(&mut globals.context.used);
    if !used.sheets.is_empty() {
        for (key, list, texts) in [
            ("usedSheets", used.sheets, &globals.context.sheets),
            ("usedNames", used.names, &globals.context.names),
        ] {
            let _ = write!(meta, ",\"{key}\":[");
            let mut comma = "";
            for (_, text) in list.iter().zip(texts).filter(|(is_used, _)| is_used.get()) {
                budget.spend(text.len() + 3)?;
                meta.push_str(comma);
                quote(text, &mut meta);
                comma = ",";
            }
            meta.push(']');
        }
    }
    names(&mut globals, budget, &mut meta)?;
    let mut media = drawing::media(&globals.drawings, false, budget)?;
    // the pictures of the headers come after the others
    let _ = write!(meta, ",\"pictures\":{}", media.len());
    media.append(&mut drawing::media(&globals.header_drawings, true, budget)?);
    if drawing::is_cut(&globals.drawings) {
        globals.not_read.add("images", 1);
    }
    globals.not_read.json(&mut meta);
    globals.lost.extend(globals.not_read.0.iter().map(|(what, _)| *what));
    if !gone.is_empty() {
        meta.push_str(",\"goneSheets\":");
        meta.push_str(&gone);
        meta.push(']');
    }
    if may_lack && container.is_none_or(|container| !container.is_whole) {
        meta.push_str(",\"lacksParts\":true");
    }
    if !globals.context.renamed.is_empty() {
        meta.push_str(",\"renamed\":[");
        for (i, (old, new)) in globals.context.renamed.iter().enumerate() {
            budget.spend(old.len() + new.len())?;
            meta.push_str(if i > 0 { ",[" } else { "[" });
            quote(old, &mut meta);
            meta.push(',');
            quote(new, &mut meta);
            meta.push(']');
        }
        meta.push(']');
    }
    meta.push_str(",\"usualShape\":");
    meta.push_str(&drawing::usual(&globals.drawings, budget)?);
    meta.push_str(",\"props\":");
    match container {
        Some(container) if !is_only_cells => xls_props::read(container, &mut meta),
        _ => meta.push_str("{}"),
    }
    meta.push('}');
    Ok(Some(Workbook {
        meta,
        strings: globals.strings,
        runs: globals.runs,
        sheets,
        media,
        caches,
        theme: globals.theme,
        macros: macros.unwrap_or_default(),
        signature: signature.unwrap_or_default(),
        attached,
        dates: globals.dates,
        lost: globals.lost,
    }))
}

/// Where each sheet starts. If the file says a wrong place, it is found. Nothing if that needs all the
/// places, and they are not known yet
fn starts(bounds: &[Bound], stream: &[u8], is_careful: bool, may_lack: bool, g: &mut Globals) -> Result<Option<Vec<usize>>> {
    let places = std::mem::take(&mut g.places);
    let mut times: HashMap<usize, usize> = HashMap::new();
    bounds.iter().for_each(|bound| *times.entry(bound.at).or_default() += 1);
    let mut starts = Vec::with_capacity(bounds.len());
    for (index, bound) in bounds.iter().enumerate() {
        // they are in the order of the list, unless another program wrote the file
        let usual = places.get(index).filter(|_| places.len() == bounds.len());
        // a chart in a sheet starts like one
        let is_inside = places.last().is_some_and(|last| bound.at <= *last) && places.binary_search(&bound.at).is_err();
        let is_wrong = is_inside || !is_sheet(stream, bound.at) || times[&bound.at] > 1 && usual != Some(&bound.at);
        if is_wrong && !is_careful {
            return Ok(None);
        }
        starts.push(match usual {
            Some(place) if is_wrong => {
                g.not_read.add("repairs", 1);
                *place
            }
            // there is no sheet at the end
            _ if may_lack && (is_inside || times[&bound.at] > 1) => stream.len(),
            _ if is_inside && is_sheet(stream, bound.at) => return damaged("a sheet is not where the file says"),
            _ => bound.at,
        });
    }
    let count = starts.iter().collect::<HashSet<_>>().len();
    if count < starts.len() && !may_lack {
        return damaged("two sheets are in the same place");
    }
    Ok(Some(starts))
}

/// BIFF8, or the one before. The others are too old
fn is_biff8(record: &Record, is_bare: bool) -> Result<bool> {
    if record.kind != BOF {
        return match record.kind {
            0x0009 | 0x0209 | 0x0409 => {
                error("The .xls file is from Excel 4.0 or older. oxcel reads the files of Excel 5.0 and later")
            }
            _ => damaged("it does not start as a workbook"),
        };
    }
    let (version, kind) = (record.u16(0).unwrap_or(0), record.u16(2).unwrap_or(0));
    Ok(match version {
        0x0600 => true,
        // and that of Microsoft Graph
        0x0500..=0x05ff => false,
        // it does not say it
        0 => !is_bare && kind != 0x1000,
        2..=0x04ff => {
            return error("The .xls file is from Excel 4.0 or older. oxcel reads the files of Excel 5.0 and later")
        }
        _ => true,
    })
}

/// If a record does not have all that it should
fn is_cut(r: &Record, is_biff8: bool) -> bool {
    let list = match r.kind {
        0x0092 => 4,
        0x00e5 => 8,
        0x001a | 0x001b if is_biff8 => 6,
        0x001a | 0x001b => 2,
        // the permissions, if it says that they are not the usual ones
        0x0867 if r.u16(12) == Some(2) && r.u32(15) != Some(0) => return r.data.len() < 23,
        kind => return r.data.len() < least(kind, is_biff8),
    };
    // how many there are, and then all of them
    r.u16(0).is_none_or(|count| r.data.len() < 2 + usize::from(count) * list)
}

/// If a sheet, a chart or macros start here
fn is_sheet(stream: &[u8], at: usize) -> bool {
    stream.get(at..at.saturating_add(2)) == Some(&BOF.to_le_bytes()[..])
}

/// If it is a sheet, a chart or macros. Some programs write others that Excel does not have in its list
fn is_shown(stream: &[u8], at: usize) -> bool {
    is_sheet(stream, at) && matches!(u16_at(stream, at + 6), Some(0x10 | 0x20 | 0x40))
}

/// Where the sheets start, from the end of the workbook on. A chart in a sheet is a part of it
fn substreams(stream: &[u8], end: usize, is_biff8: bool) -> Vec<usize> {
    let mut records = Records::new(stream, end, is_biff8);
    let (mut places, mut depth) = (Vec::new(), 0usize);
    loop {
        let at = records.at;
        match records.next() {
            Some(r) if r.kind == BOF => {
                if depth == 0 {
                    places.push(at);
                }
                depth += 1;
            }
            Some(r) if r.kind == EOF => depth = depth.saturating_sub(1),
            Some(_) => {}
            None => return places,
        }
    }
}

/// Each sheet has a name, and no other has it. If a file says something else, it is damaged
fn free_names(g: &mut Globals) {
    let mut taken: HashSet<String> = g.context.sheets.iter().map(|name| name.to_lowercase()).collect();
    let mut seen = HashSet::new();
    let mut count = 0;
    for i in 0..g.context.sheets.len() {
        let name = &mut g.context.sheets[i];
        if !name.is_empty() && seen.insert(name.to_lowercase()) {
            continue;
        }
        g.not_read.add("sheetNames", 1);
        loop {
            count += 1;
            *name = format!("Sheet{count}");
            if taken.insert(name.to_lowercase()) {
                break;
            }
        }
    }
}

/// `only_sheets`: all but their names stays out
/// What to read of what is before the sheets
#[derive(Clone, Copy, PartialEq)]
enum Part {
    All,
    /// what the cells need
    Cells,
    /// the names of the sheets
    Sheets,
}

fn globals<'a>(
    stream: &'a [u8],
    may_be_bare: bool,
    part: Part,
    is_careful: bool,
    may_lack: bool,
    budget: &mut Budget,
) -> Result<Globals<'a>> {
    let mut records = Records::new(stream, 0, true);
    let first = next(&mut records, "it is empty")?;
    let is_bare = may_be_bare && matches!(first.u16(2), Some(0x0010 | 0x1000));
    let is_biff8 = is_biff8(&first, is_bare)?;
    records.is_biff8 = is_biff8;
    let mut g = Globals {
        context: Context {
            is_biff8,
            is_macro: false,
            page: CodePage::new(1252),
            sheets: Vec::new(),
            names: Vec::new(),
            scopes: Vec::new(),
            of_sheets: HashSet::new(),
            books: Vec::new(),
            sheet_refs: Vec::new(),
            used: formula::Used::default(),
            renamed: HashMap::new(),
            like_functions: HashSet::new(),
            renamed_sheets: HashMap::new(),
            gone: HashSet::new(),
            has_pivots: false,
        },
        bounds: Vec::new(),
        end: 0,
        places: Vec::new(),
        names: Vec::new(),
        strings: Texts::default(),
        runs: Vec::new(),
        phonetics: String::new(),
        not_read: NotRead::default(),
        dates: Dates::default(),
        lost: Vec::new(),
        styles: 0,
        doubts: HashSet::new(),
        is_bare,
        is_only_cells: part == Part::Cells,
        drawings: Vec::new(),
        header_drawings: Vec::new(),
        theme: Vec::new(),
        pivots: Sources::default(),
        meta: format!("{{\"biff8\":{is_biff8}"),
    };
    let (mut fonts, mut formats, mut styles) = (String::new(), String::new(), String::new());
    let mut connections = String::new();
    let mut looks = Looks::default();
    let mut links = Links::default();
    let mut own_looks = String::new();
    let mut own_views = String::new();
    let mut names = Vec::new();
    let mut formats_in_doubt = Doubts::default();
    let mut previous = (0, 0);
    let (mut has_page, mut has_dates) = (false, false);
    // Excel does not write the user without the code page. And the first year is before the precision,
    // so there may be a record of two bytes that nobody writes there
    let (mut has_user, mut has_other_dates) = (false, false);
    if is_bare {
        // there is only a sheet
        g.context.sheets.push("Sheet1".to_string());
        g.bounds.push(Bound { at: 0, state: 0, kind: 0 });
    }
    loop {
        if is_bare {
            break;
        }
        let r = next(&mut records, "the end of the workbook is not there")?;
        let (before, size) = std::mem::replace(&mut previous, (r.kind, r.data.len()));
        if is_strange(&r) {
            formats_in_doubt.has_lost_format = true;
            g.not_read.add("repairs", usize::from(r.kind > LAST_KIND));
        }
        let is_wanted = match part {
            Part::All => true,
            // also the fonts, the formats and the styles, the texts, and what says how the dates are
            Part::Cells => matches!(
                r.kind,
                EOF | 0x000e | 0x0022 | 0x002f | 0x0031 | 0x0042 | 0x005c | 0x0085 | 0x008c | 0x00e0 | 0x00fc | 0x041e
            ),
            // the end, a password, the code page and a sheet
            Part::Sheets => matches!(r.kind, EOF | 0x002f | 0x0042 | 0x0085),
        };
        if !is_wanted {
            continue;
        }
        match r.kind {
            EOF if !r.data.is_empty() => return damaged(WRONG_END),
            EOF => break,
            0x002f => return error("The file has a password. Remove the password and try again"),
            0x0042 => {
                has_page = true;
                let page = r.u16(0);
                // since Excel 97 no text needs it
                let page = if is_biff8 { page.unwrap_or(1252) } else { need(page, "the kind of its characters is cut")? };
                g.context.page = CodePage::new(page);
            }
            0x0022 => {
                has_dates = true;
                g.dates.is_1904 = need(r.u16(0), "the first year of its dates is cut")? == 1;
                let _ = write!(g.meta, ",\"date1904\":{}", g.dates.is_1904);
            }
            0x008c => {
                g.dates.country = r.u16(0).unwrap_or(0);
                let _ = write!(g.meta, ",\"country\":{}", g.dates.country);
            }
            0x003d => list(&mut g.meta, "window", words(&r, 7)),
            // the numbers that the views have for the sheets
            0x013d => list(&mut g.meta, "sheetIds", words(&r, r.data.len() / 2)),
            0x01a9 => match xls_views::of_workbook(&g.context, &r, &mut own_views, budget) {
                Some(result) => result?,
                None => g.not_read.add("customViews", 1),
            },
            0x0012 | 0x0013 | 0x0019 => {
                let name = match r.kind {
                    0x0012 => "protect",
                    0x0013 => "password",
                    _ => "protectWindows",
                };
                list(&mut g.meta, name, words(&r, 1));
            }
            // asks to open it only to read
            0x005b => {
                let user = if r.data.len() > 6 { g.context.string(&mut r.reader(4), !is_biff8) } else { Ok(String::new()) };
                let user = g.not_read.or(user, "repairs")?.unwrap_or_default();
                list(&mut g.meta, "readOnly", words(&r, 2));
                g.meta.push_str(",\"readOnlyUser\":");
                quote(&user, &mut g.meta);
            }
            0x0092 => {
                let count = usize::from(r.u16(0).unwrap_or(0));
                list(&mut g.meta, "palette", (0..count).map_while(|i| r.u32(2 + i * 4)).map(|c| c & 0xff_ffff));
            }
            0x0031 => {
                separate(&mut fonts);
                let start = fonts.len();
                let result = font(&g.context, &r, &mut fonts);
                if g.not_read.or(result, "styles")?.is_none() {
                    // the others keep their numbers
                    fonts.truncate(start);
                    fonts.push_str("[\"Arial\",200,0,32767,400,0,0,0,0]");
                }
            }
            0x041e => {
                // they are one after the other, and the fonts are before them
                formats_in_doubt.has_lost_format |= !matches!(before, 0x041e | 0x0031 | 0x0042);
                let Some(id) = r.u16(0) else {
                    formats_in_doubt.has_lost_format = true;
                    g.not_read.add("styles", 1);
                    continue;
                };
                formats_in_doubt.known.insert(id);
                separate(&mut formats);
                let _ = write!(formats, "[{id},");
                let mut reader = r.reader(2);
                let count = if is_biff8 { reader.u16() } else { reader.u8().map(u16::from) };
                if count.is_none() {
                    formats_in_doubt.cut.insert(id);
                    g.not_read.add("styles", 1);
                }
                let count = usize::from(count.unwrap_or(0));
                let mut text = String::new();
                // some programs write one character less than they say, and Excel opens the file
                let result = g.context.characters(&mut reader, count, &mut text);
                if text.encode_utf16().count() + 1 < count && g.not_read.or(result, "styles")?.is_none() {
                    formats_in_doubt.cut.insert(id);
                    text = "General".to_string();
                }
                quote(&text, &mut formats);
                formats.push(']');
                g.dates.formats.push((id, text));
            }
            0x00e0 => {
                // so are these, and one of them may be missing here
                if before != 0x00e0 && (g.styles > 0 || size_of(r.kind, is_biff8) == Some(size) && !matches!(before, 0x041e | 0x0031)) {
                    formats_in_doubt.from.get_or_insert(g.styles);
                }
                if !r.more().is_empty() {
                    formats_in_doubt.from.get_or_insert(g.styles + 1);
                }
                formats_in_doubt.formats.push(r.u16(2));
                separate(&mut styles);
                if style(is_biff8, &r, &mut styles).is_none() {
                    // what is there, and then nothing special
                    let mut bytes = r.data.to_vec();
                    bytes.resize(20, 0);
                    style(is_biff8, &Record::of(&bytes), &mut styles);
                    g.not_read.add("styles", 1);
                }
                g.styles += 1;
                looks.format(&r);
            }
            0x0293 => {
                budget.spend(100)?;
                names.push(style_name(&g.context, &r));
            }
            // what Excel 2007 says about the last one
            0x0892 => {
                if let (Some(Some(last)), Some(flags), Some(id), Some(level)) = (names.last_mut(), r.u8(12), r.u8(14), r.u8(15)) {
                    last.flags = Some(flags);
                    if flags & 1 != 0 {
                        last.built_in = Some((id, level));
                    }
                }
            }
            0x087c => looks.check(&r),
            0x087d => looks.add(&r, budget)?,
            0x088d => {
                let bytes = r.data.get(12..).unwrap_or(&[]);
                budget.spend(16 + bytes.len() * 3)?;
                own_looks.push_str(if own_looks.is_empty() { "\"" } else { ",\"" });
                hex(bytes, &mut own_looks);
                own_looks.push('"');
            }
            0x0896 | 0x087f => {
                let bytes = r.data.get(if r.kind == 0x0896 { 16 } else { 12 }..).unwrap_or(&[]);
                if r.kind == 0x0896 {
                    g.theme.clear();
                }
                budget.spend(bytes.len())?;
                // what goes on may be of something else
                if r.kind == 0x0896 || !g.theme.is_empty() {
                    g.theme.extend_from_slice(bytes);
                }
                continue;
            }
            // the comment of the last name
            0x0894 => {
                if let (Some(name), Some(first), Some(count)) = (g.names.last_mut(), r.u16(12), r.u16(14)) {
                    let mut reader = r.reader(16);
                    let mut read = |count| {
                        let mut text = String::new();
                        g.context.characters(&mut reader, usize::from(count), &mut text).map(|()| text)
                    };
                    let comment = read(first).and_then(|_| read(count));
                    if let Some(comment) = g.not_read.or(comment, "definedNames")? {
                        name.comment = comment;
                    }
                }
            }
            0x005c => has_user = true,
            0x000e | 0x0040 | 0x008d | 0x01af | 0x01bc => {
                let is_usual = matches!(before, 0x000c..=0x0013 | 0x0019 | 0x0040 | 0x0042 | 0x008d | 0x009c | 0x00c1 | 0x00da..=0x00e2 | 0x0160 | 0x01af..=0x01bc);
                has_other_dates |= r.kind == 0x000e && size == 2 && !is_usual;
                let name = match r.kind {
                    0x000e => "fullPrecision",
                    0x0040 => "backup",
                    0x008d => "hideObjects",
                    0x01af => "protectRevisions",
                    _ => "revisionsPassword",
                };
                list(&mut g.meta, name, words(&r, 1));
            }
            0x0060 => g.not_read.add("template", 1),
            0x080b => g.not_read.add("webOptions", 1),
            // what another program shows if the workbook is in one of its documents
            0x00de => {
                if let (Some(top), Some(bottom), Some(left), Some(right)) = (r.u16(2), r.u16(4), r.u8(6), r.u8(7)) {
                    if top <= bottom && left <= right {
                        list(&mut g.meta, "visible", [top, bottom, left.into(), right.into()]);
                    }
                }
            }
            0x01ba => {
                if let Some(name) = g.not_read.or(g.context.string(&mut r.reader(0), false), "repairs")? {
                    g.meta.push_str(",\"codeName\":");
                    quote(&name, &mut g.meta);
                }
            }
            0x0085 => {
                let at = need(r.u32(0), "the list of sheets is cut")? as usize;
                let count = usize::from(r.u8(6).unwrap_or(0));
                // two bytes for each character, and some more. Another sheet has at least eight
                if r.data.len() > 8 + count * 2 + 8 {
                    return damaged("the list of sheets has a wrong length");
                }
                let (state, kind) = (r.u8(4).unwrap_or(0) & 3, r.u8(5).unwrap_or(0));
                // `free_names` gives it another one
                let mut name = match g.context.string(&mut r.reader(6), true) {
                    Err(Fail::Damaged(_)) => String::new(),
                    name => name?,
                };
                name.retain(|c| c != '\0');
                g.context.sheets.push(name);
                g.bounds.push(Bound { at, state, kind });
            }
            0x01ae => {
                let book = links.book(&g.context, &r, budget)?;
                g.context.books.push(book);
            }
            0x0023 => {
                let is_whole = links.name(&mut g.context, &r, budget)?;
                g.not_read.add("externalValues", usize::from(!is_whole));
            }
            0x0059 => links.sheet(&g.context, &r),
            0x005a => {
                let is_whole = links.cells(&g.context, &r, budget)?;
                g.not_read.add("externalValues", usize::from(!is_whole));
            }
            0x0017 if is_biff8 => {
                let count = usize::from(r.u16(0).unwrap_or(0));
                let mut reader = r.reader(2);
                for _ in 0..count {
                    let (Some(book), Some(first), Some(last)) = (reader.u16(), reader.u16(), reader.u16()) else {
                        break;
                    };
                    g.context.sheet_refs.push((book, first as i16, last as i16));
                }
            }
            0x0017 => {
                let book = links.old_book(&g.context, &r, budget)?;
                g.context.books.push(book);
            }
            0x0018 => {
                let result = name(&mut g, &r);
                if g.not_read.or(result, "definedNames")?.is_none() {
                    // the formulas use its number
                    g.context.names.push(String::new());
                }
            }
            0x00eb => {
                let bytes = r.whole(0);
                budget.spend(bytes.len())?;
                g.drawings.extend_from_slice(&bytes);
                // the pictures are counted when they come out
                continue;
            }
            HEADER_PICTURE => {
                let bytes = r.whole(HEADER_START);
                budget.spend(bytes.len())?;
                g.header_drawings.extend_from_slice(&bytes);
                continue;
            }
            0x00fc => match strings(&mut g, &r, budget) {
                // where the first wrong one is, nobody knows
                Err(Fail::Damaged(_)) if may_lack => {
                    g.strings = Texts::default();
                    g.runs.clear();
                    g.phonetics.clear();
                }
                result => result?,
            },
            kind if is_biff8 && Sources::is_part(kind) => {
                g.pivots.add(r, budget)?;
                continue;
            }
            0x088e => {
                // the style that new tables and pivot tables get
                let [table, pivot] = [16, 18].map(|at| usize::from(r.u16(at).unwrap_or(0)) * 2);
                if let Some(names) = r.data.get(20..20 + table + pivot) {
                    g.meta.push_str(",\"newStyles\":[");
                    for (i, bytes) in <[&[u8]; 2]>::from(names.split_at(table)).into_iter().enumerate() {
                        let mut name = String::new();
                        utf16(bytes, &mut name);
                        g.meta.push_str(if i > 0 { "," } else { "" });
                        quote(&name, &mut g.meta);
                    }
                    g.meta.push(']');
                }
            }
            0x088f => g.not_read.add("tableStyles", 1),
            0x0876 => {
                match queries::connection(&r, budget)? {
                    Some(text) => {
                        separate(&mut connections);
                        connections.push_str(&text);
                    }
                    None => g.not_read.add("connections", 1),
                }
                continue;
            }
            _ => {}
        }
        if is_cut(&r, is_biff8) {
            g.not_read.add("repairs", 1);
        }
        // the text of the numbers is up to three times as long
        budget.spend(r.data.len() * 3)?;
    }
    g.end = records.at;
    g.context.has_pivots = !g.pivots.is_empty();
    if has_other_dates && !has_dates {
        return damaged("the first year of its dates is not there");
    }
    if has_user && !has_page && !is_biff8 {
        return damaged("the kind of its characters is not there");
    }
    if !is_bare && is_careful {
        g.places = substreams(stream, g.end, is_biff8);
        // without the list of its parts, there is something else after the last sheet
        let has_end = !(may_lack && may_be_bare);
        if has_end && g.places.iter().filter(|at| is_shown(stream, **at)).count() > g.bounds.len() {
            return damaged("a sheet is not in the list of sheets");
        }
    }
    g.doubts = formats_in_doubt.all();
    g.dates.of_styles = formats_in_doubt.formats.iter().map(|format| format.unwrap_or(0)).collect();
    if formats_in_doubt.from.is_some() {
        g.not_read.add("styles", 1);
    }
    g.not_read.add("repairs", records.repairs);
    free_names(&mut g);
    let own = &g.names;
    // the name of a macro of VBA is in its code
    g.context.rename(|i| own.get(i).is_some_and(|name| !name.is_built_in && name.flags & 4 == 0));
    g.context.find_names_of_sheets();
    g.context.rename_sheets();
    Links::count_lost(&g.context.books, &mut g.not_read);
    let _ = write!(g.meta, ",\"connections\":[{connections}]");
    g.meta.push_str(",\"links\":");
    links.json(&mut g.meta);
    let _ = write!(g.meta, ",\"fonts\":[{fonts}],\"formats\":[{formats}],\"styles\":[{styles}],\"looks\":[{}],\"ownLooks\":[{own_looks}],\"views\":[{own_views}]", looks.json());
    style_names(&names, &mut g.meta);
    let _ = write!(g.meta, ",\"phonetics\":[{}]", g.phonetics);
    Ok(g)
}

/// Without its number format a date is a number, and with another one a number is a date
#[derive(Default)]
struct Doubts {
    /// the number format of each cell format
    formats: Vec<Option<u16>>,
    /// from this cell format on, the numbers may be those of others
    from: Option<u32>,
    known: HashSet<u16>,
    cut: HashSet<u16>,
    /// it is not known which one
    has_lost_format: bool,
}

impl Doubts {
    fn is_in_doubt(&self, index: u32, format: Option<u16>) -> bool {
        // from this number on, they are of the file
        const FIRST: u16 = 164;
        self.from.is_some_and(|from| index >= from)
            || format.is_none_or(|id| self.cut.contains(&id) || self.has_lost_format && id >= FIRST && !self.known.contains(&id))
    }

    fn all(&self) -> HashSet<u32> {
        let formats = (0..).zip(&self.formats);
        formats.filter(|(i, format)| self.is_in_doubt(*i, **format)).map(|(i, _)| i).collect()
    }
}

/// What is not in a sheet that lacks a part
#[derive(Default)]
struct Lost {
    /// the cells without their value or their number format
    cells: Vec<(u16, u16)>,
    /// what has no known place, like the end of the sheet
    others: usize,
    /// the last one that was read
    last: Option<(u16, u16)>,
    /// where the sheet goes on in the file is not known for sure
    is_guess: bool,
}

impl Lost {
    /// The value of a cell, with its place if that is known
    fn cell(&mut self, cell: Option<(u16, u16)>) {
        match cell {
            Some(cell) => self.cells.push(cell),
            None => self.others += 1,
        }
    }

    /// Nothing if the sheet has all its cells
    fn json(&mut self, out: &mut String) {
        const MOST: usize = 1000;
        self.cells.sort_unstable();
        self.cells.dedup();
        let count = self.cells.len() + self.others;
        if count == 0 {
            return;
        }
        let _ = write!(out, ",\"incomplete\":{{\"count\":{count},\"cells\":[");
        for (i, cell) in self.cells.iter().take(MOST).enumerate() {
            let _ = write!(out, "{}\"{}\"", if i > 0 { "," } else { "" }, address(*cell));
        }
        out.push(']');
        if let Some(cell) = self.last {
            let _ = write!(out, ",\"last\":\"{}\"", address(cell));
        }
        out.push('}');
    }
}

/// If a cell, or the formula of some cells, has all that the reader of a sheet needs
fn is_whole(context: &Context, r: &Record) -> bool {
    let is_in_sheet = |col: Option<u16>| col.is_some_and(|col| col < MAX_COLS);
    let has = |size: usize| r.data.len() >= size && is_in_sheet(r.u16(2));
    match r.kind {
        0x0201 => has(6),
        0x0205 => has(8),
        0x027e | 0x00fd => has(10),
        0x0203 => has(14),
        0x0006 | 0x0206 | 0x0406 => has(14) && Tokens::at(r.data, 20).is_some(),
        0x0021 | 0x0221 => r.data.len() >= 6 && Tokens::at(r.data, 12).is_some(),
        0x04bc => r.data.len() >= 6 && Tokens::at(r.data, 8).is_some(),
        0x00bd => several(r, 6).is_ok() && is_in_sheet(r.u16(r.data.len() - 2)),
        0x00be => several(r, 2).is_ok() && is_in_sheet(r.u16(r.data.len() - 2)),
        0x0204 | 0x00d6 => {
            let mut reader = r.reader(6);
            if !has(6) || matches!(context.string(&mut reader, false), Err(Fail::Damaged(_))) {
                return false;
            }
            let mut word = || if context.is_biff8 { reader.u16() } else { reader.u8().map(u16::from) };
            let count = if r.kind == 0x00d6 { word().unwrap_or(0) } else { 0 };
            (0..u32::from(count) * 2).all(|_| word().is_some())
        }
        _ => true,
    }
}

/// An error if a cell uses a cell format that is not there, or may be that of others
fn look_at_styles(g: &Globals, cells: &mut Cells, lost: Option<&mut Lost>) -> Result<()> {
    if g.is_bare {
        return Ok(());
    }
    // they are from 1 on here
    let is_bad = |style: &u32| *style > g.styles.max(1) || !g.doubts.is_empty() && g.doubts.contains(&(style - 1));
    let Some(lost) = lost else {
        return match cells.styles.iter().position(is_bad) {
            Some(i) => damaged_at("the format is not there or may be a wrong one", (cells.rows[i], cells.cols[i])),
            None => Ok(()),
        };
    };
    for i in 0..cells.styles.len() {
        if is_bad(&cells.styles[i]) {
            cells.styles[i] = 0;
            // the others only lose their looks
            if cells.types[i] & !FORMULA == NUMBER {
                lost.cells.push((cells.rows[i], cells.cols[i]));
            }
        }
    }
    Ok(())
}

/// The name of a style that the user sees in a list
struct StyleName {
    /// the cell format that has its looks
    format: u16,
    /// which one of the program, and the level if it is about an outline
    built_in: Option<(u8, u8)>,
    name: String,
    /// 1 for one of the program, 2 if it is hidden, 4 if the user changed it. Only Excel 2007 says it
    flags: Option<u8>,
}

/// Nothing if it is damaged: the looks of the cells do not need it
fn style_name(context: &Context, r: &Record) -> Option<StyleName> {
    let format = r.u16(0)?;
    let mut name = String::new();
    let mut built_in = None;
    if format & 0x8000 != 0 {
        built_in = Some((r.u8(2)?, r.u8(3)?));
    } else {
        name = context.string(&mut r.reader(2), !context.is_biff8).ok()?;
    }
    Some(StyleName {
        format: format & 0xfff,
        built_in,
        name,
        flags: None,
    })
}

/// `[format,[id,level],"name",flags]`
fn style_names(names: &[Option<StyleName>], out: &mut String) {
    out.push_str(",\"styleNames\":[");
    for (i, style) in names.iter().flatten().enumerate() {
        if i > 0 {
            out.push(',');
        }
        let _ = write!(out, "[{},", style.format);
        match style.built_in {
            Some((id, level)) => {
                let _ = write!(out, "[{id},{level}],");
            }
            None => out.push_str("null,"),
        }
        quote(&style.name, out);
        match style.flags {
            Some(flags) => {
                let _ = write!(out, ",{flags}]");
            }
            None => out.push_str(",null]"),
        }
    }
    out.push(']');
}

/// name, height, flags, color, weight, position, underline, family, character set
fn font(context: &Context, r: &Record, out: &mut String) -> Result<()> {
    let what = "a font is cut";
    let bytes = need(r.data.get(..14), what)?;
    out.push('[');
    quote(&context.string(&mut r.reader(14), true)?, out);
    for number in words(r, 5) {
        let _ = write!(out, ",{number}");
    }
    let _ = write!(out, ",{},{},{}]", bytes[10], bytes[11], bytes[12]);
    Ok(())
}

/// A cell format, with all the numbers apart: font, number format, flags, horizontal, wrap,
/// vertical, rotation, indent, shrink, reading order, line styles (left, right, top, bottom,
/// diagonal), their colors, which diagonals, pattern, its two colors, the last line of a text
/// that fills its lines, and which parts are not those of the style with a name
fn style(is_biff8: bool, r: &Record, out: &mut String) -> Option<()> {
    let (font, format, flags) = (r.u16(0)?, r.u16(2)?, r.u16(4)?);
    let numbers: [u32; 24] = if is_biff8 {
        let (align, more) = (u32::from(r.u16(6)?), u32::from(r.u8(8)?));
        let (a, b, c) = (r.u32(10)?, r.u32(14)?, u32::from(r.u16(18)?));
        [
            align & 7,
            align >> 3 & 1,
            align >> 4 & 7,
            align >> 8,
            more & 15,
            more >> 4 & 1,
            more >> 6 & 3,
            a & 15,
            a >> 4 & 15,
            a >> 8 & 15,
            a >> 12 & 15,
            b >> 21 & 15,
            a >> 16 & 127,
            a >> 23 & 127,
            b & 127,
            b >> 7 & 127,
            b >> 14 & 127,
            a >> 30,
            b >> 26,
            c & 127,
            c >> 7 & 127,
            align >> 7 & 1,
            u32::from(r.u8(9)?) >> 2,
            c >> 14 & 1,
        ]
    } else {
        let align = u32::from(r.u16(6)?);
        let (a, b) = (r.u32(8)?, r.u32(12)?);
        [
            align & 7,
            align >> 3 & 1,
            align >> 4 & 7,
            [0, 255, 90, 180][(align >> 8 & 3) as usize],
            0,
            0,
            0,
            b >> 3 & 7,
            b >> 6 & 7,
            b & 7,
            a >> 22 & 7,
            0,
            b >> 16 & 127,
            b >> 23 & 127,
            b >> 9 & 127,
            a >> 25,
            0,
            0,
            a >> 16 & 63,
            a & 127,
            a >> 7 & 127,
            align >> 7 & 1,
            align >> 10 & 63,
            0,
        ]
    };
    let _ = write!(out, "[{font},{format},{flags}");
    for number in numbers {
        let _ = write!(out, ",{number}");
    }
    out.push(']');
    Some(())
}

/// The letters that Excel takes in a cell. Some programs write more
const MAX_TEXT: usize = 32_767;

/// All the texts of the cells
fn strings(g: &mut Globals, r: &Record, budget: &mut Budget) -> Result<()> {
    // the counts at the start are often wrong
    let mut reader = r.reader(8);
    let mut text = String::new();
    while !reader.is_end() {
        text.clear();
        let what = "the list of texts is cut";
        let count = need(reader.u16(), what)?;
        let flags = need(reader.u8(), what)?;
        let runs = if flags & 8 != 0 { need(reader.u16(), what)? } else { 0 };
        let extra = if flags & 4 != 0 { need(reader.u32(), what)? } else { 0 };
        need(reader.wide(usize::from(count), flags & 1 != 0, &mut text), what)?;
        if text.len() > MAX_TEXT && formula::size(&text) > MAX_TEXT {
            g.not_read.add("longTexts", 1);
        }
        let index = budget.push(&mut g.strings, &text)?;
        if runs > 0 {
            budget.spend(usize::from(runs) * 100)?;
            g.runs.extend([index as u32, u32::from(runs)]);
            for _ in 0..runs {
                g.runs.push(u32::from(need(reader.u16(), what)?));
                g.runs.push(u32::from(need(reader.u16(), what)?));
            }
        }
        if extra > 0 {
            let bytes = need(reader.bytes(extra as usize), what)?;
            budget.spend(bytes.len() * 3)?;
            if !phonetics(index as u32, &bytes, &mut g.phonetics) {
                g.not_read.add("phonetics", 1);
            }
        }
    }
    Ok(())
}

/// How to say a text, for Japanese: `[text,font,flags,"all of it",[first,from,count]...]`. Each part
/// of it starts at `first`, and is over the characters `from` and those after it. False if it is
/// damaged
fn phonetics(index: u32, bytes: &[u8], out: &mut String) -> bool {
    let data = Record::of(bytes);
    // no room for a letter. Some files have a few bytes less than they should
    if bytes.len() < 16 {
        return true;
    }
    let (Some(font), Some(flags), Some(runs), Some(count)) = (data.u16(4), data.u16(6), data.u16(8), data.u16(12)) else {
        return false;
    };
    // Excel writes that there is nothing to say, and then what comes after it may be anything
    if data.u16(10) == Some(0) || count == 0 {
        return true;
    }
    let size = usize::from(count) * 2;
    let Some(text) = bytes.get(14..14 + size) else {
        return false;
    };
    let units: Vec<u16> = text.chunks_exact(2).map(|b| u16::from_le_bytes([b[0], b[1]])).collect();
    let mut parts = String::new();
    for i in 0..usize::from(runs) {
        let at = 14 + size + i * 6;
        let (Some(first), Some(from), Some(over)) = (data.u16(at), data.u16(at + 2), data.u16(at + 4)) else {
            return false;
        };
        let _ = write!(parts, ",[{first},{from},{over}]");
    }
    separate(out);
    let _ = write!(out, "[{index},{font},{flags},");
    quote(&String::from_utf16_lossy(&units), out);
    out.push_str(&parts);
    out.push(']');
    true
}

fn name<'a>(g: &mut Globals<'a>, r: &Record<'a>) -> Result<()> {
    let what = "a defined name is cut";
    let flags = need(r.u16(0), what)?;
    let (key, count) = (need(r.u8(2), what)?, usize::from(need(r.u8(3), what)?));
    let size = usize::from(need(r.u16(4), what)?);
    let sheet = need(r.u16(8), what)?;
    let mut text = String::new();
    let mut reader = r.reader(14);
    g.context.characters(&mut reader, count, &mut text)?;
    let is_built_in = flags & 0x20 != 0;
    if is_built_in {
        text = formula::built_in_name(&text).map_or(text, str::to_string);
    }
    // only a formula of many thousands of tokens goes on in another record
    let (tokens, extra) = reader.now.split_at(size.min(reader.now.len()));
    g.context.names.push(text);
    g.context.scopes.push(sheet);
    g.names.push(Name {
        is_hidden: flags & 1 != 0,
        is_built_in,
        flags: flags & 0xfce,
        key,
        comment: String::new(),
        sheet,
        tokens,
        extra,
    });
    Ok(())
}

/// The names with the text of their formulas
fn names(g: &mut Globals, budget: &mut Budget, meta: &mut String) -> Result<()> {
    g.context.is_macro = false;
    meta.push_str(",\"names\":[");
    for (i, name) in g.names.iter().enumerate() {
        if i > 0 {
            meta.push(',');
        }
        let text = formula::decode_name(&g.context, name.tokens, name.extra);
        let own = &g.context.names[i];
        budget.spend(own.len() + text.as_ref().map_or(0, String::len) + 64)?;
        meta.push('[');
        quote(own, meta);
        let _ = write!(meta, ",{},{},{},", name.sheet, name.is_built_in, name.is_hidden);
        match text {
            // one of VBA needs no name: all of it is in the project
            _ if name.flags & 4 != 0 => meta.push('0'),
            // a word that a formula has and that is the name of nothing
            _ if name.tokens.is_empty() && name.flags & 14 == 0 => meta.push_str("\"\""),
            Ok(text) => quote(&text, meta),
            Err(_) => meta.push_str("null"),
        }
        if !name.comment.is_empty() || name.flags & 14 != 0 {
            budget.spend(name.comment.len())?;
            meta.push(',');
            quote(&name.comment, meta);
            let _ = write!(meta, ",{},{}", name.flags, name.key);
        }
        meta.push(']');
    }
    meta.push(']');
    Ok(())
}

/// the tokens of a formula, and what comes after them
#[derive(Clone, Copy)]
struct Tokens<'a> {
    tokens: &'a [u8],
    extra: &'a [u8],
}

impl<'a> Tokens<'a> {
    fn at(data: &'a [u8], at: usize) -> Option<Self> {
        let size = usize::from(u16_at(data, at)?);
        let rest = data.get(at + 2..)?;
        (size <= rest.len()).then(|| Tokens {
            tokens: &rest[..size],
            extra: &rest[size..],
        })
    }

    /// the cell that has the formula for a group
    fn target(&self) -> Option<(u16, u16)> {
        match self.tokens {
            [0x01, a, b, c, d, ..] => Some((u16::from_le_bytes([*a, *b]), u16::from_le_bytes([*c, *d]))),
            _ => None,
        }
    }
}

/// A formula for a group of cells
struct Group<'a> {
    first: (u16, u16),
    last: (u16, u16),
    formula: Tokens<'a>,
    is_array: bool,
}

impl Group<'_> {
    fn has(&self, row: u16, col: u16) -> bool {
        (self.first.0..=self.last.0).contains(&row) && (self.first.1..=self.last.1).contains(&col)
    }

    /// an array of only one cell
    fn is_one(&self) -> bool {
        self.is_array && self.first == self.last
    }
}

/// The cells in the order of the file
#[derive(Default)]
struct Cells<'a> {
    rows: Vec<u16>,
    cols: Vec<u16>,
    types: Vec<u8>,
    values: Vec<f64>,
    styles: Vec<u32>,
    formulas: Vec<(u32, Tokens<'a>)>,
    /// each cell comes after the one before
    is_sorted: bool,
}

impl Cells<'_> {
    fn add(&mut self, at: (u16, u16), style: u16, kind: u8, value: f64, budget: &mut Budget) -> Result<()> {
        budget.spend(CELL_SIZE)?;
        if at.1 >= MAX_COLS {
            return damaged("a cell is out of the sheet");
        }
        if let Some(filled) = &mut budget.filled {
            filled.add(u32::from(at.0) + 1, u32::from(at.1) + 1, kind)?;
        }
        if let (Some(row), Some(col)) = (self.rows.last(), self.cols.last()) {
            self.is_sorted &= (*row, *col) < at;
        }
        self.rows.push(at.0);
        self.cols.push(at.1);
        self.types.push(kind);
        self.values.push(value);
        // zero is no style
        self.styles.push(u32::from(style) + 1);
        Ok(())
    }

    fn truncate(&mut self, count: usize) {
        self.rows.truncate(count);
        self.cols.truncate(count);
        self.types.truncate(count);
        self.values.truncate(count);
        self.styles.truncate(count);
        self.formulas.retain(|(at, _)| (*at as usize) < count);
    }

    fn last(&self) -> Option<(u16, u16)> {
        self.rows.last().copied().zip(self.cols.last().copied())
    }

    /// If a cell would be before this record
    fn is_before(&self, cell: (u16, u16), r: &Record) -> bool {
        match r.kind {
            0x0006 | 0x00bd | 0x00be | 0x00d6 | 0x00fd | 0x0201 | 0x0203..=0x0206 | 0x027e | 0x0406 => {
                r.u16(0).zip(r.u16(2)).is_some_and(|next| cell < next)
            }
            _ => self.last().is_some_and(|last| last.0 == cell.0),
        }
    }

    fn sort(&mut self) {
        let mut order: Vec<u32> = (0..self.rows.len() as u32).collect();
        let place = |i: &u32| (self.rows[*i as usize], self.cols[*i as usize]);
        // it keeps the order of the file for the same cell, and there the last one counts
        order.sort_by_key(place);
        let count = order.len();
        let order: Vec<u32> = (0..count)
            .filter(|i| i + 1 == count || place(&order[*i]) != place(&order[i + 1]))
            .map(|i| order[i])
            .collect();
        fn pick<T: Copy>(list: &[T], order: &[u32]) -> Vec<T> {
            order.iter().map(|i| list[*i as usize]).collect()
        }
        let mut formulas = Vec::with_capacity(self.formulas.len());
        for (i, old) in order.iter().enumerate() {
            if self.types[*old as usize] & FORMULA != 0 {
                if let Ok(at) = self.formulas.binary_search_by_key(old, |formula| formula.0) {
                    formulas.push((i as u32, self.formulas[at].1));
                }
            }
        }
        self.formulas = formulas;
        self.rows = pick(&self.rows, &order);
        self.cols = pick(&self.cols, &order);
        self.types = pick(&self.types, &order);
        self.values = pick(&self.values, &order);
        self.styles = pick(&self.styles, &order);
    }
}

struct RowInfo {
    row: u16,
    height: u16,
    flags: u16,
    style: u16,
}

/// a number in 30 bits
pub fn compact(bits: u32) -> f64 {
    let value = if bits & 2 != 0 {
        f64::from(bits as i32 >> 2)
    } else {
        f64::from_bits(u64::from(bits & 0xffff_fffc) << 32)
    };
    if bits & 1 != 0 {
        value / 100.0
    } else {
        value
    }
}

/// A cell with a number, a text of the workbook, true, false, an error or nothing. `texts` is how many texts
/// the workbook has
#[inline(always)]
fn plain_cell(r: &Record, texts: usize, cells: &mut Cells, strings: &mut Texts, budget: &mut Budget) -> Result<()> {
    let (at, style) = place(r)?;
    match r.kind {
        0x0203 => number(cells, strings, at, style, need(r.f64(6), CUT_CELL)?, budget),
        0x027e => number(cells, strings, at, style, compact(need(r.u32(6), CUT_CELL)?), budget),
        0x00fd => {
            let index = need(r.u32(6), CUT_CELL)?;
            if index as usize >= texts {
                return damaged("the text of a cell is not there");
            }
            cells.add(at, style, SHARED, f64::from(index), budget)
        }
        0x0205 => {
            let (value, is_error) = (need(r.u8(6), CUT_CELL)?, need(r.u8(7), CUT_CELL)?);
            if is_error == 0 {
                return cells.add(at, style, BOOLEAN, f64::from(value.min(1)), budget);
            }
            let index = budget.push(strings, error_text(value))?;
            cells.add(at, style, ERROR, index, budget)
        }
        _ => cells.add(at, style, EMPTY, 0.0, budget),
    }
}

fn row_info(r: &Record) -> Option<RowInfo> {
    Some(RowInfo { row: r.u16(0)?, height: r.u16(6)?, flags: r.u16(12)?, style: r.u16(14)? })
}

/// how much before the place where a sheet breaks may be of something else
const UNSURE: usize = 2 * 8224;
const CUT_CELL: &str = "a cell is cut";
const NOT_CELL: &str = "a record that is not a cell is where one should be";
const WRONG_END: &str = "the end is not where it should be";
const NO_RESULT: &str = "the text of a formula is not there";

fn place(r: &Record) -> Result<((u16, u16), u16)> {
    Ok((
        (need(r.u16(0), CUT_CELL)?, need(r.u16(2), CUT_CELL)?),
        need(r.u16(4), CUT_CELL)?,
    ))
}

/// The row, the first column and the bytes of a record with cells side by side. Its end has the last
/// column, that must say the same as the size
fn several<'a>(r: &Record<'a>, size: usize) -> Result<(u16, u16, &'a [u8])> {
    let (row, first) = (need(r.u16(0), CUT_CELL)?, need(r.u16(2), CUT_CELL)?);
    let end = r.data.len().saturating_sub(2);
    let (cells, last) = (need(r.data.get(4..end), CUT_CELL)?, need(r.u16(end), CUT_CELL)?);
    if cells.len() != (usize::from(last) + 1).saturating_sub(usize::from(first)) * size {
        return damaged("the columns of some cells are wrong");
    }
    Ok((row, first, cells))
}

fn sheet<'a>(
    g: &mut Globals,
    stores: &Stores,
    records: &mut Records<'a>,
    index: usize,
    bound: &Bound,
    limits: Limits,
    mut lost: Option<&mut Lost>,
    budget: &mut Budget,
) -> Result<Sheet> {
    g.context.is_macro = bound.kind == 1;
    let start = records.next().filter(|r| r.kind == BOF);
    let mut previous = 0;
    // where the last record would be, if it was a cell
    let mut gap: Option<(u16, u16)> = None;
    let start = need(start, "a sheet is not where the file says")?;
    if start.u16(2) == Some(0x8000) {
        return error("The file is a chart of Microsoft Graph, not a workbook of Excel");
    }
    let mut meta = String::from("{\"name\":");
    quote(&g.context.sheets[index], &mut meta);
    let _ = write!(meta, ",\"index\":{index},\"state\":{}", bound.state);
    if let Some(was) = g.context.renamed_sheets.get(&index) {
        budget.spend(was.len())?;
        meta.push_str(",\"was\":");
        quote(was, &mut meta);
    }

    let mut not_read = NotRead::default();
    let mut cells = Cells {
        is_sorted: true,
        ..Cells::default()
    };
    let mut strings = Texts::default();
    let mut rows: Vec<RowInfo> = Vec::new();
    let mut default_height = 0;
    let mut options = None;
    let mut groups: Vec<Group> = Vec::new();
    let mut group_at: HashMap<(u16, u16), usize> = HashMap::new();
    let mut merges: Vec<[u16; 4]> = Vec::new();
    let mut links: Vec<([u16; 4], String, String)> = Vec::new();
    // if the last one was read
    let mut has_link = false;
    let mut cols = String::new();
    let mut selections = String::new();
    let mut margins = [None; 4];
    // the formula whose text comes in the next record
    let mut waits: Option<usize> = None;
    let mut drawing = Drawing::default();
    let mut header = Drawing::default();
    let mut background = None;
    let mut printer = Vec::new();
    let mut notes = Notes::default();
    let mut rules = Rules::default();
    let mut filters = Filters::default();
    let mut extras = Extras::default();
    let mut data_tables: HashMap<(u16, u16), DataTable> = HashMap::new();
    let mut tables = Tables::default();
    let mut queries = Queries::default();
    let mut pivots = Views::default();
    let mut views = xls_views::Views::default();
    // a chart in the sheet has records of its own
    let mut depth = 0;
    let mut chart = Chart::default();
    let mut charts = String::new();
    // what the user drew in it
    let mut inner = Drawing::default();
    let mut media = Vec::new();
    let is_chart = bound.kind == 2;
    let is_only_cells = g.is_only_cells;
    // where each of the last records ends, and how many cells there were before it
    let mut trail: VecDeque<(usize, usize)> = VecDeque::new();
    loop {
        // most records are these, and nothing below is about them
        while lost.is_none() && gap.is_none() && depth == 0 && !views.is_open() && !is_chart {
            let Some(r) = records.plain() else {
                break;
            };
            previous = r.kind;
            if r.kind != 0x0208 {
                plain_cell(&r, g.strings.ends.len(), &mut cells, &mut strings, budget)?;
                continue;
            }
            if !is_only_cells {
                budget.spend(ROW_SIZE)?;
                rows.extend(row_info(&r));
            }
        }
        let r = match (next(records, "the end of a sheet is not there"), &mut lost) {
            (Err(Fail::Damaged(_)), Some(lost)) => {
                lost.others += 1;
                // Bytes of something else may look like a cell, but not for long
                if lost.is_guess && !records.is_at_end() {
                    let from = records.at.saturating_sub(UNSURE);
                    let first = trail.iter().find(|(at, _)| *at >= from);
                    cells.truncate(first.map_or(cells.rows.len(), |(_, count)| *count));
                    waits = waits.filter(|at| *at < cells.rows.len());
                }
                // a chart that lacks its end
                not_read.add("charts", usize::from(depth > 0 && !is_chart));
                break;
            }
            (r, _) => r?,
        };
        if lost.as_ref().is_some_and(|lost| lost.is_guess) {
            trail.push_back((records.at, cells.rows.len()));
            while trail.front().is_some_and(|(at, _)| at + UNSURE < records.at) {
                trail.pop_front();
            }
        }
        // the same things once more, for a view that a user made
        if depth == 0 && views.add(&g.context, &r, &mut media, &mut not_read, budget)? {
            continue;
        }
        if is_only_cells && depth > 0 {
            match r.kind {
                BOF => depth += 1,
                EOF => depth -= 1,
                _ => {}
            }
            continue;
        }
        if is_chart && !is_only_cells && depth == 0 && chart.add(&g.context, &r, budget)? {
            continue;
        }
        if depth > 0 {
            if depth == 1 && !chart.add(&g.context, &r, budget)? {
                let before = chart.page.len();
                if xls_views::page(&g.context, &r, None, &mut chart.page, &mut chart.margins, &mut not_read, budget)? {
                    budget.spend(chart.page.len() - before)?;
                }
                let result = match r.kind {
                    HEADER_PICTURE if r.data.len() > HEADER_START => {
                        not_read.add("headerImages", 1);
                        Ok(())
                    }
                    0x00ec => inner.add(&r, budget),
                    0x005d => inner.object(&g.context, &r, &Stores::default(), &mut media, budget),
                    0x01b6 => inner.text(&g.context, &r, budget),
                    COORDINATES => inner.old.points(&r, budget),
                    IMAGE => inner.old.image(&r, &mut media, budget).map(|_| ()),
                    _ => Ok(()),
                };
                match result {
                    // the rest of the file is good
                    Err(Fail::Error(_) | Fail::Damaged(_)) => not_read.add("shapeParts", 1),
                    other => other?,
                }
            }
            match r.kind {
                BOF => depth += 1,
                EOF => {
                    depth -= 1;
                    if depth == 0 {
                        drawing.go_on(r.more(), budget)?;
                        let chart = std::mem::take(&mut chart);
                        if chart.external > 0 {
                            not_read.add("externalFormulas", chart.external);
                        }
                        separate(&mut charts);
                        let mut inner = std::mem::take(&mut inner);
                        let shapes = inner.json(&Stores::default(), &mut media, budget)?;
                        // what is about shapes that are not there
                        if shapes == "[]" {
                            not_read.add("shapes", inner.count());
                        }
                        if inner.is_cut() {
                            not_read.add("shapes", 1);
                        }
                        inner.old.lost.iter().for_each(|what| not_read.add(what, 1));
                        let _ = write!(
                            charts,
                            "{{\"object\":{},{},\"shapes\":{shapes},\"connections\":{}}}",
                            drawing.last_object(),
                            chart.json(),
                            inner.connections(budget)?
                        );
                    }
                }
                _ => {}
            }
            continue;
        }
        let before = std::mem::replace(&mut previous, r.kind);
        if is_of_cells(r.kind) {
            let is_whole = r.more().is_empty() || !matches!(r.kind, 0x00bd | 0x00be) && size_of(r.kind, g.context.is_biff8).is_none();
            let was_cell = gap.take().filter(|cell| cells.is_before(*cell, &r));
            if !is_whole || was_cell.is_some() {
                let Some(lost) = &mut lost else {
                    return damaged(NOT_CELL);
                };
                was_cell.iter().for_each(|cell| lost.cells.push(*cell));
                if !is_whole {
                    lost.cell(place(&r).ok().map(|(cell, _)| cell));
                    continue;
                }
            }
        } else {
            gap = None;
            // merged cells, links, comments and what a program for data writes have a place too
            let has_place = matches!(r.kind, 0x00e5 | 0x01b8 | 0x0800 | 0x001c | 0x1065);
            // and so does an object, that starts with the number and the size of its first part
            let is_object = r.kind == BOF || r.kind == 0x005d && r.u32(0) == Some(0x0012_0015);
            if is_of_cells(before) && !has_place && !is_object {
                let as_cell = place(&r).ok().filter(|(_, style)| g.is_bare || u32::from(*style) < g.styles);
                gap = as_cell.map(|(cell, _)| cell).filter(|cell| cell.1 < 256 && cells.last().is_none_or(|last| last < *cell));
                if gap.is_some() && is_impossible(&r) {
                    let Some(lost) = &mut lost else {
                        return damaged(NOT_CELL);
                    };
                    lost.cell(gap.take());
                    continue;
                }
            }
            not_read.add("repairs", usize::from(r.kind > LAST_KIND));
        }
        if let Some(lost) = &mut lost {
            let is_formula = matches!(r.kind, 0x0006 | 0x0206 | 0x0406);
            if is_formula {
                // the one before has no result
                waits.take().iter().for_each(|at| lost.cells.push((cells.rows[*at], cells.cols[*at])));
            }
            if r.kind == EOF && !r.data.is_empty() {
                lost.others += 1;
                break;
            }
            if !is_whole(&g.context, &r) {
                let is_group = matches!(r.kind, 0x0021 | 0x0221 | 0x04bc);
                lost.cell(place(&r).ok().map(|(cell, _)| cell).filter(|cell| !is_group && cell.1 < MAX_COLS));
                continue;
            }
            let is_text = r.kind == 0x00fd;
            if is_text && r.u32(6).is_some_and(|index| index as usize >= g.strings.ends.len()) {
                let (at, style) = place(&r)?;
                cells.add(at, style, EMPTY, 0.0, budget)?;
                lost.cells.push(at);
                continue;
            }
            if r.kind == 0x0207 {
                let is_good = !matches!(g.context.string(&mut r.reader(0), false), Err(Fail::Damaged(_)));
                match waits {
                    Some(at) if !is_good => {
                        waits = None;
                        lost.cells.push((cells.rows[at], cells.cols[at]));
                        continue;
                    }
                    // that of a formula that is not there
                    None => continue,
                    Some(_) => {}
                }
            }
        }
        // merged cells, links, the text of a formula and the options of the sheet
        let is_about_cells = matches!(r.kind, EOF | BOF | 0x0081 | 0x00e5 | 0x01b8 | 0x0207) || is_of_cells(r.kind);
        if is_only_cells && !is_about_cells {
            continue;
        }
        match r.kind {
            EOF if !r.data.is_empty() => return damaged(WRONG_END),
            EOF => break,
            BOF => {
                depth = 1;
            }

            // cells
            0x0201 | 0x0203 | 0x0205 | 0x00fd | 0x027e => plain_cell(&r, g.strings.ends.len(), &mut cells, &mut strings, budget)?,
            0x00bd => {
                let (row, first, cells_here) = several(&r, 6)?;
                for (i, b) in cells_here.chunks_exact(6).enumerate() {
                    let (style, bits) = (u16::from_le_bytes([b[0], b[1]]), u32::from_le_bytes([b[2], b[3], b[4], b[5]]));
                    let at = (row, first.saturating_add(i as u16));
                    number(&mut cells, &mut strings, at, style, compact(bits), budget)?;
                }
            }
            0x00be => {
                let (row, first, styles) = several(&r, 2)?;
                for (i, b) in styles.chunks_exact(2).enumerate() {
                    let at = (row, first.saturating_add(i as u16));
                    cells.add(at, u16::from_le_bytes([b[0], b[1]]), EMPTY, 0.0, budget)?;
                }
            }
            // a text in the cell, and maybe its fonts
            0x0204 | 0x00d6 => {
                let (at, style) = place(&r)?;
                let mut reader = r.reader(6);
                let text = g.context.string(&mut reader, false)?;
                let index = budget.push(&mut g.strings, &text)?;
                if r.kind == 0x00d6 {
                    cell_fonts(g, &mut reader, index as u32, budget)?;
                }
                cells.add(at, style, SHARED, index, budget)?;
            }
            // the last two are the numbers from before Excel 5.0, which some programs still write
            0x0006 | 0x0206 | 0x0406 => {
                let (at, style) = place(&r)?;
                let result = need(r.data.get(6..14), CUT_CELL)?;
                let (mut kind, mut value) = (EMPTY, 0.0);
                if let Some(at) = waits.take() {
                    return damaged_at(NO_RESULT, (cells.rows[at], cells.cols[at]));
                }
                if result[6..] != [0xff, 0xff] {
                    kind = NUMBER;
                    value = need(r.f64(6), CUT_CELL)?;
                    if !value.is_finite() {
                        kind = ERROR;
                        value = budget.push(&mut strings, "#NUM!")?;
                    }
                } else {
                    match result[0] {
                        0 => waits = Some(cells.rows.len()),
                        1 => (kind, value) = (BOOLEAN, f64::from(result[2].min(1))),
                        2 => (kind, value) = (ERROR, budget.push(&mut strings, error_text(result[2]))?),
                        // a text without characters
                        _ => (kind, value) = (RESULT, budget.push(&mut strings, "")?),
                    }
                }
                let tokens = need(Tokens::at(r.data, 20), CUT_CELL)?;
                cells.formulas.push((cells.rows.len() as u32, tokens));
                cells.add(at, style, kind | FORMULA, value, budget)?;
            }
            0x0207 => {
                if let Some(at) = waits.take() {
                    let text = g.context.string(&mut r.reader(0), false)?;
                    cells.values[at] = budget.push(&mut strings, &text)?;
                    cells.types[at] = RESULT | FORMULA;
                } else if cells.types.last().is_none_or(|kind| kind & FORMULA == 0) {
                    return damaged("a text is not that of a formula");
                }
            }
            0x04bc | 0x0221 | 0x0021 => {
                let is_array = r.kind != 0x04bc;
                let range = need(r.data.get(..6), CUT_CELL)?;
                let formula = need(Tokens::at(r.data, if is_array { 12 } else { 8 }), CUT_CELL)?;
                let word = |at: usize| u16::from_le_bytes([range[at], range[at + 1]]);
                let group = Group {
                    first: (word(0), u16::from(range[4])),
                    last: (word(2), u16::from(range[5])),
                    formula,
                    is_array,
                };
                budget.spend(64)?;
                group_at.insert(group.first, groups.len());
                // it comes after the first cell that uses it
                if let (Some(row), Some(col)) = (cells.rows.last(), cells.cols.last()) {
                    if group.has(*row, *col) {
                        group_at.insert((*row, *col), groups.len());
                    }
                }
                groups.push(group);
            }
            0x0236 => match data_table(&r) {
                Some((first, table)) => {
                    budget.spend(LINK_SIZE)?;
                    if data_tables.insert(first, table).is_some() {
                        not_read.add("dataTables", 1);
                    }
                }
                None => not_read.add("dataTables", 1),
            },

            // rows and columns
            0x0208 => {
                budget.spend(ROW_SIZE)?;
                match row_info(&r) {
                    Some(info) => rows.push(info),
                    None => not_read.add("sizes", 1),
                }
            }
            0x007d => {
                if r.data.len() < 10 {
                    not_read.add("sizes", 1);
                    continue;
                }
                separate(&mut cols);
                let _ = write!(cols, "[{}", r.u16(0).unwrap_or(0));
                for number in words(&r, 5).skip(1) {
                    let _ = write!(cols, ",{number}");
                }
                cols.push(']');
                budget.spend(256)?;
            }
            0x0225 => {
                default_height = r.u16(2).unwrap_or(0);
                list(&mut meta, "defaultHeight", words(&r, 2));
            }
            0x0055 => list(&mut meta, "defaultWidth", words(&r, 1)),
            0x0099 => list(&mut meta, "standardWidth", words(&r, 1)),
            // the macros are in the language of a country, and not in that of Excel
            0x0061 => meta.push_str(",\"isIntl\":1"),
            0x00e5 => {
                let count = usize::from(r.u16(0).unwrap_or(0));
                for b in r.data.get(2..).unwrap_or(b"").chunks_exact(8).take(count) {
                    let word = |at: usize| u16::from_le_bytes([b[at], b[at + 1]]);
                    // rows come first
                    merges.push([word(0), word(4), word(2), word(6)]);
                }
            }

            // what the window and the paper show
            0x023e => list(&mut meta, "view", words(&r, 9)),
            0x00a0 => list(&mut meta, "zoom", words(&r, 2)),
            0x0041 => list(&mut meta, "pane", words(&r, 5)),
            0x001d => {
                separate(&mut selections);
                let (pane, row, col) = (r.u8(0).unwrap_or(3), r.u16(1).unwrap_or(0), r.u16(3).unwrap_or(0));
                let _ = write!(selections, "[{pane},{row},{col}]");
            }
            0x0862 => {
                list(&mut meta, "tab", r.u8(16).map(|color| color & 127));
                // the kind of its exact color, the color and the tint
                if let (Some(kind @ 1..=3), Some(color), Some(tint)) = (r.u32(24), r.u32(28), r.f64(32)) {
                    if tint.is_finite() {
                        list(&mut meta, "tabColor", [f64::from(kind), f64::from(color), tint]);
                    }
                }
            }
            0x0014 | 0x0015 | 0x001a | 0x001b | 0x0026..=0x0029 | 0x0083 | 0x0084 | 0x00a1 | 0x089c => {
                xls_views::page(&g.context, &r, None, &mut meta, &mut margins, &mut not_read, budget)?;
            }
            // how big the chart is on its page
            0x0033 if is_chart => list(&mut meta, "printSize", words(&r, 1)),
            // each record says again what it is, also if it only goes on
            HEADER_PICTURE => header.go_on(&[&r.whole(HEADER_START)], budget)?,
            0x002a => list(&mut meta, "headings", words(&r, 1)),
            0x002b => list(&mut meta, "gridLines", words(&r, 1)),
            0x0081 => {
                options = r.u16(0);
                list(&mut meta, "options", words(&r, 1));
            }

            // protection
            0x0012 => list(&mut meta, "protect", words(&r, 1)),
            0x0063 => list(&mut meta, "protectObjects", words(&r, 1)),
            0x00dd => list(&mut meta, "protectScenarios", words(&r, 1)),
            0x0013 if r.u16(0).unwrap_or(0) != 0 => list(&mut meta, "password", words(&r, 1)),
            0x0867 if r.u16(12) == Some(2) => list(&mut meta, "allow", r.u32(19)),

            0x01b8 => {
                // no sheet of an .xls has more columns
                let known = link(&g.context, &r).filter(|([top, left, bottom, right], _)| top <= bottom && left <= right && *right <= 0xff);
                has_link = known.is_some();
                match known {
                    Some((range, target)) => {
                        budget.spend(LINK_SIZE + target.len())?;
                        links.push((range, target, String::new()));
                    }
                    None => not_read.add("hyperlinks", 1),
                }
            }

            // the text that comes up over the last link
            0x0800 if has_link => {
                let mut text = String::new();
                r.reader(10).wide(r.data.len().saturating_sub(10) / 2, true, &mut text);
                if let Some(link) = links.last_mut() {
                    budget.spend(text.len())?;
                    link.2 = text.split('\0').next().unwrap_or("").to_string();
                }
            }

            0x009d => meta.push_str(",\"hasFilter\":1"),
            0x009e => {
                if !filters.old(&g.context, &r, budget)? {
                    not_read.add("filterCriteria", 1);
                }
            }
            0x087e => filters.new_one(&r, budget)?,
            0x087f => {
                if !extras.go_on(&g.context, &r, budget)? {
                    filters.go_on(&g.context, &r, budget)?;
                }
            }
            0x0895 => extras.sort(&r, budget)?,
            0x009b => meta.push_str(",\"isFiltered\":1"),
            0x0090 => meta.push_str(",\"hasSort\":1"),
            0x0868 => {
                if !extras.feature(&g.context, &r, budget)? {
                    not_read.add(if r.u16(12) == Some(4) { "smartTags" } else { "features" }, 1);
                }
            }
            0x086c => extras.watch(&r, budget)?,
            0x088b => list(&mut meta, "pageLayout", [12, 14].map(|at| r.u16(at).unwrap_or(0))),
            0x000c | 0x000d | 0x000f | 0x0011 | 0x005f => {
                let name = match r.kind {
                    0x000c => "calcCount",
                    0x000d => "calcMode",
                    0x000f => "isA1",
                    0x0011 => "iterates",
                    _ => "calculatesToSave",
                };
                list(&mut meta, name, words(&r, 1));
            }
            0x0010 => list(&mut meta, "calcDelta", r.f64(0).filter(|delta| delta.is_finite())),
            0x01ba => {
                if let Some(name) = not_read.or(g.context.string(&mut r.reader(0), false), "repairs")? {
                    meta.push_str(",\"codeName\":");
                    quote(&name, &mut meta);
                }
            }
            // a chart has it too, but it has no cells for the result
            0x0050 if !is_chart => {
                list(&mut meta, "consolidation", words(&r, 4));
                extras.consolidates = true;
            }
            0x0051 | 0x0052 | 0x01b5 => {
                if !extras.source(&g.context, &r, budget)? {
                    not_read.add("consolidation", 1);
                }
            }
            0x00b0 if g.context.is_biff8 => {
                queries.finish(budget)?;
                pivots.start(&r, budget)?;
            }
            0x00b0 => not_read.add("pivotTables", 1),
            kind if pivots.is_open() && xls_pivots::is_part(kind) && pivots.go_on(&g.context, &r, budget)? => {}
            0x01ad if g.context.is_biff8 => {
                pivots.finish(budget)?;
                queries.start(&g.context, &r, budget)?;
            }
            0x01ad => not_read.add("queryTables", 1),
            0x00cd | 0x00dc | 0x0802..=0x0807 | 0x080a | 0x0864 => queries.go_on(&g.context, &r, budget)?,
            0x001c => {
                not_read.or(notes.add(&g.context, &r, budget), "comments")?;
            }
            0x01be => {
                if !rules.validation(&g.context, &r, budget)? {
                    not_read.add("dataValidations", 1);
                }
            }
            0x01b0 | 0x0879 => rules.group(&r, r.kind == 0x0879, budget)?,
            0x01b1 | 0x087a => {
                if !rules.rule(&g.context, &r, r.kind == 0x087a, budget)? {
                    not_read.add("conditionalFormattings", 1);
                }
            }
            0x087b => rules.more(&r, budget)?,
            0x004d => {
                let bytes = r.whole(0);
                budget.spend(bytes.len())?;
                if is_printer(&bytes) {
                    printer = bytes[2..].to_vec();
                } else {
                    not_read.add("printerSettings", 1);
                }
            }
            // how the sheet shows how to say its texts, and the cells that do it
            0x00ef => {
                let count = usize::from(r.u16(4).unwrap_or(0));
                let numbers = (0..count * 4).map_while(|i| r.u16(6 + i * 2));
                list(&mut meta, "phonetic", words(&r, 2).chain(numbers));
            }
            0x0801 => not_read.add("webOptions", 1),
            0x0872 | 0x0878 => tables.start(&g.context, &r, budget)?,
            0x0875 => tables.go_on(&r, budget)?,
            0x0877 => tables.more(&g.context, &r, budget)?,
            0x00ae => list(&mut meta, "scenario", words(&r, 3).skip(1)),
            0x00af => {
                if !filters.scenario(&g.context, &r, budget)? {
                    not_read.add("scenarios", 1);
                }
            }
            0x00e9 => match drawing::background(&r, budget)? {
                Some(medium) => background = Some(medium),
                None => not_read.add("images", 1),
            },
            0x00ec => drawing.add(&r, budget)?,
            0x005d => {
                if not_read.or(drawing.object(&g.context, &r, stores, &mut media, budget), "shapes")?.is_none() {
                    drawing.lose_object(r.more(), budget)?;
                }
            }
            COORDINATES => drawing.old.points(&r, budget)?,
            IMAGE => {
                if let Some(Some(medium)) = not_read.or(drawing.old.image(&r, &mut media, budget), "images")? {
                    background = Some(medium);
                }
            }
            0x01b6 => {
                not_read.or(drawing.text(&g.context, &r, budget), "shapeParts")?;
            }
            _ => {}
        }
        if is_cut(&r, g.context.is_biff8) {
            not_read.add("repairs", 1);
        }
        if r.kind == 0x01ba {
            budget.spend(r.data.len() * 6)?;
        }
        // A sheet has each of these once, and a hostile file many times
        if meta.len() > 1 << 20 {
            return damaged("a sheet has the same properties again and again");
        }
    }

    if let Some(at) = waits {
        let cell = (cells.rows[at], cells.cols[at]);
        match &mut lost {
            Some(lost) => lost.cells.push(cell),
            None => return damaged_at(NO_RESULT, cell),
        }
    }
    if let Some(lost) = &mut lost {
        lost.last = cells.last();
    }
    if !cells.is_sorted {
        cells.sort();
    }
    look_at_styles(g, &mut cells, lost.as_deref_mut())?;
    let mut out = read::Sheet::default();
    out.strings = strings;
    if is_only_cells {
        // their results are values as all others
        cells.formulas.clear();
        cells.types.iter_mut().for_each(|kind| *kind &= !FORMULA);
    }
    let data_table_list = formulas(&g.context, &mut cells, &groups, &group_at, &mut data_tables, &mut out, &mut not_read, budget)?;
    // those without their first cell
    not_read.add("dataTables", data_tables.len());
    let row_info = join_rows(&cells.rows, rows, default_height, limits, &mut out)?;
    out.cols = cells.cols.iter().map(|col| u32::from(*col) + 1).collect();
    out.types = cells.types;
    out.values = cells.values;
    out.styles = cells.styles;

    let merges = separate_merges(merges, &mut not_read, budget)?;
    let _ = write!(meta, ",\"cols\":[{cols}],\"selections\":[{selections}],\"margins\":[");
    for (i, margin) in margins.iter().enumerate() {
        let comma = if i > 0 { "," } else { "" };
        let _ = match margin {
            Some(margin) => write!(meta, "{comma}{margin}"),
            None => write!(meta, "{comma}null"),
        };
    }
    meta.push_str("],\"links\":[");
    let mut places = Vec::new();
    // the links of many cells, of a formula and of a cell that is not in the file
    let mut link_ranges = String::new();
    for (i, (range, target, tooltip)) in links.iter().enumerate() {
        if i > 0 {
            meta.push(',');
        }
        meta.push('[');
        quote(target, &mut meta);
        if !tooltip.is_empty() {
            meta.push(',');
            quote(tooltip, &mut meta);
        }
        meta.push(']');
        let [top, left, bottom, right] = range.map(|at| u32::from(at) + 1);
        if !link_cells(&out, *range, i as u32, &mut places, budget)? || (top, left) != (bottom, right) {
            budget.spend(LINK_SIZE)?;
            let comma = if link_ranges.is_empty() { "" } else { "," };
            let _ = write!(link_ranges, "{comma}[{i},{top},{left},{bottom},{right}]");
        }
    }
    let _ = write!(meta, "],\"linkRanges\":[{link_ranges}]");
    if is_chart {
        if chart.external > 0 {
            not_read.add("externalFormulas", chart.external);
        }
        let _ = write!(charts, "{{{}}}", chart.json());
    }
    if rules.missing > 0 {
        not_read.add("conditionalFormattings", rules.missing);
    }
    tables.finish(&g.context, budget)?;
    not_read.add("tables", tables.lost);
    not_read.add("tableParts", tables.parts);
    queries.finish(budget)?;
    not_read.add("queryTables", queries.lost);
    not_read.add("queryParts", queries.parts);
    pivots.finish(budget)?;
    not_read.add("pivotTables", pivots.lost);
    not_read.add("pivotParts", pivots.parts);
    drawing.old.lost.iter().for_each(|what| not_read.add(what, 1));
    if header.is_damaged() {
        not_read.add("headerImages", 1);
    }
    not_read.add("shapeParts", drawing.cut);
    if drawing.is_cut() {
        not_read.add("shapes", 1);
    }
    not_read.json(&mut meta);
    g.lost.extend(not_read.0.iter().map(|(what, _)| *what));
    if let Some(lost) = lost {
        lost.json(&mut meta);
    }
    meta.push('}');
    let more = format!(
        "{{\"shapes\":{},\"headers\":{},\"connections\":{},\"notes\":[{}],\"validations\":[{}],\"conditions\":[{}],\"filters\":[{}],\"newFilters\":[{}],\"scenarios\":[{}],\"features\":[{}],\"watches\":[{}],\"sorts\":[{}],\"dataTables\":[{data_table_list}],\"sources\":[{}],\"tables\":[{}],\"queries\":[{}],\"pivots\":[{}],\"views\":[{}],\"charts\":[{}]}}",
        drawing.json(stores, &mut media, budget)?,
        header.json(&Stores::default(), &mut media, budget)?,
        drawing.connections(budget)?,
        notes.json,
        rules.validations,
        rules.conditions,
        filters.old,
        filters.new,
        filters.scenarios,
        extras.features,
        extras.watches,
        extras.sorts,
        extras.sources,
        tables.json,
        queries.json(),
        pivots.json,
        views.json,
        charts
    );
    Ok(Sheet {
        kind: bound.kind,
        index: index as u32,
        name: g.context.sheets[index].clone(),
        state: bound.state,
        is_dialog: bound.kind == 0 && options.is_some_and(|options| options & 16 != 0),
        is_renamed: g.context.renamed_sheets.contains_key(&index),
        meta,
        more,
        background,
        printer,
        media,
        cells: out,
        rows: row_info,
        merges,
        links: places,
    })
}

/// Two bytes, and then a DEVMODEW: how big it is without the part of the driver, and with it. An
/// .xlsx has the same. A Mac and Excel 5.0 have something else
pub fn is_printer(bytes: &[u8]) -> bool {
    let data = Record::of(bytes);
    let sizes = data.u16(2 + 68).zip(data.u16(2 + 70));
    data.u16(0) == Some(0) && sizes.is_some_and(|(own, driver)| usize::from(own) + usize::from(driver) + 2 == bytes.len())
}

fn number(cells: &mut Cells, strings: &mut Texts, at: (u16, u16), style: u16, value: f64, budget: &mut Budget) -> Result<()> {
    if value.is_finite() {
        return cells.add(at, style, NUMBER, value, budget);
    }
    // Excel has no such numbers
    let index = budget.push(strings, "#NUM!")?;
    cells.add(at, style, ERROR, index, budget)
}

/// The comments: `[row, column, flags, shape, author, text]`. The text is in the shape, but Excel 5.0
/// has it here
#[derive(Default)]
struct Notes {
    json: String,
    /// how much of the last text comes in other records
    left: usize,
}

impl Notes {
    fn add(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<()> {
        let what = "a comment is cut";
        let [row, col, third] = [0, 2, 4].map(|at| r.u16(at));
        let (row, col, third) = (need(row, what)?, need(col, what)?, need(third, what)?);
        let mut text = String::new();
        if context.is_biff8 {
            let id = need(r.u16(6), what)?;
            // some programs write nothing if there is no author
            if r.data.len() > 8 {
                text = context.string(&mut r.reader(8), false)?;
            }
            budget.spend(text.len() + 1000)?;
            separate(&mut self.json);
            let _ = write!(self.json, "[{row},{col},{third},{id},");
            quote(&text, &mut self.json);
            self.json.push(']');
            return Ok(());
        }
        let goes_on = row == 0xffff;
        if goes_on && self.left == 0 {
            return Ok(());
        }
        if !goes_on {
            self.left = usize::from(third);
            budget.spend(1000)?;
            separate(&mut self.json);
            let _ = write!(self.json, "[{row},{col},0,0,\"\",\"\"]");
        }
        let count = self.left.min(r.data.len().saturating_sub(6));
        context.characters(&mut r.reader(6), count, &mut text)?;
        self.left -= count;
        budget.spend(text.len())?;
        // before the quote and the bracket
        let mut quoted = String::new();
        quote(&text, &mut quoted);
        self.json.truncate(self.json.len() - 2);
        self.json.push_str(&quoted[1..]);
        self.json.push(']');
        Ok(())
    }
}

/// the fonts after a text in a cell
fn cell_fonts(g: &mut Globals, reader: &mut Reader, index: u32, budget: &mut Budget) -> Result<()> {
    let is_biff8 = g.context.is_biff8;
    let mut word = || if is_biff8 { reader.u16() } else { reader.u8().map(u16::from) };
    let count = word().unwrap_or(0);
    if count == 0 {
        return Ok(());
    }
    budget.spend(usize::from(count) * 100)?;
    g.runs.extend([index, u32::from(count)]);
    for _ in 0..count {
        g.runs.push(u32::from(need(word(), CUT_CELL)?));
        g.runs.push(u32::from(need(word(), CUT_CELL)?));
    }
    Ok(())
}

/// The texts of the formulas. A formula for a group is written for each of its cells, but that of
/// an array is only in the first one, as in an .xlsx
fn formulas(
    context: &Context,
    cells: &mut Cells,
    groups: &[Group],
    group_at: &HashMap<(u16, u16), usize>,
    data_tables: &mut HashMap<(u16, u16), DataTable>,
    out: &mut read::Sheet,
    not_read: &mut NotRead,
    budget: &mut Budget,
) -> Result<String> {
    /// if the place is wrong, the group is one of the last ones
    const NEAR: usize = 16;
    let mut tables = String::new();
    let mut copies = HashMap::new();
    for (cell, own) in std::mem::take(&mut cells.formulas) {
        let i = cell as usize;
        let at = (cells.rows[i], cells.cols[i]);
        let mut share = None;
        let mut is_value = false;
        let mut text = Err(Why::Unknown);
        if let Some(target) = own.target() {
            let near = || groups.iter().rev().take(NEAR).find(|group| group.has(at.0, at.1));
            let group = group_at.get(&target).map(|at| &groups[*at]).filter(|group| group.has(at.0, at.1));
            if let Some(group) = group.or_else(near) {
                is_value = group.is_array && group.first != at;
                if !is_value {
                    budget.spend(group.formula.tokens.len())?;
                    text = formula::decode(context, group.formula.tokens, group.formula.extra, at);
                }
                if group.is_array {
                    share = Some((group.first, group.last));
                }
            } else if let Some(index) = copies.get(&target).or_else(|| group_at.get(&target)).copied().filter(|at| groups[*at].is_one()) {
                // LibreOffice writes so an array of one cell that is a copy of the one next to it, or of its copy
                let group = &groups[index];
                copies.insert(at, index);
                budget.spend(group.formula.tokens.len())?;
                text = formula::decode_copy(context, group.formula.tokens, group.formula.extra, group.first, at);
                share = Some((at, at));
            }
        } else if own.tokens.first() == Some(&0x02) {
            // the result of a data table, and the first cell says what the table is
            if let Some(table) = data_tables.remove(&at) {
                let index = budget.push(&mut out.formulas, "")?;
                let first = address(at);
                let is_one = at == table.last;
                let reference = if is_one { first.clone() } else { format!("{first}:{}", address(table.last)) };
                out.shares.push(index as u32, [Some(b"dataTable"), None, Some(reference.as_bytes())]);
                separate(&mut tables);
                let _ = write!(tables, "[\"{first}\",{}]", table.text);
                continue;
            }
            is_value = true;
        } else {
            text = formula::decode(context, own.tokens, own.extra, at);
        }
        match text {
            Ok(text) => {
                let index = budget.push(&mut out.formulas, &text)?;
                if let Some((first, last)) = share {
                    let reference = format!("{}:{}", address(first), address(last));
                    out.shares
                        .push(index as u32, [Some(b"array"), None, Some(reference.as_bytes())]);
                }
            }
            Err(why) => {
                cells.types[i] &= !FORMULA;
                if !is_value {
                    let feature = match why {
                        Why::External => "externalFormulas",
                        Why::Pivot => "pivotFormulas",
                        Why::Unknown => "formulas",
                    };
                    not_read.add(feature, 1);
                }
            }
        }
    }
    Ok(tables)
}

/// A what-if data table: the last of its cells, and `flags,"first input","second input"`
struct DataTable {
    last: (u16, u16),
    text: String,
}

/// The first cell of the table too, or None if it is damaged. MS-XLS 2.4.319
fn data_table(r: &Record) -> Option<((u16, u16), DataTable)> {
    let (first, last) = ((r.u16(0)?, u16::from(r.u8(4)?)), (r.u16(2)?, u16::from(r.u8(5)?)));
    let flags = r.u16(6)?;
    let has_two = flags & 8 != 0;
    // LibreOffice writes the rows with four bytes, and what is not there as other four
    let is_wide = match (r.data.len(), has_two) {
        (16, _) => false,
        (18, false) | (20, true) => true,
        _ => return None,
    };
    let mut text = flags.to_string();
    for (i, gone, is_there) in [(0, 16, true), (1, 32, has_two)] {
        let cell = if !is_there {
            (0, 0)
        } else if is_wide {
            (u16::try_from(r.u32(8 + i * 6)?).ok()?, r.u16(12 + i * 6)?)
        } else {
            (r.u16(8 + i * 4)?, r.u16(10 + i * 4)?)
        };
        // one that the user took away has no place
        if !is_there || flags & gone != 0 {
            text.push_str(",null");
        } else if cell.1 > 255 {
            return None;
        } else {
            let _ = write!(text, ",\"{}\"", address(cell));
        }
    }
    (first.0 <= last.0 && first.1 <= last.1).then_some((first, DataTable { last, text }))
}

/// zero-based row and column
fn address((row, col): (u16, u16)) -> String {
    let mut letters = String::new();
    let mut number = u32::from(col) + 1;
    while number > 0 {
        letters.insert(0, char::from(b'A' + ((number - 1) % 26) as u8));
        number = (number - 1) / 26;
    }
    format!("{letters}{}", u32::from(row) + 1)
}

/// The rows with cells, and the rows that only have a height or something else of their own
fn join_rows(cells: &[u16], mut infos: Vec<RowInfo>, default_height: u16, limits: Limits, out: &mut read::Sheet) -> Result<Vec<u32>> {
    const HIDDEN: u16 = 0x20;
    const OWN_HEIGHT: u16 = 0x40;
    const OWN_STYLE: u16 = 0x80;
    infos.sort_by_key(|info| info.row);
    let mut infos = infos.into_iter().peekable();
    let mut packed = Vec::new();
    let mut i = 0;
    let add = |row: u16, from: usize, to: usize, out: &mut read::Sheet| -> Result<()> {
        if limits.max_cols > 0 && to - from > limits.max_cols {
            return Err(Fail::Error(format!("Max column count ({}) exceeded", limits.max_cols)));
        }
        out.rows.push(u32::from(row) + 1);
        out.ends.push(to as u32);
        if limits.max_rows > 0 && out.rows.len() > limits.max_rows {
            return Err(Fail::Error(format!("Max row count ({}) exceeded", limits.max_rows)));
        }
        Ok(())
    };
    let mut take_info = |info: &RowInfo, at: usize| {
        // the first bit says that it is the height of all rows
        let height = if info.height & 0x8000 != 0 { 0 } else { info.height };
        let is_own = info.flags & OWN_HEIGHT != 0 || (height != default_height && height > 0);
        let height = if is_own { height } else { 0 };
        let flags = info.flags & (7 | HIDDEN | OWN_HEIGHT | OWN_STYLE);
        if height == 0 && flags & !OWN_HEIGHT == 0 {
            return false;
        }
        let style = if flags & OWN_STYLE != 0 { u32::from(info.style & 0xfff) + 1 } else { 0 };
        packed.extend([at as u32, u32::from(height), u32::from(flags & (7 | HIDDEN | OWN_HEIGHT)), style]);
        true
    };
    loop {
        let row = cells.get(i).copied();
        while let Some(info) = infos.next_if(|info| row.is_none_or(|row| info.row < row)) {
            // the last one of a row counts
            if infos.peek().is_none_or(|next| next.row != info.row) && take_info(&info, out.rows.len()) {
                add(info.row, i, i, out)?;
            }
        }
        let Some(row) = row else {
            return Ok(packed);
        };
        while let Some(info) = infos.next_if(|info| info.row == row) {
            if infos.peek().is_none_or(|next| next.row != row) {
                take_info(&info, out.rows.len());
            }
        }
        let from = i;
        while cells.get(i) == Some(&row) {
            i += 1;
        }
        add(row, from, i, out)?;
    }
}

/// Two merges that share a cell are not possible, and each merged cell is an object in JavaScript
fn separate_merges(mut merges: Vec<[u16; 4]>, not_read: &mut NotRead, budget: &mut Budget) -> Result<Vec<u32>> {
    merges.sort_by_key(|merge| (merge[0], merge[1]));
    // for each column, the first row without a merge
    let mut free = vec![0u32; usize::from(MAX_COLS)];
    let mut out = Vec::new();
    for [top, left, bottom, right] in merges {
        if bottom < top || right < left || right >= MAX_COLS {
            not_read.add("mergedCells", 1);
            continue;
        }
        if (top, left) == (bottom, right) {
            continue;
        }
        let cols = &mut free[usize::from(left)..=usize::from(right)];
        budget.spend(cols.len())?;
        if cols.iter().any(|free| *free > u32::from(top)) {
            not_read.add("mergedCells", 1);
            continue;
        }
        cols.fill(u32::from(bottom) + 1);
        budget.spend(cols.len() * (usize::from(bottom - top) + 1) * MERGED_CELL_SIZE)?;
        out.extend([top, left, bottom, right].map(|at| u32::from(at) + 1));
    }
    Ok(out)
}

/// Where a link goes. MS-XLS 2.4.140 and MS-OSHARED 2.3.7.1
fn link(context: &Context, r: &Record) -> Option<([u16; 4], String)> {
    let range = [r.u16(0)?, r.u16(4)?, r.u16(2)?, r.u16(6)?];
    link_target(&mut r.reader(28)).map(|target| (range, context.renamed_link(target)))
}

pub fn link_target(reader: &mut Reader) -> Option<String> {
    const URL: [u8; 4] = [0xe0, 0xc9, 0xea, 0x79];
    const FILE: [u8; 4] = [0x03, 0x03, 0x00, 0x00];
    let flags = reader.u32()?;
    let text = |reader: &mut Reader, bytes: usize| -> Option<String> {
        let mut text = String::new();
        reader.wide(bytes / 2, true, &mut text)?;
        reader.skip(bytes % 2)?;
        Some(text.split('\0').next().unwrap_or("").to_string())
    };
    let string = |reader: &mut Reader| -> Option<String> {
        let count = reader.u32()? as usize;
        text(reader, count.checked_mul(2)?)
    };
    let mut target = String::new();
    // the text to show, and the window
    if flags & 0x10 != 0 {
        string(reader)?;
    }
    if flags & 0x80 != 0 {
        string(reader)?;
    }
    if flags & 0x101 == 0x101 {
        target = string(reader)?;
    } else if flags & 1 != 0 {
        let id: [u8; 4] = [reader.u8()?, reader.u8()?, reader.u8()?, reader.u8()?];
        reader.skip(12)?;
        match id {
            URL => {
                let bytes = reader.u32()? as usize;
                target = text(reader, bytes)?;
            }
            FILE => {
                let up = reader.u16()?;
                let count = reader.u32()? as usize;
                let mut short = String::new();
                reader.narrow(count, &CodePage::new(1252), &mut short)?;
                target = short.trim_end_matches('\0').to_string();
                reader.skip(24)?;
                if reader.u32()? > 0 {
                    let bytes = reader.u32()? as usize;
                    reader.skip(2)?;
                    target = text(reader, bytes)?;
                }
                target = "..\\".repeat(usize::from(up.min(64))) + &target;
            }
            _ => return None,
        }
    }
    if flags & 8 != 0 {
        target = format!("{target}#{}", string(reader)?);
    }
    (!target.is_empty()).then_some(target)
}

/// Finds the cells of a link. False if there is none for it: ExcelJS has a link in place of a
/// formula, and the formula is worth more
fn link_cells(sheet: &read::Sheet, range: [u16; 4], index: u32, places: &mut Vec<u32>, budget: &mut Budget) -> Result<bool> {
    let [top, left, bottom, right] = range.map(|at| u32::from(at) + 1);
    let mut found = false;
    let first = sheet.rows.partition_point(|row| *row < top);
    for k in first..sheet.rows.len() {
        let row = sheet.rows[k];
        if row > bottom {
            break;
        }
        budget.spend(8)?;
        let from = if k > 0 { sheet.ends[k - 1] as usize } else { 0 };
        let cols = &sheet.cols[from..sheet.ends[k] as usize];
        let start = cols.partition_point(|col| *col < left);
        for (i, col) in cols[start..].iter().enumerate().take_while(|(_, col)| **col <= right) {
            let kind = sheet.types[from + start + i];
            budget.spend(8)?;
            // in a range only the cells with something to show, and always the first one
            if kind & FORMULA != 0 || (kind == EMPTY && (row, *col) != (top, left)) {
                continue;
            }
            budget.spend(LINK_SIZE)?;
            places.extend([row, *col, index]);
            found = true;
        }
    }
    Ok(found)
}
