// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.
// From calamine 0.41.0 (src/xls.rs and src/utils.rs), https://github.com/tafia/calamine.
// Changed for oxcel.

//! The text of a formula. The file has it as tokens in postfix order. MS-XLS 2.5.198
use crate::xls_cfb::{u16_at, u32_at};
use crate::xls_functions::{command, FUNCTIONS};
use crate::xls_text::{latin1, utf16, CodePage};
use std::collections::{HashMap, HashSet};
use std::fmt::Write;

const ROW_RELATIVE: u16 = 0x8000;
const COL_RELATIVE: u16 = 0x4000;
/// Excel allows 8192 characters
const MAX_TEXT: usize = 3 * 8192;
/// how many bytes a formula may move: many small tokens can move a long text again and again
const MAX_WORK: usize = 8 << 20;
/// a call of a function by its name, which is the first argument
const BY_NAME: usize = 255;
/// one of the commands of a macro, and not one of the functions
const COMMAND: u16 = 0x8000;

/// why there is no text
#[derive(Debug, PartialEq)]
pub enum Why {
    /// it uses another workbook
    External,
    /// it asks a pivot table, that is not read. Excel would find an error
    Pivot,
    Unknown,
}

type Result<T> = std::result::Result<T, Why>;

#[derive(Clone, PartialEq)]
pub enum Source {
    /// this workbook
    Own,
    /// functions of Excel that the format does not know
    AddIn,
    External,
    /// an add-in of Excel, that is a file
    Library,
    /// nobody uses it any more
    Unused,
    /// the sheet that shows, or that has the formula: `!A1`
    Same,
}

/// of an .xlsx
const MAX_ROWS: u32 = 1_048_576;
const MAX_COLS: u32 = 16_384;

pub struct Book {
    pub source: Source,
    pub names: Vec<String>,
    /// for each name, the number of its sheet from 1 on, or zero
    pub scopes: Vec<u16>,
    /// those of the other workbook
    pub sheets: Vec<String>,
    /// its number in an .xlsx, from 1 on, or zero if it is not there
    pub link: usize,
}

impl Book {
    /// The functions of an add-in that came with Excel are its own ones since Excel 2007
    pub fn is_library(&mut self, path: &str) {
        if is_analysis(path) {
            self.source = Source::Library;
        }
    }

    /// `[1]Sheet1!`, `'[1]My sheet'!`, or `[1]!` for all of the workbook
    fn prefix(&self, first: i16, last: i16) -> Result<String> {
        // the whole workbook
        const ALL: i16 = -2;
        if self.link == 0 {
            return Err(Why::External);
        }
        let number = format!("[{}]", self.link);
        Ok(if first == ALL { format!("{number}!") } else { prefix_of(&self.sheets, first, last, &number) })
    }
}

/// The name of a built-in name, that a file has as one character
pub fn built_in_name(text: &str) -> Option<&'static str> {
    const NAMES: [&str; 14] = [
        "Consolidate_Area",
        "Auto_Open",
        "Auto_Close",
        "Extract",
        "Database",
        "Criteria",
        "Print_Area",
        "Print_Titles",
        "Recorder",
        "Data_Form",
        "Auto_Activate",
        "Auto_Deactivate",
        "Sheet_Title",
        "_FilterDatabase",
    ];
    text.chars().next().and_then(|c| NAMES.get(c as usize)).copied()
}

/// `Sheet1!`, `'My sheet'!` or `First:Last!`. `book` comes before the names
fn prefix_of(sheets: &[String], first: i16, last: i16, book: &str) -> String {
    let name = |at: i16| usize::try_from(at).ok().and_then(|at| sheets.get(at));
    let (Some(from), Some(to)) = (name(first), name(last)) else {
        return "#REF!".to_string();
    };
    let is_quoted = needs_quotes(from) || needs_quotes(to);
    let mut text = format!("{book}{from}");
    if first != last {
        text = format!("{text}:{to}");
    }
    if is_quoted {
        text = format!("'{}'", text.replace('\'', "''"));
    }
    text + "!"
}

/// What a formula can talk about
pub struct Context {
    pub is_biff8: bool,
    /// if the formulas are those of a sheet with macros. No other formula has a command
    pub is_macro: bool,
    pub page: CodePage,
    pub sheets: Vec<String>,
    pub names: Vec<String>,
    /// of each name, the sheet that it is of, from 1. 0 is the workbook
    pub scopes: Vec<u16>,
    /// the names of `scopes` that a sheet has, in small letters
    pub of_sheets: HashSet<String>,
    pub books: Vec<Book>,
    /// a book, and its first and last sheet
    pub sheet_refs: Vec<(u16, i16, i16)>,
    /// what the formulas of cells are about
    pub used: Used,
    /// see `rename`: the old name in small letters, and the new one
    pub renamed: HashMap<String, String>,
    /// The names of this workbook, in small letters, that Excel has a function for: a macro may have the name `Sum`
    pub like_functions: HashSet<String>,
    /// see `rename_sheets`: the place of the sheet, and the name that it had
    pub renamed_sheets: HashMap<usize, String>,
    /// The sheets that are not in the workbook. A formula with one of them is not known, if it is that of
    /// a name: Excel repairs a file where a name has a sheet that is not there
    pub gone: HashSet<i16>,
    /// if the file has the data of a pivot table that this can read
    pub has_pivots: bool,
}

/// One for each sheet and each name, or none if nobody asks
#[derive(Default)]
pub struct Used {
    pub sheets: Vec<std::cell::Cell<bool>>,
    pub names: Vec<std::cell::Cell<bool>>,
}

impl Used {
    #[inline]
    fn mark(list: &[std::cell::Cell<bool>], at: usize) {
        if let Some(is_used) = list.get(at) {
            is_used.set(true);
        }
    }
}

impl Context {
    /// `Sheet1!`, `'My sheet'!` or `First:Last!`
    fn prefix(&self, first: i16, last: i16) -> String {
        Used::mark(&self.used.sheets, first as usize);
        if last != first {
            Used::mark(&self.used.sheets, last as usize);
        }
        prefix_of(&self.sheets, first, last, "")
    }

    fn sheet_ref(&self, at: u16) -> Result<(&Book, i16, i16)> {
        let (book, first, last) = self.sheet_refs.get(usize::from(at)).ok_or(Why::Unknown)?;
        let book = self.books.get(usize::from(*book)).ok_or(Why::Unknown)?;
        Ok((book, *first, *last))
    }

    /// A name like TAX2010 is that of a cell in an .xlsx, that has more columns. Excel then puts a line
    /// before it, in the formulas too. Some programs write names that Excel does not take, as one with a space.
    /// `is_own` says which names are not of a macro nor of Excel
    pub fn rename(&mut self, is_own: impl Fn(usize) -> bool) {
        // Those that Excel 2003 had of its own. The later ones were in an add-in: a file has their names too, and Excel
        // now takes its own function
        let is_function = |name: &&String| FUNCTIONS[..380].iter().any(|(known, _)| known.eq_ignore_ascii_case(name));
        self.like_functions = self.names.iter().filter(is_function).map(|name| name.to_lowercase()).collect();
        let is_wrong = |(i, name): &(usize, &String)| (is_cell(name) || !is_known_name(name)) && is_own(*i);
        let wrong: Vec<String> = self.names.iter().enumerate().filter(is_wrong).map(|(_, name)| name.clone()).collect();
        if wrong.is_empty() {
            return;
        }
        let mut taken: HashSet<String> = self.names.iter().map(|name| name.to_lowercase()).collect();
        for name in wrong {
            let old = name.to_lowercase();
            if self.renamed.contains_key(&old) {
                continue;
            }
            let mut new = right_name(&name);
            while !taken.insert(new.to_lowercase()) {
                new.insert(0, '_');
            }
            self.renamed.insert(old, new);
        }
        for i in 0..self.names.len() {
            if is_own(i) {
                if let Some(new) = self.renamed.get(&self.names[i].to_lowercase()) {
                    self.names[i].clone_from(new);
                }
            }
        }
    }

    /// The name of a table, that Excel takes or not as the one of a range. No formula has it: they have the cells
    pub fn table_name(&self, name: String) -> String {
        if name.is_empty() || (!is_cell(&name) && is_known_name(&name)) {
            return name;
        }
        let mut new = right_name(&name);
        while self.names.iter().any(|other| other.to_lowercase() == new.to_lowercase()) {
            new.insert(0, '_');
        }
        new
    }

    /// To call after `rename`
    pub fn find_names_of_sheets(&mut self) {
        let of_sheets = self.names.iter().zip(&self.scopes).filter(|(_, scope)| **scope > 0);
        self.of_sheets = of_sheets.map(|(name, _)| name.to_lowercase()).collect();
    }

    /// Some programs give a sheet a name that is too long for Excel, or that has a sign that Excel does not take.
    /// Excel opens such an .xls, but it repairs an .xlsx
    pub fn rename_sheets(&mut self) {
        let is_wrong = |name: &String| {
            name.is_empty() || name.contains(is_out_of_sheet_name) || name.starts_with('\'') || name.ends_with('\'') || size(name) > MAX_SHEET_NAME
        };
        if !self.sheets.iter().any(is_wrong) {
            return;
        }
        let mut taken: HashSet<String> = self.sheets.iter().map(|name| name.to_lowercase()).collect();
        for (i, name) in self.sheets.iter_mut().enumerate() {
            if !is_wrong(name) {
                continue;
            }
            let plain = if name.is_empty() { format!("Sheet{}", i + 1) } else { name.replace(is_out_of_sheet_name, "_") };
            let plain = plain.trim_matches('\'');
            let plain = if plain.is_empty() { "_" } else { plain };
            let mut new = cut(plain, MAX_SHEET_NAME).trim_end_matches('\'').to_string();
            let mut number = 1;
            while !taken.insert(new.to_lowercase()) {
                number += 1;
                let end = format!("~{number}");
                new = format!("{}{end}", cut(plain, MAX_SHEET_NAME - end.len()));
            }
            self.renamed_sheets.insert(i, std::mem::replace(name, new));
        }
    }

    /// `#TAX2010`, or `#Sheet1!TAX2010`: a link to a name. Or to a sheet with another name now
    pub fn renamed_link(&self, link: String) -> String {
        if (self.renamed.is_empty() && self.renamed_sheets.is_empty()) || !link.starts_with('#') {
            return link;
        }
        let (place, name) = link.split_at(link.rfind('!').unwrap_or(0) + 1);
        let name = self.renamed.get(&name.to_lowercase()).map_or(name, String::as_str);
        let old = place[1..].trim_end_matches('!');
        let old = old.strip_prefix('\'').and_then(|old| old.strip_suffix('\'')).map_or_else(|| old.to_string(), |old| old.replace("''", "'"));
        let is_it = |(_, was): &(&usize, &String)| !old.is_empty() && was.to_lowercase() == old.to_lowercase();
        match self.renamed_sheets.iter().find(is_it).and_then(|(at, _)| i16::try_from(*at).ok()) {
            Some(at) => format!("#{}{name}", self.prefix(at, at)),
            None => format!("{place}{name}"),
        }
    }

    fn name(&self, number: usize) -> Result<&str> {
        Used::mark(&self.used.names, number.wrapping_sub(1));
        number
            .checked_sub(1)
            .and_then(|at| self.names.get(at))
            .map(String::as_str)
            .ok_or(Why::Unknown)
    }
}

/// What Excel makes of a name that it does not take
fn right_name(name: &str) -> String {
    let mut new: String = name.chars().map(|c| if is_in_name(c) { c } else { '_' }).collect();
    if is_cell(name) || !is_known_name(&new) {
        new.insert(0, '_');
    }
    new
}

fn push_column(col: u16, out: &mut String) {
    let mut number = u32::from(col) + 1;
    let mut letters = [0u8; 4];
    let mut at = letters.len();
    while number > 0 {
        at -= 1;
        letters[at] = b'A' + ((number - 1) % 26) as u8;
        number = (number - 1) / 26;
    }
    out.extend(letters[at..].iter().map(|letter| char::from(*letter)));
}

/// The files of the add-in for analysis. Its functions, like WEEKNUM, are of Excel itself since 2007
fn is_analysis(path: &str) -> bool {
    let path = path.to_ascii_uppercase();
    ["ATPVBA", "ANALYS32.XLL", "FUNCRES.XL"].iter().any(|file| path.contains(file))
}

/// If an .xlsx has a cell with this name: A1, or R1C1 with one number or two
fn is_cell(name: &str) -> bool {
    let upper = name.to_ascii_uppercase();
    let is_in = |digits: &str, max: u32| {
        digits.bytes().all(|b| b.is_ascii_digit()) && digits.parse().is_ok_and(|number: u32| (1..=max).contains(&number))
    };
    let (letters, digits) = upper.split_at(upper.bytes().take_while(u8::is_ascii_uppercase).count());
    let column = letters.bytes().take(4).fold(0, |col, letter| col * 26 + u32::from(letter - b'A') + 1);
    if (1..=MAX_COLS).contains(&column) && is_in(digits, MAX_ROWS) {
        return true;
    }
    upper.strip_prefix('R').and_then(|rest| rest.split_once('C')).is_some_and(|(row, col)| {
        (row.is_empty() || is_in(row, MAX_ROWS)) && (col.is_empty() || is_in(col, MAX_COLS))
    })
}

const MAX_SHEET_NAME: usize = 31;

fn is_out_of_sheet_name(c: char) -> bool {
    matches!(c, '*' | '?' | ':' | '/' | '\\' | '[' | ']')
}

/// How long Excel and JavaScript say that it is
pub fn size(text: &str) -> usize {
    text.encode_utf16().count()
}

/// The first `max` letters, as `size` counts them
fn cut(text: &str, max: usize) -> &str {
    let mut left = max;
    let end = text.char_indices().find(|(_, c)| {
        let is_in = c.len_utf16() <= left;
        left = left.saturating_sub(c.len_utf16());
        !is_in
    });
    &text[..end.map_or(text.len(), |(at, _)| at)]
}

fn is_in_name(c: char) -> bool {
    if c.is_ascii() { c.is_ascii_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?') } else { !c.is_whitespace() && !c.is_control() }
}

/// If Excel takes this name. One of a cell is not looked at here. It reads R2D2 and C3_x as a row and a column, and
/// then something that is no name
fn is_known_name(name: &str) -> bool {
    let is_row_or_column = |name: &str| {
        let upper = name.to_ascii_uppercase();
        let after = |letters: &str| upper.strip_prefix(letters).is_some_and(|rest| rest.starts_with(|c: char| c.is_ascii_digit()));
        matches!(&*upper, "R" | "C" | "RC") || after("R") || after("C") || after("RC")
    };
    !is_row_or_column(name) && name.chars().all(is_in_name) && name.chars().next().is_some_and(|c| !c.is_ascii_digit() && !matches!(c, '.' | '?'))
}

/// Check if Excel quotes a sheet name in a formula.
fn needs_quotes(name: &str) -> bool {
    let is_plain = |c: char| c.is_alphanumeric() || c == '_' || c == '.';
    if !name.chars().all(is_plain) || name.starts_with(|c: char| c.is_ascii_digit() || c == '.') || name.is_empty() {
        return true;
    }
    let upper = name.to_ascii_uppercase();
    if matches!(&*upper, "TRUE" | "FALSE" | "R" | "C" | "RC") {
        return true;
    }
    // names like A1 and R1C1. One too many with quotes is no error
    let letters = upper.bytes().take_while(u8::is_ascii_uppercase).count();
    let rest = &upper[letters..];
    let is_a1 = letters <= 3 && !rest.is_empty() && rest.bytes().all(|b| b.is_ascii_digit());
    let is_r1c1 = matches!(&upper[..letters], "R" | "C" | "RC") && rest.starts_with(|c: char| c.is_ascii_digit());
    is_a1 || is_r1c1
}

/// a cell, and which parts of it are relative
#[derive(Clone, Copy)]
struct Cell {
    row: u16,
    col: u16,
    flags: u16,
}

/// The bytes of the tokens
struct Tokens<'a>(&'a [u8]);

impl<'a> Tokens<'a> {
    fn take(&mut self, count: usize) -> Result<&'a [u8]> {
        if count > self.0.len() {
            return Err(Why::Unknown);
        }
        let (taken, rest) = self.0.split_at(count);
        self.0 = rest;
        Ok(taken)
    }

    fn u8(&mut self) -> Result<u8> {
        Ok(self.take(1)?[0])
    }

    fn u16(&mut self) -> Result<u16> {
        u16_at(self.take(2)?, 0).ok_or(Why::Unknown)
    }

    fn i16(&mut self) -> Result<i16> {
        Ok(self.u16()? as i16)
    }

    fn u32(&mut self) -> Result<u32> {
        u32_at(self.take(4)?, 0).ok_or(Why::Unknown)
    }

    fn f64(&mut self) -> Result<f64> {
        let bytes = self.take(8)?.try_into().map_err(|_| Why::Unknown)?;
        Ok(f64::from_le_bytes(bytes))
    }
}

/// Where to write spaces: before the next token, or before its `(` or `)`
#[derive(Default)]
struct Spaces {
    token: String,
    open: String,
    close: String,
}

pub struct Decoder<'c> {
    context: &'c Context,
    /// writes a name of a formula of a pivot table
    name: NameWriter<'c>,
    /// the cell of the formula: the references of a shared formula start from it
    anchor: (u16, u16),
    /// the formula of a name, where a cell without a sheet is one of the sheet that uses the name: `!A1`
    is_name: bool,
    out: String,
    /// where each operand starts in `out`
    stack: Vec<usize>,
    spaces: Spaces,
    work: usize,
    /// the sheets of another workbook, if the formula is there
    outside: Option<&'c [String]>,
    /// how many rows and columns away the formula is from the cell that it was written for
    moved: (u16, u16),
    /// the operands that are a whole row or column of a label, until something says which cell it is
    labels: Vec<Label>,
}

/// In a formula of Excel 97 to 2003 the words over a column, or next to a row, may be its name
struct Label {
    /// where it is in the text
    start: usize,
    is_col: bool,
    cell: Cell,
}

/// `extra` is what comes after the tokens: the values of the array constants
pub fn decode(context: &Context, tokens: &[u8], extra: &[u8], anchor: (u16, u16)) -> Result<String> {
    read(context, None, tokens, extra, anchor, (0, 0), false, &no_name).map(|(text, _)| text)
}

/// The formula of the cell `from`, as it would be in the cell `to`
pub fn decode_copy(context: &Context, tokens: &[u8], extra: &[u8], from: (u16, u16), to: (u16, u16)) -> Result<String> {
    let moved = (to.0.wrapping_sub(from.0), to.1.wrapping_sub(from.1));
    read(context, None, tokens, extra, to, moved, false, &no_name).map(|(text, _)| text)
}

/// The same as `decode`, and what is left of `extra`
pub fn decode_some<'e>(context: &Context, tokens: &[u8], extra: &'e [u8], anchor: (u16, u16)) -> Result<(String, &'e [u8])> {
    read(context, None, tokens, extra, anchor, (0, 0), false, &no_name)
}

/// The same as `decode` for a name. Excel repairs a file where a cell in it says no sheet
pub fn decode_name(context: &Context, tokens: &[u8], extra: &[u8]) -> Result<String> {
    read(context, None, tokens, extra, (0, 0), (0, 0), true, &no_name).map(|(text, _)| text)
}

/// The name of a field or of an item in a formula of a pivot table
pub fn push_pivot_name(name: &str, out: &mut String) {
    if needs_quotes(name) {
        let _ = write!(out, "'{}'", name.replace('\'', "''"));
    } else {
        out.push_str(name);
    }
}

/// Writes the name with a number, or gives None if it is not known. Only the names that a formula uses are
/// written, for a small file may have many of them, and each may be long
pub type NameWriter<'n> = &'n dyn Fn(usize, &mut String) -> Option<()>;

fn no_name(_: usize, _: &mut String) -> Option<()> {
    None
}

/// A formula of a field or of an item in a pivot table
pub fn decode_pivot(context: &Context, tokens: &[u8], name: NameWriter) -> Result<String> {
    read(context, None, tokens, &[], (0, 0), (0, 0), false, name).map(|(text, _)| text)
}

/// The formula of a name of another workbook, that has these sheets
pub fn decode_outside(context: &Context, sheets: &[String], tokens: &[u8]) -> Result<String> {
    read(context, Some(sheets), tokens, &[], (0, 0), (0, 0), true, &no_name).map(|(text, _)| text)
}

fn read<'e>(
    context: &Context,
    outside: Option<&[String]>,
    tokens: &[u8],
    extra: &'e [u8],
    anchor: (u16, u16),
    moved: (u16, u16),
    is_name: bool,
    name: NameWriter,
) -> Result<(String, &'e [u8])> {
    let mut decoder = Decoder {
        outside,
        moved,
        labels: Vec::new(),
        context,
        name,
        anchor,
        is_name,
        out: String::with_capacity(tokens.len() * 2),
        stack: Vec::new(),
        spaces: Spaces::default(),
        work: 0,
    };
    let (mut tokens, mut extra) = (Tokens(tokens), Tokens(extra));
    while !tokens.0.is_empty() {
        decoder.token(&mut tokens, &mut extra)?;
        if decoder.out.len() > MAX_TEXT || decoder.work > MAX_WORK {
            return Err(Why::Unknown);
        }
    }
    if decoder.stack.len() != 1 || decoder.out.is_empty() || !decoder.labels.is_empty() {
        return Err(Why::Unknown);
    }
    Ok((decoder.out, extra.0))
}

pub fn error_text(code: u8) -> &'static str {
    match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x17 => "#REF!",
        0x1d => "#NAME?",
        0x24 => "#NUM!",
        0x2a => "#N/A",
        0x2b => "#GETTING_DATA",
        _ => "#VALUE!",
    }
}

/// A number in a formula has 15 digits. Excel cuts the text of a longer one: 0.9642379999999999 would be
/// 0.964237999999999, and it shows 0.964238 for the same number of an .xls
fn push_number(value: f64, out: &mut String) -> Result<()> {
    if !value.is_finite() {
        return Err(Why::Unknown);
    }
    let from = out.len();
    let rounded = format!("{value:.14e}").parse().unwrap_or(value);
    out.push_str(ryu_js::Buffer::new().format_finite(rounded));
    out[from..].make_ascii_uppercase();
    Ok(())
}

fn push_text(text: &str, out: &mut String) {
    out.push('"');
    out.push_str(&text.replace('"', "\"\""));
    out.push('"');
}

impl Decoder<'_> {
    /// an operand starts here
    fn operand(&mut self) {
        self.stack.push(self.out.len());
        let spaces = std::mem::take(&mut self.spaces.token);
        self.out.push_str(&spaces);
    }

    fn insert(&mut self, at: usize, text: &str) {
        self.work += self.out.len() - at + text.len();
        self.out.insert_str(at, text);
    }

    fn last(&self) -> Result<usize> {
        self.stack.last().copied().ok_or(Why::Unknown)
    }

    fn token(&mut self, tokens: &mut Tokens, extra: &mut Tokens) -> Result<()> {
        let is_biff8 = self.context.is_biff8;
        let id = tokens.u8()?;
        // the same token for a reference, a value or an array
        let id = if id >= 0x60 { id - 0x40 } else if id >= 0x40 { id - 0x20 } else { id };
        match id {
            0x03..=0x11 => {
                const OPERATORS: [&str; 15] =
                    ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":"];
                let at = self.stack.pop().ok_or(Why::Unknown)?;
                let first = self.last()?;
                if id == 0x0f && self.cross(first, at) {
                    return Ok(());
                }
                let mut text = std::mem::take(&mut self.spaces.token);
                text.push_str(OPERATORS[usize::from(id - 3)]);
                self.insert(at, &text);
            }
            0x12 | 0x13 => {
                let mut text = std::mem::take(&mut self.spaces.token);
                text.push(if id == 0x12 { '+' } else { '-' });
                let at = self.last()?;
                self.insert(at, &text);
            }
            0x14 => {
                self.last()?;
                self.out.push('%');
            }
            0x15 => {
                let mut text = std::mem::take(&mut self.spaces.token);
                text.push_str(&std::mem::take(&mut self.spaces.open));
                text.push('(');
                let at = self.last()?;
                self.insert(at, &text);
                self.close();
            }
            // an argument that is not there
            0x16 => self.operand(),
            0x17 => {
                self.operand();
                let count = usize::from(tokens.u8()?);
                let text = self.text(tokens, count)?;
                push_text(&text, &mut self.out);
            }
            0x18 if is_biff8 => self.label(tokens, extra)?,
            0x19 => self.attribute(tokens)?,
            0x1c => {
                self.operand();
                self.out.push_str(error_text(tokens.u8()?));
            }
            0x1d => {
                self.operand();
                self.out.push_str(if tokens.u8()? == 0 { "FALSE" } else { "TRUE" });
            }
            0x1e => {
                self.operand();
                let _ = write!(self.out, "{}", tokens.u16()?);
            }
            0x1f => {
                self.operand();
                push_number(tokens.f64()?, &mut self.out)?;
            }
            0x20 => {
                self.operand();
                tokens.take(7)?;
                self.array(extra)?;
            }
            0x21 => {
                let id = usize::from(tokens.u16()?);
                match FUNCTIONS.get(id) {
                    Some((_, count)) if *count != 255 => self.call(function(id)?, usize::from(*count))?,
                    _ => return Err(Why::Unknown),
                }
            }
            0x22 => {
                let (count, id) = (tokens.u8()?, tokens.u16()?);
                let command = (id & COMMAND != 0).then(|| command(id & !COMMAND).ok_or(Why::Unknown)).transpose()?;
                if command.is_some() && !self.context.is_macro {
                    return Err(Why::Unknown);
                }
                let id = usize::from(id);
                match (command, usize::from(count & 0x7f)) {
                    // it asks the user first
                    (Some(name), arguments) if count & 0x80 != 0 => self.call(&format!("{name}?"), arguments)?,
                    (Some(name), arguments) => self.call(name, arguments)?,
                    (None, arguments) if id == BY_NAME => self.call("", arguments)?,
                    (None, arguments) => self.call(function(id)?, arguments)?,
                }
            }
            0x23 => {
                self.operand();
                let number = usize::from(tokens.u16()?);
                tokens.take(if is_biff8 { 2 } else { 12 })?;
                self.out.push_str(self.context.name(number)?);
            }
            0x24 | 0x2c => {
                self.operand();
                self.push_active();
                let cell = self.cell(tokens, id == 0x2c)?;
                self.push_cell(cell);
            }
            0x25 | 0x2d => {
                self.operand();
                self.push_active();
                self.area(tokens, id == 0x2d)?;
            }
            // the bytes of these are the size of what comes next, which is there as usual
            0x26 => {
                tokens.take(6)?;
                let count = usize::from(extra.u16()?);
                extra.take(count * if is_biff8 { 8 } else { 6 })?;
            }
            0x27 | 0x28 => {
                tokens.take(6)?;
            }
            0x29 => {
                tokens.take(2)?;
            }
            0x2a | 0x2b => {
                self.operand();
                tokens.take(match (id, is_biff8) {
                    (0x2a, true) => 4,
                    (0x2a, false) => 3,
                    (_, true) => 8,
                    (_, false) => 6,
                })?;
                self.out.push_str("#REF!");
            }
            0x39 => {
                self.operand();
                self.extern_name(tokens)?;
            }
            0x3a..=0x3d => {
                self.operand();
                let prefix = self.sheets(tokens)?;
                self.out.push_str(&prefix);
                let start = self.out.len();
                match id {
                    0x3a => {
                        let cell = self.cell(tokens, false)?;
                        self.push_cell(cell);
                    }
                    0x3b => self.area(tokens, false)?,
                    _ => {
                        tokens.take(match (id, is_biff8) {
                            (0x3c, true) => 4,
                            (0x3c, false) => 3,
                            (_, true) => 8,
                            (_, false) => 6,
                        })?;
                        self.out.push_str("#REF!");
                    }
                }
                // the sheet is gone, and Excel does not open #REF!$A$1
                if prefix.starts_with('#') {
                    self.out.truncate(start);
                }
            }
            _ => return Err(Why::Unknown),
        }
        Ok(())
    }

    fn close(&mut self) {
        let spaces = std::mem::take(&mut self.spaces.close);
        self.out.push_str(&spaces);
        self.out.push(')');
    }

    /// Words in place of a reference. Excel 2007 puts the reference there when it opens the file
    fn label(&mut self, tokens: &mut Tokens, extra: &mut Tokens) -> Result<()> {
        let kind = tokens.u8()?;
        if kind == 0x1d {
            // a field or an item, in a formula of a pivot table
            let at = tokens.u32()? as usize;
            self.operand();
            return (self.name)(at, &mut self.out).ok_or(Why::Unknown);
        }
        let mut cell = self.cell(tokens, false)?;
        // one of the flags is that the words have quotes, and the other is for the row and the column
        let mut is_relative = cell.flags & ROW_RELATIVE != 0;
        if matches!(kind, 0x0b | 0x0d | 0x0f) {
            // more than one cell has the words, and the last one is next to the data
            let count = extra.u32()?;
            is_relative = count >> 31 != 0;
            let bytes = extra.take(((count & 0x3fff_ffff) as usize).checked_mul(4).ok_or(Why::Unknown)?)?;
            let last = bytes.len().checked_sub(4).ok_or(Why::Unknown)?;
            cell = self.cell(&mut Tokens(&bytes[last..]), false)?;
        }
        cell.flags = if is_relative { ROW_RELATIVE | COL_RELATIVE } else { 0 };
        match kind {
            // the reference comes next
            0x0a | 0x0b => {}
            // the words are gone
            0x01 | 0x10 => {
                self.operand();
                self.out.push_str("#REF!");
            }
            // the cell in the row or in the column of the formula
            0x06 | 0x07 | 0x0f => {
                self.operand();
                if kind == 0x06 {
                    self.push_cell(Cell { col: self.anchor.1, flags: cell.flags | COL_RELATIVE, ..cell });
                } else {
                    self.push_cell(Cell { row: self.anchor.0, flags: cell.flags | ROW_RELATIVE, ..cell });
                }
            }
            0x02 | 0x03 | 0x0d => {
                self.operand();
                self.labels.push(Label { start: self.last()?, is_col: kind != 0x02, cell });
            }
            _ => return Err(Why::Unknown),
        }
        Ok(())
    }

    /// The cell where the row and the column of two labels are both, if these operands are labels
    fn cross(&mut self, first: usize, second: usize) -> bool {
        let [.., one, two] = &self.labels[..] else {
            return false;
        };
        // with something around one of them it is another thing
        let is_alone = self.out[first..].trim().is_empty();
        if !is_alone || one.start != first || two.start != second || one.is_col == two.is_col {
            return false;
        }
        let (row, col) = if one.is_col { (two.cell, one.cell) } else { (one.cell, two.cell) };
        self.labels.truncate(self.labels.len() - 2);
        self.spaces.token.clear();
        self.push_cell(Cell { row: row.row, col: col.col, flags: (row.flags & ROW_RELATIVE) | (col.flags & COL_RELATIVE) });
        true
    }

    fn text(&self, tokens: &mut Tokens, count: usize) -> Result<String> {
        if !self.context.is_biff8 {
            return self.context.page.decode(tokens.take(count)?).ok_or(Why::Unknown);
        }
        let mut text = String::new();
        if tokens.u8()? & 1 != 0 {
            utf16(tokens.take(count * 2)?, &mut text);
        } else {
            latin1(tokens.take(count)?, &mut text);
        }
        Ok(text)
    }

    /// what helps to calculate or to show the formula
    fn attribute(&mut self, tokens: &mut Tokens) -> Result<()> {
        let kind = tokens.u8()?;
        let value = tokens.u16()?;
        if kind & 0x04 != 0 {
            tokens.take((usize::from(value) + 1) * 2)?;
        } else if kind & 0x10 != 0 {
            let at = self.last()?;
            let mut text = std::mem::take(&mut self.spaces.token);
            text.push_str("SUM(");
            self.insert(at, &text);
            self.close();
        } else if kind & 0x40 != 0 {
            let [kind, count] = value.to_le_bytes();
            let space = if kind & 1 == 0 { " " } else { "\n" };
            let place = match kind {
                2 | 3 => &mut self.spaces.open,
                4 | 5 => &mut self.spaces.close,
                _ => &mut self.spaces.token,
            };
            if place.len() < MAX_TEXT {
                place.push_str(&space.repeat(usize::from(count)));
            }
        }
        Ok(())
    }

    /// `name` is empty if it is the first argument
    fn call(&mut self, name: &str, count: usize) -> Result<()> {
        if name == "GETPIVOTDATA" && !self.is_name && !self.context.has_pivots {
            return Err(Why::Pivot);
        }
        let first = self.stack.len().checked_sub(count).ok_or(Why::Unknown)?;
        let starts = self.stack.split_off(first);
        let start = starts.first().copied().unwrap_or(self.out.len());
        let arguments = self.out.split_off(start);
        self.work += arguments.len();
        self.stack.push(start);
        let spaces = std::mem::take(&mut self.spaces.token);
        self.out.push_str(&spaces);

        let ends = starts.iter().skip(1).copied().chain([start + arguments.len()]);
        let mut list = starts
            .iter()
            .zip(ends)
            .map(|(from, to)| arguments.get(from - start..to - start).unwrap_or(""));
        if name.is_empty() {
            let name = list.next().ok_or(Why::Unknown)?.trim_start();
            // Excel does not open a file with this
            if name.starts_with('#') {
                return Err(Why::Unknown);
            }
            // so that Excel does not take its own function, which may want other arguments
            if !self.context.like_functions.is_empty() && self.context.like_functions.contains(&name.to_lowercase()) {
                self.out.push_str("_xludf.");
            }
            self.out.push_str(plain_name(name));
        } else {
            self.out.push_str(name);
        }
        self.out.push('(');
        for (i, argument) in list.enumerate() {
            if i > 0 {
                self.out.push(',');
            }
            self.out.push_str(argument);
        }
        self.close();
        Ok(())
    }

    /// Read a cell. In a shared formula, and in a name, the relative parts are
    /// offsets from `anchor`, that go around at the edge of the sheet
    fn cell(&self, tokens: &mut Tokens, is_offset: bool) -> Result<Cell> {
        let row = tokens.u16()?;
        let col = if self.context.is_biff8 { tokens.u16()? } else { u16::from(tokens.u8()?) };
        Ok(self.place(row, col, is_offset))
    }

    fn place(&self, row: u16, col: u16, is_offset: bool) -> Cell {
        let is_biff8 = self.context.is_biff8;
        // before Excel 97 the flags are in the row, that has 14 bits
        let flags = if is_biff8 { col } else { row } & (ROW_RELATIVE | COL_RELATIVE);
        let (mut row, mut col) = if is_biff8 { (row, col & 0x3fff) } else { (row & 0x3fff, col) };
        if is_offset && flags & ROW_RELATIVE != 0 {
            row = self.anchor.0.wrapping_add(row);
            if !is_biff8 {
                row &= 0x3fff;
            }
        }
        if is_offset && flags & COL_RELATIVE != 0 {
            col = self.anchor.1.wrapping_add(col) & 0xff;
        }
        if !is_offset && flags & ROW_RELATIVE != 0 {
            row = row.wrapping_add(self.moved.0) & if is_biff8 { 0xffff } else { 0x3fff };
        }
        if !is_offset && flags & COL_RELATIVE != 0 {
            col = col.wrapping_add(self.moved.1) & 0xff;
        }
        Cell { row, col, flags }
    }

    fn push_col(&mut self, cell: Cell) {
        if cell.flags & COL_RELATIVE == 0 {
            self.out.push('$');
        }
        push_column(cell.col, &mut self.out);
    }

    fn push_row(&mut self, cell: Cell) {
        if cell.flags & ROW_RELATIVE == 0 {
            self.out.push('$');
        }
        let _ = write!(self.out, "{}", u32::from(cell.row) + 1);
    }

    fn push_active(&mut self) {
        if self.is_name {
            self.out.push('!');
        }
    }

    fn push_cell(&mut self, cell: Cell) {
        self.push_col(cell);
        self.push_row(cell);
    }

    /// Both rows come first, then both columns
    fn area(&mut self, tokens: &mut Tokens, is_offset: bool) -> Result<()> {
        let is_biff8 = self.context.is_biff8;
        let (row, last_row) = (tokens.u16()?, tokens.u16()?);
        let mut col = || if is_biff8 { tokens.u16() } else { tokens.u8().map(u16::from) };
        let (col, last_col) = (col()?, col()?);
        let from = self.place(row, col, is_offset);
        let to = self.place(last_row, last_col, is_offset);
        // a whole column is A:A in an .xlsx, where it has more rows, and a whole row is 1:1
        let max_row = if is_biff8 { 0xffff } else { 0x3fff };
        if from.row == 0 && to.row == max_row {
            self.push_col(from);
            self.out.push(':');
            self.push_col(to);
        } else if from.col == 0 && to.col == 0xff {
            self.push_row(from);
            self.out.push(':');
            self.push_row(to);
        } else {
            self.push_cell(from);
            self.out.push(':');
            self.push_cell(to);
        }
        Ok(())
    }

    /// the sheets of a reference
    fn sheets(&self, tokens: &mut Tokens) -> Result<String> {
        if let (Some(sheets), true) = (self.outside, self.context.is_biff8) {
            return Ok(prefix_of(sheets, tokens.i16()?, tokens.i16()?, ""));
        }
        if !self.context.is_biff8 {
            let book = tokens.i16()?;
            tokens.take(8)?;
            let (first, last) = (tokens.i16()?, tokens.i16()?);
            if let Some(sheets) = self.outside {
                return Ok(prefix_of(sheets, first, last, ""));
            }
            // a negative number is this workbook
            if book < 0 {
                return self.own_sheets(first, last);
            }
            let book = usize::from(book.unsigned_abs()).checked_sub(1).and_then(|at| self.context.books.get(at)).ok_or(Why::Unknown)?;
            // there is one for each sheet
            return match book.source {
                Source::Own => Err(Why::External),
                Source::Same => Ok("!".to_string()),
                _ => book.prefix(0, 0),
            };
        }
        let (book, first, last) = self.context.sheet_ref(tokens.u16()?)?;
        match book.source {
            Source::Own => self.own_sheets(first, last),
            Source::Unused => Ok("#REF!".to_string()),
            Source::Same => Ok("!".to_string()),
            _ => book.prefix(first, last),
        }
    }

    fn own_sheets(&self, first: i16, last: i16) -> Result<String> {
        if self.context.gone.contains(&first) || self.context.gone.contains(&last) {
            return Err(Why::Unknown);
        }
        Ok(self.context.prefix(first, last))
    }

    /// a name of another workbook, or a function that the format does not know
    fn extern_name(&mut self, tokens: &mut Tokens) -> Result<()> {
        let context = self.context;
        if self.outside.is_some() {
            return Err(Why::Unknown);
        }
        let (book, number) = if context.is_biff8 {
            let (book, _, _) = context.sheet_ref(tokens.u16()?)?;
            let number = tokens.u32()?;
            (Some(book), number as u16)
        } else {
            let book = tokens.i16()?;
            tokens.take(8)?;
            let number = tokens.u16()?;
            tokens.take(12)?;
            let book = if book > 0 { Some(context.books.get(book as usize - 1).ok_or(Why::Unknown)?) } else { None };
            (book, number)
        };
        let number = usize::from(number);
        let Some(book) = book.filter(|book| book.source != Source::Own) else {
            let name = context.name(number)?;
            let prefix = self.scope(number - 1, name)?;
            self.out.push_str(&prefix);
            self.out.push_str(name);
            return Ok(());
        };
        let at = number.checked_sub(1).ok_or(Why::Unknown)?;
        let name = book.names.get(at).filter(|name| !name.is_empty()).ok_or(Why::Unknown)?;
        let is_known = book.source == Source::Library && FUNCTIONS.iter().any(|(known, _)| known.eq_ignore_ascii_case(name));
        if book.source != Source::AddIn && !is_known {
            let scope = book.scopes.get(at).map_or(0, |scope| *scope as i16);
            let prefix = if scope > 0 { book.prefix(scope - 1, scope - 1)? } else { book.prefix(-2, -2)? };
            self.out.push_str(&prefix);
            // an item of a program may have any character
            if name.chars().any(|c| !c.is_alphanumeric() && !matches!(c, '_' | '.' | '\\' | '?')) {
                let _ = write!(self.out, "'{}'", name.replace('\'', "''"));
                return Ok(());
            }
        }
        self.out.push_str(name);
        Ok(())
    }

    /// What comes before a name that the formula says with its place: `Sheet1!Total`. `[0]!` is the workbook, for a name
    /// that a sheet has too
    fn scope(&self, at: usize, name: &str) -> Result<String> {
        if let Some(sheet) = self.context.scopes.get(at).and_then(|scope| scope.checked_sub(1)) {
            let sheet = i16::try_from(sheet).map_err(|_| Why::Unknown)?;
            let prefix = self.own_sheets(sheet, sheet)?;
            return Ok(if prefix.starts_with('#') { String::new() } else { prefix });
        }
        let is_twice = !self.context.of_sheets.is_empty() && self.context.of_sheets.contains(&name.to_lowercase());
        Ok(if is_twice { "[0]!".to_string() } else { String::new() })
    }

    /// an array constant: {1,2;3,4}
    fn array(&mut self, extra: &mut Tokens) -> Result<()> {
        let (cols, rows) = (usize::from(extra.u8()?), usize::from(extra.u16()?));
        let (cols, rows) = if self.context.is_biff8 {
            (cols + 1, rows + 1)
        } else {
            // Excel 5.0 has how many there are, and 256 do not fit
            (if cols == 0 { 256 } else { cols }, rows)
        };
        if rows == 0 {
            return Err(Why::Unknown);
        }
        self.out.push('{');
        for i in 0..rows * cols {
            if i > 0 {
                self.out.push(if i % cols == 0 { ';' } else { ',' });
            }
            match extra.u8()? {
                0x01 => push_number(extra.f64()?, &mut self.out)?,
                0x02 => {
                    let count = if self.context.is_biff8 { usize::from(extra.u16()?) } else { usize::from(extra.u8()?) };
                    let text = self.text(extra, count)?;
                    push_text(&text, &mut self.out);
                }
                0x04 => self.out.push_str(if extra.take(8)?[0] == 0 { "FALSE" } else { "TRUE" }),
                0x10 => self.out.push_str(error_text(extra.take(8)?[0])),
                0x00 => {
                    extra.take(8)?;
                    self.out.push_str("\"\"");
                }
                _ => return Err(Why::Unknown),
            }
            if self.out.len() > MAX_TEXT {
                return Err(Why::Unknown);
            }
        }
        self.out.push('}');
        Ok(())
    }
}

/// some numbers have no function
fn function(id: usize) -> Result<&'static str> {
    FUNCTIONS.get(id).map(|(name, _)| *name).filter(|name| !name.is_empty()).ok_or(Why::Unknown)
}

/// A function that is newer than the format is in the file as `_xlfn.IFERROR`. In an .xlsx those of
/// Excel 2007, that are in the table, have their plain name, and only the later ones the prefix
fn plain_name(name: &str) -> &str {
    match name.strip_prefix("_xlfn.") {
        Some(plain) if FUNCTIONS.iter().any(|(known, _)| *known == plain) => plain,
        _ => name,
    }
}
