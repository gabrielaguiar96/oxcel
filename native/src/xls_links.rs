//! What an .xls says about other workbooks and programs: where they are, the names of their sheets,
//! their names, and the values that Excel had from them the last time. MS-XLS 2.4.271, 2.4.105,
//! 2.4.352 and 2.4.65
use crate::kinds::{Fail, Result};
use crate::xls::{Budget, NotRead};
use crate::xls_formula::{self as formula, error_text, Book, Context, Source};
use crate::xls_records::{Reader, Record};
use crate::xls_text::quote;
use std::collections::HashMap;
use std::fmt::Write;

/// what a value costs, with its text
const VALUE_SIZE: usize = 64;

/// A workbook, or the data of a program that is open (DDE)
struct Link {
    path: String,
    is_dde: bool,
    /// the program has a document (OLE), and not only its data
    is_ole: bool,
    sheets: Vec<String>,
    /// `[name,sheet,formula]` or `[name,flags,rows,columns,[values]]`
    names: String,
    /// `[sheet,has an error,[row,column,[values]]...]`
    data: String,
}

#[derive(Default)]
pub struct Links {
    list: Vec<Link>,
    /// Excel 5.0 says the workbook once more for each of its sheets
    by_path: HashMap<String, usize>,
    /// if the values belong to a sheet that is known
    has_sheet: bool,
    /// how many sheets have another name now
    renamed: usize,
}

/// Excel repairs an .xlsx with a formula about a sheet of another workbook that has one of these in its name
const NOT_IN_SHEET: [char; 3] = ['[', ']', '\\'];

/// No sheet has a longer name, and Excel does not open an .xlsx with one
fn short(name: String) -> String {
    const LONGEST: usize = 31;
    let mut size = 0;
    match name.char_indices().find(|(_, c)| {
        size += c.len_utf16();
        size > LONGEST
    }) {
        Some((end, _)) => name[..end].to_string(),
        None => name,
    }
}

fn next_in(list: &mut String) {
    if !list.is_empty() {
        list.push(',');
    }
}

/// A list of values: null, a number, `"text"`, `true` or `["#N/A"]`
fn values(context: &Context, reader: &mut Reader, count: usize, budget: &mut Budget, out: &mut String) -> Result<bool> {
    out.push('[');
    for i in 0..count {
        let start = out.len();
        if i > 0 {
            out.push(',');
        }
        budget.spend(VALUE_SIZE)?;
        let mut one = || -> Option<Result<()>> {
            match reader.u8()? {
                0x00 => {
                    reader.skip(8)?;
                    out.push_str("null");
                }
                0x01 => {
                    let value = f64::from_bits(u64::from(reader.u32()?) | u64::from(reader.u32()?) << 32);
                    let _ = if value.is_finite() { write!(out, "{value}") } else { write!(out, "[\"#NUM!\"]") };
                }
                0x02 => match context.string(reader, !context.is_biff8) {
                    Ok(text) => {
                        if let Err(fail) = budget.spend(text.len() * 2) {
                            return Some(Err(fail));
                        }
                        quote(&text, out);
                    }
                    Err(fail) => return Some(Err(fail)),
                },
                0x04 => {
                    let is_true = reader.u8()? != 0;
                    reader.skip(7)?;
                    let _ = write!(out, "{is_true}");
                }
                0x10 => {
                    let code = reader.u8()?;
                    reader.skip(7)?;
                    let _ = write!(out, "[\"{}\"]", error_text(code));
                }
                _ => return None,
            }
            Some(Ok(()))
        };
        match one() {
            Some(Ok(())) => {}
            Some(Err(fail @ (Fail::TooBig(_) | Fail::Refused(_)))) => return Err(fail),
            // the values of the other workbook are only a copy
            _ => {
                out.truncate(start);
                out.push(']');
                return Ok(false);
            }
        }
    }
    out.push(']');
    Ok(true)
}

impl Links {
    /// The name that a sheet can have in a formula
    fn right(&mut self, name: String) -> String {
        if !name.contains(NOT_IN_SHEET) {
            return short(name);
        }
        self.renamed += 1;
        short(name.replace(NOT_IN_SHEET, "_"))
    }

    fn push(&mut self, path: String, is_dde: bool, sheets: Vec<String>) -> usize {
        self.list.push(Link {
            path,
            is_dde,
            is_ole: false,
            sheets,
            names: String::new(),
            data: String::new(),
        });
        self.list.len()
    }

    /// The start of what is about a book. The formulas use its place among all of them
    pub fn book(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<Book> {
        self.has_sheet = false;
        let mut book = Book {
            source: Source::External,
            names: Vec::new(),
            scopes: Vec::new(),
            sheets: Vec::new(),
            link: 0,
        };
        match (r.data.len(), r.u16(2)) {
            (4, Some(0x0401)) => book.source = Source::Own,
            (4, Some(0x3a01)) => book.source = Source::AddIn,
            _ => {
                let mut reader = r.reader(2);
                let Ok(path) = context.string(&mut reader, false) else {
                    return Ok(book);
                };
                if matches!(&*path, "" | " " | "\0") {
                    book.source = if path == "\0" { Source::Same } else { Source::Unused };
                    return Ok(book);
                }
                let count = usize::from(r.u16(0).unwrap_or(0));
                let mut sheets = Vec::new();
                while sheets.len() < count {
                    let Ok(name) = context.string(&mut reader, false) else {
                        break;
                    };
                    budget.spend(name.len() * 4 + VALUE_SIZE)?;
                    sheets.push(self.right(name));
                }
                budget.spend(path.len() * 2 + 1000)?;
                book.is_library(&path);
                book.sheets.clone_from(&sheets);
                let is_dde = !path.starts_with('\u{1}') && path.contains('\u{3}');
                book.link = self.push(path, is_dde, sheets);
            }
        }
        Ok(book)
    }

    /// The same before Excel 97: a workbook and one of its sheets, `[Book1.xls]Sheet1`
    pub fn old_book(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<Book> {
        self.has_sheet = false;
        let mut book = Book {
            source: Source::External,
            names: Vec::new(),
            scopes: Vec::new(),
            sheets: Vec::new(),
            link: 0,
        };
        match r.u8(1) {
            Some(0x3a) => book.source = Source::AddIn,
            Some(0x02 | 0x03) => book.source = Source::Own,
            Some(0x00) => book.source = Source::Same,
            _ => {
                let Ok(mut path) = context.string(&mut r.reader(0), true) else {
                    return Ok(book);
                };
                budget.spend(path.len() * 6 + 1000)?;
                let mut sheet = None;
                if let (Some(from), Some(to)) = (path.find('['), path.rfind(']')) {
                    if from < to {
                        sheet = Some(self.right(path[to + 1..].to_string()));
                        path = format!("{}{}", &path[..from], &path[from + 1..to]);
                    }
                }
                let is_dde = !path.starts_with('\u{1}') && path.contains('\u{3}');
                book.is_library(&path);
                book.link = match self.by_path.get(&path) {
                    Some(link) => *link,
                    None => {
                        let link = self.push(path.clone(), is_dde, Vec::new());
                        self.by_path.insert(path, link);
                        link
                    }
                };
                if let Some(sheet) = sheet {
                    self.list[book.link - 1].sheets.push(sheet.clone());
                    self.has_sheet = true;
                    book.sheets.push(sheet);
                }
            }
        }
        Ok(book)
    }

    /// A name of the last book, or an item of a program. False if its values are not whole
    pub fn name(&mut self, context: &mut Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        let Some(book) = context.books.last() else {
            return Ok(true);
        };
        let mut is_whole = true;
        let mut reader = r.reader(6);
        let mut text = match context.string(&mut reader, true) {
            Ok(text) => text,
            Err(Fail::Error(_) | Fail::Damaged(_)) => String::new(),
            Err(other) => return Err(other),
        };
        budget.spend(text.len() * 2 + VALUE_SIZE)?;
        let flags = r.u16(0).unwrap_or(0);
        let mut scope = r.u16(2).unwrap_or(0);
        if let Some(link) = book.link.checked_sub(1).and_then(|at| self.list.get_mut(at)) {
            next_in(&mut link.names);
            link.names.push('[');
            if link.is_dde {
                // here it is the number of a storage
                scope = 0;
                quote(&text, &mut link.names);
                let _ = write!(link.names, ",{flags}");
                link.is_ole |= flags & 0x10 != 0;
                // the last values, if there are some
                if flags & 0x08 == 0 && !reader.is_end() {
                    is_whole = false;
                    if let (Some(cols), Some(rows)) = (reader.u8(), reader.u16()) {
                        let (rows, cols) = (usize::from(rows) + 1, usize::from(cols) + 1);
                        let start = link.names.len();
                        let _ = write!(link.names, ",{rows},{cols},");
                        is_whole = values(context, &mut reader, rows * cols, budget, &mut link.names)?;
                        if !is_whole {
                            link.names.truncate(start);
                        }
                    }
                }
            } else {
                if flags & 1 != 0 {
                    text = formula::built_in_name(&text).map_or(text, |name| format!("_xlnm.{name}"));
                }
                quote(&text, &mut link.names);
                let _ = write!(link.names, ",{scope},");
                let size = usize::from(reader.u16().unwrap_or(0));
                let tokens = reader.now.get(..size).unwrap_or(b"");
                match formula::decode_outside(context, &book.sheets, tokens) {
                    Ok(text) => {
                        budget.spend(text.len() * 2)?;
                        quote(&text, &mut link.names);
                    }
                    Err(_) => link.names.push_str("null"),
                }
            }
            link.names.push(']');
        }
        if let Some(book) = context.books.last_mut() {
            book.names.push(text);
            book.scopes.push(scope);
        }
        Ok(is_whole)
    }

    /// the sheet whose values come next
    pub fn sheet(&mut self, context: &Context, r: &Record) {
        let link = context.books.last().and_then(|book| self.list.get_mut(book.link.checked_sub(1)?));
        let Some(link) = link else {
            self.has_sheet = false;
            return;
        };
        // Excel 5.0 does not say it: the last one
        let sheet = r.u16(2).map(usize::from).or(link.sheets.len().checked_sub(1));
        self.has_sheet = sheet.is_some_and(|sheet| sheet < link.sheets.len());
        if let (true, Some(sheet)) = (self.has_sheet, sheet) {
            if !link.data.is_empty() {
                link.data.push_str("],");
            }
            let has_error = r.u16(0).is_some_and(|count| count > 0x7fff);
            let _ = write!(link.data, "[{sheet},{has_error}");
        }
    }

    /// Some cells of a row. False if they are not whole
    pub fn cells(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        let link = context.books.last().and_then(|book| self.list.get_mut(book.link.checked_sub(1)?));
        let (Some(link), true) = (link, self.has_sheet) else {
            return Ok(true);
        };
        let (Some(last), Some(first), Some(row)) = (r.u8(0), r.u8(1), r.u16(2)) else {
            return Ok(false);
        };
        if last < first {
            return Ok(false);
        }
        let _ = write!(link.data, ",[{row},{first},");
        let count = usize::from(last - first) + 1;
        let is_whole = values(context, &mut r.reader(4), count, budget, &mut link.data)?;
        link.data.push(']');
        Ok(is_whole)
    }

    /// `[[path,kind,[sheets],[names],[data]]...]`. The kind is 0 for a workbook, 1 for DDE and 2 for OLE
    pub fn json(&self, out: &mut String) {
        out.push('[');
        for (i, link) in self.list.iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            out.push('[');
            quote(&link.path, out);
            let _ = write!(out, ",{},[", u8::from(link.is_dde) + u8::from(link.is_ole));
            for (i, sheet) in link.sheets.iter().enumerate() {
                if i > 0 {
                    out.push(',');
                }
                quote(sheet, out);
            }
            let end = if link.data.is_empty() { "" } else { "]" };
            let _ = write!(out, "],[{}],[{}{end}]]", link.names, link.data);
        }
        out.push(']');
    }

    /// Those that could not be read, and the names that are not those of the file
    pub fn count_lost(&self, books: &[Book], not_read: &mut NotRead) {
        let lost = books.iter().filter(|book| book.source == Source::External && book.link == 0).count();
        not_read.add("externalLinks", lost);
        not_read.add("externalNames", self.renamed);
    }
}
