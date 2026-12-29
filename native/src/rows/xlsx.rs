//! All of an .xlsx
use crate::kinds::{refuse, Fail, MaxFilled, Result};
use crate::limits::Counter;
use crate::package::{open_book, read_strings, Book, Package};
use crate::read::Limits;
use crate::sheet::{read_sheet, How};
use crate::stream::Way;
use crate::{File, Request, Wanted};

/// How much XML is there at a time
const PIECE: usize = 1 << 18;

/// Leaves only the sheets that the user wants
pub fn choose(book: &mut Book, wanted: &[Wanted]) -> Result<()> {
    if wanted.is_empty() {
        return Ok(());
    }
    // the places count those of other kinds
    if book.has_others {
        return refuse("sheets of other kinds");
    }
    let mut is_chosen = vec![false; book.sheets.len()];
    for item in wanted {
        let at = book.sheets.iter().enumerate().position(|(i, sheet)| match item {
            Wanted::Place(place) => *place == (i + 1) as f64,
            Wanted::Name(name) => *name == sheet.name,
        });
        match at {
            Some(at) => is_chosen[at] = true,
            None => return refuse("no such sheet"),
        }
    }
    let mut chosen = is_chosen.into_iter();
    book.sheets.retain(|_| chosen.next() == Some(true));
    Ok(())
}

pub fn read(request: &Request) -> Result<File> {
    let package = Package::open(&request.bytes, request.max_total)?;
    let (mut book, strings) = open_book(&package)?;
    if request.has_all_warnings {
        if book.has_others {
            return refuse("sheets of other kinds");
        }
        package.check_all()?;
    }
    choose(&mut book, &request.sheets)?;
    if book.sheets.len() as f64 > request.limits.sheets {
        return Err(Fail::Over("maxSheets"));
    }
    let limits = Limits { filled: Some(MaxFilled::default()), ..Limits::default() };
    let way = Way { limits, full: PIECE, has_sum: true };
    if let Some(part) = strings {
        read_strings(&package, part, &mut book, way)?;
    }
    let how = How { way, repeats: request.repeats, has_all_warnings: request.has_all_warnings, has_styles: book.looks.is_some() };
    let mut counter = Counter::new(request.limits);
    let mut sheets = Vec::with_capacity(book.sheets.len());
    for sheet in &book.sheets {
        sheets.push(read_sheet(&package, sheet.part, &book, &how, &mut counter)?);
    }
    Ok(File { book, sheets })
}
