//! Reads the rows of a file for lib/isolated, that starts it as another process. It only knows the files that most
//! programs write, and does nothing but this, so it needs a small part of the time and the memory of Node or Bun with
//! the reader in JavaScript. For all other files it says so before the first row, and that reader does it.
//!
//! Its arguments are the memory that it may use, and the number of the server. The request comes to its standard
//! input, and the frames of lib/isolated/protocol.js go to its standard output.
mod cell;
mod limits;
mod out;
mod package;
mod sheet;
mod xls_file;
mod xlsx;
mod xml;

// Those of the library. This program does not use all of what they have
#[allow(dead_code)]
#[path = "../kinds.rs"]
mod kinds;
#[allow(dead_code)]
#[path = "../read.rs"]
mod read;
#[allow(dead_code)]
#[path = "../stream.rs"]
mod stream;
#[allow(dead_code)]
#[path = "../system.rs"]
mod system;
#[allow(dead_code)]
#[path = "../xls.rs"]
mod xls;
#[allow(dead_code)]
#[path = "../xls_cfb.rs"]
mod xls_cfb;
#[allow(dead_code)]
#[path = "../xls_chart.rs"]
mod xls_chart;
#[allow(dead_code)]
#[path = "../xls_controls.rs"]
mod xls_controls;
#[allow(dead_code)]
#[path = "../xls_drawing.rs"]
mod xls_drawing;
#[allow(dead_code)]
#[path = "../xls_embedded.rs"]
mod xls_embedded;
#[allow(dead_code)]
#[path = "../xls_extras.rs"]
mod xls_extras;
#[allow(dead_code)]
#[path = "../xls_filters.rs"]
mod xls_filters;
#[allow(dead_code)]
#[path = "../xls_formula.rs"]
mod xls_formula;
#[allow(dead_code)]
#[path = "../xls_functions.rs"]
mod xls_functions;
#[allow(dead_code)]
#[path = "../xls_links.rs"]
mod xls_links;
#[allow(dead_code)]
#[path = "../xls_macros.rs"]
mod xls_macros;
#[allow(dead_code)]
#[path = "../xls_names.rs"]
mod xls_names;
#[allow(dead_code)]
#[path = "../xls_old_objects.rs"]
mod xls_old_objects;
#[allow(dead_code)]
#[path = "../xls_parts.rs"]
mod xls_parts;
#[allow(dead_code)]
#[path = "../xls_password.rs"]
mod xls_password;
#[allow(dead_code)]
#[path = "../xls_pivots.rs"]
mod xls_pivots;
#[allow(dead_code)]
#[path = "../xls_props.rs"]
mod xls_props;
#[allow(dead_code)]
#[path = "../xls_queries.rs"]
mod xls_queries;
#[allow(dead_code)]
#[path = "../xls_records.rs"]
mod xls_records;
#[allow(dead_code)]
#[path = "../xls_rules.rs"]
mod xls_rules;
#[allow(dead_code)]
#[path = "../xls_tables.rs"]
mod xls_tables;
#[allow(dead_code)]
#[path = "../xls_text.rs"]
mod xls_text;
#[allow(dead_code)]
#[path = "../xls_views.rs"]
mod xls_views;
#[allow(dead_code)]
#[path = "../zip.rs"]
mod zip;

use kinds::{refuse, Fail, Result};
use limits::Limits;
use out::{Failure, Out};
use package::Book;
use sheet::Sheet;
use std::io::Read;
use std::panic::{catch_unwind, AssertUnwindSafe};

/// As in lib/isolated/native.js
const VERSION: u8 = 2;
const REPEATS: u8 = 1;
const ALL_WARNINGS: u8 = 2;
/// The memory that the system gives besides that of the file. As in lib/engine/native.js
const RESERVE: u64 = 128 << 20;

pub enum Wanted {
    Name(String),
    /// from 1 on
    Place(f64),
}

pub struct Request {
    pub repeats: bool,
    pub has_all_warnings: bool,
    pub max_result: f64,
    /// how many bytes more than it has may come out of a zip
    pub max_total: f64,
    pub limits: Limits,
    pub sheets: Vec<Wanted>,
    pub bytes: Vec<u8>,
}

struct Fields {
    bytes: Vec<u8>,
    at: usize,
}

impl Fields {
    fn take(&mut self, count: usize) -> Result<&[u8]> {
        let from = self.at;
        self.at = from.saturating_add(count);
        match self.bytes.get(from..self.at) {
            Some(bytes) => Ok(bytes),
            None => refuse("unusual request"),
        }
    }

    fn byte(&mut self) -> Result<u8> {
        Ok(self.take(1)?[0])
    }

    fn number(&mut self) -> Result<f64> {
        let bytes = self.take(8)?;
        Ok(f64::from_le_bytes(bytes.try_into().expect("8 bytes")))
    }

    fn text(&mut self) -> Result<String> {
        let length = self.number()? as usize;
        match String::from_utf8(self.take(length)?.to_vec()) {
            Ok(text) => Ok(text),
            Err(_) => refuse("unusual request"),
        }
    }
}

fn read_exactly(length: usize) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(length);
    let read = std::io::stdin().lock().take(length as u64).read_to_end(&mut bytes);
    // the server is gone, or it does not want the file any longer
    if !matches!(read, Ok(count) if count == length) {
        system::exit(system::NO_PARENT);
    }
    bytes
}

fn request() -> Result<Request> {
    let length = read_exactly(4);
    let length = u32::from_le_bytes(length.try_into().expect("4 bytes"));
    let mut fields = Fields { bytes: read_exactly(length as usize), at: 0 };
    if fields.byte()? != VERSION {
        return refuse("another version");
    }
    let flags = fields.byte()?;
    let (max_result, max_total) = (fields.number()?, fields.number()?);
    let limits =
        Limits { sheets: fields.number()?, rows: fields.number()?, cols: fields.number()?, cells: fields.number()? };
    let mut sheets = Vec::new();
    for _ in 0..fields.number()? as usize {
        sheets.push(match fields.byte()? {
            0 => Wanted::Place(fields.number()?),
            _ => Wanted::Name(fields.text()?),
        });
    }
    let bytes = match fields.byte()? {
        0 => match std::fs::read(fields.text()?) {
            Ok(bytes) => bytes,
            Err(_) => return refuse("the file does not open"),
        },
        _ => read_exactly(fields.number()? as usize),
    };
    Ok(Request {
        repeats: flags & REPEATS != 0,
        has_all_warnings: flags & ALL_WARNINGS != 0,
        max_result,
        max_total,
        limits,
        sheets,
        bytes,
    })
}

/// A file that this program knows, with all that has a place in the rows
pub struct File {
    pub book: Book,
    pub sheets: Vec<Sheet>,
}

impl File {
    fn send(&mut self, request: &Request, is_kept: bool) -> std::result::Result<(), Failure> {
        let mut out = Out::new(request.max_result, request.limits);
        if !is_kept {
            out.no_limit()?;
        }
        for (of, sheet) in self.book.sheets.iter().zip(&mut self.sheets) {
            out.sheet(of.id, &of.name, &of.state)?;
            out.rows(sheet, &self.book, request.repeats)?;
        }
        out::end();
        Ok(())
    }
}

/// All that may refuse the file
fn read_file(request: &Request) -> Result<File> {
    if request.bytes.starts_with(b"PK") {
        return xlsx::read(request);
    }
    // what is lost of an .xls besides its cells, only the reader in JavaScript can say
    if request.bytes.starts_with(&xls_cfb::MAGIC) && !request.has_all_warnings {
        return xls_file::read(request);
    }
    refuse("another format")
}

fn main() {
    let mut arguments = std::env::args().skip(1).map(|text| text.parse::<f64>().unwrap_or(0.0));
    let (memory, parent) = (arguments.next().unwrap_or(0.0), arguments.next().unwrap_or(0.0));
    let is_kept = match system::confine(memory as u64, RESERVE, parent as u32) {
        Ok(is_kept) => is_kept,
        Err(why) => return out::refuse(&why),
    };
    // this process does one thing at a time, and the others are for the server
    let _ = rayon::ThreadPoolBuilder::new().num_threads(1).use_current_thread().build_global();
    // the server needs no words about a file that the other reader gets
    std::panic::set_hook(Box::new(|_| {}));
    let mut request = match request() {
        Ok(request) => request,
        Err(_) => return out::refuse("unusual request"),
    };
    let mut file = match catch_unwind(AssertUnwindSafe(|| read_file(&request))) {
        Ok(Ok(file)) => file,
        Ok(Err(Fail::Over(name))) => return out::fail(&out::over(&request.limits, name)),
        Ok(Err(Fail::Refused(why) | Fail::Error(why))) => return out::refuse(&why),
        Ok(Err(_)) => return out::refuse("damaged"),
        Err(_) => return out::refuse("a panic"),
    };
    // the server gets memory for the rows, and this process gives back what it does not need
    request.bytes = Vec::new();
    if let Err(failure) = file.send(&request, is_kept) {
        out::fail(&failure);
    }
}
