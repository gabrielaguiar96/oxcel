//! The Rust engine of oxcel. lib/engine/native.js is the other side of this file.
//! All the work is in tasks, outside of the thread that runs JavaScript.
mod confine;
mod deflate;
mod kinds;
mod own;
mod pack;
mod read;
mod stream;
mod system;
mod text;
mod write;
mod xls;
mod xls_api;
mod xls_cfb;
mod xls_chart;
mod xls_controls;
mod xls_drawing;
mod xls_embedded;
mod xls_extras;
mod xls_filters;
mod xls_formula;
mod xls_functions;
mod xls_links;
mod xls_macros;
mod xls_names;
mod xls_old_objects;
mod xls_parts;
mod xls_pivots;
mod xls_password;
mod xls_props;
mod xls_queries;
mod xls_records;
mod xls_rules;
mod xls_tables;
mod xls_text;
mod xls_views;
mod zip;

use kinds::Fail;
use napi::bindgen_prelude::*;
use napi::{check_status, sys, Env, Task};
use napi_derive::napi;
use own::{Bytes, Numbers, Shared};
use std::ffi::CStr;
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::rc::Rc;
use std::sync::atomic::{AtomicU32, Ordering};
use std::sync::{Arc, Mutex, OnceLock};
use text::Text;

/// lib/engine/native.js looks for these
const REFUSED: &str = "REFUSED ";
const TOO_BIG: &str = "TOO BIG ";
const OVER: &str = "OVER ";
const DAMAGED: &str = "DAMAGED ";

/// Threads for this library only. Many reads and writes at the same time share them, so the
/// process never has more of them than OXCEL_THREADS or the CPUs that the container may use
fn threads() -> Option<&'static rayon::ThreadPool> {
    static POOL: OnceLock<Option<rayon::ThreadPool>> = OnceLock::new();
    POOL.get_or_init(|| {
        let count = std::env::var("OXCEL_THREADS")
            .ok()
            .and_then(|count| count.parse().ok())
            .filter(|count| *count > 0)
            .unwrap_or_else(|| std::thread::available_parallelism().map_or(1, |count| count.get().min(8)));
        rayon::ThreadPoolBuilder::new()
            .num_threads(count)
            .thread_name(|i| format!("oxcel-{i}"))
            .build()
            .ok()
    })
    .as_ref()
}

/// Runs the work. A panic is a refusal: ExcelJS may do what this code could not
fn guard<T: Send>(work: impl FnOnce() -> kinds::Result<T> + Send) -> Result<T> {
    let result = catch_unwind(AssertUnwindSafe(|| match threads() {
        Some(pool) => pool.install(work),
        None => kinds::refuse("no threads"),
    }))
    .unwrap_or_else(|_| kinds::refuse("the engine panicked"));
    result.map_err(|fail| match fail {
        Fail::Refused(why) => Error::from_reason(format!("{REFUSED}{why}")),
        Fail::Error(message) => Error::from_reason(message),
        Fail::Damaged(damage) => {
            // the name of a sheet may have any character
            let mut json = format!("{DAMAGED}[");
            xls_text::quote(&format!("The .xls file is damaged or incomplete: {}", damage.what), &mut json);
            if let Some(part) = damage.part {
                json.push(',');
                xls_text::quote(&part, &mut json);
            }
            json.push(']');
            Error::from_reason(json)
        }
        Fail::TooBig(total) => Error::from_reason(format!("{TOO_BIG}{total}")),
        Fail::Over(limit) => Error::from_reason(format!("{OVER}{limit}")),
    })
}

#[napi(object, object_from_js = false)]
pub struct Texts {
    pub text: String,
    /// what comes after `text`, if all of it is too long for a string of JavaScript
    pub more: Option<Vec<String>>,
    pub ends: Numbers<u32>,
}

impl Texts {
    fn with(texts: read::Texts, shared: &Rc<Shared>) -> Self {
        Texts {
            text: texts.text,
            more: (!texts.more.is_empty()).then_some(texts.more),
            ends: shared.place(texts.ends),
        }
    }
}

impl From<read::Texts> for Texts {
    fn from(texts: read::Texts) -> Self {
        Texts::with(texts, &Rc::default())
    }
}

#[napi(object, object_from_js = false)]
pub struct Placed {
    pub places: Numbers<u32>,
    pub texts: Texts,
}

impl Placed {
    /// nothing if there are none
    fn with(all: read::Placed, shared: &Rc<Shared>) -> Option<Self> {
        (!all.places.is_empty()).then(|| Placed {
            places: shared.place(all.places),
            texts: Texts::with(all.texts, shared),
        })
    }
}

#[napi(object, object_from_js = false)]
pub struct Shares {
    pub data: Numbers<u32>,
    pub names: Vec<String>,
}

#[napi(object, object_from_js = false)]
pub struct ReadSheet {
    pub count: u32,
    pub rows: Numbers<u32>,
    pub ends: Numbers<u32>,
    pub cols: Numbers<u32>,
    pub types: Numbers<u8>,
    pub values: Numbers<f64>,
    pub styles: Numbers<u32>,
    // nothing if there are none, as in most sheets: a file may have many small ones
    pub attributes: Option<Placed>,
    pub strings: Option<Texts>,
    pub formulas: Option<Texts>,
    pub shares: Option<Shares>,
    pub xml: Option<Texts>,
}

impl From<read::Sheet> for ReadSheet {
    fn from(s: read::Sheet) -> Self {
        let shared = Rc::<Shared>::default();
        ReadSheet {
            count: s.cols.len() as u32,
            rows: shared.place(s.rows),
            ends: shared.place(s.ends),
            attributes: Placed::with(s.attributes, &shared),
            cols: shared.place(s.cols),
            types: shared.place(s.types),
            values: shared.place(s.values),
            styles: shared.place(s.styles),
            strings: (!s.strings.ends.is_empty()).then(|| Texts::with(s.strings, &shared)),
            formulas: (!s.formulas.ends.is_empty()).then(|| Texts::with(s.formulas, &shared)),
            shares: (!s.shares.data.is_empty()).then(|| Shares {
                data: shared.place(s.shares.data),
                names: s.shares.names,
            }),
            xml: (!s.xml.ends.is_empty()).then(|| Texts::with(s.xml, &shared)),
        }
    }
}

#[napi(object, object_from_js = false)]
pub struct ReadEntry {
    pub name: String,
    pub data: Option<Bytes>,
    pub head: Option<String>,
    pub tail: Option<String>,
    pub sheet: Option<ReadSheet>,
    pub strings: Option<Texts>,
    pub xml: Option<Placed>,
    /// true, or nothing
    pub is_changed: Option<bool>,
    /// the crc of a picture
    pub sum: Option<u32>,
}

pub struct ReadTask {
    input: Vec<u8>,
    limits: read::Limits,
}

impl Task for ReadTask {
    type Output = Vec<read::File>;
    type JsValue = Vec<ReadEntry>;

    fn compute(&mut self) -> Result<Self::Output> {
        guard(|| read::read(&self.input, self.limits))
    }

    fn resolve(&mut self, _env: Env, output: Self::Output) -> Result<Self::JsValue> {
        Ok(output.into_iter().map(to_entry).collect())
    }
}

fn to_entry(file: read::File) -> ReadEntry {
    let mut entry = ReadEntry {
        name: file.name,
        data: None,
        head: None,
        tail: None,
        sheet: None,
        strings: None,
        xml: None,
        is_changed: file.is_changed.then_some(true),
        sum: file.sum,
    };
    match file.content {
        read::Content::Bytes(bytes) => entry.data = Some(bytes.into()),
        read::Content::Strings(strings) => {
            entry.head = Some(strings.head);
            entry.tail = Some(strings.tail);
            entry.strings = Some(strings.strings.into());
            entry.xml = Placed::with(strings.xml, &Rc::default());
        }
        read::Content::Sheet(file) => {
            let file = *file;
            entry.head = Some(file.head);
            entry.tail = Some(file.tail);
            entry.sheet = file.sheet.map(ReadSheet::from);
        }
    }
    entry
}

/// 0 in `max_rows` or `max_cols` is no limit
#[napi(object)]
pub struct ReadLimits {
    pub max_rows: u32,
    pub max_cols: u32,
    pub max_total: f64,
    pub max_file: f64,
    pub filled: Option<FilledLimits>,
}

/// for the cells with a value. 0 is no limit here too
#[napi(object)]
pub struct FilledLimits {
    pub rows: f64,
    pub cols: f64,
    pub cells: f64,
}

impl From<FilledLimits> for kinds::MaxFilled {
    fn from(limits: FilledLimits) -> Self {
        kinds::MaxFilled {
            rows: limits.rows as usize,
            cols: limits.cols as usize,
            cells: limits.cells as usize,
        }
    }
}

#[napi]
pub fn read(input: &[u8], limits: ReadLimits) -> AsyncTask<ReadTask> {
    let limits = read::Limits {
        max_rows: limits.max_rows as usize,
        max_cols: limits.max_cols as usize,
        max_total: limits.max_total as usize,
        max_file: limits.max_file as usize,
        filled: limits.filled.map(kinds::MaxFilled::from),
        is_stream: false,
        after: 0,
    };
    // a copy: the user may change or give away the memory while the task runs
    let input = input.to_vec();
    AsyncTask::new(ReadTask { input, limits })
}

/// `more` below. A binary without this constant would leave these strings out, and nobody would know
#[napi]
pub const TAKES_PIECES: bool = true;

/// `write` takes the attributes of the rows, and the strings with fonts, as one text
#[napi]
pub const JOINS_ALL: bool = true;

/// For Bun: see text.rs
#[napi]
pub fn makes_bytes_fast() {
    text::makes_bytes_fast();
}

/// Many strings as one. Each one has `lengths[i]` UTF-16 units, and one more character after it
/// that keeps the surrogates of two strings apart
#[napi(object, object_to_js = false)]
pub struct JoinedTexts {
    pub text: Text,
    /// what comes after `text`, in as many pieces as the caller likes. None of them ends in the middle of a string
    pub more: Option<Vec<Text>>,
    pub lengths: Uint32Array,
}

impl JoinedTexts {
    fn list(&self) -> Vec<&str> {
        let mut more = self.more.iter().flatten();
        let (mut text, mut at) = (&*self.text, 0);
        let is_ascii = |byte: u8| byte.is_ascii();
        let mut ascii = write::Good::new(text, is_ascii);
        self.lengths
            .iter()
            .map(|length| {
                // there is a character after each string, so this is the end of a piece
                if at == text.len() {
                    text = more.next().map_or("", |text| text);
                    ascii = write::Good::new(text, is_ascii);
                    at = 0;
                }
                let from = at;
                let units = *length as usize;
                let to = from
                    + match ascii.has(from, from + units) {
                        true => units,
                        false => read::bytes_of(&text.as_bytes()[from..], units),
                    };
                at = to + 1;
                &text[from..to]
            })
            .collect()
    }
}

/// Three texts for each of `rows`: what is before `spans`, after it, and at the end
#[napi(object, object_to_js = false)]
pub struct WriteRowAttributes {
    pub rows: Uint32Array,
    pub texts: JoinedTexts,
}

#[napi(object)]
pub struct WriteColumns {
    pub rows: Uint32Array,
    pub ends: Uint32Array,
    pub spans: Uint32Array,
    pub cols: Uint16Array,
    pub types: Uint8Array,
    pub values: Float64Array,
    pub styles: Uint32Array,
}

/// The columns of many small sheets, one after the other. `places` has the first row, how many rows, the first cell
/// and how many cells of each
#[napi(object)]
pub struct WriteBlock {
    pub columns: WriteColumns,
    pub places: Uint32Array,
}

#[napi(object, object_to_js = false)]
pub struct WriteSheet {
    pub head: Text,
    pub tail: Text,
    /// where its four numbers are in `places`, or the columns of its own
    pub place: Option<u32>,
    pub columns: Option<WriteColumns>,
    pub attributes: Option<WriteRowAttributes>,
    // nothing if there are none, as in most sheets
    pub xml: Option<JoinedTexts>,
    pub strings: Option<JoinedTexts>,
    pub formulas: Option<JoinedTexts>,
}

/// The XML of the strings with fonts, and which ones of the list these are
#[napi(object, object_to_js = false)]
pub struct WriteRich {
    pub places: Uint32Array,
    pub texts: JoinedTexts,
}

#[napi(object, object_to_js = false)]
pub struct WriteStrings {
    pub count: u32,
    pub has_repeats: bool,
    pub list: JoinedTexts,
    pub rich: Option<WriteRich>,
}

/// On the heap, for what few of many things have. A workbook with pictures is hundreds of parts, and only some of them
/// are sheets: with a sheet in each `WritePart`, the memory for all of them came from the system again each time
pub struct Rare<T>(Box<T>);

impl<T> std::ops::Deref for Rare<T> {
    type Target = T;
    fn deref(&self) -> &T {
        &self.0
    }
}

impl<T: TypeName> TypeName for Rare<T> {
    fn type_name() -> &'static str {
        T::type_name()
    }
    fn value_type() -> ValueType {
        T::value_type()
    }
}

impl<T: FromNapiValue> ValidateNapiValue for Rare<T> where T: TypeName {}

impl<T: FromNapiValue> FromNapiValue for Rare<T> {
    unsafe fn from_napi_value(env: sys::napi_env, value: sys::napi_value) -> Result<Self> {
        T::from_napi_value(env, value).map(|value| Rare(Box::new(value)))
    }
}

/// `text` or `bytes` or `sheet` or `strings`
pub struct WritePart {
    pub name: String,
    pub text: Option<Text>,
    pub bytes: Option<Buffer>,
    pub sheet: Option<Rare<WriteSheet>>,
    pub strings: Option<Rare<WriteStrings>>,
}

impl TypeName for WritePart {
    fn type_name() -> &'static str {
        "WritePart"
    }
    fn value_type() -> ValueType {
        ValueType::Object
    }
}

impl ValidateNapiValue for WritePart {}

/// A part has only one content, so after that nobody looks for the others: a workbook with pictures is hundreds of
/// parts, and to ask an object for a property that it does not have takes time too
impl FromNapiValue for WritePart {
    unsafe fn from_napi_value(env: sys::napi_env, value: sys::napi_value) -> Result<Self> {
        let get = |name: &CStr| {
            let mut found = std::ptr::null_mut();
            check_status!(sys::napi_get_named_property(env, value, name.as_ptr(), &mut found)).map(|()| found)
        };
        let mut part = WritePart {
            name: Text::from_napi_value(env, get(c"name")?)?.0,
            text: Option::from_napi_value(env, get(c"text")?)?,
            bytes: None,
            sheet: None,
            strings: None,
        };
        if part.text.is_none() {
            part.bytes = Option::from_napi_value(env, get(c"bytes")?)?;
        }
        if part.text.is_none() && part.bytes.is_none() {
            part.sheet = Option::from_napi_value(env, get(c"sheet")?)?;
            part.strings = Option::from_napi_value(env, get(c"strings")?)?;
        }
        Ok(part)
    }
}

pub struct WriteTask {
    parts: Vec<WritePart>,
    level: u32,
    block: Option<WriteBlock>,
}

impl WritePart {
    fn data<'a>(&'a self, block: Option<&'a WriteBlock>) -> write::Data<'a> {
        if let Some(s) = &self.sheet {
            let (columns, rows, cells) = match (s.place, block, &s.columns) {
                (Some(place), Some(block), _) => {
                    let at = |i: usize| block.places[place as usize + i] as usize;
                    (&block.columns, at(0)..at(0) + at(1), at(2)..at(2) + at(3))
                }
                (_, _, Some(own)) => (own, 0..own.rows.len(), 0..own.cols.len()),
                _ => panic!("a sheet without columns"),
            };
            return write::Data::Sheet(write::Sheet {
                head: &s.head,
                tail: &s.tail,
                rows: &columns.rows[rows.clone()],
                ends: &columns.ends[rows.clone()],
                spans: &columns.spans[rows.start * 2..rows.end * 2],
                attributes: s.attributes.as_ref().map_or_else(Vec::new, |all| {
                    all.rows
                        .iter()
                        .zip(all.texts.list().chunks_exact(3))
                        .map(|(row, texts)| write::RowAttributes {
                            row: *row,
                            before: texts[0],
                            middle: texts[1],
                            after: texts[2],
                        })
                        .collect()
                }),
                cols: &columns.cols[cells.clone()],
                types: &columns.types[cells.clone()],
                values: &columns.values[cells.clone()],
                styles: &columns.styles[cells],
                xml: s.xml.as_ref().map_or_else(Vec::new, JoinedTexts::list),
                strings: s.strings.as_ref().map_or_else(Vec::new, JoinedTexts::list),
                formulas: s.formulas.as_ref().map_or_else(Vec::new, JoinedTexts::list),
            });
        }
        if let Some(s) = &self.strings {
            return write::Data::Strings(write::Strings {
                count: s.count,
                pieces: [&s.list.text].into_iter().chain(s.list.more.iter().flatten()).map(|text| &**text).collect(),
                has_repeats: s.has_repeats,
                list: s.list.list(),
                rich: s.rich.as_ref().map_or_else(Vec::new, |all| {
                    all.places.iter().map(|place| *place as usize).zip(all.texts.list()).collect()
                }),
            });
        }
        write::Data::Bytes(match (&self.text, &self.bytes) {
            (Some(text), _) => text.as_bytes(),
            (_, Some(bytes)) => bytes,
            _ => b"",
        })
    }
}

impl Task for WriteTask {
    type Output = Vec<u8>;
    type JsValue = Bytes;

    fn compute(&mut self) -> Result<Self::Output> {
        guard(|| {
            write::write(
                self.parts
                    .iter()
                    .map(|part| (part.name.clone(), part.data(self.block.as_ref())))
                    .collect(),
                self.level,
            )
        })
    }

    fn resolve(&mut self, _env: Env, output: Self::Output) -> Result<Self::JsValue> {
        Ok(output.into())
    }
}

#[napi]
pub fn write(parts: Vec<WritePart>, level: u32, block: Option<WriteBlock>) -> AsyncTask<WriteTask> {
    AsyncTask::new(WriteTask { parts, level, block })
}

#[napi(object)]
pub struct Packing {
    pub level: u32,
    pub is_last: bool,
}

/// A part of a file in a zip
#[napi(object, object_from_js = false)]
pub struct Piece {
    pub data: Bytes,
    pub crc: u32,
    pub size: f64,
}

pub struct PieceTask {
    part: WritePart,
    packing: Packing,
}

/// how many tasks wait for a thread or are in one
static WAITING: AtomicU32 = AtomicU32::new(0);

impl PieceTask {
    fn work(&self) -> Result<zip::Piece> {
        let packing = write::Packing {
            level: self.packing.level,
            quick: self.packing.level == 1,
            is_last: self.packing.is_last,
        };
        guard(|| Ok(write::piece(self.part.data(None), packing)))
    }
}

impl From<zip::Piece> for Piece {
    fn from(piece: zip::Piece) -> Self {
        Piece {
            data: piece.data.into(),
            crc: piece.crc.finalize(),
            size: piece.size as f64,
        }
    }
}

impl Task for PieceTask {
    type Output = zip::Piece;
    type JsValue = Piece;

    fn compute(&mut self) -> Result<Self::Output> {
        let piece = self.work();
        WAITING.fetch_sub(1, Ordering::Relaxed);
        piece
    }

    fn resolve(&mut self, _env: Env, output: Self::Output) -> Result<Self::JsValue> {
        Ok(output.into())
    }
}

#[napi]
pub fn waiting() -> u32 {
    WAITING.load(Ordering::Relaxed)
}

#[napi]
pub fn piece(part: WritePart, packing: Packing) -> AsyncTask<PieceTask> {
    WAITING.fetch_add(1, Ordering::Relaxed);
    AsyncTask::new(PieceTask { part, packing })
}

/// The same, but JavaScript waits for it
#[napi]
pub fn piece_sync(part: WritePart, packing: Packing) -> Result<Piece> {
    PieceTask { part, packing }.work().map(Piece::from)
}

/// What comes out of some bytes of a file: text, then rows or strings, and then text again
#[napi(object, object_from_js = false)]
pub struct Block {
    /// how many of the bytes these are. The caller gives the others again
    pub used: u32,
    /// nothing comes after this
    pub is_end: bool,
    pub before: Option<Bytes>,
    pub sheet: Option<ReadSheet>,
    pub strings: Option<Texts>,
    pub xml: Option<Placed>,
    pub after: Option<Bytes>,
}

pub struct BlockTask {
    reader: Arc<Mutex<stream::Reader>>,
    input: Buffer,
}

impl Task for BlockTask {
    type Output = stream::Block;
    type JsValue = Block;

    fn compute(&mut self) -> Result<Self::Output> {
        let input: &[u8] = &self.input;
        let reader = &self.reader;
        guard(|| match reader.lock() {
            Ok(mut reader) => reader.read(input),
            Err(_) => kinds::refuse("the engine panicked"),
        })
    }

    fn resolve(&mut self, _env: Env, block: Self::Output) -> Result<Self::JsValue> {
        let bytes = |bytes: Vec<u8>| (!bytes.is_empty()).then(|| bytes.into());
        let mut out = Block {
            used: block.used as u32,
            is_end: block.is_end,
            before: bytes(block.before),
            sheet: block.sheet.map(ReadSheet::from),
            strings: None,
            xml: None,
            after: bytes(block.after),
        };
        if let Some(strings) = block.strings {
            out.xml = Placed::with(strings.xml, &Rc::default());
            out.strings = Some(strings.strings.into());
        }
        Ok(out)
    }
}

/// Reads a file in a zip piece by piece
#[napi]
pub struct StreamReader {
    reader: Arc<Mutex<stream::Reader>>,
}

#[napi]
impl StreamReader {
    #[napi(constructor)]
    pub fn new(is_sheet: bool, is_stored: bool) -> Self {
        StreamReader {
            reader: Arc::new(Mutex::new(stream::Reader::new(is_sheet, is_stored))),
        }
    }

    #[napi]
    pub fn stop(&self) {
        if let Ok(mut reader) = self.reader.lock() {
            reader.stop();
        }
    }

    /// The caller waits for one before the next
    #[napi]
    pub fn read(&self, input: Buffer) -> AsyncTask<BlockTask> {
        AsyncTask::new(BlockTask {
            reader: self.reader.clone(),
            input,
        })
    }
}
