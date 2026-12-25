//! The Rust engine of oxcel. lib/engine/native.js is the other side of this file.
//! All the work is in tasks, outside of the thread that runs JavaScript.
mod kinds;
mod read;
mod write;
mod zip;

use kinds::Fail;
use napi::bindgen_prelude::*;
use napi::{Env, Task};
use napi_derive::napi;
use std::panic::{catch_unwind, AssertUnwindSafe};

/// lib/engine/native.js looks for this
const REFUSED: &str = "REFUSED ";

/// Runs the work. A panic is a refusal: ExcelJS may do what this code could not
fn guard<T>(work: impl FnOnce() -> kinds::Result<T>) -> Result<T> {
    // nothing about it goes to the terminal. Only this library has this hook
    static QUIET: std::sync::Once = std::sync::Once::new();
    QUIET.call_once(|| std::panic::set_hook(Box::new(|_| {})));
    let result =
        catch_unwind(AssertUnwindSafe(work)).unwrap_or_else(|_| kinds::refuse("the engine panicked"));
    result.map_err(|fail| match fail {
        Fail::Refused(why) => Error::from_reason(format!("{REFUSED}{why}")),
        Fail::Error(message) => Error::from_reason(message),
    })
}

#[napi(object)]
pub struct Texts {
    pub text: String,
    pub ends: Uint32Array,
}

impl From<read::Texts> for Texts {
    fn from(texts: read::Texts) -> Self {
        Texts {
            text: texts.text,
            ends: texts.ends.into(),
        }
    }
}

#[napi(object)]
pub struct RowText {
    pub row: u32,
    pub text: String,
}

#[napi(object)]
pub struct IndexText {
    pub index: u32,
    pub text: String,
}

#[napi(object)]
pub struct Share {
    pub at: u32,
    pub cell: u32,
    #[napi(js_name = "type")]
    pub kind: Option<String>,
    pub si: Option<String>,
    #[napi(js_name = "ref")]
    pub reference: Option<String>,
}

#[napi(object)]
pub struct ReadSheet {
    pub count: u32,
    pub rows: Uint32Array,
    pub ends: Uint32Array,
    pub attributes: Vec<RowText>,
    pub cols: Uint32Array,
    pub types: Uint8Array,
    pub values: Float64Array,
    pub styles: Uint32Array,
    pub strings: Texts,
    pub formulas: Texts,
    pub shares: Vec<Share>,
    pub xml: Vec<String>,
}

#[napi(object)]
pub struct ReadEntry {
    pub name: String,
    pub data: Option<Buffer>,
    pub head: Option<String>,
    pub tail: Option<String>,
    pub sheet: Option<ReadSheet>,
    pub strings: Option<Texts>,
    pub xml: Option<Vec<IndexText>>,
}

pub struct ReadTask {
    input: Buffer,
    limits: read::Limits,
}

impl Task for ReadTask {
    type Output = Vec<(String, read::Content)>;
    type JsValue = Vec<ReadEntry>;

    fn compute(&mut self) -> Result<Self::Output> {
        guard(|| read::read(&self.input, self.limits))
    }

    fn resolve(&mut self, _env: Env, output: Self::Output) -> Result<Self::JsValue> {
        Ok(output
            .into_iter()
            .map(|(name, content)| to_entry(name, content))
            .collect())
    }
}

fn to_entry(name: String, content: read::Content) -> ReadEntry {
    let mut entry = ReadEntry {
        name,
        data: None,
        head: None,
        tail: None,
        sheet: None,
        strings: None,
        xml: None,
    };
    match content {
        read::Content::Bytes(bytes) => entry.data = Some(bytes.into()),
        read::Content::Strings(strings) => {
            entry.head = Some(strings.head);
            entry.tail = Some(strings.tail);
            entry.strings = Some(strings.strings.into());
            entry.xml = Some(
                strings
                    .xml
                    .into_iter()
                    .map(|(index, text)| IndexText { index, text })
                    .collect(),
            );
        }
        read::Content::Sheet(file) => {
            let file = *file;
            entry.head = Some(file.head);
            entry.tail = Some(file.tail);
            entry.sheet = file.sheet.map(|s| ReadSheet {
                count: s.cols.len() as u32,
                rows: s.rows.into(),
                ends: s.ends.into(),
                attributes: s
                    .attributes
                    .into_iter()
                    .map(|(row, text)| RowText { row, text })
                    .collect(),
                cols: s.cols.into(),
                types: s.types.into(),
                values: s.values.into(),
                styles: s.styles.into(),
                strings: s.strings.into(),
                formulas: s.formulas.into(),
                shares: s
                    .shares
                    .into_iter()
                    .map(|x| Share {
                        at: x.at,
                        cell: x.cell,
                        kind: x.kind,
                        si: x.si,
                        reference: x.reference,
                    })
                    .collect(),
                xml: s.xml,
            });
        }
    }
    entry
}

#[napi]
pub fn read(input: Buffer, max_rows: u32, max_cols: u32) -> AsyncTask<ReadTask> {
    let limits = read::Limits {
        max_rows: max_rows as usize,
        max_cols: max_cols as usize,
    };
    AsyncTask::new(ReadTask { input, limits })
}

/// Many strings as one. Each one has `lengths[i]` UTF-16 units, and one more character after it
/// that keeps the surrogates of two strings apart
#[napi(object)]
pub struct JoinedTexts {
    pub text: String,
    pub lengths: Uint32Array,
}

impl JoinedTexts {
    fn list(&self) -> Vec<&str> {
        let text = self.text.as_str();
        let mut at = 0;
        if text.is_ascii() {
            return self
                .lengths
                .iter()
                .map(|length| {
                    let from = at;
                    at += *length as usize + 1;
                    &text[from..at - 1]
                })
                .collect();
        }
        self.lengths
            .iter()
            .map(|length| {
                let from = at;
                let mut left = *length as usize;
                let mut chars = text[from..].chars();
                while left > 0 {
                    let c = chars.next().expect("a text is too short");
                    left -= c.len_utf16();
                    at += c.len_utf8();
                }
                at += 1;
                &text[from..at - 1]
            })
            .collect()
    }
}

#[napi(object)]
pub struct WriteRowAttributes {
    pub row: u32,
    pub before: String,
    pub middle: String,
    pub after: String,
}

#[napi(object)]
pub struct WriteSheet {
    pub head: String,
    pub tail: String,
    pub rows: Uint32Array,
    pub ends: Uint32Array,
    pub spans: Uint32Array,
    pub attributes: Vec<WriteRowAttributes>,
    pub cols: Uint32Array,
    pub types: Uint8Array,
    pub values: Float64Array,
    pub styles: Uint32Array,
    pub xml: JoinedTexts,
    pub strings: JoinedTexts,
    pub formulas: JoinedTexts,
}

#[napi(object)]
pub struct WriteStrings {
    pub count: u32,
    pub list: JoinedTexts,
    pub rich: Vec<IndexText>,
}

#[napi(object)]
pub struct WritePart {
    pub name: String,
    pub text: Option<String>,
    pub bytes: Option<Buffer>,
    pub sheet: Option<WriteSheet>,
    pub strings: Option<WriteStrings>,
}

pub struct WriteTask {
    parts: Vec<WritePart>,
    level: u32,
}

impl WritePart {
    fn data(&self) -> write::Data<'_> {
        if let Some(s) = &self.sheet {
            return write::Data::Sheet(write::Sheet {
                head: &s.head,
                tail: &s.tail,
                rows: &s.rows,
                ends: &s.ends,
                spans: &s.spans,
                attributes: &s.attributes,
                cols: &s.cols,
                types: &s.types,
                values: &s.values,
                styles: &s.styles,
                xml: s.xml.list(),
                strings: s.strings.list(),
                formulas: s.formulas.list(),
            });
        }
        if let Some(s) = &self.strings {
            return write::Data::Strings(write::Strings {
                count: s.count,
                list: s.list.list(),
                rich: s
                    .rich
                    .iter()
                    .map(|x| (x.index as usize, x.text.as_str()))
                    .collect(),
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
    type JsValue = Buffer;

    fn compute(&mut self) -> Result<Self::Output> {
        guard(|| {
            write::write(
                self.parts
                    .iter()
                    .map(|part| (part.name.clone(), part.data()))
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
pub fn write(parts: Vec<WritePart>, level: u32) -> AsyncTask<WriteTask> {
    AsyncTask::new(WriteTask { parts, level })
}
