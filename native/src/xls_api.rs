//! The .xls reader for JavaScript. lib/xls is the other side of this file.
use crate::kinds::MaxFilled;
use crate::read::Limits;
use crate::xls_drawing::Medium;
use crate::{guard, xls, ReadLimits, ReadSheet, Texts};
use napi::bindgen_prelude::*;
use napi::{Env, Task};
use napi_derive::napi;

#[napi(object)]
pub struct XlsMedium {
    pub extension: String,
    pub data: Buffer,
}

impl From<Medium> for XlsMedium {
    fn from(medium: Medium) -> Self {
        XlsMedium {
            extension: medium.extension.to_string(),
            data: medium.data.into(),
        }
    }
}

#[napi(object)]
pub struct XlsSheet {
    pub kind: u8,
    pub meta: String,
    pub more: String,
    pub background: Option<XlsMedium>,
    pub printer: Buffer,
    pub media: Vec<XlsMedium>,
    pub cells: ReadSheet,
    pub rows: Uint32Array,
    pub merges: Uint32Array,
    pub links: Uint32Array,
}

#[napi(object)]
pub struct XlsCache {
    pub meta: String,
    pub fields: Buffer,
    pub records: Buffer,
}

#[napi(object)]
pub struct XlsWorkbook {
    pub meta: String,
    pub strings: Texts,
    pub runs: Uint32Array,
    pub sheets: Vec<XlsSheet>,
    pub media: Vec<XlsMedium>,
    pub caches: Vec<XlsCache>,
    pub theme: Buffer,
    pub macros: Buffer,
    pub signature: Buffer,
    pub attached: Vec<Buffer>,
}

pub struct XlsTask {
    input: Vec<u8>,
    limits: Limits,
    only: Option<Vec<u32>>,
    may_lack: bool,
}

impl Task for XlsTask {
    type Output = xls::Workbook;
    type JsValue = XlsWorkbook;

    fn compute(&mut self) -> Result<Self::Output> {
        guard(|| xls::read(&self.input, self.limits, self.only.as_deref(), self.may_lack))
    }

    fn resolve(&mut self, _env: Env, output: Self::Output) -> Result<Self::JsValue> {
        Ok(XlsWorkbook {
            meta: output.meta,
            strings: output.strings.into(),
            runs: output.runs.into(),
            sheets: output
                .sheets
                .into_iter()
                .map(|sheet| XlsSheet {
                    kind: sheet.kind,
                    meta: sheet.meta,
                    more: sheet.more,
                    background: sheet.background.map(XlsMedium::from),
                    printer: sheet.printer.into(),
                    media: sheet.media.into_iter().map(XlsMedium::from).collect(),
                    cells: sheet.cells.into(),
                    rows: sheet.rows.into(),
                    merges: sheet.merges.into(),
                    links: sheet.links.into(),
                })
                .collect(),
            caches: output
                .caches
                .into_iter()
                .map(|cache| XlsCache {
                    meta: cache.meta,
                    fields: cache.fields.into_bytes().into(),
                    records: cache.records.into_bytes().into(),
                })
                .collect(),
            theme: output.theme.into(),
            macros: output.macros.into(),
            signature: output.signature.into(),
            attached: output.attached.into_iter().map(Buffer::from).collect(),
            media: output.media.into_iter().map(XlsMedium::from).collect(),
        })
    }
}

fn limits_of(limits: ReadLimits) -> Limits {
    Limits {
        max_rows: limits.max_rows as usize,
        max_cols: limits.max_cols as usize,
        max_total: limits.max_total as usize,
        max_file: limits.max_file as usize,
        filled: limits.filled.map(MaxFilled::from),
        is_stream: false,
        after: 0,
    }
}

/// `only`: the places of the sheets whose cells somebody wants. `may_lack`: see `xls::read`
#[napi]
pub fn read_xls(input: &[u8], limits: ReadLimits, only: Option<Vec<u32>>, may_lack: Option<bool>) -> AsyncTask<XlsTask> {
    // a copy, as in `read`
    let input = input.to_vec();
    AsyncTask::new(XlsTask {
        input,
        limits: limits_of(limits),
        only,
        may_lack: may_lack == Some(true),
    })
}

#[napi(object)]
pub struct XlsSheetName {
    pub index: u32,
    pub name: String,
    pub state: u32,
    pub kind: u32,
}

#[napi(object)]
pub struct XlsSheets {
    pub sheets: Vec<XlsSheetName>,
    pub has_macros: bool,
}

/// It is quick, so it needs no thread. Only lib/isolated calls it, in a process of its own
#[napi]
pub fn xls_sheets(input: &[u8], limits: ReadLimits, may_lack: Option<bool>) -> Result<XlsSheets> {
    let limits = limits_of(limits);
    let (sheets, has_macros) = guard(|| xls::sheets(input, limits, may_lack == Some(true)))?;
    let sheets = sheets.into_iter().map(|sheet| XlsSheetName {
        index: sheet.index,
        name: sheet.name,
        state: sheet.state.into(),
        kind: sheet.kind.into(),
    });
    Ok(XlsSheets {
        sheets: sheets.collect(),
        has_macros,
    })
}
