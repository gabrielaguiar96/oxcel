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
    pub is_chart: bool,
    pub meta: String,
    pub more: String,
    pub background: Option<XlsMedium>,
    pub media: Vec<XlsMedium>,
    pub cells: ReadSheet,
    pub rows: Uint32Array,
    pub merges: Uint32Array,
    pub links: Uint32Array,
}

#[napi(object)]
pub struct XlsWorkbook {
    pub meta: String,
    pub strings: Texts,
    pub runs: Uint32Array,
    pub sheets: Vec<XlsSheet>,
    pub media: Vec<XlsMedium>,
    pub theme: Buffer,
    pub macros: Buffer,
    pub signature: Buffer,
}

pub struct XlsTask {
    input: Vec<u8>,
    limits: Limits,
}

impl Task for XlsTask {
    type Output = xls::Workbook;
    type JsValue = XlsWorkbook;

    fn compute(&mut self) -> Result<Self::Output> {
        guard(|| xls::read(&self.input, self.limits))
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
                    is_chart: sheet.is_chart,
                    meta: sheet.meta,
                    more: sheet.more,
                    background: sheet.background.map(XlsMedium::from),
                    media: sheet.media.into_iter().map(XlsMedium::from).collect(),
                    cells: sheet.cells.into(),
                    rows: sheet.rows.into(),
                    merges: sheet.merges.into(),
                    links: sheet.links.into(),
                })
                .collect(),
            theme: output.theme.into(),
            macros: output.macros.into(),
            signature: output.signature.into(),
            media: output.media.into_iter().map(XlsMedium::from).collect(),
        })
    }
}

#[napi]
pub fn read_xls(input: &[u8], limits: ReadLimits) -> AsyncTask<XlsTask> {
    let limits = Limits {
        max_rows: limits.max_rows as usize,
        max_cols: limits.max_cols as usize,
        max_total: limits.max_total as usize,
        max_file: limits.max_file as usize,
        filled: limits.filled.map(MaxFilled::from),
        is_stream: false,
        after: 0,
    };
    // a copy, as in `read`
    let input = input.to_vec();
    AsyncTask::new(XlsTask { input, limits })
}
