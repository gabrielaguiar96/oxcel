//! The .xls reader for JavaScript. lib/xls is the other side of this file.
use crate::read::Limits;
use crate::{guard, xls, ReadLimits, ReadSheet, Texts};
use napi::bindgen_prelude::*;
use napi::{Env, Task};
use napi_derive::napi;

#[napi(object)]
pub struct XlsSheet {
    pub meta: String,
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
                    meta: sheet.meta,
                    cells: sheet.cells.into(),
                    rows: sheet.rows.into(),
                    merges: sheet.merges.into(),
                    links: sheet.links.into(),
                })
                .collect(),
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
        is_stream: false,
        after: 0,
    };
    // a copy, as in `read`
    let input = input.to_vec();
    AsyncTask::new(XlsTask { input, limits })
}
