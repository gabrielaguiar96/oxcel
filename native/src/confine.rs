//! `system::confine` for JavaScript. lib/isolated/oxcel-child.js calls it
use crate::system;
use napi::bindgen_prelude::*;
use napi_derive::napi;

/// See `system::confine`. The numbers are bytes
#[napi]
pub fn confine(memory: f64, reserve: f64, parent: u32) -> Result<bool> {
    system::confine(memory as u64, reserve as u64, parent).map_err(Error::from_reason)
}
