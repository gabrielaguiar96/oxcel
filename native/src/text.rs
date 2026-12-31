//! The texts that come from JavaScript. `String` of napi walks over each one twice in the engine of JavaScript, first
//! to count the bytes and then to make them, and in Node both are slow: for a big sheet it took as long as half of
//! the work in JavaScript.
use encoding_rs::mem::convert_utf16_to_utf8_partial;
use napi::bindgen_prelude::*;
use napi::{check_status, sys};
use std::cell::RefCell;
use std::ptr::null_mut;
use std::sync::atomic::{AtomicBool, Ordering};

/// Bun makes the bytes as fast as it copies the text, so there one walk is best
static MAKES_BYTES_FAST: AtomicBool = AtomicBool::new(false);
/// longer texts do not get a second copy, not even for a moment, and their room is not kept for the next one
const LONG: usize = 1 << 20;

/// how many bytes `to_utf8` makes at once
const PART: usize = 1 << 14;

pub fn makes_bytes_fast() {
    MAKES_BYTES_FAST.store(true, Ordering::Relaxed);
}

thread_local! {
    /// The UTF-16 units of the last text, and its bytes. The room stays for the next one: a text of a megabyte would get
    /// new pages from the system each time, and these take longer than the text
    static UNITS: RefCell<Vec<u16>> = const { RefCell::new(Vec::new()) };
    static BYTES: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

/// A text from JavaScript, in UTF-8. Half of a surrogate pair comes as U+FFFD
pub struct Text(pub String);

impl std::ops::Deref for Text {
    type Target = str;
    fn deref(&self) -> &str {
        &self.0
    }
}

impl TypeName for Text {
    fn type_name() -> &'static str {
        "String"
    }
    fn value_type() -> ValueType {
        ValueType::String
    }
}

impl ValidateNapiValue for Text {}

impl FromNapiValue for Text {
    unsafe fn from_napi_value(env: sys::napi_env, value: sys::napi_value) -> Result<Self> {
        let mut count = 0;
        // this only asks for the length
        check_status!(
            sys::napi_get_value_string_utf16(env, value, null_mut(), 0, &mut count),
            "Failed to convert JavaScript value to a text"
        )?;
        if count == 0 {
            return Ok(Text(String::new()));
        }
        if count > LONG {
            return String::from_napi_value(env, value).map(Text);
        }
        if MAKES_BYTES_FAST.load(Ordering::Relaxed) {
            return BYTES.with_borrow_mut(|bytes| {
                // room for the longest that it can be
                bytes.clear();
                bytes.reserve(count * 3 + 1);
                let mut size = 0;
                let room = count * 3 + 1;
                check_status!(sys::napi_get_value_string_utf8(env, value, bytes.as_mut_ptr().cast(), room, &mut size))?;
                bytes.set_len(size);
                // SAFETY: the engine of JavaScript makes only good UTF-8
                Ok(Text(std::str::from_utf8_unchecked(bytes).to_owned()))
            });
        }
        UNITS.with_borrow_mut(|units| {
            units.clear();
            units.reserve(count + 1);
            let mut size = 0;
            check_status!(sys::napi_get_value_string_utf16(env, value, units.as_mut_ptr(), count + 1, &mut size))?;
            units.set_len(size);
            Ok(Text(BYTES.with_borrow_mut(|some| to_utf8(units, some))))
        })
    }
}

/// The same as `String::from_utf16_lossy`, that takes many times as long. `some` is room for a part of it
fn to_utf8(units: &[u16], some: &mut Vec<u8>) -> String {
    let mut text = String::with_capacity(units.len() + units.len() / 16);
    some.resize(PART, 0);
    let mut at = 0;
    while at < units.len() {
        let (read, written) = convert_utf16_to_utf8_partial(&units[at..], some);
        // SAFETY: what it writes is good UTF-8, and it stops only between two characters
        text.push_str(unsafe { std::str::from_utf8_unchecked(&some[..written]) });
        at += read;
    }
    text
}

#[cfg(test)]
mod tests {
    fn to_utf8(units: &[u16]) -> String {
        super::to_utf8(units, &mut Vec::new())
    }

    #[test]
    fn makes_the_same_bytes_as_the_slow_way() {
        let signs = ["a", "~", "\u{7f}", "\u{80}", "é", "\u{7ff}", "\u{800}", "€", "日", "\u{ffff}", "😀", "\u{10ffff}"];
        let mut units: Vec<u16> = Vec::new();
        assert_eq!(to_utf8(&units), "");
        let mut seed = 7u32;
        for i in 0..6000 {
            seed = seed.wrapping_mul(1_103_515_245).wrapping_add(12345);
            let n = (seed >> 16) as usize;
            match n % 23 {
                0 => units.push(0xd800 + (n % 0x400) as u16),
                1 => units.push(0xdc00 + (n % 0x400) as u16),
                k if k < 8 => units.extend(signs[n % signs.len()].encode_utf16()),
                _ => units.push(32 + (n % 90) as u16),
            }
            if i < 400 || i % 97 == 0 {
                assert_eq!(to_utf8(&units), String::from_utf16_lossy(&units));
                let end = &units[units.len() - units.len().min(n % 40)..];
                assert_eq!(to_utf8(end), String::from_utf16_lossy(end));
            }
        }
        // through the room for some of them, with pairs at each side of its end
        for from in 0..4 {
            let long: Vec<u16> = "abc"[..from].encode_utf16().chain("é😀".repeat(9000).encode_utf16()).collect();
            assert_eq!(to_utf8(&long), String::from_utf16_lossy(&long));
        }
    }
}
