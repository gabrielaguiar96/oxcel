//! Author, title, dates... of an .xls: two streams with a list of numbered values. MS-OLEPS
use crate::kinds::Result;
use crate::xls::Budget;
use crate::xls_cfb::{u16_at, u32_at, Container};
use crate::xls_password::Key;
use crate::xls_text::{quote, utf16, CodePage};
use std::collections::HashMap;
use std::fmt::Write;

const SUMMARY: &str = "\u{5}SummaryInformation";
const MORE: &str = "\u{5}DocumentSummaryInformation";
/// a longer text is not one that somebody wrote
const MAX_TEXT: usize = 1 << 16;

const IN_SUMMARY: [(u32, &str); 10] = [
    (2, "title"),
    (3, "subject"),
    (4, "creator"),
    (5, "keywords"),
    (6, "description"),
    (8, "lastModifiedBy"),
    (9, "revision"),
    (11, "lastPrinted"),
    (12, "created"),
    (13, "modified"),
];
const IN_MORE: [(u32, &str); 5] = [
    (2, "category"),
    (14, "manager"),
    (15, "company"),
    (27, "contentStatus"),
    (28, "language"),
];
/// all the properties that the user made
const MAX_CUSTOM: usize = 1 << 20;

/// The streams with the properties, if they have a password too
pub fn hidden(container: &Container, key: &Key) -> Vec<(&'static str, Vec<u8>)> {
    // it is there too for what only a control or a document in a cell needs
    let (Key::New(_, _, true), Some(all)) = (key, container.stream("encryption")) else {
        return Vec::new();
    };
    [SUMMARY, MORE].map(|name| (name, key.properties(&all, name).unwrap_or_default())).into()
}

/// What is wrong here is left out: the data of the sheets is somewhere else
pub fn read(container: &Container, out: &mut String) {
    out.push('{');
    let mut custom = String::new();
    for (name, wanted) in [(SUMMARY, &IN_SUMMARY[..]), (MORE, &IN_MORE[..])] {
        if let Some(bytes) = container.stream(name) {
            let _ = properties(&bytes, wanted, out);
            custom.push_str(&custom_properties(&bytes).unwrap_or_default());
        }
    }
    if !custom.is_empty() {
        if !out.ends_with('{') {
            out.push(',');
        }
        let _ = write!(out, "\"custom\":[{custom}]");
    }
    out.push('}');
}

/// The signature of the macros. An .xlsm has it as `vbaProjectSignature.bin`, without the two numbers
/// before it. MS-OSHARED 2.3.2.2
pub fn signature(container: &Container) -> Option<Vec<u8>> {
    let bytes = container.stream(MORE)?;
    let set = bytes.get(u32_at(&bytes, 44)? as usize..)?;
    let count = u32_at(set, 4)?.min(256) as usize;
    let at = (0..count).find(|i| u32_at(set, 8 + i * 8) == Some(0x18))?;
    let value = set.get(u32_at(set, 12 + at * 8)? as usize..)?;
    if u16_at(value, 0)? != 0x41 || u32_at(value, 12)? != 8 {
        return None;
    }
    let blob = value.get(16..)?.get(..u32_at(value, 8)? as usize)?;
    // it has the places of a signature and of the certificates, and those count from the two numbers
    let has = |at: usize| {
        let (size, from) = (u32_at(blob, at)? as usize, u32_at(blob, at + 4)? as usize);
        blob.get(from.checked_sub(8)?..)?.get(..size)
    };
    (!has(0)?.is_empty() && has(8).is_some()).then(|| blob.to_vec())
}

/// The XML that a program put in the file, one in each folder: its text, and then what is said about
/// it. What is not there is empty. MS-OSHARED 2.3.6
pub fn attached(container: &Container, budget: &mut Budget) -> Result<Vec<Vec<u8>>> {
    let mut all = Vec::new();
    let Some(store) = container.find("MsoDataStore").filter(|entry| entry.is_folder()) else {
        return Ok(all);
    };
    for folder in container.folder(store).filter(|entry| entry.is_folder()) {
        // many folders could say that the same long list is in them
        let streams: Vec<_> = container.folder(folder).collect();
        budget.spend(1000 + 128 * streams.len())?;
        for name in ["Item", "Properties"] {
            let entry = streams.iter().find(|entry| !entry.is_folder() && entry.name.eq_ignore_ascii_case(name));
            let data = entry.map(|entry| container.read(entry)).unwrap_or_default();
            budget.spend(data.len())?;
            all.push(data.into_owned());
        }
    }
    Ok(all)
}

/// Those of the user are in a second list, with their names in the value zero:
/// `[name,kind of its value,value]`
fn custom_properties(bytes: &[u8]) -> Option<String> {
    const USER: [u8; 4] = [0x05, 0xd5, 0xcd, 0xd5];
    if u32_at(bytes, 24)? < 2 || bytes.get(48..52)? != USER {
        return None;
    }
    let set = bytes.get(u32_at(bytes, 64)? as usize..)?;
    let count = u32_at(set, 4)?.min(4096) as usize;
    let values = || (0..count).filter_map(|i| Some((u32_at(set, 8 + i * 8)?, set.get(u32_at(set, 12 + i * 8)? as usize..)?)));
    let page = values().find(|(id, _)| *id == 1).and_then(|(_, value)| u16_at(value, 4));
    let page = page.unwrap_or(1252);
    let values: HashMap<u32, &[u8]> = values().collect();

    let list = values.get(&0)?;
    let mut out = String::new();
    let mut at = 4;
    for _ in 0..u32_at(list, 0)?.min(4096) {
        let (id, size) = (u32_at(list, at)?, u32_at(list, at + 4)? as usize);
        let mut name = String::new();
        let bytes = if page == 1200 { size.checked_mul(2)? } else { size };
        let raw = list.get(at + 8..(at + 8).checked_add(bytes)?)?;
        if page == 1200 {
            utf16(raw, &mut name);
        } else {
            name = CodePage::new(page).decode(raw)?;
        }
        at += 8 + if page == 1200 { bytes.next_multiple_of(4) } else { bytes };
        let name = name.split('\0').next().unwrap_or("");
        // Office has some for itself there
        let (Some(value), false) = (values.get(&id), name.starts_with("_PID_")) else {
            continue;
        };
        let kind = u32_at(value, 0)?;
        let json = match kind {
            2 => u16_at(value, 4).map(|n| (n as i16).to_string()),
            3 => u32_at(value, 4).map(|n| (n as i32).to_string()),
            5 => {
                let number = u64::from(u32_at(value, 8)?) << 32 | u64::from(u32_at(value, 4)?);
                Some(f64::from_bits(number)).filter(|n| n.is_finite()).map(|n| n.to_string())
            }
            11 => u16_at(value, 4).map(|n| (n != 0).to_string()),
            _ => json_of(value, page),
        };
        let Some(json) = json else {
            continue;
        };
        if !out.is_empty() {
            out.push(',');
        }
        out.push('[');
        quote(name, &mut out);
        let _ = write!(out, ",{kind},{json}]");
        if out.len() > MAX_CUSTOM {
            break;
        }
    }
    Some(out)
}

fn properties(bytes: &[u8], wanted: &[(u32, &str)], out: &mut String) -> Option<()> {
    let at = u32_at(bytes, 44)? as usize;
    let set = bytes.get(at..)?;
    let count = u32_at(set, 4)?.min(256) as usize;
    let values = || (0..count).filter_map(|i| Some((u32_at(set, 8 + i * 8)?, set.get(u32_at(set, 12 + i * 8)? as usize..)?)));
    let page = values().find(|(id, _)| *id == 1).and_then(|(_, value)| u16_at(value, 4));
    let page = page.unwrap_or(1252);
    for (id, value) in values() {
        let Some((_, name)) = wanted.iter().find(|(wanted, _)| *wanted == id) else {
            continue;
        };
        let Some(json) = json_of(value, page) else {
            continue;
        };
        if !out.ends_with('{') {
            out.push(',');
        }
        quote(name, out);
        out.push(':');
        out.push_str(&json);
    }
    Some(())
}

fn json_of(value: &[u8], page: u16) -> Option<String> {
    let mut json = String::new();
    let size = u32_at(value, 4)? as usize;
    let mut text = String::new();
    match u32_at(value, 0)? {
        30 if page == 1200 => utf16(value.get(8..8 + size.min(MAX_TEXT))?, &mut text),
        30 => text = CodePage::new(page).decode(value.get(8..8 + size.min(MAX_TEXT))?)?,
        31 => utf16(value.get(8..8 + (size * 2).min(MAX_TEXT))?, &mut text),
        // 100 ns since 1601. Zero is no date
        64 => {
            let time = u64::from(u32_at(value, 8)?) << 32 | u64::from(size as u32);
            let ms = (time / 10_000).checked_sub(11_644_473_600_000)?;
            return Some(ms.to_string());
        }
        _ => return None,
    }
    let text = text.split('\0').next().filter(|text| !text.is_empty())?;
    quote(text, &mut json);
    Some(json)
}
