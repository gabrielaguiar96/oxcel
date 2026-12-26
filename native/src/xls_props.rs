//! Author, title, dates... of an .xls: two streams with a list of numbered values. MS-OLEPS
use crate::xls_cfb::{u16_at, u32_at, Container};
use crate::xls_text::{quote, utf16, CodePage};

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
const IN_MORE: [(u32, &str); 3] = [(2, "category"), (14, "manager"), (15, "company")];

/// What is wrong here is left out: the data of the sheets is somewhere else
pub fn read(container: &Container, out: &mut String) {
    out.push('{');
    for (name, wanted) in [(SUMMARY, &IN_SUMMARY[..]), (MORE, &IN_MORE[..])] {
        if let Some(entry) = container.find(name) {
            let _ = properties(&container.read(entry), wanted, out);
        }
    }
    out.push('}');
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
