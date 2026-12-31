//! The rows of a sheet of an .xlsx, small enough to keep all of them until nothing can be wrong any more
use crate::cell::*;
use crate::kinds::{self, refuse, Result, FORMULA};
use crate::limits::Counter;
use crate::package::{OF_SHEET, is_small, stream, Book, List, Look, Package, Rel};
use crate::read;
use crate::stream::Way;
use crate::xml::{attribute, attributes, local, rel_id, value_of, Event, Xml};
use std::collections::HashSet;

pub const MAX_ROW: u32 = 1_048_576;
pub const MAX_COL: u32 = 16384;
/// More of them would be more rows than the file has
const MAX_MERGE: usize = 131_072;
const MAX_MERGED: usize = 1_000_000;

/// Some rows. A cell has a value only if its kind is NUMBER or more
#[derive(Default)]
pub struct Block {
    pub rows: Vec<u32>,
    /// where the cells of each row end
    pub ends: Vec<u32>,
    pub cols: Vec<u16>,
    pub kinds: Vec<u8>,
    pub values: Vec<f64>,
    pub texts: List,
}

#[derive(Clone, Copy, PartialEq, Debug)]
pub struct Area {
    pub top: u32,
    pub left: u32,
    pub bottom: u32,
    pub right: u32,
}

#[derive(Default)]
pub struct Sheet {
    pub blocks: Vec<Block>,
    pub merges: Vec<Area>,
    /// the cells that have a link for themselves, in order
    pub links: Vec<(u32, u32)>,
    /// the first cells of links for more, or for a place in the workbook
    pub starts: Vec<(u32, u32)>,
}

/// B2:C3 or B2, as Excel writes it. None for all others
pub fn area_of(text: &str) -> Option<Area> {
    let place = |text: &str| {
        let letters = text.bytes().take_while(u8::is_ascii_uppercase).count();
        let col = text[..letters].bytes().fold(0u32, |n, b| n.wrapping_mul(26) + u32::from(b - b'A') + 1);
        let row = read::to_integer(text[letters..].as_bytes())?;
        let is_place = (1..=3).contains(&letters)
            && !text[letters..].starts_with('0')
            && (1..=MAX_COL).contains(&col)
            && (1..=MAX_ROW).contains(&row);
        is_place.then_some((row, col))
    };
    let (first, last) = text.split_once(':').unwrap_or((text, text));
    let ((top, left), (bottom, right)) = (place(first)?, place(last)?);
    (top <= bottom && left <= right).then_some(Area { top, left, bottom, right })
}

/// From what `read` gives to a block
pub struct Maker<'a> {
    looks: Option<&'a [Look]>,
    is_1904: bool,
    strings: usize,
    nulls: &'a HashSet<usize>,
    /// the formulas that others share, if it matters that they are there
    shared: Option<HashSet<String>>,
    last_row: u32,
}

impl<'a> Maker<'a> {
    /// Without the text of a formula that others share, there is a warning
    pub fn new(book: &'a Book, looks_at_shares: bool) -> Self {
        Maker {
            looks: book.looks.as_deref(),
            is_1904: book.is_1904,
            strings: book.strings.len(),
            nulls: &book.nulls,
            shared: looks_at_shares.then(HashSet::new),
            last_row: 0,
        }
    }

    /// Without the styles of the file, a row that has one needs a warning
    fn check_rows(&self, sheet: &read::Sheet) -> Result<()> {
        let has_style = |tag: &str| attribute(tag.trim_end_matches('/').as_bytes(), "s").map(|style| style.is_some_and(|style| style != "0"));
        for tag in sheet.attributes.texts.iter().filter(|_| self.looks.is_none()) {
            if has_style(tag)? {
                return refuse("no styles");
            }
        }
        Ok(())
    }

    fn look(&self, style: u32) -> Result<Look> {
        match self.looks {
            Some(looks) => Ok(looks.get(style as usize).copied().unwrap_or(Look::Number)),
            None if style > 0 => refuse("no styles"),
            None => Ok(Look::Number),
        }
    }

    /// Without its text a formula needs the one of a cell before it
    fn share(&mut self, si: &str, is_first: bool, has_text: bool) -> Result<()> {
        let Some(shared) = &mut self.shared else {
            return Ok(());
        };
        if is_first {
            if !shared.contains(si) {
                shared.insert(si.to_string());
            }
        } else if !has_text && !shared.contains(si) {
            return refuse("a formula that nobody knows");
        }
        Ok(())
    }

    fn shares(&mut self, sheet: &read::Sheet) -> Result<()> {
        let names = &sheet.shares.names;
        let name = |number: u32| match number {
            0 => "",
            _ => names[number as usize - 1].as_str(),
        };
        for share in sheet.shares.data.chunks_exact(4) {
            if name(share[1]) == "shared" {
                let formula = share[0] as usize;
                let start = if formula == 0 { 0 } else { sheet.formulas.ends[formula - 1] };
                let has_text = sheet.formulas.ends[formula] > start;
                self.share(name(share[2]), !name(share[3]).is_empty(), has_text)?;
            }
        }
        Ok(())
    }

    fn shared_string(&self, index: f64) -> Result<f64> {
        if index as usize >= self.strings || self.nulls.contains(&(index as usize)) {
            return refuse("no such shared string");
        }
        Ok(index)
    }

    pub fn make(&mut self, sheet: read::Sheet, counter: &mut Counter) -> Result<Block> {
        // the masters in a block with both kinds may be in any order
        if self.shared.is_some() && !sheet.shares.data.is_empty() {
            self.shares(&sheet)?;
        }
        self.check_rows(&sheet)?;
        let count = sheet.cols.len();
        let mut block = Block {
            cols: Vec::with_capacity(count),
            kinds: Vec::with_capacity(count),
            values: Vec::with_capacity(sheet.types.iter().filter(|kind| **kind & !FORMULA != kinds::EMPTY).count()),
            ..Block::default()
        };
        block.texts.append(&sheet.strings)?;
        let xml: Vec<&str> = sheet.xml.iter().collect();
        let mut i = 0;
        for (row, end) in sheet.rows.iter().zip(&sheet.ends) {
            if *row <= self.last_row || *row > MAX_ROW {
                return refuse("rows without order");
            }
            self.last_row = *row;
            let mut last = 0;
            counter.row();
            for i in std::mem::replace(&mut i, *end as usize)..*end as usize {
                let col = sheet.cols[i];
                if col <= last {
                    return refuse("cells without order");
                }
                last = col;
                let (kind, value) = self.cell(&sheet, &xml, i, &mut block.texts)?;
                if kind > EMPTY {
                    counter.cell(col)?;
                }
                block.cols.push(col as u16);
                block.kinds.push(kind);
                if kind >= NUMBER {
                    block.values.push(value);
                }
            }
        }
        block.rows = sheet.rows;
        block.ends = sheet.ends;
        Ok(block)
    }

    fn cell(&mut self, sheet: &read::Sheet, xml: &[&str], i: usize, texts: &mut List) -> Result<(u8, f64)> {
        let (kind, value, style) = (sheet.types[i], sheet.values[i], sheet.styles[i]);
        let is_formula = kind & FORMULA != 0;
        Ok(match kind & !FORMULA {
            kinds::NUMBER => match self.look(style)? {
                Look::Number => (NUMBER, value),
                look => (DATE, to_date(value, look, self.is_1904)),
            },
            kinds::SHARED => (SHARED, self.shared_string(value)?),
            kinds::RESULT | kinds::STRING => (TEXT, value),
            kinds::EMPTY if is_formula => (NO_RESULT, 0.0),
            kinds::EMPTY => {
                self.look(style)?;
                (EMPTY, 0.0)
            }
            kinds::BOOLEAN => (if value == 0.0 { FALSE } else { TRUE }, 0.0),
            kinds::ERROR => (ERROR, value),
            _ => {
                let look = self.look(style)?;
                let (value, share) = read_cell(xml[value as usize], look, self.is_1904)?;
                if let Some(share) = share {
                    self.share(&share.si, share.is_first, share.has_text)?;
                }
                match value {
                    Value::Empty => (EMPTY, 0.0),
                    Value::NoResult => (NO_RESULT, 0.0),
                    Value::Bool(is) => (if is { TRUE } else { FALSE }, 0.0),
                    Value::Number(number) => (NUMBER, number),
                    Value::Date(time) => (DATE, time),
                    Value::Text(text) => (TEXT, texts.push(&text)? as f64),
                    Value::Error(text) => (ERROR, texts.push(&text)? as f64),
                    Value::Shared(index) => (SHARED, self.shared_string(f64::from(index))?),
                }
            }
        })
    }
}

pub struct How {
    pub way: Way,
    pub repeats: bool,
    /// if the user wants to know of all that is wrong, and not only of what the cells may lack
    pub has_all_warnings: bool,
    pub has_styles: bool,
}

pub fn read_sheet(
    package: &Package,
    part: usize,
    book: &Book,
    how: &How,
    counter: &mut Counter,
) -> Result<Sheet> {
    let entry = &package.entries[part];
    counter.sheet();
    let mut sheet = Sheet::default();
    let mut maker = Maker::new(book, how.has_all_warnings);
    let rels = package.rels(&entry.name)?;
    if !is_small(entry) {
        let around = stream(entry, true, how.way, |block| {
            if let Some(rows) = block.sheet {
                sheet.blocks.push(maker.make(rows, counter)?);
            }
            Ok(())
        })?;
        if let Some((mut head, tail)) = around {
            // `head` ends after <sheetData>, and `tail` starts with its end
            head.extend_from_slice(&tail);
            read_around(&head, &rels, how, &mut sheet)?;
            return Ok(sheet);
        }
        if !sheet.blocks.is_empty() {
            return refuse("unusual sheet");
        }
    }
    let file = read::read_sheet(&package.read(part)?, how.way.limits)?;
    let mut around = file.head;
    if let Some(rows) = file.sheet {
        sheet.blocks.push(maker.make(rows, counter)?);
        around.push_str("<sheetData/>");
        around.push_str(&file.tail);
    }
    read_around(around.as_bytes(), &rels, how, &mut sheet)?;
    Ok(sheet)
}

/// The merges and the links, that are after the rows
fn read_around(bytes: &[u8], rels: &[Rel], how: &How, sheet: &mut Sheet) -> Result<()> {
    let mut xml = Xml::new(bytes)?;
    let mut lists = HashSet::new();
    let mut areas: Vec<Area> = Vec::new();
    let mut prefix = "";
    let mut place = "";
    let ids: HashSet<&str> = rels.iter().map(|rel| rel.id.as_str()).collect();
    let mut merged = 0;
    while let Some(event) = xml.next()? {
        let Event::Open(name, tag) = event else {
            continue;
        };
        if xml.depth() == 1 {
            if local(name) != "worksheet" {
                return refuse("a sheet has something else in it");
            }
            crate::package::check_names(tag)?;
            prefix = &name[..name.len() - "worksheet".len()];
            continue;
        }
        if how.has_all_warnings {
            if let Some(id) = rel_id(tag)? {
                if !ids.contains(id.as_str()) {
                    return refuse("no such rel");
                }
            }
        }
        // `without_prefix` leaves the rows without it, and `sheetData` too
        let name = name.strip_prefix(prefix).unwrap_or(name);
        match xml.depth() {
            2 => {
                let is_known = name.contains(':') || OF_SHEET.contains(&name) || matches!(name, "extLst" | "AlternateContent");
                if !is_known {
                    return refuse("something in another place");
                }
                place = name;
            }
            3 if matches!((place, name), ("mergeCells", "mergeCell") | ("hyperlinks", "hyperlink")) => {}
            _ if matches!(place, "mergeCells" | "hyperlinks") || matches!(name, "mergeCell" | "hyperlink") => {
                return refuse("something in another place");
            }
            _ => {}
        }
        match name {
            "sheetData" | "mergeCells" | "hyperlinks" => {
                if xml.depth() != 2 || !lists.insert(name) {
                    return refuse("two lists of a kind");
                }
            }
            "row" | "c" => return refuse("rows in another place"),
            "col" if !how.has_styles && attribute(tag, "style")?.is_some_and(|style| style != "0") => {
                return refuse("no styles");
            }
            "mergeCell" => {
                let mut area = None;
                attributes(tag, |name, value| {
                    if name == "ref" {
                        area = area_of(&value_of(value)?);
                    }
                    Ok(())
                })?;
                let Some(area) = area else {
                    return refuse("unusual merge");
                };
                let count = (area.bottom - area.top + 1) as usize * (area.right - area.left + 1) as usize;
                merged += count;
                if how.repeats && (count > MAX_MERGE || merged > MAX_MERGED) {
                    return refuse("many merged cells");
                }
                sheet.merges.push(area);
            }
            "hyperlink" => {
                let (mut address, mut location) = (String::new(), String::new());
                attributes(tag, |name, value| {
                    match name {
                        "ref" => address = value_of(value)?,
                        "location" => location = value_of(value)?,
                        _ => {}
                    }
                    Ok(())
                })?;
                let Some(area) = area_of(&address) else {
                    return refuse("unusual link");
                };
                let id = rel_id(tag)?;
                let rel = id.as_ref().map(|id| rels.iter().find(|rel| rel.id == *id));
                match rel {
                    // the rel may be missing
                    Some(None) => continue,
                    Some(Some(rel)) if rel.target().is_empty() => return refuse("unusual link"),
                    Some(Some(_)) if !address.contains(':') => sheet.links.push((area.top, area.left)),
                    None if location.is_empty() => {}
                    _ => sheet.starts.push((area.top, area.left)),
                }
                areas.push(area);
            }
            _ => {}
        }
    }
    sheet.merges.sort_unstable_by_key(|area| (area.top, area.left));
    if is_over_each_other(&sheet.merges) {
        return refuse("merges over each other");
    }
    areas.sort_unstable_by_key(|area| (area.top, area.left));
    if is_over_each_other(&areas) {
        return refuse("links over each other");
    }
    sheet.links.sort_unstable();
    sheet.starts.sort_unstable();
    Ok(())
}

/// If two of these have a cell in common, or if to know it would take long. They are in order
pub fn is_over_each_other(areas: &[Area]) -> bool {
    let mut open: Vec<Area> = Vec::new();
    let mut looks = 0;
    for area in areas {
        open.retain(|other| other.bottom >= area.top);
        looks += open.len();
        if looks > 50_000_000 || open.iter().any(|other| other.left <= area.right && area.left <= other.right) {
            return true;
        }
        open.push(*area);
    }
    false
}
