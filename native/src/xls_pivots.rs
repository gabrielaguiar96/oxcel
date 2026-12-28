//! Pivot tables: where their data comes from, the copy of it that the file has (a cache), and how a
//! sheet shows it. What is long comes out as the XML of an .xlsx, and the rest as JSON for
//! lib/xls/pivots.js. Nothing is calculated. MS-XLS 2.1.7.12, 2.1.7.20.3 and 2.1.7.20.5
//!
//! A pivot table where something does not fit is not read: Excel would say that the file is damaged.
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_cfb::{u16_at, Container};
use crate::xls_formula::{self as formula, error_text, Context};
use crate::xls_queries::Query;
use crate::xls_records::{Bytes, Record, Records};
use crate::xls_text::{hex, quote};
use std::collections::{HashMap, HashSet};
use std::fmt::Write;

/// About what a pivot table, its data, and each thing that they have need in JavaScript
const PIVOT_SIZE: usize = 8000;
const PART_SIZE: usize = 300;

/// The folder with the data
const FOLDER: &str = "_SX_DB_CUR";

/// the field where the names of the values are
const VALUES: i16 = -2;
/// no item
const NOTHING: i16 = 0x7fff;

enum Why {
    Damaged,
    Fail(Fail),
}

impl From<Fail> for Why {
    fn from(fail: Fail) -> Self {
        Why::Fail(fail)
    }
}

type Read<T> = std::result::Result<T, Why>;

fn need<T>(value: Option<T>) -> Read<T> {
    value.ok_or(Why::Damaged)
}

fn check(is_good: bool) -> Read<()> {
    need(is_good.then_some(()))
}

/// None if it is damaged
fn or_none<T>(read: Read<T>) -> Result<Option<T>> {
    match read {
        Ok(value) => Ok(Some(value)),
        Err(Why::Damaged) => Ok(None),
        Err(Why::Fail(fail)) => Err(fail),
    }
}

fn quoted(text: &str) -> String {
    let mut out = String::new();
    quote(text, &mut out);
    out
}

fn join(list: &mut String, text: &str) {
    if !list.is_empty() {
        list.push(',');
    }
    list.push_str(text);
}

/// The value of an attribute, where _x000D_ is the character with that number
fn escape(text: &str, out: &mut String) {
    let bytes = text.as_bytes();
    for (at, c) in text.char_indices() {
        match c {
            '"' => out.push_str("&quot;"),
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '\0'..='\x1f' | '\u{fffe}' | '\u{ffff}' => {
                let _ = write!(out, "_x{:04X}_", c as u32);
            }
            '_' => {
                let is_code = bytes.get(at + 1) == Some(&b'x')
                    && bytes.get(at + 6) == Some(&b'_')
                    && bytes[at + 2..at + 6].iter().all(u8::is_ascii_hexdigit);
                out.push_str(if is_code { "_x005F_" } else { "_" });
            }
            c => out.push(c),
        }
    }
}

fn number(value: f64) -> String {
    ryu_js::Buffer::new().format(value).to_uppercase()
}

/// `count` characters after a byte that says how wide they are, or nothing if the count is 0xffff
fn characters(bytes: &mut Bytes, count: u16) -> Option<Option<String>> {
    if count == 0xffff {
        return Some(None);
    }
    let count = usize::from(count);
    let mut text = String::new();
    if count > 0 {
        let is_wide = bytes.u8()? & 1 != 0;
        let taken = bytes.take(if is_wide { count * 2 } else { count })?;
        if is_wide {
            crate::xls_text::utf16(taken, &mut text);
        } else {
            crate::xls_text::latin1(taken, &mut text);
        }
    }
    Some(Some(text))
}

fn or_null(text: &Option<String>) -> String {
    text.as_deref().map_or("null".to_string(), quoted)
}

/// Where the data of the pivot tables comes from: a list in the globals of the workbook. A pivot table
/// has the position of its own in it
#[derive(Default)]
pub struct Sources<'a>(Vec<Source<'a>>);

#[derive(Default)]
struct Source<'a> {
    /// the number of the stream with the data
    id: u16,
    kind: u16,
    /// what says where the data is. The names and the sheets of the workbook come after it
    records: Vec<Record<'a>>,
    /// how many old items to keep, and the versions of Excel that read it last, that can, and that made it
    keeps: i32,
    versions: [u8; 3],
    /// Excel 2007 says here whether it can be read again, and whether it must
    real: Option<u8>,
    /// a program that does not know the records of Excel 2007 wrote after it
    is_old: bool,
}

/// The kinds of a source
const RANGE: u16 = 1;
const OUTSIDE: u16 = 2;
const RANGES: u16 = 4;

/// More of them do not fit in a pivot table
const MAX_PAGES: usize = 4;

impl<'a> Sources<'a> {
    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    /// The records of a source
    pub fn is_part(kind: u16) -> bool {
        matches!(kind, 0x00d5 | 0x00e3 | 0x0051 | 0x0052 | 0x01b5 | 0x00cd | 0x00dc | 0x00d0..=0x00d2 | 0x0864)
    }

    pub fn add(&mut self, r: Record<'a>, budget: &mut Budget) -> Result<()> {
        budget.spend(PART_SIZE + r.data.len() * 3)?;
        if r.kind == 0x00d5 {
            self.0.push(Source { id: r.u16(0).unwrap_or(0), keeps: -1, ..Source::default() });
            return Ok(());
        }
        if let Some(source) = self.0.last_mut() {
            // what is damaged is not there
            let _ = source.add(r);
        }
        Ok(())
    }

    /// `[kind,place,keeps,[versions],real,id]` for each, and its data
    pub fn read(self, context: &Context, container: Option<&Container>, budget: &mut Budget) -> Result<Vec<Cache>> {
        let mut streams = HashMap::new();
        let folder = container.and_then(|container| Some((container, container.find(FOLDER)?)));
        if let Some((container, folder)) = folder.filter(|(_, folder)| folder.is_folder()) {
            for entry in container.folder(folder).filter(|entry| !entry.is_folder()) {
                let id = Some(&entry.name).filter(|name| name.len() == 4);
                if let Some(id) = id.and_then(|name| u16::from_str_radix(name, 16).ok()) {
                    streams.insert(id, entry);
                }
            }
        }
        let mut caches = Vec::new();
        for source in self.0 {
            budget.spend(PIVOT_SIZE)?;
            // two with the same number would read the same bytes, and there may be many
            let mut cache = match (container, streams.remove(&source.id)) {
                (Some(container), Some(entry)) => or_none(cache(context, &container.read(entry), budget))?,
                _ => None,
            }
            .unwrap_or_default();
            let [last, min, made] = source.versions;
            let place = source.place(context);
            budget.spend(place.as_ref().map_or(0, |place| place.len() * 3))?;
            let _ = write!(
                cache.meta,
                "{}\"source\":[{},{},{},[{last},{min},{made}],{},{}]}}",
                if cache.meta.is_empty() { "{\"isLost\":1," } else { "," },
                source.kind,
                place.as_deref().unwrap_or("null"),
                source.keeps,
                source.real.map_or("null".to_string(), |real| real.to_string()),
                source.id,
            );
            caches.push(cache);
        }
        Ok(caches)
    }
}

/// `["ref",[top,bottom,left,right],"file"]` or `["name","name","file"]`
pub fn place_of(r: &Record) -> Option<String> {
    let data = r.whole(0);
    let mut bytes = Bytes(&data);
    let place = match r.kind {
        0x0051 => {
            let (top, bottom, left, right) = (bytes.u16()?, bytes.u16()?, bytes.u8()?, bytes.u8()?);
            format!("[\"ref\",[{top},{bottom},{left},{right}]")
        }
        0x0052 => {
            let count = bytes.u16()?;
            format!("[\"name\",{}", quoted(&characters(&mut bytes, count)??))
        }
        _ => {
            let id = char::from(bytes.take(4)?[0]).to_string();
            let name = formula::built_in_name(&id)?;
            format!("[\"name\",{}", quoted(&format!("_xlnm.{name}")))
        }
    };
    let count = bytes.u16()?;
    let file = characters(&mut bytes, count)??;
    Some(format!("{place},{}]", quoted(&file)))
}

impl<'a> Source<'a> {
    /// Where the data is, as JSON. None if it is not known
    fn place(&self, context: &Context) -> Option<String> {
        match self.kind {
            RANGE => match &self.records[..] {
                [r] if matches!(r.kind, 0x0051 | 0x0052 | 0x01b5) => place_of(r),
                _ => None,
            },
            RANGES => self.places(),
            OUTSIDE => {
                let (json, parts) = Query::of_pivot().source_of(context, &self.records)?;
                Some(format!("[{json},{parts}]"))
            }
            _ => None,
        }
    }

    /// `{"pages":[["item"...]...],"isAuto":0,"ranges":[[place,item of each page...]...]}`. An item is -1 if
    /// the range has none
    fn places(&self) -> Option<String> {
        let mut records = self.records.iter();
        let start = records.next().filter(|r| r.kind == 0x00d0)?;
        let (count, pages) = (usize::from(start.u16(0)?), start.u16(4)?);
        let mut next_of = |kinds: &[u16]| records.next().filter(|r| kinds.contains(&r.kind));
        let mut places = Vec::new();
        for _ in 0..count {
            places.push(place_of(next_of(&[0x0051, 0x0052, 0x01b5])?)?);
        }
        let mut items = Vec::new();
        for _ in 0..start.u16(2)? {
            let data = next_of(&[0x00d2])?.whole(0);
            items.push(data.chunks_exact(2).map(|b| i16::from_le_bytes([b[0], b[1]])).collect::<Vec<_>>());
        }
        let mut names = String::new();
        let mut limits = Vec::new();
        for _ in 0..pages & 0x7fff {
            let limit = next_of(&[0x00d1])?.u16(0)?;
            limits.push(limit);
            let mut page = String::new();
            for _ in 0..limit {
                let r = next_of(&[0x00cd])?;
                let text = characters(&mut Bytes(r.data.get(2..)?), r.u16(0)?)?.unwrap_or_default();
                join(&mut page, &quoted(&text));
            }
            join(&mut names, &format!("[{page}]"));
        }
        let fits = |items: &Vec<i16>| {
            items.len() == limits.len() && items.iter().zip(&limits).all(|(item, limit)| *item >= -1 && i32::from(*item) < i32::from(*limit))
        };
        if count == 0 || limits.len() > MAX_PAGES || items.len() != count || !items.iter().all(fits) || records.next().is_some() {
            return None;
        }
        let mut ranges = String::new();
        for (place, items) in places.iter().zip(items) {
            let mut range = place.clone();
            items.iter().for_each(|item| join(&mut range, &item.to_string()));
            join(&mut ranges, &format!("[{range}]"));
        }
        Some(format!("{{\"pages\":[{names}],\"isAuto\":{},\"ranges\":[{ranges}]}}", pages >> 15))
    }

    fn add(&mut self, r: Record<'a>) -> Option<()> {
        if !matches!(r.kind, 0x00e3 | 0x0864) {
            self.records.push(r);
            return Some(());
        }
        let data = r.whole(0);
        let mut bytes = Bytes(&data);
        match r.kind {
            0x00e3 => self.kind = bytes.u16()?,
            // how to connect once more
            0x0864 if bytes.0.get(4) == Some(&6) => {
                if self.kind == OUTSIDE {
                    self.records.push(r);
                }
            }
            0x0864 if bytes.0.get(4) == Some(&3) => {
                bytes.take(5)?;
                let kind = bytes.u8()?;
                if kind == 0x01 {
                    let version = bytes.u16()?;
                    self.is_old = version != 0xff && version >= u16::from(self.versions[0]);
                } else if !self.is_old {
                    match kind {
                        0x02 => {
                            bytes.take(6)?;
                            self.keeps = bytes.u32()? as i32;
                            self.versions[0] = bytes.u8()?;
                            self.versions[1] = bytes.u8()?;
                        }
                        0x18 => self.versions[2] = bytes.u8()?,
                        0x34 => self.real = Some(bytes.u8()? & 3),
                        _ => {}
                    }
                }
            }
            _ => {}
        }
        Some(())
    }
}

/// The data of some pivot tables
#[derive(Default)]
pub struct Cache {
    pub meta: String,
    /// `<cacheField>` for each
    pub fields: String,
    /// `<r>` for each
    pub records: String,
}

enum Value {
    Nothing,
    Number(f64),
    Bool(bool),
    Error(&'static str),
    Text(String),
    /// year, month, day, hour, minute, second
    Date([u16; 6]),
}

impl Value {
    fn of(r: &Record) -> Option<Value> {
        Some(match r.kind {
            0x00cf => Value::Nothing,
            0x00c9 => match r.f64(0)? {
                number if number.is_finite() => Value::Number(number),
                _ => Value::Error("#NUM!"),
            },
            0x00ca => Value::Bool(r.u16(0)? != 0),
            0x00cb => Value::Error(error_text(r.u8(0)?)),
            0x00cd => {
                let mut text = String::new();
                let mut reader = r.reader(0);
                let count = usize::from(reader.u16()?);
                if count > 0 && count < 0xffff {
                    let is_wide = reader.u8()? & 1 != 0;
                    reader.wide(count, is_wide, &mut text)?;
                }
                Value::Text(text)
            }
            0x00ce => {
                let (year, month) = (r.u16(0)?, r.u16(2)?);
                let [day, hour, minute, second] = [4, 5, 6, 7].map(|at| r.u8(at).map(u16::from));
                let (day, hour, minute, second) = (day?, hour?, minute?, second?);
                let is_1900 = u16::from(year == 1900 && month == 2);
                let is_date = year <= 9999 && (1..=12).contains(&month) && day <= days_of(year, month) + is_1900;
                if !is_date || hour > 23 || minute > 59 || second > 59 {
                    return None;
                }
                // This is the calendar of a sheet, with a day zero and with February 29 in 1900. The one of an
                // .xlsx has the real days, so until that day all of them are one before
                let (year, month, day) = match (year, month, day) {
                    (1900, 1, 0) => (1899, 12, 30),
                    (_, _, 0) => return None,
                    (1900, 1, 1) => (1899, 12, 31),
                    (1900, 2, 1) => (1900, 1, 31),
                    (1900, 1 | 2, day) => (year, month, day - 1),
                    _ => (year, month, day),
                };
                Value::Date([year, month, day, hour, minute, second])
            }
            _ => return None,
        })
    }

    /// How a formula says the item with this value, or None if that is not known: a date has the text that
    /// the computer of the user gives it
    fn name(&self) -> Option<String> {
        Some(match self {
            Value::Nothing => "(blank)".to_string(),
            Value::Number(value) => number(*value),
            Value::Bool(value) => if *value { "TRUE" } else { "FALSE" }.to_string(),
            Value::Error(text) => text.to_string(),
            Value::Text(text) => text.clone(),
            Value::Date(_) => return None,
        })
    }

    fn put(&self, out: &mut String) {
        let _ = match self {
            Value::Nothing => write!(out, "<m/>"),
            Value::Number(value) => write!(out, "<n v=\"{}\"/>", number(*value)),
            Value::Bool(value) => write!(out, "<b v=\"{}\"/>", u8::from(*value)),
            Value::Error(text) => write!(out, "<e v=\"{text}\"/>"),
            Value::Text(text) => {
                out.push_str("<s v=\"");
                escape(text, out);
                write!(out, "\"/>")
            }
            Value::Date(date) => write!(out, "<d v=\"{}\"/>", iso(date)),
        };
    }
}

fn iso([year, month, day, hour, minute, second]: &[u16; 6]) -> String {
    format!("{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}")
}

fn days_of(year: u16, month: u16) -> u16 {
    let is_leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    match month {
        2 if is_leap => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

fn day_after([year, month, day, ..]: [u16; 6]) -> [u16; 6] {
    let last = days_of(year, month);
    match (month, day) {
        (12, day) if day >= last => [year + 1, 1, 1, 0, 0, 0],
        (_, day) if day >= last => [year, month + 1, 1, 0, 0, 0],
        _ => [year, month, day + 1, 0, 0, 0],
    }
}

/// What kinds of values a field has. Excel does not open a file that says it wrong
#[derive(Default)]
struct Kinds {
    has_nothing: bool,
    /// texts, errors, and true or false
    has_others: bool,
    is_long: bool,
    has_fractions: bool,
    has_times: bool,
    numbers: Option<(f64, f64)>,
    dates: Option<([u16; 6], [u16; 6])>,
}

impl Kinds {
    fn add(&mut self, value: &Value) {
        match value {
            Value::Nothing => self.has_nothing = true,
            Value::Number(number) => {
                self.has_fractions |= number.fract() != 0.0 || number.abs() > f64::from(i32::MAX);
                let (min, max) = self.numbers.unwrap_or((*number, *number));
                self.numbers = Some((min.min(*number), max.max(*number)));
            }
            Value::Date(date) => {
                self.has_times |= date[3..] != [0, 0, 0];
                let (min, max) = self.dates.unwrap_or((*date, *date));
                self.dates = Some((min.min(*date), max.max(*date)));
            }
            Value::Text(text) => {
                self.has_others = true;
                self.is_long |= text.len() > 255 && text.encode_utf16().count() > 255;
            }
            Value::Bool(_) | Value::Error(_) => self.has_others = true,
        }
    }

    fn put(&self, out: &mut String) {
        let (has_numbers, has_dates) = (self.numbers.is_some(), self.dates.is_some());
        let is_known = self.has_nothing || self.has_others || has_numbers || has_dates;
        if !is_known {
            return;
        }
        if !self.has_nothing && !self.has_others {
            out.push_str(" containsSemiMixedTypes=\"0\"");
        }
        if !self.has_others && !has_numbers {
            out.push_str(" containsNonDate=\"0\"");
        }
        if has_dates {
            out.push_str(" containsDate=\"1\"");
        }
        if !self.has_others {
            out.push_str(" containsString=\"0\"");
        }
        if self.has_nothing {
            out.push_str(" containsBlank=\"1\"");
        }
        if usize::from(self.has_others) + usize::from(has_numbers) + usize::from(has_dates) > 1 {
            out.push_str(" containsMixedTypes=\"1\"");
        }
        if let Some((min, max)) = self.numbers {
            out.push_str(" containsNumber=\"1\"");
            if !self.has_fractions {
                out.push_str(" containsInteger=\"1\"");
            }
            // zero with a sign is zero
            let _ = write!(out, " minValue=\"{}\" maxValue=\"{}\"", number(min + 0.0), number(max + 0.0));
        }
        if let Some((min, max)) = self.dates {
            let end = if self.has_times { max } else { day_after(max) };
            let _ = write!(out, " minDate=\"{}\" maxDate=\"{}\"", iso(&min), iso(&end));
        }
        if self.is_long {
            out.push_str(" longText=\"1\"");
        }
    }
}

/// A column of the data, a group of the items of another field, or a formula
#[derive(Default)]
struct Field {
    /// `<cacheField` with its attributes
    head: String,
    /// what is in `<fieldGroup>`, and the field that it groups
    group: String,
    base: Option<usize>,
    /// how long the dates of a group are, as a position in `PERIODS`
    period: usize,
    /// the items that the data has, each of them once
    items: String,
    count: usize,
    kinds: Kinds,
    /// how many items a pivot table can show
    shown: usize,
    is_column: bool,
    /// the records have the position of the item, with one or two bytes
    index: Option<usize>,
    parent: Option<usize>,
    /// for each item below, the one that it is in
    map: Option<usize>,
}

const IS_GROUP: u16 = 1 << 4;
const HAS_PARENT: u16 = 1 << 3;
const IS_WIDE: u16 = 1 << 9;
const IS_FORMULA: u16 = 1 << 15;

const PERIODS: [&str; 8] = ["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"];

/// The records of the data, one after the other
struct Reader<'a, 'b> {
    records: std::iter::Peekable<Records<'a>>,
    budget: &'b mut Budget,
}

impl<'a> Reader<'a, '_> {
    fn next(&mut self) -> Read<Record<'a>> {
        let r = need(self.records.next())?;
        self.budget.spend(8 + r.data.len())?;
        Ok(r)
    }

    fn next_of(&mut self, kind: u16) -> Read<Record<'a>> {
        let r = self.next()?;
        check(r.kind == kind)?;
        Ok(r)
    }

    /// The next record, only if it is of a kind
    fn maybe(&mut self, kind: u16) -> Read<Option<Record<'a>>> {
        match self.records.peek() {
            Some(r) if r.kind == kind => self.next().map(Some),
            _ => Ok(None),
        }
    }

    fn value(&mut self) -> Read<Value> {
        need(Value::of(&self.next()?))
    }
}

fn cache(context: &Context, stream: &[u8], budget: &mut Budget) -> Read<Cache> {
    let mut reader = Reader { records: Records::new(stream, 0, true).peekable(), budget };
    let start = reader.next_of(0x00c6)?;
    let words = [6, 10, 12, 16, 18].map(|at| start.u16(at));
    let [Some(flags), Some(columns), Some(total), Some(kind), Some(who)] = words else {
        return Err(Why::Damaged);
    };
    let (columns, total) = (usize::from(columns), usize::from(total));
    check(columns <= total && total > 0)?;
    let who = need(characters(&mut Bytes(start.data.get(20..).unwrap_or(b"")), who))?;
    let more = reader.next_of(0x0122)?;
    let date = need(more.f64(0).filter(|date| date.is_finite()))?;
    // the formulas of items come before the fields
    let mut formulas = Vec::new();
    let mut items = Items::default();
    for _ in 0..need(more.u32(8))? {
        formulas.push(ItemFormula::read(&mut reader, columns, total, &mut items)?);
    }
    check(items.made.iter().all(|(field, _)| *field < columns))?;

    let mut fields: Vec<Field> = Vec::new();
    let mut names: Vec<String> = Vec::new();
    let mut waits: Vec<(usize, Formula)> = Vec::new();
    for at in 0..total {
        reader.budget.spend(PART_SIZE)?;
        let (field, name, formula) = field(&mut reader, at, columns, total, &mut items)?;
        waits.extend(formula.map(|formula| (at, formula)));
        fields.push(field);
        names.push(name);
    }
    // they use fields that may come after them
    for (at, formula) in waits {
        let text = need(formula.text(context, &names, &items))?;
        reader.budget.spend(text.len() * 2)?;
        let field = &mut fields[at];
        field.head.push_str(" formula=\"");
        escape(&text, &mut field.head);
        field.head.push('"');
    }
    let mut calculated = String::new();
    for formula in formulas {
        // the one that says the item may come after one for a part of it
        check(formula.places.iter().any(|place| items.made.contains(place)))?;
        let text = need(formula.text(context, &names, &items))?;
        reader.budget.spend(text.len() * 2)?;
        let ItemFormula { field, rule, .. } = formula;
        join(&mut calculated, &format!("[{field},{},{}]", quoted(&text), need(rule.json())?));
    }
    // an item that does not exist, or one that is of a group
    check(items.made.iter().all(|(field, item)| *item < fields[*field].count && fields[*field].base.is_none()))?;
    for field in &fields {
        if let Some(map) = field.parent.and_then(|parent| fields[parent].map) {
            check(map == field.shown)?;
        }
    }
    let mut tops = Vec::with_capacity(total);
    for at in 0..total {
        tops.push(top_of(&fields, at)?);
    }

    let mut out = Cache::default();
    let mut count = 0;
    if flags & 1 != 0 {
        count = records(&mut reader, &mut fields[..columns], &mut out.records)?;
    }
    let mut shown = String::new();
    for (field, top) in fields.iter().zip(tops) {
        join(&mut shown, &field.shown.to_string());
        field.put(top, &mut out.fields);
    }
    reader.budget.spend(out.fields.len() * 2)?;
    let _ = write!(
        out.meta,
        "{{\"flags\":{flags},\"kind\":{kind},\"names\":[{}],\"who\":{},\"date\":{date},\"shown\":[{shown}],\"records\":{count},\"formulas\":[{calculated}]",
        names.iter().map(|name| quoted(name)).collect::<Vec<_>>().join(","),
        or_null(&who)
    );
    reader.budget.spend(out.meta.len())?;
    Ok(out)
}

/// The field that has the groups of a field. An .xls has the dates as a chain, from days to months to years.
/// In an .xlsx only the first of them says one, and it is the last
fn top_of(fields: &[Field], at: usize) -> Read<Option<usize>> {
    let field = &fields[at];
    let Some(mut top) = field.parent else { return Ok(None) };
    if field.period == 0 {
        return Ok(Some(top));
    }
    // it ends, because each of them has longer dates than the one before
    let mut period = field.period;
    loop {
        check(fields[top].period > period)?;
        period = fields[top].period;
        match fields[top].parent {
            Some(next) => top = next,
            None => return Ok(Some(top).filter(|_| field.is_column)),
        }
    }
}

impl Field {
    fn put(&self, top: Option<usize>, out: &mut String) {
        out.push_str(&self.head);
        if !self.is_column {
            out.push_str(" databaseField=\"0\"");
        }
        if !self.is_column && self.base.is_none() && top.is_none() {
            out.push_str("/>");
            return;
        }
        out.push('>');
        if self.is_column {
            out.push_str("<sharedItems");
            self.kinds.put(out);
            if self.count > 0 {
                let _ = write!(out, " count=\"{}\">{}</sharedItems>", self.count, self.items);
            } else {
                out.push_str("/>");
            }
        }
        if self.base.is_some() || top.is_some() {
            out.push_str("<fieldGroup");
            for (name, field) in [("par", top), ("base", self.base)] {
                if let Some(field) = field {
                    let _ = write!(out, " {name}=\"{field}\"");
                }
            }
            if self.group.is_empty() {
                out.push_str("/>");
            } else {
                let _ = write!(out, ">{}</fieldGroup>", self.group);
            }
        }
        out.push_str("</cacheField>");
    }
}

fn field(reader: &mut Reader, at: usize, columns: usize, total: usize, items: &mut Items) -> Read<(Field, String, Option<Formula>)> {
    let r = reader.next_of(0x00c7)?;
    let words = [0, 2, 4, 8, 10, 12].map(|at| r.u16(at));
    let [Some(flags), Some(parent), Some(base), Some(groups), Some(mapped), Some(count)] = words else {
        return Err(Why::Damaged);
    };
    let (groups, count) = (usize::from(groups), usize::from(count));
    let mut name = String::new();
    let mut text = r.reader(14);
    let length = usize::from(need(text.u16())?);
    if length > 0 {
        let is_wide = need(text.u8())? & 1 != 0;
        need(text.wide(length, is_wide, &mut name))?;
    }
    let sql = reader.maybe(0x01bb)?.and_then(|r| r.u16(0)).unwrap_or(0);

    let mut field = Field { is_column: at < columns, count, shown: count, ..Field::default() };
    field.head.push_str("<cacheField name=\"");
    escape(&name, &mut field.head);
    field.head.push_str("\" numFmtId=\"0\"");
    if sql > 0 {
        let _ = write!(field.head, " sqlType=\"{}\"", sql as i16);
    }
    if flags & 1 << 13 != 0 {
        field.head.push_str(" serverField=\"1\"");
    }
    if flags & 1 << 14 != 0 {
        field.head.push_str(" uniqueList=\"0\"");
    }
    let mut formula = None;
    if flags & IS_FORMULA != 0 {
        check(!field.is_column && groups == 0 && count == 0)?;
        formula = Some(Formula::read(reader)?);
    } else {
        check(field.is_column || groups > 0)?;
        if flags & HAS_PARENT != 0 {
            check(usize::from(parent) < total && usize::from(parent) != at)?;
            field.parent = Some(usize::from(parent));
        }
        // one that has the groups of its own items does not say its base
        let base = if field.is_column { at } else { usize::from(base) };
        check(base < columns)?;
        field.group(reader, flags, groups, usize::from(mapped), base, &mut |item, value| items.see((at, item), value))?;
    }
    if flags & 1 != 0 && field.is_column {
        field.index = Some(if flags & IS_WIDE != 0 { 2 } else { 1 });
    }
    for item in 0..count {
        let value = reader.value()?;
        let before = field.items.len();
        field.kinds.add(&value);
        value.put(&mut field.items);
        if groups == 0 {
            items.see((at, item), &value);
        }
        if items.made.contains(&(at, item)) {
            field.items.truncate(field.items.len() - "/>".len());
            field.items.push_str(" f=\"1\"/>");
        }
        reader.budget.spend((field.items.len() - before) * 2)?;
    }
    Ok((field, name, formula))
}

impl Field {
    fn group(
        &mut self,
        reader: &mut Reader,
        flags: u16,
        count: usize,
        mapped: usize,
        base: usize,
        see: &mut dyn FnMut(usize, &Value),
    ) -> Read<()> {
        if count == 0 {
            return Ok(());
        }
        let mut items = String::new();
        for item in 0..count {
            let value = reader.value()?;
            see(item, &value);
            value.put(&mut items);
        }
        self.shown = count;
        self.base = Some(base);
        if flags & IS_GROUP != 0 {
            let how = need(reader.next_of(0x00d8)?.u16(0))?;
            self.group.push_str("<rangePr");
            for (bit, name) in ["autoStart", "autoEnd"].iter().enumerate() {
                if how >> bit & 1 == 0 {
                    let _ = write!(self.group, " {name}=\"0\"");
                }
            }
            let period = usize::from(how >> 2 & 7);
            self.period = period;
            if period > 0 {
                let _ = write!(self.group, " groupBy=\"{}\"", PERIODS[period]);
            }
            match [reader.value()?, reader.value()?] {
                [Value::Number(start), Value::Number(end)] if period == 0 => {
                    let _ = write!(self.group, " startNum=\"{}\" endNum=\"{}\"", number(start), number(end));
                }
                [Value::Date(start), Value::Date(end)] if period > 0 => {
                    let _ = write!(self.group, " startDate=\"{}\" endDate=\"{}\"", iso(&start), iso(&end));
                }
                _ => return Err(Why::Damaged),
            }
            let step = reader.next()?;
            let step = match step.kind {
                0x00c9 => step.f64(0),
                0x00cc => step.u16(0).map(|step| f64::from(step as i16)),
                _ => None,
            };
            let step = need(step.filter(|step| step.is_finite() && *step > 0.0))?;
            if step != 1.0 {
                let _ = write!(self.group, " groupInterval=\"{}\"", number(step));
            }
            self.group.push_str("/>");
        } else {
            let map = reader.next_of(0x00d9)?.whole(0);
            check(map.len() == mapped * 2)?;
            reader.budget.spend(map.len() * 20)?;
            let _ = write!(self.group, "<discretePr count=\"{mapped}\">");
            for i in 0..mapped {
                let item = need(u16_at(&map, i * 2))?;
                check(usize::from(item) < count)?;
                let _ = write!(self.group, "<x v=\"{item}\"/>");
            }
            self.group.push_str("</discretePr>");
            self.map = Some(mapped);
        }
        let _ = write!(self.group, "<groupItems count=\"{count}\">{items}</groupItems>");
        reader.budget.spend(self.group.len() * 2)?;
        Ok(())
    }
}

/// The rows of the data. It gives how many there are, whatever the file says
fn records(reader: &mut Reader, fields: &mut [Field], out: &mut String) -> Read<usize> {
    let size: usize = fields.iter().filter_map(|field| field.index).sum();
    let mut count = 0;
    // without a column there would be no end
    while !fields.is_empty() && reader.maybe(EOF)?.is_none() {
        let before = out.len();
        let indexes = if size > 0 { reader.next_of(0x00c8)?.whole(0) } else { Vec::new() };
        check(indexes.len() == size)?;
        let mut indexes = Bytes(&indexes);
        out.push_str("<r>");
        for field in fields.iter_mut() {
            match field.index {
                Some(size) => {
                    let index = if size == 2 { indexes.u16() } else { indexes.u8().map(u16::from) };
                    let index = need(index.filter(|index| usize::from(*index) < field.count))?;
                    let _ = write!(out, "<x v=\"{index}\"/>");
                }
                None => {
                    let value = reader.value()?;
                    field.kinds.add(&value);
                    value.put(out);
                }
            }
        }
        out.push_str("</r>");
        count += 1;
        reader.budget.spend((out.len() - before) * 2)?;
    }
    Ok(count)
}

const EOF: u16 = 0x000a;
const NONE: u16 = 0xffff;
const NO_FIELD: i32 = -1;

/// The items of the data that formulas are about: a field, and its item
#[derive(Default)]
struct Items {
    /// those that a formula makes
    made: HashSet<(usize, usize)>,
    /// those that a formula uses, with their names when they are known
    used: HashMap<(usize, usize), Option<String>>,
}

impl Items {
    fn see(&mut self, place: (usize, usize), value: &Value) {
        if let Some(name) = self.used.get_mut(&place) {
            *name = value.name();
        }
    }
}

/// What a formula is about
#[derive(Clone, Copy)]
enum Name {
    /// it is gone
    Nothing,
    Field(usize),
    Item(usize, usize),
    /// by where the item is among those that the table shows: from the first one, or from the one with the formula
    Place(usize, i32, bool),
}

struct Formula {
    tokens: Vec<u8>,
    names: Vec<Name>,
}

const IS_PLACE: u16 = 1 << 3;
const IS_RELATIVE: u16 = 1 << 4;

impl Formula {
    fn read(reader: &mut Reader) -> Read<Formula> {
        let data = reader.next_of(0x00f9)?.whole(0);
        let mut bytes = Bytes(&data);
        let (size, count) = (need(bytes.u16())?, need(bytes.u16())?);
        let tokens = need(bytes.take(usize::from(size)))?.to_vec();
        let mut names = Vec::new();
        for _ in 0..count {
            let r = reader.next_of(0x00f6)?;
            let (is_gone, field, pairs) = (need(r.u16(0))? >> 1 & 1 != 0, need(r.u16(2))?, need(r.u16(6))?);
            check(pairs <= 1)?;
            names.push(if pairs == 1 {
                let r = reader.next_of(0x00f8)?;
                let (field, item, flags) = (need(r.u16(0))?.into(), need(r.u16(2))?, need(r.u16(6))?);
                match flags & (IS_PLACE | IS_RELATIVE) {
                    _ if is_gone => Name::Nothing,
                    IS_PLACE => Name::Place(field, i32::from(item as i16), false),
                    0 | IS_RELATIVE => Name::Item(field, item.into()),
                    _ => Name::Place(field, i32::from(item as i16), true),
                }
            } else if field == NONE {
                Name::Nothing
            } else {
                Name::Field(field.into())
            });
        }
        Ok(Formula { tokens, names })
    }

    fn text(&self, context: &Context, fields: &[String], items: &Items) -> Option<String> {
        let push = formula::push_pivot_name;
        let write = |at: usize, out: &mut String| {
            let (field, item) = match *self.names.get(at)? {
                Name::Nothing => (None, None),
                Name::Field(field) => (fields.get(field), None),
                // with the field, because two of them may have items with the same name
                Name::Item(field, item) => (Some(fields.get(field)?), Some(items.used.get(&(field, item))?.as_ref()?)),
                Name::Place(field, place, is_relative) => {
                    push(fields.get(field)?, out);
                    let _ = match place {
                        _ if is_relative => write!(out, "[{place:+}]"),
                        0.. => write!(out, "[{}]", place + 1),
                        _ => return None,
                    };
                    return Some(());
                }
            };
            match field {
                Some(field) => push(field, out),
                None => out.push_str("#NAME?"),
            }
            if let Some(item) = item {
                out.push('[');
                push(item, out);
                out.push(']');
            }
            Some(())
        };
        formula::decode_pivot(context, &self.tokens, &write).ok()
    }
}

/// A formula that makes an item, or a part of what an item has
struct ItemFormula {
    formula: Formula,
    /// -1 if it does not say one
    field: i32,
    rule: Rule,
    /// the items that it may be about
    places: Vec<(usize, usize)>,
}

impl ItemFormula {
    fn read(reader: &mut Reader, columns: usize, total: usize, items: &mut Items) -> Read<ItemFormula> {
        reader.budget.spend(PART_SIZE)?;
        let formula = Formula::read(reader)?;
        reader.budget.spend(formula.names.len() * PART_SIZE)?;
        for name in &formula.names {
            match *name {
                Name::Field(_) => return Err(Why::Damaged),
                Name::Item(field, item) => {
                    items.used.insert((field, item), None);
                }
                _ => {}
            }
        }
        // the same records as those of a look, about the items of the data
        let mut part = Format::default();
        let mut places: Vec<(i32, usize)> = Vec::new();
        let mut last = NO_FIELD;
        let field = loop {
            let r = reader.next()?;
            match r.kind {
                0x0103 => break i32::from(need(r.u16(2))? as i16),
                0x00f0 => check(need(r.u16(2))? as u32 & IS_OF_DATA != 0)?,
                0x00f2 => last = field_of_filter(need(r.u32(0))?),
                0x00f5 => {
                    let data = r.whole(0);
                    reader.budget.spend(data.len() * 16)?;
                    places.extend(data.chunks_exact(2).map(|item| (last, u16::from_le_bytes([item[0], item[1]]).into())));
                }
                _ => return Err(Why::Damaged),
            }
            need(part.add(&r, &[], usize::MAX))?;
        };
        check(field >= NO_FIELD && field < total as i32)?;
        let mut places: Vec<(usize, usize)> = places
            .into_iter()
            .filter(|(at, _)| field == NO_FIELD || *at == field)
            .filter_map(|(at, item)| Some((usize::try_from(at).ok()?, item)))
            .collect();
        places.retain(|(at, _)| *at < columns);
        // with more of them, another formula says which one it is
        if places.len() == 1 {
            items.made.insert(places[0]);
        }
        Ok(ItemFormula { formula, field, rule: part.rule, places })
    }

    fn text(&self, context: &Context, fields: &[String], items: &Items) -> Option<String> {
        self.formula.text(context, fields, items)
    }
}

/// ten bits with a sign, in a SxFilt
fn field_of_filter(what: u32) -> i32 {
    i32::from(((what >> 16 & 0x3ff) << 6) as u16 as i16 >> 6)
}

/// The pivot tables of a sheet
#[derive(Default)]
pub struct Views {
    pub json: String,
    pub lost: usize,
    /// what they have and does not go to the workbook
    pub parts: usize,
    open: Option<View>,
}

#[derive(Default)]
struct View {
    /// `"key":value` for what is in one place
    json: String,
    is_bad: bool,
    name: String,
    /// fields, rows, columns, pages, values
    counts: [usize; 5],
    /// how many lines there are, in rows and in columns
    lines: [usize; 2],
    fields: Vec<Shown>,
    /// how many items of the last field are still to come
    items_left: usize,
    places: usize,
    /// the fields that are in the rows, in the columns, in the pages and with values
    axes: [Vec<i16>; 4],
    pages: String,
    values: String,
    sides: usize,
    has_end: bool,
    /// the records after it are of this pivot table
    is_more: bool,
    /// more about a source that is a database
    query: Query,
    formats: String,
    /// the last one, if the records are of one
    format: Option<Format>,
    more: More,
    parts: usize,
}

/// The look that a user gave to a part of a pivot table
#[derive(Default)]
struct Format {
    /// 0 if it takes the looks away
    how: u16,
    rule: Rule,
    look: String,
    is_bad: bool,
}

impl Format {
    fn json(self) -> Option<String> {
        let rule = self.rule.json().filter(|_| !self.is_bad)?;
        Some(format!("[{},{rule},\"{}\"]", self.how, self.look))
    }

    fn add(&mut self, r: &Record, fields: &[Shown], values: usize) -> Option<()> {
        let mut bytes = Bytes(r.data);
        match r.kind {
            0x00f0 => {
                let (at, field, flags) = (bytes.u8()?, bytes.u8()?, bytes.u16()?);
                bytes.take(2)?;
                let count = bytes.u16()?;
                // the last two numbers are of no field and of the names of the values
                let field = if field >= 0xfe { i32::from(field as i8) } else { i32::from(field) };
                let at = if at == 0xff { -1 } else { i32::from(at) };
                let part = if flags >> 8 & 1 != 0 { Some(bytes.take(4)?) } else { None };
                self.rule.start(at, field, u32::from(flags), usize::from(count), part, fields)
            }
            0x00f2 => {
                let (what, totals, count) = (bytes.u32()?, bytes.u16()?, usize::from(bytes.u16()?));
                let field = field_of_filter(what);
                self.rule.filter(field, what >> 26 & 1 != 0, totals, count, fields, values)
            }
            0x00f5 => self.rule.items(&r.whole(0)),
            0x00f4 if self.look.is_empty() => {
                hex(&r.whole(0), &mut self.look);
                Some(())
            }
            _ => None,
        }
    }
}

/// A part of a pivot table
#[derive(Default)]
struct Rule {
    /// `position,field,flags,[top,bottom,left,right]`, where the last one is only of a part of the area
    area: String,
    is_of_data: bool,
    filters_left: usize,
    /// `[field,selected,subtotals,[item...]]`
    filters: String,
    /// what the items of the last filter must be less than, and how many of them come
    items: Option<(usize, usize)>,
}

const IS_OF_DATA: u32 = 1 << 14;

impl Rule {
    /// `[area],[filters]`
    fn json(self) -> Option<String> {
        let is_good = !self.area.is_empty() && self.filters_left == 0 && self.items.is_none();
        is_good.then(|| format!("[{}],[{}]", self.area, self.filters))
    }

    /// `field` is -2 for the names of the values, and -1 for none
    fn start(&mut self, at: i32, field: i32, flags: u32, filters: usize, part: Option<&[u8]>, fields: &[Shown]) -> Option<()> {
        self.is_of_data = flags & IS_OF_DATA != 0;
        let is_there = field == -1 || field == -2 || self.is_of_data || usize::try_from(field).is_ok_and(|field| field < fields.len());
        if !self.area.is_empty() || !is_there {
            return None;
        }
        self.filters_left = filters;
        self.area = format!("{at},{field},{flags}");
        if let Some(part) = part {
            let [top, bottom, left, right] = part.try_into().ok()?;
            if top > bottom || left > right {
                return None;
            }
            let _ = write!(self.area, ",[{top},{bottom},{left},{right}]");
        }
        Some(())
    }

    fn filter(&mut self, field: i32, is_selected: bool, totals: u16, count: usize, fields: &[Shown], values: usize) -> Option<()> {
        self.filters_left = self.filters_left.checked_sub(1).filter(|_| self.items.is_none())?;
        let limit = match field {
            -2 => values,
            // JavaScript knows the items of the data
            _ if self.is_of_data => usize::MAX,
            _ => fields.get(usize::try_from(field).ok()?)?.count,
        };
        join(&mut self.filters, &format!("[{field},{},{totals},[", u8::from(is_selected)));
        if count > 0 {
            self.items = Some((limit, count));
        } else {
            self.filters.push_str("]]");
        }
        Some(())
    }

    /// MS-XLS 2.4.273.99
    fn of_2007(bytes: &mut Bytes, fields: &[Shown]) -> Option<Rule> {
        bytes.take(6)?;
        let (flags, more, part) = (bytes.u32()?, bytes.u16()?, bytes.take(4)?);
        let (count, at, field) = (bytes.u32()?, bytes.u32()? as i32, bytes.u32()? as i32);
        // without the bits that say something else in the old records. The bit 17 is ours
        let flags = flags & 0x1_1ff0 | u32::from(more & 2) << 16;
        let part = Some(part).filter(|_| flags >> 8 & 1 != 0);
        let mut rule = Rule::default();
        rule.start(at.max(-1), field, flags, count as usize, part, fields)?;
        Some(rule)
    }

    /// MS-XLS 2.4.273.77
    fn filter_of_2007(&mut self, bytes: &mut Bytes, fields: &[Shown], values: usize) -> Option<()> {
        bytes.take(6)?;
        let (axis, totals, _) = (bytes.u16()?, bytes.u16()?, bytes.u32()?);
        let (field, count) = (bytes.u32()? as i32, bytes.u32()? as usize);
        self.filter(field, axis >> 4 & 1 != 0, totals, count, fields, values)
    }

    fn items(&mut self, data: &[u8]) -> Option<()> {
        let (limit, count) = self.items.take()?;
        if data.len() != count * 2 {
            return None;
        }
        for (i, item) in data.chunks_exact(2).map(|b| u16::from_le_bytes([b[0], b[1]])).enumerate() {
            if item != NOTHING as u16 && usize::from(item) >= limit {
                return None;
            }
            let _ = write!(self.filters, "{}{item}", if i > 0 { "," } else { "" });
        }
        self.filters.push_str("]]");
        Some(())
    }
}

/// What Excel 2007 says more. An older program that writes the file again keeps the records, but they may
/// be wrong then
#[derive(Default)]
struct More {
    /// the version of the program that wrote the pivot table last
    version: u8,
    /// whether the records are not for that version: those of the table, and those of a field in it
    is_old: [bool; 2],
    /// `"key":value`
    json: String,
    /// the text that may go on in the next record, with its key
    text: Option<(u16, String)>,
    text_left: usize,
    /// `["name",hides the list,flags,items to show,[[area],[filters]]]`
    fields: String,
    field: Option<Field12>,
    is_in_sort: bool,
    rule: Option<(Rule, bool)>,
    filters: String,
    filter: Option<Filter>,
    parts: usize,
}

#[derive(Default)]
struct Field12 {
    name: String,
    is_without_list: bool,
    flags: Option<u32>,
    count: Option<u32>,
    sort: Option<String>,
}

/// A filter of a field by its texts, its dates or its values
#[derive(Default)]
struct Filter {
    id: u32,
    /// `field,property,type,value`
    what: Option<String>,
    /// `kind,count,[...]`
    how: Option<String>,
    /// its name, what it is about, its two texts, and those of its conditions
    texts: [String; 6],
}

/// the classes of the records
const OF_TABLE: u8 = 0;
const OF_FIELD: u8 = 1;
const OF_RULE: u8 = 0x0c;
const OF_RULE_FILTER: u8 = 0x0d;
const OF_SORT: u8 = 0x12;
const OF_FIELD_12: u8 = 0x17;
const OF_LOOK: u8 = 0x1b;
const OF_FILTER: u8 = 0x1d;

const FIRST: u8 = 0;
const VERSION: u8 = 1;
const LAST: u8 = 0xff;

impl More {
    /// MS-XLS 2.4.273
    fn add(&mut self, r: &Record, fields: &[Shown], values: usize) {
        if self.read(r, fields, values).is_none() {
            self.parts += 1;
        }
    }

    fn read(&mut self, r: &Record, fields: &[Shown], values: usize) -> Option<()> {
        let mut bytes = Bytes(r.data.get(4..)?);
        let (class, kind) = (bytes.u8()?, bytes.u8()?);
        if kind == VERSION && (class == OF_TABLE || class == OF_FIELD_12) {
            let version = bytes.u16()?;
            self.is_old[usize::from(class != OF_TABLE)] = version != 0xff && version >= u16::from(self.version);
            return Some(());
        }
        if class == OF_FIELD_12 && (kind == FIRST || kind == LAST) {
            self.is_old[1] = false;
        } else if self.is_old[1] {
            return Some(());
        }
        if self.is_old[0] {
            return Some(());
        }
        match (class, kind) {
            (OF_TABLE, 0x19) => join(&mut self.json, &format!("\"options\":{}", bytes.u32()?)),
            (OF_TABLE, 0x1e) => {
                bytes.take(6)?;
                let flags = bytes.u16()?;
                let name = sized(&mut bytes)?;
                join(&mut self.json, &format!("\"style\":[{flags},{}]", quoted(&name)));
            }
            (OF_TABLE, 0x21 | 0x22) => {
                let text = self.text(class, kind, &mut bytes)?;
                if let Some(text) = text {
                    join(&mut self.json, &format!("\"{}\":{}", if kind == 0x21 { "rowName" } else { "colName" }, quoted(&text)));
                }
            }
            (OF_FIELD | OF_FIELD_12, FIRST) => {
                let text = self.text(class, kind, &mut bytes)?;
                if let Some(name) = text {
                    self.end_field();
                    self.field = Some(Field12 { name, ..Field12::default() });
                }
            }
            (OF_FIELD, 0x02) => self.field.as_mut()?.is_without_list = bytes.u32()? & 1 != 0,
            (OF_FIELD_12, 0x19) => self.field.as_mut()?.flags = Some(bytes.u32()?),
            (OF_FIELD_12, 0x37) => self.field.as_mut()?.count = Some(bytes.u32()?),
            (OF_FIELD | OF_FIELD_12, LAST) => self.end_field(),
            (OF_SORT, FIRST) => self.is_in_sort = true,
            (OF_SORT, LAST) => {
                self.is_in_sort = false;
                let (rule, is_bad) = self.rule.take()?;
                self.field.as_mut()?.sort = Some(rule.json().filter(|_| !is_bad)?);
            }
            // those of a look are counted with it
            (OF_RULE | OF_RULE_FILTER, _) if !self.is_in_sort => {}
            // what is damaged is counted at the end of the sort
            (OF_RULE, 0x13) => {
                let rule = Rule::of_2007(&mut bytes, fields);
                self.rule = Some((rule.unwrap_or_default(), false));
            }
            (OF_RULE_FILTER, 0x14) => {
                let (rule, is_bad) = self.rule.as_mut()?;
                *is_bad |= rule.filter_of_2007(&mut bytes, fields, values).is_none();
            }
            (OF_RULE_FILTER, 0x15) => {
                let (rule, is_bad) = self.rule.as_mut()?;
                *is_bad |= rule.items(&r.whole(12)).is_none();
            }
            (OF_LOOK, 0x35) => self.parts += 1,
            (OF_FILTER, FIRST) => {
                let before = self.filter.replace(Filter { id: bytes.u32()?, ..Filter::default() });
                self.parts += usize::from(before.is_some());
            }
            (OF_FILTER, 0x38) => self.filter.as_mut()?.what = filter_what(&mut bytes, fields, values),
            (OF_FILTER, 0x2f | 0x39 | 0x3a | 0x3b | 0x3d | 0x3e) => {
                let text = self.text(class, kind, &mut bytes)?;
                let at = [0x2f, 0x39, 0x3a, 0x3b, 0x3d, 0x3e].iter().position(|known| *known == kind)?;
                if let Some(text) = text {
                    self.filter.as_mut()?.texts[at] = text;
                }
            }
            (OF_FILTER, 0x3c) => self.filter.as_mut()?.how = filter_how(&mut bytes),
            (OF_FILTER, LAST) => {
                let Filter { id, what, how, texts } = self.filter.take()?;
                let (what, how) = (what?, how?);
                let texts = texts.iter().map(|text| quoted(text)).collect::<Vec<_>>().join(",");
                join(&mut self.filters, &format!("[{id},{what},{how},{texts}]"));
            }
            // where something starts or ends
            (_, FIRST | LAST) => {}
            // only for a cube: a name and a hierarchy
            (OF_FIELD_12, 0x11 | 0x1c) => {}
            _ => return None,
        }
        Some(())
    }

    /// A text that may be in more than one record. It is there when all of it is
    fn text(&mut self, class: u8, kind: u8, bytes: &mut Bytes) -> Option<Option<String>> {
        let key = u16::from(class) << 8 | u16::from(kind);
        let total = bytes.u32()? as usize;
        bytes.take(2)?;
        let part = if bytes.0.is_empty() { String::new() } else { bytes.text()? };
        let (left, mut text) = match self.text.take() {
            // only the first one says how long it is
            Some((known, text)) if known == key && total == 0 => (self.text_left, text),
            _ => (total, String::new()),
        };
        let left = left.saturating_sub(part.encode_utf16().count());
        text.push_str(&part);
        if left > 0 && !part.is_empty() {
            self.text_left = left;
            self.text = Some((key, text));
            return Some(None);
        }
        Some(Some(text))
    }

    fn end_field(&mut self) {
        let Some(field) = self.field.take() else { return };
        let or_null = |value: Option<String>| value.unwrap_or("null".to_string());
        let text = format!(
            "[{},{},{},{},{}]",
            quoted(&field.name),
            u8::from(field.is_without_list),
            or_null(field.flags.map(|flags| flags.to_string())),
            or_null(field.count.map(|count| count.to_string())),
            or_null(field.sort.map(|sort| format!("[{sort}]"))),
        );
        join(&mut self.fields, &text);
    }

    fn finish(mut self) -> (String, usize) {
        self.end_field();
        self.parts += usize::from(self.filter.is_some()) + usize::from(self.rule.is_some());
        join(&mut self.json, &format!("\"fields\":[{}],\"filters\":[{}]", self.fields, self.filters));
        (format!("{{{}}}", self.json), self.parts)
    }
}

/// `field,property,type,value` of a filter
fn filter_what(bytes: &mut Bytes, fields: &[Shown], values: usize) -> Option<String> {
    bytes.take(6)?;
    let (field, property, kind) = (bytes.u32()? as i32, bytes.u32()? as i32, bytes.u32()?);
    bytes.take(4)?;
    let value = bytes.u32()? as i32;
    let is_there = |at: i32, count: usize| usize::try_from(at).is_ok_and(|at| at < count);
    // a filter that is not by a value says the first one, even if there is none
    let is_good = is_there(field, fields.len())
        && (property == -1 || is_there(property, fields.len()))
        && (value == -1 || is_there(value, values.max(1)));
    is_good.then(|| format!("{field},{property},{kind},{value}"))
}

/// How a filter of a field works: `kind,count,[...]`, with `kind,is top,number` for the first values, and
/// `is or,[type,operator,number]...` for conditions
fn filter_how(bytes: &mut Bytes) -> Option<String> {
    bytes.take(6)?;
    let (kind, count) = (bytes.u32()?, bytes.u32()?);
    if kind == 3 {
        let (by, flags, number) = (bytes.u32()?, bytes.u16()?, bytes.f64()?);
        let number = Some(number).filter(|number| number.is_finite())?;
        return Some(format!("{kind},{count},[{by},{},{number}]", flags & 1));
    }
    let mut conditions = String::new();
    for _ in 0..2 {
        let (type_, operator, number) = (bytes.u8()?, bytes.u8()?, bytes.f64()?);
        let number = if type_ == 4 { Some(number).filter(|number| number.is_finite())? } else { 0.0 };
        let _ = write!(conditions, ",[{type_},{operator},{number}]");
    }
    let is_or = bytes.u32()? == 2;
    Some(format!("{kind},{count},[{}{conditions}]", u8::from(is_or)))
}

/// A text of two bytes for each character, after how many they are
fn sized(bytes: &mut Bytes) -> Option<String> {
    let length = usize::from(bytes.u16()?) * 2;
    let mut text = String::new();
    crate::xls_text::utf16(bytes.take(length)?, &mut text);
    Some(text)
}

/// A field, as a pivot table shows it
#[derive(Default)]
struct Shown {
    /// `axis,totals,"name"`
    json: String,
    axis: u16,
    items: String,
    count: usize,
    /// one more than the highest item of the data that it has
    end: usize,
    more: Option<String>,
}

const ITEM_KINDS: [&str; 13] = [
    "data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP",
];
/// the same, in another order
const LINE_KINDS: [&str; 15] = [
    "data", "default", "sum", "countA", "count", "avg", "max", "min", "product", "stdDev", "stdDevP", "var", "varP",
    "grand", "blank",
];

/// The records of a pivot table
pub fn is_part(kind: u16) -> bool {
    matches!(
        kind,
        0x00b1 | 0x00b2 | 0x00b4..=0x00b6 | 0x00c5 | 0x00f0..=0x00f2 | 0x00f4 | 0x00f5 | 0x00f7 | 0x00fb | 0x0100
            | 0x0802..=0x0805 | 0x080a | 0x080c..=0x0810 | 0x0864
    )
}

impl Views {
    pub fn is_open(&self) -> bool {
        self.open.is_some()
    }

    /// SxView
    pub fn start(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        self.finish(budget)?;
        budget.spend(PIVOT_SIZE)?;
        let mut view = View::default();
        view.is_bad = view.start(r).is_none();
        self.open = Some(view);
        Ok(())
    }

    /// False if the record is not of the last pivot table
    pub fn go_on(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<bool> {
        let Some(view) = &mut self.open else {
            return Ok(false);
        };
        // the same records are for a query, which says it
        if r.kind == 0x0802 && r.u16(4) != Some(1) {
            self.finish(budget)?;
            return Ok(false);
        }
        budget.spend(PART_SIZE / 2 + r.data.len() * 16)?;
        if matches!(r.kind, 0x0803..=0x0805 | 0x080a) {
            view.query.add(context, r);
        } else if !view.is_bad && view.add(r).is_none() {
            view.is_bad = true;
        }
        Ok(true)
    }

    /// No more records come for the last one
    pub fn finish(&mut self, budget: &mut Budget) -> Result<()> {
        let Some(mut view) = self.open.take() else {
            return Ok(());
        };
        view.end_format();
        let formats = std::mem::take(&mut view.formats);
        view.key("formats", &format!("[{formats}]"));
        let (more, more_parts) = std::mem::take(&mut view.more).finish();
        view.key("new", &more);
        view.parts += more_parts;
        let query = std::mem::take(&mut view.query);
        let parts = view.parts + query.lost();
        view.key("query", &query.finish());
        match view.finish() {
            Some(text) => {
                budget.spend(text.len())?;
                self.parts += parts;
                join(&mut self.json, &text);
            }
            None => self.lost += 1,
        }
        Ok(())
    }
}

impl View {
    fn key(&mut self, name: &str, value: &str) {
        join(&mut self.json, &format!("\"{name}\":{value}"));
    }

    fn start(&mut self, r: &Record) -> Option<()> {
        let word = |at: usize| r.u16(at * 2);
        let [top, bottom, left, right] = [word(0)?, word(1)?, word(2)?, word(3)?];
        if top > bottom || left > right || right > 255 {
            return None;
        }
        self.key("ref", &format!("[{top},{left},{bottom},{right}]"));
        self.counts = [word(11)?, word(12)?, word(13)?, word(14)?, word(15)?].map(usize::from);
        // without any field it says 1
        let mut start = [word(4)?.wrapping_sub(top), word(5)?.wrapping_sub(top), word(6)?.wrapping_sub(left)];
        if self.counts[1..] == [0; 4] {
            start = [1, 1, 0];
        }
        if start.iter().any(|start| *start > i16::MAX as u16) {
            return None;
        }
        self.key("start", &format!("[{},{},{}]", start[0], start[1], start[2]));
        self.key("cache", &word(7)?.to_string());
        self.key("where", &format!("[{},{}]", word(9)?, word(10)? as i16));
        self.lines = [word(16)?, word(17)?].map(usize::from);
        self.key("flags", &word(18)?.to_string());
        self.key("format", &word(19)?.to_string());
        let (name, data) = (word(20)?, word(21)?);
        let mut bytes = Bytes(r.data.get(44..)?);
        self.name = characters(&mut bytes, name)??;
        self.key("name", &quoted(&self.name.clone()));
        let data = characters(&mut bytes, data)??;
        self.key("data", &quoted(&data));
        (!self.name.is_empty()).then_some(())
    }

    /// None if it is damaged
    fn add(&mut self, r: &Record) -> Option<()> {
        let mut bytes = Bytes(r.data);
        match r.kind {
            0x00b1 => {
                if self.items_left > 0 || self.fields.len() >= self.counts[0] {
                    return None;
                }
                let (axis, _, totals) = (bytes.u16()?, bytes.u16()?, bytes.u16()?);
                self.items_left = usize::from(bytes.u16()?);
                let count = bytes.u16()?;
                let name = characters(&mut bytes, count)?;
                self.fields.push(Shown {
                    json: format!("{axis},{totals},{}", or_null(&name)),
                    axis,
                    ..Shown::default()
                });
            }
            0x00b2 => {
                self.items_left = self.items_left.checked_sub(1)?;
                self.fields.last_mut()?.item(&mut bytes)?;
            }
            0x0100 => {
                let field = self.fields.last_mut().filter(|field| field.more.is_none())?;
                field.more = Some(field_more(&mut bytes)?);
            }
            0x00b4 => {
                // those of the rows come first, if there are any
                let side = if self.places == 0 && self.counts[1] > 0 { 0 } else { 1 };
                if self.places > side || !self.axes[side].is_empty() {
                    return None;
                }
                self.places = side + 1;
                let data = r.whole(0);
                if data.len() != self.counts[side + 1] * 2 {
                    return None;
                }
                self.axes[side] = data.chunks_exact(2).map(|b| i16::from_le_bytes([b[0], b[1]])).collect();
            }
            0x00b6 => {
                for _ in 0..self.counts[3] {
                    let (field, item, _) = (bytes.u16()? as i16, bytes.u16()?, bytes.u16()?);
                    self.axes[2].push(field);
                    join(&mut self.pages, &format!("[{field},{item}]"));
                }
            }
            0x00c5 => {
                let words = [bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?];
                let [field, total, shows, base, item, format] = words;
                let count = bytes.u16()?;
                let name = characters(&mut bytes, count)?;
                self.axes[3].push(field as i16);
                let text = format!("[{field},{total},{shows},{},{item},{format},{}]", base as i16, or_null(&name));
                join(&mut self.values, &text);
            }
            0x00b5 => {
                let side = self.sides;
                self.sides += 1;
                let text = self.lines_of(side, &r.whole(0))?;
                self.key(["rowItems", "colItems"][side], &quoted(&text));
            }
            0x00f1 => {
                self.has_end = true;
                let words = [0, 2, 4, 6, 8, 10, 12, 14, 16, 18, 20, 22].map(|at| r.u16(at));
                let text: Option<Vec<String>> = words.iter().map(|word| word.map(|word| word.to_string())).collect();
                let mut text = text?.join(",");
                bytes.take(24)?;
                for at in [1, 2, 3, 9, 10, 11] {
                    text = format!("{text},{}", or_null(&characters(&mut bytes, words[at]?)?));
                }
                self.key("more", &format!("[{text}]"));
            }
            0x0802 => {
                let name = Bytes(r.data.get(16..)?).text();
                self.is_more = name.as_deref() == Some(&self.name);
                if self.is_more {
                    let text = format!("[{},{},{},{}]", r.u16(6)?, r.u32(8)?, r.u8(12)?, r.u8(13)?);
                    self.more.version = r.u8(12)?;
                    self.key("tag", &text);
                }
            }
            0x0810 if self.is_more => {
                let grand = Bytes(r.data.get(14..)?).text().unwrap_or_default();
                self.key("print", &format!("[{},{},{}]", r.u32(8)?, r.u16(12)?, quoted(&grand)));
                // once is enough
                self.is_more = false;
            }
            // of a cube
            0x080c..=0x080f => return None,
            0x0864 if r.data.get(4..6) == Some(&[0, 2]) => {
                self.key("how", &format!("[{},{}]", r.u8(6)?, r.u16(7)?));
            }
            // which cells somebody selected has a rule too
            0x00f7 => self.end_format(),
            0x0864 => self.more.add(r, &self.fields, self.counts[4]),
            0x00fb => {
                self.end_format();
                self.format = Some(Format { how: bytes.u16()? & 15, ..Format::default() });
            }
            0x00f0 | 0x00f2 | 0x00f4 | 0x00f5 => {
                if let Some(format) = &mut self.format {
                    format.is_bad |= format.add(r, &self.fields, self.counts[4]).is_none();
                }
            }
            _ => {}
        }
        Some(())
    }

    /// A look that is damaged is worth less than the pivot table
    fn end_format(&mut self) {
        let Some(format) = self.format.take() else { return };
        match format.json() {
            Some(text) => join(&mut self.formats, &text),
            None => self.parts += 1,
        }
    }

    /// The lines of the rows or of the columns, as XML
    fn lines_of(&self, side: usize, data: &[u8]) -> Option<String> {
        let axis = self.axes.get(side).filter(|_| side < 2)?;
        let mut limits = Vec::new();
        for at in axis {
            limits.push(match *at {
                VALUES => self.counts[4],
                at => self.fields.get(usize::try_from(at).ok()?)?.count,
            });
        }
        let mut bytes = Bytes(data);
        let mut out = String::new();
        for _ in 0..self.lines[side] {
            let (same, kind, count, flags) = (bytes.u16()?, bytes.u16()? & 0x7fff, bytes.u16()?, bytes.u16()?);
            let items = bytes.take(axis.len() * 2)?;
            let (same, count) = (usize::from(same), usize::from(count));
            let kind = LINE_KINDS.get(usize::from(kind))?;
            if same > count || count > axis.len().max(1) {
                return None;
            }
            out.push_str("<i");
            if *kind != "data" {
                let _ = write!(out, " t=\"{kind}\"");
            }
            if same > 0 {
                let _ = write!(out, " r=\"{same}\"");
            }
            let value = usize::from(flags >> 1 & 255);
            if value > 0 {
                if value >= self.counts[4] {
                    return None;
                }
                let _ = write!(out, " i=\"{value}\"");
            }
            // the items of these are not known
            let is_known = !matches!(*kind, "grand" | "blank");
            let start = out.len();
            for at in same..count {
                let item = u16_at(items, at * 2).filter(|_| is_known).unwrap_or(0) as i16;
                match item {
                    0 => out.push_str("<x/>"),
                    NOTHING => out.push_str("<x v=\"1048832\"/>"),
                    item if usize::try_from(item).ok()? < *limits.get(at)? => {
                        let _ = write!(out, "<x v=\"{item}\"/>");
                    }
                    _ => return None,
                }
            }
            if out.len() == start {
                out.push_str("/>");
            } else {
                out.insert(start, '>');
                out.push_str("</i>");
            }
        }
        bytes.0.is_empty().then_some(out)
    }

    fn finish(mut self) -> Option<String> {
        let found = [0, 1, 2, 3].map(|at| self.axes[at].len());
        let has_lines = self.lines == [0, 0] || self.sides == 2;
        let is_all = self.fields.len() == self.counts[0] && self.items_left == 0 && found == self.counts[1..];
        if self.is_bad || !self.has_end || !is_all || !has_lines {
            return None;
        }
        // each field says where it is, and it is there once, but for its values
        let mut seen = vec![0u16; self.fields.len()];
        let mut has_values = false;
        for (at, axis) in self.axes.iter().enumerate() {
            for field in axis {
                if *field == VALUES && at < 2 && !has_values {
                    has_values = true;
                    continue;
                }
                let seen = seen.get_mut(usize::try_from(*field).ok()?)?;
                if at < 3 && *seen & 7 != 0 {
                    return None;
                }
                *seen |= 1 << at;
            }
        }
        if self.fields.iter().zip(&seen).any(|(field, seen)| field.axis & 15 != *seen) {
            return None;
        }
        let mut fields = String::new();
        for field in &self.fields {
            join(
                &mut fields,
                &format!(
                    "[{},{},{},{},{}]",
                    field.json,
                    quoted(&field.items),
                    field.count,
                    field.end,
                    field.more.as_deref().unwrap_or("null")
                ),
            );
        }
        let axis = |axis: &[i16]| axis.iter().map(i16::to_string).collect::<Vec<_>>().join(",");
        let (rows, cols) = (axis(&self.axes[0]), axis(&self.axes[1]));
        self.key("fields", &format!("[{fields}]"));
        self.key("rows", &format!("[{rows}]"));
        self.key("cols", &format!("[{cols}]"));
        let (pages, values) = (std::mem::take(&mut self.pages), std::mem::take(&mut self.values));
        self.key("pages", &format!("[{pages}]"));
        self.key("values", &format!("[{values}]"));
        self.key("lines", &format!("[{},{}]", self.lines[0], self.lines[1]));
        Some(format!("{{{}}}", self.json))
    }
}

/// `flags,sort by,show by,format,"name of the totals"`
fn field_more(bytes: &mut Bytes) -> Option<String> {
    let (flags, sort, show, format) = (bytes.u32()?, bytes.u16()? as i16, bytes.u16()? as i16, bytes.u16()?);
    let count = bytes.u16().unwrap_or(0xffff);
    let mut name = None;
    if count != 0xffff {
        bytes.take(8)?;
        name = characters(bytes, count)?;
    }
    Some(format!("{flags},{sort},{show},{format},{}", or_null(&name)))
}

impl Shown {
    fn item(&mut self, bytes: &mut Bytes) -> Option<()> {
        let (kind, flags, item, count) = (bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?);
        let name = characters(bytes, count)?;
        let kind = ITEM_KINDS.get(usize::from(kind))?;
        let out = &mut self.items;
        out.push_str("<item");
        if let Some(name) = name.filter(|name| !name.is_empty()) {
            out.push_str(" n=\"");
            escape(&name, out);
            out.push('"');
        }
        let is_data = *kind == "data";
        if !is_data {
            let _ = write!(out, " t=\"{kind}\"");
        }
        for (bit, text) in [(0, " h=\"1\""), (1, " sd=\"0\""), (3, " f=\"1\""), (4, " m=\"1\"")] {
            if flags >> bit & 1 != 0 {
                out.push_str(text);
            }
        }
        if is_data {
            if item > i16::MAX as u16 {
                return None;
            }
            let _ = write!(out, " x=\"{item}\"");
            self.end = self.end.max(usize::from(item) + 1);
        }
        out.push_str("/>");
        self.count += 1;
        Some(())
    }
}
