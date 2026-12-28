//! The ranges of a sheet that come from a page, a text file or a database, and the connections of
//! the workbook. What the file has as JSON for lib/xls/queries.js. Nothing is opened or run.
//! MS-XLS 2.1.7.20.5 (QUERYTABLE) and 2.4.84 (DConn)
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_formula::{self as formula, Context};
use crate::xls_records::{Bytes, Record};
use crate::xls_text::quote;
use std::collections::VecDeque;
use std::fmt::Write;

/// About what a query, and each thing that it has, need in JavaScript
const QUERY_SIZE: usize = 4000;
const PART_SIZE: usize = 300;

const MAX_TEXT_COLUMNS: u32 = 256;

/// The texts of a query, in the order of the file
const TEXTS: usize = 5;
const SAVED: usize = 4;

/// A list with commas, but without the brackets around it
#[derive(Default)]
struct List(String);

impl List {
    fn add(&mut self, text: &str) {
        if !self.0.is_empty() {
            self.0.push(',');
        }
        self.0.push_str(text);
    }
}

fn quoted(text: &str) -> String {
    let mut out = String::new();
    quote(text, &mut out);
    out
}

fn quoted_all(texts: &[String]) -> String {
    let mut out = List::default();
    texts.iter().for_each(|text| out.add(&quoted(text)));
    out.0
}

#[derive(Default)]
pub struct Queries {
    /// one for each query, or null for one that is damaged
    json: List,
    pub lost: usize,
    /// what the queries have and does not go to the workbook
    pub parts: usize,
    open: Option<Query>,
}

#[derive(Default)]
pub struct Query {
    /// `"key":value` for what is in one place
    json: List,
    name: String,
    texts: [String; TEXTS],
    /// which of the texts come, and in how many records
    waits: VecDeque<(usize, u16)>,
    has_source: bool,
    params_left: u16,
    /// the name of a parameter comes in the record before it
    param_name: Option<String>,
    params: List,
    /// `[flags,"text"]`
    ole: Vec<(u16, String)>,
    /// the records with the text of the last of them
    ole_left: u16,
    has_tables: bool,
    /// more about the source is in the records of a class
    is_more: bool,
    /// where the source is: the page to change it, its data, and the file of the connection
    places: [String; 3],
    last_place: Option<usize>,
    /// how the last answer was, and its columns: `[flags,id,"name"]`
    refresh: Option<String>,
    fields: List,
    /// how long the start of a column is
    field_size: u16,
    is_bad: bool,
    parts: usize,
}

impl Queries {
    /// Qsi
    pub fn start(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<()> {
        self.finish(budget)?;
        budget.spend(QUERY_SIZE + r.data.len() * 3)?;
        let mut query = Query::default();
        let mut read = || {
            let (flags, format, formats) = (r.u16(0)?, r.u16(2)?, r.u16(4)?);
            let mut reader = r.reader(10);
            let count = usize::from(reader.u16()?);
            context.characters(&mut reader, count, &mut query.name).ok()?;
            Some(format!("\"flags\":{flags},\"format\":{format},\"formats\":{formats}"))
        };
        match read() {
            Some(text) => query.json.add(&text),
            None => query.is_bad = true,
        }
        self.open = Some(query);
        Ok(())
    }

    /// The records after it. Those of a pivot table look the same, and come after one of its own
    pub fn go_on(&mut self, context: &Context, r: &Record, budget: &mut Budget) -> Result<()> {
        if r.kind == 0x0802 && r.u16(4) == Some(1) {
            return self.finish(budget);
        }
        let Some(query) = &mut self.open else {
            return Ok(());
        };
        budget.spend(PART_SIZE + r.data.len() * 3)?;
        query.add(context, r);
        Ok(())
    }

    /// No more records come for the last query
    pub fn finish(&mut self, budget: &mut Budget) -> Result<()> {
        let Some(query) = self.open.take() else {
            return Ok(());
        };
        if query.is_bad || !query.has_source || !query.waits.is_empty() || query.name.is_empty() {
            self.lost += 1;
            self.json.add("null");
            return Ok(());
        }
        self.parts += query.parts + usize::from(query.params_left > 0);
        let text = query.finish();
        budget.spend(text.len())?;
        self.json.add(&text);
        Ok(())
    }

    pub fn json(&self) -> &str {
        &self.json.0
    }
}

impl Query {
    /// One that a pivot table has, without a place in a sheet
    pub fn of_pivot() -> Self {
        Query { is_more: true, ..Query::default() }
    }

    /// Where the data of a pivot table is, and how many parts of it are not read. None if it is damaged
    pub fn source_of(mut self, context: &Context, records: &[Record]) -> Option<(String, usize)> {
        records.iter().for_each(|r| self.add(context, r));
        let is_good = self.has_source && !self.is_bad && self.waits.is_empty();
        let parts = self.parts + usize::from(self.params_left > 0);
        is_good.then(|| (self.finish(), parts))
    }

    pub fn lost(&self) -> usize {
        self.parts
    }

    pub fn finish(self) -> String {
        let mut ole = List::default();
        self.ole
            .iter()
            .for_each(|(flags, text)| ole.add(&format!("[{},{}]", flags >> 1 & 1, quoted(text))));
        // a pivot table has only what comes after the start
        let mut out = List(self.json.0.trim_start_matches(',').to_string());
        out.add(&format!(
            "\"name\":{},\"texts\":[{}],\"params\":[{}],\"ole\":[{}],\"places\":[{}]",
            quoted(&self.name),
            quoted_all(&self.texts),
            self.params.0,
            ole.0,
            quoted_all(&self.places)
        ));
        if let Some(refresh) = self.refresh {
            out.add(&format!("\"refresh\":{refresh},\"fields\":[{}]", self.fields.0));
        }
        format!("{{{}}}", out.0)
    }

    /// The query is there if its source is, and the rest is worth less
    pub fn add(&mut self, context: &Context, r: &Record) {
        let is_source = r.kind == 0x00cd || r.kind == 0x00dc && !self.has_source;
        if self.read(context, r).is_some() {
            return;
        }
        match r.kind {
            _ if is_source => self.is_bad = true,
            0x0807 if self.refresh.is_none() => {}
            0x0806 | 0x0807 => {
                self.refresh = None;
                self.parts += 1;
            }
            _ => self.parts += 1,
        }
    }

    /// None if the record is damaged
    fn read(&mut self, context: &Context, r: &Record) -> Option<()> {
        // after a header of four bytes
        let mut bytes = Bytes(r.data.get(4..).unwrap_or(b""));
        match r.kind {
            0x00dc if !self.has_source => self.source(r)?,
            0x00dc => self.param(context, r)?,
            0x00cd => self.text(context, r)?,
            0x0802 => {
                let _ = write!(self.json.0, ",\"layout\":{}", r.u32(8)?);
            }
            0x0803 => self.more(&mut bytes)?,
            0x0804 => {
                let text = bytes.text()?;
                if self.has_tables {
                    self.has_tables = false;
                    let _ = write!(self.json.0, ",\"tables\":{}", quoted(&text));
                } else if self.ole_left > 0 {
                    self.ole_left -= 1;
                    self.ole.last_mut()?.1.push_str(&text);
                }
            }
            0x0805 => {
                let _ = write!(self.json.0, ",\"file\":{}", text_file(&mut bytes)?);
            }
            0x080a => {
                self.ole.push((bytes.u16()?, String::new()));
                self.ole_left = bytes.u16()?;
            }
            0x0806 => {
                self.field_size = r.u16(14)?;
                self.refresh = Some(refresh(&mut bytes)?);
            }
            0x0807 => {
                self.refresh.as_ref()?;
                let (flags, id) = (bytes.u32()?, bytes.u32()?);
                // only a file of Excel 2003 and later has the table
                if self.field_size >= 12 {
                    bytes.take(4)?;
                }
                self.fields.add(&format!("[{flags},{id},{}]", quoted(&bytes.text()?)));
            }
            0x0864 => self.place(&mut bytes)?,
            _ => {}
        }
        Some(())
    }

    /// DbQuery
    fn source(&mut self, r: &Record) -> Option<()> {
        let (flags, params) = (r.u16(0)?, r.u16(2)?);
        let (query, post, saved, connection) = (r.u16(4)?, r.u16(6)?, r.u16(8)?, r.u16(10)?);
        let has = |bit: u32| flags >> bit & 1 != 0;
        let texts = [
            (has(4), query),
            (has(3), connection),
            (has(6), query),
            (has(6), post),
        ];
        self.waits.extend(texts.into_iter().enumerate().filter(|(_, (is_there, _))| *is_there).map(|(i, (_, count))| (i, count)));
        if has(5) {
            self.waits.push_back((SAVED, saved));
        }
        self.waits.retain(|(_, count)| *count > 0);
        self.params_left = params;
        self.has_source = true;
        self.json.add(&format!("\"kind\":{},\"source\":{flags}", flags & 7));
        Some(())
    }

    /// SXString: some of them have only a part of a text
    fn text(&mut self, context: &Context, r: &Record) -> Option<()> {
        let mut text = String::new();
        sx_text(context, r, 0, &mut text)?;
        // the parameters are before the last one
        let is_param = self.params_left > 0 && self.waits.front().is_none_or(|(at, _)| *at == SAVED);
        if is_param && self.param_name.is_none() {
            self.param_name = Some(text);
            return Some(());
        }
        if let Some((at, left)) = self.waits.front_mut() {
            self.texts[*at].push_str(&text);
            *left -= 1;
            if *left == 0 {
                self.waits.pop_front();
            }
        }
        Some(())
    }

    /// `["name",type in SQL,flags,kind of value,value]`, with null for a value that is not known
    fn param(&mut self, context: &Context, r: &Record) -> Option<()> {
        let name = self.param_name.take()?;
        self.params_left -= 1;
        let value = param_value(context, r);
        self.parts += usize::from(value.is_none());
        let value = value.as_deref().unwrap_or("0,0,0,null");
        self.params.add(&format!("[{},{value}]", quoted(&name)));
        Some(())
    }

    /// DBQueryExt
    fn more(&mut self, bytes: &mut Bytes) -> Option<()> {
        let (kind, flags, options, has) = (bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?);
        bytes.take(1)?;
        let (refreshed, minimum) = (bytes.u8()?, bytes.u8()?);
        bytes.take(7)?;
        let (interval, html, count) = (bytes.u16()?, bytes.u16()?, bytes.u16()?);
        let mut params = List::default();
        for _ in 0..count {
            params.add(&bytes.u16()?.to_string());
        }
        self.has_tables = has & 2 != 0;
        let _ = write!(
            self.json.0,
            ",\"more\":[{kind},{flags},{options},{refreshed},{minimum},{interval},{html}],\"asks\":[{}]",
            params.0
        );
        Some(())
    }

    /// SXAddl, that Excel 2002 and later have for a query. It is about how to connect once more
    fn place(&mut self, bytes: &mut Bytes) -> Option<()> {
        let (class, kind) = (bytes.u8()?, bytes.u8()?);
        if class == 5 {
            self.is_more = kind == 0;
        }
        if class != 6 || !self.is_more {
            return Some(());
        }
        if kind == 7 {
            let _ = write!(self.json.0, ",\"reconnect\":{}", bytes.u32()?);
            return Some(());
        }
        let Some(at) = usize::from(kind).checked_sub(4).filter(|at| *at < self.places.len()) else {
            return Some(());
        };
        let total = bytes.u32()?;
        bytes.take(2)?;
        let text = bytes.text()?;
        // a long one goes on, and then it has no length
        if total > 0 {
            self.places[at].clear();
            self.last_place = Some(at);
        }
        if self.last_place == Some(at) {
            self.places[at].push_str(&text);
        }
        Some(())
    }
}

/// MS-XLS 2.4.190
fn param_value(context: &Context, r: &Record) -> Option<String> {
    let (sql, flags, kind) = (r.u16(0)? as i16, r.u16(2)?, r.u16(4)?);
    let value = match (flags & 3, kind) {
        (0, _) | (1, 2) => {
            let mut text = String::new();
            sx_text(context, r, 8, &mut text)?;
            quoted(&text)
        }
        (1, 1) => r.f64(8).filter(|value| value.is_finite())?.to_string(),
        (1, 4) => (r.u16(6)? & 1).to_string(),
        (1, 0x800) => (r.u32(8)? as i32).to_string(),
        (2, _) => quoted(&reference(context, r.data.get(8..)?)?),
        _ => return None,
    };
    Some(format!("{sql},{flags},{kind},{value}"))
}

/// a text of a record that is only a part of another
fn sx_text(context: &Context, r: &Record, at: usize, out: &mut String) -> Option<()> {
    let mut reader = r.reader(at);
    match reader.u16()? {
        0xffff | 0 => Some(()),
        count => context.characters(&mut reader, usize::from(count), out).ok(),
    }
}

/// The cell of a parameter. It must be all that is there
fn reference(context: &Context, bytes: &[u8]) -> Option<String> {
    let is_one = |tokens: &[u8]| {
        let size = match tokens.first()? & 0x1f {
            // a name, a cell and a range, and the same of another sheet
            0x03 | 0x04 => 5,
            0x05 => 9,
            0x1a => 7,
            0x1b => 11,
            _ => return None,
        };
        (tokens[0] >= 0x20 && tokens.len() == size).then_some(())
    };
    let tokens = Bytes(bytes).sized().filter(|tokens| tokens.len() + 2 == bytes.len())?;
    is_one(tokens)?;
    formula::decode(context, tokens, b"", (0, 0)).ok()
}

/// TxtQry, how a text becomes columns:
/// `[flags,first row,delimiters,decimal,thousands,[type,start...],"file"]`
fn text_file(bytes: &mut Bytes) -> Option<String> {
    let flags = bytes.u16()?;
    bytes.take(2)?;
    let (row, delimiters, count) = (bytes.u32()? as i32, bytes.u32()?, bytes.u32()?);
    let (decimal, thousands) = (bytes.u8()?, bytes.u8()?);
    if count > MAX_TEXT_COLUMNS {
        return None;
    }
    let mut columns = List::default();
    for _ in 0..count {
        columns.add(&format!("{},{}", bytes.u32()?, bytes.u32()?));
    }
    let file = quoted(&bytes.text()?);
    Some(format!("[{flags},{row},{delimiters},{decimal},{thousands},[{}],{file}]", columns.0))
}

/// Qsir, how the last answer was: `[range,flags,custom list,next id,left,right,table,
/// [deleted...]]`. The range has its first and last row, and its first and last column. The table is 0
/// if there is none
fn refresh(bytes: &mut Bytes) -> Option<String> {
    let mut range = List::default();
    for _ in 0..4 {
        range.add(&bytes.u16()?.to_string());
    }
    let size = bytes.u16()?;
    bytes.take(2)?;
    let flags = bytes.u32()?;
    let custom = bytes.u32()?;
    bytes.take(4)?;
    let (deleted, next, left, right) = (bytes.u32()?, bytes.u32()?, bytes.u16()?, bytes.u16()?);
    let names = |mut bytes: Bytes| {
        let mut names = List::default();
        for _ in 0..deleted {
            names.add(&quoted(&bytes.text()?));
        }
        Some(names.0)
    };
    // only a file of Excel 2003 and later has the table
    let mut rest = Bytes(bytes.0);
    let table = rest.u32().filter(|_| size >= 28);
    let (table, names) = match table.and_then(|id| Some((id, names(rest)?))) {
        Some(read) => read,
        None => (0, names(Bytes(bytes.0))?),
    };
    Some(format!("[[{}],{flags},{custom},{next},{left},{right},{table},[{names}]]", range.0))
}

/// The texts of a connection have parts too
fn long_text(bytes: &mut Bytes) -> Option<String> {
    let mut left = bytes.u32()? as usize;
    let mut out = String::new();
    while left > 0 {
        let count = usize::from(u16::from_le_bytes([*bytes.0.first()?, *bytes.0.get(1)?]));
        out.push_str(&bytes.text()?);
        left = left.checked_sub(count).filter(|_| count > 0)?;
    }
    Some(out)
}

fn long_texts(bytes: &mut Bytes) -> Option<String> {
    let mut out = String::new();
    for _ in 0..bytes.u16()? {
        out.push_str(&long_text(bytes)?);
    }
    Some(out)
}

/// DConn, a connection of Excel 2007, as JSON. None if it is damaged
pub fn connection(r: &Record, budget: &mut Budget) -> Result<Option<String>> {
    let bytes = r.whole(4);
    budget.spend(QUERY_SIZE + bytes.len() * 6)?;
    Ok(read_connection(&mut Bytes(&bytes)))
}

fn read_connection(bytes: &mut Bytes) -> Option<String> {
    let (kind, flags, params) = (bytes.u16()?, bytes.u16()?, bytes.u16()?);
    bytes.take(2)?;
    let (more, options) = (bytes.u16()?, bytes.u16()?);
    bytes.take(1)?;
    let (refreshed, minimum, interval, html) = (bytes.u8()?, bytes.u8()?, bytes.u16()?, bytes.u16()?);
    let (reconnect, credentials) = (bytes.u32()?, bytes.u8()?);
    bytes.take(1)?;
    let mut places = [String::new(), long_text(bytes)?, long_text(bytes)?];
    let (name, about, sign_on) = (long_text(bytes)?, long_text(bytes)?, long_text(bytes)?);
    let mut out = List::default();
    if flags >> 2 & 1 != 0 {
        out.add(&format!("\"tables\":{}", quoted(&long_text(bytes)?)));
    }
    let mut asks = List::default();
    for _ in 0..params {
        asks.add(&connection_param(bytes)?);
    }
    let mut texts: [String; TEXTS] = Default::default();
    let mut ole = List::default();
    match kind {
        1 => texts[1] = long_text(bytes)?,
        4 => (texts[2], texts[3]) = (long_texts(bytes)?, long_texts(bytes)?),
        5 => {
            out.add(&format!("\"rows\":{}", bytes.u32()?));
            let count = usize::from(bytes.u16()?);
            let kinds = [bytes.u16()?, bytes.u16()?, bytes.u16()?, bytes.u16()?];
            bytes.take(2)?;
            for at in kinds.get(..count)? {
                ole.add(&format!("[{},{}]", at >> 1 & 1, quoted(&long_text(bytes)?)));
            }
        }
        6 => {
            // it has the header of a record
            bytes.take(4)?;
            out.add(&format!("\"file\":{}", text_file(bytes)?));
        }
        _ => {}
    }
    (texts[0], texts[SAVED], places[0]) = (long_texts(bytes)?, long_texts(bytes)?, long_texts(bytes)?);
    let target = match bytes.u8()? {
        1 => quoted(&long_text(bytes)?),
        // the data of a pivot table has a number
        2 => format!("[{}]", bytes.u16()?),
        kind => u8::from(kind != 0).to_string(),
    };
    out.add(&format!(
        "\"kind\":{kind},\"flags\":{flags},\"more\":[{kind},{more},{options},{refreshed},{minimum},{interval},{html}],\
         \"reconnect\":{reconnect},\"credentials\":{credentials},\"places\":[{}],\"name\":{},\"about\":{},\"signOn\":{},\
         \"texts\":[{}],\"params\":[{}],\"ole\":[{}],\"target\":{target}",
        quoted_all(&places),
        quoted(&name),
        quoted(&about),
        quoted(&sign_on),
        quoted_all(&texts),
        asks.0,
        ole.0
    ));
    Some(format!("{{{}}}", out.0))
}

/// The same as `Query::param`. MS-XLS 2.5.78
fn connection_param(bytes: &mut Bytes) -> Option<String> {
    let name = long_text(bytes)?;
    let (flags, sql) = (bytes.u16()? & 3, bytes.u16()? as i16);
    bytes.take(2)?;
    let mut kind = 0;
    let value = match flags {
        0 => quoted(&long_text(bytes)?),
        1 => {
            kind = bytes.u16()?;
            match kind {
                1 => bytes.f64().filter(|value| value.is_finite())?.to_string(),
                2 => {
                    bytes.take(8)?;
                    quoted(&long_text(bytes)?)
                }
                4 => {
                    let value = bytes.u8()? & 1;
                    bytes.take(7)?;
                    value.to_string()
                }
                0x800 => {
                    let value = bytes.u32()? as i32;
                    bytes.take(4)?;
                    value.to_string()
                }
                _ => return None,
            }
        }
        _ => return None,
    };
    Some(format!("[{},{sql},{flags},{kind},{value}]", quoted(&name)))
}
