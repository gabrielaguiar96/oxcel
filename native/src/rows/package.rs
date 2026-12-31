//! The parts of an .xlsx around its rows: which sheets there are, which styles are dates, the shared strings
use crate::kinds::*;
use crate::read::{self, Texts};
use crate::stream::{Reader, Way};
use crate::xml::{attribute, attributes, local, rel_id, value_of, Event, Xml};
use crate::zip::Entry;
use memchr::memmem;
use std::collections::{HashMap, HashSet};

const CORE: &str = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const KINDS: [&str; 5] = ["officeDocument", "worksheet", "chartsheet", "styles", "sharedStrings"];
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
/// Excel gives them up to 65,534
const MAX_ID: u32 = 1_000_000;
/// A part with less than this is unpacked at once, and that is faster
const SMALL: usize = 1 << 18;
/// The names of the elements in each other, up to here
const MOST_TEXT: usize = u32::MAX as usize;

/// Many texts as one, with the byte where each one ends
#[derive(Default)]
pub struct List {
    text: String,
    ends: Vec<u32>,
}

impl List {
    pub fn get(&self, index: usize) -> Option<&str> {
        let end = *self.ends.get(index)? as usize;
        let start = if index == 0 { 0 } else { self.ends[index - 1] as usize };
        self.text.get(start..end)
    }

    pub fn push(&mut self, text: &str) -> Result<usize> {
        if self.text.len() + text.len() > MOST_TEXT {
            return refuse("too many texts");
        }
        self.text.push_str(text);
        self.ends.push(self.text.len() as u32);
        Ok(self.ends.len() - 1)
    }

    pub fn len(&self) -> usize {
        self.ends.len()
    }

    /// Adds others, that have their ends in UTF-16
    pub fn append(&mut self, other: &Texts) -> Result<()> {
        let start = self.text.len();
        if start + other.text.len() > MOST_TEXT {
            return refuse("too many texts");
        }
        self.text.push_str(&other.text);
        if other.text.is_ascii() {
            self.ends.extend(other.ends.iter().map(|end| end + start as u32));
            return Ok(());
        }
        let bytes = other.text.as_bytes();
        let (mut at, mut last) = (0, 0);
        for end in &other.ends {
            at += read::bytes_of(&bytes[at..], (end - last) as usize);
            last = *end;
            self.ends.push((start + at) as u32);
        }
        Ok(())
    }
}

pub struct SheetOf {
    pub id: u32,
    pub name: String,
    pub state: String,
    pub part: usize,
}

/// What a number is in a cell with a style
#[derive(Clone, Copy, PartialEq)]
pub enum Look {
    Number,
    /// a duration, or the time of a day
    Time,
    /// the first days of 1900 are others in it
    Day,
}

pub struct Rel {
    pub id: String,
    kind: String,
    target: String,
    is_external: bool,
}

impl Rel {
    pub fn target(&self) -> &str {
        &self.target
    }
}

pub struct Package<'a> {
    pub entries: Vec<Entry<'a>>,
    names: HashMap<String, usize>,
}

/// The name of a part that a rel of `base` points to. As lib/xlsx/targets.js
fn resolve(base: &str, target: &str) -> Result<String> {
    if target.contains(['\\', '?', '#', ':', '%']) || target.starts_with("//") || target.trim() != target {
        return refuse("unusual target");
    }
    let mut path: Vec<&str> = match target.starts_with('/') {
        true => Vec::new(),
        false => base.split('/').collect(),
    };
    path.pop();
    for piece in target.split('/') {
        match piece {
            ".." if path.pop().is_none() => return refuse("unusual target"),
            "" | "." | ".." => {}
            _ => path.push(piece),
        }
    }
    Ok(path.join("/"))
}

fn rels_name(part: &str) -> String {
    let at = part.rfind('/').map_or(0, |at| at + 1);
    format!("{}_rels/{}.rels", &part[..at], &part[at..])
}

/// "Strict Open XML" has other names for all
pub fn check_names(tag: &[u8]) -> Result<()> {
    attributes(tag, |name, value| {
        if memmem::find(value, b"purl.oclc.org").is_some() {
            return refuse("strict");
        }
        value_of(value)?;
        let is_plain = value.iter().all(|byte| byte.is_ascii_graphic() && !matches!(byte, b'&' | b'<' | b'>'));
        match name.starts_with("xmlns") && !is_plain {
            true => refuse("unusual namespace"),
            false => Ok(()),
        }
    })
}

/// Calls `f` for each element of a part, with the names of those around it without their prefix: `sheets/sheet`
fn each(bytes: &[u8], root: &str, mut f: impl FnMut(&str, &[u8]) -> Result<()>) -> Result<()> {
    let mut xml = Xml::new(bytes)?;
    let mut path = String::new();
    let mut prefix = "";
    while let Some(event) = xml.next()? {
        match event {
            Event::Open(name, tag) => {
                if xml.depth() == 1 {
                    if local(name) != root {
                        return refuse("a part has something else in it");
                    }
                    check_names(tag)?;
                    prefix = &name[..name.len() - root.len()];
                    continue;
                }
                if !path.is_empty() {
                    path.push('/');
                }
                // an extension may have the same name with another prefix
                path.push_str(name.strip_prefix(prefix).filter(|name| !name.contains(':')).unwrap_or(":"));
                f(&path, tag)?;
            }
            Event::Close => path.truncate(path.rfind('/').unwrap_or(0)),
            Event::Text(_) => {}
        }
    }
    Ok(())
}

/// What a workbook, a sheet and the styles have. The reader in JavaScript stops at another one, or it does not
const OF_BOOK: [&str; 21] = [
    "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups",
    "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
    "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst", "AlternateContent", ":",
];
const OF_STYLES: [&str; 13] = [
    "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors",
    "extLst", "AlternateContent", ":",
];
const LISTS_OF_STYLES: [(&str, &str); 9] = [
    ("numFmts", "numFmt"), ("fonts", "font"), ("fills", "fill"), ("borders", "border"), ("cellStyleXfs", "xf"),
    ("cellXfs", "xf"), ("cellStyles", "cellStyle"), ("dxfs", "dxf"), ("tableStyles", "tableStyle"),
];
pub const OF_SHEET: [&str; 38] = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
    "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
    "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
    "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
    "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
    "tableParts",
];

/// If a part may have an element in this place
fn check_place(path: &str, known: &[&str], lists: &[(&str, &str)]) -> Result<()> {
    let is_known = match path.split_once('/') {
        None => known.contains(&path),
        Some((list, item)) => lists.iter().all(|(name, own)| *name != list || item.split('/').next() == Some(own)),
    };
    match is_known {
        true => Ok(()),
        false => refuse("something in another place"),
    }
}

fn number(value: &[u8]) -> Result<u32> {
    match read::to_integer(value) {
        Some(number) => Ok(number),
        None => refuse("unusual number"),
    }
}

impl<'a> Package<'a> {
    /// `max` is how many bytes more may come out of the zip
    pub fn open(bytes: &'a [u8], max: f64) -> Result<Self> {
        let entries = crate::zip::list(bytes)?;
        let total: usize = entries.iter().map(|entry| entry.size).sum();
        if total as f64 - bytes.len() as f64 > max {
            return refuse("too much to unpack");
        }
        let mut names = HashMap::with_capacity(entries.len());
        let mut lower = HashSet::with_capacity(entries.len());
        for (i, entry) in entries.iter().enumerate() {
            if entry.name.contains('\\') || !lower.insert(entry.name.to_lowercase()) {
                return refuse("unusual name");
            }
            names.insert(entry.name.clone(), i);
        }
        Ok(Package { entries, names })
    }

    pub fn find(&self, name: &str) -> Option<usize> {
        self.names.get(name).copied()
    }

    /// The content of a small part
    pub fn read(&self, part: usize) -> Result<Vec<u8>> {
        let entry = &self.entries[part];
        let bytes = entry.unpack()?;
        if entry.is_changed(&bytes) {
            return refuse("a part has other bytes");
        }
        Ok(bytes)
    }

    /// The rels of a part. None if there is no such file
    pub fn rels(&self, part: &str) -> Result<Vec<Rel>> {
        let Some(at) = self.find(&rels_name(part)) else {
            return Ok(Vec::new());
        };
        let mut rels: Vec<Rel> = Vec::new();
        let mut ids = HashSet::new();
        each(&self.read(at)?, "Relationships", |path, tag| {
            if path != "Relationship" {
                return refuse("unusual rels");
            }
            let mut rel = Rel { id: String::new(), kind: String::new(), target: String::new(), is_external: false };
            attributes(tag, |name, value| {
                match name {
                    "Id" => rel.id = value_of(value)?,
                    "Type" => rel.kind = value_of(value)?,
                    "Target" => rel.target = value_of(value)?,
                    "TargetMode" => rel.is_external = value == b"External",
                    _ => {}
                }
                Ok(())
            })?;
            // one of the parts that are read here, with only the end of its name
            let is_cut = KINDS.iter().any(|kind| rel.kind.rsplit('/').next() == Some(kind) && rel.kind.strip_prefix(OFFICE) != Some(kind));
            if rel.id.is_empty() || is_cut || rel.kind.contains("purl.oclc.org") || !ids.insert(rel.id.clone()) {
                return refuse("unusual rels");
            }
            rels.push(rel);
            Ok(())
        })?;
        Ok(rels)
    }

    /// The part that a rel points to
    pub fn part(&self, base: &str, rel: &Rel) -> Result<usize> {
        if rel.is_external {
            return refuse("a part outside of the file");
        }
        match self.find(&resolve(base, &rel.target)?) {
            Some(part) => Ok(part),
            None => refuse("a part is missing"),
        }
    }

    /// The only part of a kind, if there is one
    fn only(&self, base: &str, rels: &[Rel], kind: &str) -> Result<Option<usize>> {
        let mut found = rels.iter().filter(|rel| rel.kind.strip_prefix(OFFICE) == Some(kind));
        match (found.next(), found.next()) {
            (None, _) => Ok(None),
            (Some(rel), None) => self.part(base, rel).map(Some),
            _ => refuse("two parts of a kind"),
        }
    }

    /// If all the parts are of kinds that need no warning when they are whole
    pub fn check_all(&self) -> Result<()> {
        for (i, entry) in self.entries.iter().enumerate() {
            let name = entry.name.as_str();
            let is_in = |folder: &str, end: &str| {
                name.strip_prefix(folder).is_some_and(|name| !name.contains('/') && name.ends_with(end))
            };
            if name.ends_with(".rels") {
                let folder = name.rfind("_rels/").map_or("", |at| &name[..at]);
                let base = format!("{folder}{}", &name[name.rfind('/').map_or(0, |at| at + 1)..name.len() - 5]);
                if !folder.is_empty() && self.find(&base).is_none() {
                    return refuse("rels of nothing");
                }
                for rel in self.rels(&base)? {
                    if !rel.kind.starts_with(OFFICE) && rel.kind != CORE {
                        return refuse("a rel of another kind");
                    }
                    if !rel.is_external {
                        self.part(&base, &rel)?;
                    }
                }
                continue;
            }
            let root = match name {
                "docProps/core.xml" => "coreProperties",
                "docProps/app.xml" | "docProps/custom.xml" => "Properties",
                "[Content_Types].xml" => "Types",
                // these are read later, or nobody reads them
                "xl/workbook.xml" | "xl/styles.xml" | "xl/sharedStrings.xml" | "xl/calcChain.xml" => continue,
                _ if is_in("xl/theme/theme", ".xml") => "theme",
                _ if is_in("xl/worksheets/sheet", ".xml") => continue,
                _ if is_in("xl/printerSettings/", ".bin") => {
                    self.read(i)?;
                    continue;
                }
                _ => return refuse("a part that may need a warning"),
            };
            each(&self.read(i)?, root, |path, _| match root == "coreProperties" && path.contains('/') {
                true => refuse("something in another place"),
                false => Ok(()),
            })?;
        }
        Ok(())
    }
}

#[derive(Default)]
pub struct Book {
    pub sheets: Vec<SheetOf>,
    /// if there are sheets of other kinds too
    pub has_others: bool,
    pub is_1904: bool,
    /// by the number of a style. None if the file has no styles
    pub looks: Option<Vec<Look>>,
    pub strings: List,
    /// strings without any element, that are no text
    pub nulls: HashSet<usize>,
}

fn check_name(name: &str, known: &mut HashSet<String>) -> Result<()> {
    let is_usual = !name.is_empty()
        && name != "History"
        && !name.contains(['*', '?', ':', '/', '\\', '[', ']'])
        && !name.starts_with('\'')
        && !name.ends_with('\'')
        && name.encode_utf16().count() <= 31;
    match is_usual && known.insert(name.to_lowercase()) {
        true => Ok(()),
        false => refuse("unusual name of a sheet"),
    }
}

/// Which sheets there are, before anybody unpacks something big
pub fn open_book(package: &Package) -> Result<(Book, Option<usize>)> {
    if package.find("[Content_Types].xml").is_none() {
        return refuse("no content types");
    }
    let Some(main) = package.only("", &package.rels("")?, "officeDocument")? else {
        return refuse("no workbook");
    };
    let base = package.entries[main].name.as_str();
    if !base.ends_with(".xml") {
        return refuse("another format");
    }
    let rels = package.rels(base)?;
    let mut book = Book::default();
    let (mut names, mut ids, mut parts) = (HashSet::new(), HashSet::new(), HashSet::new());
    let mut has_sheets = false;
    each(&package.read(main)?, "workbook", |path, tag| match path {
        "workbookPr" => match attribute(tag, "date1904")?.as_deref() {
            None | Some("0" | "false") => Ok(()),
            Some("1" | "true") => {
                book.is_1904 = true;
                Ok(())
            }
            _ => refuse("unusual workbook"),
        },
        "sheets" if std::mem::replace(&mut has_sheets, true) => refuse("unusual workbook"),
        "sheets/sheet" => {
            let (mut id, mut name, mut state) = (0, String::new(), String::from("visible"));
            attributes(tag, |key, value| {
                match key {
                    "sheetId" => id = number(value)?,
                    "name" => name = value_of(value)?,
                    "state" => state = value_of(value)?,
                    _ => {}
                }
                Ok(())
            })?;
            check_name(&name, &mut names)?;
            let is_state = matches!(state.as_str(), "visible" | "hidden" | "veryHidden");
            if !is_state || id == 0 || id > MAX_ID || !ids.insert(id) {
                return refuse("unusual sheet");
            }
            let wanted = rel_id(tag)?;
            let Some(rel) = rels.iter().find(|rel| wanted.as_ref() == Some(&rel.id)) else {
                return refuse("a sheet without a rel");
            };
            let part = package.part(base, rel)?;
            if !parts.insert(part) {
                return refuse("two sheets with a part");
            }
            let kind = rel.kind.rsplit('/').next().unwrap_or_default();
            match kind {
                "worksheet" => book.sheets.push(SheetOf { id, name, state, part }),
                "chartsheet" | "dialogsheet" | "xlMacrosheet" | "xlIntlMacrosheet" => book.has_others = true,
                _ => return refuse("unusual sheet"),
            }
            Ok(())
        }
        _ => check_place(path, &OF_BOOK, &[("sheets", "sheet"), ("definedNames", "definedName")]),
    })?;
    if book.sheets.is_empty() {
        return refuse("no worksheet");
    }
    if let Some(part) = package.only(base, &rels, "styles")? {
        book.looks = Some(looks_of(&package.read(part)?)?);
    }
    Ok((book, package.only(base, &rels, "sharedStrings")?))
}

// ---------------------------------------------------------------------------------------------
// Which styles are dates

/// The formats that a file does not have to say. As lib/xlsx/defaultnumformats.js
fn usual_look(id: u32) -> Look {
    match id {
        14..=17 | 22 | 27..=31 | 36 | 50..=54 | 57 | 58 | 81 => Look::Day,
        18..=21 | 32..=35 | 45..=47 | 55 | 56 => Look::Time,
        _ => Look::Number,
    }
}

/// A number format without what is only a text: after a \, _ or *, and all in quotes and []
fn without_texts(format: &str) -> Vec<char> {
    let mut chars = format.chars();
    let mut rest = Vec::new();
    while let Some(c) = chars.next() {
        match c {
            '\\' | '_' | '*' => {
                chars.next();
            }
            '"' => {
                chars.by_ref().find(|c| *c == '"');
            }
            '[' => {
                chars.by_ref().find(|c| *c == ']');
            }
            _ => rest.push(c),
        }
    }
    rest
}

/// Where `letter`s end that come after `from`, with no other letter before them
fn after(text: &[char], from: usize, letter: char) -> Option<usize> {
    let gap = text[from..].iter().take_while(|c| !c.is_ascii_alphabetic()).count();
    let start = from + gap;
    let count = text[start..].iter().take_while(|c| **c == letter).count();
    (count > 0).then_some(start + count)
}

/// `hh:mm` is only an hour, and `mm:ss` only a second
fn join(text: &[char], first: char, second: char) -> Vec<char> {
    let mut rest = Vec::with_capacity(text.len());
    let mut i = 0;
    while i < text.len() {
        rest.push(text[i]);
        let count = text[i..].iter().take_while(|c| **c == first).count();
        i = match after(text, i + count, second) {
            Some(end) if count > 0 => {
                *rest.last_mut().expect("the first letter") = if first == 'h' { 'h' } else { 's' };
                end
            }
            _ => i + 1,
        };
    }
    rest
}

/// As isDateFmt and isDayFmt in lib/utils/utils.js
pub fn look_of(format: &str) -> Look {
    let text = without_texts(format);
    if !text.iter().any(|c| matches!(c, 'y' | 'm' | 'd' | 'h' | 'M' | 's' | 'b')) {
        return Look::Number;
    }
    let text: Vec<char> = text.iter().map(char::to_ascii_lowercase).collect();
    let rest = join(&join(&text, 'h', 'm'), 'm', 's');
    let is_day = rest.iter().any(|c| matches!(c, 'y' | 'e' | 'b'))
        || rest.windows(3).any(|three| three == ['m', 'm', 'm'])
        || (0..rest.len()).any(|i| match rest[i] {
            'm' => after(&rest, i + 1, 'd').is_some(),
            'd' => after(&rest, i + 1, 'm').is_some(),
            _ => false,
        });
    if is_day {
        Look::Day
    } else {
        Look::Time
    }
}

fn looks_of(bytes: &[u8]) -> Result<Vec<Look>> {
    let mut own: HashMap<u32, (Look, bool)> = HashMap::new();
    let mut ids = Vec::new();
    each(bytes, "styleSheet", |path, tag| {
        match path {
            "numFmts/numFmt" => {
                let (Some(id), Some(format)) = (attribute(tag, "numFmtId")?, attribute(tag, "formatCode")?) else {
                    return refuse("unusual number format");
                };
                own.insert(number(id.as_bytes())?, (look_of(&format), format.is_empty()));
            }
            "cellXfs/xf" => ids.push(match attribute(tag, "numFmtId")? {
                Some(id) => number(id.as_bytes())?,
                None => 0,
            }),
            _ => check_place(path, &OF_STYLES, &LISTS_OF_STYLES)?,
        }
        Ok(())
    })?;
    Ok(ids
        .into_iter()
        .map(|id| match own.get(&id) {
            Some((look, false)) => *look,
            _ => usual_look(id),
        })
        .collect())
}

// ---------------------------------------------------------------------------------------------
// Parts that may be big

/// Reads the rows or the strings of a part while it is unpacked, so that nobody has all of its XML. `f` gets each
/// piece. Gives what is before and after them, or None if the part is another kind of XML
pub fn stream(
    entry: &Entry,
    is_sheet: bool,
    way: Way,
    mut f: impl FnMut(crate::stream::Block) -> Result<()>,
) -> Result<Option<(Vec<u8>, Vec<u8>)>> {
    let (mut data, is_stored) = entry.packed();
    let mut reader = Reader::with(is_sheet, is_stored, way);
    let (mut head, mut tail) = (Vec::new(), Vec::new());
    loop {
        // what is stored comes in pieces too
        let some = &data[..data.len().min(way.full)];
        let mut block = reader.read(some)?;
        data = &data[block.used..];
        let is_end = block.is_end;
        head.append(&mut block.before);
        tail.append(&mut block.after);
        if !tail.is_empty() && !reader.is_whole() {
            return Ok(None);
        }
        if reader.size() > entry.size {
            return refuse("a wrong size");
        }
        f(block)?;
        if is_end {
            break;
        }
    }
    let is_whole = reader.is_whole();
    let (sum, size) = reader.sum();
    if !is_whole {
        return Ok(None);
    }
    if size != entry.size || entry.sum().is_some_and(|known| known != sum) {
        return refuse("a part has other bytes");
    }
    Ok(Some((head, tail)))
}

pub fn is_small(entry: &Entry) -> bool {
    entry.size <= SMALL
}

/// The text of an <si>, or None if it has nothing
fn text_of_string(xml: &str) -> Result<Option<String>> {
    let mut xml = Xml::new(xml.as_bytes())?;
    xml.next()?;
    let mut plain: Option<String> = None;
    let mut rich: Option<String> = None;
    while let Some(event) = xml.next()? {
        match event {
            Event::Open("t", _) if rich.is_none() => plain = Some(text_in(&mut xml)?),
            Event::Open("r", _) => {
                let mut text = None;
                let depth = xml.depth();
                while xml.depth() >= depth {
                    match xml.next()? {
                        Some(Event::Open("t", _)) => text = Some(text_in(&mut xml)?),
                        Some(Event::Open("rPr", _)) => xml.skip()?,
                        Some(Event::Open(..)) => return refuse("unusual string"),
                        _ => {}
                    }
                }
                let Some(text) = text else {
                    return refuse("unusual string");
                };
                rich.get_or_insert_with(|| plain.take().unwrap_or_default()).push_str(&text);
            }
            Event::Open("rPh" | "phoneticPr", _) => xml.skip()?,
            Event::Open(..) => return refuse("unusual string"),
            _ => {}
        }
    }
    Ok(rich.or(plain))
}

/// The text of the <t> that was opened last
pub fn text_in(xml: &mut Xml) -> Result<String> {
    let mut all = String::new();
    loop {
        match xml.next()? {
            Some(Event::Text(text)) => all.push_str(&text),
            Some(Event::Close) => return codes(all),
            _ => return refuse("unusual text"),
        }
    }
}

/// With the characters that a text has as their numbers: `_x000D_`
pub fn codes(text: String) -> Result<String> {
    if !read::has_code(text.as_bytes()) {
        return Ok(text);
    }
    let mut all = String::with_capacity(text.len());
    let mut rest = text.as_str();
    while let Some(at) = rest.find("_x") {
        let digits = rest.get(at + 2..at + 6).filter(|digits| digits.bytes().all(|b| b.is_ascii_hexdigit()));
        match digits.filter(|_| rest.as_bytes().get(at + 6) == Some(&b'_')) {
            Some(digits) => {
                let Some(c) = u32::from_str_radix(digits, 16).ok().and_then(char::from_u32) else {
                    return refuse("half a character");
                };
                all.push_str(&rest[..at]);
                all.push(c);
                rest = &rest[at + 7..];
            }
            None => {
                all.push_str(&rest[..=at]);
                rest = &rest[at + 1..];
            }
        }
    }
    all.push_str(rest);
    Ok(all)
}

/// Some strings, in the order of the file
fn add_strings(book: &mut Book, strings: &read::Strings) -> Result<()> {
    let first = book.strings.len();
    if strings.xml.places.is_empty() {
        return book.strings.append(&strings.strings);
    }
    // those with more than a text have none of their own in the list, so the others come in pieces
    let all = &strings.strings;
    let bytes = all.text.as_bytes();
    let mut others = strings.xml.places.iter().zip(strings.xml.texts.iter()).peekable();
    let (mut at, mut last) = (0, 0);
    for (i, end) in all.ends.iter().enumerate() {
        let to = at + read::bytes_of(&bytes[at..], (end - last) as usize);
        if let Some((_, xml)) = others.next_if(|(index, _)| **index as usize == i) {
            match text_of_string(xml)? {
                Some(text) => book.strings.push(&text)?,
                None => {
                    book.nulls.insert(first + i);
                    book.strings.push("")?
                }
            };
        } else {
            book.strings.push(&all.text[at..to])?;
        }
        (at, last) = (to, *end);
    }
    Ok(())
}

/// What is around the strings has nothing but the root
fn check_strings(head: &[u8], tail: &[u8]) -> Result<()> {
    let mut all = head.to_vec();
    all.extend_from_slice(tail);
    // `head` ends with the root, that may end where it starts
    each(&all, "sst", |_, _| refuse("unusual shared strings"))
}

pub fn read_strings(package: &Package, part: usize, book: &mut Book, way: Way) -> Result<()> {
    let entry = &package.entries[part];
    if !is_small(entry) {
        let around = stream(entry, false, way, |block| match block.strings {
            Some(strings) => add_strings(book, &strings),
            None => Ok(()),
        })?;
        if let Some((head, tail)) = around {
            return check_strings(&head, &tail);
        }
        if book.strings.len() > 0 {
            return refuse("unusual shared strings");
        }
    }
    let bytes = package.read(part)?;
    let bytes = bytes.strip_prefix(b"\xef\xbb\xbf").unwrap_or(&bytes);
    let strings = read::read_strings(&read::without_prefix(bytes, "si")?)?;
    add_strings(book, &strings)?;
    check_strings(strings.head.as_bytes(), strings.tail.as_bytes())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_format_is_a_day_or_a_time() {
        let is = |format, look| assert!(look_of(format) == look, "{format}");
        ["General", "0.00", "#,##0", "@", "\"day\"0", "[Red]0", "0\\d", "_d0"].map(|f| is(f, Look::Number));
        ["h:mm", "[h]:mm:ss", "mm:ss", "h:mm AM/PM", "d h:mm", "hh\\:mm", "mmss.0"].map(|f| is(f, Look::Time));
        ["dd/mm/yyyy", "d-mmm", "mmm", "m\\-d", "d/m/yy h:mm", "[$-409]d\\-mmm", "yyyy", "bb"].map(|f| is(f, Look::Day));
    }

    #[test]
    fn a_target_is_a_part() {
        let is = |base, target, part| assert_eq!(resolve(base, target).ok().as_deref(), Some(part));
        is("xl/workbook.xml", "worksheets/sheet1.xml", "xl/worksheets/sheet1.xml");
        is("xl/workbook.xml", "/xl/worksheets/sheet1.xml", "xl/worksheets/sheet1.xml");
        is("xl/worksheets/sheet1.xml", "../tables/table1.xml", "xl/tables/table1.xml");
        is("", "xl/workbook.xml", "xl/workbook.xml");
        assert!(resolve("a.xml", "../../b.xml").is_err());
        assert!(resolve("a.xml", "http://b.xml").is_err());
    }
}
