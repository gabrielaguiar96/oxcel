//! The documents of other programs in a sheet, and its ActiveX controls: a picture with a place in the
//! container. An .xlsx has the same data as a file for each. Nothing here runs or looks into them.
//! MS-XLS 2.5.150, 2.1.7.2 and 2.1.7.5
use crate::kinds::Result;
use crate::xls::Budget;
use crate::xls_cfb::{u32_at, Container, Entry};
use crate::xls_drawing::{formula, Medium};
use crate::xls_formula::Context;
use crate::xls_macros::file_of;
use crate::xls_records::{Known, Record};
use crate::xls_text::quote;
use std::cell::{OnceCell, RefCell};
use std::collections::{HashMap, HashSet};
use std::fmt::Write;

const IS_DDE: u16 = 0x02;
const IS_CONTROL: u16 = 0x10;
const IN_STREAM: u16 = 0x20;
const IS_CAMERA: u16 = 0x80;

/// The number in the name of a folder, that has a kind and eight digits
fn number_of(entry: &Entry, kind: &str) -> Option<u32> {
    let digits = entry.name.get(3..).filter(|digits| digits.len() == 8 && entry.name[..3].eq_ignore_ascii_case(kind))?;
    u32::from_str_radix(digits, 16).ok()
}

/// What Excel kept of the documents in other files: MS-XLS 2.1.7.7. An .xlsx has no place for it
pub fn count_copies(container: &Container) -> usize {
    container.root().filter(|entry| entry.is_folder() && number_of(entry, "LNK").is_some()).count()
}

/// Where the data of all the objects is
#[derive(Default)]
pub struct Stores<'a> {
    pub container: Option<&'a Container<'a>>,
    controls: OnceCell<Vec<u8>>,
    /// by the number in the name
    folders: OnceCell<HashMap<u32, &'a Entry>>,
    /// those that are not whole: a file may have many objects with the same folder
    broken: RefCell<HashSet<u32>>,
}

impl<'a> Stores<'a> {
    pub fn new(container: Option<&'a Container<'a>>) -> Self {
        Stores {
            container,
            ..Stores::default()
        }
    }

    fn folder(&self, number: u32) -> Option<&'a Entry> {
        let container = self.container?;
        let folders = self.folders.get_or_init(|| {
            let mut folders = HashMap::new();
            for entry in container.root().filter(|entry| entry.is_folder()) {
                if let Some(number) = number_of(entry, "MBD") {
                    folders.entry(number).or_insert(entry);
                }
            }
            folders
        });
        folders.get(&number).copied()
    }
}

enum Place {
    /// the number in the name of a folder
    Folder(u32),
    /// from, and how much
    Controls(usize, usize),
}

pub enum Embedded {
    Data(Object),
    /// the document is in another file
    Link(Link),
    /// the cells that a picture shows as they are now: a range or a name, or nothing if it is not known
    Camera(Option<String>),
}

pub struct Object {
    flags: u16,
    /// of the picture
    format: u16,
    class: String,
    place: Place,
    /// the cell with the value of a control, and the cells with its list: nothing if there are none,
    /// and nothing in it if it is not known
    cell: Option<Option<String>>,
    range: Option<Option<String>>,
    /// in the same way
    license: Option<Option<String>>,
}

pub struct Link {
    flags: u16,
    /// of the picture
    format: u16,
    /// the item as in a formula, `[1]!'name'`, and its number from 1 on among those of the same file
    reference: String,
    item: u16,
}

/// Nothing if the picture is only that, or if the object is not in this file
pub fn embedded(context: &Context, record: &Record, budget: &mut Budget) -> Result<Option<Embedded>> {
    let (mut flags, mut format) = (0, 0);
    let mut at = 0;
    for _ in 0..32 {
        let (Some(kind), Some(size)) = (record.u16(at), record.u16(at + 2)) else {
            break;
        };
        match kind {
            0 => break,
            7 => format = record.u16(at + 4).unwrap_or(0),
            8 => flags = record.u16(at + 4).unwrap_or(0),
            9 => {
                let size = usize::from(record.u16(at + 4).unwrap_or(0));
                return place(context, record, (at + 6, size), (flags, format), budget);
            }
            _ => {}
        }
        at += 4 + usize::from(size);
    }
    Ok(None)
}

/// The same in a picture of Excel 5.0. `at` is where the formula and what comes after it start, and
/// `size` is how long the formula is with the name of the program
pub fn old(context: &Context, record: &Record, (at, size): (usize, usize), flags: u16, format: u16, budget: &mut Budget) -> Result<Option<Embedded>> {
    // only these have the same place as in Excel 97. One of the other two says that it is an icon
    let is_icon = flags & 0x0c != 0;
    let mut new = flags & (1 | IS_DDE) | if is_icon { 8 } else { 0 };
    if flags & IS_DDE == 0 && is_place(context, record, at) {
        new |= IS_CAMERA;
    }
    place(context, record, (at, size), (new, format), budget)
}

/// `at` is where the formula starts
fn place(
    context: &Context,
    record: &Record,
    (at, size): (usize, usize),
    (flags, format): (u16, u16),
    budget: &mut Budget,
) -> Result<Option<Embedded>> {
    // the formula is not one, if the object is here
    const IS_HERE: u8 = 0x02;
    if flags & IS_CAMERA != 0 {
        let cells = if is_place(context, record, at) { formula(context, record, at, budget)? } else { None };
        return Ok(Some(Embedded::Camera(cells)));
    }
    if flags & (IS_CONTROL | IS_DDE) == IS_DDE && is_place(context, record, at) {
        // the token, the number of the sheets, and the number of the name
        let item = record.u16(at + if context.is_biff8 { 9 } else { 17 });
        let item = item.filter(|_| record.u8(at + 6).is_some_and(|token| kind_of(token) == NAME_OUTSIDE));
        let (Some(item), Some(reference)) = (item, formula(context, record, at, budget)?) else {
            return Ok(None);
        };
        return Ok(Some(Embedded::Link(Link {
            flags,
            format,
            reference,
            item,
        })));
    }
    if record.u16(at) != Some(5) || record.u8(at + 6) != Some(IS_HERE) {
        return Ok(None);
    }
    let mut class = String::new();
    if !context.is_biff8 {
        let count = usize::from(record.u16(at + 12).filter(|_| size > 14).unwrap_or(0));
        if record.reader(at + 14).narrow(count.min(255), &context.page, &mut class) != Some(Known::Yes) {
            class.clear();
        }
    } else if let (Some(3), Some(count @ 1..)) = (record.u8(at + 11), record.u8(at + 12)) {
        let is_wide = record.u8(at + 14).unwrap_or(0) & 1 != 0;
        if record.reader(at + 15).wide(usize::from(count), is_wide, &mut class).is_none() {
            class.clear();
        }
    }
    let mut next = at + size;
    let Some(number) = record.u32(next) else {
        return Ok(None);
    };
    next += 4;
    let place = if flags & IN_STREAM != 0 {
        let Some(size) = record.u32(next) else {
            return Ok(None);
        };
        next += 4;
        Place::Controls(number as usize, size as usize)
    } else {
        Place::Folder(number)
    };
    let mut references = [None, None];
    let mut license = None;
    if flags & (IS_CONTROL | IS_DDE) == IS_CONTROL {
        // a license comes first
        let size = record.u32(next).unwrap_or(0) as usize;
        next = next.saturating_add(4);
        if size > 0 {
            license = Some(license_of(record, next, size));
        }
        next = next.saturating_add(size);
        for reference in &mut references {
            let Some(size) = record.u16(next) else {
                break;
            };
            if size > 0 {
                *reference = Some(formula(context, record, next + 2, budget)?);
            }
            next = next.saturating_add(2 + usize::from(size));
        }
    }
    budget.spend(class.len() + license.iter().flatten().map(String::len).sum::<usize>() + 200)?;
    let [cell, range] = references;
    Ok(Some(Embedded::Data(Object {
        flags,
        format,
        class,
        place,
        cell,
        range,
        license,
    })))
}

const NAME_OUTSIDE: u8 = 0x39;

/// The kind of a token, that has three classes
fn kind_of(token: u8) -> u8 {
    token & 0x9f | 0x20
}

/// If a formula is one cell, one range or one name, and nothing else
fn is_place(context: &Context, record: &Record, at: usize) -> bool {
    // in Excel 97, and before
    let (new, old) = match record.u8(at + 6).map(kind_of) {
        Some(0x23) => (5, 15),
        Some(0x24) => (5, 4),
        Some(0x25) => (9, 7),
        Some(NAME_OUTSIDE) => (7, 25),
        Some(0x3a) => (7, 18),
        Some(0x3b) => (11, 21),
        _ => return false,
    };
    record.u16(at) == Some(if context.is_biff8 { new } else { old })
}

/// The key that the control asks for before somebody may change it. The size is always even, because
/// it is the text that Windows gives to the control, with two bytes for each character. One with other
/// characters than those of a key is not such a text
fn license_of(record: &Record, at: usize, size: usize) -> Option<String> {
    const LONGEST: usize = 4096;
    if size % 2 != 0 || size > LONGEST {
        return None;
    }
    let mut key = (0..size / 2).map(|i| record.u16(at + i * 2)).collect::<Option<Vec<u16>>>()?;
    if key.last() == Some(&0) {
        key.pop();
    }
    let is_key = !key.is_empty() && key.iter().all(|unit| (0x20..0x7f).contains(unit));
    is_key.then(|| String::from_utf16_lossy(&key))
}

impl Embedded {
    pub fn json(&self, stores: &Stores, out: &mut String, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<()> {
        match self {
            Embedded::Data(object) => object.json(stores, out, media, budget)?,
            Embedded::Link(link) => {
                let _ = write!(out, ",\"data\":{{\"flags\":{},\"format\":{},\"link\":[", link.flags, link.format);
                quote(&link.reference, out);
                let _ = write!(out, ",{}]}}", link.item);
            }
            Embedded::Camera(cells) => {
                out.push_str(",\"camera\":");
                match cells {
                    Some(cells) => quote(cells, out),
                    None => out.push_str("null"),
                }
            }
        }
        Ok(())
    }
}

impl Object {
    /// `,"data":{...}`, and the bytes go to `media`
    fn json(&self, stores: &Stores, out: &mut String, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<()> {
        let file = self.data(stores, budget)?;
        let _ = write!(out, ",\"data\":{{\"flags\":{},\"format\":{},\"class\":", self.flags, self.format);
        if self.class.is_empty() && file.is_some() {
            quote(&self.class_inside(stores).unwrap_or_default(), out);
        } else {
            quote(&self.class, out);
        }
        for (name, reference) in [("cell", &self.cell), ("range", &self.range), ("license", &self.license)] {
            if let Some(reference) = reference {
                let _ = write!(out, ",\"{name}\":");
                match reference {
                    Some(text) => quote(text, out),
                    None => out.push_str("null"),
                }
            }
        }
        if let Some((program, data)) = file {
            let _ = write!(out, ",\"file\":{},\"program\":\"", media.len());
            for byte in program {
                let _ = write!(out, "{byte:02x}");
            }
            out.push('"');
            media.push(Medium { extension: "bin", data });
        }
        out.push('}');
        Ok(())
    }

    /// The name of the program from the document itself: LibreOffice does not write it anywhere else.
    /// MS-OLEDS 2.3.8
    fn class_inside(&self, stores: &Stores) -> Option<String> {
        const LONGEST: usize = 0x28;
        const NAMES: usize = 28;
        let Place::Folder(number) = self.place else {
            return None;
        };
        let container = stores.container?;
        let folder = stores.folder(number)?;
        let entry = container.folder(folder).find(|entry| entry.name == "\u{1}CompObj" && !entry.is_folder())?;
        let data = container.read(entry);
        // the name for the user, and the format of the clipboard, that is a number or a name
        let user = u32_at(&data, NAMES)? as usize;
        let mut at = user.checked_add(NAMES + 4)?;
        let size = u32_at(&data, at)?;
        at = at.checked_add(4 + if size >= 0xffff_fffe { 4 } else { size as usize })?;
        let size = (u32_at(&data, at)? as usize).checked_sub(1).filter(|size| *size < LONGEST)?;
        let name = data.get(at + 4..at + 4 + size)?;
        name.iter().all(u8::is_ascii_graphic).then(|| name.iter().map(|byte| char::from(*byte)).collect())
    }

    /// The number of the program and all the data, or nothing if they are not whole
    fn data(&self, stores: &Stores, budget: &mut Budget) -> Result<Option<([u8; 16], Vec<u8>)>> {
        let Some(container) = stores.container else {
            return Ok(None);
        };
        match self.place {
            Place::Folder(number) => {
                let Some(folder) = stores.folder(number).filter(|_| !stores.broken.borrow().contains(&number)) else {
                    return Ok(None);
                };
                let mut program = [0; 16];
                program.copy_from_slice(&folder.about[..16]);
                let data = file_of(container, folder, true, budget)?;
                if data.is_none() {
                    stores.broken.borrow_mut().insert(number);
                }
                Ok(data.map(|data| (program, data)))
            }
            Place::Controls(from, size) => {
                let all = match stores.controls.get() {
                    Some(all) => all,
                    None => {
                        let all = container.find("Ctls").filter(|entry| !entry.is_folder()).map(|entry| container.read(entry).into_owned());
                        budget.spend(all.as_ref().map_or(0, Vec::len))?;
                        stores.controls.get_or_init(|| all.unwrap_or_default())
                    }
                };
                let Some(data) = from.checked_add(size).and_then(|to| all.get(from..to)) else {
                    return Ok(None);
                };
                let Some(program) = data.first_chunk::<16>() else {
                    return Ok(None);
                };
                budget.spend(size)?;
                Ok(Some((*program, data.to_vec())))
            }
        }
    }
}
