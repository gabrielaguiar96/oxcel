//! The pictures and shapes of an .xls: OfficeArt records (MS-ODRAW), which are boxes in boxes. The
//! workbook has all the pictures, and each sheet has its shapes. The OBJ and TXO records of Excel
//! say more about them, and each comes where the box that it belongs to ends.
//!
//! lib/xls/drawing.js gets the shapes with the numbers of the file.
use crate::kinds::*;
use crate::xls::{link_target, need, Budget};
use crate::xls_controls::{control, is_control};
use crate::xls_embedded::{embedded, Embedded, Stores};
use crate::xls_cfb::{u16_at, u32_at};
use crate::xls_formula::{decode, Context};
use crate::xls_old_objects::{is_old, OldObjects};
use crate::xls_parts;
use crate::xls_records::Record;
use crate::xls_text::{hex, quote, utf16};
use flate2::{Decompress, FlushDecompress, Status};
use std::fmt::Write;

/// About what a shape needs in JavaScript
pub const SHAPE_SIZE: usize = 2000;
/// groups in groups. Nobody makes so many, and JSON.parse must not run out of stack
pub const MAX_DEPTH: usize = 100;
/// what a number in a list of a shape takes in the end, with the strings on the way to it
pub const NUMBER_SIZE: usize = 256;
/// the same for a line of its text, and for a part of the text with a font of its own
pub const LINE_SIZE: usize = 1400;
pub const RUN_SIZE: usize = 2500;

/// the property with what Excel 2007 says about the shape
const PACKAGE: u16 = 0x03a9;

const CONTAINER: u16 = 15;

struct Atom<'a> {
    /// 15 is a box with others in it
    version: u16,
    instance: u16,
    kind: u16,
    data: &'a [u8],
    /// where it ends, in all the bytes
    end: usize,
    /// it says that it has more
    is_cut: bool,
}

/// The records in a box. The last one may be cut
struct Atoms<'a> {
    bytes: &'a [u8],
    at: usize,
    base: usize,
}

impl<'a> Atoms<'a> {
    fn of(bytes: &'a [u8]) -> Self {
        Atoms { bytes, at: 0, base: 0 }
    }

    fn inside(atom: &Atom<'a>) -> Self {
        Atoms {
            bytes: atom.data,
            at: 0,
            base: atom.end - atom.data.len(),
        }
    }
}

impl<'a> Iterator for Atoms<'a> {
    type Item = Atom<'a>;

    fn next(&mut self) -> Option<Atom<'a>> {
        let (head, kind) = (u16_at(self.bytes, self.at)?, u16_at(self.bytes, self.at + 2)?);
        let size = u32_at(self.bytes, self.at + 4)? as usize;
        let from = self.at + 8;
        let end = from.saturating_add(size).min(self.bytes.len());
        self.at = end;
        Some(Atom {
            version: head & 15,
            instance: head >> 4,
            kind,
            data: self.bytes.get(from..end)?,
            end: self.base + end,
            is_cut: end - from < size,
        })
    }
}

/// If there is something, and it does not start with a box, or that says that there should be more
pub fn is_cut(bytes: &[u8]) -> bool {
    let mut at = 0;
    while at < bytes.len() {
        let (Some(kind), Some(size)) = (u16_at(bytes, at + 2), u32_at(bytes, at + 4)) else {
            // some bytes after the last one mean nothing
            return at == 0;
        };
        at = at.saturating_add(8 + size as usize);
        if kind < 0xf000 || at > bytes.len() {
            return true;
        }
    }
    false
}

pub struct Medium {
    /// nothing if it is a kind that oxcel does not know, or if it is damaged
    pub extension: &'static str,
    pub data: Vec<u8>,
}

/// All the pictures of the workbook. A shape has the number of one, from 1.
/// If it `is_strict`, one with less than it says is damaged
pub fn media(bytes: &[u8], is_strict: bool, budget: &mut Budget) -> Result<Vec<Medium>> {
    let mut media = Vec::new();
    for group in Atoms::of(bytes).filter(|atom| atom.kind == 0xf000) {
        for store in Atoms::inside(&group).filter(|atom| atom.kind == 0xf001) {
            for entry in Atoms::inside(&store) {
                budget.spend(200)?;
                let is_cut = is_strict && entry.is_cut;
                let picture = if entry.kind == 0xf007 {
                    let name = usize::from(entry.data.get(33).copied().unwrap_or(0));
                    Atoms::of(entry.data.get(36 + name..).unwrap_or(b"")).next()
                } else {
                    Some(entry)
                };
                let medium = match picture {
                    Some(picture) if is_cut || is_strict && picture.is_cut => None,
                    Some(picture) => medium(&picture, budget)?,
                    None => None,
                };
                media.push(medium.unwrap_or(Medium {
                    extension: "",
                    data: Vec::new(),
                }));
            }
        }
    }
    Ok(media)
}

fn medium(atom: &Atom, budget: &mut Budget) -> Result<Option<Medium>> {
    // one id, or two
    let ids = if atom.instance & 1 != 0 { 32 } else { 16 };
    let Some(rest) = atom.data.get(ids..) else {
        return Ok(None);
    };
    let extension = match atom.kind {
        0xf01a => "emf",
        0xf01b => "wmf",
        0xf01c => "pict",
        0xf01d | 0xf02a => "jpeg",
        0xf01e => "png",
        0xf01f => "bmp",
        0xf029 => "tiff",
        _ => return Ok(None),
    };
    if atom.kind > 0xf01c {
        let Some(data) = rest.get(1..) else {
            return Ok(None);
        };
        budget.spend(data.len())?;
        let data = if extension == "bmp" { bitmap(data) } else { Some(data.to_vec()) };
        return Ok(data.map(|data| Medium { extension, data }));
    }
    let Some((head, packed)) = rest.split_at_checked(34) else {
        return Ok(None);
    };
    let mut data = match extension {
        "wmf" => placeable(head),
        // the first bytes of the file have nothing in them
        "pict" => vec![0; 512],
        _ => Vec::new(),
    };
    if head[32] == 0xfe {
        budget.spend(packed.len())?;
        data.extend_from_slice(packed);
    } else if !unpack(packed, &mut data, budget)? {
        return Ok(None);
    }
    Ok(Some(Medium { extension, data }))
}

/// False if it is damaged
fn unpack(packed: &[u8], out: &mut Vec<u8>, budget: &mut Budget) -> Result<bool> {
    let mut block = vec![0; (packed.len() * 4).clamp(1 << 10, 64 << 10)];
    let mut inflate = Decompress::new(true);
    loop {
        let (used, made) = (inflate.total_in(), inflate.total_out());
        let rest = packed.get(used as usize..).unwrap_or(b"");
        let status = inflate.decompress(rest, &mut block, FlushDecompress::None);
        let new = &block[..(inflate.total_out() - made) as usize];
        budget.spend(new.len())?;
        out.extend_from_slice(new);
        match status {
            Ok(Status::StreamEnd) => return Ok(true),
            Ok(_) if inflate.total_in() > used || !new.is_empty() => {}
            _ => return Ok(false),
        }
    }
}

/// The start of a .bmp, that the picture in a workbook does not have
pub fn bitmap(data: &[u8]) -> Option<Vec<u8>> {
    let head = u32_at(data, 0)? as usize;
    let colors = match head {
        12 => {
            let bits = u16_at(data, 10)?;
            if bits <= 8 { 3 << bits } else { 0 }
        }
        _ => {
            let (bits, compression) = (u16_at(data, 14)?, u32_at(data, 16)?);
            let used = u32_at(data, 32)? as usize;
            let count = if used == 0 && bits <= 8 { 1 << bits } else { used };
            // where each color is in a pixel
            let masks = if head == 40 && compression == 3 { 12 } else { 0 };
            count.checked_mul(4)?.checked_add(masks)?
        }
    };
    let start = head.checked_add(colors)?;
    if start > data.len() {
        return None;
    }
    let mut out = b"BM".to_vec();
    out.extend((data.len() as u32 + 14).to_le_bytes());
    out.extend([0; 4]);
    out.extend((start as u32 + 14).to_le_bytes());
    out.extend_from_slice(data);
    Some(out)
}

/// The start of a .wmf with the size of the picture
fn placeable(head: &[u8]) -> Vec<u8> {
    let bounds = |at: usize| u32_at(head, 4 + at * 4).unwrap_or(0) as i32;
    let size = |at: usize| f64::from(u32_at(head, 20 + at * 4).unwrap_or(0));
    let mut words = vec![0xcdd7, 0x9ac6, 0];
    words.extend((0..4).map(|at| bounds(at).clamp(-0x8000, 0x7fff) as i16 as u16));
    // how many units an inch has. The size is in EMU
    let width = f64::from(bounds(2)) - f64::from(bounds(0));
    let inch = if size(0) > 0.0 { (width.abs() * 914_400.0 / size(0)).round() } else { 0.0 };
    words.push(if (1.0..=65535.0).contains(&inch) { inch as u16 } else { 1440 });
    words.extend([0, 0]);
    words.push(words.iter().fold(0, |sum, word| sum ^ word));
    words.into_iter().flat_map(u16::to_le_bytes).collect()
}

/// The background of a sheet
pub fn background(record: &Record, budget: &mut Budget) -> Result<Option<Medium>> {
    // 14 is in the form of the system that wrote it
    if record.u16(0) != Some(9) {
        return Ok(None);
    }
    let bytes = record.whole(8);
    budget.spend(bytes.len())?;
    Ok(bitmap(&bytes).map(|data| Medium { extension: "bmp", data }))
}

struct Object {
    kind: u16,
    id: u16,
    flags: u16,
    /// what else there is of Excel about it, like a formula or the data of a control
    has: Vec<u16>,
    /// what runs after a click on it
    action: Option<String>,
    /// what else a button, a list or another control has, as JSON
    control: Option<String>,
    /// a document of another program, or an ActiveX control
    embedded: Option<Embedded>,
}

struct Text {
    flags: u16,
    rotation: u16,
    /// what a button of a dialog does, and the letter of a control
    button: [u16; 2],
    text: String,
    /// a position and a font
    runs: Vec<u16>,
    /// the cell that the text is from, or nothing if it is not known
    link: Option<Option<String>>,
}

/// The drawing of a sheet
#[derive(Default)]
pub struct Drawing {
    bytes: Vec<u8>,
    objects: Vec<(usize, Object)>,
    texts: Vec<(usize, Text)>,
    /// those of Excel 5.0, that has no drawing
    pub old: OldObjects,
    /// the number of the last object
    last: Option<i32>,
    /// how many objects do not have all that they should
    pub cut: usize,
}

impl Drawing {
    pub fn add(&mut self, record: &Record, budget: &mut Budget) -> Result<()> {
        self.bytes.extend_from_slice(record.data);
        budget.spend(record.data.len())?;
        self.go_on(record.more(), budget)
    }

    /// Excel does not start a new record for the drawing if it is long: it goes on after another one
    pub fn go_on(&mut self, more: &[&[u8]], budget: &mut Budget) -> Result<()> {
        for data in more {
            budget.spend(data.len())?;
            self.bytes.extend_from_slice(data);
        }
        Ok(())
    }

    pub fn object(&mut self, context: &Context, record: &Record, stores: &Stores, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<()> {
        if !context.is_biff8 || is_old(record) {
            self.old.add(context, record, stores, media, budget)?;
            self.last = Some(self.old.number());
            return Ok(());
        }
        budget.spend(64)?;
        let mut object = Object {
            kind: need(record.u16(4), "a shape is cut")?,
            id: need(record.u16(6), "a shape is cut")?,
            flags: need(record.u16(8), "a shape is cut")?,
            has: Vec::new(),
            action: None,
            control: None,
            embedded: None,
        };
        let mut used = 0;
        if is_control(object.kind) {
            let (json, more) = control(context, record, budget)?;
            object.control = Some(json);
            used = more;
        }
        const PICTURE: u16 = 8;
        if object.kind == PICTURE {
            object.embedded = embedded(context, record, budget)?;
        }
        let mut at = 0;
        while let (Some(kind), Some(size)) = (record.u16(at), record.u16(at + 2)) {
            // a list has a size that is not true, and it is the last one
            if kind == 0 || object.has.len() == 32 {
                break;
            }
            object.has.push(kind);
            if kind == 4 && object.action.is_none() {
                object.action = formula(context, record, at + 4, budget)?;
            }
            at += 4 + usize::from(size);
            // a list goes on in other records, and says something else
            if at > record.data.len() && kind != 0x13 {
                self.cut += 1;
            }
        }
        self.last = Some(self.objects.len() as i32);
        self.objects.push((self.bytes.len(), object));
        self.go_on(&record.more()[used..], budget)
    }

    pub fn is_cut(&self) -> bool {
        // the box of a sheet comes first
        is_cut(&self.bytes) || u16_at(&self.bytes, 2).is_some_and(|kind| kind != 0xf002)
    }

    /// One that is damaged. A chart after it is not that of the one before
    pub fn lose_object(&mut self, more: &[&[u8]], budget: &mut Budget) -> Result<()> {
        self.last = None;
        self.go_on(more, budget)
    }

    /// The number of the last one, that a chart after it has too. No other has it
    pub fn last_object(&self) -> i32 {
        self.last.unwrap_or(-1)
    }

    /// how many there are of Excel 97, also if no shape has them
    pub fn count(&self) -> usize {
        self.objects.len()
    }

    pub fn text(&mut self, context: &Context, record: &Record, budget: &mut Budget) -> Result<()> {
        let what = "the text of a shape is cut";
        let count = usize::from(need(record.u16(10), what)?);
        let runs = usize::from(need(record.u16(12), what)?);
        let mut text = Text {
            flags: need(record.u16(0), what)?,
            rotation: need(record.u16(2), what)?,
            button: [need(record.u16(4), what)?, need(record.u16(6), what)?],
            text: String::new(),
            runs: Vec::new(),
            link: match record.u16(16) {
                None | Some(0) => None,
                Some(_) => Some(formula(context, record, 18, budget)?),
            },
        };
        let mut used = 0;
        if count > 0 {
            // the text starts in the next record, and the fonts in one more
            let mut reader = record.reader(record.data.len());
            need(reader.next_record(), what)?;
            let flags = need(reader.u8(), what)?;
            need(reader.wide(count, flags & 1 != 0, &mut text.text), what)?;
            let lines = text.text.bytes().filter(|byte| matches!(byte, b'\n' | b'\r')).count();
            budget.spend(text.text.len() + lines * LINE_SIZE + runs / 8 * RUN_SIZE)?;
            for _ in 0..runs / 8 {
                text.runs.push(need(reader.u16(), what)?);
                text.runs.push(need(reader.u16(), what)?);
                need(reader.skip(4), what)?;
            }
            used = record.more().len() - reader.left();
        }
        budget.spend(64)?;
        self.texts.push((self.bytes.len(), text));
        self.go_on(&record.more()[used..], budget)
    }

    /// If there is something, and it is not a whole drawing of a sheet. For the pictures of a header, that
    /// have no other record
    pub fn is_damaged(&self) -> bool {
        let is_sheet = |atom: &Atom| atom.kind == 0xf002 && Atoms::inside(atom).any(|atom| atom.kind == 0xf003);
        !self.bytes.is_empty() && !Atoms::of(&self.bytes).any(|atom| !atom.is_cut && is_sheet(&atom))
    }

    /// The shapes as JSON. The pictures in what Excel 2007 says about them go to `media`
    pub fn json(&mut self, stores: &Stores, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<String> {
        let mut out = String::from("[");
        for sheet in Atoms::of(&self.bytes).filter(|atom| atom.kind == 0xf002) {
            for group in Atoms::inside(&sheet).filter(|atom| atom.kind == 0xf003) {
                // the first one is the sheet itself
                for atom in Atoms::inside(&group).skip(1) {
                    self.shape(&atom, 0, &mut out, stores, media, budget)?;
                }
            }
        }
        let old = self.old.finish();
        if !old.is_empty() {
            if !out.ends_with('[') {
                out.push(',');
            }
            out.push_str(old);
        }
        out.push(']');
        Ok(out)
    }

    /// The lines that hold on to other shapes, six numbers for each: this rule, where the line
    /// starts, where it ends, the line, and the point of each of the two shapes
    pub fn connections(&self, budget: &mut Budget) -> Result<String> {
        let mut out = String::from("[");
        for sheet in Atoms::of(&self.bytes).filter(|atom| atom.kind == 0xf002) {
            for solver in Atoms::inside(&sheet).filter(|atom| atom.kind == 0xf005) {
                for rule in Atoms::inside(&solver).filter(|atom| atom.kind == 0xf012 && atom.data.len() >= 24) {
                    budget.spend(200)?;
                    for number in rule.data[..24].chunks_exact(4) {
                        let comma = if out.ends_with('[') { "" } else { "," };
                        let _ = write!(out, "{comma}{}", u32::from_le_bytes([number[0], number[1], number[2], number[3]]));
                    }
                }
            }
        }
        out.push(']');
        Ok(out)
    }

    fn shape(
        &self,
        atom: &Atom,
        depth: usize,
        out: &mut String,
        stores: &Stores,
        media: &mut Vec<Medium>,
        budget: &mut Budget,
    ) -> Result<()> {
        if atom.version != CONTAINER || !matches!(atom.kind, 0xf003 | 0xf004) {
            return Ok(());
        }
        budget.spend(SHAPE_SIZE)?;
        if !out.ends_with('[') {
            out.push(',');
        }
        out.push('{');
        if atom.kind == 0xf004 {
            self.parts(atom, out, stores, media, budget)?;
            out.push('}');
            return Ok(());
        }
        let mut children = Atoms::inside(atom);
        if let Some(own) = children.next().filter(|own| own.kind == 0xf004) {
            self.parts(&own, out, stores, media, budget)?;
            out.push(',');
        }
        out.push_str("\"children\":[");
        if depth < MAX_DEPTH {
            for child in children {
                self.shape(&child, depth + 1, out, stores, media, budget)?;
            }
            out.push_str("]}");
        } else {
            out.push_str("],\"isCut\":true}");
        }
        Ok(())
    }

    fn parts(
        &self,
        atom: &Atom,
        out: &mut String,
        stores: &Stores,
        media: &mut Vec<Medium>,
        budget: &mut Budget,
    ) -> Result<()> {
        let from = out.len();
        let mut kind = None;
        out.push_str("\"props\":[");
        for atom in Atoms::inside(atom).filter(|atom| is_properties(atom.kind)) {
            // a point of a shape is a few bytes here, and some lines of XML in the new file
            budget.spend(properties(&atom, out) * NUMBER_SIZE)?;
        }
        out.push(']');
        for part in Atoms::inside(atom) {
            let words = || part.data.chunks_exact(2).map(|b| u16::from_le_bytes([b[0], b[1]]));
            let numbers = || part.data.chunks_exact(4).map(|b| i32::from_le_bytes([b[0], b[1], b[2], b[3]]));
            match part.kind {
                0xf009 => add(out, "group", numbers().take(4)),
                0xf00a => {
                    let _ = write!(out, ",\"preset\":{}", part.instance);
                    add(out, "shape", numbers().take(2));
                }
                0xf00f => add(out, "child", numbers().take(4)),
                0xf010 => add(out, "anchor", words().take(9)),
                0xf011 => kind = self.object_at(part.end, out, stores, media, budget)?,
                0xf00d => self.text_at(part.end, out),
                _ => {}
            }
            budget.spend(8)?;
        }
        budget.spend(out.len() - from)?;
        // a chart, a control and a comment have more in other places
        if !matches!(kind, Some(5 | 7 | 0x0b..=0x14 | 0x19)) {
            let more = Atoms::inside(atom)
                .filter(|atom| is_properties(atom.kind))
                .find_map(|atom| Properties::of(&atom).find(|one| one.id == PACKAGE).and_then(|one| one.data));
            let start = out.len();
            out.push_str(",\"package\":");
            if !more.map_or(Ok(false), |bytes| xls_parts::package(bytes, out, media, budget))? {
                out.truncate(start);
            }
        }
        Ok(())
    }

    fn object_at(
        &self,
        end: usize,
        out: &mut String,
        stores: &Stores,
        media: &mut Vec<Medium>,
        budget: &mut Budget,
    ) -> Result<Option<u16>> {
        let Ok(at) = self.objects.binary_search_by_key(&end, |object| object.0) else {
            return Ok(None);
        };
        let object = &self.objects[at].1;
        let _ = write!(out, ",\"object\":{at},\"kind\":{},\"id\":{},\"flags\":{}", object.kind, object.id, object.flags);
        add(out, "has", object.has.iter());
        if let Some(action) = &object.action {
            out.push_str(",\"action\":");
            quote(action, out);
        }
        if let Some(control) = &object.control {
            out.push_str(",\"control\":");
            out.push_str(control);
        }
        if let Some(embedded) = &object.embedded {
            embedded.json(stores, out, media, budget)?;
        }
        Ok(Some(object.kind))
    }

    fn text_at(&self, end: usize, out: &mut String) {
        if let Ok(at) = self.texts.binary_search_by_key(&end, |text| text.0) {
            let text = &self.texts[at].1;
            out.push_str(",\"text\":");
            quote(&text.text, out);
            let _ = write!(out, ",\"textFlags\":{},\"textRotation\":{}", text.flags, text.rotation);
            if text.button != [0, 0] {
                add(out, "button", text.button.iter());
            }
            add(out, "runs", text.runs.iter());
            if let Some(link) = &text.link {
                out.push_str(",\"link\":");
                match link {
                    Some(link) => quote(link, out),
                    None => out.push_str("null"),
                }
            }
        }
    }
}

/// A formula that is only a cell or a name. It has its size before it
pub fn formula(context: &Context, record: &Record, at: usize, budget: &mut Budget) -> Result<Option<String>> {
    let size = usize::from(record.u16(at).unwrap_or(0) & 0x7fff);
    let Some(tokens) = record.data.get(at + 6..at + 6 + size) else {
        return Ok(None);
    };
    let text = decode(context, tokens, b"", (0, 0)).ok();
    budget.spend(text.as_ref().map_or(0, String::len))?;
    Ok(text)
}

/// How the shapes of all the sheets look if they do not say it themselves
pub fn usual(bytes: &[u8], budget: &mut Budget) -> Result<String> {
    let mut out = String::from("[");
    for group in Atoms::of(bytes).filter(|atom| atom.kind == 0xf000) {
        for atom in Atoms::inside(&group).filter(|atom| is_properties(atom.kind)) {
            // each shape gets them all, so a long list here would be there once for each of them
            for Property { id, value, .. } in Properties::of(&atom).filter(|one| one.data.is_none()) {
                let comma = if out.ends_with('[') { "" } else { "," };
                let _ = write!(out, "{comma}[{id},{}]", value as i32);
            }
        }
    }
    out.push(']');
    budget.spend(out.len())?;
    Ok(out)
}

fn add<T: std::fmt::Display>(out: &mut String, name: &str, numbers: impl Iterator<Item = T>) {
    let _ = write!(out, ",\"{name}\":[");
    for (i, number) in numbers.enumerate() {
        let _ = write!(out, "{}{number}", if i > 0 { "," } else { "" });
    }
    out.push(']');
}

/// The properties of the area of a chart, as those of a shape: `[properties, picture]`
pub fn looks(bytes: &[u8], out: &mut String, budget: &mut Budget) -> Result<()> {
    let mut picture = None;
    out.push_str("[[");
    for atom in Atoms::of(bytes).filter(|atom| is_properties(atom.kind)) {
        properties(&atom, out);
        if picture.is_none() {
            picture = filled_with(&atom, budget)?;
        }
    }
    match picture {
        Some(Medium { extension, data }) => {
            budget.spend(data.len() * 2)?;
            let _ = write!(out, "],{{\"extension\":\"{extension}\",\"data\":\"");
            hex(&data, out);
            out.push_str("\"}]");
        }
        None => out.push_str("]]"),
    }
    Ok(())
}

/// The picture in the properties of an area
fn filled_with(atom: &Atom, budget: &mut Budget) -> Result<Option<Medium>> {
    let Some(data) = Properties::of(atom).find(|property| property.id == 0x0186).and_then(|property| property.data) else {
        return Ok(None);
    };
    // alone, or in the entry of a list
    let Some(entry) = Atoms::of(data).next() else {
        return Ok(None);
    };
    if entry.kind != 0xf007 {
        return medium(&entry, budget);
    }
    let inside = entry.data.get(36..).unwrap_or(b"");
    Atoms::of(inside).next().map_or(Ok(None), |atom| medium(&atom, budget))
}

fn is_properties(kind: u16) -> bool {
    matches!(kind, 0xf00b | 0xf121 | 0xf122)
}

struct Property<'a> {
    id: u16,
    value: u32,
    /// if it needs more than a number
    data: Option<&'a [u8]>,
}

/// All the numbers come first, and then what does not fit in one
struct Properties<'a> {
    table: std::slice::ChunksExact<'a, u8>,
    more: &'a [u8],
}

impl<'a> Properties<'a> {
    fn of(atom: &Atom<'a>) -> Self {
        let count = usize::from(atom.instance).min(atom.data.len() / 6);
        let (table, more) = atom.data.split_at(count * 6);
        Properties {
            table: table.chunks_exact(6),
            more,
        }
    }
}

impl<'a> Iterator for Properties<'a> {
    type Item = Property<'a>;

    fn next(&mut self) -> Option<Property<'a>> {
        let property = self.table.next()?;
        let id = u16::from_le_bytes([property[0], property[1]]);
        let value = u32::from_le_bytes([property[2], property[3], property[4], property[5]]);
        let mut data = None;
        if id & 0x8000 != 0 {
            let mut size = value as usize;
            // the size of a list may be without the six bytes at its start
            if is_list(id & 0x3fff) && size > 0 && List::of(self.more).is_some_and(|list| list.size() == size) {
                size += 6;
            }
            let own;
            (own, self.more) = self.more.split_at(size.min(self.more.len()));
            data = Some(own);
        }
        Some(Property { id: id & 0x3fff, value, data })
    }
}

/// The points of a shape and how they are joined, where another line can hold on to it, how it may
/// be changed, its formulas, where its text is, the colors, the parts of a line, and what is around it
fn is_list(id: u16) -> bool {
    matches!(id, 0x0145 | 0x0146 | 0x0151 | 0x0152 | 0x0155..=0x0157 | 0x0197 | 0x01cf | 0x0383)
}

struct List<'a> {
    count: usize,
    each: usize,
    data: &'a [u8],
}

impl<'a> List<'a> {
    fn of(bytes: &'a [u8]) -> Option<Self> {
        // 0xfff0 is for numbers of eight bytes without the last four
        let each = match u16_at(bytes, 4)? {
            0xfff0 => 4,
            each => usize::from(each),
        };
        Some(List {
            count: usize::from(u16_at(bytes, 0)?),
            each,
            data: &bytes[6..],
        })
    }

    fn size(&self) -> usize {
        self.count * self.each
    }

    /// All its numbers, each of `part` bytes
    fn numbers(&self, part: usize) -> impl Iterator<Item = i32> + 'a {
        let data = &self.data[..self.size().min(self.data.len())];
        data.chunks_exact(part).map(move |number| match *number {
            [a, b] => i32::from(i16::from_le_bytes([a, b])),
            [a, b, c, d] => i32::from_le_bytes([a, b, c, d]),
            _ => 0,
        })
    }
}

/// How a shape looks: `[number, value]`, where some values are texts or lists. It goes on with a list
/// The properties as `[number, value]`, and how many numbers are in the lists
fn properties(atom: &Atom, out: &mut String) -> usize {
    let mut count = 0;
    for Property { id, value, data } in Properties::of(atom) {
        let comma = if out.ends_with('[') { "" } else { "," };
        let _ = write!(out, "{comma}[{id},");
        let Some(data) = data else {
            let _ = write!(out, "{}]", value as i32);
            continue;
        };
        let mut list = |out: &mut String, sizes: &[(usize, usize)]| {
            let list = List::of(data).unwrap_or(List { count: 0, each: 0, data: b"" });
            let part = sizes.iter().find(|(each, _)| *each == list.each).map(|(_, part)| *part);
            let Some(part) = part else {
                return out.push_str(if list.count == 0 { "[]" } else { "null" });
            };
            out.push('[');
            for (i, number) in list.numbers(part).enumerate() {
                let _ = write!(out, "{}{number}", if i > 0 { "," } else { "" });
                count += 1;
            }
            out.push(']');
        };
        match id {
            // the words of WordArt and its font, the pattern, and the name, the text for the blind and the tip
            0x00c0 | 0x00c5 | 0x0105 | 0x0187 | 0x0380 | 0x0381 | 0x038d => {
                let mut text = String::new();
                utf16(data, &mut text);
                quote(text.trim_end_matches('\0'), out);
            }
            // the points of a shape, two numbers for each
            0x0145 => list(out, &[(4, 2), (8, 4)]),
            // how to join them, and the parts of a line
            0x0146 => list(out, &[(2, 2)]),
            0x01cf => list(out, &[(4, 4)]),
            // the formulas for its points, four numbers for each
            0x0156 => list(out, &[(8, 2)]),
            // the colors of a gradient
            0x0197 => {
                out.push('"');
                hex(data, out);
                out.push('"');
            }
            // where a click on it goes
            0x0382 => match link_target(&mut Record::of(data).reader(20)) {
                Some(target) => quote(&target, out),
                None => out.push_str("null"),
            },
            _ => out.push_str("null"),
        }
        out.push(']');
    }
    count
}
