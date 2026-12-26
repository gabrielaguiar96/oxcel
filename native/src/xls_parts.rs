//! What Excel 2007 and later put in the drawing of an .xls: for each shape, a small package with the
//! same shape as an .xlsx has it. The old properties cannot say all that one of them has.
//!
//! lib/xls/shape-parts.js decides if it can be used. If not, there are the old properties.
use crate::kinds::*;
use crate::read::decode;
use crate::xls::Budget;
use crate::xls_drawing::Medium;
use crate::xls_text::quote;
use crate::zip::{self, Entry};
use memchr::memmem;
use std::fmt::Write;

/// a shape has some thousand bytes, and more if its text is long
const MAX_XML: usize = 1 << 20;
const MAX_ENTRIES: usize = 256;
const MAX_RELS: usize = 1000;
/// what a tag and a byte of the XML need in JavaScript
const TAG_SIZE: usize = 900;
const BYTE_SIZE: usize = 20;

const TYPES: &str = "http://schemas.microsoft.com/office/2006/relationships/";

struct Rel {
    id: String,
    /// without what comes before the last slash
    kind: String,
    kind_start: String,
    target: String,
    is_external: bool,
}

/// The value of an attribute in a tag that Excel wrote
fn attribute(tag: &[u8], name: &str) -> Option<String> {
    let start = memmem::find(tag, format!(" {name}=\"").as_bytes())? + name.len() + 3;
    let size = memchr::memchr(b'"', &tag[start..])?;
    decode(&tag[start..start + size]).ok().map(|text| text.into_owned())
}

/// Nothing if there is something unusual
fn relations(xml: &[u8]) -> Option<Vec<Rel>> {
    let mut rels = Vec::new();
    for start in memmem::find_iter(xml, b"<Relationship ") {
        let end = start + memchr::memchr(b'>', &xml[start..])?;
        let tag = &xml[start..end];
        let kind = attribute(tag, "Type")?;
        let (before, last) = kind.split_at(kind.rfind('/')? + 1);
        if rels.len() == MAX_RELS {
            return None;
        }
        rels.push(Rel {
            id: attribute(tag, "Id")?,
            kind: last.to_string(),
            kind_start: before.to_string(),
            target: attribute(tag, "Target")?,
            is_external: attribute(tag, "TargetMode").is_some_and(|mode| mode == "External"),
        });
    }
    Some(rels)
}

/// The name of a file that another one in `folder` uses
fn name_of(folder: &str, target: &str) -> String {
    if let Some(name) = target.strip_prefix('/') {
        return name.to_string();
    }
    let mut parts: Vec<&str> = folder.split('/').filter(|part| !part.is_empty()).collect();
    for part in target.split('/') {
        match part {
            ".." => {
                parts.pop();
            }
            "." => {}
            part => parts.push(part),
        }
    }
    parts.join("/")
}

/// Nothing if it is not there, is too long or is damaged
fn unpack(entries: &[Entry], name: &str, max: usize, budget: &mut Budget) -> Result<Option<Vec<u8>>> {
    let Some(entry) = entries.iter().find(|entry| entry.name == name).filter(|entry| entry.size <= max) else {
        return Ok(None);
    };
    budget.spend(entry.size)?;
    match entry.unpack() {
        Ok(bytes) => Ok(Some(bytes).filter(|bytes| entry.is_same(bytes))),
        Err(Fail::Refused(_)) => Ok(None),
        Err(fail) => Err(fail),
    }
}

fn extension_of(name: &str) -> Option<&'static str> {
    let (_, extension) = name.rsplit_once('.')?;
    Some(match extension.to_ascii_lowercase().as_str() {
        "png" => "png",
        "jpg" | "jpeg" => "jpeg",
        "gif" => "gif",
        "bmp" => "bmp",
        "tif" | "tiff" => "tiff",
        "emf" => "emf",
        "wmf" => "wmf",
        "svg" => "svg",
        // the picture before an effect of Excel 2010
        "wdp" => "wdp",
        _ => return None,
    })
}

/// `{"type", "xml", "rels": [[id, target of a link or place of a picture in `media`]]}`, with a third
/// thing for a picture that only an effect uses. False if
/// it has no shape that oxcel can use, and only the type `other` if it is for something else
pub fn package(bytes: &[u8], out: &mut String, media: &mut Vec<Medium>, budget: &mut Budget) -> Result<bool> {
    // there may be something after it
    let Some(end) = memmem::rfind(bytes, b"PK\x05\x06").map(|at| at + 22).filter(|end| *end <= bytes.len()) else {
        return Ok(false);
    };
    let end = end + usize::from(u16::from_le_bytes([bytes[end - 2], bytes[end - 1]]));
    let Some(Ok(entries)) = bytes.get(..end).map(zip::list) else {
        return Ok(false);
    };
    if entries.len() > MAX_ENTRIES {
        return Ok(false);
    }
    let Some(root) = unpack(&entries, "_rels/.rels", MAX_XML, budget)? else {
        return Ok(false);
    };
    let Some(rels) = relations(&root) else {
        return Ok(false);
    };
    // a picture that comes from another program has here what was in the clipboard
    if rels.iter().all(|rel| rel.kind_start != TYPES) {
        out.push_str("{\"type\":\"other\"}");
        return Ok(true);
    }
    let is_shape = |rel: &Rel| rel.kind_start == TYPES && matches!(rel.kind.as_str(), "shapeXml" | "connectorXml" | "pictureXml");
    let Some(main) = rels.into_iter().find(is_shape) else {
        return Ok(false);
    };
    let name = name_of("", &main.target);
    let Some(xml) = unpack(&entries, &name, MAX_XML, budget)? else {
        return Ok(false);
    };
    let Ok(xml) = std::str::from_utf8(&xml) else {
        return Ok(false);
    };
    let tags = memchr::memchr_iter(b'<', xml.as_bytes()).count();
    budget.spend(tags * TAG_SIZE + xml.len() * BYTE_SIZE)?;

    let (folder, file) = name.rsplit_once('/').unwrap_or(("", &name));
    let rels = match unpack(&entries, &name_of(folder, &format!("_rels/{file}.rels")), MAX_XML, budget)? {
        Some(rels) => match relations(&rels) {
            Some(rels) => rels,
            None => return Ok(false),
        },
        None => Vec::new(),
    };
    let _ = write!(out, "{{\"type\":\"{}\",\"xml\":", main.kind);
    quote(xml, out);
    out.push_str(",\"rels\":[");
    // two may have the same picture
    let mut known: Vec<(String, usize)> = Vec::new();
    for rel in rels {
        // the ones that are not here are not known, and a shape with one of them is not used
        let start = out.len();
        out.push_str(if out.ends_with('[') { "[" } else { ",[" });
        quote(&rel.id, out);
        out.push(',');
        match rel.kind.as_str() {
            "hyperlink" => quote(&rel.target, out),
            "image" | "hdphoto" if !rel.is_external => {
                let name = name_of(folder, &rel.target);
                let place = match known.iter().find(|(other, _)| *other == name) {
                    Some((_, place)) => Some(*place),
                    None => match extension_of(&name) {
                        Some(extension) => unpack(&entries, &name, usize::MAX, budget)?.map(|data| {
                            media.push(Medium { extension, data });
                            media.len() - 1
                        }),
                        None => None,
                    },
                };
                let Some(place) = place else {
                    out.truncate(start);
                    continue;
                };
                let _ = write!(out, "{place}{}", if rel.kind == "image" { "" } else { ",true" });
                known.push((name, place));
            }
            _ => {
                out.truncate(start);
                continue;
            }
        }
        out.push(']');
        budget.spend(400 + (out.len() - start) * 4)?;
    }
    out.push_str("]}");
    Ok(true)
}
