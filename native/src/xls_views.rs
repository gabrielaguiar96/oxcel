//! The views that a user made of a workbook: each sheet has some of its records once more for each of
//! them. MS-XLS 2.4.333 to 2.4.336, and 2.1.7.20.6
use crate::kinds::Result;
use crate::xls::{damaged, is_printer, list, words, Budget, NotRead};
use crate::xls_drawing::Medium;
use crate::xls_extras::Extras;
use crate::xls_filters::Filters;
use crate::xls_formula::Context;
use crate::xls_records::Record;
use crate::xls_text::quote;
use std::fmt::Write;

const EOF: u16 = 0x000a;
const START: u16 = 0x01aa;
const END: u16 = 0x01ab;
/// about what a view needs in memory, here and later in JavaScript
const VIEW_SIZE: usize = 4096;

type Guid = [u8; 16];

fn guid_at(record: &Record, at: usize) -> Option<Guid> {
    record.data.get(at..at + 16)?.try_into().ok()
}

/// `"{D7053240-CE69-11CD-A777-00DD01143C57}"`
fn push_guid(guid: &Guid, out: &mut String) {
    const PLACES: [usize; 16] = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];
    out.push_str("\"{");
    for (i, at) in PLACES.into_iter().enumerate() {
        let dash = if matches!(i, 4 | 6 | 8 | 10) { "-" } else { "" };
        let _ = write!(out, "{dash}{:02X}", guid[at]);
    }
    out.push_str("}\"");
}

/// What the workbook says about a view: `["{...}",sheet,x,y,width,height,ratio,flags,flags,minutes,"name"]`
pub fn of_workbook(context: &Context, r: &Record, out: &mut String, budget: &mut Budget) -> Option<Result<()>> {
    let guid = guid_at(r, 8)?;
    let place = [24, 28, 32, 36].map(|at| r.u32(at).map(|size| size as i32));
    let [Some(x), Some(y), Some(width), Some(height)] = place else {
        return None;
    };
    let (ratio, flags, more, minutes) = (r.u16(40)?, r.u16(42)?, r.u16(46)?, r.u16(48)?);
    let mut reader = r.reader(50);
    let name = context.string(&mut reader, false).ok()?;
    if let Err(fail) = budget.spend(VIEW_SIZE + name.len() * 6) {
        return Some(Err(fail));
    }
    if !out.is_empty() {
        out.push(',');
    }
    out.push('[');
    push_guid(&guid, out);
    let _ = write!(out, ",{},{x},{y},{width},{height},{ratio},{flags},{more},{minutes},", r.u16(4)?);
    quote(&name, out);
    out.push(']');
    Some(Ok(()))
}

/// The paper of a sheet and where it is cut, or of one of its views. The margins are left, right, top
/// and bottom. False if the record is about something else
pub fn page(context: &Context, r: &Record, view: Option<&Guid>, meta: &mut String, margins: &mut [Option<f64>; 4], not_read: &mut NotRead, budget: &mut Budget) -> Result<bool> {
    match r.kind {
        0x0026..=0x0029 => margins[usize::from(r.kind - 0x26)] = r.f64(0).filter(|size| size.is_finite()),
        0x00a1 => {
            let more = [r.f64(16), r.f64(24)].map(|size| size.filter(|size| size.is_finite()).unwrap_or(0.0));
            let copies = f64::from(r.u16(32).unwrap_or(1));
            list(meta, "paper", words(r, 8).map(f64::from).chain(more).chain([copies]));
        }
        0x0014 | 0x0015 => {
            if !r.data.is_empty() {
                let text = context.string(&mut r.reader(0), !context.is_biff8);
                if let Some(text) = not_read.or(text, "headers")? {
                    meta.push_str(if r.kind == 0x14 { ",\"header\":" } else { ",\"footer\":" });
                    quote(&text, meta);
                }
            }
        }
        // for the first page and for the even ones
        0x089c if guid_at(r, 12) == Some(view.copied().unwrap_or_default()) => {
            list(meta, "pages", r.u16(28));
            let sizes = [30, 32, 34, 36].map(|at| r.u16(at).unwrap_or(0));
            let mut reader = r.reader(38);
            meta.push_str(",\"pageTexts\":[");
            for (i, size) in sizes.into_iter().enumerate() {
                if i > 0 {
                    meta.push(',');
                }
                let text = if size > 0 { context.string(&mut reader, false) } else { Ok(String::new()) };
                quote(&not_read.or(text, "headers")?.unwrap_or_default(), meta);
            }
            meta.push(']');
        }
        0x0083 => list(meta, "centerX", words(r, 1)),
        0x0084 => list(meta, "centerY", words(r, 1)),
        0x001a | 0x001b => {
            // a break, and where it starts and ends, or only the break in Excel 5.0
            let name = if r.kind == 0x001b { "rowBreaks" } else { "colBreaks" };
            let count = usize::from(r.u16(0).unwrap_or(0)) * if context.is_biff8 { 3 } else { 1 };
            list(meta, name, (0..count).map_while(|i| r.u16(2 + i * 2)));
        }
        _ => return Ok(false),
    }
    if matches!(r.kind, 0x0014 | 0x0015 | 0x001a | 0x001b | 0x089c) {
        budget.spend(r.data.len() * 6)?;
    }
    Ok(true)
}

struct View {
    guid: Guid,
    /// the start of an object, and what `page` says
    meta: String,
    margins: [Option<f64>; 4],
    /// `[pane,row,column,index,[first row,last row,first column,last column]...]`
    selections: String,
    filters: Filters,
    extras: Extras,
    has_printer: bool,
}

impl View {
    fn new(r: &Record) -> Option<Self> {
        let guid = guid_at(r, 0)?;
        let mut meta = String::from("{\"guid\":");
        push_guid(&guid, &mut meta);
        let (scale, color, pane, flags) = (r.u32(20)?, r.u16(24)?, r.u8(28)?, r.u32(32)?);
        let _ = write!(meta, ",\"scale\":{scale},\"color\":{color},\"pane\":{pane},\"flags\":{flags}");
        // the first row and column, how much is before the panes, and the first ones after them
        list(&mut meta, "first", [r.u16(36)?, r.u16(40)?]);
        list(&mut meta, "split", [r.f64(44)?, r.f64(52)?].map(|size| if size.is_finite() { size } else { 0.0 }));
        list(&mut meta, "rest", [r.u16(60)?, r.u16(62)?]);
        Some(View {
            guid,
            meta,
            margins: [None; 4],
            selections: String::new(),
            filters: Filters::default(),
            extras: Extras::default(),
            has_printer: false,
        })
    }

    fn selection(&mut self, r: &Record, budget: &mut Budget) -> Result<()> {
        budget.spend(r.data.len() * 4)?;
        let read = || Some((r.u8(0)?, r.u16(1)?, r.u16(3)?, r.u16(5)?, r.u16(7)?));
        let Some((pane, row, col, index, count)) = read() else {
            return Ok(());
        };
        if !self.selections.is_empty() {
            self.selections.push(',');
        }
        let _ = write!(self.selections, "[{pane},{row},{col},{index}");
        for at in (0..usize::from(count)).map(|i| 9 + i * 6) {
            let (Some(top), Some(bottom), Some(left), Some(right)) = (r.u16(at), r.u16(at + 2), r.u8(at + 4), r.u8(at + 5)) else {
                break;
            };
            let _ = write!(self.selections, ",[{top},{bottom},{left},{right}]");
        }
        self.selections.push(']');
        Ok(())
    }

    fn json(self, out: &mut String) {
        if !out.is_empty() {
            out.push(',');
        }
        out.push_str(&self.meta);
        out.push_str(",\"margins\":[");
        for (i, margin) in self.margins.iter().enumerate() {
            let comma = if i > 0 { "," } else { "" };
            let _ = match margin {
                Some(size) => write!(out, "{comma}{size}"),
                None => write!(out, "{comma}null"),
            };
        }
        let _ = write!(
            out,
            "],\"selections\":[{}],\"filters\":[{}],\"newFilters\":[{}],\"sorts\":[{}]}}",
            self.selections, self.filters.old, self.filters.new, self.extras.sorts
        );
    }
}

/// Those of a sheet
#[derive(Default)]
pub struct Views {
    pub json: String,
    /// the one whose records come now. Nothing in it if it is damaged
    now: Option<Option<View>>,
    /// the last record was not about the view
    is_other: bool,
}

/// The records that can be in a view. MS-XLS 2.1.7.20.6
fn is_inside(kind: u16) -> bool {
    matches!(
        kind,
        0x0014 | 0x0015 | 0x001a | 0x001b | 0x001d | 0x0026..=0x0029 | 0x0033 | 0x004d | 0x0083 | 0x0084 | 0x009b | 0x009d | 0x009e | 0x00a1 | 0x0866 | 0x087e | 0x087f | 0x0895 | 0x089c
    )
}

impl Views {
    /// a view waits for its end
    pub fn is_open(&self) -> bool {
        self.now.is_some()
    }

    /// False if the record is not about a view
    pub fn add(&mut self, context: &Context, r: &Record, media: &mut Vec<Medium>, not_read: &mut NotRead, budget: &mut Budget) -> Result<bool> {
        if self.now.is_none() && r.kind != START {
            return Ok(false);
        }
        if matches!(r.kind, START | END | EOF) {
            if let Some(Some(view)) = self.now.take() {
                view.json(&mut self.json);
                // its end is not there
                not_read.add("customViews", usize::from(r.kind != END));
            }
            self.is_other = false;
            if r.kind == START {
                budget.spend(VIEW_SIZE)?;
                let view = View::new(r);
                not_read.add("customViews", usize::from(view.is_none()));
                self.now = Some(view);
            }
            return Ok(r.kind != EOF);
        }
        // a view without its end does not take what the sheet has after it
        self.is_other = !is_inside(r.kind) || (self.is_other && r.kind == 0x087f);
        if self.is_other {
            return Ok(false);
        }
        let Some(Some(view)) = &mut self.now else {
            return Ok(true);
        };
        if page(context, r, Some(&view.guid), &mut view.meta, &mut view.margins, not_read, budget)? {
            if view.meta.len() > 1 << 20 {
                return damaged("a view has the same properties again and again");
            }
            return Ok(true);
        }
        let is_whole = match r.kind {
            0x001d => {
                view.selection(r, budget)?;
                true
            }
            0x004d => {
                let bytes = r.whole(0);
                budget.spend(bytes.len())?;
                if is_printer(&bytes) {
                    if !view.has_printer {
                        view.has_printer = true;
                        let _ = write!(view.meta, ",\"printer\":{}", media.len());
                        media.push(Medium {
                            extension: "bin",
                            data: bytes[2..].to_vec(),
                        });
                    }
                } else {
                    not_read.add("printerSettings", 1);
                }
                true
            }
            0x009e => view.filters.old(context, r, budget)?,
            0x087e => {
                view.filters.new_one(r, budget)?;
                true
            }
            0x087f => {
                if !view.extras.go_on(context, r, budget)? {
                    view.filters.go_on(context, r, budget)?;
                }
                true
            }
            0x0895 => {
                view.extras.sort(r, budget)?;
                true
            }
            // a picture in its header
            0x0866 => r.data.len() <= 14,
            _ => true,
        };
        not_read.add("customViews", usize::from(!is_whole));
        Ok(true)
    }
}
