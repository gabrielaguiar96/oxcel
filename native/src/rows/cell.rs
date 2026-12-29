//! What a cell has, and the cells that ask for a closer look
use crate::kinds::{refuse, Result};
use crate::package::{codes, text_in, Look};
use crate::read::{to_integer, to_number};
use crate::xml::{attribute, Event, Xml};

/// The kinds of the cells of a block
pub const EMPTY: u8 = 0;
/// a formula, and the program that wrote it did not calculate
pub const NO_RESULT: u8 = 1;
pub const FALSE: u8 = 2;
pub const TRUE: u8 = 3;
/// from here on a cell has a number in the list of the values
pub const NUMBER: u8 = 4;
/// milliseconds, or NaN
pub const DATE: u8 = 5;
/// the place in the texts of the block
pub const TEXT: u8 = 6;
pub const ERROR: u8 = 7;
/// the place in the shared strings
pub const SHARED: u8 = 8;

const DAY: f64 = 86_400_000.0;
const EPOCH: f64 = 25569.0;
/// the days between the two first days
const LATER: f64 = 1462.0;
const LAST: f64 = 8.64e15;

fn round(number: f64) -> f64 {
    let whole = number.floor();
    // `round` of Rust goes away from zero, and adding a half may round too
    if number - whole >= 0.5 {
        whole + 1.0
    } else {
        whole
    }
}

/// The time of the number of a cell, or NaN if there is none. As toDate in lib/utils/utils.js
pub fn to_date(number: f64, look: Look, is_1904: bool) -> f64 {
    let is_old = look == Look::Day && !is_1904 && (1.0..60.0).contains(&number);
    let days = if is_old { number + 1.0 } else { number };
    let time = round((days - if is_1904 { EPOCH - LATER } else { EPOCH }) * DAY);
    if time.abs() <= LAST {
        time
    } else {
        f64::NAN
    }
}

pub enum Value {
    Empty,
    NoResult,
    Bool(bool),
    Number(f64),
    Date(f64),
    Text(String),
    Error(String),
    Shared(u32),
}

/// A formula that has its text in another cell, or the one with this text
pub struct Share {
    pub si: String,
    pub is_first: bool,
    pub has_text: bool,
}

fn digits(text: &str, from: usize, count: usize) -> Option<i64> {
    let part = text.get(from..from + count)?;
    part.bytes().all(|b| b.is_ascii_digit()).then(|| part.parse().ok())?
}

/// The days from 1970-01-01 on
fn days_of(year: i64, month: i64, day: i64) -> Option<i64> {
    let is_leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
    let lengths = [31, if is_leap { 29 } else { 28 }, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    let length = *lengths.get(usize::try_from(month - 1).ok()?)?;
    if day < 1 || day > length {
        return None;
    }
    let before = year - 1;
    let years = before * 365 + before.div_euclid(4) - before.div_euclid(100) + before.div_euclid(400) - 719_162;
    Some(years + lengths[..(month - 1) as usize].iter().sum::<i64>() + day - 1)
}

/// `12:30`, `12:30:15` or `12:30:15.5` as hours, minutes and seconds, and how long it is
fn clock(text: &str) -> Option<(f64, f64, f64, usize)> {
    let (hours, minutes) = (digits(text, 0, 2)?, digits(text, 3, 2)?);
    if text.as_bytes()[2] != b':' {
        return None;
    }
    if text.as_bytes().get(5) != Some(&b':') {
        return Some((hours as f64, minutes as f64, 0.0, 5));
    }
    digits(text, 6, 2)?;
    let rest = &text.as_bytes()[8..];
    let part = match rest {
        [b'.', more @ ..] => more.iter().take_while(|b| b.is_ascii_digit()).count(),
        _ => 0,
    };
    let end = if part > 0 { 9 + part } else { 8 };
    Some((hours as f64, minutes as f64, text[6..end].parse().ok()?, end))
}

/// The value of a cell with t="d". As parseIsoDate in lib/utils/utils.js, but it refuses what is not a usual date
fn iso_date(text: &str) -> Result<Value> {
    let text = text.trim();
    let unusual = || refuse("unusual date");
    let time = text.strip_prefix('T').unwrap_or(text);
    if let Some((hours, minutes, seconds, end)) = clock(time) {
        return match &time[end..] {
            "" | "Z" => Ok(Value::Number((hours * 3600.0 + minutes * 60.0 + seconds) / 86400.0)),
            _ => unusual(),
        };
    }
    let day = (digits(text, 0, 4), digits(text, 5, 2), digits(text, 8, 2));
    let (Some(year), Some(month), Some(day)) = day else {
        return unusual();
    };
    if text.as_bytes()[4] != b'-' || text.as_bytes()[7] != b'-' {
        return unusual();
    }
    let Some(days) = days_of(year, month, day) else {
        return unusual();
    };
    let mut time = days as f64 * DAY;
    if text.len() > 10 {
        let Some((hours, minutes, seconds, end)) = text[10..].strip_prefix('T').and_then(clock) else {
            return unusual();
        };
        let is_cut = end > 12;
        if !matches!(&text[11 + end..], "" | "Z") || hours > 23.0 || minutes > 59.0 || seconds >= 60.0 || is_cut {
            return unusual();
        }
        time += hours * 3_600_000.0 + minutes * 60_000.0 + round(seconds * 1000.0);
    }
    Ok(Value::Date(time))
}

fn number_of(text: &str) -> Result<f64> {
    match to_number(text.trim().as_bytes()) {
        Some(number) if !text.trim().is_empty() => Ok(number),
        _ => refuse("unusual number"),
    }
}

fn bool_of(text: &str) -> Result<bool> {
    let text = text.trim();
    if text.eq_ignore_ascii_case("true") || text.eq_ignore_ascii_case("false") {
        return Ok(text.len() == 4);
    }
    match to_integer(text.as_bytes()) {
        Some(number) => Ok(number != 0),
        None => refuse("unusual value"),
    }
}

/// A cell as CellXform reads it, for the ones that `read` leaves as XML
pub fn read_cell(xml: &str, look: Look, is_1904: bool) -> Result<(Value, Option<Share>)> {
    let mut xml = Xml::new(xml.as_bytes())?;
    let Some(Event::Open("c", tag)) = xml.next()? else {
        return refuse("unusual cell");
    };
    let kind = attribute(tag, "t")?.unwrap_or_default();
    let mut value: Option<String> = None;
    let mut rich: Option<String> = None;
    let mut formula = String::new();
    let (mut is_formula, mut has_value) = (false, false);
    let mut share = None;
    while let Some(event) = xml.next()? {
        match event {
            Event::Open("f", tag) => {
                if is_formula || xml.depth() != 2 {
                    return refuse("two formulas in a cell");
                }
                let how = attribute(tag, "t")?.unwrap_or_default();
                if how == "shared" {
                    share = Some(Share {
                        si: attribute(tag, "si")?.unwrap_or_default(),
                        is_first: attribute(tag, "ref")?.is_some_and(|area| !area.is_empty()),
                        has_text: false,
                    });
                }
                is_formula = !how.is_empty();
                formula = raw_text(&mut xml)?;
                is_formula |= !formula.is_empty();
            }
            Event::Open(name @ ("v" | "t"), _) if xml.depth() == if name == "v" { 2 } else { 3 } => {
                has_value |= name == "v";
                let text = raw_text(&mut xml)?;
                if rich.is_some() && !text.is_empty() {
                    return refuse("a text after one with formats");
                }
                if !text.is_empty() {
                    value.get_or_insert_with(String::new).push_str(&text);
                }
            }
            Event::Open("is", _) if xml.depth() == 2 => {}
            Event::Open("r", _) if xml.depth() == 3 => {
                let depth = xml.depth();
                let mut text = String::new();
                while xml.depth() >= depth {
                    match xml.next()? {
                        Some(Event::Open("t", _)) => text = text_in(&mut xml)?,
                        Some(Event::Open("rPr", _)) => xml.skip()?,
                        Some(Event::Open(..)) => return refuse("unusual text"),
                        _ => {}
                    }
                }
                rich.get_or_insert_with(|| value.take().unwrap_or_default()).push_str(&text);
            }
            Event::Open("rPh" | "phoneticPr" | "extLst", _) => xml.skip()?,
            Event::Open(..) => return refuse("something else in a cell"),
            Event::Text(text) if !text.trim().is_empty() => return refuse("a text in a cell"),
            _ => {}
        }
    }
    if let Some(share) = &mut share {
        share.has_text = !formula.is_empty();
    }
    if let Some(text) = rich {
        return match kind.as_str() {
            "inlineStr" => Ok((Value::Text(text), share)),
            _ => refuse("unusual text"),
        };
    }
    let Some(text) = value else {
        let empty = match is_formula {
            true if kind == "str" && has_value => Value::Text(String::new()),
            true => Value::NoResult,
            false => Value::Empty,
        };
        return Ok((empty, share));
    };
    let mut found = match kind.as_str() {
        "str" | "inlineStr" => Value::Text(codes(text)?),
        "b" => Value::Bool(bool_of(&text)?),
        "e" => Value::Error(text),
        "d" => iso_date(&text)?,
        "s" => match to_integer(text.trim().as_bytes()) {
            Some(index) => Value::Shared(index),
            None => return refuse("unusual shared string"),
        },
        _ => Value::Number(number_of(&text)?),
    };
    if let (Value::Number(number), true) = (&found, look != Look::Number) {
        found = Value::Date(to_date(*number, look, is_1904));
    }
    Ok((found, share))
}

/// The text of the element that was opened last, as it is in the file
fn raw_text(xml: &mut Xml) -> Result<String> {
    let mut all = String::new();
    loop {
        match xml.next()? {
            Some(Event::Text(text)) => all.push_str(&text),
            Some(Event::Close) => return Ok(all),
            _ => return refuse("unusual text"),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn days_are_those_of_the_calendar() {
        assert_eq!(days_of(1970, 1, 1), Some(0));
        assert_eq!(days_of(2000, 3, 1), Some(11017));
        assert_eq!(days_of(1899, 12, 30), Some(-25569));
        assert_eq!(days_of(2023, 2, 29), None);
        assert_eq!(days_of(2023, 13, 1), None);
    }

    #[test]
    fn a_number_is_a_date() {
        assert_eq!(to_date(25569.5, Look::Day, false), 43_200_000.0);
        assert_eq!(to_date(1.0, Look::Day, false), (2.0 - EPOCH) * DAY);
        assert_eq!(to_date(1.0, Look::Time, false), (1.0 - EPOCH) * DAY);
        assert!(to_date(1e12, Look::Day, false).is_nan());
    }

    #[test]
    fn a_date_may_be_a_text() {
        let date = |text| match iso_date(text) {
            Ok(Value::Date(time)) => Some(time),
            _ => None,
        };
        assert_eq!(date("1970-01-02"), Some(DAY));
        assert_eq!(date("1970-01-01T00:00:01.5"), Some(1500.0));
        assert_eq!(date("1970-01-01T00:01Z"), Some(60000.0));
        for text in ["", "1970", "1970-13-01", "1970-01-01T25:00", "1970-01-01T00:00+01:00", "1970-01-01T00:00:00.1234", "é970-01-01"] {
            assert_eq!(date(text), None, "{text}");
        }
        assert!(matches!(iso_date("12:00"), Ok(Value::Number(n)) if n == 0.5));
    }
}
