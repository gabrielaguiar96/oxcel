//! The macros of an .xls. They are in a folder of its container, and an .xlsm has the same folder as
//! a container of its own: `vbaProject.bin`. Nothing here runs or looks into them.
use crate::kinds::*;
use crate::xls::Budget;
use crate::xls_cfb::{Container, Entry, MAGIC};

const SECTOR: usize = 512;
const MINI: usize = 64;
/// a stream that is shorter is in the small sectors
const CUTOFF: usize = 4096;
const FREE: u32 = 0xffff_ffff;
const END: u32 = 0xffff_fffe;
const IS_TABLE: u32 = 0xffff_fffd;
const IS_LIST: u32 = 0xffff_fffc;
/// how many numbers of tables the header has
const IN_HEADER: usize = 109;
/// folders in folders. A form in a form has a few
const MAX_DEPTH: usize = 32;
const MAX_ENTRIES: usize = 1 << 16;

struct Node {
    name: Vec<u16>,
    about: [u8; 36],
    /// nothing for a folder
    data: Option<Vec<u8>>,
    left: u32,
    right: u32,
    child: u32,
    is_red: bool,
}

/// The folder with the macros as a file, or nothing if there are none that an .xlsm can have
pub fn project(container: &Container, budget: &mut Budget) -> Result<Option<Vec<u8>>> {
    let Some(folder) = container.find("_VBA_PROJECT_CUR").filter(|entry| entry.is_folder()) else {
        return Ok(None);
    };
    let has = |name: &str| container.folder(folder).any(|entry| entry.name.eq_ignore_ascii_case(name));
    if !has("VBA") || !has("PROJECT") {
        return Ok(None);
    }
    file_of(container, folder, false, budget)
}

/// A folder as a file of its own, or nothing if it is too deep or goes around in a circle. If it
/// `is_strict`, nothing too if a stream has less than it says
pub fn file_of(container: &Container, folder: &Entry, is_strict: bool, budget: &mut Budget) -> Result<Option<Vec<u8>>> {
    let mut nodes = vec![Node {
        name: "Root Entry".encode_utf16().collect(),
        about: folder.about,
        data: None,
        left: FREE,
        right: FREE,
        child: FREE,
        is_red: false,
    }];
    if !add(container, folder, is_strict, 0, 0, &mut nodes, budget)? {
        return Ok(None);
    }
    Ok(Some(write(&nodes)))
}

/// False if a part of it is missing and it `is_strict`, if it is too deep, or goes around in a circle
fn add(
    container: &Container,
    folder: &Entry,
    is_strict: bool,
    id: usize,
    depth: usize,
    nodes: &mut Vec<Node>,
    budget: &mut Budget,
) -> Result<bool> {
    if depth > MAX_DEPTH {
        return Ok(false);
    }
    let first = nodes.len();
    let mut folders = Vec::new();
    for entry in container.folder(folder) {
        if nodes.len() >= MAX_ENTRIES {
            return Ok(false);
        }
        let data = if entry.is_folder() {
            folders.push((entry, nodes.len()));
            None
        } else {
            let data = container.read(entry);
            budget.spend(data.len())?;
            if is_strict && data.len() < entry.size {
                return Ok(false);
            }
            Some(data.into_owned())
        };
        budget.spend(1000)?;
        nodes.push(Node {
            name: entry.name.encode_utf16().take(31).collect(),
            about: entry.about,
            data,
            left: FREE,
            right: FREE,
            child: FREE,
            is_red: false,
        });
    }
    // shorter names come first
    let mut ids: Vec<usize> = (first..nodes.len()).collect();
    let key = |id: &usize| {
        let name = &nodes[*id].name;
        let upper = |c: char| Some(c.to_uppercase()).filter(|upper| upper.len() == 1).and_then(|mut upper| upper.next()).unwrap_or(c);
        let text: String = String::from_utf16_lossy(name).chars().map(upper).collect();
        (name.len(), text.encode_utf16().collect::<Vec<u16>>())
    };
    ids.sort_by_cached_key(key);
    let levels = usize::BITS - ids.len().leading_zeros();
    nodes[id].child = tree(&ids, levels, nodes);
    let child = nodes[id].child as usize;
    if let Some(top) = nodes.get_mut(child) {
        top.is_red = false;
    }
    for (entry, id) in folders {
        if !add(container, entry, is_strict, id, depth + 1, nodes, budget)? {
            return Ok(false);
        }
    }
    Ok(true)
}

/// Half of the names on each side. Only the last level is red, so all the ways down have as many
/// black ones
fn tree(ids: &[usize], levels: u32, nodes: &mut [Node]) -> u32 {
    if ids.is_empty() {
        return FREE;
    }
    let middle = ids.len() / 2;
    let left = tree(&ids[..middle], levels - 1, nodes);
    let right = tree(&ids[middle + 1..], levels - 1, nodes);
    let node = &mut nodes[ids[middle]];
    (node.left, node.right, node.is_red) = (left, right, levels == 1);
    ids[middle] as u32
}

/// the bytes in whole sectors, and the chain of these
fn put(data: &[u8], sector: usize, out: &mut Vec<u8>, table: &mut Vec<u32>) -> u32 {
    if data.is_empty() {
        return END;
    }
    let start = table.len() as u32;
    out.extend_from_slice(data);
    out.resize(out.len().next_multiple_of(sector), 0);
    let count = out.len() / sector;
    table.extend(start + 1..count as u32);
    table.push(END);
    start
}

fn write(nodes: &[Node]) -> Vec<u8> {
    let (mut out, mut table) = (Vec::new(), Vec::new());
    let (mut small, mut small_table) = (Vec::new(), Vec::new());
    let places: Vec<(u32, usize)> = nodes
        .iter()
        .map(|node| match &node.data {
            None => (0, 0),
            Some(data) if data.len() < CUTOFF => (put(data, MINI, &mut small, &mut small_table), data.len()),
            Some(data) => (put(data, SECTOR, &mut out, &mut table), data.len()),
        })
        .collect();
    let small_place = (put(&small, SECTOR, &mut out, &mut table), small.len());

    let mut directory = Vec::new();
    for (i, node) in nodes.iter().enumerate() {
        let (start, size) = if i == 0 { small_place } else { places[i] };
        let from = directory.len();
        directory.extend(node.name.iter().flat_map(|unit| unit.to_le_bytes()));
        directory.resize(from + 64, 0);
        directory.extend((node.name.len() as u16 * 2 + 2).to_le_bytes());
        let kind = match (i, &node.data) {
            (0, _) => 5,
            (_, None) => 1,
            _ => 2,
        };
        directory.extend([kind, u8::from(!node.is_red)]);
        directory.extend([node.left, node.right, node.child].iter().flat_map(|id| id.to_le_bytes()));
        directory.extend(node.about);
        directory.extend(start.to_le_bytes());
        directory.extend((size as u64).to_le_bytes());
    }
    while directory.len() % SECTOR != 0 {
        directory.extend([0; 68]);
        directory.extend([0xff; 12]);
        directory.extend([0; 48]);
    }
    let directory_at = put(&directory, SECTOR, &mut out, &mut table);
    let small_count = small_table.len().div_ceil(SECTOR / 4);
    small_table.resize(small_count * SECTOR / 4, FREE);
    let bytes: Vec<u8> = small_table.iter().flat_map(|next| next.to_le_bytes()).collect();
    let small_at = put(&bytes, SECTOR, &mut out, &mut table);

    // the table has its own sectors in it, and those of the list of its sectors
    let used = table.len();
    let (mut tables, mut lists) = (0, 0);
    while tables * (SECTOR / 4) < used + tables + lists {
        tables = (used + tables + lists).div_ceil(SECTOR / 4);
        lists = usize::saturating_sub(tables, IN_HEADER).div_ceil(SECTOR / 4 - 1);
    }
    table.extend(vec![IS_TABLE; tables]);
    table.extend(vec![IS_LIST; lists]);
    table.resize(tables * SECTOR / 4, FREE);
    out.extend(table.iter().flat_map(|next| next.to_le_bytes()));
    let mut places: Vec<u32> = (used as u32..(used + tables) as u32).collect();
    let more = places.split_off(places.len().min(IN_HEADER));
    let first_list = (used + tables) as u32;
    for (i, part) in more.chunks(SECTOR / 4 - 1).enumerate() {
        let mut part = part.to_vec();
        part.resize(SECTOR / 4 - 1, FREE);
        part.push(if i + 1 < lists { first_list + i as u32 + 1 } else { END });
        out.extend(part.iter().flat_map(|place| place.to_le_bytes()));
    }

    let mut file = MAGIC.to_vec();
    file.resize(24, 0);
    // the version, the order of the bytes and the sizes of the sectors
    file.extend([0x3e_u16, 3, 0xfffe, 9, 6].iter().flat_map(|word| word.to_le_bytes()));
    file.resize(44, 0);
    places.resize(IN_HEADER, FREE);
    let head = [
        tables as u32,
        directory_at,
        0,
        CUTOFF as u32,
        small_at,
        small_count as u32,
        if lists > 0 { first_list } else { END },
        lists as u32,
    ];
    file.extend(head.iter().chain(&places).flat_map(|word| word.to_le_bytes()));
    file.extend(out);
    file
}
