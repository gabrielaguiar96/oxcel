// Who changes a range without its password: an .xls has it as Windows keeps it, and an .xlsx as a text.
// MS-DTYP 2.4 and 2.5.1
/* eslint-disable no-bitwise */
const NAMES = {
  'S-1-1-0': 'WD',
  'S-1-3-0': 'CO',
  'S-1-3-1': 'CG',
  'S-1-5-2': 'NU',
  'S-1-5-4': 'IU',
  'S-1-5-6': 'SU',
  'S-1-5-7': 'AN',
  'S-1-5-10': 'PS',
  'S-1-5-11': 'AU',
  'S-1-5-18': 'SY',
  'S-1-5-19': 'LS',
  'S-1-5-20': 'NS',
  'S-1-5-32-544': 'BA',
  'S-1-5-32-545': 'BU',
  'S-1-5-32-546': 'BG',
  'S-1-5-32-547': 'PU',
};
const KINDS = {0: 'A', 1: 'D', 2: 'AU'};
const FLAGS = [
  [1, 'OI'],
  [2, 'CI'],
  [4, 'NP'],
  [8, 'IO'],
  [0x10, 'ID'],
  [0x40, 'SA'],
  [0x80, 'FA'],
];
const RIGHTS = [
  [0x10000000, 'GA'],
  [0x80000000, 'GR'],
  [0x40000000, 'GW'],
  [0x20000000, 'GX'],
  [0x20000, 'RC'],
  [0x10000, 'SD'],
  [0x40000, 'WD'],
  [0x80000, 'WO'],
  [0x10, 'RP'],
  [0x20, 'WP'],
  [1, 'CC'],
  [2, 'DC'],
  [4, 'LC'],
  [8, 'SW'],
  [0x80, 'LO'],
  [0x40, 'DT'],
  [0x100, 'CR'],
];
const HEADER = 20;
// the first bits of what the header says about the two lists
const [DACL, SACL] = [0, 1];
const IS_RELATIVE = 0x8000;

const lettersOf = (value, list) => {
  const known = list.filter(([bit]) => value & bit);
  const rest = known.reduce((left, [bit]) => left & ~bit, value) >>> 0;
  return rest ? undefined : known.map(([, letters]) => letters).join('');
};

// All of these throw a RangeError if there are not enough bytes
const userAt = (bytes, at) => {
  const count = bytes.readUInt8(at + 1);
  if (bytes.readUInt8(at) !== 1 || count > 15) throw new RangeError('not a user');
  const authority = bytes.readUIntBE(at + 2, 6);
  const parts = Array.from({length: count}, (_, i) => bytes.readUInt32LE(at + 8 + (i * 4)));
  const user = ['S-1', authority, ...parts].join('-');
  return NAMES[user] || user;
};

const listAt = (bytes, at) => {
  const end = at + bytes.readUInt16LE(at + 2);
  const count = bytes.readUInt16LE(at + 4);
  let text = '';
  let place = at + 8;
  for (let i = 0; i < count; i++) {
    const kind = KINDS[bytes.readUInt8(place)];
    const letters = lettersOf(bytes.readUInt8(place + 1), FLAGS);
    const size = bytes.readUInt16LE(place + 2);
    // the user has to end before the next one starts
    const hasPlace = size >= 16 && size >= 16 + (bytes.readUInt8(place + 9) * 4) && place + size <= end;
    if (!kind || letters === undefined || !hasPlace) throw new RangeError('not known');
    const mask = bytes.readUInt32LE(place + 4);
    const known = lettersOf(mask, RIGHTS);
    const rights = known === undefined ? `0x${mask.toString(16)}` : known;
    text += `(${kind};${letters};${rights};;;${userAt(bytes, place + 8)})`;
    place += size;
  }
  return text;
};

// `hex` has the bytes. Gives undefined if they say something that is not known
const securityOf = hex => {
  const bytes = Buffer.from(hex, 'hex');
  try {
    const control = bytes.readUInt16LE(2);
    if (bytes.readUInt8(0) !== 1 || !(control & IS_RELATIVE)) return undefined;
    const [owner, group, sacl, dacl] = [4, 8, 12, 16].map(at => bytes.readUInt32LE(at));
    if ([owner, group, sacl, dacl].some(at => at && at < HEADER)) return undefined;
    const list = (name, at, which) => {
      if (!(control & (4 << (which * 2)))) return '';
      const states = [
        [0x1000 << which, 'P'],
        [0x100 << which, 'AR'],
        [0x400 << which, 'AI'],
      ];
      const known = states.filter(([bit]) => control & bit).map(([, letters]) => letters);
      return `${name}:${known.join('')}${at ? listAt(bytes, at) : 'NO_ACCESS_CONTROL'}`;
    };
    return [
      owner && `O:${userAt(bytes, owner)}`,
      group && `G:${userAt(bytes, group)}`,
      list('D', dacl, DACL),
      list('S', sacl, SACL),
    ]
      .filter(Boolean)
      .join('');
  } catch (error) {
    if (error instanceof RangeError) return undefined;
    throw error;
  }
};

module.exports = {securityOf};
