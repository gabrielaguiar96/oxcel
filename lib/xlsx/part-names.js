// The names of the parts of a file are free: xl/worksheets/hoja.xml is a sheet if a rel says so. But the
// engines, ExcelJS and most of the code here know a part by the name that Excel gives it. So a file with
// other names becomes one with the usual names before anybody reads it: `usualNames` says how.
//
// Who points to a part says what it is, and [Content_Types].xml does so for a workbook that no rel has.
const RelType = require('./rel-type');
const lazy = require('../utils/lazy')({
  Limits: () => require('../engine/limits'),
  PreserveRead: () => require('./preserve-read'),
  FastSax: () => require('../utils/fast-sax'),
});

// characters of the rels that are worth keeping: to read the others again takes less time than the objects cost
const LONG_RELS = 4096;
const RELS = '_rels/.rels';
const TYPES = '[Content_Types].xml';
const BOOK = 'xl/workbook.xml';

// Of a kind there is one part with this name, or many: then `isUsual` knows the names and `make` gives them
const one = name => ({name, isUsual: other => other === name});
const many = (isUsual, make) => ({isUsual: name => isUsual.test(name), make});

const KINDS = {
  book: one(BOOK),
  core: one('docProps/core.xml'),
  app: one('docProps/app.xml'),
  strings: one('xl/sharedStrings.xml'),
  styles: one('xl/styles.xml'),
  metadata: one('xl/metadata.xml'),
  sheet: many(/^xl\/worksheets\/sheet\d+\.xml$/, n => `xl/worksheets/sheet${n}.xml`),
  theme: many(/^xl\/theme\/[a-zA-Z0-9]+\.xml$/, n => `xl/theme/theme${n}.xml`),
  drawing: many(/^xl\/drawings\/[a-zA-Z0-9]+\.xml$/, n => `xl/drawings/drawing${n}.xml`),
  // the workbook has them by their names, without the folders and also without the extension
  image: many(/^xl\/media\/[^/]+\.[^./]+$/, (n, extension) => `xl/media/image${n}.${extension}`),
  // only its rels are of interest
  pictures: {isUsual: () => true},
};

// what a rel of each kind of part goes to. The others have the names that they have
const FROM = {
  root: {
    [RelType.OfficeDocument]: 'book',
    [RelType.CoreProperties]: 'core',
    [RelType.ExtenderProperties]: 'app',
  },
  book: {
    [RelType.Worksheet]: 'sheet',
    [RelType.SharedStrings]: 'strings',
    [RelType.Styles]: 'styles',
    [RelType.Theme]: 'theme',
    [RelType.SheetMetadata]: 'metadata',
    [RelType.RichValueRel]: 'pictures',
  },
  sheet: {[RelType.Drawing]: 'drawing', [RelType.Image]: 'image', [RelType.VmlDrawing]: 'pictures'},
  drawing: {[RelType.Image]: 'image'},
  pictures: {[RelType.Image]: 'image'},
};

// The strict form of the format has other names for the same rels
const STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/';
const fromStrict = type =>
  type
    .replace(STRICT, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/')
    .replace(/extendedProperties$/, 'extended-properties');
const kindFrom = (from, type = '') => FROM[from][type.startsWith(STRICT) ? fromStrict(type) : type];

const BOOK_TYPE = /(?:spreadsheetml\.(?:sheet|template)|ms-excel\.(?:sheet|template|addin)\.macroEnabled)\.main\+xml$/i;

const ENTITIES = {lt: '<', gt: '>', quot: '"', apos: '\'', amp: '&'};
const decode = text =>
  text
    .replace(/&#(x?)([0-9a-f]{1,6});/gi, (all, hex, digits) => {
      const code = parseInt(digits, hex ? 16 : 10);
      return code <= 0x10ffff ? String.fromCodePoint(code) : all;
    })
    .replace(/&(lt|gt|quot|apos|amp);/g, (_all, name) => ENTITIES[name]);
const encode = text => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const REL = /<(?:[\w.-]+:)?Relationship\s(?:[^<>"']|"[^"<]*"|'[^'<]*')*>/g;
const OVERRIDE = /<(?:[\w.-]+:)?Override\s(?:[^<>"']|"[^"<]*"|'[^'<]*')*>/g;
const COMMENT = /<!--[^]*?(?:-->|$)/g;
// a RegExp for each attribute, made once
const patterns = new Map(
  ['Type', 'Target', 'TargetMode', 'PartName', 'ContentType'].map(name => [
    name,
    new RegExp(`(\\s${name}\\s*=\\s*)(?:"([^"]*)"|'([^']*)')`),
  ])
);
const attribute = (tag, name) => {
  const match = patterns.get(name).exec(tag);
  if (!match) return undefined;
  const text = match[2] === undefined ? match[3] : match[2];
  return text.includes('&') ? decode(text) : text;
};
const setAttribute = (tag, name, value) =>
  tag.replace(patterns.get(name), (_all, start) => `${start}"${encode(value)}"`);
const withoutComments = text => (text.includes('<!--') ? text.replace(COMMENT, '') : text);

// [{Type, Target}] of the rels that stay in the file. `isWanted` gets a type, for a sheet may have many links
const readRels = (text, isWanted = () => true) => {
  const rels = [];
  (withoutComments(text).match(REL) || []).forEach(tag => {
    const Type = attribute(tag, 'Type');
    if (!isWanted(Type)) return;
    const Target = attribute(tag, 'Target');
    if (Target !== undefined && attribute(tag, 'TargetMode') !== 'External') rels.push({Type, Target});
  });
  return rels;
};

// the same, from what the parser found, if it did
const relsIn = (found, text, isWanted) => {
  if (!found) return readRels(text, isWanted);
  const wanted = new Map();
  return found.nodes
    .filter(({name, attributes: {Type = '', Target, TargetMode}}) => {
      if (!wanted.has(Type)) wanted.set(Type, !!isWanted(Type));
      return wanted.get(Type) && Target !== undefined && TargetMode !== 'External' && /(?:^|:)Relationship$/.test(name);
    })
    .map(({attributes}) => attributes);
};

// {name of a part, see `keyOf`: its content type}
const readTypes = text => {
  const types = new Map();
  (withoutComments(text).match(OVERRIDE) || []).forEach(tag => {
    const [name, type] = ['PartName', 'ContentType'].map(key => attribute(tag, key));
    if (name && type) types.set(keyOf(name), type);
  });
  return types;
};

// /xl/workbook.xml is xl/workbook.xml
const withoutSlash = name => (name.startsWith('/') ? name.slice(1) : name);

// A name of a part as Excel compares it: big and small letters are the same, and so are o and %6F.
// Some programs on Windows write \ and not /
const keyOf = name => {
  const path = withoutSlash(name.includes('\\') ? name.replace(/\\/g, '/') : name);
  if (!path.includes('%')) return path.toLowerCase();
  try {
    return decodeURIComponent(path).toLowerCase();
  } catch (error) {
    return path.toLowerCase();
  }
};

const relative = (from, to) => {
  // most are in the same folder or below it
  const folder = from.slice(0, from.lastIndexOf('/') + 1);
  if (to.startsWith(folder)) return to.slice(folder.length);
  const base = from.split('/').slice(0, -1);
  const path = to.split('/');
  while (base.length && path.length > 1 && base[0] === path[0]) {
    base.shift();
    path.shift();
  }
  return '../'.repeat(base.length) + path.join('/');
};

// Finds a part by a name that may be written in another way
class Finder {
  constructor(names) {
    this.names = new Set(names);
  }

  // most files never need it
  get byKey() {
    if (!this._byKey) {
      this._byKey = new Map();
      this.names.forEach(name => {
        const key = keyOf(name);
        if (!this._byKey.has(key)) this._byKey.set(key, name);
      });
    }
    return this._byKey;
  }

  find(name) {
    if (name === undefined || this.names.has(name)) return name;
    return this.byKey.get(keyOf(name));
  }

  // the part that a rel of `base` goes to, or undefined
  target(base, target) {
    return this.find(lazy.PreserveRead.resolveTarget(base, target.trim()));
  }
}

// Which new name each part gets. `kinds` is a Map of part => kind
const chooseNames = (kinds, finder, typeOf) => {
  const names = new Map();
  const used = new Set(finder.byKey.keys());
  // a picture is known without its extension too
  const pictureOf = name => (/^xl\/media\/(.*)\.[^.]*$/.exec(name) || [])[1];
  const pictures = new Set([...used].map(pictureOf).filter(Boolean));
  const isFree = name => {
    const lower = name.toLowerCase();
    return !used.has(lower) && !used.has(lazy.PreserveRead.relsNameOf(lower)) && !pictures.has(pictureOf(lower));
  };
  const take = name => {
    used.add(name.toLowerCase());
    return name;
  };
  // the next number for each kind, so that many parts take no longer than they must
  const numbers = {};
  const firstFree = (kind, make) => {
    let n = numbers[kind] || 1;
    while (!isFree(make(n))) n++;
    numbers[kind] = n + 1;
    return take(make(n));
  };

  kinds.forEach((kind, part) => {
    const {name, isUsual, make} = KINDS[kind];
    if (isUsual(part)) return;
    if (name) {
      names.set(part, name);
    } else if (kind === 'image') {
      const [, own] = /\.([a-z0-9]{1,8})$/i.exec(part) || [];
      const [, type = 'png'] = /^image\/(?:x-)?([a-z0-9]{1,8})/i.exec(typeOf(part) || '') || [];
      names.set(part, firstFree(kind, n => make(n, own || type)));
    } else {
      names.set(part, firstFree(kind, make));
    }
  });

  // a part that has the name of another one and is not that one
  const moveAway = part => names.set(part, firstFree('other', n => `xl/other/part${n}.${part.split('.').pop()}`));
  [...names.entries()].forEach(([part, name]) => {
    const other = finder.find(name);
    if (other && other !== part && !names.has(other)) moveAway(other);
    // the rels of nobody
    const [rels, own] = [name, part].map(item => finder.find(lazy.PreserveRead.relsNameOf(item)));
    if (rels && rels !== own && !names.has(finder.find(name))) moveAway(rels);
  });
  return names;
};

// How a file gets the usual names, or null if it has them already: {names, contents, original}.
//  names     a Map of the old name of a part => the new one. All others keep theirs
//  contents  a Map of a new name => the bytes of a part that has other names in it now
//  original  gives the name that a part had in the file
// `files` are the names in the zip, without a / at the start, and `get(name)` gives a promise of the
// bytes of one. A file that has the usual names costs a look at a few small parts.
// `parsed`, a Map, gets the long rels by their names, as {text, nodes, events}, for who reads them next: a sheet may have
// many links. A damaged part is as an empty one here. Who reads it says so
const namesWithSlashes = async (files, get, parsed) => {
  const finder = new Finder(files);
  const texts = new Map();
  const textOf = async name => {
    if (name === undefined) return '';
    if (!texts.has(name)) {
      try {
        texts.set(name, (await get(name)).toString());
      } catch (error) {
        if (lazy.Limits.isLimit(error)) throw error;
        texts.set(name, '');
      }
    }
    return texts.get(name);
  };
  let types;
  const loadTypes = async () => {
    if (!types) types = readTypes(await textOf(finder.find(TYPES)));
  };

  const kinds = new Map();
  let isOdd = false;
  const ones = new Set();
  const add = (kind, part) => {
    if (kinds.has(part) || ones.has(kind)) return false;
    if (KINDS[kind].name) ones.add(kind);
    kinds.set(part, kind);
    if (!KINDS[kind].isUsual(part)) isOdd = true;
    return true;
  };
  const walk = async (from, base) => {
    const name = finder.find(base ? lazy.PreserveRead.relsNameOf(base) : RELS);
    if (name === undefined) return;
    if (name !== (base ? lazy.PreserveRead.relsNameOf(base) : RELS)) isOdd = true;
    const next = [];
    const text = await textOf(name);
    const found = lazy.FastSax.read(text);
    if (found && text.length > LONG_RELS) parsed.set(name, {text, ...found});
    relsIn(found, text, type => kindFrom(from, type)).forEach(({Type, Target}) => {
      const kind = kindFrom(from, Type);
      const part = finder.target(base, Target);
      if (!part) return;
      // these two are what all writers use, and what the others can read
      if (Target !== `/${part}` && Target !== relative(base, part)) isOdd = true;
      if (add(kind, part) && FROM[kind]) next.push([kind, part]);
    });
    // eslint-disable-next-line no-await-in-loop
    for (const item of next) await walk(...item);
  };

  if (!finder.names.has(TYPES) && finder.find(TYPES)) isOdd = true;
  await walk('root', '');
  if (!ones.has('book')) {
    let book = finder.find(BOOK);
    if (!book) {
      await loadTypes();
      book = finder.find([...types.keys()].find(name => BOOK_TYPE.test(types.get(name)) && finder.find(name)));
    }
    if (book) {
      add('book', book);
      await walk('book', book);
    }
  }
  if (!isOdd) return null;

  await loadTypes();
  const names = chooseNames(kinds, finder, part => types.get(keyOf(part)));
  const nameOf = part => names.get(part) || part;
  const contents = new Map();
  const sources = new Map(files.map(part => [lazy.PreserveRead.relsNameOf(part).toLowerCase(), part]));
  for (const rels of files.filter(name => /(?:^|\/)_rels\/[^/]*\.rels$/i.test(name))) {
    const isRoot = rels.toLowerCase() === RELS;
    const base = isRoot ? '' : sources.get(rels.toLowerCase());
    if (base !== undefined) {
      const newBase = isRoot ? '' : nameOf(base);
      const newRels = isRoot ? RELS : lazy.PreserveRead.relsNameOf(newBase);
      // eslint-disable-next-line no-await-in-loop
      const text = await textOf(rels);
      const newText = text.replace(REL, tag => {
        const Target = attribute(tag, 'Target');
        if (Target === undefined || attribute(tag, 'TargetMode') === 'External') return tag;
        const part = finder.target(base, Target);
        // one that is missing is still the same
        const path = part ? nameOf(part) : lazy.PreserveRead.resolveTarget(base, Target.trim());
        return path && Target !== `/${path}` ? setAttribute(tag, 'Target', relative(newBase, path)) : tag;
      });
      if (!names.has(rels) && newRels !== rels) names.set(rels, newRels);
      if (newText !== text) contents.set(nameOf(rels), Buffer.from(newText));
    }
  }

  const list = finder.find(TYPES);
  if (list) {
    if (list !== TYPES) names.set(list, TYPES);
    const text = await textOf(list);
    const newText = text.replace(OVERRIDE, tag => {
      const part = finder.find(withoutSlash(attribute(tag, 'PartName') || ''));
      return part && names.has(part) ? setAttribute(tag, 'PartName', `/${names.get(part)}`) : tag;
    });
    if (newText !== text) contents.set(TYPES, Buffer.from(newText));
  }

  const old = new Map([...names].map(([from, to]) => [to, from]));
  return {names, contents, original: name => old.get(name) || name};
};

const hasBackslash = name => name.includes('\\');

// Some programs on Windows write xl\workbook.xml in the zip
const usualNames = (files, get, parsed = new Map()) =>
  (files.some(hasBackslash) ? namesWithBackslashes : namesWithSlashes)(files, get, parsed);

const namesWithBackslashes = async (files, get, parsed) => {
  const originals = new Map(files.filter(name => !hasBackslash(name)).map(name => [name, name]));
  files.forEach(name => {
    const path = withoutSlash(name.replace(/\\/g, '/'));
    if (!originals.has(path)) originals.set(path, name);
  });
  const plan = await namesWithSlashes([...originals.keys()], name => get(originals.get(name)), parsed);
  const {names: more = new Map(), contents = new Map()} = plan || {};
  const names = new Map();
  const old = new Map();
  originals.forEach((name, path) => {
    const usual = more.get(path) || path;
    if (usual !== name) names.set(name, usual);
    old.set(usual, name);
  });
  return {names, contents, original: name => old.get(name) || name};
};

module.exports = {usualNames, withoutSlash, keyOf, readRels, readTypes, BOOK_TYPE, kindFrom, KINDS, RELS, TYPES, BOOK};
