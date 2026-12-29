// The names of the parts of a file are free: xl/worksheets/hoja.xml is a sheet if a rel says so. But the
// engines, ExcelJS and most of the code here know a part by the name that Excel gives it. So a file with
// other names becomes one with the usual names before anybody reads it: `usualNames` says how.
//
// Who points to a part says what it is, and [Content_Types].xml does so for a workbook that no rel has.
const RelType = require('./rel-type');
const {resolveTarget, relsNameOf} = require('./targets');
const lazy = require('../utils/lazy')({
  Limits: () => require('../engine/limits'),
  Strict: () => require('./strict'),
  FastSax: () => require('../utils/fast-sax'),
  Encoding: () => require('./encoding'),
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
const kindFrom = (from, type = '') => FROM[from][type.startsWith(STRICT) ? lazy.Strict.nameOf(type) : type];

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
  ['Id', 'Type', 'Target', 'TargetMode', 'PartName', 'ContentType'].map(name => [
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
const isPart = ({name, attributes: {Target, TargetMode}}) =>
  Target !== undefined && TargetMode !== 'External' && /(?:^|:)Relationship$/.test(name);
const attributesOf = ({attributes}) => attributes;
const relsIn = (found, text, isWanted) => {
  if (!found) return readRels(text, isWanted);
  // most have the type of the one before
  let last;
  let isGood = false;
  const wanted = found.nodes.filter(({attributes: {Type = ''}}) => {
    if (Type !== last) isGood = !!isWanted((last = Type));
    return isGood;
  });
  return wanted.filter(isPart).map(attributesOf);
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

// Some programs for Windows write xl\workbook.xml in the zip, and Excel reads it as xl/workbook.xml
const withSlashes = name => withoutSlash(name.includes('\\') ? name.replace(/\\/g, '/') : name);

// A name of a part as Excel compares it: big and small letters are the same, and so are o and %6F
const keyOf = name => {
  const path = withSlashes(name);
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

  // The rels of a part, or undefined. Most sheets have none, and a file may have many sheets: if no part of their
  // folder has rels, one look is enough for all of them
  relsOf(part) {
    const folder = part.slice(0, part.lastIndexOf('/') + 1);
    if (folder !== this._folder) {
      if (!this._withRels) {
        const all = [...this.names];
        // a name with a % may be the same as one without it
        this._isOdd = all.some(name => name.includes('%'));
        const rels = all.map(name => name.toLowerCase()).filter(name => name.endsWith('.rels'));
        this._withRels = new Set(rels.map(name => name.slice(0, name.lastIndexOf('/') + 1)));
      }
      this._folder = folder;
      this._hasRels = this._isOdd || this._withRels.has(`${folder.toLowerCase()}_rels/`);
    }
    return this._hasRels ? this.find(relsNameOf(part)) : undefined;
  }

  // the part that a rel of `base` goes to, or undefined
  target(base, target) {
    return this.find(resolveTarget(base, target.trim()));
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
    return !used.has(lower) && !used.has(relsNameOf(lower)) && !pictures.has(pictureOf(lower));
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
    const [rels, own] = [name, part].map(item => finder.find(relsNameOf(item)));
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
// A "Strict Open XML" file has other names for the namespaces too, and comes out as an ordinary one.
// `parsed`, a Map, gets the long rels by their names, as {text, nodes, events}, for who reads them next: a sheet may have
// many links. A damaged part is as an empty one here. Who reads it says so.
// `isEncoded` is true if some part is not UTF-8. See encoding.js
const namesOf = async (files, getBytes, parsed, isEncoded) => {
  const get = async name => {
    const bytes = await getBytes(name);
    return isEncoded && lazy.Strict.isXml(name) ? lazy.Encoding.toUtf8(bytes) : bytes;
  };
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
  let isStrict = false;
  const ones = new Set();
  const add = (kind, part) => {
    if (kinds.has(part) || ones.has(kind)) return false;
    if (KINDS[kind].name) ones.add(kind);
    kinds.set(part, kind);
    if (!KINDS[kind].isUsual(part)) isOdd = true;
    return true;
  };
  const walk = async (from, base) => {
    const name = base ? finder.relsOf(base) : finder.find(RELS);
    if (name === undefined) return;
    if (name !== (base ? relsNameOf(base) : RELS)) isOdd = true;
    const next = [];
    const text = await textOf(name);
    const found = lazy.FastSax.read(text);
    if (found && text.length > LONG_RELS) parsed.set(name, {text, ...found});
    relsIn(found, text, type => kindFrom(from, type)).forEach(({Type, Target}) => {
      const kind = kindFrom(from, Type);
      const part = finder.target(base, Target);
      if (Type.startsWith(STRICT)) isStrict = true;
      if (!part) return;
      // these two are what all writers use, and what the others can read
      if (Target !== `/${part}` && Target !== relative(base, part)) isOdd = true;
      if (add(kind, part) && FROM[kind]) next.push([kind, part]);
    });
    // eslint-disable-next-line no-await-in-loop
    for (const item of next) if (finder.relsOf(item[1]) !== undefined) await walk(...item);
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
  if (!isOdd && !isStrict && !isEncoded) return null;

  await loadTypes();
  const names = chooseNames(kinds, finder, part => types.get(keyOf(part)));
  const nameOf = part => names.get(part) || part;
  const contents = new Map();
  const sources = new Map(files.map(part => [keyOf(relsNameOf(part)), part]));
  for (const rels of files.filter(name => /(?:^|\/)_rels\/[^/]*\.rels$/.test(keyOf(name)))) {
    const isRoot = keyOf(rels) === RELS;
    const base = isRoot ? '' : sources.get(keyOf(rels));
    if (base !== undefined) {
      const newBase = isRoot ? '' : nameOf(base);
      const newRels = isRoot ? RELS : relsNameOf(newBase);
      // eslint-disable-next-line no-await-in-loop
      const text = await textOf(rels);
      const newText = text.replace(REL, tag => {
        const Target = attribute(tag, 'Target');
        if (Target === undefined || attribute(tag, 'TargetMode') === 'External') return tag;
        const part = finder.target(base, Target);
        // one that is missing is still the same
        const path = part ? nameOf(part) : resolveTarget(base, Target.trim());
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
      const part = finder.find((attribute(tag, 'PartName') || '').replace(/^\//, ''));
      return part && names.has(part) ? setAttribute(tag, 'PartName', `/${names.get(part)}`) : tag;
    });
    if (newText !== text) contents.set(TYPES, Buffer.from(newText));
  }

  if (isStrict || isEncoded) {
    for (const part of files.filter(lazy.Strict.isXml)) {
      const name = nameOf(part);
      try {
        // eslint-disable-next-line no-await-in-loop
        const bytes = contents.get(name) || (await getBytes(part));
        const plain = isEncoded ? lazy.Encoding.toUtf8(bytes) : bytes;
        const usual = isStrict ? lazy.Strict.toUsual(plain, name === BOOK) : plain;
        if (usual !== bytes) contents.set(name, usual);
      } catch (error) {
        if (lazy.Limits.isLimit(error)) throw error;
      }
    }
  }

  const old = new Map([...names].map(([from, to]) => [to, from]));
  return {names, contents, original: name => old.get(name) || name};
};

// The same for a file with xl\workbook.xml. See withSlashes
const usualNames = async (files, get, parsed = new Map(), isEncoded = false) => {
  if (!files.some(name => name.includes('\\'))) return namesOf(files, get, parsed, isEncoded);
  const taken = new Set(files);
  const written = new Map();
  const list = files.map(name => {
    const usual = withSlashes(name);
    if (usual === name || taken.has(usual)) return name;
    taken.add(usual);
    written.set(usual, name);
    return usual;
  });
  const writtenAs = name => written.get(name) || name;
  const plan = await namesOf(list, name => get(writtenAs(name)), parsed, isEncoded);
  const names = new Map(plan ? plan.names : []);
  written.forEach((name, usual) => {
    names.set(name, names.get(usual) || usual);
    names.delete(usual);
  });
  return {
    names,
    contents: plan ? plan.contents : new Map(),
    original: name => writtenAs(plan ? plan.original(name) : name),
  };
};

module.exports = {
  usualNames,
  withoutSlash,
  withSlashes,
  keyOf,
  readRels,
  readTypes,
  BOOK_TYPE,
  kindFrom,
  KINDS,
  Finder,
  REL,
  OVERRIDE,
  attribute,
  setAttribute,
  relative,
  RELS,
  TYPES,
  BOOK,
};
