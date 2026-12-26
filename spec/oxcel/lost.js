// Compares a file with what oxcel writes after it has read it, and tells what is not there any more.
// `lostOf(before, after)` takes what `check` in package.js gives.
//
// The parts of two files are pairs if the same kind of rel goes to them from the same place. For
// each pair, all that the XML says must still be said: each attribute and each text, with the names of
// the elements around it. More may be there, and the order is a thing for `check`.
const {SaxesParser} = require('saxes');

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XMLNS = 'http://www.w3.org/2000/xmlns/';

// What may go, or may change, and why. `kind file-path`: see factsOf
const ALLOWED = [
  // parts
  [/^part .*calcChain\+xml$/, 'Excel makes the order of the formulas again'],
  [/^part .*digital-signature/, 'a signature of the old file is wrong for the new one'],

  // ids and defaults that have no meaning for the user
  [/ @(xmlns|Ignorable|uid)/, 'how the XML is written'],
  [/@uid=/, 'an id for the changes of a shared file'],
  [/@Ignorable=/, 'how the XML is written'],
  [/^worksheet .*\/row@(spans|dyDescent)=/, 'a hint to read the rows faster, and the space below a text'],
  [/^worksheet worksheet\/sheetFormatPr@dyDescent=/, 'the space below a text'],
  [/^worksheet .*\/(row|c)@s=/, 'the list of the formats of the cells is a new one. The formats are tested elsewhere'],
  [/^worksheet .*\/col@style=/, 'the same'],
  [/^worksheet .*\/row@(customFormat|customHeight|ht)=/, 'the model has the height and the format of a row'],
  [/^worksheet .*\/c@t=/, 'texts go to the list of shared strings'],
  [/^worksheet .*\/c\/(v|is)/, 'values are tested elsewhere: a text has another number in the list of strings'],
  [/^worksheet .*\/c\/f@(ca|si|ref|t)=/, 'the kinds of formulas are tested elsewhere'],
  [/^worksheet .*\/(c|row)@empty=/, 'a cell without a value, or a row without cells, with the format of all others'],
  [/^worksheet .*\/selection@(pane=topLeft|activeCell=A1|sqref=A1)$/, 'the default'],
  [/^worksheet worksheet\/(sheetProtection|sheetPr\/pageSetUpPr)$/, 'says nothing without attributes'],
  [/^worksheet .*\/sheetProtection@(selectLockedCells|selectUnlockedCells|objects|scenarios)=0$/, 'the default'],
  [/^worksheet .*\/sheetProtection@((format|insert|delete)\w+|sort|autoFilter|pivotTables)=1$/, 'the default'],
  [/^worksheet .*\/dataValidation@show\w+=0$/, 'the default'],
  [/^worksheet .*\/headerFooter\/\w+$/, 'an empty text'],
  [/^worksheet .*\/cfRule\/extLst\/ext\/id#/, 'a new id, that both places have'],
  [/^worksheet .*\/headerFooter\/\w+@space=preserve$/, 'how the XML is written'],
  [/^(worksheet .*\/sheetPr|workbook .*\/workbookPr)@codeName=/, 'only macros use this name, and it stays with them'],
  [/^workbook .*\/workbookView@visibility=visible$/, 'the default'],
  [/^sharedStrings sst@uniqueCount=/, 'counted again'],
  [/^worksheet worksheet\/dimension@ref=/, 'counted again'],
  [/^worksheet .*(@dxfId=)/, 'the list of the formats may be a new one'],
  [/^(worksheet|sharedStrings) .*\/phoneticPr@fontId=/, 'the list of the fonts is a new one'],
  [/^worksheet .*\/ext(@uri=\{CCE6A557|\/dataValidations\/)/i, 'Excel 2010 has a normal list for cells of another sheet, and oxcel writes that'],
  [/^worksheet .*\/cfRule@id=/, 'a new id, that both places have'],
  [/^worksheet .*\/pivotSelection/, 'a place in a pivot table may be gone'],
  [/^worksheet .*\/hyperlinks\/hyperlink@(display|location)=/, 'the cell has the text'],
  [/^workbook workbook\/(AlternateContent|revisionPtr)/, 'where the file was, and its version in the cloud'],
  [/^workbook workbook\/definedNames$/, 'an empty list'],
  [/^workbook workbook\/workbookProtection$/, 'one that locks nothing'],
  [/^workbook workbook\/calcPr@calcId=/, 'with an old number Excel calculates all formulas again, as it must'],

  [/^styles styleSheet\/(fonts|fills|borders|cellXfs|cellStyleXfs|cellStyles|numFmts)\b/, 'the lists of the formats are new ones, and tested elsewhere'],
  [/@count=/, 'counted again'],
  [/^table table@(totalsRowShown=(1|true)$|headerRowCount=|totalsRowCount=|insertRow=)/, 'a default that oxcel writes in another way'],
  [/^table .*@dxfId=|@dataDxfId=/, 'the list of the formats may be a new one'],

  [/^comments .*\/comment@(authorId|shapeId)=/, 'the list of the authors is a new one'],
  [/^comments .*\/rPr\//, 'fonts are tested elsewhere'],
  [/^vmlDrawing .*\/shapelayout\//, 'the numbers of the shapes are given again'],
  [/^vmlDrawing .*\/shape@id=/, 'the same'],

  [/^drawing wsDr\/(twoCellAnchor|oneCellAnchor)\/pic\b/, 'pictures are in the model'],
  [/^extended-properties Properties\/(HeadingPairs|TitlesOfParts|HLinks|Application|DocSecurity)/, 'written for the new file'],
];

const kindOf = type => type.replace(/\+(xml|data)$/, '').replace(/^.*[./](?=[\w-]+$)/, '').replace(/^main$/, 'workbook');

// Excel writes 17 digits, and JavaScript as many as it needs
const numberOf = text => (/^-?\d+\.\d+$/.test(text) ? String(+text) : text);

// [fact] of an XML part: `path@name=value` for each attribute and `path#text` for each text
const factsOf = (xml, rels) => {
  const facts = [];
  const parser = new SaxesParser({xmlns: true});
  const path = [];
  let text = '';
  let hasCells = false;
  let address;
  const places = {}; // of the addresses of the last cell and the last row
  const flush = () => {
    // 'Sheet'!A1 and Sheet!A1 are the same name
    const plain = path[path.length - 1] === 'definedName' ? text.replace(/'([^']+)'!/g, '$1!') : text;
    if (text.trim()) facts.push(`${path.join('/')}#${plain.replace(/\r\n/g, '\n')}`);
    text = '';
  };
  parser.on('error', error => {
    throw error;
  });
  parser.on('opentag', ({local, attributes}) => {
    flush();
    path.push(local);
    if (local === 'c') address = (attributes.r || {}).value;
    // the values are tested elsewhere, but each one must be there
    if (local === 'v' && path.includes('sheetData')) facts.push(`value of ${address}`);
    let hasAny = false;
    Object.values(attributes).forEach(({name, local: own, uri, value}) => {
      if (uri === XMLNS || name === 'xmlns') return;
      hasAny = true;
      if (own === 'r') places[local] = facts.length;
      const rel = (uri === REL || name === 'o:relid') && rels[value];
      facts.push(`${path.join('/')}@${own}=${rel ? `rel ${rel.Type}` : numberOf(value)}`);
    });
    if (!hasAny) facts.push(path.join('/'));
  });
  parser.on('text', value => {
    text += value;
  });
  parser.on('cdata', value => {
    text += value;
  });
  parser.on('closetag', ({local, isSelfClosing}) => {
    flush();
    // a cell with only a format, or a row with only these
    if (local === 'c' && !isSelfClosing) hasCells = true;
    if ((local === 'c' && isSelfClosing) || (local === 'row' && !hasCells)) {
      const i = places[local];
      if (facts[i]) facts[i] = facts[i].replace(`/${local}@r=`, `/${local}@empty=`);
    }
    if (local === 'row') hasCells = false;
    path.pop();
  });
  parser.write(xml).close();
  return facts;
};

const minus = (before, after) => {
  const counts = new Map();
  after.forEach(fact => counts.set(fact, (counts.get(fact) || 0) + 1));
  return before.filter(fact => {
    const count = counts.get(fact) || 0;
    if (count) counts.set(fact, count - 1);
    return !count;
  });
};

const isXml = type => /xml$|vmlDrawing$/i.test(type || '');
const closeTags = text => text.replace(/<(br|hr)\s*>/gi, '<$1/>');

const lostOf = (before, after, allowed = []) => {
  const lost = [];
  const rules = ALLOWED.concat(allowed.map(pattern => [pattern]));
  const add = (what, name) => {
    if (!rules.some(([pattern]) => pattern.test(what))) lost.push(`${name}: ${what}`);
  };
  const seen = new Set();

  const compare = (from, to) => {
    const kind = kindOf(before.typeOf(from) || '');
    const [old, now] = [before.parts[from], after.parts[to]];
    if (old.equals(now)) return;
    if (!isXml(before.typeOf(from))) {
      add(`bytes ${before.typeOf(from)}`, from);
      return;
    }
    const facts = file => name => factsOf(closeTags(file.parts[name].toString()), file.rels[name] || {});
    const present = facts(after)(to);
    // an element without attributes may have some now
    const elements = new Set(present.map(fact => fact.replace(/[@#][^]*$/, '')));
    const isThere = fact => !/[@#]/.test(fact) && elements.has(fact);
    new Set(minus(facts(before)(from), present)).forEach(fact => isThere(fact) || add(`${kind} ${fact}`, from));
  };

  const walk = (from, to) => {
    if (seen.has(from)) return;
    seen.add(from);
    if (from) compare(from, to);
    const rest = Object.values(after.rels[to] || {});
    const take = test => {
      const at = rest.findIndex(test);
      return at < 0 ? undefined : rest.splice(at, 1)[0];
    };
    const sheetName = (file, part) => (file.sheets.find(sheet => sheet.part === part) || {}).name;
    const rels = Object.values(before.rels[from] || {});
    const isSame = (a, b) => a.Type === b.Type && (!!a.part) === (!!b.part) && (!b.part ? a.Target === b.Target : true);
    const pairs = new Map();
    const pass = test =>
      rels.forEach(rel => {
        if (pairs.has(rel)) return;
        const found = take(other => isSame(rel, other) && test(rel, other));
        if (found) pairs.set(rel, found);
      });
    if (from === 'xl/workbook.xml') pass((a, b) => a.part && sheetName(before, a.part) !== undefined && sheetName(before, a.part) === sheetName(after, b.part));
    pass((a, b) => a.part && before.parts[a.part].equals(after.parts[b.part]));
    pass((a, b) => a.Id === b.Id);
    pass(() => true);
    rels.forEach(rel => {
      const other = pairs.get(rel);
      if (!other) add(rel.part ? `part ${before.typeOf(rel.part)}` : `rel ${rel.Type} ${rel.Target}`, `${from} ${rel.Id}`);
      else if (rel.part) walk(rel.part, other.part);
    });
  };
  walk('', '');
  return lost;
};

module.exports = {lostOf, factsOf, minus, kindOf};
