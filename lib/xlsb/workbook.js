// xl/workbook.bin and the links to other files
const {eachRecord, Fields} = require('./records');
const {UnknownFormula, cellOf, errorOf, lettersOf, prefixOf, rangeOf} = require('./formula');
const {element, encodeText, textElement, HEAD, MAIN, REL} = require('./xml');

const NAME = 39;
const FILE_VERSION = 128;
const BOOK_PROPERTIES = 153;
const CALCULATION = 157;
const BOOK_VIEW = 158;
const SHEET = 156;
const EXTERNAL_BOOK = 355;
const OWN_BOOK = 357;
const SAME_SHEET = 358;
const PLACEHOLDER_NAME = 361;
const REFERENCES = 362;
const BEGIN_PIVOT_CACHE = 386;
const PROTECTION = 534;
const FILE_SHARING = 548;
const OLE_SIZE = 549;
const FUNCTION_GROUP = 665;
const ADD_IN = 667;
const PROTECTION_ISO = 677;

const yes = value => (value ? 1 : undefined);
const no = value => (value ? undefined : 0);
const password = value => (value ? value.toString(16).toUpperCase().padStart(4, '0') : undefined);
const STATES = [undefined, 'hidden', 'veryHidden'];

// MS-XLSB 2.5.80
const isoPassword = fields => {
  const hash = fields.slice(fields.u32()).toString('base64');
  const salt = fields.slice(fields.u32()).toString('base64');
  return {hash, salt, algorithm: fields.textOrNone()};
};

// if two numbers come next, and the second one is the size of a short text
const hasMore = ({left, view, at}) => left > 8 && view.getUint32(at + 4, true) * 2 <= left - 8;

/* What the other parts need to know of the workbook, and its XML once the names of the tables are known.
   {sheets: [{name, id, relId, state}], names, books, references, caches} */
const readWorkbook = bytes => {
  const book = {
    sheets: [],
    names: [],
    books: [],
    references: [],
    caches: [],
    groups: [],
    views: [],
    iso: '',
  };
  const one = {};
  eachRecord(bytes, (type, fields) => {
    switch (type) {
      case FILE_VERSION: {
        fields.guid();
        const [appName, lastEdited, lowestEdited, rupBuild] = [
          fields.text(),
          fields.text(),
          fields.text(),
          fields.text(),
        ];
        one.version = element('fileVersion', {
          appName,
          lastEdited,
          lowestEdited,
          rupBuild,
        });
        break;
      }
      case FILE_SHARING: {
        const [isReadOnly, hash] = [fields.u16(), fields.u16()];
        one.sharing = element('fileSharing', {
          readOnlyRecommended: yes(isReadOnly),
          userName: fields.textOrNone(),
          reservationPassword: password(hash),
        });
        break;
      }
      case BOOK_PROPERTIES:
        one.properties = propertiesXml(fields, book);
        break;
      case PROTECTION_ISO: {
        const [spinCount, revisionsSpinCount] = [fields.u32(), fields.u32()];
        const flags = fields.u16();
        const own = isoPassword(fields);
        const revisions = isoPassword(fields);
        book.iso = {
          ...protectionOf(flags),
          ...(own.hash && {
            workbookAlgorithmName: own.algorithm,
            workbookHashValue: own.hash,
            workbookSaltValue: own.salt,
            workbookSpinCount: spinCount,
          }),
          ...(revisions.hash && {
            revisionsAlgorithmName: revisions.algorithm,
            revisionsHashValue: revisions.hash,
            revisionsSaltValue: revisions.salt,
            revisionsSpinCount,
          }),
        };
        break;
      }
      case PROTECTION: {
        const [workbookPassword, revisionsPassword] = [
          password(fields.u16()),
          password(fields.u16()),
        ];
        // the newer one says the same with a better password
        one.protection = element(
          'workbookProtection',
          book.iso || {
            workbookPassword,
            revisionsPassword,
            ...protectionOf(fields.u16()),
          }
        );
        break;
      }
      case BOOK_VIEW: {
        const [xWindow, yWindow, windowWidth, windowHeight] = [
          fields.i32(),
          fields.i32(),
          fields.u32(),
          fields.u32(),
        ];
        const [tabRatio, firstSheet, activeTab, flags] = [
          fields.u32(),
          fields.u32(),
          fields.u32(),
          fields.u8(),
        ];
        let visibility;
        if (flags & 2) visibility = 'veryHidden';
        else if (flags & 1) visibility = 'hidden';
        book.views.push(
          element('workbookView', {
            visibility,
            minimized: yes(flags & 4),
            showHorizontalScroll: no(flags & 8),
            showVerticalScroll: no(flags & 0x10),
            showSheetTabs: no(flags & 0x20),
            xWindow,
            yWindow,
            windowWidth,
            windowHeight,
            tabRatio,
            firstSheet: firstSheet || undefined,
            activeTab: activeTab || undefined,
            autoFilterDateGrouping: no(flags & 0x40),
          })
        );
        break;
      }
      case SHEET: {
        const state = fields.u32();
        // the first versions of the format had one more number, which is 0
        const id = fields.u32() || (hasMore(fields) ? fields.u32() : 0);
        book.sheets.push({
          state: STATES[state],
          id,
          relId: fields.textOrNone(),
          name: fields.text(),
        });
        break;
      }
      case FUNCTION_GROUP:
        book.groups.push(element('functionGroup', {name: fields.text()}));
        break;
      case OWN_BOOK:
      case SAME_SHEET:
        book.books.push({kind: 'own'});
        break;
      case ADD_IN:
        book.books.push({kind: 'addIn', names: []});
        break;
      case PLACEHOLDER_NAME: {
        const {names} = book.books[book.books.length - 1] || {};
        if (names) names.push(fields.text());
        break;
      }
      case EXTERNAL_BOOK: {
        const number = book.books.filter(({kind}) => kind === 'external').length + 1;
        book.books.push({
          kind: 'external',
          number,
          relId: fields.textOrNone(),
          names: [],
          sheets: [],
        });
        break;
      }
      case REFERENCES:
        for (let left = Math.min(fields.u32(), fields.left / 12); left >= 1; left--) {
          book.references.push({
            book: fields.u32(),
            first: fields.i32(),
            last: fields.i32(),
          });
        }
        break;
      case NAME:
        book.names.push(readName(fields));
        break;
      case CALCULATION:
        one.calculation = calculationXml(fields);
        break;
      case OLE_SIZE:
        one.oleSize = element('oleSize', {ref: rangeOf(fields.range())});
        break;
      case BEGIN_PIVOT_CACHE:
        book.caches.push({id: fields.u32(), relId: fields.textOrNone()});
        break;
      default:
    }
  });
  return {...book, one};
};

const protectionOf = flags => ({
  lockStructure: yes(flags & 1),
  lockWindows: yes(flags & 2),
  lockRevision: yes(flags & 4),
});

const propertiesXml = (fields, book) => {
  const flags = fields.u32();
  const theme = fields.u32();
  const codeName = fields.left >= 4 ? fields.text() : '';
  const bit = at => (flags >> at) & 1;
  book.is1904 = !!bit(0);
  return element('workbookPr', {
    date1904: yes(bit(0)),
    showObjects: [undefined, 'placeholders', 'none'][(flags >> 13) & 3],
    showBorderUnselectedTables: bit(2) ? 0 : undefined,
    filterPrivacy: yes(bit(3)),
    promptedSolutions: yes(bit(4)),
    showInkAnnotation: no(bit(5)),
    backupFile: yes(bit(6)),
    saveExternalLinkValues: bit(7) ? 0 : undefined,
    updateLinks: [undefined, 'never', 'always'][(flags >> 8) & 3],
    codeName: codeName || undefined,
    hidePivotFieldList: yes(bit(10)),
    showPivotChartFilter: yes(bit(15)),
    publishItems: yes(bit(11)),
    checkCompatibility: yes(bit(12)),
    autoCompressPictures: no(bit(16)),
    refreshAllConnections: yes(bit(18)),
    defaultThemeVersion: theme || undefined,
  });
};

const CALCULATION_MODES = ['manual', undefined, 'autoNoTable'];
const calculationXml = fields => {
  const [calcId, mode, count] = [fields.u32(), fields.u32(), fields.u32()];
  const delta = fields.f64();
  const threads = fields.u32();
  const flags = fields.u16();
  return element('calcPr', {
    calcId,
    calcMode: CALCULATION_MODES[mode],
    fullCalcOnLoad: yes(flags & 1),
    refMode: flags & 2 ? undefined : 'R1C1',
    iterate: yes(flags & 4),
    iterateCount: count === 100 ? undefined : count,
    iterateDelta: delta === 0.001 ? undefined : delta,
    fullPrecision: no(flags & 8),
    calcCompleted: flags & 0x10 ? 0 : undefined,
    calcOnSave: no(flags & 0x20),
    concurrentCalc: no(flags & 0x40),
    concurrentManualCount: flags & 0x80 ? threads : undefined,
    forceFullCalc: yes(flags & 0x100),
  });
};

// The formula is for later: it can be about a name that comes after it. MS-XLSB 2.4.718
const readName = fields => {
  const flags = fields.u32();
  const key = fields.u8();
  const scope = fields.i32();
  let name = fields.text();
  if (flags & 0x20 && !name.startsWith('_xlnm.')) name = `_xlnm.${name}`;
  const tokens = Buffer.from(fields.slice(fields.u32()));
  const extra = Buffer.from(fields.left >= 4 ? fields.slice(fields.u32()) : []);
  const comment = fields.left >= 4 ? fields.textOrNone() : undefined;
  let description;
  let help;
  if (flags & 8 && fields.left >= 12) {
    fields.textOrNone();
    [description, help] = [fields.textOrNone(), fields.textOrNone()];
  }
  return {name, scope, flags, key, tokens, extra, comment, description, help};
};

const nameXml = (
  {name, scope, flags, key, tokens, extra, comment, description, help},
  formulas,
  count
) => {
  // A function that is newer than the format, or a name that a formula has and nobody has defined: the formulas have it.
  // A macro of VBA has no formula either
  if (flags & 0x20000 || (!tokens.length && !(flags & 4))) return '';
  let text;
  try {
    text = tokens.length ? formulas.text(tokens, extra, {isName: true}) : undefined;
  } catch (error) {
    if (!(error instanceof UnknownFormula)) throw error;
  }
  if (text === undefined) {
    // a macro of VBA has none
    if (!(flags & 4)) {
      count(name);
      return '';
    }
    text = '#NAME?';
  }
  return `${element('definedName', {
    name,
    comment: comment || undefined,
    description: description || undefined,
    help: help || undefined,
    localSheetId: scope < 0 ? undefined : scope,
    hidden: yes(flags & 1),
    function: yes(flags & 2),
    vbProcedure: yes(flags & 4),
    // of a macro of Excel 4.0
    xlm: yes(flags & 8 && !(flags & 4)),
    functionGroupId: (flags >> 6) & 0x1ff || undefined,
    shortcutKey: key ? String.fromCharCode(key) : undefined,
    publishToServer: yes(flags & 0x8000),
    workbookParameter: yes(flags & 0x10000),
  }).slice(0, -2)}>${encodeText(text)}</definedName>`;
};

const workbookXml = (
  {one, views, sheets, groups, books, names, caches},
  formulas,
  {ext, lostName}
) => {
  const externals = books.filter(({kind}) => kind === 'external');
  const list = names.map(name => nameXml(name, formulas, lostName));
  return (
    HEAD +
    element(
      'workbook',
      {xmlns: MAIN, 'xmlns:r': REL},
      one.version,
      one.sharing,
      one.properties,
      one.protection,
      views.length > 0 && element('bookViews', undefined, views),
      element(
        'sheets',
        undefined,
        sheets.map(({name, id, state, relId}) =>
          element('sheet', {name, sheetId: id, state, 'r:id': relId})
        )
      ),
      groups.length > 0 && element('functionGroups', undefined, groups),
      externals.length > 0 &&
        element(
          'externalReferences',
          undefined,
          externals.map(({relId}) => element('externalReference', {'r:id': relId}))
        ),
      list.some(Boolean) && element('definedNames', undefined, list),
      one.calculation,
      one.oleSize,
      caches.length > 0 &&
        element(
          'pivotCaches',
          undefined,
          caches.map(({id, relId}) => element('pivotCache', {cacheId: id, 'r:id': relId}))
        ),
      ext
    )
  );
};

const SHEET_NAMES = 359;
const BEGIN_BOOK = 360;
const BEGIN_CELLS = 363;
const END_CELLS = 364;
const ROW = 366;
const BLANK = 367;
const NUMBER = 368;
const BOOLEAN = 369;
const ERROR = 370;
const STRING = 371;
const BEGIN_NAME = 577;
const BEGIN_VALUES = 578;
const VALUE_NUMBER = 580;
const VALUE_ERROR = 581;
const VALUE_STRING = 582;
const VALUE_NONE = 583;
const VALUE_BOOLEAN = 584;
const NAME_FORMULA = 585;
const NAME_BITS = 586;

/* A part with a link to another file: {xml, sheets, names}. The formula of a name there is only a reference.
   MS-XLSB 2.1.7.25 */
const readLink = bytes => {
  const link = {sheets: [], names: [], tables: []};
  let kind = 0;
  let texts = [];
  let table;
  let row;
  const cell = (fields, type, value) => {
    if (!row) return;
    const ref = cellOf(row.at, fields.u32());
    const text = value && value();
    row.cells.push(
      element('cell', {r: ref, t: type}, text !== undefined && textElement('v', text))
    );
  };
  const last = () => link.names[link.names.length - 1] || {values: []};
  const value = (type, text) =>
    last().values.push(element('value', {t: type}, text !== undefined && textElement('val', text)));
  eachRecord(bytes, (type, fields) => {
    switch (type) {
      case BEGIN_BOOK:
        kind = fields.u16();
        texts = [fields.textOrNone(), fields.textOrNone()];
        break;
      case SHEET_NAMES:
        for (let left = fields.u32(); left > 0; left--) link.sheets.push(fields.text());
        break;
      case BEGIN_CELLS:
        table = {
          id: fields.u32(),
          refreshError: yes(fields.u8() & 1),
          rows: [],
        };
        link.tables.push(table);
        break;
      case END_CELLS:
        table = undefined;
        row = undefined;
        break;
      case ROW:
        row = {at: fields.u32(), cells: []};
        if (table) table.rows.push(row);
        break;
      case BLANK:
        cell(fields);
        break;
      case NUMBER:
        cell(fields, undefined, () => String(fields.f64()));
        break;
      case BOOLEAN:
        cell(fields, 'b', () => String(fields.u8()));
        break;
      case ERROR:
        cell(fields, 'e', () => errorOf(fields.u8()));
        break;
      case STRING:
        cell(fields, 'str', () => fields.text());
        break;
      case BEGIN_NAME:
        link.names.push({name: fields.text(), values: []});
        break;
      case NAME_FORMULA: {
        const size = fields.u32();
        last().tokens = Buffer.from(fields.slice(Math.min(size, fields.left)));
        break;
      }
      case NAME_BITS: {
        const name = last();
        name.flags = fields.u16();
        // the number of a sheet, from 1
        const scope = fields.left >= 4 ? fields.u32() : 0;
        if (kind === 0 && scope) name.scope = scope - 1;
        break;
      }
      case BEGIN_VALUES:
        Object.assign(last(), {rows: fields.u32(), cols: fields.u32()});
        break;
      case VALUE_NUMBER:
        value(undefined, String(fields.f64()));
        break;
      case VALUE_BOOLEAN:
        value('b', String(fields.u8()));
        break;
      case VALUE_ERROR:
        value('e', errorOf(fields.u8()));
        break;
      case VALUE_STRING:
        value('str', fields.text());
        break;
      case VALUE_NONE:
        value('nil');
        break;
      default:
    }
  });
  link.xml =
    HEAD + element('externalLink', {xmlns: MAIN, 'xmlns:r': REL}, linkXml(kind, texts, link));
  return link;
};

// What a name of another file is about. It has rows of two bytes, like an .xls. MS-XLSB 2.5.48
const outerReference = (tokens, sheets) => {
  if (!tokens || tokens.length < 2) return undefined;
  const fields = new Fields(tokens);
  const type = fields.u8();
  if (type === 0x1c) return `=${errorOf(fields.u8())}`;
  const names = [...new Set([fields.i16(), fields.i16()])].map(at => sheets[at]);
  if (names.includes(undefined) || (type !== 0x3a && type !== 0x3b)) return '=#REF!';
  const isArea = type === 0x3b;
  const rows = [fields.u16(), isArea && fields.u16()];
  const cols = [fields.u16(), isArea && fields.u16()];
  const cell = i => `$${lettersOf(cols[i] & 0x3fff)}$${rows[i] + 1}`;
  return `=${prefixOf(names)}${cell(0)}${isArea ? `:${cell(1)}` : ''}`;
};

const linkXml = (kind, [first, second], link) => {
  if (kind !== 0) {
    const items = link.names.map(({name, flags = 0, rows, cols, values}) => ({
      attributes: {name, advise: yes(flags & 2), preferPic: yes(flags & 4)},
      ole: yes(flags & 0x10),
      icon: yes(flags & 0x20),
      values:
        values.length > 0 &&
        element(
          'values',
          {
            rows: rows === 1 ? undefined : rows,
            cols: cols === 1 ? undefined : cols,
          },
          values
        ),
    }));
    return kind === 1
      ? element(
          'ddeLink',
          {ddeService: first, ddeTopic: second},
          items.length > 0 &&
            element(
              'ddeItems',
              undefined,
              items.map(({attributes, ole, values}) =>
                element('ddeItem', {...attributes, ole}, values)
              )
            )
        )
      : element(
          'oleLink',
          {'r:id': first, progId: second},
          items.length > 0 &&
            element(
              'oleItems',
              undefined,
              items.map(({attributes, icon}) => element('oleItem', {...attributes, icon}))
            )
        );
  }
  return element(
    'externalBook',
    {'r:id': first},
    link.sheets.length > 0 &&
      element(
        'sheetNames',
        undefined,
        link.sheets.map(val => element('sheetName', {val}))
      ),
    link.names.length > 0 &&
      element(
        'definedNames',
        undefined,
        link.names.map(({name, tokens, scope}) =>
          element('definedName', {
            name,
            refersTo: outerReference(tokens, link.sheets),
            sheetId: scope,
          })
        )
      ),
    link.tables.length > 0 &&
      element(
        'sheetDataSet',
        undefined,
        link.tables.map(({id, refreshError, rows}) =>
          element(
            'sheetData',
            {sheetId: id, refreshError},
            rows.map(({at, cells}) => element('row', {r: at + 1}, cells))
          )
        )
      )
  );
};

module.exports = {readWorkbook, workbookXml, readLink, isoPassword, password};
