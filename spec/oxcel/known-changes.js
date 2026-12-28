// What oxcel writes in another way than ExcelJS on purpose, about pictures, notes and printing. Each
// change has tests of its own. This takes it out of both files, so that all the rest can be compared.
// ExcelJS shows another picture at times, and has a rel for each place of a picture. It writes no size,
// and one creationId for all, and `editAs` where the format has none
const drawing = xml =>
  xml
    .replace(/ r:(embed|id)="[^"]*"/g, '')
    .replace(/(<xdr:oneCellAnchor) editAs="oneCell"/g, '$1')
    .replace(/<a:off [^>]*><a:ext c[^>]*>/g, '')
    .replace(/(<a16:creationId [^>]*id=")[^"]*/g, '$1');

// `'S'!$A1:$C9` in ExcelJS, and one name for each area. It has no name for a filter
const areas = xml => xml.replace(/<definedName name="_xlnm._FilterDatabase"[^>]*>[^<]*<\/definedName>/g, '').replace('<definedNames></definedNames>', '').replace(/<definedName name="_xlnm.Print_Area"[^>]*>[^<]*<\/definedName>/g, all => all.replace(/\$(?=\d)/g, ''));

// ExcelJS writes the defaults that a file does not say, leaves out some that it says, uses the first number
// of a page always, and does not know `true`
const USUAL = / (orientation="portrait"|(horizontal|vertical)Dpi="4294967295"|scale="100"|(fitToWidth|fitToHeight|firstPageNumber|copies)="1"|useFirstPageNumber="\w+"|pageOrder="downThenOver"|(blackAndWhite|draft|usePrinterDefaults)="(0|false)"|cellComments="[Nn]one"|errors="displayed")/g;
const pageSetup = xml => xml.replace(/<pageSetup [^>]*>/, all => all.replace(USUAL, '')).replace('<pageSetup/>', '');

// ExcelJS adds the days of 1900 to a rounded part of a day: 07:00 is not the same number as in Excel, from
// the 12th digit on. This gives both the nearest millisecond. Only cells with a style have dates
const nearestMs = number => (Math.round((number - 25569) * 864e5) + (25569 * 864e5)) / 864e5;
const dates = xml =>
  xml.replace(/(<c r="\w+"(?: s="\d+")?>(?:<f[^<]*<\/f>)?<v>)(\d+\.\d{8,})(?=<)/g, (all, start, number) => start + nearestMs(+number));

// for a file that says nothing of the height of its rows, ExcelJS writes this, without the height that it needs
const noHeight = xml => xml.replace('<sheetFormatPr customHeight="1"/>', '');

const CHANGES = [
  [/^xl\/worksheets\/sheet\d+\.xml$/, noHeight],
  [/^xl\/worksheets\/sheet\d+\.xml$/, dates],
  [/^xl\/worksheets\/sheet\d+\.xml$/, pageSetup],
  [/^xl\/workbook\.xml$/, areas],
  // ExcelJS makes each size fixed. See auto-sizes.spec.js
  [
    /^xl\/worksheets\/sheet\d+\.xml$/,
    xml => xml.replace(/<(?:row|col|sheetFormatPr) [^>]*>/g, all => all.replace(/ custom(Height|Width)="1"/, '')).replace('<sheetFormatPr/>', ''),
  ],
  // Row.addPageBreak gives another max
  [/^xl\/worksheets\/sheet\d+\.xml$/, xml => xml.replace(/<(row|col)Breaks [^>]*><brk [^>]*max="(16383|1048575)".*?<\/\1Breaks>/g, '').replace(/ alignWithMargins="0"/, '')],
  // ExcelJS forgets these when it reads a file. See `knownOfStyle`
  [/^xl\/styles\.xml$/, xml => xml.replace(/<(family|charset) val="0"\/>|<(color|[fb]gColor) auto="1"\/>/g, '').replace(/<(left|right|top|bottom|diagonal)( style="\w+")?><\/\1>/g, '<$1$2/>')],
  [/^\[Content_Types\]/, xml => xml.replace(/image\/x-(emf|wmf)/g, 'image/$1')],
  [/^xl\/drawings\/drawing\d+\.xml$/, drawing],
  [/^xl\/drawings\/_rels\//, () => ''],
  // ExcelJS gives all notes the same size, and the same author, and some have NaN for a margin
  [/^xl\/comments\d+\.xml$/, xml => xml.replace(/<authors>.*?<\/authors>/, '').replace(/authorId="\d+"/g, '')],
  [/^xl\/drawings\/vmlDrawing\d+\.vml$/, xml => xml.replace(/width:[\d.]+pt;height:[\d.]+pt/g, '').replace(/<x:Anchor>[^<]*/g, '').replace(/NaNmm/g, '1.3mm')],
];

// The same for the models, as the second argument of JSON.stringify: what ExcelJS loses when it reads a file
const LOST = ['preserved', 'rowBreaks', 'colBreaks', 'alignWithMargins', 'scaleWithDoc', 'author', 'workbookProtection', 'defaultFont', 'fileStyles'];
// what it reads in another way: the header and the filters of a table. See tables.spec.js. It also has no
// tooltip of a link, and forgets the results that are 0, false or ''
const OTHERS = ['headerRow', 'filterButton', 'filter', 'customFilters', 'tooltip', 'useFirstPageNumber'];
// It has no place for the automatic color, for a tint of a color that is not of the theme, and for the first
// family and charset of the list
const knownOfStyle = (key, value) => {
  if ((key === 'family' || key === 'charset') && value === 0) return undefined;
  if (!value || typeof value !== 'object') return value;
  if (value.auto === true && Object.keys(value).length === 1) return undefined;
  if (typeof value.tint !== 'number' || value.theme !== undefined) return value;
  const {tint, ...color} = value;
  return color;
};
const known = (key, value) => {
  if (LOST.includes(key) || OTHERS.includes(key) || (key === 'result' && !value)) return undefined;
  const isObject = value && typeof value === 'object' && !Array.isArray(value);
  // of a picture and of a note. A font has a size too
  if ((key === 'look' || key === 'size') && isObject) return undefined;
  // ExcelJS has NaN for the margins of a note without them
  if (key === 'inset' && Array.isArray(value) && !(value[0] >= 0)) return [0.13, ...value.slice(1)];
  // a sheet of a file without one has an empty one
  if (key === 'headerFooter' && isObject && !Object.values(value).some(Boolean)) return null;
  return knownOfStyle(key, value);
};

const withoutKnownChanges = (name, parts) =>
  CHANGES.filter(([names]) => names.test(name)).reduce((xml, [, change]) => change(xml), parts[name].toString());

// The error of a damaged file has the name of the part, and the text of the original one if it says something
const knownError = (actual, expected) => {
  const [, part, more] = /^The file is damaged: (\S+) .*?(?: \((.*)\))?$/s.exec(actual || '') || [];
  const isInternal = /^(Cannot (read|set) prop|undefined is not|.* is not (iterable|a function))/.test(expected);
  return part && (isInternal || more === expected) ? expected : actual;
};

module.exports = {withoutKnownChanges, known, knownOfStyle, knownError};
