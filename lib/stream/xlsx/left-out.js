// What a file has and WorkbookReader does not give, for its `warnings`. Only the names of the parts and
// their types say it: nobody reads the parts, because that is what a stream is for.

const office = text => new RegExp(`(?:${text})(?:\\+xml)?$`, 'i');
const folder = (name, file) => new RegExp(`(?:^|/)${name}/${file}\\d*\\.xml$`);

// The key of the message in ../../xlsx/keep/warnings.js, the type of its main part, and the name that Excel
// gives to it. The rest of its parts, as the colors of a chart, do not count
const KINDS = [
  ['charts.stream', office('drawingml\\.chart|chartex'), folder('charts', 'chart(?:ex)?')],
  ['pivotTables.stream', office('spreadsheetml\\.pivotTable'), folder('pivottables', 'pivottable')],
  ['tables.stream', office('spreadsheetml\\.table'), folder('tables', 'table')],
  ['queryTables.stream', office('spreadsheetml\\.(?:queryTable|connections)'), /(?:^|\/)(?:querytable|connections)\d*\.xml$/],
  ['queryTables.stream', /\.model\+data$/i, /(?:^|\/)model\/item\d*\.data$/],
  ['slicers.stream', office('ms-excel\\.(?:slicer|timeline)'), folder('(?:slicers|timelines)', '(?:slicer|timeline)')],
  ['comments.stream', office('spreadsheetml\\.comments'), /(?:^|\/)comments?\d*\.xml$/],
  ['sheets.stream', office('(?:chartsheet|dialogsheet|macrosheet)'), /(?:^|\/)(?:chart|dialog|macro)sheets\/[^/]*\.xml$/],
  ['externalLinks.stream', office('spreadsheetml\\.externalLink'), folder('externallinks', 'externallink')],
  ['sharedWorkbook.stream', office('spreadsheetml\\.revisionHeaders'), folder('revisions', 'revisionheaders')],
  ['macros.stream', office('ms-office\\.vbaProject'), /(?:^|\/)vbaproject\.bin$/],
  ['controls.stream', office('controlproperties|ms-office\\.activeX\\+xml'), folder('(?:ctrlprops|activex)', '(?:ctrlprop|activex)')],
  ['diagrams.stream', office('drawingml\\.diagramData'), folder('diagrams', 'data')],
  ['signatures.stream', office('digital-signature-xmlsignature'), /^_xmlsignatures\/[^/]*\.xml$/],
];
// Most of these have a type for all the files with their extension, if they have one
const FILES = [
  ['controls.stream', /(?:^|\/)embeddings\/[^/]+$/],
  // not the small picture of the first page, or those of the ribbon
  ['images.stream', /^(?!customui\/)(?:.*\/)?(?!thumbnail)[^/]+\.(?:png|jpe?g|jfif|gif|bmp|emf|wmf|emz|wmz|tiff?|svg|webp|ico|pict?)$/],
];
const DRAWING = [office('officedocument\\.drawing'), folder('drawings', 'drawing')];
// what a drawing is there for. If there is none of them, it has shapes
const DRAWN = ['charts.stream', 'images.stream', 'controls.stream', 'slicers.stream', 'diagrams.stream'];

// `names` are those of all the parts, and `types` are [Content_Types].xml, both as `keyOf` gives them. Gives
// the keys, and how many of them there are: [[key, count]]
const leftOut = (names, types = new Map()) => {
  const counts = new Map();
  const add = key => counts.set(key, (counts.get(key) || 0) + 1);
  let drawings = 0;
  for (const name of names) {
    const type = types.get(name);
    const is = (byType, byName) => (type ? byType.test(type) : byName.test(name));
    const [key] = KINDS.find(kind => is(kind[1], kind[2])) || FILES.find(([, byName]) => byName.test(name)) || [];
    if (key) add(key);
    else if (is(...DRAWING)) drawings++;
  }
  if (drawings && !DRAWN.some(key => counts.has(key))) counts.set('shapes.stream', drawings);
  // in the same order for each order of the parts
  return [...counts].sort(([a], [b]) => (a < b ? -1 : 1));
};

module.exports = {leftOut};
