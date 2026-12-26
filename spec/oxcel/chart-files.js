// For the tests of charts: makes files and looks at the charts in them
const {ExcelJS} = require('./files');
const {parse, all, own, value, problemsOf} = require('./chart-rules');
const x = require('./package');

const RANGE = 'F2:M18';

// a file that is sound, and with charts that Excel takes
const checked = async buffer => {
  const file = await x.check(buffer);
  file.names.filter(name => /^xl\/charts\/chart\d+\.xml$/.test(name)).forEach(name => {
    expect(problemsOf(file.text(name)), name).to.deep.equal([]);
  });
  return file;
};
const save = async workbook => checked(await workbook.xlsx.writeBuffer());

const chartsOn = (file, sheet) => {
  const drawing = file.drawingOf(sheet);
  if (!drawing) return [];
  const rels = file.rels[drawing];
  return all(parse(file.text(drawing)), 'chart').map(({attributes}) => file.text(rels[attributes['r:id']].part));
};

const cacheOf = node => {
  const [cache] = ['numCache', 'strCache'].flatMap(name => all(node, name));
  if (!cache) return undefined;
  const isText = cache.name === 'strCache';
  const values = new Array(Number(value(cache, 'ptCount'))).fill(null);
  own(cache, 'pt').forEach(point => {
    const [{text}] = own(point, 'v');
    values[point.attributes.idx] = isText || text.startsWith('#') ? text : Number(text);
  });
  return values;
};
// [cells, their values], or a text
const dataOf = (series, name) => {
  const [node] = own(series, name);
  if (!node) return undefined;
  const [formula] = all(node, 'f');
  return formula ? [formula.text, cacheOf(node)] : all(node, 'v')[0].text;
};
const seriesOf = xml =>
  all(parse(xml), 'ser').map(series => ({
    name: dataOf(series, 'tx'),
    categories: dataOf(series, 'cat') || dataOf(series, 'xVal'),
    values: dataOf(series, 'val') || dataOf(series, 'yVal'),
  }));
const groupsOf = xml =>
  all(parse(xml), 'plotArea')[0]
    .children.filter(({name}) => /(Chart|Ax)$/.test(name))
    .map(({name}) => name);

const sample = (options, range = RANGE, rows) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.addRows(rows || [['Month', 'Sales', 'Costs'], ['Jan', 10, 7], ['Feb', 20, 8], ['Mar', 15, 9]]);
  if (options) sheet.addChart(options, range);
  return {workbook, sheet};
};
// the XML of the only chart
const xmlOf = async (options, range, rows) => chartsOn(await save(sample(options, range, rows).workbook), 'Data')[0];

module.exports = {RANGE, checked, save, chartsOn, dataOf, seriesOf, groupsOf, sample, xmlOf};
