// Draws docs/benchmark-light.svg and docs/benchmark-dark.svg, and writes the tables of the README:
//   node bench/chart.js
// from bench/results: a folder for each machine, with the results of Node, of Bun and of the browsers
const fs = require('fs');
const path = require('path');

const folder = path.join(__dirname, 'results');
const machines = fs
  .readdirSync(folder)
  .filter(name => !name.includes('.'))
  .map(name => ['node', 'bun', 'browser'].map(runtime => JSON.parse(fs.readFileSync(path.join(folder, name, `${runtime}.json`)))));
// the machine in the middle, by the gain in the formatted export with Node
const gain = ([{results: rows}]) => {
  const {exceljs, oxcel} = rows.find(row => row.case === 'export');
  return exceljs.warm / oxcel.warm;
};
machines.sort((x, y) => gain(x) - gain(y));
machines.forEach(machine => console.log(machine[0].system, gain(machine).toFixed(1)));
const [onNode, onBun, onBrowsers] = machines[machines.length >> 1];
const results = [...onNode.results, ...onBun.results];
const NAMES = {generate: 'Write plain values', export: 'Write a formatted export', read: 'Read every cell'};
const RUNTIMES = {node: 'Node', bun: 'Bun'};
const nameOf = ({runtime, version}) => `${RUNTIMES[runtime]} ${version.replace(/^v/, '').split('.').slice(0, runtime === 'bun' ? 2 : 1).join('.')}`;

const THEMES = {
  light: {surface: '#ffffff', ink: '#191919', soft: '#666666', grid: '#e7e7e7', axis: '#c2c2c2', oxcel: '#257de0', exceljs: '#f47230'},
  dark: {surface: '#191919', ink: '#efefef', soft: '#9c9c9c', grid: '#303030', axis: '#474747', oxcel: '#338ced', exceljs: '#e76624'},
};

const seconds = ms => `${(ms / 1000).toFixed(2)} s`;
const PANELS = [
  {title: 'Time', key: 'warm', step: 1000, tick: v => `${v / 1000} s`, label: seconds},
  {title: 'Peak memory', key: 'peak', step: 500, tick: v => `${v} MB`, label: v => `${v} MB`},
];

const LEFT = 190;
const WIDTH = 250;
const GAP = 70;
const TOP = 92;
const GROUP = 58;
const BAR = 16;

const draw = ({surface, ink, soft, grid, axis, ...colors}, rows) => {
  const height = TOP + rows.length * GROUP + 34;
  const out = [];
  const text = (x, y, content, more = '') => out.push(`<text x="${x}" y="${y}" ${more}>${content}</text>`);
  text(24, 30, `20,000 rows × 20 columns, ${nameOf(rows[0])}, one core`, `font-size="15" font-weight="600" fill="${ink}"`);
  [['exceljs', 'ExcelJS 4.4.0', 24], ['oxcel', 'oxcel', 138]].forEach(([lib, name, x]) => {
    out.push(`<rect x="${x}" y="44" width="10" height="10" rx="2" fill="${colors[lib]}"/>`);
    text(x + 16, 53, name, `fill="${soft}"`);
  });
  rows.forEach((row, i) => text(LEFT - 12, TOP + i * GROUP + 28, NAMES[row.case], `text-anchor="end" fill="${ink}"`));
  PANELS.forEach(({title, key, step, tick, label}, p) => {
    const left = LEFT + p * (WIDTH + GAP);
    const most = Math.max(...rows.map(row => row.exceljs[key]));
    const max = Math.ceil(most / step) * step;
    const x = value => (value / max) * WIDTH;
    const bottom = TOP + rows.length * GROUP;
    text(left, TOP - 10, title, `font-weight="600" fill="${ink}"`);
    for (let value = 0; value <= max; value += step * Math.ceil(max / step / 4)) {
      const at = left + x(value);
      out.push(`<line x1="${at}" y1="${TOP}" x2="${at}" y2="${bottom}" stroke="${value ? grid : axis}"/>`);
      text(at, bottom + 18, tick(value), `text-anchor="middle" fill="${soft}"`);
    }
    rows.forEach((row, i) =>
      ['exceljs', 'oxcel'].forEach((lib, k) => {
        const y = TOP + i * GROUP + 12 + k * (BAR + 2);
        const width = Math.max(x(row[lib][key]), 4);
        const end = left + width;
        out.push(
          `<path d="M${left} ${y}H${end - 4}a4 4 0 0 1 4 4V${y + BAR - 4}a4 4 0 0 1 -4 4H${left}Z" fill="${colors[lib]}"/>`
        );
        // a long bar has its number inside
        const isLong = width > WIDTH * 0.7;
        text(isLong ? end - 6 : end + 6, y + 12, label(row[lib][key]), isLong ? 'text-anchor="end" fill="#191919" font-weight="600"' : `fill="${ink}"`);
      })
    );
  });
  const width = LEFT + 2 * WIDTH + GAP + 40;
  const alt = rows
    .map(row => `${NAMES[row.case]}: ExcelJS ${seconds(row.exceljs.warm)}, oxcel ${seconds(row.oxcel.warm)}`)
    .join('. ');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${alt}" font-family="system-ui, -apple-system, 'Segoe UI', sans-serif" font-size="12"><rect width="100%" height="100%" rx="8" fill="${surface}"/>${out.join('')}</svg>\n`;
};

const docs = path.join(__dirname, '../docs');
const shown = results.filter(({runtime}) => runtime !== 'bun');
Object.entries(THEMES).forEach(([name, theme]) => fs.writeFileSync(path.join(docs, `benchmark-${name}.svg`), draw(theme, shown)));

const times = ({exceljs, oxcel}, key) =>
  `${seconds(exceljs[key])} → ${seconds(oxcel[key])} | **${(exceljs[key] / oxcel[key]).toFixed(exceljs[key] / oxcel[key] < 10 ? 1 : 0)}×**`;
const table = [
  '| | | ExcelJS → oxcel | Faster | First call in the process | Faster | Peak memory |',
  '| --- | --- | --- | --- | --- | --- | --- |',
  ...results.map(
    row => `| ${NAMES[row.case]} | ${nameOf(row)} | ${times(row, 'warm')} | ${times(row, 'first')} | ${row.exceljs.peak} → ${row.oxcel.peak} MB |`
  ),
].join('\n');
const LIBS = {
  exceljs: '[ExcelJS](https://github.com/exceljs/exceljs)',
  hucre: '[hucre](https://github.com/productdevbook/hucre)',
  documonster: '[documonster](https://github.com/documonster/documonster)',
  oxcel: 'oxcel',
};
const {versions} = onNode;
const others = [
  `| | ${onNode.results.map(row => `${NAMES[row.case]} | Peak memory`).join(' | ')} |`,
  `| ---${' | ---'.repeat(onNode.results.length * 2)} |`,
  ...Object.keys(LIBS).map(
    lib => `| ${LIBS[lib]}${lib === 'oxcel' ? '' : ` ${versions[lib]}`} | ${onNode.results.map(row => `${seconds(row[lib].warm)} | ${row[lib].peak} MB`).join(' | ')} |`
  ),
].join('\n');
// with the least time of each line in bold
const BROWSERS = {chromium: 'Chromium', firefox: 'Firefox', webkit: 'WebKit (Safari)'};
const browsers = [
  `| | | ${Object.keys(LIBS).map(lib => (lib === 'oxcel' ? 'oxcel' : `${LIBS[lib]} ${onBrowsers.versions[lib]}`)).join(' | ')} |`,
  `| ---${' | ---'.repeat(Object.keys(LIBS).length + 1)} |`,
  ...onBrowsers.results.map(row => {
    const least = Math.min(...Object.keys(LIBS).map(lib => row[lib].warm));
    const cells = Object.keys(LIBS).map(lib => (row[lib].warm === least ? `**${seconds(least)}**` : seconds(row[lib].warm)));
    return `| ${BROWSERS[row.browser]} ${row.version.split('.')[0]} | ${NAMES[row.case]} | ${cells.join(' | ')} |`;
  }),
].join('\n');

const readme = path.join(__dirname, '../README.md');
let text = fs.readFileSync(readme, 'utf8');
Object.entries({table, others, browsers}).forEach(([name, content]) => {
  const place = new RegExp(`(<!-- ${name} -->\\n)[^]*(<!-- /${name} -->)`);
  if (!place.test(text)) throw new Error(`the README has no place for ${name}`);
  text = text.replace(place, (_, start, end) => `${start}${content}\n${end}`);
});
fs.writeFileSync(readme, text);
