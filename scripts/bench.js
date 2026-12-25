// How long it takes to write and to read a sheet, each measure in its own process:
//   node scripts/bench.js [rows] [laps] [exceljs,js,rust,hucre]
// `cpu` is the time of all the threads. `blocked` is the longest time that the server could not
// answer. `peak` is the memory of the whole process.
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {performance} = require('perf_hooks');

const COLS = 20;

const rowOf = i => {
  const row = [];
  for (let c = 0; c < COLS; c += 5) {
    row.push(i * (c + 1), `João Conceição nº ${i + c}`, i * 1.37 + c, 'Avaliação clínica', new Date(1.6e12 + (i + c) * 864e5));
  }
  return row;
};

/* eslint-disable import/no-dynamic-require */
const adapters = {
  exceljs: () => require('exceljs-original'),
  js: () => require('../lib/exceljs.nodejs'),
  rust: () => require('../lib/exceljs.nodejs'),
};

const viaExcelJS = ({Workbook}) => ({
  write(rows) {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Relatório');
    for (let i = 0; i < rows; i++) ws.addRow(rowOf(i));
    ws.getRow(1).font = {bold: true};
    return wb.xlsx.writeBuffer();
  },
  async read(bytes) {
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    let n = 0;
    wb.worksheets[0].eachRow(row => row.eachCell(cell => (n += cell.value ? 1 : 0)));
    return n;
  },
});

const viaHucre = ({readXlsx, writeXlsx}) => ({
  async write(rows) {
    const list = [];
    for (let i = 0; i < rows; i++) list.push(rowOf(i));
    return Buffer.from(await writeXlsx({sheets: [{name: 'Relatório', rows: list}]}));
  },
  async read(bytes) {
    const wb = await readXlsx(bytes);
    let n = 0;
    wb.sheets[0].rows.forEach(row => row.forEach(value => (n += value ? 1 : 0)));
    return n;
  },
});

// KB, but bytes in Node 18 on a Mac
const peak = () => {
  const {maxRSS} = process.resourceUsage();
  return Math.round(maxRSS / (maxRSS > 1e7 ? 1e6 : 1e3));
};

const middle = list => list.sort((a, b) => a - b)[list.length >> 1];

const measure = async (name, work, rows, laps, file) => {
  const api = name === 'hucre' ? viaHucre(require(process.env.HUCRE || 'hucre')) : viaExcelJS(adapters[name]());
  const bytes = work === 'read' ? fs.readFileSync(file) : null;
  const times = [];
  const cpus = [];
  let blocked = 0;
  let last = performance.now();
  const timer = setInterval(() => {
    blocked = Math.max(blocked, performance.now() - last);
    last = performance.now();
  }, 1);
  let result;
  for (let lap = 0; lap < laps; lap++) {
    await new Promise(resolve => setTimeout(resolve, 20));
    const cpu = process.cpuUsage();
    const start = performance.now();
    result = await (work === 'read' ? api.read(bytes) : api.write(rows));
    times.push(performance.now() - start);
    const used = process.cpuUsage(cpu);
    cpus.push((used.user + used.system) / 1000);
  }
  await new Promise(resolve => setTimeout(resolve, 5));
  clearInterval(timer);
  const [first] = times;
  const size = work === 'read' ? result : Math.round(result.length / 1024);
  return {name, work, first, ms: middle(times), cpu: middle(cpus), blocked, peak: peak(), size};
};

const main = async () => {
  const [rows = 20000, laps = 7, names = 'exceljs,js,rust'] = process.argv.slice(2);
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-bench-')), 'a.xlsx');
  // not here: the peak of this process would count for the next ones
  execFileSync(process.execPath, [__filename, '--make', rows, file].map(String));
  console.log(`${rows} rows x ${COLS}, ${laps} laps, ${process.version || ''}, ${os.availableParallelism ? os.availableParallelism() : os.cpus().length} CPUs`);
  console.log('             first     ms    cpu  blocked  peak MB   KB or cells');
  for (const work of ['write', 'read']) {
    for (const name of names.split(',')) {
      const env = {...process.env, OXCEL_ENGINE: name === 'exceljs' || name === 'hucre' ? '' : name};
      const args = [__filename, '--one', name, work, rows, laps, file].map(String);
      try {
        const m = JSON.parse(execFileSync(process.execPath, args, {env, encoding: 'utf8'}));
        const cells = [m.first, m.ms, m.cpu, m.blocked, m.peak, m.size].map((n, i) => String(Math.round(n)).padStart([7, 6, 6, 8, 8, 10][i]));
        console.log(`${work.padEnd(5)} ${name.padEnd(7)}${cells.join(' ')}`);
      } catch (error) {
        console.log(`${work.padEnd(5)} ${name.padEnd(7)} failed: ${error.signal || error.message.slice(0, 200)}`);
      }
    }
  }
};

if (process.argv[2] === '--one') {
  const [name, work, rows, laps, file] = process.argv.slice(3);
  measure(name, work, +rows, +laps, file).then(result => console.log(JSON.stringify(result)));
} else if (process.argv[2] === '--make') {
  const [rows, file] = process.argv.slice(3);
  viaExcelJS(adapters.exceljs())
    .write(+rows)
    .then(bytes => fs.writeFileSync(file, bytes));
} else {
  main();
}
