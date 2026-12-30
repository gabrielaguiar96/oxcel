// Runs the test suites, some at a time: node scripts/test.js [js,rust,auto,legacy] [node,bun]
// The ExcelJS suites write to fixed paths, so each run has its own folder.
const {spawn} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');

const root = path.join(__dirname, '..');
const mocha = path.join(root, 'node_modules/mocha/bin/_mocha');
const [engines = 'js,rust,auto,legacy', runtimes = 'node,bun'] = process.argv.slice(2);

const SUITES = {
  unit: ['--require', './spec/config/setup-unit', 'spec/unit'],
  integration: ['spec/integration', 'spec/end-to-end'],
};
// the longest one, in parts of about the same number of files
const PARTS = 3;
const files = fs.readdirSync(path.join(root, 'spec/oxcel')).filter(name => name.endsWith('.spec.js'));
for (let part = 0; part < PARTS; part++) {
  SUITES[`oxcel ${part + 1}/${PARTS}`] = files.filter((_, i) => i % PARTS === part).map(name => `spec/oxcel/${name}`);
}

const folder = () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-suite-'));
  fs.mkdirSync(path.join(dir, 'spec/out'), {recursive: true});
  fs.readdirSync(path.join(root, 'spec'))
    .filter(name => name !== 'out')
    .forEach(name => fs.symlinkSync(path.join(root, 'spec', name), path.join(dir, 'spec', name)));
  return dir;
};

const run = ({engine, runtime, suite}) =>
  new Promise(resolve => {
    const args = [mocha, '--exit', '--timeout', '30000', '--reporter', 'dot', '--recursive', '--require', './spec/config/setup'];
    const child = spawn(runtime, [...args, ...SUITES[suite]], {
      cwd: folder(),
      env: {...process.env, OXCEL_ENGINE: engine === 'auto' ? '' : engine},
    });
    let output = '';
    child.stdout.on('data', data => (output += data));
    child.stderr.on('data', data => (output += data));
    child.on('close', code => {
      const [passing] = /\d+ passing/.exec(output) || [];
      // a promise that never settles ends the process early, with code 0
      if (!passing) code = code || 1;
      console.log(`${code ? 'FAIL' : 'ok  '} ${engine.padEnd(6)} ${runtime.padEnd(4)} ${suite.padEnd(11)} ${passing || 'did not finish'}`);
      if (code) console.log(output.slice(-6000));
      resolve(code);
    });
  });

(async () => {
  const jobs = [];
  for (const engine of engines.split(',')) {
    for (const runtime of runtimes.split(',')) {
      for (const suite of Object.keys(SUITES)) jobs.push({engine, runtime, suite});
    }
  }
  let failed = 0;
  const worker = async () => {
    while (jobs.length) failed += (await run(jobs.shift())) ? 1 : 0;
  };
  await Promise.all(Array.from({length: 3}, worker));
  process.exit(failed ? 1 : 0);
})();
