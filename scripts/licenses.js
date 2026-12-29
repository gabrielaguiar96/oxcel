// Writes native/THIRD-PARTY-LICENSES.txt: the licenses of the Rust code that is in the binaries.
//   node scripts/licenses.js
const {execFileSync} = require('child_process');
const fs = require('fs');
const path = require('path');

const native = path.join(__dirname, '../native');
const {packages, resolve} = JSON.parse(
  execFileSync('cargo', ['metadata', '--format-version', '1', '--locked'], {cwd: native, maxBuffer: 1 << 28})
);
const byId = new Map(packages.map(one => [one.id, one]));
const nodes = new Map(resolve.nodes.map(node => [node.id, node]));

// what is linked into the library: no tools for the build or for the tests, and no macros
const linked = new Set();
const visit = id => {
  if (linked.has(id)) return;
  linked.add(id);
  nodes.get(id).deps.forEach(({pkg, dep_kinds: kinds}) => {
    const isMacro = byId.get(pkg).targets.some(({kind}) => kind.includes('proc-macro'));
    if (!isMacro && kinds.some(({kind}) => kind === null)) visit(pkg);
  });
};
visit(resolve.root);
linked.delete(resolve.root);

const MIT = `Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.`;

const NAPI = `MIT License

Copyright (c) 2020-present LongYinan
Copyright (c) 2018 GitHub

${MIT}`;

// Not a package: some files of native/src started as a copy of its code, and they say it. This is
// its LICENSE-MIT.md
const CALAMINE = `calamine 0.41.0, changed, in the reader of the .xls (native/src/xls*.rs)
License: MIT
https://github.com/tafia/calamine

--- LICENSE-MIT.md

The MIT License (MIT)

Copyright (c) 2016 Johann Tuffe

${MIT}`;

// In oxcel-rows for Linux, which needs no library of the system
const MUSL = `musl, the C library in oxcel-rows for Linux
License: MIT
https://musl.libc.org

--- COPYRIGHT

Copyright © 2005-2020 Rich Felker, et al.

${MIT}`;

const NAMES = /^(licen[cs]e|copying|notice|unlicense)/i;
const without = [];
const texts = [...linked]
  .map(id => byId.get(id))
  .sort((a, b) => (a.name < b.name ? -1 : 1))
  .map(({name, version, license, repository, manifest_path: manifest}) => {
    const dir = path.dirname(manifest);
    const files = [dir, path.join(dir, 'libdeflate')]
      .filter(folder => fs.existsSync(folder))
      .flatMap(folder => fs.readdirSync(folder).filter(file => NAMES.test(file)).map(file => path.join(folder, file)))
      .filter(file => fs.statSync(file).isFile());
    if (!files.length && !name.startsWith('napi')) without.push(`${name} ${version} (${license})`);
    // where there is a choice, this is MIT
    const isMit = file => /mit/i.test(path.basename(file));
    const chosen = /MIT OR|OR MIT/.test(license) && files.some(isMit) ? files.filter(isMit) : files;
    // these two have it only in the repository
    if (name.startsWith('napi')) return [`${name} ${version}`, `License: ${license}`, repository, '', NAPI].join('\n');
    const body = chosen.map(file => `--- ${path.relative(dir, file)}\n\n${fs.readFileSync(file, 'utf8').trim()}`);
    return [`${name} ${version}`, `License: ${license}`, repository || '', '', ...body].join('\n');
  });

const line = `\n\n${'='.repeat(80)}\n\n`;
const head = 'The Rust engine of oxcel has code of the projects below, and of the Rust\nstandard library (MIT OR Apache-2.0, https://github.com/rust-lang/rust).';
fs.writeFileSync(path.join(native, 'THIRD-PARTY-LICENSES.txt'), `${[head, CALAMINE, MUSL, ...texts].join(line)}\n`);
console.log(`${linked.size} packages`);
if (without.length) console.log(`without a license file: ${without.join(', ')}`);
