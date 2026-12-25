// Builds the Rust engine for this system: npm run build:native
const {execFileSync} = require('child_process');
const fs = require('fs');
const path = require('path');
const platform = require('../lib/engine/platform');

execFileSync('cargo', ['build', '--release'], {cwd: __dirname, stdio: 'inherit'});

const library = {darwin: 'liboxcel.dylib', win32: 'oxcel.dll'}[process.platform] || 'liboxcel.so';
const target = path.join(__dirname, `oxcel.${platform()}.node`);
// a new file, not new content: the system may still have the old one in memory
fs.copyFileSync(path.join(__dirname, 'target/release', library), `${target}.new`);
fs.renameSync(`${target}.new`, target);
console.log(target);
