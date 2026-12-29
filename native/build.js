// Builds the Rust engine and the program for lib/isolated for this system: npm run build:native
const {execFileSync} = require('child_process');
const fs = require('fs');
const path = require('path');
const platform = require('../lib/engine/platform');

execFileSync('cargo', ['build', '--release'], {cwd: __dirname, stdio: 'inherit'});

const library = {darwin: 'liboxcel.dylib', win32: 'oxcel.dll'}[process.platform] || 'liboxcel.so';
const extension = process.platform === 'win32' ? '.exe' : '';
Object.entries({
  [`oxcel.${platform()}.node`]: library,
  [`oxcel-rows.${platform()}${extension}`]: `oxcel-rows${extension}`,
}).forEach(([name, built]) => {
  const target = path.join(__dirname, name);
  // a new file, not new content: the system may still have the old one in memory
  fs.copyFileSync(path.join(__dirname, 'target/release', built), `${target}.new`);
  fs.renameSync(`${target}.new`, target);
  console.log(target);
});
