// The name of the binary for this system: darwin-arm64, linux-x64-gnu, linux-x64-musl...
const fs = require('fs');

// Alpine and a few others have musl in place of the GNU C library. A binary for one does not load
// with the other
const isMusl = () => {
  try {
    return fs.readFileSync('/usr/bin/ldd', 'latin1').includes('musl');
  } catch (error) {
    // no ldd in a very small image
    return ['x86_64', 'aarch64'].some(arch => fs.existsSync(`/lib/ld-musl-${arch}.so.1`));
  }
};

module.exports = () => {
  const name = `${process.platform}-${process.arch}`;
  if (process.platform !== 'linux') return name;
  return `${name}-${isMusl() ? 'musl' : 'gnu'}`;
};
