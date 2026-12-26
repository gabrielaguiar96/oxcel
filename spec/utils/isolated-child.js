/* eslint-disable no-process-exit */
// The child of lib/isolated for the tests: a file that starts with `do:` makes it go wrong. All
// the rest is the real one. OXCEL_CHILD says that it is here
const fs = require('fs');
const {isMainThread} = require('worker_threads');

const ACTIONS = {
  loop() {
    for (;;);
  },
  abort() {
    process.abort();
  },
  exit() {
    process.exit(3);
  },
  // as fast as it can
  memory() {
    const all = [];
    for (;;) all.push(Buffer.alloc(8 * 1024 * 1024, 1));
  },
  objects() {
    const all = [];
    for (;;) all.push({text: `${all.length}`});
  },
  noise() {
    for (let i = 0; i < 300; i++) {
      try {
        fs.writeSync(2, 'x'.repeat(10000));
      } catch (error) {
        if (error.code !== 'EAGAIN') throw error;
      }
    }
    process.exit(3);
  },
  // a frame that says that it has 4 GB
  frame() {
    fs.writeSync(3, Buffer.from([0xff, 0xff, 0xff, 0xff, 3, 1, 2, 3]));
    for (;;);
  },
  half() {
    fs.writeSync(3, Buffer.from([100, 0, 0, 0, 3, 1, 2, 3]));
    process.exit(0);
  },
  // Any frames, right or wrong: [[kind, text, how often, text before, text after]...]. It does not
  // end after them, so only the server can say that something is wrong
  send(workbook, text) {
    JSON.parse(text).forEach(([kind, middle, times = 1, before = '', after = '']) => {
      const body = Buffer.concat([Buffer.from(before), Buffer.alloc(middle.length * times, middle), Buffer.from(after)]);
      const head = Buffer.alloc(5);
      head.writeUInt32LE(body.length, 0);
      head[4] = kind;
      [head, body].forEach(bytes => {
        for (let at = 0; at < bytes.length; ) {
          try {
            at += fs.writeSync(3, bytes, at);
          } catch (error) {
            if (error.code !== 'EAGAIN') throw error;
          }
        }
      });
    });
    for (;;);
  },
  // what the child knows, as a row
  look(workbook) {
    workbook.addWorksheet('look').addRow([JSON.stringify(process.env), JSON.stringify(process.argv), process.cwd(), process.pid]);
    return workbook;
  },
};

if (isMainThread) {
  // a list of the sheets does not call `load`
  const sheets = require('../../lib/isolated/sheets');
  const {sheetsOf} = sheets;
  sheets.sheetsOf = data => {
    const text = data.toString('latin1', 0, 1000);
    return text.startsWith('do:list') ? ACTIONS.send(undefined, text.slice(7)) : sheetsOf(data);
  };
  const XLSX = require('../../lib/xlsx/xlsx');
  const {load} = XLSX.prototype;
  XLSX.prototype.load = function(data, options) {
    const [, name] = /^do:(\w+)/.exec(data.toString('latin1', 0, 20)) || [];
    return name ? ACTIONS[name](this.workbook, data.toString('latin1', name.length + 3)) : load.call(this, data, options);
  };
}

require('../../lib/isolated/oxcel-child');
