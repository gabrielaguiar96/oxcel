// The `process` of Node for the files in dist/. browserify brings one whose `nextTick` is a setTimeout, and a browser
// waits 4 ms before each of these if they follow each other. The streams use many for each piece of a file.
// This one does not wait, and the page can still scroll and take clicks between two of them
// of browserify, like the builtins of the gruntfile
const process = require('process/browser'); // eslint-disable-line node/no-extraneous-require,import/no-extraneous-dependencies

let queue = [];

const run = () => {
  const now = queue;
  queue = [];
  let i = 0;
  try {
    while (i < now.length) now[i++]();
  } finally {
    // after an error, the others still come
    if (i < now.length) {
      queue = [...now.slice(i), ...queue];
      wake(); // eslint-disable-line no-use-before-define
    }
  }
};

let wake;
if (global.setImmediate) {
  // these files in Node, where an open MessageChannel would not let the program end
  wake = () => global.setImmediate(run);
} else if (global.MessageChannel) {
  const {port1, port2} = new global.MessageChannel();
  port1.onmessage = run;
  wake = () => port2.postMessage(0);
}

if (wake) {
  process.nextTick = (work, ...args) => {
    queue.push(() => work(...args));
    if (queue.length === 1) wake();
  };
}

module.exports = process;
