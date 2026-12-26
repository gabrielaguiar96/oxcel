// The child of the tests on a machine that is so busy that the server ends before the child has loaded
// its code. It says when it is there, and goes on once the server is gone
const fs = require('fs');
const {isMainThread} = require('worker_threads');

const {ppid} = process;
const isThere = () => {
  if (process.platform !== 'win32') return process.ppid === ppid;
  try {
    return process.kill(ppid, 0);
  } catch (error) {
    return false;
  }
};

if (isMainThread) {
  fs.writeSync(2, 'here\n');
  for (let i = 0; i < 2000 && isThere(); i++) Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 5);
}

require('./isolated-child');
