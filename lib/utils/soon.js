// Calls a function after all that waits already, so that a long work does not hold a server or a page.
// A browser has no setImmediate, and those that a bundler brings may wait 4 ms each time
module.exports = process.browser ? (work, ...args) => process.nextTick(work, ...args) : setImmediate;
