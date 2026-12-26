// Chooses the engine.
//  OXCEL_ENGINE=rust|js  use this one only: what it refuses is an error
//  OXCEL_ENGINE=legacy   the original ExcelJS code
//  not set               Rust if there is a binary for this system, else JavaScript. What the
//                        engine refuses goes to the original ExcelJS code.
//  OXCEL_BINARY=path     the binary of the Rust engine. If it does not load, that is an error
const {Refusal} = require('./types');

const choice = process.env.OXCEL_ENGINE;

// The Rust engine refuses to write only after a panic
const withBoth = (rust, js, name) => async (...args) => {
  try {
    return await rust[name](...args);
  } catch (error) {
    if (error instanceof Refusal) return js[name](...args);
    throw error;
  }
};

// why there is no Rust engine, in a line
const whyNot = error => {
  const name = require('./platform')();
  if (error.code === 'MODULE_NOT_FOUND' && error.message.includes(`oxcel-${name}`)) {
    return `The package oxcel-${name}, with the Rust engine for this system, is not there`;
  }
  return `The Rust engine for ${name} did not load: ${String(error.message).split('\n')[0]}`;
};

let reason = choice && `OXCEL_ENGINE is ${choice}`;

const choose = () => {
  if (process.browser) reason = 'A browser has only the original ExcelJS code';
  if (process.browser || choice === 'legacy') return null;
  // not before: they need parts of Node that a browser does not have
  const js = {name: 'js', read: require('./js-read').read, open: require('./js-stream'), ...require('./js-write')};
  if (choice === 'js') return js;
  const loadRust = require('./native');
  if (choice === 'rust') return loadRust();
  try {
    const rust = loadRust();
    return {...rust, write: withBoth(rust, js, 'write'), piece: withBoth(rust, js, 'piece')};
  } catch (error) {
    // the path is wrong: a slower engine in its place would hide that
    if (process.env.OXCEL_BINARY) throw error;
    // there is no binary for this system, or it does not work here
    reason = whyNot(error);
    return js;
  }
};

const engine = choose();
const {name} = engine || {name: 'legacy'};

module.exports = {
  engine,
  strict: !!choice,
  // `ExcelJS.engine`, for the user
  info: Object.freeze({name, ...(name !== 'rust' && {reason})}),
};
