// Chooses the engine.
//  OXCEL_ENGINE=rust|js  use this one only: what it refuses is an error
//  OXCEL_ENGINE=legacy   the original ExcelJS code
//  not set               Rust if there is a binary for this system, else JavaScript. What the
//                        engine refuses goes to the original ExcelJS code.
const {Refusal} = require('./types');

const js = {name: 'js', read: require('./js-read'), write: require('./js-write')};

const choice = process.env.OXCEL_ENGINE;

// The Rust engine refuses to write only after a panic
const writeWithBoth = rust => async (parts, level) => {
  try {
    return await rust.write(parts, level);
  } catch (error) {
    if (error instanceof Refusal) return js.write(parts, level);
    throw error;
  }
};

const choose = () => {
  if (process.browser || choice === 'legacy') return null;
  if (choice === 'js') return js;
  const rust = require('./native')();
  if (choice === 'rust') {
    if (!rust) throw new Error('There is no Rust engine for this system');
    return rust;
  }
  return rust ? {...rust, write: writeWithBoth(rust)} : js;
};

module.exports = {
  engine: choose(),
  strict: !!choice,
};
