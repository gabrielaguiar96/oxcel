// Chooses the engine.
//  OXCEL_ENGINE=rust|js  use this one only: what it refuses is an error
//  OXCEL_ENGINE=legacy   the original ExcelJS code
//  not set               Rust if there is a binary for this system, else JavaScript. What the
//                        engine refuses goes to the original ExcelJS code.
const js = {name: 'js', read: require('./js-read'), write: require('./js-write')};

const choice = process.env.OXCEL_ENGINE;

const choose = () => {
  if (process.browser || choice === 'legacy') return null;
  if (choice === 'js') return js;
  return js;
};

module.exports = {
  engine: choose(),
  strict: !!choice,
};
