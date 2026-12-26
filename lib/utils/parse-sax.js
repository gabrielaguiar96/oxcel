const {bufferToString} = require('./browser-buffer-decode');
const Namespaces = require('./namespaces');
const lazy = require('./lazy')({
  Saxes: () => require('saxes'),
  FastSax: () => require('./fast-sax'),
});

// An array with one string is a whole part of a file. If it has `indexes`, a Map, that gets the places of the
// elements in the text. See ../xlsx/keep/xml.js
module.exports = async function* (iterable) {
  if (Array.isArray(iterable) && iterable.length === 1 && typeof iterable[0] === 'string') {
    const [text] = iterable;
    const found = lazy.FastSax.read(text);
    if (found) {
      if (iterable.indexes) iterable.indexes.set(text, found.index);
      yield found.events;
      return;
    }
  }
  // TODO: Remove once node v8 is deprecated
  // Detect and upgrade old streams
  if (iterable.pipe && !iterable[Symbol.asyncIterator]) {
    iterable = iterable.pipe(new (require('readable-stream').PassThrough)());
  }
  const saxesParser = new lazy.Saxes.SaxesParser();
  let error;
  saxesParser.on('error', err => {
    error = err;
  });
  let events = [];
  const names = new Namespaces();
  saxesParser.on('opentag', value => events.push({eventType: 'opentag', value: names.node(value)}));
  saxesParser.on('text', value => events.push({eventType: 'text', value}));
  saxesParser.on('closetag', value => events.push({eventType: 'closetag', value: names.node(value)}));
  for await (const chunk of iterable) {
    saxesParser.write(bufferToString(chunk));
    // saxesParser.write and saxesParser.on() are synchronous,
    // so we can only reach the below line once all events have been emitted
    if (error) throw error;
    // As a performance optimization, we gather all events instead of passing
    // them one by one, which would cause each event to go through the event queue
    yield events;
    events = [];
  }
};
