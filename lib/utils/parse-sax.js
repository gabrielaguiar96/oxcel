const {SaxParser} = require('./sax');
const {bufferToString} = require('./browser-buffer-decode');
const Namespaces = require('./namespaces');

// The pieces of a stream of an old kind, that `for await` does not know. It waits while somebody reads one
// (a PassThrough of `stream` is one of these too in the bundle for the browser, so it cannot help here)
const piecesOf = async function*(stream) {
  let pieces = [];
  let isEnd = false;
  let error;
  let wake = () => {};
  const stop = problem => {
    error = problem;
    isEnd = true;
    wake();
  };
  stream.on('data', piece => {
    pieces.push(piece);
    if (stream.pause) stream.pause();
    wake();
  });
  stream.on('end', () => stop());
  stream.on('error', stop);
  const wait = () =>
    new Promise(resolve => {
      wake = resolve;
      if (stream.resume) stream.resume();
    });
  while (pieces.length || !isEnd) {
    const list = pieces;
    pieces = [];
    yield* list;
    // eslint-disable-next-line no-await-in-loop
    if (!pieces.length && !isEnd) await wait();
  }
  if (error) throw error;
};

// A character may be cut between two pieces of bytes. Gives the text of a piece, or of what is left at the end
const decoder = () => {
  // eslint-disable-next-line node/no-unsupported-features/node-builtins
  const utf8 = typeof TextDecoder === 'undefined' ? undefined : new TextDecoder('utf-8');
  return piece => {
    if (!utf8) return piece === undefined ? '' : bufferToString(piece);
    return typeof piece === 'string' ? utf8.decode() + piece : utf8.decode(piece, {stream: piece !== undefined});
  };
};

module.exports = async function*(iterable) {
  if (iterable.pipe && !iterable[Symbol.asyncIterator]) iterable = piecesOf(iterable);
  const parser = new SaxParser();
  let error;
  parser.on('error', err => {
    error = err;
  });
  let events = [];
  const names = new Namespaces();
  parser.on('opentag', value => events.push({eventType: 'opentag', value: names.node(value)}));
  // <![CDATA[a]]> is a text like any other
  ['text', 'cdata'].forEach(name => parser.on(name, value => events.push({eventType: 'text', value})));
  parser.on('closetag', value => events.push({eventType: 'closetag', value: names.node(value)}));
  const textOf = decoder();
  for await (const chunk of iterable) {
    const text = textOf(chunk);
    names.look(text);
    parser.write(text);
    // the parser calls the functions above at once, so all the events of the piece are here now
    if (error) throw error;
    // As a performance optimization, we gather all events instead of passing
    // them one by one, which would cause each event to go through the event queue
    yield events;
    events = [];
  }
  // nobody calls `close`: a text that ends too early is no error here
  const rest = textOf();
  if (rest) parser.write(rest);
  if (error) throw error;
};
