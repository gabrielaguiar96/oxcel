// The `stream` of Node for the files in dist/. browserify brings an old one, whose streams have no `for await`
const {EventEmitter} = require('events');
const streams = require('readable-stream');

class Stream extends EventEmitter {}

module.exports = Object.assign(Stream, streams, {Stream});
