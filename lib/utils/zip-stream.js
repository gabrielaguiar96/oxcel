const events = require('events');
const lazy = require('./lazy')({
  ZipBuilder: () => require('./zip-builder'),
  StreamBuf: () => require('./stream-buf'),
  BrowserBufferEncode: () => require('./browser-buffer-encode'),
});

// =============================================================================
// The ZipWriter class
// Packs streamed data into an output zip stream
class ZipWriter extends events.EventEmitter {
  constructor(options) {
    super();
    this.options = Object.assign(
      {
        type: 'nodebuffer',
        compression: 'DEFLATE',
      },
      options
    );
  }

  // the engines need no builder, and who asks for a buffer needs no stream
  get zip() {
    if (!this._zip) this._zip = new lazy.ZipBuilder();
    return this._zip;
  }

  get stream() {
    if (!this._stream) this._stream = new lazy.StreamBuf();
    return this._stream;
  }

  append(data, options) {
    if (options.hasOwnProperty('base64') && options.base64) {
      this.zip.file(options.name, data, {base64: true});
    } else {
      // https://www.npmjs.com/package/process
      if (process.browser && typeof data === 'string') {
        // use TextEncoder in browser
        data = lazy.BrowserBufferEncode.stringToBuffer(data);
      }
      this.zip.file(options.name, data, {isStored: options.isStored});
    }
  }

  // a Buffer with the whole file
  generate() {
    return this.zip.generate(this.options);
  }

  async finalize() {
    try {
      const content = await this.generate();
      this.stream.end(content);
      this.emit('finish');
    } catch (error) {
      this.emit('error', error);
    }
  }

  // ==========================================================================
  // Stream.Readable interface
  read(size) {
    return this.stream.read(size);
  }

  setEncoding(encoding) {
    return this.stream.setEncoding(encoding);
  }

  pause() {
    return this.stream.pause();
  }

  resume() {
    return this.stream.resume();
  }

  isPaused() {
    return this.stream.isPaused();
  }

  pipe(destination, options) {
    return this.stream.pipe(destination, options);
  }

  unpipe(destination) {
    return this.stream.unpipe(destination);
  }

  unshift(chunk) {
    return this.stream.unshift(chunk);
  }

  wrap(stream) {
    return this.stream.wrap(stream);
  }
}

// =============================================================================

module.exports = {
  ZipWriter,
};
