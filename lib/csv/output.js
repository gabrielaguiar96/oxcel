const Formatter = require('./formatter');

// These are the others that Node can write. All else is UTF-8
const OTHER_ENCODINGS = /^(latin1|binary|ascii|ucs-?2|utf-?16le)$/i;

const encoderOf = encoding => {
  if (!OTHER_ENCODINGS.test(encoding)) return text => Buffer.from(text);
  // half of a letter is the same sign in all of them
  return text => Buffer.from(Buffer.from(text).toString(), encoding);
};

// letters that go to the stream together
const PIECE = 64 * 1024;

// The text of the rows, in pieces. It is made while the rows come, so what somebody changes in the worksheet
// after the call is not in it, and the stream gets each piece when it has a place for it
class Output {
  constructor({formatterOptions, encoding}) {
    this.formatter = new Formatter(formatterOptions);
    this.encode = encoderOf(encoding);
    this.text = '';
    // of bytes, or of rows if a `transform` answers later
    this.queue = [];
    this.at = 0;
    this.isEnded = false;

    this.callback = null;
    this.error = null;
    this.isRunning = false;
    this.isWaiting = false;
  }

  add(row) {
    if (this.formatter.isLater) {
      this.queue.push(row);
      return;
    }
    this.text += this.formatter.write(row);
    if (this.text.length >= PIECE) this.cut();
  }

  end() {
    if (this.formatter.isLater) return;
    this.text += this.formatter.end();
    if (this.text) this.cut();
  }

  cut() {
    this.queue.push(this.encode(this.text));
    this.text = '';
  }

  // the next one of the queue, that lets go of it
  take() {
    const item = this.queue[this.at];
    this.queue[this.at++] = undefined;
    return item;
  }

  // `callback(error, bytes)`, with null after the last ones
  next(callback) {
    if (!this.formatter.isLater) {
      callback(null, this.take() || null);
      return;
    }
    this.callback = callback;
    this.run();
  }

  // Asks the `transform` for one row after the other. It may answer at once or later
  run() {
    this.isRunning = true;
    while (!this.error && this.text.length < PIECE) {
      const row = this.take();
      if (!row) break;
      this.isWaiting = true;
      try {
        this.formatter.writeLater(row, this.answer());
      } catch (error) {
        this.error = this.error || error;
      }
      if (this.isWaiting && !this.error) {
        this.isRunning = false;
        return;
      }
    }
    this.isRunning = false;
    this.give();
  }

  answer() {
    let isDone = false;
    return (error, text) => {
      if (this.error) return;
      if (isDone) error = new Error('Callback called multiple times');
      isDone = true;
      this.isWaiting = false;
      if (error) this.error = error;
      else this.text += text;
      if (!this.isRunning && this.callback) this.run();
    };
  }

  give() {
    const {callback} = this;
    this.callback = null;
    if (!this.error && this.text.length < PIECE && !this.isEnded) {
      this.isEnded = true;
      try {
        this.text += this.formatter.end();
      } catch (error) {
        this.error = error;
      }
    }
    const {text} = this;
    this.text = '';
    if (this.error) callback(this.error);
    else callback(null, text ? this.encode(text) : null);
  }
}

module.exports = Output;
