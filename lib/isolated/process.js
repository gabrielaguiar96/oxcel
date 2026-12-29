// A process that sends frames, the same for Node and for Bun:
//   pid                 undefined if it did not start
//   ended               a promise of {code, signal, error}
//   words()             the end of what it wrote to its standard error
//   send(parts)         to its standard input. It may end before it has all of them
//   take(length)        so many bytes of its frames, or undefined if it ends first. It takes no more than it needs
//   kill(), close()
const MAX_WORDS = 4096;
const MAX_PIECES = 1000;

// The bytes that came and that nobody took
class Pieces {
  constructor() {
    this.pieces = [];
    this.length = 0;
  }

  push(piece) {
    this.pieces.push(piece);
    this.length += piece.length;
    // one byte at a time would need 100 times the memory
    if (this.pieces.length > MAX_PIECES) this.pieces = [Buffer.concat(this.pieces)];
  }

  take(length) {
    if (this.length < length) return undefined;
    const all = this.pieces.length === 1 ? this.pieces[0] : Buffer.concat(this.pieces);
    this.pieces = all.length > length ? [all.slice(length)] : [];
    this.length = all.length - length;
    return all.slice(0, length);
  }
}

// ---------------------------------------------------------------------------------------------
// With `child_process`. `at` is the number of the pipe with the frames

class NodeProcess {
  constructor(child, at) {
    this.child = child;
    this.pid = child.pid;
    this.ended = new Promise(resolve => {
      child.on('exit', (code, signal) => resolve({code, signal}));
      child.on('error', error => resolve({error}));
    });
    this.said = '';
    if (!child.pid) return;
    // how it ended says why
    child.stdin.on('error', () => {});
    child.stderr.on('error', () => {});
    child.stderr.on('data', text => {
      this.said = (this.said + text).slice(-MAX_WORDS);
    });
    this.pieces = new Pieces();
    this.wanted = 0;
    this.isOver = false;
    this.stream = child.stdio[at];
    this.stream.on('data', piece => {
      this.pieces.push(piece);
      this.look();
    });
    const end = () => {
      this.isOver = true;
      this.look();
    };
    this.stream.on('end', end).on('close', end).on('error', end);
    this.stream.pause();
  }

  look() {
    if (this.pieces.length < this.wanted && !this.isOver) return;
    this.stream.pause();
    if (this.resolve) this.resolve();
    this.resolve = undefined;
  }

  async take(length) {
    this.wanted = length;
    if (this.pieces.length < length && !this.isOver) {
      await new Promise(resolve => {
        this.resolve = resolve;
        this.stream.resume();
      });
    }
    return this.pieces.take(length);
  }

  words() {
    return this.said;
  }

  send(parts) {
    parts.forEach(part => this.child.stdin.write(part));
  }

  // One that did not start has no number, and for the system a signal to it would be one to all the processes
  // around this one, and to this one too
  kill() {
    if (this.pid) this.child.kill('SIGKILL');
  }

  close() {
    this.child.stdio.forEach(stream => stream && stream.destroy());
  }
}

// ---------------------------------------------------------------------------------------------
// With `Bun.spawn`, that needs 5 MB less in the server than the streams of Node that Bun has

// Before this version it takes all that a process writes, whether somebody reads it or not. Nobody tried it on Windows
const canSpawn = () => {
  const {bun} = process.versions;
  if (!bun || process.platform === 'win32') return false;
  const [major, minor] = bun.split('.').map(Number);
  return major > 1 || (major === 1 && minor >= 4);
};

class BunProcess {
  // it is an error if it does not start
  constructor(file, args, options) {
    const child = globalThis.Bun.spawn([file, ...args], {...options, stdin: 'pipe', stdout: 'pipe', stderr: 'pipe'});
    this.child = child;
    this.pid = child.pid;
    this.said = '';
    this.pieces = new Pieces();
    this.frames = child.stdout.getReader();
    const listening = this.listen(child.stderr.getReader());
    this.ended = child.exited.then(async () => {
      await listening;
      return {code: child.exitCode, signal: child.signalCode};
    });
  }

  async listen(errors) {
    const decoder = new TextDecoder();
    for (;;) {
      const text = await this.read(errors); // eslint-disable-line no-await-in-loop
      if (!text) return;
      this.said = (this.said + decoder.decode(text, {stream: true})).slice(-MAX_WORDS);
    }
  }

  // undefined at the end, and when the process ends before
  async read(from) {
    try {
      return (await from.read()).value;
    } catch (error) {
      return undefined;
    }
  }

  async take(length) {
    while (this.pieces.length < length) {
      const piece = await this.read(this.frames); // eslint-disable-line no-await-in-loop
      if (!piece) return undefined;
      this.pieces.push(Buffer.from(piece.buffer, piece.byteOffset, piece.length));
    }
    return this.pieces.take(length);
  }

  words() {
    return this.said;
  }

  send(parts) {
    const {stdin} = this.child;
    const ignore = () => {};
    try {
      // how it ended says why
      parts.forEach(part => Promise.resolve(stdin.write(part)).catch(ignore));
      Promise.resolve(stdin.flush()).catch(ignore);
    } catch (error) {
      // it ended already
    }
  }

  kill() {
    this.child.kill('SIGKILL');
  }

  close() {
    const ignore = () => {};
    try {
      this.frames.cancel().catch(ignore);
      Promise.resolve(this.child.stdin.end()).catch(ignore);
    } catch (error) {
      // closed already
    }
  }
}

module.exports = {NodeProcess, BunProcess, canSpawn};
