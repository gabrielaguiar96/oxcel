const {maxTotal} = require('../engine/limits');
const {EXIT_MEMORY, MEMORY_MARK} = require('./kinds');

class IsolatedReadError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'IsolatedReadError';
    this.code = code;
  }
}

const READER_CODES = ['OXCEL_MEMORY', 'OXCEL_LIMIT', 'OXCEL_PASSWORD', 'OXCEL_NO_SHEET'];
const LOOKS_LIKE_MEMORY = /out of memory|heap limit|allocation failed|memory allocation of|bad_alloc|cannot allocate|failed to allocate/i;

// what the reader said about the file
const errorOf = ({code, message, isPath, part}, memory) => {
  // The child has the lower one of two limits, and its reader knows only the name of the first
  if (code === 'OXCEL_MEMORY' && memory < maxTotal()) message = message.replace('OXCEL_MAX_UNPACKED_MB', 'memoryMB');
  // the file is not there, or this user may not read it
  if (isPath && /^E[A-Z0-9]+$/.test(code)) return new IsolatedReadError(code, message);
  if (READER_CODES.includes(code)) return new IsolatedReadError(code, message);
  // the part of the file that is damaged. Its name may have any words
  if (part !== undefined) return Object.assign(new IsolatedReadError('OXCEL_INVALID_FILE', message), {part});
  return new IsolatedReadError(LOOKS_LIKE_MEMORY.test(message) ? 'OXCEL_MEMORY' : 'OXCEL_INVALID_FILE', message);
};

// why a child ended before its last frame
const whyEnded = ({code, signal, error}, words) => {
  if (error) return new IsolatedReadError('OXCEL_NOT_STARTED', `The process did not start: ${error.message}`);
  const isMemory =
    code === EXIT_MEMORY ||
    words.includes(MEMORY_MARK) ||
    LOOKS_LIKE_MEMORY.test(words) ||
    // Linux does this when the machine or the container has no memory left
    signal === 'SIGKILL' ||
    // V8 and JavaScriptCore stop like this, without a word, when the system gives them no memory
    (!words && (signal === 'SIGTRAP' || signal === 'SIGILL'));
  if (isMemory) return new IsolatedReadError('OXCEL_MEMORY', 'The file needs more memory than the limit');
  const how = signal ? `with ${signal}` : `with exit code ${code}`;
  return new IsolatedReadError('OXCEL_CRASHED', `The process that read the file ended ${how}`);
};

const strange = () => new IsolatedReadError('OXCEL_CRASHED', 'The process that read the file sent something that nobody knows');

module.exports = {IsolatedReadError, errorOf, whyEnded, strange};
