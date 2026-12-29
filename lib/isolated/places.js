// How long a read may take, and how many there are at the same time
const {IsolatedReadError} = require('./errors');

// a longer time does not fit in a timer, and would end at once
const MAX_TIMER = 2 ** 31 - 1;

// Calls `onFail` once, with an error: when the time is over, or on an abort. The clock stands still
// while the caller works with the rows
const limiter = (timeoutMs, signal, onFail) => {
  let left = timeoutMs;
  let timer;
  let since;
  const abort = () => onFail(signal.reason);
  if (signal) signal.addEventListener('abort', abort, {once: true});
  const limit = {
    go() {
      since = Date.now();
      timer = setTimeout(
        () => onFail(new IsolatedReadError('OXCEL_TIMEOUT', `The file was not read in ${timeoutMs} ms`)),
        Math.min(Math.max(0, left), MAX_TIMER)
      );
    },
    pause() {
      clearTimeout(timer);
      left -= Date.now() - since;
    },
    stop() {
      clearTimeout(timer);
      if (signal) signal.removeEventListener('abort', abort);
    },
  };
  limit.go();
  if (signal && signal.aborted) abort();
  return limit;
};

// How many children at the same time, and who waits for a place
const places = {running: 0, queue: []};
const {queue} = places;

const letIn = () => {
  while (queue.length && places.running < queue[0].max) {
    places.running++;
    queue.shift().resolve();
  }
};

const leave = () => {
  places.running--;
  if (queue.length) letIn();
};

// Who calls may look first if there is a place, and take it
const enter = async ({maxProcesses: max, timeoutMs}, signal) => {
  let limit;
  try {
    await new Promise((resolve, reject) => {
      const place = {max, resolve};
      queue.push(place);
      letIn();
      limit = limiter(timeoutMs, signal, error => {
        const at = queue.indexOf(place);
        // it is in already
        if (at < 0) return;
        queue.splice(at, 1);
        letIn();
        const isTime = error.code === 'OXCEL_TIMEOUT';
        const text = `There was no place for one more process in ${timeoutMs} ms. maxProcesses is ${max}`;
        reject(isTime ? new IsolatedReadError('OXCEL_BUSY', text) : error);
      });
    });
  } finally {
    limit.stop();
  }
};

module.exports = {MAX_TIMER, limiter, places, enter, leave};
