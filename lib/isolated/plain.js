// What the server knows of the frames that come from the program of ./native.js. ./protocol.js has the same for the
// child in JavaScript, and says what is in a frame
const {KINDS, SHEET_TYPES, BLOCK, BLOCK_ROWS, MAX_VALUES, check, isSafe} = require('./kinds');

// The same for the program of ./native.js. Bun compiles each function that a server uses often, and keeps that:
// these are few, and none has a loop for all the cells. So a small file needs 3 MB less in the server
class PlainReader {
  constructor(request) {
    this.request = request;
    this.hasSheet = false;
    this.sheets = 0;
    this.last = 0;
    this.rows = 0;
    // of all sheets: the places for cells, and about how much there is. The real numbers are not above these
    this.places = 0;
    this.size = 0;
    this.counter = undefined;
  }

  read(kind, body) {
    if (kind === KINDS.PLAIN_ROWS) return this.toRows(body);
    if (kind === KINDS.SHEET) return this.toSheet(JSON.parse(body.toString()));
    if (kind === KINDS.END) return check(body.length === 4);
    // those that few files have
    check(kind === KINDS.ERROR || !this.hasSheet);
    if (!this.others) this.others = require('./protocol').reader({...this.request, mayRefuse: true});
    return this.others(kind, body);
  }

  toSheet(value) {
    check(Array.isArray(value) && value.length === 4 && value[3] === SHEET_TYPES[0]);
    const sheet = {id: value[0], name: value[1], state: value[2], type: value[3]};
    check(typeof sheet.id === 'number' && typeof sheet.name === 'string' && typeof sheet.state === 'string');
    check(!(++this.sheets > this.request.limits.maxSheets));
    this.size += 100 + sheet.name.length;
    this.hasSheet = true;
    this.last = 0;
    this.rows = 0;
    return sheet;
  }

  toRows(body) {
    const {maxResult, limits} = this.request;
    check(this.hasSheet && isSafe(body));
    const text = body.toString();
    // One is that of the frame, one that of each row, and two are the places. With no others, and no object, each
    // cell is a number, a text, true, false or null. Such a character in a text has another form
    check(!text.includes('{'));
    let lists = 0;
    for (let at = text.indexOf('['); at >= 0; at = text.indexOf('[', at + 1)) check(++lists <= BLOCK_ROWS + 3);
    const value = JSON.parse(text);
    check(Array.isArray(value) && value.length >= 5 && value.length === 2 * lists - 3);
    const end = value.length - 2;
    const rows = [];
    let places = 0;
    for (let i = 1; i < end; i += 2) {
      const number = value[i];
      const values = value[i + 1];
      check(Number.isSafeInteger(number) && number > this.last && Array.isArray(values) && values.length <= MAX_VALUES);
      check(!(values.length - 1 > limits.maxCols));
      this.last = number;
      places += values.length;
      rows.push({number, values});
    }
    this.rows += rows.length;
    const formulasWithoutResult = value[0];
    check(!(this.rows > limits.maxRows) && Number.isSafeInteger(formulasWithoutResult) && formulasWithoutResult >= 0 && formulasWithoutResult <= places);
    check(rows.length === 1 || places * 8 <= BLOCK);
    this.places += places;
    this.size += places * 8 + text.length;
    // near a limit it is time to count
    if (this.places > limits.maxCells || this.size > maxResult) this.count(rows);
    const dates = value[end];
    check(Array.isArray(dates) && Array.isArray(value[end + 1]) && dates.length % 2 === 0);
    for (let i = 0; i < dates.length; i += 2) {
      const {values} = rows[dates[i]];
      const time = values[dates[i + 1]];
      check(dates[i + 1] < values.length && (typeof time === 'number' || time === null));
      values[dates[i + 1]] = new Date(time === null ? NaN : time);
    }
    if (value[end + 1].length) this.putOthers(rows, value[end + 1]);
    return {rows, formulasWithoutResult};
  }

  putOthers(rows, places) {
    for (let i = 0; i < places.length; i += 2) {
      const {values} = rows[places[i]];
      const cell = values[places[i + 1]];
      check(places[i + 1] < values.length && (typeof cell === 'string' || cell === null));
      values[places[i + 1]] = cell === null ? NaN : {error: cell};
    }
  }

  // From the first time on it counts all rows. Those before were not over the limit, so together this lets less than
  // two times the limit go by. The program itself counts all: this is for one that a file has taken over
  count(rows) {
    const {sizeOf} = require('./values');
    if (!this.counter) this.counter = require('./protocol').counter(this.request, () => check(false));
    rows.forEach(({values}) => {
      let filled = 0;
      let bytes = values.length * 8;
      values.forEach(cell => {
        if (cell === null) return;
        filled++;
        bytes += sizeOf(cell);
      });
      this.counter.counted(values, filled, bytes);
    });
  }
}

module.exports = PlainReader;
