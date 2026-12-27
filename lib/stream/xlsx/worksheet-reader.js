/* eslint-disable max-classes-per-file, no-await-in-loop */
const {EventEmitter} = require('events');
const {TextDecoder} = require('util');
const {SaxesParser} = require('saxes');

const _ = require('../../utils/under-dash');
const colCache = require('../../utils/col-cache');
const Namespaces = require('../../utils/namespaces');
const {parseBoolean, relIdOf} = require('../../utils/utils');
const Dimensions = require('../../doc/range');

const Column = require('../../doc/column');
const {holder} = require('../../engine/limits');
const {Damage} = require('../../xlsx/damage');
const {CellParser, RowReader} = require('./row-reader');

// bytes of XML
const PART = 65536;

// The rows of lists of events, in the way of an async generator
class RowIterator {
  constructor(lists) {
    this.lists = lists;
    this.events = [];
    this.at = 0;
    // the last call that is not done, for who does not wait for a row before the next one
    this.busy = undefined;
  }

  [Symbol.asyncIterator]() {
    return this;
  }

  // the next row that is here, or undefined
  _take() {
    const {events} = this;
    while (this.at < events.length) {
      const {eventType, value} = events[this.at++];
      if (eventType === 'row') return value;
    }
    return undefined;
  }

  async _read() {
    let row = this._take();
    while (!row) {
      const {value, done} = await this.lists.next();
      if (done) return {value: undefined, done: true};
      this.events = value;
      this.at = 0;
      row = this._take();
    }
    return {value: row, done: false};
  }

  // one after the other, also after an error
  _queue(work) {
    const call = this.busy ? this.busy.then(work, work) : work();
    this.busy = call;
    const end = () => {
      if (this.busy === call) this.busy = undefined;
    };
    call.then(end, end);
    return call;
  }

  next() {
    if (!this.busy) {
      const row = this._take();
      if (row) return Promise.resolve({value: row, done: false});
    }
    return this._queue(() => this._read());
  }

  _stop() {
    this.events = [];
    this.at = 0;
    return this.lists.return();
  }

  return(value) {
    return this._queue(async () => {
      await this._stop();
      return {value: await value, done: true};
    });
  }

  throw(error) {
    return this._queue(async () => {
      await this._stop();
      throw error;
    });
  }
}

class WorksheetReader extends EventEmitter {
  // `part` is the name of the file in the zip
  constructor({workbook, id, part, iterator, options}) {
    super();

    this.workbook = workbook;
    this.id = id;
    this.part = part;
    this.iterator = iterator;
    this.options = options || {};

    // and a name
    this.name = `Sheet${this.id}`;

    // column definitions
    this._columns = null;
    this._keys = {};

    // keep a record of dimensions
    this._dimensions = new Dimensions();
  }

  // destroy - not a valid operation for a streaming writer
  // even though some streamers might be able to, it's a bad idea.
  destroy() {
    throw new Error('Invalid Operation: destroy');
  }

  // return the current dimensions of the writer
  get dimensions() {
    return this._dimensions;
  }

  // =========================================================================
  // Columns

  // get the current columns array.
  get columns() {
    return this._columns;
  }

  // get a single column by col number. If it doesn't exist, it and any gaps before it
  // are created.
  getColumn(c) {
    if (typeof c === 'string') {
      // if it matches a key'd column, return that
      const col = this._keys[c];
      if (col) {
        return col;
      }

      // otherise, assume letter
      c = colCache.l2n(c);
    }
    if (!this._columns) {
      this._columns = [];
    }
    if (c > this._columns.length) {
      let n = this._columns.length + 1;
      while (n <= c) {
        this._columns.push(new Column(this, n++));
      }
    }
    return this._columns[c - 1];
  }

  getColumnKey(key) {
    return this._keys[key];
  }

  setColumnKey(key, value) {
    this._keys[key] = value;
  }

  deleteColumnKey(key) {
    delete this._keys[key];
  }

  eachColumnKey(f) {
    _.each(this._keys, f);
  }

  async read() {
    try {
      for await (const events of this.parse()) {
        for (const {eventType, value} of events) {
          this.emit(eventType, value);
        }
      }
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }

  // Not a generator: that waits three times for each row, and most of the rows are here already
  [Symbol.asyncIterator]() {
    return new RowIterator(this.parse());
  }

  async *parse() {
    const damage = (this.workbook && this.workbook._damage) || new Damage();
    try {
      yield* this._parse(damage);
    } catch (error) {
      throw this.part ? damage.nameOf(this.part, error) : error;
    }
  }

  async *_parse(damage) {
    const {iterator, options} = this;
    let emitSheet = false;
    let emitHyperlinks = false;
    let hyperlinks = null;
    switch (options.worksheets) {
      case 'emit':
        emitSheet = true;
        break;
      case 'prep':
        break;
      default:
        break;
    }
    switch (options.hyperlinks) {
      case 'emit':
        emitHyperlinks = true;
        break;
      case 'cache':
        this.hyperlinks = hyperlinks = {};
        break;
      default:
        break;
    }
    if (!emitSheet && !emitHyperlinks && !hyperlinks) {
      return;
    }

    const rowReader = new RowReader(this, this.workbook, hyperlinks);

    // xml position
    let inCols = false;
    let inRows = false;
    let inHyperlinks = false;

    // parse state
    let cols = null;
    let row = null;
    const cellParser = new CellParser(this.options);
    let worksheetEvents = [];

    const open = node => {
      if (emitSheet) {
        switch (node.name) {
          case 'cols':
            inCols = true;
            cols = [];
            break;
          case 'sheetData':
            inRows = true;
            break;
          case 'col':
            if (inCols) {
              cols.push({
                min: parseInt(node.attributes.min, 10),
                max: parseInt(node.attributes.max, 10),
                width: parseFloat(node.attributes.width),
                hidden: parseBoolean(node.attributes.hidden),
                styleId: parseInt(node.attributes.style || '0', 10),
              });
            }
            break;
          case 'row':
            if (inRows) {
              const {r, ht, s, hidden} = node.attributes;
              row = rowReader.makeRow(r ? parseInt(r, 10) : undefined, ht, s, hidden);
            }
            break;
          case 'c':
            if (row) cellParser.open(node);
            break;
          default:
            cellParser.open(node);
            break;
        }
      }
      if (emitHyperlinks || hyperlinks) {
        if (node.name === 'hyperlinks') {
          inHyperlinks = true;
        } else if (node.name === 'hyperlink' && inHyperlinks) {
          const hyperlink = {
            ref: node.attributes.ref,
            rId: relIdOf(node),
          };
          if (emitHyperlinks) {
            worksheetEvents.push({eventType: 'hyperlink', value: hyperlink});
          } else {
            hyperlinks[hyperlink.ref] = hyperlink;
          }
        }
      }
    };

    const addRow = value => {
      this._dimensions.expandRow(value);
      worksheetEvents.push({eventType: 'row', value});
    };

    const close = node => {
      if (emitSheet) {
        switch (node.name) {
          case 'cols':
            inCols = false;
            this._columns = Column.fromModel(this, cols);
            break;
          case 'sheetData':
            inRows = false;
            break;
          case 'row':
            addRow(row);
            row = null;
            break;
          case 'c':
            if (row && cellParser.cell) rowReader.setCell(row, cellParser.take());
            break;
          default:
            cellParser.close(node);
            break;
        }
      }
      if (node.name === 'hyperlinks') inHyperlinks = false;
    };

    const sax = new SaxesParser();
    // in pairs: what to do and with what
    let events = [];
    let error;
    const text = value => cellParser.text(value);
    sax.on('error', saxError => {
      error = saxError;
    });
    const names = new Namespaces();
    let root;
    sax.on('opentag', node => {
      const named = names.node(node);
      if (!root) root = named.name;
      events.push(open, named);
    });
    sax.on('text', value => events.push(text, value));
    sax.on('cdata', value => events.push(text, value));
    sax.on('closetag', node => events.push(close, names.node(node)));
    const decoder = new TextDecoder();
    const hold = holder();
    // nothing of a part with an error counts
    const parseText = bytes => {
      const xml = typeof bytes === 'string' ? bytes : decoder.decode(bytes, {stream: true});
      names.look(xml);
      sax.write(xml);
      if (error) throw error;
      const list = events;
      events = [];
      const count = worksheetEvents.length;
      for (let i = 0; i < list.length; i += 2) list[i](list[i + 1]);
      hold(bytes.length, worksheetEvents.length > count || (list.length > 0 && !row));
    };
    // an error comes after the rows before it
    const take = () => {
      const list = worksheetEvents;
      worksheetEvents = [];
      return list;
    };

    for await (const block of iterator) {
      // XML, or a block of an engine
      const isXml = typeof block === 'string' || block instanceof Uint8Array;
      const {before, sheet, after} = isXml ? {after: block} : block;
      for (let at = 0; before && at < before.length; at += PART) parseText(before.slice(at, at + PART));
      if (sheet && emitSheet) rowReader.makeRows(sheet).forEach(addRow);
      if (worksheetEvents.length) yield take();
      // not all at once: the rows of a part need memory until somebody takes them
      for (let at = 0; after && at < after.length; at += PART) {
        parseText(after.slice(at, at + PART));
        if (worksheetEvents.length) yield take();
      }
    }
    if (!this.part) return;
    // the rows are all there is, so this is no error
    if (!root) {
      damage.add(this.part, 'is empty');
    } else if (root !== 'worksheet') {
      damage.add(this.part, 'has something else in it');
    } else {
      sax.close();
      if (error) damage.add(this.part, 'ends too early');
    }
  }
}

module.exports = WorksheetReader;
