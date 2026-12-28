/* eslint-disable max-classes-per-file */
const makeLazy = require('../../utils/lazy');

const lazy = makeLazy({
  parseSax: () => require('../../utils/parse-sax'),
  FastSax: () => require('../../utils/fast-sax'),
  XmlStream: () => require('../../utils/xml-stream'),
});

// in a map of `lazyMap`: the xforms that are there already, by the names of their nodes
const MADE = Symbol('made');
const PARENT = Symbol('parent');

// For `toXml`: a style or a cell is a short text, and to make a stream for each takes time
let freeStream;

// how many events `parseSome` takes
const SOME = 64;

/* 'virtual' methods used as a form of documentation */
/* eslint-disable class-methods-use-this */

// Base class for Xforms
class BaseXform {
  // constructor(/* model, name */) {}

  // ============================================================
  // Virtual Interface
  prepare(/* model, options */) {
    // optional preparation (mutation) of model so it is ready for write
  }

  render(/* xmlStream, model */) {
    // convert model to xml
  }

  parseOpen(node) {
    // XML node opened
  }

  parseText(text) {
    // chunk of text encountered for current node
  }

  parseClose(name) {
    // XML node closed
  }

  reconcile(model, options) {
    // optional post-parse step (opposite to prepare)
  }

  // ============================================================
  reset() {
    // to make sure parses don't bleed to next iteration
    this.model = null;

    // if we have a map - reset them too
    if (this.map) {
      this._isReset = true;
      const map = this.map[MADE] || this.map;
      // Object.values makes a list each time, and a drawing has thousands of small elements
      // eslint-disable-next-line guard-for-in, no-restricted-syntax
      for (const name in map) {
        const xform = map[name];
        if (xform instanceof BaseXform) {
          xform.reset();
        } else if (xform.xform) {
          xform.xform.reset();
        }
      }
    }
  }

  mergeModel(obj) {
    // set obj's props to this.model
    this.model = Object.assign(this.model || {}, obj);
  }

  async parse(saxParser) {
    for await (const events of saxParser) {
      for (const {eventType, value} of events) {
        if (eventType === 'opentag') {
          this.parseOpen(value);
        } else if (eventType === 'text') {
          this.parseText(value);
        } else if (eventType === 'closetag') {
          if (!this.parseClose(value.name)) {
            return this.model;
          }
        }
      }
    }
    return this.model;
  }

  // An array with one string is a whole part of a file. If it has `indexes`, a Map, that gets the places of the
  // elements in the text. See ../keep/xml.js. `found` is what fast-sax.js gave for the text, if somebody asked
  async parseStream(stream, renew) {
    if (Array.isArray(stream) && stream.length === 1 && typeof stream[0] === 'string') {
      const [text] = stream;
      const {indexes, isLooked} = stream;
      // One of these texts has many small things. `renew` makes another xform if the fast parser cannot read this.
      // `isLooked`: somebody needs the attributes in the index too
      if (renew) {
        const fed = lazy.FastSax.feed(text, indexes && indexes.closed, this, isLooked ? indexes.own : undefined);
        if (!fed) return renew().parse(lazy.parseSax(stream));
        if (indexes) indexes.set(text, fed.index);
        return this.model;
      }
      // null if it cannot read this
      const found = stream.found === undefined ? lazy.FastSax.read(text, indexes && indexes.closed) : stream.found;
      if (found) {
        if (indexes) indexes.set(text, found.index);
        return this.parseFound(found);
      }
    }
    return this.parse(lazy.parseSax(stream));
  }

  // the same as `parse`, for what fast-sax.js gives
  parseFound({events, nodes}) {
    for (let i = 0; i < events.length; i += SOME) if (!this.parseSome(events, nodes, i)) break;
    return this.model;
  }

  // Some of the events. False if the xform has all that it wants. See readSome in ../../utils/fast-sax.js
  parseSome(events, nodes, from) {
    const to = Math.min(from + SOME, events.length);
    for (let i = from; i < to; i++) {
      const event = events[i];
      if (typeof event === 'string') this.parseText(event);
      else if (typeof event === 'object') this.parseOpen(event);
      else if (!this.parseClose(nodes[event].name)) return false;
    }
    return true;
  }

  get xml() {
    // convenience function to get the xml of this.model
    // useful for manager types that are built during the prepare phase
    return this.toXml(this.model);
  }

  toXml(model) {
    // `render` can call this too, and then the inner one gets a stream of its own
    const xmlStream = freeStream || new lazy.XmlStream();
    freeStream = undefined;
    this.render(xmlStream, model);
    const {xml} = xmlStream;
    xmlStream.clear();
    freeStream = xmlStream;
    return xml;
  }

  // ============================================================
  // Useful Utilities
  static toAttribute(value, dflt, always = false) {
    if (value === undefined) {
      if (always) {
        return dflt;
      }
    } else if (always || value !== dflt) {
      return value.toString();
    }
    return undefined;
  }

  static toStringAttribute(value, dflt, always = false) {
    return BaseXform.toAttribute(value, dflt, always);
  }

  static toStringValue(attr, dflt) {
    return attr === undefined ? dflt : attr;
  }

  static toBoolAttribute(value, dflt, always = false) {
    if (value === undefined) {
      if (always) {
        return dflt;
      }
    } else if (always || value !== dflt) {
      return value ? '1' : '0';
    }
    return undefined;
  }

  static toBoolValue(attr, dflt) {
    // XML has two names for each, and LibreOffice writes the long ones
    return attr === undefined ? dflt : attr === '1' || attr === 'true';
  }

  static toIntAttribute(value, dflt, always = false) {
    return BaseXform.toAttribute(value, dflt, always);
  }

  static toIntValue(attr, dflt) {
    return attr === undefined ? dflt : parseInt(attr, 10);
  }

  static toFloatAttribute(value, dflt, always = false) {
    return BaseXform.toAttribute(value, dflt, always);
  }

  static toFloatValue(attr, dflt) {
    return attr === undefined ? dflt : parseFloat(attr);
  }
}

// Gives a class for the `map` of an xform. The map has an xform when its node comes, or when there is something
// to write: most files have few of the nodes. `makers` is {name of the node: function of the parent}.
// One that is made after a `reset` of its parent gets it too
BaseXform.lazyMap = makers => {
  class LazyMap {
    constructor(parent) {
      // symbols, so that they are not among the nodes
      this[PARENT] = parent;
      this[MADE] = {};
    }
  }
  Object.keys(makers).forEach(name => {
    Object.defineProperty(LazyMap.prototype, name, {
      get() {
        const made = this[MADE];
        if (made[name]) return made[name];
        const parent = this[PARENT];
        const xform = makers[name](parent);
        if (parent._isReset) (xform.xform || xform).reset();
        made[name] = xform;
        return xform;
      },
      set(value) {
        this[MADE][name] = value;
      },
    });
  });
  return LazyMap;
};
// {name: xform}, only those that are there already
BaseXform.madeIn = map => map[MADE];
// what one of them has read
BaseXform.modelIn = (map, name) => (map[MADE][name] ? map[MADE][name].model : undefined);

module.exports = BaseXform;
