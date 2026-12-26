const makeLazy = require('../../utils/lazy');

const lazy = makeLazy({
  parseSax: () => require('../../utils/parse-sax'),
  FastSax: () => require('../../utils/fast-sax'),
  XmlStream: () => require('../../utils/xml-stream'),
});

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
      Object.values(this.map).forEach(xform => {
        if (xform instanceof BaseXform) {
          xform.reset();
        } else if (xform.xform) {
          xform.xform.reset();
        }
      });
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
  async parseStream(stream) {
    if (Array.isArray(stream) && stream.length === 1 && typeof stream[0] === 'string') {
      const [text] = stream;
      const {indexes} = stream;
      const found = stream.found || lazy.FastSax.read(text, indexes && indexes.closed);
      if (found) {
        if (indexes) indexes.set(text, found.index);
        return this.parseFound(found);
      }
    }
    return this.parse(lazy.parseSax(stream));
  }

  // the same as `parse`, for what fast-sax.js gives
  parseFound({events, nodes}) {
    for (const event of events) {
      if (typeof event === 'string') this.parseText(event);
      else if (typeof event === 'object') this.parseOpen(event);
      else if (!this.parseClose(nodes[event].name)) break;
    }
    return this.model;
  }

  get xml() {
    // convenience function to get the xml of this.model
    // useful for manager types that are built during the prepare phase
    return this.toXml(this.model);
  }

  toXml(model) {
    const xmlStream = new lazy.XmlStream();
    this.render(xmlStream, model);
    return xmlStream.xml;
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

const PARENT = Symbol('parent');

// Gives a class for the `map` of an xform. The map has an xform when its node comes, or when there is something
// to write: most files have few of the nodes. `makers` is {name of the node: function of the parent}.
// One that is made after a `reset` of its parent gets it too
BaseXform.lazyMap = makers => {
  class LazyMap {
    constructor(parent) {
      // a symbol, so that it is not one of the nodes
      this[PARENT] = parent;
    }
  }
  Object.keys(makers).forEach(name => {
    const set = (map, value) => {
      Object.defineProperty(map, name, {value, configurable: true, enumerable: true, writable: true});
      return value;
    };
    Object.defineProperty(LazyMap.prototype, name, {
      get() {
        const parent = this[PARENT];
        const xform = makers[name](parent);
        if (parent._isReset) (xform.xform || xform).reset();
        return set(this, xform);
      },
      set(value) {
        set(this, value);
      },
    });
  });
  return LazyMap;
};

module.exports = BaseXform;
