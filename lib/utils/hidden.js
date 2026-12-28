// Something that the library knows about an object of the user, on the object itself. Nobody sees it: it is not in a copy
// of the object, in its keys or in its JSON. A WeakMap for all the objects does the same, but V8 keeps what is in it,
// also for objects that are gone, until its slow garbage collection comes
class Hidden {
  constructor(name) {
    this.key = Symbol(name);
  }

  get(object) {
    return object ? object[this.key] : undefined;
  }

  set(object, value) {
    if (Object.isExtensible(object)) {
      Object.defineProperty(object, this.key, {value, configurable: true, writable: true});
    }
  }
}

module.exports = Hidden;
