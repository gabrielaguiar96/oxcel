const _ = require('../utils/under-dash');

// null says as little as nothing
const fill = (value, defaults) => {
  Object.keys(defaults).forEach(key => {
    if (value[key] === null) value[key] = _.deepMerge({}, defaults)[key];
    else if (_.isObject(defaults[key]) && _.isObject(value[key])) fill(value[key], defaults[key]);
  });
  return value;
};

const REST = ['size', 'author', 'margins', 'protection', 'editAs', 'visible'];

class Note {
  constructor(note) {
    this.note = note;
  }

  get model() {
    // most notes. The same as below with less work, and a sheet can have thousands
    if (typeof this.note === 'string' && !this._rest) {
      const {margins, protection, editAs} = Note.DEFAULT_CONFIGS.note;
      return {
        note: {
          margins: {insetmode: margins.insetmode, inset: margins.inset.slice()},
          protection: {locked: protection.locked, lockText: protection.lockText},
          editAs,
          texts: [{text: this.note}],
        },
        type: 'note',
      };
    }
    let value = null;
    switch (typeof this.note) {
      case 'string':
        value = {
          type: 'note',
          note: {
            texts: [
              {
                text: this.note,
              },
            ],
          },
        };
        break;
      default:
        value = {
          type: 'note',
          note: this.note,
        };
        break;
    }
    if (this._rest) Object.assign(value.note, this._rest);
    // Suitable for all cell comments
    return fill(_.deepMerge({}, Note.DEFAULT_CONFIGS, value), Note.DEFAULT_CONFIGS);
  }

  set model(value) {
    const {note} = value;
    const {texts} = note;
    if (texts.length === 1 && Object.keys(texts[0]).length === 1) {
      this.note = texts[0].text;
      // a string has no place for these, but the file has them
      REST.forEach(key => {
        if (note[key]) this._rest = {...this._rest, [key]: note[key]};
      });
    } else {
      this.note = note;
    }
  }

  static fromModel(model) {
    const note = new Note();
    note.model = model;
    return note;
  }
}

Note.DEFAULT_CONFIGS = {
  note: {
    margins: {
      insetmode: 'auto',
      inset: [0.13, 0.13, 0.25, 0.25],
    },
    protection: {
      locked: 'True',
      lockText: 'True',
    },
    editAs: 'absolute',
  },
};

module.exports = Note;
