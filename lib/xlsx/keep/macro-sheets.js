// The cells of a sheet with macros of Excel 4.0. Its XML is kept as it is, but it says a text and a look by
// their places in lists of the workbook, and oxcel makes new lists. This remembers what was there, as
// {strings: {number: value}, styles: {number: model}}, and gives it its new number

// a tag that has one of these numbers, and the text after it
const TAGS = /<((?:[\w.-]+:)?(c|v|row|col))(\s[^<>]*)?>([^<]*)/g;
const IS_SHARED = /\st\s*=\s*["']s["']/;
const STYLE = /(\ss\s*=\s*["'])(\d{1,9})(?=["'])/;
const STYLES = {c: STYLE, row: STYLE, col: /(\sstyle\s*=\s*["'])(\d{1,9})(?=["'])/};
const NUMBER = /^\s*(\d{1,9})\s*$/;

// `string` and `style` give a number for the one that is there
const change = (xml, {string, style}) => {
  let isShared = false;
  return xml.replace(TAGS, (all, name, local, attributes = '', text) => {
    if (local === 'v') {
      const [, number] = (isShared && NUMBER.exec(text)) || [];
      return number === undefined ? all : `<${name}${attributes}>${string(+number)}`;
    }
    if (local === 'c') isShared = IS_SHARED.test(attributes);
    return `<${name}${attributes.replace(STYLES[local], (_all, start, number) => start + style(+number))}>${text}`;
  });
};

// `getString(number)` and `getStyle(number)` are those of the file
const readMacroSheet = (xml, getString, getStyle) => {
  const strings = {};
  const styles = {};
  const keep = (list, get) => number => {
    if (!(number in list)) list[number] = get(number);
    return number;
  };
  change(xml, {string: keep(strings, getString), style: keep(styles, getStyle)});
  return {strings, styles};
};

// `addString(value)` and `addStyle(model)` give the new numbers
const writeMacroSheet = (xml, {strings, styles}, addString, addStyle) => {
  const renew = (list, add) => {
    const known = new Map();
    return number => {
      if (!known.has(number)) known.set(number, add(list[number]));
      return known.get(number);
    };
  };
  return change(xml, {string: renew(strings, addString), style: renew(styles, addStyle)});
};

module.exports = {readMacroSheet, writeMacroSheet};
