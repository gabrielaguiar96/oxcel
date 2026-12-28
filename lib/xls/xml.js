const utils = require('../utils/utils');

// what a reader would make a space of
const SPACES = {'\n': '&#10;', '\r': '&#13;', '\t': '&#9;'};
const valueOf = value => utils.xmlEncode(String(value)).replace(/[\n\r\t]/g, space => SPACES[space]);

// An element as text. Attributes that are undefined are not there, nor are children that are nothing
const element = (tag, attributes, ...children) => {
  const list = Object.keys(attributes || {})
    .filter(name => attributes[name] !== undefined)
    .map(name => ` ${name}="${valueOf(attributes[name])}"`);
  const inside = children.flat(Infinity).filter(Boolean).join('');
  return inside ? `<${tag}${list.join('')}>${inside}</${tag}>` : `<${tag}${list.join('')}/>`;
};

module.exports = {element};
