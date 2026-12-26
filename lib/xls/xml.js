const utils = require('../utils/utils');

// An element as text. Attributes that are undefined are not there, nor are children that are nothing
const element = (tag, attributes, ...children) => {
  const list = Object.keys(attributes || {})
    .filter(name => attributes[name] !== undefined)
    .map(name => ` ${name}="${utils.xmlEncode(String(attributes[name])).replace(/\n/g, '&#10;')}"`);
  const inside = children.flat(Infinity).filter(Boolean).join('');
  return inside ? `<${tag}${list.join('')}>${inside}</${tag}>` : `<${tag}${list.join('')}/>`;
};

module.exports = {element};
