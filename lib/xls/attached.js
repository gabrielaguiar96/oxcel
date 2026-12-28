// XML that a program put in the file for itself, as SharePoint does. Nobody sees it in a sheet. An
// .xlsx has the same two texts in `customXml`
const {scan} = require('../xlsx/preserve-read');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ABOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const GUID = /^\{[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i;
// for all of them together. SharePoint has some hundred thousand bytes
const MAX_BYTES = 32 * 1024 * 1024;

const textOf = bytes => {
  const start = bytes.toString('hex', 0, 2);
  if (start === 'fffe') return bytes.toString('utf16le', 2);
  if (start === 'feff') return bytes.length % 2 ? '' : Buffer.from(bytes).swap16().toString('utf16le', 2);
  return bytes.toString('utf8').replace(/^\uFEFF/, '');
};

// The first element, or undefined if the XML is broken
const rootOf = bytes => {
  let root;
  const isGood = scan(textOf(bytes), node => {
    root = root || node;
  });
  return isGood ? root : undefined;
};

const isAbout = bytes => {
  const {local, uri, attributes = {}} = rootOf(bytes) || {};
  const id = Object.values(attributes).find(one => one.local === 'itemID');
  return local === 'datastoreItem' && uri === ABOUT && Boolean(id) && GUID.test(id.value);
};

// {rels, lost}: those of the workbook, and how many are not whole. `list` has the text of each one
// and what is said about it
module.exports = list => {
  const rels = [];
  let lost = 0;
  let left = MAX_BYTES;
  for (let i = 0; i < list.length; i += 2) {
    const [data, about] = [list[i], list[i + 1]];
    left -= data.length + about.length;
    const isWhole = left >= 0 && isAbout(about);
    if (!isWhole) lost++;
    if (left >= 0 && rootOf(data)) {
      const number = rels.length + 1;
      const props = {
        name: `customXml/itemProps${number}.xml`,
        contentType: 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
        data: about,
        rels: [],
      };
      rels.push({
        Id: `rIdXml${number}`,
        Type: `${RELATIONSHIPS}/customXml`,
        part: {
          name: `customXml/item${number}.xml`,
          contentType: 'application/xml',
          data,
          rels: isWhole ? [{Id: 'rId1', Type: `${RELATIONSHIPS}/customXmlProps`, part: props}] : [],
        },
      });
    } else if (isWhole) lost++;
  }
  return {rels, lost};
};
