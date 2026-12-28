const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');

const Namespaces = verquire('utils/namespaces');
const {read, feed} = verquire('utils/fast-sax');
const colCache = verquire('utils/col-cache');

// [['open', name, attributes, isSelfClosing], ['text', text], ['close', name]], or an error
const bySaxes = text => {
  const parser = new SaxesParser();
  const names = new Namespaces();
  const events = [];
  let error;
  parser.on('error', problem => (error = error || problem));
  parser.on('opentag', node => {
    const {name, attributes, isSelfClosing} = names.node(node);
    events.push(['open', name, attributes, isSelfClosing]);
  });
  parser.on('text', value => events.push(['text', value]));
  parser.on('closetag', node => events.push(['close', names.node(node).name]));
  parser.write(text);
  const {length} = events;
  if (!error) parser.close();
  // what comes after the last element
  events.length = length;
  return error || events;
};

const byRead = text => {
  const found = read(text);
  return (
    found &&
    found.events.map(event => {
      if (typeof event === 'string') return ['text', event];
      if (typeof event === 'number') return ['close', found.nodes[event].name];
      return ['open', event.name, event.attributes, event.isSelfClosing];
    })
  );
};

const byFeed = text => {
  const events = [];
  const found = feed(text, undefined, {
    parseOpen: ({name, attributes, isSelfClosing}) => events.push(['open', name, attributes, isSelfClosing]),
    parseText: value => events.push(['text', value]),
    parseClose: name => events.push(['close', name]),
  });
  return found && events;
};

const isBreak = ([kind, value]) => kind === 'text' && !value.trim();

// true if the fast one reads the text. It may leave any text to saxes, but it must never read another thing
const check = text => {
  const found = byRead(text);
  const fed = byFeed(text);
  expect(!fed, text.slice(0, 200)).to.equal(!found);
  if (!found) return false;
  const usual = bySaxes(text);
  if (JSON.stringify(found) !== JSON.stringify(usual)) expect(found, text.slice(0, 200)).to.deep.equal(usual);
  // the break before the first element is of no use for an xform
  if (isBreak(found[0])) found.shift();
  if (JSON.stringify(fed) !== JSON.stringify(found)) expect(fed, text.slice(0, 200)).to.deep.equal(found);
  return true;
};

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

describe('the fast parser', () => {
  it('finds what saxes finds', () => {
    const long = 'x'.repeat(40);
    [
      '<a/>',
      '<a />',
      '<a></a >',
      `${HEAD}\n<a b="1" c='2'><b/>text<c d="&lt;&amp;&quot;"> </c>&gt;</a>\n`,
      `${HEAD}\r\n<a>\r\n<b c="1"/>\r</a>`,
      `\ufeff${HEAD}<a/>`,
      `<a b="${long}"/>`,
      `<a b="${long}&amp;"><c b="${long}&amp;"/><c b="${long}"/></a>`,
      `<a b='"'/>`,
      `<a b="'"/>`,
      '<a>\ue000\ufffd\ud7ffé</a>',
      `<x:a xmlns:x="${MAIN}"><x:b x:c="1"/><d/></x:a>`,
      `<a xmlns="${MAIN}" xmlns:r="r"><b r:id="rId1"/></a>`,
      '<a><constructor/><b toString2="1"/></a>',
      '<a b="1" bb="1" bbb="1"><b b="2" bb="2"/></a>',
    ].forEach(text => expect(check(text), text).to.equal(true));
  });

  it('leaves the rest to saxes', () => {
    [
      '',
      'a',
      '<a>',
      '<a></b>',
      '</a>',
      '<a/><b/>',
      '<a/>b',
      '<a b=1/>',
      '<a b/>',
      '<a b="1"c="2"/>',
      '<a b="1" b="2"/>',
      '<a b="<"/>',
      '<a b="1',
      '<a / >',
      '<a>&</a>',
      '<a>&lt</a>',
      '<a>&#10;</a>',
      '<a b="&#10;"/>',
      '<a b="&none;"/>',
      '<a>]]></a>',
      '<a><!-- b --></a>',
      '<a><![CDATA[b]]></a>',
      '<!DOCTYPE a><a/>',
      '<a><?b?></a>',
      '<a>\u0001</a>',
      '<a b="\u0001"/>',
      '<a b="\n"/>',
      '<a b="\t"/>',
      '<a>\ufffe</a>',
      '<a>\ud83d\ude00</a>',
      '<é/>',
      '<1/>',
      '<a constructor="1"/>',
      '<?xml version="1.1"?><a/>',
    ].forEach(text => expect(check(text), JSON.stringify(text)).to.equal(false));
  });

  // it has some of the names and of the values that it has seen, and the start tags of a long text
  it('does not take one name, value or tag for another one', () => {
    const items = [];
    for (let i = 0; i < 3000; i++) {
      const name = colCache.n2l((i % 700) + 1);
      items.push(`<${name} ${name}="${i % 3}" id="${i % 5 ? 'same' : i}" style="${'long '.repeat((i % 4) + 4)}"/>`);
      items.push(`<b${i % 2 ? ' c="1"' : ''}/>`, `<d e="${i % 7 === 0}">${i}</d>`);
    }
    expect(check(`<a>${items.join('')}</a>`)).to.equal(true);
  });

  it('knows where the elements are', () => {
    const text = `<a><b c="1">x</b><closed><d/><d/></closed><e><f/></e></a>`;
    const wanted = {
      starts: ['<a>', '<b c="1">', '<closed>', '<e>', '<f/>'],
      contents: [text.slice(3, -4), 'x', '<d/><d/>', '<f/>', ''],
      next: [5, 2, 3, 5, 5],
    };
    const closed = new Set(['closed']);
    const xform = {parseOpen() {}, parseText() {}, parseClose: () => true};
    [read(text, closed).index, feed(text, closed, xform).index].forEach(index => {
      const {starts, opens, closes, next} = index;
      expect(starts.map((start, k) => text.slice(start, opens[k]))).to.deep.equal(wanted.starts);
      expect(opens.map((open, k) => text.slice(open, closes[k]))).to.deep.equal(wanted.contents);
      expect(next).to.deep.equal(wanted.next);
      expect(index.names.filter(name => index.closed.has(name))).to.deep.equal(['closed']);
      expect(index.names).to.deep.equal(['a', 'b', 'closed', 'e', 'f']);
      expect(index.after(text.indexOf('<e>'))).to.equal(3);
    });
  });

  it('reads a text of any number of tags', () => {
    for (let n = 60; n < 70; n++) {
      const all = `<a>${'<b c="1"/>'.repeat(n)}</a>`;
      expect(check(all), `${n}`).to.equal(true);
      expect(check(`<a>${'<b>x</b>'.repeat(n)}</a>`), `${n}`).to.equal(true);
      ['</b>', '<b', '<b c=1/>', '<a>'].forEach(wrong => {
        expect(check(all.replace('</a>', `${wrong}</a>`)), `${n} ${wrong}`).to.equal(false);
      });
      expect(check(`${all}<a/>`), `${n}`).to.equal(false);
    }
  });

  it('reads a text to its end when an xform has all that it wants', () => {
    const names = [];
    const xform = {parseOpen: ({name}) => names.push(name), parseText() {}, parseClose: name => name !== 'b'};
    expect(feed('<a><b/><c/></a>', undefined, xform)).to.not.equal(null);
    expect(names).to.deep.equal(['a', 'b']);
    expect(feed('<a><b/><c></a>', undefined, xform)).to.equal(null);
  });

  describe('for the files of the tests, and for damaged ones', () => {
    const parts = [];
    before(async () => {
      const folders = ['../integration/data', './data'].map(folder => path.join(__dirname, folder));
      for (const folder of folders) {
        for (const name of fs.readdirSync(folder).filter(file => /\.xls[xm]$/.test(file))) {
          const file = path.join(folder, name);
          // eslint-disable-next-line no-await-in-loop
          const zip = fs.statSync(file).size < 300000 && (await JSZip.loadAsync(fs.readFileSync(file)).catch(() => null));
          for (const entry of zip ? Object.values(zip.files) : []) {
            // eslint-disable-next-line no-await-in-loop
            if (/\.(?:xml|rels|vml)$/.test(entry.name)) parts.push(await entry.async('string').catch(() => ''));
          }
        }
      }
    });

    it('it gives the same', () => {
      const short = parts.filter(({length}) => length < 200000);
      const count = short.filter(check).length;
      // almost all of them
      expect(count).to.be.above(short.length * 0.9);
    }).timeout(20000);

    it('it never reads what saxes does not', () => {
      const bits = ['<', '>', '/', '"', '&', '&amp;', '&#10;', '=', ' ', '\n', 'a', '<a>', '</a>', '<b/>', ']]>', '\u0001'];
      const short = parts.filter(({length}) => length && length < 1500);
      let seed = 11;
      const random = max => {
        // eslint-disable-next-line no-bitwise
        seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
        return Math.floor(seed / 256) % max;
      };
      let count = 0;
      for (let i = 0; i < 4000; i++) {
        const text = short[random(short.length)];
        const at = random(text.length + 1);
        const isCut = random(3) === 0;
        const change = isCut ? '' : bits[random(bits.length)];
        if (check(text.slice(0, at) + change + text.slice(at + (isCut ? 1 + random(4) : random(2))))) count++;
      }
      expect(count).to.be.above(200);
    }).timeout(20000);
  });
});
