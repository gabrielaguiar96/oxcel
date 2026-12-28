// The parser of oxcel against saxes, which ExcelJS used: the same events, the same errors at the same places, and the
// same after an error. Both get the same pieces, because saxes says where a piece ends in some of its errors
const {EventEmitter} = require('events');
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');

const {SaxParser} = verquire('utils/sax');
const parseSax = verquire('utils/parse-sax');

const EVENTS = ['xmldecl', 'doctype', 'processinginstruction', 'comment', 'opentag', 'closetag', 'text', 'cdata'];

// what a node has for its user. `ns` of saxes is its own
const dataOf = value => {
  if (typeof value !== 'object') return value;
  const {ns, attributes, ...rest} = value;
  if (!attributes) return {...rest};
  return {...rest, attributes: Object.entries(attributes).map(([name, one]) => [name, typeof one === 'object' ? {...one} : one])};
};

// Everything that a parser says. With `isStrict` nobody listens to the errors, so the first one ends it
const logOf = (Parser, pieces, {xmlns = false, isStrict = false, events = EVENTS} = {}) => {
  const parser = new Parser({xmlns});
  const log = [];
  // at the end saxes counts the last piece twice
  let isEnd = false;
  events.forEach(name => parser.on(name, value => log.push([name, dataOf(value), isEnd || parser.position])));
  if (!isStrict) parser.on('error', ({message}) => log.push(['error', message]));
  try {
    pieces.forEach(piece => {
      parser.write(piece);
      log.push('piece');
    });
    isEnd = true;
    parser.close();
    // it can be used again
    parser.write('<again>1</again>').close();
  } catch (error) {
    log.push(['thrown', error.message]);
  }
  return log;
};

const MODES = [{}, {xmlns: true}, {isStrict: true}, {xmlns: true, isStrict: true}, {events: ['opentag', 'closetag']}];

const compare = (pieces, modes = MODES) => {
  modes.forEach(mode => {
    const wanted = logOf(SaxesParser, pieces, mode);
    const found = logOf(SaxParser, pieces, mode);
    if (JSON.stringify(found) !== JSON.stringify(wanted)) {
      expect(found, `${JSON.stringify(mode)} ${JSON.stringify(pieces).slice(0, 1000)}`).to.deep.equal(wanted);
      throw new Error('not the same');
    }
  });
};

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const GOOD = [
  '<a/>',
  '<a></a>',
  '\ufeff<a/>',
  '\ufeff<?xml version="1.0"?><a/>',
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a b="1" c=\'2\'>x<b/>y</a >\r\n',
  '<?xml version = \'1.0\'\n encoding="x-y.z_1"\tstandalone="no" ?><a/>',
  '<?xml version="1.7"?><a>\u0085</a>',
  ' \r\n\t<a\r\n b\n=\t"1"\r c="2"\n/>\n ',
  '<a>\r\n\r\r\n\n\r</a>',
  '<a b =\n "1"/>',
  '<a b="1\r\n2\r3\n4\t5 6"/>',
  '<a b="&#10;&#13;&#9;&#x41;&#x1F600;&lt;&gt;&amp;&quot;&apos;">&#10;&#13;&#9;&#x41;&#x1f600;&lt;&gt;&amp;&quot;&apos;</a>',
  '<a>one&amp;two&#33;<b/>&amp;</a>',
  '<a>\ud83d\ude00é\u4e2d\u{10ffff}<é中 ü="ñ"/></a>',
  '<a-.1_b d-.1="x"/>',
  '<a>x<!-- a - b\r\nc \ud83d\ude00 -->y<!----><!---->z</a><!-- after --> ',
  '<!-- before --><a/>',
  '<a><![CDATA[]]>x<![CDATA[a ] b ]] c > <d> &amp; \r\n]]]><![CDATA[]]]]]></a>',
  '<?a?><?b c?><?d  e ? f ??><a><?g\r\nh i?></a><?j k?>',
  '<!DOCTYPE a><a/>',
  '<!DOCTYPE a PUBLIC "-//x>[" \'y"\'><a/>',
  '<!DOCTYPE a [<!ENTITY b "c>]"><!-- "]> \' - --><?d "]> ? ?><!ELEMENT a (#PCDATA)><!-x>]\r\n ><a/>',
  '<a>]] > ]&gt; ]</a>',
  '<a>></a>',
  '<a><!--->x--></a>',
  '<a>]&#93;>]]<b/>>]\r]></a>',
  `<x:a xmlns:x="${MAIN}" xmlns="b"><x:b x:c="1" c="2"/><d xmlns=""><e/></d><x:f xmlns:x="g" x:h="1"/><x:i/></x:a>`,
  '<a xml:space="preserve" xmlns:xml="http://www.w3.org/XML/1998/namespace"><xml:b/></a>',
  '<a xmlns:b=" c "><b:d b:e=""/></a>',
  '<a constructor="1" __proto__="2" toString="3"><constructor/><__proto__/></a>',
  `<a>${'x'.repeat(200)}\n${'y'.repeat(200)}</a>`,
];

const BAD = [
  '',
  ' ',
  '\ufeff',
  '\r',
  '\r\n',
  'a',
  '&amp;',
  ' a<b/>',
  '<',
  '<a',
  '<a ',
  '<a b',
  '<a b ',
  '<a b=',
  '<a b="',
  '<a b="1',
  '<a b="1"',
  '<a/',
  '<a>',
  '<a>\n\n<b>\n<c/>\n  <d>',
  '<a></',
  '<a></a',
  '<a></a ',
  '<a>&',
  '<a>&amp',
  '<a>&#',
  '<a>x</a>y',
  '<a/>x&amp;y\nz',
  '<a/><b/>',
  '<a/><b></b>\n<c/>',
  '</a>',
  '</a><b/>',
  '<a></b></a>',
  '<a><b><c></a>x',
  '<a><b></c>x</b>\n</a>',
  '<\u{10400}é>\n<b/></\u{10400}é></c>',
  '<a></></a>',
  '<a></><b c="d"/></a>',
  '<a></ a></a>',
  '<a></a b></a>',
  '<a></a/>',
  '<>',
  '< a/>',
  '<a>< b/></a>',
  '<a>1 < 2 & 3 > 2; <b/></a>',
  '<1/>',
  '<a b=1/>',
  '<a b=1 c=2>x</a>',
  '<a b=\n1&amp;2<3]]>x</a>',
  '<a b/>',
  '<a b>x</a>',
  '<a b c="1" d e/>',
  '<a b $="1"/>',
  '<a $ b="1"/>',
  '<a b$c="1"/>',
  '<a$ b="1"/>',
  '<a b="1"c="2"/>',
  '<a b="1"$/>',
  '<a b="1" b="2" c="3" b="4"/>',
  '<a b="<"/>',
  '<a b="1<2&none;3&;4"/>',
  '<a / b="1"/>',
  '<a //>',
  '<a>&none;&;&1;&#;&#x;&#xg;&#X41;&#1a; &constructor;&a:b;&a b;&\n;&#0;&#x0;&#xD800;&#xFFFE;&#x110000;&#99999999999999999999;&#1;&#x7f;</a>',
  '<a>]]></a>',
  '<a>]]]></a>',
  '<a>\u0001\u001f\u007f\u0085\u2028\ufffe\uffff\u0000</a>',
  '<a b="\u0001\ufffe"/>',
  '<a\u0001/>',
  '<a><!-- a -- b --></a>',
  '<a><!-- a --->x</a>',
  '<a><!-x></a>',
  '<a><!foo bar baz></a>',
  '<!doctype a><a/>',
  '<a><!DOCTYPE a></a>',
  '<!DOCTYPE a><!DOCTYPE b><a/>',
  '<!DOCTYPE a',
  '<!DOCTYPE a [<!-- b -- c -->\n]><a/>',
  '<!DOCTYPE a [<!ENTITY b "c">]><a d="&b;">&b;</a>',
  '<![CDATA[a]]><b/>',
  '<a/><![CDATA[a]]><![CDATA[a]]>',
  '<a><![CDATA[b',
  '<a><![CDATA[b]',
  '<a><![CDATA[b]]',
  '<a><![cdata[b]]></a>',
  '<a><??><? ?><?1?><?b$c?><?xml?><?XML d?></a>',
  '<a><?b',
  '<a><?b c?',
  '<?a:b c?><a/>',
  '<?:a?><a/>',
  ' <?xml version="1.0"?><a/>',
  '<a/><?xml version="1.0"?>',
  '<!-- b --><?xml version="1.1"?><a>\u0085</a>',
  '<?xml?><a/>',
  '<?xml ?><a/>',
  '<?xml version?><a/>',
  '<?xml version ?><a/>',
  '<?xml version=?><a/>',
  '<?xml version="1.0?><a/>',
  '<?xml version="1.0"encoding="b"?><a/>',
  '<?xml version="1.0" version="1.0"?><a/>',
  '<?xml version="1.0" standalone="no" encoding="b"?><a/>',
  '<?xml version="1.0" standalone="maybe"?><a/>',
  '<?xml version="1.0" encoding="1"?><a/>',
  '<?xml version="2.0"?><a/>',
  '<?xml version=1.0 ?><a/>',
  '<?xml version x="1.0"?><a/>',
  '<?xml encoding="b"?><a/>',
  '<?xml a="b" cd="e"?><a/>',
  '<?xml = "1"?><a/>',
  '<?xml version="1.0" ? ><a/>',
  '<?xml version="1.0"?',
  '<a xmlns:b=""><b:c/></a>',
  '<?xml version="1.1"?><a xmlns:b="c"><d xmlns:b=""><b:c/></d></a>',
  '<b:a/>',
  '<a b:c="1"/>',
  '<a :b="1" c:="2" d:e:f="3"/>',
  '<:a/>',
  '<a:/>',
  '<xmlns:a/>',
  '<a xmlns:xmlns="b"/>',
  '<a xmlns:xml="b"/>',
  '<a xmlns:b="http://www.w3.org/2000/xmlns/"/>',
  '<a xmlns="http://www.w3.org/2000/xmlns/"/>',
  '<a xmlns:b="http://www.w3.org/XML/1998/namespace"/>',
  '<a xmlns="http://www.w3.org/XML/1998/namespace"/>',
  '<a xmlns:b="x" xmlns:c="x" b:d="1" c:d="2"/>',
  '<a>\ud800</a>',
  '<a>\ud800<b/></a>',
  '<a>\udc00</a>',
  '<a>\ud800\r\n</a>',
  '<a b="\ud800"/>x',
  '<a>\udbff\uffff</a>',
];

// the same with the line breaks and the characters of XML 1.1
const NEWER = '<?xml version="1.1"?>\u0085\r\u0085\u2028';
const all = () => [...GOOD, ...BAD, ...GOOD.concat(BAD).map(text => NEWER + text.replace(/\n/g, '\u0085'))];

const randomOf = seed => max => {
  seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
  return Math.floor(seed / 256) % max;
};

// pieces of any size, some of them empty
const cut = (text, random) => {
  const pieces = [];
  let at = 0;
  while (at < text.length) {
    const size = random(4) ? random(12) : random(text.length);
    pieces.push(text.slice(at, at + size));
    at += size;
  }
  return pieces;
};

describe('the parser of XML', () => {
  it('has no error for good XML, and one for the rest', () => {
    const errorsOf = (text, xmlns) => logOf(SaxParser, [text], {xmlns}).filter(([name]) => name === 'error');
    GOOD.forEach(text => expect(errorsOf(text, true), text).to.deep.equal([]));
    BAD.filter(text => !/^<a>\ud800/.test(text)).forEach(text => {
      expect(errorsOf(text, false).length + errorsOf(text, true).length, JSON.stringify(text)).to.be.above(0);
    });
  });

  it('says the same as saxes', () => {
    all().forEach(text => compare([text]));
  });

  it('says the same as saxes for each character alone', () => {
    all().forEach(text => compare(text.split('')));
  });

  it('says the same as saxes wherever the text is cut', () => {
    all().forEach(text => {
      for (let at = 0; at <= text.length; at++) compare([text.slice(0, at), text.slice(at)], [{}, {xmlns: true}]);
    });
  }).timeout(60000);

  it('has the same line and column after long texts', () => {
    const lines = ['x'.repeat(100), 'é'.repeat(70), '\ud83d\ude00'.repeat(50), '', 'y'];
    ['\n', '\r\n', '\r', '\u0085', '\u2028'].forEach(end => {
      const text = `<a>${lines.join(end)}${end}${lines.join(end)}`;
      ['<?xml version="1.0"?>', '<?xml version="1.1"?>'].forEach(head => {
        const wrong = `${head}${text}&b;${text}\u0001${text}</c>`;
        compare([wrong]);
        compare([wrong.slice(0, 300), wrong.slice(300, 600), wrong.slice(600)]);
      });
    });
  });

  it('gives an error for an entity that a DOCTYPE declares, and does not read it', () => {
    const lol = '<!DOCTYPE a [<!ENTITY b "bbbb"><!ENTITY c "&b;&b;"><!ENTITY d SYSTEM "file:///etc/passwd">]>';
    ['b', 'c', 'd'].forEach(name => {
      expect(() => new SaxParser().write(`${lol}<a>&${name};</a>`)).to.throw(/^1:\d+: undefined entity\.$/);
    });
  });

  // the time of a text must not grow with its square
  describe('for long texts that are wrong', () => {
    // most of the time would be for the stacks of the errors
    const {stackTraceLimit} = Error;
    before(() => (Error.stackTraceLimit = 0));
    after(() => (Error.stackTraceLimit = stackTraceLimit));

    const size = 40000;
    const wrong = [
      '<!'.padEnd(size, 'x'),
      `<a>${'&'.repeat(size)}`,
      `<a>${'&;'.repeat(size / 2)}`,
      `<a>${']'.repeat(size)}`,
      `<a>${'\u0001'.repeat(size)}`,
      `<a ${'$'.repeat(size)}`,
      `<a b="${'<'.repeat(size)}`,
      `<a>${'<b>'.repeat(size / 4)}</c>`,
      `<a xmlns:b="c">${'<d>'.repeat(size / 4)}${'<b:d/>'.repeat(size / 8)}`,
      `<!--${'-'.repeat(size)}`,
      `<!DOCTYPE${'"\''.repeat(size / 2)}`,
      `<?xml${' '.repeat(size)}`,
    ];
    wrong.push(`${'<a xmlns:b="c">'.repeat(size / 4)}${'<d:e/>'.repeat(size / 4)}`);
    wrong.push(`<?xml version="1.1"?><a>${'\u0085x'.repeat(size / 2)}`, `<a>${']>'.repeat(size / 2)}&;`, `<a ${'b="1" '.repeat(size / 6)}/>`);
    wrong.forEach(text => {
      it(`reads ${JSON.stringify(text.slice(0, 30))}... in one pass`, () => {
        [{}, {xmlns: true}].forEach(options => {
          [text.length, 1].forEach(length => {
            const parser = new SaxParser(options);
            let last;
            parser.on('error', error => (last = error));
            const from = process.cpuUsage().user;
            for (let at = 0; at < text.length; at += length) parser.write(text.slice(at, at + length));
            parser.close();
            expect((process.cpuUsage().user - from) / 1000).to.be.below(1000);
            expect(last).to.be.an('error');
          });
        });
      });
    });
  });

  it('says the same as saxes for random texts', () => {
    const random = randomOf(7);
    const bits = [
      ...['<', '>', '/', '"', "'", '&', ';', '=', ' ', '\n', '\r', '\t', '!', '?', '-', '[', ']', ':', '#', 'a', 'b', '1', '$'],
      ...['<a>', '</a>', '<b/>', '<a:b ', ' a="1"', " b:c='2'", '&amp;', '&#10;', '&#x0;', '&#xD800;', '&x;'],
      ...['<!--', '-->', '<![CDATA[', ']]>', '<?', '?>', '<!DOCTYPE a [', ' xmlns:b="c"', ' xmlns:b=""', ' xmlns="d"', '</a:b>', '<a:b xmlns:b="e">'],
      ...['<?xml version="1.0"?>', '<?xml version="1.1"?>', '\ufeff', '\u0085', '\u2028', '\u0001', '\ufffe', 'é', '\u4e2d'],
      ...['\ud83d\ude00', '\ud83d', '\ude00', 'text'],
    ];
    for (let i = 0; i < 12000; i++) {
      let text = random(3) ? ['<a>', '<?xml version="1.1"?><a>', '<a xmlns:b="c">'][random(3)] : '';
      for (let n = random(14); n >= 0; n--) text += bits[random(bits.length)];
      compare(random(2) ? [text] : cut(text, random));
    }
  }).timeout(120000);

  describe('for the files of the tests', () => {
    const parts = [];
    before(async () => {
      const folders = ['../integration/data', './data'].map(folder => path.join(__dirname, folder));
      for (const folder of folders) {
        for (const name of fs.readdirSync(folder).filter(file => /\.xls[xm]$/.test(file))) {
          const file = path.join(folder, name);
          const zip = fs.statSync(file).size < 300000 && (await JSZip.loadAsync(fs.readFileSync(file)).catch(() => null));
          for (const entry of zip ? Object.values(zip.files) : []) {
            if (/\.(?:xml|rels|vml)$/.test(entry.name)) parts.push(await entry.async('nodebuffer').catch(() => Buffer.from('')));
          }
        }
      }
    });

    it('says the same as saxes', () => {
      const random = randomOf(3);
      expect(parts.length).to.be.above(200);
      parts.filter(({length}) => length < 200000).forEach(part => {
        const text = part.toString();
        compare([text], [{}, {xmlns: true}]);
        compare(cut(text, max => (max > 12 ? random(5000) : 0)), [{}, {xmlns: true}]);
      });
    }).timeout(60000);

    it('says the same as saxes if they are damaged', () => {
      const random = randomOf(5);
      const bits = ['<', '>', '/', '"', '&', ';', '&#10;', '=', ' ', '\r', ':', '</a>', '<!--', ']]>', '<![CDATA[', '\u0001', '\ud83d'];
      const short = parts.map(part => part.toString()).filter(({length}) => length && length < 3000);
      for (let i = 0; i < 2000; i++) {
        let text = short[random(short.length)];
        for (let n = random(3); n >= 0; n--) {
          const at = random(text.length + 1);
          text = text.slice(0, at) + (random(3) ? bits[random(bits.length)] : '') + text.slice(at + random(4));
        }
        compare(random(2) ? [text] : cut(text, random));
      }
    }).timeout(120000);

    // in pieces of bytes, as they come from a file
    it('gives the same through parse-sax, wherever the bytes are cut', async () => {
      const random = randomOf(9);
      const foreign = parts.filter(part => part.length < 100000 && part.some(byte => byte > 127));
      expect(foreign.length).to.be.above(10);
      for (const part of foreign) {
        const pieces = [];
        for (let at = 0; at < part.length; ) {
          const size = 1 + random(7);
          pieces.push(part.subarray(at, at + size));
          at += size;
        }
        expect(await eventsOf(pieces)).to.deep.equal(await eventsOf([part.toString()]));
      }
    });
  });
});

const eventsOf = async pieces => {
  const events = [];
  for await (const list of parseSax(pieces)) list.forEach(({eventType, value}) => events.push([eventType, dataOf(value)]));
  return events;
};

describe('parse-sax', () => {
  const TEXT = '\ufeff<a b="é\ud83d\ude00">x<c/>中\r\n<![CDATA[<é]]]></a>';
  const EVENTS_OF_TEXT = [
    ['opentag', {name: 'a', isSelfClosing: false, attributes: [['b', 'é\ud83d\ude00']]}],
    ['text', 'x'],
    ['opentag', {name: 'c', isSelfClosing: true, attributes: []}],
    ['closetag', {name: 'c', isSelfClosing: true, attributes: []}],
    ['text', '中\n'],
    ['text', '<é]'],
    ['closetag', {name: 'a', isSelfClosing: false, attributes: [['b', 'é\ud83d\ude00']]}],
  ];
  const failure = pieces => eventsOf(pieces).then(() => undefined, ({message}) => message);

  it('reads bytes that are cut in a character, and texts between them', async () => {
    const bytes = Buffer.from(TEXT);
    expect(await eventsOf([TEXT])).to.deep.equal(EVENTS_OF_TEXT);
    for (let at = 0; at <= bytes.length; at++) {
      expect(await eventsOf([bytes.subarray(0, at), bytes.subarray(at)]), `${at}`).to.deep.equal(EVENTS_OF_TEXT);
      const isWhole = !bytes.subarray(0, at).toString().endsWith('\ufffd');
      if (at && isWhole) {
        expect(await eventsOf([bytes.subarray(0, at), bytes.subarray(at).toString()]), `${at}`).to.deep.equal(EVENTS_OF_TEXT);
      }
    }
  });

  it('gives the last error of a piece, and none for a text that ends too early', async () => {
    expect(await failure(['<a>&b;', '</a>'])).to.equal('1:6: undefined entity.');
    expect(await failure(['<a>&b;\n<c d=1></a>'])).to.equal('2:11: unexpected close tag.');
    expect(await failure(['<a><b>'])).to.equal(undefined);
    expect(await failure([])).to.equal(undefined);
    // half a character after the root
    expect(await failure([Buffer.concat([Buffer.from('<a/>'), Buffer.from([0xe4])])])).to.equal('1:5: text data outside of root node.');
  });

  // from before `for await`, or made by somebody else
  const oldStream = (pieces, error) => {
    const stream = new EventEmitter();
    const list = [...pieces];
    let isPaused = false;
    const send = () => {
      if (isPaused) return;
      if (list.length) stream.emit('data', list.shift());
      else {
        isPaused = true;
        stream.emit(error ? 'error' : 'end', error);
        return;
      }
      setImmediate(send);
    };
    return Object.assign(stream, {
      pipe() {},
      pause: () => (isPaused = true),
      resume: () => {
        isPaused = false;
        setImmediate(send);
      },
    });
  };

  it('reads a stream of an old kind', async () => {
    const bytes = Buffer.from(TEXT);
    const pieces = Array.from(bytes, (_, i) => bytes.subarray(i, i + 1));
    expect(await eventsOf(oldStream(pieces))).to.deep.equal(EVENTS_OF_TEXT);
    expect(await eventsOf(oldStream([TEXT]))).to.deep.equal(EVENTS_OF_TEXT);
    expect(await eventsOf(oldStream([]))).to.deep.equal([]);
    expect(await failure(oldStream(['<a>', '<b/>'], new Error('no more')))).to.equal('no more');
  });

  it('needs no saxes, and nothing in the library does', () => {
    const files = folder =>
      fs.readdirSync(folder, {withFileTypes: true}).reduce((list, entry) => {
        const file = path.join(folder, entry.name);
        return list.concat(entry.isDirectory() ? files(file) : file);
      }, []);
    const using = files(path.join(__dirname, '../../lib')).filter(file => /require\(['"]saxes/.test(fs.readFileSync(file, 'utf8')));
    expect(using).to.deep.equal([]);
  });
});
