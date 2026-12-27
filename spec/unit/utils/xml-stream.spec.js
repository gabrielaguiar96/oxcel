const XmlStream = verquire('utils/xml-stream');

describe('XmlStream', () => {
  it('Writes simple XML doc', () => {
    const xmlStream = new XmlStream();

    xmlStream.openXml(XmlStream.StdDocAttributes);
    xmlStream.openNode('root', {
      attr1: 'attr1-value',
      attr2: 'attr2-value',
    });
    xmlStream.openNode('l1');
    xmlStream.openNode('l2');
    xmlStream.addAttribute('l2a1', 'v1');
    xmlStream.addAttribute('l2a2', 'v2');
    xmlStream.closeNode();
    xmlStream.closeNode();
    xmlStream.closeNode();
    expect(xmlStream.xml).to.equal(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<root attr1="attr1-value" attr2="attr2-value"><l1><l2 l2a1="v1" l2a2="v2"/></l1></root>'
    );
  });

  it('Takes attributes that are a text already', () => {
    const attributes = {a: 'x & "y"', b: undefined, c: 1};
    const write = given => {
      const xmlStream = new XmlStream();
      xmlStream.openNode('root', given);
      xmlStream.addAttribute('d', 2);
      xmlStream.leafNode('leaf', given);
      return xmlStream.xml;
    };
    expect(write(XmlStream.toText(attributes))).to.equal(write(attributes));
    expect(write(attributes)).to.equal(
      '<root a="x &amp; &quot;y&quot;" c="1" d="2"><leaf a="x &amp; &quot;y&quot;" c="1"/></root>'
    );
  });

  it('Writes text in XML doc', () => {
    const xmlStream = new XmlStream();

    xmlStream.openNode('root');
    xmlStream.openNode('l1');
    xmlStream.openNode('l2');
    xmlStream.addAttribute('l2a1', 'v1');
    xmlStream.writeText('Hello, World!');
    xmlStream.closeNode();
    xmlStream.openNode('l2');
    xmlStream.addAttribute('l2a1', 'v2');
    xmlStream.writeText('See ya later, Alligator!');
    xmlStream.closeNode();
    xmlStream.closeNode();
    xmlStream.closeNode();
    expect(xmlStream.xml).to.equal(
      '<root><l1><l2 l2a1="v1">Hello, World!</l2><l2 l2a1="v2">See ya later, Alligator!</l2></l1></root>'
    );
  });
  it('text is escaped', () => {
    const xmlStream = new XmlStream();

    xmlStream.openNode('root');
    xmlStream.openNode('l1');
    xmlStream.writeText('<escape this!>');
    xmlStream.closeNode();
    xmlStream.closeNode();
    expect(xmlStream.xml).to.equal(
      '<root><l1>&lt;escape this!&gt;</l1></root>'
    );
  });
  it('attributes are escaped', () => {
    const xmlStream = new XmlStream();

    xmlStream.openNode('root');
    xmlStream.openNode('l1');
    xmlStream.addAttribute('stuff', 'this & that');
    xmlStream.openNode('l2', {foo: '<bar>'});
    xmlStream.closeNode();
    xmlStream.leafNode('l2', {quote: '"this"'});
    xmlStream.closeNode();
    xmlStream.closeNode();
    expect(xmlStream.xml).to.equal(
      '<root><l1 stuff="this &amp; that"><l2 foo="&lt;bar&gt;"/><l2 quote="&quot;this&quot;"/></l1></root>'
    );
  });

  it('rolls back', () => {
    const xmlStream = new XmlStream();

    xmlStream.openNode('root');
    xmlStream.addAttribute('in', '1');
    xmlStream.addRollback();
    xmlStream.addAttribute('not', '1');
    xmlStream.openNode('invalid');
    xmlStream.rollback();
    xmlStream.addAttribute('also', '2');
    xmlStream.openNode('valid');
    xmlStream.closeNode();
    xmlStream.closeNode();
    expect(xmlStream.xml).to.equal('<root in="1" also="2"><valid/></root>');
  });

  it('rolls back to where it was in a long document', () => {
    const long = 'a'.repeat(1000);
    const xmlStream = new XmlStream();
    xmlStream.openNode('root');
    xmlStream.leafNode('first', undefined, long);
    xmlStream.leafNode('second', {n: 1});
    const {cursor} = xmlStream;
    expect(xmlStream.addRollback()).to.equal(cursor);
    for (let i = 0; i < 5; i++) xmlStream.leafNode('gone', {i}, long);
    xmlStream.openNode('open');
    expect(xmlStream.cursor).to.be.above(cursor + 5000);
    xmlStream.rollback();
    expect(xmlStream.cursor).to.equal(cursor);
    xmlStream.leafNode('third', undefined, 0);
    expect(xmlStream.xml).to.equal(`<root><first>${long}</first><second n="1"/><third>0</third></root>`);
  });

  it('keeps the lines of an attribute, and drops what XML does not take', () => {
    const xmlStream = new XmlStream();
    xmlStream.openNode('root', {a: 'x\ty\r\nz', b: undefined, c: false, d: 0, e: '', f: '\u0001\uffff.'});
    xmlStream.writeText('x\ty\nz\u0001 < 1');
    expect(xmlStream.xml).to.equal('<root a="x&#9;y&#13;&#10;z" c="false" d="0" e="" f=".">x\ty\nz &lt; 1</root>');
  });
});
