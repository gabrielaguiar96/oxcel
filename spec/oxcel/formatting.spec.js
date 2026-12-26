// Conditional formatting: rules that Excel makes and that must still be there after a write.
const {PassThrough} = require('stream');
const {SHEET, load, patch, xmlOf: rawXmlOf} = require('./patch');

const ExcelJS = verquire('exceljs');

const xmlOf = async (...args) => (await rawXmlOf(...args)).replace(/&quot;/g, '"');
const BOLD = {font: {bold: true}};
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';

const book = (...rules) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  sheet.getCell('A1').value = 1;
  if (rules.length) sheet.addConditionalFormatting({ref: 'A1:A5', rules});
  return workbook;
};
const RED = '<dxfs count="1"><dxf><font><color rgb="FFFF0000"/></font></dxf></dxfs>';
// a file with these rules, and with the ones of the extensions of Excel
const file = async (rules, ext = '', ref = 'A1:A5') =>
  patch(await book().xlsx.writeBuffer(), {
    'xl/styles.xml': xml => xml.replace(/<dxfs count="0"\/>/, RED),
    [SHEET]: xml =>
      xml
        .replace('</sheetData>', `</sheetData>${rules && `<conditionalFormatting sqref="${ref}">${rules}</conditionalFormatting>`}`)
        .replace(
          '</worksheet>',
          `${ext && `<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>${ext}</x14:conditionalFormattings></ext></extLst>`}</worksheet>`
        ),
  });
const extension = (rules, ref = 'A1:A5') =>
  `<x14:conditionalFormatting xmlns:xm="${XM}">${rules}<xm:sqref>${ref}</xm:sqref></x14:conditionalFormatting>`;
const rulesOf = xml => xml.match(/<cfRule .*?(<\/cfRule>|\/>(?!<\/?(formula|cfvo|color|font|fill|extLst|ext|x14)))/g) || [];
const extRulesOf = xml => xml.match(/<x14:cfRule .*?<\/x14:cfRule>/g) || [];
const withoutId = xml => xml.replace(/ id="[^"]*"/, '');
const firstRule = workbook => workbook.worksheets[0].conditionalFormattings[0].rules[0];

describe('conditional formatting', () => {
  describe('of a file stays', () => {
    const RULES = {
      duplicates: '<cfRule type="duplicateValues" dxfId="0" priority="1"/>',
      'unique values': '<cfRule type="uniqueValues" dxfId="0" priority="1" stopIfTrue="1"/>',
      'text at the start':
        '<cfRule type="beginsWith" dxfId="0" priority="1" operator="beginsWith" text="ab"><formula>LEFT(A1,LEN("ab"))="ab"</formula></cfRule>',
      'text at the end':
        '<cfRule type="endsWith" dxfId="0" priority="1" operator="endsWith" text="ab"><formula>RIGHT(A1,LEN("ab"))="ab"</formula></cfRule>',
      'no text':
        '<cfRule type="notContainsText" dxfId="0" priority="1" operator="notContains" text="ab"><formula>ISERROR(SEARCH("ab",A1))</formula></cfRule>',
      text:
        '<cfRule type="containsText" dxfId="0" priority="1" operator="containsText" text="ab"><formula>NOT(ISERROR(SEARCH("ab",A1)))</formula></cfRule>',
      blanks: '<cfRule type="containsBlanks" dxfId="0" priority="1"><formula>LEN(TRIM(A1))=0</formula></cfRule>',
      'standard deviations': '<cfRule type="aboveAverage" dxfId="0" priority="1" aboveAverage="0" stdDev="2"/>',
      'equal to the average': '<cfRule type="aboveAverage" dxfId="0" priority="1" equalAverage="1"/>',
      'the last rule': '<cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>A1&gt;1</formula></cfRule>',
      'formulas as limits':
        '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="$B$1+1"/><cfvo type="num" val="5"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>',
      'icons with an open limit':
        '<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="num" val="$B$1" gte="0"/><cfvo type="num" val="7"/></iconSet></cfRule>',
    };
    Object.keys(RULES).forEach(name => {
      it(name, async () => {
        const xml = await xmlOf(await load(await file(RULES[name])));
        expect(xml).to.contain(`<conditionalFormatting sqref="A1:A5">${RULES[name]}</conditionalFormatting>`);
      });
    });

    describe('a bar of Excel 2007, without extensions', () => {
      const bar = attributes =>
        `<cfRule type="dataBar" priority="1"><dataBar${attributes}><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>`;

      ['', ' minLength="5" maxLength="70"', ' showValue="0"', ' minLength="0" maxLength="100" showValue="0"'].forEach(attributes => {
        it(`with${attributes || ' nothing else'}`, async () => {
          const workbook = await load(await file(bar(attributes)));
          const xml = await xmlOf(workbook);
          expect(xml).to.contain(bar(attributes));
          expect(xml).not.to.contain('<x14:');
          // a copy in another sheet
          const [cf] = workbook.worksheets[0].conditionalFormattings;
          workbook.addWorksheet('copy').addConditionalFormatting({ref: cf.ref, rules: cf.rules.map(rule => ({...rule}))});
          const copy = await xmlOf(workbook, 'xl/worksheets/sheet2.xml');
          expect(copy).to.contain(bar(attributes));
          expect(copy).not.to.contain('<x14:');
        });
      });

      it('gets one for what only the extensions know', async () => {
        const changes = [
          {gradient: false},
          {border: true, borderColor: {argb: 'FF00FF00'}},
          {direction: 'rightToLeft'},
          {cfvo: [{type: 'autoMin'}, {type: 'autoMax'}]},
        ];
        await Promise.all(
          changes.map(async change => {
            const workbook = await load(await file(bar(' minLength="5" maxLength="70"')));
            Object.assign(firstRule(workbook), change);
            const [rule] = extRulesOf(await xmlOf(workbook));
            expect(rule).to.contain('minLength="5" maxLength="70"');
          })
        );
      });

      it('keeps the lengths of Excel when it gets one', async () => {
        const workbook = await load(await file(bar('')));
        firstRule(workbook).gradient = false;
        expect(extRulesOf(await xmlOf(workbook))[0]).to.contain('minLength="10" maxLength="90"');
      });

      it('also with an id for a part that is not there', async () => {
        const rule = bar('').replace(
          '</cfRule>',
          `<extLst><ext xmlns:x14="${X14}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{A}</x14:id></ext></extLst></cfRule>`
        );
        expect(await xmlOf(await load(await file(rule)))).to.contain(bar(''));
      });
    });

    it('formats that take something away, and are the same in the model', async () => {
      const formats = ['<b val="0"/>', '<i val="0"/>', '<strike val="0"/>'].map(text => `<dxf><font>${text}</font></dxf>`);
      const rules = formats.map((_, i) => `<cfRule type="expression" dxfId="${i}" priority="${i + 1}"><formula>A1&gt;${i}</formula></cfRule>`).join('');
      const x14 = '<x14:cfRule type="expression" priority="9" id="{A}"><xm:f>Other!A1</xm:f><x14:dxf><font><b val="0"/><i val="0"/></font><border><left/><top/></border></x14:dxf></x14:cfRule>';
      const bytes = await patch(await file(rules, extension(x14)), {
        'xl/styles.xml': xml => xml.replace(RED, `<dxfs count="3">${formats.join('')}</dxfs>`),
      });
      const workbook = await load(bytes);
      const written = await workbook.xlsx.writeBuffer();
      expect(await xmlOf(written, 'xl/styles.xml')).to.contain(formats.join(''));
      const xml = await xmlOf(written, SHEET);
      expect(rulesOf(xml).map(rule => /dxfId="(\d)"/.exec(rule)[1])).to.deep.equal(['0', '1', '2']);
      expect(xml).to.contain('<x14:dxf><font><b val="0"/><i val="0"/></font><border><left/><top/></border></x14:dxf>');
    });

    it('with its values in the model', async () => {
      const rules = await Promise.all(
        ['text at the start', 'standard deviations', 'unique values', 'icons with an open limit'].map(async name =>
          firstRule(await load(await file(RULES[name])))
        )
      );
      expect(rules[0]).to.include({type: 'containsText', operator: 'beginsWith', text: 'ab'});
      expect(rules[1]).to.include({type: 'aboveAverage', aboveAverage: false, stdDev: 2});
      expect(rules[2]).to.include({type: 'uniqueValues', stopIfTrue: true});
      expect(rules[3].cfvo[1]).to.deep.equal({type: 'num', value: '$B$1', gte: false});
    });
  });

  describe('of the extensions of Excel stays', () => {
    const DXF = '<x14:dxf><font><b/><color rgb="FFFF0000"/></font><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></x14:dxf>';
    const RULES = {
      'a formula with another sheet': `<x14:cfRule type="expression" priority="1"><xm:f>Other!$A$1&gt;1</xm:f>${DXF}</x14:cfRule>`,
      'two values of another sheet': `<x14:cfRule type="cellIs" priority="1" operator="between"><xm:f>Other!$A$1</xm:f><xm:f>Other!$A$2</xm:f>${DXF}</x14:cfRule>`,
      'a text of another sheet': `<x14:cfRule type="containsText" priority="1" operator="containsText"><xm:f>NOT(ISERROR(SEARCH(Other!$A$1,A1)))</xm:f><xm:f>Other!$A$1</xm:f>${DXF}</x14:cfRule>`,
      'a scale of colours':
        '<x14:cfRule type="colorScale" priority="1"><x14:colorScale><x14:cfvo type="num"><xm:f>Other!$A$1</xm:f></x14:cfvo><x14:cfvo type="max"/><x14:color rgb="FFFF0000"/><x14:color theme="4" tint="0.5"/></x14:colorScale></x14:cfRule>',
      'icons of more than one set':
        '<x14:cfRule type="iconSet" priority="1"><x14:iconSet iconSet="3Arrows" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num" gte="0"><xm:f>Other!$A$1</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>7</xm:f></x14:cfvo><x14:cfIcon iconSet="3Flags" iconId="2"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Arrows" iconId="1"/></x14:iconSet></x14:cfRule>',
    };
    Object.keys(RULES).forEach(name => {
      it(name, async () => {
        const workbook = await load(await file('', extension(RULES[name].replace('priority="1"', 'priority="1" id="{A}"'))));
        const xml = await xmlOf(workbook);
        expect(extRulesOf(xml).map(withoutId)).to.deep.equal([RULES[name]]);
        expect(xml).not.to.contain('<conditionalFormatting');
        // the second write, and a copy in another sheet
        const copy = workbook.addWorksheet('copy');
        workbook.worksheets[0].conditionalFormattings.forEach(cf => copy.addConditionalFormatting(cf));
        const again = await xmlOf(workbook, 'xl/worksheets/sheet2.xml');
        expect(extRulesOf(again).map(withoutId)).to.deep.equal([RULES[name]]);
      });
    });

    it('beside other rules for the same cells', async () => {
      const normal = '<cfRule type="cellIs" dxfId="0" priority="2" operator="equal"><formula>1</formula></cfRule>';
      const workbook = await load(await file(normal, extension(RULES['a formula with another sheet'])));
      const [{rules}] = workbook.worksheets[0].conditionalFormattings;
      expect(rules.map(({formulae}) => formulae)).to.deep.equal([['1'], ['Other!$A$1>1']]);
      expect(rules[1].style.font).to.deep.equal({bold: true, color: {argb: 'FFFF0000'}});
      const xml = await xmlOf(workbook);
      expect(rulesOf(xml)).to.deep.equal([normal]);
      expect(extRulesOf(xml).length).to.equal(1);
    });

    it('a number format, which has its number in the styles too', async () => {
      const dxf = '<x14:dxf><numFmt numFmtId="190" formatCode="0.0000"/></x14:dxf>';
      const rule = `<x14:cfRule type="expression" priority="1" id="{A}"><xm:f>Other!A1</xm:f>${dxf}</x14:cfRule>`;
      const xml = await xmlOf(await load(await file('', extension(rule))));
      expect(xml).to.match(/<x14:dxf><numFmt numFmtId="\d+" formatCode="0.0000"\/><\/x14:dxf>/);
    });

    it('a bar with limits that Excel finds', async () => {
      const bar = '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{A}</x14:id></ext></extLst></cfRule>';
      const ext = '<x14:cfRule type="dataBar" id="{A}"><x14:dataBar minLength="0" maxLength="100" border="1"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>';
      const xml = await xmlOf(await load(await file(bar, extension(ext))));
      expect(extRulesOf(xml).map(withoutId)).to.deep.equal([withoutId(ext)]);
      expect(xml).to.contain('<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>');
      expect(/<x14:id>(.*?)<\/x14:id>/.exec(xml)[1]).to.equal(/<x14:cfRule type="dataBar" id="(.*?)"/.exec(xml)[1]);
    });
  });

  describe('made by a program', () => {
    it('can have texts, with their formulas', async () => {
      const operators = ['containsText', 'notContainsText', 'beginsWith', 'endsWith'];
      const workbook = book(...operators.map(operator => ({type: 'containsText', operator, text: 'a "b"', style: BOLD})));
      const xml = await xmlOf(workbook);
      expect((xml.match(/<formula>.*?<\/formula>/g) || []).map(text => text.replace(/<.*?>/g, ''))).to.deep.equal([
        'NOT(ISERROR(SEARCH("a ""b""",A1)))',
        'ISERROR(SEARCH("a ""b""",A1))',
        'LEFT(A1,LEN("a ""b"""))="a ""b"""',
        'RIGHT(A1,LEN("a ""b"""))="a ""b"""',
      ]);
      expect(xml.match(/ operator="\w+"/g)).to.deep.equal([
        ' operator="containsText"',
        ' operator="notContains"',
        ' operator="beginsWith"',
        ' operator="endsWith"',
      ]);
    });

    it('can use the type of the file', async () => {
      const xml = await xmlOf(book({type: 'beginsWith', text: 'x', style: BOLD}, {type: 'duplicateValues', style: BOLD}));
      expect(xml).to.contain('<cfRule type="beginsWith" dxfId="0" priority="1" operator="beginsWith" text="x"><formula>LEFT(A1,LEN("x"))="x"</formula></cfRule>');
      expect(xml).to.contain('<cfRule type="duplicateValues" dxfId="1" priority="2"/>');
    });

    it('is not in the file without what the rule needs', async () => {
      const workbook = book({type: 'expression', style: BOLD}, {type: 'cellIs', formulae: []}, {type: 'what'}, {type: 'colorScale'});
      expect(await xmlOf(workbook)).not.to.contain('onditionalFormatting');
      workbook.worksheets[0].addConditionalFormatting({ref: 'B1', rules: [{type: 'expression'}, {type: 'expression', formulae: ['B1']}]});
      const xml = await xmlOf(workbook);
      expect(xml.match(/<conditionalFormatting /g).length).to.equal(1);
      expect(rulesOf(xml).length).to.equal(1);
    });

    it('has a bar like the one of Excel', async () => {
      const xml = await xmlOf(book({type: 'dataBar'}));
      expect(xml).to.contain('<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>');
      expect(extRulesOf(xml)[0]).to.contain('<x14:cfvo type="min"/><x14:cfvo type="max"/>');
      // Excel looks for the other half of a bar with an id
      const plain = await xmlOf(book({type: 'dataBar', gradient: true, cfvo: [{type: 'min'}, {type: 'max'}]}));
      expect(plain).not.to.contain('<x14:');
      const border = await xmlOf(book({type: 'dataBar', gradient: true, border: true, borderColor: {argb: 'FF00FF00'}}));
      expect(border).to.contain('<x14:borderColor rgb="FF00FF00"/>');
    });

    it('has the colours of a bar in the order of the format', async () => {
      const colour = argb => ({argb});
      const xml = await xmlOf(
        book({
          type: 'dataBar',
          color: colour('FF000001'),
          borderColor: colour('FF000002'),
          negativeFillColor: colour('FF000003'),
          negativeBorderColor: colour('FF000004'),
          axisColor: colour('FF000005'),
        })
      );
      expect(extRulesOf(xml)[0].match(/<x14:\w+Color/g)).to.deep.equal([
        '<x14:borderColor',
        '<x14:negativeFillColor',
        '<x14:negativeBorderColor',
        '<x14:axisColor',
      ]);
    });

    it('can have its first rule of the extensions after a write', async () => {
      const workbook = book({type: 'expression', formulae: ['A1'], style: BOLD});
      await workbook.xlsx.writeBuffer();
      workbook.worksheets[0].conditionalFormattings[0].rules.push({type: 'dataBar'});
      expect(extRulesOf(await xmlOf(workbook)).length).to.equal(1);
    });

    it('is the same with the streaming writer', async () => {
      const cf = () => ({
        ref: 'A1:A5',
        rules: [
          {type: 'dataBar', gradient: false},
          {type: 'iconSet', iconSet: '3Stars', cfvo: [0, 33, 67].map(value => ({type: 'percent', value}))},
          {type: 'uniqueValues', style: BOLD},
        ],
      });
      const stream = new PassThrough();
      const chunks = [];
      stream.on('data', chunk => chunks.push(chunk));
      const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true});
      const sheet = writer.addWorksheet('S');
      sheet.getCell('A1').value = 1;
      sheet.addConditionalFormatting(cf());
      await writer.commit();
      const [streamed, expected] = await Promise.all([
        xmlOf(Buffer.concat(chunks)),
        xmlOf(book(...cf().rules)),
      ]);
      const clean = xml => [...rulesOf(xml), ...extRulesOf(xml)].map(rule => rule.replace(/\{[0-9A-F-]{36}\}/, '{}'));
      expect(clean(streamed)).to.deep.equal(clean(expected));
      expect(extRulesOf(streamed).length).to.equal(2);
      expect((await load(Buffer.concat(chunks))).worksheets[0].conditionalFormattings[0].rules.length).to.equal(3);
    });

    it('takes the number format of a cell away', async () => {
      const style = {numFmt: 'General'};
      const bytes = await book({type: 'expression', formulae: ['A1>5'], style}).xlsx.writeBuffer();
      const xml = await rawXmlOf(await load(bytes), 'xl/styles.xml');
      expect(xml).to.contain('<dxf><numFmt numFmtId="0" formatCode="General"/></dxf>');
    });

    // the style is of the rule, and not of a cell
    ['a stream', 'a file'].forEach(way =>
      it(`has its style without useStyles too, in ${way}`, async () => {
        const styles = [
          {font: {bold: true, color: {argb: 'FFFF0000'}}, numFmt: '0.000 "kg"'},
          {fill: {type: 'pattern', pattern: 'solid', bgColor: {argb: 'FF00FF00'}}, numFmt: '0.00'},
          {border: {top: {style: 'thin'}}, numFmt: '0.000 "kg"'},
        ];
        const chunks = [];
        const stream = new PassThrough();
        stream.on('data', chunk => chunks.push(chunk));
        const isStream = way === 'a stream';
        const writer = isStream ? new ExcelJS.stream.xlsx.WorkbookWriter({stream}) : new ExcelJS.Workbook();
        const sheet = writer.addWorksheet('S');
        sheet.getCell('A1').value = 5;
        sheet.getCell('A1').font = {bold: true};
        sheet.getCell('A2').value = new Date(Date.UTC(2026, 0, 2));
        const rules = styles.map((style, i) => ({type: 'expression', priority: i + 1, formulae: [`A1>${i}`], style}));
        sheet.addConditionalFormatting({ref: 'A1:A5', rules});
        if (isStream) await writer.commit();
        else chunks.push(await writer.xlsx.writeBuffer({useStyles: false}));
        const [read] = (await load(Buffer.concat(chunks))).worksheets;
        const found = read.conditionalFormattings[0].rules.map(({style}) => style);
        expect(found[0].font).to.deep.equal({bold: true, color: {argb: 'FFFF0000'}});
        expect(found[1].fill.bgColor).to.deep.equal({argb: 'FF00FF00'});
        expect(found[2].border.top.style).to.equal('thin');
        const formats = found.map(({numFmt}) => numFmt.formatCode || numFmt);
        expect(formats).to.deep.equal(['0.000 "kg"', '0.00', '0.000 "kg"']);
        expect((read.getCell('A1').font || {}).bold).to.equal(undefined);
        expect(read.getCell('A2').value).to.be.an.instanceof(Date);
      })
    );
  });
});
