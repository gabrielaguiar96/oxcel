// The charts of `addChart`
const {ExcelJS, load, streamOut} = require('./files');
const {parse, all, own, value, problemsOf} = require('./chart-rules');
const x = require('./package');

const RANGE = 'F2:M18';
const day = (year, month, date = 1) => new Date(Date.UTC(year, month, date));

// a file that is sound, and with charts that Excel takes
const checked = async buffer => {
  const file = await x.check(buffer);
  file.names.filter(name => /^xl\/charts\/chart\d+\.xml$/.test(name)).forEach(name => {
    expect(problemsOf(file.text(name)), name).to.deep.equal([]);
  });
  return file;
};
const save = async workbook => checked(await workbook.xlsx.writeBuffer());

const chartsOn = (file, sheet) => {
  const drawing = file.drawingOf(sheet);
  if (!drawing) return [];
  const rels = file.rels[drawing];
  return all(parse(file.text(drawing)), 'chart').map(({attributes}) => file.text(rels[attributes['r:id']].part));
};

const cacheOf = node => {
  const [cache] = ['numCache', 'strCache'].flatMap(name => all(node, name));
  if (!cache) return undefined;
  const isText = cache.name === 'strCache';
  const values = new Array(Number(value(cache, 'ptCount'))).fill(null);
  own(cache, 'pt').forEach(point => {
    const [{text}] = own(point, 'v');
    values[point.attributes.idx] = isText || text.startsWith('#') ? text : Number(text);
  });
  return values;
};
// [cells, their values], or a text
const dataOf = (series, name) => {
  const [node] = own(series, name);
  if (!node) return undefined;
  const [formula] = all(node, 'f');
  return formula ? [formula.text, cacheOf(node)] : all(node, 'v')[0].text;
};
const seriesOf = xml =>
  all(parse(xml), 'ser').map(series => ({
    name: dataOf(series, 'tx'),
    categories: dataOf(series, 'cat') || dataOf(series, 'xVal'),
    values: dataOf(series, 'val') || dataOf(series, 'yVal'),
  }));
const groupsOf = xml =>
  all(parse(xml), 'plotArea')[0]
    .children.filter(({name}) => /(Chart|Ax)$/.test(name))
    .map(({name}) => name);

const sample = (options, range = RANGE, rows) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.addRows(rows || [['Month', 'Sales', 'Costs'], ['Jan', 10, 7], ['Feb', 20, 8], ['Mar', 15, 9]]);
  if (options) sheet.addChart(options, range);
  return {workbook, sheet};
};
// the XML of the only chart
const xmlOf = async (options, range, rows) => chartsOn(await save(sample(options, range, rows).workbook), 'Data')[0];

const failure = options => {
  const {sheet} = sample();
  try {
    sheet.addChart(options, RANGE);
  } catch (error) {
    return error.message;
  }
  return undefined;
};

describe('charts by code', () => {
  describe('the data', () => {
    it('are a range with the names in the first row and the categories in the first column', async () => {
      const xml = await xmlOf({type: 'column', data: 'A1:C4'});
      const categories = ['Data!$A$2:$A$4', ['Jan', 'Feb', 'Mar']];
      expect(seriesOf(xml)).to.deep.equal([
        {name: ['Data!$B$1', ['Sales']], categories, values: ['Data!$B$2:$B$4', [10, 20, 15]]},
        {name: ['Data!$C$1', ['Costs']], categories, values: ['Data!$C$2:$C$4', [7, 8, 9]]},
      ]);
      expect(groupsOf(xml)).to.deep.equal(['barChart', 'catAx', 'valAx']);
    });

    it('can lie in rows', async () => {
      const xml = await xmlOf({type: 'line', data: 'A1:C3', seriesIn: 'rows'});
      expect(seriesOf(xml)).to.deep.equal([
        {name: ['Data!$A$2', ['Jan']], categories: ['Data!$B$1:$C$1', ['Sales', 'Costs']], values: ['Data!$B$2:$C$2', [10, 7]]},
        {name: ['Data!$A$3', ['Feb']], categories: ['Data!$B$1:$C$1', ['Sales', 'Costs']], values: ['Data!$B$3:$C$3', [20, 8]]},
      ]);
    });

    it('can have an empty corner and years as names', async () => {
      const xml = await xmlOf({type: 'column', data: 'A1:C3'}, RANGE, [[null, 2024, 2025], ['North', 1, 2], ['South', 3, 4]]);
      expect(seriesOf(xml)).to.deep.equal([
        {name: ['Data!$B$1', ['2024']], categories: ['Data!$A$2:$A$3', ['North', 'South']], values: ['Data!$B$2:$B$3', [1, 3]]},
        {name: ['Data!$C$1', ['2025']], categories: ['Data!$A$2:$A$3', ['North', 'South']], values: ['Data!$C$2:$C$3', [2, 4]]},
      ]);
    });

    it('can be one column, without categories', async () => {
      const xml = await xmlOf({type: 'column', data: 'B1:B4'});
      expect(seriesOf(xml)).to.deep.equal([
        {name: ['Data!$B$1', ['Sales']], categories: undefined, values: ['Data!$B$2:$B$4', [10, 20, 15]]},
      ]);
    });

    it('can be whole columns, with values up to the last row', async () => {
      const [series] = seriesOf(await xmlOf({type: 'column', data: 'A:B'}));
      expect(series.values).to.deep.equal(['Data!$B$2:$B$1048576', [10, 20, 15]]);
    });

    it('can be series of other sheets, that come after the chart', async () => {
      const workbook = new ExcelJS.Workbook();
      const panel = workbook.addWorksheet('Panel');
      panel.addChart({type: 'line', series: [{name: 'North', values: '\'It\'\'s 1st\'!B1:B2'}]}, 'A1:H15');
      panel.addChart({type: 'line', series: [{values: 'Plain!B1:B2'}]}, 'A17:H30');
      workbook.addWorksheet('It\'s 1st').getCell('B2').value = 5;
      workbook.addWorksheet('Plain');
      const [first, second] = chartsOn(await save(workbook), 'Panel').map(seriesOf);
      expect(first).to.deep.equal([{name: 'North', categories: undefined, values: ['\'It\'\'s 1st\'!$B$1:$B$2', [null, 5]]}]);
      expect(second[0].values).to.deep.equal(['Plain!$B$1:$B$2', [null, null]]);
    });

    it('can be a table or its columns', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('S');
      sheet.addTable({
        name: 'Sales',
        ref: 'B2',
        totalsRow: true,
        columns: [{name: 'Client', totalsRowLabel: 'All'}, {name: 'Total [R$]', totalsRowFunction: 'sum'}],
        rows: [['Ana', 10], ['Bia', 20]],
      });
      sheet.addChart({type: 'column', data: 'Sales'}, RANGE);
      sheet.addChart({type: 'pie', series: [{categories: 'Sales[Client]', values: 'sales[Total \'[R$\']]'}]}, 'F20');
      const charts = chartsOn(await save(workbook), 'S').map(seriesOf);
      const series = {
        name: ['S!$C$2', ['Total [R$]']],
        categories: ['S!$B$3:$B$4', ['Ana', 'Bia']],
        values: ['S!$C$3:$C$4', [10, 20]],
      };
      expect(charts).to.deep.equal([[series], [series]]);
    });

    it('have the results of the formulas, and nothing if one is not known', async () => {
      const {workbook, sheet} = sample({type: 'column', data: 'A1:C4'});
      sheet.getCell('B3').value = {formula: 'B2*2', result: 21};
      sheet.getCell('C3').value = {formula: 'C2*2'};
      const [sales, costs] = seriesOf(chartsOn(await save(workbook), 'Data')[0]);
      expect(sales.values[1]).to.deep.equal([10, 21, 15]);
      expect(costs.values).to.deep.equal(['Data!$C$2:$C$4', undefined]);
    });

    it('have errors, texts, links and empty cells as Excel has them', async () => {
      const {workbook, sheet} = sample({type: 'column', data: 'A1:B4'});
      sheet.getCell('A2').value = {richText: [{text: 'Ja'}, {text: 'n'}]};
      sheet.getCell('A3').value = {text: 'Feb', hyperlink: 'https://example.com'};
      sheet.getCell('B2').value = {error: '#N/A'};
      sheet.getCell('B3').value = null;
      const [series] = seriesOf(chartsOn(await save(workbook), 'Data')[0]);
      expect(series.categories[1]).to.deep.equal(['Jan', 'Feb', 'Mar']);
      expect(series.values[1]).to.deep.equal(['#N/A', null, 15]);
    });

    it('of hidden rows and columns are only there if the chart shows them', async () => {
      for (const [showHiddenCells, expected] of [[undefined, [10, 15]], [true, [10, 20, 15]]]) {
        const {workbook, sheet} = sample({type: 'column', data: 'A1:B4', showHiddenCells});
        sheet.getRow(3).hidden = true;
        const [xml] = chartsOn(await save(workbook), 'Data');
        expect(seriesOf(xml)[0].values[1]).to.deep.equal(expected);
        expect(value(all(parse(xml), 'chart')[0], 'plotVisOnly')).to.equal(showHiddenCells ? '0' : '1');
      }
    });

    it('that are dates give an axis of dates, also from 1904', async () => {
      for (const [date1904, first] of [[false, 46023], [true, 44561]]) {
        const {workbook, sheet} = sample({type: 'line', data: 'A1:B3'}, RANGE, [['Day', 'Sales'], [day(2026, 0), 1], [day(2026, 1), 2]]);
        workbook.properties.date1904 = date1904;
        sheet.getColumn(1).numFmt = 'mmm yy';
        const [xml] = chartsOn(await save(workbook), 'Data');
        expect(groupsOf(xml)).to.deep.equal(['lineChart', 'dateAx', 'valAx']);
        expect(seriesOf(xml)[0].categories[1]).to.deep.equal([first, first + 31]);
        expect(all(parse(xml), 'formatCode')[0].text).to.equal('mmm yy');
        expect(value(parse(xml), 'date1904')).to.equal(date1904 ? '1' : undefined);
      }
    });

    it('that are dates are texts where a chart has only texts', async () => {
      const rows = [['Shop', day(2026, 0), new Date(Date.UTC(2026, 1, 1, 13, 30))], ['North', 1, 2], [day(2026, 2), 3, 4]];
      const series = seriesOf(await xmlOf({type: 'column', data: 'A1:C3'}, RANGE, rows));
      expect(series.map(({name}) => name[1])).to.deep.equal([['2026-01-01'], ['2026-02-01 13:30']]);
      expect(series[0].categories[1]).to.deep.equal(['North', '2026-03-01']);
    });

    it('make no cell and no row', async () => {
      const {workbook, sheet} = sample({type: 'column', data: 'A1:C40'}, 'F2');
      await workbook.xlsx.writeBuffer();
      expect(sheet.rowCount).to.equal(4);
      expect(sheet.columnCount).to.equal(3);
    });
  });

  describe('the types', () => {
    const TYPES = {
      column: ['barChart', 'catAx', 'valAx'],
      bar: ['barChart', 'catAx', 'valAx'],
      line: ['lineChart', 'catAx', 'valAx'],
      area: ['areaChart', 'catAx', 'valAx'],
      pie: ['pieChart'],
      doughnut: ['doughnutChart'],
      scatter: ['scatterChart', 'valAx', 'valAx'],
    };
    Object.keys(TYPES).forEach(type =>
      it(type, async () => {
        const xml = await xmlOf({type, data: 'B1:C4'});
        expect(groupsOf(xml)).to.deep.equal(TYPES[type]);
        const [group] = all(parse(xml), TYPES[type][0]);
        if (type === 'column' || type === 'bar') expect(value(group, 'barDir')).to.equal(type === 'bar' ? 'bar' : 'col');
      })
    );

    ['column', 'bar', 'line', 'area'].forEach(type =>
      it(`${type} with the values on top of each other`, async () => {
        for (const grouping of ['stacked', 'percentStacked']) {
          const xml = await xmlOf({type, data: 'A1:C4', grouping});
          const [group] = all(parse(xml), TYPES[type][0]);
          expect(value(group, 'grouping')).to.equal(grouping);
          if (type === 'column' || type === 'bar') expect(value(group, 'overlap')).to.equal('100');
        }
      })
    );

    it('two in one chart, one of them on axes of its own', async () => {
      const xml = await xmlOf({
        type: 'column',
        data: 'A1:C4',
        series: [{}, {type: 'line', axis: 'secondary', marker: true}],
        y2Axis: {numFmt: '0%', max: 50, title: 'Costs'},
      });
      expect(groupsOf(xml)).to.deep.equal(['barChart', 'lineChart', 'catAx', 'valAx', 'catAx', 'valAx']);
      const [, , , , , second] = all(parse(xml), 'plotArea')[0].children.filter(({name}) => /(Chart|Ax)$/.test(name));
      expect(value(second, 'crosses')).to.equal('max');
      expect(value(own(second, 'scaling')[0], 'max')).to.equal('50');
    });

    it('the one of a series wins', async () => {
      const xml = await xmlOf({type: 'line', data: 'A1:C4', series: [{type: 'column'}, {type: 'column'}]});
      expect(groupsOf(xml)).to.deep.equal(['barChart', 'catAx', 'valAx']);
    });
  });

  describe('the looks', () => {
    it('are good without a word about them', async () => {
      const root = parse(await xmlOf({type: 'column', data: 'A1:C4'}));
      expect(value(all(root, 'legend')[0], 'legendPos')).to.equal('b');
      expect(value(all(root, 'chart')[0], 'autoTitleDeleted')).to.equal('1');
      const one = parse(await xmlOf({type: 'column', data: 'A1:B4'}));
      expect(all(one, 'legend')).to.deep.equal([]);
      expect(value(all(one, 'chart')[0], 'autoTitleDeleted')).to.equal('0');
    });

    it('have titles as a text, of a cell and with parts', async () => {
      const root = parse(
        await xmlOf({
          type: 'column',
          data: 'A1:C4',
          title: {richText: [{text: 'Sales ', font: {bold: true}}, {text: '& costs <1>', font: {color: {argb: 'FFC00000'}, italic: true}}]},
          xAxis: {title: {formula: 'A1'}},
          yAxis: {title: 'Total', textRotation: 45},
        })
      );
      const titles = all(root, 'title').map(node => all(node, 'a:t').map(({text}) => text).join('') || all(node, 'f')[0].text);
      expect(titles).to.deep.equal(['Sales & costs <1>', 'Data!$A$1', 'Total']);
    });

    it('have axes with limits, a format, a log and turned around', async () => {
      const xml = await xmlOf({
        type: 'bar',
        data: 'A1:C4',
        xAxis: {reverse: true, tickLabels: 'low', labelInterval: 2, majorTicks: 'outside'},
        yAxis: {min: 1, max: 100, logBase: 10, numFmt: '0.0', gridlines: false, minorGridlines: {color: '#112233', dash: 'dash'}},
      });
      const root = parse(xml);
      const [x1] = all(root, 'catAx');
      const [y1] = all(root, 'valAx');
      expect(value(own(x1, 'scaling')[0], 'orientation')).to.equal('maxMin');
      expect(value(x1, 'tickLblPos')).to.equal('low');
      expect(value(x1, 'tickLblSkip')).to.equal('2');
      const scaling = own(y1, 'scaling')[0];
      expect(['logBase', 'min', 'max'].map(name => value(scaling, name))).to.deep.equal(['10', '1', '100']);
      expect(own(y1, 'majorGridlines')).to.deep.equal([]);
      expect(own(y1, 'minorGridlines').length).to.equal(1);
      expect(own(y1, 'numFmt')[0].attributes.formatCode).to.equal('0.0');
    });

    it('have an axis of dates with limits', async () => {
      const xml = await xmlOf({
        type: 'column',
        data: 'A1:B4',
        xAxis: {min: day(2026, 0), max: day(2026, 11), majorUnit: 2, majorTimeUnit: 'months'},
      });
      const [axis] = all(parse(xml), 'dateAx');
      expect(['min', 'max'].map(name => value(own(axis, 'scaling')[0], name))).to.deep.equal(['46023', '46357']);
      expect([value(axis, 'majorUnit'), value(axis, 'majorTimeUnit')]).to.deep.equal(['2', 'months']);
    });

    it('have labels, points, markers, lines and colors', async () => {
      const xml = await xmlOf({
        type: 'line',
        data: 'A1:B4',
        labels: {position: 'above', numFmt: '0', font: {size: 8}},
        series: [
          {
            color: '#C00000',
            line: {width: 3, dash: 'longDash'},
            marker: {symbol: 'diamond', size: 9, color: {theme: 4, tint: 0.4}},
            smooth: true,
            points: [{index: 2, color: '#00B050'}, {index: 0, marker: false}],
          },
        ],
      });
      const [series] = all(parse(xml), 'ser');
      expect(all(series, 'dPt').map(point => value(point, 'idx'))).to.deep.equal(['0', '2']);
      expect(value(own(series, 'marker')[0], 'symbol')).to.equal('diamond');
      expect(value(series, 'smooth')).to.equal('1');
      expect(xml).to.contain('<a:srgbClr val="C00000"/>').and.contain('w="38100"').and.contain('<a:prstDash val="lgDash"/>');
      expect(xml).to.contain('<a:schemeClr val="accent1"><a:lumMod').and.contain('dLblPos val="t"');
    });
  });

  describe('the place', () => {
    const anchorsOf = async range => {
      const file = await save(sample({type: 'column', data: 'A1:C4', name: 'My chart', altText: 'Sales & costs'}, range).workbook);
      return parse(file.text(file.drawingOf('Data'))).children;
    };
    const at = node => ['xdr:col', 'xdr:row'].map(name => Number(own(node, name)[0].text));

    it('is that of a picture', async () => {
      for (const [range, editAs] of [
        ['F2:M18', 'oneCell'],
        [{tl: {col: 5, row: 1}, br: {col: 13, row: 18}}, 'oneCell'],
        [{tl: {col: 5, row: 1}, br: {col: 13, row: 18}, editAs: 'twoCell'}, 'twoCell'],
      ]) {
        const [anchor] = await anchorsOf(range);
        expect(anchor.name).to.equal('xdr:twoCellAnchor');
        expect(anchor.attributes.editAs).to.equal(editAs);
        expect(at(own(anchor, 'xdr:from')[0])).to.deep.equal([5, 1]);
        expect(at(own(anchor, 'xdr:to')[0])).to.deep.equal([13, 18]);
      }
    });

    it('can be one cell or a cell and a size', async () => {
      for (const [range, cx, cy] of [['F2', 480, 288], [{tl: {col: 5, row: 1}, ext: {width: 200, height: 100}}, 200, 100]]) {
        const [anchor] = await anchorsOf(range);
        expect(anchor.name).to.equal('xdr:oneCellAnchor');
        expect(at(own(anchor, 'xdr:from')[0])).to.deep.equal([5, 1]);
        expect(own(anchor, 'xdr:ext')[0].attributes).to.deep.equal({cx: String(cx * 9525), cy: String(cy * 9525)});
      }
    });

    it('has the end that the size of the cells gives, with a size and editAs', async () => {
      const range = {tl: {col: 5, row: 1}, ext: {width: 400, height: 200}, editAs: 'twoCell'};
      const edit = sheet => {
        sheet.getColumn(6).width = 30;
        sheet.addChart({type: 'column', data: 'A1:B2'}, range);
        sheet.getRow(3).height = 60;
        sheet.addRow([1]);
      };
      const {workbook, sheet} = sample();
      edit(sheet);
      const normal = await save(workbook);
      const [anchor] = parse(normal.text(normal.drawingOf('Data'))).children;
      expect([anchor.name, anchor.attributes.editAs]).to.deep.equal(['xdr:twoCellAnchor', 'twoCell']);
      // 215 pixels, and then two columns of 64 and a part. 20, 80 and five rows of 20
      expect(at(own(anchor, 'xdr:to')[0])).to.deep.equal([8, 8]);
      const written = await checked(await streamOut(edit));
      expect(written.text(written.drawingOf('S'))).to.equal(normal.text(normal.drawingOf('Data')));
    });

    it('has the name and the text for those who do not see it', async () => {
      const [{attributes}] = all({children: await anchorsOf('F2')}, 'xdr:cNvPr');
      expect(attributes).to.deep.include({name: 'My chart', descr: 'Sales & costs'});
    });
  });

  describe('a mistake', () => {
    const data = 'A1:C4';
    const MISTAKES = [
      [undefined, 'the first argument must be an object'],
      [{data}, 'type is missing'],
      [{type: 'columns', data}, 'type must be one of'],
      [{type: 'column'}, 'series or data is missing'],
      [{type: 'column', data, colour: 1}, 'colour is not an option'],
      [{type: 'column', data: 'A1'}, 'data needs a row'],
      [{type: 'column', data: 'B4:'}, 'data must be cells like'],
      [{type: 'column', series: [{name: 'A'}]}, 'series[0].values is missing'],
      [{type: 'column', series: [{values: 'A1:B9'}]}, 'series[0].values must be in one column or one row'],
      [{type: 'column', data, series: [{}, {}, {}]}, 'series has 3 series, and data only 2'],
      [{type: 'column', data, series: [{}, {labels: {position: 'above'}}]}, 'series[1].labels.position must be one of'],
      [{type: 'column', data, grouping: 'stacked', labels: {position: 'outsideEnd'}}, 'labels.position must be one of'],
      [{type: 'column', data, series: [{values: 'B2:B4'}]}, 'series[0].values does not go with data'],
      [{type: 'column', data, y2Axis: {max: 1}}, 'y2Axis needs a series with axis: \'secondary\''],
      [{type: 'column', data, yAxis: {min: 5, max: 5}}, 'yAxis.min must be less than max'],
      [{type: 'column', data, yAxis: {min: 0, logBase: 10}}, 'yAxis.min must be more than 0'],
      [{type: 'column', data, yAxis: {max: NaN}}, 'yAxis.max must be a number'],
      [{type: 'column', data, holeSize: 50}, 'holeSize is not for a chart of the type \'column\''],
      [{type: 'column', data, title: {text: 'a', formula: 'A1'}}, 'title needs one of'],
      [{type: 'column', data, title: {formula: 'A1:A2'}}, 'title.formula must be one cell'],
      [{type: 'column', data, fill: 'red'}, 'fill must be a color like'],
      [{type: 'column', data, series: [{type: 'pie'}]}, 'series cannot have the types'],
      [{type: 'column', data, series: [{}, {type: 'scatter'}]}, 'series with the types \'column\' and \'scatter\' need axes of their own'],
      [{type: 'pie', data}, 'series of a chart of the type \'pie\' can only be one'],
      [{type: 'pie', data: 'A1:B4', xAxis: {}}, 'xAxis is not for a chart of the type \'pie\''],
      [{type: 'scatter', series: [{values: 'A1:A4'}]}, 'series[0].categories is missing'],
      [{type: 'line', data, series: [{points: [{index: 1}, {index: 1}]}]}, 'series[0].points[1].index is 1'],
    ];
    MISTAKES.forEach(([options, message]) =>
      it(`says: ${message}`, () => {
        const text = failure(options);
        expect(text).to.be.a('string');
        expect(text.startsWith(`Chart: ${message}`), text).to.equal(true);
      })
    );

    it('in the place says so', () => {
      const {sheet} = sample();
      [undefined, null, '', 'A', {}, {tl: {col: -1, row: 0}}, {tl: {col: 1, row: 1}, ext: {width: 0, height: 5}}, {tl: {col: 5, row: 5}, br: {col: 5, row: 9}}]
        .forEach(range => expect(() => sheet.addChart({type: 'column', data}, range), String(range)).to.throw('Chart: range'));
      expect(sheet.getCharts()).to.deep.equal([]);
    });

    it('about a sheet or a table that never comes is an error of the write', async () => {
      const messages = [];
      for (const values of ['Other!A1:A3', 'Sales[Total]']) {
        const {workbook} = sample({type: 'column', series: [{values}]});
        await workbook.xlsx.writeBuffer().catch(({message}) => messages.push(message));
      }
      expect(messages[0]).to.contain('a chart of the sheet \'Data\' uses the sheet \'Other\'');
      expect(messages[1]).to.contain('a chart of the sheet \'Data\' uses \'Sales\'');
    });

    it('in new options leaves the chart as it was', async () => {
      const {sheet} = sample({type: 'column', data});
      const [chart] = sheet.getCharts();
      expect(() => (chart.options = {...chart.options, title: 5})).to.throw('Chart: title must be an object, not 5');
      expect(chart.options.title).to.equal(undefined);
      chart.options = {...chart.options, title: 'New'};
      expect(chart.options.title).to.deep.equal({text: 'New'});
    });
  });

  it('can get another range', () => {
    const {sheet} = sample({type: 'column', data: 'A1:B4', title: 'Mine'});
    const [chart] = sheet.getCharts();
    expect(() => (chart.options = {...chart.options, data: 'A1:C9'})).to.throw('series[0].values does not go with data');
    chart.options = {...chart.options, series: undefined, data: 'A1:C9'};
    expect(chart.options.series.map(({values}) => values)).to.deep.equal(['B2:B9', 'C2:C9']);
    expect(chart.options.title).to.deep.equal({text: 'Mine'});
  });

  describe('with the rest of the workbook', () => {
    it('are listed and removed', async () => {
      const {workbook, sheet} = sample();
      const first = sheet.addChart({type: 'column', data: 'A1:C4', name: 'One'}, 'F2');
      const second = sheet.addChart({type: 'line', data: 'A1:C4'}, 'F20');
      expect(sheet.getCharts()).to.deep.equal([first, second]);
      expect([first.name, first.type]).to.deep.equal(['One', 'column']);
      sheet.removeChart(first);
      expect(sheet.getCharts()).to.deep.equal([second]);
      expect(chartsOn(await save(workbook), 'Data').map(groupsOf)).to.deep.equal([['lineChart', 'catAx', 'valAx']]);
    });

    it('give the same file twice', async () => {
      const {workbook} = sample({type: 'column', data: 'A1:C4'});
      const [first, second] = [await save(workbook), await save(workbook)];
      expect(first.names).to.deep.equal(second.names);
      first.names.forEach(name => expect(first.text(name), name).to.equal(second.text(name)));
    });

    it('come after pictures', async () => {
      const {workbook, sheet} = sample({type: 'column', data: 'A1:C4'});
      sheet.addImage(workbook.addImage({buffer: x.PNG, extension: 'png'}), 'A6:B9');
      const file = await save(workbook);
      expect(all(parse(file.text(file.drawingOf('Data'))), 'xdr:cNvPr').map(({attributes}) => attributes.id)).to.deep.equal(['1', '2']);
      expect(chartsOn(file, 'Data').length).to.equal(1);
    });

    it('follow a new name of their sheet, also in a chart of another one', async () => {
      const {workbook, sheet} = sample({type: 'column', data: 'A1:C4'});
      workbook.addWorksheet('Panel').addChart({type: 'line', series: [{values: 'data!B2:B4'}]}, 'A1');
      sheet.name = 'It\'s new';
      const file = await save(workbook);
      const cells = '\'It\'\'s new\'!$B$2:$B$4';
      expect(seriesOf(chartsOn(file, 'It\'s new')[0])[0].values).to.deep.equal([cells, [10, 20, 15]]);
      expect(seriesOf(chartsOn(file, 'Panel')[0])[0].values).to.deep.equal([cells, [10, 20, 15]]);
    });

    it('say #REF! when the sheet is gone, also if another gets its name', async () => {
      const {workbook, sheet} = sample();
      const panel = workbook.addWorksheet('Panel');
      const chart = panel.addChart({type: 'line', series: [{name: {formula: 'Data!B1'}, values: 'Data!B2:B4'}]}, 'A1');
      workbook.removeWorksheet(sheet.id);
      workbook.addWorksheet('Data').getCell('B2').value = 99;
      expect(chart.options.series[0].values).to.equal('#REF!');
      const [series] = seriesOf(chartsOn(await save(workbook), 'Panel')[0]);
      expect(series.values[0]).to.equal('#REF!');
      expect(series.name[0]).to.equal('#REF!');
    });

    it('go to a copy of the sheet and are about the cells of the copy', async () => {
      const {workbook, sheet} = sample({type: 'column', data: 'A1:C4'});
      const copy = workbook.addWorksheet('Copy');
      copy.model = {...sheet.model, name: 'Copy', id: copy.id};
      copy.getCell('B2').value = 11;
      const file = await save(workbook);
      expect(seriesOf(chartsOn(file, 'Data')[0])[0].values).to.deep.equal(['Data!$B$2:$B$4', [10, 20, 15]]);
      expect(seriesOf(chartsOn(file, 'Copy')[0])[0].values).to.deep.equal(['Copy!$B$2:$B$4', [11, 20, 15]]);
    });

    it('go to another workbook with the model', async () => {
      const {workbook, sheet} = sample();
      workbook.addWorksheet('Panel').addChart({type: 'line', series: [{values: 'Data!B2:B4'}]}, 'A1');
      const other = new ExcelJS.Workbook();
      other.model = workbook.model;
      sheet.name = 'Changed';
      expect(seriesOf(chartsOn(await save(other), 'Panel')[0])[0].values).to.deep.equal(['Data!$B$2:$B$4', [10, 20, 15]]);
    });

    it('stay in the file when it is read and written', async () => {
      const {workbook} = sample({type: 'column', data: 'A1:C4', title: 'Mine'});
      const [before] = chartsOn(await save(workbook), 'Data');
      const again = await load(await workbook.xlsx.writeBuffer());
      again.getWorksheet('Data').addChart({type: 'line', data: 'A1:C4', title: 'New'}, 'F20');
      const written = await save(again);
      const charts = chartsOn(written, 'Data');
      expect(charts.length).to.equal(2);
      expect(charts[0]).to.equal(before);
      expect(groupsOf(charts[1])).to.deep.equal(['lineChart', 'catAx', 'valAx']);
      const twice = await save(again);
      written.names.forEach(name => expect(twice.text(name), name).to.equal(written.text(name)));
    });

    it('come next to those of the file, after rows of it moved', async () => {
      const {workbook} = sample({type: 'column', data: 'A1:C4'});
      const again = await load(await workbook.xlsx.writeBuffer());
      const sheet = again.getWorksheet('Data');
      sheet.spliceRows(1, 0, [], []);
      sheet.addChart({type: 'line', data: 'A3:C6'}, 'F30');
      const written = await save(again);
      const [kept, added] = chartsOn(written, 'Data').map(seriesOf);
      expect(kept[0].values[0]).to.equal('Data!$B$4:$B$6');
      expect(added[0].values).to.deep.equal(['Data!$B$4:$B$6', [10, 20, 15]]);
      const twice = await save(again);
      written.names.forEach(name => expect(twice.text(name), name).to.equal(written.text(name)));
    });

    describe('when rows and columns come and go', () => {
      const about = chart => [chart.options.series.map(({name, categories, values}) => [name && name.formula, categories, values]), chart.range];
      const placesOf = ({tl, br}) => [tl.nativeCol, tl.nativeRow, br.nativeCol, br.nativeRow];

      it('follow their cells and move with them', async () => {
        const {workbook, sheet} = sample({type: 'column', data: 'A1:B4'});
        const panel = workbook.addWorksheet('Panel').addChart({type: 'line', series: [{values: 'Data!B2:B4'}]}, 'A1:H9');
        const [chart] = sheet.getCharts();
        sheet.insertRow(1, ['Report']);
        sheet.insertRow(4, ['Between', 12]);
        sheet.spliceColumns(1, 0, []);
        expect(about(chart)[0]).to.deep.equal([['C2', 'B3:B6', 'C3:C6']]);
        expect(placesOf(chart.range)).to.deep.equal([6, 2, 14, 19]);
        expect(about(panel)[0]).to.deep.equal([[undefined, undefined, 'Data!C3:C6']]);
        expect(placesOf(panel.range)).to.deep.equal([0, 0, 8, 9]);
        const file = await save(workbook);
        expect(seriesOf(chartsOn(file, 'Data')[0])[0].values).to.deep.equal(['Data!$C$3:$C$6', [10, 12, 20, 15]]);
        expect(seriesOf(chartsOn(file, 'Panel')[0])[0].values[0]).to.equal('Data!$C$3:$C$6');
      });

      it('get smaller, and say #REF! when all the cells are gone', async () => {
        const {workbook, sheet} = sample({type: 'column', data: 'A1:C4'});
        const [chart] = sheet.getCharts();
        sheet.spliceRows(3, 1);
        expect(about(chart)[0][0]).to.deep.equal(['B1', 'A2:A3', 'B2:B3']);
        sheet.spliceColumns(2, 1);
        expect(about(chart)[0]).to.deep.equal([['#REF!', 'A2:A3', '#REF!'], ['B1', 'A2:A3', 'B2:B3']]);
        await save(workbook);
      });

      it('stay whole columns and rows', async () => {
        const {workbook, sheet} = sample({type: 'column', data: 'A:B'});
        sheet.addChart({type: 'column', data: '1:2', seriesIn: 'rows'}, 'F20');
        sheet.spliceRows(3, 1);
        sheet.insertRow(3, ['New', 12]);
        sheet.spliceColumns(3, 1);
        const [columns, rows] = chartsOn(await save(workbook), 'Data').map(seriesOf);
        expect(columns[0].values).to.deep.equal(['Data!$B$2:$B$1048576', [10, 12, 15]]);
        expect(rows[0].values).to.deep.equal(['Data!$B$2:$XFD$2', [10]]);
      });

      it('stay when the rows are cleared and filled again', () => {
        const {sheet} = sample({type: 'column', data: 'A1:B4'}, 'F2:M18');
        const [chart] = sheet.getCharts();
        sheet.spliceRows(2, sheet.rowCount - 1);
        for (let i = 0; i < 5; i++) sheet.addRow([`Day ${i}`, i]);
        expect(about(chart)[0]).to.deep.equal([['B1', 'A2:A4', 'B2:B4']]);
        expect(placesOf(chart.range)).to.deep.equal([5, 1, 13, 18]);
      });

      it('stay with values that take the place of others', () => {
        const {sheet} = sample({type: 'column', data: 'A1:B4'});
        sheet.spliceRows(2, 3, ['x', 1], ['y', 2], ['z', 3]);
        expect(about(sheet.getCharts()[0])[0]).to.deep.equal([['B1', 'A2:A4', 'B2:B4']]);
      });

      // rows of 20 pixels, and one of 80 that comes or goes. The chart starts in the middle of row 4
      const start = {nativeCol: 5, nativeColOff: 0, nativeRow: 3, nativeRowOff: 95250};
      const PLACES = {
        br: {tl: start, br: {nativeCol: 9, nativeColOff: 0, nativeRow: 8, nativeRowOff: 95250}},
        ext: {tl: start, ext: {width: 256, height: 100}},
      };
      const CHANGES = {
        'a row that comes above it': sheet => sheet.insertRow(2, ['New', 1]),
        'a row that comes in it': sheet => sheet.insertRow(6, ['New', 1]),
        'a tall row that is copied above it': sheet => sheet.duplicateRow(2, 1, true),
        'a tall row that goes above it': sheet => sheet.spliceRows(2, 1),
        'the row that it starts in': sheet => sheet.spliceRows(4, 1),
        'two rows in it': sheet => sheet.spliceRows(6, 2),
      };
      // [first row, pixels in it, last row, pixels in it] in the file. An anchor of one cell has no end
      const EXPECTED = {
        'a row that comes above it': {
          twoCell: {br: [4, 10, 9, 10], ext: [4, 10, 9, 10]},
          oneCell: {br: [4, 10, 9, 10], ext: [4, 10]},
          absolute: {br: [3, 10, 8, 10], ext: [3, 10, 8, 10]},
        },
        'a tall row that is copied above it': {
          twoCell: {br: [4, 10, 9, 10], ext: [4, 10, 9, 10]},
          oneCell: {br: [4, 10, 9, 10], ext: [4, 10]},
          absolute: {br: [2, 30, 5, 10], ext: [2, 30, 5, 10]},
        },
        'a row that comes in it': {
          twoCell: {br: [3, 10, 9, 10], ext: [3, 10, 9, 10]},
          oneCell: {br: [3, 10, 8, 10], ext: [3, 10]},
          absolute: {br: [3, 10, 8, 10], ext: [3, 10, 8, 10]},
        },
        'a tall row that goes above it': {
          twoCell: {br: [2, 10, 7, 10], ext: [2, 10, 7, 10]},
          oneCell: {br: [2, 10, 7, 10], ext: [2, 10]},
          absolute: {br: [6, 10, 11, 10], ext: [6, 10, 11, 10]},
        },
        'the row that it starts in': {
          twoCell: {br: [3, 0, 7, 10], ext: [3, 0, 7, 10]},
          oneCell: {br: [3, 0, 8, 0], ext: [3, 0]},
          absolute: {br: [3, 10, 8, 10], ext: [3, 10, 8, 10]},
        },
        'two rows in it': {
          twoCell: {br: [3, 10, 6, 10], ext: [3, 10, 6, 10]},
          oneCell: {br: [3, 10, 8, 10], ext: [3, 10]},
          absolute: {br: [3, 10, 8, 10], ext: [3, 10, 8, 10]},
        },
      };
      Object.keys(CHANGES).forEach(name =>
        ['twoCell', 'oneCell', 'absolute'].forEach(editAs =>
          Object.keys(PLACES).forEach(end =>
            it(`are where ${editAs} says, with ${end}, after ${name}`, async () => {
              const range = {...PLACES[end], editAs};
              const {workbook, sheet} = sample();
              for (let i = 5; i <= 14; i++) sheet.addRow([`Day ${i}`, i]);
              if (name.startsWith('a tall')) sheet.getRow(2).height = 60;
              const chart = sheet.addChart({type: 'column', data: 'A1:B14'}, range);
              sheet.addImage(workbook.addImage({buffer: x.PNG, extension: 'png'}), range);
              CHANGES[name](sheet);
              // the same as a picture in the same place
              const [picture] = sheet.getImages();
              const place = ({tl, br, ext}) => [tl.model, br && br.model, ext];
              expect(place(chart.range)).to.deep.equal(place(picture.range));

              const file = await save(workbook);
              const anchors = parse(file.text(file.drawingOf('Data'))).children;
              const found = anchors.map(anchor =>
                ['xdr:from', 'xdr:to'].flatMap(corner =>
                  own(anchor, corner).flatMap(node => [
                    Number(own(node, 'xdr:row')[0].text),
                    Number(own(node, 'xdr:rowOff')[0].text) / 9525,
                  ])
                )
              );
              const expected = EXPECTED[name][editAs][end];
              expect(found).to.deep.equal([expected, expected]);
            })
          )
        )
      );
    });

    it('leave a file without charts as it was', async () => {
      const file = await save(sample().workbook);
      expect(file.names.filter(name => /chart|drawing/.test(name))).to.deep.equal([]);
      expect(sample().sheet.model.charts).to.equal(undefined);
    });
  });

  describe('of the streaming writer', () => {
    const rows = [['Month', 'Sales', 'Costs'], ['Jan', 10, 7], ['Feb', 20, 8], ['Mar', 15, 9]];
    const write = async edit => checked(await streamOut(edit));

    it('keep the values of the rows that come after them', async () => {
      const chart = {type: 'column', data: 'A1:C4', title: 'Mine'};
      const file = await write(sheet => {
        sheet.addChart(chart, RANGE);
        rows.forEach(row => sheet.addRow(row).commit());
      });
      const {workbook, sheet} = sample();
      sheet.name = 'S';
      sheet.addChart(chart, RANGE);
      const normal = await save(workbook);
      expect(chartsOn(file, 'S')).to.deep.equal(chartsOn(normal, 'S'));
      expect(file.text(file.drawingOf('S'))).to.equal(normal.text(normal.drawingOf('S')));
    });

    it('have no values of rows that are already written', async () => {
      const file = await write(sheet => {
        rows.forEach(row => sheet.addRow(row).commit());
        sheet.addChart({type: 'column', data: 'A1:C4'}, RANGE);
      });
      expect(seriesOf(chartsOn(file, 'S')[0])[0]).to.deep.equal({
        name: ['S!$B$1', undefined],
        categories: ['S!$A$2:$A$4', undefined],
        values: ['S!$B$2:$B$4', undefined],
      });
    });

    it('have the values of rows that wait', async () => {
      const file = await write(sheet => {
        rows.forEach(row => sheet.addRow(row));
        sheet.addChart({type: 'column', data: 'A1:C4'}, RANGE);
      });
      expect(seriesOf(chartsOn(file, 'S')[0])[1].values[1]).to.deep.equal([7, 8, 9]);
    });

    it('can be about sheets that come later, and in a sheet without rows', async () => {
      const file = await write((panel, workbook) => {
        panel.addChart({type: 'line', data: '\'All data\'!A:B'}, 'A1');
        panel.commit();
        const sheet = workbook.addWorksheet('All data');
        rows.forEach(row => sheet.addRow(row).commit());
        sheet.addRow([]).commit();
        sheet.addChart({type: 'line', data: 'A1:B4'}, 'F2');
      });
      expect(seriesOf(chartsOn(file, 'S')[0])[0].values[1].slice(0, 3)).to.deep.equal([10, 20, 15]);
      expect(chartsOn(file, 'All data').length).to.equal(1);
    });

    it('go with notes, links and a background', async () => {
      const file = await write((sheet, workbook) => {
        const id = workbook.addImage({buffer: x.PNG, extension: 'png'});
        sheet.addChart({type: 'column', data: 'A1:C4'}, RANGE);
        rows.forEach(row => sheet.addRow(row));
        sheet.getCell('A1').note = 'A note';
        sheet.getCell('A2').value = {text: 'Jan', hyperlink: 'https://example.com'};
        sheet.addBackgroundImage(id);
      });
      expect(chartsOn(file, 'S').length).to.equal(1);
    });

    it('are about a sheet that must come, and not about tables', async () => {
      let message;
      await streamOut(sheet => sheet.addChart({type: 'column', data: 'Other!A1:C4'}, RANGE)).catch(error => {
        ({message} = error);
      });
      expect(message).to.contain('a chart of the sheet \'S\' uses the sheet \'Other\'');
      await streamOut(sheet => {
        expect(() => sheet.addChart({type: 'column', data: 'Sales'}, RANGE)).to.throw('uses \'Sales\'');
        expect(sheet.getCharts()).to.deep.equal([]);
        sheet.commit();
        expect(() => sheet.addChart({type: 'column', data: 'A1:B2'}, RANGE)).to.throw('is committed');
      });
    });

    it('can be removed', async () => {
      const file = await write(sheet => {
        const chart = sheet.addChart({type: 'column', data: 'A1:C4'}, RANGE);
        sheet.removeChart(chart);
        sheet.addRow([1]);
      });
      expect(file.names.filter(name => /chart|drawing/.test(name))).to.deep.equal([]);
    });
  });
});
