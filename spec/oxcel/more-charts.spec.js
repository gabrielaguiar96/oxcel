// Bubble, radar and stock charts, trendlines, error bars, chart sheets, and the charts of a file
const {ExcelJS, load, streamOut} = require('./files');
const {parse, all, own, value} = require('./chart-rules');
const {RANGE, checked, save, chartsOn, dataOf, seriesOf, groupsOf, sample, xmlOf} = require('./chart-files');
const x = require('./package');

const PRICES = [
  ['Day', 'Volume', 'Open', 'High', 'Low', 'Close'],
  ['Mon', 1000, 10, 14, 9, 12],
  ['Tue', 1500, 12, 13, 8, 9],
  ['Wed', 1200, 9, 11, 7, 10],
];
const POINTS = [['X', 'North', 'Size', 'South', 'Size'], [1, 10, 5, 7, 1], [2, 20, 6, 8, 2], [3, 15, 7, 9, 3]];
const names = node => node.children.map(({name}) => name);
const failure = (options, rows) => {
  try {
    sample(options, RANGE, rows);
  } catch (error) {
    return error.message;
  }
  return undefined;
};

describe('more charts by code', () => {
  describe('a bubble chart', () => {
    it('has X in the first column, and then the values and the sizes of each series', async () => {
      const xml = await xmlOf({type: 'bubble', data: 'A1:E4', bubbleScale: 50}, RANGE, POINTS);
      expect(groupsOf(xml)).to.deep.equal(['bubbleChart', 'valAx', 'valAx']);
      const categories = ['Data!$A$2:$A$4', [1, 2, 3]];
      expect(seriesOf(xml)).to.deep.equal([
        {name: ['Data!$B$1', ['North']], categories, values: ['Data!$B$2:$B$4', [10, 20, 15]]},
        {name: ['Data!$D$1', ['South']], categories, values: ['Data!$D$2:$D$4', [7, 8, 9]]},
      ]);
      const [group] = all(parse(xml), 'bubbleChart');
      expect(own(group, 'ser').map(series => dataOf(series, 'bubbleSize'))).to.deep.equal([
        ['Data!$C$2:$C$4', [5, 6, 7]],
        ['Data!$E$2:$E$4', [1, 2, 3]],
      ]);
      expect(value(group, 'bubbleScale')).to.equal('50');
    });

    it('can have series and labels with the size', async () => {
      const series = [{name: 'A', categories: 'A2:A4', values: 'B2:B4', sizes: 'C2:C4', labels: {size: true}}];
      const xml = await xmlOf({type: 'bubble', series}, RANGE, POINTS);
      const [labels] = all(parse(xml), 'dLbls');
      expect(['showVal', 'showBubbleSize'].map(name => value(labels, name))).to.deep.equal(['0', '1']);
    });
  });

  it('a radar chart has lines, points or areas', async () => {
    for (const [radarStyle, style, symbol] of [[undefined, 'marker', 'none'], ['standard', 'marker', 'none'], ['marker', 'marker', 'circle'], ['filled', 'filled', undefined]]) {
      const xml = await xmlOf({type: 'radar', data: 'A1:C4', radarStyle});
      expect(groupsOf(xml)).to.deep.equal(['radarChart', 'catAx', 'valAx']);
      const [group] = all(parse(xml), 'radarChart');
      expect(value(group, 'radarStyle')).to.equal(style);
      const [marker] = own(own(group, 'ser')[0], 'marker');
      expect(marker && value(marker, 'symbol')).to.equal(symbol);
    }
  });

  describe('a stock chart', () => {
    it('has three series, or four with a body', async () => {
      const three = ['D', 'E', 'F'].map(column => ({name: {formula: `${column}1`}, categories: 'A2:A4', values: `${column}2:${column}4`}));
      const [closed] = all(parse(await xmlOf({type: 'stock', series: three}, RANGE, PRICES)), 'stockChart');
      expect(names(closed)).to.deep.equal(['ser', 'ser', 'ser', 'hiLowLines', 'axId', 'axId']);
      const open = {name: 'Open', categories: 'A2:A4', values: 'C2:C4'};
      const [whole] = all(parse(await xmlOf({type: 'stock', series: [open, ...three]}, RANGE, PRICES)), 'stockChart');
      expect(names(whole)).to.include.members(['hiLowLines', 'upDownBars']);
    });

    it('can have the volume as columns on the other axis', async () => {
      const side = {axis: 'secondary'};
      const xml = await xmlOf({type: 'stock', data: 'A1:F4', series: [{type: 'column'}, side, side, side, side]}, RANGE, PRICES);
      expect(groupsOf(xml)).to.deep.equal(['barChart', 'stockChart', 'catAx', 'valAx', 'catAx', 'valAx']);
    });

    it('about a table has its number of series checked when it is written', async () => {
      const table = (type, count) => {
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('S');
        const columns = PRICES[0].slice(0, count + 1).map(name => ({name}));
        sheet.addTable({name: 'Prices', ref: 'A1', columns, rows: PRICES.slice(1).map(row => row.slice(0, count + 1))});
        sheet.addChart({type, data: 'Prices'}, 'H2');
        return save(workbook).then(() => undefined, ({message}) => message);
      };
      expect(await table('stock', 4)).to.equal(undefined);
      expect(await table('stock', 5)).to.contain('a chart of the sheet \'S\' is about a table, and its series of the type \'stock\' must be');
      expect(await table('pie', 1)).to.equal(undefined);
      expect(await table('pie', 2)).to.contain('its series of a chart of the type \'pie\' can only be one');
    });
  });

  it('about a table can have types and axes of their own, and a wrong mix is an error of the write', async () => {
    const side = {axis: 'secondary'};
    const write = async (series, type = 'stock') => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('S');
      sheet.addTable({name: 'Prices', ref: 'A1', columns: PRICES[0].map(name => ({name})), rows: PRICES.slice(1)});
      sheet.addChart({type, data: 'Prices', series}, 'H2');
      return groupsOf(chartsOn(await save(workbook), 'S')[0]);
    };
    const failed = (...args) => write(...args).then(() => undefined, ({message}) => message);
    expect((await write([{type: 'column'}, side, side, side, side])).slice(0, 2)).to.deep.equal(['barChart', 'stockChart']);
    expect((await write([{type: 'column'}, side], 'line')).slice(0, 3)).to.deep.equal(['barChart', 'lineChart', 'lineChart']);
    const about = 'a chart of the sheet \'S\' is about a table, and its series ';
    expect(await failed([{type: 'column'}])).to.contain(`${about}with the types 'column' and 'stock' need axes of their own`);
    expect(await failed([{type: 'pie'}], 'line')).to.contain(`${about}cannot have the types 'pie' and 'line'`);
    expect(await failed([side, side, side, side, side], 'line')).to.contain(`${about}needs one that is not on axis: 'secondary'`);
  });

  describe('a trendline', () => {
    const lineOf = async trendline =>
      all(parse(await xmlOf({type: 'line', data: 'A1:B4', series: [{color: '#C00000', trendline}]})), 'trendline')[0];

    it('is of one of six types', async () => {
      const types = {linear: 'linear', exponential: 'exp', logarithmic: 'log', power: 'power', polynomial: 'poly', movingAverage: 'movingAvg'};
      for (const type of Object.keys(types)) expect(value(await lineOf({type}), 'trendlineType')).to.equal(types[type]);
      expect(value(await lineOf({type: 'polynomial', order: 3}), 'order')).to.equal('3');
      expect(value(await lineOf({type: 'movingAverage', period: 4}), 'period')).to.equal('4');
    });

    it('goes on, and says what it is', async () => {
      const found = await lineOf({type: 'linear', name: 'Trend', forward: 2, backward: 0.5, intercept: 0, equation: true, rSquared: true});
      expect(['forward', 'backward', 'intercept', 'dispEq', 'dispRSqr'].map(name => value(found, name))).to.deep.equal(['2', '0.5', '0', '1', '1']);
      expect(own(found, 'name')[0].text).to.equal('Trend');
      expect(all(found, 'a:srgbClr')[0].attributes.val).to.equal('C00000');
    });
  });

  describe('error bars', () => {
    const barsOf = async (type, series) => {
      const options = {type, series: [{categories: 'B2:B4', values: 'C2:C4', ...series}]};
      return all(parse(await xmlOf(options)), 'errBars');
    };

    it('have a value, or that of the series', async () => {
      const kinds = {fixed: 'fixedVal', percentage: 'percentage', standardDeviation: 'stdDev'};
      for (const type of Object.keys(kinds)) {
        const [bars] = await barsOf('column', {errorBars: {type, value: 5, direction: 'plus', endCap: false}});
        expect(['errDir', 'errBarType', 'errValType', 'noEndCap', 'val'].map(name => value(bars, name))).to.deep.equal([undefined, 'plus', kinds[type], '1', '5']);
      }
      const [bars] = await barsOf('column', {errorBars: {type: 'standardError'}});
      expect(value(bars, 'errValType')).to.equal('stdErr');
    });

    it('can be of cells', async () => {
      const [bars] = await barsOf('line', {errorBars: {type: 'custom', plus: 'B2:B4', minus: 'C2:C4'}});
      expect([dataOf(bars, 'plus'), dataOf(bars, 'minus')]).to.deep.equal([['Data!$B$2:$B$4', [10, 20, 15]], ['Data!$C$2:$C$4', [7, 8, 9]]]);
    });

    it('of a scatter are of X too', async () => {
      const fixed = {type: 'fixed', value: 1};
      const bars = await barsOf('scatter', {errorBars: fixed, xErrorBars: fixed});
      expect(bars.map(one => value(one, 'errDir'))).to.deep.equal(['x', 'y']);
    });

    it('follow their cells', async () => {
      const {workbook, sheet} = sample({type: 'column', series: [{values: 'B2:B4', errorBars: {type: 'custom', direction: 'plus', plus: 'C2:C4'}}]});
      sheet.insertRow(1, []);
      sheet.name = 'Now';
      const [bars] = all(parse(chartsOn(await save(workbook), 'Now')[0]), 'errBars');
      expect(dataOf(bars, 'plus')).to.deep.equal(['Now!$C$3:$C$5', [7, 8, 9]]);
    });
  });

  describe('a mistake', () => {
    const data = 'A1:C4';
    const one = 'A1:B4';
    const trend = (trendline, more) => ({type: 'line', data: one, series: [{trendline}], ...more});
    const bars = (errorBars, type = 'line') => ({type, data: one, series: [{errorBars}]});
    [
      [{type: 'bubble', data: one}, 'data needs a column with X, and then two for each series'],
      [{type: 'bubble', series: [{categories: 'A2:A4', values: 'B2:B4'}]}, 'series[0].sizes is missing'],
      [{type: 'bubble', series: [{sizes: 'A2:A4', values: 'B2:B4'}]}, 'series[0].categories is missing'],
      [{type: 'bubble', data, bubbleScale: 301}, 'bubbleScale must be a whole number from 0 to 300'],
      [{type: 'line', data, bubbleScale: 50}, 'bubbleScale is not for a chart of the type \'line\''],
      [{type: 'line', data, labels: {size: true}}, 'labels.size is not for a chart of the type \'line\''],
      [{type: 'line', data, series: [{sizes: 'A2:A4'}]}, 'series[0].sizes is not for a chart of the type \'line\''],
      [{type: 'radar', data, radarStyle: 'round'}, 'radarStyle must be one of'],
      [{type: 'radar', data, xAxis: {title: 'X'}}, 'xAxis.title is not for a chart of the type \'radar\''],
      [{type: 'radar', data, xAxis: {min: 1}}, 'xAxis.min is not for a chart of the type \'radar\''],
      [{type: 'radar', data, series: [{type: 'line'}]}, 'series cannot have the types'],
      [{type: 'stock', data}, 'series of the type \'stock\' must be three'],
      [{type: 'stock', data: 'A1:D4', series: [{axis: 'secondary'}]}, 'series of the type \'stock\' must be on the same axis'],
      [{type: 'stock', data: 'A1:E4', series: [{type: 'column'}]}, 'series with the types \'column\' and \'stock\' need axes of their own'],
      [trend({}), 'series[0].trendline.type is missing'],
      [trend({type: 'cubic'}), 'series[0].trendline.type must be one of'],
      [trend({type: 'linear', order: 2}), 'series[0].trendline.order is only for the type \'polynomial\''],
      [trend({type: 'polynomial', order: 7}), 'series[0].trendline.order must be a whole number from 2 to 6'],
      [trend({type: 'linear', period: 2}), 'series[0].trendline.period is only for the type \'movingAverage\''],
      [trend({type: 'movingAverage', equation: true}), 'series[0].trendline.equation is not for the type \'movingAverage\''],
      [trend({type: 'power', intercept: 1}), 'series[0].trendline.intercept is not for the type \'power\''],
      [trend({type: 'exponential', intercept: 0}), 'series[0].trendline.intercept must be more than 0'],
      [trend({type: 'linear'}, {grouping: 'stacked'}), 'series[0].trendline is not for series on top of each other'],
      [trend({type: 'linear'}, {type: 'pie'}), 'series[0].trendline is not for a chart of the type \'pie\''],
      [bars({}), 'series[0].errorBars.type is missing'],
      [bars({type: 'fixed'}), 'series[0].errorBars.value is missing'],
      [bars({type: 'standardError', value: 1}), 'series[0].errorBars.value is not for the type \'standardError\''],
      [bars({type: 'custom', plus: 'B2:B4'}), 'series[0].errorBars.minus is missing'],
      [bars({type: 'fixed', value: 1, plus: 'B2:B4'}), 'series[0].errorBars.plus is only for the type \'custom\''],
      [bars({type: 'fixed', value: 1}, 'radar'), 'series[0].errorBars is not for a chart of the type \'radar\''],
      [{type: 'line', data: one, series: [{xErrorBars: {type: 'fixed', value: 1}}]}, 'series[0].xErrorBars is not for a chart of the type \'line\''],
    ].forEach(([options, message]) =>
      it(`says: ${message}`, () => {
        const text = failure(options);
        expect(text).to.be.a('string');
        expect(text.startsWith(`Chart: ${message}`), text).to.equal(true);
      })
    );
  });

  it('the streaming writer makes the same', async () => {
    const charts = [
      [{type: 'stock', data: 'A1:F4', series: [{type: 'column'}, ...new Array(4).fill({axis: 'secondary'})]}, PRICES],
      [{type: 'bubble', data: 'A1:E4'}, POINTS],
      [{type: 'radar', data: 'A1:C4', radarStyle: 'filled'}, POINTS],
      [{type: 'scatter', data: 'A1:B4', series: [{trendline: {type: 'linear'}, errorBars: {type: 'custom', plus: 'C2:C4', minus: 'D2:D4'}}]}, POINTS],
    ];
    for (const [options, rows] of charts) {
      const file = await checked(
        await streamOut(sheet => {
          sheet.addChart(options, RANGE);
          rows.forEach(row => sheet.addRow(row).commit());
        })
      );
      const {workbook, sheet} = sample(options, RANGE, rows);
      sheet.name = 'S';
      expect(chartsOn(file, 'S')).to.deep.equal(chartsOn(await save(workbook), 'S'));
    }
  });

  describe('a chart sheet', () => {
    const options = {type: 'area', data: 'Data!A1:C4', title: 'All'};
    const sheetsOf = file => file.sheets.map(({name}) => name);
    // the XML of the chart of a chart sheet
    const chartOf = (file, name) => {
      const {part} = file.sheets.find(sheet => sheet.name === name);
      return chartsOn({text: file.text, rels: file.rels, drawingOf: () => Object.values(file.rels[part])[0].part})[0];
    };
    const book = (more = {}) => {
      const {workbook, sheet} = sample();
      const chartsheet = workbook.addChartsheet('Panel', options, more);
      workbook.addWorksheet('Last');
      return {workbook, sheet, chartsheet};
    };

    it('is where it was added', async () => {
      const {workbook, chartsheet} = book({state: 'hidden', properties: {tabColor: '#C00000'}});
      expect(workbook.chartsheets).to.deep.equal([chartsheet]);
      expect([chartsheet.name, chartsheet.state, chartsheet.chart.type]).to.deep.equal(['Panel', 'hidden', 'area']);
      expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['Data', 'Last']);
      const file = await save(workbook);
      expect(sheetsOf(file)).to.deep.equal(['Data', 'Panel', 'Last']);
      const {part} = file.sheets[1];
      expect(part).to.match(/^xl\/chartsheets\//);
      expect(file.text(part)).to.contain('<tabColor rgb="FFC00000"/>');
      expect(file.text('xl/workbook.xml')).to.match(/name="Panel"[^>]*state="hidden"/);
      expect(seriesOf(chartOf(file, 'Panel'))[0].values).to.deep.equal(['Data!$B$2:$B$4', [10, 20, 15]]);
    });

    it('can be the first or the only thing with a chart, and a file is the same twice', async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addChartsheet('First', {type: 'column', data: 'Data!A1:B2'});
      workbook.addWorksheet('Data').addRows([['A', 'B'], ['x', 1]]);
      const [one, two] = [await save(workbook), await save(workbook)];
      expect(sheetsOf(one)).to.deep.equal(['First', 'Data']);
      expect(one.names).to.deep.equal(two.names);
      one.names.forEach(name => expect(one.text(name), name).to.equal(two.text(name)));
    });

    it('follows the sheets and their cells', async () => {
      const {workbook, sheet, chartsheet} = book();
      sheet.name = 'It\'s now';
      sheet.insertRow(1, []);
      chartsheet.name = 'Other';
      chartsheet.chart.options = {...chartsheet.chart.options, title: 'New'};
      const file = await save(workbook);
      expect(sheetsOf(file)).to.deep.equal(['It\'s now', 'Other', 'Last']);
      expect(seriesOf(chartOf(file, 'Other'))[0].values[0]).to.equal('\'It\'\'s now\'!$B$3:$B$5');
      workbook.removeWorksheet(sheet.id);
      const lost = await save(workbook);
      expect(sheetsOf(lost)).to.deep.equal(['Other', 'Last']);
      expect(seriesOf(chartOf(lost, 'Other'))[0].values[0]).to.equal('#REF!');
    });

    it('can be removed, and copied with the workbook', async () => {
      const {workbook, chartsheet} = book();
      const copy = new ExcelJS.Workbook();
      copy.model = workbook.model;
      workbook.removeChartsheet(chartsheet);
      expect(sheetsOf(await save(workbook))).to.deep.equal(['Data', 'Last']);
      expect(workbook.model.chartsheets).to.equal(undefined);
      expect(sheetsOf(await save(copy))).to.deep.equal(['Data', 'Panel', 'Last']);
    });

    it('goes with those of a file and with charts in the sheets', async () => {
      const {workbook, sheet} = book();
      sheet.addChart({type: 'line', data: 'A1:B4'}, RANGE);
      const again = await load(await workbook.xlsx.writeBuffer());
      again.addChartsheet('Second', {type: 'pie', data: 'Data!A1:B4'});
      again.getWorksheet('Data').addChart({type: 'bar', data: 'A1:B4'}, 'F20');
      const file = await save(again);
      expect(sheetsOf(file)).to.deep.equal(['Data', 'Panel', 'Last', 'Second']);
      expect(groupsOf(chartOf(file, 'Panel'))[0]).to.equal('areaChart');
      expect(groupsOf(chartOf(file, 'Second'))[0]).to.equal('pieChart');
      expect(chartsOn(file, 'Data').map(xml => groupsOf(xml)[0]).sort()).to.deep.equal(['barChart', 'lineChart']);
    });

    it('cannot have the name of one of the file', async () => {
      const {workbook} = book();
      const again = await load(await workbook.xlsx.writeBuffer());
      expect(() => again.addChartsheet('panel', options)).to.throw('Worksheet name already exists: panel');
      const other = again.addChartsheet('Other', options);
      expect(() => (other.name = 'Panel')).to.throw('Worksheet name already exists: Panel');
      // the names of the file before are gone
      await again.xlsx.load(await sample().workbook.xlsx.writeBuffer());
      again.addChartsheet('Panel', options);
      expect(sheetsOf(await save(again))).to.deep.equal(['Data', 'Panel']);
    });

    it('leaves the names of a sheet after it at their sheet', async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addChartsheet('First', options);
      const sheet = workbook.addWorksheet('Data');
      sheet.addRows([['A', 'B', 'C'], ['x', 1, 2]]);
      sheet.autoFilter = 'A1:C2';
      sheet.pageSetup.printArea = 'A1:C2';
      const xml = (await save(workbook)).text('xl/workbook.xml');
      expect(xml.match(/localSheetId="\d"/g)).to.deep.equal(['localSheetId="1"', 'localSheetId="1"']);
      const [again] = (await load(await workbook.xlsx.writeBuffer())).worksheets;
      expect([again.name, again.pageSetup.printArea]).to.deep.equal(['Data', 'A1:C2']);
    });

    it('says what is wrong with it', () => {
      const {workbook} = book();
      const add = (...args) => () => workbook.addChartsheet(...args);
      expect(add('data', options)).to.throw('Worksheet name already exists: data');
      expect(add('PANEL', options)).to.throw('Worksheet name already exists: PANEL');
      expect(add('a/b', options)).to.throw('cannot include any of the following characters');
      expect(add('X', {type: 'line', data: 'A1:B4'})).to.throw('Chart: data needs the name of the sheet');
      expect(add('X', options, {state: 'gone'})).to.throw('Chart: options.state must be one of');
      expect(add('X', options, {tabColor: 'FFC00000'})).to.throw('Chart: options.tabColor is not an option');
      expect(add('X', options, {properties: {tabColor: 'red'}})).to.throw('Chart: options.properties.tabColor must be a color');
      expect(() => (workbook.chartsheets[0].state = 'gone')).to.throw('Chart: options.state must be one of');
      expect(() => new ExcelJS.stream.xlsx.WorkbookWriter({}).addChartsheet('X', options)).to.throw('has no chart sheets');
      expect(() => workbook.addWorksheet('Panel')).to.throw('Worksheet name already exists: Panel');
      expect(workbook.chartsheets.length).to.equal(1);
    });
  });

  describe('those of a file', () => {
    const open = async (content, {parts = {}, drawingRels = {rId1: ['chart', '../charts/chart1.xml']}, more = []} = {}) =>
      load(
        await x.build({
          sheets: [{name: 'Data', drawing: '../drawings/drawing1.xml'}, {name: 'Other'}, ...more],
          parts: {
            'xl/drawings/drawing1.xml': [x.drawing(content), x.types.drawing],
            'xl/drawings/_rels/drawing1.xml.rels': x.rels(drawingRels),
            'xl/charts/chart1.xml': [x.chart({title: 'Sales &amp; costs'}), x.types.chart],
            ...parts,
          },
        })
      );
    const usual = x.anchor([4, 2], x.chartFrame(2, 'rId1', 'My &quot;chart&quot;'));
    const SERIES = [{type: 'column', name: {formula: 'B1'}, categories: 'A2:A4', values: 'B2:B4'}];

    it('are in getCharts, and say what they are about', async () => {
      const workbook = await open(usual);
      const sheet = workbook.getWorksheet('Data');
      const [chart, ...others] = sheet.getCharts();
      expect(others).to.deep.equal([]);
      expect(sheet.getCharts()[0]).to.equal(chart);
      expect(chart.worksheet).to.equal(sheet);
      expect([chart.isFromFile, chart.name, chart.type, chart.title]).to.deep.equal([true, 'My "chart"', 'column', 'Sales & costs']);
      expect(chart.series).to.deep.equal(SERIES);
      const {tl, br, editAs} = chart.range;
      expect([tl.col, tl.row, br.col, br.row, editAs]).to.deep.equal([4, 2, 9, 14, 'oneCell']);
      expect(workbook.getWorksheet('Other').getCharts()).to.deep.equal([]);
    });

    it('come before those of addChart, that are not from a file', async () => {
      const workbook = await open(usual);
      const sheet = workbook.getWorksheet('Data');
      const mine = sheet.addChart({type: 'line', data: 'A1:B4'}, 'F20');
      const [first, second] = sheet.getCharts();
      expect([first.isFromFile, second.isFromFile]).to.deep.equal([true, false]);
      expect(second).to.equal(mine);
      const again = (await load(await workbook.xlsx.writeBuffer())).getWorksheet('Data');
      expect(again.getCharts().map(({type, isFromFile}) => [type, isFromFile])).to.deep.equal([['column', true], ['line', true]]);
    });

    it('can only be read', async () => {
      const workbook = await open(usual);
      const sheet = workbook.getWorksheet('Data');
      const [chart] = sheet.getCharts();
      const message = 'Chart: this one came with the file, and it can only be read';
      expect(() => sheet.removeChart(chart)).to.throw(message);
      ['options', 'title', 'type', 'name', 'series', 'range'].forEach(name => {
        expect(() => (chart[name] = {}), name).to.throw(message);
      });
      expect([chart.range, chart.range.tl, chart.range.br].every(Object.isFrozen)).to.equal(true);
      expect(sheet.getCharts()).to.deep.equal([chart]);
    });

    it('follow the names of the sheets and the cells', async () => {
      const workbook = await open(usual);
      const [data, other] = workbook.worksheets;
      const [chart] = data.getCharts();
      data.insertRow(1, ['Report']);
      data.spliceColumns(1, 0, []);
      data.name = 'It\'s new';
      expect(chart.series).to.deep.equal([{type: 'column', name: {formula: 'C2'}, categories: 'B3:B5', values: 'C3:C5'}]);
      expect([chart.range.tl.col, chart.range.tl.row]).to.deep.equal([5, 3]);
      // and that is what the next file has
      const again = (await load(await workbook.xlsx.writeBuffer())).getWorksheet('It\'s new').getCharts()[0];
      expect(again.series).to.deep.equal(chart.series);
      expect(again.range.tl.model).to.deep.equal(chart.range.tl.model);
      // a copy is about itself
      other.model = {...data.model, id: other.id, name: 'Copy'};
      expect(other.getCharts()[0].series).to.deep.equal(chart.series);
      expect(other.getCharts()[0].worksheet).to.equal(other);
    });

    it('about another sheet have its name, and #REF! if it is gone', async () => {
      const workbook = await open(usual, {parts: {'xl/charts/chart1.xml': [x.chart({sheet: 'Other'}), x.types.chart]}});
      const [chart] = workbook.getWorksheet('Data').getCharts();
      expect(chart.series[0].values).to.equal('Other!B2:B4');
      workbook.getWorksheet('Other').name = 'My sheet';
      expect(chart.series[0].values).to.equal('\'My sheet\'!B2:B4');
      workbook.removeWorksheet('My sheet');
      expect(chart.series[0].values).to.equal('#REF!');
    });

    it('can be in a group, new ones, of one cell, at no cell, and on a file that says nothing', async () => {
      const frame = x.chartFrame(5, 'rId1', 'Free');
      const size = '<xdr:ext cx="4572000" cy="2743200"/>';
      const workbook = await open(
        [
          x.anchor([0, 0], x.group(9, x.chartFrame(2, 'rId1', 'One') + x.chartFrame(3, 'rId3', 'Two'))),
          x.anchor([0, 20], x.chartExFrame(4, 'rId2')),
          `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>${size}${x.chartFrame(6, 'rId1', 'Sized')}<xdr:clientData/></xdr:oneCellAnchor>`,
          `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/>${size}${frame}<xdr:clientData/></xdr:absoluteAnchor>`,
        ].join(''),
        {
          drawingRels: {
            rId1: ['chart', '../charts/chart1.xml'],
            rId2: ['chartEx', '../charts/chartEx1.xml'],
            rId3: ['chart', '../charts/chart2.xml'],
          },
          parts: {
            'xl/charts/chart2.xml': [`${x.HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>`, x.types.chart],
            'xl/charts/chartEx1.xml': [x.chartEx(), x.types.chartEx],
          },
        }
      );
      const charts = workbook.getWorksheet('Data').getCharts();
      expect(charts.map(({name, type}) => [name, type])).to.deep.equal([
        ['One', 'column'],
        ['Two', undefined],
        ['Chart 4', 'waterfall'],
        ['Sized', 'column'],
        ['Free', 'column'],
      ]);
      expect(charts[1].series).to.deep.equal([]);
      expect(charts[2].series).to.deep.equal([{type: 'waterfall', values: 'B2:B4'}]);
      expect(charts[3].range.ext).to.deep.equal({width: 480, height: 288});
      expect([charts[3].range.br, charts[4].range]).to.deep.equal([undefined, undefined]);
    });

    it('say the same as the options of addChart', async () => {
      const {workbook} = sample(undefined, RANGE, POINTS);
      const sheet = workbook.getWorksheet('Data');
      const series = (type, more) => [{type, name: 'A', categories: 'A2:A4', values: 'B2:B4', ...more}];
      const kinds = {
        column: series('column'),
        bar: series('bar'),
        line: series('line'),
        area: series('area'),
        pie: series('pie'),
        doughnut: series('doughnut'),
        scatter: series('scatter'),
        bubble: series('bubble', {sizes: 'C2:C4'}),
        radar: series('radar'),
        stock: ['B', 'C', 'D'].map(column => ({type: 'stock', name: {formula: `${column}1`}, values: `Other!${column}2:${column}4`})),
      };
      workbook.addWorksheet('Other');
      Object.keys(kinds).forEach(type => sheet.addChart({type, series: kinds[type], title: {formula: 'Other!A1'}}, RANGE));
      sheet.addChart({type: 'line', data: 'A1:B4', title: 'Two\nlines'}, RANGE);
      sheet.addChart({type: 'line', data: 'A1:C4', title: false}, RANGE);
      const found = (await load(await workbook.xlsx.writeBuffer())).getWorksheet('Data').getCharts();
      Object.keys(kinds).forEach((type, i) => {
        expect([found[i].type, found[i].series], type).to.deep.equal([type, kinds[type]]);
        expect(found[i].title).to.deep.equal({formula: 'Other!A1'});
      });
      expect(found.slice(-2).map(({title}) => title)).to.deep.equal(['Two\nlines', undefined]);
    });

    it('are byte for byte as they were, also with what nobody knows here, after they are read', async () => {
      const inner = {
        before: '<!-- mine --><c:date1904   val="0"/>',
        after: '<c:extLst><c:ext uri="{1}" xmlns:new="urn:new"><new:thing a=\'1\'>&#233; é</new:thing></c:ext></c:extLst>',
      };
      const given = {
        'xl/charts/chart1.xml': [x.chart({inner}), x.types.chart],
        'xl/charts/_rels/chart1.xml.rels': x.rels({rId1: ['style', 'style1.xml'], rId2: ['colors', 'colors1.xml']}),
        'xl/charts/style1.xml': ['<cs:chartStyle xmlns:cs="urn:style" id="201"  />', x.types.style],
        'xl/charts/colors1.xml': ['<cs:colorStyle xmlns:cs="urn:style" meth="cycle"  />', x.types.colors],
        'xl/charts/chartEx1.xml': [x.chartEx(), x.types.chartEx],
      };
      const anchors = [usual, x.anchor([0, 20], x.chartExFrame(4, 'rId2'))];
      const drawingRels = {rId1: ['chart', '../charts/chart1.xml'], rId2: ['chartEx', '../charts/chartEx1.xml']};
      const write = async use => {
        const workbook = await open(anchors.join(''), {parts: given, drawingRels});
        use(workbook.getWorksheet('Data'));
        return checked(await workbook.xlsx.writeBuffer());
      };
      const silent = await write(() => {});
      const asked = await write(sheet => {
        const charts = sheet.getCharts();
        expect(charts.map(({type}) => type)).to.deep.equal(['column', 'waterfall']);
        charts.forEach(chart => {
          expect([chart.name, chart.title, chart.series, chart.range].length).to.equal(4);
          // new options would lose what this API does not know, so there are none
          expect(() => (chart.options = {type: 'line', data: 'A1:B4'})).to.throw('it can only be read');
        });
      });
      [silent, asked].forEach(file => {
        Object.keys(given)
          .filter(name => !name.endsWith('.rels'))
          .forEach(name => expect(file.text(name), name).to.equal(given[name][0]));
        anchors.forEach(anchor => expect(file.text(file.drawingOf('Data'))).to.contain(anchor));
      });
      expect(asked.names).to.deep.equal(silent.names);
      // this one has the time of the reading
      const others = asked.names.filter(name => name !== 'docProps/core.xml');
      others.forEach(name => expect(asked.text(name), name).to.equal(silent.text(name)));
    });
  });
});
