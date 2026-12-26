// The sheet that Excel shows first, when some are hidden
const {expect} = require('chai');
const {ExcelJS, BOOK, load, texts, streamOut} = require('./files');

const activeOf = xml => (/activeTab="(\d+)"/.exec(xml) || [])[1];

describe('Hidden sheets', () => {
  const make = (states, views = []) => {
    const wb = new ExcelJS.Workbook();
    states.forEach((state, i) => {
      wb.addWorksheet(`S${i}`, {state, views: [{showGridLines: false, tabSelected: i === 0}]});
    });
    wb.views = views;
    return wb;
  };

  it('Excel opens the first sheet that is not hidden, if the active one is', async () => {
    for (const [states, views, active] of [
      [['hidden', 'visible'], [], '1'],
      [['veryHidden', 'hidden', 'visible', 'visible'], [{activeTab: 1, x: 5}], '2'],
      [['visible', 'hidden'], [{activeTab: 1}], '0'],
      [['hidden', 'visible', 'visible'], [{activeTab: 2}], '2'],
      [['hidden', 'visible'], [{}, {activeTab: 1}], '1'],
      // nothing to do
      [['visible', 'hidden'], [], undefined],
      [['visible', 'hidden'], [{x: 1}], undefined],
      [['hidden'], [], undefined],
      [['visible'], [{activeTab: 7}], '7'],
    ]) {
      const wb = make(states, views);
      const before = JSON.stringify([wb.views, wb.worksheets.map(ws => ws.views)]);
      const file = await texts(await wb.xlsx.writeBuffer());
      const label = JSON.stringify([states, views]);
      expect(activeOf(file[BOOK]), label).to.equal(active);
      // two selected sheets are a group: what a user writes goes to both
      const isSeen = states.includes('visible');
      states.forEach((state, i) => {
        const isSelected = file[`xl/worksheets/sheet${i + 1}.xml`].includes('tabSelected="1"');
        expect(isSelected, label).to.equal(i === 0 && (state === 'visible' || !isSeen));
      });
      expect(JSON.stringify([wb.views, wb.worksheets.map(ws => ws.views)])).to.equal(before);
      const again = await load(await wb.xlsx.writeBuffer());
      expect(again.worksheets.map(({state}) => state)).to.deep.equal(states);
    }
  });

  it('and the same for WorkbookWriter', async () => {
    const file = await texts(
      await streamOut((ws, wb) => {
        ws.state = 'hidden';
        ws.addRow([1]);
        wb.addWorksheet('Two').addRow([2]);
      })
    );
    expect(activeOf(file[BOOK])).to.equal('1');
  });
});
