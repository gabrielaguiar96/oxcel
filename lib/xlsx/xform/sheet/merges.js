const lazy = require('../../../utils/lazy')({
  _: () => require('../../../utils/under-dash'),
  Range: () => require('../../../doc/range'),
  colCache: () => require('../../../utils/col-cache'),
  Enums: () => require('../../../doc/enums'),
});

class Merges {
  constructor() {
    // optional mergeCells is array of ranges (like the xml)
    this.merges = {};
  }

  add(merge) {
    // merge is {address, master}
    if (this.merges[merge.master]) {
      this.merges[merge.master].expandToAddress(merge.address);
    } else {
      const range = `${merge.master}:${merge.address}`;
      this.merges[merge.master] = new lazy.Range(range);
    }
  }

  // the same as `add`, for a cell whose place is known: a sheet can have thousands of these
  addCell(master, row, col) {
    const merge = this.merges[master];
    if (merge) {
      merge.expand(row, col, row, col);
      return;
    }
    const place = lazy.colCache.placeOf(master);
    const top = place % 2097152;
    this.merges[master] = new lazy.Range(top, (place - top) / 2097152, row, col);
  }

  // a range whose cells are not all there
  addRange(range) {
    const merge = new lazy.Range(range);
    this.merges[merge.tl] = merge;
  }

  get mergeCells() {
    return lazy._.map(this.merges, merge => merge.range);
  }

  reconcile(mergeCells, rows) {
    // reconcile merge list with merge cells
    lazy._.each(mergeCells, merge => {
      const dimensions = lazy.colCache.decode(merge);
      for (let i = dimensions.top; i <= dimensions.bottom; i++) {
        const row = rows[i - 1];
        for (let j = dimensions.left; j <= dimensions.right; j++) {
          const cell = row.cells[j - 1];
          if (!cell) {
            // nulls are not included in document - so if master cell has no value - add a null one here
            row.cells[j] = {
              type: lazy.Enums.ValueType.Null,
              address: lazy.colCache.encodeAddress(i, j),
            };
          } else if (cell.type === lazy.Enums.ValueType.Merge) {
            cell.master = dimensions.tl;
          }
        }
      }
    });
  }

  getMasterAddress(address) {
    // if address has been merged, return its master's address. Assumes reconcile has been called
    const range = this.hash[address];
    return range && range.tl;
  }
}

module.exports = Merges;
