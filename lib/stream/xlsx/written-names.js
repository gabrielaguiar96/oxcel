// A stream cannot change the formulas that it has written if a sheet gets another name. This knows if there is one that
// can say the name of a sheet, and not which name: after the first one, nothing is read until a sheet gets another name
class WrittenNames {
  constructor() {
    this.hasNames = false;
    // how many times there was one between two new names, and what that was when a sheet got its name
    this._times = 0;
    this._since = new Map();
    // {name, sheet}: a name that can be in the file, and the sheet that had it
    this._before = [];
  }

  // who has many of them looks at `hasNames` first
  add(formula) {
    if (typeof formula === 'string' && formula.includes('!')) this.hasNames = true;
  }

  // the formulas of formats and validations
  addRules(rules) {
    if (this.hasNames) return;
    rules.forEach(rule => {
      const {formulae, cfvo} = rule || {};
      if (Array.isArray(formulae)) formulae.forEach(formula => this.add(formula));
      if (Array.isArray(cfvo)) cfvo.forEach(limit => this.add(limit && limit.value));
    });
  }

  // a link to a place of the workbook, and not to a page
  addLink(target) {
    if (!this.hasNames && !/^[a-z][a-z\d+.-]*:/i.test(target)) this.add(target);
  }

  // `sheet` had this name until now
  rename(name, sheet) {
    if (this.hasNames) this._times++;
    this.hasNames = false;
    if (this._times > (this._since.get(sheet) || 0)) this._before.push({name: name.toLowerCase(), sheet});
    this._since.set(sheet, this._times);
  }

  // the sheets that have another name in the end
  get renamed() {
    const sheets = this._before.filter(({name, sheet}) => sheet.name.toLowerCase() !== name);
    return new Set(sheets.map(({sheet}) => sheet));
  }
}

module.exports = WrittenNames;
