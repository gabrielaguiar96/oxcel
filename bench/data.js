// All the data is made up here: 20,000 rows of 20 columns with texts, dates and money
const names = ['Ana Example', 'Bruno Fictício', 'Clinic & Co', 'Débora Test', 'Érico <Sample>'];
// SIZE=0.7 is a file with 14,000
const ROWS = Math.round(20000 * (process.env.SIZE || 1));
const isDate = c => c === 1 || c === 2;
const isMoney = c => c >= 4 && c <= 7;
const day = i => new Date(Date.UTC(2025, 0, 1 + (i % 700))).toISOString().slice(0, 10);

// as a database or an API gives it: all is text
const asText = () =>
  Array.from({length: ROWS}, (_, i) =>
    Array.from({length: 20}, (__, c) => {
      if (isDate(c)) return day(i + c);
      if (isMoney(c)) return `${(i * 7 + c) % 9000}.${10 + (i % 90)}`;
      return c % 2 ? names[(i + c) % 5] : `Text ${c} of row ${i}`;
    })
  );
const toDate = text => new Date(`${text}T00:00:00Z`);
const asCells = texts =>
  texts.map((text, c) => {
    if (isDate(c)) return toDate(text);
    return isMoney(c) ? Number(text) : text;
  });
const asValues = () => asText().map(asCells);

const headers = Array.from({length: 20}, (_, c) => `Column ${c + 1}`);

module.exports = {ROWS, headers, isDate, isMoney, asText, asCells, asValues};
