/* eslint-disable import/no-dynamic-require,import/newline-after-import,no-console */
// node csv-dates-child.js <lib/csv/dates> <seed> <cases>: writes and reads random dates with lib/csv/dates and with
// Day.js. The time zone is that of the process (TZ). It prints what is not the same
const {random} = require('../oxcel/random-sheet');
const original = require('../oxcel/csv-original');

const [path, seed, cases] = process.argv.slice(2);
const {dateWriter, datesReader} = require(path);

const next = random(Number(seed));
const int = max => Math.floor(next() * max);
const pick = list => list[int(list.length)];

const TOKENS = 'YYYY YY Y M MM MMM MMMM D DD Do d dd ddd dddd H HH h hh a A m mm s ss S SS SSS Z ZZ Q w ww z x X L LT l'.split(' ');
const OTHERS = ['[T]', '[of]', '[Q1]', '[]', '[a[b]', '[', 'T', '-', '/', ' ', ', ', ':', '.', '(', ')', '_', 'de', 'é', '1', '+', '$&', '\\'];
const COMMON = [
  'YYYY-MM-DD[T]HH:mm:ssZ',
  'YYYY-MM-DD[T]HH:mm:ss',
  'MM-DD-YYYY',
  'YYYY-MM-DD',
  'DD/MM/YYYY',
  'D/M/YY',
  'MMM D, YYYY',
  'MMMM D YYYY h:mm A',
  'YYYYMMDD',
  'HH:mm',
  'dddd, D MMMM YYYY',
  'DD/MM/YYYY HH:mm:ss.SSS ZZ',
  'Do MMMM YYYY',
  'D [de] MMMM [de] YYYY',
  'YYYY-[Q]Q',
  'hh:mm a DD-MM-YY',
  '',
];

const DATES = [
  () => new Date(int(4e12) - 1e12),
  // all that a date can be
  () => new Date((next() - 0.5) * 2 * 8.64e15),
  () => new Date((next() - 0.7) * 1e14),
  // where the clocks change
  () => new Date(1900 + int(200), pick([1, 2, 3, 8, 9, 10]), int(31) + 1, int(5), pick([0, 15, 29, 30, 59]), int(60)),
  () => new Date(NaN),
];

const result = {same: 0, dates: 0, different: []};
const compare = (actual, expected, about) => {
  if (actual === expected) result.same++;
  else result.different.push({actual, expected, ...about});
};
const timeOf = date => date && date.getTime();

for (let i = 0; i < cases; i++) {
  const format = next() < 0.5 ? pick(COMMON) : Array.from({length: 1 + int(8)}, () => pick(next() < 0.6 ? TOKENS : OTHERS)).join('');
  const date = pick(DATES)();
  [false, true].forEach(dateUTC => {
    const dateFormat = format || (dateUTC ? 'YYYY-MM-DDTHH:mm:ss[Z]' : 'YYYY-MM-DDTHH:mm:ssZ');
    compare(dateWriter(dateFormat, dateUTC)(date), original.dateText(date, {dateFormat, dateUTC}), {format, dateUTC, date: timeOf(date)});
  });

  // half of them get something wrong
  let text = original.dateText(date, {dateFormat: format});
  const at = int(text.length + 1);
  const kind = next();
  if (kind < 0.3) text = text.slice(0, at) + pick('0123456789-/: TZ+aMAPQ'.split('')) + text.slice(at + int(2));
  else if (kind < 0.4) text = text.replace(/[a-zA-Z]/, '');
  else if (kind < 0.5) text = text.replace(/[A-Za-z]+/, pick(['Mai', 'March', 'Mar', 'PM', 'pm', '1st', '02nd', '3rd']));
  const formats = next() < 0.05 ? [undefined, [format, 'YYYY']] : [format];
  const expected = timeOf(original.readDate(text, formats));
  compare(timeOf(datesReader(formats)(text)), expected, {text, formats});
  if (expected !== undefined) result.dates++;
}
result.different = result.different.slice(0, 5);
console.log(JSON.stringify(result));
