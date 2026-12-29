// The letters and digits of all languages, to put in the [] of a regular expression with the flag u. As they are
// here, the build for the browser does not write a list of 25 KB in place of each one. A Firefox before 78 does not
// know \p, and takes all that is not ASCII
const LETTER = (() => {
  try {
    RegExp('\\p{L}', 'u');
    return '\\p{L}';
  } catch (error) {
    return 'A-Za-z\\u{aa}-\\u{10ffff}';
  }
})();
const LETTER_OR_DIGIT = LETTER === '\\p{L}' ? '\\p{L}\\p{N}' : `${LETTER}0-9`;

// Such a name of a sheet needs no quotes in a formula
const PLAIN_NAME = new RegExp(`^[${LETTER}_][${LETTER_OR_DIGIT}_.]*$`, 'u');

module.exports = {LETTER, LETTER_OR_DIGIT, PLAIN_NAME};
