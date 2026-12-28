// The number formats: the code of Excel, and the elements of an .ods. ODF 1.3, part 3, 16.29
const {childrenOf, textOf, element} = require('./xml');

const COLORS = {
  '#000000': 'Black',
  '#0000ff': 'Blue',
  '#00ffff': 'Cyan',
  '#00ff00': 'Green',
  '#ff00ff': 'Magenta',
  '#ff0000': 'Red',
  '#ffffff': 'White',
  '#ffff00': 'Yellow',
};
const COLOR_VALUES = new Map(
  Object.keys(COLORS).map(value => [COLORS[value].toLowerCase(), value])
);

// the numbers that Excel has for the languages of a currency
const LANGUAGES = (
  'ar-SA:401 cs-CZ:405 da-DK:406 de-DE:407 el-GR:408 en-US:409 fi-FI:40B fr-FR:40C he-IL:40D hu-HU:40E it-IT:410 ' +
  'ja-JP:411 ko-KR:412 nl-NL:413 nb-NO:414 pl-PL:415 pt-BR:416 ro-RO:418 ru-RU:419 hr-HR:41A sk-SK:41B sv-SE:41D ' +
  'th-TH:41E tr-TR:41F id-ID:421 uk-UA:422 vi-VN:42A hi-IN:439 zh-CN:804 de-CH:807 en-GB:809 es-MX:80A pt-PT:816 ' +
  'es-ES:C0A en-AU:C09 de-AT:C07 fr-CA:C0C zh-TW:404 zh-HK:C04 fr-CH:100C en-CA:1009 en-NZ:1409 en-IE:1809 ' +
  'es-AR:2C0A es-CO:240A es-CL:340A es-PE:280A en-ZA:1C09 en-IN:4009'
)
  .split(' ')
  .map(item => item.split(':'));
const NUMBERS = new Map(LANGUAGES);
const NAMES = new Map(LANGUAGES.map(([name, number]) => [number, name]));

// ---------------------------------------------------------------------------------------------
// From an .ods

// A text of a format. Excel shows some characters as they are, and the others need quotes
const quoted = (text, plain = / |[-+/():$]/) => {
  if ([...text].every(char => plain.test(char))) return text;
  return text
    .split('"')
    .map(words => words && `"${words}"`)
    .join('\\"');
};

// LibreOffice has some of them with its own prefix
const valueOf = (attributes, name) => {
  const value = attributes[`number:${name}`];
  return value === undefined ? attributes[`loext:${name}`] : value;
};
const count = (attributes, name, usual) => {
  const value = parseInt(valueOf(attributes, name), 10);
  return value >= 0 && value < 100 ? value : usual;
};

const textCode = ({attributes, children}, plain) => {
  const text = children.map(textOf).join('');
  // a space as wide as another character: `)`, or `)1` if it is not the first one of the text
  const blanks = new Map();
  (attributes['loext:blank-width-char'] || '').replace(/(.)(\d*)/g, (all, char, at) =>
    blanks.set(+at || 0, char)
  );
  if (!blanks.size) return quoted(text, plain);
  let code = '';
  let from = 0;
  [...blanks].forEach(([at, char]) => {
    code += `${quoted(text.slice(from, at), plain)}_${char}`;
    from = at + 1;
  });
  return code + quoted(text.slice(from), plain);
};

const digitsCode = item => {
  const {attributes} = item;
  const places = attributes['number:decimal-places'];
  const isGrouped = attributes['number:grouping'] === 'true';
  const digits = count(
    attributes,
    'min-integer-digits',
    places === undefined && !isGrouped ? 1 : 0
  );
  const embedded = childrenOf(item, 'number:embedded-text');
  if (places === undefined && digits <= 1 && !isGrouped && !embedded.length) return 'General';
  // the first of these leave a space if they are not there
  const blanks = Math.min(digits, count(attributes, 'max-blank-integer-digits', 0));
  let whole = '?'.repeat(blanks) + '0'.repeat(digits - blanks) || '#';
  if (isGrouped) whole = whole.padStart(4, '#').replace(/\B(?=(?:.{3})+$)/g, ',');
  if (embedded.length) {
    const at = new Map(
      embedded.map(child => [
        count(child.attributes, 'position', 0),
        child.children.map(textOf).join(''),
      ])
    );
    whole = whole.padStart(Math.max(...at.keys()), '#');
    let code = '';
    let left = whole.replace(/,/g, '').length;
    for (const char of whole) {
      if (char !== ',' && at.has(left)) code += quoted(at.get(left));
      code += char;
      if (char !== ',') left--;
    }
    whole = code + (at.has(0) ? quoted(at.get(0)) : '');
  }
  const most = count(attributes, 'decimal-places', 0);
  const least = Math.min(most, count(attributes, 'min-decimal-places', most));
  const rest = attributes['number:decimal-replacement'] === ' ' ? '?' : '#';
  // -- for a whole number, as in 12,--
  const isReplaced = /^-+$/.test(attributes['number:decimal-replacement'] || '');
  const decimals = isReplaced ? '0'.repeat(most) : '0'.repeat(least) + rest.repeat(most - least);
  const thousands = Math.round(Math.log10(+attributes['number:display-factor'] || 1) / 3);
  return whole + (decimals && `.${decimals}`) + ','.repeat(Math.max(0, Math.min(thousands, 5)));
};

const scientificCode = item => {
  const {attributes} = item;
  const every = count(attributes, 'exponent-interval', 1);
  const digits = count(attributes, 'min-integer-digits', 1);
  const code = digitsCode({
    ...item,
    attributes: {
      ...attributes,
      'number:decimal-places': attributes['number:decimal-places'] || '0',
    },
  });
  const start =
    every > digits && attributes['number:grouping'] !== 'true' ? '#'.repeat(every - digits) : '';
  const sign = valueOf(attributes, 'forced-exponent-sign') === 'false' ? '-' : '+';
  return `${start}${code}E${sign}${'0'.repeat(count(attributes, 'min-exponent-digits', 2) || 1)}`;
};

const fractionCode = ({attributes}) => {
  const top = '?'.repeat(count(attributes, 'min-numerator-digits', 1) || 1);
  const bottom =
    attributes['number:denominator-value'] ||
    '?'.repeat(count(attributes, 'min-denominator-digits', 1) || 1);
  const whole = attributes['number:min-integer-digits'];
  return `${
    whole === undefined ? '' : `${'0'.repeat(count(attributes, 'min-integer-digits', 0)) || '#'} `
  }${top}/${bottom}`;
};

const currencyCode = item => {
  const {'number:language': language, 'number:country': country} = item.attributes;
  const text = textOf(item);
  const id = NUMBERS.get(`${language}-${country}`);
  if (id) return `[$${text}-${id}]`;
  return /^\$?$/.test(text) ? text : `[$${text}]`;
};

const isLong = ({attributes}) => attributes['number:style'] === 'long';
const DATES = {
  'number:day': item => (isLong(item) ? 'dd' : 'd'),
  'number:month': item =>
    (item.attributes['number:textual'] === 'true' ? 'mmm' : 'm') + (isLong(item) ? 'm' : ''),
  'number:year': item => (isLong(item) ? 'yyyy' : 'yy'),
  'number:era': item => (isLong(item) ? 'ggg' : 'g'),
  'number:day-of-week': item => (isLong(item) ? 'dddd' : 'ddd'),
  'number:hours': item => (isLong(item) ? 'hh' : 'h'),
  'number:minutes': item => (isLong(item) ? 'mm' : 'm'),
  'number:seconds': item => {
    const places = count(item.attributes, 'decimal-places', 0);
    return (isLong(item) ? 'ss' : 's') + (places ? `.${'0'.repeat(places)}` : '');
  },
  'number:am-pm': () => 'AM/PM',
};
const TIMES = ['number:hours', 'number:minutes', 'number:seconds'];

// The code of one element, without those that it has for some values
const sectionCode = item => {
  const isDate = item.name === 'number:date-style' || item.name === 'number:time-style';
  const plain = isDate ? / |[-+/():$.,]/ : / |[-+/():$%]/;
  let code = '';
  // hours over 24
  let isTotal = item.attributes['number:truncate-on-overflow'] === 'false';
  let before;
  item.children.forEach(child => {
    const {name} = child;
    if (name === 'style:text-properties') {
      const color = COLORS[(child.attributes['fo:color'] || '').toLowerCase()];
      if (color) code = `[${color}]${code}`;
    } else if (name === 'number:text') {
      code += textCode(child, plain);
    } else if (name === 'number:number') {
      code += digitsCode(child);
    } else if (name === 'number:scientific-number') {
      code += scientificCode(child);
    } else if (name === 'number:fraction') {
      code += fractionCode(child);
    } else if (name === 'number:currency-symbol') {
      code += currencyCode(child);
    } else if (name === 'number:text-content') {
      code += '@';
    } else if (name === 'number:fill-character') {
      code += `*${textOf(child) || ' '}`;
    } else if (DATES[name]) {
      const text = DATES[name](child);
      if (TIMES.includes(name)) {
        const isAlone =
          name === 'number:minutes' &&
          before !== 'number:hours' &&
          !item.children.some(other => other.name === 'number:seconds');
        // for Excel these minutes would be months
        code += isTotal || isAlone ? text.replace(/^[hms]+/, '[$&]') : text;
        isTotal = false;
        before = name;
      } else {
        code += text;
      }
    }
  });
  return code;
};

const CONDITION = /^value\(\)\s*(<=|>=|!=|<>|<|>|=)\s*(-?[\d.]+(?:e[-+]?\d+)?)$/i;

// The code of Excel for a style of numbers. `find(name)` gives another one. Undefined for one that says nothing
const codeOf = (item, find) => {
  if (item.name === 'number:boolean-style') return undefined;
  const own = sectionCode(item);
  const isText = item.name === 'number:text-style';
  const maps = childrenOf(item, 'style:map')
    .map(({attributes}) => {
      const [, sign, value] = CONDITION.exec((attributes['style:condition'] || '').trim()) || [];
      const other = find(attributes['style:apply-style-name']);
      return sign && other
        ? {rule: `${sign === '!=' ? '<>' : sign}${+value}`, code: sectionCode(other)}
        : undefined;
    })
    .filter(Boolean);
  const rules = maps.map(({rule}) => rule).join();
  const codes = maps.map(({code}) => code);
  if (!maps.length) return own;
  // what Excel does without a condition
  if (!isText && (rules === '>=0' || rules === '>0,<0')) return [...codes, own].join(';');
  if (isText && rules === '>0,<0,=0') return [...codes, own].join(';');
  if (isText && rules === '>=0,<0') return [codes[0], codes[1], codes[0], own].join(';');
  // the same for all the numbers, as Excel has it for a date
  if (isText && codes.every(code => code === codes[0])) return [codes[0], own].join(';');
  if (isText && maps.length === 1) return [codes[0], codes[0], codes[0], own].join(';');
  // Excel has place for two
  const list = maps.slice(0, 2).map(({rule, code}) => `[${rule}]${code}`);
  return isText ? [...list, 'General', own].slice(-4).join(';') : [...list, own].join(';');
};

// ---------------------------------------------------------------------------------------------
// To an .ods

// The sections of a code, and in each its pieces: {kind, text}
const TOKEN = new RegExp(
  [
    /"([^"]*)"?/,
    /\\(.)/,
    /_(.)/,
    /\*(.)/,
    /\[([^\]]*)\]/,
    /(General|Standard)/,
    /(AM\/PM|A\/P)/,
    /([#0?]+(?:[#0?,]*[#0?])?(?:\.[#0?]*)?(,*)(?:E([-+])([#0?]+))?|\.[#0?]+(?:E[-+][#0?]+)?)/,
    /(yyyy|yyy|yy|y|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|e+|g+|b+)/,
    /(;)/,
    /([^])/,
  ]
    .map(({source}) => source)
    .join('|'),
  'gi'
);

const piecesOf = code => {
  const sections = [[]];
  code.replace(
    TOKEN,
    (
      all,
      words,
      escaped,
      blank,
      fill,
      bracket,
      general,
      half,
      digits,
      thousands,
      sign,
      exponent,
      date,
      end,
      other
    ) => {
      let piece = {kind: 'text', text: words !== undefined ? words : escaped || other};
      if (blank) piece = {kind: 'blank', text: blank};
      else if (fill) piece = {kind: 'fill', text: fill};
      else if (bracket !== undefined) piece = {kind: 'bracket', text: bracket};
      else if (general) piece = {kind: 'general'};
      else if (half) piece = {kind: 'half'};
      else if (digits) {
        // without a digit before the point
        const [, ownSign = sign, own = exponent] = /^\..*E([-+])(.+)$/i.exec(digits) || [];
        piece = {kind: 'digits', text: digits, thousands, sign: ownSign, exponent: own};
      } else if (date) piece = {kind: 'date', text: date.toLowerCase()};
      else if (other === '@') piece = {kind: 'content'};
      if (end) sections.push([]);
      else sections[sections.length - 1].push(piece);
      return '';
    }
  );
  return sections;
};

const escape = value => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const text = (value, attributes) => element('number:text', attributes, escape(value));

const digitsXml = ({text: digits, thousands, sign, exponent}, embedded = []) => {
  const mantissa = digits.replace(/E.*$/i, '').replace(/,+$/, '');
  const [whole, decimals = ''] = mantissa.split('.');
  const zeros = (whole.match(/0/g) || []).length;
  const blanks = (whole.match(/\?/g) || []).length;
  const attributes = {
    'number:decimal-places': decimals.length,
    'number:min-decimal-places': (decimals.match(/0/g) || []).length,
    'number:min-integer-digits': zeros + blanks,
    'loext:max-blank-integer-digits': blanks || undefined,
    'number:decimal-replacement': /\?/.test(decimals) ? ' ' : undefined,
    'number:grouping': whole.includes(',') ? 'true' : undefined,
  };
  if (exponent) {
    return element('number:scientific-number', {
      ...attributes,
      'number:min-exponent-digits': exponent.length,
      'number:exponent-interval':
        whole.length > 1 && zeros < whole.length ? whole.length : undefined,
      'number:forced-exponent-sign': String(sign === '+'),
    });
  }
  if (thousands) attributes['number:display-factor'] = 1000 ** thousands.length;
  return element(
    'number:number',
    attributes,
    embedded.map(([position, words]) =>
      element('number:embedded-text', {'number:position': position}, escape(words))
    )
  );
};

const DATE_XML = {
  d: ['number:day'],
  dd: ['number:day', {'number:style': 'long'}],
  ddd: ['number:day-of-week'],
  dddd: ['number:day-of-week', {'number:style': 'long'}],
  m: ['number:month'],
  mm: ['number:month', {'number:style': 'long'}],
  mmm: ['number:month', {'number:textual': 'true'}],
  mmmm: ['number:month', {'number:textual': 'true', 'number:style': 'long'}],
  mmmmm: ['number:month', {'number:textual': 'true'}],
  y: ['number:year'],
  yy: ['number:year'],
  yyy: ['number:year', {'number:style': 'long'}],
  yyyy: ['number:year', {'number:style': 'long'}],
  h: ['number:hours'],
  hh: ['number:hours', {'number:style': 'long'}],
};
const isTime = piece =>
  piece &&
  ((piece.kind === 'date' && /^[hs]/.test(piece.text)) ||
    (piece.kind === 'bracket' && /^[hms]+$/i.test(piece.text)));
const isDatePiece = piece => piece.kind === 'date' || piece.kind === 'half' || isTime(piece);

const dateXml = pieces => {
  const parts = pieces.filter(isDatePiece);
  let isTotal = false;
  const list = [];
  for (let i = 0; i < pieces.length; i++) {
    const piece = pieces[i];
    const {kind} = piece;
    if (kind === 'half') {
      list.push(element('number:am-pm'));
    } else if (kind === 'date' || isTime(piece)) {
      const code = piece.text.toLowerCase();
      if (kind === 'bracket') isTotal = true;
      const at = parts.indexOf(piece);
      const [before, after] = [parts[at - 1], parts[at + 1]];
      const isMinutes =
        /^mm?$/.test(code) &&
        (kind === 'bracket' ||
          (isTime(before) && /^h/i.test(before.text)) ||
          (isTime(after) && /^s/i.test(after.text)));
      if (isMinutes) {
        list.push(element('number:minutes', {'number:style': code === 'mm' ? 'long' : undefined}));
      } else if (code[0] === 's') {
        const next = pieces[i + 1];
        const isPart = next && next.kind === 'digits' && /^\.0+$/.test(next.text);
        list.push(
          element('number:seconds', {
            'number:style': code === 'ss' ? 'long' : undefined,
            'number:decimal-places': isPart ? next.text.length - 1 : undefined,
          })
        );
        if (isPart) i++;
      } else {
        const [name, attributes] = DATE_XML[code] || ['number:year', {'number:style': 'long'}];
        list.push(element(name, attributes));
      }
    } else if (kind === 'text' || kind === 'digits') {
      list.push(text(piece.text));
    } else if (kind === 'blank') {
      list.push(text(' '));
    }
  }
  return {
    kind:
      parts.every(piece => isTime(piece) || piece.kind === 'half' || /^mm?$/.test(piece.text)) &&
      parts.some(isTime)
        ? 'time'
        : 'date',
    isTotal,
    list,
  };
};

const currencyXml = bracket => {
  const [, symbol, id] = /^\$([^-]*)(?:-([0-9a-f]+))?$/i.exec(bracket) || [];
  if (!symbol) return undefined;
  const [language, country] = (NAMES.get((id || '').toUpperCase()) || '').split('-');
  return element(
    'number:currency-symbol',
    language ? {'number:language': language, 'number:country': country} : undefined,
    escape(symbol)
  );
};

const numberXml = pieces => {
  const list = [];
  let kind = 'number';
  const digits = pieces.map((piece, i) => (piece.kind === 'digits' ? i : -1)).filter(i => i >= 0);
  // 0/0 or # ??/??
  const slash = pieces.findIndex(
    (piece, i) =>
      piece.kind === 'text' &&
      piece.text === '/' &&
      pieces[i - 1] &&
      pieces[i - 1].kind === 'digits'
  );
  let skipTo = -1;
  let start = -1;
  if (slash > 0) {
    const numerator = pieces[slash - 1].text;
    let bottom = '';
    let end = slash + 1;
    // `?` and `0` are digits, and the other numbers are texts
    while (
      end < pieces.length &&
      ((pieces[end].kind === 'digits' && !/[.,]/.test(pieces[end].text)) ||
        /^\d$/.test(pieces[end].text || ''))
    ) {
      bottom += pieces[end++].text;
    }
    if (bottom) {
      start = slash - 1;
      const isWhole =
        start > 1 && pieces[start - 1].text === ' ' && pieces[start - 2].kind === 'digits';
      const whole = isWhole ? pieces[start - 2].text : undefined;
      if (isWhole) start -= 2;
      skipTo = end;
      const isFixed = /[1-9]/.test(bottom);
      pieces = [
        ...pieces.slice(0, start),
        {
          kind: 'xml',
          text: element('number:fraction', {
            'number:min-integer-digits':
              whole === undefined ? undefined : (whole.match(/0/g) || []).length,
            'number:min-numerator-digits': numerator.length,
            'number:min-denominator-digits': isFixed ? undefined : bottom.length,
            'number:denominator-value': isFixed ? +bottom : undefined,
          }),
        },
        ...pieces.slice(skipTo),
      ];
    }
  }
  const isPlain = skipTo < 0 && digits.length > 1;
  const embedded = [];
  let all = '';
  if (
    isPlain &&
    digits.every(i => !pieces[i].exponent) &&
    !digits.slice(0, -1).some(i => pieces[i].text.includes('.'))
  ) {
    // the texts between the digits: 000-000
    const [first, last] = [digits[0], digits[digits.length - 1]];
    const inside = pieces.slice(first, last + 1);
    if (inside.every(piece => piece.kind === 'digits' || piece.kind === 'text')) {
      const total = inside
        .filter(piece => piece.kind === 'digits')
        .reduce((sum, piece) => sum + piece.text.replace(/\..*$|,/g, '').length, 0);
      let done = 0;
      inside.forEach(piece => {
        if (piece.kind === 'digits') {
          all += piece.text;
          done += piece.text.replace(/\..*$|,/g, '').length;
        } else {
          const known = embedded.find(([at]) => at === total - done);
          if (known) known[1] += piece.text;
          else embedded.push([total - done, piece.text]);
        }
      });
      pieces = [
        ...pieces.slice(0, first),
        {kind: 'digits', text: all, thousands: pieces[last].thousands, embedded},
        ...pieces.slice(last + 1),
      ];
    }
  }
  pieces.forEach(piece => {
    const before = list[list.length - 1];
    if (piece.kind === 'xml') list.push(piece.text);
    else if (piece.kind === 'digits') list.push(digitsXml(piece, piece.embedded));
    else if (piece.kind === 'general')
      list.push(element('number:number', {'number:min-integer-digits': 1}));
    else if (piece.kind === 'fill')
      list.push(element('number:fill-character', undefined, escape(piece.text)));
    else if (piece.kind === 'blank') list.push(text(' ', {'loext:blank-width-char': piece.text}));
    else if (piece.kind === 'bracket') {
      const xml = currencyXml(piece.text);
      if (xml && !list.some(item => item.startsWith('<number:currency-symbol'))) {
        kind = 'currency';
        list.push(xml);
      } else if (xml) {
        list.push(text(/^\$([^-]*)/.exec(piece.text)[1]));
      }
    } else if (piece.kind === 'content') {
      kind = 'text';
      list.push(element('number:text-content'));
    } else if (piece.kind === 'text') {
      if (piece.text === '%') kind = 'percentage';
      // one text, and not one for each character
      if (before && before.startsWith('<number:text>'))
        list[list.length - 1] = before.replace(
          /<\/number:text>$/,
          `${escape(piece.text)}</number:text>`
        );
      else list.push(text(piece.text));
    }
  });
  return {kind, list};
};

const ELEMENTS = {
  number: 'number:number-style',
  currency: 'number:currency-style',
  percentage: 'number:percentage-style',
  date: 'number:date-style',
  time: 'number:time-style',
  text: 'number:text-style',
};
const RULE = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/;

const sectionXml = pieces => {
  let color;
  let rule;
  const rest = pieces.filter(({kind, text: value}) => {
    if (kind !== 'bracket') return true;
    if (COLOR_VALUES.has(value.toLowerCase())) color = COLOR_VALUES.get(value.toLowerCase());
    else if (RULE.test(value)) rule = value;
    // a language without a symbol, or a color with a number
    else return !/^\$-|^color/i.test(value);
    return false;
  });
  const isDate = rest.some(isDatePiece);
  const {kind, list, isTotal} = isDate ? dateXml(rest) : numberXml(rest);
  if (color) list.unshift(element('style:text-properties', {'fo:color': color}));
  return {kind, list, rule, isTotal};
};

// The elements of a format with this name, or undefined if it is that of any number. `kind` says what a value with it is
const styleOf = (code, name) => {
  if (!code || /^general$/i.test(code)) return undefined;
  const sections = piecesOf(code).slice(0, 4).map(sectionXml);
  // the fourth one is for texts, also if it shows nothing
  if (sections.length === 4) sections[3].kind = 'text';
  const isLastText = sections.length > 1 && sections[sections.length - 1].kind === 'text';
  const main = sections.pop();
  const others = sections;
  const usual =
    {1: ['>=0'], 2: isLastText ? ['>=0', '<0'] : ['>0', '<0'], 3: ['>0', '<0', '=0']}[
      others.length
    ] || [];
  const maps = others.map(({rule}, i) => {
    const [, sign, value] = RULE.exec(rule || (others[0].rule && i === 1 ? '<0' : usual[i]));
    return element('style:map', {
      'style:condition': `value()${sign === '<>' ? '!=' : sign}${value}`,
      'style:apply-style-name': `${name}P${i}`,
    });
  });
  const xmlOf = ({kind, list, isTotal}, own, isPart, children = []) =>
    element(
      ELEMENTS[kind],
      {
        'style:name': own,
        'style:volatile': isPart ? 'true' : undefined,
        'number:truncate-on-overflow': isTotal ? 'false' : undefined,
      },
      list,
      children
    );
  return {
    kind: (others[0] || main).kind,
    xml:
      others.map((section, i) => xmlOf(section, `${name}P${i}`, true)).join('') +
      xmlOf(main, name, false, maps),
  };
};

module.exports = {codeOf, styleOf};
