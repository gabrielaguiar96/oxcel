// The styles of the cells as those of an .ods
const {element} = require('./xml');
const {styleOf} = require('./formats');
const {ofWidth, points} = require('./units');

const yes = value => (value ? 'true' : undefined);

const FAMILY = {'style:family': 'table-cell'};

// `colorOf` is of ./colors.js
const fontAttributes = (font, colorOf) => {
  if (!font) return undefined;
  const {name, size, bold, italic, underline, strike, outline, shadow, vertAlign, color} = font;
  const weight = bold ? 'bold' : undefined;
  const style = italic ? 'italic' : undefined;
  const isUnderlined = underline && underline !== 'none';
  const height = size && points(size);
  const position = {superscript: 'super 58%', subscript: 'sub 58%'}[vertAlign];
  return {
    'style:font-name': name,
    'fo:font-family': name && `'${name.replace(/'/g, '')}'`,
    'fo:font-size': height,
    'style:font-size-asian': height,
    'style:font-size-complex': height,
    'fo:font-weight': weight,
    'style:font-weight-asian': weight,
    'style:font-weight-complex': weight,
    'fo:font-style': style,
    'style:font-style-asian': style,
    'style:font-style-complex': style,
    'fo:color': color && colorOf(color),
    'style:text-underline-style': isUnderlined ? 'solid' : undefined,
    'style:text-underline-type': /^double/.test(underline) ? 'double' : undefined,
    'style:text-underline-width': isUnderlined ? 'auto' : undefined,
    'style:text-underline-color': isUnderlined ? 'font-color' : undefined,
    'style:text-line-through-style': strike ? 'solid' : undefined,
    'style:text-line-through-type': strike ? 'single' : undefined,
    'style:text-outline': yes(outline),
    'fo:text-shadow': shadow ? '1pt 1pt' : undefined,
    'style:text-position': position,
  };
};

// the parts of a piece of text that are not as in the cell
const spanAttributes = (font, cellFont = {}, colorOf) => {
  const attributes = fontAttributes(font, colorOf) || {};
  // the cell may have what this has not
  const off = (key, name, value, extra) => {
    if (cellFont[key] && !font[key]) Object.assign(attributes, {[name]: value}, extra);
  };
  off('bold', 'fo:font-weight', 'normal', {
    'style:font-weight-asian': 'normal',
    'style:font-weight-complex': 'normal',
  });
  off('italic', 'fo:font-style', 'normal', {
    'style:font-style-asian': 'normal',
    'style:font-style-complex': 'normal',
  });
  off('underline', 'style:text-underline-style', 'none');
  off('strike', 'style:text-line-through-style', 'none', {'style:text-line-through-type': 'none'});
  off('vertAlign', 'style:text-position', '0% 100%');
  if (cellFont.color && !font.color) attributes['style:use-window-font-color'] = 'true';
  return attributes;
};

// the share of the first color in a pattern. An .ods has only one color
const PATTERNS = {
  solid: 1,
  darkGray: 0.75,
  mediumGray: 0.5,
  lightGray: 0.25,
  gray125: 0.125,
  gray0625: 0.0625,
  darkHorizontal: 0.5,
  darkVertical: 0.5,
  darkDown: 0.5,
  darkUp: 0.5,
  darkGrid: 0.5,
  darkTrellis: 0.75,
  lightHorizontal: 0.25,
  lightVertical: 0.25,
  lightDown: 0.25,
  lightUp: 0.25,
  lightGrid: 0.44,
  lightTrellis: 0.38,
};
const mix = (first, second, share) => {
  const parts = [first, second].map(color =>
    [1, 3, 5].map(at => parseInt(color.slice(at, at + 2), 16))
  );
  return `#${parts[0]
    .map((value, i) =>
      Math.round((value * share) + (parts[1][i] * (1 - share)))
        .toString(16)
        .padStart(2, '0')
    )
    .join('')}`;
};

const LINES = {
  thin: ['0.75pt', 'solid'],
  medium: ['1.75pt', 'solid'],
  thick: ['2.5pt', 'solid'],
  hair: ['0.06pt', 'solid'],
  dotted: ['0.75pt', 'dotted'],
  dashed: ['0.75pt', 'dashed'],
  dashDot: ['0.75pt', 'dash-dot'],
  dashDotDot: ['0.75pt', 'dash-dot-dot'],
  mediumDashed: ['1.75pt', 'dashed'],
  mediumDashDot: ['1.75pt', 'dash-dot'],
  mediumDashDotDot: ['1.75pt', 'dash-dot-dot'],
  slantDashDot: ['1.75pt', 'dash-dot'],
  double: ['1.75pt', 'double-thin'],
};
const lineOf = (line, color, colorOf) => {
  const [width, kind] = (line && LINES[line.style]) || [];
  return (
    width &&
    `${width} ${kind} ${
      (line.color && colorOf(line.color)) || (color && colorOf(color)) || '#000000'
    }`
  );
};

const HORIZONTAL = {
  left: 'start',
  center: 'center',
  centerContinuous: 'center',
  right: 'end',
  justify: 'justify',
  distributed: 'justify',
};
const VERTICAL = {
  top: 'top',
  middle: 'middle',
  center: 'middle',
  bottom: 'bottom',
  justify: 'justify',
  distributed: 'justify',
};
const READING = {rtl: 'rl-tb', 2: 'rl-tb', ltr: 'lr-tb', 1: 'lr-tb'};
// a step of the indent, in points
const INDENT = 10;

class CellStyles {
  // `warn(kind)` tells what an .ods cannot have
  constructor({defaultFont, colorOf, warn}) {
    this.defaultFont = defaultFont;
    this.colorOf = colorOf;
    this.warn = warn;
    this.byStyle = new WeakMap();
    this.known = new Map();
    this.automatic = [];
    this.numbers = new Map();
    this.numberXml = [];
    this.spans = new Map();
    this.rules = new Map();
    this.ruleXml = [];
    this.fonts = new Set();
    this.others = new Map();
    this.rows = new Map();
  }

  // {name, kind} for the style of a cell. `kind` says what a number with it is
  cellOf(style, usualFormat) {
    if (!style) return usualFormat ? this._make({}, usualFormat) : PLAIN;
    let found = this.byStyle.get(style);
    if (!found) {
      found = {};
      this.byStyle.set(style, found);
    }
    const key = usualFormat && !style.numFmt ? usualFormat : '';
    // a user may change the style between two files, but not in one
    if (!found[key]) found[key] = this._make(style, key);
    return found[key];
  }

  _make(style, usualFormat) {
    const code = codeOf(style.numFmt) || usualFormat;
    const number = this.numberOf(code);
    const {children} = this._parts(style);
    if (!children.length && !number.name) return {...PLAIN, code};
    const key = `${number.name}|${children.join('')}`;
    let own = this.known.get(key);
    if (!own) {
      own = {name: `ce${this.known.size + 1}`, kind: number.kind, code, font: style.font};
      this.known.set(key, own);
      this.automatic.push(
        element(
          'style:style',
          {
            'style:name': own.name,
            ...FAMILY,
            'style:parent-style-name': 'Default',
            'style:data-style-name': number.name,
          },
          children
        )
      );
    }
    return own;
  }

  _parts({font, fill, border, alignment, protection}, isRule) {
    const cell = {
      ...this._fill(fill, isRule),
      ...this._border(border),
      ...this._alignment(alignment),
      ...this._protection(protection),
    };
    const paragraph = this._paragraph(alignment);
    const text = fontAttributes(font, this.colorOf);
    if (font && font.name) this.fonts.add(font.name);
    const has = attributes =>
      attributes && Object.values(attributes).some(value => value !== undefined);
    const children = [
      has(cell) && element('style:table-cell-properties', cell),
      has(paragraph) && element('style:paragraph-properties', paragraph),
      has(text) && element('style:text-properties', text),
    ].filter(Boolean);
    return {children};
  }

  _fill(fill, isRule) {
    const {colorOf} = this;
    if (!fill) return undefined;
    if (fill.type === 'gradient') {
      this.warn('gradients');
      const [first] = fill.stops || [];
      return first && first.color && {'fo:background-color': colorOf(first.color)};
    }
    const share = PATTERNS[fill.pattern];
    if (isRule && (share === 1 || fill.pattern === undefined)) {
      const color = fill.bgColor || fill.fgColor;
      return color && {'fo:background-color': colorOf(color)};
    }
    if (!share) return undefined;
    const front = (fill.fgColor && colorOf(fill.fgColor)) || '#000000';
    if (share === 1) return {'fo:background-color': front};
    this.warn('patterns');
    return {
      'fo:background-color': mix(
        front,
        (fill.bgColor && colorOf(fill.bgColor)) || '#ffffff',
        share
      ),
    };
  }

  _border(border) {
    if (!border) return undefined;
    const attributes = {};
    ['top', 'left', 'bottom', 'right'].forEach(side => {
      const line = lineOf(border[side], border.color, this.colorOf);
      if (line) attributes[`fo:border-${side}`] = line;
      if (line && border[side].style === 'double')
        attributes[`style:border-line-width-${side}`] = '0.0071in 0.0102in 0.0071in';
    });
    const {diagonal} = border;
    const line = diagonal && lineOf(diagonal, border.color, this.colorOf);
    if (line && diagonal.up) attributes['style:diagonal-bl-tr'] = line;
    if (line && diagonal.down) attributes['style:diagonal-tl-br'] = line;
    return attributes;
  }

  _alignment(alignment) {
    if (!alignment) return undefined;
    const {horizontal, vertical, wrapText, shrinkToFit, textRotation} = alignment;
    const attributes = {};
    if (HORIZONTAL[horizontal]) attributes['style:text-align-source'] = 'fix';
    if (horizontal === 'fill') attributes['style:repeat-content'] = 'true';
    attributes['style:vertical-align'] = VERTICAL[vertical];
    if (vertical === 'distributed') attributes['loext:vertical-justify'] = 'distribute';
    if (wrapText) attributes['fo:wrap-option'] = 'wrap';
    if (shrinkToFit) attributes['style:shrink-to-fit'] = 'true';
    if (textRotation === 'vertical' || textRotation === 255) attributes['style:direction'] = 'ttb';
    else if (textRotation) attributes['style:rotation-angle'] = (+textRotation + 360) % 360;
    return attributes;
  }

  _paragraph(alignment) {
    if (!alignment) return undefined;
    const {horizontal, indent, readingOrder} = alignment;
    return {
      'fo:text-align': HORIZONTAL[horizontal],
      'css3t:text-justify': horizontal === 'distributed' ? 'distribute' : undefined,
      'fo:margin-left': indent ? points(indent * INDENT) : undefined,
      'style:writing-mode': READING[readingOrder],
    };
  }

  _protection(protection) {
    if (!protection) return undefined;
    const isLocked = protection.locked !== false;
    const isHidden = !!protection.hidden;
    if (isLocked && !isHidden) return undefined;
    const value = [isLocked && 'protected', isHidden && 'formula-hidden'].filter(Boolean).join(' ');
    return {'style:cell-protect': value || 'none'};
  }

  // {name, kind} for the code of a format
  numberOf(code) {
    if (!code) return NO_NUMBER;
    let found = this.numbers.get(code);
    if (!found) {
      const name = `N${this.numbers.size + 100}`;
      const made = styleOf(code, name);
      found = made ? {name, kind: made.kind} : NO_NUMBER;
      this.numbers.set(code, found);
      // Excel shows this one as the computer says
      if (made)
        this.numberXml.push(
          /^mm-dd-yy$/i.test(code)
            ? made.xml.replace(
                '<number:date-style ',
                '<number:date-style number:automatic-order="true" number:format-source="language" '
              )
            : made.xml
        );
    }
    return found;
  }

  // the name of the style for a piece of text
  spanOf(font, cellFont) {
    if (font.name) this.fonts.add(font.name);
    return this._other(
      'T',
      'text',
      element('style:text-properties', spanAttributes(font, cellFont, this.colorOf))
    );
  }

  // a style that is not of a cell, by what it has in it
  _other(prefix, family, content, attributes) {
    const key = `${prefix}${JSON.stringify(attributes) || ''}${content}`;
    let name = this.others.get(key);
    if (!name) {
      this.counts = this.counts || {};
      this.counts[prefix] = (this.counts[prefix] || 0) + 1;
      name = `${prefix}${this.counts[prefix]}`;
      this.others.set(key, name);
      this.automatic.push(
        element(
          'style:style',
          {'style:name': name, 'style:family': family, ...attributes},
          content
        )
      );
    }
    return name;
  }

  columnOf(width, isBreak) {
    return this._other(
      'co',
      'table-column',
      element('style:table-column-properties', {
        'fo:break-before': isBreak ? 'page' : 'auto',
        'style:column-width': ofWidth(width),
      })
    );
  }

  rowOf(height, isBreak, isOptimal) {
    // a sheet has thousands of rows, and few heights
    const key = `${height} ${isBreak} ${isOptimal}`;
    if (!this.rows.has(key)) this.rows.set(key, this._rowOf(height, isBreak, isOptimal));
    return this.rows.get(key);
  }

  _rowOf(height, isBreak, isOptimal) {
    const properties = {
      'style:row-height': points(height),
      'fo:break-before': isBreak ? 'page' : 'auto',
      'style:use-optimal-row-height': isOptimal ? 'true' : 'false',
    };
    return this._other('ro', 'table-row', element('style:table-row-properties', properties));
  }

  tableOf(attributes, page) {
    return this._other('ta', 'table', element('style:table-properties', attributes), {
      'style:master-page-name': page,
    });
  }

  graphicOf() {
    return this._other(
      'gr',
      'graphic',
      element('style:graphic-properties', {'draw:stroke': 'none', 'draw:fill': 'none'})
    );
  }

  // The name that the elements of a rule say. These are among the styles that people see
  ruleOf(style = {}) {
    const code = codeOf(style.numFmt);
    const number = this.numberOf(code);
    const {children} = this._parts(style, true);
    const key = `${number.name}|${children.join('')}`;
    let shown = this.rules.get(key);
    if (!shown) {
      const place = this.rules.size + 1;
      shown = `ConditionalStyle_${place}`;
      this.rules.set(key, shown);
      const attributes = {
        'style:name': `ConditionalStyle_5f_${place}`,
        'style:display-name': shown,
        ...FAMILY,
        'style:parent-style-name': 'Default',
        'style:data-style-name': number.name,
      };
      this.ruleXml.push({number: number.name, xml: element('style:style', attributes, children)});
    }
    return shown;
  }

  faces() {
    if (this.defaultFont.name) this.fonts.add(this.defaultFont.name);
    return element(
      'office:font-face-decls',
      undefined,
      [...this.fonts].map(name =>
        element('style:font-face', {
          'style:name': name,
          'svg:font-family': /^[\w-]+$/.test(name) ? name : `'${name.replace(/'/g, '')}'`,
        })
      )
    );
  }
}

// a code of a file can be an object, for the engines
const codeOf = numFmt => {
  const code = numFmt && typeof numFmt === 'object' ? numFmt.formatCode : numFmt;
  return code && !/^general$/i.test(code) ? code : undefined;
};

const NO_NUMBER = {name: undefined, kind: 'number'};
const PLAIN = {name: undefined, kind: 'number'};

module.exports = {CellStyles, fontAttributes};
