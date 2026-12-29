// xl/styles.bin
const {eachRecord, Fields} = require('./records');
const {element, HEAD, MAIN} = require('./xml');

// the numbers of the records. MS-XLSB 2.3
const FONT = 43;
const FMT = 44;
const FILL = 45;
const BORDER = 46;
const XF = 47;
const STYLE = 48;
const INDEXED_COLOR = 475;
const DXF = 507;
const BEGIN_TABLE_STYLES = 508;
const BEGIN_TABLE_STYLE = 510;
const TABLE_STYLE_ELEMENT = 512;
const MRU_COLOR = 572;
const BEGIN_CELL_XFS = 617;
const END_CELL_XFS = 618;
const KNOWN_FONTS = 1025;
const BEGIN_SLICER_STYLE = 1128;
const SLICER_STYLE_ELEMENT = 1130;
const DXF14 = 1171;

const PATTERNS = [
  'none',
  'solid',
  'mediumGray',
  'darkGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gray125',
  'gray0625',
];
const GRADIENT = 40;
const LINES = [
  undefined,
  'thin',
  'medium',
  'dashed',
  'dotted',
  'thick',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
];
const HORIZONTAL = [
  'general',
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
];
const VERTICAL = ['top', 'center', 'bottom', 'justify', 'distributed'];
const UNDERLINES = {
  1: 'single',
  2: 'double',
  0x21: 'singleAccounting',
  0x22: 'doubleAccounting',
};
const SCRIPTS = {1: 'superscript', 2: 'subscript'};
const SCHEMES = {1: 'major', 2: 'minor'};
const TABLE_PARTS = [
  'wholeTable',
  'headerRow',
  'totalRow',
  'firstColumn',
  'lastColumn',
  'firstRowStripe',
  'secondRowStripe',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
  'firstSubtotalColumn',
  'secondSubtotalColumn',
  'thirdSubtotalColumn',
  'firstSubtotalRow',
  'secondSubtotalRow',
  'thirdSubtotalRow',
  'blankRow',
  'firstColumnSubheading',
  'secondColumnSubheading',
  'thirdColumnSubheading',
  'firstRowSubheading',
  'secondRowSubheading',
  'thirdRowSubheading',
  'pageFieldLabels',
  'pageFieldValues',
];

const NONE = 0xffffffff;
const idOf = value => (value === NONE ? undefined : value);
const hex = value => value.toString(16).toUpperCase().padStart(2, '0');

// The attributes of a color, or undefined if there is none
const colorOf = fields => {
  const type = fields.u8() >> 1;
  const index = fields.u8();
  const tint = fields.i16();
  const [red, green, blue, alpha] = [fields.u8(), fields.u8(), fields.u8(), fields.u8()];
  const attributes = {};
  if (type === 0) attributes.auto = 1;
  else if (type === 1) attributes.indexed = index;
  else if (type === 2) attributes.rgb = [alpha, red, green, blue].map(hex).join('');
  else if (type === 3) attributes.theme = index;
  else return undefined;
  if (tint) attributes.tint = tint / 32767;
  return attributes;
};
const colorXml = (tag, color) => color && element(tag, color);
const flag = (tag, isThere) => isThere && element(tag);

const readFont = fields => {
  const size = fields.u16() / 20;
  const flags = fields.u16();
  const weight = fields.u16();
  const [script, underline, family, charset] = [
    fields.u16(),
    fields.u8(),
    fields.u8(),
    fields.u8(),
  ];
  fields.u8();
  const color = colorOf(fields);
  const scheme = fields.u8();
  return {
    size,
    flags,
    isBold: weight >= 600,
    script,
    underline,
    family,
    charset,
    color,
    scheme,
    name: fields.text(),
  };
};

// The font of a cell, or the one of a piece of a text, which has other names and another order
const fontXml = (
  {size, flags, isBold, script, underline, family, charset, color, scheme, name},
  isRun
) => {
  const looks = [
    flag('b', isBold),
    flag('i', flags & 0x02),
    flag('strike', flags & 0x08),
    flag('condense', flags & 0x40),
    flag('extend', flags & 0x80),
    flag('outline', flags & 0x10),
    flag('shadow', flags & 0x20),
  ];
  const line =
    UNDERLINES[underline] &&
    element('u', {val: underline === 1 ? undefined : UNDERLINES[underline]});
  const raised = SCRIPTS[script] && element('vertAlign', {val: SCRIPTS[script]});
  const height = element('sz', {val: size});
  const hue = colorXml('color', color && !color.auto ? color : undefined);
  const kind = family ? element('family', {val: family}) : '';
  // 1 is the one of the system
  const set = charset && charset !== 1 ? element('charset', {val: charset}) : '';
  const theme = SCHEMES[scheme] && element('scheme', {val: SCHEMES[scheme]});
  return isRun
    ? element(
        'rPr',
        undefined,
        looks,
        line,
        raised,
        height,
        hue,
        element('rFont', {val: name}),
        kind,
        set,
        theme
      )
    : element(
        'font',
        undefined,
        looks,
        line,
        raised,
        height,
        hue,
        element('name', {val: name}),
        kind,
        set,
        theme
      );
};

const gradientXml = ({type, degree, left, right, top, bottom, stops}) =>
  element(
    'fill',
    undefined,
    element(
      'gradientFill',
      type === 1
        ? {
            type: 'path',
            left: left || undefined,
            right: right || undefined,
            top: top || undefined,
            bottom: bottom || undefined,
          }
        : {degree: degree || undefined},
      stops.map(({position, color}) => element('stop', {position}, colorXml('color', color)))
    )
  );
const patternXml = (pattern, front, back) =>
  element(
    'fill',
    undefined,
    element(
      'patternFill',
      {patternType: PATTERNS[pattern]},
      colorXml('fgColor', front),
      colorXml('bgColor', back)
    )
  );

const readFill = fields => {
  const pattern = fields.u32();
  const [front, back] = [colorOf(fields), colorOf(fields)];
  if (pattern !== GRADIENT)
    return pattern > 1 && pattern < 17
      ? patternXml(pattern, front, back)
      : patternXml(pattern, ...(pattern === 1 ? [front, back] : []));
  const type = fields.u32();
  const [degree, left, right, top, bottom] = [
    fields.f64(),
    fields.f64(),
    fields.f64(),
    fields.f64(),
    fields.f64(),
  ];
  const stops = Array.from({length: Math.min(fields.u32(), 256)}, () => {
    const color = colorOf(fields);
    return {color, position: fields.f64()};
  });
  return gradientXml({type, degree, left, right, top, bottom, stops});
};

const lineXml = (tag, line, color) => {
  const style = LINES[line];
  return style ? element(tag, {style}, colorXml('color', color)) : element(tag);
};
const readLine = fields => {
  const line = fields.u8();
  fields.u8();
  return {line, color: colorOf(fields)};
};
const readBorder = fields => {
  const flags = fields.u8();
  const [top, bottom, left, right, diagonal] = [1, 2, 3, 4, 5].map(() => readLine(fields));
  return element(
    'border',
    {
      diagonalUp: flags & 2 ? 1 : undefined,
      diagonalDown: flags & 1 ? 1 : undefined,
    },
    Object.entries({left, right, top, bottom, diagonal}).map(([tag, {line, color}]) =>
      lineXml(tag, line, color)
    )
  );
};

const READING_ORDERS = [undefined, 1, 2];
const yes = value => (value ? 1 : undefined);

const readXf = (fields, isCell) => {
  const parent = fields.u16();
  const [numFmtId, fontId, fillId, borderId] = [
    fields.u16(),
    fields.u16(),
    fields.u16(),
    fields.u16(),
  ];
  const [rotation, indent] = [fields.u8(), fields.u8()];
  const flags = fields.u16();
  const more = fields.u16();
  // the format, the font, the alignment, the border, the fill and the protection. In the style of a cell a bit says that it has its
  // own one, and in a named style that it has none
  const applies = [0, 1, 2, 3, 4, 5].map(i => {
    const isSet = ((more >> i) & 1) === 1;
    if (isCell) return isSet ? 1 : undefined;
    return isSet ? 0 : undefined;
  });
  const [horizontal, vertical] = [flags & 7, (flags >> 3) & 7];
  const alignment = {
    horizontal: horizontal ? HORIZONTAL[horizontal] : undefined,
    vertical: vertical === 2 ? undefined : VERTICAL[vertical],
    textRotation: rotation || undefined,
    wrapText: yes(flags & 0x40),
    indent: indent || undefined,
    justifyLastLine: yes(flags & 0x80),
    shrinkToFit: yes(flags & 0x100),
    readingOrder: READING_ORDERS[(flags >> 10) & 3],
  };
  const isLocked = (flags & 0x1000) !== 0;
  const isHidden = (flags & 0x2000) !== 0;
  return element(
    'xf',
    {
      numFmtId,
      fontId,
      fillId,
      borderId,
      xfId: isCell ? parent : undefined,
      quotePrefix: yes(flags & 0x8000),
      pivotButton: yes(flags & 0x4000),
      applyNumberFormat: applies[0],
      applyFont: applies[1],
      applyFill: applies[4],
      applyBorder: applies[3],
      applyAlignment: applies[2],
      applyProtection: applies[5],
    },
    Object.values(alignment).some(value => value !== undefined) && element('alignment', alignment),
    (!isLocked || isHidden) &&
      element('protection', {
        locked: isLocked ? undefined : 0,
        hidden: yes(isHidden),
      })
  );
};

// The looks of a table, a filter or a rule: only what they change. MS-XLSB 2.5.159
const readDxf = fields => {
  fields.take(4);
  const found = {border: {}, stops: []};
  for (let left = fields.u16(); left > 0; left--) {
    const start = fields.at;
    const type = fields.u16();
    const value = new Fields(fields.bytes, fields.at + 2, start + fields.u16());
    fields.at = start;
    fields.take(value.end - start);
    readLook(type, value, found);
  }
  return dxfXml(found);
};

const BORDER_SIDES = {
  6: 'top',
  7: 'bottom',
  8: 'left',
  9: 'right',
  10: 'diagonal',
  11: 'vertical',
  12: 'horizontal',
};
const FLAGS = {
  0x1c: 'i',
  0x1d: 'strike',
  0x1e: 'outline',
  0x1f: 'shadow',
  0x20: 'condense',
  0x21: 'extend',
};
const readLook = (type, value, found) => {
  const {border} = found;
  if (BORDER_SIDES[type]) {
    const color = colorOf(value);
    border[BORDER_SIDES[type]] = {color, line: value.u16()};
    return;
  }
  if (FLAGS[type]) {
    found[FLAGS[type]] = value.u8();
    return;
  }
  switch (type) {
    case 0x00:
      found.pattern = value.u8();
      break;
    case 0x01:
      found.front = colorOf(value);
      break;
    case 0x02:
      found.back = colorOf(value);
      break;
    case 0x03:
      found.gradient = {
        type: value.u32(),
        degree: value.f64(),
        left: value.f64(),
        right: value.f64(),
        top: value.f64(),
        bottom: value.f64(),
      };
      break;
    case 0x04: {
      value.u16();
      const position = value.f64();
      found.stops.push({position, color: colorOf(value)});
      break;
    }
    case 0x05:
      found.color = colorOf(value);
      break;
    case 0x0d:
      border.isUp = value.u8();
      break;
    case 0x0e:
      border.isDown = value.u8();
      break;
    case 0x0f:
      found.horizontal = value.u8();
      break;
    case 0x10:
      found.vertical = value.u8();
      break;
    case 0x11:
      found.rotation = value.u8();
      break;
    case 0x12:
      found.indent = value.u16();
      break;
    case 0x13:
      found.readingOrder = value.u8();
      break;
    case 0x14:
      found.wraps = value.u8();
      break;
    case 0x15:
      found.justifiesLast = value.u8();
      break;
    case 0x16:
      found.shrinks = value.u8();
      break;
    case 0x18:
      found.name = value.chars(value.u16());
      break;
    case 0x19:
      found.weight = value.u16();
      break;
    case 0x1a:
      found.underline = value.u16();
      break;
    case 0x1b:
      found.script = value.u16();
      break;
    case 0x22:
      found.charset = value.u8();
      break;
    case 0x23:
      found.family = value.u8();
      break;
    case 0x24:
      found.size = value.u32() / 20;
      break;
    case 0x25:
      found.scheme = value.u8();
      break;
    case 0x26:
      found.format = value.chars(value.u16());
      break;
    case 0x29:
      found.formatId = value.u16();
      break;
    case 0x2a:
      found.relativeIndent = value.i16();
      break;
    case 0x2b:
      found.isLocked = value.u8();
      break;
    case 0x2c:
      found.isHidden = value.u8();
      break;
    default:
  }
};

const onOff = (tag, value) => value !== undefined && element(tag, {val: value ? undefined : 0});
const dxfXml = found => {
  const {
    name,
    weight,
    underline,
    script,
    charset,
    family,
    size,
    scheme,
    color,
    format,
    formatId,
    border,
    stops,
  } = found;
  const font = [
    onOff('b', weight === undefined || weight === 0xffff ? undefined : weight >= 600),
    ['i', 'strike', 'condense', 'extend', 'outline', 'shadow'].map(tag => onOff(tag, found[tag])),
    underline !== undefined &&
      element('u', {
        val: underline === 1 ? undefined : UNDERLINES[underline] || 'none',
      }),
    script !== undefined &&
      script !== 0xffff &&
      element('vertAlign', {val: SCRIPTS[script] || 'baseline'}),
    size !== undefined && element('sz', {val: size}),
    colorXml('color', color),
    name !== undefined && element('name', {val: name}),
    family !== undefined && element('family', {val: family}),
    charset !== undefined && element('charset', {val: charset}),
    SCHEMES[scheme] && element('scheme', {val: SCHEMES[scheme]}),
  ];
  const hasFill = found.gradient || found.pattern !== undefined || found.front || found.back;
  const alignment = {
    horizontal: HORIZONTAL[found.horizontal],
    vertical: VERTICAL[found.vertical],
    textRotation: found.rotation,
    wrapText: found.wraps,
    indent: found.indent,
    relativeIndent: found.relativeIndent,
    justifyLastLine: found.justifiesLast,
    shrinkToFit: found.shrinks,
    readingOrder: found.readingOrder,
  };
  const sides = ['left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'].filter(
    side => border[side]
  );
  return element(
    'dxf',
    undefined,
    font.flat().some(Boolean) && element('font', undefined, font),
    (format !== undefined || formatId !== undefined) &&
      element('numFmt', {
        numFmtId: formatId || 0,
        formatCode: format || 'General',
      }),
    hasFill &&
      (found.gradient
        ? gradientXml({...found.gradient, stops})
        : patternXml(found.pattern, found.front, found.back)),
    Object.values(alignment).some(value => value !== undefined) && element('alignment', alignment),
    sides.length > 0 &&
      element(
        'border',
        {diagonalUp: border.isUp, diagonalDown: border.isDown},
        sides.map(side => lineXml(side, border[side].line, border[side].color))
      ),
    (found.isLocked !== undefined || found.isHidden !== undefined) &&
      element('protection', {locked: found.isLocked, hidden: found.isHidden})
  );
};

const listXml = (tag, list) => list.length > 0 && element(tag, {count: list.length}, list);

// {xml, fonts, looks}: the fonts are for the texts
const readStyles = bytes => {
  const lists = {
    formats: [],
    fonts: [],
    fills: [],
    borders: [],
    styleXfs: [],
    xfs: [],
    styles: [],
    dxfs: [],
    indexed: [],
    recent: [],
  };
  const fonts = [];
  const tableStyles = {attributes: {count: 0}, list: []};
  const slicers = {};
  // those of the rules of Excel 2010, which have them inside
  const looks = [];
  let isCell = false;
  eachRecord(bytes, (type, fields) => {
    switch (type) {
      case FMT:
        lists.formats.push(
          element('numFmt', {
            numFmtId: fields.u16(),
            formatCode: fields.text(),
          })
        );
        break;
      case FONT:
        fonts.push(readFont(fields));
        break;
      case FILL:
        lists.fills.push(readFill(fields));
        break;
      case BORDER:
        lists.borders.push(readBorder(fields));
        break;
      case BEGIN_CELL_XFS:
      case END_CELL_XFS:
        isCell = type === BEGIN_CELL_XFS;
        break;
      case XF:
        (isCell ? lists.xfs : lists.styleXfs).push(readXf(fields, isCell));
        break;
      case STYLE: {
        const xfId = fields.u32();
        const flags = fields.u16();
        const [builtIn, level] = [fields.u8(), fields.u8()];
        const isBuiltIn = flags & 1;
        lists.styles.push(
          element('cellStyle', {
            name: fields.text(),
            xfId,
            builtinId: isBuiltIn ? builtIn : undefined,
            // those of an outline: RowLevel_1
            iLevel: isBuiltIn && (builtIn === 1 || builtIn === 2) ? level : undefined,
            hidden: yes(flags & 2),
            customBuiltin: yes(flags & 4),
          })
        );
        break;
      }
      case DXF:
        lists.dxfs.push(readDxf(fields));
        break;
      case INDEXED_COLOR: {
        const [red, green, blue] = [fields.u8(), fields.u8(), fields.u8()];
        lists.indexed.push(
          element('rgbColor', {
            rgb: ['00', ...[red, green, blue].map(hex)].join(''),
          })
        );
        break;
      }
      case MRU_COLOR:
        lists.recent.push(colorXml('color', colorOf(fields)));
        break;
      case BEGIN_TABLE_STYLES:
        fields.u32();
        tableStyles.attributes = {
          count: 0,
          defaultTableStyle: fields.textOrNone(),
          defaultPivotStyle: fields.textOrNone(),
        };
        break;
      case BEGIN_TABLE_STYLE: {
        const flags = fields.u16();
        fields.u32();
        tableStyles.list.push({
          attributes: {
            name: fields.textOrNone(),
            pivot: flags & 2 ? undefined : 0,
            table: flags & 4 ? undefined : 0,
          },
          parts: [],
        });
        break;
      }
      case TABLE_STYLE_ELEMENT: {
        const part = TABLE_PARTS[fields.u32()];
        const size = fields.u32();
        const {parts} = tableStyles.list[tableStyles.list.length - 1] || {
          parts: [],
        };
        if (part)
          parts.push(
            element('tableStyleElement', {
              type: part,
              size: size > 1 ? size : undefined,
              dxfId: idOf(fields.u32()),
            })
          );
        break;
      }
      case BEGIN_SLICER_STYLE:
      case SLICER_STYLE_ELEMENT:
        slicers.isThere = true;
        break;
      case DXF14:
        fields.u32();
        looks.push(readDxf(fields));
        break;
      case KNOWN_FONTS:
      default:
    }
  });
  tableStyles.attributes.count = tableStyles.list.length;
  lists.fonts = fonts.map(font => fontXml(font));
  const colors = element(
    'colors',
    undefined,
    lists.indexed.length > 0 && element('indexedColors', undefined, lists.indexed),
    lists.recent.some(Boolean) && element('mruColors', undefined, lists.recent)
  );
  const xml =
    HEAD +
    element(
      'styleSheet',
      {xmlns: MAIN},
      listXml('numFmts', lists.formats),
      listXml('fonts', lists.fonts),
      listXml('fills', lists.fills),
      listXml('borders', lists.borders),
      listXml('cellStyleXfs', lists.styleXfs),
      listXml('cellXfs', lists.xfs),
      listXml('cellStyles', lists.styles),
      element('dxfs', {count: lists.dxfs.length}, lists.dxfs),
      element(
        'tableStyles',
        tableStyles.attributes,
        tableStyles.list.map(({attributes, parts}) =>
          element('tableStyle', {...attributes, count: parts.length}, parts)
        )
      ),
      colors !== '<colors/>' && colors
    );
  return {xml, fonts, looks, hasSlicerStyles: !!slicers.isThere};
};

module.exports = {readStyles, fontXml, colorOf, idOf};
