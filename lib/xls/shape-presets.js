// The shapes that Excel 97 knows by a number, and their names in an .xlsx.
//
// Both have handles to change a shape, but they count from other places. The numbers of an .xls are
// parts of 21600 of its width or height, from the left or the top. Those of an .xlsx are mostly
// lengths, in parts of the shorter side. So a shape needs its size for them, and one with the
// usual numbers of an .xls is not always the usual one of an .xlsx
/* eslint-disable no-mixed-operators */
const FULL = 21600;
const HALF = 10800;

const part = value => value / FULL;
// how much the place of a handle is before the middle or the end
const toHalf = value => (HALF - value) / FULL;
const toFull = value => (FULL - value) / FULL;
const same = list => list.map(part);
// the point where the line of a callout ends is the last one in an .xlsx, and y is before x
const backwards = list => list.map(part).reverse();
const angle = value => (((value / 65536) % 360) + 360) % 360;

// `x` and `y` are the width and the height by the shorter side.
//
// Some shapes of an .xls are wider in one direction than in the other if their box is, and those of
// an .xlsx are not. With the shorter side they fit, and are the same in a square
const across = ([a], {x}) => [part(a) * x];
const down = ([a], {y}) => [part(a) * y];
const tip = ([a], {x}) => [toFull(a) * x];
// a balloon points to a place that is counted from its middle
const balloon = ([a, b]) => [-toHalf(a), -toHalf(b)];
const star = ([a]) => [toHalf(a)];
const box = (length, room, isUp) => ([a, b, c, d], {x, y}) => {
  const [along, over] = isUp ? [y, x] : [x, y];
  return [toHalf(d) * 2 * over, toHalf(b) * over, length(c) * along, room(a)];
};
const middle = a => 1 - part(2 * a);

// [name, the usual handles of an .xls, what they are in an .xlsx], by the number
const PRESETS = new Map([
  [1, ['rect']],
  [2, ['roundRect', [3600], same]],
  [3, ['ellipse']],
  [4, ['diamond']],
  [5, ['triangle', [10800], same]],
  [6, ['rtTriangle']],
  [7, ['parallelogram', [5400], across]],
  // the short side is at the bottom in an .xls
  [8, ['trapezoid', [5400], across]],
  [9, ['hexagon', [5400], across]],
  [10, ['octagon', [6326], same]],
  [11, ['plus', [5400], same]],
  [12, ['star5']],
  [13, ['rightArrow', [16200, 5400], ([a, b], {x}) => [toHalf(b) * 2, toFull(a) * x]]],
  [15, ['homePlate', [16200], tip]],
  [16, ['cube', [5400], same]],
  [17, ['wedgeRoundRectCallout', [1350, 25920], list => [...balloon(list), 0.16667]]],
  [18, ['star16', [2700], star]],
  [20, ['line']],
  [21, ['plaque', [3600], same]],
  [22, ['can', [5400], down]],
  [23, ['donut', [5400], same]],
  [32, ['straightConnector1']],
  [33, ['bentConnector2']],
  [34, ['bentConnector3', [10800], same]],
  [35, ['bentConnector4', [10800, 10800], same]],
  [36, ['bentConnector5', [10800, 10800, 10800], same]],
  [37, ['curvedConnector2']],
  [38, ['curvedConnector3', [10800], same]],
  [39, ['curvedConnector4', [10800, 10800], same]],
  [40, ['curvedConnector5', [10800, 10800, 10800], same]],
  ...['callout', 'accentCallout', 'borderCallout', 'accentBorderCallout'].flatMap((name, i) => [
    [41 + i * 3, [`${name}1`, [-8280, 24300, -1800, 4050], backwards]],
    [42 + i * 3, [`${name}2`, [-10080, 24300, -3600, 4050, -1800, 4050], backwards]],
    [43 + i * 3, [`${name}3`, [23400, 24400, 25200, 21600, 25200, 4050, 23400, 4050], backwards]],
  ]),
  [53, ['ribbon', [5400, 18900], ([a, b]) => [toFull(b), middle(a)]]],
  [54, ['ribbon2', [5400, 2700], ([a, b]) => [part(b), middle(a)]]],
  [55, ['chevron', [16200], tip]],
  [56, ['pentagon']],
  [57, ['noSmoking', [2700], same]],
  [58, ['star8', [2538], star]],
  [59, ['star16', [2700], star]],
  [60, ['star32', [2700], star]],
  [61, ['wedgeRectCallout', [1350, 25920], balloon]],
  [62, ['wedgeRoundRectCallout', [1350, 25920], list => [...balloon(list), 0.16667]]],
  [63, ['wedgeEllipseCallout', [1350, 25920], balloon]],
  [64, ['wave', [2809, 10800], ([a, b]) => [part(a), -toHalf(b)]]],
  [65, ['foldedCorner', [18900], ([a]) => [toFull(a)]]],
  [66, ['leftArrow', [5400, 5400], ([a, b], {x}) => [toHalf(b) * 2, part(a) * x]]],
  [67, ['downArrow', [16200, 5400], ([a, b], {y}) => [toHalf(b) * 2, toFull(a) * y]]],
  [68, ['upArrow', [5400, 5400], ([a, b], {y}) => [toHalf(b) * 2, part(a) * y]]],
  [69, ['leftRightArrow', [4320, 5400], ([a, b], {x}) => [toHalf(b) * 2, part(a) * x]]],
  [70, ['upDownArrow', [5400, 4320], ([a, b], {y}) => [toHalf(a) * 2, part(b) * y]]],
  [71, ['irregularSeal1']],
  [72, ['irregularSeal2']],
  [73, ['lightningBolt']],
  [74, ['heart']],
  [75, ['rect']],
  [76, ['quadArrow', [6480, 8640, 4320], ([a, b, c]) => [toHalf(b) * 2, toHalf(a), part(c)]]],
  [77, ['leftArrowCallout', [7200, 5400, 3600, 8100], box(part, toFull)]],
  [78, ['rightArrowCallout', [14400, 5400, 18000, 8100], box(toFull, part)]],
  [79, ['upArrowCallout', [7200, 5400, 3600, 8100], box(part, toFull, true)]],
  [80, ['downArrowCallout', [14400, 5400, 18000, 8100], box(toFull, part, true)]],
  [81, ['leftRightArrowCallout', [5400, 5400, 2700, 8100], box(part, middle)]],
  [82, ['upDownArrowCallout', [5400, 5400, 2700, 8100], box(part, middle, true)]],
  [83, ['quadArrowCallout', [5400, 8100, 2700, 9450], list => box(part, middle)(list, {x: 1, y: 1})]],
  [84, ['bevel', [2700], same]],
  [85, ['leftBracket', [1800], down]],
  [86, ['rightBracket', [1800], down]],
  [87, ['leftBrace', [1800, 10800], ([a, b], {y}) => [part(a) * y, part(b)]]],
  [88, ['rightBrace', [1800, 10800], ([a, b], {y}) => [part(a) * y, part(b)]]],
  [89, ['leftUpArrow', [9257, 18514, 6171], ([a, b, c]) => [part(2 * b) - part(a) - 1, toFull(a) / 2, part(c)]]],
  [90, ['bentUpArrow', [9257, 18514, 7200], ([a, b, c], {x, y}) => [(part(2 * b) - part(a) - 1) * x, (toFull(a) / 2) * x, part(c) * y]]],
  [91, ['bentArrow', [15126, 2912], ([a, b], {x, y}) => [part(12158 - 2 * b) * y, part(6079) * y, toFull(a) * x, part(12427) * x]]],
  [92, ['star24', [2700], star]],
  [93, ['stripedRightArrow', [16200, 5400], ([a, b], {x}) => [toHalf(b) * 2, toFull(a) * x]]],
  [94, ['notchedRightArrow', [16200, 5400], ([a, b], {x}) => [toHalf(b) * 2, toFull(a) * x]]],
  [96, ['smileyFace', [17520], ([a]) => [part(a - 16515)]]],
  [97, ['verticalScroll', [2700], same]],
  [98, ['horizontalScroll', [2700], same]],
  [101, ['uturnArrow', [], () => [6110, 5937, 5975, 9250, 14285].map(part)]],
  [102, ['curvedRightArrow', [12960, 19440, 14400], ([a, b, c], {x, y}) => [part(2 * b - a) * y - y, toFull(a) * y, toFull(c) * x]]],
  [103, ['curvedLeftArrow', [12960, 19440, 7200], ([a, b, c], {x, y}) => [part(2 * b - a) * y - y, toFull(a) * y, part(c) * x]]],
  [104, ['curvedUpArrow', [12960, 19440, 7200], ([a, b, c], {x, y}) => [part(2 * b - a) * x - x, toFull(a) * x, part(c) * y]]],
  [105, ['curvedDownArrow', [12960, 19440, 14400], ([a, b, c], {x, y}) => [part(2 * b - a) * x - x, toFull(a) * x, toFull(c) * y]]],
  [106, ['cloudCallout', [1350, 25920], balloon]],
  [107, ['ellipseRibbon', [5400, 5400, 18900], ([a, b, c]) => [part(b), middle(a), toFull(c)]]],
  [108, ['ellipseRibbon2', [5400, 16200, 2700], ([a, b, c]) => [toFull(b), middle(a), part(c)]]],
  ...[
    'Process',
    'Decision',
    'InputOutput',
    'PredefinedProcess',
    'InternalStorage',
    'Document',
    'Multidocument',
    'Terminator',
    'Preparation',
    'ManualInput',
    'ManualOperation',
    'Connector',
    'PunchedCard',
    'PunchedTape',
    'SummingJunction',
    'Or',
    'Collate',
    'Sort',
    'Extract',
    'Merge',
    'OfflineStorage',
    'OnlineStorage',
    'MagneticTape',
    'MagneticDisk',
    'MagneticDrum',
    'Display',
    'Delay',
  ].map((name, i) => [109 + i, [`flowChart${name}`]]),
  [176, ['flowChartAlternateProcess']],
  [177, ['flowChartOffpageConnector']],
  [182, ['leftRightUpArrow', [6480, 8640, 6171], ([a, b, c]) => [toHalf(b) * 2, toHalf(a), part(c)]]],
  [183, ['sun', [5400], same]],
  [184, ['moon', [10800], same]],
  [185, ['bracketPair', [3600], same]],
  [186, ['bracePair', [1800], same]],
  [187, ['star4', [8100], star]],
  [188, ['doubleWave', [1404, 10800], ([a, b]) => [part(a), -toHalf(b)]]],
  ...[
    'Blank',
    'Home',
    'Help',
    'Information',
    'ForwardNext',
    'BackPrevious',
    'End',
    'Beginning',
    'Return',
    'Document',
    'Sound',
    'Movie',
  ].map((name, i) => [189 + i, [`actionButton${name}`]]),
  [201, ['rect']],
  [202, ['rect']],
]);
[
  [14, 13],
  [178, 41],
  [179, 44],
  [180, 47],
  [181, 50],
].forEach(([one, other]) => PRESETS.set(one, PRESETS.get(other)));

const TRAPEZOID = 8;
const BLOCK_ARC = 95;
const CIRCULAR_ARROW = 99;

// The handles in the order of the file, with holes where one is the usual one.
// The result is {name, adjusts: [[name, value]], isUpsideDown}, or undefined if nobody knows the number
const presetOf = (number, handles, {cx, cy}) => {
  const least = Math.min(cx, cy);
  const size = least > 0 ? {x: cx / least, y: cy / least} : {x: 1, y: 1};
  const fill = usual => usual.map((value, i) => (handles[i] === undefined ? value : handles[i]));
  // these have angles
  if (number === BLOCK_ARC) {
    const [turn, inner] = fill([11796480, 5400]);
    const angles = [angle(turn), angle(180 * 65536 - turn)].map(value => Math.round(value * 60000) % 21600000);
    return {
      name: 'blockArc',
      adjusts: [...angles, Math.round(toHalf(inner) * 100000)].map((value, i) => [`adj${i + 1}`, value]),
    };
  }
  if (number === CIRCULAR_ARROW) {
    // the head of it is another one
    return {name: 'circularArrow', adjusts: [], isLost: true};
  }
  const [name, usual = [], convert = () => []] = PRESETS.get(number) || [];
  if (!name) return undefined;
  const values = convert(fill(usual), size);
  const isOnly = values.length === 1 && !/Connector/.test(name);
  const adjusts = values.map((value, i) => [isOnly ? 'adj' : `adj${i + 1}`, Math.round(value * 100000)]);
  // Excel repairs a hexagon that has one of its two numbers
  if (name === 'hexagon') adjusts.push(['vf', 115470]);
  return {name, adjusts, isUpsideDown: number === TRAPEZOID};
};

module.exports = {presetOf};
