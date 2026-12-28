// The texts of the cells, notes and headers of an .ods
const {textOf} = require('./xml');

const PARAGRAPHS = ['text:p', 'text:h'];
const SKIPPED = ['office:annotation', 'office:annotation-end', 'text:note', 'text:ruby-text'];
// the parts of a text that Excel has a code for, in a header
const MAX_SPACES = 32767;

// Text of the file with line breaks is only how the file looks
const tidy = text => (/[\t\r\n]/.test(text) ? text.replace(/ *[\t\r\n]\s*/g, ' ') : text);

// Calls `add(text, style names, link)` for each piece
const walk = (item, add, styles = [], link = undefined) => {
  item.children.forEach(child => {
    if (typeof child === 'string') {
      add(tidy(child), styles, link);
      return;
    }
    const {name, attributes} = child;
    if (SKIPPED.includes(name) || name.startsWith('draw:')) return;
    if (name === 'text:s')
      add(' '.repeat(Math.min(parseInt(attributes['text:c'], 10) || 1, MAX_SPACES)), styles, link);
    else if (name === 'text:tab') add('\t', styles, link);
    else if (name === 'text:line-break') add('\n', styles, link);
    else if (name === 'text:a') walk(child, add, styles, attributes['xlink:href'] || link);
    else if (name === 'text:span')
      walk(child, add, [...styles, attributes['text:style-name']], link);
    else walk(child, add, styles, link);
  });
};

const paragraphsOf = item => {
  const found = [];
  item.children.forEach(child => {
    if (PARAGRAPHS.includes(child.name)) found.push(child);
    else if (
      child.name === 'text:list' ||
      child.name === 'text:list-item' ||
      child.name === 'text:section'
    )
      found.push(...paragraphsOf(child));
  });
  return found;
};

// {text, richText, links}. `fontOf(names)` gives the font of a piece
const readText = (item, fontOf) => {
  const runs = [];
  const links = [];
  paragraphsOf(item).forEach((paragraph, i) => {
    const add = (text, styles, link) => {
      if (link !== undefined && !links.includes(link)) links.push(link);
      if (!text) return;
      const font = styles.length ? fontOf(styles) : undefined;
      const last = runs[runs.length - 1];
      if (last && last.font === font) last.text += text;
      else runs.push(font ? {font, text} : {text, font});
    };
    if (i) {
      const last = runs[runs.length - 1];
      if (last) last.text += '\n';
      else add('\n', []);
    }
    walk(paragraph, add);
  });
  const text = runs.map(run => run.text).join('');
  const isRich = runs.some(run => run.font);
  return {
    text,
    links,
    richText: isRich
      ? runs.map(({font, text: own}) => (font ? {font, text: own} : {text: own}))
      : undefined,
  };
};

module.exports = {readText, paragraphsOf, walk, textOf};
