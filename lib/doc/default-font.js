// All the parts of the font of the cells without one, which Excel needs
const defaultFontOf = font => ({
  size: 11,
  color: {theme: 1},
  name: 'Calibri',
  // a scheme says that the font is the one of the theme, and not the one with the name
  ...(font && font.name ? {} : {family: 2, scheme: 'minor'}),
  ...font,
});

module.exports = {defaultFontOf};
