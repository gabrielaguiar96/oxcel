const DEFAULT = {
  differentFirst: false,
  differentOddEven: false,
  oddHeader: null,
  oddFooter: null,
  evenHeader: null,
  evenFooter: null,
  firstHeader: null,
  firstFooter: null,
};

// The headers and footers of a new sheet. Excel shows those of the first page and of the even pages only
// if the sheet says that they differ, so to give one says it
const headerFooterOf = given => {
  const {firstHeader, firstFooter, evenHeader, evenFooter} = given || {};
  return Object.assign(
    {},
    DEFAULT,
    {
      differentFirst: !!(firstHeader || firstFooter),
      differentOddEven: !!(evenHeader || evenFooter),
    },
    given
  );
};

module.exports = headerFooterOf;
