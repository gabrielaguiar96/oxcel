// The index in `media` of the picture that a rel points to, or undefined. Its name can be anything:
// `Picture 1.png` is `Picture%201.png` in the rel of some programs
module.exports = (target, mediaIndex) => {
  const [, name] = /(?:^|\/)media\/([^/]+)$/.exec(target || '') || [];
  if (!name || !mediaIndex) return undefined;
  if (mediaIndex[name] !== undefined) return mediaIndex[name];
  try {
    return mediaIndex[decodeURIComponent(name)];
  } catch (error) {
    // a % that is only a %
    return undefined;
  }
};
