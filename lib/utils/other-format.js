// The code of a format that is not in the usual file for a browser: scripts/build.js puts {} in its place
module.exports = (part, name) => {
  if (Object.keys(part).length) return part;
  throw new Error(
    `The usual file of oxcel for the browser does not know the ${name} format. ` +
      '@oxcel/exceljs/dist/exceljs.formats.min.js does'
  );
};
