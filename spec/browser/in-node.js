// Runs these tests in Node with the file for the browser: npm run build && npm run test:browser
// They are written for Jasmine, so that a page can run them too. bench/browser.js uses the file in real browsers
const chai = require('chai');

global.ExcelJS = require('../../dist/exceljs.js');

global.expect = value => ({
  toEqual: other => chai.expect(value).to.deep.equal(other),
  toContain: part => chai.expect(value).to.include(part),
  toBeTruthy: () => chai.assert(value, `${value} is not truthy`),
});
