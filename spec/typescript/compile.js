// Lets Node take the .ts files of this folder: mocha --require spec/typescript/compile
const fs = require('fs');
const ts = require('typescript');

const compilerOptions = {module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2019};

// eslint-disable-next-line node/no-deprecated-api
require.extensions['.ts'] = (module, name) => {
  const {outputText} = ts.transpileModule(fs.readFileSync(name, 'utf8'), {compilerOptions, fileName: name});
  module._compile(outputText, name);
};
