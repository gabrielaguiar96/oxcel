// The types, as a project that uses the package sees them: spec/typescript has the code of two
// projects, and here it is only compiled
const path = require('path');
const {expect} = require('chai');
const ts = require('typescript');

const root = path.join(__dirname, '../..');
// the compiler looks for them from the current directory
const typeRoots = [path.join(require.resolve('@types/node/package.json'), '../..')];

const errorsOf = (file, options) => {
  const program = ts.createProgram([path.join(root, 'spec/typescript', file)], {
    noEmit: true,
    strict: true,
    module: ts.ModuleKind.CommonJS,
    moduleResolution: ts.ModuleResolutionKind.NodeJs,
    typeRoots,
    ...options,
  });
  return ts.getPreEmitDiagnostics(program).map(({file: at, start, messageText}) => {
    const {line} = at ? at.getLineAndCharacterOfPosition(start) : {};
    return `${at ? path.relative(root, at.fileName) : ''}:${line + 1} ${ts.flattenDiagnosticMessageText(messageText, '\n')}`;
  });
};

describe('types', function() {
  this.timeout(60000);

  const node = {target: ts.ScriptTarget.ES2019, types: ['node']};
  const browser = {types: []};

  it('take what the documentation shows', () => {
    expect(errorsOf('usage.ts', node)).to.deep.equal([]);
  });

  it('take it with skipLibCheck too', () => {
    expect(errorsOf('usage.ts', {...node, skipLibCheck: true})).to.deep.equal([]);
  });

  it('need no types of Node', () => {
    const lib = ['lib.es2018.d.ts', 'lib.dom.d.ts'];
    expect(errorsOf('browser.ts', {...browser, target: ts.ScriptTarget.ES2018, lib})).to.deep.equal([]);
  });

  it('need no async generators', () => {
    const lib = ['lib.es2015.d.ts', 'lib.dom.d.ts'];
    expect(errorsOf('browser.ts', {...browser, target: ts.ScriptTarget.ES2015, lib})).to.deep.equal([]);
  });
});
