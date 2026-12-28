// The types, as a project that uses the package sees them: spec/typescript has the code of two
// projects, and here it is only compiled
const fs = require('fs');
const path = require('path');
const {PassThrough} = require('stream');
const {expect} = require('chai');
const ts = require('typescript');

const ExcelJS = verquire('exceljs');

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

  it('take the code that ExcelJS takes', () => {
    expect(errorsOf('exceljs-code.ts', node)).to.deep.equal([]);
  });

  it('take `import ExcelJS from` with each option', () => {
    for (const options of [{}, {esModuleInterop: true}, {allowSyntheticDefaultImports: true}]) {
      expect(errorsOf('imports.ts', {...node, ...options}), JSON.stringify(options)).to.deep.equal([]);
    }
  });

  it('are right about `import ExcelJS from`', () => {
    const code = fs.readFileSync(path.join(root, 'spec/typescript/imports.ts'), 'utf8');
    for (const esModuleInterop of [false, true]) {
      const {outputText} = ts.transpileModule(code, {compilerOptions: {module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2019, esModuleInterop}});
      const found = {};
      // eslint-disable-next-line no-new-func
      new Function('require', 'exports', outputText)(() => ExcelJS, found);
      expect(found.isSame).to.equal(true);
      expect(found.cell.type).to.equal(found.type);
    }
    expect(Object.keys(ExcelJS)).not.to.include('default');
  });

  // the names in index.d.ts are those that the objects do not have
  it('know what the sheet of a stream does not have', () => {
    const source = fs.readFileSync(path.join(root, 'index.d.ts'), 'utf8');
    const [, union] = /type NotInWorksheetWriter =([^;]*);/.exec(source);
    const missing = union.match(/\w+/g);
    const [, sheet] = /\tinterface WorksheetOfWriter extends Worksheet {([\s\S]*?)\n\t\t}/.exec(source);
    expect(sheet.match(/Worksheet\['\w+'\]/g).map(type => type.slice(11, -2))).to.deep.equal(missing);
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream: new PassThrough()}).addWorksheet('S');
    const [, body] = /\nexport interface Worksheet {([\s\S]*?)\n}/.exec(source);
    const members = new Set((body.match(/^\t(readonly )?\w+(?=[?:(])/gm) || []).map(name => name.trim().replace('readonly ', '')));
    expect([...members].filter(name => !(name in writer)).sort()).to.deep.equal([...missing].sort());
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
