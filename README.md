# oxcel

Drop-in replacement for [ExcelJS](https://github.com/exceljs/exceljs) with a Rust engine and a JavaScript fallback. Same API, same files, less time and memory.

> Work in progress. Not published yet.

```js
const ExcelJS = require('oxcel'); // was: require('exceljs')
```

## How it works

- Rows keep plain values (numbers, strings, booleans, dates) in compact arrays. A `Cell` object is created only when you ask for one.
- The engine reads and writes the sheet data and the zip container in one call each.
- Everything else (styles, images, tables, validations, formulas, comments...) is still ExcelJS code. If a file is unusual, the original ExcelJS path handles it.

`OXCEL_ENGINE=rust|js|legacy` forces an engine and disables the fallback.

The API reference is the [ExcelJS documentation](docs/exceljs.md).

## License

MIT. oxcel is a fork of ExcelJS, Copyright (c) 2014-2019 Guyon Roche. The full commit history and the original license are kept.
