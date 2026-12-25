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

## Options

All are environment variables, and all are optional.

| Name | What it does | Default |
| --- | --- | --- |
| `OXCEL_ENGINE` | `rust`, `js` or `legacy` (the original ExcelJS code). Forces one and disables the fallback. | Rust if its binary loads, else JavaScript |
| `OXCEL_THREADS` | Threads of the Rust engine. | The cores the process may use, at most 8 |
| `OXCEL_MAX_UNPACKED_MB` | How much a file may grow when it is unzipped. A bigger file is refused with an error. | 1/8 of the memory (of the container, if it has a limit), at most 1024 |

The size limit is the one intended difference from ExcelJS, which has none: a small malicious file can fill the memory of the server.

The API reference is the [ExcelJS documentation](docs/exceljs.md).

## License

MIT. oxcel is a fork of ExcelJS, Copyright (c) 2014-2019 Guyon Roche. The full commit history and the original license are kept.
