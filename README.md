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
| `OXCEL_BINARY` | Path of the Rust binary (`native/oxcel.<system>.node`). Set it when a bundler puts your server in one file: the binary is not in the bundle. If it does not load, that is an error. | The one in the package |
| `OXCEL_THREADS` | Threads of the Rust engine. | The cores the process may use, at most 8 |
| `OXCEL_MAX_UNPACKED_MB` | How much a file may grow when it is unzipped. A bigger file is refused with an error. | 1/8 of the memory (of the container, if it has a limit), at most 1024 |

## Known differences from ExcelJS

- A file that grows too much when it is unzipped is refused (`OXCEL_MAX_UNPACKED_MB`). ExcelJS has no limit, so a small malicious file can fill the memory of the server. The limit is for each file, not for all the files that load at the same time.
- oxcel starts from the last commit of ExcelJS, not from 4.4.0. So it also has what was never published: a fix for the styles of table columns, and pivot tables (experimental), with a `pivotTables` list in the models.
- A change made inside a rich text object while a write is still running is not in the file.
- The parts of the file are the same, but they are compressed in another way, which is several times as fast. A file is usually between 15% smaller and 13% bigger than with ExcelJS, and up to 20% bigger for a very wide table. For the smallest file, ask for it: `writeBuffer({zip: {compression: 'DEFLATE', compressionOptions: {level: 9}}})`.
- ExcelJS breaks an emoji now and then in a file with a lot of text. oxcel does not.
- An image with invalid base64 text may give other bytes.
- Internals are not the same: `row._cells` is built when you ask for it, so direct edits to it may be lost, and `_rows` and the style of a cell are not always own properties.

The API reference is the [ExcelJS documentation](docs/exceljs.md).

## License

MIT. oxcel is a fork of ExcelJS, Copyright (c) 2014-2019 Guyon Roche. The full commit history and the original license are kept.
