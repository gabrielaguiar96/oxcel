# oxcel

A drop-in replacement for [ExcelJS](https://github.com/exceljs/exceljs) with a Rust engine. Same API, same content in the files, a fraction of the time and memory.

> **Not released yet.** The main package is not on npm, so the install commands below do not work for now. The numbers are provisional too.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/gabrielaguiar96/oxcel/main/docs/benchmark-dark.svg">
  <img src="https://raw.githubusercontent.com/gabrielaguiar96/oxcel/main/docs/benchmark-light.svg" alt="Time and peak memory of ExcelJS 4.4.0 and oxcel. The table below has the numbers." width="800">
</picture>

## Install

Nothing changes in your code if you install it under the name of ExcelJS:

```sh
npm install exceljs@npm:oxcel@beta
```

Or use its own name:

```sh
npm install oxcel@beta
```

```js
const ExcelJS = require('oxcel'); // was: require('exceljs')

const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet('Sales');
sheet.columns = [{header: 'Client', key: 'client'}, {header: 'Total', key: 'total'}];
sheet.addRow({client: 'Ana', total: 10.5}).getCell('total').numFmt = '#,##0.00';
await workbook.xlsx.writeFile('sales.xlsx');
```

It needs Node 18 or Bun. There are binaries for Linux (x64 and ARM, glibc and musl), macOS (ARM and Intel) and Windows (x64). On any other system, a faster JavaScript engine takes their place. In the browser you get the original ExcelJS code, so nothing is faster there.

## How much faster

20,000 rows of 20 columns with texts, dates and money, on Linux x64 with one core, against `exceljs@4.4.0` from npm.

<!-- PROVISIONAL: measured with the machine busy. Measure again before the release. -->
<!-- table -->
| | | ExcelJS → oxcel | Faster | First call in the process | Faster | Peak memory |
| --- | --- | --- | --- | --- | --- | --- |
| Write plain values | Node 24 | 3.04 s → 0.19 s | **16×** | 3.63 s → 0.27 s | **14×** | 787 → 167 MB |
| Write a formatted export | Node 24 | 4.50 s → 0.39 s | **12×** | 5.98 s → 0.77 s | **7.8×** | 792 → 197 MB |
| Read every cell | Node 24 | 2.07 s → 0.25 s | **8.4×** | 2.62 s → 0.29 s | **9.1×** | 405 → 151 MB |
| Write plain values | Bun 1.5 | 1.97 s → 0.09 s | **23×** | 1.98 s → 0.21 s | **9.4×** | 533 → 143 MB |
| Write a formatted export | Bun 1.5 | 2.21 s → 0.16 s | **14×** | 2.56 s → 0.33 s | **7.9×** | 557 → 154 MB |
| Read every cell | Bun 1.5 | 1.78 s → 0.12 s | **15×** | 1.95 s → 0.24 s | **8.0×** | 382 → 126 MB |
<!-- /table -->

- *Write plain values* is `addRow` and `writeBuffer`, with the values ready. *Write a formatted export* starts from text: it also converts dates and money, and sets formats, widths, a header and a filter. *Read every cell* is `load` and a look at each cell.
- The times are the median of separate processes, after a first call. The first call has its own column, because the runtime has yet to compile the code.
- There is no database and no network in these numbers. If your export takes 5 s and 3 s of them are the query, oxcel can only help with the other 2.
- The peak memory is that of a whole process that does the work once.
- To run it yourself you need Rust, because it builds the engine. The work that is measured is in [bench/cases.js](bench/cases.js).

```sh
npm install && npm run build:native && npm install --prefix bench
node bench/run.js
```

## Is it the same as ExcelJS?

oxcel is a fork, not a rewrite: the whole API is there, and what the engine does not know goes to the original code. The test suites of ExcelJS pass, and more tests compare both libraries: random sheets, broken files, and files that other programs made. The [known differences](#known-differences-from-exceljs) are below. If you find another one, please open an issue.

## How it works

- Rows keep plain values (numbers, strings, booleans, dates) in compact arrays. A `Cell` object is created only when you ask for one.
- The engine reads and writes the sheet data and the zip container in one call each, outside the main thread.
- `stream.xlsx.WorkbookWriter` and `WorkbookReader` use the engine too, piece by piece.
- Everything else (styles, images, tables, validations, formulas, comments...) is still ExcelJS code. If a file is unusual, the original ExcelJS path handles it.

## Options

All are environment variables, and all are optional.

| Name | What it does | Default |
| --- | --- | --- |
| `OXCEL_ENGINE` | `rust`, `js` or `legacy` (the original ExcelJS code). Forces one and disables the fallback. | Rust if its binary loads, else JavaScript |
| `OXCEL_BINARY` | Path of the Rust binary (`oxcel.node` of the package `oxcel-<system>`). Set it when a bundler puts your server in one file and there is no `node_modules` next to it. If it does not load, that is an error. | The one that npm installed |
| `OXCEL_THREADS` | Threads of the Rust engine. | The cores the process may use, at most 8 |
| `OXCEL_MAX_UNPACKED_MB` | How much a file may grow when it is unzipped. A bigger file is refused with an error. | 1/8 of the memory (of the container, if it has a limit), at most 1024 |

## Known differences from ExcelJS

- A file that grows too much when it is unzipped is refused (`OXCEL_MAX_UNPACKED_MB`). ExcelJS has no limit, so a small malicious file can fill the memory of the server. The limit is for each file, not for all the files that load at the same time. `WorkbookReader` (streaming) reads files of any size, so there the limit is only for what it must keep at once: a row, a text, or a small part like the styles. All the shared strings are still in memory with `sharedStrings: 'cache'`, as in ExcelJS.
- oxcel starts from the last commit of ExcelJS, not from 4.4.0. So it also has what was never published: a fix for the styles of table columns, and pivot tables (experimental), with a `pivotTables` list in the models.
- A change made inside a rich text object while a write is still running is not in the file.
- The parts of the file are the same, but they are compressed in another way, which is several times as fast. A file is usually between 15% smaller and 13% bigger than with ExcelJS, and up to 20% bigger for a very wide table. Bun 1.5 on Linux has a better zlib than Node, so there a file of the streaming writer with a lot of text can be 30% bigger than with ExcelJS. For the smallest file, ask for it: `writeBuffer({zip: {compression: 'DEFLATE', compressionOptions: {level: 9}}})`.
- ExcelJS breaks an emoji now and then in a file with a lot of text. oxcel does not.
- A sheet with a table and a note written by ExcelJS is a damaged file for Excel ([#1369](https://github.com/exceljs/exceljs/issues/1369), [#1429](https://github.com/exceljs/exceljs/issues/1429)), because two elements are in the wrong order. oxcel writes them in the order of the format, in the streaming writer too.
- When it reads a stream (`WorkbookReader`), ExcelJS breaks some characters like `é` in a large file, can lose the shared strings, and waits for ever if the input closes too early. oxcel gives the right text and an error.
- The streaming classes have a zip reader and writer of their own, so `archiver`, `unzipper`, `tmp` and `uuid` are gone. `workbook.zip` of `WorkbookWriter` is not an archiver any more. With a path, `WorkbookReader` makes no temporary files; with a stream, its temporary files cannot be left behind.
- With a sheet that has an error in the middle, `WorkbookReader` may give a few more rows than ExcelJS before the error.
- An image with invalid base64 text may give other bytes.
- Internals are not the same: `row._cells` is built when you ask for it, so direct edits to it may be lost, and `_rows` and the style of a cell are not always own properties.

The API reference is the [ExcelJS documentation](docs/exceljs.md).

## License

MIT. oxcel is a fork of ExcelJS, Copyright (c) 2014-2019 Guyon Roche. The full commit history and the original license are kept. It exists because of the work of its authors and contributors. The licenses of the Rust code in the binaries are in [THIRD-PARTY-LICENSES.txt](native/THIRD-PARTY-LICENSES.txt).
