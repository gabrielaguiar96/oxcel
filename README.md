# oxcel

A drop-in replacement for [ExcelJS](https://github.com/exceljs/exceljs) with a Rust engine. Same API, same content in the files, a fraction of the time and memory.

> oxcel is new. Test it with your own files before you rely on it, and please [tell me](https://github.com/gabrielaguiar96/oxcel/issues) if one comes out different.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/gabrielaguiar96/oxcel/main/docs/benchmark-dark.svg">
  <img src="https://raw.githubusercontent.com/gabrielaguiar96/oxcel/main/docs/benchmark-light.svg" alt="Time and peak memory of ExcelJS 4.4.0 and oxcel. The table below has the numbers." width="800">
</picture>

## Install

```sh
npm install @oxcel/exceljs
```

If you use ExcelJS already, you can install it under that name, and nothing changes in your code:

```sh
npm install exceljs@npm:@oxcel/exceljs
```

```js
const ExcelJS = require('@oxcel/exceljs'); // was: require('exceljs')

const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet('Sales');
sheet.columns = [{header: 'Client', key: 'client'}, {header: 'Total', key: 'total'}];
sheet.addRow({client: 'Ana', total: 10.5}).getCell('total').numFmt = '#,##0.00';
await workbook.xlsx.writeFile('sales.xlsx');
```

It needs Node 18 or Bun, and it has no dependencies: npm installs oxcel and the binary for your system, and no package of anybody else. ExcelJS 4.4.0 brings almost 200. There are binaries for Linux (x64 and ARM, glibc and musl), macOS (ARM and Intel) and Windows (x64). On any other system, a faster JavaScript engine takes their place. The files in `dist/` for the browser have the JavaScript engine too, and pack the zip with what the browser itself has for it.

## How much faster

20,000 rows of 20 columns with texts, dates and money, on one core of a Linux machine of GitHub Actions, against `exceljs@4.4.0` from npm.

<!-- table -->
| | | ExcelJS → oxcel | Faster | First call in the process | Faster | Peak memory |
| --- | --- | --- | --- | --- | --- | --- |
| Write plain values | Node 24 | 2.51 s → 0.14 s | **18×** | 3.43 s → 0.20 s | **18×** | 702 → 142 MB |
| Write a formatted export | Node 24 | 2.69 s → 0.16 s | **17×** | 3.51 s → 0.30 s | **12×** | 690 → 154 MB |
| Read every cell | Node 24 | 1.55 s → 0.15 s | **10×** | 2.23 s → 0.25 s | **9.0×** | 418 → 145 MB |
| Write plain values | Bun 1.5 | 1.96 s → 0.11 s | **17×** | 2.42 s → 0.23 s | **10×** | 513 → 125 MB |
| Write a formatted export | Bun 1.5 | 1.82 s → 0.14 s | **13×** | 2.44 s → 0.33 s | **7.4×** | 527 → 132 MB |
| Read every cell | Bun 1.5 | 1.58 s → 0.09 s | **17×** | 2.08 s → 0.22 s | **9.6×** | 355 → 115 MB |
<!-- /table -->

- *Write plain values* is `addRow` and `writeBuffer`, with the values ready. *Write a formatted export* starts from text: it also converts dates and money, and sets formats, widths, a header and a filter. *Read every cell* is `load` and a look at each cell.
- The times are the median of separate processes, after a first call. The first call has its own column, with the time that the library takes to load, because the runtime has yet to compile the code. Each round starts with another amount of garbage in memory, the same for all libraries, because the moment of a big garbage collection can change one of these numbers by a third.
- There is no database and no network in these numbers. If your export takes 5 s and 3 s of them are the query, oxcel can only help with the other 2.
- The peak memory is that of a whole process that does the work once. About 100 MB of it (70 MB when reading) is Node and the input data, which are there before the work starts.
- [Three machines](https://github.com/gabrielaguiar96/oxcel/actions/runs/52655814692) did the same work, and the table is the one in the middle. With Node, the gains on the three were 17.7× to 18.3×, 16.8× to 17.1× and 10.0× to 10.5×. All the results are in [bench/results](bench/results).
- To run it yourself you need Rust, because it builds the engine. The work that is measured is in [bench/cases.js](bench/cases.js).

```sh
npm install && npm run build:native && npm install --prefix bench
node bench/run.js
```

### And against other libraries

The same work on the same machine with Node 24, after a first call. Each library has the code its own documentation asks for ([bench/others.js](bench/others.js)), and [a check](bench/check.js) makes sure that the files have the same content.

<!-- others -->
| | Write plain values | Peak memory | Write a formatted export | Peak memory | Read every cell | Peak memory |
| --- | --- | --- | --- | --- | --- | --- |
| [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0 | 2.51 s | 702 MB | 2.69 s | 690 MB | 1.55 s | 418 MB |
| [hucre](https://github.com/productdevbook/hucre) 1.4.0 | 0.74 s | 320 MB | 0.89 s | 371 MB | 0.83 s | 387 MB |
| [documonster](https://github.com/documonster/documonster) 0.36.0 | 1.29 s | 440 MB | 1.42 s | 436 MB | 1.50 s | 364 MB |
| oxcel | 0.14 s | 142 MB | 0.16 s | 154 MB | 0.15 s | 145 MB |
<!-- /others -->

### And in the browser

The same work in a page, on the same machine. ExcelJS and oxcel have a file for it in `dist/`, and esbuild makes one of the others. Each measure opens the browser again, and [bench/browser.js](bench/browser.js) also checks that the files have the same content.

<!-- browsers -->
| | | [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0 | [hucre](https://github.com/productdevbook/hucre) 1.4.0 | [documonster](https://github.com/documonster/documonster) 0.36.0 | oxcel |
| --- | --- | --- | --- | --- | --- |
| Chromium 161 | Write plain values | 1.85 s | 0.64 s | 1.11 s | **0.49 s** |
| Chromium 161 | Write a formatted export | 1.98 s | 0.72 s | 1.17 s | **0.53 s** |
| Chromium 161 | Read every cell | 1.07 s | 0.65 s | 1.05 s | **0.25 s** |
| Firefox 162 | Write plain values | 2.65 s | 0.92 s | 1.55 s | **0.52 s** |
| Firefox 162 | Write a formatted export | 2.78 s | 1.07 s | 1.71 s | **0.58 s** |
| Firefox 162 | Read every cell | 1.77 s | 1.03 s | 1.37 s | **0.33 s** |
| WebKit (Safari) 27 | Write plain values | 1.56 s | 0.44 s | 1.06 s | **0.38 s** |
| WebKit (Safari) 27 | Write a formatted export | 1.60 s | 0.56 s | 1.19 s | **0.41 s** |
| WebKit (Safari) 27 | Read every cell | 1.53 s | 0.59 s | 0.88 s | **0.19 s** |
<!-- /browsers -->

hucre and documonster (the successor of `@cj-tech-master/excelts`) are in pure TypeScript with no dependencies, and they do things that oxcel does not, such as PDF. They have an API of their own, so you rewrite the code that uses ExcelJS. With oxcel you keep it.

## Is it the same as ExcelJS?

oxcel is a fork, not a rewrite: the whole API is there, and what the engine does not know goes to the original code. The test suites of ExcelJS pass, and more tests compare both libraries: random sheets, broken files, and files that other programs made. The [known differences](#known-differences-from-exceljs) are below. If you find another one, please open an issue.

## Charts

`addChart` puts a chart of Excel in a sheet. The place is as in `addImage`, and TypeScript knows all the options:

```js
sheet.addRows([['Month', 'Sales', 'Costs'], ['Jan', 120, 80], ['Feb', 150, 95], ['Mar', 170, 90]]);
sheet.addChart({type: 'column', data: 'A1:C4', title: 'Sales and costs'}, 'E2:L18');
```

There are columns, bars, lines, areas, pies, doughnuts, scatter, bubble, radar and stock charts, two types in one chart, second axes, axes of dates, trendlines, error bars, labels, colors and fonts. It works in `WorkbookWriter` and in the browser too. `workbook.addChartsheet` makes a sheet that is only a chart. [All the options](docs/exceljs.md#charts) are in the documentation. The charts of a file are not changed, only kept, as the next part says, and `getCharts()` tells what they are about.

## Charts and macros of a file

oxcel cannot change the charts that a file already has, and has no API for macros, slicers and much more, but it does not lose them: read a file, change cells, write it, and they are there. All that it does not know is kept as it is, and it never runs or opens any of it. Excel may ask to update the links to other workbooks, as it does with the first file.

```js
await workbook.xlsx.readFile('report.xlsm');
workbook.getWorksheet('Data').getCell('B2').value = 99;
await workbook.xlsx.writeFile('new.xlsm'); // the charts and the macros are in it
await workbook.xlsx.writeFile('new.xlsx'); // the charts only
await workbook.xlsx.writeBuffer({macros: true}); // send it as .xlsm
workbook.warnings.forEach(({worksheet, message}) => console.log(worksheet, message)); // what is not in it
```

- **Macros.** Excel does not open a `.xlsx` with a macro in it, so the name of the file decides. A buffer or a stream has no name: without `macros: true` it is a `.xlsx` without macros, as with ExcelJS. `writeFile('new.xlsx', {macros: true})` is an error. Sheets of Excel 4 macros, dialog sheets and the changes of the ribbon follow the same rule.
- **What is kept:**
  - charts of all types, text boxes, shapes, groups, SmartArt, chart sheets, and links to other workbooks;
  - pivot tables with their data, pivot charts, slicers and timelines, connections, query tables and the data model;
  - form controls, ActiveX and embedded objects, conversations in the comments, how a note looks, a picture behind the sheet or in the header;
  - sparklines, dynamic arrays, pictures in cells, sorted ranges and filters of tables, protected ranges, scenarios, custom views, ignored errors, phonetic texts;
  - table styles, the colors of the workbook, custom properties, custom XML, printer settings, and what a newer Excel adds to the parts that oxcel writes itself.
- **Pivot tables.** oxcel does not calculate them. If the cells that one is about have changed, Excel refreshes it when it opens the file. So it does if one is about many ranges and one of them has changed. If one of them is gone, it does not, and the table keeps its data.
- **Sheets.** What is in a sheet goes where the sheet goes: away with `removeWorksheet`, and to a copy with `sheet.model = otherSheet.model`. If a sheet has a new name, the charts, the pivot tables, the formulas, the names, the rules and the links follow it in the file. If it is gone, the charts, formulas, names and rules say `#REF!`, as in Excel, and a pivot table keeps the data that it has. So does one whose cells are all gone. A chart in a copy is about the cells of the copy if it was about its own sheet. A slicer is only in the first of the copies.
- **Rows and columns.** With `spliceRows`, `insertRow`, `spliceColumns` and the others, all this moves with the cells: the place of a chart and the cells that it is about, the cells of controls, shapes and queries, sparklines, pivot tables, ranges and the criteria of a filter. A chart, a control or a shape of a cell that is gone says `#REF!`, as in Excel. The query of a table knows the columns and rows that you add or remove, and the next refresh leaves your columns there. All this moves only if the change pushes or pulls a value, a note or a merge. So a sheet can be emptied and filled again, and its charts show the same cells as before.
- **What is still lost,** because it would be wrong in the new file or has no meaning there:
  - a digital signature of the file: any change makes it invalid. The one of the macros stays;
  - the history of a shared workbook: it does not have the new changes;
  - the order in which Excel calculates the formulas (`calcChain`): Excel makes it again;
  - the folder where the file was, and its version in the cloud;
  - what needs a part that is missing in the file, is damaged or has a wrong type;
  - a conversation whose note you change or remove, a slicer whose table is gone, and the query of a table when none of its columns is left.
- **`workbook.warnings`** says which of these were in your file, after you read it and after you write it: `{feature, worksheet, count, message}`. Nothing is there for `calcChain` and the folder.
- The streaming classes (`WorkbookReader` and `WorkbookWriter`) keep none of this. After the last row, `reader.warnings` says what the file has and a stream does not give ([more](docs/exceljs.md#what-a-stream-does-not-give)). Only an item with the feature `parts` is about damage.

## How it works

- Rows keep plain values (numbers, strings, booleans, dates) in compact arrays. A `Cell` object is created only when you ask for one.
- The engine reads and writes the sheet data and the zip container in one call each, outside the main thread.
- `stream.xlsx.WorkbookWriter` and `WorkbookReader` use the engine too, piece by piece.
- Everything else (styles, images, tables, validations, formulas, comments...) is still ExcelJS code. If a file is unusual, the original ExcelJS path handles it.

## Old .xls files

`workbook.xlsx.readFile`, `read` and `load` also open an `.xls` of Excel 97 to 2003, and most of those of Excel 5.0 and 95. You get a normal workbook, to look at, to change and to save as an `.xlsx`:

```js
await workbook.xlsx.readFile('old.xls');
workbook.warnings.forEach(({worksheet, message}) => console.log(worksheet, message));
await workbook.xlsx.writeFile('new.xlsx');
```

The content of the file decides, not its name: an `.xlsx` with the name `.xls` opens as always.

- **It reads** the values, dates and texts with more than one font, formulas with their results, what-if data tables, number formats, fonts, colors, fills, borders, alignment, widths and heights, merged cells, frozen panes, what a window shows, what is hidden, links, names, comments, images, data validations, conditional formattings, filters with their criteria, the setup of the paper with its breaks and headers, the protection with its passwords, the theme with its pictures and the properties of the document. In a formula of Excel 97 to 2003 the words over a column can be its name, as in `=SUM(Price)`; the formula has the cells in their place, as in Excel 2007.
- **It keeps** what ExcelJS has no place for, and puts it in the new file as it was: how an image is cut or turned, the images in the headers and footers, scenarios, the views that a user made of the workbook, ranges with their own password and the users who do not need it, the ranges that a sheet consolidates, errors to ignore, how a range or a filter is sorted (also by a color), how the workbook calculates, the names of the cell styles, how to say a Japanese text, the settings that Windows has for a printer, the XML that a program put in the file, and the properties that you made.
- **Macros** (VBA) stay with their signature, if you save the workbook as an `.xlsm`. See [Charts and macros of a file](#charts-and-macros-of-a-file). Those of Excel 5.0 and 95 are not read. Sheets with macros of Excel 4.0 stay too, with their cells, formulas, names, notes, buttons and page, and are in an `.xlsm` and not in an `.xlsx`; a warning says what Excel has not in such a sheet, like merged cells. If the file that you save does not have a sheet with macros, a cell with a formula about it, or about a name that needs it, has its last value there and not the formula. Your workbook keeps the formula, and a warning with the feature `formulas` has the number of these cells, and the first 100 of each sheet in `cells` and `formulas`. A formula without a value stays, and so does a new one of yours if the `.xls` has no formula about such a sheet. From an `.xlsm` to an `.xlsx`, all formulas stay, as in ExcelJS.
- **Charts**, in a sheet or as a sheet of their own, become charts of an `.xlsx`: every type, with their axes, titles, labels, trendlines, error bars, colors, pictures and fonts. If Excel 2007 or later saved the `.xls`, they look as it says there. A theme that only the chart has comes too. A few things come out close and not the same: a label that somebody moved in a pie or a doughnut, and the few kinds of gradient that the new format does not have. They give a warning. So does a label that somebody moved to the side in a bar chart that lies on its side, which is not at the same place, and one in a pie with a second pie next to it, which is where Excel puts it. What somebody drew in a chart is still there: shapes, texts, lines, groups and images, at the same place of the chart. An `.xlsx` cannot say that one of them is not locked or not printed, so that gives a warning. A chart in a sheet keeps the paper, margins and header that it has for when it is printed alone. If a sheet that is a chart was printed with the form or the size of the chart, it now fills the page, with a warning.
- **Shapes and text boxes** become those of an `.xlsx`: every form that Excel 97 to 2003 has, lines that hold on to other shapes, forms that somebody drew by hand, and groups in groups with the images and charts in them. They keep their place, turn, colors, gradients, patterns, pictures, lines, arrows, shadow, text with its fonts, link, macro and the cell that a text comes from. Excel 2007 and later write each shape and picture in an `.xls` once more, as an `.xlsx` has it. If that is good, they look as it says there, with all that the old format does not have, like a glow, a form in 3D or a color of the theme. If not, `workbook.warnings` tells how many of them lose a part: a form in 3D, an arrow that goes around, a shadow in perspective, or a line with a pattern. The shapes and images of Excel 5.0 and 95 are read too, also in a file of Excel 97 to 2003 that another program wrote with them.
- **WordArt** becomes a box with the same words, font, size, colors, line, shadow and place, and its letters have the same one of the 40 forms, with its handles. There is a warning for the room between the letters if somebody changed it, which comes out close and not the same, for letters in a mirror, which Excel may not show so, for a handle where an `.xlsx` cannot have it, and for the forms of a WordArt from before Excel 97, which comes out flat.
- **Form controls**, like buttons, check boxes, option buttons, lists, scroll bars and spinners, also those of Excel 5.0 and 95, become those of an `.xlsx`, with their cell, their list or items, their macro, what they show now, their text and colors. One that was in a group comes out of it and stays where it was, with a warning: it is behind the group if it was behind all that is in it, and in front of it if not. A dialog sheet stays as one, with its frame, its controls, and what its buttons and letters do. Like the macros, it is in an `.xlsm` and not in an `.xlsx`.
- **Tables** (the lists of Excel 2003) stay tables, with their name, columns, filters, order, totals, style, comment and the looks of their parts. The file says which columns have a formula of their own, but not the formula: it comes from the cells, and there is a warning if they do not agree. The style that new tables get stays, if it is one of Excel. There is also a warning for a table that Excel would repair in an `.xlsx`, like two in the same place, and for a connection with a SharePoint list or an XML file. The table styles that somebody made are not read: a table with one looks plain, also with a warning.
- **Queries to other data**, to a page, a text file or a database, stay queries, with their connection, options, parameters, columns and table. All the connections of the workbook stay, also those that nothing uses. **If a connection has a password, anybody who opens the new `.xlsx` as a zip can read it there as plain text**, so look at `xl/connections.xml` before you give the file of somebody else to other people. oxcel never opens a connection. But a query that refreshes when the file opens still does so in the new one: Excel then goes to that address or database, after it asks the user or not, as its settings say. An `.xls` says the characters of a text file with a number that only Excel knows. That gives a warning, and if they look wrong after a refresh, choose them again. The queries of Excel 5.0 and 95 are not read.
- **Pivot tables** stay pivot tables, with their fields, items, filters, order, totals, groups, formulas of fields and of items, options, style, looks and the copy of their data. So do what Excel 2007 adds: filters by label, by value and by date, and a table in compact form. oxcel does not calculate them: Excel does when somebody refreshes the table, or when it opens the file if the cells of the source have changed. Their data may be in another workbook, in a database or in several ranges, and stays so. Those of a cube are not read, nor are those with a formula for an item that uses a date. The cells of these are there, with a warning. A chart of a pivot table stays one, with its buttons. A conditional format that goes with a pivot table stays on the cells that it has, with a warning too. What was selected in a pivot table is not kept.
- **Documents of other programs**, like one of Word or a second workbook in a sheet, and **ActiveX controls** keep all their data, their picture, their place, their cells, their license and their macro. They are objects in the new file, so `getImages()` does not have their pictures. Oxcel does not open or run them. One that was in a group comes out of it too, with a warning. A picture of cells, that Excel makes with its camera, still shows the same cells in Excel 2010 and later. One that is only a link to another file keeps the link and its picture in the sheet; the copy of it that Excel had beside the link is left out, with a warning, because an `.xlsx` has no place for it. Those of Excel 5.0 and 95 stay too. Those in a chart or in a sheet with macros, and the links to a part of a document or to a program that is open (DDE), are only a picture, with a warning.
- **Links to other workbooks** stay, with the formulas, names, charts, macros and controls that use them, the place of the other workbook, and the last values that Excel had from it. In a formula the other workbook is a number, as in every `.xlsx`: `[1]Sheet1!A1`. Data that comes from a program that is open (DDE) stays too. So does a link to a document of another program (OLE), with its last values; the copy of the document that Excel had is left out, with a warning. There is also a warning if the file does not say where the other workbook is, which is so if LibreOffice made the `.xls` and the workbook is on a page.
- **Hyperlinks** stay, also the one of an empty cell, of a cell with a formula, and of many cells at once. `cell.value` has a formula without its link, and the link of an empty cell is only in the file that comes out. A cell that had more than one keeps the last one, and `workbook.warnings` tells how many are lost.
- **It does not read** the history and users of a shared workbook, how to publish it as a web page, and the settings of a printer of a Mac. Their cells are there. A formula with `GETPIVOTDATA` becomes its last value if oxcel reads no pivot table of the file. Excel 97 to 2003 only keeps the names of the columns that a range was sorted by, and an `.xlsx` needs its place too, so that is not there. A template becomes a normal workbook. `workbook.warnings` tells you when a file has one of these.
- **Names that an `.xlsx` cannot have**, like `TAX2010`, which is now a cell because there are more columns, get a line before them as in Excel: `_TAX2010`. The formulas and the links have the new name. So does a table with such a name. The code of a macro, and a text that a formula with `INDIRECT` uses, still have the old one: there is a warning with the feature `renamedNames` if the file has macros, or if the old name is a text in such a formula, or in a cell while there is one. A name that a formula puts together out of pieces, like `INDIRECT("TAX"&2010)`, is only found if a cell has it as a result.
- **Names that Excel does not take.** Some programs write them, and Excel opens such an `.xls`, but it has to repair an `.xlsx` with them. A name with a space or another sign gets a line there: `my tax` is `my_tax`. One like `R2D2`, which Excel reads as a row and a column, is `_R2D2`. A macro with the name of a function of Excel, like `Sum`, is `_xludf.Sum` in the formulas, so that Excel does not calculate with its own. A sheet with more than 31 letters, or with one of `* ? : / \ [ ]`, gets a shorter name or a line. The formulas and links follow, and `workbook.warnings` has the old name of the sheet (`renamedSheets`). Another workbook with `[ ]` in its name, or in that of a sheet that a formula uses, gets `( )` or a line there, with a warning (`externalNames`). It also tells of a text with more than the 32,767 letters that Excel takes in a cell (`longTexts`): oxcel keeps it whole, and Excel cuts it.
- **There may be a loss without a warning.** We know of none, but look at the new file before you throw the old one away.
- As with an `.xlsx`, the saved file has Calibri 11 as its default font, and Excel measures the columns with that font. So if the default font of the old file is wider, its columns come out narrower.
- **A damaged file** opens if its data is there, as with an `.xlsx`. A bad piece of a drawing, a chart, a comment, a rule, a name, a format, a row or the setup of the paper is left out, and `workbook.warnings` says so. A sheet that is not where the file says is found. If a cell, its number format, the texts of the cells or the end of a sheet are not whole, you get an error, because data that is missing must not look like data that was never there. It says the sheet, and the cell if it is known: `The .xls file is damaged or incomplete: a cell is cut, in the cell B7 of the sheet "Sales"`. `error.part` is `Workbook/Sales`, or `Workbook` if it is about all of the sheets. If you want what is left of it, see [What is left of a damaged file](#what-is-left-of-a-damaged-file).
- **A workbook that is protected** is encrypted by Excel, with a password that Excel tries by itself, so nobody is asked for one. Such an `.xls` opens here too, and the new file has the same protection but is not encrypted. An `.xls` with any other password gives an error; an `.xlsx` [opens with it](#files-with-a-password). So do files of Excel 4.0 and older, and those of Excel 5.0 and 95 in Chinese, Japanese or Korean.
- Only the Rust engine does it, on a server. The JavaScript engine, the original ExcelJS code and the browser give an error that says so. `WorkbookReader` (streaming) does not read an `.xls` either, and nothing writes one.

## Binary workbooks (.xlsb)

`readFile`, `read`, `load`, `readRows` and `listSheets` also open an `.xlsb`, with each engine, and in the browser with [another file](#in-the-browser-with-all-formats). It is the same package as an `.xlsx`, with most of its parts in binary. oxcel makes of each one the XML that Excel writes, and then it is read as any other `.xlsx`:

- **It has all that an `.xlsx` has here**: values, formulas, styles, tables, names, conditional formats, validations, notes, pictures, charts, macros, sparklines, links to other workbooks, and what oxcel keeps without knowing it.
- **It does not keep** pivot tables, slicers, timelines and queries to other data. Their cells are there, with a warning.
- A formula with something that oxcel does not know becomes its last value, with a warning.
- An encrypted `.xlsb` opens with [its password](#files-with-a-password).
- `WorkbookReader` (streaming) does not read an `.xlsb`, `allowIncomplete` does nothing for it, and nothing writes one.

## OpenDocument (.ods)

The format of LibreOffice, which Excel and Google Sheets open too. `readFile`, `read`, `load`, `readRows` and `listSheets` read it, whatever its name is, and it can be written, with each engine, and in the browser with [another file](#in-the-browser-with-all-formats):

```js
await workbook.xlsx.readFile('sales.ods');
await workbook.xlsx.writeFile('sales.ods');                  // the name says the format
const buffer = await workbook.xlsx.writeBuffer({format: 'ods'}); // and here the option
```

- **Both ways it has** values, formulas, number formats, fonts, fills, borders, alignment, texts with more than one font, merged cells, widths and heights, groups, hidden rows and columns, links, notes, pictures, names, conditional formats, data validations, filters, frozen panes, page setup with headers and footers, print areas, page breaks, and the title and author of the file. The formulas are those of Excel in the workbook, and those of OpenDocument in the file.
- **It does not have** charts, shapes, pivot tables, sparklines and macros, in either way. A table becomes its range with a filter, and a formula with `Sales[Price]` gets the cells. A gradient or a pattern becomes one color. The password of a protected sheet is lost, and the sheet stays protected.
- `workbook.warnings` says what was lost, after the read and after the write. The write does not change your workbook, so the same one can go to an `.xlsx` with all of it.
- A formula with something that Excel does not have becomes its last value, with a warning.
- LibreOffice shows the conditional formats of an `.ods` that oxcel wrote. Excel opens the file and does not show them: for Excel, write an `.xlsx`.
- LibreOffice knows sheets with names that Excel does not take. They get a shorter name or a line, also in the formulas.
- An `.ods` with a password does not open, and none is written. `WorkbookReader` and `WorkbookWriter` (streaming) and `allowIncomplete` do not know the format. An `.xlsx` is written faster.

### In the browser with all formats

The file that a page gets by itself has no `.xlsb` and `.ods`, because few pages need them and it would be a quarter bigger. There, such a file gives an error that says so. `dist/exceljs.formats.min.js` is the same with both:

```js
import ExcelJS from '@oxcel/exceljs/dist/exceljs.formats.min.js';
```

## What is left of a damaged file

A download that stopped, or a disk with a bad place, leaves a file that Excel wants to repair. By default it is an error, for an `.xlsx` and for an `.xls`. With `allowIncomplete` you get what is left, and `workbook.warnings` says what is not there:

```js
await workbook.xlsx.readFile('half.xlsx', {allowIncomplete: true});
workbook.warnings.filter(({feature}) => feature === 'incomplete').forEach(console.log);
// {feature: 'incomplete', worksheet: 'Sales', part: 'xl/worksheets/sheet1.xml', count: 41, lastCell: 'C812', cells: ['B7', ...],
//  message: 'The file is damaged or incomplete, and the sheet lacks at least 41 things. The last cell that could be read is C812...'}
```

- There is one of these warnings for each sheet that lacks something. `count` is **at least** how much: nobody can know how many cells came after the place where a file ends. A warning without a `worksheet` is about something else, like the pictures or the styles.
- `cells` has the cells before `lastCell` that are not whole: the first 1,000 of each sheet, and 100,000 of a file. **The value is `null`** if it is not there. **A number whose format is lost is a plain number**, also if it was a date. The texts and the number formats of an `.xlsx` are in parts of their own, and Excel writes these after the sheets. So a file that ends too early often has numbers and no texts.
- A sheet that is lost is there without cells, with its warning.
- No value of an `.xlsx` is a guess. A part of it whose bytes are not those that somebody wrote is lost as a whole, because nobody knows which of them are wrong. That is only for a file that does not open without the option: one that still opens, with another byte in a value, gives that other value, and a warning with the feature `parts` says that [the checksum of the part is wrong](#known-differences-from-exceljs). An `.xls` has no such check at all: there, a byte that is wrong inside a number gives another number, with or without this option. And if an `.xls` lost the table that says where its pieces are, they are read one after the other, as Excel almost always writes them.
- It is still an error if no value is left, if the file has a password, if it goes over a limit, or if the part with the names of the sheets is lost. Excel writes that part at the start of an `.xlsx`, but LibreOffice, openpyxl and others write it near the end, so little can be done for a file of theirs that ends too early.
- It changes nothing for a file that opens without it, and takes no time there. `readRows` and `listSheets` have it too. The browser and `WorkbookReader` (streaming) do not.
- If you save the workbook, the new file is a good one, and nothing in it says what was lost.

## Files with a password

```js
await workbook.xlsx.writeFile('salaries.xlsx', {password: 'a long one'});
await workbook.xlsx.readFile('salaries.xlsx', {password: 'a long one'});
```

- The whole file is encrypted, as Excel does it: AES with 256 bits, SHA-512 and 100,000 rounds. Nobody opens it without the password, and nobody can get it back if it is lost. `worksheet.protect` is something else: it only asks people not to change a sheet.
- It reads the files of Excel 2007 and later and of LibreOffice, also in the browser and with each engine. It does not need the Rust one.
- Without the password, or with a wrong one, the error has the `code` `OXCEL_PASSWORD`.
- If somebody changed the encrypted file without the password, `workbook.warnings` has an item with the feature `parts`.
- A file that you read with a password has none when you write it, unless you give one again.
- `WorkbookReader` and `WorkbookWriter` (streaming) cannot do it. An `.xls` opens only with the password that Excel tries by itself.

## Files from people you do not know

A server that opens the files of its users needs to know that no file can take it down: not with its size, not with its time, and not with a bug in the reader. `readRows` reads the file in another process that has limits. If the file goes over one, that process ends, and you get an error.

```js
const express = require('express');
const {readRows} = require('@oxcel/exceljs');

const app = express();
const answers = {
  OXCEL_MEMORY: [422, 'The file is too big'],
  OXCEL_TIMEOUT: [422, 'The file is too big'],
  OXCEL_LIMIT: [422, 'The file has too many sheets, rows or columns'],
  OXCEL_PASSWORD: [422, 'The file has a password, or this is not the right one'],
  OXCEL_INVALID_FILE: [422, 'This is not an Excel file'],
  OXCEL_CRASHED: [422, 'The file cannot be read'],
  OXCEL_BUSY: [503, 'Try again in a minute'],
};

app.post('/import', express.raw({type: () => true, limit: '20mb'}), async (request, response, next) => {
  // without a body, Express gives an object
  if (!Buffer.isBuffer(request.body)) return response.status(400).send('Send a file');
  const rows = [];
  try {
    const options = {values: 'plain', maxSheets: 5, maxRows: 20000, maxCols: 50, memoryMB: 256, timeoutMs: 20000};
    for await (const block of readRows(request.body, options)) {
      if (block.formulasWithoutResult) return response.status(422).send('Open the file in Excel, save it and try again');
      for (const {number, values} of block.rows) rows.push({line: number, client: values[1], total: values[2]});
    }
    response.send(`${rows.length} rows`);
  } catch (error) {
    const [status, text] = answers[error.code] || [];
    // not the fault of the file. Express 4 does not see an error that an async function throws
    if (!status) return next(error);
    response.status(status).send(text);
  }
});
```

It takes a path, a `Buffer`, a `Uint8Array` or an `ArrayBuffer` with an `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods` or `.csv`, in Node and in Bun. Each step of the loop gives `{sheet: {id, name, state, type}, rows: [{number, values}], formulasWithoutResult, warnings}`, with up to 1,000 rows of one sheet. A sheet without rows comes once, with an empty list. The next rows wait until you ask for them, so your server never has the whole file in memory if it does not keep the rows. An error can come after some rows did: write them in a transaction, or keep them until the end. To leave the loop, with `break` or an error, ends the process.

| Option | What it does | Default |
| --- | --- | --- |
| `memoryMB` | The memory for the file, more than the 40 to 70 MB that an empty process needs. | 1/4 of the memory (of the container, if it has a limit), from 64 to 512 |
| `timeoutMs` | How long you wait for the rows. The time that you take between two blocks does not count. | 30000 |
| `maxProcesses` | How many files are read at the same time. The others wait for their turn, for `timeoutMs` at most. | 2 |
| `maxResultMB` | About how much memory all the rows may need in your server, if you keep them. A small file can repeat a long text in millions of cells. | `memoryMB` |
| `maxSheets`, `maxRows`, `maxCols`, `maxCells` | More than this is an error, never a file that is cut. `maxRows` is for each sheet. Only cells with a value count, whatever size the sheet says it has. In merged cells each one has the value of the first, if `repeatMerged` is not `false`. | No limit |
| `sheets` | Only these, by name or by place from 1: `['Data', 2]`. The places are those of `listSheets`. The cells of the others are not read, and `maxSheets` does not count them. One that is not there, or that has no rows, like a chart sheet, is an error. | All worksheets |
| `values` | `'plain'` gives a number, a text, a boolean, a `Date`, `{error: '#N/A'}`, or `null` for an empty cell: the result of a formula, and the text of a link or of a text with many fonts. Without it, the values are those of `row.values`. Most files are [read much faster](#the-small-program) with it. | |
| `repeatMerged` | `false`: in merged cells only the first one has the value. A row that has nothing else is not there. | `true` |
| `warnings` | `'cells'` gives only the warnings about what is in the cells and the names of the sheets, and not, for example, that a chart is lost. An `.xls` needs it to be read by [the small program](#the-small-program). | All |
| `format` | `'csv'` or `'excel'`. Only the name of a path that ends with `.csv` says that it is a CSV, so a `Buffer` with one needs this. | `'excel'` |
| `csv` | `dateFormats`, `sheetName` and `parserOptions` of `workbook.csv.read`, for example `{parserOptions: {delimiter: ';', encoding: 'windows-1252'}}`. No functions: they cannot go to another process. An option that is not known is an error. | [See below](#a-csv) |
| `allowIncomplete` | `true` gives [what is left of a damaged Excel file](#what-is-left-of-a-damaged-file) in place of an error. Look at `warnings` for the feature `incomplete`. | `false` |
| `password` | The password of an [encrypted `.xlsx`](#files-with-a-password). It goes to the other process through a pipe, not in its command line. | |
| `signal` | An `AbortSignal` that stops the read. | |

| `error.code` | What happened |
| --- | --- |
| `OXCEL_MEMORY` | The file needs more memory than `memoryMB`, or grows more than `OXCEL_MAX_UNPACKED_MB`, or its rows have more than `maxResultMB` |
| `OXCEL_TIMEOUT` | It took longer than `timeoutMs` |
| `OXCEL_LIMIT` | It has more sheets, rows, columns or cells than you want |
| `OXCEL_NO_SHEET` | It has no sheet with a name or place that `sheets` asks for, or that sheet has no rows |
| `OXCEL_PASSWORD` | It has a password. Give it in the option `password` for an `.xlsx`; for an `.xls` only the one that Excel tries by itself works |
| `OXCEL_INVALID_FILE` | It cannot be read, and the message is that of an ordinary read. Or it has no worksheet, like a document of Word. The message says if it is an .odt, a web page with the name of an .xls, or a CSV without `format` |
| `OXCEL_CRASHED` | The process broke, or sent something that is not right. Your server did not break |
| `OXCEL_BUSY` | There was no turn for it in `timeoutMs` |
| `OXCEL_NOT_STARTED` | The process did not start, or [its file](#in-a-bundle) is not there |

A path that cannot be opened has the code of the system, like `ENOENT`. An abort gives the reason of the signal.

`listSheets` tells you what is in a file before you read its rows. It does not read the cells, so it is quick for a big file too. It has the same process, the same errors, and the options `memoryMB`, `timeoutMs`, `maxProcesses`, `maxSheets`, `signal`, `format`, `csv`, `password` and `allowIncomplete`. With that last one the sheets that lack cells are in the list too, and `readRows` says which ones they are.

```js
const {sheets, hasMacros} = await listSheets(file);
// [{id: 1, name: 'Data', state: 'visible', type: 'worksheet'}, {id: 2, name: 'Panel', state: 'visible', type: 'chartsheet'}]
if (hasMacros) throw new Error('Send a file without macros');
const visible = sheets.filter(({state, type}) => state === 'visible' && type === 'worksheet').map(({name}) => name);
for await (const {rows} of readRows(file, {sheets: visible})) save(rows);
```

The list has the sheets in the order of Excel, also those without rows: their `type` is `chartsheet`, `dialogsheet` or `macrosheet`. A `readRows` without `sheets` leaves these out, and `maxSheets` does not count them.

`hasMacros` is for those of VBA and of Excel 4.0, in an `.xlsm`, an `.xlsb` and an `.xls`, and for the macros of an `.ods`. `readRows` never runs them. It does not look for other things that may be dangerous, like links or embedded files.

- **Formulas.** Some programs write a formula and not its result. That is no empty cell, so `formulasWithoutResult` counts them in each block. With `plain` their value is `null`. A result that is an empty text counts as a result: here it is `''`, and `row.values` of an ordinary read leaves it out.
- **Damaged files.** `warnings` is the `workbook.warnings` of an ordinary read, the same list in each block. An item with the feature `parts` says that a part of the file is missing or damaged, or that its checksum is wrong, and which one. If there is no data without that part, the read is an `OXCEL_INVALID_FILE`, and `error.part` is its name. `allowIncomplete` gives [what is left](#what-is-left-of-a-damaged-file).
- **Dates** of a CSV are in UTC, as those of an Excel file always are. `workbook.csv.read` uses the time zone of the server.
- **Memory.** The process watches itself every 5 ms, and the system refuses it more than about 128 MB over the limit. Linux does it with `RLIMIT_DATA`, Windows with a job, macOS with `RLIMIT_AS`. With Bun on Linux and macOS, that second limit leaves about 1 GB more for the objects of JavaScript, and only the first one stops them earlier. Without the Rust engine there is only the first one. If the system refuses the second one, there is a warning with the feature `memory`, in `warnings` of each block and of `listSheets`. If a whole Linux machine has no memory left, the system ends this process before your server.
- **Secrets.** The process gets the language, `OXCEL_ENGINE`, `OXCEL_THREADS`, `OXCEL_BINARY`, `OXCEL_MAX_UNPACKED_MB` and what the system needs to start it, and no other variable of your environment. Bun does not read an `.env` for it. It writes no files, and it ends if your server does. It is not a sandbox: it runs as the same user, and can open the same files. Your server does not trust it: what it sends is JSON, and the server checks its size, its order and each value, and counts your limits again. For [the small program](#the-small-program) it counts `maxCells` and `maxResultMB` only when they come near, to save memory. So if a file ever took that program over, the server could get nearly two times these two before it stops.
- **Time.** Each read has a new process, and nothing of a file is there for the next one. With [the small program](#the-small-program) that costs about 2 ms. With the one in JavaScript it is 50 ms on a fast machine, and up to 250 ms on a slow one. A sheet of 500,000 rows and 10 columns took 3 s on a machine of GitHub Actions, and needed 420 MB.
- It is not in the browser. It is tested with Node 18, 20 and 24 and with Bun.

### The small program

With `values: 'plain'`, `readRows` first tries `oxcel-rows`, a small program in Rust that only reads rows. It is in the same package as the Rust engine. It does not start a JavaScript engine. With Node 24 and 2 cores, a file of 1,000 rows and 14 columns took 7 ms in place of 103 ms, and one of 50,000 rows took 0.14 s in place of 0.38 s. The process that reads them needed 2 MB in place of 66 MB, and 18 MB in place of 137 MB.

- It reads `.xlsx`, `.xlsm` and, with `warnings: 'cells'`, `.xls`. The other process, in JavaScript, reads an `.xlsb`, an `.ods`, a CSV, a file with a password, and all that has `allowIncomplete`.
- It refuses what it does not know for sure, before it gives a row, and then the process in JavaScript reads the file. So the rows, the warnings and the errors are the same, and only the time and the memory are others.
- The limits are the same: the memory, the time, and what you count.
- `OXCEL_READER=js` turns it off.

### A CSV

A CSV does not say how it was written, and Excel writes it in the way of each country. So `readRows` looks at the file first. Each block has what it took: `csv: {delimiter: ';', encoding: 'utf8'}`.

- **Delimiter.** It is the one of `parserOptions`, if there is one. Else it is that of a first line `sep=;`, that only Excel knows and that is no row. Else the first line with a text decides: if it has no comma out of quotes, but semicolons or tabs, it is the one that it has more of. All others have a comma. If that is not sure, because more lines have as many semicolons or tabs, like `10,5;20` or the lines after a title, each block has a warning with the feature `delimiter`. Then pass a `delimiter`.
- **Encoding.** A file that starts with the mark of UTF-8 or UTF-16 is read in that one, whatever you say. The others are in UTF-8, or in the `encoding` of `parserOptions`: `utf8`, `utf16le`, `utf16be`, `latin1` or `windows-1252`. Nobody can be sure of the encoding of a file without a mark, so `readRows` does not guess. If the text is not in UTF-8, each block has a warning with the feature `encoding`, that says what to do.
- A number like `1.234,50` stays a text, and so does a date that is not in `dateFormats`.
- `05-03-2026` is the 3rd of May, as in ExcelJS. For the dates of Brazil and most of Europe, pass `csv: {dateFormats: ['DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD']}`.

`workbook.csv` does none of this: it has a comma and UTF-8 if you do not say something else, like ExcelJS.

### In a bundle

If a bundler puts your server in one file, make a second file of `lib/isolated/oxcel-child.js`, next to it:

```sh
esbuild server.js node_modules/@oxcel/exceljs/lib/isolated/oxcel-child.js --bundle --platform=node --outdir=dist --entry-names=[name]
bun build server.js node_modules/@oxcel/exceljs/lib/isolated/oxcel-child.js --target=bun --outdir=dist --entry-naming=[name].[ext]
```

It goes next to the executable file of `bun build --compile` too. `OXCEL_CHILD` can say that it is in another place. A single executable application of Node cannot use `readRows`. The Rust engine needs `OXCEL_BINARY`, as always in a bundle. Copy `oxcel-rows` (`oxcel-rows.exe` on Windows) of the same package next to that file, and [the small program](#the-small-program) works too. Without it `readRows` does the same in more time.

### In Cloudflare Workers

It works there as in a page, with no compatibility flag. `wrangler` takes the file for the browser by itself:

```js
import ExcelJS from '@oxcel/exceljs';

export default {
  async fetch(request) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await request.arrayBuffer());
    workbook.worksheets[0].addRow(['Ana', 10.5]);
    return new Response(await workbook.xlsx.writeBuffer());
  },
};
```

It is the JavaScript engine, and there are no files: use `load` and `writeBuffer`. A Worker has 128 MB of memory, so a big file can be too much for it. Each change of oxcel is tested in `workerd`, the program that runs the Workers.

## Options

All are environment variables, and all are optional.

| Name | What it does | Default |
| --- | --- | --- |
| `OXCEL_ENGINE` | `rust`, `js` or `legacy` (the original ExcelJS code). Forces one and disables the fallback. | Rust if its binary loads, else JavaScript |
| `OXCEL_BINARY` | Path of the Rust binary (`oxcel.node` of the package `oxcel-<system>`). Set it when a bundler puts your server in one file and there is no `node_modules` next to it. If it does not load, that is an error. | The one that npm installed |
| `OXCEL_CHILD` | Path of `oxcel-child.js`, for [`readRows`](#files-from-people-you-do-not-know) in a bundle. | The one next to oxcel, or next to your server |
| `OXCEL_READER` | Path of [`oxcel-rows`](#the-small-program), for `readRows`. `js` does not use it. | The one next to `OXCEL_BINARY`, or the one that npm installed |
| `OXCEL_THREADS` | Threads of the Rust engine. | The cores the process may use, at most 8 |
| `OXCEL_MAX_UNPACKED_MB` | How much a file may grow when it is unzipped, or when an `.xls` becomes a workbook. A bigger file is refused with an error. | 1/8 of the memory (of the container, if it has a limit), at most 1024 |

## Known differences from ExcelJS

- An old `.xls` opens ([more](#old-xls-files)), and so do an `.xlsb` ([more](#binary-workbooks-xlsb)) and an `.ods` ([more](#opendocument-ods)), which can be written too. ExcelJS gives an error. Every workbook has a list `warnings`. It says what of a file is not in the workbook, or not in the file that you wrote. For most `.xlsx` files it is empty. For an `.xls` it does not have everything yet.
- A damaged file opens if its data is there. Without a drawing, the notes, a table, a chart, the theme, the properties or the relations of a sheet, or with only a piece of them, the workbook has the rest, and `workbook.warnings` has an item with the feature `parts` that names the part. ExcelJS gives an error for most of these. If the workbook, a sheet, or the texts or styles that its cells use cannot be read, the error says which part it is: `The file is damaged: xl/worksheets/sheet1.xml ends too early (2:911: ...)`. `error.part` is its name, and `error.cause` is the error of the parser. A link to cells after the last column of a sheet (`XFD`) is left out, also with a warning. Files without one of these parts at all open as in ExcelJS, now with a warning, with one exception: if the texts of the cells (`xl/sharedStrings.xml`) are missing, ExcelJS puts numbers in their place, and oxcel gives an error. A part that can be read, but whose checksum in the zip is wrong, is read and kept, and it has a warning too: one of its values may be another one. ExcelJS says nothing. There is no such warning if the checksum in the file is a zero, as some programs write it. A file that the Rust engine reads needs nothing else. For the others, such as a zip that is unusual or a read without that engine, it needs Node 20.15 or 22.2. **For a picture, the warning comes only after you write the workbook again**, because to look at big pictures would make each read slower, and the one who writes them calculates their checksum anyway. There is none for a picture that you did not write again, or if the original code of ExcelJS wrote the file, as it does with an unusual `zip` option. `WorkbookReader` (streaming) gives the same rows as ExcelJS, and at the end its `warnings` say what was not whole, but it does not look at the checksums. Of the theme and of kept parts of more than 1 MB only the start and the end are looked at, unless you ask for all with `load(buffer, {checkParts: true})`. With the option `allowIncomplete` you get [what is left of a damaged file](#what-is-left-of-a-damaged-file).
- The parts of a file may have any names. The rels say what a part is, so a sheet in `xl/worksheets/hoja.xml` or `/Data/Sheet1.XML` opens, and so do the texts, the styles, the themes and the pictures, also with `WorkbookReader` (streaming). ExcelJS knows them only by the names that Excel gives them, and opens the workbook without the others. A new file has the usual names. In a stream, a sheet with a usual name that the workbook does not know is there too, as with ExcelJS, and `reader.warnings` says so at the end. A part that nobody has named yet waits in memory or in a temporary file, as a sheet before the shared strings does.
- A sheet whose `sheetId` in the file is above 1,000,000 gets another `id`. Excel gives them up to 65,534. ExcelJS makes a list with a place for each number, and a file with one of some billions keeps the server busy for a minute.
- A file that grows too much when it is unzipped is refused (`OXCEL_MAX_UNPACKED_MB`). ExcelJS has no limit, so a small malicious file can fill the memory of the server. The limit is for each file, not for all the files that load at the same time. For files from people you do not know, [`readRows`](#files-from-people-you-do-not-know) has limits for memory and time too. `WorkbookReader` (streaming) reads files of any size, so there the limit is only for what it must keep at once: a row, a text, or a small part like the styles. All the shared strings are still in memory with `sharedStrings: 'cache'`, as in ExcelJS.
- A sheet or a `sharedStrings.xml` of more than 512 MB opens and is written, also without streaming. ExcelJS makes one string of it, and Node has none so long (`Invalid string length`). `OXCEL_MAX_UNPACKED_MB` is the limit here too, so with less than about 5 GB of memory you have to raise it. For now this needs one of the engines: a file that only the original code can read, shared strings with phonetic texts (furigana), and every other part still have the limit of 512 MB, with an error that says so.
- oxcel starts from the last commit of ExcelJS, not from 4.4.0. So it also has what was never published: a fix for the styles of table columns, and pivot tables (experimental), with a `pivotTables` list in the models.
- A change made inside a rich text object while a write is still running is not in the file.
- The parts of the file are the same, but they are compressed in another way, which is several times as fast. A file is usually between 15% smaller and 13% bigger than with ExcelJS, and up to 20% bigger for a very wide table. Bun 1.5 on Linux has a better zlib than Node, so there a file of the streaming writer with a lot of text can be 30% bigger than with ExcelJS. For the smallest file, ask for it: `writeBuffer({zip: {compression: 'DEFLATE', compressionOptions: {level: 9}}})`.
- ExcelJS breaks an emoji now and then in a file with a lot of text. oxcel does not.
- A sheet with a table and a note written by ExcelJS is a damaged file for Excel ([#1369](https://github.com/exceljs/exceljs/issues/1369), [#1429](https://github.com/exceljs/exceljs/issues/1429)), because two elements are in the wrong order. oxcel writes them in the order of the format, in the streaming writer too.
- `addChart`, `getCharts` and `removeChart` of a worksheet, and `addChartsheet`, `chartsheets` and `removeChartsheet` of a workbook, make [charts](#charts). ExcelJS has none. The model of a worksheet has a list `charts`, and that of a workbook a list `chartsheets`, only if there is one.
- The charts of a file, pivot tables, slicers, controls, sparklines, macros and all else that oxcel has no API for are still there after you read a file and write it. ExcelJS loses them, so a file of oxcel has more parts. See [Charts and macros of a file](#charts-and-macros-of-a-file).
- `writeFile` with a name that ends with `.xlsm`, `.xltm` or `.xlam` writes a file of that type. The one of ExcelJS does not open in Excel.
- A drawing with other prefixes than those of Excel (openpyxl writes such files) is an error in ExcelJS. oxcel reads it, and its pictures are in `getImages()`.
- `addPivotTable` also works on a sheet that came from a file. In ExcelJS it is an error.
- When it reads a stream (`WorkbookReader`), ExcelJS breaks some characters like `é` in a large file, can lose the shared strings, and waits for ever if the input closes too early. oxcel gives the right text and an error.
- The streaming classes have a zip reader and writer of their own, so `archiver`, `unzipper`, `tmp` and `uuid` are gone. `workbook.zip` of `WorkbookWriter` is not an archiver any more. With a path, `WorkbookReader` makes no temporary files; with a stream, its temporary files cannot be left behind.
- `load` and `writeBuffer` have one of their own too, without `jszip`. All the options of `zip` still work. An option that is wrong, such as an unknown `compression`, or a picture without its data is an error of `writeBuffer`; with ExcelJS that call never ends. Its `type` may also be `uint8array` or `array`, that give an empty file in ExcelJS. The result is always a Buffer.
- The streams are those of Node, not of the package `readable-stream`. `WorkbookReader` takes one of any version of that package.
- A text in a cell that the formula of another cell fills, as `TRANSPOSE`, `FILTER` or a what-if data table do, is written as Excel does it. In the file of ExcelJS Excel shows `#VALUE!` there until it calculates the sheet, so for ever in a workbook that calculates only by hand. A text with fonts loses them there, as in Excel.
- A number that Excel does not have (`NaN`, `Infinity`) or an invalid date is the error `#NUM!` in the file, and as the result of a formula it is left out. The file of ExcelJS is damaged for Excel.
- A cell that has the formula of another cell, when the file does not say which one or has it later, has only its last result, as with ExcelJS. `workbook.warnings` counts these cells (`formulas`).
- With `WorkbookReader` (streaming), a cell that has the formula of another cell (a shared formula) has its own text, such as `A3+1`, the same as with `workbook.xlsx.load`. ExcelJS gives `''`. If the cell with the text comes later or is not there, it is `''` and `reader.warnings` counts it.
- In a file with an indent, a text or a formula in a stream does not end with the space before the next element. In ExcelJS `a` is `a\n  `.
- `reader.warnings` of a stream says what the file has and a stream does not give, such as charts, images and macros, so it has items for good files too. Damage is only `feature === 'parts'`.
- The result of a formula in a cell with a date format is a date only if it is a number. ExcelJS makes an invalid date of a text, and then writes a damaged file.
- A text that looks like an escape of the format, such as `CODE_x0041_1`, comes back as it was (in ExcelJS it is `CODEA1`), and `WorkbookReader` reads those escapes. They may have small letters too, as `_x000d_`, and are also in a formula, in its result and in a text that is in the cell.
- `<b val="0"/>` in a file is not bold, and the same for italic, strike and outline. In ExcelJS it is.
- A file without a theme (Google Sheets, LibreOffice and others) gets the one of a new file when it is written. In ExcelJS the new file is damaged. The theme is always `theme1.xml`. It keeps its pictures, which some of the themes of Office have; ExcelJS loses them, and then Excel does not find what the theme asks for.
- A file with a prefix in the names of its elements, like `<x:row>` (the Open XML SDK, HAN CELL and other programs), is read as any other. ExcelJS stops with an error such as `Cannot read properties of undefined`. Properties of the document that ExcelJS does not know are passed over.
- A row without a number comes after the row before it, and a cell without an address after the cell on its left, as the format says. ExcelJS stops with `Invalid row number in model`.
- A file without styles, or with only some parts of them, is read. In ExcelJS it is an error.
- A sheet of a file keeps its name, also `History` or one with more than 31 characters, so the formulas that use it still work. ExcelJS does not open the file. The names that you give have the same rules as before.
- A string in a file that has a text and then parts with a format is read as rich text, and the phonetic text of a string in a cell is not a part of the string. `WorkbookReader` gives all the parts of a rich text in a cell, not only the last one.
- A button with `<br>` in its text does not stop the reading of the file.
- A `\` before a letter, a digit or another character that means something stays in `numFmt`, so `0.00\m` is a number and not a date, and it is the same format when it is written. ExcelJS removes it. Before a space, `/`, `-` and the like it is still removed.
- A cell without a style has the format of the first style of the file. Excel makes it a general one, but some programs put a date there, and then such a cell is a date. In ExcelJS it is a number.
- The number formats 27 to 36, 50 to 62, 67 to 70 and 81, that Excel has for Chinese, Japanese, Korean and Thai, are read, so their dates are dates. The file does not say the language: `numFmt` is the one for Chinese (China), or for Thai where only Thai has it. In ExcelJS these cells are numbers without a format.
- The days before 1900-03-01 are the ones that Excel shows, when they are read and written, if the format of the cell has a year or a month. In ExcelJS they are one day off: 1900-01-01 is read as 1899-12-31. A duration (`[h]:mm`) has the same value as in ExcelJS, and `cell.duration` gives it in milliseconds.
- A "Strict Open XML" file keeps all that an ordinary one does: its charts, pictures, rules and controls. The new file has the ordinary names for them, as everything that oxcel writes.
- An hour without a date keeps all its digits: 22:24 is written as `0.933333333333333`, as in Excel, and not as `0.933333333334303`.
- The spaces at the start and at the end of the result of a formula stay when Excel opens the file. ExcelJS writes them without `xml:space`, and Excel takes them away.
- What Excel never writes but reads: a text in a `<![CDATA[...]]>`, `true` and `false` as words, and number formats that count from 0. In ExcelJS the text is lost, `false` is `true`, and the format is missing. A file that is not UTF-8 (ISO-8859-1, windows-1252, UTF-16 and others) has the right letters, also with `WorkbookReader` (streaming).
- A date as text (`t="d"`), as Excel writes it in the strict format, is read as a date. ExcelJS takes the year for a number.
- An invalid date in `created`, `modified` or `lastPrinted` is left out of the file. In ExcelJS `writeFile` stops with an error.
- If the active sheet is hidden, the first sheet that is not hidden is the active one in the file, because Excel shows the active sheet even when it is hidden. `workbook.views` stays as it is.
- A new `fill`, `font` or other part of the style of a cell, a row or a column that came from a file changes only that one. In ExcelJS it also changes all the others with the same style. The objects themselves are still shared, as there: write `cell.font = {...cell.font, bold: true}`, not `cell.font.bold = true`. For code that has the second one, `workbook.ownStyles = true` before you read the file (or the option `ownStyles` of `WorkbookReader`) gives each cell, row and column its own style, [at a cost](docs/exceljs.md#styles).
- `workbook.defaultFont` is the font of the cells without one. It can be set, also for `WorkbookWriter`. A file that is read and written keeps its own, and the styles with a name (`Percent`, `Good` and those of the user). In ExcelJS the font becomes Calibri 11 and those styles are gone.
- `cell.effectiveFont` is new: the font that Excel shows, also in a cell without one, where `cell.font` stays `undefined`.
- `justifyLastLine` of an alignment and `quotePrefix` of a style (the apostrophe before a text like `'007`) are read and written. ExcelJS loses them.
- A side of a border without a line (`style="none"`, or only a color) is not in `cell.border`.
- If the destination of `WorkbookWriter` fails or closes too early, `workbook.commit()` rejects. With ExcelJS it can wait for ever, and a path that cannot be opened ends the process. An error of the stream you give is in that promise too, also when nobody else listens to it.
- `WorkbookWriter` keeps some things that ExcelJS loses: the rich texts with `useSharedStrings` (there they all become the first one), the clones of a shared formula in later rows, icon sets with mixed icons, and `views`, `properties` or `pageSetup` that you change after `addWorksheet` and before the first committed row.
- `WorkbookWriter` has the option `date1904`, for a workbook whose first day is in 1904. The rows, the results of formulas, the data validations and the charts follow it. ExcelJS has no such option.
- `useSharedStrings: false` works in `xlsx.writeFile`, `write` and `writeBuffer`: the texts are in the sheets.
- `WorkbookReader` gives what ExcelJS loses: the names of the sheets in files of openpyxl, the dates (with `styles: 'cache'`) if the styles come after the sheets, `hidden` of rows and columns, `worksheet.columns`, and the result of a formula that is an error or `true`/`false` (there it is `NaN`, 1 or 0).
- In CSV, `parserOptions.headers` works (there it is an error), a field with nothing but spaces stays a text (there it is 0), and `encoding` can be `latin1` or `utf16le` in all three ways to write (there it is always UTF-8).
- oxcel reads and writes a CSV without `fast-csv` and Day.js. All the options of `fast-csv` 4.3 and the formats of Day.js still work. A few things are better than there: columns with the same empty name keep their values, a byte order mark in the middle of a file is a letter, a `\r\n` after a comment is always one end of a line, a `quote` or `delimiter` like `.` or `\` works, an option that is `undefined` is as if it was not there, `objectMode: false` loses nothing, and the message about a quote that never ends has 10,000 letters of the file, not all the rest of it.
- What your program does to its own Day.js does not reach a CSV any more. If npm had only one Day.js for both, `dayjs.locale('pt-br')` also changed the names of the months in `dateFormat` and `dateFormats` of ExcelJS, and a plugin could give them more letters. In oxcel the names are always in English. For others, write the text in `map`.
- In the clones of a shared formula, ExcelJS also changes what only looks like a cell: `'Q1 2024'!A1` becomes `'Q2 2024'!A2`, and so do texts and names of table columns. oxcel changes only the cells, and a cell out of the sheet is `#REF!`. It also moves whole columns and rows (`B:C` becomes `C:D`), which ExcelJS leaves as they are.
- With a sheet that has an error in the middle, `WorkbookReader` may give a few more rows than ExcelJS before the error.
- An image with invalid base64 text may give other bytes.
- Text like `__proto__` in a file or in a note cannot change the objects of your program. In ExcelJS, a file with it as the id of a conditional format breaks other libraries in the same process.
- A merge of more than 131,072 cells, like one of a whole sheet, does not make all these cells, so a small file with one cannot fill the memory. The same goes for merges that have more than a million cells together. The cells of such a merge are made when you ask for them. `rowCount` and `eachCell` know only the ones that are there.
- Defined names are kept as they are in the file: constants, formulas like `OFFSET(...)`, whole columns, `hidden`, and names that only one sheet knows. ExcelJS drops the first ones and makes the last ones global, so of two with the same name only one is left. The names of macros go away with the macros, and so do those of Excel 4 macro sheets. A name with a function of these macros, like `GET.CELL` or `EVALUATE`, is only in an `.xlsm`: Excel does not open an `.xlsx` with one. The hidden name that Excel has for the filter of a sheet follows `autoFilter`. A splice moves the names that are lists of ranges. Those that calculate, like `OFFSET(...)`, need `workbook.moveFormulas`.
- A name with more than 10,000 cells, or more than 100,000 cells for all the names of a file, is kept as a range, so a small file with one cannot fill the memory.
- A row that Excel made as high as its text stays so: when you change the text in Excel, it finds the height again. The same goes for the width of a column that nobody set, and for the usual height of a sheet. In a file of ExcelJS they are all fixed. A height or a width that you give in code is fixed, as before.
- `spliceRows`, `insertRow`, `duplicateRow`, `spliceColumns` and `row.splice` take everything that belongs to the cells with them: merges, notes, heights, hidden rows, page breaks, column keys and shared formulas. They remove the rows and columns at the end too, so `rowCount`, `columnCount` and `lastRow` are right after them. In ExcelJS these were left behind or lost, and a shared formula without its first cell made a file that could not be written.
- `spliceRows`, `insertRow`, `duplicateRow` and `spliceColumns` also move what is about the rows and columns of the sheet, as in Excel: names, data validations and conditional formats with their formulas (those of other sheets too), the auto filter, the print area and titles, tables and the pictures of the sheet. What is new in the middle of a range is in it. A rule about another sheet, as `A2<>Old!A2`, can become some rules, each right for its cells. What loses all its cells goes away, a name is `#REF!` in the file then, and a formula of a rule that loses its cell says `#REF!`. But if only empty cells move, as in a sheet that you empty and fill again with `addRow` or `insertRows`, all but the names stays where it is, as in ExcelJS. A row that gets other values in the same call (`spliceRows(5, 1, values)`) is the same row, so it keeps its rules and names. In ExcelJS these stay where they are, so they are about other cells after it.
- A table gets the rows and columns that come in the middle of it, and its columns the names in the header. There is an error, and nothing changes, if other cells come up and a splice takes away the header but not the whole table, or all the data when there is no place for the empty row that Excel needs. Pictures, and the charts and shapes of a file, move as their `editAs` says.
- After `worksheet.name = 'New'` the file has the new name in the formulas, names, rules, table columns and links that say the old one, and after `removeWorksheet` it has `#REF!` there. ExcelJS writes a name that no sheet has. Your workbook does not change, only the file, and a formula stays if there is a sheet for each of its names when you write it. If one of them was the name of another sheet before, `workbook.warnings` says so. A table or a column that is gone, as in `Sales[Amount]`, is `#REF!` in the file too, and ExcelJS writes a file that Excel repairs. With `workbook.moveFormulas = true` a new name goes to the formulas of your workbook at once.
- With `workbook.moveFormulas = true` the formulas of the cells follow too, in all the sheets: `SUM(A1:A9)` is `SUM(A1:A10)` after an `insertRow` in it. It is off as long as you do not ask for it, because scripts that write their formulas again after an `insertRow` would move them twice. oxcel does not calculate: a formula that has other cells now loses its `result`, and the file tells Excel to calculate when it opens it. Frozen panes stay as they are.
- A link to a place in the workbook is written as Excel does it, so it works in Google Sheets and WPS too, and it is read. The user gets it with the `#`: `#Sheet2!A1`. ExcelJS writes it as a link to a file and does not read the ones of Excel. The part of a link after the `#` and its `tooltip` are kept, and a link of many cells goes to each one that has a value.
- A formula with the result `0`, `false` or `''` has it in `cell.value`, in `cell.text` and in a CSV. ExcelJS leaves it out, so a copy of the value loses it.
- `cell.text` is a string for a link with rich text, and for the empty cells of a merge. ExcelJS gives an object or fails.
- `copy.model = worksheet.model` copies the merges too, and the borders of all their cells. `mergeCells` is not needed any more.
- A row that is hidden, in a group or with a style is in the file even if it has no cells. ExcelJS shows it again, or loses the style.
- The groups of rows and columns of a file stay open or closed as they are there. ExcelJS makes `collapsed` up from the levels, and oxcel does so only for a level that you set. In the model of a row, `collapsed` is what the file says.
- A size of a font (`10.5`), the angle of a gradient and the place where a sheet is split keep their fraction when you read a file, so `font.size` can be `10.5`. ExcelJS cuts them (`10`), and the new file has a smaller font.
- A picture with one cell keeps its exact size, and a window with a size of 0 (`views`) keeps it. ExcelJS makes some pictures a bit smaller, and writes 12000 and 24000 for the window.
- In the streaming reader, the fonts of a text with more than one font are whole, the same as those of `workbook.xlsx.load`. ExcelJS loses the name, the color (it has no value for one in RGB or of the palette, and no tint), the kind of underline and the strike there, and has `NaN` for the charset and a text for the number of a color of the theme. This is about the shared strings, where Excel keeps its texts. A text that is in the cell itself (`t="inlineStr"`) comes without its fonts from a stream, as with ExcelJS. With `inlineRichText: true` it has them.
- A time is the same number as in Excel: 07:00 is `0.2916666666666667`, so `=A1=TIME(7,0,0)` is true. ExcelJS writes `0.2916666666678793`. A date of a file that has parts of a millisecond keeps them for as long as you do not change it. In the streaming reader it does so with the option `exactDates: true`, because it takes some time for each date; without it the date is that of the whole millisecond, as in ExcelJS. A number that is a whole millisecond in the 15 digits that Excel shows is written as Excel has it.
- The characters that XML has no place for (`\r`, `\u0001`...) stay in the texts of a file that has them. ExcelJS loses them. In a new workbook they are left out, as in ExcelJS, and with `controlCharacters: true` in the options of the write they are in the file, as Excel writes them.
- `&lt;` in the result of a formula is `&lt;`, and not `<`.
- The formats of money and numbers that a file has only as a number (5 to 8 and 41 to 44, as LibreOffice writes them) are those of the United States. In ExcelJS such a cell has no format.
- A picture that is an SVG too (Excel has both, for programs that do not know SVG) is still sharp after you read a file and write it. ExcelJS leaves only the other one.
- A color can be `{auto: true}`, the automatic one, in a cell and in a rule. A `tint` stays with a color in RGB or of the palette too, and so do a `family` and a `charset` of 0. ExcelJS loses all of these when it reads a file.
- A formula of an `.xlsx` with an empty text as its result, like `IF(A1="","",A1)`, still says so in the new file. For your code it has no `result`, as in ExcelJS, which loses it.
- An empty name of the author, or of who changed the file last, stays empty in the new file. ExcelJS writes "Unknown".
- A column with a width of 9 has it in the file, and a column with only a style has `defaultColWidth`. In ExcelJS the first one is lost, because 9 is what a column without a width says, and the second one gets 9. A width that Excel cannot read (`'20px'`, or more than 255) is left out or made smaller.
- `worksheet.columns.push({...})` works like `worksheet.columns = [...]`.
- Dynamic array formulas (`FILTER`, `SORT`, `UNIQUE`...) are still dynamic after you read a file and write it, with `isDynamic: true` in their value. ExcelJS makes them array formulas that fill only the cells of last time. The what-if data tables of a file stay too.
- Arrays and dates of another context (the tests of Jest, Node-RED, `vm`) are values like any other. ExcelJS writes an empty row for them.
- A data validation for a large range, like a whole column, stays one range (`'A2:A1048576'` in `worksheet.dataValidations.model`) after 200,000 cells in a file. `cell.dataValidation` and `model['A500']` work as before. ExcelJS makes one entry for each cell, and can run out of memory with a file of 5 KB. A range that is not valid (`A2:8-3`) is ignored.
- Data validations with a formula (`TODAY()`, `$B$1`) keep it. ExcelJS reads and writes `NaN`. Rules that look at another sheet are read too, where ExcelJS loses them.
- In a workbook whose first day is in 1904, the date of a data validation is the one that Excel shows, when you read it and when you write it. With ExcelJS it is four years off.
- A list of a data validation that is a text in the formula (`'"One,Two"'`) and has more than 255 characters is an error when you write the file, because Excel repairs such a file and takes the rules away. One that came from a file is written as it was. With ExcelJS there is no error.
- A table of a file can be read (`table.rows`, `table.columns`) and changed (`addRow`, `removeRows`, `commit` and the others), as one made with `addTable`. In ExcelJS this is an error. See [Modifying Tables](docs/exceljs.md#modifying-tables).
- A table of a file keeps its header, its filters, its calculated columns and the styles of its columns. ExcelJS loses them, and some of its files need a repair in Excel.
- Names of tables and columns that Excel does not take are changed: `Sales 2020` is `Sales_2020` in the file, and the second column `a` is `a2`. `getTable` still takes the name that you gave. A table without rows has an empty one, as in Excel.
- All the rules of conditional formatting that Excel makes are still there after you read a file and write it: duplicate and unique values, texts at the start or the end, and the ones that look at another sheet. ExcelJS loses some, makes an error for others, or writes a file that needs a repair. A format that takes something away from a cell, such as its bold or a border, does so in the new file too, until you change that style. A rule that begins with a text is `type: 'containsText'` with `operator: 'beginsWith'`, as the other texts.
- A data bar that has no part for Excel 2010 in the file, as in Excel 2007, gets none, and keeps its `minLength` and `maxLength` (10 and 90 if the file does not say). ExcelJS adds one with 0 and 100, so the bars get another length.
- A cell with a formula and a link keeps the formula in the file. `cell.value` is `{text, hyperlink}`, as in ExcelJS, which loses the formula. A new value takes the place of both.
- A cell with a link and a number, a date, `true`, `false` or an error keeps that value in the file: `{text: 5, hyperlink}` is the number 5 with a link, and `SUM` counts it. In the file of ExcelJS it is a text, or the text of an object for `{text: 0, hyperlink}` and `{text: false, hyperlink}`. For a text, give one: `{text: '5', hyperlink}`.
- A link of many cells is one link again in the file, and so are the links of formulas and of empty cells, which `cell.value` does not show. ExcelJS loses them. If a cell has more than one link in the file, it keeps one, and `workbook.warnings` has an item with the feature `overlappingHyperlinks` and the number of links that lost a cell to another one. It stops at 100, and the message says so. ExcelJS says nothing.
- A value in a cell that a merge covers is still in the file, and Excel shows it again when the merge goes away. ExcelJS loses it. `cell.value` is the one of the first cell, as in ExcelJS, and `null` after `unMergeCells`.
- The same picture more than once in a sheet, or two sheets with different pictures, show the right ones. ExcelJS mixes them up. Pictures whose file has any name (`Image 1.png`) are read, and the types of `.emf`, `.svg` and `.wmf` are right. A file with an empty picture can be written, with the picture as it came. In ExcelJS that is an error.
- A picture is where the fraction of a cell says: `{col: 0.5}` is the middle of the cell, whatever its width is. ExcelJS counts with a width of its own, so some pictures of old code move by a few pixels.
- A picture of a file keeps its rotation, crop, border, effects, name, alternative text, the mark that it is only decoration, and what it does when the cells change (`editAs`), and its real size is in the file. ExcelJS loses them. One between two cells whose file says nothing about `editAs` is `'twoCell'`, as in the format, and not `'oneCell'`.
- `worksheet.model = other.model` brings the pictures when the other sheet is of another workbook. In ExcelJS the sheet shows other pictures, or cannot be written.
- A picture that is in a cell ("Place in Cell" of Excel), and not over it, is in the value of the cell (`{error: '#VALUE!', imageId}`) and is still there after you read a file and write it. ExcelJS loses it. See [Pictures in a cell](docs/exceljs.md#pictures-in-a-cell).
- A picture with one cell and a size has no `editAs` in the file, because the format has none there, and openpyxl loses all the pictures of such a sheet.
- Notes keep their size and author, and those that are always visible stay so. All three can change (`note.size`, `note.author`, `note.visible`). A note that is only text also keeps its margins and its lock. A note without margins in the file has the usual ones, and not `NaN`. The note of a cell that has nothing else, and a note that is only text (EasyExcel), are read. Files of openpyxl with notes open.
- The print areas of a sheet are one valid name, and can be whole columns, whole rows or one cell. ExcelJS writes one name for each, and Excel repairs the file or uses only the last.
- A sheet with `fitToPage` and `outlineProperties` opens in Excel. The file of ExcelJS does not.
- `headerFooter` is an object for a sheet of a file that has none, so you can set it. In `addWorksheet`, a header for the first page or for even pages turns on `differentFirst` or `differentOddEven`, if you do not say otherwise.
- A sheet of a file gets nothing new in its page setup. ExcelJS adds `firstPageNumber="1" useFirstPageNumber="1"`, so each sheet starts again at page 1. `pageSetup` has the same values as before, and `useFirstPageNumber: false` is what it says.
- The old password of a sheet (Excel 2010 and before) is kept until you call `protect` or `unprotect`. ExcelJS leaves the sheet locked without a password.
- `true` and `false` in a file, as LibreOffice writes them, are read. ExcelJS knows only `1` and `0`, so such a sheet loses its protection, and dates since 1904 are four years off.
- Page breaks, the lock of the structure of a workbook, and the hidden name of a filter (Excel needs it to sort) are still there after you read a file and write it.
- `exceljs/index` is JavaScript with types, not TypeScript. `import ExcelJS from` works there and in the package itself, with and without `esModuleInterop`.
- The types need no `@types/node`, and say more of what is there when the code runs:
  - `writeBuffer` gives a `Buffer` of Node. It is still an `ArrayBuffer` for the compiler too, as in ExcelJS. Two things stop compiling:
    - `new DataView(data)`, which always failed. Use `new DataView(data.buffer, data.byteOffset, data.byteLength)`.
    - A plain `ArrayBuffer` in its place: a typed mock that returns `new ArrayBuffer(8)`, or `data = new ArrayBuffer(8)`. Return `Buffer.alloc(8) as ExcelJS.WrittenBuffer` from the mock, and declare the variable as `let data: ArrayBuffer`.
  - `cell.col` and `cell.row` are numbers, and `string` in the types of ExcelJS. Here they are `any`, so old code and `cell.col + 1` both compile. `cell.fullAddress` has them as `number`.
  - An editor strikes out what the sheet of a `WorkbookWriter` does not have, like `insertRow` or `addTable`. With the type `stream.xlsx.WorksheetWriter` it is an error.
  - `row.dimensions` is `{min, max}` or `null`. In ExcelJS it is a `number`, which it never was.
- Internals are not the same: `row._cells` is built when you ask for it, so direct edits to it may be lost, and `_rows` and the style of a cell are not always own properties.

The API reference is the [ExcelJS documentation](docs/exceljs.md).

## License

MIT. oxcel is a fork of ExcelJS, Copyright (c) 2014-2019 Guyon Roche. The full commit history and the original license are kept. It exists because of the work of its authors and contributors. The reader of the `.xls` started from the code of [calamine](https://github.com/tafia/calamine), Copyright (c) 2016 Johann Tuffe, also MIT. The parser of XML does the same as [saxes](https://github.com/lddubeau/saxes) by Louis-Dominique Dubeau (ISC), which ExcelJS uses, and its notice is in [the file](lib/utils/sax.js). The zip does the same as [JSZip](https://github.com/Stuk/jszip), (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger and António Afonso, and the dates of a CSV the same as [Day.js](https://github.com/iamkun/dayjs), Copyright (c) 2018-present iamkun, both MIT. The licenses of the Rust code in the binaries are in [THIRD-PARTY-LICENSES.txt](native/THIRD-PARTY-LICENSES.txt).
