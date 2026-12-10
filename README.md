# MinkExcel

<img src="assets/icon.png" alt="MinkExcel white mink and XL icon on a solid Excel green squircle" width="160" height="160">

[![npm version](https://img.shields.io/npm/v/minkexcel?style=plastic&color=orange)](https://www.npmjs.com/package/minkexcel)
[![npm monthly downloads](https://img.shields.io/npm/dm/minkexcel?style=plastic&label=downloads&color=brightgreen)](https://www.npmjs.com/package/minkexcel)
[![Runtime dependencies: 0](https://img.shields.io/badge/runtime_dependencies-0-217346?style=plastic)](#minkexcel-vs-exceljs)
[![Documentation](https://img.shields.io/badge/docs-MinkExcel-217346?style=plastic)](https://accntech.github.io/minkexcel/)
[![GitHub stars](https://img.shields.io/github/stars/accntech/minkexcel?style=social&label=Stars)](https://github.com/accntech/minkexcel/stargazers)

A simple, fast replacement for common ExcelJS XLSX import/export
workflows, with **zero runtime dependencies**. Export application data, create
formatted reports and read spreadsheet values in browsers, Web Workers, Bun
and Node.js. The implementation is plain JavaScript ES modules with TypeScript
declarations for typed consumers. Building the package needs only Node.js;
there is no compiler or bundler dependency.

**Runtime npm dependencies: MinkExcel — 0; ExcelJS 4.4.0 — 9 direct,
plus transitive dependencies.** See the
[ExcelJS manifest](https://github.com/exceljs/exceljs/blob/v4.4.0/package.json).
MinkExcel handles ZIP, XML and CSV processing within the library.

MinkExcel prioritizes fast processing and dependable file handling: bounded
imports, CRC32 validation, strict XML checks and preservation of literal cell
text. See the [ExcelJS comparison](#minkexcel-vs-exceljs) for measured speed and
file-integrity results.

Import accepts XLSX workbooks and Excel 97–2003 (.xls) worksheet values.
For XLSX, use `preserveTemplate: true` to update cell
values in an existing workbook while retaining its original formatting, layout,
protection, comments and other archive parts. Template mode retains those parts
without exposing a complete presentation editing API. Use `preservePresentation: true` instead to reconstruct supported editable presentation features; the two modes are mutually exclusive.

## Documentation site

Read the [MinkExcel documentation](https://accntech.github.io/minkexcel/).

The static documentation site includes guides, the public API, an ExcelJS
comparison and interactive graphs of the recorded benchmarks. To build and
preview it locally:

```sh
npm run docs:build
npm run docs:preview
```

See [the site guide](docs/site/README.md) for GitHub Pages publishing and editing.

## Installation and compatibility

```sh
npm install minkexcel
```

Installing MinkExcel adds no runtime npm dependency tree. The packages in
`tools/` support contributor tests and benchmarks; they are not installed for
library consumers. Standard browser/runtime APIs are still required as described
below.

The package is ESM-only; use `import`. Export requires
`CompressionStream("deflate")` and Web Streams. Import uses the package's own
inflater and does not require `DecompressionStream`. Streaming compressed imports require native `DecompressionStream("deflate-raw")`. The library performs no
filesystem or network I/O; your application supplies and saves the bytes.
Password-based sheet protection additionally uses native Web Crypto
(`crypto.getRandomValues` and `crypto.subtle.digest`).

Verified on November 1, 2026:

| Environment | Verified version | Coverage |
| --- | --- | --- |
| Bun | 1.4.0 | README examples, unit tests, interoperability and benchmarks |
| Node.js | 24.12.0 | Built ESM, editable XLSX, CSV and streaming |
| Chromium | 153.0.8010.12 | Browser bundle and module Web Worker import/export |

These are verified versions, not minimum supported versions. Other browsers
and runtime versions need validation in your application.

The full browser ESM bundle measures **133.3 KiB minified** (136,469 bytes) and
**42.6 KiB gzipped** (43,653 bytes), using Bun 1.4.0 on November 1, 2026. This
covers all public exports and excludes declarations and the icon. See
[contributor instructions](https://github.com/accntech/minkexcel/blob/main/CONTRIBUTING.md)
to reproduce the measurement.

### Tree-shaking

Use named imports in an application build with tree-shaking enabled:

```js
import { Workbook, writeWorkbook } from "minkexcel";
```

MinkExcel preserves ES modules, declares `sideEffects: false` and initializes
fixed decompression tables only when needed. An export-only bundle can exclude
the reader and inflater; a model-only bundle can exclude all ZIP and XML code.

Consumer bundles measured with Bun 1.4.0 on November 1, 2026:

| Public imports | Minified bytes | Gzip bytes |
| --- | ---: | ---: |
| `Workbook` | 21,754 | 6,933 |
| `Workbook`, `writeWorkbook` | 70,837 | 23,663 |
| `readWorkbook` | 70,750 | 23,054 |
| All public exports | 136,469 | 43,653 |

Sizes depend on the bundler and the APIs your application uses. Methods on
retained model classes generally remain. Direct browser or Node.js imports
without a bundling step do not remove unused code or installed package files.

## Quick start

### Export a workbook

```js
import { Workbook, writeWorkbook } from "minkexcel";

const book = new Workbook();
const sheet = book.addWorksheet("Products");
sheet.addRow(["SKU", "Name", "Price"]);
sheet.addRow(["001234567", "Desk lamp", 1234.56]);
sheet.getColumn(3).numFmt = "#,##0.00";

const bytes = await writeWorkbook(book); // Uint8Array containing an XLSX file
```

Keep identifiers as strings to retain leading zeros. Number formats control
Excel's display; they do not change the stored value.

### Import and read values

Using `bytes` from the export above:

```js
import { readWorkbook } from "minkexcel";

const imported = await readWorkbook(bytes);
const products = imported.getWorksheet("Products");
if (!products) throw new Error("Products worksheet is missing.");

console.log(products.getCell("A2").value); // "001234567"
console.log(products.getCell(2, 3).value); // 1234.56

products.eachRow((row, rowNumber) => {
  if (rowNumber === 1) return; // Skip this workbook's header.
  console.log(row.getCell(1).value, row.getCell(3).value);
});
```

Use `imported.worksheets` to access all worksheets. `getWorksheet(name)` returns
`undefined` when there is no exact name match. `eachRow` and `eachCell` visit
populated entries in position order, skipping blank rows and cells.

### Convert an Excel 97–2003 workbook

Pass the `.xls` bytes directly to `readWorkbook` in Node.js. The reader detects
the format from the file contents.

```js
import { readFile, writeFile } from "node:fs/promises";
import { readWorkbook, writeWorkbook } from "minkexcel";

const book = await readWorkbook(await readFile("products.xls"));
await writeFile("products.xlsx", await writeWorkbook(book));
```

The output contains the imported worksheet values. Formula cells become their
cached values, and the original cell formatting is omitted by default. Import
validation can opt into BIFF8 formula markers and custom number format codes with
`validationMetadata: true`.

### Browser files and downloads

```js
import { readWorkbook, writeWorkbook } from "minkexcel";

async function importFile(file) {
  return readWorkbook(new Uint8Array(await file.arrayBuffer()));
}

async function downloadWorkbook(book) {
  const bytes = await writeWorkbook(book);
  const blob = new Blob([bytes.slice().buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = "products.xlsx";
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1_000);
}
```

For larger workbooks, run import and export in a module Web Worker to move XML
processing off the main thread. The document-model reader and writer build workbook XML and ZIP bytes in memory. For incremental row processing, use the streaming APIs below.

## API conventions

Row and column numbers are **one-based**: `getCell(2, 3)` refers to `C2`.
Cell addresses use uppercase letters, such as `"C2"`.

Arrays supplied to `addRow` or assigned to `row.values` are **zero-based**,
but reading `row.values` produces a **one-based sparse array**:

```js
const row = sheet.addRow(["001234567", "Desk lamp", 1234.56]);
console.log(row.values[0]); // undefined
console.log(row.values[1]); // "001234567"
console.log(row.values[3]); // 1234.56
const values = row.values.slice(1); // ["001234567", "Desk lamp", 1234.56]
```

Blank cells create gaps in the returned array; `slice(1)` retains those gaps.
Prefer `getCell(column).value` when you need a specific field. `getRow` and
`getCell` create missing rows or cells; a newly created cell has value `null`.

`sheet.rowCount`, `sheet.columnCount` and `row.cellCount` describe the furthest
created positions, not the number of populated entries. Column definitions
alone do not increase `sheet.columnCount`.

`cell.value` returns a string, number, boolean, `Date`, `null`, formula, error,
rich-text or hyperlink object. `cell.text` returns a plain string representation or a formula's
cached result; it does not apply Excel number formatting.

## Formatted report recipe

This example combines a merged title, frozen headings, dates, numeric
number formatting, a cached total, filters and print settings:

```js
import { Workbook, writeWorkbook } from "minkexcel";

const report = new Workbook();
report.creator = "Product team";
const inventory = report.addWorksheet("Inventory", {
  views: [{ state: "frozen", ySplit: 2 }],
  pageSetup: {
    orientation: "landscape",
    horizontalCentered: true,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    printTitlesRow: "1:2",
    printArea: "A1:D5",
  },
});

inventory.addRow(["Product inventory"]);
inventory.mergeCells("A1:D1");
inventory.getCell("A1").font = { bold: true, size: 16 };
inventory.addRow(["SKU", "Product", "Updated on", "Stock"]);
inventory.getRow(2).font = { bold: true };
inventory.getRow(2).eachCell((cell) => {
  cell.border = { top: { style: "thin" }, bottom: { style: "double" } };
});
inventory.getRow(2).height = 24;
inventory.getCell("D2").fill = {
  type: "pattern",
  pattern: "solid",
  fgColor: { argb: "FFE2EFDA" },
};
inventory.addRow(["001234567", "Desk lamp", new Date(Date.UTC(2026, 9, 8)), 120]);
inventory.addRow(["009876543", "Notebook", new Date(Date.UTC(2026, 9, 9)), 80]);
inventory.addRow(["", "Total", null, { formula: "SUM(D3:D4)", result: 200 }]);
inventory.columns = [{ width: 16 }, { width: 28 }, { width: 16 }, { width: 18 }];
inventory.getColumn(3).numFmt = "yyyy-mm-dd";
inventory.getColumn(4).numFmt = "#,##0";
inventory.getColumn(4).alignment = { horizontal: "right" };
inventory.autoFilter = { from: "A2", to: "D4" };
inventory.headerFooter.oddFooter = "Page &P of &N";

const reportBytes = await writeWorkbook(report);
```

Dates are serialized from the JavaScript `Date` timestamp using UTC and the
1900 Excel date system by default. Set `book.properties.date1904 = true` to
export the 1904 system. Import recognizes both date systems.
Excel serial dates carry no timezone; use `Date.UTC` for date-only values when
you want the same calendar date regardless of the host timezone. On import,
number formats determine which non-formula numeric cells become `Date` values.

Formula objects contain formula text without a leading `=` and an optional
cached `result`. MinkExcel does not calculate formulas or update cached results
after inputs change. Supply the result for readers that do not recalculate;
exports request full recalculation when opened in Excel by default. Imported
formula results that represent dates remain numeric serials. Shared-formula
followers are imported as explicit formulas with relative references adjusted;
absolute references and cached results are retained. Template mode keeps the
original shared-formula XML and continues to reject edits to those ranges.
The total character count of expanded follower formulas is bounded by the
numeric value of the `totalBytes` import limit, separately from archive bytes.

## Supported scope and limitations

- Values: strings, numbers, booleans, dates, blanks, errors and cached formulas.
  Strings retain leading zeros, Unicode, whitespace and Excel escape sequences.
- Presentation: styles, rich text and hyperlinks, views, print settings, names,
  themes, validation, conditional formatting, tables, notes, images and sheet
  protection. `preservePresentation` reconstructs supported features for editing;
  default imports extract values, and template mode retains original parts.
  Editable presentation imports rebuild supported features; they do not preserve
  arbitrary unsupported workbook parts. Use template mode for supported value-only
  edits that must retain those original parts.
- Archive handling: ZIP32 STORE and DEFLATE, CRC32 checks, internal relationship
  resolution, XML parsing without external DTD/entity resolution, size and
  nesting limits, and cancellation checkpoints. External relationships are never fetched.

`readWorkbook` detects Excel 97–2003 (.xls, BIFF8) files from their bytes.
It imports worksheet names, visibility, text, numbers, booleans, errors and
dates. Formula cells import as their cached values. Use `writeWorkbook` to
save the imported data as XLSX. Streaming and preservation modes require XLSX.
Earlier XLS versions, ZIP64, encryption, macros and chart authoring are unsupported.
Standard conditional formatting and x14 data bars are supported; x14-only
and custom icon sets are rejected.
MinkExcel implements a subset of ExcelJS, not its complete API.

### Tables, names and model edits

```js
import { Workbook } from "minkexcel";

const book = new Workbook();
const sheet = book.addWorksheet("Products");
const table = sheet.addTable({
  name: "ProductsTable",
  ref: "A1",
  columns: [{ name: "SKU" }, { name: "Price" }],
  rows: [["00123", 12.5]],
  style: { theme: "TableStyleMedium2", showRowStripes: true },
});
table.addRow(["00456", 25]);
table.getColumn(1).style = { numFmt: "0.00" }; // Table indexes are zero-based.
table.commit(); // Apply model changes to worksheet cells.
sheet.getCell("A2").name = "ProductSku";
console.log(book.definedNames.getRanges("ProductSku").ranges);
```

`addTable` writes the initial table to its sheet. After changing a table's rows,
columns, style, header/totals settings or `ref`, call `commit()`. Table edits use
zero-based indexes; worksheet rows and columns remain one-based. `getTable`,
`getTables` and `removeTable` manage the worksheet's table collection.
`removeTable` removes table metadata; it does not clear the worksheet cells.
Names are accessible through `cell.name`, `cell.names`, the cell's
`addName`/`removeName`/`removeAllNames` methods and `book.definedNames`.

`getWorksheet(number)` uses one-based position; `getWorksheetById`,
`removeWorksheet` and `eachSheet` use stable sheet IDs. `insertRow`, `insertRows`,
`spliceRows`, `spliceColumns`, `duplicateRow` and `unMergeCells` support safe data
workbooks. Structural changes, worksheet renames and removals reject a workbook
containing formulas, defined names, validation, tables, conditional formatting,
image anchors, filters or print references that cannot be adjusted safely.
This check can include references on other worksheets. Intact merges shift with
insertions/deletions; edits that split a merge reject instead of rewriting it.

`fillFormula(range, formula, results?, shareType?)` translates relative references.
The default `shared` mode materializes explicit cell formulas; `array` writes an
array master and supplied follower results. `results` accepts a flat or nested
array or a `(row, column)` callback. Formulas are never calculated.

Set `cell.note` to a string or supported note object, or use
`sheet.addConditionalFormatting(...)` and `removeConditionalFormatting(...)`.
Register PNG, JPEG or GIF bytes/base64 with `book.addImage(...)`, then attach its
returned ID with `sheet.addImage(id, range)` or `addBackgroundImage(id)`.
`await sheet.protect(password, options)` uses native Web Crypto SHA-512 with
100,000 spins by default; `unprotect()` removes sheet protection. Sheet protection
is an editing restriction, not file encryption. An empty password creates
protection flags without a password hash.

### CSV import and export

```js
import { readCsv, writeCsv } from "minkexcel";

const book = await readCsv("sku,price\n00123,12.5", {
  headers: true,
  sheetName: "Products",
  map: (value, column) => column === 2 ? Number(value) : value,
});
const sheet = book.getWorksheet("Products");
if (!sheet) throw new Error("Products worksheet is missing.");
console.log(sheet.getCell("A1").value); // "00123"
const csv = await writeCsv(sheet, { delimiter: ";", lineEnding: "\n", bom: true });
```

`readCsv(input, options?, signal?)` accepts a string or UTF-8 `Uint8Array` and
returns a workbook. Values remain strings unless `map(value, column, row)`
converts them. Mapping positions are one-based; `headers: true` skips the first
record and the mapped output rows start at one. The default sheet name is
`Sheet1`, the delimiter is a comma, and headers are not skipped by default.
Quoted delimiters, doubled quotes, multiline fields and a UTF-8 BOM are supported;
malformed quotes or invalid UTF-8 reject.

CSV read limits default to `fileBytes: 5_242_880`, `rows: 10_000`,
`columns: 100`, and `cells: 100_000`. Unlike XLSX document-model imports, `rows`
counts output records without a header allowance. `cells` counts parsed fields,
including a skipped header, rather than a rectangular worksheet extent.

`writeCsv(sheet, options?, signal?)` returns a string. Defaults are comma,
CRLF line endings, inclusion of empty rows and no BOM. Set `includeEmptyRows`
to false to skip blank rows. An export `map(value, row, column)` must return a
string; its argument order differs from the import callback. Dates become ISO
strings, rich text and hyperlinks become plain text, and formulas use supplied
cached results (an absent result becomes an empty field). Excel number formats
and worksheet presentation are not applied.

### Incremental XLSX rows

```js
import { readWorkbookRows, writeWorkbookStream } from "minkexcel";

const chunks = [];
for await (const chunk of writeWorkbookStream([
  { name: "Products", rows: [["SKU", "Price"], ["00123", 12.5]] },
], { creator: "Product team" })) {
  chunks.push(chunk);
}
const file = new Blob(chunks);
for await (const row of readWorkbookRows(file)) {
  console.log(row.sheetName, row.rowNumber, row.values[0]);
}
```

This small example collects output in memory. For bounded output buffering,
await writes to your file or network destination inside the loop instead.
`writeWorkbookStream(sheets, options?, signal?)` accepts iterable or async
iterable sheet sources and rows, producing STORE ZIP chunks with backpressure.
Rows are zero-based value arrays, not worksheet `Row` objects. Writer options
are `creator`, `date1904` (default false) and `sharedFormulas` (default 1,000).

`readWorkbookRows(source, options?, signal?)` accepts `Uint8Array`, `Blob` or a
`RandomAccessSource` with `size` and an async `read(offset, length)` that returns
exactly the requested bytes. It does not accept a forward-only `ReadableStream`.
Each result contains a sheet name, a one-based row number and **zero-based sparse**
`values`, unlike the model's one-based `row.values` getter. The reader bounds
metadata, shared strings and row/token buffers. It does not expose styles, media
or hyperlink relationships. Compressed entries require native raw DEFLATE support.
Preceding shared formula masters and array metadata are supported; forward shared
masters and dataTable formulas reject. Rows observed before iterator completion
are provisional: exhaust the iterator to finish XML and CRC validation.

Streaming limits are separate from `ReadLimits`:

| Option | Default |
| --- | ---: |
| `fileBytes`, `totalBytes` | 512 MiB each |
| `entries` | 10,000 |
| `entryBytes` | 128 MiB |
| `compressionRatio` | 200 |
| `rows`, `columns` | 1,048,576 rows; 16,384 columns |
| `cells` | 10,000,000 parsed cells per worksheet |
| `sharedStringsBytes` | 16 MiB |
| `metadataBytes` | 2 MiB |
| `rowBytes` | 1 MiB |
| `chunkBytes` | 65,536 bytes |
| `sharedFormulas` | 1,000 masters per worksheet |

Streaming `rows` is the maximum row position, without the document reader's
header allowance. `totalBytes` also independently caps cumulative expanded
shared-formula characters across the workbook. All limits must be finite nonnegative safe integers, except
`compressionRatio` must be positive and `chunkBytes` must be a positive integer.


Export uses the standard `CompressionStream("deflate")` API and removes its
zlib envelope to obtain raw ZIP DEFLATE. ZIP headers and checksums are owned by
the package. Import accepts stored and compressed workbooks.

### Import metadata and sheet selection

For input validation, opt into `validationMetadata: true` with `readWorkbook`.
It retains XLSX number format codes and custom BIFF8 format codes as `cell.numFmt`,
the workbook date system as `workbook.properties.date1904`, and the original
numeric value of date-formatted cells as `cell.importDateSerial`. BIFF8 formula
cells also expose `cell.legacyFormula === true`, including cells with an empty
cached result. Their `cell.value` is still the cached value. For XLSX formula
cells, use the formula object in `cell.value`.

Set `sheetSelection` to an array of exact worksheet names or zero-based indexes
to read a subset of an XLSX or BIFF8 workbook. The returned worksheets stay in
workbook order. Unknown selectors are skipped, and an empty selection returns a
workbook with no worksheets. Sheet selection requires both preservation options
to be off.

```js
const book = await readWorkbook(bytes, {
  validationMetadata: true,
  sheetSelection: ['Sales']
});
const cell = book.getWorksheet('Sales')?.getCell('A2');
if (cell?.legacyFormula) throw new Error('Paste values before importing.');
```

### Import limits and errors

`readWorkbook(bytes, options?, signal?)` accepts `ReadOptions`: the partial
`ReadLimits` object plus optional `preserveTemplate` and `preservePresentation` booleans (both default false and mutually exclusive), plus the metadata and sheet selection options above.
Fields you omit retain their defaults; byte limits use bytes, not decimal MB.
Explicit limits must be finite nonnegative safe integers, except
`compressionRatio`, which must be finite and greater than zero. An explicit
`undefined` retains the field's default.

| Option | Default | Scope |
| --- | ---: | --- |
| `fileBytes` | 5 MiB (5,242,880 bytes) | Input file |
| `entries` | 1,000 | Archive entries |
| `entryBytes` | 20 MiB (20,971,520 bytes) | Uncompressed data per archive entry |
| `totalBytes` | 50 MiB (52,428,800 bytes) | Total uncompressed archive data |
| `compressionRatio` | 200 | Uncompressed/compressed size per entry |
| `rows` | 10,000 | Maximum worksheet row number minus one |
| `columns` | 100 | Maximum worksheet column number |
| `cells` | 100,000 | Rectangular extent per worksheet |

For XLS, `entries` bounds compound file directory entries, and `entryBytes`
and `totalBytes` bound the workbook stream. Compression ratios apply to XLSX.

The row limit allows positions through row 10,001 to accommodate a header.
The reader does not identify a header automatically. Gaps count toward limits:
the cell extent uses the highest parsed row number multiplied by the highest
column number encountered, with at least one column for blank rows.

Limits apply together. A worksheet with a header and 1,000 data rows across
100 columns has an extent of 100,100 cells, exceeding the default cell limit.
Increase `cells` explicitly when that layout is expected:

```js
import { readWorkbook, XlsxError, XlsxLimitError } from "minkexcel";

try {
  const imported = await readWorkbook(bytes, {
    rows: 1_000,
    columns: 100,
    cells: 100_100,
  });
  console.log(imported.worksheets.length);
} catch (error) {
  if (error instanceof XlsxLimitError) {
    console.error("Workbook exceeds an import limit:", error.message);
  } else if (error instanceof XlsxError) {
    console.error("Workbook is invalid or unsupported:", error.message);
  } else {
    throw error;
  }
}
```

Inflate output is bounded by the entry's declared size and validated against
its CRC32. Import limits do not apply to export.

### Edit an existing template

```js
const book = await readWorkbook(templateBytes, { preserveTemplate: true });
const sheet = book.getWorksheet(1);
if (!sheet) throw new Error("Template worksheet is missing.");
book.creator = "PCSTI ERP";
book.modified = new Date();

for (let row = 2; row <= sheet.rowCount; row++) {
  for (let column = 1; column <= 3; column++) sheet.getCell(row, column).value = null;
}
sheet.getCell(2, 1).value = "Employee name";
sheet.getCell(2, 2).value = "000012345678";
sheet.getCell(2, 3).value = 1234.50;
const output = await writeWorkbook(book);
```

Template mode supports clearing, replacing and appending cell values and updating
existing core metadata fields. Original styles, column widths, row heights,
merges, comments, protection, relationships and binary parts are retained. New
cells inherit an existing column style. Presentation remains in the retained
XML; imported style and layout getters do not reconstruct it. Edit the top-left
cell of an existing merge. Dates require an existing date-formatted cell or
column and retain the template's 1900/1904 date system.

Only changed metadata fields are rewritten; missing, unchanged fields do not
prevent export. Changing a metadata field that is absent from the template
throws `XlsxError`.

Adding, removing or reordering worksheets, changing presentation or calculation
properties, editing merged member cells or shared/array formula ranges, and
assigning dates without an existing date format throw `XlsxError`. Formula caches
are not recalculated; changed values request full recalculation when opened in
Excel. The original shared strings and untouched cells remain intact; replacement
strings use inline strings. All retained archive parts are checksum-validated.
This mode retains more data in memory than the default value import. External
relationships may be retained but are never fetched.

### Iteration and row counts

`getWorksheet` accepts an exact name or a one-based numeric worksheet position.
`actualRowCount` counts populated rows; `rowCount` is the furthest created row.
`actualColumnCount` and `actualCellCount` count populated columns/cells rather
than their last positions. Row and worksheet iteration also accept
`{ includeEmpty: true }`; this visits and can create missing entries through the
current extent.
Use `eachRow` for sparse imports instead of treating `actualRowCount` as the last
row number:

```js
sheet.eachRow((row, number) => {
  if (number > 1) console.log(row.values);
});
sheet.getColumn(3).eachCell((cell, rowNumber) => {
  cell.alignment = { ...cell.alignment, wrapText: true };
});
// Include null cells through rowCount when required:
sheet.getColumn(3).eachCell({ includeEmpty: true }, (cell) => {
  cell.border = { bottom: { style: "thin" } };
});
```

### Cancellation

All six I/O APIs accept an optional `AbortSignal`: `readWorkbook`,
`writeWorkbook`, `readCsv`, `writeCsv`, `readWorkbookRows` and
`writeWorkbookStream`. Pass it after the options argument, except for
`writeWorkbook(book, signal?)`:

```js
const controller = new AbortController();
const signal = controller.signal;

await readWorkbook(bytes, {}, signal);
await writeWorkbook(book, signal);

// Call controller.abort() from your application's cancel action.
```

An aborted operation rejects with `signal.reason`. Cancellation is checked at
processing checkpoints; use a Web Worker when main-thread responsiveness matters.

## MinkExcel vs ExcelJS

Choose MinkExcel for simple XLSX imports and exports, a compact API and strict
file-integrity checks. Migrating common ExcelJS workflows mainly involves
changing the I/O calls below and checking the supported features. Choose ExcelJS
when you need features outside the supported subset.

| ExcelJS | MinkExcel |
| --- | --- |
| `new ExcelJS.Workbook()` | `new Workbook()` |
| `await book.xlsx.writeBuffer()` | `await writeWorkbook(book)` |
| `await book.xlsx.load(bytes)` | `const book = await readWorkbook(bytes)` |
| Load/edit/save an existing template | `readWorkbook(bytes, { preserveTemplate: true })`, then `writeWorkbook(book)` |
| `getWorksheet(1)`, `actualRowCount`, `getColumn(n).eachCell(...)`, `cell.border` | Supported |
| `book.addWorksheet(name)`, `sheet.addRow(values)`, `sheet.getCell(address)` | Same method names for the supported subset |

`readWorkbook` creates a new workbook. Its default import extracts values;
template mode retains original parts for value edits. MinkExcel keeps the
top-level I/O functions and does not expose `workbook.xlsx.load/writeBuffer`.

The capability comparison describes the current MinkExcel implementation against
ExcelJS 4.4.0. The refreshed benchmarks measure the optimized JavaScript build against ExcelJS 4.4.0. Raw records retain their measurement-time version and Git metadata where available. ExcelJS features are documented in its
[versioned README](https://github.com/exceljs/exceljs/blob/v4.4.0/README.md)
and dependencies in its
[manifest](https://github.com/exceljs/exceljs/blob/v4.4.0/package.json).

| Capability | MinkExcel | ExcelJS 4.4.0 |
| --- | --- | --- |
| Runtime npm dependencies | None | Nine direct dependencies, plus transitive dependencies |
| File formats | XLSX and CSV, plus XLS import | XLSX and CSV |
| Imported presentation | Default: values; template retention or editable supported presentation opt-in | Reads supported styles and workbook features for editing; not lossless for arbitrary files |
| Export formatting | Fonts, pattern and gradient fills, borders, alignment, protection and print settings | Broader styling, including gradient fills |
| Rich text and hyperlinks | Editable with presentation import | Rich text and hyperlink cell values |
| Images, tables, data validation and conditional formatting | Supported subset; x14-only and custom icon sets rejected | Supported, with feature-specific limitations |
| Formulas | Formula text and cached results; no calculation engine | Formula text and supplied results; no calculation engine |
| Workbook processing | In-memory model or incremental row streaming; import limits and optional `AbortSignal` | In-memory document model and Node streaming reader/writer |
| Browser use | ES modules; export requires `CompressionStream('deflate')` and Web Streams | Browser bundles for the document model; streaming reader/writer excluded |

### Measured performance

The November 1, 2026, 10,000-row numeric, text and mixed workloads measured exports
about **2.6–3.7× faster** and value imports **1.2–1.6× faster**
than ExcelJS 4.4.0 in these local runs:

| Runtime | Workload, 10,000 rows | MinkExcel export ms | ExcelJS export ms | MinkExcel import ms | ExcelJS import ms |
| --- | --- | ---: | ---: | ---: | ---: |
| Bun | Numeric | 38.8 | 117.9 | 59.1 | 96.9 |
| Bun | Text | 48.4 | 126.6 | 75.4 | 120.2 |
| Bun | Mixed | 47.7 | 140.1 | 72.8 | 119.2 |
| Node.js | Numeric | 49.2 | 180.7 | 63.4 | 84.3 |
| Node.js | Text | 59.3 | 204.0 | 80.1 | 99.8 |
| Node.js | Mixed | 56.5 | 203.3 | 73.1 | 92.8 |

Measured November 1, 2026 on an Apple M4 Pro. Each worksheet has eight columns
plus a header. Times are medians of 7 samples after one warmup, using the
built ES modules without an AbortSignal. Export includes workbook construction
and serialization with the same supported styles, including header borders and
horizontal print centering. Both readers receive the same compressed ExcelJS
output. Every data cell and the new report features are checked outside timings.

MinkExcel imports values while ExcelJS builds a richer presentation model.
Both writers use DEFLATE, with different compression settings and workbook XML.
These document-model measurements do not cover editable presentation imports, streaming, browser speed or
peak memory, and are not universal performance guarantees. Full results,
raw samples and file sizes: [Bun JSON](benchmarks/matrix.json) and
[Node JSON](benchmarks/matrix-node.json). See
[CONTRIBUTING.md](https://github.com/accntech/minkexcel/blob/main/CONTRIBUTING.md)
to reproduce them.

The export optimization comparison records before/after samples, controlled Node
measurements and validation results in [export-optimization.json](benchmarks/export-optimization.json).

A separate controlled comparison of the JavaScript export optimizations records
24–27% lower write times on Node and 24–26% on Bun for 10,000-row workloads.
It times serialization of prebuilt workbooks, alternating baseline and optimized
runs with 11 samples after two warmups. See the [Node samples](benchmarks/export-js-optimization-node.json),
[Bun samples](benchmarks/export-js-optimization-bun.json) and
[methodology](benchmarks/API.md#controlled-javascript-export-comparison).

### Payroll template workflow

The separate template benchmark measures value-only import, preserving import
and a complete import/edit/export workflow. ExcelJS verifies every edited value
and the retained styles, borders, fills, widths, heights, merges, comments,
protection, frozen headings, print settings and formulas outside the timings.

| Runtime | Employees | MinkExcel template import ms | ExcelJS import ms | MinkExcel edit workflow ms | ExcelJS edit workflow ms |
| --- | ---: | ---: | ---: | ---: | ---: |
| Bun | 10,000 | 47.6 | 64.6 | 97.1 | 128.0 |
| Node.js | 10,000 | 58.8 | 57.4 | 125.5 | 148.2 |

Template mode retains archive parts for value edits; ExcelJS builds an editable
presentation model. It retains more data than a value-only import. Neither
library calculates formula caches. These results measure elapsed time, not peak
memory or browser speed. Full results and raw samples:
[Bun JSON](benchmarks/template.json) and [Node JSON](benchmarks/template-node.json).

### File integrity and text preservation

The following checks use the same input values or file bytes with both
libraries. String preservation checks each writer's output with both readers;
file checks use the default public import options.

| Check | MinkExcel | ExcelJS 4.4.0 |
| --- | --- | --- |
| Preserve literal `_x0041_` and `_x005F_` strings | Preserved | Changed |
| Preserve a carriage return within cell text | Preserved | Changed |
| Preserve Unicode, XML characters and surrounding spaces | Preserved | Preserved |
| Read a worksheet with a mismatched declared CRC32 | Rejected | Accepted |
| Read a truncated ZIP archive | Rejected | Rejected |
| Read XML that rebinds the reserved `xml` prefix | Rejected | Accepted |
| Read a worksheet containing a DTD | Rejected | Accepted |

MinkExcel's reader validates CRC32, enforces XML namespace rules and rejects
DTDs. Configurable import bounds also reject invalid limit values instead of
silently disabling checks. These results cover specific cases; ExcelJS has
broader workbook support, and reliability still depends on the features and
files your application uses. See the [reproducible checks](benchmarks/reliability.js)
and [recorded values](benchmarks/reliability.json).

## Development

Public API performance coverage is available through `npm run bench:api` and
`npm run bench:api:node`. See [the API benchmark suite](benchmarks/API.md) for
the runtime member inventory, grouped workloads, methodology and recorded results.

All participants are expected to follow the
[Code of Conduct](https://github.com/accntech/minkexcel/blob/main/CODE_OF_CONDUCT.md).

See [CONTRIBUTING.md](https://github.com/accntech/minkexcel/blob/main/CONTRIBUTING.md)
for build, test, browser harness and benchmark commands.

## License

Released under the [MIT License](LICENSE).
