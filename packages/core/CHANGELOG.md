# Changelog

## Unreleased

### Fixed

- `SheetWriter` tables whose header row holds a number, date, logical value, formula or line break. Excel refused to open these files; such headers are now written as text, as Excel itself does.
- `SheetEditor.setCells` on a table's header cell renames the table's column too. Excel refused to open the file.
- `SheetEditor` writes dates in workbooks that count from 1904 (some files made in Excel for Mac) as the right day; they were four years late.
- Formula thresholds of colour scales, data bars and icon sets follow inserted and deleted rows and columns.

## 1.3.0

### Added

- `parseCsv` takes `dates`, a list of formats such as `'yyyy-mm-dd'` or `'d/m/yyyy'`. Fields in one of them become `Date` values; without the option, dates stay text as before.
- `SheetReader` reads `.xlsb` (Excel Binary Workbook): values, dates, styles, formatted text, merges, hyperlinks, notes, images and names, streamed like `.xlsx`. Formula text, rich text runs and data validations are not read.
- Reading and editing ZIP64 archives, which some programs write whatever the file's size, and which sheets over 4 GiB need.

### Fixed

- `SheetEditor` gave back a broken file when asked to add a sheet to an `.ods` file; it now refuses files that are not `.xlsx` or `.xlsm`.
- `SheetEditor` lost edits without an error when a sheet's file inside the package was named in another case than its relationship (`Sheet1.xml` and `sheet1.xml`), which Excel accepts.
- Workbooks whose parts are named with backslashes, a leading slash or percent-encoding are read.
- A sheet name written with a bare `>` is found, commented-out sheets are not listed, and workbook parts in UTF-16 are read.
- A number too large to be a date, in a cell with a date format, stays a number. It stopped the whole sheet from being read.
- Formatted text (`{ formatted: true }`), checked against 4,700 cells in desktop Excel: a number past the year 9999 in a date format stopped the sheet from being read; formats without a digit before the point (`.00`) dropped the whole part; numbers that round to zero showed `-0`; `000.0E+0` and negative `[h]`, `[mm]` and `[ss]` were wrong; fractions now pick the one Excel picks (0.7 as `# ?/?` is `2/3`).
- A row number no sheet can have is an error. `streamToCsv` tried to write every blank line before it.

## 1.2.1

### Changed

- The errors for password-protected workbooks no longer name `@xlsxflow/pro`, so an app can show them to its own users. The README covers decrypting.

## 1.2.0

### Added

- `getMetadata()` returns `columnWidths`, in characters and indexed from column A like the writer's `columnWidths`, for `.xlsx`, `.xls` and `.ods`. Columns at the default width are left out.
- `getMetadata()` returns `dataValidations` for `.xlsx` files, in the writer's format with formulas as stored, including the form Excel uses for lists drawn from another sheet.

### Fixed

- The writer skips a `null` in `columnWidths` (what a gap becomes after JSON) instead of writing `width="null"`.

## 1.1.9

### Changed

- Data validation `formula1` and `formula2` take a number or a `Date` as well as a string; a `Date` is stored as its serial, like a date cell. Passing a `Date` used to fail with an internal `replace is not a function` error.
- An `errorStyle` other than `stop`, `warning` or `information` throws instead of being written into a file Excel then reads as `stop`.

## 1.1.8

### Added

- `SheetReader` reads flat OpenDocument spreadsheets (`.fods`), the single uncompressed XML file LibreOffice can save, with the same results as `.ods`.

### Fixed

- `.ods` cells and notes no longer pick up whitespace that sits between elements outside a paragraph.

## 1.1.7

### Added

- Migration guides from [ExcelJS](https://github.com/xlsxflow/xlsxflow/blob/main/docs/migrating-from-exceljs.md) and [SheetJS](https://github.com/xlsxflow/xlsxflow/blob/main/docs/migrating-from-sheetjs.md), and [recipes](https://github.com/xlsxflow/xlsxflow/blob/main/examples/README.md) for streaming downloads, uploads, database exports and browser downloads. CI runs the recipes on every push.

### Changed

- On a runtime without `CompressionStream` or `DecompressionStream` for `deflate-raw` (Chrome before 103, Firefox before 113, Safari before 16.4), reading and writing throw an error naming the minimum versions instead of a bare `ReferenceError` or `TypeError`.

## 1.1.6

### Changed

- `SheetWriter`, `SheetEditor` and `OdsWriter` keep up to four chunks queued for compression instead of one, so building the next chunk overlaps compressing the last. Writing 10M cells takes about 10% less time; the files are the same, and the writer still waits while nobody reads its output.

### Testing

- Public CI on every push and pull request: the tests on Node 20, 22 and 24 with coverage; the README's claims in Node, Bun, Deno, Chromium, Firefox, WebKit and Cloudflare Workers; and written and edited files validated with Microsoft's Open XML SDK and opened in LibreOffice. OpenSSF Scorecard and CodeQL check the repository.

## 1.1.5

Fixes found while testing every claim in the README on Node 20.12 and 25, Bun, Deno, Chrome and Cloudflare Workers.

### Fixed

- `SheetWriter`, `SheetEditor` and `OdsWriter` wait while nobody reads their output on Node and Bun too. Their `CompressionStream` takes thousands of chunks without pushing back, so a slow consumer let the writer pull the whole row source into memory.
- On Bun, `.ods` files and other ZIP entries stored without compression read correctly. Bun's `Blob.slice().stream()` runs past the end of the slice, which 1.1.4's size check rejected.
- `SheetWriter` refuses a merge that overlaps a table. Excel tables cannot hold merged cells, and Excel repaired such files by removing the table.

### Docs

- The README says to close a `createFileReader` reader (Node 25 stops the process when an open file is garbage-collected), lists Deno as tested, fixes the sheet-options example that merged cells inside a table, and corrects the comparison table: ExcelJS 4.4 has no pivot tables.

## 1.1.4

Fixes from the third round of end-user tests (700 cases).

### Fixed

- `XlsxFlow.readFile` reads `.ods` files, and `getComments()` / `getImages()` work after reading an `.xlsx` with it.
- Control characters and U+FFFE/U+FFFF never reach the XML: cell text keeps them as `_xHHHH_` escapes, other text (document properties, notes' authors, validations, headers and footers, table columns, alt text, formulas) drops them, and sheet names with them are refused.
- `SheetWriter` stores formula text that starts with `#` as text, not as an error cell Excel repairs.
- `SheetWriter` waits while nobody reads its output, instead of pulling rows from the source without limit, and cancelling the output ends the row source (its `finally` runs).
- Cached formula results: formulas over other formula cells, scientific literals (`1E3`), reversed ranges, case-insensitive text comparison, values typed into `SUM`, 15-digit number text, `TRUE`/`FALSE` text, errors (`#DIV/0!`, `#VALUE!`) and circular references follow Excel. Streamed rows get no made-up cached values (in `OdsWriter` too).
- `SheetWriter` refuses overlapping or malformed merges, overlapping tables, table names that look like cell references, defined names over 255 characters, row options outside rows 1 to 1,048,576, list validations over 255 characters, truncated images, and picture sizes that are not positive numbers. Validation formulas lose a leading `=`, and every range of a multi-range print area names its sheet.
- `SheetEditor.appendSheet` writes dates, formulas, styles and NaN as `setCells` does, keeps both batches when called twice, writes rows in the sheet's namespace, and refuses rows past 1,048,576.
- `SheetEditor`: `setCells` edits the right row on sheets whose rows have no `r` attribute; a date and a style on one cell keep both; repeating a restyle reuses the formats it added; `insertRows` keeps ranges ending at the last row (`SUM(B1:B1048576)`), leaves references to other workbooks (`[1]S!A5`) alone, moves every cell of a shared formula on another sheet, and moves pivot tables on the sheet.
- `SheetReader`: entries whose data does not match their CRC-32, and worksheets cut off mid-row, are errors instead of silently different data. A zip comment holding the end-record signature, part names in another case, UTF-16 parts, rows with an unusable `r`, `t="d"` cells (now UTC ISO strings, formatted with their date format), sheet names with `&amp;`, and a chart sheet as the first tab are read correctly.
- `sheetToJson` keeps values right of the header row (`Column3`); `streamToCsv` keeps blank rows between rows.
- `parseCsv` keeps numbers that overflow a double (`1e400`) as text.
- `OdsWriter` keeps the milliseconds of dates and converts whole-column references (`SUM(C:C)`); the `.ods` reader reads the created date as UTC.
- ZIP: UTF-8 entry names set the UTF-8 flag, 65,535 entries are refused (readers take 0xFFFF as ZIP64), and an encrypted or `.xls` file given where a ZIP is expected says so.

### Added

- The `errors` parse option: `row.errors` marks cells holding error values.

## 1.1.3

### Fixed

- `SheetEditor.setCells` refuses addresses past column XFD or row 1,048,576, instead of writing a file Excel reports as damaged.
- `SheetWriter` and `SheetEditor` refuse text longer than Excel's 32,767 characters per cell.
- Colours are checked: ARGB (`FFFF0000`) and RGB (`FF0000`, `#FF0000`) hex are accepted, anything else (`'red'`) throws instead of making Excel repair the file.
- Picture anchors past the last column or row throw; a range given the wrong way round (`F20:A2`) is turned round.
- `SheetReader`: a shared string index past the end of the table reads as an empty cell, not as the index.

### Added

- `checkCellText` is exported, for `@xlsxflow/pro`.

## 1.1.2

### Fixed

- `SheetWriter` throws an error for a row longer than 16,384 cells or past row 1,048,576, instead of writing a file Excel reports as damaged.
- `SheetEditor.setCells`: a date in a cell without a date format gets `yyyy-mm-dd` (or `yyyy-mm-dd hh:mm:ss` with a time), as in `SheetWriter`, instead of showing as a serial number.
- `OdsWriter` stores formula results, so readers that don't recalculate show them.
- `sheetToJson` keeps every column when headers repeat: the second `Name` becomes `Name_2`.
- `parseCsv` returns `null` for empty unquoted fields with `{ convert: false }` too.

### Added

- `StylePatcher` is exported, for `@xlsxflow/pro`.

## 1.1.1

- README: the XlsxFlow website address, and Pro at a flat $5.
- More npm keywords: `xls` and `ods`.

## 1.1.0

### Added

- `SheetWriter`: workbook properties (title, author, company and so on), defined names, hidden and very hidden sheets, and sheet views (zoom, gridlines, headings, right-to-left). `SheetReader.readWorkbook` reads them back.
- `{ formatted: true }` reports each cell's text as Excel shows it, from its number format.
- `SheetEditor.insertRows`, `deleteRows`, `insertColumns` and `deleteColumns`. Everything that points at the moved cells moves with them: formulas on all sheets, defined names, merges, conditional formats, validations, hyperlinks, filters, page breaks, column widths, tables, pictures, notes, sparklines, data tables, chart series and pivot sources.
- `SheetEditor.setCells` edits and restyles cells of existing files; `addSheet` and `deleteSheet` add and remove sheets.
- `parseCsv` streams CSV rows, which `SheetWriter.addSheet` turns into a sheet.
- `SheetReader` reads Excel 97-2003 `.xls` files and OpenDocument `.ods` files: values, dates, formula results, merges, hidden rows, columns and sheets, frozen panes, defined names and document properties. `.ods` also gives formulas, hyperlinks and notes.
- `OdsWriter` writes `.ods` files: values, dates, formulas, merges, column widths, frozen panes and hidden sheets.
- Password-protected `.xlsx` files are rejected with an error that points to `decryptWorkbook` in `@xlsxflow/pro`, instead of a ZIP error.
- Cell notes on write (plain or formatted text) and `getComments()` on read.
- Conditional formats `cellIs`, `expression`, `top10`, `aboveAverage`, text rules, `duplicateValues`/`uniqueValues` and `iconSet`.
- Excel tables, sheet protection, page setup (margins, header and footer, print area and titles), row heights, hidden rows and columns, outline grouping, tab colour, and validation operators and messages.
- `Date` cell values, hyperlinks (URLs and locations in the workbook), `autoFilter`, and an optional shared string table on write.
- Reading returns formulas (`formulas: true`, shared formulas expanded), styles (`styles: true`) and rich text (`richText: true`). Theme and indexed colours are resolved to ARGB.
- PNG, JPEG and GIF images (`images` sheet option), anchored to a cell or stretched over a range. `getImages()` reads them back.
- Low-level parts are exported for add-ons: the ZIP reader and writer, `resolveWorkbookParts`, `readSharedStrings`, and `mapFormulaRefs`/`shiftFormula`.
- Tested: `.xlsm` files keep their macros through `SheetEditor`; the library runs in Cloudflare Workers without `nodejs_compat` (`scripts/workers` checks it).

### Security

Fixed crashes, hangs and memory blowups caused by crafted files:

- A ZIP directory pointing outside the file crashed Node.
- Unclosed tags and elements made the parser quadratic. The XML tokenizer is now linear on giant tags, text nodes and CDATA.
- Repeated hidden columns, far-right cells, fraction formats with long denominators and large style tables were slow or used unbounded memory.
- One deflated entry could be read many times under different names.

Also:

- `SheetEditor.edit` takes `maxUncompressedBytes`.
- Option values typed as enums are escaped, and appended rows encode control characters.
- `sheetToJson` keeps a `__proto__` header as an ordinary key.
- In-memory parts are capped at 1 GiB uncompressed by default.

### Fixed

- Sheets with frozen panes were all marked as selected, so Excel opened them grouped.
- The reader dropped or corrupted cells at stream chunk boundaries.
- Styles pointed at the wrong font, fill or border, and styles used only by `AsyncIterable` rows were missing from `styles.xml`.
- Number formats with quoted text, escapes or colours (`#,##0.00 "USD"`, `[Red]0.0`) were taken for date formats.
- Reading a corrupt file without calling `getMetadata()` caused an unhandled promise rejection, which is fatal in Node.
- `addSheet` accepted sheet names Excel refuses to open. It now throws.
- Files Excel would repair:
  - gradient stops were written as `<gradientStop>`;
  - `vertical: 'middle'` was written as is instead of `center`;
  - conditional formats came after validations.
- Data bar `minValue`/`maxValue` were ignored, every conditional format had priority 1, and colours and ranges were not XML-escaped.
- Strings with `_xHHHH_`, control characters, CR, or leading and trailing spaces now survive a round trip. `NaN` and `Infinity` are written as `#NUM!`.
- Reader:
  - Strict OOXML and non-standard part names work;
  - empty `<v/>` reads as empty and `-0` as `0`;
  - out-of-order cells land in the right column;
  - time-only values are no longer a day off, and datetimes keep milliseconds.
  - frozen panes saved by Excel as `frozenSplit` (frozen after a split) are reported.
- `sheetToJson` ignored its `headerRowIndex` argument.

### Changed

- The package ships compiled ESM and CommonJS builds with type declarations.
- Browser bundles no longer try to resolve Node's `fs`.
- `[Content_Types].xml` is written last in the ZIP.
- Real backpressure in the ZIP writer and worksheet stream. Producer errors now error the output stream instead of hanging it.
- About 2.5× faster reads, and a table-driven CRC-32 for faster writes.
- Styles, formulas and conditional formats are part of the MIT core. Paid add-ons are in the separate `@xlsxflow/pro` package.
- Benchmarks corrected: the earlier ExcelJS write time came from a cold first run, and write-excel-file was run with an old API.

## 1.0.0

- `SheetWriter` and `SheetEditor` stream the ZIP with data descriptors instead of buffering the file in memory.
- Dates are returned as ISO-8601 strings, detected from each cell's number format.

## 0.3.0-beta

- Workbooks with several sheets.
- Fixed a buffer bug that made parsing quadratic.

## 0.2.0-beta

- Deflate compression with `CompressionStream`: a 1M-cell file went from 30 MB to 2.9 MB.
- Inline and rich text strings are read.

## 0.1.0-beta

- First release: streaming reader, writer, and shared strings.
