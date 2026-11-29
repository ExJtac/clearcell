# Clearcell

An independent, local-first spreadsheet workspace for the browser and Electron desktop. Clearcell is a work in progress with partial Microsoft Excel compatibility.

## Install the desktop preview

Download the free desktop preview for macOS, Windows x64, or Linux x64. The release page lists the installer formats, verified platforms, and signing details. [GitHub Releases](https://github.com/ExJtac/clearcell/releases)

## Build from source

Use Node.js from `.nvmrc`, then:

```sh
npm ci
npm run dev
```

Open the local URL printed by Vite. For the desktop application:

```sh
npm run build
npm run desktop
```

`npm run package:desktop` creates an unpacked application for the current host. `npm run dist:desktop` creates platform installers (macOS DMG/ZIP, Windows NSIS, Linux AppImage/DEB). Build installers on their corresponding operating systems. Release signing/notarization requires the publisher's certificates and configuration; unsigned development builds are not signed releases.

Run `npm run test:package` after assembling the app to verify startup, formula calculation, autosave, and plain and password-encrypted XLSX exchange with an isolated profile. The **Verify browser and desktop** workflow can also create downloadable installer artifacts on demand.

Builds, developer caches, and desktop packages go in a per-checkout folder under the system temporary directory. Build and package commands print their output paths. Set `CLEARCELL_TEMP_DIR` to use a specific folder outside the checkout.

## Use

- Edit cells directly or use the formula bar. Formulas begin with `=`. Use the editor ribbon and context menus for formatting, rows/columns, worksheets, sorting, filtering, validation, conditional formatting, images, and hyperlinks.
- **Data → Validation messages** configures input prompts and the Stop, Warning, or Information alert for the active cell’s validation rule. Use **Data validation** to set the rule criteria and cell range.
- **Workbooks** lists documents saved on this device. **New** and **Sample** preserve the previous workbook in that list.
- **Tables** creates a named worksheet table from a selection with unique text headers. Enter formulas such as `=SUM(Table1[Amount])` to refer to a table column. Use the panel to select a saved table or remove its definition from the workbook.
- **Chart** creates column, bar, line, area, pie, doughnut, and scatter charts from a selected table. Use the first row for series names and the first column for labels or numeric X values. Open the chart panel to edit saved charts and see their data update as cells change. Charts use fixed cell addresses and need their source adjusted after structural worksheet edits.
- **Pivot tables** saves a view with nested row and column fields, independent grand total rows and columns, report filters with single or multiple selections, label, date, and value filters on row and column fields, and multiple values summarized by sum, count, count numbers, average, minimum, maximum, product, standard deviation, or variance. Place the values across columns or at any position among the row fields. Set automatic subtotals before or after the details of a row or column group. Choose one or more custom functions for subtotals. Inner-field subtotals group matching items across their parent fields and appear just before the grand total. Date filters compare whole calendar days or timestamps in date-formatted fields. Choose periods relative to today or a month or quarter across all years. Weeks start on Sunday. Value filters include numeric comparisons and top or bottom rankings by item count, cumulative percent, or cumulative sum within each group. Sort groups by a summarized value. Show each measure as a percentage of its row, column, or grand total, use Index to compare its relative weight across both axes, or show a running total across items in a base field. Refresh reads the selected source addresses again. Copy to new sheet creates a snapshot of the current results. Pivot definitions are stored in .clearcell files. The source addresses are fixed and do not adjust after row or column insertion or deletion.
- **Queries** saves ordered steps to trim, change text case, convert numeric text, and remove duplicate or empty rows. Load a query to a worksheet and refresh it in place, or copy its current results to a new sheet. Use Undo to restore the previous result after a refresh. An optional header row is preserved. Numeric conversion is explicit because it can change leading zeroes and identifiers. Query definitions and worksheet destinations are saved in `.clearcell` files.
- **Power Query (M)** in Queries runs a saved M expression against a selection, workbook-scoped named ranges, worksheet tables, or attached local files. It supports `let`, `each`, `try`, `otherwise`, `catch`, `Error.Record`, scalar expressions, custom functions, type assertions, `#table`, header promotion, row filtering, column projection, renaming, type conversion, column transforms, calculated columns, table append, grouping, flat and nested joins, sorting, pivot and unpivot transforms, and list aggregation. Flat joins support inner, outer, anti, and semi modes. Use `Table.FillDown`, `Table.FillUp`, and `Table.ReplaceValue` to clean columns, with custom replacements evaluated against each row. `Source` binds the selection. `Excel.CurrentWorkbook()` exposes table headers and gives named ranges generated column names until you call `Table.PromoteHeaders`. Attach a file under **Local query files** using the path from `File.Contents`. Read CSV data with `Csv.Document`, including custom delimiters, column names, and common text encodings. `Excel.Workbook` reads saved worksheet values, structured tables, and named ranges from attached XLSX, XLSM, XLSB, and XLS files. Use `InferSheetDimensions` with XLSX or XLSM when the saved sheet range is incomplete. Read JSON with `Json.Document` and turn nested records or lists into worksheet columns and rows. Use `Web.Contents` to fetch an HTTP or HTTPS resource and `Web.Headers` to read response headers. Web queries support relative paths, query parameters, headers, and timeouts. Cross-origin endpoints must allow access from the app. Keep or replace the attachment to refresh a linked result. Attachments are held in memory while the workbook is open. Convert ISO and regional numeric dates with `Date.From` or `Table.TransformColumnTypes`. Date, datetime, time, and duration values load as Excel numbers with the corresponding worksheet formats. Results must be a table of scalar cells. Queries use fixed worksheet addresses.
- **What-if** runs Goal Seek and one- or two-input data tables against the workbook calculation engine. Preview the input or table results before applying them. One Undo restores the previous worksheet contents. Live tables recalculate when workbook inputs change. Use What-if to refresh them or remove a table while retaining its values. Clearcell imports and exports native Excel row, column, and two-input tables with up to 500 results. If a structural edit moves a table or its inputs, the saved values remain and the table can be recreated in its new range. Scenario Manager saves and merges sets of up to 32 changing cells, applies a scenario in one undoable edit, and creates comparison sheets or numeric PivotTable reports. Native Excel scenarios and their comments, worksheet protection flags, and number formats are imported and exported.
- **Solver** in What-if optimizes a formula for a maximum, minimum, or target using up to 200 changing cells. Simplex and integer mode supports linear, binary, integer, and all-different constraints. Nonlinear and evolutionary search return verified feasible candidates. Preview results before applying them in one undoable edit, creating an answer report, or saving a scenario. Solver models travel in Excel’s worksheet-scoped defined names.
- **Automate** executes validated JSON steps against named sheets. `set`, `bold`, `currency`, and `percent` are supported. These actions are not VBA or Office Scripts. Steps are individually undoable; execution is not a single atomic transaction.
- **Data model** relates worksheet ranges as tables with one-to-many keys. Create DAX measures and build reports grouped by row and column fields. Reports recalculate from the current worksheet values, and results can be copied to a worksheet. The model travels in a Clearcell workbook. The source addresses are fixed. Supported expressions include aggregations such as `SUM` and `COUNTROWS`, iterators such as `SUMX`, `RELATED`, `FILTER`, basic `CALCULATE` column filters, and named measure references.
- **VBA** saves and runs VBA source on the active worksheet. It supports `Sub` procedures and VBA `Function` calls inside macros, including scalar arguments passed by value or reference, named and optional arguments, scalar variables, `If`, `For`, `Do`, common scalar functions, and cell values and formulas through `Cells`, `Range`, and `ActiveCell`. Recorded macros can use `Range.Select` and write formulas in R1C1 notation. The editor applies all staged changes through one undoable command after the macro succeeds. Open exported `.bas` modules in the VBA editor. Saved code travels in `.clearcell` files and can also be downloaded as `.bas`. Open **Browse embedded VBA** to inspect XLSM modules, run supported standard-module procedures, or copy their source to the editor. Embedded procedures can call helpers in the same module or public procedures in other standard modules in the project. Saved edits to those copies travel with the Clearcell workbook. XLSM export retains the original project.
- **Note** adds, edits, or removes a note for the active cell. A corner marker identifies cells with notes.
- **Protection** locks workbook structure or the locked cells of the current worksheet. Mark an active cell as unlocked before protecting its worksheet. A password is optional.
- **Print** previews the current worksheet and opens the system print or PDF dialog. Set print areas, repeating rows or columns, paper size and orientation, margins, scale or fit-to-page, page order, headings, gridlines, centering, headers, and footers. Save settings with the worksheet.
- **Download** exports a native `.clearcell` workbook, a partially compatible macro-free `.xlsx`, a macro-enabled `.xlsm` for books with an imported VBA project, or the current sheet's values as CSV.

## Storage and file compatibility

Workbook snapshots and original imported files are kept in IndexedDB, isolated by browser profile/site origin or desktop installation. There is no workbook upload, account sync, or collaboration server. Use one editing instance per workbook. Download a native backup before clearing browser data or moving devices. The local preview and hosted application have separate stores.

Native files preserve the engine snapshot, including registered plugin resources, and Clearcell charts, pivot definitions, queries, and relational data models. They have a versioned envelope validated before loading. Imported files receive a new identity so opening a backup does not overwrite a saved workbook. Malformed Excel and native files are rejected.

Older Excel XLS and binary XLSB workbooks can be opened and edited. Import retains supported cell values, formulas, number formats, defined names, worksheet visibility, dimensions, and merges. Save edits as XLSX or Clearcell. The original file remains available through Guide.

Password-encrypted Excel workbooks that use Office Agile or Standard AES open after you enter the file password. Clearcell verifies the integrity of Agile packages before reading the workbook. An unlocked workbook stays in the current session. Download a password-encrypted XLSX or XLSM to keep changes. You can also encrypt a new Excel download from an ordinary workbook. Clearcell writes Agile AES-256 with SHA-512 and a fresh random key and salts for each download.

Excel downloads can include Power Query (M) definitions and their linked worksheet tables. Connection-only queries remain available to run. Clearcell preserves imported section members and creates workbook-scoped names for local source selections. Supported linked queries can refresh their worksheet table and resize it after reopening the workbook. The current worksheet values and earlier result sheets remain in the file. Clearcell step queries are saved in `.clearcell` workbooks.

XLSX exchange preserves cell values, formulas, Excel error values and cached formula errors, basic font/fill/border/alignment/number styles, merges, dimensions, worksheet visibility, date systems, frozen panes, and scoped defined names including formulas and constants. Shared formulas are expanded through the formula engine on export. Supported dynamic array functions spill into adjacent cells, and formulas can refer to the spill with Excel’s `A1#` syntax. XLSX exports include the array ranges and calculated results. Fixed-size legacy array formulas have additional compatibility limits. Dates retain their 1900/1904 system. Excel is instructed to recalculate on open. Worksheet PivotTables with nested row and column fields and multiple measures on either axis can be imported and exported as editable tables. Supported imports retain automatic and custom subtotals, manually hidden items, report filters, label filters, absolute and relative date conditions, value comparisons, top or bottom rankings, measure sorting, and percentage, Index, and running total displays, including pivots linked to ordinary Excel tables. Label filters support text comparisons, ranges, and Excel wildcards. Date filters support exact matches, ranges, and calendar periods in either Excel date system. Custom item captions and workbook-specific collation have additional compatibility limits. A new table exports onto its own worksheet. A supported imported table can reuse its original location when the output will fit there without changing other cells. Theme-dependent colors, rich-text runs, advanced drawing features, advanced pivot layouts, macro controls, queries, external links, and other metadata are not fully mapped. The original imported file is retained and downloadable through **Guide**; it is not modified or merged with exported changes. Do not use XLSX export as a lossless archival format.

XLSX chart exchange supports worksheet charts and chart-only sheets. It includes common chart families, direct cell-range and literal series, cross-sheet references, worksheet-linked titles, standard stacking, and legends. Imported charts are available in the chart panel. Excel exports place editable charts in the worksheet or on the chart sheet. Advanced formatting, chart combinations, external references, and PivotCharts still have compatibility limits.

XLSX over-grid pictures can be opened, moved, resized, and exported as embedded PNG, JPEG, or GIF images alongside worksheet charts. The file exchange retains supported anchors, rotation, flips, crop, and picture descriptions. Linked and in-cell images, vector media, shapes, and grouped drawings have additional compatibility limits.

Excel data validation exchange includes lists, whole numbers, decimals, dates, times, text length, custom formulas, and input-only messages. Validations can cover multiple ranges and retain input text, alert text and style, dropdown visibility, blanks, and IME settings in the file. Cross-sheet list formulas use Excel’s extension, while long lists and entries containing commas are exported through a hidden worksheet. Clearcell stores multi-select lists and checkboxes in its native format. For range-based list rules, Clearcell uses one list for the entire rule. Excel can shift relative source references for individual cells. IME settings are retained for Excel.

XLSX conditional formatting includes formula and cell criteria, text and date checks, duplicate and unique values, ranking and average rules, color scales, data bars, and ordinary and mixed icon sets. The import preserves rule order, stop-if-true, multiple ranges, and supported differential styles. Advanced data bar geometry, PivotTable-specific formatting, and icon-based filters retain some compatibility limits.

Worksheet AutoFilter exchange preserves the range, selected values, blanks, and supported custom comparisons. Clearcell evaluates these filters through its worksheet filter model and keeps independently hidden rows outside the calculated filter results. Date-group, color, icon, and specialized table filters have additional compatibility limits.

Structured worksheet tables retain their names, column metadata, basic table styles, calculated-column formulas, totals settings, and compatible filters in XLSX files. Table names are available to formulas in Clearcell and its what-if calculations. Clearcell tables use fixed worksheet ranges. Editing the size or structure directly on the grid still has compatibility limits.

XLSX files with an Excel DataMashup can open their saved Power Query definitions in Queries. Supported local M expressions can reference named ranges, worksheet tables, and other queries from the same imported section. Changes to the query travel in Clearcell files.

XLSX cell links exchange web destinations, tooltips, and supported internal workbook references. Cell notes preserve text and authors, including notes on empty cells. Threaded discussions and note formatting have additional compatibility limits.

XLSX page setup exchanges print areas, repeating titles, paper and orientation, scaling, margins, print options, and ordinary worksheet headers and footers. The preview prints worksheet cells with their formatting, merges, and visible rows and columns. Embedded drawings, manual page breaks, and odd/even or first-page header variations have additional compatibility limits.

XLSX protection exchange retains workbook structure and worksheet protection flags, supported legacy or salted password verifiers, and lock and hidden properties for cell styles. Clearcell enforces workbook structure, locked worksheet values, and supported worksheet editing restrictions. Excel’s hidden formulas and editable range exceptions have additional compatibility limits.

Macro-enabled XLSM workbooks can be opened and edited as worksheets. The `.clearcell` file retains the VBA project bytes, workbook and worksheet codenames, and supported VBA signature parts. The XLSM export reattaches those parts. If a worksheet associated with the project has been deleted, XLSM export asks for the worksheet to be restored. XLSX export omits the VBA parts. Embedded code runs only when you choose a supported procedure. Clearcell retains the original project bytes and signature parts and does not verify signatures or preserve Excel form controls and custom ribbon UI. Macros that refer to a worksheet by its visible name can still be affected by renames. Preserve the original file when those features matter.

CSV import preserves all text, including leading zeroes, large identifiers, and formula-like strings. Use Transform to explicitly convert numeric text. CSV export contains evaluated values only; it does not include multiple sheets, formatting, or formulas. Text starting with `=` remains text in Clearcell but another spreadsheet program may interpret it as a formula when opening CSV.

## Verification

```sh
npm test
npm run build
npm run test:desktop
npm run install:browsers
npm run test:browser
```

The browser smoke test exercises formula calculation, autosave, Power Query local and web sources, PivotTable filters, XLSM exchange, embedded VBA, and password-encrypted Excel workbooks in Chromium, Firefox, and WebKit. Run `npm run test:browser -- chromium firefox` to select browser engines. On Linux, `npm run install:browsers -- --with-deps` installs the required system libraries for an isolated test machine.

Tests exercise real XLSX bytes, both date systems, shared formulas, editable PivotTable round-trips, CSV quoting/newlines, malformed native files, analytics, automation validation, VBA worksheet changes and Undo, relational DAX reports, live what-if recalculation, native Excel structured-table, data-table, validation, conditional formatting, chart, and chart-sheet round-trips, and the actual Univer calculation engine. The formula regression covers representative arithmetic, aggregation, conditional, lookup, text, date, error, and dependency-recalculation behavior. It does **not** establish correctness for every Excel function or workbook.

The Electron smoke test starts the desktop app with a temporary profile and verifies the editor canvas, IndexedDB autosave, formula calculation, Goal Seek, Solver, live what-if data tables, scenario summaries, validation, charts, embedded images, conditional formatting, structured table references, and worksheet print preview and PDF rendering, workbook structure protection, legacy Excel import, cell notes, Power Query, nested PivotTable rows, columns, measures, label, date, and value filters, and encrypted workbook exchange and session storage. The suite has passed on macOS ARM64 and Intel, Windows x64, Ubuntu x64, and Debian Linux ARM64. The workflow in `.github/workflows/verify.yml` runs the tests and packages the desktop app on macOS, Windows, and Linux. The release with multiple PivotTable measures also passed on Debian x64 under QEMU.

## Remaining Excel compatibility

Work remains on writing edited VBA source back into Excel projects, workbook and worksheet VBA events, broader VBA language and Excel object-model support, Excel/COM add-ins, advanced M language and standard-library features, advanced web authentication, database connectors, and Data Model query load targets, Excel Power Pivot model interchange, full DAX coverage, PivotTable timelines, calculated fields, and interactive slicers, full chart families, full Solver report and method parity, data-table dependency chains and structural refactoring, complete OOXML fidelity, legacy XLS and certificate-based workbook encryption, real-time collaboration, advanced print and page setup settings, and comprehensive accessibility and mobile support. Browser compatibility and native packages need verification on each supported operating system and browser.

## License and contributions

Clearcell is developed in the [public GitHub repository](https://github.com/ExJtac/clearcell) under the [MIT License](docs/LICENSE). Browser and desktop builds include the project license and third-party notices.

Keep source changes in the GitHub repository. Generate synthetic workbooks for automated tests and keep workbook uploads, credentials, and build output outside Git.

## Components

The editor and calculation engine use Univer 1.6.2 (Apache-2.0). XLSX conversion uses ExcelJS (MIT), JSZip, and saxes (ISC). Binary Excel import uses SheetJS Community Edition (Apache-2.0). Excel password verification uses noble-hashes (MIT). Power Query syntax uses Microsoft’s Power Query parser (MIT). CSV uses Papa Parse (MIT), charts use Chart.js (MIT), persistence uses idb (ISC), and desktop packaging uses Electron (MIT). Solver uses the HiGHS WebAssembly runtime for linear and mixed-integer optimization. Production assets bundle their JavaScript dependencies; desktop main-process code only imports Electron and Node built-ins. Third-party notices are included in the build.
