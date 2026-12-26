# mksheet

The spreadsheet layer of the MK programs ([mkspread](https://github.com/mythicalkingdom/mkspread) in the terminal, mkcalc with a GUI):
one source that they all build against, so that there are no copies to keep in sync.  It sits next to
[mkdoc](../mkdoc) (the document layer) and above [mkrtl](../mkrtl).  Free Pascal 3.2.2, Linux first, Windows kept working.
GPL-3.0-or-later.  **No GUI and no terminal** (no LCL, no BGRABitmap, no curses).

| unit | what |
|---|---|
| uSheet | the worksheet: sparse cells (`TSheet`, `TCell`), range names, titles, column widths, the change journal (undo), `TRange`, addresses |
| uFormula | formula text to a tree and back (the Release 2 dialect: `@SUM(A1..B2)`, `+A1*2`), the function registry, `TValue` |
| uCalc | recalculation: natural order by dependencies (only what a change affects, no recursion), columnwise and rowwise sweeps, iteration, circular references |
| uFnOpen | the OpenFormula function names and the functions that only OpenFormula has |
| uStyles | how cells look: fonts, colours, alignment, borders, number format codes; column widths, row heights, merged cells, frozen panes |
| uNumFmt | number format codes (0.00, #,##0, 0%, yyyy-mm-dd, h:mm AM/PM ...): showing a number the way a code says |
| uCsv | CSV / TSV / clipboard text in and out; what a typed entry becomes (number, percent, date, truth value, formula, text) |
| uXlsx | Excel workbooks (.xlsx) read and written: sheets, values, formulas (shared formulas too), styles, widths, heights, merges, frozen panes, charts |
| uHelper | the helper interface: a session that answers JSON requests (open, save, get, set, range, set_range, csv ...); `make helper` builds `mksheet-helper`, which speaks it over standard input and output |
| uCellHelper | helper programs: run a small program that returns a value or a block of values for the cells (the protocol of mkwrite, with "value" and "values") |
| `uQuery`, `uQuerySqlite` | database queries: `:name` parameters from cells, filling a block, SQLite, PostgreSQL and MariaDB/MySQL (read only) |
| uChart | charts: made from a block of cells, their data, and their layout as shapes and text for screen and printer |
| `uCatalog` | the tables, columns and foreign keys of a database, and how their names are written in SQL |
| `uQueryBuild` | a query from choices (joins, columns, totals, filters, order) to SQL, one way |
| uUndo | undo and redo: a block before a change, the whole sheet when rows or columns come in or go out, a sheet's settings, and sheets added, deleted or renamed |
| uPointing | entering a formula by pointing, the text side: where an address may go, the reference at the caret, the text of a block, F4 (A1 / $A$1 / A$1 / $A1), the references of a formula |
| uAutoSum | the SUM formulas that AutoSum puts for a selection |
| uFilter | filtering rows of a block of data by a condition (rows are hidden, not deleted) |
| uFuncInfo | category, argument names and a line of text for each function (for a function wizard) |
| uSort | sorting a block of rows by several columns (numbers, text, empty cells last, stable) |
| uFill | fill down, fill right, fill series (numbers, months, days, text with a number) |
| uFind | find and replace: options, next match, all matches, replacing in the stored text |
| uOds | OpenDocument spreadsheets (.ods): cells, formulas and values of all sheets, charts; read and written, checked against LibreOffice |
| uWorkbook | several sheets: names, stable sheet numbers, rename / delete / move; formulas refer to `Sheet2.A1`, `'My sheet'.A1..B9` |
| uDepGraph | the index of which formulas use which cells and ranges |
| uLimits | the size of a worksheet: classic 256 x 8192 or full 16384 x 1,048,576 (a variable a program sets once) |
| uCellFmt | number formats and how a cell is shown (Fixed, Sci, Currency, Comma, Percent, Date and so on) |
| uDates | serial dates and times (with the 1900 leap-year quirk of the classic programs), the international settings |
| uFuncLib, uFnCore, uFnTime, uFnFin | the @function library (math, string, date and time, financial, lookup, database) |
| uEditOps | copy, move, insert and delete rows and columns, sort row reordering |
| uDataOps | the /Data operations: fill, sort, query, distribution, matrix, regression, parse |
| uWk1 | `.WK1` and `.WKS` files (records, formula RPN, print settings), LICS and CP437 text (`uCharsets`) |
| uTextImport | text and CSV import |
| uPrinting | the text of a printed range in pages (headers, footers, margins, borders, page breaks) |
| uLocaleNum, uRefEdit | numbers typed in the chosen punctuation; F4 style cycling of cell references |

## Use

The connections to databases are [mkdb](https://github.com/mythicalkingdom/mkdb), the submodule `mkdb` here
(`git submodule update --init`; `MKDB=../mkdb` for a sibling checkout).  A program that uses the query units adds
`-Fu.../mkdb/src`.

Build against a sibling checkout: `fpc -Fu../mksheet/src ...`.  The programs take the path from `MKSHEET`
(default `../mksheet`; a release has it as a git submodule, as mkdoc).  `make test` runs the unit tests and, when a folder of
real `.WK1` files is given (`make test SAMPLES=../mkspread/private-samples`), the corpus test: every formula of every file
must decode, re-encode to the same bytes and recalculate to the value the file stored.

## Rules

* **Layering:** a unit here uses only units here, mkdb's, the compiler's own and the FPC packages.  Nothing from a program.
* **Only add.** Do not rename, re-sign or change the behaviour of anything a unit exports.  If a signature has to change, add a
  new routine and leave the old one.  A routine that exists for one program's conventions stays in that program.
* **Look in the family first.**  Before writing a function, search mkspread, mkdoc and mkrtl for one that exists.
* **A new unit or routine comes with a test** in `tests/` (named `*_test.pas`; `make test` finds it by name).
* Programs take a change when they move their mksheet checkout forward; the program's own tests are run first.

The direction of the layer (workbook, OpenFormula, ODS, XLSX, data connections) is in [docs/PLAN.md](docs/PLAN.md).

## Macros

`uVbaProj` reads the VBA source kept in an `.xlsm` file, `uVbaParse` and `uVbaRun` run it, and `uVbaExcel` gives it the
workbook. A host (a `TVbaHost`) supplies the message boxes; the interpreter has no access to files, programs or the
network, and stops a macro that runs too long. They are written from Microsoft's published descriptions of the language
and file format (MS-VBAL, MS-CFB, MS-OVBA) and of the Excel object model.

