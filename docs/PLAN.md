# mksheet: where it is going

Decisions of 2026-12-20 (with the project owner).  mksheet starts as the engine of mkspread (the terminal program) moved out
unchanged, then grows what a GUI spreadsheet, **mkcalc**, needs.  mkspread keeps working on every step.

## The programs
* **mkspread / mkspreadt**: the terminal program with the classic keystrokes and menus.  It is the only place for "classic mode".
* **mkcalc**: a GUI spreadsheet (Lazarus, mkgui, like mkwrite and mkpresent).  Native format **ODS**.  OpenFormula only: no Release 2
  syntax and no classic keys in the GUI.  Helper programs (the JSON protocol of mkwrite) are wanted.
* Both build on **mksheet** (this layer), **mkdoc** (zip and XML, PDF, recovery) and **mkrtl**.

## Steps
1. **Extract the engine** (done): the terminal-free units of mkspread, with their tests, unchanged in behaviour.
2. **The calculator and the size** (done): the sheet size is a setting (`uLimits`; the classic size by default); the calculator
   keeps an index of what depends on what and recalculates only what a change affects, in order, without recursion.  Measured
   with `make bench N=1000000` (1,000,000 cells, 50,000 formulas): an edit of one cell and its recalculation takes 1 ms (188 ms when
   everything was recalculated); a chain of 400,000 dependent cells 1 s (it overflowed the stack at about 10,000 before); a full
   recalculation of 50,000 formulas 200 ms; memory about 200 bytes a cell.  Still to do for speed: a running total
   `SUM($A$1:A5000)` is calculated from scratch each time (a prefix cache), and the memory per cell.
3a. **OpenFormula dialect** (first part done): `FormulaDialect := fdOpen` (set once by the program) makes the formula reader and writer use
   OpenFormula: `=SUM(A1:B2;Sheet2.C3)`, `$Sheet1.A1`, `[.A1:.B2]` (the file form), `"a""b"`, `50%`, `TRUE()`, `&` on numbers, comparisons give
   truth values (`TValue.IsBool`).  Functions: a Release 2 function that acts the same gets its OpenFormula name (`SetOFName`), the others
   are written in `uFnOpen` (IF AND OR NOT XOR CONCATENATE ISBLANK ISERROR IFERROR PRODUCT COUNT COUNTA SUMIF COUNTIF VLOOKUP HLOOKUP MATCH INDEX ROW COLUMN MEDIAN STDEV VAR LARGE SMALL SIGN TRUNC FACT LOG SUBSTITUTE SEARCH REPLACE TODAY WEEKDAY POWER INT MOD ROUND ROUNDUP ROUNDDOWN
   CHOOSE MID FIND ...).  Still to do: the long tail of functions (text, date, statistics, lookup, financial, matrix), error kinds (done: #DIV/0! #REF! #NAME? #NUM! #VALUE!)
   (#DIV/0! #N/A #VALUE! #REF! #NAME? #NUM!), text-to-number conversion rules, array formulas, display of truth values in uCellFmt.
4a. **ODS, first part** (done: `uOds`; `tests/ods_test.pas` reads our file with `soffice --headless` and compares the numbers, and reads
   what LibreOffice saves): sheets, numbers, text, booleans, dates and times (as serial numbers), errors, formulas in the file form
   (`of:=SUM([.A1:.B2])`, `[$Sheet2.A1]`), gaps of rows and columns, repeated rows and columns.  Still to do (step 5 with the styles):
   number formats, fonts, colours, borders, column widths and row heights, merged cells, named ranges, freeze panes, notes, hidden
   sheets, protection; cached values of formulas from other producers are recalculated instead.
5. **Styles** (first part done: `uStyles`, `uNumFmt`; ODS read and write of cell styles, number formats, column widths, row heights, merged
   cells; the number formats are checked against what LibreOffice shows for 16 codes): `TSheet.Layout` holds the look of a sheet, the
   workbook a table of styles.  Insert, delete, copy, move and sort carry styles, sizes and merges along (`layout_test`).  Names of ranges and frozen panes are in the ODS file too (checked: LibreOffice resolves the names; its view settings cannot be checked headless).  Still to do: column and row
   default styles, named cell styles, conditional formats, frozen panes in the file, fonts in the ODS font table, themes.
6. **CSV and clipboard** (done: `uCsv`; checked against LibreOffice's reading of the same text): delimiter guess, quotes and line breaks in
   fields, entries typed or pasted become numbers, percentages, ISO dates and times, truth values, formulas or text; export as plain values or
   as shown.  Still to do: other character sets (the classic `uCharsets` converts), HTML on the clipboard, locale decimal commas.
7. **XLSX** (first part done: `uXlsx`; our file is read by LibreOffice and the file LibreOffice saves is read by us, both checked in
   `xlsx_test`): sheets, numbers, text (shared strings), truth values, errors, formulas with the cached results, shared formulas,
   cell formats, fonts, colours, borders, alignment, number formats, column widths, row heights, merged cells, frozen panes.
   Still to do: named ranges, dates in 1904 mode, hidden sheets, comments, conditional formats, charts, array formulas, theme colours and
   indexed colours (only RGB colours are read), functions Excel spells differently.
8a. **Helper interface** (done: `uHelper`, `tools/mksheet_helper.pas`): JSON lines in and out; new, open, save (.ods .xlsx .csv .tsv), sheets,
   add_sheet, get, set (typed like a user types), range, set_range, recalc, csv.  Still to do: styles, merges and widths through the
   interface, named ranges, a socket or pipe server for a running mkcalc window, undo.
8b. **Undo** (done: `uUndo`): `Remember` a block (cells and looks) or `RememberAll` (also sizes, merges, names, frozen panes) before a change;
   `Undo` and `Redo` swap it back, on the right sheet; a limit on entries and on cells held.  Not undone: sheets added, deleted, renamed.
8c. **Pointing** (done: `uPointing`): the text side of entering a formula by clicking and dragging cells.
2b. **Workbook** (done: `uWorkbook`, sheet-qualified references, dependencies and calculation across sheets, rename/delete/move; still to do: row/column insert, delete and copy that also rewrite references on the other sheets, workbook-wide names, a sheet delete that can be undone): several sheets, references between sheets (`$Sheet2.A1`), full Calc size (16384 columns by 1,048,576 rows; speed at
   the large sizes is expected to suffer: measure, then improve the recalculation order and the storage).
3. **OpenFormula:** a second dialect of the formula parser and printer over the same tree, and a larger function library.  The
   Release 2 dialect stays for mkspread and for `.WK1` files.
4. **ODS** load and save (named cell styles, number formats, widths and heights, merged cells, names, freeze panes, notes), with
   the `mkw:` extension namespace for what ODS cannot hold.  Tests against LibreOffice (`soffice --headless`).
5. **Cell styles and rich formats:** fonts, colours, borders, alignment, wrap, custom number format codes.
6. **CSV** both ways with the locale; clipboard formats (text, HTML).
7. **XLSX** import and export (after the program works; the same size of task as PPTX for mkpresent).
8. **Charts** (later), **helpers** (a range filled from a program's JSON reply), **data connections** (later phase, see below).

## Data connections (later)
Spreadsheets that query a database are clumsy in Excel; leave room for a better way.  Likely PostgreSQL and MySQL.  Keep in
mind from the start: a range or sheet can be bound to a *source* (a query and its parameters), refreshed on demand, with the
result stored in the file as ordinary cells plus the definition of the source (never the password).  The /Data Query work of
mkspread is a small model of it.  Nothing is built for this yet; no unit may assume that every cell was typed by a person.
