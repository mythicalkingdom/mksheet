{ mksheet - the spreadsheet layer of the MK programs (no GUI, no terminal).
  Copyright (C) 2026 The mksheet authors

  This program is free software: you can redistribute it and/or modify
  it under the terms of the GNU General Public License as published by
  the Free Software Foundation, either version 3 of the License, or
  (at your option) any later version.

  This program is distributed in the hope that it will be useful,
  but WITHOUT ANY WARRANTY; without even the implied warranty of
  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
  GNU General Public License for more details.

  You should have received a copy of the GNU General Public License
  along with this program.  If not, see <https://www.gnu.org/licenses/>. }

{ How cells look: fonts, colours, alignment, borders and the number format code; column
  widths and row heights, merged cells, frozen panes.  The classic program keeps using the
  Release 2 formats of uCellFmt; a GUI program uses these. }
unit uStyles;
{$mode objfpc}{$H+}

interface

uses uPageSetup, uTable, SysUtils, Classes, Generics.Collections;

const
  svShown = 0;
  svHidden = 1;
  svVeryHidden = 2;        { Excel: only a macro can show it }

type
  TBorderKind = (bkNone, bkHair, bkThin, bkMedium, bkThick, bkDashed, bkDotted, bkDouble);
  TBorder = record
    Kind: TBorderKind;
    Color: Integer;                 { $RRGGBB, -1: automatic (black) }
  end;
  THAlign = (haGeneral, haLeft, haCenter, haRight, haJustify);
  TVAlign = (vaBottom, vaMiddle, vaTop);

  TCellStyle = record
    FontName: string;               { '' = the default font }
    FontSize: Double;               { points, 0 = the default size }
    Bold, Italic, Underline, Strike: Boolean;
    FontColor: Integer;             { $RRGGBB, -1 = automatic }
    BackColor: Integer;             { $RRGGBB, -1 = none }
    HAlign: THAlign;
    VAlign: TVAlign;
    Wrap: Boolean;
    Indent: Integer;
    Borders: array[0..3] of TBorder;     { left, right, top, bottom }
    NumFmt: string;                 { a format code, '' = General }
    { what counts while the sheet is protected: a cell is locked unless it says otherwise }
    Unlocked, HideFormula: Boolean;
    { what a file said about the look that is not shown here: written back to .xlsx as long as the matching look is
      not changed (alignment attributes, font elements, a pattern or gradient fill, a diagonal border) }
    XlAlign, XlFont, XlFill, XlDiag: string;
  end;

  TStyleTable = class
  private
    FList: array of TCellStyle;
  public
    constructor Create;
    function Count: Integer;
    procedure Clear;
    function Get(i: Integer): TCellStyle;
    { the number of a style (added when it is new); 0 is the default style }
    function Intern(const s: TCellStyle): Word;
  end;

  TMerge = record
    R1, C1, R2, C2: Integer;
  end;

  { a conditional format: the cells of a range that meet a condition look different.  Op: 0 equals, 1 does not equal, 2 contains,
    3 begins with, 4 is greater than, 5 is less than, 6 greater or equal, 7 less or equal, 8 is empty, 9 is not empty,
    10 is between V1 and V2, 11 is not between, 12 ends with, 13 the formula V1 is true (written for the range's first cell);
    14 colour scale (V1 'percentile': the middle colour at the median), 15 data bar, 16 icon set: these look at the numbers of the
    whole range and have no condition.  17 among the V1 highest, 18 lowest (V2 '%': V1 is a percentage), 19 above, 20 below the
    average, 21 the value is there more than once in the range, 22 only once }
  TCondRule = record
    R1, C1, R2, C2: Integer;
    Op: Integer;
    V1, V2: string;
    FontColor, BackColor: Integer;          { $RRGGBB, -1 unchanged }
    Bold, Italic, Underline, Strike: Boolean;
    Low, Mid, High: Integer;                { colour scale: $RRGGBB of the lowest, middle and highest; Mid -1 two colours.
                                              A data bar's colour is Low }
    IconSet: Integer;                       { icon set: see CondIconSets in uCondFmt }
    { thresholds other than the usual ones of a scale, bar or icon set: one for each point, "type value" separated by '|',
      the type min, max, num, percent, percentile or formula, with '>' before it where the value itself is not enough;
      '' the usual }
    Stops: string;
    Reverse: Boolean;                       { icons in the opposite order }
    HideValue: Boolean;                     { a bar or icons without the number (kept for Excel; still shown here) }
    { from an Excel file, to be written back while the rule is as it was read (XlSig): its cfRule without priority and
      format number, its format, and its entry among the newer ones }
    XlXml, XlDxf, XlExt, XlSig: string;
  end;

  { a part that a picture or shape of an Excel file points to }
  TKeptRel = record
    Id, Kind, Target: string;
    External: Boolean;
    Data: RawByteString;                    { the file itself, when it is inside the workbook }
  end;

  { What an Excel file holds that is not shown or used here, held so that saving as .xlsx writes it back: a link on a range
    of cells, or a picture or shape anchored to cells.  It moves with rows and columns. }
  TKeptItem = record
    IsLink: Boolean;
    Control: Boolean;                       { an ActiveX control (see uXlsxActiveX.inc for what its fields hold) }
    R1, C1, R2, C2: Integer;                { the cells of a link; the corner cells of a picture }
    Target, Location, Display, Tip: string; { a link: outside address, place in the workbook (sheets as numbers) }
    OneCell: Boolean;                       { a picture of a fixed size at R1, C1 }
    DX1, DY1, DX2, DY2: Int64;              { offsets into the corner cells; DX2, DY2 the size when OneCell }
    EditAs, Xml: string;
    Rels: array of TKeptRel;
  end;
  TKeptItems = array of TKeptItem;

  { A pivot table of an Excel file that cannot be rebuilt here: its cells are ordinary cells, and its definition and the
    one of its data are written back as they were }
  TKeptPivot = record
    R1, C1, R2, C2: Integer;                { where it stands }
    Table, Cache, Records: string;          { the parts of the file; Records '' when there were none }
  end;
  TKeptPivots = array of TKeptPivot;

  { A pivot table: totals of a block of data (Source, whose first row names the fields) grouped by the items of the row
    and column fields.  The result is ordinary cells from (R, C); Rows and Cols are the block filled last (0: not yet).
    Fields are known by their headings, so that columns may be moved. }
  TPivotFunc = (pfSum, pfCount, pfAverage, pfMin, pfMax);
  { how a value is shown: as it is, or as its share of the grand total, of its row's or of its column's total }
  TPivotShow = (shPlain, shOfTotal, shOfRow, shOfColumn,
    shRunning, shDifference);   { both run down the items of the innermost row field }
  TPivotValue = record
    Field: string;
    Func: TPivotFunc;
    Title: string;                          { a heading of one's own; '' for "Sum of ..." }
    Show: TPivotShow;
  end;
  TPivotFilter = record
    Field: string;
    Hidden: string;                         { the items left out, separated by #10; '' for an empty one }
    BySlicer: Boolean;                      { chosen by a slicer on a field that is not among the Filters }
  end;
  { the order of the lines: by their labels, or by the total of the first value }
  TPivotSort = (psLabel, psSmallest, psLargest);
  { a filter on a field of the rows or columns: by the labels of its items, or by one of the values each item totals.
    Contains and the like are for labels only, Top and Bottom (A: how many) for values only. }
  TPivotOp = (poEquals, poNotEquals, poGreater, poGreaterEq, poLess, poLessEq, poBetween, poNotBetween,
    poBegins, poNotBegins, poEnds, poNotEnds, poContains, poNotContains, poTop, poBottom);
  TPivotCond = record
    Field: string;
    ByValue: Boolean;
    Value: Integer;                         { which of the values, from 0 (ByValue) }
    Op: TPivotOp;
    A, B: string;                           { B: the upper end of between }
  end;
  { a value worked out from the totals of other columns: its name and formula, the columns named in it }
  TPivotCalc = record
    Name, Formula: string;
  end;
  TPivotDef = record
    Name: string;
    SourceSheet, SR1, SC1, SR2, SC2: Integer;   { SourceSheet 0: the block is gone }
    R, C, Rows, Cols: Integer;
    RowFields, ColFields: array of string;
    Values: array of TPivotValue;
    Calcs: array of TPivotCalc;             { a value whose Field is one of these is worked out }
    Filters: array of TPivotFilter;
    Conds: array of TPivotCond;
    Sort: TPivotSort;
    HideZero: Boolean;                      { lines whose first value totals zero are left out }
  end;
  TPivotDefArray = array of TPivotDef;

  { Data validation: what a cell may be given.  Kind 0 whole number, 1 decimal number, 2 list, 3 text length,
    4 date (V1 and V2 written 2026-12-31), 5 any value (only a message when the cell is selected);
    Op (not for a list) 0 between V1 and V2, 1 not between, 2 equal, 3 not equal, 4 greater than, 5 less than,
    6 greater or equal, 7 less or equal.  A list is V1: the items written with commas, or a range like A1:A9.
    Style of the message when the entry is refused: 0 stop (not accepted), 1 warning (may go on), 2 information. }
  TValRule = record
    R1, C1, R2, C2: Integer;
    Kind, Op: Integer;
    V1, V2: string;
    AllowBlank: Boolean;
    Style: Integer;
    Title, Msg: string;
    InTitle, InMsg: string;       { shown while the cell is selected; both '' nothing }
  end;

  { a note (comment) of one cell }
  TNote = record
    R, C: Integer;
    Text: string;
  end;

  { a parameter of a database query: :Name in the SQL takes the value of Source (a cell such as B1 or
    Sheet2!B1, a range name of one cell, or NULL).  An empty cell stops the query unless EmptyNull. }
  TQueryParam = record
    Name, Source: string;
    EmptyNull: Boolean;
  end;

  { a database query whose result fills cells from (R, C).  Conn names a connection the user has set up;
    Kind ('postgresql' or 'sqlite') and Database say what it has to be.  No host, user or password here.
    Rows and Cols are the block it filled last, the header row included (0: not yet run). }
  TQueryDef = record
    Name, Conn, Kind, Database: string;
    Sql: string;
    R, C: Integer;
    ColNames: string;            { the range names made for the columns, separated by ';' }
    Params: array of TQueryParam;
    { the query builder's choices (uQueryBuild's JSON) and the SQL they gave; '' never built.  With Sql no longer
      that SQL, it has been edited by hand }
    Built, BuiltSql: string;
    Rows, Cols: Integer;
    Incomplete: Boolean;          { rows were left out because of the row limit }
    Used: string;                 { the parameter values of the last run (to know when it is out of date) }
  end;

  TQueryDefArray = array of TQueryDef;

  { a block that a helper program filled, kept so that it can be run again.  Helper and Action are names, never a
    command: only a helper the user has set up is run.  (R, C) and Rows, Cols are the block.  Sent is the request of
    the first run, sent again as it is; '' when the input is the cells (InR, InC) by (InRows, InCols) as they are. }
  THelperRun = record
    Helper, Action, Caption: string;
    R, C, Rows, Cols: Integer;
    InR, InC, InRows, InCols: Integer;
    Sent: string;
  end;
  THelperRunArray = array of THelperRun;

  TChartKind = (ckColumn, ckBar, ckLine, ckArea, ckPie, ckScatter, ckColumnLine, ckDoughnut, ckRadar, ckBubble, ckStock);
  TChartTrend = (trNone, trLinear, trExponential, trLogarithmic, trPower, trAverage);
  TChartLegend = (lgNone, lgRight, lgBottom, lgTop);

  { cells a chart takes its data from: of the sheet with the number SheetId.  R1 = 0: none }
  TChartRef = record
    SheetId: Integer;
    R1, C1, R2, C2: Integer;
  end;

  TChartSeries = record
    NameRef: TChartRef;          { the cell that names the series ... }
    NameText: string;            { ... or a name of its own when there is no cell ('' : "Series n") }
    Values: TChartRef;           { one row or one column }
    XValues: TChartRef;          { scatter and bubble: the x of each value }
    Sizes: TChartRef;            { bubble only: how big each mark is }
    Color: Integer;              { $RRGGBB, -1: the next of the palette }
    Secondary: Boolean;          { measured on an axis of its own, at the right }
    Trend: TChartTrend;          { a line fitted through the values }
    Equation: Boolean;           { ... with its equation written by it }
  end;
  TChartSeriesArray = array of TChartSeries;

  { a chart that floats on a sheet: its top left corner is DX, DY points inside cell (Row, Col) }
  TChartDef = record
    Name: string;                { its own on the sheet: 'Chart 1' }
    Kind: TChartKind;
    Stacked: Boolean;            { column, bar and area }
    Percent: Boolean;            { stacked to 100 % (with Stacked) }
    Depth: Boolean;              { a 3D look: column, bar, line, area and pie }
    Volume: Boolean;             { stock: the first series is the volume traded }
    Categories: TChartRef;
    Series: TChartSeriesArray;
    Title, XTitle, YTitle: string;
    Y2Title: string;             { of the axis at the right, when a series has one }
    Legend: TChartLegend;
    Labels: Boolean;             { each value written by its mark }
    Row, Col: Integer;
    DX, DY, W, H: Double;        { points }
  end;
  TChartDefArray = array of TChartDef;

  { a sparkline: a tiny chart of a row or column of numbers, drawn in a cell behind what the cell holds }
  TSparkMark = (smMarkers, smHigh, smLow, smFirst, smLast, smNegative);
  TSparkMarks = set of TSparkMark;
  TSparkKind = (spLine, spColumn, spWinLoss);
  TSparkline = record
    Row, Col: Integer;
    Data: TChartRef;
    Kind: TSparkKind;
    Color, MarkColor: Integer;   { $RRGGBB; MarkColor: of the marked and the negative points }
    Marks: TSparkMarks;
  end;
  TSparklineArray = array of TSparkline;

  { a text whose parts look different, as an .xlsx file had it: kept to be written back while the cell still holds
    that text.  Xml: the runs. }
  TRichText = record
    Row, Col: Integer;
    Plain, Xml: string;
  end;
  TRichTextArray = array of TRichText;

  { a what-if "data table" of Excel: the block R1..R2, C1..C2 holds the answers; the row above it and the column left
    of it hold what goes in and the formulas asked about.  TwoD: values along the top go to (In1R, In1C), values down
    the left to (In2R, In2C), and the formula is in the corner.  Otherwise ByRow says the values are along the top
    (formulas down the left), else down the left (formulas along the top); they go to (In1R, In1C). }
  TDataTable = record
    R1, C1, R2, C2: Integer;
    TwoD, ByRow: Boolean;
    In1R, In1C, In2R, In2C: Integer;
  end;
  TDataTableArray = array of TDataTable;

  { a "scenario" of Excel: a named set of values for some cells, put into them when it is shown }
  TScenarioCell = record
    R, C: Integer;
    Value: string;               { as a file says it: a number with a point, or words }
  end;
  TScenario = record
    Name, Comment: string;
    Cells: array of TScenarioCell;
  end;
  TScenarioArray = array of TScenario;

  { one part of such a text, for showing.  Own: the part says how it looks (else it looks as the cell does);
    Color $RRGGBB, -1 the cell's (also for a colour of the theme) }
  TRichPart = record
    Text: string;
    Own, Bold, Italic, Underline, Strike: Boolean;
    Color: Integer;
  end;
  TRichPartArray = array of TRichPart;

  { a form control: a button, check box, option button, list ... from (R1, C1) to (R2, C2), the offsets in pixels into
    those cells.  Kind is one of ct...; Macro runs when it is used }
  TFormButton = record
    R1, C1, DY1, DX1, R2, C2, DY2, DX2: Integer;
    Caption, Macro: string;
    Kind: Integer;
    Link: string;                 { the cell it writes, as Sheet.$A$1 or $A$1; '' none }
    Source: string;               { the cells a list takes its entries from }
    Value: Integer;               { what it shows when there is no linked cell }
    Min, Max, Step, Page: Integer;
    Lines: Integer;               { the entries a drop-down shows at once }
  end;
  TFormButtonArray = array of TFormButton;

  { a slicer: where it is, anchored as a button is, and what it chooses among: a column of a table (Table), or a
    field of a pivot table (Pivot, on the sheet of that SheetId) }
  TSlicer = record
    Name, Caption, Cache: string;           { Cache: the name the file knows its choice by }
    Table, Pivot, Field: string;
    PivotSheet: Integer;
    R1, C1, DY1, DX1, R2, C2, DY2, DX2: Integer;
    Columns, RowHeight: Integer;            { 0: the usual }
    Style: string;
  end;
  TSlicerArray = array of TSlicer;

const
  ctButton = 0;
  ctCheck = 1;
  ctOption = 2;
  ctDrop = 3;
  ctList = 4;
  ctSpin = 5;
  ctScroll = 6;
  ctGroup = 7;
  ctLabel = 8;
  { the names the file gives them }
  ControlNames: array[ctButton..ctLabel] of string = ('Button', 'Checkbox', 'Radio', 'Drop', 'List', 'Spin', 'Scroll', 'GBox', 'Label');

type

  TInt64Array = array of Int64;
  TIntArray = array of Integer;
  TStyleMap = specialize TDictionary<Int64, Word>;
  TSizeMap = specialize TDictionary<Integer, Double>;

  { the look of one sheet }
  TSheetLayout = class
  private
    FCells: TStyleMap;
    FCols: TSizeMap;
    FRows: TSizeMap;
    FColStyle, FRowStyle: TSizeMap;   { the look of a whole column or row: its cells without one of their own take it }
    FHidRows, FHidCols: TSizeMap;     { hidden rows and columns (the value is not used) }
    FOutRows, FOutCols: TSizeMap;     { rows and columns in groups: the value is how deep, 1 to 7 }
    FMerges: array of TMerge;
    FConds: array of TCondRule;
    FVals: array of TValRule;
    FNotes: array of TNote;
    FQueries: array of TQueryDef;
    FRuns: THelperRunArray;
    FCharts: array of TChartDef;
    FSparks: TSparklineArray;
    FData: TDataTableArray;
    FScenarios: TScenarioArray;
    FRangesXml, FIgnoredXml: string;
    FRich: TRichTextArray;
    FButtons: TFormButtonArray;
    FSlicers: TSlicerArray;
    FOwnTable: Boolean;
    procedure RemapRuns(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapData(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapScenarios(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapSparks(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapRich(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapButtons(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapQueries(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapCells(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapMerges(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapTables(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapConds(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapValsNotes(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapPivots(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapAnchors(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
    procedure RemapPrint(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
  public
    { Excel tables on the sheet; TablesVersion changes whenever they do }
    Tables: TTableDefs;
    TablesVersion: Integer;
    Styles: TStyleTable;
    FreezeRows, FreezeCols: Integer;
    { a view split into panes that scroll apart: how many rows and columns the upper and the left pane are high and wide
      (0 not split); not used together with frozen rows or columns }
    SplitRows, SplitCols: Integer;
    { AutoFilter: the range whose first row holds the buttons (AutoR1 = 0 when there is none) and the
      columns now filtered, each by the one value its cells must show }
    AutoR1, AutoC1, AutoR2, AutoC2: Integer;
    AutoCols: array of Integer;
    AutoVals: array of string;
    Kept: TKeptItems;               { from an Excel file; only written back }
    KeptPivots: TKeptPivots;
    Pivots: TPivotDefArray;         { a changed array is a new one (SetLength), as Undo holds the old }
    CodeName: string;               { the name macros know the sheet by }
    TabColor: Integer;              { $RRGGBB of the sheet's tab, -1: none }
    TabColorXml: string;            { the attributes as an Excel file had them (a theme colour); '' once changed }
    Protection: string;             { '' not protected, else the attributes of Excel's sheetProtection }
    { the line that sums a group stands above or left of it, not below or right }
    SummaryAbove, SummaryLeft: Boolean;
    HideGrid, HideZeros: Boolean;   { how the sheet is shown }
    HideHeadings: Boolean;          { an Excel file hid the row and column headings; only kept }
    Zoom: Integer;                  { percent the file asked for, 0: none; only kept }
    ActiveTab: Boolean;             { the sheet the file opens on }
    { a new printed page starts with these rows and columns (page breaks set by hand) }
    RowBreaks, ColBreaks: TIntArray;
    Visibility: Integer;            { svShown, svHidden or svVeryHidden }
    { what is printed (none: the whole sheet) and the rows and columns repeated on every page (0 = none).
      Kept for Excel and .ods files }
    Page: TPageSetup;               { paper, margins, headers ...; kept like the print areas }
    PrintAreas: array of TMerge;
    TitleRow1, TitleRow2, TitleCol1, TitleCol2: Integer;
    DefaultColWidth: Double;        { points }
    DefaultRowHeight: Double;
    function AutoOn: Boolean;
    function AutoCrit(col: Integer): Integer;        { the index in AutoCols, or -1 }
    procedure SetAutoCrit(col: Integer; const value: string; on: Boolean);
    constructor Create(table: TStyleTable);
    destructor Destroy; override;
    { the table that holds cell (r, c), or -1 }
    function TableAt(r, c: Integer): Integer;
    procedure Clear;
    function StyleIndex(r, c: Integer): Word;
    { a column's or row's own style (0 none); a row's comes before a column's }
    function LineStyle(isRow: Boolean; i: Integer): Word;
    procedure SetLineStyle(isRow: Boolean; i: Integer; idx: Word);
    function StyledLines(isRow: Boolean): TIntArray;
    function DefaultStyleIndex(r, c: Integer): Word;
    function HasOwnStyle(r, c: Integer): Boolean;
    procedure ResetStyle(r, c: Integer);                 { back to what its row or column gives }
    procedure SetStyleIndex(r, c: Integer; idx: Word);
    function StyleOf(r, c: Integer): TCellStyle;
    procedure SetStyle(r, c: Integer; const s: TCellStyle);
    { the keys (row shl 16 or column) of the cells that have a style other than the default }
    function StyledKeys: TInt64Array;
    function StyleCount: Integer;
    function ColWidth(c: Integer): Double;               { points; the default when not set }
    function ColWidthIsSet(c: Integer): Boolean;
    procedure SetColWidth(c: Integer; w: Double);        { 0 resets }
    function RowHidden(r: Integer): Boolean;
    procedure SetRowHidden(r: Integer; hide: Boolean);
    { how deep a row or column is grouped, 0 not at all }
    function GroupLevel(isRow: Boolean; i: Integer): Integer;
    procedure SetGroupLevel(isRow: Boolean; i, level: Integer);
    function Grouped(isRow: Boolean): TIntArray;          { the lines with a level, ascending }
    procedure ClearLevels;
    { a grouped line that line "at" is, or sums; 0 when there is none }
    function GroupAt(isRow: Boolean; at: Integer): Integer;
    { the first and last line of the group of a grouped line (those around it at its depth or deeper) }
    procedure GroupSpan(isRow: Boolean; at: Integer; out first, last: Integer);
    procedure SetFolded(isRow: Boolean; at: Integer; fold: Boolean);
    function IsProtected: Boolean;
    procedure SetBreak(isRow: Boolean; at: Integer; on_: Boolean);
    function HasBreak(isRow: Boolean; at: Integer): Boolean;
    function ColHidden(c: Integer): Boolean;
    procedure SetColHidden(c: Integer; hide: Boolean);
    function HiddenRows: TIntArray;                      { ascending }
    function LastHiddenCol: Integer;
    function RowHeight(r: Integer): Double;
    function RowHeightIsSet(r: Integer): Boolean;
    procedure SetRowHeight(r: Integer; h: Double);
    function ColsSet: TIntArray;
    function RowsSet: TIntArray;
    function CondCount: Integer;
    function Cond(i: Integer): TCondRule;
    procedure AddCond(const rule: TCondRule);
    procedure SetCond(i: Integer; const rule: TCondRule);
    procedure DeleteCond(i: Integer);
    procedure ClearConds;
    function ValCount: Integer;
    function Val(i: Integer): TValRule;
    procedure AddVal(const rule: TValRule);
    procedure SetVal(i: Integer; const rule: TValRule);
    procedure DeleteVal(i: Integer);
    function ValAt(r, c: Integer): Integer;          { the first rule that covers the cell, or -1 }
    function NoteCount: Integer;
    function NoteItem(i: Integer): TNote;
    function NoteAt(r, c: Integer): string;          { '' when there is none }
    procedure SetNote(r, c: Integer; const text: string);   { '' removes it }
    function PivotAt(r, c: Integer): Integer;   { the pivot table whose block holds the cell, or -1 }
    { database queries of this sheet; their first cells and same-sheet parameter cells move with rows and columns }
    function QueryCount: Integer;
    function Query(i: Integer): TQueryDef;
    function QueryList: TQueryDefArray;                     { a copy, for Undo }
    procedure SetQueryList(const list: TQueryDefArray);
    procedure AddQuery(const q: TQueryDef);
    procedure SetQuery(i: Integer; const q: TQueryDef);
    procedure DeleteQuery(i: Integer);
    function QueryAt(r, c: Integer): Integer;               { the query whose block holds the cell, or -1 }
    function RunCount: Integer;                             { blocks filled by helper programs }
    function HelperRun(i: Integer): THelperRun;
    function RunList: THelperRunArray;                      { a copy, for Undo }
    procedure SetRunList(const list: THelperRunArray);
    procedure AddRun(const run: THelperRun);                { those whose blocks it covers go }
    procedure SetRun(i: Integer; const run: THelperRun);
    function RunAt(r, c: Integer): Integer;
    { charts of this sheet, in drawing order (the last on top); their corner cells move with rows and columns.  Every chart
      given out or taken in is a copy of its own }
    function ButtonList: TFormButtonArray;
    procedure SetButtonList(const list: TFormButtonArray);
    function SlicerList: TSlicerArray;
    procedure SetSlicerList(const list: TSlicerArray);
    procedure AddButton(const b: TFormButton);
    function RichList: TRichTextArray;
    procedure SetRichList(const list: TRichTextArray);
    procedure AddRich(r, c: Integer; const plain, xml: string);
    { the parts of a cell's text, when it still is the text they were made for }
    function RichAt(r, c: Integer; const plain: string; out parts: TRichPartArray): Boolean;
    function SparkList: TSparklineArray;
    procedure SetSparkList(const list: TSparklineArray);
    function SparkCount: Integer;
    function Spark(i: Integer): TSparkline;
    { the sparkline of a cell, or -1 }
    function SparkAt(r, c: Integer): Integer;
    { takes the place of one already in the cell }
    procedure AddSpark(const d: TSparkline);
    { those of the block go; how many went }
    function RemoveSparks(r1, c1, r2, c2: Integer): Integer;
    function DataList: TDataTableArray;
    procedure SetDataList(const list: TDataTableArray);
    { takes the place of any table whose answers it overlaps }
    procedure AddData(const d: TDataTable);
    function ScenarioList: TScenarioArray;
    procedure SetScenarioList(const list: TScenarioArray);
    { <protectedRanges> and <ignoredErrors> of an Excel file, as they came: they are only carried.  Inserting or
      deleting rows or columns drops them, their cells no longer being known. }
    property RangesXml: string read FRangesXml write FRangesXml;
    property IgnoredXml: string read FIgnoredXml write FIgnoredXml;
    function ChartCount: Integer;
    function Chart(i: Integer): TChartDef;
    function ChartList: TChartDefArray;
    procedure SetChartList(const list: TChartDefArray);
    procedure AddChart(const d: TChartDef);
    procedure SetChart(i: Integer; const d: TChartDef);
    procedure DeleteChart(i: Integer);
    function NewChartName: string;
    { rows or columns have gone into or out of the sheet SheetId: the data of the charts of this sheet follows }
    procedure ShiftChartData(sheetId: Integer; isRow: Boolean; at, count: Integer; del: Boolean);
    { True when a chart of this sheet takes data from that sheet }
    function ChartsUse(sheetId: Integer): Boolean;
    function MergeCount: Integer;
    function Merge(i: Integer): TMerge;
    function AddMerge(r1, c1, r2, c2: Integer): Boolean;   { False when it overlaps another or is a single cell }
    procedure RemoveMergeAt(r, c: Integer);
    { the merged area a cell belongs to }
    function MergeAt(r, c: Integer; out m: TMerge): Boolean;
    { rows or columns come in (the new ones are blank) or go out; styles, sizes and merges move with the cells }
    procedure InsertLines(isRow: Boolean; at, count: Integer);
    procedure DeleteLines(isRow: Boolean; first, last: Integer);
    { the styles of a block go to another place (the target block is cleared first); with move the source is cleared }
    procedure CopyStyles(r1, c1, r2, c2, toR, toC: Integer; move: Boolean);
    procedure ClearStyles(r1, c1, r2, c2: Integer);
    { everything another sheet's layout holds, taken over; its styles are looked up in this one's table }
    procedure AssignFrom(src: TSheetLayout);
  end;

function DefaultCellStyle: TCellStyle;
function ChartRef(sheetId, r1, c1, r2, c2: Integer): TChartRef;
function NoChartRef: TChartRef;
function CopyChart(const d: TChartDef): TChartDef;
function SameStyle(const a, b: TCellStyle): Boolean;
function ColorToText(c: Integer): string;           { #rrggbb or '' }
function TextToColor(const s: string): Integer;     { -1 when it is no colour }

implementation

uses Math, uLimits;

function DefaultCellStyle: TCellStyle;
var
  i: Integer;
begin
  Result := Default(TCellStyle);
  Result.FontColor := -1;
  Result.BackColor := -1;
  for i := 0 to 3 do Result.Borders[i].Color := -1;
end;

function ChartRef(sheetId, r1, c1, r2, c2: Integer): TChartRef;
begin
  Result.SheetId := sheetId;
  Result.R1 := r1; Result.C1 := c1; Result.R2 := r2; Result.C2 := c2;
end;

function NoChartRef: TChartRef;
begin
  Result := ChartRef(0, 0, 0, 0, 0);
end;

function CopyChart(const d: TChartDef): TChartDef;
begin
  Result := d;
  SetLength(Result.Series, Length(Result.Series));          { a copy of its own }
end;

function SameStyle(const a, b: TCellStyle): Boolean;
var
  i: Integer;
begin
  Result := (a.FontName = b.FontName) and (a.FontSize = b.FontSize) and (a.Bold = b.Bold) and (a.Italic = b.Italic) and
    (a.Underline = b.Underline) and (a.Strike = b.Strike) and (a.FontColor = b.FontColor) and (a.BackColor = b.BackColor) and
    (a.HAlign = b.HAlign) and (a.VAlign = b.VAlign) and (a.Wrap = b.Wrap) and (a.Indent = b.Indent) and (a.NumFmt = b.NumFmt) and
    (a.Unlocked = b.Unlocked) and (a.HideFormula = b.HideFormula) and (a.XlAlign = b.XlAlign) and (a.XlFont = b.XlFont) and
    (a.XlFill = b.XlFill) and (a.XlDiag = b.XlDiag);
  if not Result then exit;
  for i := 0 to 3 do
    if (a.Borders[i].Kind <> b.Borders[i].Kind) or ((a.Borders[i].Kind <> bkNone) and (a.Borders[i].Color <> b.Borders[i].Color)) then
      exit(False);
end;

function ColorToText(c: Integer): string;
begin
  if c < 0 then exit('');
  Result := '#' + LowerCase(IntToHex(c and $FFFFFF, 6));
end;

function TextToColor(const s: string): Integer;
var
  v: Integer;
begin
  Result := -1;
  if (Length(s) = 7) and (s[1] = '#') then
  begin
    v := StrToIntDef('$' + Copy(s, 2, 6), -1);
    if v >= 0 then Result := v;
  end;
end;

{ ------------------------------------------------------------------ the table }

constructor TStyleTable.Create;
begin
  inherited Create;
  SetLength(FList, 1);
  FList[0] := DefaultCellStyle;
end;

function TStyleTable.Count: Integer;
begin
  Result := Length(FList);
end;

procedure TStyleTable.Clear;
begin
  SetLength(FList, 1);
end;

function TStyleTable.Get(i: Integer): TCellStyle;
begin
  if (i < 0) or (i >= Length(FList)) then exit(FList[0]);
  Result := FList[i];
end;

function TStyleTable.Intern(const s: TCellStyle): Word;
var
  i: Integer;
begin
  for i := 0 to High(FList) do
    if SameStyle(FList[i], s) then exit(i);
  if Length(FList) >= 65535 then exit(0);
  SetLength(FList, Length(FList) + 1);
  FList[High(FList)] := s;
  Result := High(FList);
end;

{ ------------------------------------------------------------------ the layout }

constructor TSheetLayout.Create(table: TStyleTable);
begin
  inherited Create;
  FCells := TStyleMap.Create;
  FCols := TSizeMap.Create;
  FColStyle := TSizeMap.Create;
  FRowStyle := TSizeMap.Create;
  FRows := TSizeMap.Create;
  FHidRows := TSizeMap.Create;
  FOutRows := TSizeMap.Create;
  FOutCols := TSizeMap.Create;
  TabColor := -1;
  FHidCols := TSizeMap.Create;
  if table = nil then
  begin
    Styles := TStyleTable.Create;
    FOwnTable := True;
  end
  else
    Styles := table;
  DefaultColWidth := 48;           { points: 2.26 cm, as in Calc }
  DefaultRowHeight := 12.8;        { 0.45 cm }
end;

destructor TSheetLayout.Destroy;
begin
  FCells.Free;
  FCols.Free;
  FColStyle.Free;
  FRowStyle.Free;
  FRows.Free;
  FHidRows.Free;
  FOutRows.Free;
  FOutCols.Free;
  FHidCols.Free;
  if FOwnTable then Styles.Free;
  inherited Destroy;
end;

procedure TSheetLayout.AssignFrom(src: TSheetLayout);
var
  pair: TStyleMap.TDictionaryPair;
  i: Integer;

  procedure Sizes(from, into: TSizeMap);
  var
    s: TSizeMap.TDictionaryPair;
  begin
    into.Clear;
    for s in from do into.Add(s.Key, s.Value);
  end;

  procedure Looks(from, into: TSizeMap);
  var
    s: TSizeMap.TDictionaryPair;
  begin
    into.Clear;
    for s in from do into.Add(s.Key, Styles.Intern(src.Styles.Get(Word(Round(s.Value)))));
  end;

begin
  Clear;
  for pair in src.FCells do FCells.AddOrSetValue(pair.Key, Styles.Intern(src.Styles.Get(pair.Value)));
  Looks(src.FColStyle, FColStyle);
  Looks(src.FRowStyle, FRowStyle);
  Sizes(src.FCols, FCols);
  Sizes(src.FRows, FRows);
  Sizes(src.FHidRows, FHidRows);
  Sizes(src.FHidCols, FHidCols);
  Sizes(src.FOutRows, FOutRows);
  Sizes(src.FOutCols, FOutCols);
  TabColor := src.TabColor;
  TabColorXml := src.TabColorXml;
  Protection := src.Protection;
  SummaryAbove := src.SummaryAbove;
  SummaryLeft := src.SummaryLeft;
  HideGrid := src.HideGrid;
  HideZeros := src.HideZeros;
  HideHeadings := src.HideHeadings;
  Zoom := src.Zoom;
  ActiveTab := src.ActiveTab;
  RowBreaks := Copy(src.RowBreaks);
  ColBreaks := Copy(src.ColBreaks);
  FMerges := Copy(src.FMerges);
  FConds := Copy(src.FConds);
  FVals := Copy(src.FVals);
  FNotes := Copy(src.FNotes);
  FQueries := Copy(src.FQueries);
  FRuns := Copy(src.FRuns);
  SetLength(FCharts, Length(src.FCharts));
  for i := 0 to High(FCharts) do FCharts[i] := CopyChart(src.FCharts[i]);
  FSparks := Copy(src.FSparks);
  FData := Copy(src.FData);
  FScenarios := Copy(src.FScenarios);
  FRangesXml := src.FRangesXml;
  FIgnoredXml := src.FIgnoredXml;
  FRich := Copy(src.FRich);
  FButtons := Copy(src.FButtons);
  FSlicers := Copy(src.FSlicers);
  Kept := Copy(src.Kept);
  KeptPivots := Copy(src.KeptPivots);
  Pivots := Copy(src.Pivots);
  FreezeRows := src.FreezeRows;
  FreezeCols := src.FreezeCols;
  SplitRows := src.SplitRows;
  SplitCols := src.SplitCols;
  AutoR1 := src.AutoR1; AutoC1 := src.AutoC1; AutoR2 := src.AutoR2; AutoC2 := src.AutoC2;
  AutoCols := Copy(src.AutoCols);
  AutoVals := Copy(src.AutoVals);
  Page := src.Page;
  Tables := Copy(src.Tables);
  for i := 0 to High(Tables) do Tables[i].Columns := Copy(src.Tables[i].Columns);
  Inc(TablesVersion);
  PrintAreas := Copy(src.PrintAreas);
  TitleRow1 := src.TitleRow1; TitleRow2 := src.TitleRow2; TitleCol1 := src.TitleCol1; TitleCol2 := src.TitleCol2;
  DefaultColWidth := src.DefaultColWidth;
  DefaultRowHeight := src.DefaultRowHeight;
end;

procedure TSheetLayout.Clear;
begin
  FCells.Clear;
  FCols.Clear;
  FRows.Clear;
  FColStyle.Clear;
  FRowStyle.Clear;
  FHidRows.Clear;
  FHidCols.Clear;
  ClearLevels;
  TabColor := -1;
  TabColorXml := '';
  Protection := '';
  SummaryAbove := False;
  SummaryLeft := False;
  HideGrid := False;
  HideZeros := False;
  HideHeadings := False;
  Zoom := 0;
  ActiveTab := False;
  RowBreaks := nil;
  ColBreaks := nil;
  DefaultColWidth := 48;
  DefaultRowHeight := 12.8;
  AutoR1 := 0;
  SetLength(AutoCols, 0);
  SetLength(AutoVals, 0);
  SetLength(FMerges, 0);
  SetLength(FConds, 0);
  SetLength(FVals, 0);
  SetLength(FNotes, 0);
  SetLength(FQueries, 0);
  SetLength(FRuns, 0);
  SetLength(FCharts, 0);
  FSparks := nil;
  FData := nil;
  FScenarios := nil;
  FRangesXml := '';
  FIgnoredXml := '';
  FRich := nil;
  FButtons := nil;
  FSlicers := nil;
  Kept := nil;
  KeptPivots := nil;
  CodeName := '';
  Visibility := svShown;
  Page := Default(TPageSetup);
  Tables := nil;
  Inc(TablesVersion);
  PrintAreas := nil;
  TitleRow1 := 0; TitleRow2 := 0; TitleCol1 := 0; TitleCol2 := 0;
  Pivots := nil;
  FreezeRows := 0;
  FreezeCols := 0;
  SplitRows := 0;
  SplitCols := 0;
end;

function TSheetLayout.LineStyle(isRow: Boolean; i: Integer): Word;
var
  v: Double;
  found: Boolean;
begin
  if isRow then found := FRowStyle.TryGetValue(i, v) else found := FColStyle.TryGetValue(i, v);
  if found then Result := Round(v) else Result := 0;
end;

procedure TSheetLayout.SetLineStyle(isRow: Boolean; i: Integer; idx: Word);
var
  map: TSizeMap;
begin
  if isRow then map := FRowStyle else map := FColStyle;
  if idx = 0 then map.Remove(i) else map.AddOrSetValue(i, idx);
end;

function TSheetLayout.StyledLines(isRow: Boolean): TIntArray;
var
  map: TSizeMap;
  k, n: Integer;
begin
  if isRow then map := FRowStyle else map := FColStyle;
  SetLength(Result, map.Count);
  n := 0;
  for k in map.Keys do begin Result[n] := k; Inc(n); end;
end;

function TSheetLayout.DefaultStyleIndex(r, c: Integer): Word;
begin
  Result := LineStyle(True, r);
  if Result = 0 then Result := LineStyle(False, c);
end;

function TSheetLayout.HasOwnStyle(r, c: Integer): Boolean;
begin
  Result := FCells.ContainsKey((Int64(r) shl 16) or c);
end;

procedure TSheetLayout.ResetStyle(r, c: Integer);
begin
  FCells.Remove((Int64(r) shl 16) or c);
end;

function TSheetLayout.StyleIndex(r, c: Integer): Word;
begin
  if not FCells.TryGetValue((Int64(r) shl 16) or c, Result) then Result := DefaultStyleIndex(r, c);
end;

procedure TSheetLayout.SetStyleIndex(r, c: Integer; idx: Word);
begin
  { kept only where it differs from what the row or column gives, so a plain cell in a styled column holds a 0 }
  if idx = DefaultStyleIndex(r, c) then FCells.Remove((Int64(r) shl 16) or c)
  else FCells.AddOrSetValue((Int64(r) shl 16) or c, idx);
end;

function TSheetLayout.StyleOf(r, c: Integer): TCellStyle;
begin
  Result := Styles.Get(StyleIndex(r, c));
end;

procedure TSheetLayout.SetStyle(r, c: Integer; const s: TCellStyle);
begin
  SetStyleIndex(r, c, Styles.Intern(s));
end;

function TSheetLayout.StyleCount: Integer;
begin
  Result := FCells.Count + FColStyle.Count + FRowStyle.Count;
end;

function TSheetLayout.StyledKeys: TInt64Array;
var
  k: Int64;
  n: Integer;
begin
  SetLength(Result, FCells.Count);
  n := 0;
  for k in FCells.Keys do
  begin
    Result[n] := k;
    Inc(n);
  end;
end;

function TSheetLayout.ColWidth(c: Integer): Double;
begin
  if not FCols.TryGetValue(c, Result) then Result := DefaultColWidth;
end;

function TSheetLayout.ColWidthIsSet(c: Integer): Boolean;
begin
  Result := FCols.ContainsKey(c);
end;

procedure TSheetLayout.SetColWidth(c: Integer; w: Double);
begin
  if w <= 0 then FCols.Remove(c) else FCols.AddOrSetValue(c, w);
end;

function TSheetLayout.RowHidden(r: Integer): Boolean;
begin
  Result := FHidRows.ContainsKey(r);
end;

procedure TSheetLayout.SetRowHidden(r: Integer; hide: Boolean);
begin
  if hide then FHidRows.AddOrSetValue(r, 1) else FHidRows.Remove(r);
end;

function TSheetLayout.ColHidden(c: Integer): Boolean;
begin
  Result := FHidCols.ContainsKey(c);
end;

procedure TSheetLayout.SetColHidden(c: Integer; hide: Boolean);
begin
  if hide then FHidCols.AddOrSetValue(c, 1) else FHidCols.Remove(c);
end;

function TSheetLayout.LastHiddenCol: Integer;
var
  k: Integer;
begin
  Result := 0;
  for k in FHidCols.Keys do if k > Result then Result := k;
end;

function TSheetLayout.HiddenRows: TIntArray;
var
  k, i, j, t: Integer;
begin
  SetLength(Result, FHidRows.Count);
  i := 0;
  for k in FHidRows.Keys do begin Result[i] := k; Inc(i); end;
  for i := 1 to High(Result) do
  begin
    t := Result[i];
    j := i - 1;
    while (j >= 0) and (Result[j] > t) do begin Result[j + 1] := Result[j]; Dec(j); end;
    Result[j + 1] := t;
  end;
end;

function TSheetLayout.RowHeight(r: Integer): Double;
begin
  if not FRows.TryGetValue(r, Result) then Result := DefaultRowHeight;
end;

function TSheetLayout.RowHeightIsSet(r: Integer): Boolean;
begin
  Result := FRows.ContainsKey(r);
end;

procedure TSheetLayout.SetRowHeight(r: Integer; h: Double);
begin
  if h <= 0 then FRows.Remove(r) else FRows.AddOrSetValue(r, h);
end;

function Sorted(const a: TIntArray): TIntArray;
var
  i, j, x: Integer;
begin
  Result := a;
  for i := 1 to High(Result) do
  begin
    x := Result[i];
    j := i - 1;
    while (j >= 0) and (Result[j] > x) do begin Result[j + 1] := Result[j]; Dec(j); end;
    Result[j + 1] := x;
  end;
end;

function TSheetLayout.ColsSet: TIntArray;
var
  k, n: Integer;
begin
  SetLength(Result, FCols.Count);
  n := 0;
  for k in FCols.Keys do begin Result[n] := k; Inc(n); end;
  Result := Sorted(Result);
end;

function TSheetLayout.RowsSet: TIntArray;
var
  k, n: Integer;
begin
  SetLength(Result, FRows.Count);
  n := 0;
  for k in FRows.Keys do begin Result[n] := k; Inc(n); end;
  Result := Sorted(Result);
end;

function TSheetLayout.CondCount: Integer;
begin
  Result := Length(FConds);
end;

function TSheetLayout.Cond(i: Integer): TCondRule;
begin
  Result := FConds[i];
end;

procedure TSheetLayout.AddCond(const rule: TCondRule);
begin
  SetLength(FConds, Length(FConds) + 1);
  FConds[High(FConds)] := rule;
end;

procedure TSheetLayout.SetCond(i: Integer; const rule: TCondRule);
begin
  FConds[i] := rule;
end;

procedure TSheetLayout.DeleteCond(i: Integer);
var
  k: Integer;
begin
  for k := i to High(FConds) - 1 do FConds[k] := FConds[k + 1];
  SetLength(FConds, Length(FConds) - 1);
end;

procedure TSheetLayout.ClearConds;
begin
  SetLength(FConds, 0);
end;

procedure TSheetLayout.RemapConds(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  old: array of TCondRule;
  i, a, b: Integer;
  m: TCondRule;
begin
  old := FConds;
  FConds := nil;
  for i := 0 to High(old) do
  begin
    m := old[i];
    if isRow then begin a := m.R1; b := m.R2; end else begin a := m.C1; b := m.C2; end;
    if not del then
    begin
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      if (a >= at) and (a <= last) then a := at else if a > last then Dec(a, last - at + 1);
      if (b >= at) and (b <= last) then b := at - 1 else if b > last then Dec(b, last - at + 1);
      if b < a then continue;
    end;
    if isRow then begin m.R1 := a; m.R2 := b; end else begin m.C1 := a; m.C2 := b; end;
    SetLength(FConds, Length(FConds) + 1);
    FConds[High(FConds)] := m;
  end;
end;

procedure TSheetLayout.RemapValsNotes(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  oldV: array of TValRule;
  oldN: array of TNote;
  i, a, b: Integer;
  m: TValRule;
  nt: TNote;
begin
  oldV := FVals;
  FVals := nil;
  for i := 0 to High(oldV) do
  begin
    m := oldV[i];
    if isRow then begin a := m.R1; b := m.R2; end else begin a := m.C1; b := m.C2; end;
    if not del then
    begin
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      if (a >= at) and (a <= last) then a := at else if a > last then Dec(a, last - at + 1);
      if (b >= at) and (b <= last) then b := at - 1 else if b > last then Dec(b, last - at + 1);
      if b < a then continue;
    end;
    if isRow then begin m.R1 := a; m.R2 := b; end else begin m.C1 := a; m.C2 := b; end;
    SetLength(FVals, Length(FVals) + 1);
    FVals[High(FVals)] := m;
  end;
  oldN := FNotes;
  FNotes := nil;
  for i := 0 to High(oldN) do
  begin
    nt := oldN[i];
    if isRow then a := nt.R else a := nt.C;
    if not del then
    begin
      if a >= at then Inc(a, count);
    end
    else
    begin
      if (a >= at) and (a <= last) then continue;
      if a > last then Dec(a, last - at + 1);
    end;
    if isRow then nt.R := a else nt.C := a;
    SetLength(FNotes, Length(FNotes) + 1);
    FNotes[High(FNotes)] := nt;
  end;
end;

{ one line number after rows or columns came in or went out; 0 when its own line was deleted }
function MovedLine(x, at, count: Integer; del: Boolean; last: Integer): Integer;
begin
  Result := x;
  if not del then
  begin
    if x >= at then Result := x + count;
  end
  else if x > last then Result := x - (last - at + 1)
  else if x >= at then Result := 0;
end;

{ a same-sheet cell such as B1 or $B$1 moved the same way; anything else is left as it is }
function ShiftSource(const s: string; isRow: Boolean; at, count: Integer; del: Boolean; last: Integer): string;
var
  i, c, r: Integer;
  colAbs, rowAbs, letters: string;
  t: string;
begin
  Result := s;
  t := UpperCase(Trim(s));
  i := 1; c := 0; r := 0; colAbs := ''; rowAbs := ''; letters := '';
  if (i <= Length(t)) and (t[i] = '$') then begin colAbs := '$'; Inc(i); end;
  while (i <= Length(t)) and (t[i] in ['A'..'Z']) and (Length(letters) < 4) do
  begin
    letters := letters + t[i];
    c := c * 26 + Ord(t[i]) - 64;
    Inc(i);
  end;
  if (i <= Length(t)) and (t[i] = '$') then begin rowAbs := '$'; Inc(i); end;
  while (i <= Length(t)) and (t[i] in ['0'..'9']) and (r < 10000000) do
  begin
    r := r * 10 + Ord(t[i]) - 48;
    Inc(i);
  end;
  if (i <= Length(t)) or (c < 1) or (c > MaxCol) or (r < 1) or (r > MaxRow) then exit;
  if isRow then r := MovedLine(r, at, count, del, last) else c := MovedLine(c, at, count, del, last);
  if (r = 0) or (c = 0) then exit('#REF!');
  letters := '';
  while c > 0 do
  begin
    letters := Chr(65 + (c - 1) mod 26) + letters;
    c := (c - 1) div 26;
  end;
  Result := colAbs + letters + rowAbs + IntToStr(r);
end;

function TSheetLayout.PivotAt(r, c: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(Pivots) do
    if (r >= Pivots[i].R) and (c >= Pivots[i].C) and (r < Pivots[i].R + Max(1, Pivots[i].Rows)) and
       (c < Pivots[i].C + Max(1, Pivots[i].Cols)) then exit(i);
  Result := -1;
end;

{ a pivot table goes with its first cell; its block grows and shrinks with rows and columns inside it (the source is
  moved with the charts' data) }
procedure TSheetLayout.RemapPivots(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, n, start, size, gone: Integer;
  moved: TPivotDefArray;
  q: TPivotDef;
begin
  moved := nil;
  n := 0;
  for i := 0 to High(Pivots) do
  begin
    q := Pivots[i];
    if isRow then begin start := q.R; size := q.Rows; end else begin start := q.C; size := q.Cols; end;
    if not del then
    begin
      if (at > start) and (at < start + size) then Inc(size, count);
      if start >= at then Inc(start, count);
    end
    else
    begin
      if (start >= at) and (start <= last) then continue;
      gone := Min(last, start + size - 1) - Max(at, start) + 1;
      if gone > 0 then Dec(size, gone);
      start := MovedLine(start, at, count, del, last);
    end;
    if isRow then begin q.R := start; q.Rows := size; end else begin q.C := start; q.Cols := size; end;
    SetLength(moved, n + 1);
    moved[n] := q;
    Inc(n);
  end;
  Pivots := moved;
end;

{ a query goes with its first cell; rows or columns put inside its block make the block larger }
procedure TSheetLayout.RemapQueries(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, j, n, start, size, gone: Integer;
  q: TQueryDef;
begin
  n := 0;
  for i := 0 to High(FQueries) do
  begin
    q := FQueries[i];
    if isRow then begin start := q.R; size := q.Rows; end else begin start := q.C; size := q.Cols; end;
    if not del then
    begin
      if (at > start) and (at < start + size) then Inc(size, count);
      if start >= at then Inc(start, count);
    end
    else
    begin
      if (start >= at) and (start <= last) then continue;           { its first cell is gone }
      gone := Min(last, start + size - 1) - Max(at, start) + 1;
      if gone > 0 then Dec(size, gone);
      start := MovedLine(start, at, count, del, last);
    end;
    if isRow then begin q.R := start; q.Rows := size; end else begin q.C := start; q.Cols := size; end;
    SetLength(q.Params, Length(q.Params));                          { a copy of its own before changing it }
    for j := 0 to High(q.Params) do
      q.Params[j].Source := ShiftSource(q.Params[j].Source, isRow, at, count, del, last);
    FQueries[n] := q;
    Inc(n);
  end;
  SetLength(FQueries, n);
end;

{ the same for a helper's block and its input }
procedure TSheetLayout.RemapRuns(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, n: Integer;
  run: THelperRun;

  { False when its first line was taken out }
  function Move_(var start, size: Integer): Boolean;
  var
    gone: Integer;
  begin
    Result := True;
    if not del then
    begin
      if (at > start) and (at < start + size) then Inc(size, count);
      if start >= at then Inc(start, count);
    end
    else
    begin
      if (start >= at) and (start <= last) then exit(False);
      gone := Min(last, start + size - 1) - Max(at, start) + 1;
      if gone > 0 then Dec(size, gone);
      start := MovedLine(start, at, count, del, last);
    end;
  end;

begin
  n := 0;
  for i := 0 to High(FRuns) do
  begin
    run := FRuns[i];
    if isRow then
    begin
      if not Move_(run.R, run.Rows) then continue;
      if (run.Sent = '') and not Move_(run.InR, run.InRows) then continue;
    end
    else
    begin
      if not Move_(run.C, run.Cols) then continue;
      if (run.Sent = '') and not Move_(run.InC, run.InCols) then continue;
    end;
    FRuns[n] := run;
    Inc(n);
  end;
  SetLength(FRuns, n);
end;

function TSheetLayout.RunCount: Integer;
begin
  Result := Length(FRuns);
end;

function TSheetLayout.HelperRun(i: Integer): THelperRun;
begin
  Result := FRuns[i];
end;

function TSheetLayout.RunList: THelperRunArray;
begin
  Result := Copy(FRuns);
end;

procedure TSheetLayout.SetRunList(const list: THelperRunArray);
begin
  FRuns := Copy(list);
end;

procedure TSheetLayout.AddRun(const run: THelperRun);
var
  i, n: Integer;
begin
  n := 0;
  for i := 0 to High(FRuns) do
    if (FRuns[i].R >= run.R + run.Rows) or (FRuns[i].R + FRuns[i].Rows <= run.R) or
       (FRuns[i].C >= run.C + run.Cols) or (FRuns[i].C + FRuns[i].Cols <= run.C) then
    begin
      FRuns[n] := FRuns[i];
      Inc(n);
    end;
  SetLength(FRuns, n + 1);
  FRuns[n] := run;
end;

procedure TSheetLayout.SetRun(i: Integer; const run: THelperRun);
begin
  FRuns[i] := run;
end;

function TSheetLayout.RunAt(r, c: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(FRuns) do
    if (r >= FRuns[i].R) and (c >= FRuns[i].C) and (r < FRuns[i].R + FRuns[i].Rows) and (c < FRuns[i].C + FRuns[i].Cols) then exit(i);
  Result := -1;
end;

procedure TSheetLayout.RemapAnchors(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, v, a, b, n: Integer;
  moved: TKeptItems;
  k: TKeptItem;
  p: TKeptPivot;
  stay: TKeptPivots;

  { where a row or column goes; one that was deleted goes to the place of what went }
  function Place(x: Integer): Integer;
  begin
    Result := x;
    if not del then begin if x >= at then Result := x + count; end
    else if x > last then Result := x - count
    else if x >= at then Result := at;
  end;

begin
  { a new array: what Undo holds is not to change }
  moved := nil;
  n := 0;
  for i := 0 to High(Kept) do
  begin
    k := Kept[i];
    if isRow then begin a := k.R1; b := k.R2; end else begin a := k.C1; b := k.C2; end;
    { a link whose cells are all deleted goes; a picture stays }
    if k.IsLink and del and (a >= at) and (b <= last) then Continue;
    if k.IsLink and del and (b >= at) and (b <= last) then b := at - 1 else b := Place(b);
    a := Place(a);
    if isRow then begin k.R1 := a; k.R2 := b; end else begin k.C1 := a; k.C2 := b; end;
    SetLength(moved, n + 1);
    moved[n] := k;
    Inc(n);
  end;
  Kept := moved;
  { a pivot table moves as one; one that loses a row or column of its own is no longer one, and its cells stay }
  stay := nil;
  for i := 0 to High(KeptPivots) do
  begin
    p := KeptPivots[i];
    if isRow then begin a := p.R1; b := p.R2; end else begin a := p.C1; b := p.C2; end;
    if del and (a <= last) and (b >= at) then Continue;
    if not del and (at > a) and (at <= b) then Continue;
    if isRow then begin p.R1 := Place(a); p.R2 := Place(b); end else begin p.C1 := Place(a); p.C2 := Place(b); end;
    SetLength(stay, Length(stay) + 1);
    stay[High(stay)] := p;
  end;
  KeptPivots := stay;
  for i := 0 to High(FCharts) do
  begin
    if isRow then v := FCharts[i].Row else v := FCharts[i].Col;
    if not del then
    begin
      if v >= at then Inc(v, count);
    end
    else if v > last then Dec(v, count)
    else if v >= at then v := at;                          { the chart stays, at the place of what went }
    if isRow then FCharts[i].Row := v else FCharts[i].Col := v;
  end;
end;

function TSheetLayout.SlicerList: TSlicerArray;
begin
  Result := Copy(FSlicers);
end;

procedure TSheetLayout.SetSlicerList(const list: TSlicerArray);
begin
  FSlicers := Copy(list);
end;

function TSheetLayout.ButtonList: TFormButtonArray;
begin
  Result := Copy(FButtons);
end;

procedure TSheetLayout.SetButtonList(const list: TFormButtonArray);
begin
  FButtons := Copy(list);
end;

procedure TSheetLayout.AddButton(const b: TFormButton);
begin
  SetLength(FButtons, Length(FButtons) + 1);
  FButtons[High(FButtons)] := b;
end;

{ a button moves with the cells under it and stays when they go }
procedure TSheetLayout.RemapButtons(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);

  procedure Move_(var v: Integer);
  begin
    if not del then
    begin
      if v >= at then Inc(v, count);
    end
    else if v > last then Dec(v, count)
    else if v >= at then v := at;
  end;

var
  i: Integer;
begin
  FSlicers := Copy(FSlicers);
  for i := 0 to High(FSlicers) do
    if isRow then
    begin
      Move_(FSlicers[i].R1);
      Move_(FSlicers[i].R2);
    end
    else
    begin
      Move_(FSlicers[i].C1);
      Move_(FSlicers[i].C2);
    end;
  if FButtons = nil then exit;
  FButtons := Copy(FButtons);
  for i := 0 to High(FButtons) do
    if isRow then
    begin
      Move_(FButtons[i].R1);
      Move_(FButtons[i].R2);
    end
    else
    begin
      Move_(FButtons[i].C1);
      Move_(FButtons[i].C2);
    end;
end;

function TSheetLayout.RichList: TRichTextArray;
begin
  Result := Copy(FRich);
end;

procedure TSheetLayout.SetRichList(const list: TRichTextArray);
begin
  FRich := Copy(list);
end;

procedure TSheetLayout.AddRich(r, c: Integer; const plain, xml: string);
var
  i: Integer;
begin
  i := Length(FRich);
  { (grown in steps: a file may hold thousands) }
  SetLength(FRich, i + 1);
  FRich[i].Row := r;
  FRich[i].Col := c;
  FRich[i].Plain := plain;
  FRich[i].Xml := xml;
end;

{ (the markup is what uXlsx writes: '<r><rPr>...</rPr><t xml:space="preserve">words</t></r>' again and again) }
function RichParts(const xml: string): TRichPartArray;
var
  p, q, a: Integer;
  run, pr: string;
  part: TRichPart;

  function Flag(const tag: string): Boolean;
  var
    k, e: Integer;
    one: string;
  begin
    k := Pos('<' + tag + '/>', pr);
    if k > 0 then exit(True);
    k := Pos('<' + tag + ' ', pr);
    if k = 0 then exit(False);
    e := Pos('/>', Copy(pr, k, MaxInt));
    one := Copy(pr, k, e);
    Result := (Pos('val="0"', one) = 0) and (Pos('val="false"', one) = 0) and (Pos('val="none"', one) = 0);
  end;

begin
  Result := nil;
  p := Pos('<r>', xml);
  while p > 0 do
  begin
    q := Pos('</r>', Copy(xml, p, MaxInt));
    if q = 0 then break;
    run := Copy(xml, p, q - 1);
    part := Default(TRichPart);
    part.Color := -1;
    pr := '';
    a := Pos('<rPr>', run);
    if a > 0 then
    begin
      pr := Copy(run, a, Pos('</rPr>', run) - a);
      part.Own := True;
      part.Bold := Flag('b');
      part.Italic := Flag('i');
      part.Underline := Flag('u');
      part.Strike := Flag('strike');
      a := Pos('<color rgb="', pr);
      if a > 0 then part.Color := StrToIntDef('$' + Copy(pr, a + 14, 6), -1);
    end;
    a := Pos('<t xml:space="preserve">', run);
    if a > 0 then
    begin
      part.Text := Copy(run, a + 24, Pos('</t>', run) - a - 24);
      part.Text := StringReplace(part.Text, '&lt;', '<', [rfReplaceAll]);
      part.Text := StringReplace(part.Text, '&gt;', '>', [rfReplaceAll]);
      part.Text := StringReplace(part.Text, '&quot;', '"', [rfReplaceAll]);
      part.Text := StringReplace(part.Text, '&apos;', '''', [rfReplaceAll]);
      part.Text := StringReplace(part.Text, '&amp;', '&', [rfReplaceAll]);
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := part;
    end;
    p := p + q + 3;
    a := Pos('<r>', Copy(xml, p, MaxInt));
    if a = 0 then break;
    p := p + a - 1;
  end;
end;

function TSheetLayout.RichAt(r, c: Integer; const plain: string; out parts: TRichPartArray): Boolean;
var
  i: Integer;
begin
  Result := False;
  parts := nil;
  for i := 0 to High(FRich) do
    if (FRich[i].Row = r) and (FRich[i].Col = c) and (FRich[i].Plain = plain) then
    begin
      parts := RichParts(FRich[i].Xml);
      exit(parts <> nil);
    end;
end;

procedure TSheetLayout.RemapRich(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, n, v: Integer;
  moved: TRichTextArray;
begin
  moved := Copy(FRich);
  n := 0;
  for i := 0 to High(moved) do
  begin
    if isRow then v := moved[i].Row else v := moved[i].Col;
    if not del then
    begin
      if v >= at then Inc(v, count);
    end
    else
    begin
      if (v >= at) and (v <= last) then continue;
      if v > last then Dec(v, count);
    end;
    if isRow then moved[i].Row := v else moved[i].Col := v;
    moved[n] := moved[i];
    Inc(n);
  end;
  SetLength(moved, n);
  FRich := moved;
end;

function TSheetLayout.SparkList: TSparklineArray;
begin
  Result := Copy(FSparks);
end;

procedure TSheetLayout.SetSparkList(const list: TSparklineArray);
begin
  FSparks := Copy(list);
end;

function TSheetLayout.SparkCount: Integer;
begin
  Result := Length(FSparks);
end;

function TSheetLayout.Spark(i: Integer): TSparkline;
begin
  Result := FSparks[i];
end;

function TSheetLayout.SparkAt(r, c: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(FSparks) do
    if (FSparks[i].Row = r) and (FSparks[i].Col = c) then exit(i);
  Result := -1;
end;

procedure TSheetLayout.AddSpark(const d: TSparkline);
var
  i: Integer;
begin
  i := SparkAt(d.Row, d.Col);
  if i < 0 then
  begin
    i := Length(FSparks);
    SetLength(FSparks, i + 1);
  end;
  FSparks[i] := d;
end;

function TSheetLayout.RemoveSparks(r1, c1, r2, c2: Integer): Integer;
var
  i, n: Integer;
begin
  n := 0;
  for i := 0 to High(FSparks) do
    if (FSparks[i].Row < r1) or (FSparks[i].Row > r2) or (FSparks[i].Col < c1) or (FSparks[i].Col > c2) then
    begin
      FSparks[n] := FSparks[i];
      Inc(n);
    end;
  Result := Length(FSparks) - n;
  SetLength(FSparks, n);
end;

{ a sparkline moves with its cell, and goes with it }
procedure TSheetLayout.RemapSparks(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, n, v: Integer;
  moved: TSparklineArray;
begin
  moved := Copy(FSparks);
  n := 0;
  for i := 0 to High(moved) do
  begin
    if isRow then v := moved[i].Row else v := moved[i].Col;
    if not del then
    begin
      if v >= at then Inc(v, count);
    end
    else
    begin
      if (v >= at) and (v <= last) then continue;
      if v > last then Dec(v, count);
    end;
    if isRow then moved[i].Row := v else moved[i].Col := v;
    moved[n] := moved[i];
    Inc(n);
  end;
  SetLength(moved, n);
  FSparks := moved;
end;

function TSheetLayout.DataList: TDataTableArray;
begin
  Result := Copy(FData);
end;

procedure TSheetLayout.SetDataList(const list: TDataTableArray);
begin
  FData := Copy(list);
end;

procedure TSheetLayout.AddData(const d: TDataTable);
var
  i, n: Integer;
begin
  n := 0;
  for i := 0 to High(FData) do
    if (FData[i].R2 < d.R1) or (FData[i].R1 > d.R2) or (FData[i].C2 < d.C1) or (FData[i].C1 > d.C2) then
    begin
      FData[n] := FData[i];
      Inc(n);
    end;
  SetLength(FData, n + 1);
  FData[n] := d;
end;

procedure TSheetLayout.RemapData(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, n: Integer;
  d: TDataTable;
  keep: Boolean;
  moved: TDataTableArray;

  { a single row or column; False: it was deleted }
  function One(var v: Integer): Boolean;
  begin
    Result := True;
    if not del then
    begin
      if v >= at then Inc(v, count);
    end
    else if (v >= at) and (v <= last) then Result := False
    else if v > last then Dec(v, count);
  end;

  { the two ends of the block; False: all of it was deleted }
  function Span(var a, b: Integer): Boolean;
  begin
    if not del then
    begin
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      if a > last then Dec(a, count) else if a >= at then a := at;
      if b > last then Dec(b, count) else if b >= at then b := at - 1;
    end;
    Result := b >= a;
  end;

begin
  moved := Copy(FData);
  n := 0;
  for i := 0 to High(moved) do
  begin
    d := moved[i];
    if isRow then keep := Span(d.R1, d.R2) and One(d.In1R) and ((not d.TwoD) or One(d.In2R))
    else keep := Span(d.C1, d.C2) and One(d.In1C) and ((not d.TwoD) or One(d.In2C));
    if not keep then continue;
    moved[n] := d;
    Inc(n);
  end;
  SetLength(moved, n);
  FData := moved;
end;

function TSheetLayout.ScenarioList: TScenarioArray;
begin
  Result := Copy(FScenarios);
end;

procedure TSheetLayout.SetScenarioList(const list: TScenarioArray);
begin
  FScenarios := Copy(list);
end;

procedure TSheetLayout.RemapScenarios(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, j, n, v: Integer;
  moved: TScenarioArray;
begin
  FRangesXml := '';
  FIgnoredXml := '';
  moved := Copy(FScenarios);
  for i := 0 to High(moved) do
  begin
    moved[i].Cells := Copy(moved[i].Cells);
    n := 0;
    for j := 0 to High(moved[i].Cells) do
    begin
      if isRow then v := moved[i].Cells[j].R else v := moved[i].Cells[j].C;
      if not del then
      begin
        if v >= at then Inc(v, count);
      end
      else
      begin
        if (v >= at) and (v <= last) then continue;
        if v > last then Dec(v, count);
      end;
      moved[i].Cells[n] := moved[i].Cells[j];
      if isRow then moved[i].Cells[n].R := v else moved[i].Cells[n].C := v;
      Inc(n);
    end;
    SetLength(moved[i].Cells, n);
  end;
  FScenarios := moved;
end;

function TSheetLayout.ChartCount: Integer;
begin
  Result := Length(FCharts);
end;

function TSheetLayout.Chart(i: Integer): TChartDef;
begin
  Result := CopyChart(FCharts[i]);
end;

function TSheetLayout.ChartList: TChartDefArray;
var
  i: Integer;
begin
  SetLength(Result, Length(FCharts));
  for i := 0 to High(FCharts) do Result[i] := CopyChart(FCharts[i]);
end;

procedure TSheetLayout.SetChartList(const list: TChartDefArray);
var
  i: Integer;
begin
  SetLength(FCharts, Length(list));
  for i := 0 to High(list) do FCharts[i] := CopyChart(list[i]);
end;

procedure TSheetLayout.AddChart(const d: TChartDef);
begin
  SetLength(FCharts, Length(FCharts) + 1);
  FCharts[High(FCharts)] := CopyChart(d);
end;

procedure TSheetLayout.SetChart(i: Integer; const d: TChartDef);
begin
  FCharts[i] := CopyChart(d);
end;

procedure TSheetLayout.DeleteChart(i: Integer);
var
  k: Integer;
begin
  for k := i to High(FCharts) - 1 do FCharts[k] := FCharts[k + 1];
  SetLength(FCharts, Length(FCharts) - 1);
end;

function TSheetLayout.NewChartName: string;
var
  n, i: Integer;
  taken: Boolean;
begin
  n := 0;
  repeat
    Inc(n);
    Result := 'Chart ' + IntToStr(n);
    taken := False;
    for i := 0 to High(FCharts) do
      if SameText(FCharts[i].Name, Result) then taken := True;
  until not taken;
end;

procedure TSheetLayout.ShiftChartData(sheetId: Integer; isRow: Boolean; at, count: Integer; del: Boolean);

  procedure Shift(var ref: TChartRef);
  var
    a, b, last: Integer;
  begin
    if (ref.R1 = 0) or (ref.SheetId <> sheetId) then exit;
    if isRow then begin a := ref.R1; b := ref.R2; end else begin a := ref.C1; b := ref.C2; end;
    last := at + count - 1;
    if not del then
    begin
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      if (a >= at) and (a <= last) then a := at else if a > last then Dec(a, count);
      if (b >= at) and (b <= last) then b := at - 1 else if b > last then Dec(b, count);
      if b < a then begin ref := NoChartRef; exit; end;
    end;
    if isRow then begin ref.R1 := a; ref.R2 := b; end else begin ref.C1 := a; ref.C2 := b; end;
  end;

var
  i, j: Integer;
  ref: TChartRef;
  moved: TPivotDefArray;
begin
  if Pivots <> nil then
  begin
    moved := Copy(Pivots);
    for i := 0 to High(moved) do
    begin
      if moved[i].SourceSheet <> sheetId then Continue;
      ref := ChartRef(sheetId, moved[i].SR1, moved[i].SC1, moved[i].SR2, moved[i].SC2);
      Shift(ref);
      if ref.R1 = 0 then moved[i].SourceSheet := 0
      else begin moved[i].SR1 := ref.R1; moved[i].SC1 := ref.C1; moved[i].SR2 := ref.R2; moved[i].SC2 := ref.C2; end;
    end;
    Pivots := moved;
  end;
  for i := 0 to High(FCharts) do
  begin
    Shift(FCharts[i].Categories);
    for j := 0 to High(FCharts[i].Series) do
    begin
      Shift(FCharts[i].Series[j].NameRef);
      Shift(FCharts[i].Series[j].Values);
      Shift(FCharts[i].Series[j].XValues);
      Shift(FCharts[i].Series[j].Sizes);
    end;
  end;
  if FSparks <> nil then
  begin
    FSparks := Copy(FSparks);
    for i := 0 to High(FSparks) do Shift(FSparks[i].Data);
  end;
end;

function TSheetLayout.ChartsUse(sheetId: Integer): Boolean;
var
  i, j: Integer;
begin
  Result := False;
  for i := 0 to High(FCharts) do
  begin
    if (FCharts[i].Categories.R1 > 0) and (FCharts[i].Categories.SheetId = sheetId) then exit(True);
    for j := 0 to High(FCharts[i].Series) do
      with FCharts[i].Series[j] do
        if ((Values.R1 > 0) and (Values.SheetId = sheetId)) or ((NameRef.R1 > 0) and (NameRef.SheetId = sheetId)) or
          ((XValues.R1 > 0) and (XValues.SheetId = sheetId)) or ((Sizes.R1 > 0) and (Sizes.SheetId = sheetId)) then exit(True);
  end;
end;

function TSheetLayout.QueryCount: Integer;
begin
  Result := Length(FQueries);
end;

function TSheetLayout.Query(i: Integer): TQueryDef;
begin
  Result := FQueries[i];
  SetLength(Result.Params, Length(Result.Params));
end;

function TSheetLayout.QueryList: TQueryDefArray;
var
  i: Integer;
begin
  Result := nil;
  SetLength(Result, Length(FQueries));
  for i := 0 to High(FQueries) do Result[i] := Query(i);
end;

procedure TSheetLayout.SetQueryList(const list: TQueryDefArray);
var
  i: Integer;
begin
  SetLength(FQueries, Length(list));
  for i := 0 to High(list) do SetQuery(i, list[i]);
end;

procedure TSheetLayout.AddQuery(const q: TQueryDef);
begin
  SetLength(FQueries, Length(FQueries) + 1);
  SetQuery(High(FQueries), q);
end;

procedure TSheetLayout.SetQuery(i: Integer; const q: TQueryDef);
begin
  FQueries[i] := q;
  SetLength(FQueries[i].Params, Length(FQueries[i].Params));
end;

procedure TSheetLayout.DeleteQuery(i: Integer);
var
  k: Integer;
begin
  for k := i to High(FQueries) - 1 do FQueries[k] := FQueries[k + 1];
  SetLength(FQueries, Length(FQueries) - 1);
end;

function TSheetLayout.QueryAt(r, c: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(FQueries) do
    if (r >= FQueries[i].R) and (c >= FQueries[i].C) and (r < FQueries[i].R + Max(1, FQueries[i].Rows)) and
       (c < FQueries[i].C + Max(1, FQueries[i].Cols)) then exit(i);
  Result := -1;
end;

function TSheetLayout.ValCount: Integer;
begin
  Result := Length(FVals);
end;

function TSheetLayout.Val(i: Integer): TValRule;
begin
  Result := FVals[i];
end;

procedure TSheetLayout.AddVal(const rule: TValRule);
begin
  SetLength(FVals, Length(FVals) + 1);
  FVals[High(FVals)] := rule;
end;

procedure TSheetLayout.SetVal(i: Integer; const rule: TValRule);
begin
  FVals[i] := rule;
end;

procedure TSheetLayout.DeleteVal(i: Integer);
var
  k: Integer;
begin
  for k := i to High(FVals) - 1 do FVals[k] := FVals[k + 1];
  SetLength(FVals, Length(FVals) - 1);
end;

function TSheetLayout.ValAt(r, c: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(FVals) do
    if (r >= FVals[i].R1) and (r <= FVals[i].R2) and (c >= FVals[i].C1) and (c <= FVals[i].C2) then exit(i);
  Result := -1;
end;

function TSheetLayout.NoteCount: Integer;
begin
  Result := Length(FNotes);
end;

function TSheetLayout.NoteItem(i: Integer): TNote;
begin
  Result := FNotes[i];
end;

function TSheetLayout.NoteAt(r, c: Integer): string;
var
  i: Integer;
begin
  for i := 0 to High(FNotes) do
    if (FNotes[i].R = r) and (FNotes[i].C = c) then exit(FNotes[i].Text);
  Result := '';
end;

procedure TSheetLayout.SetNote(r, c: Integer; const text: string);
var
  i, k: Integer;
begin
  for i := 0 to High(FNotes) do
    if (FNotes[i].R = r) and (FNotes[i].C = c) then
    begin
      if text <> '' then FNotes[i].Text := text
      else
      begin
        for k := i to High(FNotes) - 1 do FNotes[k] := FNotes[k + 1];
        SetLength(FNotes, Length(FNotes) - 1);
      end;
      exit;
    end;
  if text = '' then exit;
  SetLength(FNotes, Length(FNotes) + 1);
  FNotes[High(FNotes)].R := r;
  FNotes[High(FNotes)].C := c;
  FNotes[High(FNotes)].Text := text;
end;

function TSheetLayout.MergeCount: Integer;
begin
  Result := Length(FMerges);
end;

function TSheetLayout.Merge(i: Integer): TMerge;
begin
  Result := FMerges[i];
end;

function TSheetLayout.AddMerge(r1, c1, r2, c2: Integer): Boolean;
var
  i, t: Integer;
begin
  if r1 > r2 then begin t := r1; r1 := r2; r2 := t; end;
  if c1 > c2 then begin t := c1; c1 := c2; c2 := t; end;
  if (r1 = r2) and (c1 = c2) then exit(False);
  for i := 0 to High(FMerges) do
    if not ((r2 < FMerges[i].R1) or (r1 > FMerges[i].R2) or (c2 < FMerges[i].C1) or (c1 > FMerges[i].C2)) then exit(False);
  SetLength(FMerges, Length(FMerges) + 1);
  FMerges[High(FMerges)].R1 := r1;
  FMerges[High(FMerges)].C1 := c1;
  FMerges[High(FMerges)].R2 := r2;
  FMerges[High(FMerges)].C2 := c2;
  Result := True;
end;

procedure TSheetLayout.RemoveMergeAt(r, c: Integer);
var
  i: Integer;
begin
  for i := 0 to High(FMerges) do
    if (r >= FMerges[i].R1) and (r <= FMerges[i].R2) and (c >= FMerges[i].C1) and (c <= FMerges[i].C2) then
    begin
      FMerges[i] := FMerges[High(FMerges)];
      SetLength(FMerges, High(FMerges));
      exit;
    end;
end;

function TSheetLayout.MergeAt(r, c: Integer; out m: TMerge): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(FMerges) do
    if (r >= FMerges[i].R1) and (r <= FMerges[i].R2) and (c >= FMerges[i].C1) and (c <= FMerges[i].C2) then
    begin
      m := FMerges[i];
      exit(True);
    end;
  Result := False;
end;

{ the new place of line x after lines come in at (count) or go out (at..last); 0: it is gone }
function ShiftLine(x, at, count: Integer; del: Boolean; last: Integer): Integer;
begin
  if not del then
  begin
    if x >= at then Result := x + count else Result := x;
  end
  else if x < at then Result := x
  else if x <= last then Result := 0
  else Result := x - (last - at + 1);
end;

procedure RemapSizes(sizes: TSizeMap; at, count: Integer; del: Boolean; last, limit: Integer);
var
  keys: TIntArray;
  vals: array of Double;
  i, n, k, nk: Integer;
begin
  n := sizes.Count;
  SetLength(keys, n);
  SetLength(vals, n);
  i := 0;
  for k in sizes.Keys do begin keys[i] := k; Inc(i); end;
  for i := 0 to n - 1 do vals[i] := sizes[keys[i]];
  sizes.Clear;
  for i := 0 to n - 1 do
  begin
    nk := ShiftLine(keys[i], at, count, del, last);
    if (nk >= 1) and (nk <= limit) then sizes.AddOrSetValue(nk, vals[i]);
  end;
end;

procedure TSheetLayout.RemapCells(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  keys: TInt64Array;
  vals: array of Word;
  i, r, c: Integer;
begin
  keys := StyledKeys;
  SetLength(vals, Length(keys));
  for i := 0 to High(keys) do vals[i] := FCells[keys[i]];
  FCells.Clear;
  for i := 0 to High(keys) do
  begin
    r := Integer(keys[i] shr 16);
    c := Integer(keys[i] and $FFFF);
    if isRow then r := ShiftLine(r, at, count, del, last) else c := ShiftLine(c, at, count, del, last);
    if (r >= 1) and (c >= 1) and (r <= MaxRow) and (c <= MaxCol) then FCells.AddOrSetValue((Int64(r) shl 16) or c, vals[i]);
  end;
end;

procedure TSheetLayout.RemapMerges(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  old: array of TMerge;
  i, a, b: Integer;
  m: TMerge;
begin
  old := FMerges;
  FMerges := nil;
  for i := 0 to High(old) do
  begin
    m := old[i];
    if isRow then begin a := m.R1; b := m.R2; end else begin a := m.C1; b := m.C2; end;
    if not del then
    begin
      { inserting inside a merge makes it larger }
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      { deleting: the lines of the merge that remain }
      if (a >= at) and (a <= last) then a := at else if a > last then Dec(a, last - at + 1);
      if (b >= at) and (b <= last) then b := at - 1 else if b > last then Dec(b, last - at + 1);
      if b < a then continue;
    end;
    if isRow then begin m.R1 := a; m.R2 := b; end else begin m.C1 := a; m.C2 := b; end;
    if (m.R1 = m.R2) and (m.C1 = m.C2) then continue;
    SetLength(FMerges, Length(FMerges) + 1);
    FMerges[High(FMerges)] := m;
  end;
end;

function TSheetLayout.TableAt(r, c: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(Tables) do
    with Tables[i] do
      if (r >= R1) and (r <= R2) and (c >= C1) and (c <= C2) then exit(i);
  Result := -1;
end;

{ a table grows with lines put inside it and shrinks with lines taken out; a column put in has no name yet
  (the workbook gives it one) }
procedure TSheetLayout.RemapTables(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  i, k, n, a, b, was: Integer;
  d: TTableDef;
  cols: array of TTableColumn;
  left: TTableDefs;
begin
  if Length(Tables) = 0 then exit;
  left := nil;
  for i := 0 to High(Tables) do
  begin
    d := Tables[i];
    if isRow then begin a := d.R1; b := d.R2; end else begin a := d.C1; b := d.C2; end;
    if not del then
    begin
      if not isRow and (at > a) and (at <= b) then
      begin
        was := Length(d.Columns);
        cols := nil;
        SetLength(cols, was + count);
        for k := 0 to was - 1 do
          if k < at - a then cols[k] := d.Columns[k] else cols[k + count] := d.Columns[k];
        d.Columns := cols;
        for k := 0 to High(d.Columns) do begin d.Columns[k].Calculated := ''; d.Columns[k].TotalsFormula := ''; end;
      end;
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      { without its header row it is not a table any more }
      if isRow and d.Header and (d.R1 >= at) and (d.R1 <= last) then continue;
      if isRow and d.Totals and (d.R2 >= at) and (d.R2 <= last) then d.Totals := False;
      if not isRow then
      begin
        cols := nil;
        n := 0;
        SetLength(cols, Length(d.Columns));
        for k := 0 to High(d.Columns) do
          if (a + k < at) or (a + k > last) then begin cols[n] := d.Columns[k]; Inc(n); end;
        SetLength(cols, n);
        d.Columns := cols;
      end;
      if (a >= at) and (a <= last) then a := at else if a > last then Dec(a, last - at + 1);
      if (b >= at) and (b <= last) then b := at - 1 else if b > last then Dec(b, last - at + 1);
      if b < a then continue;
    end;
    if isRow then begin d.R1 := a; d.R2 := b; end else begin d.C1 := a; d.C2 := b; end;
    SetLength(left, Length(left) + 1);
    left[High(left)] := d;
  end;
  Tables := left;
  Inc(TablesVersion);
end;

function TSheetLayout.AutoOn: Boolean;
begin
  Result := AutoR1 > 0;
end;

function TSheetLayout.AutoCrit(col: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(AutoCols) do
    if AutoCols[i] = col then exit(i);
  Result := -1;
end;

procedure TSheetLayout.SetAutoCrit(col: Integer; const value: string; on: Boolean);
var
  i, n: Integer;
begin
  i := AutoCrit(col);
  if on then
  begin
    if i < 0 then
    begin
      n := Length(AutoCols);
      SetLength(AutoCols, n + 1);
      SetLength(AutoVals, n + 1);
      i := n;
    end;
    AutoCols[i] := col;
    AutoVals[i] := value;
  end
  else if i >= 0 then
  begin
    n := High(AutoCols);
    AutoCols[i] := AutoCols[n];
    AutoVals[i] := AutoVals[n];
    SetLength(AutoCols, n);
    SetLength(AutoVals, n);
  end;
end;

{ print areas and repeated rows follow the cells, as merged cells do }
procedure TSheetLayout.RemapPrint(isRow: Boolean; at, count: Integer; del: Boolean; last: Integer);
var
  old: array of TMerge;
  i: Integer;
  m: TMerge;

  { False: nothing is left of a..b }
  function Shift(var a, b: Integer): Boolean;
  var
    max_: Integer;
  begin
    if isRow then max_ := MaxRow else max_ := MaxCol;
    { a whole column or row stays whole }
    if (a = 1) and (b >= max_) then exit(True);
    if not del then
    begin
      if a >= at then Inc(a, count);
      if b >= at then Inc(b, count);
    end
    else
    begin
      if (a >= at) and (a <= last) then a := at else if a > last then Dec(a, last - at + 1);
      if (b >= at) and (b <= last) then b := at - 1 else if b > last then Dec(b, last - at + 1);
    end;
    b := Min(b, max_);
    Result := a <= b;
  end;

begin
  old := PrintAreas;
  PrintAreas := nil;
  for i := 0 to High(old) do
  begin
    m := old[i];
    if isRow then begin if not Shift(m.R1, m.R2) then continue; end
    else if not Shift(m.C1, m.C2) then continue;
    SetLength(PrintAreas, Length(PrintAreas) + 1);
    PrintAreas[High(PrintAreas)] := m;
  end;
  if isRow and (TitleRow1 > 0) then
  begin
    if not Shift(TitleRow1, TitleRow2) then begin TitleRow1 := 0; TitleRow2 := 0; end;
  end;
  if (not isRow) and (TitleCol1 > 0) then
  begin
    if not Shift(TitleCol1, TitleCol2) then begin TitleCol1 := 0; TitleCol2 := 0; end;
  end;
end;

function TSheetLayout.GroupLevel(isRow: Boolean; i: Integer): Integer;
var
  v: Double;
  found: Boolean;
begin
  if isRow then found := FOutRows.TryGetValue(i, v) else found := FOutCols.TryGetValue(i, v);
  if found then Result := Round(v) else Result := 0;
end;

procedure TSheetLayout.SetGroupLevel(isRow: Boolean; i, level: Integer);
var
  map: TSizeMap;
begin
  if isRow then map := FOutRows else map := FOutCols;
  if level > 7 then level := 7;
  if level <= 0 then map.Remove(i) else map.AddOrSetValue(i, level);
end;

function TSheetLayout.Grouped(isRow: Boolean): TIntArray;
var
  map: TSizeMap;
  k, n, i, j, x: Integer;
begin
  if isRow then map := FOutRows else map := FOutCols;
  Result := nil;
  SetLength(Result, map.Count);
  n := 0;
  for k in map.Keys do begin Result[n] := k; Inc(n); end;
  { nearly always in order already; a shell sort does for the rest }
  x := n div 2;
  while x > 0 do
  begin
    for i := x to n - 1 do
    begin
      k := Result[i];
      j := i;
      while (j >= x) and (Result[j - x] > k) do begin Result[j] := Result[j - x]; Dec(j, x); end;
      Result[j] := k;
    end;
    x := x div 2;
  end;
end;

procedure TSheetLayout.ClearLevels;
begin
  FOutRows.Clear;
  FOutCols.Clear;
end;

function TSheetLayout.GroupAt(isRow: Boolean; at: Integer): Integer;
var
  above: Boolean;
  j: Integer;
begin
  if isRow then above := SummaryAbove else above := SummaryLeft;
  if above then j := at + 1 else j := at - 1;
  if (j >= 1) and (GroupLevel(isRow, j) > GroupLevel(isRow, at)) then exit(j);
  if GroupLevel(isRow, at) > 0 then exit(at);
  Result := 0;
end;

procedure TSheetLayout.GroupSpan(isRow: Boolean; at: Integer; out first, last: Integer);
var
  d, limit: Integer;
begin
  d := GroupLevel(isRow, at);
  first := at;
  last := at;
  if d = 0 then exit;
  if isRow then limit := MaxRow else limit := MaxCol;
  while (first > 1) and (GroupLevel(isRow, first - 1) >= d) do Dec(first);
  while (last < limit) and (GroupLevel(isRow, last + 1) >= d) do Inc(last);
end;

procedure TSheetLayout.SetFolded(isRow: Boolean; at: Integer; fold: Boolean);
var
  i, a, b: Integer;
begin
  if GroupLevel(isRow, at) = 0 then exit;
  GroupSpan(isRow, at, a, b);
  for i := a to b do
    if isRow then SetRowHidden(i, fold) else SetColHidden(i, fold);
end;

function TSheetLayout.HasBreak(isRow: Boolean; at: Integer): Boolean;
var
  i: Integer;
begin
  if isRow then
  begin
    for i := 0 to High(RowBreaks) do if RowBreaks[i] = at then exit(True);
  end
  else
    for i := 0 to High(ColBreaks) do if ColBreaks[i] = at then exit(True);
  Result := False;
end;

procedure TSheetLayout.SetBreak(isRow: Boolean; at: Integer; on_: Boolean);

  procedure Change(var list: TIntArray);
  var
    i, j: Integer;
  begin
    j := 0;
    for i := 0 to High(list) do
      if list[i] <> at then begin list[j] := list[i]; Inc(j); end;
    SetLength(list, j);
    if on_ and (at > 1) then
    begin
      SetLength(list, j + 1);
      while (j > 0) and (list[j - 1] > at) do begin list[j] := list[j - 1]; Dec(j); end;
      list[j] := at;
    end;
  end;

begin
  if isRow then Change(RowBreaks) else Change(ColBreaks);
end;

function TSheetLayout.IsProtected: Boolean;
begin
  Result := Protection <> '';
end;

{ breaks inside the deleted lines go; those after them move up }
procedure RemapBreaks(var list: TIntArray; first, last: Integer);
var
  i, j, v: Integer;
begin
  j := 0;
  for i := 0 to High(list) do
  begin
    v := list[i];
    if v > last then Dec(v, last - first + 1)
    else if v > first then continue;
    if (v > 1) and ((j = 0) or (list[j - 1] <> v)) then begin list[j] := v; Inc(j); end;
  end;
  SetLength(list, j);
end;

procedure TSheetLayout.InsertLines(isRow: Boolean; at, count: Integer);
var
  n: Integer;
begin
  if count <= 0 then exit;
  RemapCells(isRow, at, count, False, 0);
  if isRow then RemapSizes(FRows, at, count, False, 0, MaxRow) else RemapSizes(FCols, at, count, False, 0, MaxCol);
  if isRow then RemapSizes(FRowStyle, at, count, False, 0, MaxRow) else RemapSizes(FColStyle, at, count, False, 0, MaxCol);
  RemapMerges(isRow, at, count, False, 0);
  RemapTables(isRow, at, count, False, 0);
  RemapConds(isRow, at, count, False, 0);
  RemapValsNotes(isRow, at, count, False, 0);
  RemapPivots(isRow, at, count, False, 0);
  RemapQueries(isRow, at, count, False, 0);
  RemapRuns(isRow, at, count, False, 0);
  RemapSparks(isRow, at, count, False, 0);
  RemapData(isRow, at, count, False, 0);
  RemapScenarios(isRow, at, count, False, 0);
  RemapRich(isRow, at, count, False, 0);
  RemapButtons(isRow, at, count, False, 0);
  RemapAnchors(isRow, at, count, False, 0);
  RemapPrint(isRow, at, count, False, 0);
  if isRow then
    for n := 0 to High(RowBreaks) do begin if RowBreaks[n] >= at then Inc(RowBreaks[n], count); end
  else
    for n := 0 to High(ColBreaks) do begin if ColBreaks[n] >= at then Inc(ColBreaks[n], count); end;
  if isRow then RemapSizes(FHidRows, at, count, False, 0, MaxRow) else RemapSizes(FHidCols, at, count, False, 0, MaxCol);
  if isRow then RemapSizes(FOutRows, at, count, False, 0, MaxRow) else RemapSizes(FOutCols, at, count, False, 0, MaxCol);
  { a line put inside a group belongs to it }
  if (at > 1) and (GroupLevel(isRow, at - 1) > 0) and (GroupLevel(isRow, at + count) > 0) then
    for n := at to at + count - 1 do SetGroupLevel(isRow, n, Min(GroupLevel(isRow, at - 1), GroupLevel(isRow, at + count)));
  if AutoOn then
    if isRow then
    begin
      if at <= AutoR1 then Inc(AutoR1, count);
      if at <= AutoR2 then Inc(AutoR2, count);
    end
    else
    begin
      if at <= AutoC1 then Inc(AutoC1, count);
      if at <= AutoC2 then Inc(AutoC2, count);
      SetLength(AutoCols, 0);
      SetLength(AutoVals, 0);
    end;
  if isRow and (at <= FreezeRows) then Inc(FreezeRows, count);
  if (not isRow) and (at <= FreezeCols) then Inc(FreezeCols, count);
  if isRow and (at <= SplitRows) then Inc(SplitRows, count);
  if (not isRow) and (at <= SplitCols) then Inc(SplitCols, count);
end;

procedure TSheetLayout.DeleteLines(isRow: Boolean; first, last: Integer);
var
  n: Integer;
begin
  if last < first then exit;
  n := last - first + 1;
  RemapCells(isRow, first, n, True, last);
  if isRow then RemapSizes(FRows, first, n, True, last, MaxRow) else RemapSizes(FCols, first, n, True, last, MaxCol);
  if isRow then RemapSizes(FRowStyle, first, n, True, last, MaxRow) else RemapSizes(FColStyle, first, n, True, last, MaxCol);
  RemapMerges(isRow, first, n, True, last);
  RemapTables(isRow, first, n, True, last);
  RemapConds(isRow, first, n, True, last);
  RemapValsNotes(isRow, first, n, True, last);
  RemapPivots(isRow, first, n, True, last);
  RemapQueries(isRow, first, n, True, last);
  RemapRuns(isRow, first, n, True, last);
  RemapSparks(isRow, first, n, True, last);
  RemapData(isRow, first, n, True, last);
  RemapScenarios(isRow, first, n, True, last);
  RemapRich(isRow, first, n, True, last);
  RemapButtons(isRow, first, n, True, last);
  RemapAnchors(isRow, first, n, True, last);
  RemapPrint(isRow, first, n, True, last);
  if isRow then RemapBreaks(RowBreaks, first, last) else RemapBreaks(ColBreaks, first, last);
  if isRow then RemapSizes(FHidRows, first, n, True, last, MaxRow) else RemapSizes(FHidCols, first, n, True, last, MaxCol);
  if isRow then RemapSizes(FOutRows, first, n, True, last, MaxRow) else RemapSizes(FOutCols, first, n, True, last, MaxCol);
  if AutoOn then
  begin
    if isRow then
    begin
      if (first <= AutoR1) and (last >= AutoR1) then AutoR1 := 0
      else
      begin
        if first < AutoR1 then Dec(AutoR1, Min(n, AutoR1 - first));
        if first <= AutoR2 then Dec(AutoR2, Min(n, AutoR2 - first + 1));
        if AutoR2 <= AutoR1 then AutoR1 := 0;
      end;
    end
    else
    begin
      SetLength(AutoCols, 0);
      SetLength(AutoVals, 0);
      if (first <= AutoC1) and (last >= AutoC2) then AutoR1 := 0
      else
      begin
        if first < AutoC1 then Dec(AutoC1, Min(n, AutoC1 - first));
        if first <= AutoC2 then Dec(AutoC2, Min(n, AutoC2 - first + 1));
      end;
    end;
  end;
  if isRow and (FreezeRows >= first) then FreezeRows := Max(first - 1, FreezeRows - n);
  if (not isRow) and (FreezeCols >= first) then FreezeCols := Max(first - 1, FreezeCols - n);
  if isRow and (SplitRows >= first) then SplitRows := Max(first - 1, SplitRows - n);
  if (not isRow) and (SplitCols >= first) then SplitCols := Max(first - 1, SplitCols - n);
end;

procedure TSheetLayout.ClearStyles(r1, c1, r2, c2: Integer);
var
  keys: TInt64Array;
  i, r, c: Integer;
begin
  keys := StyledKeys;
  for i := 0 to High(keys) do
  begin
    r := Integer(keys[i] shr 16);
    c := Integer(keys[i] and $FFFF);
    if (r >= r1) and (r <= r2) and (c >= c1) and (c <= c2) then FCells.Remove(keys[i]);
  end;
  if FColStyle.Count + FRowStyle.Count = 0 then exit;
  { whole columns or rows lose their style; part of one gets plain cells of its own }
  if (r1 <= 1) and (r2 >= MaxRow) then
    for c := c1 to Min(c2, MaxCol) do FColStyle.Remove(c);
  if (c1 <= 1) and (c2 >= MaxCol) then
    for r := r1 to Min(r2, MaxRow) do FRowStyle.Remove(r);
  if Int64(r2 - r1 + 1) * (c2 - c1 + 1) <= 300000 then
    for r := r1 to r2 do
      for c := c1 to c2 do
        if DefaultStyleIndex(r, c) <> 0 then FCells.AddOrSetValue((Int64(r) shl 16) or c, 0);
end;

procedure TSheetLayout.CopyStyles(r1, c1, r2, c2, toR, toC: Integer; move: Boolean);
var
  keys: TInt64Array;
  vals: array of Word;
  i, r, c, n, h, w: Integer;
  look: array of Word;
begin
  h := r2 - r1 + 1;
  w := c2 - c1 + 1;
  if (FColStyle.Count + FRowStyle.Count > 0) and (Int64(h) * w <= 300000) then
  begin
    { the look may come from a row or column, so every cell is read and written }
    SetLength(look, h * w);
    for r := 0 to h - 1 do
      for c := 0 to w - 1 do look[r * w + c] := StyleIndex(r1 + r, c1 + c);
    if move then ClearStyles(r1, c1, r2, c2);
    for r := 0 to h - 1 do
      for c := 0 to w - 1 do
        if (toR + r <= MaxRow) and (toC + c <= MaxCol) then SetStyleIndex(toR + r, toC + c, look[r * w + c]);
    exit;
  end;
  keys := StyledKeys;
  n := 0;
  SetLength(vals, Length(keys));
  for i := 0 to High(keys) do
  begin
    r := Integer(keys[i] shr 16);
    c := Integer(keys[i] and $FFFF);
    if (r >= r1) and (r <= r2) and (c >= c1) and (c <= c2) then
    begin
      keys[n] := keys[i];
      vals[n] := FCells[keys[i]];
      Inc(n);
    end;
  end;
  if move then ClearStyles(r1, c1, r2, c2);
  ClearStyles(toR, toC, toR + (r2 - r1), toC + (c2 - c1));
  for i := 0 to n - 1 do
  begin
    r := Integer(keys[i] shr 16) - r1 + toR;
    c := Integer(keys[i] and $FFFF) - c1 + toC;
    if (r >= 1) and (c >= 1) and (r <= MaxRow) and (c <= MaxCol) then FCells.AddOrSetValue((Int64(r) shl 16) or c, vals[i]);
  end;
end;

end.
