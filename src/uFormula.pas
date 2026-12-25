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

{ Formula parsing and evaluation.  Independent of the worksheet: cell values
  come in through a TCellSource.

  Operator precedence, highest first (ASSUMED from memory of the classic
  behaviour; verify against real files and macros when the test corpus exists):
    ^   (left to right: 2^3^2 = 64)
    unary + and -
    *  /
    +  -  &
    =  <>  <  >  <=  >=
    #NOT#
    #AND#  #OR#
  Other quirks kept on purpose: a label (text cell) counts as 0 in arithmetic,
  an empty cell is 0 (or "" for &), & refuses numbers, text compares with text
  only, a string literal in arithmetic is an error. }
unit uFormula;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uLimits;

type
  TRpnWriter = class;
  TRefCollector = class;

  TValKind = (vkNum, vkStr, vkErr, vkNA);

  TValue = record
    Kind: TValKind;
    Num: Double;
    Str: string;
    IsLabel: Boolean;       { came from a text cell: counts as 0 in arithmetic }
    IsEmpty: Boolean;       { came from an empty cell }
    IsBool: Boolean;        { a truth value (OpenFormula): the number is 1 or 0 }
    ErrCode: Integer;       { for vkErr: which error (ecGeneric ... ecNum) }
  end;

  TAccumulator = class
  public
    procedure Add(const v: TValue); virtual; abstract;
  end;

  { The sheets of a workbook as the formula text sees them: a sheet is named in a formula
    (Sheet2.A1, 'My sheet'.A1) and stands for a number in the formula tree (a sheet keeps its
    number when it is renamed or moved).  0 is "the sheet the formula is on".  The workbook
    sets SheetDirectory; without one, no formula can name a sheet. }
  TSheetIds = array of Integer;

  TSheetDirectory = class
  public
    Date1904: Boolean;          { dates are counted from 1-Jan-1904 }
    { the sheets from one to the other as they stand, both included }
    function Between(first, last: Integer): TSheetIds; virtual;
    function IdOf(const name: string): Integer; virtual; abstract;      { 0: no such sheet }
    function NameOf(id: Integer): string; virtual; abstract;            { '': no such sheet }
    { for a sheet of another file, as an .ods file names it: 'file:///dir/x.ods'#$Sheet; '' for one's own }
    function FileSheet(id: Integer): string; virtual;
  end;

  { Supplies cell contents to a formula while it is evaluated.  Active is the sheet that
    CellValue, CellInfo and Accumulate read from (0: the sheet of the formula being
    evaluated); a reference or a range argument sets it. }
  { an array worked out inside an array formula, held so that a function can read it like a range }
  TArrayValues = record
    Rows, Cols: Integer;
    V: array of TValue;
  end;

  { a name of LET and the cells (or lent block) it stands for }
  TNameBind = record
    Name: string;
    Sheet, R1, C1, R2, C2: Integer;
    Lambda: TObject;       { a name of LET or a parameter that stands for a LAMBDA: its node, else nil }
    Omitted: Boolean;      { a parameter nothing was given for }
  end;

  TFormula = class;

  TCellSource = class
  public
    Binds: array of TNameBind;
    { how deep a name that stands for a formula is inside others }
    NameDepth: Integer;
    { how many LAMBDAs are being worked out, one inside another }
    CallDepth: Integer;
    { set to have the next function that gives a block hand all of it over, not one element }
    Capture, CapturedOk: Boolean;
    Captured: TArrayValues;
    { how deep in functions the one being worked out is; the block the function at WantDepth gives is kept in Got }
    Depth, WantDepth: Integer;
    GotOk: Boolean;
    Got: TArrayValues;
    Active: Integer;
    { the cell of the formula being worked out, for Table1[@Column] }
    AtRow, AtCol: Integer;
    { Active = -(i + 1) reads Arrays[i] }
    Arrays: array of TArrayValues;
    { while SUMPRODUCT works through its arguments, a range stands for its cell at (ArrRow, ArrCol) }
    ArrayMode, ArrBad: Boolean;
    ArrRow, ArrCol, ArrRows, ArrCols: Integer;
    { for SUBTOTAL: 0 the row shows, 1 the filter leaves it out, 2 it is hidden otherwise }
    { Set while cells are calculated in the order of their dependencies: a range a formula names is then worked out before
      the formula and stays as it is, so what was read of it may be kept for the next formula (Remembered, Remember; the source
      owns what it is given) }
    Steady: Boolean;
    function Remembered(const key: string): TObject; virtual;
    function Remember(const key: string; what: TObject): Boolean; virtual;
    { the sheet that is being looked at, as a number that tells it from the others }
    function SheetKey: Integer; virtual;
    { blocks of spilled formulas already worked out in this calculation }
    function SpillGet(const key: string; out block: TArrayValues): Boolean; virtual;
    procedure SpillPut(const key: string; const block: TArrayValues); virtual;
    function RowState(r: Integer): Integer; virtual;
    function IsSubtotal(r, c: Integer): Boolean; virtual;
    function CellValue(r, c: Integer): TValue; virtual; abstract;
    { resolves a range name; False when the name is not defined }
    function LookupName(const name: string; out r1, c1, r2, c2: Integer): Boolean; virtual; abstract;
    { the last row and column that any sheet has used: how far a whole column or row needs to be read }
    procedure Extent(out lastRow, lastCol: Integer); virtual;
    { @CELL(attribute, cell) }
    function CellInfo(const attr: string; r, c: Integer): TValue; virtual; abstract;
    procedure Bind(const name: string; sheet, r1, c1, r2, c2: Integer);
    { the formula a name stands for, when it names no cells; nil: there is none }
    function NamedFormula(const name: string): TFormula; virtual;
    { a name of LET first, then a defined one }
    function FindName(const name: string; out r1, c1, r2, c2: Integer): Boolean;
    function FromFormula(const name: string; out r1, c1, r2, c2: Integer): Boolean;
    { the LAMBDA a name stands for (of LET, a parameter, or a defined name), or nil }
    function LambdaNamed(const name: string): TObject;
    { the size of the block spilled from (r, c) on the sheet being looked at; False when none starts there }
    function SpillExtent(r, c: Integer; out rows, cols: Integer): Boolean; virtual;
    { where the sheet (0: the formula's own; or the one called name) stands, from 1, and how many there are }
    function SheetPosition(sheet: Integer; const name: string; out count: Integer): Integer; virtual;
    { the formula a cell holds, '' when it holds none }
    function FormulaText(r, c: Integer): string; virtual;
    { GETPIVOTDATA: what the pivot table holding (r, c) totals for these items of its fields }
    function PivotData(r, c: Integer; const dataField: string; const fields, items: array of string): TValue; virtual;
    { where the cell pointer is, for @CELLPOINTER }
    procedure PointerCell(out r, c: Integer); virtual; abstract;
    { calls acc.Add for every non-empty cell in the rectangle }
    procedure Accumulate(r1, c1, r2, c2: Integer; acc: TAccumulator); virtual; abstract;
  end;

  { Rewrites cell references when cells are copied, moved, inserted or
    deleted.  Return False when the reference no longer points anywhere (it
    becomes @ERR in the formula text). }
  TRefMapper = class
  public
    { the sheet being changed, and the sheet of the formula whose text is being rewritten
      (0 = the sheet itself): only references into the changed sheet are mapped }
    Sheet, Home: Integer;
    { 1 the mapper only moves rows, 2 only columns, 0 either: a whole column is not touched by what moves rows }
    Along: Integer;
    function Applies(refSheet: Integer): Boolean; virtual;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; virtual; abstract;
    { what a range name is written as: itself, unless it goes somewhere that does not have it }
    function NameText(const name: string): string; virtual;
    { which sheet the reference just mapped is to name (0: none); left as it is but for a move to another sheet }
    procedure Resheet(var id: Integer); virtual;
    { default: map both corners with MapCell, then put them in order }
    function MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean; virtual;
  end;

  { Receives what a formula refers to (to find out what depends on what). }
  TRefCollector = class
  public
    procedure AddCell(r, c: Integer); virtual; abstract;
    procedure AddRange(r1, c1, r2, c2: Integer); virtual; abstract;
    procedure AddName(const name: string); virtual; abstract;     { a range name: the collector resolves it }
    procedure AddVolatile; virtual; abstract;                    { the value depends on something outside the cells (@NOW, @RAND) }
    { the same on another sheet of the workbook (0: the formula's own sheet) }
    procedure AddCellOn(sheet, r, c: Integer); virtual;
    procedure AddRangeOn(sheet, r1, c1, r2, c2: Integer); virtual;
  end;

  { walked over a formula, moves an end of a sheet span off a sheet that is about to go: the span gets shorter }
  TSpanShrinker = class(TRefCollector)
  public
    Gone: Integer;
    Order: TSheetIds;        { every sheet, as they stand }
    Changed: Boolean;
    procedure AddCell(r, c: Integer); override;
    procedure AddRange(r1, c1, r2, c2: Integer); override;
    procedure AddName(const name: string); override;
    procedure AddVolatile; override;
    procedure AddCellOn(sheet, r, c: Integer); override;
    procedure AddRangeOn(sheet, r1, c1, r2, c2: Integer); override;
    procedure Shrink(var first, last: Integer);
  end;

  TNode = class
  public
    function Eval(src: TCellSource): TValue; virtual; abstract;
    { reports every cell, range and name the node refers to; the default is: none }
    procedure Refs(c: TRefCollector); virtual;
    function ToText: string; virtual; abstract;
    function Mapped(m: TRefMapper): string; virtual; abstract;
    procedure Emit(w: TRpnWriter); virtual; abstract;
  end;

  TNodeArray = array of TNode;

  TFormula = class
  private
    FPool: TList;          { owns every node }
    FRoot: TNode;
    FText: string;
  public
    constructor Create;
    destructor Destroy; override;
    function Eval(src: TCellSource): TValue;
    { the cells the formula stands for, when it gives a reference (a range, OFFSET, INDIRECT ...) }
    function Rect(src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
    { the cells the whole formula names, when it is a reference or a range name }
    function Reference(src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
    { True when this is =ARRAYFORMULA(...): the block and the cell's place in it, and the expression }
    function ArrayParts(out rows, cols, row, col: Integer; out text, fileText_: string): Boolean;
    { =SPILLFORMULA(...): a block that takes the size of its result }
    function IsSpill: Boolean;
    { typed with spilling on, would this formula be one that spills }
    function CanSpill: Boolean;
    { the size of the block the expression of a spill formula gives now }
    procedure SpillSize(src: TCellSource; out rows, cols: Integer);
    { canonical text with every reference run through the mapper }
    function MappedText(m: TRefMapper): string;
    procedure Emit(w: TRpnWriter);          { the formula as RPN, ending without a return }
    procedure CollectRefs(c: TRefCollector);
    { the formula as an OpenDocument file has it (OpenFormula, references in brackets), with the =  }
    function FileText: string;
    { the canonical text again, after a sheet was renamed }
    function Refresh: string;
    property Text: string read FText;    { canonical text, e.g. +A1+B2 }
    property Root: TNode read FRoot;
  end;

const
  { the errors a formula may hold; a typed array, as a bare list cuts each name to the first one's length }
  ErrorNames: array[0..7] of string = ('#REF!', '#N/A', '#VALUE!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!', '#SPILL!');

function NumValue(d: Double): TValue;
function StrValue(const s: string): TValue;
function ErrValue: TValue;
function ErrValueOf(code: Integer): TValue;
{ how a cell shows an error: ERR (Release 2) or #DIV/0! ... (OpenFormula) }
function ErrText(const v: TValue): string;

const
  ecGeneric = 0;      { ERR in Release 2, #VALUE! in OpenFormula }
  ecDiv0 = 1;         { #DIV/0! }
  ecRef = 2;          { #REF! }
  ecSpill = 7;
  ecName = 3;         { #NAME? }
  ecNum = 4;          { #NUM! }
  ecNull = 6;         { #NULL! }
function NAValue: TValue;
function EmptyValue: TValue;

{ True for text that is just a number: 12, -3.5, .5, 1E3 }
{ ---- the @function registry ---- }
type
  TFuncProc = function(const args: TNodeArray; src: TCellSource): TValue;
  TRefProc = function(const args: TNodeArray; src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;

{ Library units register their functions at start-up.  opcode is the number in
  the worksheet file format, or -1 when none is known (such a formula can be
  used but is saved as its value).  isList: the file stores an argument count. }
procedure RegisterFunc(const name: string; minArgs, maxArgs, opcode: Integer; isList: Boolean;
                       proc: TFuncProc);

{ Says which arguments of a function are ranges (bit n = argument n).  The
  file format stores such an argument as a range even when it is one cell. }
procedure SetFuncRangeArgs(const name: string; mask: Integer);

{ helpers for function implementations }
function Numeric(const v: TValue; out d: Double): Boolean;
{ numeric value of a scalar argument; False with bad set when it is not one }
function ArgNumber(node: TNode; src: TCellSource; out d: Double; out bad: TValue): Boolean;
{ text value of a scalar argument (labels and string results; an empty cell is '') }
function ArgString(node: TNode; src: TCellSource; out s: string; out bad: TValue): Boolean;
{ the rectangle an argument stands for: a range, a single cell or a range name }
function RectOf(node: TNode; src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
{ is node a range written in the formula itself (not one worked out, as by OFFSET or INDIRECT) }
function IsPlainRange(node: TNode): Boolean;
{ an argument written as nothing, as in OFFSET(A1;1;0;;2) }
function IsOmitted(node: TNode): Boolean;
{ a single cell named alone, as A1 }
function IsCellRef(node: TNode): Boolean;
{ the name a node is, '' when it is something else }
function NodeName(node: TNode): string;

{ The formula language of the program: the Release 2 one (@SUM(A1..B2), formulas start with
  + - ( @ # $ or a digit) or OpenFormula (=SUM(A1:B2;C3), formulas start with =).  A program
  sets it once, before any formula is read. }
type
  TFormulaDialect = (fdClassic, fdOpen);
var
  FormulaDialect: TFormulaDialect = fdClassic;

{ does a cell entry starting with this character count as a formula (before it is read) }
function FormulaStart(ch: Char): Boolean;

{ OpenFormula function names.  SetOFName gives an existing function an OpenFormula name (it
  must act the same); RegisterOFFunc adds one that has no Release 2 counterpart.
  returnsBool: the result is a truth value. }
procedure SetOFName(const name, ofName: string; returnsBool: Boolean = False);
procedure RegisterOFFunc(const ofName: string; minArgs, maxArgs: Integer; proc: TFuncProc;
                         returnsBool: Boolean = False);
{ the function added as ofName gives a reference: proc says which cells (and sets the source's Active) }
procedure SetRefFunc(const ofName: string; proc: TRefProc);
function FindOFFunc(const ofName: string): Integer;

var
  SheetDirectory: TSheetDirectory = nil;
  { references written as in the content of an OpenDocument file: [.A1:.B2], [$Sheet2.A1] }
  FileForm: Boolean = False;

{ ---- the @function table, for the file formats ---- }
function FuncCount: Integer;
function FuncIndexByOpcode(opcode: Integer): Integer;          { -1 if none }
function FuncName(i: Integer): string;
function FuncOFName(i: Integer): string;                       { the OpenFormula name, '' if it has none }
function FuncOpcode(i: Integer): Integer;
function FuncMinArgs(i: Integer): Integer;
function FuncMaxArgs(i: Integer): Integer;
function FuncIsList(i: Integer): Boolean;
function FuncImplemented(i: Integer): Boolean;

{ ---- converting a formula to the file format's reverse Polish code ---- }
type
  TRpnWriter = class
  public
    { name -> range; False if undefined (the formula then gets @ERR) }
    function ResolveName(const name: string; out r1, c1, r2, c2: Integer): Boolean; virtual; abstract;
    procedure PutNumber(d: Double); virtual; abstract;
    procedure PutString(const s: string); virtual; abstract;
    procedure PutRef(r, c: Integer; absR, absC: Boolean); virtual; abstract;
    procedure PutRange(r1, c1, r2, c2: Integer; aR1, aC1, aR2, aC2: Boolean); virtual; abstract;
    procedure PutOp(opcode: Integer); virtual; abstract;       { operators 8..24 }
    procedure PutFunc(opcode, argc: Integer; isList: Boolean); virtual; abstract;
    procedure PutParen; virtual; abstract;
  end;

{ Range names: up to 15 letters, digits and underscores, not starting with a
  digit, and not something that reads as a cell address. }
{ the worksheet file format holds 15 characters; OpenFormula files have no such limit }
function MaxNameLength: Integer;
function IsValidName(const s: string): Boolean;
function IsCellAddress(const s: string): Boolean;

function IsNumberLiteral(const s: string; out d: Double): Boolean;
{ text that a spreadsheet takes as a number: also money, percent, thousands, fractions, dates and times }
function TextNumber(const s: string; out d: Double): Boolean;
var
  { reads the forms that are not plain numbers; set by uFnTime }
  ReadTextNumber: function(const s: string; out d: Double): Boolean;
{ Shortest text that reads back as the same value (15 significant digits) }
function NumToRaw(d: Double): string;
{ a number as text for joining to other text: 15 significant digits at most, as spreadsheets show it }
function NumToText(d: Double): string;

{ Compile a formula.  errPos is the 1-based byte position of the problem. }
function CompileFormula(const text: string; out f: TFormula; out errPos: Integer): Boolean;

var
  { set once a spilling formula has been read: there is something to look for after a calculation }
  SpillSeen: Boolean;

{ what node stands for, when it is a LAMBDA (written out or named): its node, and its parameters and calculation }
function LambdaParts(node: TNode; src: TCellSource; out def: TObject; out parts: TNodeArray): Boolean;
{ a name defined by a LAMBDA may be called like a function: the reader of formulas has to be told of it }
procedure NoteLambdaName(const name: string);

var
  { works out a call of a LAMBDA (set by the functions) }
  LambdaCall: function(const parts, args: TNodeArray; src: TCellSource): TValue = nil;

{ is the node a function whose result is a block of values }
function GivesBlock(node: TNode): Boolean;

implementation

uses Math, uTable, uDates;

{ what a reference to deleted cells is written as, so that the formula can still be read }
function LostRef: string;
begin
  if FormulaDialect = fdOpen then Result := '#REF!' else Result := '@ERR';
end;

type
  EFormula = class(Exception)
  public
    Pos: Integer;
  end;

  TNumNode = class(TNode)
  public
    Value: Double;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  { nothing between two separators: 0 to a function that does not ask }
  TOmittedNode = class(TNumNode)
  public
    function ToText: string; override;
  end;

  TStrNode = class(TNode)
  public
    Value: string;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  { an error written in a formula, such as the #REF! left where a sheet was deleted (OpenFormula only: uFormulaOpen.inc) }
  TErrNode = class(TNode)
  public
    Name: string;              { as written: '#REF!' }
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TRefNode = class(TNode)
  public
    Sheet: Integer;            { 0: the formula's own sheet }
    Row, Col: Integer;
    AbsRow, AbsCol: Boolean;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TRangeNode = class(TNode)
  public
    A, B: TRefNode;            { normalised: A is top-left, B bottom-right }
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  { Jan:Dec.B5 - the same cells on every sheet from one to another.  Only functions that add up, count and the
    like take it: each gets a range for every sheet }
  TSpanNode = class(TNode)
  public
    Inner: TNode;              { a TRefNode or TRangeNode that names no sheet }
    First, Last: Integer;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TNameNode = class(TNode)
  public
    Name: string;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TParenNode = class(TNode)
  public
    Inner: TNode;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TUnaryNode = class(TNode)
  public
    Op: string;                { '+', '-', '#NOT#' }
    Elide: Boolean;            { leading formula marker: not stored in files }
    Operand: TNode;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TBinaryNode = class(TNode)
  public
    Op: string;
    Left, Right: TNode;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  { an array written in a formula: {1,2;3,4}, columns apart by commas and rows by semicolons }
  TArrayNode = class(TNode)
  public
    Rows, Cols: Integer;
    V: array of TValue;        { row by row }
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  { a call of a LAMBDA: by name, or of the one written just before the arguments }
  TCallNode = class(TNode)
  public
    Name: string;
    Target: TNode;             { nil: by name }
    Args: TNodeArray;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  { two references joined into the block from the one to the other: A1:INDEX(A:A;5) }
  TJoinNode = class(TNode)
  public
    Left, Right: TNode;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

  TFuncDef = record
    Name: string;
    MinArgs, MaxArgs: Integer;
    Proc: TFuncProc;
    Opcode: Integer;           { number in the worksheet file format }
    IsList: Boolean;           { file stores an argument-count byte }
    RangeMask: Integer;        { bit n set: argument n is a range, stored as a range token }
    OFName: string;            { the OpenFormula name, '' if it has none }
    Bool: Boolean;             { OpenFormula: the result is a truth value }
    Ref: TRefProc;             { nil, or: the function gives a reference (OFFSET, INDIRECT) }
  end;

  TFuncNode = class(TNode)
  public
    Def: Integer;              { index into the function table }
    Args: TNodeArray;
    procedure Refs(c: TRefCollector); override;
    function Eval(src: TCellSource): TValue; override;
    function ToText: string; override;
    function Mapped(m: TRefMapper): string; override;
    procedure Emit(w: TRpnWriter); override;
  end;

{ ------------------------------------------------------------------ values }

function NumValue(d: Double): TValue;
begin
  Result.Kind := vkNum;
  Result.Num := d;
  Result.Str := '';
  Result.IsLabel := False;
  Result.IsEmpty := False;
  Result.IsBool := False;
  Result.ErrCode := 0;
  if IsNan(d) or IsInfinite(d) then
  begin
    Result.Kind := vkErr;
    Result.ErrCode := ecNum;
  end;
end;

function StrValue(const s: string): TValue;
begin
  Result := NumValue(0);
  Result.Kind := vkStr;
  Result.Str := s;
end;

function ErrValue: TValue;
begin
  Result := NumValue(0);
  Result.Kind := vkErr;
end;

function ErrValueOf(code: Integer): TValue;
begin
  Result := ErrValue;
  Result.ErrCode := code;
end;

function ErrText(const v: TValue): string;
begin
  if v.Kind = vkNA then
    if FormulaDialect = fdOpen then exit('#N/A') else exit('NA');
  if FormulaDialect <> fdOpen then exit('ERR');
  case v.ErrCode of
    ecDiv0: Result := '#DIV/0!';
    ecRef: Result := '#REF!';
    ecName: Result := '#NAME?';
    ecNum: Result := '#NUM!';
    ecSpill: Result := '#SPILL!';
    ecNull: Result := '#NULL!';
  else
    Result := '#VALUE!';
  end;
end;

function NAValue: TValue;
begin
  Result := NumValue(0);
  Result.Kind := vkNA;
end;

function EmptyValue: TValue;
begin
  Result := NumValue(0);
  Result.IsEmpty := True;
end;

function TextNumber(const s: string; out d: Double): Boolean;
begin
  Result := IsNumberLiteral(Trim(s), d);
  if not Result and (FormulaDialect = fdOpen) and Assigned(ReadTextNumber) then Result := ReadTextNumber(s, d);
end;

function IsNumberLiteral(const s: string; out d: Double): Boolean;
var
  i, n: Integer;
  code: Integer;
begin
  d := 0;
  Result := False;
  i := 1;
  if (i <= Length(s)) and (s[i] in ['+', '-']) then Inc(i);
  n := 0;
  while (i <= Length(s)) and (s[i] in ['0'..'9']) do begin Inc(i); Inc(n); end;
  if (i <= Length(s)) and (s[i] = '.') then
  begin
    Inc(i);
    while (i <= Length(s)) and (s[i] in ['0'..'9']) do begin Inc(i); Inc(n); end;
  end;
  if n = 0 then exit;                              { needs at least one digit before any exponent }
  if (i <= Length(s)) and (s[i] in ['e', 'E']) then
  begin
    Inc(i);
    if (i <= Length(s)) and (s[i] in ['+', '-']) then Inc(i);
    n := 0;
    while (i <= Length(s)) and (s[i] in ['0'..'9']) do begin Inc(i); Inc(n); end;
    if n = 0 then exit;
  end;
  if i <= Length(s) then exit;
  Val(s, d, code);
  Result := code = 0;
end;

function NumToRaw(d: Double): string;
var
  fs: TFormatSettings;
  back: Double;
begin
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  Result := FloatToStrF(d, ffGeneral, 15, 0, fs);
  { 15 digits are what people type; files can hold doubles that need 17 }
  if (TryStrToFloat(Result, back, fs)) and (back <> d) then
    Result := FloatToStrF(d, ffGeneral, 17, 0, fs);
end;

function NumToText(d: Double): string;
var
  fs: TFormatSettings;
begin
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  Result := FloatToStrF(d, ffGeneral, 15, 0, fs);
end;

{ numeric view of a value: ok = False means it cannot be used as a number }
function Numeric(const v: TValue; out d: Double): Boolean;
begin
  Result := True;
  case v.Kind of
    vkNum: d := v.Num;
    vkStr:
      if FormulaDialect <> fdOpen then d := 0       { text counts as zero in arithmetic (observed) }
      else
      begin
        { as spreadsheets have it: text that reads as a number is one, other text cannot be worked with }
        d := 0;
        Result := TextNumber(v.Str, d);
      end;
  else
    Result := False;
  end;
end;

function ColText(c: Integer): string;
begin
  Result := ColName(c);           { up to XFD }
end;

function SheetPrefix(id: Integer): string; forward;
function FilePrefix(id: Integer): string; forward;
function RefText(r, c: Integer; absR, absC: Boolean): string; forward;

{ ------------------------------------------------------------------ evaluation }

function TNumNode.Eval(src: TCellSource): TValue;
begin
  Result := NumValue(Value);
end;

function TOmittedNode.ToText: string;
begin
  Result := '';
end;

function IsOmitted(node: TNode): Boolean;
begin
  Result := node is TOmittedNode;
end;

function TNumNode.ToText: string;
begin
  Result := NumToRaw(Value);
end;

function TErrNode.Eval(src: TCellSource): TValue;
begin
  if Name = '#N/A' then Result := NAValue
  else if Name = '#REF!' then Result := ErrValueOf(ecRef)
  else if Name = '#DIV/0!' then Result := ErrValueOf(ecDiv0)
  else if Name = '#NAME?' then Result := ErrValueOf(ecName)
  else if Name = '#NUM!' then Result := ErrValueOf(ecNum)
  else if Name = '#SPILL!' then Result := ErrValueOf(ecSpill)
  else if Name = '#NULL!' then Result := ErrValueOf(ecNull)
  else Result := ErrValue;
end;

function TErrNode.ToText: string;
begin
  Result := Name;
end;

function TErrNode.Mapped(m: TRefMapper): string;
begin
  Result := Name;
end;

{ a worksheet file has only the functions @NA and @ERR for these }
procedure TErrNode.Emit(w: TRpnWriter);
begin
  if Name = '#N/A' then w.PutFunc(31, 0, False) else w.PutFunc(32, 0, False);
end;

function TStrNode.Eval(src: TCellSource): TValue;
begin
  Result := StrValue(Value);
end;

function TStrNode.ToText: string;
begin
  if FormulaDialect = fdOpen then
    Result := '"' + StringReplace(Value, '"', '""', [rfReplaceAll]) + '"'
  else
    Result := '"' + Value + '"';
end;

function TRefNode.Eval(src: TCellSource): TValue;
var
  old: Integer;
begin
  old := src.Active;
  src.Active := Sheet;
  Result := src.CellValue(Row, Col);
  src.Active := old;
end;

function TRefNode.ToText: string;
var
  sp: string;
begin
  if (Sheet <> 0) and (SheetPrefix(Sheet) = '') then exit(LostRef);
  if FileForm then
  begin
    sp := FilePrefix(Sheet);
    exit('[' + sp + '.' + RefText(Row, Col, AbsRow, AbsCol) + ']');
  end;
  Result := SheetPrefix(Sheet);
  if AbsCol then Result := Result + '$';
  Result := Result + ColText(Col);
  if AbsRow then Result := Result + '$';
  Result := Result + IntToStr(Row);
end;

function TRangeNode.Eval(src: TCellSource): TValue;
var
  old, h, w, r, c: Integer;
begin
  Result := ErrValue;            { a range is only meaningful inside a function }
  if not src.ArrayMode then
  begin
    { where one value is wanted, a single column stands for its cell in the formula's row, a single row for its
      cell in the formula's column }
    if FormulaDialect <> fdOpen then exit;
    if (A.Col = B.Col) and (src.AtRow >= A.Row) and (src.AtRow <= B.Row) then r := src.AtRow else if A.Row = B.Row then r := A.Row else exit;
    if (A.Row = B.Row) and (src.AtCol >= A.Col) and (src.AtCol <= B.Col) then c := src.AtCol else if A.Col = B.Col then c := A.Col else exit;
    old := src.Active;
    src.Active := A.Sheet;
    Result := src.CellValue(r, c);
    src.Active := old;
    exit;
  end;
  src.Extent(h, w);
  if B.Row >= MaxRow then h := Min(B.Row, Max(h, A.Row)) else h := B.Row;
  if B.Col >= MaxCol then w := Min(B.Col, Max(w, A.Col)) else w := B.Col;
  h := h - A.Row + 1;
  w := w - A.Col + 1;
  { one row or one column goes with every row or column of the others }
  if src.ArrRows <= 1 then src.ArrRows := Max(src.ArrRows, h) else if (h <> 1) and (h <> src.ArrRows) then begin src.ArrBad := True; exit; end;
  if src.ArrCols <= 1 then src.ArrCols := Max(src.ArrCols, w) else if (w <> 1) and (w <> src.ArrCols) then begin src.ArrBad := True; exit; end;
  r := src.ArrRow; if h = 1 then r := 0;
  c := src.ArrCol; if w = 1 then c := 0;
  if (r >= h) or (c >= w) then exit(NAValue);
  old := src.Active;
  src.Active := A.Sheet;
  Result := src.CellValue(A.Row + r, A.Col + c);
  src.Active := old;
end;

{ a range that takes in whole columns or rows is written as A:C or 1:3 ('' when it is neither) }
function LinesText(r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): string;
const
  Mark: array[Boolean] of string = ('', '$');
begin
  Result := '';
  if FormulaDialect <> fdOpen then exit;
  if (c1 = 1) and (c2 = MaxCol) then
    { a $ on a whole row is kept only as typed for part of the sheet: rows never move when copied along }
    Result := Mark[absR1] + IntToStr(r1) + ':' + Mark[absR2] + IntToStr(r2)
  else if (r1 = 1) and (r2 = MaxRow) then
    Result := Mark[absC1] + ColText(c1) + ':' + Mark[absC2] + ColText(c2);
end;

function TRangeNode.ToText: string;
var
  s: string;
begin
  if (A.Sheet <> 0) and (SheetPrefix(A.Sheet) = '') then exit(LostRef);
  if FileForm then
  begin
    s := FilePrefix(A.Sheet);
    exit('[' + s + '.' + RefText(A.Row, A.Col, A.AbsRow, A.AbsCol) + ':.' + RefText(B.Row, B.Col, B.AbsRow, B.AbsCol) + ']');
  end;
  s := LinesText(A.Row, A.Col, B.Row, B.Col, A.AbsRow, A.AbsCol, B.AbsRow, B.AbsCol);
  if s <> '' then exit(SheetPrefix(A.Sheet) + s);
  s := B.ToText;
  if B.Sheet <> 0 then Delete(s, 1, Length(SheetPrefix(B.Sheet)));      { Sheet.A1..B2 }
  if FormulaDialect = fdOpen then Result := A.ToText + ':' + s else Result := A.ToText + '..' + s;
end;

function TArrayNode.Eval(src: TCellSource): TValue;
var
  r, c: Integer;
begin
  if not src.ArrayMode then exit(V[0]);
  if src.ArrRows <= 1 then src.ArrRows := Max(src.ArrRows, Rows)
  else if (Rows <> 1) and (Rows <> src.ArrRows) then begin src.ArrBad := True; exit(ErrValue); end;
  if src.ArrCols <= 1 then src.ArrCols := Max(src.ArrCols, Cols)
  else if (Cols <> 1) and (Cols <> src.ArrCols) then begin src.ArrBad := True; exit(ErrValue); end;
  r := src.ArrRow; if Rows = 1 then r := 0;
  c := src.ArrCol; if Cols = 1 then c := 0;
  if (r >= Rows) or (c >= Cols) then exit(NAValue);
  Result := V[r * Cols + c];
end;

{ a file of OpenDocument's writes {1;2|3;4} }
function TArrayNode.ToText: string;
var
  r, c: Integer;
  x: TValue;
  s: string;
begin
  Result := '{';
  for r := 0 to Rows - 1 do
  begin
    if r > 0 then
      if FileForm then Result := Result + '|' else Result := Result + ';';
    for c := 0 to Cols - 1 do
    begin
      if c > 0 then
        if FileForm then Result := Result + ';' else Result := Result + ',';
      x := V[r * Cols + c];
      if x.Kind = vkStr then s := '"' + StringReplace(x.Str, '"', '""', [rfReplaceAll]) + '"'
      else if (x.Kind = vkNum) and x.IsBool then
      begin
        if x.Num <> 0 then s := 'TRUE' else s := 'FALSE';
      end
      else if x.Kind = vkNum then s := NumToText(x.Num)
      else s := ErrText(x);
      Result := Result + s;
    end;
  end;
  Result := Result + '}';
end;

function TArrayNode.Mapped(m: TRefMapper): string;
begin
  Result := ToText;
end;

{ the old worksheet format has no such thing: it gets the first element }
procedure TArrayNode.Emit(w: TRpnWriter);
var
  n: TNumNode;
  t: TStrNode;
begin
  if V[0].Kind = vkStr then
  begin
    t := TStrNode.Create;
    t.Value := V[0].Str;
    t.Emit(w);
    t.Free;
  end
  else
  begin
    n := TNumNode.Create;
    n.Value := V[0].Num;
    n.Emit(w);
    n.Free;
  end;
end;


{ does an array take part in the expression: one written out, or one a function makes }
function HasArray(node: TNode): Boolean;
var
  i: Integer;
begin
  if (node is TArrayNode) or (node is TCallNode) or GivesBlock(node) then exit(True);
  if node is TParenNode then exit(HasArray(TParenNode(node).Inner));
  if node is TUnaryNode then exit(HasArray(TUnaryNode(node).Operand));
  if node is TBinaryNode then exit(HasArray(TBinaryNode(node).Left) or HasArray(TBinaryNode(node).Right));
  Result := False;
  if node is TFuncNode then
    for i := 0 to High(TFuncNode(node).Args) do
      if HasArray(TFuncNode(node).Args[i]) then exit(True);
end;

{ whether argument i of a function that takes arrays is one of them (the k of LARGE is not) }
function WholeArg(const ofName: string; i: Integer): Boolean;
begin
  if Pos(' ' + ofName + ' ', ' LARGE SMALL PERCENTILE QUARTILE PERCENTILE.INC QUARTILE.INC PERCENTILE.EXC QUARTILE.EXC ' +
    'TRIMMEAN INDEX PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC Z.TEST ZTEST ') > 0 then exit(i = 0);
  if Pos(' ' + ofName + ' ', ' MATCH XMATCH VLOOKUP HLOOKUP RANK RANK.EQ RANK.AVG ') > 0 then exit(i = 1);
  if ofName = 'XLOOKUP' then exit((i = 1) or (i = 2));
  if ofName = 'LOOKUP' then exit(i >= 1);
  if (ofName = 'NETWORKDAYS') or (ofName = 'WORKDAY') then exit(i = 2);
  { the history of a forecast is taken whole, the date asked about element by element }
  if (ofName = 'FORECAST.ETS') or (ofName = 'FORECAST.ETS.CONFINT') then exit((i = 1) or (i = 2));
  if (ofName = 'FORECAST.ETS.STAT') or (ofName = 'FORECAST.ETS.SEASONALITY') then exit(i <= 1);
  if (ofName = 'NETWORKDAYS.INTL') or (ofName = 'WORKDAY.INTL') then exit(i = 3);
  Result := True;
end;

{ a range that stands for an array written out: its values are lent to the source (Spread's way) }
function ArrayRange(a: TArrayNode; src: TCellSource): TRangeNode;
var
  k: Integer;
begin
  k := Length(src.Arrays);
  SetLength(src.Arrays, k + 1);
  src.Arrays[k].Rows := a.Rows;
  src.Arrays[k].Cols := a.Cols;
  src.Arrays[k].V := Copy(a.V);
  Result := TRangeNode.Create;
  Result.A := TRefNode.Create;
  Result.B := TRefNode.Create;
  Result.A.Sheet := -(k + 1);
  Result.B.Sheet := -(k + 1);
  Result.A.Row := 1; Result.A.Col := 1;
  Result.B.Row := a.Rows; Result.B.Col := a.Cols;
end;

function NodeName(node: TNode): string;
begin
  if node is TNameNode then Result := TNameNode(node).Name else Result := '';
end;

function TParenNode.Eval(src: TCellSource): TValue;
begin
  Result := Inner.Eval(src);
end;

function TParenNode.ToText: string;
begin
  Result := '(' + Inner.ToText + ')';
end;

function TextOfNumber(const v: TValue): string; forward;

function TUnaryNode.Eval(src: TCellSource): TValue;
var
  v: TValue;
  d: Double;
begin
  v := Operand.Eval(src);
  if v.Kind = vkErr then exit(v);
  if v.Kind = vkNA then exit(NAValue);
  if Op = '+' then exit(v);                { unary plus changes nothing (ASSUMED) }
  if not Numeric(v, d) then exit(ErrValue);
  if Op = '-' then Result := NumValue(-d)
  else if Op = '%' then Result := NumValue(d / 100)
  else if d = 0 then Result := NumValue(1)       { #NOT# }
  else Result := NumValue(0);
end;

function TUnaryNode.ToText: string;
begin
  if Op = '%' then exit(Operand.ToText + '%');
  Result := Op + Operand.ToText;
end;

function Compare(const a, b: TValue; out cmp: Integer): Boolean;
var
  x, y: Double;
  s, t: string;
begin
  Result := True;
  if (a.Kind = vkStr) or (b.Kind = vkStr) then
  begin
    { text compares with text; an empty cell counts as "" }
    if a.Kind = vkStr then s := a.Str
    else if a.IsEmpty then s := ''
    else s := #0;
    if b.Kind = vkStr then t := b.Str
    else if b.IsEmpty then t := ''
    else t := #0;
    if (s <> #0) and (t <> #0) then cmp := CompareText(s, t)
    else
    begin
      { one of them is a number.  As Excel and OpenFormula have it, a number comes before any text (and a truth
        value after); the older way of writing formulas refuses to compare them }
      if FormulaDialect <> fdOpen then exit(False);
      if s = #0 then begin if a.IsBool then cmp := 1 else cmp := -1; end
      else if b.IsBool then cmp := -1 else cmp := 1;
    end;
  end
  else
  begin
    { a truth value is never equal to a number: it comes after them all }
    if (FormulaDialect = fdOpen) and (a.IsBool <> b.IsBool) and not a.IsEmpty and not b.IsEmpty then
    begin
      if a.IsBool then cmp := 1 else cmp := -1;
      exit;
    end;
    x := a.Num;
    y := b.Num;
    if x < y then cmp := -1 else if x > y then cmp := 1 else cmp := 0;
  end;
end;

function TBinaryNode.Eval(src: TCellSource): TValue;
var
  l, r: TValue;
  x, y, z: Double;
  cmp: Integer;
  s, t: string;
begin
  l := Left.Eval(src);
  r := Right.Eval(src);
  if l.Kind = vkErr then exit(l);
  if r.Kind = vkErr then exit(r);
  if (l.Kind = vkNA) or (r.Kind = vkNA) then exit(NAValue);

  if Op = '&' then
  begin
    if l.Kind = vkStr then s := l.Str else if l.IsEmpty then s := ''
    else if FormulaDialect = fdOpen then s := TextOfNumber(l) else exit(ErrValue);
    if r.Kind = vkStr then t := r.Str else if r.IsEmpty then t := ''
    else if FormulaDialect = fdOpen then t := TextOfNumber(r) else exit(ErrValue);
    exit(StrValue(s + t));
  end;

  if (Op = '=') or (Op = '<>') or (Op = '<') or (Op = '>') or (Op = '<=') or (Op = '>=') then
  begin
    if not Compare(l, r, cmp) then exit(ErrValue);
    if Op = '=' then z := Ord(cmp = 0)
    else if Op = '<>' then z := Ord(cmp <> 0)
    else if Op = '<' then z := Ord(cmp < 0)
    else if Op = '>' then z := Ord(cmp > 0)
    else if Op = '<=' then z := Ord(cmp <= 0)
    else z := Ord(cmp >= 0);
    Result := NumValue(z);
    Result.IsBool := FormulaDialect = fdOpen;
    exit;
  end;

  if not (Numeric(l, x) and Numeric(r, y)) then exit(ErrValue);
  if (Op = '+') or (Op = '-') then
  begin
    if Op = '+' then z := x + y else z := x - y;
    { what is left of two numbers that all but cancel is rounding, not a value: =0.1+0.2-0.3 is 0, as in Excel }
    if (FormulaDialect = fdOpen) and (z <> 0) and (Abs(z) < Abs(x) * 3.5E-15) then z := 0;
  end
  else if Op = '*' then z := x * y
  else if Op = '/' then
  begin
    if y = 0 then exit(ErrValueOf(ecDiv0));
    z := x / y;
  end
  else if Op = '^' then
  begin
    if (x = 0) and (y <= 0) then exit(ErrValueOf(ecNum));
    if (x < 0) and (Frac(y) <> 0) then exit(ErrValueOf(ecNum));
    z := Power(x, y);
  end
  else if Op = '#AND#' then z := Ord((x <> 0) and (y <> 0))
  else if Op = '#OR#' then z := Ord((x <> 0) or (y <> 0))
  else exit(ErrValue);
  Result := NumValue(z);
end;

function TBinaryNode.ToText: string;
begin
  Result := Left.ToText + Op + Right.ToText;
end;

{ ------------------------------------------------------------------ function registry }

var
  Funcs: array of TFuncDef;

procedure RegisterFunc(const name: string; minArgs, maxArgs, opcode: Integer; isList: Boolean;
                       proc: TFuncProc);
var
  i: Integer;
begin
  for i := 0 to High(Funcs) do
    if Funcs[i].Name = name then raise Exception.Create('function registered twice: ' + name);
  i := Length(Funcs);
  SetLength(Funcs, i + 1);
  Funcs[i].Name := name;
  Funcs[i].MinArgs := minArgs;
  Funcs[i].MaxArgs := maxArgs;
  Funcs[i].Proc := proc;
  Funcs[i].Opcode := opcode;
  Funcs[i].IsList := isList;
  Funcs[i].RangeMask := 0;
  Funcs[i].OFName := '';
  Funcs[i].Ref := nil;
  Funcs[i].Bool := False;
end;

function FormulaStart(ch: Char): Boolean;
begin
  if FormulaDialect = fdOpen then Result := ch = '=' else Result := ch in ['0'..'9', '+', '-', '.', '@', '(', '#', '$'];
end;

procedure SetOFName(const name, ofName: string; returnsBool: Boolean);
var
  i: Integer;
begin
  for i := 0 to High(Funcs) do
    if Funcs[i].Name = name then
    begin
      Funcs[i].OFName := ofName;
      Funcs[i].Bool := returnsBool;
      exit;
    end;
  raise Exception.Create('no such function: ' + name);
end;

procedure RegisterOFFunc(const ofName: string; minArgs, maxArgs: Integer; proc: TFuncProc; returnsBool: Boolean);
begin
  RegisterFunc('OF:' + ofName, minArgs, maxArgs, -1, False, proc);
  SetOFName('OF:' + ofName, ofName, returnsBool);
end;

procedure SetRefFunc(const ofName: string; proc: TRefProc);
begin
  Funcs[FindOFFunc(ofName)].Ref := proc;
end;

function FindOFFunc(const ofName: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(Funcs) do
    if Funcs[i].OFName = ofName then exit(i);
  Result := -1;
end;

procedure SetFuncRangeArgs(const name: string; mask: Integer);
var
  i: Integer;
begin
  for i := 0 to High(Funcs) do
    if Funcs[i].Name = name then Funcs[i].RangeMask := mask;
end;

function FindFunc(const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(Funcs) do
    if Funcs[i].Name = name then exit(i);
  Result := -1;
end;

{ a call of a function whose result is a block of its own making }
function GivesBlock(node: TNode): Boolean;
begin
  Result := (node is TFuncNode) and (Pos(' ' + Funcs[TFuncNode(node).Def].OFName + ' ', ' SEQUENCE SORT SORTBY UNIQUE FILTER ' +
    'TRANSPOSE TEXTSPLIT VSTACK HSTACK TAKE DROP CHOOSECOLS CHOOSEROWS TOCOL TOROW MMULT MINVERSE MUNIT LINEST LOGEST ' +
    'TREND GROWTH FREQUENCY MODE.MULT WRAPROWS WRAPCOLS EXPAND XLOOKUP ANCHORARRAY MAP REDUCE SCAN BYROW BYCOL ' +
    'MAKEARRAY ') > 0);
end;

{ functions that take a whole array, not one element of it }
function TakesArrays(const ofName: string): Boolean;
const
  Names = ' SUM SUMSQ PRODUCT AVERAGE AVERAGEA MIN MINA MAX MAXA COUNT COUNTA MEDIAN MODE STDEV STDEVP STDEVA STDEV.S STDEV.P ' +
    'VAR VARP VARA VAR.S VAR.P RANK.AVG SUMSQ MAXIFS MINIFS CONCAT TEXTJOIN AND OR XOR LARGE SMALL MATCH XMATCH INDEX XLOOKUP VLOOKUP HLOOKUP LOOKUP NPV IRR CONCAT TEXTJOIN ' +
    'PERCENTILE QUARTILE PERCENTILE.INC QUARTILE.INC RANK RANK.EQ RANK.AVG ' +
    'AVERAGEIF SLOPE INTERCEPT CORREL PEARSON RSQ STEYX COVAR COVARIANCE.P COVARIANCE.S FORECAST FORECAST.LINEAR SUMX2MY2 SUMX2PY2 ' +
    'SUMXMY2 GEOMEAN HARMEAN AVEDEV DEVSQ TRIMMEAN MIRR ' +
    'Z.TEST ZTEST T.TEST TTEST F.TEST FTEST CHISQ.TEST CHITEST PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC PROB VARA VARPA ' +
    'STDEVA STDEVPA MULTINOMIAL SERIESSUM FVSCHEDULE MODE.SNGL MODE.MULT GCD LCM KURT SKEW SKEW.P ' +
    'NETWORKDAYS NETWORKDAYS.INTL WORKDAY WORKDAY.INTL QUARTILE.EXC PERCENTILE.EXC N ' +
    'FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT ';
begin
  Result := (ofName <> '') and (Pos(' ' + ofName + ' ', Names) > 0);
end;

{ a range that stands for the block Arrays[k] }
function RangeOfLent(k, rows, cols: Integer): TRangeNode;
begin
  Result := TRangeNode.Create;
  Result.A := TRefNode.Create;
  Result.B := TRefNode.Create;
  Result.A.Sheet := -(k + 1);
  Result.B.Sheet := -(k + 1);
  Result.A.Row := 1; Result.A.Col := 1;
  Result.B.Row := rows; Result.B.Col := cols;
end;

{ inside an array formula: when node is an expression over ranges, all its elements are worked out and a range standing
  for them is returned (the caller frees it and drops the array); nil when node is no such thing }
function Spread(node: TNode; src: TCellSource): TRangeNode;
var
  oldRow, oldCol, oldRows, oldCols, h, w, r, c, k: Integer;
  oldBad: Boolean;
  first: TValue;
begin
  Result := nil;
  if (node is TRangeNode) or (node is TRefNode) or (node is TNameNode) then exit;
  { (INDEX is worked out like any other: what it is given may be a calculation) }
  if (node is TFuncNode) and Assigned(Funcs[TFuncNode(node).Def].Ref) and (Funcs[TFuncNode(node).Def].OFName <> 'INDEX') then exit;
  if GivesBlock(node) then
  begin
    { worked out once, not once for every element }
    src.Capture := True;
    src.CapturedOk := False;
    first := node.Eval(src);
    src.Capture := False;
    if src.CapturedOk then
    begin
      src.CapturedOk := False;
      k := Length(src.Arrays);
      SetLength(src.Arrays, k + 1);
      src.Arrays[k] := src.Captured;
      exit(RangeOfLent(k, src.Captured.Rows, src.Captured.Cols));
    end;
  end;
  oldRow := src.ArrRow; oldCol := src.ArrCol; oldRows := src.ArrRows; oldCols := src.ArrCols; oldBad := src.ArrBad;
  try
    src.ArrRow := 0; src.ArrCol := 0; src.ArrRows := 0; src.ArrCols := 0; src.ArrBad := False;
    first := node.Eval(src);
    h := src.ArrRows;
    w := src.ArrCols;
    if src.ArrBad or (h < 1) or (w < 1) or (Int64(h) * w > 2000000) then exit;
    k := Length(src.Arrays);
    SetLength(src.Arrays, k + 1);
    src.Arrays[k].Rows := h;
    src.Arrays[k].Cols := w;
    SetLength(src.Arrays[k].V, h * w);
    for r := 0 to h - 1 do
      for c := 0 to w - 1 do
      begin
        src.ArrRow := r;
        src.ArrCol := c;
        if (r = 0) and (c = 0) then src.Arrays[k].V[0] := first
        else
        begin
          { (not into the array itself: an inner function may make it move) }
          first := node.Eval(src);
          src.Arrays[k].V[r * w + c] := first;
        end;
      end;
    Result := RangeOfLent(k, h, w);
  finally
    src.ArrRow := oldRow; src.ArrCol := oldCol; src.ArrRows := oldRows; src.ArrCols := oldCols; src.ArrBad := oldBad;
  end;
end;

{ a function of spans of sheets is the function of a range on each of those sheets }
function EvalSpans(f: TFuncNode; src: TCellSource): TValue;
const
  Takes = ' SUM AVERAGE AVERAGEA MIN MINA MAX MAXA COUNT COUNTA PRODUCT STDEV STDEVP STDEVA STDEVPA STDEV.S STDEV.P VAR VARP ' +
    'VARA VARPA VAR.S VAR.P MEDIAN MODE AND OR ';
var
  whole: TFuncNode;
  made: TList;
  i, k, n: Integer;
  ids: TSheetIds;
  span: TSpanNode;
  rg: TRangeNode;
  a, b: TRefNode;

  procedure Give(node: TNode);
  begin
    SetLength(whole.Args, n + 1);
    whole.Args[n] := node;
    Inc(n);
  end;

begin
  if (SheetDirectory = nil) or (Pos(' ' + Funcs[f.Def].OFName + ' ', Takes) = 0) then exit(ErrValue);
  whole := TFuncNode.Create;
  whole.Def := f.Def;
  made := TList.Create;
  n := 0;
  try
    for i := 0 to High(f.Args) do
    begin
      if not (f.Args[i] is TSpanNode) then begin Give(f.Args[i]); continue; end;
      span := TSpanNode(f.Args[i]);
      if (SheetDirectory.NameOf(span.First) = '') or (SheetDirectory.NameOf(span.Last) = '') then exit(ErrValueOf(ecRef));
      if span.Inner is TRangeNode then begin a := TRangeNode(span.Inner).A; b := TRangeNode(span.Inner).B; end
      else begin a := TRefNode(span.Inner); b := a; end;
      ids := SheetDirectory.Between(span.First, span.Last);
      for k := 0 to High(ids) do
      begin
        rg := TRangeNode.Create;
        made.Add(rg);
        rg.A := TRefNode.Create;
        made.Add(rg.A);
        rg.B := TRefNode.Create;
        made.Add(rg.B);
        rg.A.Sheet := ids[k]; rg.B.Sheet := ids[k];
        rg.A.Row := a.Row; rg.A.Col := a.Col;
        rg.B.Row := b.Row; rg.B.Col := b.Col;
        Give(rg);
      end;
    end;
    Result := whole.Eval(src);
  finally
    for i := 0 to made.Count - 1 do TObject(made[i]).Free;
    made.Free;
    whole.Free;
  end;
end;

function TFuncNode.Eval(src: TCellSource): TValue;
var
  old, i, held: Integer;
  given: TNodeArray;
  made: TRangeNode;
  inArray, written: Boolean;
begin
  for i := 0 to High(Args) do
    if Args[i] is TSpanNode then exit(EvalSpans(Self, src));
  old := src.Active;
  src.Active := 0;
  inArray := src.ArrayMode;
  written := False;
  Inc(src.Depth);
  { LOOKUP works out an expression over ranges by itself, without being entered as an array }
  if Funcs[Def].OFName = 'LOOKUP' then written := True;
  { ROWS and COLUMNS take an array written out too }
  if TakesArrays(Funcs[Def].OFName) or (Funcs[Def].OFName = 'ROWS') or (Funcs[Def].OFName = 'COLUMNS') then
    for i := 0 to High(Args) do
      if HasArray(Args[i]) then written := True;
  if (inArray and TakesArrays(Funcs[Def].OFName)) or written then
  begin
    held := Length(src.Arrays);
    SetLength(given, Length(Args));
    for i := 0 to High(Args) do
    begin
      given[i] := Args[i];
      if not WholeArg(Funcs[Def].OFName, i) then continue;
      made := nil;
      if Args[i] is TArrayNode then made := ArrayRange(TArrayNode(Args[i]), src)
      else if inArray or HasArray(Args[i]) or (Funcs[Def].OFName = 'LOOKUP') then
      begin
        src.ArrayMode := True;
        made := Spread(Args[i], src);
        src.ArrayMode := inArray;
      end;
      if made <> nil then given[i] := made;
    end;
    try
      Result := Funcs[Def].Proc(given, src);
    finally
      for i := 0 to High(given) do
        if given[i] <> Args[i] then
        begin
          made := TRangeNode(given[i]);
          made.A.Free;
          made.B.Free;
          made.Free;
        end;
      SetLength(src.Arrays, held);
    end;
  end
  else
    Result := Funcs[Def].Proc(Args, src);
  Dec(src.Depth);
  src.Active := old;
  if Funcs[Def].Bool and (FormulaDialect = fdOpen) and (Result.Kind = vkNum) then Result.IsBool := True;
end;

{ functions that OpenFormula does not have, or has otherwise: an .ods file marks them as Excel's }
function NeedsMicrosoft(const ofName: string): Boolean;
const
  Names = ' XLOOKUP IFS SWITCH MAXIFS MINIFS TEXTJOIN CONCAT STDEV.S STDEV.P VAR.S VAR.P PERCENTILE.INC QUARTILE.INC ' +
    'RANK.EQ RANK.AVG CEILING FLOOR CEILING.MATH FLOOR.MATH XMATCH TEXTBEFORE TEXTAFTER AGGREGATE PERCENTILE.EXC ' +
    'QUARTILE.EXC MODE.SNGL NORM.DIST NORM.S.DIST NORM.INV NORM.S.INV CONFIDENCE.NORM SKEW.P ' +
    'BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT ' +
    'FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT ANCHORARRAY LAMBDA MAP REDUCE SCAN BYROW BYCOL MAKEARRAY ISOMITTED ' +
    'SORT SORTBY UNIQUE FILTER SEQUENCE VSTACK HSTACK TAKE DROP CHOOSECOLS CHOOSEROWS TOCOL TOROW LET TEXTSPLIT EXPAND WRAPROWS WRAPCOLS VALUETOTEXT ARRAYTOTEXT ENCODEURL MODE.MULT CEILING.PRECISE FLOOR.PRECISE ISO.CEILING ' +
    'CHISQ.TEST CONFIDENCE.T ERF.PRECISE ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV ' +
    'F.INV.RT F.TEST GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST LOGNORM.DIST ' +
    'LOGNORM.INV NEGBINOM.DIST PERCENTRANK.EXC PERCENTRANK.INC POISSON.DIST ' +
    'T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST WEIBULL.DIST Z.TEST ';
begin
  Result := Pos(' ' + ofName + ' ', Names) > 0;
end;

function TFuncNode.ToText: string;
var
  i: Integer;
begin
  { the spilled block is written after its first cell: A1# }
  if (FormulaDialect = fdOpen) and not FileForm and (Funcs[Def].OFName = 'ANCHORARRAY') and (Args[0] is TRefNode) then
    exit(Args[0].ToText + '#');
  if (FormulaDialect = fdOpen) and (Funcs[Def].OFName <> '') then
  begin
    Result := Funcs[Def].OFName + '(';
    if FileForm and NeedsMicrosoft(Funcs[Def].OFName) then Result := 'COM.MICROSOFT.' + Result;
    { the names OpenDocument has of its own for these }
    if FileForm then
    begin
      if Pos(' ' + Funcs[Def].OFName + ' ', ' CHIDIST CHIINV FDIST FINV ') > 0 then Result := 'LEGACY.' + Result;
      if Funcs[Def].OFName = 'BINOM.DIST.RANGE' then Result := 'B(';
      if Funcs[Def].OFName = 'FORMULATEXT' then Result := 'FORMULA(';
    end;
    for i := 0 to High(Args) do
    begin
      if i > 0 then Result := Result + ';';
      Result := Result + Args[i].ToText;
    end;
    exit(Result + ')');
  end;
  Result := '@' + Funcs[Def].Name;
  if (Length(Args) = 0) and (Funcs[Def].MaxArgs = 0) then exit;
  Result := Result + '(';
  for i := 0 to High(Args) do
  begin
    if i > 0 then Result := Result + ',';
    Result := Result + Args[i].ToText;
  end;
  Result := Result + ')';
end;


procedure TCellSource.Bind(const name: string; sheet, r1, c1, r2, c2: Integer);
var
  n: Integer;
begin
  n := Length(Binds);
  SetLength(Binds, n + 1);
  Binds[n].Name := name;
  Binds[n].Sheet := sheet;
  Binds[n].R1 := r1;
  Binds[n].C1 := c1;
  Binds[n].R2 := r2;
  Binds[n].C2 := c2;
end;

function TCellSource.FindName(const name: string; out r1, c1, r2, c2: Integer): Boolean;
var
  i: Integer;
begin
  for i := High(Binds) downto 0 do
    if SameText(Binds[i].Name, name) then
    begin
      Active := Binds[i].Sheet;
      r1 := Binds[i].R1; c1 := Binds[i].C1; r2 := Binds[i].R2; c2 := Binds[i].C2;
      exit(True);
    end;
  Result := LookupName(name, r1, c1, r2, c2);
  if not Result then Result := FromFormula(name, r1, c1, r2, c2);
end;

function TCellSource.NamedFormula(const name: string): TFormula;
begin
  Result := nil;
end;

{ a name that stands for a formula: the cells it gives, or its value lent as a block of one }
function TCellSource.FromFormula(const name: string; out r1, c1, r2, c2: Integer): Boolean;
var
  f: TFormula;
  v: TValue;
  held, n, keptActive: Integer;
  keptArray: Boolean;
begin
  r1 := 1; c1 := 1; r2 := 1; c2 := 1;
  f := NamedFormula(name);
  if (f = nil) or (NameDepth >= 16) then exit(False);
  Inc(NameDepth);
  keptArray := ArrayMode;
  keptActive := Active;
  held := Length(Binds);
  try
    { a list written out, as in a name for {1,2,3} }
    if f.FRoot is TArrayNode then
    begin
      Result := True;
      with ArrayRange(TArrayNode(f.FRoot), Self) do
      begin
        Active := A.Sheet;
        r1 := A.Row; c1 := A.Col; r2 := B.Row; c2 := B.Col;
        A.Free; B.Free; Free;
      end;
      exit;
    end;
    ArrayMode := False;
    Active := 0;
    if f.Rect(Self, r1, c1, r2, c2) then exit(True);      { Active says which sheet }
    Active := 0;
    v := f.Eval(Self);
    { held until the formula that asked is done with it }
    n := Length(Arrays);
    SetLength(Arrays, n + 1);
    Arrays[n].Rows := 1;
    Arrays[n].Cols := 1;
    SetLength(Arrays[n].V, 1);
    Arrays[n].V[0] := v;
    Active := -(n + 1);
    r1 := 1; c1 := 1; r2 := 1; c2 := 1;
    Bind(name, Active, 1, 1, 1, 1);
    Result := True;
  finally
    ArrayMode := keptArray;
    Dec(NameDepth);
    if not Result then Active := keptActive;
  end;
end;

function TCellSource.SheetPosition(sheet: Integer; const name: string; out count: Integer): Integer;
begin
  count := 1;
  if name = '' then Result := 1 else Result := 0;
end;

function TCellSource.PivotData(r, c: Integer; const dataField: string; const fields, items: array of string): TValue;
begin
  Result := ErrValueOf(ecRef);
end;

function TCellSource.FormulaText(r, c: Integer): string;
begin
  Result := '';
end;

procedure TCellSource.Extent(out lastRow, lastCol: Integer);
begin
  lastRow := MaxRow;
  lastCol := MaxCol;
end;

function TCellSource.SpillGet(const key: string; out block: TArrayValues): Boolean;
begin
  block := Default(TArrayValues);
  Result := False;
end;

procedure TCellSource.SpillPut(const key: string; const block: TArrayValues);
begin
end;

function TCellSource.RowState(r: Integer): Integer;
begin
  Result := 0;
end;

function TCellSource.IsSubtotal(r, c: Integer): Boolean;
begin
  Result := False;
end;

procedure TRefCollector.AddCellOn(sheet, r, c: Integer);
begin
  AddCell(r, c);
end;

procedure TRefCollector.AddRangeOn(sheet, r1, c1, r2, c2: Integer);
begin
  AddRange(r1, c1, r2, c2);
end;

procedure TRefMapper.Resheet(var id: Integer);
begin
end;

function TRefMapper.NameText(const name: string): string;
begin
  Result := name;
end;

function TRefMapper.Applies(refSheet: Integer): Boolean;
begin
  if refSheet = 0 then refSheet := Home;
  Result := refSheet = Sheet;
end;

function TSheetDirectory.Between(first, last: Integer): TSheetIds;
begin
  SetLength(Result, 2);
  Result[0] := first;
  Result[1] := last;
  if first = last then SetLength(Result, 1);
end;

{ ---- spans of sheets ---- }

function TSpanNode.Eval(src: TCellSource): TValue;
begin
  Result := ErrValue;
end;

function SpanPrefix(first, last: Integer): string;
var
  n: string;
  i: Integer;
  plain: Boolean;
begin
  n := SheetDirectory.NameOf(first) + ':' + SheetDirectory.NameOf(last);
  plain := UpCase(n[1]) in ['A'..'Z', '_'];
  for i := 1 to Length(n) do
    if not (UpCase(n[i]) in ['A'..'Z', '0'..'9', '_', ':']) then plain := False;
  if plain then Result := n + '.' else Result := '''' + StringReplace(n, '''', '''''', [rfReplaceAll]) + '''.';
end;

function TSpanNode.ToText: string;
var
  a, b: TRefNode;
begin
  if (SheetDirectory = nil) or (SheetDirectory.NameOf(First) = '') or (SheetDirectory.NameOf(Last) = '') then exit(LostRef);
  if not FileForm then exit(SpanPrefix(First, Last) + Inner.ToText);
  if Inner is TRangeNode then begin a := TRangeNode(Inner).A; b := TRangeNode(Inner).B; end
  else begin a := TRefNode(Inner); b := a; end;
  Result := '[' + FilePrefix(First) + '.' + RefText(a.Row, a.Col, a.AbsRow, a.AbsCol) + ':' + FilePrefix(Last) + '.' +
    RefText(b.Row, b.Col, b.AbsRow, b.AbsCol) + ']';
end;

function TSpanNode.Mapped(m: TRefMapper): string;
begin
  { cells move along when a formula is copied; rows put into one sheet of a span leave it as it is }
  if (SheetDirectory <> nil) and (SheetDirectory.NameOf(First) <> '') and (SheetDirectory.NameOf(Last) <> '') and
     m.Applies(First) and m.Applies(Last) then
    Result := SpanPrefix(First, Last) + Inner.Mapped(m)
  else
    Result := ToText;
end;

procedure TSpanNode.Refs(c: TRefCollector);
var
  ids: TSheetIds;
  i: Integer;
begin
  if c is TSpanShrinker then
  begin
    TSpanShrinker(c).Shrink(First, Last);
    exit;
  end;
  if SheetDirectory = nil then exit;
  ids := SheetDirectory.Between(First, Last);
  for i := 0 to High(ids) do
    if Inner is TRangeNode then
      with TRangeNode(Inner) do c.AddRangeOn(ids[i], A.Row, A.Col, B.Row, B.Col)
    else
      with TRefNode(Inner) do c.AddRangeOn(ids[i], Row, Col, Row, Col);
end;

procedure TSpanNode.Emit(w: TRpnWriter);
begin
  w.PutFunc(32, 0, False);
end;

procedure TSpanShrinker.AddCell(r, c: Integer); begin end;
procedure TSpanShrinker.AddRange(r1, c1, r2, c2: Integer); begin end;
procedure TSpanShrinker.AddName(const name: string); begin end;
procedure TSpanShrinker.AddVolatile; begin end;
procedure TSpanShrinker.AddCellOn(sheet, r, c: Integer); begin end;
procedure TSpanShrinker.AddRangeOn(sheet, r1, c1, r2, c2: Integer); begin end;

procedure TSpanShrinker.Shrink(var first, last: Integer);

  function At(id: Integer): Integer;
  begin
    for Result := High(Order) downto 0 do
      if Order[Result] = id then exit;
    Result := -1;
  end;

var
  a, b: Integer;
begin
  if (first = last) or ((first <> Gone) and (last <> Gone)) then exit;
  a := At(first);
  b := At(last);
  if (a < 0) or (b < 0) then exit;
  if first = Gone then
  begin
    if b > a then first := Order[a + 1] else first := Order[a - 1];
  end
  else if a > b then last := Order[b + 1]
  else last := Order[b - 1];
  Changed := True;
end;

function DirectoryDates: Boolean;
begin
  Result := (SheetDirectory <> nil) and SheetDirectory.Date1904;
end;

function TSheetDirectory.FileSheet(id: Integer): string;
begin
  Result := '';
end;

{ Sheet. or 'Sheet name'. in front of a reference; '' for the own sheet }
function SheetPrefix(id: Integer): string;
var
  n: string;
  i: Integer;
  plain: Boolean;
begin
  if id = 0 then exit('');
  if SheetDirectory <> nil then n := SheetDirectory.NameOf(id) else n := '';
  if n = '' then exit('');
  plain := UpCase(n[1]) in ['A'..'Z', '_'];
  for i := 1 to Length(n) do
    if not (UpCase(n[i]) in ['A'..'Z', '0'..'9', '_']) then plain := False;
  if plain and not IsCellAddress(n) then Result := n + '.'
  else Result := '''' + StringReplace(n, '''', '''''', [rfReplaceAll]) + '''.';
end;

{ the sheet part of a reference as a file has it }
function FilePrefix(id: Integer): string;
begin
  Result := '';
  if (id <> 0) and (SheetDirectory <> nil) then Result := SheetDirectory.FileSheet(id);
  if Result <> '' then exit;
  Result := SheetPrefix(id);
  if Result <> '' then Result := '$' + Copy(Result, 1, Length(Result) - 1);
end;

function RefText(r, c: Integer; absR, absC: Boolean): string;
begin
  Result := '';
  if absC then Result := '$';
  Result := Result + ColText(c);
  if absR then Result := Result + '$';
  Result := Result + IntToStr(r);
end;

function TRefMapper.MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean;
var
  t: Integer;
begin
  Result := MapCell(r1, c1, absR1, absC1) and MapCell(r2, c2, absR2, absC2);
  if not Result then exit;
  if r1 > r2 then begin t := r1; r1 := r2; r2 := t; end;
  if c1 > c2 then begin t := c1; c1 := c2; c2 := t; end;
end;

function IsCellAddress(const s: string): Boolean;
var
  i, n, c, r: Integer;
begin
  Result := False;
  i := 1;
  c := 0;
  n := 0;
  while (i <= Length(s)) and (UpCase(s[i]) in ['A'..'Z']) do
  begin
    c := c * 26 + Ord(UpCase(s[i])) - 64;
    Inc(i);
    Inc(n);
  end;
  if (n < 1) or (n > MaxColLetters) or (i > Length(s)) then exit;
  r := 0;
  while (i <= Length(s)) and (s[i] in ['0'..'9']) do
  begin
    r := r * 10 + Ord(s[i]) - 48;
    Inc(i);
    if r > 9999999 then exit;
  end;
  Result := (i > Length(s)) and (c >= 1) and (c <= MaxCol) and (r >= 1) and (r <= MaxRow);
end;

function MaxNameLength: Integer;
begin
  if FormulaDialect = fdOpen then Result := 64 else Result := 15;
end;

function IsValidName(const s: string): Boolean;
var
  i: Integer;
begin
  Result := False;
  { a macro name: a backslash and one letter or digit, as in \A or \0 }
  if (Length(s) = 2) and (s[1] = '\') and (UpCase(s[2]) in ['A'..'Z', '0'..'9']) then exit(True);
  if (s = '') or (Length(s) > MaxNameLength) then exit;
  if not (UpCase(s[1]) in ['A'..'Z', '_']) then exit;
  for i := 2 to Length(s) do
    if not (UpCase(s[i]) in ['A'..'Z', '0'..'9', '_']) then exit;
  Result := not IsCellAddress(s);
end;

{ the block that reaches from one reference to another: both on one sheet }
function JoinedRange(j: TJoinNode; src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
var
  a1, b1, a2, b2, sheet: Integer;
begin
  Result := False;
  r1 := 0; c1 := 0; r2 := 0; c2 := 0;
  if not RectOf(j.Left, src, r1, c1, r2, c2) then exit;
  sheet := src.Active;
  if not RectOf(j.Right, src, a1, b1, a2, b2) then exit;
  if (sheet < 0) or (src.Active < 0) or ((src.Active <> 0) and (sheet <> 0) and (src.Active <> sheet)) then exit;
  if src.Active = 0 then src.Active := sheet;
  r1 := Min(r1, a1); c1 := Min(c1, b1);
  r2 := Max(r2, a2); c2 := Max(c2, b2);
  Result := True;
end;

{ the rectangle an argument stands for, if it is a range or a multi-cell name }
function RangeOf(node: TNode; src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
begin
  Result := False;
  src.Active := 0;
  if node is TRangeNode then
  begin
    src.Active := TRangeNode(node).A.Sheet;
    r1 := TRangeNode(node).A.Row; c1 := TRangeNode(node).A.Col;
    r2 := TRangeNode(node).B.Row; c2 := TRangeNode(node).B.Col;
    Result := True;
  end
  else if node is TNameNode then
    Result := src.FindName(TNameNode(node).Name, r1, c1, r2, c2)
  else if (node is TFuncNode) and Assigned(Funcs[TFuncNode(node).Def].Ref) then
    Result := Funcs[TFuncNode(node).Def].Ref(TFuncNode(node).Args, src, r1, c1, r2, c2)
  else if node is TJoinNode then
    Result := JoinedRange(TJoinNode(node), src, r1, c1, r2, c2);
end;

function IsCellRef(node: TNode): Boolean;
begin
  Result := node is TRefNode;
end;


function TCellSource.Remembered(const key: string): TObject;
begin
  Result := nil;
end;

function TCellSource.Remember(const key: string; what: TObject): Boolean;
begin
  Result := False;
end;

function TCellSource.SheetKey: Integer;
begin
  Result := Active;
end;

function IsPlainRange(node: TNode): Boolean;
begin
  Result := node is TRangeNode;
end;

function RectOf(node: TNode; src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
begin
  if node is TRefNode then
  begin
    src.Active := TRefNode(node).Sheet;
    r1 := TRefNode(node).Row; c1 := TRefNode(node).Col;
    r2 := r1; c2 := c1;
    exit(True);
  end;
  Result := RangeOf(node, src, r1, c1, r2, c2);
end;

{ ------------------------------------------------------------------ calls and joined ranges }

var
  LambdaNames: TStringList = nil;

procedure NoteLambdaName(const name: string);
begin
  if LambdaNames = nil then
  begin
    LambdaNames := TStringList.Create;
    LambdaNames.Sorted := True;
    LambdaNames.Duplicates := dupIgnore;
    LambdaNames.CaseSensitive := False;
  end;
  LambdaNames.Add(name);
end;

function LambdaNoted(const name: string): Boolean;
var
  i: Integer;
begin
  Result := (LambdaNames <> nil) and LambdaNames.Find(name, i);
end;

{ node itself, when it is a LAMBDA written out }
function LambdaNode(node: TNode): TFuncNode;
begin
  while node is TParenNode do node := TParenNode(node).Inner;
  if (node is TFuncNode) and (Funcs[TFuncNode(node).Def].OFName = 'LAMBDA') then Result := TFuncNode(node)
  else Result := nil;
end;

function TCellSource.LambdaNamed(const name: string): TObject;
var
  i: Integer;
  f: TFormula;
begin
  for i := High(Binds) downto 0 do
    if SameText(Binds[i].Name, name) then exit(Binds[i].Lambda);
  f := NamedFormula(name);
  if f = nil then exit(nil);
  Result := LambdaNode(f.FRoot);
end;

function TCellSource.SpillExtent(r, c: Integer; out rows, cols: Integer): Boolean;
begin
  rows := 0;
  cols := 0;
  Result := False;
end;

function LambdaParts(node: TNode; src: TCellSource; out def: TObject; out parts: TNodeArray): Boolean;
begin
  parts := nil;
  if node is TNameNode then def := src.LambdaNamed(TNameNode(node).Name)
  else def := LambdaNode(node);
  Result := def <> nil;
  if Result then parts := TFuncNode(def).Args;
end;

procedure TCallNode.Refs(c: TRefCollector);
var
  i: Integer;
begin
  if Target <> nil then Target.Refs(c) else c.AddName(Name);
  for i := 0 to High(Args) do Args[i].Refs(c);
end;

function TCallNode.Eval(src: TCellSource): TValue;
var
  def: TObject;
  parts: TNodeArray;
  found: Boolean;
begin
  if Target <> nil then found := LambdaParts(Target, src, def, parts)
  else
  begin
    def := src.LambdaNamed(Name);
    found := def <> nil;
    if found then parts := TFuncNode(def).Args;
  end;
  if not found or (LambdaCall = nil) then exit(ErrValueOf(ecName));
  Result := LambdaCall(parts, Args, src);
end;

function CallText(const head: string; const args: array of string): string;
var
  i: Integer;
begin
  Result := head + '(';
  for i := 0 to High(args) do
  begin
    if i > 0 then Result := Result + ';';
    Result := Result + args[i];
  end;
  Result := Result + ')';
end;

function TCallNode.ToText: string;
var
  texts: array of string;
  i: Integer;
begin
  SetLength(texts, Length(Args));
  for i := 0 to High(Args) do texts[i] := Args[i].ToText;
  if Target <> nil then Result := CallText(Target.ToText, texts) else Result := CallText(Name, texts);
end;

function TCallNode.Mapped(m: TRefMapper): string;
var
  texts: array of string;
  i: Integer;
begin
  SetLength(texts, Length(Args));
  for i := 0 to High(Args) do texts[i] := Args[i].Mapped(m);
  if Target <> nil then Result := CallText(Target.Mapped(m), texts) else Result := CallText(Name, texts);
end;

procedure TCallNode.Emit(w: TRpnWriter);
begin
  raise Exception.Create('LAMBDA has no place in a worksheet file');
end;

procedure TJoinNode.Refs(c: TRefCollector);
begin
  c.AddVolatile;               { the cells between are not named }
  Left.Refs(c);
  Right.Refs(c);
end;

function TJoinNode.Eval(src: TCellSource): TValue;
var
  r1, c1, r2, c2, old: Integer;
  cells: TRangeNode;
begin
  old := src.Active;
  src.Active := 0;
  if not JoinedRange(Self, src, r1, c1, r2, c2) then Result := ErrValueOf(ecRef)
  else if (r1 = r2) and (c1 = c2) then Result := src.CellValue(r1, c1)
  else if src.ArrayMode then
  begin
    cells := TRangeNode.Create;
    cells.A := TRefNode.Create;
    cells.B := TRefNode.Create;
    cells.A.Sheet := src.Active; cells.B.Sheet := src.Active;
    cells.A.Row := r1; cells.A.Col := c1; cells.B.Row := r2; cells.B.Col := c2;
    Result := cells.Eval(src);
    cells.A.Free;
    cells.B.Free;
    cells.Free;
  end
  else Result := ErrValue;
  src.Active := old;
end;

function TJoinNode.ToText: string;
begin
  Result := Left.ToText + ':' + Right.ToText;
end;

function TJoinNode.Mapped(m: TRefMapper): string;
begin
  Result := Left.Mapped(m) + ':' + Right.Mapped(m);
end;

procedure TJoinNode.Emit(w: TRpnWriter);
begin
  raise Exception.Create('a joined range has no place in a worksheet file');
end;

{ a number or truth value as the text & makes of it }
function TextOfNumber(const v: TValue): string;
begin
  if v.IsBool then
    if v.Num <> 0 then Result := 'TRUE' else Result := 'FALSE'
  else
    Result := NumToText(v.Num);
end;

function ArgNumber(node: TNode; src: TCellSource; out d: Double; out bad: TValue): Boolean;
var
  v: TValue;
begin
  d := 0;
  v := node.Eval(src);
  if v.Kind = vkErr then begin bad := v; exit(False); end;
  if v.Kind = vkNA then begin bad := NAValue; exit(False); end;
  { a function argument that is text (not a label cell) is an error }
  if (v.Kind = vkStr) and not v.IsLabel and (FormulaDialect <> fdOpen) then begin bad := ErrValue; exit(False); end;
  if not Numeric(v, d) then begin bad := ErrValue; exit(False); end;
  Result := True;
end;

function ArgString(node: TNode; src: TCellSource; out s: string; out bad: TValue): Boolean;
var
  v: TValue;
begin
  s := '';
  v := node.Eval(src);
  if v.Kind = vkErr then begin bad := v; exit(False); end;
  if v.Kind = vkNA then begin bad := NAValue; exit(False); end;
  if v.Kind = vkStr then begin s := v.Str; exit(True); end;
  if v.IsEmpty then exit(True);
  if (FormulaDialect = fdOpen) and (v.Kind = vkNum) then
  begin
    s := TextOfNumber(v);
    exit(True);
  end;
  bad := ErrValue;
  Result := False;
end;

function TNameNode.Eval(src: TCellSource): TValue;
var
  r1, c1, r2, c2, old: Integer;
  cells: TRangeNode;
begin
  old := src.Active;
  src.Active := 0;
  if not src.FindName(Name, r1, c1, r2, c2) then Result := ErrValueOf(ecName)
  else if (r1 = r2) and (c1 = c2) then
    Result := src.CellValue(r1, c1)
  else if src.ArrayMode then
  begin
    cells := TRangeNode.Create;
    cells.A := TRefNode.Create;
    cells.B := TRefNode.Create;
    cells.A.Sheet := src.Active; cells.B.Sheet := src.Active;
    cells.A.Row := r1; cells.A.Col := c1; cells.B.Row := r2; cells.B.Col := c2;
    Result := cells.Eval(src);
    cells.A.Free;
    cells.B.Free;
    cells.Free;
  end
  else
    Result := ErrValue;
  src.Active := old;
end;

function TNameNode.ToText: string;
begin
  Result := Name;
end;

procedure TNode.Refs(c: TRefCollector);
begin
end;

function TFormula.FileText: string;
var
  old: Boolean;
  oldD: TFormulaDialect;
begin
  old := FileForm;
  oldD := FormulaDialect;
  FileForm := True;
  FormulaDialect := fdOpen;
  try
    Result := '=' + FRoot.ToText;
  finally
    FileForm := old;
    FormulaDialect := oldD;
  end;
end;

function TFormula.Reference(src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
begin
  r1 := 0; c1 := 0; r2 := 0; c2 := 0;
  Result := ((FRoot is TRefNode) or (FRoot is TRangeNode) or (FRoot is TNameNode)) and RectOf(FRoot, src, r1, c1, r2, c2);
end;

function TFormula.ArrayParts(out rows, cols, row, col: Integer; out text, fileText_: string): Boolean;
var
  f: TFuncNode;
  old: Boolean;
  oldD: TFormulaDialect;
begin
  rows := 1; cols := 1; row := 0; col := 0; text := ''; fileText_ := '';
  if not (FRoot is TFuncNode) then exit(False);
  f := TFuncNode(FRoot);
  if (Funcs[f.Def].OFName <> 'ARRAYFORMULA') and (Funcs[f.Def].OFName <> 'SPILLFORMULA') then exit(False);
  if Length(f.Args) = 5 then
  begin
    rows := StrToIntDef(f.Args[1].ToText, 1);
    cols := StrToIntDef(f.Args[2].ToText, 1);
    row := StrToIntDef(f.Args[3].ToText, 0);
    col := StrToIntDef(f.Args[4].ToText, 0);
  end;
  text := f.Args[0].ToText;
  old := FileForm;
  oldD := FormulaDialect;
  FileForm := True;
  FormulaDialect := fdOpen;
  try
    fileText_ := f.Args[0].ToText;
  finally
    FileForm := old;
    FormulaDialect := oldD;
  end;
  Result := True;
end;

function TFormula.IsSpill: Boolean;
begin
  Result := (FRoot is TFuncNode) and (Funcs[TFuncNode(FRoot).Def].OFName = 'SPILLFORMULA');
end;

function TFormula.CanSpill: Boolean;
begin
  Result := GivesBlock(FRoot) or (FRoot is TCallNode) or (((FRoot is TBinaryNode) or (FRoot is TUnaryNode) or (FRoot is TParenNode)) and HasArray(FRoot));
end;

procedure TFormula.SpillSize(src: TCellSource; out rows, cols: Integer);
var
  e: TNode;
  wasArray, wasBad: Boolean;
  wasRow, wasCol, wasRows, wasCols, wasWant: Integer;
begin
  rows := 1; cols := 1;
  if not IsSpill then exit;
  e := TFuncNode(FRoot).Args[0];
  wasArray := src.ArrayMode; wasBad := src.ArrBad; wasWant := src.WantDepth;
  wasRow := src.ArrRow; wasCol := src.ArrCol; wasRows := src.ArrRows; wasCols := src.ArrCols;
  try
    src.ArrBad := False;
    src.ArrRow := 0; src.ArrCol := 0; src.ArrRows := 0; src.ArrCols := 0;
    src.GotOk := False;
    if GivesBlock(e) then
    begin
      src.ArrayMode := False;
      src.WantDepth := src.Depth + 1;
      e.Eval(src);
      if src.GotOk then begin rows := src.Got.Rows; cols := src.Got.Cols; end;
    end
    else
    begin
      src.ArrayMode := True;
      e.Eval(src);
      if src.ArrRows > 1 then rows := src.ArrRows;
      if src.ArrCols > 1 then cols := src.ArrCols;
    end;
  finally
    src.WantDepth := wasWant; src.GotOk := False;
    src.ArrayMode := wasArray; src.ArrBad := wasBad;
    src.ArrRow := wasRow; src.ArrCol := wasCol; src.ArrRows := wasRows; src.ArrCols := wasCols;
  end;
end;

function TFormula.Refresh: string;
begin
  FText := FRoot.ToText;
  if FormulaDialect = fdOpen then FText := '=' + FText;
  Result := FText;
end;

procedure TFormula.CollectRefs(c: TRefCollector);
begin
  if FRoot <> nil then FRoot.Refs(c);
end;

procedure TRefNode.Refs(c: TRefCollector);
begin
  c.AddCellOn(Sheet, Row, Col);
end;

procedure TRangeNode.Refs(c: TRefCollector);
begin
  c.AddRangeOn(A.Sheet, A.Row, A.Col, B.Row, B.Col);
end;

procedure TNameNode.Refs(c: TRefCollector);
begin
  c.AddName(Name);
end;

procedure TParenNode.Refs(c: TRefCollector);
begin
  Inner.Refs(c);
end;

procedure TUnaryNode.Refs(c: TRefCollector);
begin
  Operand.Refs(c);
end;

procedure TBinaryNode.Refs(c: TRefCollector);
begin
  Left.Refs(c);
  Right.Refs(c);
end;

procedure TFuncNode.Refs(c: TRefCollector);
var
  i: Integer;
  n: string;
begin
  n := UpperCase(FuncName(Def));
  if Copy(n, 1, 3) = 'OF:' then Delete(n, 1, 3);
  if (n = 'NOW') or (n = 'TODAY') or (n = 'RAND') or (n = 'RANDBETWEEN') or (n = 'CELLPOINTER') or (n = 'CELL') or
     (n = 'OFFSET') or (n = 'INDIRECT') or (n = 'ANCHORARRAY') or (n = 'SUBTOTAL') or (n = 'GETPIVOTDATA') then c.AddVolatile;   { hiding rows changes a subtotal }
  { OFFSET counts from its reference without reading it: the cell may well be its own, or one that depends on it }
  i := 0;
  if (n = 'OFFSET') and (Length(Args) > 0) and ((Args[0] is TRefNode) or (Args[0] is TRangeNode)) then i := 1;
  for i := i to High(Args) do Args[i].Refs(c);
end;

function TNameNode.Mapped(m: TRefMapper): string;
begin
  Result := m.NameText(Name);
end;

function TNumNode.Mapped(m: TRefMapper): string;
begin
  Result := ToText;
end;

function TStrNode.Mapped(m: TRefMapper): string;
begin
  Result := ToText;
end;

function TRefNode.Mapped(m: TRefMapper): string;
var
  r, c, on_: Integer;
begin
  if (not m.Applies(Sheet)) or ((Sheet <> 0) and (SheetPrefix(Sheet) = '')) then exit(ToText);
  r := Row;
  c := Col;
  if not m.MapCell(r, c, AbsRow, AbsCol) then exit(LostRef);
  on_ := Sheet;
  m.Resheet(on_);
  Result := SheetPrefix(on_) + RefText(r, c, AbsRow, AbsCol);
end;

function TRangeNode.Mapped(m: TRefMapper): string;
var
  r1, c1, r2, c2, on_: Integer;
  s: string;
begin
  if (not m.Applies(A.Sheet)) or ((A.Sheet <> 0) and (SheetPrefix(A.Sheet) = '')) then exit(ToText);
  r1 := A.Row; c1 := A.Col; r2 := B.Row; c2 := B.Col;
  if (FormulaDialect = fdOpen) and (((m.Along = 1) and (r1 = 1) and (r2 = MaxRow)) or ((m.Along = 2) and (c1 = 1) and (c2 = MaxCol))) then
    exit(ToText);
  if not m.MapRange(r1, c1, r2, c2, A.AbsRow, A.AbsCol, B.AbsRow, B.AbsCol) then exit(LostRef);
  on_ := A.Sheet;
  m.Resheet(on_);
  s := LinesText(r1, c1, r2, c2, A.AbsRow, A.AbsCol, B.AbsRow, B.AbsCol);
  if s <> '' then exit(SheetPrefix(on_) + s);
  Result := SheetPrefix(on_) + RefText(r1, c1, A.AbsRow, A.AbsCol);
  if FormulaDialect = fdOpen then Result := Result + ':' else Result := Result + '..';
  Result := Result + RefText(r2, c2, B.AbsRow, B.AbsCol);
end;

function TParenNode.Mapped(m: TRefMapper): string;
begin
  Result := '(' + Inner.Mapped(m) + ')';
end;

function TUnaryNode.Mapped(m: TRefMapper): string;
begin
  if Op = '%' then exit(Operand.Mapped(m) + '%');
  Result := Op + Operand.Mapped(m);
end;

function TBinaryNode.Mapped(m: TRefMapper): string;
begin
  Result := Left.Mapped(m) + Op + Right.Mapped(m);
end;

function TFuncNode.Mapped(m: TRefMapper): string;
var
  i: Integer;
begin
  if (FormulaDialect = fdOpen) and not FileForm and (Funcs[Def].OFName = 'ANCHORARRAY') and (Args[0] is TRefNode) then
  begin
    Result := Args[0].Mapped(m);
    if Pos('#', Result) = 0 then Result := Result + '#';       { (a lost reference stays as it is) }
    exit;
  end;
  if (FormulaDialect = fdOpen) and (Funcs[Def].OFName <> '') then
  begin
    Result := Funcs[Def].OFName + '(';
    for i := 0 to High(Args) do
    begin
      if i > 0 then Result := Result + ';';
      Result := Result + Args[i].Mapped(m);
    end;
    exit(Result + ')');
  end;
  Result := '@' + Funcs[Def].Name;
  if (Length(Args) = 0) and (Funcs[Def].MaxArgs = 0) then exit;
  Result := Result + '(';
  for i := 0 to High(Args) do
  begin
    if i > 0 then Result := Result + ',';
    Result := Result + Args[i].Mapped(m);
  end;
  Result := Result + ')';
end;


{ ------------------------------------------------------------------ emit }

function BinaryOpcode(const op: string): Integer;
begin
  if op = '+' then Result := 9
  else if op = '-' then Result := 10
  else if op = '*' then Result := 11
  else if op = '/' then Result := 12
  else if op = '^' then Result := 13
  else if op = '=' then Result := 14
  else if op = '<>' then Result := 15
  else if op = '<=' then Result := 16
  else if op = '>=' then Result := 17
  else if op = '<' then Result := 18
  else if op = '>' then Result := 19
  else if op = '#AND#' then Result := 20
  else if op = '#OR#' then Result := 21
  else if op = '&' then Result := 24
  else Result := 0;
end;

procedure TNumNode.Emit(w: TRpnWriter);
begin
  w.PutNumber(Value);
end;

procedure TStrNode.Emit(w: TRpnWriter);
begin
  w.PutString(Value);
end;

procedure TRefNode.Emit(w: TRpnWriter);
begin
  if Sheet <> 0 then begin w.PutFunc(32, 0, False); exit; end;       { another sheet: not in a worksheet file }
  w.PutRef(Row, Col, AbsRow, AbsCol);
end;

procedure TRangeNode.Emit(w: TRpnWriter);
begin
  if A.Sheet <> 0 then begin w.PutFunc(32, 0, False); exit; end;
  w.PutRange(A.Row, A.Col, B.Row, B.Col, A.AbsRow, A.AbsCol, B.AbsRow, B.AbsCol);
end;

procedure TNameNode.Emit(w: TRpnWriter);
var
  r1, c1, r2, c2: Integer;
begin
  if not w.ResolveName(Name, r1, c1, r2, c2) then
    w.PutFunc(32, 0, False)                 { undefined name: @ERR }
  else if (r1 = r2) and (c1 = c2) then
    w.PutRef(r1, c1, True, True)
  else
    w.PutRange(r1, c1, r2, c2, True, True, True, True);
end;

procedure TParenNode.Emit(w: TRpnWriter);
begin
  Inner.Emit(w);
  w.PutParen;
end;

procedure TUnaryNode.Emit(w: TRpnWriter);
begin
  Operand.Emit(w);
  if Op = '%' then
  begin
    w.PutNumber(100);
    w.PutOp(BinaryOpcode('/'));
    exit;
  end;
  if Elide then exit;
  if Op = '-' then w.PutOp(8)
  else if Op = '+' then w.PutOp(23)
  else w.PutOp(22);
end;

procedure TBinaryNode.Emit(w: TRpnWriter);
begin
  Left.Emit(w);
  Right.Emit(w);
  w.PutOp(BinaryOpcode(Op));
end;

{ a single cell where a range is expected goes into the file as a range of one }
procedure EmitAsRange(n: TNode; w: TRpnWriter);
var
  r1, c1, r2, c2: Integer;
begin
  if n is TRefNode then
    w.PutRange(TRefNode(n).Row, TRefNode(n).Col, TRefNode(n).Row, TRefNode(n).Col,
               TRefNode(n).AbsRow, TRefNode(n).AbsCol, TRefNode(n).AbsRow, TRefNode(n).AbsCol)
  else if (n is TNameNode) and w.ResolveName(TNameNode(n).Name, r1, c1, r2, c2) then
    w.PutRange(r1, c1, r2, c2, True, True, True, True)
  else
    n.Emit(w);
end;

procedure TFuncNode.Emit(w: TRpnWriter);
var
  i: Integer;
begin
  if Funcs[Def].Opcode < 0 then begin w.PutFunc(32, 0, False); exit; end;     { no counterpart in a worksheet file }
  for i := 0 to High(Args) do
    if ((Funcs[Def].RangeMask shr i) and 1) <> 0 then
      EmitAsRange(Args[i], w)
    else
      Args[i].Emit(w);
  w.PutFunc(Funcs[Def].Opcode, Length(Args), Funcs[Def].IsList);
end;

procedure TFormula.Emit(w: TRpnWriter);
var
  lead: TNode;
begin
  { a formula typed +A1*2 is stored without the leading +, which only marks
    "this is a formula" }
  lead := FRoot;
  while lead is TBinaryNode do lead := TBinaryNode(lead).Left;
  if (lead is TUnaryNode) and (TUnaryNode(lead).Op = '+') then TUnaryNode(lead).Elide := True;
  try
    FRoot.Emit(w);
  finally
    if (lead is TUnaryNode) then TUnaryNode(lead).Elide := False;
  end;
end;

function FuncCount: Integer;
begin
  Result := Length(Funcs);
end;

function FuncIndexByOpcode(opcode: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(Funcs) do
    if Funcs[i].Opcode = opcode then exit(i);
  Result := -1;
end;

function FuncName(i: Integer): string;
begin
  Result := Funcs[i].Name;
end;

function FuncOFName(i: Integer): string;
begin
  Result := Funcs[i].OFName;
end;

function FuncOpcode(i: Integer): Integer;
begin
  Result := Funcs[i].Opcode;
end;

function FuncMinArgs(i: Integer): Integer;
begin
  Result := Funcs[i].MinArgs;
end;

function FuncMaxArgs(i: Integer): Integer;
begin
  Result := Funcs[i].MaxArgs;
end;

function FuncIsList(i: Integer): Boolean;
begin
  Result := Funcs[i].IsList;
end;

function FuncImplemented(i: Integer): Boolean;
begin
  Result := Assigned(Funcs[i].Proc);
end;

{ ------------------------------------------------------------------ parser }

type
  TParser = class
  private
    S: string;
    P: Integer;
    Pool: TList;
    procedure Fail(pos: Integer);
    function New(n: TNode): TNode;
    procedure SkipWs;
    function Peek: Char;
    function LookingAt(const w: string): Boolean;      { case-insensitive, at P }
    function TryRef(out ref: TRefNode): Boolean;
    function TrySheet(out id: Integer): Boolean;
    function ParseNumber: TNode;
    function ParseString: TNode;
    function ParseFunc: TNode;
    function ParseName: TNode;
    function ParseOperand: TNode;
    function ParseOr: TNode;
    function ParseNot: TNode;
    function ParseCmp: TNode;
    function ParseAdd: TNode;
    function ParseMul: TNode;
    function ParseUnary: TNode;
    function ParsePow: TNode;
    function ParsePowOperand: TNode;
    function Binary(const op: string; l, r: TNode): TNode;
  public
    constructor Create(const text: string; aPool: TList);
    function Parse: TNode;
  end;

constructor TParser.Create(const text: string; aPool: TList);
begin
  inherited Create;
  S := text;
  P := 1;
  Pool := aPool;
end;

procedure TParser.Fail(pos: Integer);
var
  e: EFormula;
begin
  e := EFormula.Create('invalid formula');
  e.Pos := pos;
  raise e;
end;

function TParser.New(n: TNode): TNode;
begin
  Pool.Add(n);
  Result := n;
end;

procedure TParser.SkipWs;
begin
  while (P <= Length(S)) and (S[P] in [' ', #9, #10, #13]) do Inc(P);
end;

function TParser.Peek: Char;
begin
  SkipWs;
  if P <= Length(S) then Result := S[P] else Result := #0;
end;

function TParser.LookingAt(const w: string): Boolean;
begin
  SkipWs;
  Result := UpperCase(Copy(S, P, Length(w))) = w;
end;

function TParser.Binary(const op: string; l, r: TNode): TNode;
var
  b: TBinaryNode;
begin
  b := TBinaryNode.Create;
  New(b);
  b.Op := op;
  b.Left := l;
  b.Right := r;
  Result := b;
end;

{ [$]LL[$]ddd with no letters or digits following }
function TParser.TryRef(out ref: TRefNode): Boolean;
var
  q, c, r: Integer;
  ac, ar: Boolean;
  n: Integer;
begin
  Result := False;
  ref := nil;
  q := P;
  ac := (q <= Length(S)) and (S[q] = '$');
  if ac then Inc(q);
  c := 0;
  n := 0;
  while (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z']) do
  begin
    c := c * 26 + Ord(UpCase(S[q])) - 64;
    Inc(q);
    Inc(n);
  end;
  if (n < 1) or (n > MaxColLetters) then exit;
  ar := (q <= Length(S)) and (S[q] = '$');
  if ar then Inc(q);
  r := 0;
  n := 0;
  while (q <= Length(S)) and (S[q] in ['0'..'9']) do
  begin
    r := r * 10 + Ord(S[q]) - 48;
    Inc(q);
    Inc(n);
    if n > MaxRowDigits then exit;
  end;
  if (n < 1) or (c < 1) or (c > MaxCol) or (r < 1) or (r > MaxRow) then exit;
  if (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9', '_']) then exit;
  ref := TRefNode.Create;
  New(ref);
  ref.Row := r;
  ref.Col := c;
  ref.AbsRow := ar;
  ref.AbsCol := ac;
  P := q;
  Result := True;
end;

function PercentDecode(const s: string): string;
var
  i: Integer;
begin
  Result := '';
  i := 1;
  while i <= Length(s) do
  begin
    if (s[i] = '%') and (i + 2 <= Length(s)) and (StrToIntDef('$' + Copy(s, i + 1, 2), -1) >= 0) then
    begin
      Result := Result + Chr(StrToInt('$' + Copy(s, i + 1, 2)));
      Inc(i, 3);
      continue;
    end;
    Result := Result + s[i];
    Inc(i);
  end;
end;

{ Name. or 'Name'. or $Name. in front of a reference, when it names a sheet }
function TParser.TrySheet(out id: Integer): Boolean;
var
  q, st: Integer;
  n, path: string;
begin
  Result := False;
  id := 0;
  if SheetDirectory = nil then exit;
  q := P;
  if (q <= Length(S)) and (S[q] = '$') then Inc(q);
  if q > Length(S) then exit;
  if S[q] = '''' then
  begin
    Inc(q);
    n := '';
    while q <= Length(S) do
    begin
      if S[q] = '''' then
      begin
        if (q < Length(S)) and (S[q + 1] = '''') then begin n := n + ''''; Inc(q, 2); continue; end;
        break;
      end;
      n := n + S[q];
      Inc(q);
    end;
    if (q > Length(S)) or (S[q] <> '''') then exit;
    Inc(q);
    { 'file:///dir/x.ods'#$Sheet. as .ods files name another file's sheet }
    if (q < Length(S)) and (S[q] = '#') then
    begin
      path := n;
      if Copy(path, 1, 7) = 'file://' then Delete(path, 1, 7);
      path := PercentDecode(path);
      Inc(q);
      if S[q] = '$' then Inc(q);
      n := '';
      if (q <= Length(S)) and (S[q] = '''') then
      begin
        Inc(q);
        while q <= Length(S) do
        begin
          if S[q] = '''' then
          begin
            if (q < Length(S)) and (S[q + 1] = '''') then begin n := n + ''''; Inc(q, 2); continue; end;
            Inc(q);
            break;
          end;
          n := n + S[q];
          Inc(q);
        end;
      end
      else
        while (q <= Length(S)) and (S[q] <> '.') do begin n := n + S[q]; Inc(q); end;
      n := '[' + path + ']' + n;
    end;
  end
  else
  begin
    st := q;
    if not (UpCase(S[q]) in ['A'..'Z', '_']) then exit;
    while (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9', '_']) do Inc(q);
    n := Copy(S, st, q - st);
  end;
  if (q >= Length(S)) or (S[q] <> '.') or (S[q + 1] = '.') then exit;
  id := SheetDirectory.IdOf(n);
  if id = 0 then exit;
  P := q + 1;
  Result := True;
end;

function TParser.ParseNumber: TNode;
var
  q: Integer;
  d: Double;
  n: TNumNode;
  code: Integer;
begin
  q := P;
  while (q <= Length(S)) and (S[q] in ['0'..'9']) do Inc(q);
  if (q <= Length(S)) and (S[q] = '.') and not ((q < Length(S)) and (S[q + 1] = '.')) then
  begin
    Inc(q);
    while (q <= Length(S)) and (S[q] in ['0'..'9']) do Inc(q);
  end;
  if (q <= Length(S)) and (UpCase(S[q]) = 'E') then
  begin
    Inc(q);
    if (q <= Length(S)) and (S[q] in ['+', '-']) then Inc(q);
    if not ((q <= Length(S)) and (S[q] in ['0'..'9'])) then Fail(q);
    while (q <= Length(S)) and (S[q] in ['0'..'9']) do Inc(q);
  end;
  Val(Copy(S, P, q - P), d, code);
  if code <> 0 then Fail(P);
  n := TNumNode.Create;
  New(n);
  n.Value := d;
  P := q;
  Result := n;
end;

function TParser.ParseString: TNode;
var
  q: Integer;
  n: TStrNode;
begin
  q := P + 1;
  while (q <= Length(S)) and (S[q] <> '"') do Inc(q);
  if q > Length(S) then Fail(P);
  n := TStrNode.Create;
  New(n);
  n.Value := Copy(S, P + 1, q - P - 1);
  P := q + 1;
  Result := n;
end;

function TParser.ParseFunc: TNode;
var
  q, idx, start: Integer;
  name: string;
  f: TFuncNode;
  arg: TNode;
begin
  start := P;
  Inc(P);                                  { the @ }
  q := P;
  if (q <= Length(S)) and (S[q] = '@') then
    Inc(q)                                 { @@ }
  else
    while (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9']) do Inc(q);
  name := UpperCase(Copy(S, P, q - P));
  idx := FindFunc(name);
  if idx < 0 then Fail(start);
  P := q;
  f := TFuncNode.Create;
  New(f);
  f.Def := idx;
  if Peek = '(' then
  begin
    Inc(P);
    if Peek = ')' then
      Inc(P)
    else
      repeat
        arg := ParseOr;
        SetLength(f.Args, Length(f.Args) + 1);
        f.Args[High(f.Args)] := arg;
        if (Peek = ',') or (Peek = ';') then
          Inc(P)
        else if Peek = ')' then
        begin
          Inc(P);
          break;
        end
        else
          Fail(P);
      until False;
  end;
  if (Length(f.Args) < Funcs[idx].MinArgs) or (Length(f.Args) > Funcs[idx].MaxArgs) then
    Fail(start);
  Result := f;
end;

function TParser.ParseName: TNode;
var
  q: Integer;
  n: TNameNode;
begin
  q := P;
  while (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9', '_']) do Inc(q);
  if not IsValidName(Copy(S, P, q - P)) then Fail(P);
  n := TNameNode.Create;
  New(n);
  n.Name := UpperCase(Copy(S, P, q - P));
  P := q;
  Result := n;
end;

function TParser.ParseOperand: TNode;
var
  ref, ref2: TRefNode;
  rg: TRangeNode;
  paren: TParenNode;
  q, t: Integer;
  r, c: Integer;
  sid, sid2: Integer;
begin
  SkipWs;
  if P > Length(S) then Fail(P);
  case S[P] of
    '0'..'9': Result := ParseNumber;
    '.':
      if (P < Length(S)) and (S[P + 1] in ['0'..'9']) then Result := ParseNumber
      else Fail(P);
    '"': Result := ParseString;
    '@': Result := ParseFunc;
    '(':
      begin
        Inc(P);
        paren := TParenNode.Create;
        New(paren);
        paren.Inner := ParseOr;
        if Peek <> ')' then Fail(P);
        Inc(P);
        Result := paren;
      end;
    '_':
      Result := ParseName;
    '$', 'A'..'Z', 'a'..'z', '''':
      begin
        sid := 0;
        q := P;
        if not TrySheet(sid) and (S[P] = '''') then Fail(P);
        if not TryRef(ref) then
        begin
          if sid <> 0 then Fail(q);
          if S[P] = '$' then Fail(P);
          Result := ParseName;
          exit;
        end;
        ref.Sheet := sid;
        { range: ref..ref or ref.ref }
        q := P;
        if (q <= Length(S)) and (S[q] = '.') then
        begin
          Inc(q);
          if (q <= Length(S)) and (S[q] = '.') then Inc(q);
          t := P;
          P := q;
          if (sid <> 0) and TrySheet(sid2) and (sid2 <> sid) then Fail(q);
          if TryRef(ref2) then
          begin
            ref2.Sheet := sid;
            rg := TRangeNode.Create;
            New(rg);
            { normalise corners }
            r := ref.Row; c := ref.Col;
            if ref2.Row < r then begin ref.Row := ref2.Row; ref2.Row := r; end;
            if ref2.Col < c then begin ref.Col := ref2.Col; ref2.Col := c; end;
            rg.A := ref;
            rg.B := ref2;
            Result := rg;
            exit;
          end;
          P := t;
        end;
        Result := ref;
      end;
  else
    Fail(P);
  end;
end;

function TParser.ParsePowOperand: TNode;
var
  u: TUnaryNode;
begin
  if (Peek = '+') or (Peek = '-') then
  begin
    u := TUnaryNode.Create;
    New(u);
    u.Op := S[P];
    Inc(P);
    u.Operand := ParsePowOperand();
    Result := u;
  end
  else
    Result := ParseOperand;
end;

function TParser.ParsePow: TNode;
begin
  Result := ParseOperand;
  while Peek = '^' do
  begin
    Inc(P);
    Result := Binary('^', Result, ParsePowOperand);
  end;
end;

function TParser.ParseUnary: TNode;
var
  u: TUnaryNode;
begin
  if (Peek = '+') or (Peek = '-') then
  begin
    u := TUnaryNode.Create;
    New(u);
    u.Op := S[P];
    Inc(P);
    u.Operand := ParseUnary();
    Result := u;
  end
  else
    Result := ParsePow;
end;

function TParser.ParseMul: TNode;
var
  op: Char;
begin
  Result := ParseUnary;
  while (Peek = '*') or (Peek = '/') do
  begin
    op := S[P];
    Inc(P);
    Result := Binary(op, Result, ParseUnary);
  end;
end;

function TParser.ParseAdd: TNode;
var
  op: Char;
begin
  Result := ParseMul;
  while (Peek = '+') or (Peek = '-') or (Peek = '&') do
  begin
    op := S[P];
    Inc(P);
    Result := Binary(op, Result, ParseMul);
  end;
end;

function TParser.ParseCmp: TNode;
var
  op: string;
begin
  Result := ParseAdd;
  repeat
    SkipWs;
    op := '';
    if LookingAt('<=') or LookingAt('>=') or LookingAt('<>') then op := Copy(S, P, 2)
    else if (Peek = '<') or (Peek = '>') or (Peek = '=') then op := S[P];
    if op = '' then break;
    Inc(P, Length(op));
    Result := Binary(op, Result, ParseAdd);
  until False;
end;

function TParser.ParseNot: TNode;
var
  u: TUnaryNode;
begin
  if LookingAt('#NOT#') then
  begin
    Inc(P, 5);
    u := TUnaryNode.Create;
    New(u);
    u.Op := '#NOT#';
    u.Operand := ParseNot();
    Result := u;
  end
  else
    Result := ParseCmp;
end;

function TParser.ParseOr: TNode;
begin
  Result := ParseNot;
  repeat
    if LookingAt('#AND#') then
    begin
      Inc(P, 5);
      Result := Binary('#AND#', Result, ParseNot);
    end
    else if LookingAt('#OR#') then
    begin
      Inc(P, 4);
      Result := Binary('#OR#', Result, ParseNot);
    end
    else
      break;
  until False;
end;

function TParser.Parse: TNode;
begin
  Result := ParseOr;
  SkipWs;
  if P <= Length(S) then Fail(P);
end;

{ ------------------------------------------------------------------ TFormula }

constructor TFormula.Create;
begin
  inherited Create;
  FPool := TList.Create;
end;

destructor TFormula.Destroy;
var
  i: Integer;
begin
  for i := 0 to FPool.Count - 1 do TObject(FPool[i]).Free;
  FPool.Free;
  inherited Destroy;
end;

function TFormula.Eval(src: TCellSource): TValue;
var
  binds, arrays: Integer;
begin
  binds := Length(src.Binds);
  arrays := Length(src.Arrays);
  try
    Result := FRoot.Eval(src);
  finally
    { what named formulas lent while this one was worked out }
    SetLength(src.Binds, binds);
    SetLength(src.Arrays, arrays);
  end;
end;

function TFormula.Rect(src: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
begin
  r1 := 0; c1 := 0; r2 := 0; c2 := 0;
  Result := RectOf(FRoot, src, r1, c1, r2, c2);
end;

function TFormula.MappedText(m: TRefMapper): string;
begin
  Result := FRoot.Mapped(m);
  if FormulaDialect = fdOpen then Result := '=' + Result;
end;

{$I uFormulaOpen.inc}

function CompileFormula(const text: string; out f: TFormula; out errPos: Integer): Boolean;
var
  parser: TParser;
begin
  if FormulaDialect = fdOpen then exit(CompileOpen(text, f, errPos));
  f := TFormula.Create;
  errPos := 0;
  parser := TParser.Create(text, f.FPool);
  try
    try
      if (text = '') or not (text[1] in ['0'..'9', '+', '-', '.', '@', '(', '#', '$']) then
        parser.Fail(1);
      f.FRoot := parser.Parse;
      f.FText := f.FRoot.ToText;
      Result := True;
    except
      on e: EFormula do
      begin
        errPos := e.Pos;
        FreeAndNil(f);
        Result := False;
      end;
    end;
  finally
    parser.Free;
  end;
end;

{ Excel's dates go on to 9999; the worksheet dialect stops at 2099, as the original program did }
function OpenDialect: Boolean;
begin
  Result := FormulaDialect = fdOpen;
end;

initialization
  DateIs1904 := @DirectoryDates;
  ExcelRange := @OpenDialect;
  { divide-by-zero, overflow etc. must give ERR, not raise }
  SetExceptionMask([exInvalidOp, exDenormalized, exZeroDivide, exOverflow, exUnderflow, exPrecision]);
end.
