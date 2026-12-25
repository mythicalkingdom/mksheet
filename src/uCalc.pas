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

{ Recalculation of a worksheet's formulas.

  Natural order evaluates each formula after the cells it refers to (found on
  demand, so no separate dependency graph is kept; a cell revisited while it is
  still being evaluated is a circular reference).  Columnwise and rowwise
  order simply sweep the formula cells in that order, using whatever values
  the cells have at that moment, as many times as the iteration count says.
  Every recalculation covers all formulas; incremental recalculation can be
  added later behind the same interface. }
unit uCalc;
{$mode objfpc}{$H+}

interface

uses Classes, uSheet, uFormula, uDepGraph, uWorkbook, uLimits;

type
  TCalc = class
  private
    FSheet: TSheet;                  { the first sheet: the settings (order, iterations, manual) are its }
    FBook: TWorkbook;
    FOwnBook: Boolean;
    FBookVer: Cardinal;
    FSource: TCellSource;
    FPass: Integer;
    FCircular: Boolean;
    FInData: Boolean;
    FNaturalPass: Boolean;
    FGraph: TDepGraph;
    FGraphValid: Boolean;
    FNamesVer: Cardinal;
    procedure Evaluate(sheet: TSheet; cell: TCell);
    procedure RunSpill;
    function Pending: Boolean;
    function AnyAllChanged: Boolean;
    procedure ClearLogs;
    function ResolveName(sheet, row, col: Integer; const name: string; out onSheet, r1, c1, r2, c2: Integer): Boolean;
    function NamedOf(sheet: Integer; const name: string): TFormula;
    procedure RunNatural(full: Boolean);
    function CalcSetting(const name: string): string;
    procedure RunData;
    procedure RunSweeps;
  public
    NeedsCalc: Boolean;               { manual mode and something changed }
    { one sheet on its own (formulas cannot name other sheets) }
    constructor Create(ASheet: TSheet);
    { all the sheets of a workbook }
    constructor CreateBook(ABook: TWorkbook);
    destructor Destroy; override;
    procedure Recalc;                 { everything, now }
    { what the changes since the last calculation affect, and the volatile @functions (@NOW, @RAND ...) }
    procedure RecalcChanged;
    { the value of a formula in the context of this worksheet (for macros) }
    function EvalFormula(f: TFormula): TValue;
    { the same for a formula that belongs to the given sheet }
    function EvalFormulaOn(sheet: TSheet; f: TFormula): TValue;
    { a number, formula or quoted text typed by the user; False if it makes no sense }
    function EvalText(const text: string; out v: TValue): Boolean;
    { Called after a command: recalculates (automatic) or flags (manual). }
    procedure SheetChanged;
    property Circular: Boolean read FCircular;
    property Book: TWorkbook read FBook;
  end;

implementation

uses SysUtils, Math, Generics.Collections, uFuncLib, uCellFmt, uFilter, uTable, uStyles, uPivot, uArray;

type
  TSpillCache = specialize TDictionary<string, TArrayValues>;

  TCalcSource = class(TCellSource)
  private
    FCalc: TCalc;
    FHome: TSheet;
  public
    Spilled: TSpillCache;
    Ranges: TStringList;          { what functions keep of ranges they have read, while Steady }
    KeptCells: Int64;
    function Remembered(const key: string): TObject; override;
    function Remember(const key: string; what: TObject): Boolean; override;
    function SheetKey: Integer; override;
    procedure DropRanges;
    destructor Destroy; override;
    function SpillGet(const key: string; out block: TArrayValues): Boolean; override;
    procedure SpillPut(const key: string; const block: TArrayValues); override;
    procedure SpillForget;
    constructor Create(ACalc: TCalc; ASheet: TSheet);
    function Cur: TSheet;
    property Home: TSheet read FHome write FHome;
    function CellValue(r, c: Integer): TValue; override;
    function RowState(r: Integer): Integer; override;
    procedure Extent(out lastRow, lastCol: Integer); override;
    function IsSubtotal(r, c: Integer): Boolean; override;
    function LookupName(const name: string; out r1, c1, r2, c2: Integer): Boolean; override;
    function NamedFormula(const name: string): TFormula; override;
    function CellInfo(const attr: string; r, c: Integer): TValue; override;
    function FormulaText(r, c: Integer): string; override;
    function SpillExtent(r, c: Integer; out rows, cols: Integer): Boolean; override;
    function PivotData(r, c: Integer; const dataField: string; const fields, items: array of string): TValue; override;
    function SheetPosition(sheet: Integer; const name: string; out count: Integer): Integer; override;
    procedure PointerCell(out r, c: Integer); override;
    procedure Accumulate(r1, c1, r2, c2: Integer; acc: TAccumulator); override;
  end;

  TCollect = record
    List: TList;
  end;
  PCollect = ^TCollect;

constructor TCalcSource.Create(ACalc: TCalc; ASheet: TSheet);
begin
  inherited Create;
  FCalc := ACalc;
  FHome := ASheet;
  Spilled := TSpillCache.Create;
end;

function TCalcSource.Remembered(const key: string): TObject;
var
  i: Integer;
begin
  if (Ranges <> nil) and Ranges.Find(key, i) then Result := Ranges.Objects[i] else Result := nil;
end;

function TCalcSource.Remember(const key: string; what: TObject): Boolean;
begin
  if Ranges = nil then
  begin
    Ranges := TStringList.Create;
    Ranges.CaseSensitive := True;
    Ranges.Sorted := True;
    Ranges.OwnsObjects := True;
  end;
  { (formulas that each look at a range of their own would fill the memory to no use) }
  Result := Ranges.Count < 512;
  if Result then Ranges.AddObject(key, what);
end;

function TCalcSource.SheetKey: Integer;
var
  sh: TSheet;
begin
  sh := Cur;
  if sh = nil then Result := -1 else Result := sh.SheetId;
end;

procedure TCalcSource.DropRanges;
begin
  Steady := False;
  FreeAndNil(Ranges);
end;

destructor TCalcSource.Destroy;
begin
  Ranges.Free;
  Spilled.Free;
  inherited Destroy;
end;

function TCalcSource.SpillGet(const key: string; out block: TArrayValues): Boolean;
begin
  Result := Spilled.TryGetValue(IntToStr(Cur.SheetId) + '!' + key, block);
end;

procedure TCalcSource.SpillPut(const key: string; const block: TArrayValues);
begin
  Spilled.AddOrSetValue(IntToStr(Cur.SheetId) + '!' + key, block);
end;

procedure TCalcSource.SpillForget;
begin
  Spilled.Clear;
end;

function TCalcSource.Cur: TSheet;
begin
  if Active <= 0 then exit(FHome);
  Result := FCalc.FBook.ById(Active);
end;

function ValueOfCell(sheet: TSheet; cell: TCell; calc: TCalc): TValue; forward;

{ worked out from the data the table was made of, as it was arranged (its filters included) }
function TCalcSource.PivotData(r, c: Integer; const dataField: string; const fields, items: array of string): TValue;
var
  sh, src: TSheet;
  def: TPivotDef;
  names: TStringArray;
  i, k, v, row, count, at: Integer;
  used: array of string;
  cols: array of Integer;
  hidden: TStringList;
  item, shown: string;
  sum, lo, hi, x, want: Double;
  keep: Boolean;
  cell: TCell;
  val: TValue;

  function ColumnOf(const field: string): Integer;
  var
    j: Integer;
  begin
    for j := 0 to High(names) do
      if SameText(names[j], PivotBase(field)) then exit(def.SC1 + j);
    Result := 0;
  end;

begin
  Result := ErrValueOf(ecRef);
  sh := Cur;
  if sh = nil then exit;
  at := sh.Layout.PivotAt(r, c);
  if at < 0 then exit;
  def := sh.Layout.Pivots[at];
  src := FCalc.FBook.ById(def.SourceSheet);
  if src = nil then exit;
  names := PivotFieldNames(src, def.SR1, def.SC1, def.SR2, def.SC2);
  v := -1;
  for i := 0 to High(def.Values) do
    if (v < 0) and (SameText(dataField, PivotValueTitle(def.Values[i])) or SameText(dataField, def.Values[i].Field)) then v := i;
  if (v < 0) or (def.Values[v].Show <> shPlain) then exit;
  { which field of the table each name means }
  SetLength(used, Length(fields));
  SetLength(cols, Length(fields));
  for i := 0 to High(fields) do
  begin
    used[i] := '';
    for k := 0 to High(def.RowFields) do
      if SameText(fields[i], def.RowFields[k]) or SameText(fields[i], PivotCaption(def.RowFields[k])) or
         SameText(fields[i], PivotBase(def.RowFields[k])) then used[i] := def.RowFields[k];
    for k := 0 to High(def.ColFields) do
      if SameText(fields[i], def.ColFields[k]) or SameText(fields[i], PivotCaption(def.ColFields[k])) or
         SameText(fields[i], PivotBase(def.ColFields[k])) then used[i] := def.ColFields[k];
    if used[i] = '' then exit;
    cols[i] := ColumnOf(used[i]);
    if cols[i] = 0 then exit;
  end;
  k := ColumnOf(def.Values[v].Field);
  if k = 0 then exit;
  count := 0; sum := 0; lo := 0; hi := 0;
  keep := False;
  hidden := TStringList.Create;
  try
    for row := def.SR1 + 1 to def.SR2 do
    begin
      keep := True;
      for i := 0 to High(def.Filters) do
        if keep and (ColumnOf(def.Filters[i].Field) > 0) and (def.Filters[i].Hidden <> PivotAllItems) then
        begin
          hidden.Text := def.Filters[i].Hidden + #10;
          item := PivotItemText(src, row, ColumnOf(def.Filters[i].Field), def.Filters[i].Field);
          for at := 0 to hidden.Count - 1 do
            if SameText(hidden[at], item) then keep := False;
        end;
      for i := 0 to High(fields) do
        if keep then
        begin
          item := PivotItemText(src, row, cols[i], used[i]);
          shown := PivotItemLabel(used[i], item);
          keep := SameText(shown, items[i]) or SameText(item, items[i]) or
            (PivotNumber(item, x) and PivotNumber(items[i], want) and (Abs(x - want) < 1e-9));
        end;
      if not keep then continue;
      cell := src.Find(row, k);
      if (cell = nil) or ((cell.Formula = nil) and (cell.Raw = '')) then continue;
      val := ValueOfCell(src, cell, FCalc);
      if def.Values[v].Func = pfCount then
        Inc(count)
      else if (val.Kind = vkNum) and not val.IsBool then
      begin
        if count = 0 then begin lo := val.Num; hi := val.Num; end;
        lo := Min(lo, val.Num); hi := Max(hi, val.Num);
        sum := sum + val.Num;
        Inc(count);
      end;
    end;
  finally
    hidden.Free;
  end;
  if count = 0 then exit;
  case def.Values[v].Func of
    pfSum: Result := NumValue(sum);
    pfCount: Result := NumValue(count);
    pfAverage: Result := NumValue(sum / count);
    pfMin: Result := NumValue(lo);
  else
    Result := NumValue(hi);
  end;
end;

function TCalcSource.FormulaText(r, c: Integer): string;
var
  cell: TCell;
  sh: TSheet;
begin
  Result := '';
  if Active < 0 then exit;
  sh := Cur;
  if sh = nil then exit;
  cell := sh.Find(r, c);
  if (cell <> nil) and (cell.Formula <> nil) then Result := cell.Raw;
end;

function TCalcSource.SpillExtent(r, c: Integer; out rows, cols: Integer): Boolean;
var
  cell: TCell;
  sh: TSheet;
  row, col: Integer;
  text, fileText: string;
begin
  rows := 1;
  cols := 1;
  Result := False;
  if Active < 0 then exit;
  sh := Cur;
  if sh = nil then exit;
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Formula = nil) then exit;
  { (an .ods file holds a spilled block as an array, so those count as well) }
  if not cell.Formula.ArrayParts(rows, cols, row, col, text, fileText) then
  begin
    rows := 1; cols := 1;
    exit(cell.Formula.CanSpill);                                  { (a block of one is held as it was typed) }
  end;
  if (row <> 0) or (col <> 0) then exit;
  Result := (rows > 0) and (cols > 0);                                { (0: something is in its way) }
end;

function TCalcSource.CellInfo(const attr: string; r, c: Integer): TValue;
var
  cell: TCell;
  sh: TSheet;
  p: Char;
  t, a: string;
  d: Double;
begin
  sh := Cur;
  if sh = nil then exit(ErrValueOf(ecRef));
  cell := sh.Find(r, c);
  if attr = 'address' then
    exit(StrValue('$' + ColLetter(c) + '$' + IntToStr(r)));
  if attr = 'col' then exit(NumValue(c));
  if attr = 'row' then exit(NumValue(r));
  if attr = 'width' then exit(NumValue(sh.ColWidth(c)));
  if attr = 'protect' then exit(NumValue(1));          { cells are protected by default }
  if attr = 'filename' then exit(StrValue(sh.FileName));
  if attr = 'type' then
  begin
    if (cell = nil) or (cell.Raw = '') then exit(StrValue('b'));
    if TextOf(cell, p, t) then exit(StrValue('l'));
    exit(StrValue('v'));
  end;
  if attr = 'prefix' then
  begin
    if (cell <> nil) and TextOf(cell, p, t) and (cell.Formula = nil) then exit(StrValue(p));
    exit(StrValue(''));
  end;
  if attr = 'contents' then
  begin
    if (cell = nil) or (cell.Raw = '') then exit(EmptyValue);
    exit(ValueOfCell(sh, cell, FCalc));
  end;
  if attr = 'format' then
  begin
    if cell = nil then a := FormatTag(sh.GlobalFmt)
    else a := FormatTag(EffectiveFormat(cell, sh));
    exit(StrValue(a));
  end;
  Result := ErrValue;
end;

procedure TCalcSource.PointerCell(out r, c: Integer);
begin
  r := FHome.PointerRow;
  c := FHome.PointerCol;
end;

function TCalcSource.LookupName(const name: string; out r1, c1, r2, c2: Integer): Boolean;
var
  r: TRange;
  found: TSheet;
begin
  if IsTableRef(name) then Result := FCalc.FBook.ResolveTable(FHome, AtRow, AtCol, name, found, r)
  else Result := FCalc.FBook.FindName(FHome, name, found, r);
  if Result then
  begin
    { the cells are read where the name is }
    if found = FHome then Active := 0 else Active := found.SheetId;
    r1 := r.R1; c1 := r.C1; r2 := r.R2; c2 := r.C2;
  end;
end;

function TCalcSource.NamedFormula(const name: string): TFormula;
begin
  Result := FCalc.FBook.NamedFormula(FHome.SheetId, name);
end;

function TCalc.NamedOf(sheet: Integer; const name: string): TFormula;
begin
  Result := FBook.NamedFormula(sheet, name);
end;

function TCalcSource.SheetPosition(sheet: Integer; const name: string; out count: Integer): Integer;
var
  sh: TSheet;
begin
  count := FCalc.FBook.Count;
  if name <> '' then sh := FCalc.FBook.Find(name)
  else if sheet > 0 then sh := FCalc.FBook.ById(sheet)
  else sh := FHome;
  if sh = nil then exit(0);
  Result := FCalc.FBook.IndexOf(sh) + 1;
end;

{ of all the sheets alike, so that columns of two sheets set against each other come out the same length }
procedure TCalcSource.Extent(out lastRow, lastCol: Integer);
var
  i: Integer;
begin
  lastRow := 1;
  lastCol := 1;
  for i := 0 to FCalc.FBook.Count - 1 do
  begin
    if FCalc.FBook[i].HighRow > lastRow then lastRow := FCalc.FBook[i].HighRow;
    if FCalc.FBook[i].HighCol > lastCol then lastCol := FCalc.FBook[i].HighCol;
  end;
end;

function TCalcSource.RowState(r: Integer): Integer;
var
  sh: TSheet;
begin
  Result := 0;
  sh := Cur;
  if (sh = nil) or not sh.Layout.RowHidden(r) then exit;
  if FilteredOut(sh, r) then Result := 1 else Result := 2;
end;

function TCalcSource.IsSubtotal(r, c: Integer): Boolean;
var
  sh: TSheet;
  cell: TCell;
begin
  sh := Cur;
  if sh = nil then exit(False);
  cell := sh.Find(r, c);
  Result := (cell <> nil) and (cell.Formula <> nil) and (Pos('SUBTOTAL(', UpperCase(cell.Raw)) > 0);
end;

function TCalcSource.CellValue(r, c: Integer): TValue;
var
  cell: TCell;
  sh: TSheet;
begin
  if Active < 0 then
    with Arrays[-Active - 1] do
    begin
      if (r < 1) or (r > Rows) or (c < 1) or (c > Cols) then exit(EmptyValue);
      exit(V[(r - 1) * Cols + c - 1]);
    end;
  sh := Cur;
  if sh = nil then exit(ErrValueOf(ecRef));
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit(EmptyValue);
  Result := ValueOfCell(sh, cell, FCalc);
end;

type
  TRangeCtx = record
    R1, C1, R2, C2: Integer;
    Acc: TAccumulator;
    Src: TCalcSource;
    Sh: TSheet;
  end;
  PRangeCtx = ^TRangeCtx;

procedure VisitInRange(cell: TCell; data: Pointer);
var
  ctx: PRangeCtx;
begin
  ctx := PRangeCtx(data);
  if (cell.Row < ctx^.R1) or (cell.Row > ctx^.R2) or (cell.Col < ctx^.C1) or (cell.Col > ctx^.C2) then exit;
  if cell.Raw = '' then exit;
  ctx^.Acc.Add(ValueOfCell(ctx^.Sh, cell, ctx^.Src.FCalc));
end;

procedure TCalcSource.Accumulate(r1, c1, r2, c2: Integer; acc: TAccumulator);
var
  r, c: Integer;
  cell: TCell;
  ctx: TRangeCtx;
  area: Int64;
  sh: TSheet;
begin
  if Active < 0 then
  begin
    for c := c1 to c2 do
      for r := r1 to r2 do acc.Add(CellValue(r, c));
    exit;
  end;
  sh := Cur;
  if sh = nil then exit;
  area := Int64(r2 - r1 + 1) * (c2 - c1 + 1);
  if area <= 4 * Int64(sh.Count) + 64 then
  begin
    for c := c1 to c2 do
      for r := r1 to r2 do
      begin
        cell := sh.Find(r, c);
        if (cell <> nil) and (cell.Raw <> '') then acc.Add(ValueOfCell(sh, cell, FCalc));
      end;
  end
  else
  begin
    { a huge, mostly empty rectangle: walk the stored cells instead }
    ctx.R1 := r1; ctx.C1 := c1; ctx.R2 := r2; ctx.C2 := c2;
    ctx.Acc := acc;
    ctx.Src := Self;
    ctx.Sh := sh;
    sh.EachCell(@VisitInRange, @ctx);
  end;
end;

function ValueOfCell(sheet: TSheet; cell: TCell; calc: TCalc): TValue;
var
  d: Double;
begin
  if cell.Formula <> nil then
  begin
    calc.Evaluate(sheet, cell);
    Result := cell.Val;
    { what a formula gives is never an empty cell, though it was taken from one }
    if FormulaDialect = fdOpen then Result.IsEmpty := False;
    exit;
  end;
  if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then
  begin
    Result := StrValue(Copy(cell.Raw, 2, MaxInt));
    Result.IsLabel := True;
    exit;
  end;
  if IsNumberLiteral(cell.Raw, d) then
    Result := NumValue(d)
  else
    Result := ErrValue;                { text that is not a valid formula }
end;

{ ------------------------------------------------------------------ TCalc }

constructor TCalc.Create(ASheet: TSheet);
begin
  inherited Create;
  FBook := TWorkbook.Create(False);
  FOwnBook := True;
  FBook.Adopt(ASheet, 'Sheet1');
  FSheet := ASheet;
  FBookVer := FBook.Version;
  FSource := TCalcSource.Create(Self, ASheet);
  FGraph := TDepGraph.Create(@ResolveName);
  FGraph.Named := @NamedOf;
  ASheet.TrackChanges := True;
end;

constructor TCalc.CreateBook(ABook: TWorkbook);
var
  i: Integer;
begin
  inherited Create;
  FBook := ABook;
  FSheet := ABook[0];
  FSource := TCalcSource.Create(Self, FSheet);
  FGraph := TDepGraph.Create(@ResolveName);
  FGraph.Named := @NamedOf;
  for i := 0 to ABook.Count - 1 do ABook[i].TrackChanges := True;
end;

destructor TCalc.Destroy;
var
  i: Integer;
begin
  for i := 0 to FBook.Count - 1 do FBook[i].TrackChanges := False;
  FGraph.Free;
  FSource.Free;
  if FOwnBook then FBook.Free;
  inherited Destroy;
end;

function TCalc.ResolveName(sheet, row, col: Integer; const name: string; out onSheet, r1, c1, r2, c2: Integer): Boolean;
var
  r: TRange;
  sh, found: TSheet;
begin
  Result := False;
  onSheet := sheet;
  sh := FBook.ById(sheet);
  if sh = nil then exit;
  if IsTableRef(name) then Result := FBook.ResolveTable(sh, row, col, name, found, r)
  else Result := FBook.FindName(sh, name, found, r);
  if Result then
  begin
    onSheet := found.SheetId;
    r1 := r.R1; c1 := r.C1; r2 := r.R2; c2 := r.C2;
  end;
end;

function TCalc.Pending: Boolean;
var
  i: Integer;
begin
  for i := 0 to FBook.Count - 1 do
    if (FBook[i].ChangeCount > 0) or FBook[i].AllChanged then exit(True);
  Result := False;
end;

function TCalc.AnyAllChanged: Boolean;
var
  i: Integer;
begin
  for i := 0 to FBook.Count - 1 do
    if FBook[i].AllChanged then exit(True);
  Result := False;
end;

procedure TCalc.ClearLogs;
var
  i: Integer;
begin
  for i := 0 to FBook.Count - 1 do FBook[i].ClearChangeLog;
end;

function TCalc.EvalText(const text: string; out v: TValue): Boolean;
var
  t: string;
  f: TFormula;
  pos: Integer;
  d: Double;
begin
  Result := False;
  v := EmptyValue;
  t := Trim(text);
  if t = '' then exit;
  if IsNumberLiteral(t, d) then
  begin
    v := NumValue(d);
    exit(True);
  end;
  if not FormulaStart(t[1]) then
    if FormulaDialect = fdOpen then t := '=' + t else t := '+' + t;
  if CompileFormula(t, f, pos) then
  begin
    try
      v := EvalFormula(f);
      Result := True;
    finally
      f.Free;
    end;
  end;
end;

function TCalc.EvalFormulaOn(sheet: TSheet; f: TFormula): TValue;
var
  old: TSheet;
begin
  old := FSheet;
  if sheet <> nil then FSheet := sheet;
  try
    Result := EvalFormula(f);
  finally
    FSheet := old;
  end;
end;

function TCalc.EvalFormula(f: TFormula): TValue;
begin
  TCalcSource(FSource).SpillForget;
  { what a macro or a prompt sees is up to date, unless the worksheet is in manual mode }
  if (not FSheet.RecalcManual) and Pending then RecalcChanged;
  FNaturalPass := FSheet.RecalcOrder = roNatural;
  TCalcSource(FSource).Home := FSheet;
  FSource.Active := 0;
  FSource.AtRow := FSheet.PointerRow;
  FSource.AtCol := FSheet.PointerCol;
  Result := f.Eval(FSource);
end;

procedure TCalc.Evaluate(sheet: TSheet; cell: TCell);
var
  src: TCalcSource;
  oldHome: TSheet;
  oldActive: Integer;
  wasArray, wasBad: Boolean;
  atRow, atCol, rows, cols, wasRow, wasCol: Integer;
begin
  if not FNaturalPass then exit;        { ordered sweeps use current values }
  if not cell.Dirty then exit;
  if cell.Visiting then
  begin
    FCircular := True;                  { keep the value it had before }
    exit;
  end;
  src := TCalcSource(FSource);
  oldHome := src.Home;
  oldActive := src.Active;
  { (worked out in the middle of an array formula it is its own formula all the same) }
  wasArray := src.ArrayMode; wasBad := src.ArrBad;
  atRow := src.ArrRow; atCol := src.ArrCol; rows := src.ArrRows; cols := src.ArrCols;
  src.ArrayMode := False;
  wasRow := src.AtRow; wasCol := src.AtCol;
  src.AtRow := cell.Row; src.AtCol := cell.Col;
  src.Home := sheet;
  src.Active := 0;
  cell.Visiting := True;
  cell.Val := cell.Formula.Eval(src);
  cell.Visiting := False;
  src.ArrayMode := wasArray; src.ArrBad := wasBad;
  src.AtRow := wasRow; src.AtCol := wasCol;
  src.ArrRow := atRow; src.ArrCol := atCol; src.ArrRows := rows; src.ArrCols := cols;
  cell.Dirty := False;
  src.Home := oldHome;
  src.Active := oldActive;
end;

procedure Collect(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then PCollect(data)^.List.Add(cell);
end;

function ByColumn(a, b: Pointer): Integer;
begin
  Result := TCell(a).Col - TCell(b).Col;
  if Result = 0 then Result := TCell(a).Row - TCell(b).Row;
end;

function ByRow(a, b: Pointer): Integer;
begin
  Result := TCell(a).Row - TCell(b).Row;
  if Result = 0 then Result := TCell(a).Col - TCell(b).Col;
end;

{ columnwise and rowwise order: sweep the formulas in that order with whatever the cells
  hold at that moment, as many times as the iteration count says (sheet by sheet) }
procedure TCalc.RunSweeps;
var
  cells: TList;
  col: TCollect;
  it, i, s: Integer;
  cell: TCell;
  src: TCalcSource;
begin
  FCircular := False;
  NeedsCalc := False;
  src := TCalcSource(FSource);
  src.SpillForget;
  cells := TList.Create;
  try
    col.List := cells;
    FNaturalPass := False;
    for s := 0 to FBook.Count - 1 do
    begin
      cells.Clear;
      FBook[s].EachCell(@Collect, @col);
      if FSheet.RecalcOrder = roColumnwise then cells.Sort(@ByColumn) else cells.Sort(@ByRow);
      src.Home := FBook[s];
      src.Active := 0;
      for it := 1 to FSheet.Iterations do
        for i := 0 to cells.Count - 1 do
        begin
          cell := TCell(cells[i]);
          src.AtRow := cell.Row; src.AtCol := cell.Col;
          cell.Val := cell.Formula.Eval(FSource);
        end;
    end;
    src.Home := FSheet;
  finally
    cells.Free;
  end;
  FGraphValid := False;                 { the index is not kept in the ordered modes }
  ClearLogs;
end;

type
  TKeyMap = specialize TDictionary<Int64, Integer>;

function GKey(sheet, r, c: Integer): Int64; inline;
begin
  Result := (Int64(sheet) shl 40) or (Int64(r) shl 16) or c;
end;

{ an attribute of the calculation settings an Excel workbook came with, '' when it has none }
function TCalc.CalcSetting(const name: string): string;
var
  i, j: Integer;
  s: string;
begin
  Result := '';
  s := FBook.XlCalc;
  i := Pos(' ' + name + '="', s);
  if i = 0 then exit;
  Inc(i, Length(name) + 3);
  j := i;
  while (j <= Length(s)) and (s[j] <> '"') do Inc(j);
  Result := Copy(s, i, j - i);
end;

{ Natural order: only the cells that can be affected are calculated, in the order of their
  dependencies, without recursion (a chain a million cells long is fine).  Cells that are part of
  a circle, or depend on one, are calculated afterwards the old way (on demand, noticing the
  circle), as often as the iteration count says.  full: every formula, not only what changed. }
procedure TCalc.RunNatural(full: Boolean);
var
  turns: Integer;
  dots: TFormatSettings;
  enough: Double;
  moved: Boolean;
  before: array of TValue;
  order: TStringList;
  all, cellList, sheetList, rest: TList;
  col: TCollect;
  keys, work, deps, changed: TKeyList;
  idx, seen: TKeyMap;
  eFrom, eTo: array of Integer;
  eCount: Integer;
  through: TRangeList;
  rangeNode: array of Integer;        { a range's place among the cells to work through; -1: not met yet }
  indeg, start, adj, queue, pos: array of Integer;
  done: array of Boolean;
  i, j, k, m, head, tail, srcIdx, dst, it: Integer;
  key, dkey: Int64;
  cell, c2: TCell;
  sh: TSheet;
  vol: TInt64Array;
  namesVer: Cardinal;
  src: TCalcSource;

  { the place of the formula in keys; it is added (and marked) when it is new; -1: not a formula }
  function Place(k: Int64; out c: TCell): Integer;
  var
    s: TSheet;
  begin
    s := FBook.ById(Integer(k shr 40));
    c := nil;
    if s = nil then exit(-1);
    c := s.Find(Integer((k shr 16) and $FFFFFF), Integer(k and $FFFF));
    if (c = nil) or (c.Formula = nil) then exit(-1);
    if not idx.TryGetValue(k, Result) then
    begin
      Result := keys.Count;
      idx.Add(k, Result);
      keys.Add(k);
      cellList.Add(c);
      sheetList.Add(s);
      c.Dirty := True;
      work.Add(k);
    end;
  end;

  procedure AddEdge(a, b: Integer);
  begin
    if eCount = Length(eFrom) then
    begin
      SetLength(eFrom, eCount * 2 + 64);
      SetLength(eTo, eCount * 2 + 64);
    end;
    eFrom[eCount] := a;
    eTo[eCount] := b;
    Inc(eCount);
  end;

  { A range that holds cells to calculate stands between them and the formulas that use it: each cell points at it and
    it points at each formula, so the links grow with cells plus formulas and not with one times the other.  It is met
    once, and its formulas are taken up then. }
  function RangeAt(range: Integer): Integer;
  var
    users: TKeyList;
    n, at: Integer;
    c: TCell;
  begin
    Result := rangeNode[range];
    if Result >= 0 then exit;
    Result := keys.Count;
    rangeNode[range] := Result;
    keys.Add(0);
    cellList.Add(nil);
    sheetList.Add(nil);
    users := TKeyList.Create;
    try
      FGraph.RangeUsers(range, users);
      for n := 0 to users.Count - 1 do
      begin
        at := Place(users[n], c);
        if at >= 0 then AddEdge(Result, at);
      end;
    finally
      users.Free;
    end;
  end;

begin
  FCircular := False;
  NeedsCalc := False;
  FNaturalPass := True;
  src := TCalcSource(FSource);
  src.SpillForget;
  all := TList.Create;
  cellList := TList.Create;
  sheetList := TList.Create;
  rest := TList.Create;
  keys := TKeyList.Create;
  work := TKeyList.Create;
  deps := TKeyList.Create;
  through := TRangeList.Create;
  changed := TKeyList.Create;
  idx := TKeyMap.Create;
  seen := TKeyMap.Create;
  try
    col.List := all;
    namesVer := 0;
    for i := 0 to FBook.Count - 1 do
    begin
      Inc(namesVer, FBook[i].NamesVersion);
      Inc(namesVer, FBook[i].Layout.TablesVersion);
      FBook[i].TrackChanges := True;
    end;
    { 1. the index of what depends on what, brought up to date with what changed }
    if (not FGraphValid) or (FNamesVer <> namesVer) or (FBookVer <> FBook.Version) or
       (FGraph.Stale > 2 * FGraph.Live + 100000) or AnyAllChanged then
    begin
      FGraph.Clear;
      for k := 0 to FBook.Count - 1 do
      begin
        sh := FBook[k];
        all.Clear;
        sh.EachCell(@Collect, @col);
        for i := 0 to all.Count - 1 do
        begin
          cell := TCell(all[i]);
          FGraph.Add(GKey(sh.SheetId, cell.Row, cell.Col), cell.Formula);
        end;
      end;
      ClearLogs;
      FNamesVer := namesVer;
      FBookVer := FBook.Version;
      FGraphValid := True;
      full := True;
    end
    else
    begin
      for k := 0 to FBook.Count - 1 do
      begin
        sh := FBook[k];
        for i := 0 to sh.ChangeCount - 1 do
        begin
          key := (Int64(sh.SheetId) shl 40) or sh.ChangeLog[i];
          if seen.ContainsKey(key) then continue;
          seen.Add(key, 0);
          changed.Add(key);
          cell := sh.Find(Integer(sh.ChangeLog[i] shr 16), Integer(sh.ChangeLog[i] and $FFFF));
          if (cell <> nil) and (cell.Formula <> nil) then FGraph.Add(key, cell.Formula)
          else FGraph.Remove(key);
        end;
      end;
      ClearLogs;
    end;

    { 2. the cells to calculate: the changed formulas, the volatile ones, or all }
    if full then
    begin
      for k := 0 to FBook.Count - 1 do
      begin
        sh := FBook[k];
        all.Clear;
        sh.EachCell(@Collect, @col);
        for i := 0 to all.Count - 1 do
        begin
          cell := TCell(all[i]);
          Place(GKey(sh.SheetId, cell.Row, cell.Col), c2);
        end;
      end;
    end
    else
    begin
      for i := 0 to changed.Count - 1 do
        if Place(changed[i], c2) < 0 then work.Add(changed[i]);       { a value that changed: only a source }
      vol := FGraph.VolatileKeys;
      for i := 0 to High(vol) do Place(vol[i], c2);
    end;

    { 3. what depends on what among them: work is a queue that grows while it is read }
    eCount := 0;
    head := 0;
    SetLength(rangeNode, FGraph.RangeCount);
    for i := 0 to High(rangeNode) do rangeNode[i] := -1;
    while head < work.Count do
    begin
      key := work[head];
      Inc(head);
      if not idx.TryGetValue(key, srcIdx) then srcIdx := -1;
      deps.Clear;
      through.Clear;
      FGraph.Dependents(Integer(key shr 40), Integer((key shr 16) and $FFFFFF), Integer(key and $FFFF), deps, through);
      for j := 0 to through.Count - 1 do
      begin
        dst := RangeAt(through[j]);
        if srcIdx >= 0 then AddEdge(srcIdx, dst);
      end;
      for j := 0 to deps.Count - 1 do
      begin
        dkey := deps[j];
        dst := Place(dkey, c2);
        if (dst >= 0) and (srcIdx >= 0) then AddEdge(srcIdx, dst);
      end;
    end;
    m := keys.Count;

    { 4. calculate in the order of the dependencies }
    SetLength(indeg, m);
    SetLength(start, m + 1);
    SetLength(adj, eCount);
    SetLength(queue, m);
    SetLength(done, m);
    for i := 0 to eCount - 1 do
    begin
      Inc(indeg[eTo[i]]);
      Inc(start[eFrom[i] + 1]);
    end;
    for i := 1 to m do Inc(start[i], start[i - 1]);
    SetLength(pos, m);
    for i := 0 to m - 1 do pos[i] := start[i];
    for i := 0 to eCount - 1 do
    begin
      adj[pos[eFrom[i]]] := eTo[i];
      Inc(pos[eFrom[i]]);
    end;
    head := 0;
    tail := 0;
    { from here each cell is worked out after those it names, so what is read of a range a formula names stays true
      for the rest of the pass (spilled results are written into their cells after it) }
    src.DropRanges;
    src.Steady := True;
    for i := 0 to m - 1 do
      if indeg[i] = 0 then
      begin
        queue[tail] := i;
        Inc(tail);
      end;
    while head < tail do
    begin
      i := queue[head];
      Inc(head);
      cell := TCell(cellList[i]);                 { nil: a range on the way, nothing to work out }
      if (cell <> nil) and cell.Dirty then
      begin
        src.Home := TSheet(sheetList[i]);
        src.Active := 0;
        src.AtRow := cell.Row; src.AtCol := cell.Col;
        cell.Val := cell.Formula.Eval(src);
        cell.Dirty := False;
      end;
      done[i] := True;
      for j := start[i] to start[i + 1] - 1 do
      begin
        dst := adj[j];
        Dec(indeg[dst]);
        if indeg[dst] = 0 then
        begin
          queue[tail] := dst;
          Inc(tail);
        end;
      end;
    end;
    src.Home := FSheet;
    src.Active := 0;
    src.DropRanges;

    { 5. what is left is in a circle or depends on one: on demand, with the iterations }
    for i := 0 to m - 1 do
      if not done[i] and (cellList[i] <> nil) then rest.Add(Pointer(PtrInt(i)));
    if rest.Count > 0 then
    begin
      turns := FSheet.Iterations;
      enough := -1;                     { a count of our own: all of them are made }
      { a workbook from Excel that allows circles goes round until nothing moves by more than it says }
      if (FBook <> nil) and ((CalcSetting('iterate') = '1') or (CalcSetting('iterate') = 'true')) then
      begin
        turns := StrToIntDef(CalcSetting('iterateCount'), 100);
        dots := DefaultFormatSettings;
        dots.DecimalSeparator := '.';
        if not TryStrToFloat(CalcSetting('iterateDelta'), enough, dots) then enough := 0.001;
      end;
      SetLength(before, rest.Count);
      if enough >= 0 then
      begin
        { as Excel goes round: sheet by sheet, row by row, each from what the others hold now.  Working them out as they
          are asked for would let a division by nothing on the first turn stay in the circle for good }
        order := TStringList.Create;
        for i := 0 to rest.Count - 1 do
          with TCell(cellList[PtrInt(rest[i])]) do
          begin
            order.AddObject(Format('%.5d %.8d %.6d', [FBook.IndexOf(TSheet(sheetList[PtrInt(rest[i])])), Row, Col]),
              TObject(rest[i]));
            Dirty := False;
          end;
        order.Sort;
        for i := 0 to rest.Count - 1 do rest[i] := Pointer(order.Objects[i]);
        order.Free;
      end;
      for it := 1 to turns do
      begin
        for i := 0 to rest.Count - 1 do before[i] := TCell(cellList[PtrInt(rest[i])]).Val;
        if enough >= 0 then
          for i := 0 to rest.Count - 1 do
          begin
            src.Home := TSheet(sheetList[PtrInt(rest[i])]);
            src.Active := 0;
            src.AtRow := TCell(cellList[PtrInt(rest[i])]).Row;
            src.AtCol := TCell(cellList[PtrInt(rest[i])]).Col;
            TCell(cellList[PtrInt(rest[i])]).Val := TCell(cellList[PtrInt(rest[i])]).Formula.Eval(src);
          end
        else
        begin
          if it > 1 then
            for i := 0 to rest.Count - 1 do TCell(cellList[PtrInt(rest[i])]).Dirty := True;
          for i := 0 to rest.Count - 1 do
            Evaluate(TSheet(sheetList[PtrInt(rest[i])]), TCell(cellList[PtrInt(rest[i])]));
        end;
        if (enough >= 0) and (it > 1) then
        begin
          moved := False;
          for i := 0 to rest.Count - 1 do
            with TCell(cellList[PtrInt(rest[i])]).Val do
              if (Kind <> before[i].Kind) or ((Kind = vkNum) and (Abs(Num - before[i].Num) > enough)) or
                ((Kind = vkStr) and (Str <> before[i].Str)) then
              begin
                moved := True;
                break;
              end;
          if not moved then break;
        end;
      end;
      src.Home := FSheet;
      src.Active := 0;
    end;
    for i := 0 to m - 1 do
      if cellList[i] <> nil then TCell(cellList[i]).Dirty := False;
  finally
    src.DropRanges;
    seen.Free;
    idx.Free;
    changed.Free;
    through.Free;
    deps.Free;
    work.Free;
    keys.Free;
    rest.Free;
    sheetList.Free;
    cellList.Free;
    all.Free;
  end;
end;

{ the answers of the data tables: each value is tried in its input cell, the sheet worked out, the answer noted, and
  the input put back }
procedure TCalc.RunData;
const
  Most = 10000;                       { answers worked out in one table; more are left as they are }
var
  i, k, r, c, n: Integer;
  sh: TSheet;
  list: TDataTableArray;
  d: TDataTable;
  answers: array of string;
  was: array of Boolean;
  cell: TCell;
  wrote: Boolean;
  fs: TFormatSettings;

  procedure Run;
  begin
    if FSheet.RecalcOrder = roNatural then RunNatural(False) else RunSweeps;
  end;

  { what would be typed to get the value a cell has; '' for an empty cell }
  function Typed(row, col: Integer): string;
  var
    x: TCell;
  begin
    x := sh.Find(row, col);
    if (x = nil) or (x.Raw = '') then exit('');
    if x.Formula = nil then exit(x.Raw);
    case x.Val.Kind of
      vkNum:
        if x.Val.IsBool then
        begin
          if x.Val.Num <> 0 then Result := '=TRUE()' else Result := '=FALSE()';
        end
        else Result := FloatToStrF(x.Val.Num, ffGeneral, 17, 0, fs);
      vkStr: Result := '''' + x.Val.Str;
      vkNA: Result := '''#N/A';
    else
      Result := '''' + ErrText(x.Val);
    end;
  end;

  procedure Put_(row, col: Integer; const raw: string);
  begin
    if raw = '' then sh.Remove(row, col) else sh.Put(row, col, raw);
  end;

  procedure Try_(row, col: Integer; const value: string; var old: string);
  var
    x: TCell;
  begin
    x := sh.Find(row, col);
    if x = nil then old := '' else old := x.Raw;
    Put_(row, col, value);
  end;

var
  old1, old2: string;
  fr, fc: Integer;
  journal: TChangeSet;
begin
  if FInData then exit;
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  wrote := False;
  SetLength(was, FBook.Count);
  for i := 0 to FBook.Count - 1 do was[i] := FBook[i].Changed;
  FInData := True;
  try
    for i := 0 to FBook.Count - 1 do
    begin
      sh := FBook[i];
      list := sh.Layout.DataList;
      for k := 0 to High(list) do
      begin
        d := list[k];
        if (d.R1 < 2) or (d.C1 < 2) or (Int64(d.R2 - d.R1 + 1) * (d.C2 - d.C1 + 1) > Most) then continue;
        SetLength(answers, (d.R2 - d.R1 + 1) * (d.C2 - d.C1 + 1));
        n := 0;
        journal := sh.Journal;
        sh.Journal := nil;              { trying a value is not an edit to take back }
        try
          for r := d.R1 to d.R2 do
            for c := d.C1 to d.C2 do
            begin
              if d.TwoD then
              begin
                fr := d.R1 - 1; fc := d.C1 - 1;
                Try_(d.In1R, d.In1C, Typed(d.R1 - 1, c), old1);
                Try_(d.In2R, d.In2C, Typed(r, d.C1 - 1), old2);
              end
              else if d.ByRow then
              begin
                fr := r; fc := d.C1 - 1;
                Try_(d.In1R, d.In1C, Typed(d.R1 - 1, c), old1);
              end
              else
              begin
                fr := d.R1 - 1; fc := c;
                Try_(d.In1R, d.In1C, Typed(r, d.C1 - 1), old1);
              end;
              Run;
              answers[n] := Typed(fr, fc);
              Inc(n);
              if d.TwoD then Put_(d.In2R, d.In2C, old2);
              Put_(d.In1R, d.In1C, old1);
            end;
        finally
          sh.Journal := journal;
        end;
        Run;
        n := 0;
        for r := d.R1 to d.R2 do
          for c := d.C1 to d.C2 do
          begin
            cell := sh.Find(r, c);
            if ((cell = nil) and (answers[n] <> '')) or ((cell <> nil) and (cell.Raw <> answers[n])) then
            begin
              Put_(r, c, answers[n]);
              wrote := True;
              was[i] := True;
            end;
            Inc(n);
          end;
      end;
    end;
    { what depends on the answers }
    if wrote then Run;
  finally
    FInData := False;
    for i := 0 to FBook.Count - 1 do FBook[i].Changed := was[i];
  end;
end;

{ spilled formulas take the size of what they give now: cells are added and taken away, and worked out again }
procedure TCalc.RunSpill;
const
  Most = 100000;                      { cells in one spilled block }
type
  TPlace = record Sheet: TSheet; R, C: Integer; end;
var
  s, i, turn, h, w, x, y: Integer;
  sh: TSheet;
  all: TList;
  col: TCollect;
  anchors: array of TPlace;
  n: Integer;
  a, b: TArrayPlace;
  cell, other: TCell;
  src: TCalcSource;
  changed, free_, whole: Boolean;
  journal: TChangeSet;
  merge: TMerge;

  procedure Wipe(on_: TSheet; row, column: Integer);
  var
    x_: TCell;
    fmt: TCellFormat;
  begin
    x_ := on_.Find(row, column);
    if x_ = nil then exit;
    fmt := x_.Fmt;
    on_.Put(row, column, '').Fmt := fmt;
  end;

  { is the cell part of the block of the anchor at (ar, ac) }
  function Mine(x_: TCell; ar, ac: Integer; const of_: TArrayPlace): Boolean;
  var
    p: TArrayPlace;
  begin
    Result := ArrayOf(x_, p) and p.Spill and (p.Text = of_.Text) and (x_.Row - p.Row = ar) and (x_.Col - p.Col = ac) and
      ((p.Row > 0) or (p.Col > 0));
  end;

begin
  if not SpillSeen or FInData then exit;
  src := TCalcSource(FSource);
  all := TList.Create;
  try
    col.List := all;
    for turn := 1 to 8 do
    begin
      changed := False;
      for s := 0 to FBook.Count - 1 do
      begin
        sh := FBook[s];
        all.Clear;
        sh.EachCell(@Collect, @col);
        all.Sort(@ByRow);
        n := 0;
        SetLength(anchors, 0);
        journal := sh.Journal;
        sh.Journal := nil;              { what a formula spills is not an edit to take back }
        try
          { parts whose formula has gone go too }
          for i := 0 to all.Count - 1 do
          begin
            cell := TCell(all[i]);
            if not cell.Formula.IsSpill or not ArrayOf(cell, a) then continue;
            if (a.Row = 0) and (a.Col = 0) then
            begin
              if n = Length(anchors) then SetLength(anchors, n * 2 + 8);
              anchors[n].Sheet := sh; anchors[n].R := cell.Row; anchors[n].C := cell.Col;
              Inc(n);
              continue;
            end;
            other := sh.Find(cell.Row - a.Row, cell.Col - a.Col);
            if not ArrayOf(other, b) or not b.Spill or b.Blocked or (b.Row <> 0) or (b.Col <> 0) or (b.Text <> a.Text) or
               (b.Rows <> a.Rows) or (b.Cols <> a.Cols) then
            begin
              Wipe(sh, cell.Row, cell.Col);
              changed := True;
            end;
          end;
          for i := 0 to n - 1 do
          begin
            cell := sh.Find(anchors[i].R, anchors[i].C);
            if not ArrayOf(cell, a) or not a.Spill then continue;
            src.Home := sh; src.Active := 0;
            src.AtRow := cell.Row; src.AtCol := cell.Col;
            cell.Formula.SpillSize(src, h, w);
            free_ := (Int64(h) * w <= Most) and (cell.Row + h - 1 <= MaxRow) and (cell.Col + w - 1 <= MaxCol);
            whole := True;
            if free_ then
              for y := 0 to h - 1 do
                for x := 0 to w - 1 do
                  if (x > 0) or (y > 0) then
                  begin
                    other := sh.Find(cell.Row + y, cell.Col + x);
                    if (other <> nil) and (other.Raw <> '') then
                    begin
                      if not Mine(other, cell.Row, cell.Col, a) then free_ := False
                      else if not ArrayOf(other, b) or (b.Rows <> h) or (b.Cols <> w) or (b.Row <> y) or (b.Col <> x) then
                        whole := False;
                    end
                    else whole := False;
                    if free_ and (sh.Layout.MergeAt(cell.Row + y, cell.Col + x, merge)) then free_ := False;
                  end;
            if free_ and whole and not a.Blocked and (a.Rows = h) and (a.Cols = w) then continue;
            if not free_ and a.Blocked then continue;
            { the old block goes, then the new one is written }
            for y := 0 to a.Rows - 1 do
              for x := 0 to a.Cols - 1 do
                if (x > 0) or (y > 0) then
                begin
                  other := sh.Find(cell.Row + y, cell.Col + x);
                  if (other <> nil) and Mine(other, cell.Row, cell.Col, a) then Wipe(sh, other.Row, other.Col);
                end;
            if free_ then PutArray(sh, cell.Row, cell.Col, h, w, a.Text, True)
            else sh.Put(cell.Row, cell.Col, '=SPILLFORMULA(' + a.Text + ';0;0;0;0)');
            changed := True;
          end;
        finally
          sh.Journal := journal;
        end;
      end;
      src.Home := FSheet; src.Active := 0;
      if not changed then break;
      if FSheet.RecalcOrder = roNatural then RunNatural(False) else RunSweeps;
    end;
  finally
    all.Free;
  end;
end;

procedure TCalc.Recalc;
begin
  if FSheet.RecalcOrder = roNatural then RunNatural(True) else RunSweeps;
  RunSpill;
  RunData;
end;

procedure TCalc.RecalcChanged;
begin
  if FSheet.RecalcOrder = roNatural then RunNatural(False) else RunSweeps;
  RunSpill;
  RunData;
end;

procedure TCalc.SheetChanged;
var
  i: Integer;
  any: Boolean;
begin
  any := False;
  for i := 0 to FBook.Count - 1 do
    if FBook[i].Changed then
    begin
      any := True;
      FBook[i].Changed := False;
    end;
  if not any then exit;
  if FSheet.RecalcManual then NeedsCalc := True else RecalcChanged;
end;

end.
