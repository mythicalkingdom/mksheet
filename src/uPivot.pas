{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Pivot tables (no GUI): the totals of a block of data by the items of some of its columns, as cells. }
unit uPivot;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook, uStyles;

const
  PivotFuncNames: array[TPivotFunc] of string = ('Sum', 'Count', 'Average', 'Min', 'Max');
  MaxPivotCells = 200000;
  PivotAllItems = #1;      { the Hidden of a filter that leaves nothing out ('' is the empty item) }

  PivotGroupMark = #2;     { a row or column field grouped by date is "heading" + this + 'Y', 'Q' or 'M' }
  PivotMonths: array[1..12] of string = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec');

type
  { parts of a date, then spans of days and ranges of numbers, which carry where they start and how wide they are }
  TPivotPart = (ppNone, ppYear, ppQuarter, ppMonth, ppDays, ppRange);
  TPivotCellKind = (pcEmpty, pcText, pcNumber);
  TPivotCell = record
    Kind: TPivotCellKind;
    Text, NumFmt: string;
    Num: Double;
    Bold: Boolean;
  end;
  TPivotGrid = array of array of TPivotCell;

{ the headings of a block: an empty one is named by its column }
function PivotFieldNames(sh: TSheet; r1, c1, r2, c2: Integer): TStringArray;
{ the different items of a field, in the order a pivot table shows them }
{ the heading of a value }
function PivotValueTitle(const v: TPivotValue): string;
{ which calculated field is named so, or -1 }
function PivotCalcIndex(const def: TPivotDef; const name: string): Integer;
{ the formula of a calculated field with each name in it replaced by what value says; names: what may be named }
function PivotSubstitute(const formula: string; names, values: TStrings): string;
{ '' when the formula of a calculated field can be used with columns of these names, or what is wrong with it }
function PivotCalcCheck(book: TWorkbook; const def: TPivotDef; const names: TStringArray; const formula: string): string;
{ whether one of the values is a calculated field }
function PivotUsesCalcs(const def: TPivotDef): Boolean;
{ how many filters are on fields the table is not arranged by (Excel puts a line above the table for each) }
function PivotPageCount(const def: TPivotDef): Integer;
{ takes into the data the rows added directly below it, as far as the first empty one; a line of totals and a pivot
  table end it too.  The number of rows taken. }
function PivotGrowSource(book: TWorkbook; var def: TPivotDef): Integer;
{ the heading a field stands for, and the part of its dates it groups by }
function PivotBase(const field: string): string;
function PivotPart(const field: string): TPivotPart;
function PivotGrouped(const base: string; part: TPivotPart): string;
{ base grouped into spans of 'step' days (ppDays) or numbers (ppRange) counted from start }
function PivotRanged(const base: string; part: TPivotPart; start, step: Double): string;
procedure PivotSpan(const field: string; out start, step: Double);
function PivotHasNumbers(sh: TSheet; const def: TPivotDef; const field: string): Boolean;
{ the smallest and largest number of a column of the data; False when it holds none }
function PivotBounds(sh: TSheet; const def: TPivotDef; const field: string; out low, high: Double): Boolean;
{ "Date (year)" for a grouped field, else the heading }
function PivotCaption(const field: string): string;
{ what a cell of the data counts as for a field: its value, or the number of the year, quarter or month ('' when it
  holds no date) }
function PivotItemText(sh: TSheet; r, c: Integer; const field: string): string;
{ how an item reads: 'Jan', 'Qtr1' }
function PivotItemLabel(const field, item: string): string;
{ a typed figure, date or percentage as its number }
function PivotNumber(const s: string; out x: Double): Boolean;
{ whether an item of a grouped field (the number of its year, quarter or month; '' none) passes a filter on labels }
function PivotGroupPasses(const cond: TPivotCond; const item: string): Boolean;
{ whether the column of the data holds dates }
function PivotHasDates(sh: TSheet; const def: TPivotDef; const field: string): Boolean;
procedure PivotItems(sh: TSheet; const def: TPivotDef; const field: string; list: TStrings);
{ the table of def as cells; '' or why it cannot be made }
function PivotCompute(book: TWorkbook; const def: TPivotDef; out grid: TPivotGrid): string;
{ how many filled cells outside the table's own last block it would write over }
function PivotOverwrites(sh: TSheet; const def: TPivotDef; const grid: TPivotGrid): Integer;
{ clears the last block, writes the grid at (R, C) and updates def.Rows and def.Cols; '' or why it could not }
function PivotWrite(sh: TSheet; var def: TPivotDef; const grid: TPivotGrid): string;
{ empties the table's cells }
procedure PivotClear(sh: TSheet; const def: TPivotDef);

implementation

uses Math, uLimits, uFilter, uCellFmt, uFormula, uDates, uNumFmt, uCsv, uCalc;

function PivotFieldNames(sh: TSheet; r1, c1, r2, c2: Integer): TStringArray;
var
  c, i, n: Integer;
  s, base: string;
begin
  Result := nil;
  if (sh = nil) or (r1 < 1) then exit;
  SetLength(Result, c2 - c1 + 1);
  for c := c1 to c2 do
  begin
    base := Trim(AutoText(sh, r1, c));
    if base = '' then base := 'Column ' + ColName(c);
    { two columns of one heading are told apart }
    s := base;
    n := 1;
    i := 0;
    while i < c - c1 do
      if SameText(Result[i], s) then begin Inc(n); s := base + ' ' + IntToStr(n); i := 0; end
      else Inc(i);
    Result[c - c1] := s;
  end;
end;

function PivotValueTitle(const v: TPivotValue): string;
begin
  if v.Title <> '' then Result := v.Title else Result := PivotFuncNames[v.Func] + ' of ' + v.Field;
end;

function PivotCalcIndex(const def: TPivotDef; const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(def.Calcs) do
    if SameText(def.Calcs[i].Name, name) then exit(i);
  Result := -1;
end;

function PivotUsesCalcs(const def: TPivotDef): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to High(def.Values) do
    if PivotCalcIndex(def, def.Values[i].Field) >= 0 then exit(True);
end;

function PivotSubstitute(const formula: string; names, values: TStrings): string;
var
  i, j, n: Integer;
  word: string;

  procedure Named(const name, asWritten: string);
  var
    k: Integer;
  begin
    for k := 0 to names.Count - 1 do
      if SameText(names[k], name) then
      begin
        Result := Result + values[k];
        exit;
      end;
    Result := Result + asWritten;
  end;

begin
  Result := '';
  n := Length(formula);
  i := 1;
  while i <= n do
  begin
    if formula[i] = '"' then
    begin
      j := i + 1;
      while (j <= n) and (formula[j] <> '"') do Inc(j);
      Result := Result + Copy(formula, i, j - i + 1);
      i := j + 1;
    end
    else if formula[i] = '''' then
    begin
      { a name with spaces or signs in it; two quotes stand for one }
      j := i + 1;
      word := '';
      while j <= n do
      begin
        if formula[j] = '''' then
          if (j < n) and (formula[j + 1] = '''') then Inc(j) else break;
        word := word + formula[j];
        Inc(j);
      end;
      Named(word, Copy(formula, i, j - i + 1));
      i := j + 1;
    end
    else if formula[i] in ['A'..'Z', 'a'..'z', '_', #128..#255] then
    begin
      j := i;
      while (j <= n) and (formula[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', #128..#255]) do Inc(j);
      word := Copy(formula, i, j - i);
      { a function's name is no column }
      if (j <= n) and (formula[j] = '(') then Result := Result + word
      else Named(word, word);
      i := j;
    end
    else if formula[i] in ['0'..'9'] then
    begin
      { (1E5 is a number, not the name E5) }
      j := i;
      while (j <= n) and (formula[j] in ['0'..'9', '.', 'e', 'E']) do Inc(j);
      Result := Result + Copy(formula, i, j - i);
      i := j;
    end
    else
    begin
      Result := Result + formula[i];
      Inc(i);
    end;
  end;
end;

{ works out a formula in which the columns have been replaced by numbers }
function CalcValue(calc: TCalc; const formula: string; out v: TValue): Boolean;
var
  was: TFormulaDialect;
begin
  was := FormulaDialect;
  FormulaDialect := fdOpen;
  try
    Result := calc.EvalText(formula, v);
  finally
    FormulaDialect := was;
  end;
end;

{ does the formula of a calculated field name this one? }
function Names_(const formula, name: string): Boolean;
var
  one, mark: TStringList;
begin
  one := TStringList.Create;
  mark := TStringList.Create;
  try
    one.Add(name);
    mark.Add(#1);
    Result := Pos(#1, PivotSubstitute(formula, one, mark)) > 0;
  finally
    one.Free;
    mark.Free;
  end;
end;

function PivotCalcCheck(book: TWorkbook; const def: TPivotDef; const names: TStringArray; const formula: string): string;
var
  all, ones: TStringList;
  i: Integer;
  calc: TCalc;
  scratch: TWorkbook;
  v: TValue;
  text: string;
begin
  Result := '';
  if Trim(formula) = '' then exit('Give the field a formula, such as Amount*1.1.');
  all := TStringList.Create;
  ones := TStringList.Create;
  scratch := TWorkbook.Create;
  scratch.Add('x');
  calc := TCalc.CreateBook(scratch);
  try
    for i := 0 to High(names) do begin all.Add(names[i]); ones.Add('(1)'); end;
    for i := 0 to High(def.Calcs) do begin all.Add(def.Calcs[i].Name); ones.Add('(1)'); end;
    text := PivotSubstitute(formula, all, ones);
    if (not CalcValue(calc, text, v)) or ((v.Kind = vkErr) and ((v.ErrCode = ecName) or (v.ErrCode = ecRef))) then
      Result := 'The formula is not understood. Name columns as they are headed, in quotes if a name has spaces: ''Unit Price''*Qty';
  finally
    calc.Free;
    scratch.Free;
    all.Free;
    ones.Free;
  end;
end;

function PivotPageCount(const def: TPivotDef): Integer;
var
  i, j: Integer;
  axis: Boolean;
begin
  Result := 0;
  for i := 0 to High(def.Filters) do
  begin
    axis := def.Filters[i].BySlicer;
    for j := 0 to High(def.RowFields) do axis := axis or SameText(def.RowFields[j], def.Filters[i].Field);
    for j := 0 to High(def.ColFields) do axis := axis or SameText(def.ColFields[j], def.Filters[i].Field);
    if not axis then Inc(Result);
  end;
end;

function PivotGrowSource(book: TWorkbook; var def: TPivotDef): Integer;
var
  src: TSheet;

  function HasData(r: Integer): Boolean;
  var
    c: Integer;
    cell: TCell;
    f: string;
  begin
    Result := False;
    for c := def.SC1 to def.SC2 do
    begin
      if src.Layout.PivotAt(r, c) >= 0 then exit(False);
      cell := src.Find(r, c);
      if (cell = nil) or (cell.Raw = '') then continue;
      f := UpperCase(cell.Raw);
      { adding up the lines above: counted with them it would double every figure }
      if (f[1] = '=') and ((Pos('SUM(', f) > 0) or (Pos('SUBTOTAL(', f) > 0) or (Pos('AGGREGATE(', f) > 0)) then exit(False);
      Result := True;
    end;
  end;

begin
  Result := 0;
  src := book.ById(def.SourceSheet);
  { an empty last row: what lies further down is not joined to the data }
  if (src = nil) or not HasData(def.SR2) then exit;
  while (def.SR2 < MaxRow) and HasData(def.SR2 + 1) do
  begin
    Inc(def.SR2);
    Inc(Result);
  end;
end;

function PivotBase(const field: string): string;
var
  p: Integer;
begin
  p := Pos(PivotGroupMark, field);
  if p = 0 then Result := field else Result := Copy(field, 1, p - 1);
end;

function PivotPart(const field: string): TPivotPart;
var
  p: Integer;
begin
  Result := ppNone;
  p := Pos(PivotGroupMark, field);
  if (p = 0) or (p = Length(field)) then exit;
  case field[p + 1] of
    'Y': Result := ppYear;
    'Q': Result := ppQuarter;
    'M': Result := ppMonth;
    'D': Result := ppDays;
    'N': Result := ppRange;
  end;
end;

{ a number as text that reads back the same, whatever the locale }
function PlainNumber(x: Double): string;
var
  fs: TFormatSettings;
begin
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  Result := FloatToStrF(x, ffGeneral, 15, 0, fs);
end;

function PivotRanged(const base: string; part: TPivotPart; start, step: Double): string;
var
  mark: string;
begin
  if part = ppDays then mark := 'D' else mark := 'N';
  Result := base + PivotGroupMark + mark + PlainNumber(start) + ';' + PlainNumber(step);
end;

procedure PivotSpan(const field: string; out start, step: Double);
var
  p, q: Integer;
  fs: TFormatSettings;
begin
  start := 0;
  step := 1;
  if not (PivotPart(field) in [ppDays, ppRange]) then exit;
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  p := Pos(PivotGroupMark, field);
  q := Pos(';', Copy(field, p, MaxInt));
  if q = 0 then exit;
  start := StrToFloatDef(Copy(field, p + 2, q - 3), 0, fs);
  step := StrToFloatDef(Copy(field, p + q, MaxInt), 1, fs);
  if step <= 0 then step := 1;
end;

function PivotGrouped(const base: string; part: TPivotPart): string;
const
  Marks: array[ppNone..ppMonth] of string = ('', 'Y', 'Q', 'M');
begin
  if part = ppNone then Result := base else Result := base + PivotGroupMark + Marks[part];
end;

function PivotCaption(const field: string): string;
const
  Words: array[TPivotPart] of string = ('', ' (year)', ' (quarter)', ' (month)', ' (days)', ' (ranges)');
begin
  Result := PivotBase(field) + Words[PivotPart(field)];
end;

function PivotItemText(sh: TSheet; r, c: Integer; const field: string): string;
var
  cell: TCell;
  x: Double;
  y, m, d: Integer;
  start, step: Double;
begin
  if PivotPart(field) = ppNone then exit(AutoText(sh, r, c));
  Result := '';
  cell := sh.Find(r, c);
  if (cell = nil) or not CellNumber(cell, x) then exit;
  if PivotPart(field) in [ppDays, ppRange] then
  begin
    { a group is known by where it begins }
    if PivotPart(field) = ppDays then x := Floor(x);
    PivotSpan(field, start, step);
    exit(PlainNumber(start + Floor((x - start) / step + 1e-9) * step));
  end;
  if (x < 1) or (x > LastSerial) or not SerialToDate(Trunc(x), y, m, d) then exit;
  case PivotPart(field) of
    ppYear: Result := IntToStr(y);
    ppQuarter: Result := IntToStr((m - 1) div 3 + 1);
  else
    Result := IntToStr(m);
  end;
end;

function PivotItemLabel(const field, item: string): string;
var
  n: Integer;
  lo, start, step: Double;
  fs: TFormatSettings;

  function Day(x: Double): string;
  var
    y, m, d: Integer;
  begin
    if (x >= 1) and (x <= LastSerial) and SerialToDate(Trunc(x), y, m, d) then Result := Format('%d/%d/%d', [m, d, y])
    else Result := PlainNumber(x);
  end;

begin
  Result := item;
  if PivotPart(field) in [ppDays, ppRange] then
  begin
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    if not TryStrToFloat(item, lo, fs) then exit;
    PivotSpan(field, start, step);
    if PivotPart(field) = ppRange then exit(PlainNumber(lo) + ' to ' + PlainNumber(lo + step));
    if step = 1 then exit(Day(lo));
    exit(Day(lo) + ' - ' + Day(lo + step - 1));
  end;
  n := StrToIntDef(item, 0);
  if (PivotPart(field) = ppQuarter) and (n > 0) then Result := 'Qtr' + item
  else if (PivotPart(field) = ppMonth) and (n >= 1) and (n <= 12) then Result := PivotMonths[n];
end;

function FieldColumn(const names: TStringArray; const def: TPivotDef; const field: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(names) do
    if SameText(names[i], PivotBase(field)) then exit(def.SC1 + i);
  Result := 0;
end;

{ the first thing in the column is a number shown as a date }
function PivotBounds(sh: TSheet; const def: TPivotDef; const field: string; out low, high: Double): Boolean;
var
  r, c: Integer;
  cell: TCell;
  x: Double;
begin
  Result := False;
  low := 0;
  high := 0;
  c := FieldColumn(PivotFieldNames(sh, def.SR1, def.SC1, def.SR2, def.SC2), def, field);
  if c = 0 then exit;
  for r := def.SR1 + 1 to def.SR2 do
  begin
    cell := sh.Find(r, c);
    if (cell = nil) or not CellNumber(cell, x) then continue;
    if not Result or (x < low) then low := x;
    if not Result or (x > high) then high := x;
    Result := True;
  end;
end;

function PivotHasNumbers(sh: TSheet; const def: TPivotDef; const field: string): Boolean;
var
  low, high: Double;
begin
  Result := PivotBounds(sh, def, field, low, high) and not PivotHasDates(sh, def, field);
end;

function PivotHasDates(sh: TSheet; const def: TPivotDef; const field: string): Boolean;
var
  r, c: Integer;
  cell: TCell;
  x: Double;
begin
  Result := False;
  c := FieldColumn(PivotFieldNames(sh, def.SR1, def.SC1, def.SR2, def.SC2), def, field);
  if c = 0 then exit;
  for r := def.SR1 + 1 to def.SR2 do
  begin
    cell := sh.Find(r, c);
    if (cell = nil) or (cell.Raw = '') then continue;
    exit(CellNumber(cell, x) and IsDateCode(sh.Layout.StyleOf(r, c).NumFmt));
  end;
end;

{ numbers first and as numbers, then texts without regard to case, empty last }
function CompareItems(const a, b: string): Integer;
var
  x, y: Double;
  na, nb: Boolean;
  fs: TFormatSettings;
begin
  if (a = '') or (b = '') then exit(Ord(a = '') - Ord(b = ''));
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  na := TryStrToFloat(a, x, fs);
  nb := TryStrToFloat(b, y, fs);
  if na and nb then
  begin
    if x < y then exit(-1) else if x > y then exit(1) else exit(0);
  end;
  if na <> nb then exit(Ord(nb) - Ord(na));
  Result := AnsiCompareText(a, b);
end;

function ListCompare(list: TStringList; i, j: Integer): Integer;
begin
  Result := CompareItems(list[i], list[j]);
end;

procedure PivotItems(sh: TSheet; const def: TPivotDef; const field: string; list: TStrings);
var
  names: TStringArray;
  items, seen: TStringList;
  r, c, p: Integer;
  s, key: string;
begin
  list.Clear;
  names := PivotFieldNames(sh, def.SR1, def.SC1, def.SR2, def.SC2);
  c := FieldColumn(names, def, field);
  if c = 0 then exit;
  items := TStringList.Create;
  seen := TStringList.Create;
  try
    { one of each, whatever the case; found in a sorted list, as a field can have many thousands }
    seen.Sorted := True;
    seen.CaseSensitive := True;
    for r := def.SR1 + 1 to def.SR2 do
    begin
      s := PivotItemText(sh, r, c, field);
      key := AnsiLowerCase(s);
      if not seen.Find(key, p) then
      begin
        seen.Add(key);
        items.Add(s);
      end;
    end;
    items.CustomSort(@ListCompare);
    list.Assign(items);
  finally
    seen.Free;
    items.Free;
  end;
end;

type
  { the figures of one value over some rows }
  TFigures = record
    Sum, Low, High: Double;
    Numbers, Filled: Integer;
  end;

  { one group of rows or columns: the items of its levels }
  TGroup = class
    Items: array of string;
    Totals: array of Double;      { for sorting: the first value of the group of each depth this one is in }
    Order: Integer;               { 1 smallest first, -1 largest first, 0 by labels }
  end;

function CompareGroups(a, b: Pointer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(TGroup(a).Items) do
  begin
    { two groups that part here are ordered by their totals at this depth, then by their labels }
    if (TGroup(a).Order <> 0) and (CompareItems(TGroup(a).Items[i], TGroup(b).Items[i]) <> 0) then
    begin
      if TGroup(a).Totals[i] < TGroup(b).Totals[i] then exit(-TGroup(a).Order);
      if TGroup(a).Totals[i] > TGroup(b).Totals[i] then exit(TGroup(a).Order);
    end;
    Result := CompareItems(TGroup(a).Items[i], TGroup(b).Items[i]);
    if Result <> 0 then exit;
  end;
  Result := 0;
end;

function GroupKey(const items: array of string; levels: Integer): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to levels - 1 do Result := Result + AnsiLowerCase(items[i]) + #1;
end;

function PivotNumber(const s: string; out x: Double): Boolean;
var
  raw, fmt: string;
  fs: TFormatSettings;
begin
  x := 0;
  if Trim(s) = '' then exit(False);
  raw := EntryToRaw(Trim(s), True, False, fmt);
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  Result := (raw <> '') and (raw[1] <> '''') and TryStrToFloat(raw, x, fs);
end;

function Compares(op: TPivotOp; x, a, b: Double): Boolean;
var
  eps: Double;
begin
  { sums of money do not come out to the last bit }
  eps := 1e-7;
  case op of
    poEquals: Result := Abs(x - a) < eps;
    poNotEquals: Result := Abs(x - a) >= eps;
    poGreater: Result := x > a + eps;
    poGreaterEq: Result := x > a - eps;
    poLess: Result := x < a - eps;
    poLessEq: Result := x < a + eps;
    poBetween: Result := (x > Min(a, b) - eps) and (x < Max(a, b) + eps);
    poNotBetween: Result := (x <= Min(a, b) - eps) or (x >= Max(a, b) + eps);
  else
    Result := True;
  end;
end;

{ whether an item passes a filter on labels; isNum: x is the number it stands for, compared as such }
function ItemPasses(const cond: TPivotCond; const item: string; isNum: Boolean; x: Double): Boolean;
var
  text, a: string;
  na, nb: Double;
  i: Integer;

  { 'Mar' and 'Qtr2' stand for their numbers in a grouped field }
  function Operand(const s: string; out v: Double): Boolean;
  var
    k: Integer;
    t: string;
  begin
    t := Trim(s);
    if PivotPart(cond.Field) = ppMonth then
      for k := 1 to 12 do
        if SameText(Copy(t, 1, 3), PivotMonths[k]) then begin v := k; exit(True); end;
    if (PivotPart(cond.Field) = ppQuarter) and SameText(Copy(t, 1, 3), 'Qtr') then t := Copy(t, 4, MaxInt);
    Result := PivotNumber(t, v);
  end;

begin
  text := AnsiLowerCase(PivotItemLabel(cond.Field, item));
  a := AnsiLowerCase(cond.A);
  case cond.Op of
    poBegins: Result := Copy(text, 1, Length(a)) = a;
    poNotBegins: Result := Copy(text, 1, Length(a)) <> a;
    poEnds: Result := Copy(text, Length(text) - Length(a) + 1, MaxInt) = a;
    poNotEnds: Result := Copy(text, Length(text) - Length(a) + 1, MaxInt) <> a;
    poContains: Result := Pos(a, text) > 0;
    poNotContains: Result := Pos(a, text) = 0;
    poTop, poBottom: Result := True;
  else
    if isNum and Operand(cond.A, na) then
    begin
      if not Operand(cond.B, nb) then nb := na;
      Result := Compares(cond.Op, x, na, nb);
    end
    else
    begin
      { by the alphabet; an empty item is neither before nor after anything }
      if (item = '') and not (cond.Op in [poEquals, poNotEquals]) then exit(False);
      i := AnsiCompareText(text, a);
      case cond.Op of
        poEquals: Result := i = 0;
        poNotEquals: Result := i <> 0;
        poGreater: Result := i > 0;
        poGreaterEq: Result := i >= 0;
        poLess: Result := i < 0;
        poLessEq: Result := i <= 0;
        poBetween: Result := (i >= 0) and (AnsiCompareText(text, AnsiLowerCase(cond.B)) <= 0);
      else
        Result := (i < 0) or (AnsiCompareText(text, AnsiLowerCase(cond.B)) > 0);
      end;
    end;
  end;
end;

function PivotGroupPasses(const cond: TPivotCond; const item: string): Boolean;
var
  x: Double;
  isNum: Boolean;
begin
  isNum := PivotNumber(item, x);
  Result := ItemPasses(cond, item, isNum, x);
end;

{ whether the item of row r passes a filter on labels.  Numbers and dates are compared as such. }
function LabelPasses(sh: TSheet; r, c: Integer; const cond: TPivotCond): Boolean;
var
  item: string;
  x: Double;
  cell: TCell;
begin
  item := PivotItemText(sh, r, c, cond.Field);
  if PivotPart(cond.Field) <> ppNone then exit(PivotGroupPasses(cond, item));
  cell := sh.Find(r, c);
  x := 0;
  Result := ItemPasses(cond, item, (cell <> nil) and CellNumber(cell, x), x);
end;

type
  { what a value filter adds up for one item among its neighbours }
  TTally = class
    Parent: string;
    Sum, Low, High, Total: Double;
    Numbers, Filled: Integer;
    Keep: Boolean;
  end;

function TallyByParent(a, b: Pointer): Integer;
begin
  Result := CompareStr(TTally(a).Parent, TTally(b).Parent);
  if Result = 0 then
    if TTally(a).Total > TTally(b).Total then Result := -1
    else if TTally(a).Total < TTally(b).Total then Result := 1;
end;

{ leaves in rows[0..count-1] only those whose item of the field passes: each item is judged by what it totals within
  the items of the fields before it (fields, cols: the axis; level: the field's place in it) }
procedure ValueFilter(src: TSheet; const def: TPivotDef; const cond: TPivotCond; const fields: array of string;
  const cols: array of Integer; level, valueCol: Integer; var rows: array of Integer; var count: Integer);
var
  seen: TStringList;
  list: TList;
  t: TTally;
  i, k, p, n, rank, kept: Integer;
  parent, key: string;
  a, b, d: Double;
  cell: TCell;
  of_: array of TTally;
begin
  if not PivotNumber(cond.A, a) then exit;
  if not PivotNumber(cond.B, b) then b := a;
  seen := TStringList.Create;
  list := TList.Create;
  try
    seen.Sorted := True;
    seen.CaseSensitive := True;
    SetLength(of_, count);
    for i := 0 to count - 1 do
    begin
      parent := '';
      for k := 0 to level - 1 do parent := parent + AnsiLowerCase(PivotItemText(src, rows[i], cols[k], fields[k])) + #1;
      key := parent + AnsiLowerCase(PivotItemText(src, rows[i], cols[level], fields[level]));
      if seen.Find(key, p) then t := TTally(seen.Objects[p])
      else
      begin
        t := TTally.Create;
        t.Parent := parent;
        seen.AddObject(key, t);
        list.Add(t);
      end;
      of_[i] := t;
      cell := src.Find(rows[i], valueCol);
      if (cell = nil) or (cell.Raw = '') then continue;
      Inc(t.Filled);
      if not CellNumber(cell, d) then continue;
      if (t.Numbers = 0) or (d < t.Low) then t.Low := d;
      if (t.Numbers = 0) or (d > t.High) then t.High := d;
      t.Sum := t.Sum + d;
      Inc(t.Numbers);
    end;
    for i := 0 to list.Count - 1 do
    begin
      t := TTally(list[i]);
      case def.Values[cond.Value].Func of
        pfSum: t.Total := t.Sum;
        pfCount: t.Total := t.Filled;
        pfAverage: if t.Numbers > 0 then t.Total := t.Sum / t.Numbers;
        pfMin: t.Total := t.Low;
      else
        t.Total := t.High;
      end;
      t.Keep := Compares(cond.Op, t.Total, a, b);
    end;
    if cond.Op in [poTop, poBottom] then
    begin
      { the largest (or smallest) of each parent; those level with the last one kept stay too }
      list.Sort(@TallyByParent);
      n := Max(0, Trunc(a));
      i := 0;
      while i < list.Count do
      begin
        k := i;
        while (k + 1 < list.Count) and (TTally(list[k + 1]).Parent = TTally(list[i]).Parent) do Inc(k);
        for rank := 0 to k - i do
        begin
          if cond.Op = poTop then p := i + rank else p := k - rank;
          t := TTally(list[p]);
          if rank < n then begin t.Keep := True; d := t.Total; end
          else t.Keep := (n > 0) and (Abs(t.Total - d) < 1e-7);
        end;
        i := k + 1;
      end;
    end;
    kept := 0;
    for i := 0 to count - 1 do
      if of_[i].Keep then begin rows[kept] := rows[i]; Inc(kept); end;
    count := kept;
  finally
    for i := 0 to list.Count - 1 do TObject(list[i]).Free;
    list.Free;
    seen.Free;
  end;
end;

function PivotCompute(book: TWorkbook; const def: TPivotDef; out grid: TPivotGrid): string;
var
  before: array of string;       { for running totals and differences: the lines before, of the same group }
  onItem: Boolean;
  src: TSheet;
  names: TStringArray;
  rowCols, colCols, valCols, filterCols: array of Integer;
  refCols: array of Integer;     { the columns the calculated fields name, totalled after the values }
  refNames: TStringList;
  calc: TCalc;
  scratch: TWorkbook;
  hidden: array of TStringList;
  rowGroups, colGroups: TList;
  rowSeen, colSeen, sums, spelt: TStringList;
  figures: array of TFigures;
  nr, nc, nv, headRows, labelCols, dataCols, totalRows, i, j, k, r, at, level, line: Integer;
  g: TGroup;
  cell: TCell;
  d: Double;
  keep: Boolean;
  take: array of Integer;
  taken: Integer;
  items: array of string;

  procedure Column(var cols: array of Integer; k: Integer; const field: string);
  begin
    cols[k] := FieldColumn(names, def, field);
    if (cols[k] = 0) and (Result = '') then Result := 'The source has no column "' + field + '".';
  end;

  procedure Group(const cols: array of Integer; const fields: array of string; r: Integer; seen: TStringList; groups: TList; out found: TGroup);
  var
    i, p: Integer;
    key: string;
  begin
    found := TGroup.Create;
    SetLength(found.Items, Length(cols));
    for i := 0 to High(cols) do
    begin
      { an item typed in different cases is one, spelt as it was met first }
      key := fields[i] + #1 + AnsiLowerCase(PivotItemText(src, r, cols[i], fields[i]));
      if not spelt.Find(key, p) then
      begin
        spelt.AddObject(key, TObject(PtrInt(r)));
        spelt.Find(key, p);
      end;
      found.Items[i] := PivotItemText(src, PtrInt(spelt.Objects[p]), cols[i], fields[i]);
    end;
    key := GroupKey(found.Items, Length(cols));
    if seen.Find(key, p) then
    begin
      found.Free;
      found := TGroup(seen.Objects[p]);
    end
    else
    begin
      seen.AddObject(key, found);
      groups.Add(found);
    end;
  end;

  { the figures of the rows of a group (the first rowLevels of the row items) in a column group ('*' all of them) }
  procedure Add(const rowKey, colKey: string; v: Integer; cell: TCell; always: Boolean = False);
  var
    key: string;
    p, at: Integer;
    d: Double;
  begin
    if ((cell = nil) or (cell.Raw = '')) and not always then exit;
    key := rowKey + #2 + colKey + #2 + IntToStr(v);
    if sums.Find(key, p) then at := PtrInt(sums.Objects[p])
    else
    begin
      at := Length(figures);
      SetLength(figures, at + 1);
      figures[at] := Default(TFigures);
      sums.AddObject(key, TObject(PtrInt(at)));
    end;
    Inc(figures[at].Filled);
    if (cell = nil) or not CellNumber(cell, d) then exit;
    if (figures[at].Numbers = 0) or (d < figures[at].Low) then figures[at].Low := d;
    if (figures[at].Numbers = 0) or (d > figures[at].High) then figures[at].High := d;
    figures[at].Sum := figures[at].Sum + d;
    Inc(figures[at].Numbers);
  end;

  procedure PutText(r, c: Integer; const s: string; bold: Boolean);
  begin
    grid[r][c].Kind := pcText;
    grid[r][c].Text := s;
    grid[r][c].Bold := bold;
  end;

  { an item as a label: a number stays a number }
  procedure PutItem(r, c: Integer; const field, s: string; col: Integer; bold: Boolean);
  var
    x: Double;
    fs: TFormatSettings;
  begin
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    if s = '' then PutText(r, c, '(blank)', bold)
    else if PivotPart(field) in [ppQuarter, ppMonth, ppDays, ppRange] then PutText(r, c, PivotItemLabel(field, s), bold)
    else if TryStrToFloat(s, x, fs) then
    begin
      grid[r][c].Kind := pcNumber;
      grid[r][c].Num := x;
      { a year is a plain number, not one more date }
      if PivotPart(field) = ppNone then grid[r][c].NumFmt := src.Layout.StyleOf(def.SR1 + 1, col).NumFmt;
      grid[r][c].Bold := bold;
    end
    else PutText(r, c, s, bold);
  end;

  { a calculated field over the rows of rowKey in the column colKey: its formula on the totals of the columns it
    names; False when its result is no number }
  function Worked(const rowKey, colKey: string; which, depth: Integer; out x: Double; out err: string): Boolean;
  var
    used, values: TStringList;
    i, p: Integer;
    total: Double;
    text: string;
    v: TValue;
    fs: TFormatSettings;
  begin
    x := 0;
    err := '';
    Result := False;
    if depth > 8 then begin err := '#REF!'; exit; end;
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    used := TStringList.Create;
    values := TStringList.Create;
    try
      for i := 0 to refNames.Count - 1 do
      begin
        total := 0;
        if sums.Find(rowKey + #2 + colKey + #2 + IntToStr(nv + i), p) then total := figures[PtrInt(sums.Objects[p])].Sum;
        used.Add(refNames[i]);
        values.Add('(' + FloatToStr(total, fs) + ')');
      end;
      { another calculated field named in it }
      for i := 0 to High(def.Calcs) do
        if (i <> which) and Names_(def.Calcs[which].Formula, def.Calcs[i].Name) then
        begin
          if not Worked(rowKey, colKey, i, depth + 1, total, err) then exit;
          used.Add(def.Calcs[i].Name);
          values.Add('(' + FloatToStr(total, fs) + ')');
        end;
      text := PivotSubstitute(def.Calcs[which].Formula, used, values);
      if not CalcValue(calc, text, v) then err := '#NAME?'
      else if v.Kind in [vkErr, vkNA] then err := ErrText(v)
      else if v.Kind = vkNum then
      begin
        x := v.Num;
        Result := True;
      end;
    finally
      used.Free;
      values.Free;
    end;
  end;

  { value v over the rows of rowKey in the column colKey; False when there is nothing }
  function Figure(const rowKey, colKey: string; v: Integer; out x: Double): Boolean;
  var
    p: Integer;
    f: TFigures;
    func: TPivotFunc;
    err: string;
  begin
    x := 0;
    Result := False;
    if not sums.Find(rowKey + #2 + colKey + #2 + IntToStr(v), p) then exit;
    if PivotCalcIndex(def, def.Values[v].Field) >= 0 then
      exit(Worked(rowKey, colKey, PivotCalcIndex(def, def.Values[v].Field), 0, x, err));
    f := figures[PtrInt(sums.Objects[p])];
    func := def.Values[v].Func;
    if (func in [pfAverage, pfMin, pfMax]) and (f.Numbers = 0) then exit;
    Result := True;
    case func of
      pfSum: x := f.Sum;
      pfCount: x := f.Filled;
      pfAverage: x := f.Sum / f.Numbers;
      pfMin: x := f.Low;
    else
      x := f.High;
    end;
  end;

  procedure PutFigure(r, c: Integer; const rowKey, colKey: string; v: Integer; bold: Boolean);
  var
    x, whole: Double;
    found: Boolean;
    k: Integer;
    err: string;
  begin
    grid[r][c].Bold := bold;
    if def.Values[v].Show in [shRunning, shDifference] then
    begin
      { totals have none: these run down the items of one group }
      if not onItem then exit;
      found := Figure(rowKey, colKey, v, x);
      if def.Values[v].Show = shRunning then
        for k := 0 to High(before) do
        begin
          if Figure(before[k], colKey, v, whole) then begin x := x + whole; found := True; end;
        end
      else
      begin
        if Length(before) = 0 then exit;
        if Figure(before[High(before)], colKey, v, whole) then found := True;
        x := x - whole;
      end;
      if not found then exit;
    end
    else if not Figure(rowKey, colKey, v, x) then
    begin
      { a division by nothing is shown for what it is }
      k := PivotCalcIndex(def, def.Values[v].Field);
      if (k >= 0) and sums.Find(rowKey + #2 + colKey + #2 + IntToStr(v), k) then
        if not Worked(rowKey, colKey, PivotCalcIndex(def, def.Values[v].Field), 0, x, err) and (err <> '') then
          PutText(r, c, err, bold);
      exit;
    end;
    if def.Values[v].Show in [shOfTotal, shOfRow, shOfColumn] then
    begin
      case def.Values[v].Show of
        shOfTotal: found := Figure('', '*', v, whole);
        shOfRow: found := Figure(rowKey, '*', v, whole);
      else
        found := Figure('', colKey, v, whole);
      end;
      if (not found) or (whole = 0) then exit;
      x := x / whole;
    end;
    grid[r][c].Kind := pcNumber;
    grid[r][c].Num := x;
    if def.Values[v].Show in [shOfTotal, shOfRow, shOfColumn] then grid[r][c].NumFmt := '0.00%'
    else if (def.Values[v].Func <> pfCount) and (valCols[v] > 0) then grid[r][c].NumFmt := src.Layout.StyleOf(def.SR1 + 1, valCols[v]).NumFmt;
  end;

  { the first value over the rows of a group }
  function GroupTotal(const rowKey: string; out x: Double): Boolean;
  var
    p: Integer;
    f: TFigures;
  begin
    x := 0;
    Result := sums.Find(rowKey + #2 + '*' + #2 + '0', p);
    if not Result then exit;
    if PivotCalcIndex(def, def.Values[0].Field) >= 0 then exit(Figure(rowKey, '*', 0, x));
    f := figures[PtrInt(sums.Objects[p])];
    case def.Values[0].Func of
      pfSum: x := f.Sum;
      pfCount: x := f.Filled;
      pfAverage: if f.Numbers > 0 then x := f.Sum / f.Numbers;
      pfMin: x := f.Low;
    else
      x := f.High;
    end;
  end;

  { leaves out the lines that total zero and puts the rest in order }
  procedure Arrange;
  var
    i, level: Integer;
    g: TGroup;
    x: Double;
  begin
    for i := rowGroups.Count - 1 downto 0 do
    begin
      g := TGroup(rowGroups[i]);
      { a sum of money that cancels out can leave a crumb behind }
      if def.HideZero and GroupTotal(GroupKey(g.Items, nr), x) and (Abs(x) < 1e-7) then
      begin
        rowGroups.Delete(i);
        g.Free;
        Continue;
      end;
      g.Order := 0;
      if def.Sort = psSmallest then g.Order := 1
      else if def.Sort = psLargest then g.Order := -1;
      SetLength(g.Totals, nr);
      for level := 0 to nr - 1 do GroupTotal(GroupKey(g.Items, level + 1), g.Totals[level]);
    end;
  end;

  function ValueTitle(v: Integer): string;
  begin
    Result := PivotValueTitle(def.Values[v]);
  end;

  { the figures of row r of the grid, for the row group key }
  procedure FigureRow(r: Integer; const rowKey: string; bold: Boolean);
  var
    c, v: Integer;
  begin
    if nc = 0 then
    begin
      for v := 0 to nv - 1 do PutFigure(r, labelCols + v, rowKey, '*', v, bold);
      exit;
    end;
    for c := 0 to colGroups.Count - 1 do
      for v := 0 to nv - 1 do
        PutFigure(r, labelCols + c * nv + v, rowKey, GroupKey(TGroup(colGroups[c]).Items, nc), v, bold);
    for v := 0 to nv - 1 do PutFigure(r, labelCols + colGroups.Count * nv + v, rowKey, '*', v, True);
  end;

  { how many items of the group at i are those of the one before it }
  function SameAs(groups: TList; i, levels: Integer): Integer;
  begin
    Result := 0;
    if i = 0 then exit;
    while (Result < levels) and AnsiSameText(TGroup(groups[i]).Items[Result], TGroup(groups[i - 1]).Items[Result]) do Inc(Result);
  end;

begin
  Result := '';
  grid := nil;
  before := nil;
  onItem := False;
  src := book.ById(def.SourceSheet);
  if src = nil then exit('The data of this pivot table is gone.');
  if def.SR2 <= def.SR1 then exit('The source needs a row of headings and data below it.');
  names := PivotFieldNames(src, def.SR1, def.SC1, def.SR2, def.SC2);
  nr := Length(def.RowFields);
  nc := Length(def.ColFields);
  nv := Length(def.Values);
  if nv = 0 then exit('Choose at least one value to total.');
  SetLength(rowCols, nr);
  SetLength(colCols, nc);
  SetLength(valCols, nv);
  SetLength(filterCols, Length(def.Filters));
  for i := 0 to nr - 1 do Column(rowCols, i, def.RowFields[i]);
  for i := 0 to nc - 1 do Column(colCols, i, def.ColFields[i]);
  refNames := TStringList.Create;
  refCols := nil;
  { (a calculated value has no column of its own) }
  for i := 0 to nv - 1 do
    if PivotCalcIndex(def, def.Values[i].Field) < 0 then Column(valCols, i, def.Values[i].Field)
    else valCols[i] := 0;
  for i := 0 to High(def.Calcs) do
    for j := 0 to High(names) do
      if Names_(def.Calcs[i].Formula, names[j]) and (refNames.IndexOf(names[j]) < 0) then
      begin
        refNames.Add(names[j]);
        SetLength(refCols, Length(refCols) + 1);
        refCols[High(refCols)] := def.SC1 + j;
      end;
  for i := 0 to High(def.Conds) do
    if def.Conds[i].ByValue and (def.Conds[i].Value >= 0) and (def.Conds[i].Value < nv) and
       (valCols[def.Conds[i].Value] = 0) and (Result = '') then Result := 'A filter by value cannot use a calculated field.';
  for i := 0 to High(def.Filters) do Column(filterCols, i, def.Filters[i].Field);
  if Result <> '' then begin refNames.Free; exit; end;
  { the formulas of calculated fields are worked on a workbook of their own: a second calculator on the user's
    would stop the first from following changes when it is thrown away }
  calc := nil;
  scratch := nil;
  if PivotUsesCalcs(def) then
  begin
    scratch := TWorkbook.Create;
    scratch.Add('x');
    calc := TCalc.CreateBook(scratch);
  end;
  figures := nil;
  rowGroups := TList.Create;
  colGroups := TList.Create;
  rowSeen := TStringList.Create;
  colSeen := TStringList.Create;
  sums := TStringList.Create;
  spelt := TStringList.Create;
  SetLength(hidden, Length(def.Filters));
  try
    rowSeen.Sorted := True; rowSeen.CaseSensitive := True;
    colSeen.Sorted := True; colSeen.CaseSensitive := True;
    sums.Sorted := True; sums.CaseSensitive := True;
    spelt.Sorted := True; spelt.CaseSensitive := True;
    for i := 0 to High(def.Filters) do
    begin
      hidden[i] := TStringList.Create;
      hidden[i].StrictDelimiter := True;
      hidden[i].Delimiter := #10;
      hidden[i].QuoteChar := #0;
      hidden[i].DelimitedText := def.Filters[i].Hidden;
      if def.Filters[i].Hidden = '' then hidden[i].Add('');
      if def.Filters[i].Hidden = PivotAllItems then hidden[i].Clear;
    end;
    { the rows that pass: first the items left out, then the filters on labels, then those on values }
    SetLength(take, def.SR2 - def.SR1);
    taken := 0;
    for r := def.SR1 + 1 to def.SR2 do
    begin
      { a row with nothing in it is no data }
      keep := False;
      for j := def.SC1 to def.SC2 do
      begin
        cell := src.Find(r, j);
        if (cell <> nil) and (cell.Raw <> '') then keep := True;
      end;
      for i := 0 to High(def.Filters) do
        for k := 0 to hidden[i].Count - 1 do
          if AnsiSameText(hidden[i][k], PivotItemText(src, r, filterCols[i], def.Filters[i].Field)) then keep := False;
      for i := 0 to High(def.Conds) do
        if keep and not def.Conds[i].ByValue then
        begin
          k := FieldColumn(names, def, def.Conds[i].Field);
          if (k > 0) and not LabelPasses(src, r, k, def.Conds[i]) then keep := False;
        end;
      if keep then begin take[taken] := r; Inc(taken); end;
    end;
    { outer fields first, so that an inner one is judged within what is left of them }
    for level := 0 to Max(nr, nc) - 1 do
      for i := 0 to High(def.Conds) do
        if def.Conds[i].ByValue and (def.Conds[i].Value >= 0) and (def.Conds[i].Value < nv) then
        begin
          if (level < nr) and SameText(def.Conds[i].Field, def.RowFields[level]) then
            ValueFilter(src, def, def.Conds[i], def.RowFields, rowCols, level, valCols[def.Conds[i].Value], take, taken);
          if (level < nc) and SameText(def.Conds[i].Field, def.ColFields[level]) then
            ValueFilter(src, def, def.Conds[i], def.ColFields, colCols, level, valCols[def.Conds[i].Value], take, taken);
        end;
    for line := 0 to taken - 1 do
    begin
      r := take[line];
      items := nil;
      if nr > 0 then begin Group(rowCols, def.RowFields, r, rowSeen, rowGroups, g); items := g.Items; end;
      if nc > 0 then Group(colCols, def.ColFields, r, colSeen, colGroups, g);
      for i := 0 to nv - 1 do
      begin
        keep := valCols[i] = 0;          { a calculated value is there wherever there are rows }
        if keep then cell := nil else cell := src.Find(r, valCols[i]);
        for level := 0 to nr do
        begin
          { the grand total (level 0), each subtotal and the row itself }
          if nc > 0 then Add(GroupKey(items, level), GroupKey(g.Items, nc), i, cell, keep);
          Add(GroupKey(items, level), '*', i, cell, keep);
        end;
      end;
      for i := 0 to High(refCols) do
      begin
        cell := src.Find(r, refCols[i]);
        for level := 0 to nr do
        begin
          if nc > 0 then Add(GroupKey(items, level), GroupKey(g.Items, nc), nv + i, cell);
          Add(GroupKey(items, level), '*', nv + i, cell);
        end;
      end;
      if Int64(Max(1, rowGroups.Count)) * Max(1, colGroups.Count) * nv > MaxPivotCells then
        exit('The table would be too large: put fewer fields in Rows and Columns.');
    end;
    if nr > 0 then Arrange;
    rowGroups.Sort(@CompareGroups);
    colGroups.Sort(@CompareGroups);

    { the shape: headings, a line a row group with subtotals after the outer groups, a grand total }
    labelCols := Max(1, nr);
    if nc = 0 then begin headRows := 1; dataCols := nv; end
    else begin headRows := nc + 1; dataCols := (colGroups.Count + 1) * nv; end;
    totalRows := headRows + 1;
    if nr > 0 then
    begin
      Inc(totalRows, rowGroups.Count);
      for i := 0 to rowGroups.Count - 1 do
      begin
        level := 0;
        if i < rowGroups.Count - 1 then level := SameAs(rowGroups, i + 1, nr);
        if level < nr - 1 then Inc(totalRows, nr - 1 - level);
      end;
    end
    else Dec(totalRows);                 { without row fields the grand total is the only line }
    if nr = 0 then totalRows := headRows + 1;
    if Int64(totalRows) * (labelCols + dataCols) > MaxPivotCells then
      exit('The table would be too large: put fewer fields in Rows and Columns.');
    SetLength(grid, totalRows, labelCols + dataCols);

    { headings }
    for i := 0 to nr - 1 do PutText(headRows - 1, i, PivotCaption(def.RowFields[i]), True);
    if nc = 0 then
      for i := 0 to nv - 1 do PutText(0, labelCols + i, ValueTitle(i), True)
    else
    begin
      for i := 0 to nc - 1 do PutText(i, 0, PivotCaption(def.ColFields[i]), True);
      for j := 0 to colGroups.Count - 1 do
      begin
        for i := SameAs(colGroups, j, nc) to nc - 1 do
          PutItem(i, labelCols + j * nv, def.ColFields[i], TGroup(colGroups[j]).Items[i], colCols[i], True);
        for k := 0 to nv - 1 do PutText(headRows - 1, labelCols + j * nv + k, ValueTitle(k), True);
      end;
      PutText(0, labelCols + colGroups.Count * nv, 'Total', True);
      for k := 0 to nv - 1 do PutText(headRows - 1, labelCols + colGroups.Count * nv + k, ValueTitle(k), True);
      { the names of the column fields share their rows with the row headings }
      if nr > 0 then
        for i := 0 to nr - 1 do PutText(headRows - 1, i, PivotCaption(def.RowFields[i]), True);
    end;

    { the body }
    line := headRows;
    if nr > 0 then
      for i := 0 to rowGroups.Count - 1 do
      begin
        g := TGroup(rowGroups[i]);
        for at := Min(SameAs(rowGroups, i, nr), nr - 1) to nr - 1 do PutItem(line, at, def.RowFields[at], g.Items[at], rowCols[at], False);
        { the lines before this one in the same outer group }
        if (i = 0) or (SameAs(rowGroups, i, nr) < nr - 1) then before := nil;
        onItem := True;
        FigureRow(line, GroupKey(g.Items, nr), False);
        onItem := False;
        SetLength(before, Length(before) + 1);
        before[High(before)] := GroupKey(g.Items, nr);
        Inc(line);
        level := 0;
        if i < rowGroups.Count - 1 then level := SameAs(rowGroups, i + 1, nr);
        { the groups that end here, the innermost first }
        for at := nr - 1 downto level + 1 do
        begin
          { spelt as at the start of the group, where it is shown }
          level := i;
          while (level > 0) and (SameAs(rowGroups, level, at) >= at) do Dec(level);
          if g.Items[at - 1] = '' then PutText(line, at - 1, '(blank) total', True)
          else PutText(line, at - 1, PivotItemLabel(def.RowFields[at - 1], TGroup(rowGroups[level]).Items[at - 1]) + ' total', True);
          FigureRow(line, GroupKey(g.Items, at), True);
          Inc(line);
        end;
      end;
    PutText(line, 0, 'Grand total', True);
    FigureRow(line, '', True);
  finally
    for i := 0 to High(hidden) do hidden[i].Free;
    for i := 0 to rowGroups.Count - 1 do TObject(rowGroups[i]).Free;
    for i := 0 to colGroups.Count - 1 do TObject(colGroups[i]).Free;
    rowGroups.Free;
    colGroups.Free;
    rowSeen.Free;
    colSeen.Free;
    sums.Free;
    spelt.Free;
    refNames.Free;
    calc.Free;
    scratch.Free;
  end;
end;

function Filled(sh: TSheet; r, c: Integer): Boolean;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  Result := (cell <> nil) and (cell.Raw <> '');
end;

function PivotOverwrites(sh: TSheet; const def: TPivotDef; const grid: TPivotGrid): Integer;
var
  i, j: Integer;
begin
  Result := 0;
  for i := 0 to High(grid) do
    for j := 0 to High(grid[i]) do
      if ((i >= def.Rows) or (j >= def.Cols)) and Filled(sh, def.R + i, def.C + j) then Inc(Result);
end;

{ the looks a table gives its cells are its own: they go with it }
procedure PivotClear(sh: TSheet; const def: TPivotDef);
var
  i, j: Integer;
  st: TCellStyle;
begin
  for i := 0 to def.Rows - 1 do
    for j := 0 to def.Cols - 1 do
    begin
      sh.Remove(def.R + i, def.C + j);
      st := sh.Layout.StyleOf(def.R + i, def.C + j);
      if st.Bold or (st.NumFmt <> '') then
      begin
        st.Bold := False;
        st.NumFmt := '';
        sh.Layout.SetStyle(def.R + i, def.C + j, st);
      end;
    end;
end;

function PivotWrite(sh: TSheet; var def: TPivotDef; const grid: TPivotGrid): string;
var
  i, j, h, w: Integer;
  st: TCellStyle;
  cell: TPivotCell;
  need: Double;
begin
  Result := '';
  h := Length(grid);
  if h = 0 then exit('There is nothing to show.');
  w := Length(grid[0]);
  if (def.R + h - 1 > MaxRow) or (def.C + w - 1 > MaxCol) then
    exit('The table (' + IntToStr(h) + ' rows by ' + IntToStr(w) + ' columns) does not fit on the sheet here.');
  PivotClear(sh, def);
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do
    begin
      cell := grid[i][j];
      case cell.Kind of
        pcText: sh.Put(def.R + i, def.C + j, '''' + cell.Text);
        pcNumber: sh.Put(def.R + i, def.C + j, NumToRaw(cell.Num));
      else
        sh.Remove(def.R + i, def.C + j);
      end;
      st := sh.Layout.StyleOf(def.R + i, def.C + j);
      if (st.Bold <> cell.Bold) or (st.NumFmt <> cell.NumFmt) then
      begin
        st.Bold := cell.Bold;
        st.NumFmt := cell.NumFmt;
        sh.Layout.SetStyle(def.R + i, def.C + j, st);
      end;
    end;
  def.Rows := h;
  def.Cols := w;
  { columns are widened for what was filled, never narrowed }
  for j := 0 to w - 1 do
  begin
    need := 0;
    for i := 0 to h - 1 do
      if grid[i][j].Kind = pcText then need := Max(need, Length(UTF8Decode(grid[i][j].Text)) * 6.5 + 10)
      else if grid[i][j].Kind = pcNumber then need := Max(need, Length(NumToRaw(grid[i][j].Num)) * 6 + 10);
    need := Min(need, 240);
    if need > sh.Layout.ColWidth(def.C + j) then sh.Layout.SetColWidth(def.C + j, need);
  end;
end;

end.
