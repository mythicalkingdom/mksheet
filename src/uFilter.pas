{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Filtering rows of a block of data (no GUI): the rows that do not match are hidden, nothing is deleted or moved. }
unit uFilter;
{$mode objfpc}{$H+}

interface

uses Classes, uSheet;

type
  TFilterOp = (foEquals, foNotEquals, foContains, foBeginsWith, foGreater, foLess, foGreaterEq, foLessEq, foEmpty, foNotEmpty, foEndsWith);

const
  FilterOpNames: array[TFilterOp] of string = (
    'equals', 'does not equal', 'contains', 'begins with', 'is greater than', 'is less than',
    'is greater than or equal to', 'is less than or equal to', 'is empty', 'is not empty', 'ends with');

{ does the cell of (r, c) meet the condition?  Numbers compare as numbers when the value is a number too, else as text
  (upper and lower case alike) }
function CellMeets(sh: TSheet; r, c: Integer; op: TFilterOp; const value: string): Boolean;

{ hides the rows of g (without the title row when hasHeader) whose cell in col does not meet the condition; rows that are
  hidden already stay hidden.  Returns the number of rows that are shown after it. }
function FilterRows(sh: TSheet; const g: TRange; hasHeader: Boolean; col: Integer; op: TFilterOp; const value: string): Integer;

{ shows every hidden row of g }
procedure ShowAllRows(sh: TSheet; const g: TRange);

{ AutoFilter: what a cell shows as a value to choose (numbers as they are, text as typed; '' for an empty cell) }
function AutoText(sh: TSheet; r, c: Integer): string;

{ the different values of the column below the header row of the AutoFilter range, sorted (numbers first, as numbers) }
procedure AutoValues(sh: TSheet; col: Integer; list: TStrings);

{ shows the rows of the AutoFilter range, then hides those that miss a chosen value; returns the number of rows shown }
function ApplyAutoFilter(sh: TSheet): Integer;

const
  { an AutoFilter choice that starts with this is a rule (">100", "<>0", "*north*") rather than a value to equal }
  AutoRule = #1;
  { and one that starts with this is several values, any of which will do; AutoSep stands between them }
  AutoAny = #2;
  AutoSep = #3;

{ the criterion for a choice of values ('' for the blank cells), and the values of a criterion that is not a rule }
function ChoiceOf(values: TStrings): string;
procedure ChoicesIn(const criterion: string; values: TStrings);

{ true when the row is hidden by the sheet's AutoFilter (copying and deleting pass over such rows) }
function FilteredOut(sh: TSheet; r: Integer): Boolean;

{ What can be filtered on a sheet: its AutoFilter, and each table that has the buttons }
type
  TFilterArea = record
    Head, Last, C1, C2: Integer;     { the row with the buttons, the last row of data, the columns }
    Table: Integer;                  { which table, or -1 for the sheet's AutoFilter }
  end;

function FilterAreas(sh: TSheet; out list: array of TFilterArea): Integer;
function TableFilterArea(sh: TSheet; t: Integer): TFilterArea;
{ the area whose button cell (r, c) has }
function FilterAreaAt(sh: TSheet; r, c: Integer; out a: TFilterArea): Boolean;
function AreaCriterion(sh: TSheet; const a: TFilterArea; col: Integer; out value: string): Boolean;
function AreaFiltered(sh: TSheet; const a: TFilterArea; col: Integer): Boolean;     { a choice is made, workable or not }
procedure SetAreaCriterion(sh: TSheet; const a: TFilterArea; col: Integer; const value: string; on: Boolean);
procedure AreaValues(sh: TSheet; const a: TFilterArea; col: Integer; list: TStrings);
{ shows and hides the rows by every choice made; changed: the area just set, whose rows are all looked at again.
  Returns how many of its rows show. }
function ApplyFilters(sh: TSheet; const changed: TFilterArea): Integer;

implementation

uses SysUtils, uFormula, uStyles;

function CellMeets(sh: TSheet; r, c: Integer; op: TFilterOp; const value: string): Boolean;
var
  cell: TCell;
  isNum, vNum: Boolean;
  num, want: Double;
  txt: string;
  cmp: Integer;
  fs: TFormatSettings;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then Exit(op in [foEmpty, foNotEquals]);
  if op = foEmpty then Exit(False);
  if op = foNotEmpty then Exit(True);
  isNum := False;
  num := 0;
  txt := '';
  if cell.Formula <> nil then
  begin
    case cell.Val.Kind of
      vkNum: begin isNum := True; num := cell.Val.Num; end;
      vkStr: txt := cell.Val.Str;
    else
      txt := '#ERR';
    end;
  end
  else if IsNumberLiteral(cell.Raw, num) then isNum := True
  else if cell.Raw[1] in LabelPrefixes then txt := Copy(cell.Raw, 2, MaxInt)
  else txt := cell.Raw;
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  vNum := TryStrToFloat(Trim(StringReplace(value, ',', '.', [])), want, fs);
  if isNum then txt := FloatToStr(num, fs);
  if isNum and vNum then
  begin
    if num < want then cmp := -1 else if num > want then cmp := 1 else cmp := 0;
  end
  else
  begin
    { a number against a word: as text }
    cmp := CompareText(txt, value);
    if op in [foGreater, foLess, foGreaterEq, foLessEq] then
    begin
      if isNum <> vNum then Exit(False);       { a number is not greater than a word }
    end;
  end;
  case op of
    foEquals: Result := cmp = 0;
    foNotEquals: Result := cmp <> 0;
    foContains: Result := Pos(LowerCase(value), LowerCase(txt)) > 0;
    foBeginsWith: Result := Copy(LowerCase(txt), 1, Length(value)) = LowerCase(value);
    foEndsWith: Result := (Length(txt) >= Length(value)) and (Copy(LowerCase(txt), Length(txt) - Length(value) + 1, MaxInt) = LowerCase(value));
    foGreater: Result := cmp > 0;
    foLess: Result := cmp < 0;
    foGreaterEq: Result := cmp >= 0;
    foLessEq: Result := cmp <= 0;
  else
    Result := False;
  end;
end;

function FilterRows(sh: TSheet; const g: TRange; hasHeader: Boolean; col: Integer; op: TFilterOp; const value: string): Integer;
var
  r, r1: Integer;
begin
  r1 := g.R1;
  if hasHeader then Inc(r1);
  Result := 0;
  for r := r1 to g.R2 do
  begin
    if not sh.Layout.RowHidden(r) then
    begin
      if CellMeets(sh, r, col, op, value) then Inc(Result)
      else sh.Layout.SetRowHidden(r, True);
    end;
  end;
end;

procedure ShowAllRows(sh: TSheet; const g: TRange);
var
  r: Integer;
begin
  for r := g.R1 to g.R2 do sh.Layout.SetRowHidden(r, False);
end;

function AutoText(sh: TSheet; r, c: Integer): string;
var
  cell: TCell;
  num: Double;
  fs: TFormatSettings;
begin
  Result := '';
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit;
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  if cell.Formula <> nil then
  begin
    case cell.Val.Kind of
      vkNum: Result := FloatToStr(cell.Val.Num, fs);
      vkStr: Result := cell.Val.Str;
    else
      Result := '#ERR';
    end;
  end
  else if IsNumberLiteral(cell.Raw, num) then Result := FloatToStr(num, fs)
  else if cell.Raw[1] in LabelPrefixes then Result := Copy(cell.Raw, 2, MaxInt)
  else Result := cell.Raw;
end;

function ChoiceOf(values: TStrings): string;
var
  i: Integer;
begin
  if values.Count = 0 then exit('');
  Result := values[0];
  if values.Count = 1 then exit;
  Result := AutoAny + Result;
  for i := 1 to values.Count - 1 do Result := Result + AutoSep + values[i];
end;

procedure ChoicesIn(const criterion: string; values: TStrings);
var
  p, start: Integer;
begin
  values.Clear;
  if Copy(criterion, 1, 1) <> AutoAny then
  begin
    values.Add(criterion);
    exit;
  end;
  start := 2;
  for p := 2 to Length(criterion) do
    if criterion[p] = AutoSep then
    begin
      values.Add(Copy(criterion, start, p - start));
      start := p + 1;
    end;
  values.Add(Copy(criterion, start, MaxInt));
end;

function SheetArea(sh: TSheet): TFilterArea;
begin
  Result.Head := sh.Layout.AutoR1;
  Result.Last := sh.Layout.AutoR2;
  Result.C1 := sh.Layout.AutoC1;
  Result.C2 := sh.Layout.AutoC2;
  Result.Table := -1;
end;

function TableFilterArea(sh: TSheet; t: Integer): TFilterArea;
begin
  with sh.Layout.Tables[t] do
  begin
    Result.Head := R1;
    Result.Last := R2 - Ord(Totals);
    Result.C1 := C1;
    Result.C2 := C2;
  end;
  Result.Table := t;
end;

function FilterAreas(sh: TSheet; out list: array of TFilterArea): Integer;
var
  t: Integer;
begin
  Result := 0;
  if sh.Layout.AutoOn and (Result <= High(list)) then
  begin
    list[Result] := SheetArea(sh);
    Inc(Result);
  end;
  for t := 0 to High(sh.Layout.Tables) do
    with sh.Layout.Tables[t] do
      if Filter and Header and (Result <= High(list)) then
      begin
        list[Result] := TableFilterArea(sh, t);
        Inc(Result);
      end;
end;

function FilterAreaAt(sh: TSheet; r, c: Integer; out a: TFilterArea): Boolean;
var
  list: array[0..63] of TFilterArea;
  i: Integer;
begin
  for i := 0 to FilterAreas(sh, list) - 1 do
  begin
    a := list[i];
    if (r = a.Head) and (c >= a.C1) and (c <= a.C2) then exit(True);
  end;
  a := Default(TFilterArea);
  Result := False;
end;

function AreaCriterion(sh: TSheet; const a: TFilterArea; col: Integer; out value: string): Boolean;
var
  k: Integer;
begin
  value := '';
  if a.Table < 0 then
  begin
    k := sh.Layout.AutoCrit(col);
    Result := k >= 0;
    if Result then value := sh.Layout.AutoVals[k];
  end
  else
    with sh.Layout.Tables[a.Table].Columns[col - a.C1] do
    begin
      Result := Filtered;
      if Result then value := Criterion;
    end;
end;

function AreaFiltered(sh: TSheet; const a: TFilterArea; col: Integer): Boolean;
var
  s: string;
begin
  Result := AreaCriterion(sh, a, col, s) or ((a.Table >= 0) and (sh.Layout.Tables[a.Table].Columns[col - a.C1].FilterRaw <> ''));
end;

procedure SetAreaCriterion(sh: TSheet; const a: TFilterArea; col: Integer; const value: string; on: Boolean);
var
  i: Integer;
begin
  if a.Table < 0 then
  begin
    sh.Layout.SetAutoCrit(col, value, on);
    exit;
  end;
  with sh.Layout do
  begin
    { (a copy: what Undo holds is not to change with it) }
    Tables[a.Table].Columns := Copy(Tables[a.Table].Columns);
    { a choice of the file's that cannot be worked gives way once another is made }
    for i := 0 to High(Tables[a.Table].Columns) do Tables[a.Table].Columns[i].FilterRaw := '';
    Tables[a.Table].Columns[col - a.C1].Filtered := on;
    Tables[a.Table].Columns[col - a.C1].Criterion := value;
  end;
end;

procedure AreaValues(sh: TSheet; const a: TFilterArea; col: Integer; list: TStrings);
var
  r: Integer;
  s: string;
  seen: TStringList;
begin
  list.Clear;
  seen := TStringList.Create;
  try
    seen.Sorted := True;
    seen.CaseSensitive := False;
    seen.Duplicates := dupIgnore;
    for r := a.Head + 1 to a.Last do
    begin
      s := AutoText(sh, r, col);
      if s <> '' then seen.Add(s);
    end;
    list.Assign(seen);
  finally
    seen.Free;
  end;
end;

procedure AutoValues(sh: TSheet; col: Integer; list: TStrings);
begin
  list.Clear;
  if sh.Layout.AutoOn then AreaValues(sh, SheetArea(sh), col, list);
end;

function HasChoice(sh: TSheet; const a: TFilterArea): Boolean;
var
  c: Integer;
begin
  for c := a.C1 to a.C2 do
    if AreaFiltered(sh, a, c) then exit(True);
  Result := False;
end;

function FilteredOut(sh: TSheet; r: Integer): Boolean;
var
  list: array[0..63] of TFilterArea;
  i: Integer;
begin
  Result := False;
  if not sh.Layout.RowHidden(r) then exit;
  for i := 0 to FilterAreas(sh, list) - 1 do
    if (r > list[i].Head) and (r <= list[i].Last) and HasChoice(sh, list[i]) then exit(True);
end;

{ a comparison in front, or * at either end }
function MeetsRule(sh: TSheet; r, c: Integer; rule: string): Boolean;
var
  op: TFilterOp;
  starts, ends: Boolean;
  n: Integer;
begin
  op := foEquals;
  n := 2;
  if Copy(rule, 1, 2) = '<>' then op := foNotEquals
  else if Copy(rule, 1, 2) = '>=' then op := foGreaterEq
  else if Copy(rule, 1, 2) = '<=' then op := foLessEq
  else
  begin
    n := 1;
    if Copy(rule, 1, 1) = '>' then op := foGreater
    else if Copy(rule, 1, 1) = '<' then op := foLess
    else if Copy(rule, 1, 1) <> '=' then n := 0;
  end;
  Delete(rule, 1, n);
  if rule = '' then
  begin
    if op = foNotEquals then exit(CellMeets(sh, r, c, foNotEmpty, ''));
    exit(CellMeets(sh, r, c, foEmpty, ''));
  end;
  starts := rule[1] = '*';
  ends := rule[Length(rule)] = '*';
  if (op in [foEquals, foNotEquals]) and (starts or ends) then
  begin
    rule := StringReplace(rule, '*', '', [rfReplaceAll]);
    if starts and ends then Result := CellMeets(sh, r, c, foContains, rule)
    else if ends then Result := CellMeets(sh, r, c, foBeginsWith, rule)
    else Result := CellMeets(sh, r, c, foEndsWith, rule);
    if op = foNotEquals then Result := not Result;
    exit;
  end;
  Result := CellMeets(sh, r, c, op, rule);
end;

function Meets(sh: TSheet; const a: TFilterArea; r: Integer): Boolean;
var
  c, i: Integer;
  value, text: string;
  list: TStringList;
  found: Boolean;
begin
  for c := a.C1 to a.C2 do
    if AreaCriterion(sh, a, c, value) then
      if Copy(value, 1, 1) = AutoRule then
      begin
        if not MeetsRule(sh, r, c, Copy(value, 2, MaxInt)) then exit(False);
      end
      else
      begin
        text := AutoText(sh, r, c);
        list := TStringList.Create;
        try
          ChoicesIn(value, list);
          found := False;
          for i := 0 to list.Count - 1 do
            if CompareText(text, list[i]) = 0 then found := True;
        finally
          list.Free;
        end;
        if not found then exit(False);
      end;
  Result := True;
end;

function ApplyFilters(sh: TSheet; const changed: TFilterArea): Integer;
var
  list: array[0..63] of TFilterArea;
  n, r, i: Integer;
  ok: Boolean;
begin
  Result := 0;
  n := FilterAreas(sh, list);
  { every row of the area just set, and of the others where a choice is made: a row shows when all of them pass it }
  for r := changed.Head + 1 to changed.Last do
  begin
    ok := True;
    for i := 0 to n - 1 do
      if (r > list[i].Head) and (r <= list[i].Last) and not Meets(sh, list[i], r) then ok := False;
    sh.Layout.SetRowHidden(r, not ok);
    if ok then Inc(Result);
  end;
end;

function ApplyAutoFilter(sh: TSheet): Integer;
begin
  Result := 0;
  if sh.Layout.AutoOn then Result := ApplyFilters(sh, SheetArea(sh));
end;

end.
