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

procedure AutoValues(sh: TSheet; col: Integer; list: TStrings);
var
  r: Integer;
  s: string;
  seen: TStringList;
begin
  list.Clear;
  if not sh.Layout.AutoOn then exit;
  seen := TStringList.Create;
  try
    seen.Sorted := True;
    seen.CaseSensitive := False;
    seen.Duplicates := dupIgnore;
    for r := sh.Layout.AutoR1 + 1 to sh.Layout.AutoR2 do
    begin
      s := AutoText(sh, r, col);
      if s <> '' then seen.Add(s);
    end;
    list.Assign(seen);
  finally
    seen.Free;
  end;
end;

function ApplyAutoFilter(sh: TSheet): Integer;
var
  r, k: Integer;
  ok: Boolean;
begin
  Result := 0;
  if not sh.Layout.AutoOn then exit;
  for r := sh.Layout.AutoR1 + 1 to sh.Layout.AutoR2 do
  begin
    ok := True;
    for k := 0 to High(sh.Layout.AutoCols) do
      if CompareText(AutoText(sh, r, sh.Layout.AutoCols[k]), sh.Layout.AutoVals[k]) <> 0 then ok := False;
    sh.Layout.SetRowHidden(r, not ok);
    if ok then Inc(Result);
  end;
end;

end.
