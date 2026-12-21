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

{ Sorting a block of rows by up to a few columns (no GUI).  Numbers come first, then text (upper and lower case alike), then
  errors; empty cells are always last, whichever way it is sorted.  Equal rows keep their order.  Rows move whole: formulas
  keep their relative references like a copy, and the looks go with the cells. }
unit uSort;
{$mode objfpc}{$H+}

interface

uses uSheet;

type
  TSortKeySpec = record
    Col: Integer;              { the column of the sheet }
    Descending: Boolean;
  end;

{ the block of cells around (r, c) that touch each other (rows, columns and corners), as Excel finds the data to sort }
function CurrentRegion(sh: TSheet; r, c: Integer): TRange;

{ does the first row look like column titles?  Text all along it, and numbers in the row under it somewhere }
function GuessHeader(sh: TSheet; const g: TRange): Boolean;

{ sorts the rows of g by the keys, the first one first; with hasHeader the first row of g stays where it is }
function SortBlock(sh: TSheet; const g: TRange; const keys: array of TSortKeySpec; hasHeader: Boolean): string;

implementation

uses SysUtils, Math, uFormula, uEditOps, uLimits;

type
  TKey = record
    Kind: Integer;             { 0 empty, 1 number, 2 text, 3 error }
    Num: Double;
    Txt: string;
  end;
  TKeyRow = array of TKey;

function KeyOf(sh: TSheet; r, c: Integer): TKey;
var
  cell: TCell;
  d: Double;
begin
  Result.Kind := 0;
  Result.Num := 0;
  Result.Txt := '';
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then Exit;
  if cell.Formula <> nil then
  begin
    case cell.Val.Kind of
      vkNum: begin Result.Kind := 1; Result.Num := cell.Val.Num; end;
      vkStr: begin Result.Kind := 2; Result.Txt := cell.Val.Str; end;
    else
      Result.Kind := 3;
    end;
    Exit;
  end;
  if IsNumberLiteral(cell.Raw, d) then
  begin
    Result.Kind := 1;
    Result.Num := d;
    Exit;
  end;
  Result.Kind := 2;
  if cell.Raw[1] in LabelPrefixes then Result.Txt := Copy(cell.Raw, 2, MaxInt) else Result.Txt := cell.Raw;
end;

function CompareOne(const a, b: TKey; desc: Boolean): Integer;
begin
  if (a.Kind = 0) or (b.Kind = 0) then
  begin
    { empty cells are last, in both directions }
    if a.Kind = b.Kind then Exit(0);
    if a.Kind = 0 then Exit(1) else Exit(-1);
  end;
  if a.Kind <> b.Kind then Result := a.Kind - b.Kind
  else if a.Kind = 1 then
  begin
    if a.Num < b.Num then Result := -1 else if a.Num > b.Num then Result := 1 else Result := 0;
  end
  else if a.Kind = 2 then Result := CompareText(a.Txt, b.Txt)
  else Result := 0;
  if desc then Result := -Result;
end;

function Filled(sh: TSheet; r, c: Integer): Boolean;
begin
  Result := (r >= 1) and (c >= 1) and (r <= MaxRow) and (c <= MaxCol) and (sh.Find(r, c) <> nil) and (sh.Find(r, c).Raw <> '');
end;

function AnyFilled(sh: TSheet; r1, c1, r2, c2: Integer): Boolean;
var
  r, c: Integer;
begin
  Result := False;
  for r := r1 to r2 do
    for c := c1 to c2 do
      if Filled(sh, r, c) then Exit(True);
end;

function CurrentRegion(sh: TSheet; r, c: Integer): TRange;
var
  changed: Boolean;
begin
  Result := NormRange(r, c, r, c);
  repeat
    changed := False;
    if (Result.R1 > 1) and AnyFilled(sh, Result.R1 - 1, Max(1, Result.C1 - 1), Result.R1 - 1, Min(MaxCol, Result.C2 + 1)) then begin Dec(Result.R1); changed := True; end;
    if (Result.R2 < MaxRow) and AnyFilled(sh, Result.R2 + 1, Max(1, Result.C1 - 1), Result.R2 + 1, Min(MaxCol, Result.C2 + 1)) then begin Inc(Result.R2); changed := True; end;
    if (Result.C1 > 1) and AnyFilled(sh, Max(1, Result.R1 - 1), Result.C1 - 1, Min(MaxRow, Result.R2 + 1), Result.C1 - 1) then begin Dec(Result.C1); changed := True; end;
    if (Result.C2 < MaxCol) and AnyFilled(sh, Max(1, Result.R1 - 1), Result.C2 + 1, Min(MaxRow, Result.R2 + 1), Result.C2 + 1) then begin Inc(Result.C2); changed := True; end;
  until not changed;
end;

function GuessHeader(sh: TSheet; const g: TRange): Boolean;
var
  c: Integer;
  k: TKey;
  numbers: Boolean;
begin
  Result := False;
  if g.R2 <= g.R1 then Exit;
  numbers := False;
  for c := g.C1 to g.C2 do
  begin
    k := KeyOf(sh, g.R1, c);
    if k.Kind <> 2 then Exit;                 { a number, an error or a hole in the first row: not titles }
    if KeyOf(sh, g.R1 + 1, c).Kind = 1 then numbers := True;
  end;
  Result := numbers;
end;

function SortBlock(sh: TSheet; const g: TRange; const keys: array of TSortKeySpec; hasHeader: Boolean): string;
var
  r1, n, i, k, width, left, mid, right, a, b, o: Integer;
  data: array of TKeyRow;
  order, tmp: array of Integer;

  function Less(x, y: Integer): Boolean;       { y strictly before x }
  var
    j, c: Integer;
  begin
    for j := 0 to High(keys) do
    begin
      c := CompareOne(data[y][j], data[x][j], keys[j].Descending);
      if c <> 0 then Exit(c < 0);
    end;
    Result := False;
  end;

begin
  Result := '';
  if Length(keys) = 0 then Exit('There is nothing to sort by');
  for k := 0 to High(keys) do
    if (keys[k].Col < g.C1) or (keys[k].Col > g.C2) then Exit('A sort column is outside the selection');
  r1 := g.R1;
  if hasHeader then Inc(r1);
  n := g.R2 - r1 + 1;
  if n < 2 then Exit('There are no rows to sort');
  SetLength(data, n);
  SetLength(order, n);
  SetLength(tmp, n);
  for i := 0 to n - 1 do
  begin
    order[i] := i;
    SetLength(data[i], Length(keys));
    for k := 0 to High(keys) do data[i][k] := KeyOf(sh, r1 + i, keys[k].Col);
  end;
  { merge sort: stable }
  width := 1;
  while width < n do
  begin
    left := 0;
    while left < n do
    begin
      mid := left + width;
      right := left + 2 * width;
      if mid > n then mid := n;
      if right > n then right := n;
      a := left; b := mid; o := left;
      while (a < mid) and (b < right) do
      begin
        if Less(order[a], order[b]) then begin tmp[o] := order[b]; Inc(b); end
        else begin tmp[o] := order[a]; Inc(a); end;
        Inc(o);
      end;
      while a < mid do begin tmp[o] := order[a]; Inc(a); Inc(o); end;
      while b < right do begin tmp[o] := order[b]; Inc(b); Inc(o); end;
      left := right;
    end;
    for i := 0 to n - 1 do order[i] := tmp[i];
    width := width * 2;
  end;
  Result := ReorderRows(sh, NormRange(r1, g.C1, g.R2, g.C2), order);
end;

end.
