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

{ AutoSum (no GUI): the SUM formulas that a selection asks for.  A single cell: the numbers directly above it, or else
  directly to its left.  A block of several rows: a SUM under each column; one row: a SUM at its right end. }
unit uAutoSum;
{$mode objfpc}{$H+}

interface

uses uSheet;

type
  TAutoSumCell = record
    R, C: Integer;
    Formula: string;          { =SUM(A1:A5) }
  end;
  TAutoSumCells = array of TAutoSumCell;

function AutoSum(sh: TSheet; const sel: TRange; out cells: TAutoSumCells): Boolean;

implementation

uses SysUtils, uFormula, uLimits, uFilter;

function IsNumeric(sh: TSheet; r, c: Integer): Boolean;
var
  cell: TCell;
  d: Double;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then Exit(False);
  if cell.Formula <> nil then Exit((cell.Val.Kind = vkNum) and not cell.Val.IsBool);
  Result := IsNumberLiteral(cell.Raw, d);
end;

function RangeText(r1, c1, r2, c2: Integer): string;
begin
  Result := ColName(c1) + IntToStr(r1) + ':' + ColName(c2) + IntToStr(r2);
end;


procedure Put(var cells: TAutoSumCells; r, c: Integer; const f: string);
begin
  SetLength(cells, Length(cells) + 1);
  cells[High(cells)].R := r;
  cells[High(cells)].C := c;
  cells[High(cells)].Formula := f;
end;

function AutoSum(sh: TSheet; const sel: TRange; out cells: TAutoSumCells): Boolean;
var
  r, c, r1, c1: Integer;
  { in a filtered list the total is of what is shown, as SUBTOTAL gives it }
  function Total(r1, c1, r2, c2: Integer): string;
  var
    r: Integer;
  begin
    for r := r1 to r2 do
      if FilteredOut(sh, r) then exit('=SUBTOTAL(9;' + RangeText(r1, c1, r2, c2) + ')');
    Result := '=SUM(' + RangeText(r1, c1, r2, c2) + ')';
  end;

begin
  SetLength(cells, 0);
  if (sel.R1 = sel.R2) and (sel.C1 = sel.C2) then
  begin
    r := sel.R1;
    c := sel.C1;
    r1 := r;
    while (r1 > 1) and IsNumeric(sh, r1 - 1, c) do Dec(r1);
    if r1 < r then
      Put(cells, r, c, Total(r1, c, r - 1, c))
    else
    begin
      c1 := c;
      while (c1 > 1) and IsNumeric(sh, r, c1 - 1) do Dec(c1);
      if c1 < c then Put(cells, r, c, Total(r, c1, r, c - 1));
    end;
  end
  else if sel.R2 > sel.R1 then
  begin
    if sel.R2 >= MaxRow then Exit(False);
    for c := sel.C1 to sel.C2 do
      Put(cells, sel.R2 + 1, c, Total(sel.R1, c, sel.R2, c));
  end
  else
  begin
    if sel.C2 >= MaxCol then Exit(False);
    Put(cells, sel.R1, sel.C2 + 1, Total(sel.R1, sel.C1, sel.R1, sel.C2));
  end;
  Result := Length(cells) > 0;
end;

end.
