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

{ Array formulas (Ctrl+Shift+Enter in Excel).  A cell holds =ARRAYFORMULA(expression); a block of cells that shows one
  array holds in each =ARRAYFORMULA(expression; rows; columns; row; column), the last two counted from 0.  So they are
  copied, moved and undone like any formula, and the files' own form is made and read here. }
unit uArray;
{$mode objfpc}{$H+}

interface

uses uSheet;

type
  TArrayPlace = record
    Rows, Cols, Row, Col: Integer;
    Text, FileText: string;          { the expression, as shown and as an .ods file writes it (without =) }
  end;

{ puts an array formula of rows by cols with its top left at (r, c); expr without its = }
procedure PutArray(sh: TSheet; r, c, rows, cols: Integer; const expr: string);
function ArrayOf(cell: TCell; out a: TArrayPlace): Boolean;
{ True when the whole block that the cell at (r, c) belongs to is there as it was entered }
function ArrayWhole(sh: TSheet; r, c: Integer; const a: TArrayPlace): Boolean;

implementation

uses SysUtils, uFormula;

procedure PutArray(sh: TSheet; r, c, rows, cols: Integer; const expr: string);
var
  i, j: Integer;
  cell: TCell;
  fmt: TCellFormat;
  had: Boolean;
begin
  for i := 0 to rows - 1 do
    for j := 0 to cols - 1 do
    begin
      cell := sh.Find(r + i, c + j);
      had := cell <> nil;
      if had then fmt := cell.Fmt;
      if (rows = 1) and (cols = 1) then cell := sh.Put(r + i, c + j, '=ARRAYFORMULA(' + expr + ')')
      else cell := sh.Put(r + i, c + j, Format('=ARRAYFORMULA(%s;%d;%d;%d;%d)', [expr, rows, cols, i, j]));
      if had then cell.Fmt := fmt;
    end;
end;

function ArrayOf(cell: TCell; out a: TArrayPlace): Boolean;
begin
  a := Default(TArrayPlace);
  Result := (cell <> nil) and (cell.Formula <> nil) and
    cell.Formula.ArrayParts(a.Rows, a.Cols, a.Row, a.Col, a.Text, a.FileText);
end;

function ArrayWhole(sh: TSheet; r, c: Integer; const a: TArrayPlace): Boolean;
var
  i, j: Integer;
  b: TArrayPlace;
begin
  for i := 0 to a.Rows - 1 do
    for j := 0 to a.Cols - 1 do
      if not ArrayOf(sh.Find(r - a.Row + i, c - a.Col + j), b) or (b.Rows <> a.Rows) or (b.Cols <> a.Cols) or
         (b.Row <> i) or (b.Col <> j) or (b.Text <> a.Text) then exit(False);
  Result := True;
end;

end.
