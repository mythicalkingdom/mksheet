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

{ The size of a worksheet.  What the storage can hold is fixed; the size in force is a
  variable that a program sets once at start-up: the terminal program keeps the classic
  size of the Release 2 programs (256 columns, 8192 rows: also what a .WK1 file holds),
  a spreadsheet with a GUI takes the size of an ODS or XLSX sheet. }
unit uLimits;
{$mode objfpc}{$H+}

interface

const
  { what the storage can hold (the size of an ODS or XLSX sheet) }
  HardMaxCol = 16384;
  HardMaxRow = 1048576;
  { the Release 2 size, which is also what a .WK1 file can hold }
  ClassicMaxCol = 256;
  ClassicMaxRow = 8192;

var
  MaxCol: Integer = ClassicMaxCol;
  MaxRow: Integer = ClassicMaxRow;

{ the longest column name: AA..IV are two letters, up to XFD three }
function MaxColLetters: Integer;
{ the most digits of a row number }
function MaxRowDigits: Integer;
{ A, B ... Z, AA ... XFD }
function ColName(c: Integer): string;

implementation

function MaxColLetters: Integer;
begin
  if MaxCol > 702 then Result := 3 else if MaxCol > 26 then Result := 2 else Result := 1;
end;

function MaxRowDigits: Integer;
var
  n: Integer;
begin
  Result := 1;
  n := MaxRow;
  while n >= 10 do
  begin
    n := n div 10;
    Inc(Result);
  end;
end;

function ColName(c: Integer): string;
begin
  Result := '';
  while c > 0 do
  begin
    Result := Chr(65 + (c - 1) mod 26) + Result;
    c := (c - 1) div 26;
  end;
end;

end.
