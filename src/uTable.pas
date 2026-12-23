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

{ Excel tables: what one is, and the references to it that formulas write (Table1[Amount], Table1[@Qty],
  Table1[[#Totals],[Price]]).  Where the tables of a workbook are kept is uStyles (with the sheet they are on) and
  uWorkbook (finding one by name). }
unit uTable;
{$mode objfpc}{$H+}

interface

uses SysUtils;

type
  TTableColumn = record
    Name: string;                                { the text of its header cell }
    TotalsFunc, TotalsLabel: string;             { as an .xlsx file has them }
    Calculated, TotalsFormula: string;           { the formulas the file keeps for the column, as Excel writes them }
    Filtered: Boolean;                           { its filter button has a choice made: Criterion, as an AutoFilter's }
    Criterion: string;
    FilterRaw: string;                           { a choice of the file's that cannot be worked here, kept as it was }
  end;

  TTableDef = record
    Name: string;
    R1, C1, R2, C2: Integer;                     { all of it, header and totals included }
    Header, Totals: Boolean;
    Columns: array of TTableColumn;              { one for each column of the range }
    Style: string;                               { 'TableStyleMedium2', '' none }
    FirstColumn, LastColumn, RowStripes, ColumnStripes: Boolean;
    Filter: Boolean;                             { it has the filter buttons }
  end;
  TTableDefs = array of TTableDef;

  TTableItem = (tiAll, tiData, tiHeaders, tiTotals, tiThisRow);
  TTableItems = set of TTableItem;

  TTableRef = record
    Table: string;                               { '': the table the formula is in }
    Items: TTableItems;                          { empty: the data }
    Col1, Col2: string;                          { '': every column; Col2 '': only Col1 }
  end;

function IsTableRef(const name: string): Boolean;                   { has the square bracket }
function ParseTableRef(const text: string; out ref: TTableRef): Boolean;
{ the reference as a formula writes it; sep separates its parts: ',' in a file, ';' here }
function TableRefText(const ref: TTableRef; sep: Char): string;
{ where the '[...]' that starts at p ends (the position after it); 0 when it does not }
function BracketEnd(const s: string; p: Integer): Integer;
function ColumnIndex(const def: TTableDef; const name: string): Integer;      { -1: none }
{ how the table's style colours cell (r, c) of it: -1 where it says nothing.  dark: for a dark background }
procedure TableLook(const def: TTableDef; r, c: Integer; dark: Boolean; out back, font: Integer; out bold: Boolean);
{ the cells a reference means; atRow: the row of the formula, for This Row }
function TableArea(const def: TTableDef; const ref: TTableRef; atRow: Integer; out r1, c1, r2, c2: Integer): Boolean;

implementation

const
  ItemNames: array[TTableItem] of string = ('#All', '#Data', '#Headers', '#Totals', '#This Row');

function IsTableRef(const name: string): Boolean;
begin
  Result := Pos('[', name) > 0;
end;

function BracketEnd(const s: string; p: Integer): Integer;
var
  depth: Integer;
begin
  Result := 0;
  depth := 0;
  while p <= Length(s) do
  begin
    case s[p] of
      '''': Inc(p);                              { the next character is only itself }
      '[': Inc(depth);
      ']':
        begin
          Dec(depth);
          if depth = 0 then exit(p + 1);
        end;
    end;
    Inc(p);
  end;
end;

{ a column name as it is, without the marks that protect special characters }
function Plain(const s: string): string;
var
  i: Integer;
begin
  Result := '';
  i := 1;
  while i <= Length(s) do
  begin
    if (s[i] = '''') and (i < Length(s)) then Inc(i);
    Result := Result + s[i];
    Inc(i);
  end;
end;

function Guarded(const s: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(s) do
  begin
    if s[i] in ['[', ']', '#', ''''] then Result := Result + '''';
    Result := Result + s[i];
  end;
end;

{ one item: '#Totals', or a column }
function Take(const item: string; var ref: TTableRef; isSecond: Boolean): Boolean;
var
  k: TTableItem;
begin
  Result := item <> '';
  if not Result then exit;
  if item[1] = '#' then
  begin
    for k := Low(TTableItem) to High(TTableItem) do
      if SameText(item, ItemNames[k]) then
      begin
        Include(ref.Items, k);
        exit;
      end;
    exit(False);
  end;
  if isSecond then ref.Col2 := Plain(item)
  else if ref.Col1 = '' then ref.Col1 := Plain(item)
  else Result := False;
end;

function ParseTableRef(const text: string; out ref: TTableRef): Boolean;
var
  p, q, e: Integer;
  inner: string;
  range: Boolean;
begin
  ref := Default(TTableRef);
  Result := False;
  p := Pos('[', text);
  if (p = 0) or (BracketEnd(text, p) <> Length(text) + 1) then exit;
  ref.Table := Copy(text, 1, p - 1);
  inner := Trim(Copy(text, p + 1, Length(text) - p - 1));
  { @ is This Row }
  if (inner <> '') and (inner[1] = '@') then
  begin
    Include(ref.Items, tiThisRow);
    Delete(inner, 1, 1);
    if inner = '' then exit(True);
  end;
  if inner = '' then exit(True);
  if inner[1] <> '[' then
    { a single item without brackets of its own }
    exit(Take(inner, ref, False));
  q := 1;
  range := False;
  while q <= Length(inner) do
  begin
    if inner[q] <> '[' then exit;
    e := BracketEnd(inner, q);
    if (e = 0) or not Take(Copy(inner, q + 1, e - q - 2), ref, range) then exit;
    range := False;
    q := e;
    while (q <= Length(inner)) and (inner[q] = ' ') do Inc(q);
    if q > Length(inner) then break;
    if inner[q] = ':' then range := True
    else if not (inner[q] in [',', ';']) then exit;
    Inc(q);
    while (q <= Length(inner)) and (inner[q] = ' ') do Inc(q);
  end;
  Result := True;
end;

function TableRefText(const ref: TTableRef; sep: Char): string;
var
  k: TTableItem;
  parts, cols: string;
  n: Integer;
begin
  n := 0;
  parts := '';
  for k := Low(TTableItem) to High(TTableItem) do
    if k in ref.Items then
    begin
      if parts <> '' then parts := parts + sep;
      parts := parts + '[' + ItemNames[k] + ']';
      Inc(n);
    end;
  cols := '';
  if ref.Col1 <> '' then cols := '[' + Guarded(ref.Col1) + ']';
  if ref.Col2 <> '' then cols := cols + ':[' + Guarded(ref.Col2) + ']';
  { one thing alone needs no second pair of brackets }
  if (n = 0) and (ref.Col2 = '') then exit(ref.Table + '[' + Guarded(ref.Col1) + ']');
  if (n = 1) and (ref.Col1 = '') then exit(ref.Table + parts);
  { inside its own table, This Row is written @ }
  if (ref.Table = '') and (ref.Items = [tiThisRow]) then
  begin
    if ref.Col2 <> '' then exit('[@' + cols + ']');
    if Pos(' ', ref.Col1) > 0 then exit('[@' + cols + ']');
    exit('[@' + Guarded(ref.Col1) + ']');
  end;
  if (parts <> '') and (cols <> '') then parts := parts + sep;
  Result := ref.Table + '[' + parts + cols + ']';
end;

function ColumnIndex(const def: TTableDef; const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(def.Columns) do
    if SameText(def.Columns[i].Name, name) then exit(i);
  Result := -1;
end;

function TableArea(const def: TTableDef; const ref: TTableRef; atRow: Integer; out r1, c1, r2, c2: Integer): Boolean;
var
  first, last, i, j: Integer;

  procedure Add(a, b: Integer);
  begin
    if a < r1 then r1 := a;
    if b > r2 then r2 := b;
  end;

begin
  Result := False;
  first := def.R1 + Ord(def.Header);
  last := def.R2 - Ord(def.Totals);
  c1 := def.C1;
  c2 := def.C2;
  if ref.Col1 <> '' then
  begin
    i := ColumnIndex(def, ref.Col1);
    if i < 0 then exit;
    j := i;
    if ref.Col2 <> '' then j := ColumnIndex(def, ref.Col2);
    if j < 0 then exit;
    if j < i then begin c1 := def.C1 + j; c2 := def.C1 + i; end
    else begin c1 := def.C1 + i; c2 := def.C1 + j; end;
  end;
  r1 := MaxInt;
  r2 := 0;
  if tiThisRow in ref.Items then
  begin
    if (atRow < first) or (atRow > last) then exit;
    Add(atRow, atRow);
  end;
  if tiAll in ref.Items then Add(def.R1, def.R2);
  if tiHeaders in ref.Items then
  begin
    if not def.Header then exit;
    Add(def.R1, def.R1);
  end;
  if tiTotals in ref.Items then
  begin
    if not def.Totals then exit;
    Add(def.R2, def.R2);
  end;
  if (tiData in ref.Items) or (ref.Items = []) then Add(first, last);
  Result := (r2 >= r1) and (r2 > 0);
end;

{ a colour some way from a towards b }
function Mix(a, b: Integer; part: Double): Integer;

  function One(shift: Integer): Integer;
  var
    x, y: Integer;
  begin
    x := (a shr shift) and $FF;
    y := (b shr shift) and $FF;
    Result := Round(x + (y - x) * part) shl shift;
  end;

begin
  Result := One(16) or One(8) or One(0);
end;

procedure TableLook(const def: TTableDef; r, c: Integer; dark: Boolean; out back, font: Integer; out bold: Boolean);
const
  { Excel's theme: the styles go through these in turn }
  Accent: array[0..6] of Integer = ($505050, $4472C4, $ED7D31, $8B8B8B, $D69F00, $5B9BD5, $70AD47);
var
  kind: Char;
  n, i, a, paper, band: Integer;
  header, totals, striped: Boolean;
begin
  back := -1;
  font := -1;
  bold := False;
  if def.Style = '' then exit;
  { TableStyleLight1.., Medium1.., Dark1.. }
  i := Length(def.Style);
  while (i > 0) and (def.Style[i] in ['0'..'9']) do Dec(i);
  n := StrToIntDef(Copy(def.Style, i + 1, MaxInt), 2);
  kind := 'M';
  if Pos('Light', def.Style) > 0 then kind := 'L' else if Pos('Dark', def.Style) > 0 then kind := 'D';
  if n < 1 then n := 1;
  a := Accent[(n - 1) mod 7];
  if dark then paper := $1E1E1E else paper := $FFFFFF;
  header := def.Header and (r = def.R1);
  totals := def.Totals and (r = def.R2);
  striped := def.RowStripes and not header and not totals and not Odd(r - def.R1 - Ord(def.Header));
  if def.ColumnStripes and not header and not totals and not Odd(c - def.C1) then striped := True;
  if dark then band := Mix(a, paper, 0.65) else band := Mix(a, paper, 0.80);
  bold := header or totals or (def.FirstColumn and (c = def.C1)) or (def.LastColumn and (c = def.C2));
  case kind of
    'L':
      begin
        if header or totals then font := Mix(a, $000000, 0.2)
        else if striped then back := band;
        if dark and (header or totals) then font := Mix(a, $FFFFFF, 0.5);
      end;
    'D':
      begin
        font := $FFFFFF;
        if header then back := $262626
        else if striped or totals then back := Mix(a, $000000, 0.35)
        else back := Mix(a, $000000, 0.1);
      end;
  else
    if header then begin back := a; font := $FFFFFF; end
    else if striped then back := band
    else if totals then back := Mix(a, paper, 0.9);
  end;
end;

end.
