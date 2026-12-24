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

{ Consolidate: several blocks, from any sheets, brought together into one table.  Cells are matched by their place in
  the block, or by the labels of the first row and/or first column, which may then be in any order in each block. }
unit uConsolidate;
{$mode objfpc}{$H+}

interface

uses SysUtils, uSheet, uWorkbook;

type
  TConsArea = record
    Sheet: TSheet;
    Block: TRange;
  end;

  TConsFunc = (coSum, coCount, coAverage, coMax, coMin, coProduct);

  { what to enter in each cell of the result, row by row; '' for none }
  TConsGrid = array of array of string;

const
  ConsFuncNames: array[TConsFunc] of string = ('Sum', 'Count', 'Average', 'Max', 'Min', 'Product');
  MaxConsCells = 200000;

{ one reference a line, or separated by ';': Sheet2!A1:C5, 'My Sheet'!B2:D9, or A1:C5 for the sheet home.
  '' when they could all be read, else what is wrong. }
function ParseAreas(book: TWorkbook; home: TSheet; const text: string; out areas: array of TConsArea; out n: Integer): string;

{ '' and the grid, or why not.  The sheets are to have been calculated. }
function Consolidate(const areas: array of TConsArea; func: TConsFunc; topLabels, leftLabels: Boolean;
  out grid: TConsGrid): string;

implementation

uses Classes, uFormula, uNumFmt;

type
  TExtent = record Row, Col: Integer; end;
  PExtent = ^TExtent;

procedure Measure(cell: TCell; data: Pointer);
begin
  if cell.Raw = '' then exit;
  if cell.Row > PExtent(data)^.Row then PExtent(data)^.Row := cell.Row;
  if cell.Col > PExtent(data)^.Col then PExtent(data)^.Col := cell.Col;
end;

{ a block that runs to the bottom of a sheet ends where the sheet's entries do }
procedure Ends(const a: TConsArea; out lastR, lastC: Integer);
var
  e: TExtent;
begin
  e := Default(TExtent);
  a.Sheet.EachCell(@Measure, @e);
  lastR := a.Block.R2;
  if lastR > e.Row then lastR := e.Row;
  if lastR < a.Block.R1 then lastR := a.Block.R1;
  lastC := a.Block.C2;
  if lastC > e.Col then lastC := e.Col;
  if lastC < a.Block.C1 then lastC := a.Block.C1;
end;

function ParseAreas(book: TWorkbook; home: TSheet; const text: string; out areas: array of TConsArea; out n: Integer): string;
var
  i, p, start: Integer;
  quoted: Boolean;

  function One(s: string): string;
  var
    name: string;
    sh: TSheet;
    g: TRange;
    k: Integer;
  begin
    s := Trim(s);
    if (s <> '') and (s[1] = '=') then s := Trim(Copy(s, 2, MaxInt));
    if s = '' then exit('');
    sh := home;
    k := LastDelimiter('!', s);
    if k > 0 then
    begin
      name := Trim(Copy(s, 1, k - 1));
      if (Length(name) > 1) and (name[1] = '''') and (name[Length(name)] = '''') then
        name := StringReplace(Copy(name, 2, Length(name) - 2), '''''', '''', [rfReplaceAll]);
      sh := book.Find(name);
      if sh = nil then exit('There is no sheet called ' + name + '.');
      s := Trim(Copy(s, k + 1, MaxInt));
    end;
    s := StringReplace(s, '$', '', [rfReplaceAll]);
    if not ParseRangeText(sh, StringReplace(s, ':', '..', []), g) then exit('"' + s + '" is not a block of cells such as A1:C5.');
    if n > High(areas) then exit('That is too many blocks.');
    areas[n].Sheet := sh;
    areas[n].Block := g;
    Inc(n);
    Result := '';
  end;

begin
  n := 0;
  Result := '';
  quoted := False;
  start := 1;
  p := Length(text) + 1;
  for i := 1 to p do
  begin
    if (i < p) and (text[i] = '''') then quoted := not quoted;
    if (i = p) or (not quoted and (text[i] in [';', #10, #13])) then
    begin
      Result := One(Copy(text, start, i - start));
      if Result <> '' then exit;
      start := i + 1;
    end;
  end;
  if n = 0 then Result := 'Give at least one block of cells.';
end;

type
  TSum = record
    Count: Integer;
    Total, Lo, Hi, Product: Double;
  end;

{ what a cell shows as a label, and its number if it has one }
procedure Read_(sh: TSheet; r, c: Integer; out label_: string; out isNum: Boolean; out v: Double);
var
  cell: TCell;
begin
  label_ := '';
  isNum := False;
  v := 0;
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit;
  if cell.Formula <> nil then
  begin
    if cell.Val.Kind = vkNum then
    begin
      isNum := True;
      v := cell.Val.Num;
      label_ := GeneralText(v);
    end
    else if cell.Val.Kind = vkStr then label_ := cell.Val.Str;
  end
  else if cell.Raw[1] in LabelPrefixes then label_ := Copy(cell.Raw, 2, MaxInt)
  else if IsNumberLiteral(cell.Raw, v) then
  begin
    isNum := True;
    label_ := cell.Raw;
  end;
end;

function Consolidate(const areas: array of TConsArea; func: TConsFunc; topLabels, leftLabels: Boolean;
  out grid: TConsGrid): string;
var
  rowNames, colNames: TStringList;
  sums: array of array of TSum;
  rows, cols, a, r, c, i, j, atR, atC, top, left, lastR, lastC, used: Integer;
  lab: string;
  isNum: Boolean;
  v, x: Double;
  total: Int64;

  function Place(list: TStringList; const name: string): Integer;
  begin
    Result := list.IndexOf(name);
    if Result < 0 then Result := list.Add(name);
  end;

begin
  Result := '';
  grid := nil;
  if Length(areas) = 0 then exit('Give at least one block of cells.');
  top := Ord(topLabels);
  left := Ord(leftLabels);
  rowNames := TStringList.Create;
  colNames := TStringList.Create;
  try
    { names are matched without regard to capitals, and keep the order they are first met in }
    rows := 0;
    cols := 0;
    total := 0;
    for a := 0 to High(areas) do
      with areas[a] do
      begin
        Ends(areas[a], lastR, lastC);
        Inc(total, Int64(lastR - Block.R1 + 1) * (lastC - Block.C1 + 1));
        if total > MaxConsCells then exit('These blocks are too large to consolidate.');
        if leftLabels then
          for r := Block.R1 + top to lastR do
          begin
            Read_(Sheet, r, Block.C1, lab, isNum, v);
            if lab <> '' then Place(rowNames, lab);
          end
        else if lastR - Block.R1 + 1 - top > rows then rows := lastR - Block.R1 + 1 - top;
        if topLabels then
          for c := Block.C1 + left to lastC do
          begin
            Read_(Sheet, Block.R1, c, lab, isNum, v);
            if lab <> '' then Place(colNames, lab);
          end
        else if lastC - Block.C1 + 1 - left > cols then cols := lastC - Block.C1 + 1 - left;
      end;
    if leftLabels then rows := rowNames.Count;
    if topLabels then cols := colNames.Count;
    if (rows <= 0) or (cols <= 0) then exit('There is nothing to consolidate in these blocks.');
    if Int64(rows) * cols > MaxConsCells then exit('The result would be too large.');
    SetLength(sums, rows, cols);
    for a := 0 to High(areas) do
      with areas[a] do
      begin
        Ends(areas[a], lastR, lastC);
        for r := Block.R1 + top to lastR do
        begin
          if leftLabels then
          begin
            Read_(Sheet, r, Block.C1, lab, isNum, v);
            if lab = '' then continue;
            atR := rowNames.IndexOf(lab);
          end
          else atR := r - Block.R1 - top;
          for c := Block.C1 + left to lastC do
          begin
            if topLabels then
            begin
              Read_(Sheet, Block.R1, c, lab, isNum, v);
              if lab = '' then continue;
              atC := colNames.IndexOf(lab);
            end
            else atC := c - Block.C1 - left;
            Read_(Sheet, r, c, lab, isNum, v);
            if not isNum or (atR < 0) or (atC < 0) then continue;
            with sums[atR, atC] do
            begin
              if Count = 0 then
              begin
                Lo := v;
                Hi := v;
                Product := 1;
              end;
              Inc(Count);
              Total := Total + v;
              if v < Lo then Lo := v;
              if v > Hi then Hi := v;
              Product := Product * v;
            end;
          end;
        end;
      end;
    SetLength(grid, rows + top, cols + left);
    for j := 0 to cols - 1 do
      if topLabels then grid[0, j + left] := '''' + colNames[j];
    for i := 0 to rows - 1 do
    begin
      if leftLabels then grid[i + top, 0] := '''' + rowNames[i];
      for j := 0 to cols - 1 do
        with sums[i, j] do
        begin
          if Count = 0 then continue;
          case func of
            coSum: x := Total;
            coCount: x := Count;
            coAverage: x := Total / Count;
            coMax: x := Hi;
            coMin: x := Lo;
          else
            x := Product;
          end;
          grid[i + top, j + left] := FloatToStr(x);
        end;
    end;
  finally
    rowNames.Free;
    colNames.Free;
  end;
end;

end.
