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

{ Charts (TChartDef of uStyles): making one from a block of cells, reading its numbers, and laying it out as a list of
  rectangles, lines, polygons and texts that the screen and the printer draw.  Sizes of the layout are pixels at 96 dpi. }
unit uChart;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, Math, uSheet, uWorkbook, uStyles;

const
  ChartKindNames: array[TChartKind] of string = ('Column', 'Bar', 'Line', 'Area', 'Pie', 'Scatter (XY)', 'Column and line',
    'Doughnut', 'Radar (net)', 'Bubble', 'Stock');
  MaxChartPoints = 2000;           { in one series }
  MaxChartSeries = 60;

  { colours of a drawing: $RRGGBB, or one of these (the drawer has its own) }
  ccText = -1;
  ccBack = -2;
  ccGrid = -3;
  ccAxis = -4;

type
  TChartData = record
    Cats: array of string;
    Series: array of record
      Name: string;
      V, X, Size: array of Double;
      Has: array of Boolean;       { False: the cell holds no number }
      Color: Integer;
      Secondary: Boolean;
      Trend: TChartTrend;
      Equation: Boolean;
    end;
    ValueFormat, XFormat: string;  { number format codes of the first values ('' General) }
    Points: Integer;               { the longest series }
  end;

  { the cells a chart shows, taken along when the chart goes to another workbook }
  TChartColumn = record
    Ref: TChartRef;              { where they were }
    V, Fmt: array of string;     { as they would be typed, and their number formats }
  end;
  TChartCopy = array of TChartColumn;

  TDrawKind = (dkRect, dkFrame, dkLine, dkPoly, dkDot, dkText);
  TDrawPoint = record
    X, Y: Double;
  end;
  { dkRect filled and dkFrame outlined from (X1, Y1) to (X2, Y2); dkLine between them; dkPoly filled Pts;
    dkDot at (X1, Y1) with radius X2; dkText at (X1, Y1), the middle of the line, HAlign -1 starting there,
    0 centred, 1 ending there; Upright: turned to read from the bottom up, centred on the point }
  TDrawItem = record
    Kind: TDrawKind;
    X1, Y1, X2, Y2, Width: Double;
    Color: Integer;
    Alpha: Integer;                { of a filled shape, 0..255 }
    Pts: array of TDrawPoint;
    Text: string;
    Size: Integer;                 { height of the letters }
    Bold, Upright: Boolean;
    HAlign: Integer;
  end;
  TDrawList = array of TDrawItem;

  { the width of a text in pixels }
  TChartMeasure = function(const s: string; size: Integer; bold: Boolean): Double of object;

{ what a block of cells looks like: series in rows or columns, the first row and column as names }
procedure GuessChartBlock(sh: TSheet; const block: TRange; out inRows, firstRow, firstCol: Boolean);
{ the series and categories of d from a block of sh.  firstRow and firstCol say whether they hold text (names and
  categories) rather than numbers.  A scatter chart takes the first series line as the x values when there are two or more;
  a bubble chart does the same and then reads the lines in pairs, y and size.  A stock chart wants high, low, close, or
  open, high, low, close }
procedure ChartFromBlock(sh: TSheet; const block: TRange; inRows, firstRow, firstCol: Boolean; var d: TChartDef);
{ the block and the choices that make d's series again; False when its series are not one regular block of one sheet }
function ChartToBlock(const d: TChartDef; out sheetId: Integer; out block: TRange; out inRows, firstRow, firstCol: Boolean): Boolean;
{ a chart with the usual size and look }
function NewChart(kind: TChartKind): TChartDef;

{ the number a cell shows, if it shows one }
function CellNum(sh: TSheet; r, c: Integer; out v: Double): Boolean;
{ host is the sheet the chart is on; book may be nil (then only its own cells can be read) }
function ReadChartData(book: TWorkbook; host: TSheet; const d: TChartDef): TChartData;
{ the cells the chart d on sheet host shows, as they are now }
function TakeChartData(book: TWorkbook; host: TSheet; const d: TChartDef): TChartCopy;
{ writes them into an empty sheet, a column each, and turns d to show those }
procedure PutChartData(sh: TSheet; var d: TChartDef; const data: TChartCopy);
function ChartColor(i: Integer): Integer;
{ which looks a kind of chart has }
function ChartHasPercent(kind: TChartKind): Boolean;
function ChartHasDepth(kind: TChartKind): Boolean;
{ whether the series of this chart may have an axis of their own, or a trend line }
function ChartHasSecondary(const d: TChartDef): Boolean;
function ChartHasTrend(const d: TChartDef): Boolean;
function LayoutChart(const data: TChartData; const d: TChartDef; w, h: Double; measure: TChartMeasure): TDrawList;
{ the fitted line in words; a and b are of the straight line through the values (or their logarithms) }
function TrendEquation(t: TChartTrend; a, b: Double): string;

implementation

uses uFormula, uCsv, uNumFmt, uArray;

const
  Palette: array[0..9] of Integer = ($3B6FB6, $E0702C, $5A9E46, $C4433F, $8462A8, $D6A21E, $2E9DA6, $B8568E, $7F7F7F, $8C6D46);

function TrendEquation(t: TChartTrend; a, b: Double): string;

  function N(v: Double): string;
  begin
    Result := FloatToStrF(v, ffGeneral, 5, 0);
  end;

  function Plus(v: Double): string;
  begin
    if Abs(v) < 1e-9 then Result := ''
    else if v < 0 then Result := ' - ' + N(-v) else Result := ' + ' + N(v);
  end;

begin
  case t of
    trExponential: Result := 'y = ' + N(Exp(a)) + ' e^' + N(b) + 'x';
    trLogarithmic: Result := 'y = ' + N(b) + ' ln(x)' + Plus(a);
    trPower: Result := 'y = ' + N(Exp(a)) + ' x^' + N(b);
    trLinear: Result := 'y = ' + N(b) + 'x' + Plus(a);
  else Result := '';
  end;
end;

function ChartColor(i: Integer): Integer;
begin
  Result := Palette[i mod Length(Palette)];
end;

function ChartHasPercent(kind: TChartKind): Boolean;
begin
  Result := kind in [ckColumn, ckBar, ckArea];
end;

function ChartHasDepth(kind: TChartKind): Boolean;
begin
  Result := kind in [ckColumn, ckBar, ckLine, ckArea, ckPie];
end;

function ChartHasSecondary(const d: TChartDef): Boolean;
begin
  Result := (d.Kind in [ckColumn, ckLine, ckColumnLine, ckScatter]) and not (d.Stacked and (d.Kind <> ckScatter) and (d.Kind <> ckLine)) and
    not (d.Depth and ChartHasDepth(d.Kind));
end;

function ChartHasTrend(const d: TChartDef): Boolean;
begin
  Result := (d.Kind in [ckColumn, ckBar, ckLine, ckColumnLine, ckScatter]) and not (d.Stacked and (d.Kind in [ckColumn, ckBar, ckColumnLine])) and
    not (d.Depth and ChartHasDepth(d.Kind));
end;

function NewChart(kind: TChartKind): TChartDef;
begin
  Result := Default(TChartDef);
  Result.Kind := kind;
  Result.Legend := lgRight;
  Result.Categories := NoChartRef;
  Result.Row := 1;
  Result.Col := 1;
  Result.W := 360;
  Result.H := 216;
end;

{ ------------------------------------------------------------------ cells }

function CellNum(sh: TSheet; r, c: Integer; out v: Double): Boolean;
var
  cell: TCell;
begin
  Result := False;
  v := 0;
  cell := sh.Find(r, c);
  if cell = nil then exit;
  if cell.Formula <> nil then
  begin
    if (cell.Val.Kind <> vkNum) or cell.Val.IsEmpty then exit;
    v := cell.Val.Num;
    Result := True;
  end
  else
    Result := (cell.Raw <> '') and IsNumberLiteral(cell.Raw, v);
  if Result and (IsNan(v) or IsInfinite(v)) then Result := False;
end;

function CellHasText(sh: TSheet; r, c: Integer): Boolean;
var
  v: Double;
  cell: TCell;
begin
  cell := sh.Find(r, c);
  Result := (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) and not CellNum(sh, r, c, v);
end;

{ a number that the cell shows as a date: a likely category rather than a value }
function CellIsDate(sh: TSheet; r, c: Integer): Boolean;
var
  v: Double;
begin
  Result := CellNum(sh, r, c, v) and IsDateCode(sh.Layout.StyleOf(r, c).NumFmt);
end;

procedure GuessChartBlock(sh: TSheet; const block: TRange; out inRows, firstRow, firstCol: Boolean);
var
  r, c, texts, nums, rows, cols: Integer;
  v: Double;
begin
  { the first row is names when, after its first cell, it has text and no plain number }
  texts := 0; nums := 0;
  for c := block.C1 + Ord(block.C2 > block.C1) to block.C2 do
    if CellHasText(sh, block.R1, c) then Inc(texts)
    else if CellNum(sh, block.R1, c, v) then Inc(nums);
  firstRow := (block.R2 > block.R1) and (texts > 0) and (nums = 0);
  texts := 0;
  for r := block.R1 + Ord(firstRow) to block.R2 do
    if CellHasText(sh, r, block.C1) or CellIsDate(sh, r, block.C1) then Inc(texts);
  firstCol := (block.C2 > block.C1) and (texts > 0);
  { the longer side holds the points }
  rows := block.R2 - block.R1 + 1 - Ord(firstRow);
  cols := block.C2 - block.C1 + 1 - Ord(firstCol);
  inRows := cols > rows;
end;

procedure ChartFromBlock(sh: TSheet; const block: TRange; inRows, firstRow, firstCol: Boolean; var d: TChartDef);
var
  id, r0, c0, i, k, n, first, step: Integer;
  xs: TChartRef;

  function Line(k: Integer): TChartRef;       { the values of row or column k }
  begin
    if inRows then Result := ChartRef(id, k, c0, k, block.C2) else Result := ChartRef(id, r0, k, block.R2, k);
  end;

begin
  id := sh.SheetId;
  r0 := block.R1 + Ord(firstRow and (block.R2 > block.R1));
  c0 := block.C1 + Ord(firstCol and (block.C2 > block.C1));
  d.Categories := NoChartRef;
  xs := NoChartRef;
  if inRows then
  begin
    first := r0;
    n := block.R2 - r0 + 1;
    if r0 > block.R1 then d.Categories := ChartRef(id, block.R1, c0, block.R1, block.C2);
  end
  else
  begin
    first := c0;
    n := block.C2 - c0 + 1;
    if c0 > block.C1 then d.Categories := ChartRef(id, r0, block.C1, block.R2, block.C1);
  end;
  if d.Kind in [ckScatter, ckBubble] then
  begin
    if d.Categories.R1 > 0 then xs := d.Categories
    else if n > 1 then
    begin
      xs := Line(first);
      Inc(first);
      Dec(n);
    end;
    d.Categories := NoChartRef;
  end;
  step := 1;
  if (d.Kind = ckBubble) and (n > 1) then
  begin
    step := 2;
    n := n div 2;
  end;
  n := Min(n, MaxChartSeries);
  SetLength(d.Series, n);
  for i := 0 to n - 1 do
  begin
    d.Series[i] := Default(TChartSeries);
    d.Series[i].Color := -1;
    k := first + i * step;
    d.Series[i].Values := Line(k);
    d.Series[i].XValues := xs;
    if step = 2 then d.Series[i].Sizes := Line(k + 1) else d.Series[i].Sizes := NoChartRef;
    d.Series[i].NameRef := NoChartRef;
    if inRows and (c0 > block.C1) then d.Series[i].NameRef := ChartRef(id, k, block.C1, k, block.C1)
    else if (not inRows) and (r0 > block.R1) then d.Series[i].NameRef := ChartRef(id, block.R1, k, block.R1, k);
  end;
end;

function ChartToBlock(const d: TChartDef; out sheetId: Integer; out block: TRange; out inRows, firstRow, firstCol: Boolean): Boolean;
var
  i, step: Integer;
  v, names, lead: TChartRef;

  procedure Take(const ref: TChartRef);
  begin
    if ref.R1 = 0 then exit;
    block.R1 := Min(block.R1, ref.R1); block.C1 := Min(block.C1, ref.C1);
    block.R2 := Max(block.R2, ref.R2); block.C2 := Max(block.C2, ref.C2);
  end;

  function Same(const a, b: TChartRef): Boolean;
  begin
    Result := (a.R1 = b.R1) and ((a.R1 = 0) or ((a.SheetId = b.SheetId) and (a.C1 = b.C1) and (a.R2 = b.R2) and (a.C2 = b.C2)));
  end;

begin
  Result := False;
  inRows := False; firstRow := False; firstCol := False;
  sheetId := 0;
  block.R1 := 1; block.C1 := 1; block.R2 := 1; block.C2 := 1;
  if (Length(d.Series) = 0) or (d.Series[0].Values.R1 = 0) then exit;
  v := d.Series[0].Values;
  sheetId := v.SheetId;
  inRows := (v.R1 = v.R2) and ((v.C1 < v.C2) or ((Length(d.Series) > 1) and (d.Series[1].Values.C1 = v.C1)));
  block.R1 := v.R1; block.C1 := v.C1; block.R2 := v.R2; block.C2 := v.C2;
  names := d.Series[0].NameRef;
  if d.Kind in [ckScatter, ckBubble] then lead := d.Series[0].XValues else lead := d.Categories;
  if (d.Kind = ckBubble) and (d.Series[0].Sizes.R1 > 0) then step := 2 else step := 1;
  for i := 0 to High(d.Series) do
  begin
    Take(d.Series[i].Values);
    Take(d.Series[i].Sizes);
    Take(d.Series[i].NameRef);
  end;
  Take(lead);
  if inRows then begin firstRow := (lead.R1 > 0) and (lead.R1 < v.R1); firstCol := names.R1 > 0; end
  else begin firstCol := (lead.R1 > 0) and (lead.C1 < v.C1); firstRow := names.R1 > 0; end;
  Result := True;
  for i := 0 to High(d.Series) do
    if (d.Series[i].Values.SheetId <> sheetId) or (d.Series[i].Values.R1 = 0) then Result := False;
  if not Result then exit;
  { the choices must give the same series again }
  if inRows then
  begin
    for i := 0 to High(d.Series) do
      if not Same(d.Series[i].Values, ChartRef(sheetId, v.R1 + i * step, v.C1, v.R1 + i * step, v.C2)) or
        ((step = 2) and not Same(d.Series[i].Sizes, ChartRef(sheetId, v.R1 + i * 2 + 1, v.C1, v.R1 + i * 2 + 1, v.C2))) then exit(False);
    if (names.R1 > 0) and (names.C1 <> block.C1) then exit(False);
    if (names.R1 > 0) and (block.C1 = v.C1) then exit(False);
  end
  else
  begin
    for i := 0 to High(d.Series) do
      if not Same(d.Series[i].Values, ChartRef(sheetId, v.R1, v.C1 + i * step, v.R2, v.C1 + i * step)) or
        ((step = 2) and not Same(d.Series[i].Sizes, ChartRef(sheetId, v.R1, v.C1 + i * 2 + 1, v.R2, v.C1 + i * 2 + 1))) then exit(False);
    if (names.R1 > 0) and (names.R1 <> block.R1) then exit(False);
    if (names.R1 > 0) and (block.R1 = v.R1) then exit(False);
  end;
  if (lead.R1 > 0) and (lead.SheetId <> sheetId) then exit(False);
end;

function SameChartRef(const a, b: TChartRef): Boolean;
begin
  Result := (a.SheetId = b.SheetId) and (a.R1 = b.R1) and (a.C1 = b.C1) and (a.R2 = b.R2) and (a.C2 = b.C2);
end;

function TakeChartData(book: TWorkbook; host: TSheet; const d: TChartDef): TChartCopy;
var
  list: TChartCopy;
  s: Integer;

  procedure Take(const ref: TChartRef);
  var
    sh: TSheet;
    i, n, r, c: Integer;
    cell: TCell;
    col: TChartColumn;
  begin
    if ref.R1 = 0 then exit;
    for i := 0 to High(list) do
      if SameChartRef(list[i].Ref, ref) then exit;
    if ref.SheetId = host.SheetId then sh := host
    else if book <> nil then sh := book.ById(ref.SheetId)
    else sh := nil;
    if sh = nil then exit;
    col := Default(TChartColumn);
    col.Ref := ref;
    n := Min(MaxChartPoints, Max(ref.R2 - ref.R1, ref.C2 - ref.C1) + 1);
    SetLength(col.V, n);
    SetLength(col.Fmt, n);
    for i := 0 to n - 1 do
    begin
      if ref.C2 > ref.C1 then begin r := ref.R1; c := ref.C1 + i; end
      else begin r := ref.R1 + i; c := ref.C1; end;
      cell := sh.Find(r, c);
      col.V[i] := '';
      if (cell <> nil) and (cell.Raw <> '') then
        if cell.Formula <> nil then col.V[i] := ValueRaw(cell.Val) else col.V[i] := cell.Raw;
      col.Fmt[i] := sh.Layout.StyleOf(r, c).NumFmt;
    end;
    SetLength(list, Length(list) + 1);
    list[High(list)] := col;
  end;

begin
  list := nil;
  Take(d.Categories);
  for s := 0 to High(d.Series) do
  begin
    Take(d.Series[s].XValues);
    Take(d.Series[s].Values);
    Take(d.Series[s].Sizes);
    Take(d.Series[s].NameRef);
  end;
  Result := list;
end;

procedure PutChartData(sh: TSheet; var d: TChartDef; const data: TChartCopy);
var
  placed: array of TChartRef;       { where each column of data is now }
  k, s, column: Integer;

  function Found(const ref: TChartRef): Integer;
  begin
    Result := High(data);
    while (Result >= 0) and not SameChartRef(data[Result].Ref, ref) do Dec(Result);
  end;

  { the cells of data[at] from row 2 down, in the next column }
  procedure Write_(at: Integer);
  var
    i: Integer;
    st: TCellStyle;
  begin
    if (at < 0) or (placed[at].R1 > 0) then exit;
    Inc(column);
    for i := 0 to High(data[at].V) do
    begin
      if data[at].V[i] <> '' then sh.Put(i + 2, column, data[at].V[i]);
      if data[at].Fmt[i] <> '' then
      begin
        st := sh.Layout.StyleOf(i + 2, column);
        st.NumFmt := data[at].Fmt[i];
        sh.Layout.SetStyle(i + 2, column, st);
      end;
    end;
    placed[at] := ChartRef(sh.SheetId, 2, column, High(data[at].V) + 2, column);
  end;

  { the column written for ref; NoChartRef when its cells were not taken }
  function Moved(const ref: TChartRef): TChartRef;
  var
    at: Integer;
  begin
    at := Found(ref);
    if (ref.R1 = 0) or (at < 0) then exit(NoChartRef);
    Write_(at);
    Result := placed[at];
  end;

begin
  SetLength(placed, Length(data));
  for k := 0 to High(placed) do placed[k] := NoChartRef;
  column := 0;
  d.Categories := Moved(d.Categories);
  for s := 0 to High(d.Series) do
  begin
    d.Series[s].XValues := Moved(d.Series[s].XValues);
    d.Series[s].Values := Moved(d.Series[s].Values);
    d.Series[s].Sizes := Moved(d.Series[s].Sizes);
    { the name of a series heads its column of values }
    k := Found(d.Series[s].NameRef);
    if (d.Series[s].NameRef.R1 > 0) and (k >= 0) and (Length(data[k].V) > 0) and (d.Series[s].Values.R1 > 0) then
    begin
      sh.Put(1, d.Series[s].Values.C1, data[k].V[0]);
      d.Series[s].NameRef := ChartRef(sh.SheetId, 1, d.Series[s].Values.C1, 1, d.Series[s].Values.C1);
    end
    else d.Series[s].NameRef := NoChartRef;
  end;
end;

function ReadChartData(book: TWorkbook; host: TSheet; const d: TChartDef): TChartData;

  function SheetOf(const ref: TChartRef): TSheet;
  begin
    Result := nil;
    if ref.R1 = 0 then exit;
    if ref.SheetId = host.SheetId then Result := host
    else if book <> nil then Result := book.ById(ref.SheetId);
  end;

  function Count(const ref: TChartRef): Integer;
  begin
    if ref.R1 = 0 then exit(0);
    Result := Min(MaxChartPoints, Max(ref.R2 - ref.R1, ref.C2 - ref.C1) + 1);
  end;

  procedure At(const ref: TChartRef; i: Integer; out r, c: Integer);
  begin
    if ref.C2 > ref.C1 then begin r := ref.R1; c := ref.C1 + i; end
    else begin r := ref.R1 + i; c := ref.C1; end;
  end;

  { points in hidden or filtered-out rows and columns are not drawn }
  procedure DropHidden;
  var
    s, i, n, r, c, base: Integer;
    sh: TSheet;
    shown: array of Boolean;
  begin
    base := 0;
    while (base <= High(d.Series)) and (SheetOf(d.Series[base].Values) = nil) do Inc(base);
    if base > High(d.Series) then exit;
    sh := SheetOf(d.Series[base].Values);
    SetLength(shown, Result.Points);
    n := 0;
    for i := 0 to Result.Points - 1 do
    begin
      At(d.Series[base].Values, i, r, c);
      shown[i] := not (sh.Layout.RowHidden(r) or sh.Layout.ColHidden(c));
      if shown[i] then Inc(n);
    end;
    if n = Result.Points then exit;
    for s := 0 to High(Result.Series) do
      with Result.Series[s] do
      begin
        n := 0;
        for i := 0 to High(V) do
          if shown[i] then
          begin
            V[n] := V[i]; Has[n] := Has[i]; X[n] := X[i]; Size[n] := Size[i];
            Inc(n);
          end;
        SetLength(V, n); SetLength(Has, n); SetLength(X, n); SetLength(Size, n);
      end;
    n := 0;
    for i := 0 to Result.Points - 1 do
      if shown[i] then
      begin
        Result.Cats[n] := Result.Cats[i];
        Inc(n);
      end;
    Result.Points := n;
    SetLength(Result.Cats, n);
  end;

var
  s, i, n, r, c: Integer;
  sh, xsh, nsh, zsh: TSheet;
  num: Double;
  anyX: Boolean;
begin
  Result := Default(TChartData);
  SetLength(Result.Series, Length(d.Series));
  for s := 0 to High(d.Series) do
    with Result.Series[s] do
    begin
      sh := SheetOf(d.Series[s].Values);
      xsh := SheetOf(d.Series[s].XValues);
      nsh := SheetOf(d.Series[s].NameRef);
      zsh := SheetOf(d.Series[s].Sizes);
      Color := d.Series[s].Color;
      Secondary := d.Series[s].Secondary;
      Trend := d.Series[s].Trend;
      Equation := d.Series[s].Equation;
      if Color < 0 then Color := ChartColor(s);
      Name := '';
      if nsh <> nil then Name := uCsv.CellText(nsh, d.Series[s].NameRef.R1, d.Series[s].NameRef.C1, True);
      if Name = '' then Name := d.Series[s].NameText;
      if Name = '' then Name := 'Series ' + IntToStr(s + 1);
      if sh = nil then continue;
      n := Count(d.Series[s].Values);
      SetLength(V, n);
      SetLength(Has, n);
      SetLength(X, n);
      SetLength(Size, n);
      anyX := False;
      for i := 0 to n - 1 do
      begin
        At(d.Series[s].Values, i, r, c);
        Has[i] := CellNum(sh, r, c, num);
        V[i] := num;
        if Has[i] and (Result.ValueFormat = '') then Result.ValueFormat := sh.Layout.StyleOf(r, c).NumFmt;
        X[i] := i + 1;
        Size[i] := 1;
        if (d.Kind = ckBubble) and (zsh <> nil) then
        begin
          Size[i] := 0;
          if i < Count(d.Series[s].Sizes) then
          begin
            At(d.Series[s].Sizes, i, r, c);
            if CellNum(zsh, r, c, num) then Size[i] := num;
          end;
          At(d.Series[s].Values, i, r, c);
        end;
        if (d.Kind in [ckScatter, ckBubble]) and (xsh <> nil) then
        begin
          if i < Count(d.Series[s].XValues) then
          begin
            At(d.Series[s].XValues, i, r, c);
            if CellNum(xsh, r, c, num) then
            begin
              anyX := True;
              X[i] := num;
              if Result.XFormat = '' then Result.XFormat := xsh.Layout.StyleOf(r, c).NumFmt;
            end
            else Has[i] := False;
          end
          else Has[i] := False;
        end;
      end;
      { x values that are all text (or missing) count 1, 2, 3 ... }
      if (d.Kind in [ckScatter, ckBubble]) and (xsh <> nil) and not anyX then
        for i := 0 to n - 1 do
        begin
          At(d.Series[s].Values, i, r, c);
          Has[i] := CellNum(sh, r, c, num);
          X[i] := i + 1;
        end;
      Result.Points := Max(Result.Points, n);
    end;
  SetLength(Result.Cats, Result.Points);
  sh := SheetOf(d.Categories);
  for i := 0 to Result.Points - 1 do
    if (sh <> nil) and (i < Count(d.Categories)) then
    begin
      At(d.Categories, i, r, c);
      Result.Cats[i] := uCsv.CellText(sh, r, c, True);
    end
    else
      Result.Cats[i] := IntToStr(i + 1);
  DropHidden;
end;

{ ------------------------------------------------------------------ the layout }

type
  TScale = record
    Lo, Hi, Step: Double;
  end;

function NiceScale(lo, hi: Double; maxTicks: Integer): TScale;
var
  raw, mag, f: Double;
begin
  if hi < lo then begin lo := 0; hi := 1; end;
  if hi - lo < 1e-12 * Max(1, Abs(hi)) then
  begin
    if hi > 0 then lo := Min(lo, 0) else hi := Max(hi, 0);
    if hi - lo < 1e-300 then hi := lo + 1;
  end;
  maxTicks := Max(2, maxTicks);
  raw := (hi - lo) / maxTicks;
  mag := Power(10, Floor(Log10(raw)));
  f := raw / mag;
  if f <= 1 then f := 1 else if f <= 2 then f := 2 else if f <= 5 then f := 5 else f := 10;
  Result.Step := f * mag;
  Result.Lo := Floor(lo / Result.Step + 1e-9) * Result.Step;
  Result.Hi := Ceil(hi / Result.Step - 1e-9) * Result.Step;
  if Result.Hi <= Result.Lo then Result.Hi := Result.Lo + Result.Step;
end;

function NumText(v: Double; const code: string; step: Double): string;
var
  color: string;
begin
  if Abs(v) < Abs(step) * 1e-6 then v := 0;
  if code <> '' then exit(FormatByCode(v, code, color));
  if step <> 0 then v := Round(v / (step / 1000)) * (step / 1000);
  Result := GeneralText(v);
end;

type
  TLayouter = class
    L: TDrawList;
    N: Integer;
    Measure: TChartMeasure;
    function Add(kind: TDrawKind; x1, y1, x2, y2: Double; color: Integer): Integer;
    procedure Text(x, y: Double; const s: string; size, hAlign: Integer; color: Integer = ccText; bold: Boolean = False);
    procedure Poly(const pts: array of TDrawPoint; color: Integer; alpha: Integer = 255);
    function Fit(const s: string; size: Integer; w: Double): string;
    function Width(const s: string; size: Integer): Double;
  end;

function TLayouter.Add(kind: TDrawKind; x1, y1, x2, y2: Double; color: Integer): Integer;
begin
  if N >= Length(L) then SetLength(L, N * 2 + 64);
  L[N] := Default(TDrawItem);
  L[N].Kind := kind;
  L[N].X1 := x1; L[N].Y1 := y1; L[N].X2 := x2; L[N].Y2 := y2;
  L[N].Color := color;
  L[N].Alpha := 255;
  L[N].Width := 1;
  Result := N;
  Inc(N);
end;

procedure TLayouter.Text(x, y: Double; const s: string; size, hAlign: Integer; color: Integer; bold: Boolean);
var
  i: Integer;
begin
  if s = '' then exit;
  i := Add(dkText, x, y, 0, 0, color);
  L[i].Text := s;
  L[i].Size := size;
  L[i].HAlign := hAlign;
  L[i].Bold := bold;
end;

procedure TLayouter.Poly(const pts: array of TDrawPoint; color, alpha: Integer);
var
  i, k: Integer;
begin
  i := Add(dkPoly, 0, 0, 0, 0, color);
  L[i].Alpha := alpha;
  SetLength(L[i].Pts, Length(pts));
  for k := 0 to High(pts) do L[i].Pts[k] := pts[k];
end;

function TLayouter.Width(const s: string; size: Integer): Double;
begin
  Result := Measure(s, size, False);
end;

function TLayouter.Fit(const s: string; size: Integer; w: Double): string;
var
  len: Integer;
begin
  if Width(s, size) <= w then exit(s);
  len := Length(s);
  repeat
    Dec(len);
    { not in the middle of a UTF-8 character }
    while (len > 0) and (Ord(s[len + 1]) and $C0 = $80) do Dec(len);
    Result := Copy(s, 1, len) + #$E2#$80#$A6;
  until (len <= 0) or (Width(Result, size) <= w);
  if len <= 0 then Result := '';
end;

function P(x, y: Double): TDrawPoint;
begin
  Result.X := x;
  Result.Y := y;
end;

{ a colour in shadow (f < 1) or in the light (f > 1) }
function Shade(color: Integer; f: Double): Integer;
var
  n, v: Integer;
begin
  Result := 0;
  for n := 2 downto 0 do
  begin
    v := color shr (n * 8) and $FF;
    if f <= 1 then v := Round(v * f) else v := Round(v + (255 - v) * (f - 1));
    Result := Result shl 8 or v;
  end;
end;

const
  Rising = $5A9E46;                { candles of a stock chart }
  Falling = $C4433F;
  VolumeColor = $A9BEDD;
  TitleSize = 15;
  AxisTitleSize = 12;
  LabelSize = 11;
  Gap = 8;

function LayoutChart(const data: TChartData; const d: TChartDef; w, h: Double; measure: TChartMeasure): TDrawList;
var
  lay: TLayouter;
  x0, y0, x1, y1: Double;          { what is left for the chart itself }
  names: array of string;
  colors: array of Integer;

  procedure Legend;
  var
    i, rowStart: Integer;
    wide, x, y, itemW, rowW: Double;

    procedure Entry(ex, ey: Double; k: Integer; maxW: Double);
    begin
      lay.Add(dkRect, ex, ey - 5, ex + 10, ey + 5, colors[k]);
      lay.Text(ex + 15, ey, lay.Fit(names[k], LabelSize, maxW - 15), LabelSize, -1);
    end;

    procedure Row(first, last: Integer; rw, ry: Double);
    var
      k: Integer;
      rx: Double;
    begin
      rx := (x0 + x1 - rw) / 2;
      for k := first to last do
      begin
        Entry(rx, ry, k, x1 - x0);
        rx := rx + Min(x1 - x0, lay.Width(names[k], LabelSize) + 15) + 14;
      end;
    end;

  var
    rows: array of record First, Last: Integer; W: Double; end;
  begin
    if (d.Legend = lgNone) or (Length(names) = 0) then exit;
    if d.Legend = lgRight then
    begin
      wide := 0;
      for i := 0 to High(names) do wide := Max(wide, lay.Width(names[i], LabelSize) + 15);
      wide := Min(wide, (x1 - x0) * 0.35);
      if wide < 25 then exit;
      y := Max(y0 + 6, (y0 + y1) / 2 - Length(names) * 16 / 2 + 8);
      for i := 0 to High(names) do
      begin
        if y > y1 - 4 then break;
        Entry(x1 - wide, y, i, wide);
        y := y + 16;
      end;
      x1 := x1 - wide - Gap;
      exit;
    end;
    rows := nil;
    rowW := -14;
    rowStart := 0;
    for i := 0 to High(names) do
    begin
      itemW := Min(x1 - x0, lay.Width(names[i], LabelSize) + 15);
      if (i > rowStart) and (rowW + 14 + itemW > x1 - x0) then
      begin
        SetLength(rows, Length(rows) + 1);
        rows[High(rows)].First := rowStart; rows[High(rows)].Last := i - 1; rows[High(rows)].W := rowW;
        rowStart := i;
        rowW := -14;
      end;
      rowW := rowW + 14 + itemW;
    end;
    SetLength(rows, Length(rows) + 1);
    rows[High(rows)].First := rowStart; rows[High(rows)].Last := High(names); rows[High(rows)].W := rowW;
    x := Min(Length(rows), Max(1, Trunc((y1 - y0) * 0.4 / 16)));
    for i := 0 to Round(x) - 1 do
      if d.Legend = lgTop then Row(rows[i].First, rows[i].Last, rows[i].W, y0 + 8 + i * 16)
      else Row(rows[i].First, rows[i].Last, rows[i].W, y1 - 8 - (Round(x) - 1 - i) * 16);
    if d.Legend = lgTop then y0 := y0 + x * 16 + Gap / 2 else y1 := y1 - x * 16 - Gap / 2;
  end;

  procedure Pie;
  var
    i, k, s, rings, steps: Integer;
    total, a0, a1, a, cx, cy, rad, inner, outer, v: Double;
    pts: array of TDrawPoint;
    deep: Boolean;
    squash, thick, b0, b1: Double;

    function Sum(s: Integer): Double;
    var
      i: Integer;
    begin
      Result := 0;
      for i := 0 to High(data.Series[s].V) do
        if data.Series[s].Has[i] and (data.Series[s].V[i] > 0) then Result := Result + data.Series[s].V[i];
    end;

    function At(radius, angle: Double): TDrawPoint;
    begin
      Result := P(cx + radius * Cos(angle), cy + radius * Sin(angle) * squash);
    end;

  begin
    cx := (x0 + x1) / 2;
    cy := (y0 + y1) / 2;
    rad := Min(x1 - x0, y1 - y0) / 2 - 2;
    { a pie is one disc of the first series; a doughnut has a ring for each, the first one inside }
    rings := Min(1, Length(data.Series));
    if d.Kind = ckDoughnut then rings := Length(data.Series);
    total := 0;
    for s := 0 to rings - 1 do total := total + Sum(s);
    if (total <= 0) or (rad < 4) then
    begin
      lay.Text(cx, cy, 'No data', LabelSize, 0);
      exit;
    end;
    deep := d.Depth and (d.Kind = ckPie);
    squash := 1;
    if deep then
    begin
      { seen from above and in front: an ellipse, with a wall along the near edge }
      squash := 0.6;
      rad := Min((x1 - x0) / 2 - 2, (y1 - y0) / (2 * squash + 0.18) - 2);
      thick := rad * 0.18;
      cy := cy - thick / 2;
      total := Sum(0);
      a0 := -Pi / 2;
      for i := 0 to High(data.Series[0].V) do
      begin
        if not data.Series[0].Has[i] or (data.Series[0].V[i] <= 0) then continue;
        a1 := a0 + data.Series[0].V[i] / total * 2 * Pi;
        { only the part of the edge between 0 and Pi faces the front }
        b0 := Max(a0, 0);
        b1 := Min(a1, Pi);
        if b1 > b0 then
        begin
          steps := Max(1, Ceil((b1 - b0) / 0.05));
          SetLength(pts, (steps + 1) * 2);
          for k := 0 to steps do
          begin
            a := b0 + (b1 - b0) * k / steps;
            pts[k] := At(rad, a);
            pts[steps * 2 + 1 - k] := P(At(rad, a).X, At(rad, a).Y + thick);
          end;
          lay.Poly(pts, Shade(ChartColor(i), 0.7));
        end;
        a0 := a1;
      end;
    end;
    for s := 0 to rings - 1 do
    begin
      total := Sum(s);
      if total <= 0 then continue;
      if d.Kind = ckDoughnut then
      begin
        inner := rad * (0.45 + 0.55 * s / rings);
        outer := rad * (0.45 + 0.55 * (s + 1) / rings);
      end
      else
      begin
        inner := 0;
        outer := rad;
      end;
      a0 := -Pi / 2;
      for i := 0 to High(data.Series[s].V) do
      begin
        if not data.Series[s].Has[i] or (data.Series[s].V[i] <= 0) then continue;
        v := data.Series[s].V[i];
        a1 := a0 + v / total * 2 * Pi;
        steps := Max(1, Ceil((a1 - a0) / 0.05));
        if inner > 0 then
        begin
          { out along the outer edge and back along the inner one, as one shape so that no seams show }
          SetLength(pts, (steps + 1) * 2);
          for k := 0 to steps do
          begin
            a := a0 + (a1 - a0) * k / steps;
            pts[k] := At(outer, a);
            pts[steps * 2 + 1 - k] := At(inner, a);
          end;
          lay.Poly(pts, ChartColor(i));
        end
        else if v / total > 0.999999 then
        begin
          SetLength(pts, steps);
          for k := 0 to steps - 1 do pts[k] := At(outer, a0 + (a1 - a0) * k / steps);
          lay.Poly(pts, ChartColor(i));
        end
        else
        begin
          SetLength(pts, steps + 2);
          pts[0] := P(cx, cy);
          for k := 0 to steps do pts[k + 1] := At(outer, a0 + (a1 - a0) * k / steps);
          lay.Poly(pts, ChartColor(i));
        end;
        { a thin line between the slices }
        if v / total <= 0.999999 then
          lay.Add(dkLine, At(inner, a0).X, At(inner, a0).Y, At(outer, a0).X, At(outer, a0).Y, ccBack);
        a0 := a1;
      end;
      { and between the rings }
      if (inner > 0) and (s > 0) then
        for k := 0 to 71 do
          lay.Add(dkLine, At(inner, k * Pi / 36).X, At(inner, k * Pi / 36).Y, At(inner, (k + 1) * Pi / 36).X,
            At(inner, (k + 1) * Pi / 36).Y, ccBack);
      if not d.Labels then continue;
      a0 := -Pi / 2;
      for i := 0 to High(data.Series[s].V) do
      begin
        if not data.Series[s].Has[i] or (data.Series[s].V[i] <= 0) then continue;
        v := data.Series[s].V[i];
        a1 := a0 + v / total * 2 * Pi;
        a := (a0 + a1) / 2;
        if v / total >= 0.035 then
        begin
          if inner > 0 then outer := (inner + rad * (0.45 + 0.55 * (s + 1) / rings)) / 2 else outer := rad * 0.66;
          lay.Text(At(outer, a).X, At(outer, a).Y, NumText(v, data.ValueFormat, 0), LabelSize, 0, $FFFFFF, True);
        end;
        a0 := a1;
      end;
    end;
  end;

  { a spoke for each category, the values further out the larger they are }
  procedure Radar;
  var
    s, i, k, n, ticks, j: Integer;
    lo, hi, cx, cy, rad, v, t, a, labW: Double;
    vs: TScale;
    any: Boolean;
    pts: array of TDrawPoint;

    function Spoke(i: Integer; val: Double): TDrawPoint;
    var
      r, a: Double;
    begin
      r := rad * (val - vs.Lo) / (vs.Hi - vs.Lo);
      a := -Pi / 2 + i * 2 * Pi / n;
      Result := P(cx + r * Cos(a), cy + r * Sin(a));
    end;

    procedure Join(const a, b: TDrawPoint; color, width: Integer);
    var
      k: Integer;
    begin
      k := lay.Add(dkLine, a.X, a.Y, b.X, b.Y, color);
      lay.L[k].Width := width;
    end;

  begin
    n := data.Points;
    lo := 0; hi := 0;
    any := False;
    for s := 0 to High(data.Series) do
      for i := 0 to High(data.Series[s].V) do
        if data.Series[s].Has[i] then
        begin
          any := True;
          lo := Min(lo, data.Series[s].V[i]);
          hi := Max(hi, data.Series[s].V[i]);
        end;
    cx := (x0 + x1) / 2;
    cy := (y0 + y1) / 2;
    labW := 0;
    for i := 0 to n - 1 do labW := Max(labW, lay.Width(data.Cats[i], LabelSize));
    labW := Min(labW, (x1 - x0) * 0.22);
    rad := Min((x1 - x0) / 2 - labW - 8, (y1 - y0) / 2 - LabelSize - 6);
    if not any or (rad < 10) then
    begin
      lay.Text(cx, cy, 'No data', LabelSize, 0);
      exit;
    end;
    vs := NiceScale(lo, hi, Max(2, Min(6, Trunc(rad / 24))));
    ticks := Round((vs.Hi - vs.Lo) / vs.Step);
    for k := 1 to ticks do
      for i := 0 to n - 1 do Join(Spoke(i, vs.Lo + k * vs.Step), Spoke((i + 1) mod n, vs.Lo + k * vs.Step), ccGrid, 1);
    for i := 0 to n - 1 do
    begin
      Join(P(cx, cy), Spoke(i, vs.Hi), ccGrid, 1);
      a := -Pi / 2 + i * 2 * Pi / n;
      if Cos(a) > 0.2 then j := -1 else if Cos(a) < -0.2 then j := 1 else j := 0;
      lay.Text(cx + (rad + 6) * Cos(a), cy + (rad + 9) * Sin(a), lay.Fit(data.Cats[i], LabelSize, labW + 2), LabelSize, j);
    end;
    for k := 0 to ticks do
    begin
      t := vs.Lo + k * vs.Step;
      lay.Text(cx - 4, Spoke(0, t).Y, NumText(t, data.ValueFormat, vs.Step), LabelSize - 1, 1);
    end;
    for s := 0 to High(data.Series) do
    begin
      pts := nil;
      for i := 0 to n - 1 do
      begin
        if (i > High(data.Series[s].V)) or not data.Series[s].Has[i] then continue;
        k := (i + 1) mod n;
        v := data.Series[s].V[i];
        if (k <= High(data.Series[s].V)) and data.Series[s].Has[k] then
          Join(Spoke(i, v), Spoke(k, data.Series[s].V[k]), data.Series[s].Color, 2);
        lay.Add(dkDot, Spoke(i, v).X, Spoke(i, v).Y, 3, 0, data.Series[s].Color);
        if d.Labels then lay.Text(Spoke(i, v).X, Spoke(i, v).Y - 9, NumText(v, data.ValueFormat, 0), LabelSize, 0);
      end;
    end;
  end;

  { the charts with a value axis }
  procedure Axes;
  var
    s, i, n, k, ticks, every: Integer;
    lo, hi, xlo, xhi, pos, neg, v, t, px, py, band, bw, base, gx, gy, labW, catW, lastX, lastY: Double;
    vs, xsc: TScale;
    horizontal, stacked, scatter, bubble, stock, have, any: Boolean;
    bars, ohlc, v0, ci, si: Integer;
    percent, deep: Boolean;
    dx, dy, volHi, rx, lo2, hi2: Double;
    right, use2, any2: Boolean;
    totals: array of Double;
    ps: TScale;
    maxSize, maxRad, rad: Double;
    sumPos, sumNeg: array of Double;
    pts: array of TDrawPoint;
    catTitle, valTitle, leftTitle, bottomTitle, txt: string;
    prevTop: array of TDrawPoint;

    { the value as it is placed: its share of the category's total on a percent chart }
    function V_(s, i: Integer): Double;
    begin
      Result := data.Series[s].V[i];
      if percent then
        if totals[i] > 0 then Result := Result / totals[i] * 100 else Result := 0;
    end;

    function PPos(val: Double): Double;       { a price, on the right hand axis of a stock chart with volume }
    begin
      if (v0 = 0) and not right then Result := y1 - (val - vs.Lo) / (vs.Hi - vs.Lo) * (y1 - y0)
      else Result := y1 - (val - ps.Lo) / (ps.Hi - ps.Lo) * (y1 - y0);
    end;

    { a face of a solid: from (ax, ay) to (bx, by), swept back by the depth }
    procedure Sweep(ax, ay, bx, by: Double; color: Integer);
    begin
      lay.Poly([P(ax, ay), P(bx, by), P(bx + dx, by - dy), P(ax + dx, ay - dy)], color);
    end;

    { a column or bar over the rectangle, a solid one in a 3D look }
    procedure Block(ax, ay, bx, by: Double; color: Integer);
    begin
      if deep then
      begin
        Sweep(ax, ay, bx, ay, Shade(color, 1.25));
        Sweep(bx, ay, bx, by, Shade(color, 0.7));
      end;
      lay.Add(dkRect, ax, ay, bx, by, color);
    end;

    function VPos(val: Double): Double;       { along the value axis }
    begin
      if use2 then exit(y1 - (val - ps.Lo) / (ps.Hi - ps.Lo) * (y1 - y0));
      if horizontal then Result := x0 + (val - vs.Lo) / (vs.Hi - vs.Lo) * (x1 - x0)
      else Result := y1 - (val - vs.Lo) / (vs.Hi - vs.Lo) * (y1 - y0);
    end;

    function XPos(val: Double): Double;
    begin
      Result := x0 + (val - xsc.Lo) / (xsc.Hi - xsc.Lo) * (x1 - x0);
    end;

    function OnRight(s: Integer): Boolean;
    begin
      Result := right and data.Series[s].Secondary;
    end;

    function CatPos(c: Integer): Double;      { the middle of category c }
    begin
      if horizontal then Result := y0 + (c + 0.5) * band
      else if d.Kind = ckArea then
      begin
        if n = 1 then Result := (x0 + x1) / 2 else Result := x0 + c * (x1 - x0) / (n - 1);
      end
      else Result := x0 + (c + 0.5) * band;
    end;

    procedure Dot(dx, dy: Double; color: Integer);
    begin
      lay.Add(dkDot, dx, dy, 3, 0, color);
    end;

    { a dashed line fitted through series s: over x of a scatter, over 1, 2, 3 ... of the categories }
    procedure Trend(s: Integer);
    const
      Period = 3;                             { of a moving average }
    var
      i, j, k, m: Integer;
      t: TChartTrend;
      x, y, sx, sy, sxx, sxy, a, b, first, last, qx, qy, ax, ay: Double;
      have, on_: Boolean;
      colour: Integer;

      procedure Place(x, val: Double; out px, py: Double);
      var
        along: Double;
      begin
        if scatter then along := XPos(x)
        else if n > 1 then along := CatPos(0) + (x - 1) * (CatPos(n - 1) - CatPos(0)) / (n - 1)
        else along := CatPos(0);
        if horizontal then begin px := VPos(val); py := along; end
        else begin px := along; py := VPos(val); end;
      end;

      { a piece of the line, in dashes }
      procedure Dashes(x1_, y1_, x2_, y2_: Double);
      var
        i, m, w: Integer;
      begin
        m := Max(1, Round(Sqrt(Sqr(x2_ - x1_) + Sqr(y2_ - y1_)) / 5));
        for i := 0 to m - 1 do
          if on_ xor Odd(i) then
          begin
            w := lay.Add(dkLine, x1_ + (x2_ - x1_) * i / m, y1_ + (y2_ - y1_) * i / m,
              x1_ + (x2_ - x1_) * (i + 1) / m, y1_ + (y2_ - y1_) * (i + 1) / m, colour);
            lay.L[w].Width := 1.5;
          end;
        if Odd(m) then on_ := not on_;
      end;

    begin
      t := data.Series[s].Trend;
      use2 := OnRight(s);
      colour := Shade(data.Series[s].Color, 0.65);
      on_ := True;
      have := False;
      ax := 0; ay := 0;
      if t = trAverage then
      begin
        for i := Period - 1 to High(data.Series[s].V) do
        begin
          y := 0; m := 0;
          for j := i - Period + 1 to i do
            if data.Series[s].Has[j] then begin y := y + data.Series[s].V[j]; Inc(m); end;
          if m = 0 then continue;
          if scatter then x := data.Series[s].X[i] else x := i + 1;
          Place(x, y / m, qx, qy);
          if have then Dashes(ax, ay, qx, qy);
          have := True; ax := qx; ay := qy;
        end;
        exit;
      end;
      sx := 0; sy := 0; sxx := 0; sxy := 0; m := 0;
      first := 0; last := 0;
      for i := 0 to High(data.Series[s].V) do
      begin
        if not data.Series[s].Has[i] then continue;
        if scatter then x := data.Series[s].X[i] else x := i + 1;
        y := data.Series[s].V[i];
        { logarithms want numbers above nothing }
        if ((t in [trLogarithmic, trPower]) and (x <= 0)) or ((t in [trExponential, trPower]) and (y <= 0)) then continue;
        if m = 0 then begin first := x; last := x; end;
        first := Min(first, x); last := Max(last, x);
        if t in [trLogarithmic, trPower] then x := Ln(x);
        if t in [trExponential, trPower] then y := Ln(y);
        sx := sx + x; sy := sy + y; sxx := sxx + x * x; sxy := sxy + x * y;
        Inc(m);
      end;
      if (m < 2) or (Abs(m * sxx - sx * sx) < 1e-12) then exit;
      b := (m * sxy - sx * sy) / (m * sxx - sx * sx);
      a := (sy - b * sx) / m;
      for k := 0 to 40 do
      begin
        x := first + (last - first) * k / 40;
        if t in [trLogarithmic, trPower] then qx := Ln(x) else qx := x;
        y := a + b * qx;
        if t in [trExponential, trPower] then y := Exp(EnsureRange(y, -300, 300));
        { what leaves the plot is left out }
        if use2 then begin if (y < ps.Lo) or (y > ps.Hi) then begin have := False; continue; end; end
        else if (y < vs.Lo) or (y > vs.Hi) then begin have := False; continue; end;
        Place(x, y, qx, qy);
        if have then Dashes(ax, ay, qx, qy);
        have := True; ax := qx; ay := qy;
      end;
      if data.Series[s].Equation and have then
      begin
        i := lay.Add(dkText, ax, Max(ay - LabelSize, LabelSize), 0, 0, colour);
        lay.L[i].Text := TrendEquation(t, a, b);
        lay.L[i].Size := LabelSize;
        lay.L[i].HAlign := 1;
      end;
    end;

  begin
    horizontal := d.Kind = ckBar;
    scatter := d.Kind in [ckScatter, ckBubble];
    bubble := d.Kind = ckBubble;
    stock := d.Kind = ckStock;
    stacked := d.Stacked and (d.Kind in [ckColumn, ckBar, ckArea, ckColumnLine]);
    { the series drawn as columns: all of them, but for the last of a column and line chart }
    bars := Length(data.Series);
    if (d.Kind = ckColumnLine) and (bars > 1) then Dec(bars);
    if stock and (Length(data.Series) < 3) then
    begin
      lay.Text((x0 + x1) / 2, (y0 + y1) / 2, 'Needs high, low and close', LabelSize, 0);
      exit;
    end;
    v0 := Ord(stock and d.Volume and (Length(data.Series) >= 4));
    ohlc := Ord(stock and (Length(data.Series) - v0 >= 4));
    percent := stacked and d.Percent and ChartHasPercent(d.Kind);
    deep := d.Depth and ChartHasDepth(d.Kind);
    SetLength(totals, data.Points);
    if percent then
      for s := 0 to High(data.Series) do
        for i := 0 to High(data.Series[s].V) do
          if data.Series[s].Has[i] then totals[i] := totals[i] + Abs(data.Series[s].V[i]);
    { an axis at the right when some series, but not all, ask for it }
    right := False;
    if ChartHasSecondary(d) then
    begin
      k := 0;
      for s := 0 to High(data.Series) do
        if data.Series[s].Secondary then Inc(k);
      right := (k > 0) and (k < Length(data.Series));
    end;
    use2 := False;
    lo2 := 0; hi2 := 0; any2 := False;
    if right then
      for s := 0 to High(data.Series) do
        if data.Series[s].Secondary then
          for i := 0 to High(data.Series[s].V) do
            if data.Series[s].Has[i] then
            begin
              v := data.Series[s].V[i];
              if not any2 then begin lo2 := v; hi2 := v; any2 := True; end;
              lo2 := Min(lo2, v); hi2 := Max(hi2, v);
            end;
    volHi := 0;
    if v0 = 1 then
      for i := 0 to High(data.Series[0].V) do
        if data.Series[0].Has[i] then volHi := Max(volHi, data.Series[0].V[i]);
    n := data.Points;
    lo := 0; hi := 0; xlo := 0; xhi := 0;
    any := False;
    SetLength(sumPos, n);
    SetLength(sumNeg, n);
    for s := 0 to High(data.Series) do
      for i := 0 to High(data.Series[s].V) do
      begin
        if not data.Series[s].Has[i] or (s < v0) then continue;
        v := V_(s, i);
        if OnRight(s) then
        begin
          if scatter then
          begin
            if not any then begin xlo := data.Series[s].X[i]; xhi := xlo; lo := 0; hi := 0; end;
            xlo := Min(xlo, data.Series[s].X[i]); xhi := Max(xhi, data.Series[s].X[i]);
          end;
          continue;
        end;
        if stacked and (s < bars) then
        begin
          if v >= 0 then sumPos[i] := sumPos[i] + v else sumNeg[i] := sumNeg[i] + v;
        end
        else
        begin
          if not any then begin lo := v; hi := v; end;
          lo := Min(lo, v); hi := Max(hi, v);
        end;
        if scatter then
        begin
          if not any then begin xlo := data.Series[s].X[i]; xhi := xlo; end;
          xlo := Min(xlo, data.Series[s].X[i]); xhi := Max(xhi, data.Series[s].X[i]);
        end;
        any := True;
      end;
    if not any then
    begin
      lay.Text((x0 + x1) / 2, (y0 + y1) / 2, 'No data', LabelSize, 0);
      exit;
    end;
    if stacked then
      for i := 0 to n - 1 do begin hi := Max(hi, sumPos[i]); lo := Min(lo, sumNeg[i]); end;
    if stock then
    begin
      { prices: only the range they cover }
      t := (hi - lo) * 0.05;
      lo := lo - t;
      hi := hi + t;
      { with volume, the prices keep to the upper part and leave the columns the lower }
      if v0 = 1 then lo := lo - (hi - lo) * 0.7;
    end
    else if not scatter then begin lo := Min(lo, 0); hi := Max(hi, 0); end
    else
    begin
      { a scatter need not start at zero, but does when the values are near it }
      if (lo > 0) and (lo < hi * 0.5) then lo := 0;
      if (hi < 0) and (hi > lo * 0.5) then hi := 0;
    end;
    maxSize := 0;
    if bubble then
      for s := 0 to High(data.Series) do
        for i := 0 to High(data.Series[s].V) do
          if data.Series[s].Has[i] then maxSize := Max(maxSize, data.Series[s].Size[i]);

    if bubble then
    begin
      t := (hi - lo) * 0.12; lo := lo - t * Ord(lo <> 0); hi := hi + t;
      t := (xhi - xlo) * 0.12; if t = 0 then t := 1; xlo := xlo - t; xhi := xhi + t;
    end;

    if horizontal then begin leftTitle := d.XTitle; bottomTitle := d.YTitle; end
    else begin leftTitle := d.YTitle; bottomTitle := d.XTitle; end;
    if bottomTitle <> '' then
    begin
      y1 := y1 - AxisTitleSize - 6;
      lay.Text((x0 + x1) / 2, y1 + AxisTitleSize, lay.Fit(bottomTitle, AxisTitleSize, w - 2 * Gap), AxisTitleSize, 0);
    end;
    if leftTitle <> '' then
    begin
      k := lay.Add(dkText, x0 + AxisTitleSize / 2, (y0 + y1) / 2, 0, 0, ccText);
      lay.L[k].Text := lay.Fit(leftTitle, AxisTitleSize, y1 - y0);
      lay.L[k].Size := AxisTitleSize;
      lay.L[k].Upright := True;
      x0 := x0 + AxisTitleSize + 6;
    end;
    y0 := y0 + 4;
    y1 := y1 - LabelSize - 7;                  { the labels under the chart }
    dx := 0; dy := 0;
    if deep then
    begin
      dx := Max(5, Min(16, Min(x1 - x0, y1 - y0) * 0.06));
      dy := dx * 0.7;
      y0 := y0 + dy;
      x1 := x1 - dx;
    end;

    if horizontal then
    begin
      catW := 0;
      for i := 0 to n - 1 do catW := Max(catW, lay.Width(data.Cats[i], LabelSize));
      catW := Min(catW, (x1 - x0) * 0.33);
      x0 := x0 + catW + 6;
      x1 := x1 - 10;
      vs := NiceScale(lo, hi, Min(8, Trunc((x1 - x0) / 55)));
    end
    else
    begin
      vs := NiceScale(lo, hi, Min(8, Trunc((y1 - y0) / 28)));
      labW := 0;
      ticks := Round((vs.Hi - vs.Lo) / vs.Step);
      if percent then labW := lay.Width('-100%', LabelSize)
      else for k := 0 to ticks do labW := Max(labW, lay.Width(NumText(vs.Lo + k * vs.Step, data.ValueFormat, vs.Step), LabelSize));
      if v0 = 1 then
      begin
        { volume on the left, from nothing and only up to half way; prices on the right }
        vs := NiceScale(0, volHi * 2.6, Min(8, Trunc((y1 - y0) / 28)));
        ticks := Round((vs.Hi - vs.Lo) / vs.Step);
        labW := 0;
        for k := 0 to ticks do labW := Max(labW, lay.Width(NumText(vs.Lo + k * vs.Step, '', vs.Step), LabelSize));
        ps := NiceScale(lo, hi, Min(8, Trunc((y1 - y0) / 28)));
        rx := 0;
        for k := 0 to Round((ps.Hi - ps.Lo) / ps.Step) do
          rx := Max(rx, lay.Width(NumText(ps.Lo + k * ps.Step, data.ValueFormat, ps.Step), LabelSize));
        x1 := x1 - rx - 6;
      end;
      if right then
      begin
        if d.Y2Title <> '' then
        begin
          k := lay.Add(dkText, x1 - AxisTitleSize / 2, (y0 + y1) / 2, 0, 0, ccText);
          lay.L[k].Text := lay.Fit(d.Y2Title, AxisTitleSize, y1 - y0);
          lay.L[k].Size := AxisTitleSize;
          lay.L[k].Upright := True;
          x1 := x1 - AxisTitleSize - 6;
        end;
        if not scatter then begin lo2 := Min(lo2, 0); hi2 := Max(hi2, 0); end;
        ps := NiceScale(lo2, hi2, Min(8, Trunc((y1 - y0) / 28)));
        rx := 0;
        for k := 0 to Round((ps.Hi - ps.Lo) / ps.Step) do
          rx := Max(rx, lay.Width(NumText(ps.Lo + k * ps.Step, data.ValueFormat, ps.Step), LabelSize));
        x1 := x1 - rx - 6;
      end;
      x0 := x0 + Min(labW, (x1 - x0) * 0.33) + 6;
    end;
    if (x1 - x0 < 20) or (y1 - y0 < 20) then exit;

    { grid lines and the labels of the value axis }
    ticks := Round((vs.Hi - vs.Lo) / vs.Step);
    for k := 0 to ticks do
    begin
      t := vs.Lo + k * vs.Step;
      if percent then txt := NumText(t, '', vs.Step) + '%'
      else if v0 = 1 then txt := NumText(t, '', vs.Step)
      else txt := NumText(t, data.ValueFormat, vs.Step);
      if horizontal then
      begin
        gx := VPos(t);
        { in a 3D look the grid is on the back wall, and runs along the floor to it }
        if deep then lay.Add(dkLine, gx, y1, gx + dx, y1 - dy, ccGrid);
        lay.Add(dkLine, gx + dx, y0 - dy, gx + dx, y1 - dy, ccGrid);
        lay.Text(gx, y1 + 4 + LabelSize / 2, txt, LabelSize, 0);
      end
      else
      begin
        gy := VPos(t);
        if deep then lay.Add(dkLine, x0, gy, x0 + dx, gy - dy, ccGrid);
        lay.Add(dkLine, x0 + dx, gy - dy, x1 + dx, gy - dy, ccGrid);
        lay.Text(x0 - 5, gy, txt, LabelSize, 1);
      end;
    end;
    if (v0 = 1) or right then
      for k := 0 to Round((ps.Hi - ps.Lo) / ps.Step) do
      begin
        t := ps.Lo + k * ps.Step;
        lay.Text(x1 + 5, PPos(t), NumText(t, data.ValueFormat, ps.Step), LabelSize, -1);
      end;

    { the other axis }
    band := 0;
    if scatter then
    begin
      xsc := NiceScale(xlo, xhi, Min(10, Trunc((x1 - x0) / 60)));
      ticks := Round((xsc.Hi - xsc.Lo) / xsc.Step);
      for k := 0 to ticks do
      begin
        t := xsc.Lo + k * xsc.Step;
        gx := XPos(t);
        lay.Add(dkLine, gx, y1, gx, y1 + 3, ccAxis);
        lay.Text(gx, y1 + 4 + LabelSize / 2, NumText(t, data.XFormat, xsc.Step), LabelSize, 0);
      end;
    end
    else
    begin
      if horizontal then band := (y1 - y0) / n else band := (x1 - x0) / n;
      catW := 0;
      for i := 0 to n - 1 do catW := Max(catW, lay.Width(data.Cats[i], LabelSize));
      if horizontal then
      begin
        every := Max(1, Ceil((LabelSize + 2) / band));
        for i := 0 to n - 1 do
          if i mod every = 0 then lay.Text(x0 - 5, CatPos(i), lay.Fit(data.Cats[i], LabelSize, x0 - 8), LabelSize, 1);
      end
      else
      begin
        { long names are cut, and only every second or third shown when they are many }
        every := Max(1, Ceil(Min(catW + 6, 60) / Max(0.01, (x1 - x0) / Max(1, n - Ord(d.Kind = ckArea)))));
        for i := 0 to n - 1 do
          if i mod every = 0 then
            lay.Text(CatPos(i), y1 + 4 + LabelSize / 2, lay.Fit(data.Cats[i], LabelSize, Max(10, band * every - 4)), LabelSize, 0);
      end;
    end;

    base := VPos(EnsureRange(0, vs.Lo, vs.Hi));
    case d.Kind of
      ckColumn, ckBar, ckColumnLine:
        begin
          k := Max(1, bars);
          if stacked then bw := band * 0.65 else bw := band * 0.75 / k;
          for ci := 0 to n - 1 do
          begin
            { solid bars are drawn from the bottom up, so that the upper one lies over the lower }
            if deep and horizontal then i := n - 1 - ci else i := ci;
            pos := 0; neg := 0;
            for si := 0 to bars - 1 do
            begin
              if deep and horizontal and not stacked then s := bars - 1 - si else s := si;
              if (i > High(data.Series[s].V)) or not data.Series[s].Has[i] then continue;
              v := V_(s, i);
              use2 := OnRight(s);
              if stacked then
              begin
                if v >= 0 then begin t := pos; pos := pos + v; end else begin t := neg; neg := neg + v; end;
                px := CatPos(i) - bw / 2;
              end
              else
              begin
                t := 0;
                px := CatPos(i) - bw * k / 2 + s * bw;
              end;
              if horizontal then
                Block(Min(VPos(t), VPos(t + v)), px, Max(VPos(t), VPos(t + v)), px + Max(1, bw - Ord(bw > 4)), data.Series[s].Color)
              else
                Block(px, Min(VPos(t), VPos(t + v)), px + Max(1, bw - Ord(bw > 4)), Max(VPos(t), VPos(t + v)), data.Series[s].Color);
              if d.Labels then
              begin
                txt := NumText(data.Series[s].V[i], data.ValueFormat, 0);
                if stacked then
                begin
                  if horizontal then
                  begin
                    if Abs(VPos(t + v) - VPos(t)) > lay.Width(txt, LabelSize) + 4 then
                      lay.Text((VPos(t) + VPos(t + v)) / 2, px + bw / 2, txt, LabelSize, 0, $FFFFFF);
                  end
                  else if Abs(VPos(t + v) - VPos(t)) > LabelSize + 2 then
                    lay.Text(px + bw / 2, (VPos(t) + VPos(t + v)) / 2, txt, LabelSize, 0, $FFFFFF);
                end
                else if horizontal then
                begin
                  if v >= 0 then lay.Text(VPos(v) + 3, px + bw / 2, txt, LabelSize, -1)
                  else lay.Text(VPos(v) - 3, px + bw / 2, txt, LabelSize, 1);
                end
                else
                  lay.Text(px + bw / 2 + IfThen(v >= 0, dx / 2), VPos(v) + IfThen(v >= 0, -7 - dy, 8), txt, LabelSize, 0);
              end;
            end;
          end;
        end;
      ckArea:
        begin
          SetLength(prevTop, n);
          for i := 0 to n - 1 do prevTop[i] := P(CatPos(i), base);
          for i := 0 to n - 1 do sumPos[i] := 0;
          for si := 0 to High(data.Series) do
          begin
            { solid areas one behind another: the last series first }
            if deep and not stacked then s := High(data.Series) - si else s := si;
            SetLength(pts, n * 2);
            for i := 0 to n - 1 do
            begin
              v := 0;
              if (i <= High(data.Series[s].V)) and data.Series[s].Has[i] then v := V_(s, i);
              if stacked then begin sumPos[i] := sumPos[i] + v; v := sumPos[i]; end;
              pts[i] := P(CatPos(i), VPos(v));
              if stacked then pts[n * 2 - 1 - i] := prevTop[i] else pts[n * 2 - 1 - i] := P(CatPos(i), base);
            end;
            if deep then
              for i := 0 to n - 2 do Sweep(pts[i].X, pts[i].Y, pts[i + 1].X, pts[i + 1].Y, Shade(data.Series[s].Color, 1.25));
            if deep and (n > 1) then Sweep(pts[n - 1].X, pts[n - 1].Y, pts[n].X, pts[n].Y, Shade(data.Series[s].Color, 0.7));
            if n > 1 then lay.Poly(pts, data.Series[s].Color, IfThen(stacked or deep, 255, 150));
            for i := 0 to n - 2 do
            begin
              k := lay.Add(dkLine, pts[i].X, pts[i].Y, pts[i + 1].X, pts[i + 1].Y, data.Series[s].Color);
              lay.L[k].Width := 2;
            end;
            for i := 0 to n - 1 do
            begin
              prevTop[i] := pts[i];
              if (n = 1) then Dot(pts[i].X, pts[i].Y, data.Series[s].Color);
              if d.Labels and (i <= High(data.Series[s].V)) and data.Series[s].Has[i] then
                lay.Text(pts[i].X, pts[i].Y - 8, NumText(data.Series[s].V[i], data.ValueFormat, 0), LabelSize, 0);
            end;
          end;
        end;
      ckStock:
        for i := 0 to n - 1 do
        begin
          { high and low are the two after the open, or the first two; the close comes last }
          have := True;
          for s := 0 to v0 + 2 + ohlc do
            if (i > High(data.Series[s].V)) or not data.Series[s].Has[i] then have := False;
          if not have then continue;
          px := CatPos(i);
          bw := Max(2, Min(14, band * 0.55));
          if v0 = 1 then lay.Add(dkRect, px - bw / 2, VPos(data.Series[0].V[i]), px + bw / 2, VPos(0), VolumeColor);
          v := data.Series[v0 + 2 + ohlc].V[i];
          lay.Add(dkLine, px, PPos(data.Series[v0 + ohlc].V[i]), px, PPos(data.Series[v0 + ohlc + 1].V[i]), ccAxis);
          if ohlc = 1 then
          begin
            t := data.Series[v0].V[i];
            if v >= t then k := Rising else k := Falling;
            lay.Add(dkRect, px - bw / 2, PPos(Max(t, v)), px + bw / 2, Max(PPos(Min(t, v)), PPos(Max(t, v)) + 1), k);
          end
          else
          begin
            k := lay.Add(dkLine, px, PPos(v), px + bw / 2 + 1, PPos(v), ccText);
            lay.L[k].Width := 2;
          end;
          if d.Labels then lay.Text(px, PPos(data.Series[v0 + ohlc].V[i]) - 8, NumText(v, data.ValueFormat, 0), LabelSize, 0);
        end;
      ckBubble:
        begin
          maxRad := Max(6, Min(x1 - x0, y1 - y0) / 9);
          for s := 0 to High(data.Series) do
            for i := 0 to High(data.Series[s].V) do
            begin
              if not data.Series[s].Has[i] or (data.Series[s].Size[i] <= 0) or (maxSize <= 0) then continue;
              v := data.Series[s].V[i];
              { the area, not the width, grows with the size }
              rad := maxRad * Sqrt(data.Series[s].Size[i] / maxSize);
              px := XPos(data.Series[s].X[i]);
              py := VPos(v);
              SetLength(pts, 36);
              for k := 0 to 35 do pts[k] := P(px + rad * Cos(k * Pi / 18), py + rad * Sin(k * Pi / 18));
              lay.Poly(pts, data.Series[s].Color, 170);
              if d.Labels then lay.Text(px, py, NumText(v, data.ValueFormat, 0), LabelSize, 0);
            end;
        end;
      ckLine, ckScatter:
        for s := 0 to High(data.Series) do
        begin
          have := False;
          lastX := 0; lastY := 0;
          for i := 0 to High(data.Series[s].V) do
          begin
            use2 := OnRight(s);
            if not data.Series[s].Has[i] then begin have := False; continue; end;
            v := data.Series[s].V[i];
            if deep and have then
            begin
              Sweep(lastX, lastY, CatPos(i), VPos(v), Shade(data.Series[s].Color, 1.2));
            end;
            if scatter then px := XPos(data.Series[s].X[i]) else px := CatPos(i);
            py := VPos(v);
            { a line chart joins its points; a scatter shows them only }
            if have and not scatter then
            begin
              k := lay.Add(dkLine, lastX, lastY, px, py, data.Series[s].Color);
              lay.L[k].Width := 2;
            end;
            have := True;
            lastX := px; lastY := py;
            if scatter or (n <= 40) then Dot(px, py, data.Series[s].Color);
            if d.Labels then lay.Text(px, py - 9, NumText(v, data.ValueFormat, 0), LabelSize, 0);
          end;
        end;
    end;

    use2 := False;
    if (d.Kind = ckColumnLine) and (bars < Length(data.Series)) then
    begin
      s := High(data.Series);
      use2 := OnRight(s);
      have := False;
      lastX := 0; lastY := 0;
      for i := 0 to High(data.Series[s].V) do
      begin
        if not data.Series[s].Has[i] then begin have := False; continue; end;
        v := data.Series[s].V[i];
        px := CatPos(i);
        py := VPos(v);
        if have then
        begin
          k := lay.Add(dkLine, lastX, lastY, px, py, data.Series[s].Color);
          lay.L[k].Width := 2.5;
        end;
        have := True;
        lastX := px; lastY := py;
        if n <= 40 then Dot(px, py, data.Series[s].Color);
        if d.Labels then lay.Text(px, py - 9, NumText(v, data.ValueFormat, 0), LabelSize, 0);
      end;
    end;

    if ChartHasTrend(d) then
      for s := 0 to High(data.Series) do
        if data.Series[s].Trend <> trNone then Trend(s);
    use2 := False;

    { the axis lines, over the marks }
    if (v0 = 1) or right then lay.Add(dkLine, x1, y0, x1, y1, ccAxis);
    if horizontal then
    begin
      lay.Add(dkLine, base, y0, base, y1, ccAxis);
    end
    else
    begin
      lay.Add(dkLine, x0, base, x1, base, ccAxis);
      lay.Add(dkLine, x0, y0, x0, y1, ccAxis);
    end;
    if scatter and (base < y1 - 1) then lay.Add(dkLine, x0, y1, x1, y1, ccAxis);
  end;

var
  i, k: Integer;
begin
  lay := TLayouter.Create;
  try
    lay.Measure := measure;
    lay.Add(dkRect, 0, 0, w, h, ccBack);
    lay.Add(dkFrame, 0, 0, w, h, ccGrid);
    x0 := Gap; y0 := Gap; x1 := w - Gap; y1 := h - Gap;
    if d.Title <> '' then
    begin
      lay.Text(w / 2, y0 + TitleSize / 2, lay.Fit(d.Title, TitleSize, w - 2 * Gap), TitleSize, 0, ccText, True);
      y0 := y0 + TitleSize + Gap;
    end;
    names := nil;
    colors := nil;
    if d.Kind in [ckPie, ckDoughnut] then
    begin
      { the slices are what the legend names }
      if Length(data.Series) > 0 then
        for i := 0 to High(data.Series[0].V) do
          if (d.Kind = ckDoughnut) or (data.Series[0].Has[i] and (data.Series[0].V[i] > 0)) then
          begin
            k := Length(names);
            SetLength(names, k + 1);
            SetLength(colors, k + 1);
            names[k] := data.Cats[i];
            colors[k] := ChartColor(i);
          end;
    end
    else if d.Kind = ckStock then
    begin
      k := Ord(d.Volume and (Length(data.Series) >= 4));
      if Length(data.Series) - k >= 4 then
      begin
        SetLength(names, 2); SetLength(colors, 2);
        names[0] := 'Rising'; colors[0] := Rising;
        names[1] := 'Falling'; colors[1] := Falling;
      end;
      if k = 1 then
      begin
        SetLength(names, Length(names) + 1); SetLength(colors, Length(names));
        names[High(names)] := data.Series[0].Name; colors[High(colors)] := VolumeColor;
      end;
    end
    else
    begin
      SetLength(names, Length(data.Series));
      SetLength(colors, Length(data.Series));
      for i := 0 to High(data.Series) do
      begin
        names[i] := data.Series[i].Name;
        colors[i] := data.Series[i].Color;
      end;
    end;
    Legend;
    if (x1 - x0 > 20) and (y1 - y0 > 20) then
      case d.Kind of
        ckPie, ckDoughnut: Pie;
        ckRadar: if data.Points > 2 then Radar else lay.Text((x0 + x1) / 2, (y0 + y1) / 2, 'Needs three points or more', LabelSize, 0);
      else
        Axes;
      end;
    SetLength(lay.L, lay.N);
    Result := lay.L;
  finally
    lay.Free;
  end;
end;

end.
