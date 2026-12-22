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
  ChartKindNames: array[TChartKind] of string = ('Column', 'Bar', 'Line', 'Area', 'Pie', 'Scatter (XY)');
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
      V, X: array of Double;
      Has: array of Boolean;       { False: the cell holds no number }
      Color: Integer;
    end;
    ValueFormat, XFormat: string;  { number format codes of the first values ('' General) }
    Points: Integer;               { the longest series }
  end;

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
  categories) rather than numbers.  A scatter chart takes the first series line as the x values when there are two or more }
procedure ChartFromBlock(sh: TSheet; const block: TRange; inRows, firstRow, firstCol: Boolean; var d: TChartDef);
{ the block and the choices that make d's series again; False when its series are not one regular block of one sheet }
function ChartToBlock(const d: TChartDef; out sheetId: Integer; out block: TRange; out inRows, firstRow, firstCol: Boolean): Boolean;
{ a chart with the usual size and look }
function NewChart(kind: TChartKind): TChartDef;

{ host is the sheet the chart is on; book may be nil (then only its own cells can be read) }
function ReadChartData(book: TWorkbook; host: TSheet; const d: TChartDef): TChartData;
function ChartColor(i: Integer): Integer;
function LayoutChart(const data: TChartData; const d: TChartDef; w, h: Double; measure: TChartMeasure): TDrawList;

implementation

uses uFormula, uCsv, uNumFmt;

const
  Palette: array[0..9] of Integer = ($3B6FB6, $E0702C, $5A9E46, $C4433F, $8462A8, $D6A21E, $2E9DA6, $B8568E, $7F7F7F, $8C6D46);

function ChartColor(i: Integer): Integer;
begin
  Result := Palette[i mod Length(Palette)];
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
  id, r0, c0, i, n, first: Integer;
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
  if d.Kind = ckScatter then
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
  n := Min(n, MaxChartSeries);
  SetLength(d.Series, n);
  for i := 0 to n - 1 do
  begin
    d.Series[i] := Default(TChartSeries);
    d.Series[i].Color := -1;
    d.Series[i].Values := Line(first + i);
    d.Series[i].XValues := xs;
    d.Series[i].NameRef := NoChartRef;
    if inRows and (c0 > block.C1) then d.Series[i].NameRef := ChartRef(id, first + i, block.C1, first + i, block.C1)
    else if (not inRows) and (r0 > block.R1) then d.Series[i].NameRef := ChartRef(id, block.R1, first + i, block.R1, first + i);
  end;
end;

function ChartToBlock(const d: TChartDef; out sheetId: Integer; out block: TRange; out inRows, firstRow, firstCol: Boolean): Boolean;
var
  i: Integer;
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
  if d.Kind = ckScatter then lead := d.Series[0].XValues else lead := d.Categories;
  for i := 0 to High(d.Series) do
  begin
    Take(d.Series[i].Values);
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
      if not Same(d.Series[i].Values, ChartRef(sheetId, v.R1 + i, v.C1, v.R1 + i, v.C2)) then exit(False);
    if (names.R1 > 0) and (names.C1 <> block.C1) then exit(False);
    if (names.R1 > 0) and (block.C1 = v.C1) then exit(False);
  end
  else
  begin
    for i := 0 to High(d.Series) do
      if not Same(d.Series[i].Values, ChartRef(sheetId, v.R1, v.C1 + i, v.R2, v.C1 + i)) then exit(False);
    if (names.R1 > 0) and (names.R1 <> block.R1) then exit(False);
    if (names.R1 > 0) and (block.R1 = v.R1) then exit(False);
  end;
  if (lead.R1 > 0) and (lead.SheetId <> sheetId) then exit(False);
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

var
  s, i, n, r, c: Integer;
  sh, xsh, nsh: TSheet;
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
      Color := d.Series[s].Color;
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
      anyX := False;
      for i := 0 to n - 1 do
      begin
        At(d.Series[s].Values, i, r, c);
        Has[i] := CellNum(sh, r, c, num);
        V[i] := num;
        if Has[i] and (Result.ValueFormat = '') then Result.ValueFormat := sh.Layout.StyleOf(r, c).NumFmt;
        X[i] := i + 1;
        if (d.Kind = ckScatter) and (xsh <> nil) then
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
      if (d.Kind = ckScatter) and (xsh <> nil) and not anyX then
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

const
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
    i, k, steps: Integer;
    total, a0, a1, a, cx, cy, rad, v: Double;
    pts: array of TDrawPoint;
  begin
    total := 0;
    if Length(data.Series) > 0 then
      for i := 0 to High(data.Series[0].V) do
        if data.Series[0].Has[i] and (data.Series[0].V[i] > 0) then total := total + data.Series[0].V[i];
    cx := (x0 + x1) / 2;
    cy := (y0 + y1) / 2;
    rad := Min(x1 - x0, y1 - y0) / 2 - 2;
    if (total <= 0) or (rad < 4) then
    begin
      lay.Text(cx, cy, 'No data', LabelSize, 0);
      exit;
    end;
    a0 := -Pi / 2;
    for i := 0 to High(data.Series[0].V) do
    begin
      if not data.Series[0].Has[i] or (data.Series[0].V[i] <= 0) then continue;
      v := data.Series[0].V[i];
      a1 := a0 + v / total * 2 * Pi;
      steps := Max(1, Ceil((a1 - a0) / 0.05));
      if v / total > 0.999999 then
      begin
        SetLength(pts, steps);
        for k := 0 to steps - 1 do
        begin
          a := a0 + (a1 - a0) * k / steps;
          pts[k] := P(cx + rad * Cos(a), cy + rad * Sin(a));
        end;
      end
      else
      begin
        SetLength(pts, steps + 2);
        pts[0] := P(cx, cy);
        for k := 0 to steps do
        begin
          a := a0 + (a1 - a0) * k / steps;
          pts[k + 1] := P(cx + rad * Cos(a), cy + rad * Sin(a));
        end;
      end;
      lay.Poly(pts, ChartColor(i));
      { a thin line between the slices }
      if v / total <= 0.999999 then lay.Add(dkLine, cx, cy, cx + rad * Cos(a0), cy + rad * Sin(a0), ccBack);
      a0 := a1;
    end;
    if not d.Labels then exit;
    a0 := -Pi / 2;
    for i := 0 to High(data.Series[0].V) do
    begin
      if not data.Series[0].Has[i] or (data.Series[0].V[i] <= 0) then continue;
      v := data.Series[0].V[i];
      a1 := a0 + v / total * 2 * Pi;
      a := (a0 + a1) / 2;
      if v / total >= 0.035 then
        lay.Text(cx + rad * 0.66 * Cos(a), cy + rad * 0.66 * Sin(a), NumText(v, data.ValueFormat, 0), LabelSize, 0, $FFFFFF, True);
      a0 := a1;
    end;
  end;

  { the charts with a value axis }
  procedure Axes;
  var
    s, i, n, k, ticks, every: Integer;
    lo, hi, xlo, xhi, pos, neg, v, t, px, py, band, bw, base, gx, gy, labW, catW, lastX, lastY: Double;
    vs, xsc: TScale;
    horizontal, stacked, scatter, have, any: Boolean;
    sumPos, sumNeg: array of Double;
    pts: array of TDrawPoint;
    catTitle, valTitle, leftTitle, bottomTitle, txt: string;
    prevTop: array of TDrawPoint;

    function VPos(val: Double): Double;       { along the value axis }
    begin
      if horizontal then Result := x0 + (val - vs.Lo) / (vs.Hi - vs.Lo) * (x1 - x0)
      else Result := y1 - (val - vs.Lo) / (vs.Hi - vs.Lo) * (y1 - y0);
    end;

    function XPos(val: Double): Double;
    begin
      Result := x0 + (val - xsc.Lo) / (xsc.Hi - xsc.Lo) * (x1 - x0);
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

  begin
    horizontal := d.Kind = ckBar;
    scatter := d.Kind = ckScatter;
    stacked := d.Stacked and (d.Kind in [ckColumn, ckBar, ckArea]);
    n := data.Points;
    lo := 0; hi := 0; xlo := 0; xhi := 0;
    any := False;
    SetLength(sumPos, n);
    SetLength(sumNeg, n);
    for s := 0 to High(data.Series) do
      for i := 0 to High(data.Series[s].V) do
      begin
        if not data.Series[s].Has[i] then continue;
        v := data.Series[s].V[i];
        if stacked then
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
    if not scatter then begin lo := Min(lo, 0); hi := Max(hi, 0); end
    else
    begin
      { a scatter need not start at zero, but does when the values are near it }
      if (lo > 0) and (lo < hi * 0.5) then lo := 0;
      if (hi < 0) and (hi > lo * 0.5) then hi := 0;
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
      for k := 0 to ticks do labW := Max(labW, lay.Width(NumText(vs.Lo + k * vs.Step, data.ValueFormat, vs.Step), LabelSize));
      x0 := x0 + Min(labW, (x1 - x0) * 0.33) + 6;
    end;
    if (x1 - x0 < 20) or (y1 - y0 < 20) then exit;

    { grid lines and the labels of the value axis }
    ticks := Round((vs.Hi - vs.Lo) / vs.Step);
    for k := 0 to ticks do
    begin
      t := vs.Lo + k * vs.Step;
      txt := NumText(t, data.ValueFormat, vs.Step);
      if horizontal then
      begin
        gx := VPos(t);
        lay.Add(dkLine, gx, y0, gx, y1, ccGrid);
        lay.Text(gx, y1 + 4 + LabelSize / 2, txt, LabelSize, 0);
      end
      else
      begin
        gy := VPos(t);
        lay.Add(dkLine, x0, gy, x1, gy, ccGrid);
        lay.Text(x0 - 5, gy, txt, LabelSize, 1);
      end;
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
      ckColumn, ckBar:
        begin
          k := Max(1, Length(data.Series));
          if stacked then bw := band * 0.65 else bw := band * 0.75 / k;
          for i := 0 to n - 1 do
          begin
            pos := 0; neg := 0;
            for s := 0 to High(data.Series) do
            begin
              if (i > High(data.Series[s].V)) or not data.Series[s].Has[i] then continue;
              v := data.Series[s].V[i];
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
                lay.Add(dkRect, Min(VPos(t), VPos(t + v)), px, Max(VPos(t), VPos(t + v)), px + Max(1, bw - Ord(bw > 4)), data.Series[s].Color)
              else
                lay.Add(dkRect, px, Min(VPos(t), VPos(t + v)), px + Max(1, bw - Ord(bw > 4)), Max(VPos(t), VPos(t + v)), data.Series[s].Color);
              if d.Labels then
              begin
                txt := NumText(v, data.ValueFormat, 0);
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
                  lay.Text(px + bw / 2, VPos(v) + IfThen(v >= 0, -7, 8), txt, LabelSize, 0);
              end;
            end;
          end;
        end;
      ckArea:
        begin
          SetLength(prevTop, n);
          for i := 0 to n - 1 do prevTop[i] := P(CatPos(i), base);
          for i := 0 to n - 1 do sumPos[i] := 0;
          for s := 0 to High(data.Series) do
          begin
            SetLength(pts, n * 2);
            for i := 0 to n - 1 do
            begin
              v := 0;
              if (i <= High(data.Series[s].V)) and data.Series[s].Has[i] then v := data.Series[s].V[i];
              if stacked then begin sumPos[i] := sumPos[i] + v; v := sumPos[i]; end;
              pts[i] := P(CatPos(i), VPos(v));
              if stacked then pts[n * 2 - 1 - i] := prevTop[i] else pts[n * 2 - 1 - i] := P(CatPos(i), base);
            end;
            if n > 1 then lay.Poly(pts, data.Series[s].Color, IfThen(stacked, 255, 150));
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
      ckLine, ckScatter:
        for s := 0 to High(data.Series) do
        begin
          have := False;
          lastX := 0; lastY := 0;
          for i := 0 to High(data.Series[s].V) do
          begin
            if not data.Series[s].Has[i] then begin have := False; continue; end;
            v := data.Series[s].V[i];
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

    { the axis lines, over the marks }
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
    if d.Kind = ckPie then
    begin
      if Length(data.Series) > 0 then
        for i := 0 to High(data.Series[0].V) do
          if data.Series[0].Has[i] and (data.Series[0].V[i] > 0) then
          begin
            k := Length(names);
            SetLength(names, k + 1);
            SetLength(colors, k + 1);
            names[k] := data.Cats[i];
            colors[k] := ChartColor(i);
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
      if d.Kind = ckPie then Pie else Axes;
    SetLength(lay.L, lay.N);
    Result := lay.L;
  finally
    lay.Free;
  end;
end;

end.
