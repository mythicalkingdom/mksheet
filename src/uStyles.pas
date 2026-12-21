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

{ How cells look: fonts, colours, alignment, borders and the number format code; column
  widths and row heights, merged cells, frozen panes.  The classic program keeps using the
  Release 2 formats of uCellFmt; a GUI program uses these. }
unit uStyles;
{$mode objfpc}{$H+}

interface

uses SysUtils, Classes, Generics.Collections;

type
  TBorderKind = (bkNone, bkHair, bkThin, bkMedium, bkThick, bkDashed, bkDotted, bkDouble);
  TBorder = record
    Kind: TBorderKind;
    Color: Integer;                 { $RRGGBB, -1: automatic (black) }
  end;
  THAlign = (haGeneral, haLeft, haCenter, haRight, haJustify);
  TVAlign = (vaBottom, vaMiddle, vaTop);

  TCellStyle = record
    FontName: string;               { '' = the default font }
    FontSize: Double;               { points, 0 = the default size }
    Bold, Italic, Underline, Strike: Boolean;
    FontColor: Integer;             { $RRGGBB, -1 = automatic }
    BackColor: Integer;             { $RRGGBB, -1 = none }
    HAlign: THAlign;
    VAlign: TVAlign;
    Wrap: Boolean;
    Indent: Integer;
    Borders: array[0..3] of TBorder;     { left, right, top, bottom }
    NumFmt: string;                 { a format code, '' = General }
  end;

  TStyleTable = class
  private
    FList: array of TCellStyle;
  public
    constructor Create;
    function Count: Integer;
    procedure Clear;
    function Get(i: Integer): TCellStyle;
    { the number of a style (added when it is new); 0 is the default style }
    function Intern(const s: TCellStyle): Word;
  end;

  TMerge = record
    R1, C1, R2, C2: Integer;
  end;

  TInt64Array = array of Int64;
  TIntArray = array of Integer;
  TStyleMap = specialize TDictionary<Int64, Word>;
  TSizeMap = specialize TDictionary<Integer, Double>;

  { the look of one sheet }
  TSheetLayout = class
  private
    FCells: TStyleMap;
    FCols: TSizeMap;
    FRows: TSizeMap;
    FMerges: array of TMerge;
    FOwnTable: Boolean;
  public
    Styles: TStyleTable;
    FreezeRows, FreezeCols: Integer;
    DefaultColWidth: Double;        { points }
    DefaultRowHeight: Double;
    constructor Create(table: TStyleTable);
    destructor Destroy; override;
    procedure Clear;
    function StyleIndex(r, c: Integer): Word;
    procedure SetStyleIndex(r, c: Integer; idx: Word);
    function StyleOf(r, c: Integer): TCellStyle;
    procedure SetStyle(r, c: Integer; const s: TCellStyle);
    { the keys (row shl 16 or column) of the cells that have a style other than the default }
    function StyledKeys: TInt64Array;
    function ColWidth(c: Integer): Double;               { points; the default when not set }
    function ColWidthIsSet(c: Integer): Boolean;
    procedure SetColWidth(c: Integer; w: Double);        { 0 resets }
    function RowHeight(r: Integer): Double;
    function RowHeightIsSet(r: Integer): Boolean;
    procedure SetRowHeight(r: Integer; h: Double);
    function ColsSet: TIntArray;
    function RowsSet: TIntArray;
    function MergeCount: Integer;
    function Merge(i: Integer): TMerge;
    function AddMerge(r1, c1, r2, c2: Integer): Boolean;   { False when it overlaps another or is a single cell }
    procedure RemoveMergeAt(r, c: Integer);
    { the merged area a cell belongs to }
    function MergeAt(r, c: Integer; out m: TMerge): Boolean;
  end;

function DefaultCellStyle: TCellStyle;
function SameStyle(const a, b: TCellStyle): Boolean;
function ColorToText(c: Integer): string;           { #rrggbb or '' }
function TextToColor(const s: string): Integer;     { -1 when it is no colour }

implementation

function DefaultCellStyle: TCellStyle;
var
  i: Integer;
begin
  Result := Default(TCellStyle);
  Result.FontColor := -1;
  Result.BackColor := -1;
  for i := 0 to 3 do Result.Borders[i].Color := -1;
end;

function SameStyle(const a, b: TCellStyle): Boolean;
var
  i: Integer;
begin
  Result := (a.FontName = b.FontName) and (a.FontSize = b.FontSize) and (a.Bold = b.Bold) and (a.Italic = b.Italic) and
    (a.Underline = b.Underline) and (a.Strike = b.Strike) and (a.FontColor = b.FontColor) and (a.BackColor = b.BackColor) and
    (a.HAlign = b.HAlign) and (a.VAlign = b.VAlign) and (a.Wrap = b.Wrap) and (a.Indent = b.Indent) and (a.NumFmt = b.NumFmt);
  if not Result then exit;
  for i := 0 to 3 do
    if (a.Borders[i].Kind <> b.Borders[i].Kind) or ((a.Borders[i].Kind <> bkNone) and (a.Borders[i].Color <> b.Borders[i].Color)) then
      exit(False);
end;

function ColorToText(c: Integer): string;
begin
  if c < 0 then exit('');
  Result := '#' + LowerCase(IntToHex(c and $FFFFFF, 6));
end;

function TextToColor(const s: string): Integer;
var
  v: Integer;
begin
  Result := -1;
  if (Length(s) = 7) and (s[1] = '#') then
  begin
    v := StrToIntDef('$' + Copy(s, 2, 6), -1);
    if v >= 0 then Result := v;
  end;
end;

{ ------------------------------------------------------------------ the table }

constructor TStyleTable.Create;
begin
  inherited Create;
  SetLength(FList, 1);
  FList[0] := DefaultCellStyle;
end;

function TStyleTable.Count: Integer;
begin
  Result := Length(FList);
end;

procedure TStyleTable.Clear;
begin
  SetLength(FList, 1);
end;

function TStyleTable.Get(i: Integer): TCellStyle;
begin
  if (i < 0) or (i >= Length(FList)) then exit(FList[0]);
  Result := FList[i];
end;

function TStyleTable.Intern(const s: TCellStyle): Word;
var
  i: Integer;
begin
  for i := 0 to High(FList) do
    if SameStyle(FList[i], s) then exit(i);
  if Length(FList) >= 65535 then exit(0);
  SetLength(FList, Length(FList) + 1);
  FList[High(FList)] := s;
  Result := High(FList);
end;

{ ------------------------------------------------------------------ the layout }

constructor TSheetLayout.Create(table: TStyleTable);
begin
  inherited Create;
  FCells := TStyleMap.Create;
  FCols := TSizeMap.Create;
  FRows := TSizeMap.Create;
  if table = nil then
  begin
    Styles := TStyleTable.Create;
    FOwnTable := True;
  end
  else
    Styles := table;
  DefaultColWidth := 48;           { points: 2.26 cm, as in Calc }
  DefaultRowHeight := 12.8;        { 0.45 cm }
end;

destructor TSheetLayout.Destroy;
begin
  FCells.Free;
  FCols.Free;
  FRows.Free;
  if FOwnTable then Styles.Free;
  inherited Destroy;
end;

procedure TSheetLayout.Clear;
begin
  FCells.Clear;
  FCols.Clear;
  FRows.Clear;
  SetLength(FMerges, 0);
  FreezeRows := 0;
  FreezeCols := 0;
end;

function TSheetLayout.StyleIndex(r, c: Integer): Word;
begin
  if not FCells.TryGetValue((Int64(r) shl 16) or c, Result) then Result := 0;
end;

procedure TSheetLayout.SetStyleIndex(r, c: Integer; idx: Word);
begin
  if idx = 0 then FCells.Remove((Int64(r) shl 16) or c)
  else FCells.AddOrSetValue((Int64(r) shl 16) or c, idx);
end;

function TSheetLayout.StyleOf(r, c: Integer): TCellStyle;
begin
  Result := Styles.Get(StyleIndex(r, c));
end;

procedure TSheetLayout.SetStyle(r, c: Integer; const s: TCellStyle);
begin
  SetStyleIndex(r, c, Styles.Intern(s));
end;

function TSheetLayout.StyledKeys: TInt64Array;
var
  k: Int64;
  n: Integer;
begin
  SetLength(Result, FCells.Count);
  n := 0;
  for k in FCells.Keys do
  begin
    Result[n] := k;
    Inc(n);
  end;
end;

function TSheetLayout.ColWidth(c: Integer): Double;
begin
  if not FCols.TryGetValue(c, Result) then Result := DefaultColWidth;
end;

function TSheetLayout.ColWidthIsSet(c: Integer): Boolean;
begin
  Result := FCols.ContainsKey(c);
end;

procedure TSheetLayout.SetColWidth(c: Integer; w: Double);
begin
  if w <= 0 then FCols.Remove(c) else FCols.AddOrSetValue(c, w);
end;

function TSheetLayout.RowHeight(r: Integer): Double;
begin
  if not FRows.TryGetValue(r, Result) then Result := DefaultRowHeight;
end;

function TSheetLayout.RowHeightIsSet(r: Integer): Boolean;
begin
  Result := FRows.ContainsKey(r);
end;

procedure TSheetLayout.SetRowHeight(r: Integer; h: Double);
begin
  if h <= 0 then FRows.Remove(r) else FRows.AddOrSetValue(r, h);
end;

function Sorted(const a: TIntArray): TIntArray;
var
  i, j, x: Integer;
begin
  Result := a;
  for i := 1 to High(Result) do
  begin
    x := Result[i];
    j := i - 1;
    while (j >= 0) and (Result[j] > x) do begin Result[j + 1] := Result[j]; Dec(j); end;
    Result[j + 1] := x;
  end;
end;

function TSheetLayout.ColsSet: TIntArray;
var
  k, n: Integer;
begin
  SetLength(Result, FCols.Count);
  n := 0;
  for k in FCols.Keys do begin Result[n] := k; Inc(n); end;
  Result := Sorted(Result);
end;

function TSheetLayout.RowsSet: TIntArray;
var
  k, n: Integer;
begin
  SetLength(Result, FRows.Count);
  n := 0;
  for k in FRows.Keys do begin Result[n] := k; Inc(n); end;
  Result := Sorted(Result);
end;

function TSheetLayout.MergeCount: Integer;
begin
  Result := Length(FMerges);
end;

function TSheetLayout.Merge(i: Integer): TMerge;
begin
  Result := FMerges[i];
end;

function TSheetLayout.AddMerge(r1, c1, r2, c2: Integer): Boolean;
var
  i, t: Integer;
begin
  if r1 > r2 then begin t := r1; r1 := r2; r2 := t; end;
  if c1 > c2 then begin t := c1; c1 := c2; c2 := t; end;
  if (r1 = r2) and (c1 = c2) then exit(False);
  for i := 0 to High(FMerges) do
    if not ((r2 < FMerges[i].R1) or (r1 > FMerges[i].R2) or (c2 < FMerges[i].C1) or (c1 > FMerges[i].C2)) then exit(False);
  SetLength(FMerges, Length(FMerges) + 1);
  FMerges[High(FMerges)].R1 := r1;
  FMerges[High(FMerges)].C1 := c1;
  FMerges[High(FMerges)].R2 := r2;
  FMerges[High(FMerges)].C2 := c2;
  Result := True;
end;

procedure TSheetLayout.RemoveMergeAt(r, c: Integer);
var
  i: Integer;
begin
  for i := 0 to High(FMerges) do
    if (r >= FMerges[i].R1) and (r <= FMerges[i].R2) and (c >= FMerges[i].C1) and (c <= FMerges[i].C2) then
    begin
      FMerges[i] := FMerges[High(FMerges)];
      SetLength(FMerges, High(FMerges));
      exit;
    end;
end;

function TSheetLayout.MergeAt(r, c: Integer; out m: TMerge): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(FMerges) do
    if (r >= FMerges[i].R1) and (r <= FMerges[i].R2) and (c >= FMerges[i].C1) and (c <= FMerges[i].C2) then
    begin
      m := FMerges[i];
      exit(True);
    end;
  Result := False;
end;

end.
