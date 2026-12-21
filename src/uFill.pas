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

{ Fill down, fill right and fill series (no GUI).  Down and right copy the first row (or column) of the selection over the rest, or,
  for one cell, the cell above (or at the left); formulas shift like copying and the looks come along.  A series goes on with
  what the first cells begin: numbers by the step between them (1 for one number), names of months and days, text that ends in a
  number (Item 1, Item 2, ...); anything else is copied again and again, formulas with their references shifted. }
unit uFill;
{$mode objfpc}{$H+}

interface

uses uSheet;

{ each returns '' or a short message why it did nothing }
function FillDown(sh: TSheet; const sel: TRange): string;
function FillRight(sh: TSheet; const sel: TRange): string;
{ byRows: the series runs along the rows of each... see below: False fills downwards in every column of the selection, True fills
  to the right in every row }
function FillSeries(sh: TSheet; const sel: TRange; toRight: Boolean): string;
{ the same where the first seeds cells of each line are the seeds, even if some are empty (dragging the fill handle of a selection) }
function FillSeriesFrom(sh: TSheet; const sel: TRange; toRight: Boolean; seeds: Integer): string;

implementation

uses SysUtils, uFormula, uEditOps, uStyles;

function FillDown(sh: TSheet; const sel: TRange): string;
var
  src, dst: TRange;
begin
  if sel.R2 > sel.R1 then
  begin
    src := NormRange(sel.R1, sel.C1, sel.R1, sel.C2);
    dst := NormRange(sel.R1 + 1, sel.C1, sel.R2, sel.C2);
  end
  else
  begin
    if sel.R1 <= 1 then Exit('There is nothing above to copy');
    src := NormRange(sel.R1 - 1, sel.C1, sel.R1 - 1, sel.C2);
    dst := sel;
  end;
  Result := CopyRange(sh, src, dst);
end;

function FillRight(sh: TSheet; const sel: TRange): string;
var
  src, dst: TRange;
begin
  if sel.C2 > sel.C1 then
  begin
    src := NormRange(sel.R1, sel.C1, sel.R2, sel.C1);
    dst := NormRange(sel.R1, sel.C1 + 1, sel.R2, sel.C2);
  end
  else
  begin
    if sel.C1 <= 1 then Exit('There is nothing at the left to copy');
    src := NormRange(sel.R1, sel.C1 - 1, sel.R2, sel.C1 - 1);
    dst := sel;
  end;
  Result := CopyRange(sh, src, dst);
end;

const
  MonthShort: array[0..11] of string = ('jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec');
  MonthLong: array[0..11] of string = ('january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december');
  DayShort: array[0..6] of string = ('mon', 'tue', 'wed', 'thu', 'fri', 'sat', 'sun');
  DayLong: array[0..6] of string = ('monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday');

function NameIndex(const s: string; const names: array of string): Integer;
var
  i: Integer;
  l: string;
begin
  l := LowerCase(s);
  for i := 0 to High(names) do
    if names[i] = l then Exit(i);
  Result := -1;
end;

{ the name in the same case as the model: Jan, JAN, jan }
function SameCase(const model, name: string): string;
begin
  Result := name;
  if model = '' then Exit;
  if model = UpperCase(model) then Result := UpperCase(name)
  else if model = LowerCase(model) then Result := LowerCase(name)
  else Result := UpperCase(Copy(name, 1, 1)) + Copy(name, 2, MaxInt);
end;

{ text with a number at its end: Item 7 -> 'Item ', 7, width 1 }
function SplitNumber(const s: string; out prefix: string; out n: Int64; out width: Integer): Boolean;
var
  i: Integer;
begin
  i := Length(s);
  while (i >= 1) and (s[i] in ['0'..'9']) do Dec(i);
  if (i = Length(s)) or (Length(s) - i > 15) then Exit(False);
  prefix := Copy(s, 1, i);
  width := Length(s) - i;
  n := StrToInt64(Copy(s, i + 1, MaxInt));
  Result := True;
end;

function PadNumber(n: Int64; width: Integer): string;
begin
  Result := IntToStr(n);
  while Length(Result) < width do Result := '0' + Result;
end;

type
  TKind = (kCopy, kNumber, kMonthShort, kMonthLong, kDayShort, kDayLong, kTextNumber);

function FillLine(sh: TSheet; r0, c0, dr, dc, n, fixed: Integer): string;
var
  k, i, j, w, w0: Integer;
  r, c, sr, sc: Integer;
  cell: TCell;
  kind: TKind;
  v: array of Double;
  idx: array of Integer;
  nums: array of Int64;
  step, stepI: Double;
  pre, pre0, text, raw: string;
  d: Double;
  nn: Int64;
  ok, allSeeds: Boolean;
  st: Word;

  function Seed(i: Integer): TCell;
  begin
    Result := sh.Find(r0 + i * dr, c0 + i * dc);
  end;

  function TextOf(cl: TCell): string;
  begin
    if (cl.Raw <> '') and (cl.Raw[1] in LabelPrefixes) then Result := Copy(cl.Raw, 2, MaxInt) else Result := cl.Raw;
  end;

begin
  Result := '';
  { the seeds: the run of cells that have something, from the start }
  k := 0;
  if fixed > 0 then k := fixed
  else
    while (k < n) and (Seed(k) <> nil) and (Seed(k).Raw <> '') do Inc(k);
  if (k = 0) or (k >= n) then Exit;
  kind := kCopy;
  allSeeds := True;
  for i := 0 to k - 1 do
    if (Seed(i) = nil) or (Seed(i).Raw = '') then allSeeds := False;
  SetLength(v, k);
  SetLength(idx, k);
  SetLength(nums, k);
  { numbers }
  ok := allSeeds;
  if ok then
  for i := 0 to k - 1 do
  begin
    cell := Seed(i);
    if (cell.Formula <> nil) or not IsNumberLiteral(cell.Raw, d) then begin ok := False; Break; end;
    v[i] := d;
  end;
  if ok then
  begin
    kind := kNumber;
    if k = 1 then step := 1 else step := (v[k - 1] - v[0]) / (k - 1);
  end
  else
  begin
    ok := allSeeds;
    if ok then
    for i := 0 to k - 1 do
    begin
      cell := Seed(i);
      if cell.Formula <> nil then begin ok := False; Break; end;
    end;
    if ok then
    begin
      { names of months and days }
      for kind in [kMonthShort, kMonthLong, kDayShort, kDayLong] do
      begin
        ok := True;
        for i := 0 to k - 1 do
        begin
          case kind of
            kMonthShort: idx[i] := NameIndex(TextOf(Seed(i)), MonthShort);
            kMonthLong: idx[i] := NameIndex(TextOf(Seed(i)), MonthLong);
            kDayShort: idx[i] := NameIndex(TextOf(Seed(i)), DayShort);
            kDayLong: idx[i] := NameIndex(TextOf(Seed(i)), DayLong);
          end;
          if idx[i] < 0 then begin ok := False; Break; end;
        end;
        if ok then Break;
      end;
      if not ok then
      begin
        { text that ends with a number }
        kind := kTextNumber;
        ok := True;
        for i := 0 to k - 1 do
        begin
          if not SplitNumber(TextOf(Seed(i)), pre, nn, w) then begin ok := False; Break; end;
          if (i > 0) and (pre <> pre0) then begin ok := False; Break; end;
          if i = 0 then begin pre0 := pre; w0 := w; end;
          nums[i] := nn;
        end;
        if not ok then kind := kCopy;
      end;
    end;
  end;
  if kind in [kMonthShort, kMonthLong, kDayShort, kDayLong] then
  begin
    if k = 1 then stepI := 1 else stepI := idx[k - 1] - idx[0];
    if k > 1 then stepI := stepI / (k - 1);
  end
  else if kind = kTextNumber then
  begin
    if k = 1 then stepI := 1 else stepI := (nums[k - 1] - nums[0]) / (k - 1);
  end
  else stepI := 0;
  for j := k to n - 1 do
  begin
    r := r0 + j * dr;
    c := c0 + j * dc;
    sr := r0 + (j mod k) * dr;
    sc := c0 + (j mod k) * dc;
    case kind of
      kNumber:
        sh.Put(r, c, NumToRaw(v[k - 1] + step * (j - k + 1)));
      kMonthShort, kMonthLong, kDayShort, kDayLong:
        begin
          text := TextOf(Seed(k - 1));
          i := idx[k - 1] + Round(stepI * (j - k + 1));
          case kind of
            kMonthShort: begin i := ((i mod 12) + 12) mod 12; raw := SameCase(text, MonthShort[i]); end;
            kMonthLong: begin i := ((i mod 12) + 12) mod 12; raw := SameCase(text, MonthLong[i]); end;
            kDayShort: begin i := ((i mod 7) + 7) mod 7; raw := SameCase(text, DayShort[i]); end;
          else
            begin i := ((i mod 7) + 7) mod 7; raw := SameCase(text, DayLong[i]); end;
          end;
          sh.Put(r, c, '''' + raw);
        end;
      kTextNumber:
        begin
          SplitNumber(TextOf(Seed(k - 1)), pre, nn, w);
          nn := nn + Round(stepI * (j - k + 1));
          if nn < 0 then nn := 0;
          sh.Put(r, c, '''' + pre + PadNumber(nn, w));
        end;
    else
      begin
        { copied again and again, a formula with its references shifted }
        Result := CopyRange(sh, NormRange(sr, sc, sr, sc), NormRange(r, c, r, c));
        if Result <> '' then Exit;
      end;
    end;
    if kind <> kCopy then
    begin
      st := sh.Layout.StyleIndex(sr, sc);
      sh.Layout.SetStyleIndex(r, c, st);
    end;
  end;
end;

function FillSeriesFrom(sh: TSheet; const sel: TRange; toRight: Boolean; seeds: Integer): string;
var
  r, c: Integer;
begin
  Result := '';
  if toRight then
  begin
    if sel.C2 <= sel.C1 then Exit('Select the cells to fill');
    for r := sel.R1 to sel.R2 do
    begin
      Result := FillLine(sh, r, sel.C1, 0, 1, sel.C2 - sel.C1 + 1, seeds);
      if Result <> '' then Exit;
    end;
  end
  else
  begin
    if sel.R2 <= sel.R1 then Exit('Select the cells to fill');
    for c := sel.C1 to sel.C2 do
    begin
      Result := FillLine(sh, sel.R1, c, 1, 0, sel.R2 - sel.R1 + 1, seeds);
      if Result <> '' then Exit;
    end;
  end;
end;

function FillSeries(sh: TSheet; const sel: TRange; toRight: Boolean): string;
begin
  Result := FillSeriesFrom(sh, sel, toRight, 0);
end;

end.
