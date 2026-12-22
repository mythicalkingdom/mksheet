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

{ Conditional formats (no GUI): which rule, if any, makes a cell look different.  The rules live in the sheet's layout. }
unit uCondFmt;
{$mode objfpc}{$H+}

interface

uses uSheet, uStyles, uCalc;

const
  CondOpNames: array[0..13] of string = (
    'equals', 'does not equal', 'contains', 'begins with', 'is greater than', 'is less than',
    'is greater than or equal to', 'is less than or equal to', 'is empty', 'is not empty',
    'is between', 'is not between', 'ends with', 'formula is true');
  coFormula = 13;
  coScale = 14;
  coBar = 15;
  coIcons = 16;
  { the names LibreOffice gives the icon sets }
  CondIconSets: array[0..3] of string = ('3Arrows', '3TrafficLights1', '3Symbols', '3Flags');

type
  { what colour scales, data bars and icon sets add to one cell }
  TCondVisual = record
    ScaleColor: Integer;          { $RRGGBB, -1 none }
    Bar: Double;                  { 0..1 of the cell's width, -1 none }
    BarColor: Integer;
    IconSet, Icon: Integer;       { Icon 0 low, 1 middle, 2 high; -1 none }
  end;

  { keeps the lowest and highest of each range between calls; Clear after anything changes }
  TCondCache = class
  private
    FKeys: array of string;
    FLo, FHi: array of Double;
    FHas: array of Boolean;
  public
    procedure Clear;
    function Limits(sh: TSheet; const rule: TCondRule; out lo, hi: Double): Boolean;
  end;

function NewCondRule(const g: TRange; op: Integer; const v1, v2: string): TCondRule;

{ does the cell meet the rule's condition (whatever the range) }
function CondMeets(sh: TSheet; r, c: Integer; const rule: TCondRule; calc: TCalc = nil): Boolean;

function CondVisualAt(sh: TSheet; r, c: Integer; cache: TCondCache): TCondVisual;

{ the formula of a rule as it reads for the cell (r, c) of its range }
function CondFormulaAt(const rule: TCondRule; r, c: Integer): string;

{ the first rule (in the order they were made) whose range holds the cell and whose condition is met; its number, or -1 }
function CondRuleAt(sh: TSheet; r, c: Integer; calc: TCalc = nil): Integer;

{ takes the rule's looks over the style (colours that are -1 leave it as it is) }
procedure ApplyCondLook(const rule: TCondRule; var st: TCellStyle);

implementation

uses SysUtils, uFilter, uFormula, uEditOps, uCellFmt;

function NewCondRule(const g: TRange; op: Integer; const v1, v2: string): TCondRule;
begin
  Result := Default(TCondRule);
  Result.R1 := g.R1; Result.C1 := g.C1; Result.R2 := g.R2; Result.C2 := g.C2;
  Result.Op := op;
  Result.V1 := v1;
  Result.V2 := v2;
  Result.FontColor := -1;
  Result.BackColor := -1;
  Result.Low := $F8696B;
  Result.Mid := $FFEB84;
  Result.High := $63BE7B;
end;

function CondFormulaAt(const rule: TCondRule; r, c: Integer): string;
var
  f: string;
begin
  f := Trim(rule.V1);
  if f = '' then exit('');
  if f[1] <> '=' then f := '=' + f;
  Result := OffsetFormula(f, r - rule.R1, c - rule.C1);
end;

function FormulaTrue(sh: TSheet; r, c: Integer; const rule: TCondRule; calc: TCalc): Boolean;
var
  f: TFormula;
  pos: Integer;
  v: TValue;
  s: string;
begin
  Result := False;
  s := CondFormulaAt(rule, r, c);
  if (calc = nil) or (s = '') or not CompileFormula(s, f, pos) then exit;
  try
    v := calc.EvalFormulaOn(sh, f);
    Result := (v.Kind = vkNum) and (v.Num <> 0);
  finally
    f.Free;
  end;
end;

procedure TCondCache.Clear;
begin
  SetLength(FKeys, 0);
  SetLength(FLo, 0);
  SetLength(FHi, 0);
  SetLength(FHas, 0);
end;

type
  TScan = record
    R1, C1, R2, C2: Integer;
    Lo, Hi: Double;
    Has: Boolean;
  end;
  PScan = ^TScan;

procedure ScanCell(cell: TCell; data: Pointer);
var
  s: PScan;
  d: Double;
begin
  s := PScan(data);
  if (cell.Row < s^.R1) or (cell.Row > s^.R2) or (cell.Col < s^.C1) or (cell.Col > s^.C2) then exit;
  if not CellNumber(cell, d) then exit;
  if not s^.Has or (d < s^.Lo) then s^.Lo := d;
  if not s^.Has or (d > s^.Hi) then s^.Hi := d;
  s^.Has := True;
end;

function TCondCache.Limits(sh: TSheet; const rule: TCondRule; out lo, hi: Double): Boolean;
var
  key: string;
  i: Integer;
  s: TScan;
begin
  key := Format('%d:%d,%d,%d,%d', [sh.SheetId, rule.R1, rule.C1, rule.R2, rule.C2]);
  for i := 0 to High(FKeys) do
    if FKeys[i] = key then
    begin
      lo := FLo[i];
      hi := FHi[i];
      exit(FHas[i]);
    end;
  s := Default(TScan);
  s.R1 := rule.R1; s.C1 := rule.C1; s.R2 := rule.R2; s.C2 := rule.C2;
  sh.EachCell(@ScanCell, @s);
  i := Length(FKeys);
  SetLength(FKeys, i + 1);
  SetLength(FLo, i + 1);
  SetLength(FHi, i + 1);
  SetLength(FHas, i + 1);
  FKeys[i] := key;
  FLo[i] := s.Lo;
  FHi[i] := s.Hi;
  FHas[i] := s.Has;
  lo := s.Lo;
  hi := s.Hi;
  Result := s.Has;
end;

function Blend(a, b: Integer; t: Double): Integer;

  function Part(shift: Integer): Integer;
  begin
    Result := Round(((a shr shift) and 255) * (1 - t) + ((b shr shift) and 255) * t);
  end;

begin
  Result := (Part(16) shl 16) or (Part(8) shl 8) or Part(0);
end;

function CondVisualAt(sh: TSheet; r, c: Integer; cache: TCondCache): TCondVisual;
var
  i: Integer;
  q: TCondRule;
  cell: TCell;
  d, lo, hi, t: Double;
begin
  Result.ScaleColor := -1;
  Result.Bar := -1;
  Result.BarColor := -1;
  Result.IconSet := 0;
  Result.Icon := -1;
  if sh.Layout.CondCount = 0 then exit;
  cell := sh.Find(r, c);
  if (cell = nil) or not CellNumber(cell, d) then exit;
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    if (q.Op < coScale) or (r < q.R1) or (r > q.R2) or (c < q.C1) or (c > q.C2) or not cache.Limits(sh, q, lo, hi) then Continue;
    if hi > lo then t := (d - lo) / (hi - lo) else t := 0.5;
    if t < 0 then t := 0;
    if t > 1 then t := 1;
    case q.Op of
      coScale:
        if Result.ScaleColor < 0 then
          if q.Mid < 0 then Result.ScaleColor := Blend(q.Low, q.High, t)
          else if t < 0.5 then Result.ScaleColor := Blend(q.Low, q.Mid, t * 2)
          else Result.ScaleColor := Blend(q.Mid, q.High, t * 2 - 1);
      coBar:
        if Result.Bar < 0 then
        begin
          { from zero when nothing is negative, so that the lengths compare }
          if (lo >= 0) and (hi > 0) then Result.Bar := d / hi else Result.Bar := t;
          if Result.Bar < 0 then Result.Bar := 0;
          if Result.Bar > 1 then Result.Bar := 1;
          Result.BarColor := q.Low;
        end;
      coIcons:
        if Result.Icon < 0 then
        begin
          Result.IconSet := q.IconSet;
          if t >= 0.67 then Result.Icon := 2 else if t >= 0.33 then Result.Icon := 1 else Result.Icon := 0;
        end;
    end;
  end;
end;

function CondMeets(sh: TSheet; r, c: Integer; const rule: TCondRule; calc: TCalc): Boolean;
begin
  case rule.Op of
    0..9: Result := CellMeets(sh, r, c, TFilterOp(rule.Op), rule.V1);
    10: Result := CellMeets(sh, r, c, foGreaterEq, rule.V1) and CellMeets(sh, r, c, foLessEq, rule.V2);
    11: Result := not (CellMeets(sh, r, c, foGreaterEq, rule.V1) and CellMeets(sh, r, c, foLessEq, rule.V2)) and CellMeets(sh, r, c, foNotEmpty, '');
    12: Result := CellMeets(sh, r, c, foEndsWith, rule.V1);
    coFormula: Result := FormulaTrue(sh, r, c, rule, calc);
  else
    Result := False;
  end;
end;

function CondRuleAt(sh: TSheet; r, c: Integer; calc: TCalc): Integer;
var
  i: Integer;
  lay: TSheetLayout;
  q: TCondRule;
begin
  lay := sh.Layout;
  for i := 0 to lay.CondCount - 1 do
  begin
    q := lay.Cond(i);
    if (r >= q.R1) and (r <= q.R2) and (c >= q.C1) and (c <= q.C2) and CondMeets(sh, r, c, q, calc) then Exit(i);
  end;
  Result := -1;
end;

procedure ApplyCondLook(const rule: TCondRule; var st: TCellStyle);
begin
  if rule.FontColor >= 0 then st.FontColor := rule.FontColor;
  if rule.BackColor >= 0 then st.BackColor := rule.BackColor;
  if rule.Bold then st.Bold := True;
  if rule.Italic then st.Italic := True;
  if rule.Underline then st.Underline := True;
  if rule.Strike then st.Strike := True;
end;

end.
