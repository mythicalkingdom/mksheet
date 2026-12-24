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

uses Classes, uSheet, uStyles, uCalc;

const
  CondOpNames: array[0..24] of string = (
    'equals', 'does not equal', 'contains', 'begins with', 'is greater than', 'is less than',
    'is greater than or equal to', 'is less than or equal to', 'is empty', 'is not empty',
    'is between', 'is not between', 'ends with', 'formula is true',
    'colour scale', 'data bar', 'icons', 'is among the highest', 'is among the lowest', 'is above the average', 'is below the average',
    'is a duplicate', 'is there only once', 'date is', 'a rule of the Excel file (not shown; saved back to .xlsx)');
  coFormula = 13;
  coScale = 14;
  coBar = 15;
  coIcons = 16;
  coTop = 17;
  coBottom = 18;
  coAbove = 19;
  coBelow = 20;
  coDuplicate = 21;
  coUnique = 22;
  coPeriod = 23;          { a date in the period V1, one of CondPeriods }
  coKept = 24;            { one of an Excel file that cannot be shown here: only written back }
  { above and below the average may be so many standard deviations from it (V1), or take the average itself (V2 = '=') }
  CondPeriods: array[0..9] of string = ('today', 'yesterday', 'tomorrow', 'last7Days', 'thisWeek', 'lastWeek', 'nextWeek',
    'thisMonth', 'lastMonth', 'nextMonth');
  CondPeriodNames: array[0..9] of string = ('today', 'yesterday', 'tomorrow', 'in the last 7 days', 'this week', 'last week',
    'next week', 'this month', 'last month', 'next month');
  { the names Excel and LibreOffice give the icon sets; the first character is the number of signs }
  CondIconSets: array[0..16] of string = ('3Arrows', '3TrafficLights1', '3Symbols', '3Flags', '3ArrowsGray', '3TrafficLights2',
    '3Signs', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray',
    '5Rating', '5Quarters');

type
  { what colour scales, data bars and icon sets add to one cell }
  TCondVisual = record
    ScaleColor: Integer;          { $RRGGBB, -1 none }
    Bar: Double;                  { 0..1 of the cell's width, -1 none }
    BarColor: Integer;
    IconSet, Icon: Integer;       { Icon 0 the lowest ... IconCount - 1; -1 none }
  end;

  { what the rules need to know about a range as a whole }
  TCondStats = class
  public
    Key: string;
    Nums: array of Double;        { sorted }
    Mean, Deviation: Double;
    Seen: TStringList;            { the values as keys, sorted; Objects: how often }
    destructor Destroy; override;
  end;

  { keeps them between calls; Clear after anything changes }
  TCondCache = class
  private
    FList: array of TCondStats;
  public
    destructor Destroy; override;
    procedure Clear;
    function Stats(sh: TSheet; const rule: TCondRule): TCondStats;
  end;

function NewCondRule(const g: TRange; op: Integer; const v1, v2: string): TCondRule;

{ does the cell meet the rule's condition (whatever the range) }
{ colour scale, data bar or icons: no condition and no look of its own }
function IsVisualOp(op: Integer): Boolean;
function IconCount(iconSet: Integer): Integer;
{ the percentage of the way from the lowest to the highest number where sign k (1..n-1) of n starts }
function IconPercent(n, k: Integer): Integer;

function CondMeets(sh: TSheet; r, c: Integer; const rule: TCondRule; calc: TCalc = nil; cache: TCondCache = nil): Boolean;

function CondVisualAt(sh: TSheet; r, c: Integer; cache: TCondCache; calc: TCalc = nil): TCondVisual;

{ the formula of a rule as it reads for the cell (r, c) of its range }
function CondFormulaAt(const rule: TCondRule; r, c: Integer): string;

{ the first rule (in the order they were made) whose range holds the cell and whose condition is met; its number, or -1 }
function CondRuleAt(sh: TSheet; r, c: Integer; calc: TCalc = nil; cache: TCondCache = nil): Integer;

{ takes the rule's looks over the style (colours that are -1 leave it as it is) }
procedure ApplyCondLook(const rule: TCondRule; var st: TCellStyle);

implementation

uses SysUtils, Math, Generics.Collections, uFilter, uFormula, uEditOps, uCellFmt, uDates, uFnTime;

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

function IsVisualOp(op: Integer): Boolean;
begin
  Result := (op >= coScale) and (op <= coIcons);
end;

function IconCount(iconSet: Integer): Integer;
begin
  Result := Ord(CondIconSets[iconSet][1]) - Ord('0');
end;

function IconPercent(n, k: Integer): Integer;
begin
  Result := Round(100 * k / n);
end;

destructor TCondStats.Destroy;
begin
  Seen.Free;
  inherited;
end;

destructor TCondCache.Destroy;
begin
  Clear;
  inherited;
end;

procedure TCondCache.Clear;
var
  i: Integer;
begin
  for i := 0 to High(FList) do FList[i].Free;
  SetLength(FList, 0);
end;

{ two cells hold the same when their keys are equal; '' for a cell that holds nothing }
function ValueKey(cell: TCell): string;
var
  d: Double;
  prefix: Char;
  t: string;
begin
  Result := '';
  if cell = nil then exit;
  if CellNumber(cell, d) then Result := 'n' + FloatToStr(d)
  else if TextOf(cell, prefix, t) and (t <> '') then Result := 's' + AnsiLowerCase(t);
end;

type
  TScan = record
    R1, C1, R2, C2: Integer;
    Stats: TCondStats;
    N: Integer;
  end;
  PScan = ^TScan;

procedure ScanCell(cell: TCell; data: Pointer);
var
  s: PScan;
  d: Double;
  key: string;
  i: Integer;
begin
  s := PScan(data);
  if (cell.Row < s^.R1) or (cell.Row > s^.R2) or (cell.Col < s^.C1) or (cell.Col > s^.C2) then exit;
  key := ValueKey(cell);
  if key = '' then exit;
  if s^.Stats.Seen.Find(key, i) then s^.Stats.Seen.Objects[i] := TObject(PtrInt(s^.Stats.Seen.Objects[i]) + 1)
  else s^.Stats.Seen.AddObject(key, TObject(PtrInt(1)));
  if not CellNumber(cell, d) then exit;
  if s^.N >= Length(s^.Stats.Nums) then SetLength(s^.Stats.Nums, s^.N * 2 + 16);
  s^.Stats.Nums[s^.N] := d;
  Inc(s^.N);
end;

function TCondCache.Stats(sh: TSheet; const rule: TCondRule): TCondStats;
var
  key: string;
  i: Integer;
  s: TScan;
  sum: Double;
begin
  key := Format('%d:%d,%d,%d,%d', [sh.SheetId, rule.R1, rule.C1, rule.R2, rule.C2]);
  for i := 0 to High(FList) do
    if FList[i].Key = key then exit(FList[i]);
  Result := TCondStats.Create;
  Result.Key := key;
  Result.Seen := TStringList.Create;
  Result.Seen.CaseSensitive := True;
  Result.Seen.Sorted := True;
  s.R1 := rule.R1; s.C1 := rule.C1; s.R2 := rule.R2; s.C2 := rule.C2;
  s.Stats := Result;
  s.N := 0;
  sh.EachCell(@ScanCell, @s);
  SetLength(Result.Nums, s.N);
  specialize TArrayHelper<Double>.Sort(Result.Nums);
  sum := 0;
  for i := 0 to s.N - 1 do sum := sum + Result.Nums[i];
  if s.N > 0 then Result.Mean := sum / s.N;
  sum := 0;
  for i := 0 to s.N - 1 do sum := sum + Sqr(Result.Nums[i] - Result.Mean);
  if s.N > 0 then Result.Deviation := Sqrt(sum / s.N);
  SetLength(FList, Length(FList) + 1);
  FList[High(FList)] := Result;
end;

{ the conditions that look at the rest of the range }
function RangeMeets(sh: TSheet; r, c: Integer; const rule: TCondRule; cache: TCondCache): Boolean;
var
  stats: TCondStats;
  own: TCondCache;
  cell: TCell;
  d, mark: Double;
  i, n, count: Integer;
  key: string;
begin
  Result := False;
  cell := sh.Find(r, c);
  if cell = nil then exit;
  own := nil;
  if cache = nil then
  begin
    own := TCondCache.Create;
    cache := own;
  end;
  try
    stats := cache.Stats(sh, rule);
    if (rule.Op = coDuplicate) or (rule.Op = coUnique) then
    begin
      key := ValueKey(cell);
      if (key <> '') and stats.Seen.Find(key, i) then
        Result := (PtrInt(stats.Seen.Objects[i]) > 1) = (rule.Op = coDuplicate);
      exit;
    end;
    n := Length(stats.Nums);
    if (n = 0) or not CellNumber(cell, d) then exit;
    case rule.Op of
      coAbove, coBelow:
        begin
          mark := StrToIntDef(Trim(rule.V1), 0) * stats.Deviation;
          if rule.Op = coBelow then mark := -mark;
          mark := stats.Mean + mark;
          if rule.V2 = '=' then Result := Abs(d - mark) < 1e-9 else Result := False;
          if rule.Op = coAbove then Result := Result or (d > mark) else Result := Result or (d < mark);
        end;
    else
      count := StrToIntDef(Trim(rule.V1), 0);
      if count <= 0 then exit;
      if rule.V2 = '%' then count := Max(1, n * Min(count, 100) div 100);
      count := Min(count, n);
      if rule.Op = coTop then Result := d >= stats.Nums[n - count] else Result := d <= stats.Nums[count - 1];
    end;
  finally
    own.Free;
  end;
end;

{ is the date d in the period, seen from today?  Weeks run from Sunday, as Excel has them. }
function InPeriod(const period: string; d: Double): Boolean;
var
  day, today, week: Integer;
  y, m, dd, ty, tm, td, months: Integer;
begin
  day := Trunc(d);
  today := Trunc(ClockNow()) - DateShift;
  week := today - (today + DateShift - 1) mod 7;           { the Sunday that began it: day 1 was a Sunday }
  case period of
    'today': Result := day = today;
    'yesterday': Result := day = today - 1;
    'tomorrow': Result := day = today + 1;
    'last7Days': Result := (day > today - 7) and (day <= today);
    'thisWeek': Result := (day >= week) and (day < week + 7);
    'lastWeek': Result := (day >= week - 7) and (day < week);
    'nextWeek': Result := (day >= week + 7) and (day < week + 14);
  else
    Result := False;
    if (day < 1) or not SerialToDate(day, y, m, dd) or not SerialToDate(today, ty, tm, td) then exit;
    months := (y * 12 + m) - (ty * 12 + tm);
    case period of
      'thisMonth': Result := months = 0;
      'lastMonth': Result := months = -1;
      'nextMonth': Result := months = 1;
    end;
  end;
end;

{ where point k of a rule's own thresholds lies among the numbers of the range; False: it cannot be worked out }
function PointAt(sh: TSheet; const rule: TCondRule; const point: string; const stats: TCondStats; calc: TCalc;
  out at: Double; out orEqual: Boolean): Boolean;
var
  typ, value: string;
  p, n, k: Integer;
  lo, hi, x, pos_: Double;
  f: TFormula;
  epos: Integer;
  v: TValue;
  fs: TFormatSettings;
begin
  Result := False;
  orEqual := Copy(point, 1, 1) <> '>';
  typ := point;
  if not orEqual then Delete(typ, 1, 1);
  p := Pos(' ', typ);
  value := '';
  if p > 0 then begin value := Trim(Copy(typ, p + 1, MaxInt)); SetLength(typ, p - 1); end;
  n := Length(stats.Nums);
  lo := stats.Nums[0];
  hi := stats.Nums[n - 1];
  if typ = 'min' then begin at := lo; exit(True); end;
  if typ = 'max' then begin at := hi; exit(True); end;
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  if not TryStrToFloat(value, x, fs) then
  begin
    if value = '' then exit;
    if value[1] <> '=' then value := '=' + value;
    if (calc = nil) or not CompileFormula(value, f, epos) then exit;
    v := calc.EvalFormulaOn(sh, f);
    f.Free;
    if v.Kind <> vkNum then exit;
    x := v.Num;
  end;
  case typ of
    'percent': at := lo + (hi - lo) * x / 100;
    'percentile':
      begin
        pos_ := Max(0, Min(100, x)) / 100 * (n - 1);
        k := Trunc(pos_);
        at := stats.Nums[k];
        if k < n - 1 then at := at + (pos_ - k) * (stats.Nums[k + 1] - at);
      end;
  else
    at := x;
  end;
  Result := True;
end;

function Blend(a, b: Integer; t: Double): Integer;

  function Part(shift: Integer): Integer;
  begin
    Result := Round(((a shr shift) and 255) * (1 - t) + ((b shr shift) and 255) * t);
  end;

begin
  Result := (Part(16) shl 16) or (Part(8) shl 8) or Part(0);
end;

function CondVisualAt(sh: TSheet; r, c: Integer; cache: TCondCache; calc: TCalc): TCondVisual;
var
  i, k, n: Integer;
  q: TCondRule;
  cell: TCell;
  stats: TCondStats;
  d, lo, hi, t, mid: Double;
  points: TStringArray;
  at: array of Double;
  orEqual: array of Boolean;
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
    if not IsVisualOp(q.Op) or (r < q.R1) or (r > q.R2) or (c < q.C1) or (c > q.C2) then Continue;
    stats := cache.Stats(sh, q);
    n := Length(stats.Nums);
    if n = 0 then Continue;
    lo := stats.Nums[0];
    hi := stats.Nums[n - 1];
    if hi > lo then t := (d - lo) / (hi - lo) else t := 0.5;
    if t < 0 then t := 0;
    if t > 1 then t := 1;
    points := nil;
    if q.Stops <> '' then
    begin
      points := q.Stops.Split(['|']);
      SetLength(at, Length(points));
      SetLength(orEqual, Length(points));
      for k := 0 to High(points) do
        if not PointAt(sh, q, points[k], stats, calc, at[k], orEqual[k]) then points := nil;
      if (points = nil) or ((q.Op = coScale) and (Length(points) <> 2 + Ord(q.Mid >= 0))) or
         ((q.Op = coBar) and (Length(points) <> 2)) or ((q.Op = coIcons) and (Length(points) <> IconCount(q.IconSet))) then
        points := nil;
    end;
    case q.Op of
      coScale:
        if (Result.ScaleColor < 0) and (points <> nil) then
        begin
          k := High(points);
          if d <= at[0] then Result.ScaleColor := q.Low
          else if d >= at[k] then Result.ScaleColor := q.High
          else if (k = 2) and (d < at[1]) then Result.ScaleColor := Blend(q.Low, q.Mid, (d - at[0]) / (at[1] - at[0]))
          else if k = 2 then Result.ScaleColor := Blend(q.Mid, q.High, (d - at[1]) / (at[2] - at[1]))
          else Result.ScaleColor := Blend(q.Low, q.High, (d - at[0]) / (at[1] - at[0]));
        end
        else if Result.ScaleColor < 0 then
        begin
          if q.Mid < 0 then Result.ScaleColor := Blend(q.Low, q.High, t)
          else
          begin
            { where the middle colour is, as a part of the way from lo to hi }
            mid := 0.5;
            if (q.V1 = 'percentile') and (hi > lo) then mid := ((stats.Nums[(n - 1) div 2] + stats.Nums[n div 2]) / 2 - lo) / (hi - lo);
            if (t < mid) and (mid > 0) then Result.ScaleColor := Blend(q.Low, q.Mid, t / mid)
            else if mid < 1 then Result.ScaleColor := Blend(q.Mid, q.High, (t - mid) / (1 - mid))
            else Result.ScaleColor := q.Mid;
          end;
        end;
      coBar:
        if Result.Bar < 0 then
        begin
          { from zero when nothing is negative, so that the lengths compare }
          if points <> nil then
          begin
            if at[1] > at[0] then Result.Bar := (d - at[0]) / (at[1] - at[0]) else Result.Bar := Ord(d >= at[1]);
          end
          else if (lo >= 0) and (hi > 0) then Result.Bar := d / hi else Result.Bar := t;
          if Result.Bar < 0 then Result.Bar := 0;
          if Result.Bar > 1 then Result.Bar := 1;
          Result.BarColor := q.Low;
        end;
      coIcons:
        if Result.Icon < 0 then
        begin
          Result.IconSet := q.IconSet;
          Result.Icon := 0;
          for k := 1 to IconCount(q.IconSet) - 1 do
            if points <> nil then
            begin
              if (d > at[k]) or (orEqual[k] and (d = at[k])) then Result.Icon := k;
            end
            else if t >= IconPercent(IconCount(q.IconSet), k) / 100 then Result.Icon := k;
          if q.Reverse then Result.Icon := IconCount(q.IconSet) - 1 - Result.Icon;
        end;
    end;
  end;
end;

function CondMeets(sh: TSheet; r, c: Integer; const rule: TCondRule; calc: TCalc; cache: TCondCache): Boolean;
var
  cell: TCell;
  d: Double;
begin
  case rule.Op of
    0..9: Result := CellMeets(sh, r, c, TFilterOp(rule.Op), rule.V1);
    10: Result := CellMeets(sh, r, c, foGreaterEq, rule.V1) and CellMeets(sh, r, c, foLessEq, rule.V2);
    11: Result := not (CellMeets(sh, r, c, foGreaterEq, rule.V1) and CellMeets(sh, r, c, foLessEq, rule.V2)) and CellMeets(sh, r, c, foNotEmpty, '');
    12: Result := CellMeets(sh, r, c, foEndsWith, rule.V1);
    coFormula: Result := FormulaTrue(sh, r, c, rule, calc);
    coTop..coUnique: Result := RangeMeets(sh, r, c, rule, cache);
    coPeriod:
      begin
        cell := sh.Find(r, c);
        Result := (cell <> nil) and CellNumber(cell, d) and InPeriod(rule.V1, d);
      end;
  else
    Result := False;
  end;
end;

function CondRuleAt(sh: TSheet; r, c: Integer; calc: TCalc; cache: TCondCache): Integer;
var
  i: Integer;
  lay: TSheetLayout;
  q: TCondRule;
begin
  lay := sh.Layout;
  for i := 0 to lay.CondCount - 1 do
  begin
    q := lay.Cond(i);
    if (r >= q.R1) and (r <= q.R2) and (c >= q.C1) and (c <= q.C2) and CondMeets(sh, r, c, q, calc, cache) then Exit(i);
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
