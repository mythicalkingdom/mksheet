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

{ The OpenFormula function names: the Release 2 functions that act the same get their
  OpenFormula name, the others are written here (names and rules from the OpenFormula
  specification).  Only read when the program uses the OpenFormula dialect. }
unit uFnOpen;
{$mode objfpc}{$H+}

interface

implementation

uses SysUtils, Math, Classes, uFormula, uFnTime, uLimits, uNumFmt, uDates;

type
  TDoubles = array of Double;
  TCollectAcc = class(TAccumulator)
  public
    Vals: array of Double;
    Count: Integer;           { non-empty cells of any kind }
    Bad: Boolean;
    procedure Add(const v: TValue); override;
    procedure Push(d: Double);
  end;

procedure TCollectAcc.Push(d: Double);
begin
  SetLength(Vals, Length(Vals) + 1);
  Vals[High(Vals)] := d;
end;

procedure TCollectAcc.Add(const v: TValue);
begin
  Inc(Count);
  case v.Kind of
    vkNum: Push(v.Num);
    vkErr, vkNA: Bad := True;
  end;
end;

{ numbers from the arguments: ranges and names give the numbers in their cells, a single value counts }
function Gather(const a: TNodeArray; s: TCellSource; acc: TCollectAcc): Boolean;
var
  i, r1, c1, r2, c2: Integer;
  v: TValue;
begin
  Result := True;
  for i := 0 to High(a) do
  begin
    if (a[i] is TNode) and RectOf(a[i], s, r1, c1, r2, c2) and not ((r1 = r2) and (c1 = c2) and False) then
      s.Accumulate(r1, c1, r2, c2, acc)
    else
    begin
      v := a[i].Eval(s);
      acc.Add(v);
    end;
    if acc.Bad then exit(False);
  end;
end;

function Bool(b: Boolean): TValue;
begin
  Result := NumValue(Ord(b));
  Result.IsBool := True;
end;

function FnIfO(const a: TNodeArray; s: TCellSource): TValue;
var
  c: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, c, bad) then exit(bad);
  if c <> 0 then exit(a[1].Eval(s));
  if Length(a) > 2 then Result := a[2].Eval(s) else Result := Bool(False);
end;

function FnAnd(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
  i: Integer;
  r: Boolean;
begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) or (Length(acc.Vals) = 0) then exit(ErrValue);
    r := True;
    for i := 0 to High(acc.Vals) do if acc.Vals[i] = 0 then r := False;
    Result := Bool(r);
  finally
    acc.Free;
  end;
end;

function FnOr(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
  i: Integer;
  r: Boolean;
begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) or (Length(acc.Vals) = 0) then exit(ErrValue);
    r := False;
    for i := 0 to High(acc.Vals) do if acc.Vals[i] <> 0 then r := True;
    Result := Bool(r);
  finally
    acc.Free;
  end;
end;

function FnNot(const a: TNodeArray; s: TCellSource): TValue;
var
  c: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, c, bad) then exit(bad);
  Result := Bool(c = 0);
end;

function FnConcatenate(const a: TNodeArray; s: TCellSource): TValue;
var
  i: Integer;
  v: TValue;
  t: string;
begin
  t := '';
  for i := 0 to High(a) do
  begin
    v := a[i].Eval(s);
    case v.Kind of
      vkStr: t := t + v.Str;
      vkNum: if v.IsBool then t := t + UpperCase(BoolToStr(v.Num <> 0, 'TRUE', 'FALSE')) else if not v.IsEmpty then t := t + NumToRaw(v.Num);
    else
      exit(v);
    end;
  end;
  Result := StrValue(t);
end;

function FnIsBlank(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Bool(a[0].Eval(s).IsEmpty);
end;

function FnIsError(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Bool(a[0].Eval(s).Kind in [vkErr, vkNA]);
end;

function FnIfError(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := a[0].Eval(s);
  if Result.Kind in [vkErr, vkNA] then Result := a[1].Eval(s);
end;

function FnProduct(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
  i: Integer;
  p: Double;
begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) then exit(ErrValue);
    p := 1;
    for i := 0 to High(acc.Vals) do p := p * acc.Vals[i];
    if Length(acc.Vals) = 0 then p := 0;
    Result := NumValue(p);
  finally
    acc.Free;
  end;
end;

function FnCount(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
begin
  acc := TCollectAcc.Create;
  try
    Gather(a, s, acc);
    Result := NumValue(Length(acc.Vals));
  finally
    acc.Free;
  end;
end;

function FnCountA(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
begin
  acc := TCollectAcc.Create;
  try
    Gather(a, s, acc);
    Result := NumValue(acc.Count);
  finally
    acc.Free;
  end;
end;

function FnPower(const a: TNodeArray; s: TCellSource): TValue;
var
  x, y: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, y, bad) then exit(bad);
  if (x = 0) and (y <= 0) then exit(ErrValue);
  if (x < 0) and (Frac(y) <> 0) then exit(ErrValue);
  Result := NumValue(Power(x, y));
end;

{ INT rounds down (towards minus infinity) }
function FnIntO(const a: TNodeArray; s: TCellSource): TValue;
var
  x: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  Result := NumValue(Floor(x));
end;

{ MOD has the sign of the divisor }
function FnModO(const a: TNodeArray; s: TCellSource): TValue;
var
  x, y: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, y, bad) then exit(bad);
  if y = 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(x - y * Floor(x / y));
end;

function RoundTo(const a: TNodeArray; s: TCellSource; mode: Integer): TValue;
var
  x, n, scale, v: Double;
  bad: TValue;
  neg: Boolean;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  n := 0;
  if Length(a) > 1 then
    if not ArgNumber(a[1], s, n, bad) then exit(bad);
  n := Trunc(n);
  if Abs(n) > 300 then exit(ErrValue);
  neg := n < 0;
  scale := IntPower(10, Trunc(Abs(n)));        { exact powers of ten }
  if neg then v := Abs(x) / scale else v := Abs(x) * scale;
  case mode of
    0: v := Int(v + 0.5);                      { half away from zero }
    1: v := Ceil(v - 1E-9 * Max(v, 1));        { up: away from zero }
    2: v := Int(v);                            { down: towards zero }
  end;
  if x < 0 then v := -v;
  if neg then Result := NumValue(v * scale) else Result := NumValue(v / scale);
end;

function FnRoundO(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := RoundTo(a, s, 0);
end;

function FnRoundUp(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := RoundTo(a, s, 1);
end;

function FnRoundDown(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := RoundTo(a, s, 2);
end;

{ CHOOSE counts from 1 }
function FnChooseO(const a: TNodeArray; s: TCellSource): TValue;
var
  x: Double;
  bad: TValue;
  i: Integer;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  i := Trunc(x);
  if (i < 1) or (i > High(a)) then exit(ErrValue);
  Result := a[i].Eval(s);
end;

{ MID(text; start; length): start counts from 1 }
function FnMidO(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  st, n: Double;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ArgNumber(a[1], s, st, bad) then exit(bad);
  if not ArgNumber(a[2], s, n, bad) then exit(bad);
  if (st < 1) or (n < 0) then exit(ErrValue);
  Result := StrValue(Copy(t, Trunc(st), Trunc(n)));
end;

{ FIND(what; text; start): 1-based position, an error if not found }
function FnFindO(const a: TNodeArray; s: TCellSource): TValue;
var
  w, t: string;
  st: Double;
  bad: TValue;
  p: Integer;
begin
  if not ArgString(a[0], s, w, bad) then exit(bad);
  if not ArgString(a[1], s, t, bad) then exit(bad);
  st := 1;
  if Length(a) > 2 then
    if not ArgNumber(a[2], s, st, bad) then exit(bad);
  if (st < 1) or (st > Length(t) + 1) then exit(ErrValue);
  p := Pos(w, Copy(t, Trunc(st), MaxInt));
  if p = 0 then exit(ErrValue);
  Result := NumValue(p + Trunc(st) - 1);
end;

{ ---------------------------------------------------------------- ranges as tables }

type
  TTable = record
    Rows, Cols: Integer;
    R1, C1: Integer;
    FullRows, FullCols: Integer; { the size as written; Rows and Cols stop where the sheets are used }
    V: array of TValue;          { row by row }
  end;

{ a whole column or row is read only as far as anything is }
procedure ClipLines(s: TCellSource; r1, c1: Integer; var r2, c2: Integer);
var
  lastRow, lastCol: Integer;
begin
  s.Extent(lastRow, lastCol);
  if r2 >= MaxRow then r2 := Min(r2, Max(lastRow, r1));
  if c2 >= MaxCol then c2 := Min(c2, Max(lastCol, c1));
end;

function ReadTable(node: TNode; s: TCellSource; out t: TTable): Boolean;
var
  r1, c1, r2, c2, r, c: Integer;
begin
  Result := RectOf(node, s, r1, c1, r2, c2);
  if not Result then exit;
  t.FullRows := r2 - r1 + 1;
  t.FullCols := c2 - c1 + 1;
  ClipLines(s, r1, c1, r2, c2);
  t.R1 := r1; t.C1 := c1;
  t.Rows := r2 - r1 + 1;
  t.Cols := c2 - c1 + 1;
  SetLength(t.V, t.Rows * t.Cols);
  for r := 0 to t.Rows - 1 do
    for c := 0 to t.Cols - 1 do
      t.V[r * t.Cols + c] := s.CellValue(r1 + r, c1 + c);
end;

{ criteria for SUMIF and COUNTIF: 5, ">5", "<>x", "=abc" }
function Matches(const v: TValue; const crit: TValue): Boolean;
var
  op, rest: string;
  x: Double;
  cmp: Integer;
  cv: TValue;
begin
  if crit.Kind = vkNum then
    exit((v.Kind = vkNum) and not v.IsEmpty and (v.Num = crit.Num));
  if crit.Kind <> vkStr then exit(False);
  rest := crit.Str;
  op := '=';
  if Copy(rest, 1, 2) = '<>' then begin op := '<>'; Delete(rest, 1, 2); end
  else if Copy(rest, 1, 2) = '<=' then begin op := '<='; Delete(rest, 1, 2); end
  else if Copy(rest, 1, 2) = '>=' then begin op := '>='; Delete(rest, 1, 2); end
  else if (rest <> '') and (rest[1] in ['<', '>', '=']) then begin op := rest[1]; Delete(rest, 1, 1); end;
  { nothing to compare with: "" and "=" are the empty cells, "<>" the others }
  if (rest = '') and ((op = '=') or (op = '<>')) then
    exit((v.IsEmpty or ((v.Kind = vkStr) and (v.Str = ''))) = (op = '='));
  if IsNumberLiteral(rest, x) then
  begin
    if (v.Kind <> vkNum) or v.IsEmpty then exit(op = '<>');
    if v.Num < x then cmp := -1 else if v.Num > x then cmp := 1 else cmp := 0;
  end
  else
  begin
    if v.Kind <> vkStr then exit(op = '<>');
    cmp := CompareText(v.Str, rest);
  end;
  if op = '=' then Result := cmp = 0
  else if op = '<>' then Result := cmp <> 0
  else if op = '<' then Result := cmp < 0
  else if op = '>' then Result := cmp > 0
  else if op = '<=' then Result := cmp <= 0
  else Result := cmp >= 0;
  cv := v;
end;

function FnSumIf(const a: TNodeArray; s: TCellSource): TValue;
var
  t, u: TTable;
  crit: TValue;
  i: Integer;
  sum: Double;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  crit := a[1].Eval(s);
  if crit.Kind = vkErr then exit(crit);
  u := t;
  if Length(a) > 2 then
    if not ReadTable(a[2], s, u) then exit(ErrValue);
  sum := 0;
  for i := 0 to High(t.V) do
    if Matches(t.V[i], crit) and (i < Length(u.V)) and (u.V[i].Kind = vkNum) then sum := sum + u.V[i].Num;
  Result := NumValue(sum);
end;

function FnCountIf(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  crit: TValue;
  i, n: Integer;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  crit := a[1].Eval(s);
  if crit.Kind = vkErr then exit(crit);
  n := 0;
  for i := 0 to High(t.V) do if Matches(t.V[i], crit) then Inc(n);
  if Matches(EmptyValue, crit) then
    Result := NumValue(n + Int64(t.FullRows) * t.FullCols - Length(t.V))
  else
    Result := NumValue(n);
end;

{ SUMIFS, COUNTIFS and AVERAGEIFS: from argument "first" on, ranges and conditions in pairs.  keep[i]: cell i of a range
  of this size meets them all }
function MeetsAll(const a: TNodeArray; s: TCellSource; first, rows, cols: Integer; var keep: array of Boolean;
                  out bad: TValue): Boolean;
var
  k, i: Integer;
  t: TTable;
  crit: TValue;
begin
  Result := False;
  bad := ErrValue;
  if Odd(Length(a) - first) then exit;
  for i := 0 to High(keep) do keep[i] := True;
  k := first;
  while k < Length(a) do
  begin
    if not ReadTable(a[k], s, t) then exit;
    if (t.Rows <> rows) or (t.Cols <> cols) then exit;
    crit := a[k + 1].Eval(s);
    if crit.Kind = vkErr then begin bad := crit; exit; end;
    for i := 0 to High(keep) do
      if keep[i] and not Matches(t.V[i], crit) then keep[i] := False;
    Inc(k, 2);
  end;
  Result := True;
end;

function SumIfsOrAverage(const a: TNodeArray; s: TCellSource; average: Boolean): TValue;
var
  t: TTable;
  keep: array of Boolean;
  i, n: Integer;
  sum: Double;
  bad: TValue;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  SetLength(keep, Length(t.V));
  if not MeetsAll(a, s, 1, t.Rows, t.Cols, keep, bad) then exit(bad);
  sum := 0;
  n := 0;
  for i := 0 to High(t.V) do
    if keep[i] then
    begin
      if t.V[i].Kind = vkErr then exit(t.V[i]);
      if (t.V[i].Kind = vkNum) and not t.V[i].IsEmpty then begin sum := sum + t.V[i].Num; Inc(n); end;
    end;
  if not average then exit(NumValue(sum));
  if n = 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(sum / n);
end;

function FnSumIfs(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := SumIfsOrAverage(a, s, False);
end;

function FnAverageIfs(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := SumIfsOrAverage(a, s, True);
end;

function FnCountIfs(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  keep: array of Boolean;
  i, n: Integer;
  bad: TValue;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  SetLength(keep, Length(t.V));
  if not MeetsAll(a, s, 0, t.Rows, t.Cols, keep, bad) then exit(bad);
  n := 0;
  for i := 0 to High(keep) do if keep[i] then Inc(n);
  { beyond what is used every cell is empty: counted when every condition takes an empty cell }
  i := 1;
  while (i < Length(a)) and Matches(EmptyValue, a[i].Eval(s)) do Inc(i, 2);
  if i >= Length(a) then
    Result := NumValue(n + Int64(t.FullRows) * t.FullCols - Length(t.V))
  else
    Result := NumValue(n);
end;

{ ARRAYFORMULA(expression): what Excel and LibreOffice enter with Ctrl+Shift+Enter - ranges are taken element by element.
  One block of cells showing an array is ARRAYFORMULA(expression; rows; columns; row; column) in each, from 0 }
function FnArrayFormula(const a: TNodeArray; s: TCellSource): TValue;
var
  wasArray, wasBad: Boolean;
  oldRow, oldCol, oldRows, oldCols, row, col: Integer;
  v: TValue;
begin
  row := 0;
  col := 0;
  if Length(a) = 5 then
  begin
    v := a[3].Eval(s); if v.Kind = vkNum then row := Trunc(v.Num);
    v := a[4].Eval(s); if v.Kind = vkNum then col := Trunc(v.Num);
  end;
  wasArray := s.ArrayMode; wasBad := s.ArrBad;
  oldRow := s.ArrRow; oldCol := s.ArrCol; oldRows := s.ArrRows; oldCols := s.ArrCols;
  try
    s.ArrayMode := True;
    s.ArrBad := False;
    s.ArrRow := row; s.ArrCol := col; s.ArrRows := 0; s.ArrCols := 0;
    Result := a[0].Eval(s);
    if s.ArrBad then Result := ErrValue;
  finally
    s.ArrayMode := wasArray; s.ArrBad := wasBad;
    s.ArrRow := oldRow; s.ArrCol := oldCol; s.ArrRows := oldRows; s.ArrCols := oldCols;
  end;
end;

{ SUMPRODUCT: each argument is worked out once for every cell of the ranges in it, so that conditions such as
  (A2:A9="x")*B2:B9 work.  Text counts as 0, and so does a truth value that no arithmetic has touched, as in Excel. }
function FnSumProduct(const a: TNodeArray; s: TCellSource): TValue;
var
  i, r, c, k, rows, cols: Integer;
  v: TValue;
  prod: array of Double;
  sum: Double;
  wasArray, wasBad: Boolean;
  oldRow, oldCol, oldRows, oldCols: Integer;
begin
  wasArray := s.ArrayMode; wasBad := s.ArrBad;
  oldRow := s.ArrRow; oldCol := s.ArrCol; oldRows := s.ArrRows; oldCols := s.ArrCols;
  s.ArrayMode := True;
  s.ArrBad := False;
  rows := 0;
  cols := 0;
  Result := NumValue(0);
  try
    for i := 0 to High(a) do
    begin
      { the first cell tells the size of the ranges in the argument }
      s.ArrRow := 0; s.ArrCol := 0; s.ArrRows := 0; s.ArrCols := 0;
      v := a[i].Eval(s);
      if s.ArrBad then exit(ErrValue);
      if i = 0 then
      begin
        rows := Max(1, s.ArrRows);
        cols := Max(1, s.ArrCols);
        if Int64(rows) * cols > 2000000 then exit(ErrValue);
        SetLength(prod, rows * cols);
        for k := 0 to High(prod) do prod[k] := 1;
      end
      else if (Max(1, s.ArrRows) <> rows) or (Max(1, s.ArrCols) <> cols) then exit(ErrValue);
      for r := 0 to rows - 1 do
        for c := 0 to cols - 1 do
        begin
          s.ArrRow := r; s.ArrCol := c;
          v := a[i].Eval(s);
          if v.Kind = vkErr then exit(v);
          if v.Kind = vkNA then exit(NAValue);
          if (v.Kind = vkNum) and not v.IsBool and not v.IsEmpty then prod[r * cols + c] := prod[r * cols + c] * v.Num
          else prod[r * cols + c] := 0;
        end;
    end;
    sum := 0;
    for k := 0 to High(prod) do sum := sum + prod[k];
    Result := NumValue(sum);
  finally
    s.ArrayMode := wasArray; s.ArrBad := wasBad;
    s.ArrRow := oldRow; s.ArrCol := oldCol; s.ArrRows := oldRows; s.ArrCols := oldCols;
  end;
end;

{ SUBTOTAL(what; ranges): 1 average, 2 count, 3 counta, 4 max, 5 min, 6 product, 7 stdev, 8 stdevp, 9 sum, 10 var,
  11 varp.  Rows the filter leaves out never count, and with 101 to 111 nor do rows hidden by hand.  Cells that are
  subtotals themselves are passed over. }
function FnSubtotal(const a: TNodeArray; s: TCellSource): TValue;
var
  d, sum, mean, sq, lo, hi, prod: Double;
  bad, v: TValue;
  i, k, r, c, r1, c1, r2, c2, what, n, any, state: Integer;
  nums: array of Double;
  skipHidden: Boolean;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  what := Trunc(d);
  skipHidden := what > 100;
  if skipHidden then Dec(what, 100);
  if (what < 1) or (what > 11) then exit(ErrValue);
  n := 0;
  any := 0;
  SetLength(nums, 16);
  for i := 1 to High(a) do
  begin
    if not RectOf(a[i], s, r1, c1, r2, c2) then exit(ErrValue);
    ClipLines(s, r1, c1, r2, c2);
    if Int64(r2 - r1 + 1) * (c2 - c1 + 1) > 4000000 then exit(ErrValue);
    for r := r1 to r2 do
    begin
      state := s.RowState(r);
      if (state = 1) or (skipHidden and (state = 2)) then continue;
      for c := c1 to c2 do
      begin
        if s.IsSubtotal(r, c) then continue;
        v := s.CellValue(r, c);
        if v.IsEmpty then continue;
        Inc(any);
        if (v.Kind in [vkErr, vkNA]) and (what <> 2) and (what <> 3) then
        begin
          if v.Kind = vkNA then exit(NAValue) else exit(v);
        end;
        if v.Kind <> vkNum then continue;
        if n >= Length(nums) then SetLength(nums, n * 2);
        nums[n] := v.Num;
        Inc(n);
      end;
    end;
  end;
  if what = 2 then exit(NumValue(n));
  if what = 3 then exit(NumValue(any));
  sum := 0;
  prod := 1;
  lo := 0;
  hi := 0;
  for k := 0 to n - 1 do
  begin
    sum := sum + nums[k];
    if what = 6 then prod := prod * nums[k];
    if (k = 0) or (nums[k] < lo) then lo := nums[k];
    if (k = 0) or (nums[k] > hi) then hi := nums[k];
  end;
  case what of
    4: exit(NumValue(hi));
    5: exit(NumValue(lo));
    6: if n = 0 then exit(NumValue(0)) else exit(NumValue(prod));
    9: exit(NumValue(sum));
  end;
  if (n = 0) or (((what = 7) or (what = 10)) and (n = 1)) then exit(ErrValueOf(ecDiv0));
  mean := sum / n;
  if what = 1 then exit(NumValue(mean));
  sq := 0;
  for k := 0 to n - 1 do sq := sq + Sqr(nums[k] - mean);
  if (what = 7) or (what = 10) then sq := sq / (n - 1) else sq := sq / n;
  if (what = 7) or (what = 8) then sq := Sqrt(sq);
  Result := NumValue(sq);
end;

function SameValue(const x, y: TValue): Boolean;
begin
  if (x.Kind = vkNum) and (y.Kind = vkNum) then exit(x.Num = y.Num);
  if (x.Kind = vkStr) and (y.Kind = vkStr) then exit(CompareText(x.Str, y.Str) = 0);
  Result := False;
end;

{ x < y for numbers, text after numbers }
function Less(const x, y: TValue): Boolean;
begin
  if (x.Kind = vkNum) and (y.Kind = vkNum) then exit(x.Num < y.Num);
  if (x.Kind = vkStr) and (y.Kind = vkStr) then exit(CompareText(x.Str, y.Str) < 0);
  Result := (x.Kind = vkNum) and (y.Kind = vkStr);
end;

{ the position (0-based) of key in a list of values; sorted: the last one that is not greater }
function FindIn(const v: array of TValue; first, step, n: Integer; const key: TValue; sorted: Boolean): Integer;
var
  i: Integer;
begin
  Result := -1;
  if sorted then
  begin
    for i := 0 to n - 1 do
      if v[first + i * step].IsEmpty then continue
      else if Less(key, v[first + i * step]) then break
      else if (v[first + i * step].Kind = key.Kind) then Result := i;
  end
  else
    for i := 0 to n - 1 do
      if SameValue(v[first + i * step], key) then exit(i);
end;

function Lookup(const a: TNodeArray; s: TCellSource; vertical: Boolean): TValue;
var
  t: TTable;
  key: TValue;
  idx: Double;
  bad: TValue;
  sorted: Boolean;
  p, k: Integer;
  z: Double;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  if not ReadTable(a[1], s, t) then exit(ErrValue);
  if not ArgNumber(a[2], s, idx, bad) then exit(bad);
  sorted := True;
  if Length(a) > 3 then
  begin
    if not ArgNumber(a[3], s, z, bad) then exit(bad);
    sorted := z <> 0;
  end;
  k := Trunc(idx);
  if vertical then
  begin
    if (k < 1) or (k > t.Cols) then exit(ErrValue);
    p := FindIn(t.V, 0, t.Cols, t.Rows, key, sorted);
    if p < 0 then exit(NAValue);
    Result := t.V[p * t.Cols + k - 1];
  end
  else
  begin
    if (k < 1) or (k > t.Rows) then exit(ErrValue);
    p := FindIn(t.V, 0, 1, t.Cols, key, sorted);
    if p < 0 then exit(NAValue);
    Result := t.V[(k - 1) * t.Cols + p];
  end;
  if Result.IsEmpty then Result := NumValue(0);
end;

function FnVLookup(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Lookup(a, s, True);
end;

function FnHLookup(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Lookup(a, s, False);
end;

{ MATCH(key; range; type): type 1 (default) the largest value <= key in sorted data, 0 exact, -1 the smallest >= key }
function FnMatch(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  key: TValue;
  ty: Double;
  bad: TValue;
  p, i: Integer;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  if not ReadTable(a[1], s, t) then exit(ErrValue);
  ty := 1;
  if Length(a) > 2 then
    if not ArgNumber(a[2], s, ty, bad) then exit(bad);
  if (t.Rows <> 1) and (t.Cols <> 1) then exit(NAValue);
  if ty = 0 then p := FindIn(t.V, 0, 1, Length(t.V), key, False)
  else if ty > 0 then p := FindIn(t.V, 0, 1, Length(t.V), key, True)
  else
  begin
    p := -1;
    for i := 0 to High(t.V) do
      if not Less(t.V[i], key) then p := i else break;
  end;
  if p < 0 then exit(NAValue);
  Result := NumValue(p + 1);
end;

{ INDEX(range; row; column) from 1; 0 or none: the whole row/column is not supported }
function FnIndexO(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  r, c: Double;
  bad: TValue;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  r := 1; c := 1;
  if Length(a) > 1 then if not ArgNumber(a[1], s, r, bad) then exit(bad);
  if Length(a) > 2 then if not ArgNumber(a[2], s, c, bad) then exit(bad);
  if t.Rows = 1 then
    if Length(a) = 2 then begin c := r; r := 1; end;
  if (r < 1) or (r > t.FullRows) or (c < 1) or (c > t.FullCols) then exit(ErrValueOf(ecRef));
  if (Trunc(r) > t.Rows) or (Trunc(c) > t.Cols) then exit(NumValue(0));
  Result := t.V[(Trunc(r) - 1) * t.Cols + Trunc(c) - 1];
  if Result.IsEmpty then Result := NumValue(0);
end;

function FnRowO(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2: Integer;
begin
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  Result := NumValue(r1);
end;

function FnColumnO(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2: Integer;
begin
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  Result := NumValue(c1);
end;

function FnRowsO(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2: Integer;
begin
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  Result := NumValue(r2 - r1 + 1);
end;

function FnColumnsO(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2: Integer;
begin
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  Result := NumValue(c2 - c1 + 1);
end;

{ ---------------------------------------------------------------- statistics }

procedure SortDoubles(var v: TDoubles; lo, hi: Integer);
var
  i, j: Integer;
  p, t: Double;
begin
  repeat
    i := lo; j := hi;
    p := v[(lo + hi) div 2];
    repeat
      while v[i] < p do Inc(i);
      while v[j] > p do Dec(j);
      if i <= j then
      begin
        t := v[i]; v[i] := v[j]; v[j] := t;
        Inc(i); Dec(j);
      end;
    until i > j;
    if lo < j then SortDoubles(v, lo, j);
    lo := i;
  until i >= hi;
end;

function Sorted(const a: TNodeArray; s: TCellSource; out v: TDoubles; from, upto: Integer): Boolean;
var
  acc: TCollectAcc;
  sub: TNodeArray;
  i: Integer;
begin
  SetLength(sub, upto - from + 1);
  for i := from to upto do sub[i - from] := a[i];
  acc := TCollectAcc.Create;
  try
    Result := Gather(sub, s, acc);
    v := Copy(acc.Vals, 0, Length(acc.Vals));
  finally
    acc.Free;
  end;
  if Length(v) > 1 then SortDoubles(v, 0, High(v));
end;

function FnMedian(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TDoubles;
  n: Integer;
begin
  if not Sorted(a, s, v, 0, High(a)) then exit(ErrValue);
  n := Length(v);
  if n = 0 then exit(ErrValueOf(ecNum));
  if Odd(n) then Result := NumValue(v[n div 2]) else Result := NumValue((v[n div 2 - 1] + v[n div 2]) / 2);
end;

function Variance(const a: TNodeArray; s: TCellSource; sample: Boolean; root: Boolean): TValue;
var
  v: TDoubles;
  n, i: Integer;
  m, q: Double;
begin
  if not Sorted(a, s, v, 0, High(a)) then exit(ErrValue);
  n := Length(v);
  if (n = 0) or (sample and (n < 2)) then exit(ErrValueOf(ecDiv0));
  m := 0;
  for i := 0 to n - 1 do m := m + v[i];
  m := m / n;
  q := 0;
  for i := 0 to n - 1 do q := q + Sqr(v[i] - m);
  if sample then q := q / (n - 1) else q := q / n;
  if root then q := Sqrt(q);
  Result := NumValue(q);
end;

function FnVarS(const a: TNodeArray; s: TCellSource): TValue; begin Result := Variance(a, s, True, False); end;
function FnStdevS(const a: TNodeArray; s: TCellSource): TValue; begin Result := Variance(a, s, True, True); end;

function KthOf(const a: TNodeArray; s: TCellSource; large: Boolean): TValue;
var
  v: TDoubles;
  k: Double;
  bad: TValue;
begin
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  if not Sorted(a, s, v, 0, 0) then exit(ErrValue);
  if (k < 1) or (k > Length(v)) then exit(ErrValueOf(ecNum));
  if large then Result := NumValue(v[Length(v) - Trunc(k)]) else Result := NumValue(v[Trunc(k) - 1]);
end;

function FnLarge(const a: TNodeArray; s: TCellSource): TValue; begin Result := KthOf(a, s, True); end;
function FnSmall(const a: TNodeArray; s: TCellSource): TValue; begin Result := KthOf(a, s, False); end;

{ XLOOKUP(key; where to look; what to give; [if not found]; [match]; [search]) for one row or column, one value back.
  match: 0 exact, -1 else the next smaller, 1 else the next larger; search: 1 from the start, -1 from the end }
function FnXLookup(const a: TNodeArray; s: TCellSource): TValue;
var
  look, give: TTable;
  key, bad: TValue;
  d: Double;
  match, dir, i, k, n, p, best: Integer;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  if not ReadTable(a[1], s, look) then exit(ErrValue);
  if not ReadTable(a[2], s, give) then exit(ErrValue);
  match := 0;
  dir := 1;
  if Length(a) > 4 then
  begin
    if not ArgNumber(a[4], s, d, bad) then exit(bad);
    match := Trunc(d);
  end;
  if Length(a) > 5 then
  begin
    if not ArgNumber(a[5], s, d, bad) then exit(bad);
    if d < 0 then dir := -1;
  end;
  if (match < -1) or (match > 1) or ((look.Rows <> 1) and (look.Cols <> 1)) then exit(ErrValue);
  n := Length(look.V);
  if look.Cols = 1 then
  begin
    if (give.Cols <> 1) or (give.Rows <> n) then exit(ErrValue);
  end
  else if (give.Rows <> 1) or (give.Cols <> n) then exit(ErrValue);
  p := -1;
  best := -1;
  for k := 0 to n - 1 do
  begin
    if dir > 0 then i := k else i := n - 1 - k;
    if SameValue(look.V[i], key) then begin p := i; break; end;
    if (match = 0) or look.V[i].IsEmpty or (look.V[i].Kind <> key.Kind) then continue;
    if (match < 0) and Less(look.V[i], key) and ((best < 0) or Less(look.V[best], look.V[i])) then best := i;
    if (match > 0) and Less(key, look.V[i]) and ((best < 0) or Less(look.V[i], look.V[best])) then best := i;
  end;
  if p < 0 then p := best;
  if p < 0 then
  begin
    if Length(a) > 3 then exit(a[3].Eval(s));
    exit(NAValue);
  end;
  Result := give.V[p];
  if Result.IsEmpty then Result := NumValue(0);
end;

{ ---------------------------------------------------------------- numbers, text, date }

function Num1(const a: TNodeArray; s: TCellSource; out x: Double; out bad: TValue): Boolean;
begin
  Result := ArgNumber(a[0], s, x, bad);
end;

function FnSign(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not Num1(a, s, x, bad) then exit(bad);
  Result := NumValue(Sign(x));
end;

function FnTrunc(const a: TNodeArray; s: TCellSource): TValue;
var x, n, sc: Double; bad: TValue;
begin
  if not Num1(a, s, x, bad) then exit(bad);
  n := 0;
  if Length(a) > 1 then if not ArgNumber(a[1], s, n, bad) then exit(bad);
  sc := IntPower(10, Trunc(Abs(n)));
  if n >= 0 then Result := NumValue(Int(x * sc) / sc) else Result := NumValue(Int(x / sc) * sc);
end;

function FnFact(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue; i: Integer; f: Double;
begin
  if not Num1(a, s, x, bad) then exit(bad);
  if (x < 0) or (x > 170) then exit(ErrValueOf(ecNum));
  f := 1;
  for i := 2 to Trunc(x) do f := f * i;
  Result := NumValue(f);
end;

function FnDegrees(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not Num1(a, s, x, bad) then exit(bad);
  Result := NumValue(x * 180 / Pi);
end;

function FnRadians(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not Num1(a, s, x, bad) then exit(bad);
  Result := NumValue(x * Pi / 180);
end;

function FnLogO(const a: TNodeArray; s: TCellSource): TValue;
var x, b: Double; bad: TValue;
begin
  if not Num1(a, s, x, bad) then exit(bad);
  b := 10;
  if Length(a) > 1 then if not ArgNumber(a[1], s, b, bad) then exit(bad);
  if (x <= 0) or (b <= 0) or (b = 1) then exit(ErrValueOf(ecNum));
  Result := NumValue(Ln(x) / Ln(b));
end;

function FnXor(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc; i, n: Integer;
begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) or (Length(acc.Vals) = 0) then exit(ErrValue);
    n := 0;
    for i := 0 to High(acc.Vals) do if acc.Vals[i] <> 0 then Inc(n);
    Result := Bool(Odd(n));
  finally
    acc.Free;
  end;
end;

function FnSubstitute(const a: TNodeArray; s: TCellSource): TValue;
var
  t, f, r: string;
  bad: TValue;
  nth: Double;
  p, k, cnt: Integer;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ArgString(a[1], s, f, bad) then exit(bad);
  if not ArgString(a[2], s, r, bad) then exit(bad);
  nth := 0;
  if Length(a) > 3 then if not ArgNumber(a[3], s, nth, bad) then exit(bad);
  if f = '' then exit(StrValue(t));
  if nth = 0 then exit(StrValue(StringReplace(t, f, r, [rfReplaceAll])));
  cnt := 0;
  k := 1;
  while True do
  begin
    p := Pos(f, Copy(t, k, MaxInt));
    if p = 0 then exit(StrValue(t));
    Inc(cnt);
    if cnt = Trunc(nth) then
      exit(StrValue(Copy(t, 1, k + p - 2) + r + Copy(t, k + p - 1 + Length(f), MaxInt)));
    k := k + p - 1 + Length(f);
  end;
end;

function FnSearch(const a: TNodeArray; s: TCellSource): TValue;
var
  w, t: string;
  st: Double;
  bad: TValue;
  p: Integer;
begin
  if not ArgString(a[0], s, w, bad) then exit(bad);
  if not ArgString(a[1], s, t, bad) then exit(bad);
  st := 1;
  if Length(a) > 2 then if not ArgNumber(a[2], s, st, bad) then exit(bad);
  if (st < 1) or (st > Length(t) + 1) then exit(ErrValue);
  p := Pos(LowerCase(w), LowerCase(Copy(t, Trunc(st), MaxInt)));
  if p = 0 then exit(ErrValue);
  Result := NumValue(p + Trunc(st) - 1);
end;

function FnReplaceO(const a: TNodeArray; s: TCellSource): TValue;
var
  t, r: string;
  st, n: Double;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ArgNumber(a[1], s, st, bad) then exit(bad);
  if not ArgNumber(a[2], s, n, bad) then exit(bad);
  if not ArgString(a[3], s, r, bad) then exit(bad);
  if (st < 1) or (n < 0) then exit(ErrValue);
  Result := StrValue(Copy(t, 1, Trunc(st) - 1) + r + Copy(t, Trunc(st) + Trunc(n), MaxInt));
end;

function FnToday(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := NumValue(Int(ClockNow()));
end;

function FnWeekday(const a: TNodeArray; s: TCellSource): TValue;
var
  x, ty: Double;
  bad: TValue;
  w: Integer;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  ty := 1;
  if Length(a) > 1 then if not ArgNumber(a[1], s, ty, bad) then exit(bad);
  w := (Trunc(x) - 1) mod 7;                { 0 = Sunday }
  if w < 0 then Inc(w, 7);
  case Trunc(ty) of
    1: Result := NumValue(w + 1);
    2: Result := NumValue((w + 6) mod 7 + 1);
    3: Result := NumValue((w + 6) mod 7);
  else
    Result := ErrValueOf(ecNum);
  end;
end;

function FnTextO(const a: TNodeArray; s: TCellSource): TValue;
var v: TValue;
begin
  v := a[0].Eval(s);
  if v.Kind = vkStr then exit(v);
  Result := StrValue('');
end;

{$I uFnMore.inc}

initialization
  { the same in both languages }
  SetOFName('ABS', 'ABS');
  SetOFName('SQRT', 'SQRT');
  SetOFName('LN', 'LN');
  SetOFName('LOG', 'LOG10');
  SetOFName('PI', 'PI');
  SetOFName('SIN', 'SIN');
  SetOFName('COS', 'COS');
  SetOFName('TAN', 'TAN');
  SetOFName('ATAN', 'ATAN');
  SetOFName('ASIN', 'ASIN');
  SetOFName('ACOS', 'ACOS');
  SetOFName('ATAN2', 'ATAN2');
  SetOFName('EXP', 'EXP');
  SetOFName('RAND', 'RAND');
  SetOFName('NOW', 'NOW');
  SetOFName('TRUE', 'TRUE', True);
  SetOFName('FALSE', 'FALSE', True);
  SetOFName('ISNA', 'ISNA', True);
  SetOFName('ISERR', 'ISERR', True);
  SetOFName('ISNUMBER', 'ISNUMBER', True);
  SetOFName('ISSTRING', 'ISTEXT', True);
  SetOFName('EXACT', 'EXACT', True);
  SetOFName('LENGTH', 'LEN');
  SetOFName('REPEAT', 'REPT');
  SetOFName('UPPER', 'UPPER');
  SetOFName('LOWER', 'LOWER');
  SetOFName('PROPER', 'PROPER');
  SetOFName('TRIM', 'TRIM');
  SetOFName('CLEAN', 'CLEAN');
  SetOFName('LEFT', 'LEFT');
  SetOFName('RIGHT', 'RIGHT');
  SetOFName('SUM', 'SUM');
  SetOFName('MIN', 'MIN');
  SetOFName('MAX', 'MAX');
  SetOFName('AVG', 'AVERAGE');
  SetOFName('VAR', 'VARP');
  SetOFName('STD', 'STDEVP');
  SetOFName('SLN', 'SLN');
  SetOFName('DAY', 'DAY');
  SetOFName('MONTH', 'MONTH');
  SetOFName('YEAR', 'YEAR');
  SetOFName('HOUR', 'HOUR');
  SetOFName('MINUTE', 'MINUTE');
  SetOFName('SECOND', 'SECOND');
  SetOFName('DATE', 'DATE');
  SetOFName('TIME', 'TIME');
  { new }
  RegisterOFFunc('IF', 2, 3, @FnIfO);
  RegisterMore;
  RegisterOFFunc('AND', 1, 255, @FnAnd, True);
  RegisterOFFunc('OR', 1, 255, @FnOr, True);
  RegisterOFFunc('NOT', 1, 1, @FnNot, True);
  RegisterOFFunc('CONCATENATE', 1, 255, @FnConcatenate);
  RegisterOFFunc('ISBLANK', 1, 1, @FnIsBlank, True);
  RegisterOFFunc('ISERROR', 1, 1, @FnIsError, True);
  RegisterOFFunc('IFERROR', 2, 2, @FnIfError);
  RegisterOFFunc('PRODUCT', 1, 255, @FnProduct);
  RegisterOFFunc('COUNT', 1, 255, @FnCount);
  RegisterOFFunc('COUNTA', 1, 255, @FnCountA);
  RegisterOFFunc('POWER', 2, 2, @FnPower);
  RegisterOFFunc('INT', 1, 1, @FnIntO);
  RegisterOFFunc('MOD', 2, 2, @FnModO);
  RegisterOFFunc('ROUND', 1, 2, @FnRoundO);
  RegisterOFFunc('ROUNDUP', 1, 2, @FnRoundUp);
  RegisterOFFunc('ROUNDDOWN', 1, 2, @FnRoundDown);
  RegisterOFFunc('CHOOSE', 2, 255, @FnChooseO);
  RegisterOFFunc('MID', 3, 3, @FnMidO);
  RegisterOFFunc('FIND', 2, 3, @FnFindO);
  RegisterOFFunc('SUMIF', 2, 3, @FnSumIf);
  RegisterOFFunc('COUNTIF', 2, 2, @FnCountIf);
  RegisterOFFunc('SUMIFS', 3, 255, @FnSumIfs);
  RegisterOFFunc('COUNTIFS', 2, 254, @FnCountIfs);
  RegisterOFFunc('AVERAGEIFS', 3, 255, @FnAverageIfs);
  RegisterOFFunc('SUMPRODUCT', 1, 255, @FnSumProduct);
  RegisterOFFunc('ARRAYFORMULA', 1, 5, @FnArrayFormula);
  RegisterOFFunc('SUBTOTAL', 2, 255, @FnSubtotal);
  RegisterOFFunc('XLOOKUP', 3, 6, @FnXLookup);
  RegisterOFFunc('VLOOKUP', 3, 4, @FnVLookup);
  RegisterOFFunc('HLOOKUP', 3, 4, @FnHLookup);
  RegisterOFFunc('MATCH', 2, 3, @FnMatch);
  RegisterOFFunc('INDEX', 1, 3, @FnIndexO);
  RegisterOFFunc('ROW', 1, 1, @FnRowO);
  RegisterOFFunc('COLUMN', 1, 1, @FnColumnO);
  RegisterOFFunc('ROWS', 1, 1, @FnRowsO);
  RegisterOFFunc('COLUMNS', 1, 1, @FnColumnsO);
  RegisterOFFunc('MEDIAN', 1, 255, @FnMedian);
  RegisterOFFunc('VAR', 1, 255, @FnVarS);
  RegisterOFFunc('STDEV', 1, 255, @FnStdevS);
  RegisterOFFunc('LARGE', 2, 2, @FnLarge);
  RegisterOFFunc('SMALL', 2, 2, @FnSmall);
  RegisterOFFunc('SIGN', 1, 1, @FnSign);
  RegisterOFFunc('TRUNC', 1, 2, @FnTrunc);
  RegisterOFFunc('FACT', 1, 1, @FnFact);
  RegisterOFFunc('DEGREES', 1, 1, @FnDegrees);
  RegisterOFFunc('RADIANS', 1, 1, @FnRadians);
  RegisterOFFunc('LOG', 1, 2, @FnLogO);
  RegisterOFFunc('XOR', 1, 255, @FnXor, True);
  RegisterOFFunc('SUBSTITUTE', 3, 4, @FnSubstitute);
  RegisterOFFunc('SEARCH', 2, 3, @FnSearch);
  RegisterOFFunc('REPLACE', 4, 4, @FnReplaceO);
  RegisterOFFunc('TODAY', 0, 0, @FnToday);
  RegisterOFFunc('WEEKDAY', 1, 2, @FnWeekday);
  RegisterOFFunc('T', 1, 1, @FnTextO);
end.
