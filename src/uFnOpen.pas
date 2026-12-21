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

uses SysUtils, Math, uFormula;

type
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
end.
