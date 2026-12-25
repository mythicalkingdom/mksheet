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

uses SysUtils, Math, Classes, Generics.Collections, uFormula, uFnTime, uLimits, uNumFmt, uDates;

type
  TDoubles = array of Double;
  TCollectAcc = class(TAccumulator)
  public
    Vals: array of Double;
    Count: Integer;           { non-empty cells of any kind }
    Bad: Boolean;
    InRange: Boolean;         { the values come from cells or an array }
    TruthCounts: Boolean;     { AND, OR, XOR: truth values in cells count }
    CountsErrors: Boolean;    { COUNTA: an error is a thing to count like any other }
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
    vkNum: if not (InRange and v.IsBool and not TruthCounts) then Push(v.Num);
    vkErr, vkNA: Bad := not CountsErrors;
  end;
end;

{ numbers from the arguments: ranges and names give the numbers in their cells, a single value counts }
function Gather(const a: TNodeArray; s: TCellSource; acc: TCollectAcc): Boolean;
var
  i, r1, c1, r2, c2: Integer;
  v: TValue;
  d: Double;
begin
  Result := True;
  for i := 0 to High(a) do
  begin
    if (a[i] is TNode) and RectOf(a[i], s, r1, c1, r2, c2) and not ((r1 = r2) and (c1 = c2) and False) then
    begin
      acc.InRange := True;
      s.Accumulate(r1, c1, r2, c2, acc);
      acc.InRange := False;
    end
    else
    begin
      v := a[i].Eval(s);
      { written into the formula itself, "3" is a number }
      if acc.TruthCounts and (FormulaDialect = fdOpen) and (v.Kind = vkStr) then
      begin
        { AND, OR: the words TRUE and FALSE; other text is passed over }
        if SameText(v.Str, 'TRUE') then v := NumValue(1)
        else if SameText(v.Str, 'FALSE') then v := NumValue(0)
        else continue;
      end
      else if (v.Kind = vkStr) and TextNumber(v.Str, d) then v := NumValue(d);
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
  bad, v: TValue;
begin
  v := a[0].Eval(s);
  if (v.Kind = vkStr) and (SameText(v.Str, 'TRUE') or SameText(v.Str, 'FALSE')) then c := Ord(SameText(v.Str, 'TRUE'))
  else if not ArgNumber(a[0], s, c, bad) then exit(bad);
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
  acc.TruthCounts := True;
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
  acc.TruthCounts := True;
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
      vkNum: if v.IsBool then t := t + UpperCase(BoolToStr(v.Num <> 0, 'TRUE', 'FALSE')) else if not v.IsEmpty then t := t + NumToText(v.Num);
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
  acc.CountsErrors := FormulaDialect = fdOpen;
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
  if Abs(x / y) >= 1.125E12 then exit(ErrValueOf(ecNum));           { Excel gives up past this }
  Result := NumValue(x - y * Int(x / y) + y * Ord((x - y * Int(x / y) <> 0) and ((x < 0) <> (y < 0))));
end;

{ a number as far as it is shown and compared: 15 significant digits }
function Digits15(d: Double): Double;
begin
  if (Frac(d) = 0) and (Abs(d) < 1E15) then exit(d);
  Result := StrToFloat(FloatToStrF(d, ffExponent, 15, 4));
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
  { the digit that decides is taken from the number as it is shown, to 15 digits: 1.005 rounds to 1.01 although it is
    held a hair below, and 4.35 rounded down to 2 places stays 4.35 }
  if v < 1E15 then v := Digits15(v);
  case mode of
    0: v := Int(v + 0.5);                      { half away from zero }
    1: if Frac(v) > 0 then v := Int(v) + 1;    { up: away from zero }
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
  { places are counted in characters, as LEN counts them, not in the bytes the text is stored in }
  Result := StrValue(UTF8Encode(Copy(UTF8Decode(t), Trunc(Min(st, MaxInt div 2)), Trunc(Min(n, MaxInt div 2)))));
end;

{ FIND(what; text; start): 1-based position, an error if not found }
function FnFindO(const a: TNodeArray; s: TCellSource): TValue;
var
  w, t: string;
  u: UnicodeString;
  st: Double;
  bad: TValue;
  p: Integer;
begin
  if not ArgString(a[0], s, w, bad) then exit(bad);
  if not ArgString(a[1], s, t, bad) then exit(bad);
  st := 1;
  if Length(a) > 2 then
    if not ArgNumber(a[2], s, st, bad) then exit(bad);
  u := UTF8Decode(t);
  if (st < 1) or (st > Length(u) + 1) then exit(ErrValue);
  if w = '' then exit(NumValue(Trunc(st)));
  p := Pos(UTF8Decode(w), u, Trunc(st));
  if p = 0 then exit(ErrValue);
  Result := NumValue(p);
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

{ Excel's wildcards, ignoring case: * any run of characters, ? any one, ~ takes the next one as it is }
function HasWild(const s: string): Boolean;
begin
  Result := (Pos('*', s) > 0) or (Pos('?', s) > 0) or (Pos('~', s) > 0);
end;

function ExcelWild(const pat, s: UnicodeString): Boolean;
var
  p, i, star, mark: Integer;
  literal: Boolean;
begin
  p := 1; i := 1; star := 0; mark := 0;
  while i <= Length(s) do
  begin
    literal := (p < Length(pat)) and (pat[p] = '~');
    if literal and (pat[p + 1] = s[i]) then begin Inc(p, 2); Inc(i); end
    else if not literal and (p <= Length(pat)) and (pat[p] = '*') then begin star := p; mark := i; Inc(p); end
    else if not literal and (p <= Length(pat)) and ((pat[p] = '?') or (pat[p] = s[i])) then begin Inc(p); Inc(i); end
    else if star > 0 then begin p := star + 1; Inc(mark); i := mark; end
    else exit(False);
  end;
  while (p <= Length(pat)) and (pat[p] = '*') do Inc(p);
  Result := p > Length(pat);
end;

function WildText(const pattern, text: string): Boolean;
begin
  Result := ExcelWild(UTF8Decode(AnsiLowerCase(pattern)), UTF8Decode(AnsiLowerCase(text)));
end;

{ criteria for SUMIF and COUNTIF: 5, ">5", "<>x", "=abc", "ab*".  What a criterion asks is read once (ReadCriterion) and
  then asked of each cell (Fits): a condition is put to whole columns, and reading "Y" as a possible number, date or time
  for every cell took longer than all the rest }
type
  TCriterion = record
    Kind: (ckNumber, ckNever, ckNothing, ckEmpty, ckTruth, ckValue, ckText);
    Op, Rest: string;
    X: Double;
    Wild: Boolean;
    Pattern: UnicodeString;       { the pattern of wildcards, in small letters }
  end;

procedure ReadCriterion(const crit: TValue; out q: TCriterion);
var
  rest, op: string;
begin
  q.X := 0;
  q.Wild := False;
  if crit.Kind = vkNum then
  begin
    q.Kind := ckNumber;
    q.X := crit.Num;
    exit;
  end;
  if crit.Kind <> vkStr then begin q.Kind := ckNever; exit; end;
  rest := crit.Str;
  op := '=';
  if Copy(rest, 1, 2) = '<>' then begin op := '<>'; Delete(rest, 1, 2); end
  else if Copy(rest, 1, 2) = '<=' then begin op := '<='; Delete(rest, 1, 2); end
  else if Copy(rest, 1, 2) = '>=' then begin op := '>='; Delete(rest, 1, 2); end
  else if (rest <> '') and (rest[1] in ['<', '>', '=']) then begin op := rest[1]; Delete(rest, 1, 1); end;
  q.Op := op;
  q.Rest := rest;
  { nothing to compare with: "" and "=" are the empty cells, "<>" the others }
  if (rest = '') and (FormulaDialect = fdOpen) and (crit.Str <> '') then q.Kind := ckNothing
  else if (rest = '') and ((op = '=') or (op = '<>')) then q.Kind := ckEmpty
  { TRUE and FALSE are asked of truth values only }
  else if (FormulaDialect = fdOpen) and (SameText(rest, 'TRUE') or SameText(rest, 'FALSE')) then
  begin
    q.Kind := ckTruth;
    q.X := Ord(SameText(rest, 'TRUE'));
  end
  else if TextNumber(rest, q.X) then q.Kind := ckValue
  else
  begin
    q.Kind := ckText;
    q.Wild := HasWild(rest) and ((op = '=') or (op = '<>'));
    if q.Wild then q.Pattern := UTF8Decode(AnsiLowerCase(rest));
  end;
end;

function Fits(const v: TValue; const q: TCriterion): Boolean;
var
  x, y: Double;
  cmp: Integer;
begin
  x := q.X;
  case q.Kind of
    ckNumber:
      exit(((v.Kind = vkNum) and not v.IsEmpty and (Digits15(v.Num) = Digits15(x))) or
        { a number typed as text is found too }
        ((v.Kind = vkStr) and IsNumberLiteral(v.Str, y) and (y = x)));
    ckNever: exit(False);
    ckNothing:
      begin
        { "=" is the cells with nothing at all, "<>" all the others; other signs alone match nothing }
        if q.Op = '=' then exit(v.IsEmpty);
        exit((q.Op = '<>') and not v.IsEmpty);
      end;
    ckEmpty: exit((v.IsEmpty or ((v.Kind = vkStr) and (v.Str = ''))) = (q.Op = '='));
    ckTruth:
      begin
        if (v.Kind <> vkNum) or not v.IsBool then exit(q.Op = '<>');
        if v.Num < x then cmp := -1 else if v.Num > x then cmp := 1 else cmp := 0;
      end;
    ckValue:
      begin
        if (v.Kind = vkStr) and ((q.Op = '=') or (q.Op = '<>')) and TextNumber(v.Str, y) then exit((y = x) = (q.Op = '='));
        if (v.Kind <> vkNum) or v.IsEmpty then exit(q.Op = '<>');
        if Digits15(v.Num) = Digits15(x) then cmp := 0 else if v.Num < x then cmp := -1 else cmp := 1;
      end;
  else
    begin
      if v.Kind <> vkStr then exit(q.Op = '<>');
      if q.Wild then exit(ExcelWild(q.Pattern, UTF8Decode(AnsiLowerCase(v.Str))) = (q.Op = '='));
      cmp := CompareText(v.Str, q.Rest);
    end;
  end;
  if q.Op = '=' then Result := cmp = 0
  else if q.Op = '<>' then Result := cmp <> 0
  else if q.Op = '<' then Result := cmp < 0
  else if q.Op = '>' then Result := cmp > 0
  else if q.Op = '<=' then Result := cmp <= 0
  else Result := cmp >= 0;
end;

function Matches(const v: TValue; const crit: TValue): Boolean;
var
  q: TCriterion;
begin
  ReadCriterion(crit, q);
  Result := Fits(v, q);
end;

{ the size of a range as ReadTable would give it, without reading it; the source is left looking at its sheet }
function Measure(node: TNode; s: TCellSource; out t: TTable): Boolean;
var
  r1, c1, r2, c2: Integer;
begin
  Result := RectOf(node, s, r1, c1, r2, c2);
  if not Result then exit;
  t.FullRows := r2 - r1 + 1;
  t.FullCols := c2 - c1 + 1;
  ClipLines(s, r1, c1, r2, c2);
  t.R1 := r1; t.C1 := c1;
  t.Rows := r2 - r1 + 1;
  t.Cols := c2 - c1 + 1;
end;

type
  TRowList = specialize TList<Integer>;
  TTextRows = specialize TDictionary<string, TRowList>;
  TNumberRows = specialize TDictionary<Double, TRowList>;

  { a range as it was read, with - once a condition has asked - where each text and each number is in it }
  TKeptRange = class
    V: array of TValue;           { row by row }
    Texts: TTextRows;
    Numbers: TNumberRows;
    destructor Destroy; override;
    procedure Index;
  end;

destructor TKeptRange.Destroy;
var
  l: TRowList;
begin
  if Texts <> nil then
    for l in Texts.Values do l.Free;
  if Numbers <> nil then
    for l in Numbers.Values do l.Free;
  Texts.Free;
  Numbers.Free;
  inherited Destroy;
end;

{ every cell a condition "equals this text" or "equals this number" could take is in the list of that text or number }
procedure TKeptRange.Index;
var
  i: Integer;
  x: Double;
  l: TRowList;
  u: string;

  procedure Number(d: Double);
  begin
    if d = 0 then d := 0;       { (-0 and 0 are the same number) }
    d := Digits15(d);
    if not Numbers.TryGetValue(d, l) then
    begin
      l := TRowList.Create;
      Numbers.Add(d, l);
    end;
    if (l.Count = 0) or (l[l.Count - 1] <> i) then l.Add(i);
  end;

begin
  if Texts <> nil then exit;
  Texts := TTextRows.Create;
  Numbers := TNumberRows.Create;
  for i := 0 to High(V) do
    if V[i].Kind = vkStr then
    begin
      u := UpperCase(V[i].Str);       { as CompareText sees it }
      if not Texts.TryGetValue(u, l) then
      begin
        l := TRowList.Create;
        Texts.Add(u, l);
      end;
      l.Add(i);
      if IsNumberLiteral(V[i].Str, x) then Number(x);
      if TextNumber(V[i].Str, x) then Number(x);
    end
    else if (V[i].Kind = vkNum) and not V[i].IsEmpty then Number(V[i].Num);
end;

{ the range as kept from an earlier formula, or read now and kept; nil: read it cell by cell }
function KeptRange(node: TNode; s: TCellSource; const t: TTable): TKeptRange;
const
  Worth = 16;                   { cells: a smaller range is quicker to read than to look up }
var
  key: string;
  i: Integer;
begin
  Result := nil;
  if not s.Steady or (s.Active < 0) or not IsPlainRange(node) or (Int64(t.Rows) * t.Cols < Worth) then exit;
  key := Format('%d:%d:%d:%d:%d', [s.SheetKey, t.R1, t.C1, t.Rows, t.Cols]);
  Result := TKeptRange(s.Remembered(key));
  if Result <> nil then exit;
  Result := TKeptRange.Create;
  SetLength(Result.V, t.Rows * t.Cols);
  for i := 0 to High(Result.V) do Result.V[i] := s.CellValue(t.R1 + i div t.Cols, t.C1 + i mod t.Cols);
  if not s.Remember(key, Result) then FreeAndNil(Result);
end;

{ the cells that could meet a condition of equality, from the index; False: the condition is of another kind }
function Candidates(k: TKeptRange; const q: TCriterion; out rows: TRowList): Boolean;
begin
  rows := nil;
  Result := False;
  if (q.Kind = ckText) and (q.Op = '=') and not q.Wild then
  begin
    k.Index;
    if not k.Texts.TryGetValue(UpperCase(q.Rest), rows) then rows := nil;
    Result := True;
  end
  else if (q.Kind = ckNumber) or ((q.Kind = ckValue) and (q.Op = '=')) then
  begin
    k.Index;
    if q.X = 0 then
    begin
      if not k.Numbers.TryGetValue(0.0, rows) then rows := nil;
    end
    else if not k.Numbers.TryGetValue(Digits15(q.X), rows) then rows := nil;
    Result := True;
  end;
end;

{ does a cell meet a criterion; an error as criterion asks for the cells with that error }
function Wanted(const v, crit: TValue): Boolean;
begin
  if crit.Kind in [vkErr, vkNA] then
    Result := (v.Kind = crit.Kind) and ((crit.Kind = vkNA) or (v.ErrCode = crit.ErrCode))
  else
    Result := Matches(v, crit);
end;

{ Wanted, with the criterion read beforehand }
function Meets(const v, crit: TValue; const q: TCriterion): Boolean;
begin
  if crit.Kind in [vkErr, vkNA] then Result := Wanted(v, crit) else Result := Fits(v, q);
end;

{ the cells to add up: as many as are looked at, from the top left of what was given, as Excel takes them }
function ReadBeside(node: TNode; s: TCellSource; const like: TTable; out u: TTable): Boolean;
var
  r1, c1, r2, c2, r, c: Integer;
begin
  Result := RectOf(node, s, r1, c1, r2, c2);
  if not Result then exit;
  u := like;
  u.R1 := r1; u.C1 := c1;
  SetLength(u.V, 0);
  SetLength(u.V, like.Rows * like.Cols);
  for r := 0 to like.Rows - 1 do
    for c := 0 to like.Cols - 1 do
      if (r1 + r <= MaxRow) and (c1 + c <= MaxCol) then u.V[r * like.Cols + c] := s.CellValue(r1 + r, c1 + c);
end;

function FnSumIf(const a: TNodeArray; s: TCellSource): TValue;
var
  t, u: TTable;
  crit: TValue;
  q: TCriterion;
  i: Integer;
  sum: Double;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  crit := a[1].Eval(s);
  u := t;
  if Length(a) > 2 then
    if not ReadBeside(a[2], s, t, u) then exit(ErrValue);
  sum := 0;
  ReadCriterion(crit, q);
  for i := 0 to High(t.V) do
    if Meets(t.V[i], crit, q) and (i < Length(u.V)) and (u.V[i].Kind = vkNum) then sum := sum + u.V[i].Num;
  Result := NumValue(sum);
end;

function FnCountIf(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  crit: TValue;
  q: TCriterion;
  i, n: Integer;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  crit := a[1].Eval(s);
  n := 0;
  if crit.Kind in [vkErr, vkNA] then
  begin
    { an error asked for counts the cells with that error }
    for i := 0 to High(t.V) do
      if (t.V[i].Kind = crit.Kind) and ((crit.Kind = vkNA) or (t.V[i].ErrCode = crit.ErrCode)) then Inc(n);
    exit(NumValue(n));
  end;
  ReadCriterion(crit, q);
  for i := 0 to High(t.V) do if Fits(t.V[i], q) then Inc(n);
  if Matches(EmptyValue, crit) then
    Result := NumValue(n + Int64(t.FullRows) * t.FullCols - Length(t.V))
  else
    Result := NumValue(n);
end;

{ SUMIFS, COUNTIFS and AVERAGEIFS: from argument "first" on, ranges and conditions in pairs.  keep[i]: cell i of a range
  of this size meets them all.  A cell an earlier condition has ruled out is not read again. }
function MeetsAll(const a: TNodeArray; s: TCellSource; first, rows, cols: Integer; var keep: array of Boolean;
                  out bad: TValue): Boolean;
type
  TPair = record
    Q: TCriterion;
    At: TTable;                 { where the range is (its values are not read into it) }
    Sheet: Integer;             { what the source has to look at to read it }
    Kept: TKeptRange;
  end;
var
  pairs: array of TPair;
  i, j, n, best, fewest, count: Integer;
  crit: TValue;
  few, found: TRowList;
  indexed: Boolean;

  function Meets(p, i: Integer): Boolean;
  begin
    with pairs[p] do
      if Kept <> nil then Result := Fits(Kept.V[i], Q)
      else
      begin
        s.Active := Sheet;
        Result := Fits(s.CellValue(At.R1 + i div At.Cols, At.C1 + i mod At.Cols), Q);
      end;
  end;

begin
  Result := False;
  bad := ErrValue;
  if Odd(Length(a) - first) then exit;
  n := (Length(a) - first) div 2;
  SetLength(pairs, n);
  for j := 0 to n - 1 do
  begin
    crit := a[first + 2 * j + 1].Eval(s);
    if not Measure(a[first + 2 * j], s, pairs[j].At) then exit;
    if (pairs[j].At.Rows <> rows) or (pairs[j].At.Cols <> cols) then exit;
    if crit.Kind = vkErr then begin bad := crit; exit; end;
    ReadCriterion(crit, pairs[j].Q);
    pairs[j].Sheet := s.Active;
    pairs[j].Kept := KeptRange(a[first + 2 * j], s, pairs[j].At);
  end;
  { the condition of equality that fewest cells could meet says which to look at }
  best := -1;
  few := nil;
  fewest := MaxInt;
  for j := 0 to n - 1 do
    if (pairs[j].Kept <> nil) and Candidates(pairs[j].Kept, pairs[j].Q, found) then
    begin
      if found = nil then count := 0 else count := found.Count;
      if count < fewest then begin best := j; fewest := count; few := found; end;
    end;
  indexed := best >= 0;
  for i := 0 to High(keep) do keep[i] := not indexed;
  if few <> nil then
    for i := 0 to few.Count - 1 do keep[few[i]] := True;
  for j := 0 to n - 1 do
    for i := 0 to High(keep) do
      if keep[i] and not Meets(j, i) then keep[i] := False;
  Result := True;
end;

function SumIfsOrAverage(const a: TNodeArray; s: TCellSource; average: Boolean): TValue;
var
  t: TTable;
  keep: array of Boolean;
  i, n: Integer;
  sum: Double;
  v, bad: TValue;
begin
  if not Measure(a[0], s, t) then exit(ErrValue);
  SetLength(keep, t.Rows * t.Cols);
  if not MeetsAll(a, s, 1, t.Rows, t.Cols, keep, bad) then exit(bad);
  if not Measure(a[0], s, t) then exit(ErrValue);       { (the conditions may have looked at other sheets) }
  sum := 0;
  n := 0;
  for i := 0 to High(keep) do
    if keep[i] then
    begin
      v := s.CellValue(t.R1 + i div t.Cols, t.C1 + i mod t.Cols);
      if v.Kind = vkErr then exit(v);
      if (v.Kind = vkNum) and not v.IsEmpty then begin sum := sum + v.Num; Inc(n); end;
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
  if not Measure(a[0], s, t) then exit(ErrValue);
  SetLength(keep, t.Rows * t.Cols);
  if not MeetsAll(a, s, 0, t.Rows, t.Cols, keep, bad) then exit(bad);
  n := 0;
  for i := 0 to High(keep) do if keep[i] then Inc(n);
  { beyond what is used every cell is empty: counted when every condition takes an empty cell }
  i := 1;
  while (i < Length(a)) and Matches(EmptyValue, a[i].Eval(s)) do Inc(i, 2);
  if i >= Length(a) then
    Result := NumValue(n + Int64(t.FullRows) * t.FullCols - Length(keep))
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
  block: TArrayValues;
begin
  row := 0;
  col := 0;
  if Length(a) = 5 then
  begin
    v := a[3].Eval(s); if v.Kind = vkNum then row := Trunc(v.Num);
    v := a[4].Eval(s); if v.Kind = vkNum then col := Trunc(v.Num);
  end;
  if (Length(a) = 5) and GivesBlock(a[0]) then
  begin
    wasArray := s.ArrayMode;
    s.ArrayMode := True;
    s.Capture := True;
    s.CapturedOk := False;
    Result := a[0].Eval(s);
    s.Capture := False;
    s.ArrayMode := wasArray;
    if s.CapturedOk then
    begin
      s.CapturedOk := False;
      block := s.Captured;
      { a single row or column of a result is repeated down or along the cells it was entered in }
      if block.Rows = 1 then row := 0;
      if block.Cols = 1 then col := 0;
      if (row >= block.Rows) or (col >= block.Cols) then exit(NAValue);
      exit(block.V[row * block.Cols + col]);
    end;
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

{ SPILLFORMULA(expression) and SPILLFORMULA(expression; rows; columns; row; column): like ARRAYFORMULA, for a block that
  is made again when the result changes size.  Rows of 0: something is in the way of it }
function FnSpillFormula(const a: TNodeArray; s: TCellSource): TValue;
var
  row, col, wasWant: Integer;
  wasArray: Boolean;
  v: TValue;
  key: string;
  block: TArrayValues;
  function Element: TValue;
  begin
    if (block.Rows = 1) and (block.Cols = 1) then Result := block.V[0]
    else if (row >= block.Rows) or (col >= block.Cols) then Result := NAValue
    else Result := block.V[row * block.Cols + col];
    if Result.IsEmpty then Result := NumValue(0);
  end;
begin
  SpillSeen := True;
  row := 0;
  col := 0;
  if Length(a) = 5 then
  begin
    v := a[1].Eval(s);
    if (v.Kind = vkNum) and (v.Num = 0) then exit(ErrValueOf(ecSpill));
    v := a[3].Eval(s); if v.Kind = vkNum then row := Trunc(v.Num);
    v := a[4].Eval(s); if v.Kind = vkNum then col := Trunc(v.Num);
  end;
  if not GivesBlock(a[0]) then exit(FnArrayFormula(a, s));
  { the whole block is worked out once for all its cells }
  key := IntToStr(s.AtRow - row) + ',' + IntToStr(s.AtCol - col) + ' ' + a[0].ToText;
  if s.SpillGet(key, block) then exit(Element);
  wasArray := s.ArrayMode; wasWant := s.WantDepth;
  s.ArrayMode := False;
  s.GotOk := False;
  s.WantDepth := s.Depth + 1;
  Result := a[0].Eval(s);
  s.ArrayMode := wasArray; s.WantDepth := wasWant;
  if not s.GotOk then
  begin
    if (row > 0) or (col > 0) then Result := NAValue;
    exit;
  end;
  s.GotOk := False;
  block := s.Got;
  s.SpillPut(key, block);
  Result := Element;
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
  i, lo, hi, mid, m: Integer;
  wild: Boolean;

  function Alike(k: Integer): Boolean;
  begin
    Result := not v[first + k * step].IsEmpty and (v[first + k * step].Kind = key.Kind);
  end;

begin
  Result := -1;
  if sorted then
  begin
    { by halving over every place, as Excel does.  Only entries of the key's own kind are compared: from a middle
      one that is not, the next that is stands in, and with none the search goes on below the middle }
    lo := 0;
    hi := n - 1;
    while lo <= hi do
    begin
      mid := (lo + hi) div 2;
      m := mid;
      while (m <= hi) and not Alike(m) do Inc(m);
      if m > hi then hi := mid - 1
      else if Less(key, v[first + m * step]) then hi := mid - 1
      else
      begin
        Result := m;
        if not Less(v[first + m * step], key) then
        begin
          { met it: the last of the run of equals, and no more halving (whatever lies further on) }
          while (Result + 1 < n) and Alike(Result + 1) and not Less(key, v[first + (Result + 1) * step]) and
            not Less(v[first + (Result + 1) * step], key) do Inc(Result);
          break;
        end;
        lo := m + 1;
      end;
    end;
  end
  else
  begin
    wild := (key.Kind = vkStr) and HasWild(key.Str);       { (asked once, not at every cell) }
    for i := 0 to n - 1 do
      if wild then
      begin
        { MATCH, VLOOKUP and HLOOKUP looking for an exact match take wildcards }
        if (v[first + i * step].Kind = vkStr) and not v[first + i * step].IsEmpty and WildText(key.Str, v[first + i * step].Str) then exit(i);
      end
      { (an empty cell is not the 0 that an empty key stands for) }
      else if not ((FormulaDialect = fdOpen) and v[first + i * step].IsEmpty) and SameValue(v[first + i * step], key) then exit(i);
  end;
end;

{ FindIn for an exact match in a range that is kept: from the index, where the key is a plain text or a number }
function FindKept(k: TKeptRange; const key: TValue): Integer;
var
  rows: TRowList;
  i: Integer;
begin
  if not ((key.Kind = vkNum) or ((key.Kind = vkStr) and not HasWild(key.Str))) then
    exit(FindIn(k.V, 0, 1, Length(k.V), key, False));
  k.Index;
  Result := -1;
  if key.Kind = vkStr then
  begin
    if not k.Texts.TryGetValue(UpperCase(key.Str), rows) then exit;
  end
  else if key.Num = 0 then
  begin
    if not k.Numbers.TryGetValue(0.0, rows) then exit;
  end
  else if not k.Numbers.TryGetValue(Digits15(key.Num), rows) then exit;
  { (the list of a number also has the texts that read as it, which do not match here) }
  for i := 0 to rows.Count - 1 do
    if SameValue(k.V[rows[i]], key) then exit(rows[i]);
end;

function Lookup(const a: TNodeArray; s: TCellSource; vertical: Boolean): TValue;
var
  t: TTable;
  key, v: TValue;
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
    v := a[3].Eval(s);
    if (FormulaDialect = fdOpen) and (v.Kind = vkStr) and (SameText(v.Str, 'TRUE') or SameText(v.Str, 'FALSE')) then
      sorted := SameText(v.Str, 'TRUE')
    else if (FormulaDialect = fdOpen) and (v.Kind = vkStr) then exit(ErrValue)
    else
    begin
      if not ArgNumber(a[3], s, z, bad) then exit(bad);
      sorted := z <> 0;
    end;
  end;
  { an empty cell looked for is 0 }
  if key.IsEmpty and (FormulaDialect = fdOpen) then key := NumValue(0);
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
  kept: TKeptRange;
  key: TValue;
  ty: Double;
  bad: TValue;
  p, i: Integer;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  if key.IsEmpty and (FormulaDialect = fdOpen) then key := NumValue(0);
  { (a lookup column is read once for all the formulas that search it, when it is certain to stay as it is) }
  if not Measure(a[1], s, t) then exit(ErrValue);
  kept := KeptRange(a[1], s, t);
  if kept <> nil then t.V := kept.V                 { (shared, and only looked through) }
  else if not ReadTable(a[1], s, t) then exit(ErrValue);
  ty := 1;
  if Length(a) > 2 then
    if not ArgNumber(a[2], s, ty, bad) then exit(bad);
  if (t.Rows <> 1) and (t.Cols <> 1) then exit(NAValue);
  if (ty = 0) and (kept <> nil) then p := FindKept(kept, key)
  else if ty = 0 then p := FindIn(t.V, 0, 1, Length(t.V), key, False)
  else if ty > 0 then p := FindIn(t.V, 0, 1, Length(t.V), key, True)
  else
  begin
    { a list going down: the first equal one, else the last that is larger; values of another kind are passed over }
    p := -1;
    for i := 0 to High(t.V) do
    begin
      if t.V[i].IsEmpty or (t.V[i].Kind <> key.Kind) then continue;
      if SameValue(t.V[i], key) then begin p := i; break; end;
      if Less(t.V[i], key) then break;
      p := i;
    end;
  end;
  if p < 0 then exit(NAValue);
  Result := NumValue(p + 1);
end;

{ INDEX(range; row; column) from 1; 0 or none: the whole row/column is not supported }
{ INDEX of cells gives cells, so that a whole row or column (asked for with 0) can be added up }
function RefIndex(const a: TNodeArray; s: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
var
  r, c: Double;
  bad: TValue;
  br1, bc1, br2, bc2, sheet, rows, cols: Integer;
begin
  Result := False;
  r1 := 0; c1 := 0; r2 := 0; c2 := 0;
  r := 1; c := 1;
  if Length(a) > 1 then if not ArgNumber(a[1], s, r, bad) then exit;
  if Length(a) > 2 then if not ArgNumber(a[2], s, c, bad) then exit;
  s.Active := 0;
  if not RectOf(a[0], s, br1, bc1, br2, bc2) then exit;
  sheet := s.Active;
  rows := br2 - br1 + 1;
  cols := bc2 - bc1 + 1;
  if (rows = 1) and (Length(a) = 2) then begin c := r; r := 1; end;
  if (r < 0) or (c < 0) or (r >= rows + 1) or (c >= cols + 1) then exit;
  r1 := br1; r2 := br2; c1 := bc1; c2 := bc2;
  if Trunc(r) > 0 then begin r1 := br1 + Trunc(r) - 1; r2 := r1; end;
  if Trunc(c) > 0 then begin c1 := bc1 + Trunc(c) - 1; c2 := c1; end;
  s.Active := sheet;
  Result := True;
end;

function FnIndexO(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  r, c: Double;
  bad: TValue;
  r1, c1, r2, c2, sheet: Integer;
begin
  { one value is wanted: the range is measured here and only that cell read }
  if not Measure(a[0], s, t) then exit(ErrValue);
  sheet := s.Active;
  r := 1; c := 1;
  if Length(a) > 1 then if not ArgNumber(a[1], s, r, bad) then exit(bad);
  if Length(a) > 2 then if not ArgNumber(a[2], s, c, bad) then exit(bad);
  if t.Rows = 1 then
    if Length(a) = 2 then begin c := r; r := 1; end;
  if (r < 0) or (c < 0) or (r >= t.FullRows + 1) or (c >= t.FullCols + 1) then exit(ErrValueOf(ecRef));
  { one number does not say where in a block of rows and columns }
  if (FormulaDialect = fdOpen) and (Length(a) = 2) and (t.FullRows > 1) and (t.FullCols > 1) then exit(ErrValueOf(ecRef));
  { an array written out stands in no row or column of the sheet: its first }
  if sheet < 0 then begin if Trunc(r) = 0 then r := 1; if Trunc(c) = 0 then c := 1; end;
  { all of a row or column, where one value is wanted: the one in the formula's own column or row, or the only one }
  if Trunc(r) = 0 then
    if t.FullRows = 1 then r := 1
    else if RectOf(a[0], s, r1, c1, r2, c2) and (s.AtRow >= r1) and (s.AtRow <= r2) then r := s.AtRow - r1 + 1
    else exit(ErrValue);
  if Trunc(c) = 0 then
    if t.FullCols = 1 then c := 1
    else if RectOf(a[0], s, r1, c1, r2, c2) and (s.AtCol >= c1) and (s.AtCol <= c2) then c := s.AtCol - c1 + 1
    else exit(ErrValue);
  if (Trunc(r) > t.Rows) or (Trunc(c) > t.Cols) then exit(NumValue(0));
  s.Active := sheet;                                 { (the arguments may have looked at other sheets) }
  Result := s.CellValue(t.R1 + Trunc(r) - 1, t.C1 + Trunc(c) - 1);
  if Result.IsEmpty then Result := NumValue(0);
end;

function FnRowO(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2, i: Integer;
begin
  if (Length(a) = 0) or IsOmitted(a[0]) then exit(NumValue(s.AtRow));
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  { in an array formula, every one of them in turn }
  if s.ArrayMode and (r2 > r1) then
  begin
    i := s.ArrRow;
    if s.ArrRows <= 1 then
    begin
      if r2 - r1 + 1 > s.ArrRows then s.ArrRows := r2 - r1 + 1;
    end;
    if i > r2 - r1 then exit(NAValue);
    exit(NumValue(r1 + i));
  end;
  Result := NumValue(r1);
end;

function FnColumnO(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2, i: Integer;
begin
  if (Length(a) = 0) or IsOmitted(a[0]) then exit(NumValue(s.AtCol));
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  { in an array formula, every one of them in turn }
  if s.ArrayMode and (c2 > c1) then
  begin
    i := s.ArrCol;
    if s.ArrCols <= 1 then
    begin
      if c2 - c1 + 1 > s.ArrCols then s.ArrCols := c2 - c1 + 1;
    end;
    if i > c2 - c1 then exit(NAValue);
    exit(NumValue(c1 + i));
  end;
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
  acc.TruthCounts := True;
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
  if Length(a) > 3 then
  begin
    if not ArgNumber(a[3], s, nth, bad) then exit(bad);
    if (nth < 1) and (FormulaDialect = fdOpen) then exit(ErrValue);
  end;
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
  u: UnicodeString;
  st: Double;
  bad: TValue;
  p: Integer;
begin
  if not ArgString(a[0], s, w, bad) then exit(bad);
  if not ArgString(a[1], s, t, bad) then exit(bad);
  st := 1;
  if Length(a) > 2 then if not ArgNumber(a[2], s, st, bad) then exit(bad);
  u := UTF8Decode(t);
  if (st < 1) or (st > Length(u) + 1) then exit(ErrValue);
  if w = '' then exit(NumValue(Trunc(st)));
  p := Pos(UnicodeLowerCase(UTF8Decode(w)), UnicodeLowerCase(u), Trunc(st));
  if p = 0 then exit(ErrValue);
  Result := NumValue(p);
end;

function FnReplaceO(const a: TNodeArray; s: TCellSource): TValue;
var
  t, r: string;
  u: UnicodeString;
  st, n: Double;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ArgNumber(a[1], s, st, bad) then exit(bad);
  if not ArgNumber(a[2], s, n, bad) then exit(bad);
  if not ArgString(a[3], s, r, bad) then exit(bad);
  if (st < 1) or (n < 0) then exit(ErrValue);
  u := UTF8Decode(t);
  st := Min(st, Length(u) + 1);
  n := Min(n, Length(u));
  Result := StrValue(UTF8Encode(Copy(u, 1, Trunc(st) - 1) + UTF8Decode(r) + Copy(u, Trunc(st) + Trunc(n), MaxInt)));
end;

function FnToday(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := NumValue(Int(ClockNow()) - DateShift);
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
  w := (Trunc(x) + DateShift - 1) mod 7;    { 0 = Sunday }
  if w < 0 then Inc(w, 7);
  case Trunc(ty) of
    1: Result := NumValue(w + 1);
    2: Result := NumValue((w + 6) mod 7 + 1);
    3: Result := NumValue((w + 6) mod 7);
    11..17: Result := NumValue((w - (Trunc(ty) - 10) mod 7 + 7) mod 7 + 1);    { 11 counts from Monday, 17 from Sunday }
  else
    Result := ErrValueOf(ecNum);
  end;
end;

function FnTextO(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
  r1, c1, r2, c2: Integer;
begin
  if RectOf(a[0], s, r1, c1, r2, c2) then v := s.CellValue(r1, c1) else v := a[0].Eval(s);
  if v.Kind in [vkStr, vkErr, vkNA] then exit(v);
  Result := StrValue('');
end;

{$I uFnMore.inc}

{ ------------------------------------------------------------------ more of Excel's functions }

type
  TValues = array of TValue;

function FnAverageIf(const a: TNodeArray; s: TCellSource): TValue;
var
  t, u: TTable;
  crit: TValue;
  q: TCriterion;
  i, n: Integer;
  sum: Double;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  crit := a[1].Eval(s);
  u := t;
  if Length(a) > 2 then
    if not ReadBeside(a[2], s, t, u) then exit(ErrValue);
  sum := 0;
  n := 0;
  ReadCriterion(crit, q);
  for i := 0 to High(t.V) do
    if Meets(t.V[i], crit, q) and (i < Length(u.V)) and (u.V[i].Kind = vkNum) and not u.V[i].IsEmpty then
    begin
      sum := sum + u.V[i].Num;
      Inc(n);
    end;
  if n = 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(sum / n);
end;

{ LOOKUP(value; vector; result) or LOOKUP(value; block): the last entry that is not greater, in values sorted upwards }
function FnLookup(const a: TNodeArray; s: TCellSource): TValue;
var
  t, u: TTable;
  key: TValue;
  p, n: Integer;
  look, res: TValues;
  i: Integer;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  if not ReadTable(a[1], s, t) then
  begin
    { one value is a list of one }
    t.Rows := 1; t.Cols := 1;
    SetLength(t.V, 1);
    t.V[0] := a[1].Eval(s);
    if t.V[0].Kind in [vkErr, vkNA] then exit(t.V[0]);
  end;
  u := t;
  if Length(a) > 2 then
  begin
    if not ReadTable(a[2], s, u) then
    begin
      u.Rows := 1; u.Cols := 1;
      SetLength(u.V, 1);
      u.V[0] := a[2].Eval(s);
    end;
    { the answers have to be in one row or one column }
    if (u.Rows > 1) and (u.Cols > 1) then exit(NAValue);
  end;
  if (t.Rows = 1) or (t.Cols = 1) then
  begin
    look := t.V;
    res := u.V;
  end
  else if Length(a) > 2 then
  begin
    { a block to search: its first row or column, whichever side is longer; the answer from the list given }
    if t.Cols > t.Rows then n := t.Cols else n := t.Rows;
    SetLength(look, n);
    for i := 0 to n - 1 do
      if t.Cols > t.Rows then look[i] := t.V[i] else look[i] := t.V[i * t.Cols];
    res := u.V;
  end
  else
  begin
    { a block: search the first row or column of the longer side, answer from the last }
    if t.Cols > t.Rows then
    begin
      n := t.Cols;
      SetLength(look, n); SetLength(res, n);
      for i := 0 to n - 1 do begin look[i] := t.V[i]; res[i] := t.V[(t.Rows - 1) * t.Cols + i]; end;
    end
    else
    begin
      n := t.Rows;
      SetLength(look, n); SetLength(res, n);
      for i := 0 to n - 1 do begin look[i] := t.V[i * t.Cols]; res[i] := t.V[i * t.Cols + t.Cols - 1]; end;
    end;
  end;
  p := FindIn(look, 0, 1, Length(look), key, True);
  if (p < 0) or (p >= Length(res)) then exit(NAValue);
  Result := res[p];
end;

{ XMATCH(value; array; match; search): match 0 exact, -1 or else the next smaller, 1 or else the next larger;
  search -1 from the end }
function FnXMatch(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  key: TValue;
  mode, dir: Double;
  bad: TValue;
  i, k, n, best: Integer;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  if not ReadTable(a[1], s, t) then exit(ErrValue);
  mode := 0; dir := 1;
  if Length(a) > 2 then if not ArgNumber(a[2], s, mode, bad) then exit(bad);
  if Length(a) > 3 then if not ArgNumber(a[3], s, dir, bad) then exit(bad);
  n := Length(t.V);
  best := -1;
  for k := 0 to n - 1 do
  begin
    if dir < 0 then i := n - 1 - k else i := k;
    if t.V[i].IsEmpty or (t.V[i].Kind <> key.Kind) then Continue;
    if (mode = 2) and (key.Kind = vkStr) then
    begin
      if WildText(key.Str, t.V[i].Str) then exit(NumValue(i + 1));
      Continue;
    end;
    if not Less(t.V[i], key) and not Less(key, t.V[i]) then exit(NumValue(i + 1));
    if (mode < 0) and Less(t.V[i], key) and ((best < 0) or Less(t.V[best], t.V[i])) then best := i;
    if (mode = 1) and Less(key, t.V[i]) and ((best < 0) or Less(t.V[i], t.V[best])) then best := i;
  end;
  if best < 0 then exit(NAValue);
  Result := NumValue(best + 1);
end;

function FnN(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
  r1, c1, r2, c2: Integer;
begin
  { of a block of cells, its first }
  if RectOf(a[0], s, r1, c1, r2, c2) then v := s.CellValue(r1, c1) else v := a[0].Eval(s);
  if v.Kind in [vkErr, vkNA] then exit(v);
  if (v.Kind = vkNum) and not v.IsEmpty then Result := NumValue(v.Num) else Result := NumValue(0);
end;

function FnNA(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := NAValue;
end;

function FnType(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
begin
  v := a[0].Eval(s);
  if v.Kind in [vkErr, vkNA] then exit(NumValue(16));
  if (v.Kind = vkStr) and not v.IsEmpty then exit(NumValue(2));
  if v.IsBool then exit(NumValue(4));
  Result := NumValue(1);
end;

function FnIsEven(const a: TNodeArray; s: TCellSource): TValue;
var
  d: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  Result := Bool(not Odd(Round(Int(Abs(d)))));
end;

function FnIsOdd(const a: TNodeArray; s: TCellSource): TValue;
var
  d: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  Result := Bool(Odd(Round(Int(Abs(d)))));
end;

function FnIsLogical(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
begin
  v := a[0].Eval(s);
  Result := Bool((v.Kind = vkNum) and v.IsBool);
end;

function FnIsNonText(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
begin
  v := a[0].Eval(s);
  Result := Bool((v.Kind <> vkStr) or v.IsEmpty);
end;

function GroupedText(d: Double; decimals: Integer; grouped: Boolean; const money: string): string;
var
  code, tag: string;
begin
  if decimals < 0 then
  begin
    d := SimpleRoundTo(d, -decimals);
    decimals := 0;
  end;
  if decimals > 30 then decimals := 30;
  if grouped then code := '#,##0' else code := '0';
  if decimals > 0 then code := code + '.' + StringOfChar('0', decimals);
  if money <> '' then code := money + code + ';(' + money + code + ')';
  Result := FormatByCode(d, code, tag);
end;

function FnFixed(const a: TNodeArray; s: TCellSource): TValue;
var
  d, dec, plain: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  dec := 2; plain := 0;
  if Length(a) > 1 then if not ArgNumber(a[1], s, dec, bad) then exit(bad);
  if Length(a) > 2 then if not ArgNumber(a[2], s, plain, bad) then exit(bad);
  Result := StrValue(GroupedText(d, Trunc(dec), plain = 0, ''));
end;

function FnDbcs(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  Result := StrValue(t);
end;

function FnDollar(const a: TNodeArray; s: TCellSource): TValue;
var
  d, dec: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  dec := 2;
  if Length(a) > 1 then if not ArgNumber(a[1], s, dec, bad) then exit(bad);
  Result := StrValue(GroupedText(d, Trunc(dec), True, '$'));
end;

function FnHyperlink(const a: TNodeArray; s: TCellSource): TValue;
begin
  if Length(a) > 1 then Result := a[1].Eval(s) else Result := a[0].Eval(s);
end;

{ the pairs where both ranges hold a number }
function Pairs(a, b: TNode; s: TCellSource; out x, y: TDoubles; out bad: TValue): Boolean;
var
  t, u: TTable;
  i, n: Integer;
begin
  Result := False;
  bad := ErrValue;
  if not ReadTable(a, s, t) or not ReadTable(b, s, u) then exit;
  if Length(t.V) <> Length(u.V) then begin bad := NAValue; exit; end;
  SetLength(x, Length(t.V));
  SetLength(y, Length(t.V));
  n := 0;
  for i := 0 to High(t.V) do
  begin
    if t.V[i].Kind in [vkErr, vkNA] then begin bad := t.V[i]; exit; end;
    if u.V[i].Kind in [vkErr, vkNA] then begin bad := u.V[i]; exit; end;
    if (t.V[i].Kind = vkNum) and (u.V[i].Kind = vkNum) and not t.V[i].IsEmpty and not u.V[i].IsEmpty and
      not t.V[i].IsBool and not u.V[i].IsBool then
    begin
      x[n] := t.V[i].Num;
      y[n] := u.V[i].Num;
      Inc(n);
    end;
  end;
  SetLength(x, n);
  SetLength(y, n);
  Result := True;
end;

{ sums of squares and products about the means }
procedure Moments(const x, y: TDoubles; out mx, my, sxx, syy, sxy: Double);
var
  i: Integer;
begin
  mx := 0; my := 0; sxx := 0; syy := 0; sxy := 0;
  if Length(x) = 0 then exit;
  for i := 0 to High(x) do begin mx := mx + x[i]; my := my + y[i]; end;
  mx := mx / Length(x);
  my := my / Length(y);
  for i := 0 to High(x) do
  begin
    sxx := sxx + Sqr(x[i] - mx);
    syy := syy + Sqr(y[i] - my);
    sxy := sxy + (x[i] - mx) * (y[i] - my);
  end;
end;

{ what: 0 slope, 1 intercept, 2 correlation, 3 its square, 4 standard error, 5 covariance of all, 6 of a sample;
  the first range is y, the second x }
function Regress(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  y, x: TDoubles;
  bad: TValue;
  mx, my, sxx, syy, sxy: Double;
  n: Integer;
begin
  if not Pairs(a[0], a[1], s, y, x, bad) then exit(bad);
  n := Length(x);
  Moments(x, y, mx, my, sxx, syy, sxy);
  if (n = 0) or ((what <> 5) and (n < 2)) or ((what in [0, 1, 4]) and (sxx = 0)) or ((what in [2, 3]) and ((sxx = 0) or (syy = 0)))
     or ((what = 4) and (n < 3)) then exit(ErrValueOf(ecDiv0));
  case what of
    0: Result := NumValue(sxy / sxx);
    1: Result := NumValue(my - sxy / sxx * mx);
    2: Result := NumValue(sxy / Sqrt(sxx * syy));
    3: Result := NumValue(Sqr(sxy) / (sxx * syy));
    4: Result := NumValue(Sqrt(Max(0, syy - Sqr(sxy) / sxx) / (n - 2)));
    5: Result := NumValue(sxy / n);
  else
    Result := NumValue(sxy / (n - 1));
  end;
end;

function FnSlope(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 0); end;
function FnIntercept(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 1); end;
function FnCorrel(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 2); end;
function FnRsq(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 3); end;
function FnSteyx(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 4); end;
function FnCovar(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 5); end;
function FnCovarS(const a: TNodeArray; s: TCellSource): TValue; begin Result := Regress(a, s, 6); end;

function FnForecast(const a: TNodeArray; s: TCellSource): TValue;
var
  y, x: TDoubles;
  bad: TValue;
  v, mx, my, sxx, syy, sxy: Double;
begin
  if not ArgNumber(a[0], s, v, bad) then exit(bad);
  if not Pairs(a[1], a[2], s, y, x, bad) then exit(bad);
  Moments(x, y, mx, my, sxx, syy, sxy);
  if sxx = 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(my + sxy / sxx * (v - mx));
end;

function FnCombin(const a: TNodeArray; s: TCellSource): TValue;
var
  n, k, r: Double;
  bad: TValue;
  i: Integer;
begin
  if not ArgNumber(a[0], s, n, bad) then exit(bad);
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  n := Int(n); k := Int(k);
  if (n < 0) or (k < 0) or (k > n) or (n > 100000) then exit(ErrValueOf(ecNum));
  if k > n - k then k := n - k;
  r := 1;
  for i := 1 to Round(k) do
  begin
    r := r * (n - k + i) / i;
    if r > 1e300 then exit(ErrValueOf(ecNum));
  end;
  if r < 1e15 then r := Int(r + 0.5);
  Result := NumValue(r);
end;

function FnPermut(const a: TNodeArray; s: TCellSource): TValue;
var
  n, k, r: Double;
  bad: TValue;
  i: Integer;
begin
  if not ArgNumber(a[0], s, n, bad) then exit(bad);
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  n := Int(n); k := Int(k);
  if (n < 0) or (k < 0) or (k > n) or (n > 100000) then exit(ErrValueOf(ecNum));
  r := 1;
  for i := 0 to Round(k) - 1 do
  begin
    r := r * (n - i);
    if r > 1e300 then exit(ErrValueOf(ecNum));
  end;
  Result := NumValue(r);
end;

function AroundDelimiter(const a: TNodeArray; s: TCellSource; after: Boolean): TValue;
var
  t, d: string;
  nth: Double;
  bad: TValue;
  p, k, i, n: Integer;
  places: array of Integer;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ArgString(a[1], s, d, bad) then exit(bad);
  nth := 1;
  if Length(a) > 2 then if not ArgNumber(a[2], s, nth, bad) then exit(bad);
  n := Trunc(nth);
  if n = 0 then exit(ErrValue);
  if d = '' then
    if after then exit(StrValue(t)) else exit(StrValue(''));
  places := nil;
  k := 1;
  repeat
    p := Pos(d, t, k);
    if p = 0 then Break;
    SetLength(places, Length(places) + 1);
    places[High(places)] := p;
    k := p + Length(d);
  until False;
  if n > 0 then i := n - 1 else i := Length(places) + n;
  if (i < 0) or (i > High(places)) then exit(NAValue);
  if after then Result := StrValue(Copy(t, places[i] + Length(d), MaxInt))
  else Result := StrValue(Copy(t, 1, places[i] - 1));
end;

function FnTextBefore(const a: TNodeArray; s: TCellSource): TValue; begin Result := AroundDelimiter(a, s, False); end;
function FnTextAfter(const a: TNodeArray; s: TCellSource): TValue; begin Result := AroundDelimiter(a, s, True); end;

function FnUnicode(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  u: UnicodeString;
  bad: TValue;
  c: Cardinal;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  u := UTF8Decode(t);
  if u = '' then exit(ErrValue);
  c := Ord(u[1]);
  if (c >= $D800) and (c < $DC00) and (Length(u) > 1) then c := $10000 + (c - $D800) shl 10 + (Ord(u[2]) - $DC00);
  Result := NumValue(c);
end;

function FnUnichar(const a: TNodeArray; s: TCellSource): TValue;
var
  d: Double;
  bad: TValue;
  c: Cardinal;
  u: UnicodeString;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  if (d < 1) or (d > $10FFFF) or ((d >= $D800) and (d < $E000)) then exit(ErrValue);
  c := Trunc(d);
  { the numbers that are set aside as not being characters }
  if ((c >= $FDD0) and (c <= $FDEF)) or ((c and $FFFE) = $FFFE) then exit(NAValue);
  if c < $10000 then u := WideChar(c)
  else u := WideChar($D800 + (c - $10000) shr 10) + WideChar($DC00 + (c - $10000) and $3FF);
  Result := StrValue(UTF8Encode(u));
end;

function OneNumber(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  x: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  case what of
    0: if Abs(x) > 700 then exit(ErrValueOf(ecNum)) else Result := NumValue(Sinh(x));
    1: if Abs(x) > 700 then exit(ErrValueOf(ecNum)) else Result := NumValue(Cosh(x));
    2: Result := NumValue(Tanh(x));
    3: Result := NumValue(ArcSinh(x));
    4: if x < 1 then exit(ErrValueOf(ecNum)) else Result := NumValue(ArcCosh(x));
  else
    if Abs(x) >= 1 then exit(ErrValueOf(ecNum)) else Result := NumValue(ArcTanh(x));
  end;
end;

function FnSinh(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneNumber(a, s, 0); end;
function FnCosh(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneNumber(a, s, 1); end;
function FnTanh(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneNumber(a, s, 2); end;
function FnAsinh(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneNumber(a, s, 3); end;
function FnAcosh(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneNumber(a, s, 4); end;
function FnAtanh(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneNumber(a, s, 5); end;

function SumOfPairs(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  x, y: TDoubles;
  bad: TValue;
  t: TTable;
  i: Integer;
  sum: Double;
begin
  if not ReadTable(a[0], s, t) and not ReadTable(a[1], s, t) then
  begin
    { two plain numbers are a pair of one }
    SetLength(x, 1);
    SetLength(y, 1);
    if not ArgNumber(a[0], s, x[0], bad) then exit(bad);
    if not ArgNumber(a[1], s, y[0], bad) then exit(bad);
  end
  else
  begin
    if not Pairs(a[0], a[1], s, x, y, bad) then exit(bad);
    if (Length(x) = 0) and (FormulaDialect = fdOpen) then exit(ErrValueOf(ecDiv0));
  end;
  sum := 0;
  for i := 0 to High(x) do
    case what of
      0: sum := sum + Sqr(x[i]) - Sqr(y[i]);
      1: sum := sum + Sqr(x[i]) + Sqr(y[i]);
    else sum := sum + Sqr(x[i] - y[i]);
    end;
  Result := NumValue(sum);
end;

function FnSumX2MY2(const a: TNodeArray; s: TCellSource): TValue; begin Result := SumOfPairs(a, s, 0); end;
function FnSumX2PY2(const a: TNodeArray; s: TCellSource): TValue; begin Result := SumOfPairs(a, s, 1); end;
function FnSumXMY2(const a: TNodeArray; s: TCellSource): TValue; begin Result := SumOfPairs(a, s, 2); end;

{ what: 0 geometric mean, 1 harmonic mean, 2 average distance from the mean, 3 sum of squared distances, 4 trimmed mean }
function Spreadness(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  v: TDoubles;
  i, n, cut: Integer;
  m, sum, part: Double;
  bad: TValue;
begin
  part := 0;
  if what = 4 then
  begin
    if not ArgNumber(a[1], s, part, bad) then exit(bad);
    if (part < 0) or (part >= 1) then exit(ErrValueOf(ecNum));
    if not Sorted(a, s, v, 0, 0) then exit(ErrValue);
  end
  else if not Sorted(a, s, v, 0, High(a)) then exit(ErrValue);
  n := Length(v);
  if n = 0 then exit(ErrValueOf(ecNum));
  sum := 0;
  case what of
    0, 1:
      begin
        for i := 0 to n - 1 do
        begin
          if v[i] <= 0 then exit(ErrValueOf(ecNum));
          if what = 0 then sum := sum + Ln(v[i]) else sum := sum + 1 / v[i];
        end;
        if what = 0 then Result := NumValue(Exp(sum / n)) else Result := NumValue(n / sum);
      end;
    2, 3:
      begin
        m := 0;
        for i := 0 to n - 1 do m := m + v[i];
        m := m / n;
        for i := 0 to n - 1 do
          if what = 2 then sum := sum + Abs(v[i] - m) else sum := sum + Sqr(v[i] - m);
        if what = 2 then sum := sum / n;
        Result := NumValue(sum);
      end;
  else
    begin
      cut := Trunc(n * part) div 2;
      for i := cut to n - 1 - cut do sum := sum + v[i];
      Result := NumValue(sum / (n - 2 * cut));
    end;
  end;
end;

function FnGeoMean(const a: TNodeArray; s: TCellSource): TValue; begin Result := Spreadness(a, s, 0); end;
function FnHarMean(const a: TNodeArray; s: TCellSource): TValue; begin Result := Spreadness(a, s, 1); end;
function FnAveDev(const a: TNodeArray; s: TCellSource): TValue; begin Result := Spreadness(a, s, 2); end;
function FnDevSq(const a: TNodeArray; s: TCellSource): TValue; begin Result := Spreadness(a, s, 3); end;
function FnTrimMean(const a: TNodeArray; s: TCellSource): TValue; begin Result := Spreadness(a, s, 4); end;

{ AVERAGEA, MAXA, MINA: text counts as 0 and TRUE as 1; empty cells are left out.  what: 0 average, 1 largest, 2 smallest }
function OfAll(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  i, k, n: Integer;
  t: TTable;
  r1, c1, r2, c2: Integer;
  x, acc: Double;
  v, bad: TValue;

  procedure Take(d: Double);
  begin
    if n = 0 then acc := d
    else
      case what of
        0: acc := acc + d;
        1: acc := Max(acc, d);
      else acc := Min(acc, d);
      end;
    Inc(n);
  end;

begin
  n := 0;
  acc := 0;
  for i := 0 to High(a) do
    if RectOf(a[i], s, r1, c1, r2, c2) then
    begin
      if not ReadTable(a[i], s, t) then exit(ErrValue);
      for k := 0 to High(t.V) do
      begin
        v := t.V[k];
        if v.Kind in [vkErr, vkNA] then exit(v);
        if v.IsEmpty then Continue;
        if v.Kind = vkNum then Take(v.Num) else Take(0);
      end;
    end
    else
    begin
      if not ArgNumber(a[i], s, x, bad) then exit(bad);
      Take(x);
    end;
  if n = 0 then
    if what = 0 then exit(ErrValueOf(ecDiv0)) else exit(NumValue(0));
  if what = 0 then acc := acc / n;
  Result := NumValue(acc);
end;

function FnAverageA(const a: TNodeArray; s: TCellSource): TValue; begin Result := OfAll(a, s, 0); end;
function FnMaxA(const a: TNodeArray; s: TCellSource): TValue; begin Result := OfAll(a, s, 1); end;
function FnMinA(const a: TNodeArray; s: TCellSource): TValue; begin Result := OfAll(a, s, 2); end;

function Numbers(const a: TNodeArray; s: TCellSource; count: Integer; var v: array of Double; out bad: TValue): Boolean;
var
  i: Integer;
begin
  Result := True;
  for i := 0 to count - 1 do
    if i < Length(a) then
      if not ArgNumber(a[i], s, v[i], bad) then exit(False);
end;

function FnEffect(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..1] of Double;
  bad: TValue;
begin
  if not Numbers(a, s, 2, v, bad) then exit(bad);
  v[1] := Int(v[1]);
  if (v[0] <= 0) or (v[1] < 1) then exit(ErrValueOf(ecNum));
  Result := NumValue(Power(1 + v[0] / v[1], v[1]) - 1);
end;

function FnNominal(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..1] of Double;
  bad: TValue;
begin
  if not Numbers(a, s, 2, v, bad) then exit(bad);
  v[1] := Int(v[1]);
  if (v[0] <= 0) or (v[1] < 1) then exit(ErrValueOf(ecNum));
  Result := NumValue((Power(v[0] + 1, 1 / v[1]) - 1) * v[1]);
end;

{ CUMIPMT and CUMPRINC(rate; periods; present value; first; last; type) }
function Cumulated(const a: TNodeArray; s: TCellSource; interest: Boolean): TValue;
var
  v: array[0..5] of Double;
  bad: TValue;
  rate, pay, balance, sum, part: Double;
  i, n, first, last: Integer;
  due: Boolean;
begin
  if not Numbers(a, s, 6, v, bad) then exit(bad);
  rate := v[0];
  n := Trunc(v[1]);
  first := Trunc(v[3]);
  last := Trunc(v[4]);
  due := v[5] <> 0;
  if ((v[5] <> 0) and (v[5] <> 1)) or (rate <= 0) or (n < 1) or (n > 100000) or (v[2] <= 0) or (first < 1) or (last < first) or (last > n) then exit(ErrValueOf(ecNum));
  pay := v[2] * rate / (1 - Power(1 + rate, -n));
  if due then pay := pay / (1 + rate);
  balance := v[2];
  sum := 0;
  for i := 1 to last do
  begin
    if due and (i = 1) then part := 0 else part := balance * rate;
    if i >= first then
      if interest then sum := sum + part else sum := sum + pay - part;
    balance := balance - (pay - part);
  end;
  Result := NumValue(-sum);
end;

function FnCumIpmt(const a: TNodeArray; s: TCellSource): TValue; begin Result := Cumulated(a, s, True); end;
function FnCumPrinc(const a: TNodeArray; s: TCellSource): TValue; begin Result := Cumulated(a, s, False); end;

function FnSyd(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..3] of Double;
  bad: TValue;
begin
  if not Numbers(a, s, 4, v, bad) then exit(bad);
  if (v[2] <= 0) or (v[3] <= 0) or (v[3] > v[2]) then exit(ErrValueOf(ecNum));
  Result := NumValue((v[0] - v[1]) * (v[2] - v[3] + 1) * 2 / (v[2] * (v[2] + 1)));
end;

function FnDdb(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..4] of Double;
  bad: TValue;
  book, dep: Double;
  i: Integer;
begin
  v[4] := 2;
  if not Numbers(a, s, 5, v, bad) then exit(bad);
  if (v[0] < 0) or (v[1] < 0) or (v[2] <= 0) or (v[2] > 10000) or (v[3] < 1) or (v[3] > v[2]) or (v[4] <= 0) then exit(ErrValueOf(ecNum));
  book := v[0];
  dep := 0;
  for i := 1 to Trunc(v[3]) do
  begin
    dep := Max(0, Min(book * v[4] / v[2], book - v[1]));
    book := book - dep;
  end;
  Result := NumValue(dep);
end;

{ MIRR(values; rate paid on what is borrowed; rate earned on what comes back) }
function FnMirr(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  i, n: Integer;
  fin, again, out_, back: Double;
  bad: TValue;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  if not ArgNumber(a[1], s, fin, bad) then exit(bad);
  if not ArgNumber(a[2], s, again, bad) then exit(bad);
  n := 0; out_ := 0; back := 0;
  for i := 0 to High(t.V) do
    if (t.V[i].Kind = vkNum) and not t.V[i].IsEmpty then
    begin
      if t.V[i].Num < 0 then out_ := out_ + t.V[i].Num / Power(1 + fin, n)
      else back := back * (1 + again) + t.V[i].Num;
      if (t.V[i].Num < 0) then back := back * (1 + again);
      Inc(n);
    end;
  if (n < 2) or (out_ = 0) or (back = 0) then exit(ErrValueOf(ecDiv0));
  Result := NumValue(Power(back / -out_, 1 / (n - 1)) - 1);
end;

{$I uFnNew.inc}
{$I uFnStat.inc}
{$I uFnMatrix.inc}

{ XLOOKUP(key; where to look; what to give; [if not found]; [match]; [search]) for one row or column, one value back.
  match: 0 exact, -1 else the next smaller, 1 else the next larger; search: 1 from the start, -1 from the end }
function FnXLookup(const a: TNodeArray; s: TCellSource): TValue;
var
  look, give: TTable;
  key, bad: TValue;
  d: Double;
  match, dir, i, k, n, p, best: Integer;
  binary: Boolean;
  block: TBlock;
begin
  binary := False;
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
    binary := Abs(d) = 2;
  end;
  { wildcards cannot be found by halving a sorted list }
  if (match < -1) or (match > 2) or (binary and (match = 2)) or ((look.Rows <> 1) and (look.Cols <> 1)) then exit(ErrValue);
  n := Length(look.V);
  { what is given back may be several columns (or rows) wide: all of the one found }
  if look.Cols = 1 then
  begin
    if give.Rows <> n then exit(ErrValue);
  end
  else if give.Cols <> n then exit(ErrValue);
  p := -1;
  best := -1;
  for k := 0 to n - 1 do
  begin
    if dir > 0 then i := k else i := n - 1 - k;
    if (match = 2) and (key.Kind = vkStr) then
    begin
      if (look.V[i].Kind = vkStr) and not look.V[i].IsEmpty and WildText(key.Str, look.V[i].Str) then begin p := i; break; end;
      continue;
    end;
    if SameValue(look.V[i], key) then begin p := i; break; end;
    if (match = 0) or (match = 2) or look.V[i].IsEmpty or (look.V[i].Kind <> key.Kind) then continue;
    if (match < 0) and Less(look.V[i], key) and ((best < 0) or Less(look.V[best], look.V[i])) then best := i;
    if (match > 0) and Less(key, look.V[i]) and ((best < 0) or Less(look.V[i], look.V[best])) then best := i;
  end;
  if p < 0 then p := best;
  if p < 0 then
  begin
    if Length(a) > 3 then exit(a[3].Eval(s));
    exit(NAValue);
  end;
  if look.Cols = 1 then SizeBlock(block, 1, give.Cols) else SizeBlock(block, give.Rows, 1);
  for i := 0 to High(block.V) do
  begin
    if look.Cols = 1 then block.V[i] := give.V[p * give.Cols + i] else block.V[i] := give.V[i * give.Cols + p];
    if block.V[i].IsEmpty then block.V[i] := NumValue(0);
  end;
  if Length(block.V) = 1 then Result := block.V[0] else Result := GiveBlock(s, block);
end;

{$I uFnBond.inc}
{$I uFnLet.inc}
{$I uFnEng.inc}
{$I uFnComplex.inc}

procedure RegisterExtras;
begin
  RegisterNewer;
  RegisterStatFunctions;
  RegisterMatrixFunctions;
  RegisterBondFunctions;
  RegisterLetFunctions;
  RegisterComplexFunctions;
  RegisterOFFunc('AVERAGEIF', 2, 3, @FnAverageIf);
  RegisterOFFunc('LOOKUP', 2, 3, @FnLookup);
  RegisterOFFunc('XMATCH', 2, 4, @FnXMatch);
  RegisterOFFunc('N', 1, 1, @FnN);
  RegisterOFFunc('NA', 0, 0, @FnNA);
  RegisterOFFunc('TYPE', 1, 1, @FnType);
  RegisterOFFunc('ISEVEN', 1, 1, @FnIsEven, True);
  RegisterOFFunc('ISODD', 1, 1, @FnIsOdd, True);
  RegisterOFFunc('ISLOGICAL', 1, 1, @FnIsLogical, True);
  RegisterOFFunc('ISNONTEXT', 1, 1, @FnIsNonText, True);
  RegisterOFFunc('FIXED', 1, 3, @FnFixed);
  RegisterOFFunc('DOLLAR', 1, 2, @FnDollar);
  RegisterOFFunc('USDOLLAR', 1, 2, @FnDollar);
  { as Excel outside an East Asian system: the text as it is }
  RegisterOFFunc('DBCS', 1, 1, @FnDbcs);
  RegisterOFFunc('HYPERLINK', 1, 2, @FnHyperlink);
  RegisterOFFunc('SLOPE', 2, 2, @FnSlope);
  RegisterOFFunc('INTERCEPT', 2, 2, @FnIntercept);
  RegisterOFFunc('CORREL', 2, 2, @FnCorrel);
  RegisterOFFunc('PEARSON', 2, 2, @FnCorrel);
  RegisterOFFunc('RSQ', 2, 2, @FnRsq);
  RegisterOFFunc('STEYX', 2, 2, @FnSteyx);
  RegisterOFFunc('COVAR', 2, 2, @FnCovar);
  RegisterOFFunc('COVARIANCE.P', 2, 2, @FnCovar);
  RegisterOFFunc('COVARIANCE.S', 2, 2, @FnCovarS);
  RegisterOFFunc('FORECAST', 3, 3, @FnForecast);
  RegisterOFFunc('FORECAST.LINEAR', 3, 3, @FnForecast);
  RegisterOFFunc('COMBIN', 2, 2, @FnCombin);
  RegisterOFFunc('PERMUT', 2, 2, @FnPermut);
  RegisterOFFunc('TEXTBEFORE', 2, 3, @FnTextBefore);
  RegisterOFFunc('TEXTAFTER', 2, 3, @FnTextAfter);
  RegisterOFFunc('UNICODE', 1, 1, @FnUnicode);
  RegisterOFFunc('UNICHAR', 1, 1, @FnUnichar);
  RegisterOFFunc('SINH', 1, 1, @FnSinh);
  RegisterOFFunc('COSH', 1, 1, @FnCosh);
  RegisterOFFunc('TANH', 1, 1, @FnTanh);
  RegisterOFFunc('ASINH', 1, 1, @FnAsinh);
  RegisterOFFunc('ACOSH', 1, 1, @FnAcosh);
  RegisterOFFunc('ATANH', 1, 1, @FnAtanh);
  RegisterOFFunc('SUMX2MY2', 2, 2, @FnSumX2MY2);
  RegisterOFFunc('SUMX2PY2', 2, 2, @FnSumX2PY2);
  RegisterOFFunc('SUMXMY2', 2, 2, @FnSumXMY2);
  RegisterOFFunc('GEOMEAN', 1, 255, @FnGeoMean);
  RegisterOFFunc('HARMEAN', 1, 255, @FnHarMean);
  RegisterOFFunc('AVEDEV', 1, 255, @FnAveDev);
  RegisterOFFunc('DEVSQ', 1, 255, @FnDevSq);
  RegisterOFFunc('TRIMMEAN', 2, 2, @FnTrimMean);
  RegisterOFFunc('AVERAGEA', 1, 255, @FnAverageA);
  RegisterOFFunc('MAXA', 1, 255, @FnMaxA);
  RegisterOFFunc('MINA', 1, 255, @FnMinA);
  RegisterOFFunc('EFFECT', 2, 2, @FnEffect);
  RegisterOFFunc('NOMINAL', 2, 2, @FnNominal);
  RegisterOFFunc('CUMIPMT', 6, 6, @FnCumIpmt);
  RegisterOFFunc('CUMPRINC', 6, 6, @FnCumPrinc);
  RegisterOFFunc('SYD', 4, 4, @FnSyd);
  RegisterOFFunc('DDB', 4, 5, @FnDdb);
  RegisterOFFunc('MIRR', 3, 3, @FnMirr);
  SetOFName('DATEVALUE', 'DATEVALUE');
  SetOFName('TIMEVALUE', 'TIMEVALUE');
end;

initialization
  { the same in both languages }
  SetOFName('CELL', 'CELL');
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
  RegisterOFFunc('SPILLFORMULA', 1, 5, @FnSpillFormula);
  RegisterOFFunc('BESSELJ', 2, 2, @FnBesselJ);
  RegisterOFFunc('BESSELY', 2, 2, @FnBesselY);
  RegisterOFFunc('BESSELI', 2, 2, @FnBesselI);
  RegisterOFFunc('BESSELK', 2, 2, @FnBesselK);
  RegisterOFFunc('FORECAST.ETS', 3, 6, @FnEts);
  RegisterOFFunc('FORECAST.ETS.CONFINT', 3, 7, @FnEtsConfint);
  RegisterOFFunc('FORECAST.ETS.SEASONALITY', 2, 4, @FnEtsSeasonality);
  RegisterOFFunc('FORECAST.ETS.STAT', 3, 6, @FnEtsStat);
  RegisterOFFunc('ANCHORARRAY', 1, 1, @FnAnchorArray);
  SetRefFunc('ANCHORARRAY', @RefAnchor);
  RegisterOFFunc('LAMBDA', 1, 254, @FnLambda);
  RegisterOFFunc('ISOMITTED', 1, 1, @FnIsOmitted, True);
  RegisterOFFunc('MAP', 2, 254, @FnMap);
  RegisterOFFunc('REDUCE', 3, 3, @FnReduce);
  RegisterOFFunc('SCAN', 3, 3, @FnScan);
  RegisterOFFunc('BYROW', 2, 2, @FnByRow);
  RegisterOFFunc('BYCOL', 2, 2, @FnByCol);
  RegisterOFFunc('MAKEARRAY', 3, 3, @FnMakeArray);
  LambdaCall := @CallLambda;
  RegisterOFFunc('SUBTOTAL', 2, 255, @FnSubtotal);
  RegisterOFFunc('XLOOKUP', 3, 6, @FnXLookup);
  RegisterOFFunc('VLOOKUP', 3, 4, @FnVLookup);
  RegisterOFFunc('HLOOKUP', 3, 4, @FnHLookup);
  RegisterOFFunc('MATCH', 2, 3, @FnMatch);
  RegisterOFFunc('INDEX', 1, 3, @FnIndexO);
  SetRefFunc('INDEX', @RefIndex);
  RegisterOFFunc('ROW', 0, 1, @FnRowO);
  RegisterOFFunc('COLUMN', 0, 1, @FnColumnO);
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
  RegisterExtras;
end.
