{ Functions of Excel and LibreOffice added later: included by uFnOpen.pas, which has the helpers. }

function ArgBool(const a: TNodeArray; i: Integer; s: TCellSource; default: Boolean; out v: Boolean; out bad: TValue): Boolean;
var
  d: Double;
begin
  v := default;
  if (i > High(a)) or IsOmitted(a[i]) then exit(True);
  Result := ArgNumber(a[i], s, d, bad);
  v := d <> 0;
end;

{ argument i as a number; the default when it is left out }
function Opt(const a: TNodeArray; i: Integer; s: TCellSource; default: Double; out v: Double; out bad: TValue): Boolean;
begin
  v := default;
  if (i > High(a)) or IsOmitted(a[i]) then exit(True);
  Result := ArgNumber(a[i], s, v, bad);
end;

function TextOfValue(const v: TValue): string;
begin
  if v.Kind = vkStr then Result := v.Str
  else if v.IsEmpty then Result := ''
  else if v.IsBool then begin if v.Num <> 0 then Result := 'TRUE' else Result := 'FALSE'; end
  else Result := NumToText(v.Num);
end;

{ ---------------------------------------------------------------- logic }

function FnIfs(const a: TNodeArray; s: TCellSource): TValue;
var
  i: Integer;
  c: Double;
  bad: TValue;
begin
  if Odd(Length(a)) then exit(ErrValue);
  i := 0;
  while i < High(a) do
  begin
    if not ArgNumber(a[i], s, c, bad) then exit(bad);
    if c <> 0 then exit(a[i + 1].Eval(s));
    Inc(i, 2);
  end;
  Result := NAValue;
end;

function FnSwitch(const a: TNodeArray; s: TCellSource): TValue;
var
  key, v: TValue;
  i: Integer;
begin
  key := a[0].Eval(s);
  if key.Kind in [vkErr, vkNA] then exit(key);
  i := 1;
  while i < High(a) do
  begin
    v := a[i].Eval(s);
    if v.Kind in [vkErr, vkNA] then exit(v);
    { (TRUE is not 1 here) }
    if (v.IsBool = key.IsBool) and SameValue(v, key) then exit(a[i + 1].Eval(s));
    Inc(i, 2);
  end;
  if i = High(a) then Result := a[i].Eval(s) else Result := NAValue;
end;

function FnIfNA(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := a[0].Eval(s);
  if Result.Kind = vkNA then Result := a[1].Eval(s);
end;

{ ---------------------------------------------------------------- text }

{ the texts of the arguments, ranges cell by cell along the rows }
function Texts(const a: TNodeArray; s: TCellSource; from: Integer; list: TStrings; out bad: TValue): Boolean;
var
  i, k: Integer;
  t: TTable;
  v: TValue;
begin
  Result := False;
  for i := from to High(a) do
    if ReadTable(a[i], s, t) then
      for k := 0 to High(t.V) do
      begin
        if t.V[k].Kind in [vkErr, vkNA] then begin bad := t.V[k]; exit; end;
        list.Add(TextOfValue(t.V[k]));
      end
    else
    begin
      v := a[i].Eval(s);
      if v.Kind in [vkErr, vkNA] then begin bad := v; exit; end;
      list.Add(TextOfValue(v));
    end;
  Result := True;
end;

function Joined(list: TStrings; const sep: string; skipEmpty: Boolean): TValue;
var
  i: Integer;
  r: string;
  any: Boolean;
begin
  r := '';
  any := False;
  for i := 0 to list.Count - 1 do
  begin
    if skipEmpty and (list[i] = '') then continue;
    if any then r := r + sep;
    r := r + list[i];
    any := True;
    if Length(r) > 32767 then exit(ErrValue);
  end;
  Result := StrValue(r);
end;

function FnTextJoin(const a: TNodeArray; s: TCellSource): TValue;
var
  sep: string;
  skip: Boolean;
  bad: TValue;
  list: TStringList;
begin
  sep := '';
  if not IsOmitted(a[0]) then
    if not ArgString(a[0], s, sep, bad) then exit(bad);
  if not ArgBool(a, 1, s, True, skip, bad) then exit(bad);
  list := TStringList.Create;
  try
    if not Texts(a, s, 2, list, bad) then exit(bad);
    Result := Joined(list, sep, skip);
  finally
    list.Free;
  end;
end;

function FnConcat(const a: TNodeArray; s: TCellSource): TValue;
var
  bad: TValue;
  list: TStringList;
begin
  list := TStringList.Create;
  try
    if not Texts(a, s, 0, list, bad) then exit(bad);
    Result := Joined(list, '', False);
  finally
    list.Free;
  end;
end;

{ TEXT(value; format) }
function FnText(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
  code, colour: string;
  bad: TValue;
  d: Double;
begin
  v := a[0].Eval(s);
  if v.Kind in [vkErr, vkNA] then exit(v);
  if not ArgString(a[1], s, code, bad) then exit(bad);
  if (v.Kind = vkStr) and not TextNumber(v.Str, d) then exit(StrValue(FormatTextByCode(v.Str, code)));
  if v.Kind = vkStr then v := NumValue(d);
  { TRUE and FALSE are taken as words, as Excel takes them }
  if v.IsBool and (FormulaDialect = fdOpen) then
  begin
    if v.Num <> 0 then exit(StrValue(FormatTextByCode('TRUE', code)));
    exit(StrValue(FormatTextByCode('FALSE', code)));
  end;
  if (code = '') and (FormulaDialect = fdOpen) then
  begin
    if v.Num < 0 then exit(StrValue('-'));
    exit(StrValue(''));
  end;
  { seconds, minutes or hours on their own are counted below nothing too }
  if (FormulaDialect = fdOpen) and (v.Num < 0) and (SameText(code, '[s]') or SameText(code, '[m]') or SameText(code, '[h]')) then
  begin
    Result := StrValue(FormatByCode(-v.Num, code, colour));
    if Result.Str <> '0' then Result.Str := '-' + Result.Str;
    exit;
  end;
  Result := StrValue(FormatByCode(v.Num, code, colour));
  if (Result.Str = '#VALUE!') and IsDateCode(code) then Result := ErrValue;
  if (FormulaDialect = fdOpen) and (Pos('?/', code) > 0) and (Abs(v.Num) >= 1e12) then Result := ErrValue;
end;

{ VALUE(text): a number written as text, with thousands separators, a currency sign, a percent or as a date }
function FnValue(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
  d: Double;
begin
  v := a[0].Eval(s);
  if v.Kind in [vkErr, vkNA] then exit(v);
  if (v.Kind = vkNum) and not v.IsBool then exit(NumValue(v.Num));
  if (v.Kind <> vkStr) or not TextNumber(v.Str, d) then exit(ErrValue);
  Result := NumValue(d);
end;

const
  Windows1252: array[128..159] of Word = ($20AC, 0, $201A, $0192, $201E, $2026, $2020, $2021, $02C6, $2030, $0160,
    $2039, $0152, 0, $017D, 0, 0, $2018, $2019, $201C, $201D, $2022, $2013, $2014, $02DC, $2122, $0161, $203A, $0153, 0,
    $017E, $0178);

function FnChar(const a: TNodeArray; s: TCellSource): TValue;
var
  d: Double;
  bad: TValue;
  n: Integer;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  n := Trunc(d);
  if (n < 1) or (n > 255) then exit(ErrValue);
  if n < 128 then exit(StrValue(Chr(n)));
  { as Windows has them, which is what a workbook made there means: 128 to 159 are not the control characters }
  if (FormulaDialect = fdOpen) and (n <= 159) and (Windows1252[n] <> 0) then n := Windows1252[n];
  Result := StrValue(UTF8Encode(WideString(WideChar(n))));
end;

function FnCode(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  bad: TValue;
  w: WideString;
  n: Integer;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  w := UTF8Decode(t);
  if w = '' then exit(ErrValue);
  if FormulaDialect = fdOpen then
    for n := 128 to 159 do
      if Windows1252[n] = Ord(w[1]) then exit(NumValue(n));
  Result := NumValue(Ord(w[1]));
end;

{ ---------------------------------------------------------------- numbers and statistics }

function FnCountBlank(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  i: Integer;
  n: Int64;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  n := Int64(t.FullRows) * t.FullCols - Length(t.V);
  for i := 0 to High(t.V) do
    if t.V[i].IsEmpty or ((t.V[i].Kind = vkStr) and (t.V[i].Str = '')) then Inc(n);
  Result := NumValue(n);
end;

function ExtremeIfs(const a: TNodeArray; s: TCellSource; biggest: Boolean): TValue;
var
  t: TTable;
  keep: array of Boolean;
  i: Integer;
  best: Double;
  any: Boolean;
  bad: TValue;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  SetLength(keep, Length(t.V));
  if not MeetsAll(a, s, 1, t.Rows, t.Cols, keep, bad) then exit(bad);
  any := False;
  best := 0;
  for i := 0 to High(t.V) do
    if keep[i] then
    begin
      if t.V[i].Kind = vkErr then exit(t.V[i]);
      if (t.V[i].Kind <> vkNum) or t.V[i].IsEmpty then continue;
      if not any or (biggest and (t.V[i].Num > best)) or (not biggest and (t.V[i].Num < best)) then best := t.V[i].Num;
      any := True;
    end;
  Result := NumValue(best);
end;

function FnMaxIfs(const a: TNodeArray; s: TCellSource): TValue; begin Result := ExtremeIfs(a, s, True); end;
function FnMinIfs(const a: TNodeArray; s: TCellSource): TValue; begin Result := ExtremeIfs(a, s, False); end;

function RankOf(const a: TNodeArray; s: TCellSource; average: Boolean): TValue;
var
  x, order, v: Double;
  bad: TValue;
  nums: TDoubles;
  i, before, same: Integer;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not Opt(a, 2, s, 0, order, bad) then exit(bad);
  if not Sorted(a, s, nums, 1, 1) then exit(ErrValue);
  before := 0;
  same := 0;
  for i := 0 to High(nums) do
  begin
    v := nums[i];
    if v = x then Inc(same)
    else if ((order = 0) and (v > x)) or ((order <> 0) and (v < x)) then Inc(before);
  end;
  if same = 0 then exit(NAValue);
  if average then Result := NumValue(before + (same + 1) / 2) else Result := NumValue(before + 1);
end;

function FnRank(const a: TNodeArray; s: TCellSource): TValue; begin Result := RankOf(a, s, False); end;
function FnRankAvg(const a: TNodeArray; s: TCellSource): TValue; begin Result := RankOf(a, s, True); end;

function AtFraction(const v: TDoubles; k: Double): TValue;
var
  pos: Double;
  i: Integer;
begin
  if (Length(v) = 0) or (k < 0) or (k > 1) then exit(ErrValueOf(ecNum));
  pos := k * High(v);
  i := Floor(pos);
  if i >= High(v) then exit(NumValue(v[High(v)]));
  Result := NumValue(v[i] + (pos - i) * (v[i + 1] - v[i]));
end;

function FnPercentile(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TDoubles;
  k: Double;
  bad: TValue;
begin
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  if not Sorted(a, s, v, 0, 0) then exit(ErrValue);
  Result := AtFraction(v, k);
end;

function FnQuartile(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TDoubles;
  k: Double;
  bad: TValue;
begin
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  if not Sorted(a, s, v, 0, 0) then exit(ErrValue);
  Result := AtFraction(v, Trunc(k) / 4);
end;

{ text and truth values are passed over, whether written in or met in cells; one empty cell named alone is an error }
function FnMode(const a: TNodeArray; s: TCellSource): TValue;
var
  vals: array of Double;
  count, i, j, n, best, r, c, r1, c1, r2, c2: Integer;
  v: TValue;
  most: Double;

  procedure Take(const x: TValue);
  begin
    if (x.Kind <> vkNum) or x.IsEmpty or x.IsBool then exit;
    if count >= Length(vals) then SetLength(vals, count * 2 + 16);
    vals[count] := x.Num;
    Inc(count);
  end;

begin
  vals := nil;
  count := 0;
  for i := 0 to High(a) do
    if RectOf(a[i], s, r1, c1, r2, c2) then
    begin
      ClipLines(s, r1, c1, r2, c2);
      for r := r1 to r2 do
        for c := c1 to c2 do
        begin
          v := s.CellValue(r, c);
          if v.Kind in [vkErr, vkNA] then exit(v);
          if IsCellRef(a[i]) and v.IsEmpty then exit(ErrValue);
          Take(v);
        end;
    end
    else
    begin
      v := a[i].Eval(s);
      if v.Kind in [vkErr, vkNA] then exit(v);
      Take(v);
    end;
  best := 1;
  most := 0;
  { the first of the values that come most often }
  for i := 0 to count - 1 do
  begin
    n := 0;
    for j := i to count - 1 do if vals[j] = vals[i] then Inc(n);
    if n > best then begin best := n; most := vals[i]; end;
  end;
  if best = 1 then exit(NAValue);
  Result := NumValue(most);
end;

function FnStdevPop(const a: TNodeArray; s: TCellSource): TValue; begin Result := Variance(a, s, False, True); end;
function FnVarPop(const a: TNodeArray; s: TCellSource): TValue; begin Result := Variance(a, s, False, False); end;

{ towards the multiple of step above (up) or below, allowing for what a division leaves over }
function Multiple(x, step: Double; up: Boolean): Double;
var
  q, slack: Double;
begin
  q := x / step;
  slack := 1E-9 * Max(Abs(q), 1);
  if up then Result := Ceil(q - slack) * step else Result := Floor(q + slack) * step;
end;

function CeilingFloor(const a: TNodeArray; s: TCellSource; up: Boolean): TValue;
var
  x, step: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not Opt(a, 1, s, 1, step, bad) then exit(bad);
  if (step = 0) and (x <> 0) and not up and (FormulaDialect = fdOpen) then exit(ErrValueOf(ecDiv0));
  if (x = 0) or (step = 0) then exit(NumValue(0));
  if (x > 0) and (step < 0) then exit(ErrValueOf(ecNum));
  Result := NumValue(Multiple(x, step, up));
end;

function FnCeiling(const a: TNodeArray; s: TCellSource): TValue; begin Result := CeilingFloor(a, s, True); end;
function FnFloorF(const a: TNodeArray; s: TCellSource): TValue; begin Result := CeilingFloor(a, s, False); end;

function CeilingFloorMath(const a: TNodeArray; s: TCellSource; up: Boolean): TValue;
var
  x, step, mode: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not Opt(a, 1, s, 1, step, bad) then exit(bad);
  if not Opt(a, 2, s, 0, mode, bad) then exit(bad);
  if (x = 0) or (step = 0) then exit(NumValue(0));
  if (x < 0) and (mode <> 0) then up := not up;
  Result := NumValue(Multiple(x, Abs(step), up));
end;

function FnCeilingMath(const a: TNodeArray; s: TCellSource): TValue; begin Result := CeilingFloorMath(a, s, True); end;
function FnFloorMath(const a: TNodeArray; s: TCellSource): TValue; begin Result := CeilingFloorMath(a, s, False); end;

function FnMRound(const a: TNodeArray; s: TCellSource): TValue;
var
  x, m: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, m, bad) then exit(bad);
  if (x = 0) or (m = 0) then exit(NumValue(0));
  if (x > 0) <> (m > 0) then exit(ErrValueOf(ecNum));
  Result := NumValue(Int(x / m + 0.5 + 1E-9) * m);
end;

function EvenOdd(const a: TNodeArray; s: TCellSource; odd_: Boolean): TValue;
var
  x, n: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  n := Ceil(Abs(x) - 1E-9);
  if odd_ then begin if Frac(n / 2) = 0 then n := n + 1; end
  else if Frac(n / 2) <> 0 then n := n + 1;
  if x < 0 then n := -n;
  Result := NumValue(n);
end;

function FnEven(const a: TNodeArray; s: TCellSource): TValue; begin Result := EvenOdd(a, s, False); end;
function FnOdd(const a: TNodeArray; s: TCellSource): TValue; begin Result := EvenOdd(a, s, True); end;

function FnQuotient(const a: TNodeArray; s: TCellSource): TValue;
var
  x, y: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, y, bad) then exit(bad);
  if y = 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(Int(x / y));
end;

function GcdLcm(const a: TNodeArray; s: TCellSource; lcm: Boolean): TValue;
var
  acc: TCollectAcc;
  i: Integer;
  r, v: Int64;

  function Gcd(x, y: Int64): Int64;
  var
    t: Int64;
  begin
    while y <> 0 do begin t := x mod y; x := y; y := t; end;
    Result := x;
  end;

begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) then exit(ErrValue);
    if lcm then r := 1 else r := 0;
    for i := 0 to High(acc.Vals) do
    begin
      if (acc.Vals[i] < 0) or (acc.Vals[i] > 1E15) then exit(ErrValueOf(ecNum));
      v := Trunc(acc.Vals[i]);
      if not lcm then r := Gcd(r, v)
      else if v = 0 then r := 0
      else if r <> 0 then
      begin
        if r / Gcd(r, v) * v > 9E15 then exit(ErrValueOf(ecNum));
        r := r div Gcd(r, v) * v;
      end;
    end;
    Result := NumValue(r);
  finally
    acc.Free;
  end;
end;

function FnGcd(const a: TNodeArray; s: TCellSource): TValue; begin Result := GcdLcm(a, s, False); end;
function FnLcm(const a: TNodeArray; s: TCellSource): TValue; begin Result := GcdLcm(a, s, True); end;

function FnRandBetween(const a: TNodeArray; s: TCellSource): TValue;
var
  lo, hi: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, lo, bad) then exit(bad);
  if not ArgNumber(a[1], s, hi, bad) then exit(bad);
  lo := Ceil(lo);
  hi := Floor(hi);
  if (hi < lo) or (hi - lo > 2E9) then exit(ErrValueOf(ecNum));
  Result := NumValue(lo + Random(Trunc(hi - lo) + 1));
end;

function FnSumSq(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
  i: Integer;
  r: Double;
begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) then exit(ErrValue);
    r := 0;
    for i := 0 to High(acc.Vals) do r := r + Sqr(acc.Vals[i]);
    Result := NumValue(r);
  finally
    acc.Free;
  end;
end;

{ ---------------------------------------------------------------- dates }

function ArgDate(node: TNode; s: TCellSource; out serial: Integer; out bad: TValue): Boolean;
var
  d: Double;
begin
  serial := 0;
  Result := ArgNumber(node, s, d, bad);
  if not Result then exit;
  if (d < 0) or (d > 2958465) then begin bad := ErrValueOf(ecNum); exit(False); end;
  serial := Trunc(d);
end;

{ 0 = Sunday }
function DayOfWeekOf(serial: Integer): Integer;
begin
  Result := (serial + DateShift - 1) mod 7;
  if Result < 0 then Inc(Result, 7);
end;

function LastDay(y, m: Integer): Integer;
const
  Days: array[1..12] of Integer = (31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31);
begin
  Result := Days[m];
  if (m = 2) and IsLeapYear(y) then Result := 29;
end;

{ the same day of a month some months on, the last one where it has fewer }
function MonthsOn(serial, months: Integer; toEnd: Boolean): TValue;
var
  y, m, d, n, r: Integer;
begin
  { day 0 is the "0 January" 1900 an empty cell stands for }
  if (serial = 0) and (DateShift = 0) then begin y := 1900; m := 1; d := 0; end
  else if not SerialToDate(serial, y, m, d) then exit(ErrValueOf(ecNum));
  if Abs(months) > 100000 then exit(ErrValueOf(ecNum));
  n := y * 12 + m - 1 + months;
  y := n div 12;
  m := n mod 12 + 1;
  if (y < 1900) or (y > LastYear) then exit(ErrValueOf(ecNum));
  if toEnd or (d > LastDay(y, m)) then d := LastDay(y, m);
  { counted from day 0, Excel's EOMONTH takes February 1900 to end on the 28th }
  if (serial = 0) and (y = 1900) and (m = 2) then d := 28;
  r := DateToSerial(y, m, d);
  if r = 0 then exit(ErrValueOf(ecNum));
  Result := NumValue(r);
end;

function MonthFunction(const a: TNodeArray; s: TCellSource; toEnd: Boolean): TValue;
var
  serial: Integer;
  months: Double;
  bad: TValue;
begin
  if not ArgDate(a[0], s, serial, bad) then exit(bad);
  if not ArgNumber(a[1], s, months, bad) then exit(bad);
  Result := MonthsOn(serial, Trunc(months), toEnd);
end;

function FnEDate(const a: TNodeArray; s: TCellSource): TValue; begin Result := MonthFunction(a, s, False); end;
function FnEoMonth(const a: TNodeArray; s: TCellSource): TValue; begin Result := MonthFunction(a, s, True); end;

function FnDays(const a: TNodeArray; s: TCellSource): TValue;
var
  d1, d2: Integer;
  bad: TValue;
begin
  if not ArgDate(a[0], s, d1, bad) then exit(bad);
  if not ArgDate(a[1], s, d2, bad) then exit(bad);
  Result := NumValue(d1 - d2);
end;

function HolidayList(const a: TNodeArray; i: Integer; s: TCellSource; list: TStrings; out bad: TValue): Boolean;
var
  r1, c1, r2, c2, r, c: Integer;

  function Take(const v: TValue): Boolean;
  var
    n: Integer;
    d: Double;
  begin
    Result := True;
    if v.IsEmpty then exit;
    if v.Kind = vkNum then list.Add(IntToStr(Trunc(v.Num)))
    else if (v.Kind = vkStr) and ParseDate(v.Str, n) then list.Add(IntToStr(n))       { dates written as text count }
    else if (v.Kind = vkStr) and TextNumber(v.Str, d) then list.Add(IntToStr(Trunc(d)))
    else
    begin
      if v.Kind = vkNA then bad := NAValue else if v.Kind = vkErr then bad := v else bad := ErrValue;
      Result := False;
    end;
  end;

begin
  Result := True;
  if i > High(a) then exit;
  if not RectOf(a[i], s, r1, c1, r2, c2) then exit(Take(a[i].Eval(s)));
  ClipLines(s, r1, c1, r2, c2);
  for r := r1 to r2 do
    for c := c1 to c2 do
      if not Take(s.CellValue(r, c)) then exit(False);
end;

function IsWorkDay(serial: Integer; holidays: TStringList): Boolean;
begin
  Result := not (DayOfWeekOf(serial) in [0, 6]) and (holidays.IndexOf(IntToStr(serial)) < 0);
end;

function FnNetworkDays(const a: TNodeArray; s: TCellSource): TValue;
var
  d1, d2, i, n, sign_: Integer;
  bad: TValue;
  holidays: TStringList;
begin
  if not ArgDate(a[0], s, d1, bad) then exit(bad);
  if not ArgDate(a[1], s, d2, bad) then exit(bad);
  if Abs(d2 - d1) > 200000 then exit(ErrValueOf(ecNum));
  sign_ := 1;
  if d2 < d1 then begin i := d1; d1 := d2; d2 := i; sign_ := -1; end;
  holidays := TStringList.Create;
  try
    holidays.Sorted := True;
    holidays.Duplicates := dupIgnore;
    if not HolidayList(a, 2, s, holidays, bad) then exit(bad);
    n := 0;
    for i := d1 to d2 do if IsWorkDay(i, holidays) then Inc(n);
    Result := NumValue(sign_ * n);
  finally
    holidays.Free;
  end;
end;

function FnWorkDay(const a: TNodeArray; s: TCellSource): TValue;
var
  d, n, stepping: Integer;
  days: Double;
  bad: TValue;
  holidays: TStringList;
begin
  if not ArgDate(a[0], s, d, bad) then exit(bad);
  if not ArgNumber(a[1], s, days, bad) then exit(bad);
  if Abs(days) > 100000 then exit(ErrValueOf(ecNum));
  n := Trunc(days);
  if n < 0 then stepping := -1 else stepping := 1;
  holidays := TStringList.Create;
  try
    holidays.Sorted := True;
    holidays.Duplicates := dupIgnore;
    if not HolidayList(a, 2, s, holidays, bad) then exit(bad);
    n := Abs(n);
    while n > 0 do
    begin
      Inc(d, stepping);
      if (d < 1) or (d > 2958465) then exit(ErrValueOf(ecNum));
      if IsWorkDay(d, holidays) then Dec(n);
    end;
    Result := NumValue(d);
  finally
    holidays.Free;
  end;
end;

function FnDateDif(const a: TNodeArray; s: TCellSource): TValue;
var
  d1, d2, y1, m1, dd1, y2, m2, dd2, months, anchor: Integer;
  what: string;
  bad: TValue;
begin
  if not ArgDate(a[0], s, d1, bad) then exit(bad);
  if not ArgDate(a[1], s, d2, bad) then exit(bad);
  if not ArgString(a[2], s, what, bad) then exit(bad);
  if (d2 < d1) or not SerialToDate(d1, y1, m1, dd1) or not SerialToDate(d2, y2, m2, dd2) then exit(ErrValueOf(ecNum));
  what := UpperCase(what);
  months := (y2 - y1) * 12 + m2 - m1;
  if dd2 < dd1 then Dec(months);
  if what = 'D' then exit(NumValue(d2 - d1));
  if what = 'M' then exit(NumValue(months));
  if what = 'Y' then exit(NumValue(months div 12));
  if what = 'YM' then exit(NumValue(months mod 12));
  if what = 'MD' then
  begin
    if dd2 >= dd1 then exit(NumValue(dd2 - dd1));
    if m2 = 1 then anchor := LastDay(y2 - 1, 12) else anchor := LastDay(y2, m2 - 1);
    exit(NumValue(anchor - dd1 + dd2));
  end;
  if what = 'YD' then
  begin
    if (m2 < m1) or ((m2 = m1) and (dd2 < dd1)) then Dec(y2);
    anchor := DateToSerial(y2, m1, Min(dd1, LastDay(y2, m1)));
    exit(NumValue(d2 - anchor));
  end;
  Result := ErrValueOf(ecNum);
end;

{ the week that 1 January is in is week 1; weeks start on Sunday (1) or Monday (2) }
function FnIsoWeekNum(const a: TNodeArray; s: TCellSource): TValue; forward;

function FnWeekNum(const a: TNodeArray; s: TCellSource): TValue;
var
  d, y, m, day, first, start: Integer;
  ty: Double;
  bad: TValue;
begin
  if not ArgDate(a[0], s, d, bad) then exit(bad);
  if not Opt(a, 1, s, 1, ty, bad) then exit(bad);
  { 21 is the ISO week; 1 and 17 begin on Sunday, 2 and 11 on Monday, 12 to 16 on Tuesday to Saturday }
  if (Trunc(ty) = 21) and (FormulaDialect = fdOpen) then exit(FnIsoWeekNum(a, s));
  case Trunc(ty) of
    1, 17: start := 0;
    2, 11: start := 1;
    12..16: start := Trunc(ty) - 10;
  else
    exit(ErrValueOf(ecNum));
  end;
  if not SerialToDate(d, y, m, day) then exit(ErrValueOf(ecNum));
  first := DateToSerial(y, 1, 1);
  start := (DayOfWeekOf(first) - start + 7) mod 7;
  Result := NumValue((d - first + start) div 7 + 1);
end;

{ ISO 8601: a week belongs to the year its Thursday is in }
function FnIsoWeekNum(const a: TNodeArray; s: TCellSource): TValue;
var
  d, thursday, y, m, day: Integer;
  bad: TValue;
begin
  if not ArgDate(a[0], s, d, bad) then exit(bad);
  thursday := d - (DayOfWeekOf(d) + 6) mod 7 + 3;
  if (thursday < 1) and (DateShift = 0) then exit(NumValue(52));      { the first days Excel counts are in 1899's week 52 }
  if not SerialToDate(thursday, y, m, day) then exit(ErrValueOf(ecNum));
  Result := NumValue((thursday - DateToSerial(y, 1, 1)) div 7 + 1);
end;

function FnYearFrac(const a: TNodeArray; s: TCellSource): TValue;
var
  d1, d2, y1, m1, dd1, y2, m2, dd2, i, basis, length_: Integer;
  b: Double;
  bad: TValue;
  r: Double;
  leap: Boolean;
begin
  if not ArgDate(a[0], s, d1, bad) then exit(bad);
  if not ArgDate(a[1], s, d2, bad) then exit(bad);
  if not Opt(a, 2, s, 0, b, bad) then exit(bad);
  basis := Trunc(b);
  if d2 < d1 then begin i := d1; d1 := d2; d2 := i; end;
  if (basis < 0) or (basis > 4) or not SerialToDate(d1, y1, m1, dd1) or not SerialToDate(d2, y2, m2, dd2) then
    exit(ErrValueOf(ecNum));
  case basis of
    0, 4:
      begin
        if basis = 0 then
        begin
          if (m1 = 2) and (dd1 = LastDay(y1, 2)) then
          begin
            if (m2 = 2) and (dd2 = LastDay(y2, 2)) then dd2 := 30;
            dd1 := 30;
          end;
          if (dd2 = 31) and (dd1 >= 30) then dd2 := 30;
          if dd1 = 31 then dd1 := 30;
        end
        else
        begin
          dd1 := Min(dd1, 30);
          dd2 := Min(dd2, 30);
        end;
        r := ((y2 - y1) * 360 + (m2 - m1) * 30 + dd2 - dd1) / 360;
      end;
    1:
      if (y1 = y2) or ((y2 = y1 + 1) and ((m2 < m1) or ((m2 = m1) and (dd2 <= dd1)))) then
      begin
        { within a year: 366 when a 29 February falls in it }
        leap := (IsLeapYear(y1) and (y1 = y2)) or (IsLeapYear(y1) and (m1 <= 2)) or
          (IsLeapYear(y2) and ((m2 > 2) or ((m2 = 2) and (dd2 = 29))));
        if leap then length_ := 366 else length_ := 365;
        r := (d2 - d1) / length_;
      end
      else
        r := (d2 - d1) / ((DateToSerial(y2 + 1, 1, 1) - DateToSerial(y1, 1, 1)) / (y2 - y1 + 1));
    2: r := (d2 - d1) / 360;
  else
    r := (d2 - d1) / 365;
  end;
  Result := NumValue(r);
end;

{ ---------------------------------------------------------------- money }

function Grown(rate, periods: Double): Double;
begin
  Result := Power(1 + rate, periods);
end;

function PaymentOf(rate, n, pv, fv, due: Double): Double;
begin
  if rate = 0 then exit(-(pv + fv) / n);
  Result := -(pv * Grown(rate, n) + fv) * rate / ((1 + rate * due) * (Grown(rate, n) - 1));
end;

function FutureOf(rate, n, pmt, pv, due: Double): Double;
begin
  if rate = 0 then exit(-(pv + pmt * n));
  Result := -(pv * Grown(rate, n) + pmt * (1 + rate * due) * (Grown(rate, n) - 1) / rate);
end;

{ the arguments as numbers, the ones left out 0 }
function Numbers(const a: TNodeArray; s: TCellSource; var v: array of Double; out bad: TValue): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(v) do
    if not Opt(a, i, s, v[i], v[i], bad) then exit(False);
  Result := True;
end;

function Money(d: Double): TValue;
begin
  if IsNan(d) or IsInfinite(d) then Result := ErrValueOf(ecNum) else Result := NumValue(d);
end;

{ PMT(rate; periods; present; [future]; [due]) }
function FnPmt(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..4] of Double = (0, 0, 0, 0, 0);
  bad: TValue;
begin
  if not Numbers(a, s, v, bad) then exit(bad);
  if (v[1] = 0) or (v[0] <= -1) then exit(ErrValueOf(ecNum));
  Result := Money(PaymentOf(v[0], v[1], v[2], v[3], Ord(v[4] <> 0)));
end;

{ PV(rate; periods; payment; [future]; [due]) }
function FnPv(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..4] of Double = (0, 0, 0, 0, 0);
  bad: TValue;
  due: Double;
begin
  if not Numbers(a, s, v, bad) then exit(bad);
  if v[0] <= -1 then exit(ErrValueOf(ecNum));
  due := Ord(v[4] <> 0);
  if v[0] = 0 then exit(Money(-(v[3] + v[2] * v[1])));
  Result := Money(-(v[3] + v[2] * (1 + v[0] * due) * (Grown(v[0], v[1]) - 1) / v[0]) / Grown(v[0], v[1]));
end;

{ FV(rate; periods; payment; [present]; [due]) }
function FnFv(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..4] of Double = (0, 0, 0, 0, 0);
  bad: TValue;
begin
  if not Numbers(a, s, v, bad) then exit(bad);
  if v[0] <= -1 then exit(ErrValueOf(ecNum));
  Result := Money(FutureOf(v[0], v[1], v[2], v[3], Ord(v[4] <> 0)));
end;

{ NPER(rate; payment; present; [future]; [due]) }
function FnNper(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..4] of Double = (0, 0, 0, 0, 0);
  bad: TValue;
  c, top, bottom: Double;
begin
  if not Numbers(a, s, v, bad) then exit(bad);
  if v[0] = 0 then
  begin
    if v[1] = 0 then exit(ErrValueOf(ecNum));
    exit(Money(-(v[2] + v[3]) / v[1]));
  end;
  if v[0] <= -1 then exit(ErrValueOf(ecNum));
  c := v[1] * (1 + v[0] * Ord(v[4] <> 0));
  top := c - v[3] * v[0];
  bottom := v[2] * v[0] + c;
  if (bottom = 0) or (top / bottom <= 0) then exit(ErrValueOf(ecNum));
  Result := Money(Ln(top / bottom) / Ln(1 + v[0]));
end;

{ RATE(periods; payment; present; [future]; [due]; [guess]), by Newton }
function FnRate(const a: TNodeArray; s: TCellSource): TValue;
var
  v: array[0..5] of Double = (0, 0, 0, 0, 0, 0.1);
  bad: TValue;
  r, f, slope, next, due: Double;
  i: Integer;

  function Left_(rate: Double): Double;
  begin
    if Abs(rate) < 1E-10 then Result := v[2] + v[1] * v[0] + v[3]
    else Result := v[2] * Grown(rate, v[0]) + v[1] * (1 + rate * due) * (Grown(rate, v[0]) - 1) / rate + v[3];
  end;

begin
  if not Numbers(a, s, v, bad) then exit(bad);
  if v[0] <= 0 then exit(ErrValueOf(ecNum));
  due := Ord(v[4] <> 0);
  r := v[5];
  for i := 1 to 100 do
  begin
    if (r <= -1) or (Abs(r) > 1E6) then break;
    f := Left_(r);
    slope := (Left_(r + 1E-7) - f) / 1E-7;
    if (slope = 0) or IsNan(slope) or IsInfinite(slope) then break;
    next := r - f / slope;
    if Abs(next - r) < 1E-10 then exit(Money(next));
    r := next;
  end;
  Result := ErrValueOf(ecNum);
end;

{ IPMT and PPMT(rate; period; periods; present; [future]; [due]) }
function PartOfPayment(const a: TNodeArray; s: TCellSource; principal: Boolean): TValue;
var
  v: array[0..5] of Double = (0, 0, 0, 0, 0, 0);
  bad: TValue;
  due, pmt, interest: Double;
  per: Integer;
begin
  if not Numbers(a, s, v, bad) then exit(bad);
  per := Trunc(v[1]);
  if (v[0] <= -1) or (v[2] <= 0) or (per < 1) or (per > v[2]) then exit(ErrValueOf(ecNum));
  due := Ord(v[5] <> 0);
  pmt := PaymentOf(v[0], v[2], v[3], v[4], due);
  if due = 0 then interest := FutureOf(v[0], per - 1, pmt, v[3], 0) * v[0]
  else if per = 1 then interest := 0
  else interest := (FutureOf(v[0], per - 2, pmt, v[3], 1) - pmt) * v[0];
  if principal then Result := Money(pmt - interest) else Result := Money(interest);
end;

function FnIpmt(const a: TNodeArray; s: TCellSource): TValue; begin Result := PartOfPayment(a, s, False); end;
function FnPpmt(const a: TNodeArray; s: TCellSource): TValue; begin Result := PartOfPayment(a, s, True); end;

{ NPV(rate; values...): each a period further off, the first one period }
function FnNpv(const a: TNodeArray; s: TCellSource): TValue;
var
  rate, r: Double;
  bad: TValue;
  acc: TCollectAcc;
  sub: TNodeArray;
  i, r1, c1, r2, c2, row, col: Integer;
  v: TValue;
begin
  if not ArgNumber(a[0], s, rate, bad) then exit(bad);
  if rate = -1 then exit(ErrValueOf(ecDiv0));
  SetLength(sub, 1);
  acc := TCollectAcc.Create;
  try
    { the payments follow each other along the rows of a block, not down its columns }
    for i := 1 to High(a) do
      if RectOf(a[i], s, r1, c1, r2, c2) then
      begin
        ClipLines(s, r1, c1, r2, c2);
        for row := r1 to r2 do
          for col := c1 to c2 do
          begin
            v := s.CellValue(row, col);
            if v.Kind in [vkErr, vkNA] then exit(v);
            if (v.Kind = vkNum) and not v.IsEmpty then acc.Add(v);
          end;
      end
      else
      begin
        sub[0] := a[i];
        if not Gather(sub, s, acc) then exit(ErrValue);
      end;
    r := 0;
    for i := 0 to High(acc.Vals) do r := r + acc.Vals[i] / Power(1 + rate, i + 1);
    Result := Money(r);
  finally
    acc.Free;
  end;
end;

{ the rate at which the flows, at these times in periods, are worth nothing }
function SolveFlows(const flow, at_: TDoubles; guess: Double): TValue;
var
  r, f, slope, next: Double;
  i, k: Integer;
  gain, loss: Boolean;
begin
  gain := False;
  loss := False;
  for i := 0 to High(flow) do
  begin
    if flow[i] > 0 then gain := True;
    if flow[i] < 0 then loss := True;
  end;
  if not (gain and loss) then exit(ErrValueOf(ecNum));
  r := guess;
  for k := 1 to 200 do
  begin
    if (r <= -1) or (Abs(r) > 1E6) then break;
    f := 0;
    slope := 0;
    for i := 0 to High(flow) do
    begin
      f := f + flow[i] / Power(1 + r, at_[i]);
      slope := slope - at_[i] * flow[i] / Power(1 + r, at_[i] + 1);
    end;
    if (slope = 0) or IsNan(slope) or IsInfinite(slope) then break;
    next := r - f / slope;
    if next <= -1 then next := (r - 1) / 2;
    if Abs(next - r) < 1E-10 then exit(Money(next));
    r := next;
  end;
  Result := ErrValueOf(ecNum);
end;

{ IRR(values; [guess]) }
function FnIrr(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  flow, at_: TDoubles;
  guess: Double;
  bad: TValue;
  i, n: Integer;
begin
  if not ReadTable(a[0], s, t) then exit(ErrValue);
  if not Opt(a, 1, s, 0.1, guess, bad) then exit(bad);
  SetLength(flow, Length(t.V));
  SetLength(at_, Length(t.V));
  n := 0;
  for i := 0 to High(t.V) do
  begin
    if t.V[i].Kind in [vkErr, vkNA] then exit(t.V[i]);
    if (t.V[i].Kind <> vkNum) or t.V[i].IsEmpty then continue;
    flow[n] := t.V[i].Num;
    at_[n] := n;
    Inc(n);
  end;
  SetLength(flow, n);
  SetLength(at_, n);
  Result := SolveFlows(flow, at_, guess);
end;

{ values and their dates, as flows at times in years from the first }
function DatedFlows(values, dates: TNode; s: TCellSource; out flow, at_: TDoubles; out bad: TValue): Boolean;
var
  v, d: TTable;
  i: Integer;
begin
  Result := False;
  bad := ErrValueOf(ecNum);
  if not ReadTable(values, s, v) or not ReadTable(dates, s, d) or (Length(v.V) <> Length(d.V)) or (Length(v.V) = 0) then exit;
  SetLength(flow, Length(v.V));
  SetLength(at_, Length(v.V));
  for i := 0 to High(v.V) do
  begin
    if (v.V[i].Kind <> vkNum) or (d.V[i].Kind <> vkNum) or d.V[i].IsEmpty then exit;
    flow[i] := v.V[i].Num;
    at_[i] := (Trunc(d.V[i].Num) - Trunc(d.V[0].Num)) / 365;
  end;
  Result := True;
end;

function FnXNpv(const a: TNodeArray; s: TCellSource): TValue;
var
  rate, r: Double;
  flow, at_: TDoubles;
  bad: TValue;
  i: Integer;
begin
  if not ArgNumber(a[0], s, rate, bad) then exit(bad);
  if (rate <= -1) or not DatedFlows(a[1], a[2], s, flow, at_, bad) then exit(ErrValueOf(ecNum));
  r := 0;
  for i := 0 to High(flow) do r := r + flow[i] / Power(1 + rate, at_[i]);
  Result := Money(r);
end;

function FnXIrr(const a: TNodeArray; s: TCellSource): TValue;
var
  guess: Double;
  flow, at_: TDoubles;
  bad: TValue;
begin
  if not Opt(a, 2, s, 0.1, guess, bad) then exit(bad);
  if not DatedFlows(a[0], a[1], s, flow, at_, bad) then exit(bad);
  Result := SolveFlows(flow, at_, guess);
end;

{ ---------------------------------------------------------------- references }

{ OFFSET(reference; rows; columns; [height]; [width]) }
function RefOffset(const a: TNodeArray; s: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
var
  rows, cols, h, w: Double;
  bad: TValue;
  sheet: Integer;
  br1, bc1, br2, bc2: Integer;
  nr, nc: Int64;
begin
  Result := False;
  r1 := 0; c1 := 0; r2 := 0; c2 := 0;
  if not ArgNumber(a[1], s, rows, bad) or not ArgNumber(a[2], s, cols, bad) then exit;
  s.Active := 0;
  if not RectOf(a[0], s, br1, bc1, br2, bc2) then exit;
  sheet := s.Active;
  s.Active := 0;
  if not Opt(a, 3, s, br2 - br1 + 1, h, bad) or not Opt(a, 4, s, bc2 - bc1 + 1, w, bad) then exit;
  if (Abs(rows) > MaxRow) or (Abs(cols) > MaxCol) or (Abs(h) < 1) or (Abs(w) < 1) or (Abs(h) > MaxRow) or (Abs(w) > MaxCol) then exit;
  nr := Int64(br1) + Trunc(rows);
  nc := Int64(bc1) + Trunc(cols);
  if h < 0 then nr := nr + Trunc(h) + 1;
  if w < 0 then nc := nc + Trunc(w) + 1;
  if (nr < 1) or (nc < 1) or (nr + Abs(Trunc(h)) - 1 > MaxRow) or (nc + Abs(Trunc(w)) - 1 > MaxCol) then exit;
  r1 := nr;
  c1 := nc;
  r2 := nr + Abs(Trunc(h)) - 1;
  c2 := nc + Abs(Trunc(w)) - 1;
  s.Active := sheet;
  Result := True;
end;

{ INDIRECT(text; [A1 style]) }
function RefIndirect(const a: TNodeArray; s: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
var
  t: string;
  bad: TValue;
  a1: Boolean;
  f: TFormula;
  pos, i: Integer;
  quoted: Boolean;
begin
  Result := False;
  r1 := 0; c1 := 0; r2 := 0; c2 := 0;
  if not ArgString(a[0], s, t, bad) or not ArgBool(a, 1, s, True, a1, bad) or not a1 then exit;
  quoted := False;
  for i := 1 to Length(t) do
    if t[i] = '''' then quoted := not quoted
    else if (t[i] = '!') and not quoted then t[i] := '.';
  if (t = '') or not CompileFormula('=' + t, f, pos) then exit;
  s.Active := 0;
  Result := f.Reference(s, r1, c1, r2, c2);
  f.Free;
end;

{ what a reference gives when it stands by itself: its one cell }
function ValueOfRef(const a: TNodeArray; s: TCellSource; ref: TRefProc): TValue;
var
  r1, c1, r2, c2, rows, cols, r, c: Integer;
begin
  if not ref(a, s, r1, c1, r2, c2) then exit(ErrValueOf(ecRef));
  if (r1 = r2) and (c1 = c2) then
  begin
    Result := s.CellValue(r1, c1);
    exit;
  end;
  if not s.ArrayMode then
  begin
    { where one value is wanted: the one in the formula's own row or column, as with a range written out }
    if FormulaDialect <> fdOpen then exit(ErrValue);
    if (c1 = c2) and (s.AtRow >= r1) and (s.AtRow <= r2) then exit(s.CellValue(s.AtRow, c1));
    if (r1 = r2) and (s.AtCol >= c1) and (s.AtCol <= c2) then exit(s.CellValue(r1, s.AtCol));
    exit(ErrValue);
  end;
  { inside an array formula: element by element, as a range is }
  rows := r2 - r1 + 1;
  cols := c2 - c1 + 1;
  if s.ArrRows <= 1 then s.ArrRows := Max(s.ArrRows, rows) else if (rows <> 1) and (rows <> s.ArrRows) then s.ArrBad := True;
  if s.ArrCols <= 1 then s.ArrCols := Max(s.ArrCols, cols) else if (cols <> 1) and (cols <> s.ArrCols) then s.ArrBad := True;
  r := s.ArrRow; if rows = 1 then r := 0;
  c := s.ArrCol; if cols = 1 then c := 0;
  if (r >= rows) or (c >= cols) then exit(NAValue);
  Result := s.CellValue(r1 + r, c1 + c);
end;

function FnOffset(const a: TNodeArray; s: TCellSource): TValue; begin Result := ValueOfRef(a, s, @RefOffset); end;
function FnIndirect(const a: TNodeArray; s: TCellSource): TValue; begin Result := ValueOfRef(a, s, @RefIndirect); end;

{ ADDRESS(row; column; [1 $A$1, 2 A$1, 3 $A1, 4 A1]; [A1 style]; [sheet]) }
function FnAddress(const a: TNodeArray; s: TCellSource): TValue;
var
  row, col, kind: Double;
  bad: TValue;
  a1: Boolean;
  sheet, r, letters: string;
  n: Integer;
begin
  if not ArgNumber(a[0], s, row, bad) or not ArgNumber(a[1], s, col, bad) or not Opt(a, 2, s, 1, kind, bad) or
     not ArgBool(a, 3, s, True, a1, bad) then exit(bad);
  if (kind < 1) or (kind > 4) then exit(ErrValue);
  { R1C1: a part that is not fixed is a distance, which may be 0 or backwards, in square brackets }
  if a1 and ((row < 1) or (col < 1)) then exit(ErrValue);
  if not a1 and (((Trunc(kind) in [1, 2]) and (row < 1)) or ((Trunc(kind) in [1, 3]) and (col < 1))) then exit(ErrValue);
  if (row > MaxRow) or (col > MaxCol) or (row < -MaxRow) or (col < -MaxCol) then exit(ErrValue);
  if a1 then
  begin
    letters := '';
    n := Trunc(col);
    while n > 0 do
    begin
      letters := Chr(65 + (n - 1) mod 26) + letters;
      n := (n - 1) div 26;
    end;
    if Trunc(kind) in [1, 3] then r := '$' + letters else r := letters;
    if Trunc(kind) in [1, 2] then r := r + '$';
    r := r + IntToStr(Trunc(row));
  end
  else
  begin
    if Trunc(kind) in [1, 2] then r := 'R' + IntToStr(Trunc(row)) else r := 'R[' + IntToStr(Trunc(row)) + ']';
    if Trunc(kind) in [1, 3] then r := r + 'C' + IntToStr(Trunc(col)) else r := r + 'C[' + IntToStr(Trunc(col)) + ']';
  end;
  if Length(a) > 4 then
  begin
    if not ArgString(a[4], s, sheet, bad) then exit(bad);
    if (Pos(' ', sheet) > 0) or (Pos('''', sheet) > 0) then sheet := '''' + StringReplace(sheet, '''', '''''', [rfReplaceAll]) + '''';
    if FormulaDialect = fdOpen then r := sheet + '!' + r else r := sheet + '.' + r;
  end;
  Result := StrValue(r);
end;

procedure RegisterMore;
begin
  RegisterOFFunc('IFS', 2, 254, @FnIfs);
  RegisterOFFunc('SWITCH', 3, 255, @FnSwitch);
  RegisterOFFunc('IFNA', 2, 2, @FnIfNA);
  RegisterOFFunc('TEXTJOIN', 3, 255, @FnTextJoin);
  RegisterOFFunc('CONCAT', 1, 255, @FnConcat);
  RegisterOFFunc('TEXT', 2, 2, @FnText);
  RegisterOFFunc('VALUE', 1, 1, @FnValue);
  RegisterOFFunc('CHAR', 1, 1, @FnChar);
  RegisterOFFunc('CODE', 1, 1, @FnCode);
  RegisterOFFunc('COUNTBLANK', 1, 1, @FnCountBlank);
  RegisterOFFunc('MAXIFS', 3, 255, @FnMaxIfs);
  RegisterOFFunc('MINIFS', 3, 255, @FnMinIfs);
  RegisterOFFunc('RANK', 2, 3, @FnRank);
  RegisterOFFunc('RANK.EQ', 2, 3, @FnRank);
  RegisterOFFunc('RANK.AVG', 2, 3, @FnRankAvg);
  RegisterOFFunc('PERCENTILE', 2, 2, @FnPercentile);
  RegisterOFFunc('PERCENTILE.INC', 2, 2, @FnPercentile);
  RegisterOFFunc('QUARTILE', 2, 2, @FnQuartile);
  RegisterOFFunc('QUARTILE.INC', 2, 2, @FnQuartile);
  RegisterOFFunc('MODE', 1, 255, @FnMode);
  RegisterOFFunc('STDEV.S', 1, 255, @FnStdevS);
  RegisterOFFunc('STDEV.P', 1, 255, @FnStdevPop);
  RegisterOFFunc('VAR.S', 1, 255, @FnVarS);
  RegisterOFFunc('VAR.P', 1, 255, @FnVarPop);
  RegisterOFFunc('CEILING', 1, 2, @FnCeiling);
  RegisterOFFunc('FLOOR', 1, 2, @FnFloorF);
  RegisterOFFunc('CEILING.MATH', 1, 3, @FnCeilingMath);
  RegisterOFFunc('FLOOR.MATH', 1, 3, @FnFloorMath);
  RegisterOFFunc('MROUND', 2, 2, @FnMRound);
  RegisterOFFunc('EVEN', 1, 1, @FnEven);
  RegisterOFFunc('ODD', 1, 1, @FnOdd);
  RegisterOFFunc('QUOTIENT', 2, 2, @FnQuotient);
  RegisterOFFunc('GCD', 1, 255, @FnGcd);
  RegisterOFFunc('LCM', 1, 255, @FnLcm);
  RegisterOFFunc('RANDBETWEEN', 2, 2, @FnRandBetween);
  RegisterOFFunc('SUMSQ', 1, 255, @FnSumSq);
  RegisterOFFunc('EDATE', 2, 2, @FnEDate);
  RegisterOFFunc('EOMONTH', 2, 2, @FnEoMonth);
  RegisterOFFunc('DAYS', 2, 2, @FnDays);
  RegisterOFFunc('NETWORKDAYS', 2, 3, @FnNetworkDays);
  RegisterOFFunc('WORKDAY', 2, 3, @FnWorkDay);
  RegisterOFFunc('DATEDIF', 3, 3, @FnDateDif);
  RegisterOFFunc('WEEKNUM', 1, 2, @FnWeekNum);
  RegisterOFFunc('ISOWEEKNUM', 1, 1, @FnIsoWeekNum);
  RegisterOFFunc('YEARFRAC', 2, 3, @FnYearFrac);
  RegisterOFFunc('PMT', 3, 5, @FnPmt);
  RegisterOFFunc('PV', 3, 5, @FnPv);
  RegisterOFFunc('FV', 3, 5, @FnFv);
  RegisterOFFunc('NPER', 3, 5, @FnNper);
  RegisterOFFunc('RATE', 3, 6, @FnRate);
  RegisterOFFunc('IPMT', 4, 6, @FnIpmt);
  RegisterOFFunc('PPMT', 4, 6, @FnPpmt);
  RegisterOFFunc('NPV', 2, 255, @FnNpv);
  RegisterOFFunc('IRR', 1, 2, @FnIrr);
  RegisterOFFunc('XNPV', 3, 3, @FnXNpv);
  RegisterOFFunc('XIRR', 2, 3, @FnXIrr);
  RegisterOFFunc('OFFSET', 3, 5, @FnOffset);
  SetRefFunc('OFFSET', @RefOffset);
  RegisterOFFunc('INDIRECT', 1, 2, @FnIndirect);
  SetRefFunc('INDIRECT', @RefIndirect);
  RegisterOFFunc('ADDRESS', 2, 5, @FnAddress);
end;
