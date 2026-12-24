{ included by uFnOpen: Excel's database functions, AGGREGATE, the .INTL working-day functions, the normal
  distribution, and number bases and bits }

{ -------------------------------------------------------------- database functions }

{ one cell of a criteria block against a cell of the data: text with no comparison in front means "begins with" }
function DbMatches(const v, crit: TValue): Boolean;
var
  c: TValue;
begin
  c := crit;
  if (c.Kind = vkStr) and (c.Str <> '') and not (c.Str[1] in ['<', '>', '=']) then c.Str := c.Str + '*';
  Result := Matches(v, c);
end;

{ what: 0 sum, 1 average, 2 count, 3 counta, 4 min, 5 max, 6 product, 7 stdev, 8 stdevp, 9 var, 10 varp, 11 get }
function Database(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  db, crit: TTable;
  field, x, found: TValue;
  column: array of Integer;     { the data column each criteria column speaks of; -1 none }
  nums: array of Double;
  f, r, cr, k, i, n, matches, filled: Integer;
  ok, row: Boolean;
  sum, prod, mean, sq, lo, hi: Double;
begin
  if not ReadTable(a[0], s, db) then exit(ErrValue);
  if not ReadTable(a[2], s, crit) then exit(ErrValue);
  if (db.Rows < 1) or (crit.Rows < 1) then exit(ErrValue);
  f := -1;
  if IsOmitted(a[1]) then
  begin
    if not (what in [2, 3]) then exit(ErrValue);
  end
  else
  begin
    field := a[1].Eval(s);
    if field.Kind in [vkErr, vkNA] then exit(field);
    if field.Kind = vkStr then
    begin
      for k := db.Cols - 1 downto 0 do
        if (db.V[k].Kind = vkStr) and (CompareText(db.V[k].Str, field.Str) = 0) then f := k;
    end
    else f := Trunc(field.Num) - 1;
    if (f < 0) or (f >= db.Cols) then exit(ErrValue);
  end;
  SetLength(column, crit.Cols);
  for k := 0 to crit.Cols - 1 do
  begin
    column[k] := -1;
    if crit.V[k].Kind = vkStr then
      for i := db.Cols - 1 downto 0 do
        if (db.V[i].Kind = vkStr) and (CompareText(db.V[i].Str, crit.V[k].Str) = 0) then column[k] := i;
    { a condition under a heading the data does not have is one worked out by a formula: not supported }
    if column[k] < 0 then
      for cr := 1 to crit.Rows - 1 do
        if not crit.V[cr * crit.Cols + k].IsEmpty then exit(ErrValue);
  end;
  n := 0;
  matches := 0;
  filled := 0;
  nums := nil;
  SetLength(nums, db.Rows);
  found := EmptyValue;
  for r := 1 to db.Rows - 1 do
  begin
    ok := crit.Rows = 1;
    for cr := 1 to crit.Rows - 1 do
    begin
      row := True;
      for k := 0 to crit.Cols - 1 do
      begin
        x := crit.V[cr * crit.Cols + k];
        if x.IsEmpty or (column[k] < 0) then continue;
        if not DbMatches(db.V[r * db.Cols + column[k]], x) then row := False;
      end;
      if row then ok := True;
    end;
    if not ok then continue;
    Inc(matches);
    if f < 0 then continue;
    x := db.V[r * db.Cols + f];
    found := x;
    if x.IsEmpty then continue;
    Inc(filled);
    if (x.Kind in [vkErr, vkNA]) and not (what in [2, 3, 11]) then exit(x);
    if x.Kind <> vkNum then continue;
    nums[n] := x.Num;
    Inc(n);
  end;
  if what = 11 then
  begin
    if matches = 0 then exit(ErrValue);
    if matches > 1 then exit(ErrValueOf(ecNum));
    exit(found);
  end;
  if what = 2 then
    if f < 0 then exit(NumValue(matches)) else exit(NumValue(n));
  if what = 3 then
    if f < 0 then exit(NumValue(matches)) else exit(NumValue(filled));
  sum := 0; prod := 1; lo := 0; hi := 0;
  for i := 0 to n - 1 do
  begin
    sum := sum + nums[i];
    prod := prod * nums[i];
    if (i = 0) or (nums[i] < lo) then lo := nums[i];
    if (i = 0) or (nums[i] > hi) then hi := nums[i];
  end;
  case what of
    0: exit(NumValue(sum));
    4: exit(NumValue(lo));
    5: exit(NumValue(hi));
    6: if n = 0 then exit(NumValue(0)) else exit(NumValue(prod));
  end;
  if (n = 0) or ((what in [7, 9]) and (n < 2)) then exit(ErrValueOf(ecDiv0));
  mean := sum / n;
  if what = 1 then exit(NumValue(mean));
  sq := 0;
  for i := 0 to n - 1 do sq := sq + Sqr(nums[i] - mean);
  if what in [7, 9] then sq := sq / (n - 1) else sq := sq / n;
  if what in [7, 8] then sq := Sqrt(sq);
  Result := NumValue(sq);
end;

function FnDSumX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 0); end;
function FnDAverageX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 1); end;
function FnDCountX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 2); end;
function FnDCountAX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 3); end;
function FnDMinX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 4); end;
function FnDMaxX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 5); end;
function FnDProductX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 6); end;
function FnDStDevX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 7); end;
function FnDStDevPX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 8); end;
function FnDVarX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 9); end;
function FnDVarPX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 10); end;
function FnDGetX(const a: TNodeArray; s: TCellSource): TValue; begin Result := Database(a, s, 11); end;

{ -------------------------------------------------------------- AGGREGATE }

{ the value a fraction of the way through the sorted numbers, leaving out both ends (PERCENTILE.EXC) }
function AtFractionExc(const v: TDoubles; k: Double): TValue;
var
  pos: Double;
  i: Integer;
begin
  pos := k * (Length(v) + 1);
  if (Length(v) = 0) or (pos < 1 - 1e-9) or (pos > Length(v) + 1e-9) then exit(ErrValueOf(ecNum));
  i := Floor(pos + 1e-9);
  if i >= Length(v) then exit(NumValue(v[High(v)]));
  Result := NumValue(v[i - 1] + (pos - i) * (v[i] - v[i - 1]));
end;

{ AGGREGATE(function; options; range...) and, for functions 14 to 19, AGGREGATE(function; options; range; k) }
function FnAggregate(const a: TNodeArray; s: TCellSource): TValue;
var
  d, k, sum, prod, mean, sq: Double;
  bad, v: TValue;
  what, opt, i, j, r, c, r1, c1, r2, c2, n, filled, last, run, best: Integer;
  nums, sorted: TDoubles;
  skipHidden, skipErrors, skipNested: Boolean;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  what := Trunc(d);
  if not ArgNumber(a[1], s, d, bad) then exit(bad);
  opt := Trunc(d);
  if (what < 1) or (what > 19) or (opt < 0) or (opt > 7) then exit(ErrValue);
  skipHidden := opt in [1, 3, 5, 7];
  skipErrors := opt in [2, 3, 6, 7];
  skipNested := opt <= 3;
  last := High(a);
  k := 0;
  if what >= 14 then
  begin
    if Length(a) <> 4 then exit(ErrValue);
    if not ArgNumber(a[3], s, k, bad) then exit(bad);
    last := 2;
  end;
  n := 0;
  filled := 0;
  nums := nil;
  SetLength(nums, 16);
  for i := 2 to last do
  begin
    if not RectOf(a[i], s, r1, c1, r2, c2) then exit(ErrValue);
    ClipLines(s, r1, c1, r2, c2);
    if Int64(r2 - r1 + 1) * (c2 - c1 + 1) > 4000000 then exit(ErrValue);
    for r := r1 to r2 do
    begin
      if skipHidden and (s.RowState(r) <> 0) then continue;
      for c := c1 to c2 do
      begin
        if skipNested and s.IsSubtotal(r, c) then continue;
        v := s.CellValue(r, c);
        if v.IsEmpty then continue;
        if (v.Kind in [vkErr, vkNA]) then
        begin
          if skipErrors then continue;
          if (what <> 2) and (what <> 3) then exit(v);
        end;
        Inc(filled);
        if v.Kind <> vkNum then continue;
        if n >= Length(nums) then SetLength(nums, n * 2);
        nums[n] := v.Num;
        Inc(n);
      end;
    end;
  end;
  SetLength(nums, n);
  if what = 2 then exit(NumValue(n));
  if what = 3 then exit(NumValue(filled));
  if what in [12..19] then
  begin
    sorted := Copy(nums, 0, n);
    if n > 1 then SortDoubles(sorted, 0, n - 1);
    case what of
      12: if n = 0 then exit(ErrValueOf(ecNum)) else exit(AtFraction(sorted, 0.5));
      13:
        begin
          best := 1; run := 1; d := 0;
          { the number met most often, the first of those as they stand }
          for i := 0 to n - 1 do
          begin
            run := 0;
            for j := 0 to n - 1 do if nums[j] = nums[i] then Inc(run);
            if run > best then begin best := run; d := nums[i]; end;
          end;
          if best < 2 then exit(NAValue);
          exit(NumValue(d));
        end;
      14, 15:
        begin
          j := Ceil(k - 1e-9);
          if (j < 1) or (j > n) then exit(ErrValueOf(ecNum));
          if what = 14 then exit(NumValue(sorted[n - j])) else exit(NumValue(sorted[j - 1]));
        end;
      16: exit(AtFraction(sorted, k));
      17: exit(AtFraction(sorted, Trunc(k) / 4));
      18: exit(AtFractionExc(sorted, k));
    else
      exit(AtFractionExc(sorted, Trunc(k) / 4));
    end;
  end;
  sum := 0; prod := 1;
  for i := 0 to n - 1 do
  begin
    sum := sum + nums[i];
    if what = 6 then prod := prod * nums[i];
  end;
  case what of
    4, 5:
      begin
        if n = 0 then exit(NumValue(0));
        d := nums[0];
        for i := 1 to n - 1 do
          if ((what = 4) and (nums[i] > d)) or ((what = 5) and (nums[i] < d)) then d := nums[i];
        exit(NumValue(d));
      end;
    6: if n = 0 then exit(NumValue(0)) else exit(NumValue(prod));
    9: exit(NumValue(sum));
  end;
  if (n = 0) or ((what in [7, 10]) and (n < 2)) then exit(ErrValueOf(ecDiv0));
  mean := sum / n;
  if what = 1 then exit(NumValue(mean));
  sq := 0;
  for i := 0 to n - 1 do sq := sq + Sqr(nums[i] - mean);
  if what in [7, 10] then sq := sq / (n - 1) else sq := sq / n;
  if what in [7, 8] then sq := Sqrt(sq);
  Result := NumValue(sq);
end;

function FnPercentileExc(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TDoubles;
  k: Double;
  bad: TValue;
begin
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  if not Sorted(a, s, v, 0, 0) then exit(ErrValue);
  Result := AtFractionExc(v, k);
end;

function FnQuartileExc(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TDoubles;
  k: Double;
  bad: TValue;
begin
  if not ArgNumber(a[1], s, k, bad) then exit(bad);
  if not Sorted(a, s, v, 0, 0) then exit(ErrValue);
  Result := AtFractionExc(v, Trunc(k) / 4);
end;

{ -------------------------------------------------------------- working days with any weekend }

{ which days are the weekend (0 = Sunday), from Excel's number or its seven characters from Monday }
function WeekendOf(node: TNode; s: TCellSource; var off: array of Boolean; out bad: TValue): Boolean;
var
  v: TValue;
  i, n: Integer;
begin
  Result := False;
  bad := ErrValueOf(ecNum);
  for i := 0 to 6 do off[i] := False;
  n := 1;
  if (node <> nil) and not IsOmitted(node) then
  begin
    v := node.Eval(s);
    if v.Kind in [vkErr, vkNA] then begin bad := v; exit; end;
    if v.Kind = vkStr then
    begin
      bad := ErrValue;
      if (Length(v.Str) <> 7) or (v.Str = '1111111') then exit;
      for i := 1 to 7 do
      begin
        if not (v.Str[i] in ['0', '1']) then exit;
        off[i mod 7] := v.Str[i] = '1';
      end;
      exit(True);
    end;
    n := Trunc(v.Num);
  end;
  if (n >= 1) and (n <= 7) then
  begin
    off[(n + 5) mod 7] := True;          { 1: Saturday and Sunday, 2: Sunday and Monday ... }
    off[(n + 6) mod 7] := True;
  end
  else if (n >= 11) and (n <= 17) then off[n - 11] := True
  else exit;
  Result := True;
end;

function WorkDaysIntl(const a: TNodeArray; s: TCellSource; counting: Boolean): TValue;
var
  d1, d2, i, n, stepping, sign_: Integer;
  days: Double;
  bad: TValue;
  off: array[0..6] of Boolean;
  weekend: TNode;
  holidays: TStringList;

  function Work(d: Integer): Boolean;
  begin
    Result := not off[DayOfWeekOf(d)] and (holidays.IndexOf(IntToStr(d)) < 0);
  end;

begin
  if not ArgDate(a[0], s, d1, bad) then exit(bad);
  if counting then
  begin
    if not ArgDate(a[1], s, d2, bad) then exit(bad);
    if Abs(d2 - d1) > 200000 then exit(ErrValueOf(ecNum));
  end
  else
  begin
    if not ArgNumber(a[1], s, days, bad) then exit(bad);
    if Abs(days) > 100000 then exit(ErrValueOf(ecNum));
  end;
  weekend := nil;
  if Length(a) > 2 then weekend := a[2];
  if not WeekendOf(weekend, s, off, bad) then exit(bad);
  holidays := TStringList.Create;
  try
    holidays.Sorted := True;
    holidays.Duplicates := dupIgnore;
    if not HolidayList(a, 3, s, holidays, bad) then exit(bad);
    if counting then
    begin
      sign_ := 1;
      if d2 < d1 then begin i := d1; d1 := d2; d2 := i; sign_ := -1; end;
      n := 0;
      for i := d1 to d2 do if Work(i) then Inc(n);
      exit(NumValue(sign_ * n));
    end;
    n := Trunc(days);
    if n < 0 then stepping := -1 else stepping := 1;
    n := Abs(n);
    while n > 0 do
    begin
      Inc(d1, stepping);
      if (d1 < 1) or (d1 > 2958465) then exit(ErrValueOf(ecNum));
      if Work(d1) then Dec(n);
    end;
    Result := NumValue(d1);
  finally
    holidays.Free;
  end;
end;

function FnNetworkDaysIntl(const a: TNodeArray; s: TCellSource): TValue; begin Result := WorkDaysIntl(a, s, True); end;
function FnWorkDayIntl(const a: TNodeArray; s: TCellSource): TValue; begin Result := WorkDaysIntl(a, s, False); end;

function FnDays360(const a: TNodeArray; s: TCellSource): TValue;
var
  s1, s2, y1, m1, d1, y2, m2, d2: Integer;
  way: Double;
  bad: TValue;
begin
  if not ArgDate(a[0], s, s1, bad) then exit(bad);
  if not ArgDate(a[1], s, s2, bad) then exit(bad);
  way := 0;
  if Length(a) > 2 then if not ArgNumber(a[2], s, way, bad) then exit(bad);
  if not SerialToDate(s1, y1, m1, d1) or not SerialToDate(s2, y2, m2, d2) then exit(ErrValueOf(ecNum));
  if way <> 0 then
  begin
    if d1 = 31 then d1 := 30;
    if d2 = 31 then d2 := 30;
  end
  else
  begin
    if (d1 = 31) or ((m1 = 2) and (d1 = LastDay(y1, 2))) then d1 := 30;
    if (d2 = 31) and (d1 = 30) then d2 := 30;
  end;
  Result := NumValue((y2 - y1) * 360 + (m2 - m1) * 30 + d2 - d1);
end;

{ -------------------------------------------------------------- the normal distribution }

function NormDensity(z: Double): Double;
begin
  Result := Exp(-z * z / 2) / Sqrt(2 * Pi);
end;

function NormBelow(z: Double): Double;
var
  term, sum, x, q: Double;
  i: Integer;
begin
  x := Abs(z);
  if x > 38 then q := 0
  else if x < 3 then
  begin
    { a series about the middle }
    term := x; sum := x; i := 1;
    while (term > 1e-17 * sum) and (i < 200) do
    begin
      term := term * x * x / (2 * i + 1);
      sum := sum + term;
      Inc(i);
    end;
    q := 0.5 - NormDensity(x) * sum;
  end
  else
  begin
    { the tail as a continued fraction, which holds its accuracy far out }
    sum := x;
    for i := 200 downto 1 do sum := x + i / sum;
    q := NormDensity(x) / sum;
  end;
  if z < 0 then Result := q else Result := 1 - q;
end;

{ p in (0, 1): a rational first guess, then two Halley steps }
function NormInverse(p: Double): Double;
var
  q, r, x, e, u: Double;
  i: Integer;
begin
  if p < 0.02425 then
  begin
    q := Sqrt(-2 * Ln(p));
    x := (((((-7.784894002430293e-3 * q - 3.223964580411365e-1) * q - 2.400758277161838) * q - 2.549732539343734) * q +
      4.374664141464968) * q + 2.938163982698783) /
      ((((7.784695709041462e-3 * q + 3.224671290700398e-1) * q + 2.445134137142996) * q + 3.754408661907416) * q + 1);
  end
  else if p > 0.97575 then exit(-NormInverse(1 - p))
  else
  begin
    q := p - 0.5;
    r := q * q;
    x := (((((-3.969683028665376e+1 * r + 2.209460984245205e+2) * r - 2.759285104469687e+2) * r + 1.383577518672690e+2) * r -
      3.066479806614716e+1) * r + 2.506628277459239) * q /
      (((((-5.447609879822406e+1 * r + 1.615858368580409e+2) * r - 1.556989798598866e+2) * r + 6.680131188771972e+1) * r -
      1.328068155288572e+1) * r + 1);
  end;
  for i := 1 to 2 do
  begin
    e := NormBelow(x) - p;
    u := e * Sqrt(2 * Pi) * Exp(x * x / 2);
    x := x - u / (1 + x * u / 2);
  end;
  Result := x;
end;

{ NORM.DIST(x; mean; sd; cumulative) }
function FnNormDist(const a: TNodeArray; s: TCellSource): TValue;
var
  x, m, sd, cum: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, m, bad) then exit(bad);
  if not ArgNumber(a[2], s, sd, bad) then exit(bad);
  if not ArgNumber(a[3], s, cum, bad) then exit(bad);
  if sd <= 0 then exit(ErrValueOf(ecNum));
  if cum <> 0 then Result := NumValue(NormBelow((x - m) / sd))
  else Result := NumValue(NormDensity((x - m) / sd) / sd);
end;

function FnNormSDist(const a: TNodeArray; s: TCellSource): TValue;
var x, cum: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  cum := 1;
  if Length(a) > 1 then if not ArgNumber(a[1], s, cum, bad) then exit(bad);
  if cum <> 0 then Result := NumValue(NormBelow(x)) else Result := NumValue(NormDensity(x));
end;

function FnNormInv(const a: TNodeArray; s: TCellSource): TValue;
var p, m, sd: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, p, bad) then exit(bad);
  if not ArgNumber(a[1], s, m, bad) then exit(bad);
  if not ArgNumber(a[2], s, sd, bad) then exit(bad);
  if (p <= 0) or (p >= 1) or (sd <= 0) then exit(ErrValueOf(ecNum));
  Result := NumValue(m + sd * NormInverse(p));
end;

function FnNormSInv(const a: TNodeArray; s: TCellSource): TValue;
var p: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, p, bad) then exit(bad);
  if (p <= 0) or (p >= 1) then exit(ErrValueOf(ecNum));
  Result := NumValue(NormInverse(p));
end;

function FnConfidence(const a: TNodeArray; s: TCellSource): TValue;
var alpha, sd, n: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, alpha, bad) then exit(bad);
  if not ArgNumber(a[1], s, sd, bad) then exit(bad);
  if not ArgNumber(a[2], s, n, bad) then exit(bad);
  if (alpha <= 0) or (alpha >= 1) or (sd <= 0) or (Trunc(n) < 1) then exit(ErrValueOf(ecNum));
  Result := NumValue(NormInverse(1 - alpha / 2) * sd / Sqrt(Trunc(n)));
end;

function FnStandardize(const a: TNodeArray; s: TCellSource): TValue;
var x, m, sd: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, m, bad) then exit(bad);
  if not ArgNumber(a[2], s, sd, bad) then exit(bad);
  if sd <= 0 then exit(ErrValueOf(ecNum));
  Result := NumValue((x - m) / sd);
end;

function FnFisher(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if (x <= -1) or (x >= 1) then exit(ErrValueOf(ecNum));
  Result := NumValue(Ln((1 + x) / (1 - x)) / 2);
end;

function FnFisherInv(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  Result := NumValue(Tanh(x));
end;

function FnPhi(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  Result := NumValue(NormDensity(x));
end;

function FnGauss(const a: TNodeArray; s: TCellSource): TValue;
var x: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  Result := NumValue(NormBelow(x) - 0.5);
end;

{ what: 0 SKEW, 1 SKEW.P, 2 KURT }
function Shape(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  v: TDoubles;
  n, i: Integer;
  mean, sq, big, sd: Double;
begin
  if not Sorted(a, s, v, 0, High(a)) then exit(ErrValue);
  n := Length(v);
  if (n < 3) or ((what = 2) and (n < 4)) then exit(ErrValueOf(ecDiv0));
  mean := 0;
  for i := 0 to n - 1 do mean := mean + v[i];
  mean := mean / n;
  sq := 0;
  for i := 0 to n - 1 do sq := sq + Sqr(v[i] - mean);
  if what = 1 then sd := Sqrt(sq / n) else sd := Sqrt(sq / (n - 1));
  if sd = 0 then exit(ErrValueOf(ecDiv0));
  big := 0;
  for i := 0 to n - 1 do
    if what = 2 then big := big + Sqr(Sqr((v[i] - mean) / sd))
    else big := big + Sqr((v[i] - mean) / sd) * ((v[i] - mean) / sd);
  case what of
    0: Result := NumValue(big * n / (Double(n - 1) * (n - 2)));
    1: Result := NumValue(big / n);
  else
    Result := NumValue(big * n * (n + 1) / (Double(n - 1) * (n - 2) * (n - 3)) - 3 * Sqr(Double(n - 1)) / (Double(n - 2) * (n - 3)));
  end;
end;

function FnSkew(const a: TNodeArray; s: TCellSource): TValue; begin Result := Shape(a, s, 0); end;
function FnSkewP(const a: TNodeArray; s: TCellSource): TValue; begin Result := Shape(a, s, 1); end;
function FnKurt(const a: TNodeArray; s: TCellSource): TValue; begin Result := Shape(a, s, 2); end;

{ -------------------------------------------------------------- number bases and bits }

const
  Digits36 = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';

function InBase(n: Int64; base: Integer): string;
begin
  Result := '';
  repeat
    Result := Digits36[n mod base + 1] + Result;
    n := n div base;
  until n = 0;
end;

function FromBase(const s: string; base: Integer; out n: Int64): Boolean;
var
  i, d: Integer;
begin
  n := 0;
  Result := s <> '';
  for i := 1 to Length(s) do
  begin
    d := Pos(UpCase(s[i]), Digits36) - 1;
    if (d < 0) or (d >= base) or (n > (Int64(1) shl 53)) then exit(False);
    n := n * base + d;
  end;
end;

function FnBase(const a: TNodeArray; s: TCellSource): TValue;
var
  x, base, len: Double;
  bad: TValue;
  t: string;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, base, bad) then exit(bad);
  len := 0;
  if Length(a) > 2 then if not ArgNumber(a[2], s, len, bad) then exit(bad);
  if (x < 0) or (x > 9.0e15) or (Trunc(base) < 2) or (Trunc(base) > 36) or (len < 0) or (len > 255) then exit(ErrValueOf(ecNum));
  t := InBase(Trunc(x), Trunc(base));
  if Length(t) < Trunc(len) then t := StringOfChar('0', Trunc(len) - Length(t)) + t;
  Result := StrValue(t);
end;

function FnDecimal(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  base: Double;
  n: Int64;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ArgNumber(a[1], s, base, bad) then exit(bad);
  if (Trunc(base) < 2) or (Trunc(base) > 36) or not FromBase(Trim(t), Trunc(base), n) then exit(ErrValueOf(ecNum));
  Result := NumValue(n);
end;

{ DEC2BIN and the like: ten digits, a negative number as its complement }
function DecTo(const a: TNodeArray; s: TCellSource; base: Integer): TValue;
var
  x, places: Double;
  n, all: Int64;
  bad: TValue;
  t: string;
  i: Integer;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  all := 1;
  for i := 1 to 10 do all := all * base;
  if (x < -(all div 2)) or (x >= all div 2) then exit(ErrValueOf(ecNum));
  n := Trunc(x);
  if n < 0 then exit(StrValue(InBase(all + n, base)));
  t := InBase(n, base);
  if Length(a) > 1 then
  begin
    if not ArgNumber(a[1], s, places, bad) then exit(bad);
    if (Trunc(places) < Length(t)) or (places > 10) then exit(ErrValueOf(ecNum));
    t := StringOfChar('0', Trunc(places) - Length(t)) + t;
  end;
  Result := StrValue(t);
end;

function ToDec(const a: TNodeArray; s: TCellSource; base: Integer): TValue;
var
  t: string;
  n, all: Int64;
  bad: TValue;
  i: Integer;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  t := Trim(t);
  if t = '' then exit(NumValue(0));
  if (Length(t) > 10) or not FromBase(t, base, n) then exit(ErrValueOf(ecNum));
  all := 1;
  for i := 1 to 10 do all := all * base;
  if n >= all div 2 then n := n - all;
  Result := NumValue(n);
end;

function FnDec2Bin(const a: TNodeArray; s: TCellSource): TValue; begin Result := DecTo(a, s, 2); end;
function FnDec2Oct(const a: TNodeArray; s: TCellSource): TValue; begin Result := DecTo(a, s, 8); end;
function FnDec2Hex(const a: TNodeArray; s: TCellSource): TValue; begin Result := DecTo(a, s, 16); end;
function FnBin2Dec(const a: TNodeArray; s: TCellSource): TValue; begin Result := ToDec(a, s, 2); end;
function FnOct2Dec(const a: TNodeArray; s: TCellSource): TValue; begin Result := ToDec(a, s, 8); end;
function FnHex2Dec(const a: TNodeArray; s: TCellSource): TValue; begin Result := ToDec(a, s, 16); end;

{ op: 0 and, 1 or, 2 xor, 3 shift left, 4 shift right }
function Bits(const a: TNodeArray; s: TCellSource; op: Integer): TValue;
const
  Top = 281474976710655.0;   { 2^48 - 1 }
var
  x, y: Double;
  n, m: Int64;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, y, bad) then exit(bad);
  if (x < 0) or (x > Top) or (Frac(x) <> 0) or (Abs(y) > Top) or (Frac(y) <> 0) then exit(ErrValueOf(ecNum));
  if (op <= 2) and (y < 0) then exit(ErrValueOf(ecNum));
  if (op > 2) and (Abs(y) > 53) then exit(ErrValueOf(ecNum));
  n := Trunc(x);
  m := Trunc(y);
  if op = 4 then m := -m;
  case op of
    0: n := n and m;
    1: n := n or m;
    2: n := n xor m;
  else
    if m >= 0 then
    begin
      if (n <> 0) and (x * Power(2, m) > Top) then exit(ErrValueOf(ecNum));
      n := n shl m;
    end
    else n := n shr -m;
  end;
  Result := NumValue(n);
end;

function FnBitAnd(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bits(a, s, 0); end;
function FnBitOr(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bits(a, s, 1); end;
function FnBitXor(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bits(a, s, 2); end;
function FnBitLShift(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bits(a, s, 3); end;
function FnBitRShift(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bits(a, s, 4); end;

{ the classic form (0, or TRUE) and Excel's ever shorter ones, to 4 (FALSE): each allows more pairs than the last }
function FnRoman(const a: TNodeArray; s: TCellSource): TValue;
const
  { the pairs, largest first, and the form from which each may be used }
  Values: array[0..24] of Integer = (1000, 999, 995, 990, 950, 900, 500, 499, 495, 490, 450, 400, 100, 99, 95, 90, 50,
    49, 45, 40, 10, 9, 5, 4, 1);
  Signs: array[0..24] of string = ('M', 'IM', 'VM', 'XM', 'LM', 'CM', 'D', 'ID', 'VD', 'XD', 'LD', 'CD', 'C', 'IC', 'VC',
    'XC', 'L', 'IL', 'VL', 'XL', 'X', 'IX', 'V', 'IV', 'I');
  From: array[0..24] of Integer = (0, 4, 3, 2, 1, 0, 0, 4, 3, 2, 1, 0, 0, 2, 1, 0, 0, 2, 1, 0, 0, 0, 0, 0, 0);
var
  x, form: Double;
  n, i: Integer;
  t: string;
  bad, v: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  form := 0;
  if Length(a) > 1 then
  begin
    v := a[1].Eval(s);
    if (v.Kind = vkNum) and v.IsBool then form := 4 * Ord(v.Num = 0)
    else if not ArgNumber(a[1], s, form, bad) then exit(bad);
  end;
  if (x < 0) or (x >= 4000) or (form < 0) or (form >= 5) then exit(ErrValue);
  n := Trunc(x);
  t := '';
  for i := 0 to High(Values) do
    if From[i] <= Trunc(form) then
      while n >= Values[i] do
      begin
        t := t + Signs[i];
        Dec(n, Values[i]);
      end;
  Result := StrValue(t);
end;

function FnArabic(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  i, n, d, after: Integer;
  minus: Boolean;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  t := UpperCase(Trim(t));
  minus := (t <> '') and (t[1] = '-');
  if minus then Delete(t, 1, 1);
  n := 0;
  after := 0;
  for i := Length(t) downto 1 do
  begin
    case t[i] of
      'I': d := 1;
      'V': d := 5;
      'X': d := 10;
      'L': d := 50;
      'C': d := 100;
      'D': d := 500;
      'M': d := 1000;
    else
      exit(ErrValue);
    end;
    if d < after then Dec(n, d) else begin Inc(n, d); after := d; end;
  end;
  if minus then n := -n;
  Result := NumValue(n);
end;

function FnFactDouble(const a: TNodeArray; s: TCellSource): TValue;
var
  x, r: Double;
  n: Integer;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if (x < -1) or (x > 300) then exit(ErrValueOf(ecNum));
  n := Trunc(x);
  r := 1;
  while n > 1 do
  begin
    r := r * n;
    Dec(n, 2);
  end;
  Result := NumValue(r);
end;

function FnDelta(const a: TNodeArray; s: TCellSource): TValue;
var x, y: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  y := 0;
  if Length(a) > 1 then if not ArgNumber(a[1], s, y, bad) then exit(bad);
  Result := NumValue(Ord(x = y));
end;

function FnGeStep(const a: TNodeArray; s: TCellSource): TValue;
var x, y: Double; bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  y := 0;
  if Length(a) > 1 then if not ArgNumber(a[1], s, y, bad) then exit(bad);
  Result := NumValue(Ord(x >= y));
end;

{ NUMBERVALUE(text; decimal mark; group mark) }
function FnNumberValue(const a: TNodeArray; s: TCellSource): TValue;
var
  t, dec, grp, clean: string;
  x, scale: Double;
  i: Integer;
  bad: TValue;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  dec := '.';
  grp := ',';
  if Length(a) > 1 then if not ArgString(a[1], s, dec, bad) then exit(bad);
  if Length(a) > 2 then if not ArgString(a[2], s, grp, bad) then exit(bad);
  if (dec = '') or (grp = '') or (dec[1] = grp[1]) then exit(ErrValue);
  clean := '';
  for i := 1 to Length(t) do
    if t[i] = dec[1] then clean := clean + '.'
    else if t[i] = '.' then
    begin
      if grp[1] <> '.' then exit(ErrValue);
    end
    else if not (t[i] in [' ', #9, #10, #13]) and (t[i] <> grp[1]) then clean := clean + t[i];
  scale := 1;
  while (clean <> '') and (clean[Length(clean)] = '%') do
  begin
    scale := scale / 100;
    Delete(clean, Length(clean), 1);
  end;
  if clean = '' then exit(NumValue(0));
  if not IsNumberLiteral(clean, x) then exit(ErrValue);
  Result := NumValue(x * scale);
end;

function FnErrorType(const a: TNodeArray; s: TCellSource): TValue;
var
  v: TValue;
begin
  v := a[0].Eval(s);
  if v.Kind = vkNA then exit(NumValue(7));
  if v.Kind <> vkErr then exit(NAValue);
  case v.ErrCode of
    ecNull: Result := NumValue(1);
    ecDiv0: Result := NumValue(2);
    ecRef: Result := NumValue(4);
    ecName: Result := NumValue(5);
    ecNum: Result := NumValue(6);
  else
    Result := NumValue(3);
  end;
end;

procedure RegisterNewer;
var
  i: Integer;
begin
  RegisterOFFunc('DSUM', 3, 3, @FnDSumX);
  RegisterOFFunc('DAVERAGE', 3, 3, @FnDAverageX);
  RegisterOFFunc('DCOUNT', 3, 3, @FnDCountX);
  RegisterOFFunc('DCOUNTA', 3, 3, @FnDCountAX);
  RegisterOFFunc('DMIN', 3, 3, @FnDMinX);
  RegisterOFFunc('DMAX', 3, 3, @FnDMaxX);
  RegisterOFFunc('DPRODUCT', 3, 3, @FnDProductX);
  RegisterOFFunc('DSTDEV', 3, 3, @FnDStDevX);
  RegisterOFFunc('DSTDEVP', 3, 3, @FnDStDevPX);
  RegisterOFFunc('DVAR', 3, 3, @FnDVarX);
  RegisterOFFunc('DVARP', 3, 3, @FnDVarPX);
  RegisterOFFunc('DGET', 3, 3, @FnDGetX);
  RegisterOFFunc('AGGREGATE', 3, 255, @FnAggregate);
  RegisterOFFunc('PERCENTILE.EXC', 2, 2, @FnPercentileExc);
  RegisterOFFunc('QUARTILE.EXC', 2, 2, @FnQuartileExc);
  RegisterOFFunc('MODE.SNGL', 1, 255, @FnMode);
  RegisterOFFunc('NETWORKDAYS.INTL', 2, 4, @FnNetworkDaysIntl);
  RegisterOFFunc('WORKDAY.INTL', 2, 4, @FnWorkDayIntl);
  RegisterOFFunc('DAYS360', 2, 3, @FnDays360);
  RegisterOFFunc('NORM.DIST', 4, 4, @FnNormDist);
  RegisterOFFunc('NORMDIST', 4, 4, @FnNormDist);
  RegisterOFFunc('NORM.S.DIST', 2, 2, @FnNormSDist);
  RegisterOFFunc('NORMSDIST', 1, 1, @FnNormSDist);
  RegisterOFFunc('NORM.INV', 3, 3, @FnNormInv);
  RegisterOFFunc('NORMINV', 3, 3, @FnNormInv);
  RegisterOFFunc('NORM.S.INV', 1, 1, @FnNormSInv);
  RegisterOFFunc('NORMSINV', 1, 1, @FnNormSInv);
  RegisterOFFunc('CONFIDENCE', 3, 3, @FnConfidence);
  RegisterOFFunc('CONFIDENCE.NORM', 3, 3, @FnConfidence);
  RegisterOFFunc('STANDARDIZE', 3, 3, @FnStandardize);
  RegisterOFFunc('FISHER', 1, 1, @FnFisher);
  RegisterOFFunc('FISHERINV', 1, 1, @FnFisherInv);
  RegisterOFFunc('PHI', 1, 1, @FnPhi);
  RegisterOFFunc('GAUSS', 1, 1, @FnGauss);
  RegisterOFFunc('SKEW', 1, 255, @FnSkew);
  RegisterOFFunc('SKEW.P', 1, 255, @FnSkewP);
  RegisterOFFunc('KURT', 1, 255, @FnKurt);
  RegisterOFFunc('BASE', 2, 3, @FnBase);
  RegisterOFFunc('DECIMAL', 2, 2, @FnDecimal);
  RegisterOFFunc('DEC2BIN', 1, 2, @FnDec2Bin);
  RegisterOFFunc('DEC2OCT', 1, 2, @FnDec2Oct);
  RegisterOFFunc('DEC2HEX', 1, 2, @FnDec2Hex);
  RegisterOFFunc('BIN2DEC', 1, 1, @FnBin2Dec);
  RegisterOFFunc('OCT2DEC', 1, 1, @FnOct2Dec);
  RegisterOFFunc('HEX2DEC', 1, 1, @FnHex2Dec);
  RegisterOFFunc('BITAND', 2, 2, @FnBitAnd);
  RegisterOFFunc('BITOR', 2, 2, @FnBitOr);
  RegisterOFFunc('BITXOR', 2, 2, @FnBitXor);
  RegisterOFFunc('BITLSHIFT', 2, 2, @FnBitLShift);
  RegisterOFFunc('BITRSHIFT', 2, 2, @FnBitRShift);
  RegisterOFFunc('ROMAN', 1, 2, @FnRoman);
  RegisterOFFunc('ARABIC', 1, 1, @FnArabic);
  RegisterOFFunc('FACTDOUBLE', 1, 1, @FnFactDouble);
  RegisterOFFunc('DELTA', 1, 2, @FnDelta);
  RegisterOFFunc('GESTEP', 1, 2, @FnGeStep);
  RegisterOFFunc('NUMBERVALUE', 1, 3, @FnNumberValue);
  RegisterOFFunc('ERROR.TYPE', 1, 1, @FnErrorType);
end;
