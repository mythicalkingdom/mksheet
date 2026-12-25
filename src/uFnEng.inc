{ included by uFnOpen: the Bessel functions and forecasting by exponential smoothing }

{ ---------------------------------------------------------------- Bessel }

const
  BesselMaxX = 100000.0;
  BesselMaxOrder = 100000;
  EulerGamma = 0.57721566490153286;

{ J0 .. Jtop of x > 0, by the recurrence run downwards from far enough out (Miller), made to add up:
  J0 + 2 J2 + 2 J4 + ... = 1 }
procedure BesselJs(x: Double; top: Integer; out j: TDoubles);
var
  start, k, i: Integer;
  above, here, below, total: Double;
begin
  start := Max(top, Ceil(x)) + 30 + 3 * Ceil(Sqrt(Max(top, x)));
  if Odd(start) then Inc(start);
  SetLength(j, start + 2);
  for i := 0 to High(j) do j[i] := 0;
  above := 0;
  here := 1E-280;
  total := 0;
  for k := start downto 0 do
  begin
    j[k] := here;
    if not Odd(k) then
      if k = 0 then total := total + here else total := total + 2 * here;
    if k = 0 then break;
    below := (2 * k / x) * here - above;
    above := here;
    here := below;
    if Abs(here) > 1E250 then
    begin
      here := here * 1E-250;
      above := above * 1E-250;
      total := total * 1E-250;
      for i := k to start do j[i] := j[i] * 1E-250;
    end;
  end;
  for i := 0 to High(j) do j[i] := j[i] / total;
end;

function BesselY(x: Double; n: Integer; out y: Double): Boolean;
var
  j: TDoubles;
  y0, y1, sum, next, lg: Double;
  k: Integer;
begin
  BesselJs(x, 1, j);
  lg := Ln(x / 2) + EulerGamma;
  sum := 0;
  for k := 1 to High(j) div 2 do
    if Odd(k) then sum := sum - j[2 * k] / k else sum := sum + j[2 * k] / k;
  y0 := (2 / Pi) * (lg * j[0] - 2 * sum);
  sum := 0;
  for k := 1 to (High(j) - 1) div 2 do
    if Odd(k) then sum := sum - (2 * k + 1) / (k * (k + 1.0)) * j[2 * k + 1]
    else sum := sum + (2 * k + 1) / (k * (k + 1.0)) * j[2 * k + 1];
  y1 := (2 / Pi) * ((lg - 1) * j[1] - j[0] / x - sum);
  if n = 0 then y := y0
  else
  begin
    for k := 1 to n - 1 do
    begin
      next := (2 * k / x) * y1 - y0;
      y0 := y1;
      y1 := next;
      if Abs(y1) > 1E300 then exit(False);
    end;
    y := y1;
  end;
  Result := True;
end;

{ all the terms have one sign: simply added up }
function BesselI(x: Double; n: Integer; out v: Double): Boolean;
var
  term, sum, half: Double;
  k: Integer;
begin
  v := 0;
  if x > 709 then exit(False);
  half := x / 2;
  term := 1;
  for k := 1 to n do
  begin
    term := term * half / k;
    if term < 1E-300 then exit(True);
  end;
  sum := term;
  k := 0;
  repeat
    Inc(k);
    term := term * half * half / (k * (k + n));
    sum := sum + term;
  until (term <= sum * 1E-17) or (k > 2000);
  v := sum;
  Result := True;
end;

{ K is the integral of exp(-x cosh t) cosh(nt), which the trapezium rule gets to the last digit }
function BesselK(x: Double; n: Integer; out v: Double): Boolean;
var
  k0, k1, next: Double;
  k: Integer;

  function Integral(order: Integer): Double;
  const
    Step = 0.04;
  var
    t, term: Double;
    i: Integer;
  begin
    Result := 0.5 * Exp(-x);
    i := 1;
    repeat
      t := i * Step;
      if x * Cosh(t) > 745 then break;
      term := Exp(-x * Cosh(t)) * Cosh(order * t);
      Result := Result + term;
      Inc(i);
    until (term < Result * 1E-18) and (x * Sinh(t) > order + 1);
    Result := Result * Step;
  end;

begin
  k0 := Integral(0);
  k1 := Integral(1);
  if n = 0 then v := k0
  else
  begin
    for k := 1 to n - 1 do
    begin
      next := k0 + (2 * k / x) * k1;
      k0 := k1;
      k1 := next;
      if k1 > 1E300 then exit(False);
    end;
    v := k1;
  end;
  Result := True;
end;

{ which: 0 J, 1 Y, 2 I, 3 K }
function Bessel(const a: TNodeArray; s: TCellSource; which: Integer): TValue;
var
  x, order, v: Double;
  bad: TValue;
  n: Integer;
  j: TDoubles;
  ok: Boolean;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not ArgNumber(a[1], s, order, bad) then exit(bad);
  order := Int(order);
  if (order < 0) or (order > BesselMaxOrder) or (Abs(x) > BesselMaxX) then exit(ErrValueOf(ecNum));
  if (which in [1, 3]) and (x <= 0) then exit(ErrValueOf(ecNum));
  n := Trunc(order);
  v := 0;
  ok := True;
  case which of
    0:
      if x = 0 then v := Ord(n = 0)
      else
      begin
        BesselJs(Abs(x), n, j);
        v := j[n];
      end;
    1: ok := BesselY(x, n, v);
    2: ok := BesselI(Abs(x), n, v);
    3: ok := BesselK(x, n, v);
  end;
  if not ok then exit(ErrValueOf(ecNum));
  if (x < 0) and Odd(n) then v := -v;
  Result := NumValue(v);
end;

function FnBesselJ(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bessel(a, s, 0); end;
function FnBesselY(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bessel(a, s, 1); end;
function FnBesselI(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bessel(a, s, 2); end;
function FnBesselK(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bessel(a, s, 3); end;

{ ---------------------------------------------------------------- FORECAST.ETS

  Holt-Winters smoothing with a trend and a season that add (the model Excel calls AAA).  Excel does not publish how it
  chooses the three weights or finds the length of a season, so the answers come close to its own but are not the same. }

type
  TEtsFit = record
    Y: TDoubles;               { one value for each step of the timeline }
    First, Step: Double;       { the timeline: the first point, and how far apart (in months when Months) }
    Months: Boolean;
    FirstDay, Season: Integer;
    Alpha, Beta, Gamma: Double;
    Level, Trend: Double;      { as they stand after the last value }
    Seasonal: TDoubles;        { by place in the season }
    Fitted: TDoubles;          { what the model made of each step before seeing it }
    RMSE, MAE, SMAPE, MASE: Double;
  end;

var
  EtsLastKey: string = '';     { one fit is kept: a column of forecasts is made from the same history }
  EtsLast: TEtsFit;

{ runs the model over the values with the weights in f; the sum of the squares of what it missed by }
function EtsRun(var f: TEtsFit): Double;
var
  n, m, i, k, seasons, at: Integer;
  level, trend, last, guess, miss, sumAbs, sumRel, naive: Double;
  season, means: TDoubles;
begin
  n := Length(f.Y);
  m := f.Season;
  season := nil;
  if m > 1 then
  begin
    { where to start from: a line through the means of the seasons, and how each place in a season stands off it }
    seasons := n div m;
    SetLength(means, seasons);
    for k := 0 to seasons - 1 do
    begin
      means[k] := 0;
      for i := 0 to m - 1 do means[k] := means[k] + f.Y[k * m + i];
      means[k] := means[k] / m;
    end;
    trend := (means[seasons - 1] - means[0]) / (m * (seasons - 1));
    SetLength(season, m);
    for i := 0 to m - 1 do
    begin
      season[i] := 0;
      for k := 0 to seasons - 1 do season[i] := season[i] + f.Y[k * m + i] - (means[k] + trend * (i - (m - 1) / 2));
      season[i] := season[i] / seasons;
    end;
    level := means[0] - trend * ((m - 1) / 2 + 1);
  end
  else
  begin
    trend := (f.Y[n - 1] - f.Y[0]) / (n - 1);
    level := f.Y[0] - trend;
  end;
  Result := 0;
  sumAbs := 0;
  sumRel := 0;
  SetLength(f.Fitted, n);
  for i := 0 to n - 1 do
  begin
    at := 0;
    guess := level + trend;
    if m > 1 then
    begin
      at := i mod m;
      guess := guess + season[at];
    end;
    f.Fitted[i] := guess;
    miss := f.Y[i] - guess;
    Result := Result + Sqr(miss);
    sumAbs := sumAbs + Abs(miss);
    if Abs(f.Y[i]) + Abs(guess) > 0 then sumRel := sumRel + 2 * Abs(miss) / (Abs(f.Y[i]) + Abs(guess));
    last := level;
    level := level + trend + f.Alpha * miss;
    trend := f.Beta * (level - last) + (1 - f.Beta) * trend;
    if m > 1 then season[at] := season[at] + f.Gamma * (1 - f.Alpha) * miss;
  end;
  f.Level := level;
  f.Trend := trend;
  f.Seasonal := season;
  f.RMSE := Sqrt(Result / n);
  f.MAE := sumAbs / n;
  f.SMAPE := sumRel / n;
  { the mean error against that of guessing each value from the one a season before }
  naive := 0;
  k := Max(1, m);
  for i := k to n - 1 do naive := naive + Abs(f.Y[i] - f.Y[i - k]);
  if naive > 0 then f.MASE := f.MAE / (naive / (n - k)) else f.MASE := 0;
end;

{ the weights that miss by least: the best of a coarse grid, then ever smaller steps from there }
procedure EtsChoose(var f: TEtsFit);
const
  Grid: array[0..4] of Double = (0.02, 0.15, 0.35, 0.6, 0.9);
var
  i, j, k, gammas, which, sign, turns: Integer;
  best, got, step: Double;
  w, trial: array[0..2] of Double;

  function Miss(const v: array of Double): Double;
  begin
    f.Alpha := v[0]; f.Beta := v[1]; f.Gamma := v[2];
    Result := EtsRun(f);
  end;

begin
  if f.Season > 1 then gammas := 4 else gammas := 0;
  best := 1E308;
  w[0] := 0.2; w[1] := 0.05; w[2] := 0.1;
  for i := 0 to 4 do
    for j := 0 to 4 do
      for k := 0 to gammas do
      begin
        trial[0] := Grid[i]; trial[1] := Grid[j]; trial[2] := Grid[k];
        got := Miss(trial);
        if got < best then begin best := got; w := trial; end;
      end;
  step := 0.1;
  turns := 0;
  while (step > 0.0005) and (turns < 400) do
  begin
    Inc(turns);
    got := best;
    for which := 0 to 2 do
      for sign := 0 to 1 do
      begin
        trial := w;
        if sign = 0 then trial[which] := Min(1, trial[which] + step) else trial[which] := Max(0, trial[which] - step);
        if Miss(trial) < best * (1 - 1E-12) then
        begin
          best := Miss(trial);
          w := trial;
        end;
      end;
    if best >= got then step := step / 2;
  end;
  Miss(w);
  if f.Season <= 1 then f.Gamma := 0;
end;

{ the length of a season: the lag at which what a straight line leaves over is most like itself; 1 when none stands out }
function EtsSeason(const y: TDoubles): Integer;
var
  n, i, lag: Integer;
  sx, sy, sxx, sxy, slope, base, total, r, best: Double;
  left: TDoubles;
begin
  Result := 1;
  n := Length(y);
  if n < 4 then exit;
  sx := 0; sy := 0; sxx := 0; sxy := 0;
  for i := 0 to n - 1 do
  begin
    sx := sx + i; sy := sy + y[i]; sxx := sxx + Sqr(i * 1.0); sxy := sxy + i * y[i];
  end;
  slope := (n * sxy - sx * sy) / (n * sxx - sx * sx);
  base := (sy - slope * sx) / n;
  SetLength(left, n);
  total := 0;
  for i := 0 to n - 1 do
  begin
    left[i] := y[i] - base - slope * i;
    total := total + Sqr(left[i]);
  end;
  if total <= 1E-12 * (Sqr(sy / n) * n + 1) then exit;           { a straight line }
  best := 0.3;
  for lag := 2 to Min(n div 2, 366) do
  begin
    r := 0;
    for i := lag to n - 1 do r := r + left[i] * left[i - lag];
    r := r / total * n / (n - lag);
    if r > best * 1.02 then
    begin
      best := r;
      Result := lag;
    end;
  end;
end;

{ where a date stands on a timeline counted in months }
function MonthPlace(serial: Double; firstDay: Integer): Double;
var
  y, m, d: Integer;
begin
  if not SerialToDate(Trunc(serial), y, m, d) then exit(0);
  Result := y * 12 + m - 1;
  if d <> firstDay then Result := Result + (d - firstDay) / 31;
end;

{ the history as arguments: values and timeline, then the season (1: found, 0: none), how gaps are filled and how
  several values of one time are made into one }
function EtsHistory(values, timeline: TNode; s: TCellSource; season, completion, aggregation: Integer; fit: Boolean;
  out f: TEtsFit; out bad: TValue): Boolean;
var
  v, t: TBlock;
  n, i, k, count, y, m, d, first, last: Integer;
  times, vals, gathered: TDoubles;
  sameDay, monthEnd: Boolean;
  step, at: Double;
  key: string;
  have: array of Boolean;

  procedure Order(lo, hi: Integer);
  var
    a, b: Integer;
    mid, swap: Double;
  begin
    a := lo; b := hi; mid := times[(lo + hi) div 2];
    repeat
      while times[a] < mid do Inc(a);
      while times[b] > mid do Dec(b);
      if a <= b then
      begin
        swap := times[a]; times[a] := times[b]; times[b] := swap;
        swap := vals[a]; vals[a] := vals[b]; vals[b] := swap;
        Inc(a); Dec(b);
      end;
    until a > b;
    if lo < b then Order(lo, b);
    if a < hi then Order(a, hi);
  end;

  function Together(from, upto: Integer): Double;
  var
    i: Integer;
  begin
    SetLength(gathered, upto - from + 1);
    for i := from to upto do gathered[i - from] := vals[i];
    Result := 0;
    case aggregation of
      2, 3: Result := Length(gathered);
      4: Result := MaxValue(gathered);
      5:
        begin
          SortDoubles(gathered, 0, High(gathered));
          Result := (gathered[High(gathered) div 2] + gathered[Length(gathered) div 2]) / 2;
        end;
      6: Result := MinValue(gathered);
      7: Result := Sum(gathered);
    else Result := Mean(gathered);
    end;
  end;

begin
  Result := False;
  f := Default(TEtsFit);
  bad := ErrValue;
  if (season < 0) or (season > 8784) or (completion < 0) or (completion > 1) or (aggregation < 1) or (aggregation > 7) then
  begin
    bad := ErrValueOf(ecNum);
    exit;
  end;
  if not ArgBlock(values, s, v) or not ArgBlock(timeline, s, t) then exit;
  n := Length(v.V);
  if n <> Length(t.V) then begin bad := NAValue; exit; end;
  if (n < 2) or (n > 100000) then exit;
  SetLength(vals, n);
  SetLength(times, n);
  key := IntToStr(season) + ',' + IntToStr(completion) + ',' + IntToStr(aggregation) + ':';
  for i := 0 to n - 1 do
  begin
    if (v.V[i].Kind <> vkNum) or v.V[i].IsEmpty or (t.V[i].Kind <> vkNum) or t.V[i].IsEmpty then exit;
    vals[i] := v.V[i].Num;
    times[i] := t.V[i].Num;
    key := key + FloatToStr(vals[i]) + '@' + FloatToStr(times[i]) + ';';
  end;
  if fit and (key = EtsLastKey) then
  begin
    f := EtsLast;
    exit(True);
  end;
  Order(0, n - 1);
  { dates a month (or some months) apart are not the same number of days apart: counted in months }
  sameDay := True;
  monthEnd := True;
  first := 0;
  for i := 0 to n - 1 do
  begin
    if (times[i] < 1) or (Frac(times[i]) <> 0) or not SerialToDate(Trunc(times[i]), y, m, d) then
    begin
      sameDay := False; monthEnd := False; break;
    end;
    if i = 0 then first := d else if Abs(d - first) > 2 then sameDay := False;   { (a day or two out is let pass) }
    if d <> LastDay(y, m) then monthEnd := False;
    if (i > 0) and (times[i] <> times[i - 1]) and (times[i] - times[i - 1] < 28) then begin sameDay := False; monthEnd := False; end;
  end;
  f.Months := (sameDay or monthEnd) and (times[0] >= 61) and (times[n - 1] > times[0]);
  if f.Months then
  begin
    if monthEnd and not sameDay then f.FirstDay := 31 else f.FirstDay := first;
    for i := 0 to n - 1 do
    begin
      SerialToDate(Trunc(times[i]), y, m, d);
      times[i] := y * 12 + m - 1;
    end;
  end;
  step := 0;
  for i := 1 to n - 1 do
    if (times[i] > times[i - 1]) and ((step = 0) or (times[i] - times[i - 1] < step)) then step := times[i] - times[i - 1];
  if step = 0 then exit;
  f.First := times[0];
  f.Step := step;
  at := (times[n - 1] - times[0]) / step;
  if at > 100000 then begin bad := ErrValueOf(ecNum); exit; end;
  last := Round(at);
  SetLength(f.Y, last + 1);
  SetLength(have, last + 1);
  i := 0;
  count := 0;
  while i < n do
  begin
    at := (times[i] - f.First) / step;
    if Abs(at - Round(at)) > 0.001 then begin bad := ErrValueOf(ecNum); exit; end;   { not evenly spaced }
    k := i;
    while (k < n - 1) and (times[k + 1] = times[i]) do Inc(k);
    f.Y[Round(at)] := Together(i, k);
    have[Round(at)] := True;
    Inc(count);
    i := k + 1;
  end;
  if (last + 1 - count) * 10 > (last + 1) * 3 then exit;           { more than 30% is missing }
  for i := 1 to last - 1 do
    if not have[i] and (completion = 1) then
    begin
      k := i;
      while not have[k] do Inc(k);
      f.Y[i] := f.Y[i - 1] + (f.Y[k] - f.Y[i - 1]) / (k - i + 1);
    end;
  if Length(f.Y) < 2 then exit;
  if season = 1 then f.Season := EtsSeason(f.Y) else f.Season := season;
  if f.Season * 2 > Length(f.Y) then f.Season := 1;
  if f.Season < 1 then f.Season := 1;
  if fit then
  begin
    if Int64(Length(f.Y)) * 500 > 20000000 then begin bad := ErrValueOf(ecNum); exit; end;    { too long to fit }
    EtsChoose(f);
    EtsLast := f;
    EtsLastKey := key;
  end;
  Result := True;
end;

function EtsOption(const a: TNodeArray; at: Integer; s: TCellSource; usual: Integer; out n: Integer; out bad: TValue): Boolean;
var
  d: Double;
begin
  n := usual;
  if (at > High(a)) or IsOmitted(a[at]) then exit(True);
  Result := ArgNumber(a[at], s, d, bad);
  if Result then n := Trunc(Max(-1E6, Min(1E6, d)));
end;

{ how many steps past the last value the target is }
function EtsAhead(const f: TEtsFit; node: TNode; s: TCellSource; out h: Double; out bad: TValue): Boolean;
var
  target, at: Double;
begin
  Result := ArgNumber(node, s, target, bad);
  if not Result then exit;
  if f.Months then at := MonthPlace(target, f.FirstDay) else at := target;
  h := (at - f.First) / f.Step - High(f.Y);
  { a time inside the history is answered with what the model made of it; one before it is not }
  if (h < -High(f.Y) - 1E-9) or (h > 100000) then
  begin
    bad := ErrValueOf(ecNum);
    Result := False;
  end;
end;

{ the forecast a whole number of steps ahead; none: the last value }
function EtsAt(const f: TEtsFit; h: Integer): Double;
begin
  if h = 0 then exit(f.Y[High(f.Y)]);
  if h < 0 then exit(f.Fitted[Max(0, High(f.Y) + h)]);
  Result := f.Level + h * f.Trend;
  if f.Season > 1 then Result := Result + f.Seasonal[(Length(f.Y) + h - 1) mod f.Season];
end;

{ FORECAST.ETS(target; values; timeline; [season]; [completion]; [aggregation]) }
function FnEts(const a: TNodeArray; s: TCellSource): TValue;
var
  f: TEtsFit;
  bad: TValue;
  season, completion, aggregation, whole: Integer;
  h: Double;
begin
  if not EtsOption(a, 3, s, 1, season, bad) or not EtsOption(a, 4, s, 1, completion, bad) or
     not EtsOption(a, 5, s, 1, aggregation, bad) then exit(bad);
  if not EtsHistory(a[1], a[2], s, season, completion, aggregation, True, f, bad) then exit(bad);
  if not EtsAhead(f, a[0], s, h, bad) then exit(bad);
  whole := Floor(h + 1E-9);
  if h - whole < 1E-9 then exit(NumValue(EtsAt(f, whole)));
  Result := NumValue(EtsAt(f, whole) + (h - whole) * (EtsAt(f, whole + 1) - EtsAt(f, whole)));
end;

{ FORECAST.ETS.CONFINT(target; values; timeline; [confidence]; [season]; [completion]; [aggregation]): how far either
  side of the forecast the value is likely to fall }
function FnEtsConfint(const a: TNodeArray; s: TCellSource): TValue;
var
  f: TEtsFit;
  bad: TValue;
  level, h, total, c: Double;
  season, completion, aggregation, j, steps: Integer;
begin
  level := 0.95;
  if (Length(a) > 3) and not IsOmitted(a[3]) then
    if not ArgNumber(a[3], s, level, bad) then exit(bad);
  if (level <= 0) or (level >= 1) then exit(ErrValueOf(ecNum));
  if not EtsOption(a, 4, s, 1, season, bad) or not EtsOption(a, 5, s, 1, completion, bad) or
     not EtsOption(a, 6, s, 1, aggregation, bad) then exit(bad);
  if not EtsHistory(a[1], a[2], s, season, completion, aggregation, True, f, bad) then exit(bad);
  if not EtsAhead(f, a[0], s, h, bad) then exit(bad);
  steps := Max(1, Ceil(h - 1E-9));
  total := 1;
  for j := 1 to steps - 1 do
  begin
    c := f.Alpha * (1 + j * f.Beta);
    if (f.Season > 1) and (j mod f.Season = 0) then c := c + f.Gamma * (1 - f.Alpha);
    total := total + Sqr(c);
  end;
  Result := NumValue(NormInverse((1 + level) / 2) * f.RMSE * Sqrt(total));
end;

{ FORECAST.ETS.SEASONALITY(values; timeline; [completion]; [aggregation]) }
function FnEtsSeasonality(const a: TNodeArray; s: TCellSource): TValue;
var
  f: TEtsFit;
  bad: TValue;
  completion, aggregation: Integer;
begin
  if not EtsOption(a, 2, s, 1, completion, bad) or not EtsOption(a, 3, s, 1, aggregation, bad) then exit(bad);
  if not EtsHistory(a[0], a[1], s, 1, completion, aggregation, False, f, bad) then exit(bad);
  if f.Season > 1 then Result := NumValue(f.Season) else Result := NumValue(0);
end;

{ FORECAST.ETS.STAT(values; timeline; which; [season]; [completion]; [aggregation]) }
function FnEtsStat(const a: TNodeArray; s: TCellSource): TValue;
var
  f: TEtsFit;
  bad: TValue;
  which, season, completion, aggregation: Integer;
  v: Double;
begin
  if not EtsOption(a, 2, s, 0, which, bad) or not EtsOption(a, 3, s, 1, season, bad) or
     not EtsOption(a, 4, s, 1, completion, bad) or not EtsOption(a, 5, s, 1, aggregation, bad) then exit(bad);
  if (which < 1) or (which > 8) then exit(ErrValueOf(ecNum));
  if not EtsHistory(a[0], a[1], s, season, completion, aggregation, True, f, bad) then exit(bad);
  case which of
    1: v := f.Alpha;
    2: v := f.Beta;
    3: v := f.Gamma;
    4: v := f.MASE;
    5: v := f.SMAPE;
    6: v := f.MAE;
    7: v := f.RMSE;
  else
    if f.Months and (f.Step = 1) then v := 30 else v := f.Step;
  end;
  Result := NumValue(v);
end;
