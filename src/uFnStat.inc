{ included by uFnOpen: Excel's probability distributions and tests, a few more number functions, and CONVERT }

{ -------------------------------------------------------------- reading arguments }

{ the first n arguments as numbers; those left out keep what x holds }
function Numbers_(const a: TNodeArray; s: TCellSource; var x: array of Double; out bad: TValue): Boolean;
var
  i: Integer;
begin
  for i := 0 to Min(High(a), High(x)) do
    if not IsOmitted(a[i]) then
      if not ArgNumber(a[i], s, x[i], bad) then exit(False);
  Result := True;
end;

function NumErr: TValue;
begin
  Result := ErrValueOf(ecNum);
end;

{ the numbers of an argument (text and blanks passed over) }
function NumberList(node: TNode; s: TCellSource; out v: TDoubles): Boolean;
var
  t: TTable;
  i, n: Integer;
  d: Double;
  bad: TValue;
begin
  v := nil;
  if not ReadTable(node, s, t) then
  begin
    Result := ArgNumber(node, s, d, bad);
    if Result then begin SetLength(v, 1); v[0] := d; end;
    exit;
  end;
  SetLength(v, Length(t.V));
  n := 0;
  for i := 0 to High(t.V) do
    if (t.V[i].Kind = vkNum) and not t.V[i].IsEmpty and not t.V[i].IsBool then begin v[n] := t.V[i].Num; Inc(n); end;
  SetLength(v, n);
  Result := True;
end;

procedure MeanVar(const v: TDoubles; out mean, variance: Double);
var
  i: Integer;
begin
  mean := 0;
  variance := 0;
  for i := 0 to High(v) do mean := mean + v[i];
  if Length(v) > 0 then mean := mean / Length(v);
  for i := 0 to High(v) do variance := variance + Sqr(v[i] - mean);
  if Length(v) > 1 then variance := variance / (Length(v) - 1);
end;

{ -------------------------------------------------------------- the special functions }

{ ln of the gamma function, x > 0 (Lanczos) }
function LnGam(x: Double): Double;
const
  C: array[0..8] of Double = (0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313,
    -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7);
var
  i: Integer;
  sum, t: Double;
begin
  if x < 0.5 then exit(Ln(Pi / Abs(Sin(Pi * x))) - LnGam(1 - x));
  x := x - 1;
  sum := C[0];
  for i := 1 to 8 do sum := sum + C[i] / (x + i);
  t := x + 7.5;
  Result := 0.5 * Ln(2 * Pi) + (x + 0.5) * Ln(t) - t + Ln(sum);
end;

{ the regularized lower incomplete gamma function P(a, x) }
function GamP(a, x: Double): Double;
var
  i: Integer;
  term, sum, ap, b, c, d, h, an, del: Double;
begin
  if x <= 0 then exit(0);
  if x < a + 1 then
  begin
    ap := a;
    term := 1 / a;
    sum := term;
    for i := 1 to 2000 do
    begin
      ap := ap + 1;
      term := term * x / ap;
      sum := sum + term;
      if Abs(term) < Abs(sum) * 1e-17 then break;
    end;
    exit(sum * Exp(-x + a * Ln(x) - LnGam(a)));
  end;
  b := x + 1 - a;
  c := 1e300;
  d := 1 / b;
  h := d;
  for i := 1 to 2000 do
  begin
    an := -i * (i - a);
    b := b + 2;
    d := an * d + b;
    if Abs(d) < 1e-300 then d := 1e-300;
    c := b + an / c;
    if Abs(c) < 1e-300 then c := 1e-300;
    d := 1 / d;
    del := d * c;
    h := h * del;
    if Abs(del - 1) < 1e-16 then break;
  end;
  Result := 1 - Exp(-x + a * Ln(x) - LnGam(a)) * h;
end;

function BetaFraction(a, b, x: Double): Double;
var
  m, m2: Integer;
  aa, c, d, del, h, qab, qap, qam: Double;

  procedure Step(k: Double);
  begin
    d := 1 + k * d;
    if Abs(d) < 1e-300 then d := 1e-300;
    c := 1 + k / c;
    if Abs(c) < 1e-300 then c := 1e-300;
    d := 1 / d;
    del := d * c;
    h := h * del;
  end;

begin
  qab := a + b; qap := a + 1; qam := a - 1;
  c := 1;
  d := 1 - qab * x / qap;
  if Abs(d) < 1e-300 then d := 1e-300;
  d := 1 / d;
  h := d;
  for m := 1 to 2000 do
  begin
    m2 := 2 * m;
    aa := m * (b - m) * x / ((qam + m2) * (a + m2));
    Step(aa);
    aa := -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
    Step(aa);
    if Abs(del - 1) < 1e-16 then break;
  end;
  Result := h;
end;

{ the regularized incomplete beta function I_x(a, b) }
function BetaI(x, a, b: Double): Double;
var
  bt: Double;
begin
  if x <= 0 then exit(0);
  if x >= 1 then exit(1);
  bt := Exp(LnGam(a + b) - LnGam(a) - LnGam(b) + a * Ln(x) + b * Ln(1 - x));
  if x < (a + 1) / (a + b + 2) then Result := bt * BetaFraction(a, b, x) / a
  else Result := 1 - bt * BetaFraction(b, a, 1 - x) / b;
end;

type
  { a rising function of x with up to two settings }
  TCdf = function(x, p, q: Double): Double;

function GammaCdf(x, alpha, scale: Double): Double;
begin
  Result := GamP(alpha, x / scale);
end;

function BetaCdf(x, a, b: Double): Double;
begin
  Result := BetaI(x, a, b);
end;

function TCdfLeft(x, df, unused: Double): Double;
var
  tail: Double;
begin
  tail := 0.5 * BetaI(df / (df + x * x), df / 2, 0.5);
  if x > 0 then Result := 1 - tail else Result := tail;
end;

function FCdf(x, d1, d2: Double): Double;
begin
  if x <= 0 then exit(0);
  Result := BetaI(d1 * x / (d1 * x + d2), d1 / 2, d2 / 2);
end;

{ the x where f reaches p, between lo and hi (hi doubled until it is past) }
function Solve(f: TCdf; p, q1, q2, lo, hi: Double; grow: Boolean): Double;
var
  i: Integer;
  mid: Double;
begin
  if grow then
    for i := 1 to 1100 do
    begin
      if f(hi, q1, q2) >= p then break;
      hi := hi * 2;
    end;
  for i := 1 to 200 do
  begin
    mid := (lo + hi) / 2;
    if (mid = lo) or (mid = hi) then break;
    if f(mid, q1, q2) < p then lo := mid else hi := mid;
  end;
  Result := (lo + hi) / 2;
end;

{ -------------------------------------------------------------- gamma, chi-square, beta }

function FnGamma(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..0] of Double; bad: TValue;
begin
  x[0] := 0;
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] = 0) or ((x[0] < 0) and (Frac(x[0]) = 0)) or (x[0] > 171) then exit(NumErr);
  if x[0] > 0 then Result := NumValue(Exp(LnGam(x[0])))
  else Result := NumValue(Pi / (Sin(Pi * x[0]) * Exp(LnGam(1 - x[0]))));
end;

function FnGammaLn(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..0] of Double; bad: TValue;
begin
  x[0] := 0;
  if not Numbers_(a, s, x, bad) then exit(bad);
  if x[0] <= 0 then exit(NumErr);
  Result := NumValue(LnGam(x[0]));
end;

function FnGammaDist(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (x[1] <= 0) or (x[2] <= 0) then exit(NumErr);
  if x[3] <> 0 then exit(NumValue(GamP(x[1], x[0] / x[2])));
  if x[0] = 0 then
  begin
    if x[1] = 1 then exit(NumValue(1 / x[2])) else if x[1] > 1 then exit(NumValue(0)) else exit(NumErr);
  end;
  Result := NumValue(Exp((x[1] - 1) * Ln(x[0]) - x[0] / x[2] - x[1] * Ln(x[2]) - LnGam(x[1])));
end;

function FnGammaInv(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (x[0] >= 1) or (x[1] <= 0) or (x[2] <= 0) then exit(NumErr);
  if x[0] = 0 then exit(NumValue(0));
  Result := NumValue(Solve(@GammaCdf, x[0], x[1], x[2], 0, Max(1, x[1] * x[2]), True));
end;

function ChiRight(chi, df: Double): Double;
begin
  Result := 1 - GamP(df / 2, chi / 2);
end;

function FnChiDist(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue; df: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  df := Int(x[1]);
  if (x[0] < 0) or (df < 1) then exit(NumErr);
  if x[2] <> 0 then exit(NumValue(GamP(df / 2, x[0] / 2)));
  if x[0] = 0 then
  begin
    if df = 2 then exit(NumValue(0.5)) else if df > 2 then exit(NumValue(0)) else exit(NumErr);
  end;
  Result := NumValue(Exp((df / 2 - 1) * Ln(x[0]) - x[0] / 2 - (df / 2) * Ln(2) - LnGam(df / 2)));
end;

function FnChiRight(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..1] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (Int(x[1]) < 1) then exit(NumErr);
  Result := NumValue(ChiRight(x[0], Int(x[1])));
end;

function ChiInverse(const a: TNodeArray; s: TCellSource; right: Boolean): TValue;
var x: array[0..1] of Double; bad: TValue; p: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  p := x[0];
  if right then p := 1 - p;
  if (x[0] < 0) or (x[0] > 1) or (p >= 1) or (Int(x[1]) < 1) then exit(NumErr);
  if p <= 0 then exit(NumValue(0));
  Result := NumValue(Solve(@GammaCdf, p, Int(x[1]) / 2, 2, 0, Max(1, x[1]), True));
end;

function FnChiInv(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := ChiInverse(a, s, False);
end;

function FnChiInvRight(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := ChiInverse(a, s, True);
end;

{ BETA.DIST(x; a; b; cumulative; low; high) }
function FnBetaDistNew(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..5] of Double; bad: TValue; u: Double;
begin
  x[4] := 0; x[5] := 1;
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[1] <= 0) or (x[2] <= 0) or (x[0] < x[4]) or (x[0] > x[5]) or (x[4] = x[5]) then exit(NumErr);
  u := (x[0] - x[4]) / (x[5] - x[4]);
  if x[3] <> 0 then exit(NumValue(BetaI(u, x[1], x[2])));
  if (u = 0) or (u = 1) then exit(NumErr);
  Result := NumValue(Exp(LnGam(x[1] + x[2]) - LnGam(x[1]) - LnGam(x[2]) + (x[1] - 1) * Ln(u) + (x[2] - 1) * Ln(1 - u)) / (x[5] - x[4]));
end;

{ BETADIST(x; a; b; low; high) }
function FnBetaDistOld(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..4] of Double; bad: TValue;
begin
  x[3] := 0; x[4] := 1;
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[1] <= 0) or (x[2] <= 0) or (x[0] < x[3]) or (x[0] > x[4]) or (x[3] = x[4]) then exit(NumErr);
  Result := NumValue(BetaI((x[0] - x[3]) / (x[4] - x[3]), x[1], x[2]));
end;

function FnBetaInv(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..4] of Double; bad: TValue;
begin
  x[3] := 0; x[4] := 1;
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[0] > 1) or (x[1] <= 0) or (x[2] <= 0) then exit(NumErr);
  Result := NumValue(x[3] + (x[4] - x[3]) * Solve(@BetaCdf, x[0], x[1], x[2], 0, 1, False));
end;

{ -------------------------------------------------------------- Student's t and F }

function FnTDistNew(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue; df: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  df := Int(x[1]);
  if df < 1 then exit(NumErr);
  if x[2] <> 0 then exit(NumValue(TCdfLeft(x[0], df, 0)));
  Result := NumValue(Exp(LnGam((df + 1) / 2) - LnGam(df / 2)) / Sqrt(df * Pi) * Power(1 + x[0] * x[0] / df, -(df + 1) / 2));
end;

{ tails: 1 the right one, 2 both }
function TTails(const a: TNodeArray; s: TCellSource; tails: Integer; old: Boolean): TValue;
var x: array[0..2] of Double; bad: TValue; df: Double;
begin
  x[2] := tails;
  if not Numbers_(a, s, x, bad) then exit(bad);
  df := Int(x[1]);
  if old then tails := Trunc(x[2]);
  if (df < 1) or (tails < 1) or (tails > 2) or ((x[0] < 0) and (old or (tails = 2))) then exit(NumErr);
  if tails = 2 then Result := NumValue(BetaI(df / (df + x[0] * x[0]), df / 2, 0.5))
  else Result := NumValue(1 - TCdfLeft(x[0], df, 0));
end;

function FnTDistRight(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := TTails(a, s, 1, False);
end;

function FnTDist2(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := TTails(a, s, 2, False);
end;

function FnTDistOld(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := TTails(a, s, 1, True);
end;

function TInverseLeft(p, df: Double): Double;
begin
  if p = 0.5 then exit(0);
  if p < 0.5 then exit(-TInverseLeft(1 - p, df));
  Result := Solve(@TCdfLeft, p, df, 0, 0, 2, True);
end;

function FnTInv(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..1] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[0] >= 1) or (Int(x[1]) < 1) then exit(NumErr);
  Result := NumValue(TInverseLeft(x[0], Int(x[1])));
end;

function FnTInv2(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..1] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[0] > 1) or (Int(x[1]) < 1) then exit(NumErr);
  Result := NumValue(TInverseLeft(1 - x[0] / 2, Int(x[1])));
end;

function FnFDistNew(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue; d1, d2: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  d1 := Int(x[1]); d2 := Int(x[2]);
  if (x[0] < 0) or (d1 < 1) or (d2 < 1) then exit(NumErr);
  if x[3] <> 0 then exit(NumValue(FCdf(x[0], d1, d2)));
  if x[0] = 0 then
  begin
    if d1 = 2 then exit(NumValue(1)) else if d1 > 2 then exit(NumValue(0)) else exit(NumErr);
  end;
  Result := NumValue(Exp(LnGam((d1 + d2) / 2) - LnGam(d1 / 2) - LnGam(d2 / 2) + (d1 / 2) * Ln(d1 / d2) + (d1 / 2 - 1) * Ln(x[0])
    - ((d1 + d2) / 2) * Ln(1 + d1 * x[0] / d2)));
end;

function FnFDistRight(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (Int(x[1]) < 1) or (Int(x[2]) < 1) then exit(NumErr);
  Result := NumValue(1 - FCdf(x[0], Int(x[1]), Int(x[2])));
end;

function FInverse(const a: TNodeArray; s: TCellSource; right: Boolean): TValue;
var x: array[0..2] of Double; bad: TValue; p: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  p := x[0];
  if right then p := 1 - p;
  if (x[0] < 0) or (x[0] > 1) or (p >= 1) or (Int(x[1]) < 1) or (Int(x[2]) < 1) then exit(NumErr);
  if p <= 0 then exit(NumValue(0));
  Result := NumValue(Solve(@FCdf, p, Int(x[1]), Int(x[2]), 0, 2, True));
end;

function FnFInv(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := FInverse(a, s, False);
end;

function FnFInvRight(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := FInverse(a, s, True);
end;

{ -------------------------------------------------------------- counting distributions }

function LnChoose(n, k: Double): Double;
begin
  Result := LnGam(n + 1) - LnGam(k + 1) - LnGam(n - k + 1);
end;

function BinomMass(k, n, p: Double): Double;
begin
  if p <= 0 then exit(Ord(k = 0));
  if p >= 1 then exit(Ord(k = n));
  Result := Exp(LnChoose(n, k) + k * Ln(p) + (n - k) * Ln(1 - p));
end;

function FnBinomDist(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue; k, n: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  k := Int(x[0]); n := Int(x[1]);
  if (k < 0) or (k > n) or (x[2] < 0) or (x[2] > 1) then exit(NumErr);
  if x[3] = 0 then exit(NumValue(BinomMass(k, n, x[2])));
  if k >= n then exit(NumValue(1));
  Result := NumValue(BetaI(1 - x[2], n - k, k + 1));
end;

function FnBinomRange(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue; n, i, hi: Integer; sum: Double;
begin
  x[3] := -1;
  if not Numbers_(a, s, x, bad) then exit(bad);
  n := Trunc(x[0]);
  if x[3] < 0 then hi := Trunc(x[2]) else hi := Trunc(x[3]);
  if (n < 0) or (n > 10000000) or (x[1] < 0) or (x[1] > 1) or (x[2] < 0) or (x[2] > n) or (hi < Trunc(x[2])) or (hi > n) then exit(NumErr);
  sum := 0;
  for i := Trunc(x[2]) to hi do sum := sum + BinomMass(i, n, x[1]);
  Result := NumValue(sum);
end;

function FnBinomInv(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue; n, k: Integer; sum: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  n := Trunc(x[0]);
  if (n < 0) or (n > 10000000) or (x[1] < 0) or (x[1] > 1) or (x[2] <= 0) or (x[2] >= 1) then exit(NumErr);
  sum := 0;
  for k := 0 to n do
  begin
    sum := sum + BinomMass(k, n, x[1]);
    if sum >= x[2] - 1e-12 then exit(NumValue(k));
  end;
  Result := NumValue(n);
end;

{ NEGBINOM.DIST(failures; successes; p; cumulative) }
function NegBinom(const a: TNodeArray; s: TCellSource; old: Boolean): TValue;
var x: array[0..3] of Double; bad: TValue; f, k: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  f := Int(x[0]); k := Int(x[1]);
  if (f < 0) or (k < 1) or (x[2] <= 0) or (x[2] >= 1) then exit(NumErr);
  if (not old) and (x[3] <> 0) then exit(NumValue(BetaI(x[2], k, f + 1)));
  Result := NumValue(Exp(LnChoose(f + k - 1, f) + k * Ln(x[2]) + f * Ln(1 - x[2])));
end;

function FnNegBinom(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := NegBinom(a, s, False);
end;

function FnNegBinomOld(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := NegBinom(a, s, True);
end;

function FnPoisson(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue; k: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  k := Int(x[0]);
  if (k < 0) or (x[1] < 0) then exit(NumErr);
  if x[2] <> 0 then exit(NumValue(1 - GamP(k + 1, x[1])));
  if x[1] = 0 then exit(NumValue(Ord(k = 0)));
  Result := NumValue(Exp(k * Ln(x[1]) - x[1] - LnGam(k + 1)));
end;

function HypMass(k, n, hit, total: Double): Double;
begin
  if (k < 0) or (k > n) or (k > hit) or (n - k > total - hit) then exit(0);
  Result := Exp(LnChoose(hit, k) + LnChoose(total - hit, n - k) - LnChoose(total, n));
end;

{ HYPGEOM.DIST(sample_successes; sample; successes; population; cumulative) }
function HypGeom(const a: TNodeArray; s: TCellSource; old: Boolean): TValue;
var x: array[0..4] of Double; bad: TValue; k, n, hit, total: Double; i: Integer; sum: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  k := Int(x[0]); n := Int(x[1]); hit := Int(x[2]); total := Int(x[3]);
  if (k < 0) or (n < 0) or (hit < 0) or (total <= 0) or (n > total) or (hit > total) then exit(NumErr);
  if (old or (x[4] = 0)) and ((k > n) or (k > hit)) then exit(NumValue(0));        { more than there are to draw }
  if old or (x[4] = 0) then exit(NumValue(HypMass(k, n, hit, total)));
  sum := 0;
  for i := 0 to Trunc(Min(k, 10000000)) do sum := sum + HypMass(i, n, hit, total);
  Result := NumValue(sum);
end;

function FnHypGeom(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := HypGeom(a, s, False);
end;

function FnHypGeomOld(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := HypGeom(a, s, True);
end;

{ -------------------------------------------------------------- exponential, Weibull, lognormal, error function }

function FnExponDist(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (x[1] <= 0) then exit(NumErr);
  if x[2] <> 0 then Result := NumValue(1 - Exp(-x[1] * x[0])) else Result := NumValue(x[1] * Exp(-x[1] * x[0]));
end;

function FnWeibull(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue; u: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (x[1] <= 0) or (x[2] <= 0) then exit(NumErr);
  if x[0] = 0 then
  begin
    if (x[3] = 0) and (x[1] = 1) then exit(NumValue(1 / x[2]));
    exit(NumValue(0));
  end;
  u := Power(x[0] / x[2], x[1]);
  if x[3] <> 0 then Result := NumValue(1 - Exp(-u)) else Result := NumValue(x[1] / x[0] * u * Exp(-u));
end;

function FnLogNormDist(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue;
begin
  x[3] := 1;
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[2] <= 0) then exit(NumErr);
  if x[3] <> 0 then Result := NumValue(NormBelow((Ln(x[0]) - x[1]) / x[2]))
  else Result := NumValue(NormDensity((Ln(x[0]) - x[1]) / x[2]) / (x[0] * x[2]));
end;

function FnLogInv(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[0] >= 1) or (x[2] <= 0) then exit(NumErr);
  Result := NumValue(Exp(x[1] + x[2] * NormInverse(x[0])));
end;

function ErfOf(v: Double): Double;
begin
  if v = 0 then exit(0);
  Result := GamP(0.5, v * v);
  if v < 0 then Result := -Result;
end;

function FnErf(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..1] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (Length(a) = 2) and not IsOmitted(a[1]) then Result := NumValue(ErfOf(x[1]) - ErfOf(x[0]))
  else Result := NumValue(ErfOf(x[0]));
end;

function FnErfc(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..0] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if x[0] <= 0 then Result := NumValue(1 - ErfOf(x[0]))
  else if x[0] < 0.5 then Result := NumValue(1 - ErfOf(x[0]))
  { the tail worked out directly, which holds its figures far out }
  else Result := NumValue(2 * NormBelow(-x[0] * Sqrt(2)));
end;

{ -------------------------------------------------------------- tests of samples }

function FnZTest(const a: TNodeArray; s: TCellSource): TValue;
var v: TDoubles; x, sigma, mean, variance: Double; bad: TValue;
begin
  if not NumberList(a[0], s, v) then exit(ErrValue);
  if Length(v) = 0 then exit(NAValue);
  if not ArgNumber(a[1], s, x, bad) then exit(bad);
  MeanVar(v, mean, variance);
  sigma := Sqrt(variance);
  if (Length(a) > 2) and not IsOmitted(a[2]) then
    if not ArgNumber(a[2], s, sigma, bad) then exit(bad);
  if sigma <= 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(1 - NormBelow((mean - x) / (sigma / Sqrt(Length(v)))));
end;

function FnTTest(const a: TNodeArray; s: TCellSource): TValue;
var
  u, v, d: TDoubles;
  t, u1, u2, w1, w2, df, mu, mw, p: Double;
  i, tails, kind: Integer;
  x: Double;
  bad: TValue;
begin
  if not NumberList(a[0], s, u) or not NumberList(a[1], s, v) then exit(ErrValue);
  if not ArgNumber(a[2], s, x, bad) then exit(bad);
  tails := Trunc(x);
  if not ArgNumber(a[3], s, x, bad) then exit(bad);
  kind := Trunc(x);
  if (tails < 1) or (tails > 2) or (kind < 1) or (kind > 3) then exit(NumErr);
  if (Length(u) < 2) or (Length(v) < 2) then exit(ErrValueOf(ecDiv0));
  if kind = 1 then
  begin
    if Length(u) <> Length(v) then exit(NAValue);
    SetLength(d, Length(u));
    for i := 0 to High(u) do d[i] := u[i] - v[i];
    MeanVar(d, mu, w1);
    if w1 = 0 then exit(ErrValueOf(ecDiv0));
    t := mu / Sqrt(w1 / Length(d));
    df := Length(d) - 1;
  end
  else
  begin
    MeanVar(u, mu, w1);
    MeanVar(v, mw, w2);
    u1 := Length(u); u2 := Length(v);
    if kind = 2 then
    begin
      df := u1 + u2 - 2;
      t := ((u1 - 1) * w1 + (u2 - 1) * w2) / df * (1 / u1 + 1 / u2);
    end
    else
    begin
      t := w1 / u1 + w2 / u2;
      if t = 0 then exit(ErrValueOf(ecDiv0));
      df := Sqr(t) / (Sqr(w1 / u1) / (u1 - 1) + Sqr(w2 / u2) / (u2 - 1));
    end;
    if t = 0 then exit(ErrValueOf(ecDiv0));
    t := (mu - mw) / Sqrt(t);
  end;
  p := 0.5 * BetaI(df / (df + t * t), df / 2, 0.5);
  Result := NumValue(tails * p);
end;

function FnFTest(const a: TNodeArray; s: TCellSource): TValue;
var u, v: TDoubles; m, w1, w2, p: Double;
begin
  if not NumberList(a[0], s, u) or not NumberList(a[1], s, v) then exit(ErrValue);
  if (Length(u) < 2) or (Length(v) < 2) then exit(ErrValueOf(ecDiv0));
  MeanVar(u, m, w1);
  MeanVar(v, m, w2);
  if (w1 = 0) or (w2 = 0) then exit(ErrValueOf(ecDiv0));
  p := 1 - FCdf(w1 / w2, Length(u) - 1, Length(v) - 1);
  if p > 0.5 then p := 1 - p;
  Result := NumValue(2 * p);
end;

{ CHISQ.TEST(actual; expected) }
function FnChiTest(const a: TNodeArray; s: TCellSource): TValue;
var got, want: TTable; i, df, pairs: Integer; sum: Double;
begin
  if not ReadTable(a[0], s, got) or not ReadTable(a[1], s, want) then exit(ErrValue);
  if (got.Rows <> want.Rows) or (got.Cols <> want.Cols) then exit(NAValue);
  sum := 0;
  pairs := 0;
  for i := 0 to High(got.V) do
  begin
    if got.V[i].IsEmpty and want.V[i].IsEmpty then continue;
    Inc(pairs);
    if (got.V[i].Kind <> vkNum) or (want.V[i].Kind <> vkNum) then exit(ErrValue);
    if want.V[i].Num = 0 then exit(ErrValueOf(ecDiv0));
    if want.V[i].Num < 0 then exit(NumErr);
    sum := sum + Sqr(got.V[i].Num - want.V[i].Num) / want.V[i].Num;
  end;
  if (got.Rows = 1) or (got.Cols = 1) then df := pairs - 1
  else df := (got.Rows - 1) * (got.Cols - 1);
  if df < 1 then exit(NAValue);
  Result := NumValue(ChiRight(sum, df));
end;

function FnConfidenceT(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue; n: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  n := Int(x[2]);
  if (x[0] <= 0) or (x[0] >= 1) or (x[1] <= 0) or (n < 1) then exit(NumErr);
  if n = 1 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(TInverseLeft(1 - x[0] / 2, n - 1) * x[1] / Sqrt(n));
end;

{ PERCENTRANK(list; x; figures): where x stands among the numbers, 0 to 1 }
function PercentRank(const a: TNodeArray; s: TCellSource; exclusive: Boolean): TValue;
var
  v: TDoubles;
  x, digits, rank, lo, hi, scale: Double;
  i, below: Integer;
  found, havelo, havehi: Boolean;
  bad: TValue;
begin
  if not NumberList(a[0], s, v) then exit(ErrValue);
  if Length(v) = 0 then exit(NumErr);
  if not ArgNumber(a[1], s, x, bad) then exit(bad);
  digits := 3;
  if (Length(a) > 2) and not IsOmitted(a[2]) then
    if not ArgNumber(a[2], s, digits, bad) then exit(bad);
  if (digits < 1) or (digits > 15) then exit(NumErr);
  below := 0;
  found := False; havelo := False; havehi := False;
  lo := 0; hi := 0;
  for i := 0 to High(v) do
  begin
    if v[i] < x then
    begin
      Inc(below);
      if not havelo or (v[i] > lo) then begin lo := v[i]; havelo := True; end;
    end
    else if v[i] = x then found := True
    else if not havehi or (v[i] < hi) then begin hi := v[i]; havehi := True; end;
  end;
  if not found and not (havelo and havehi) then exit(NAValue);
  if found then rank := below
  else
  begin
    { from the last of the numbers equal to the one below, to the one above }
    rank := below - 1 + (x - lo) / (hi - lo);
  end;
  if exclusive then rank := (rank + 1) / (Length(v) + 1)
  else if Length(v) = 1 then rank := 1
  else rank := rank / (Length(v) - 1);
  scale := IntPower(10, Trunc(digits));
  Result := NumValue(Int(rank * scale + 1e-9) / scale);
end;

function FnPercentRank(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := PercentRank(a, s, False);
end;

function FnPercentRankExc(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := PercentRank(a, s, True);
end;

{ PROB(values; probabilities; low; high) }
function FnProb(const a: TNodeArray; s: TCellSource): TValue;
var v, p: TDoubles; lo, hi, sum, all: Double; i: Integer; bad: TValue;
begin
  if not NumberList(a[0], s, v) or not NumberList(a[1], s, p) then exit(ErrValue);
  if Length(v) <> Length(p) then exit(NAValue);
  if not ArgNumber(a[2], s, lo, bad) then exit(bad);
  hi := lo;
  if (Length(a) > 3) and not IsOmitted(a[3]) then
    if not ArgNumber(a[3], s, hi, bad) then exit(bad);
  sum := 0; all := 0;
  for i := 0 to High(v) do
  begin
    if (p[i] < 0) or (p[i] > 1) then exit(NumErr);
    all := all + p[i];
    if (v[i] >= lo) and (v[i] <= hi) then sum := sum + p[i];
  end;
  if Abs(all - 1) > 1e-7 then exit(NumErr);
  Result := NumValue(sum);
end;

{ VARA and friends: text counts as 0 and TRUE as 1 }
function SpreadA(const a: TNodeArray; s: TCellSource; sample, root: Boolean): TValue;
var t: TTable; i, k, n: Integer; sum, sq, mean, d: Double; v: TValue; list: TDoubles;

  procedure Add(x: Double);
  begin
    if n >= Length(list) then SetLength(list, n * 2 + 16);
    list[n] := x;
    Inc(n);
  end;

begin
  n := 0;
  list := nil;
  for k := 0 to High(a) do
  begin
    if ReadTable(a[k], s, t) then
    begin
      for i := 0 to High(t.V) do
      begin
        if t.V[i].IsEmpty then continue;
        if t.V[i].Kind in [vkErr, vkNA] then exit(t.V[i]);
        if t.V[i].Kind = vkNum then Add(t.V[i].Num) else Add(0);
      end;
    end
    else
    begin
      if not ArgNumber(a[k], s, d, v) then exit(v);
      Add(d);
    end;
  end;
  if (n = 0) or (sample and (n < 2)) then exit(ErrValueOf(ecDiv0));
  sum := 0;
  for i := 0 to n - 1 do sum := sum + list[i];
  mean := sum / n;
  sq := 0;
  for i := 0 to n - 1 do sq := sq + Sqr(list[i] - mean);
  if sample then sq := sq / (n - 1) else sq := sq / n;
  if root then sq := Sqrt(sq);
  Result := NumValue(sq);
end;

function FnVarA(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := SpreadA(a, s, True, False);
end;

function FnVarPA(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := SpreadA(a, s, False, False);
end;

function FnStdevA(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := SpreadA(a, s, True, True);
end;

function FnStdevPA(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := SpreadA(a, s, False, True);
end;

{ -------------------------------------------------------------- more number functions }

function FnMultinomial(const a: TNodeArray; s: TCellSource): TValue;
var v: TDoubles; i, k: Integer; total, res: Double;
begin
  total := 0;
  res := 0;
  for k := 0 to High(a) do
  begin
    if not NumberList(a[k], s, v) then exit(ErrValue);
    for i := 0 to High(v) do
    begin
      if v[i] < 0 then exit(NumErr);
      total := total + Int(v[i]);
      res := res - LnGam(Int(v[i]) + 1);
    end;
  end;
  res := Exp(res + LnGam(total + 1));
  if res < 1e15 then res := Round(res);
  Result := NumValue(res);
end;

function FnSeriesSum(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; v: TDoubles; bad: TValue; i: Integer; sum: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if not NumberList(a[3], s, v) then exit(ErrValue);
  sum := 0;
  for i := 0 to High(v) do sum := sum + v[i] * Power(x[0], x[1] + i * x[2]);
  Result := NumValue(sum);
end;

{ what: 0 SQRTPI, 1 SEC, 2 CSC, 3 COT, 4 SECH, 5 CSCH, 6 COTH, 7 ACOT, 8 ACOTH }
function OneArg_(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var x: array[0..0] of Double; bad: TValue; v, d: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  v := x[0];
  case what of
    0: if v < 0 then exit(NumErr) else d := Sqrt(v * Pi);
    1: begin d := Cos(v); if d = 0 then exit(ErrValueOf(ecDiv0)); d := 1 / d; end;
    2: begin d := Sin(v); if d = 0 then exit(ErrValueOf(ecDiv0)); d := 1 / d; end;
    3: begin d := Sin(v); if d = 0 then exit(ErrValueOf(ecDiv0)); d := Cos(v) / d; end;
    4: if Abs(v) > 700 then d := 0 else d := 1 / Cosh(v);
    5: if v = 0 then exit(ErrValueOf(ecDiv0)) else if Abs(v) > 700 then d := 0 else d := 1 / Sinh(v);
    6: if v = 0 then exit(ErrValueOf(ecDiv0)) else d := 1 / Tanh(v);
    7: d := Pi / 2 - ArcTan(v);
  else
    if Abs(v) <= 1 then exit(NumErr) else d := 0.5 * Ln((v + 1) / (v - 1));
  end;
  Result := NumValue(d);
end;

function FnSqrtPi(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 0); end;
function FnSec(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 1); end;
function FnCsc(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 2); end;
function FnCot(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 3); end;
function FnSech(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 4); end;
function FnCsch(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 5); end;
function FnCoth(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 6); end;
function FnAcot(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 7); end;
function FnAcoth(const a: TNodeArray; s: TCellSource): TValue; begin Result := OneArg_(a, s, 8); end;

function FnCombinA(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..1] of Double; bad: TValue; n, k, r: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  n := Int(x[0]); k := Int(x[1]);
  if (n < 0) or (k < 0) or ((n = 0) and (k > 0)) then exit(NumErr);
  if k = 0 then exit(NumValue(1));
  r := Exp(LnChoose(n + k - 1, k));
  if r < 1e15 then r := Round(r);
  Result := NumValue(r);
end;

function FnPermutationA(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..1] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] < 0) or (x[1] < 0) then exit(NumErr);
  Result := NumValue(IntPower(Int(x[0]), Trunc(x[1])));
end;

{ -------------------------------------------------------------- a few money functions }

function FnRri(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[1] = 0) or (x[2] / x[1] < 0) then exit(NumErr);
  Result := NumValue(Power(x[2] / x[1], 1 / x[0]) - 1);
end;

function FnPDuration(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..2] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[1] <= 0) or (x[2] <= 0) then exit(NumErr);
  Result := NumValue((Ln(x[2]) - Ln(x[1])) / Ln(1 + x[0]));
end;

{ ISPMT(rate; period; periods; present value) }
function FnIsPmt(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..3] of Double; bad: TValue;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  if x[2] = 0 then exit(ErrValueOf(ecDiv0));
  Result := NumValue(x[3] * x[0] * (x[1] / x[2] - 1));
end;

function FnFvSchedule(const a: TNodeArray; s: TCellSource): TValue;
var v: TDoubles; bad: TValue; p: Double; i: Integer;
begin
  if not ArgNumber(a[0], s, p, bad) then exit(bad);
  if not NumberList(a[1], s, v) then exit(ErrValue);
  for i := 0 to High(v) do p := p * (1 + v[i]);
  Result := NumValue(p);
end;

{ DB(cost; salvage; life; period; months in the first year) }
function FnDb(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..4] of Double; bad: TValue; rate, total, d: Double; i, life, per: Integer;
begin
  x[4] := 12;
  if not Numbers_(a, s, x, bad) then exit(bad);
  life := Trunc(x[2]); per := Trunc(x[3]);
  if (x[0] < 0) or (x[1] < 0) or (life <= 0) or (life > 100000) or (per < 1) or (x[4] < 1) or (x[4] > 12) or
    (per > life + Ord(x[4] < 12)) then exit(NumErr);
  if x[0] = 0 then exit(NumValue(0));
  rate := Int((1 - Power(x[1] / x[0], 1 / life)) * 1000 + 0.5) / 1000;
  d := x[0] * rate * x[4] / 12;
  total := d;
  for i := 2 to per do
  begin
    if i = life + 1 then d := (x[0] - total) * rate * (12 - x[4]) / 12
    else d := (x[0] - total) * rate;
    total := total + d;
  end;
  Result := NumValue(d);
end;

{ one period of declining balance }
function DdbOf(cost, salvage, life, factor: Double; period: Integer): Double;
var rate, was, now: Double;
begin
  rate := factor / life;
  if rate >= 1 then
  begin
    rate := 1;
    if period = 1 then was := cost else was := 0;
  end
  else was := cost * Power(1 - rate, period - 1);
  if rate >= 1 then now := 0 else now := cost * Power(1 - rate, period);
  if now < salvage then Result := was - salvage else Result := was - now;
  if Result < 0 then Result := 0;
end;

{ the depreciation of the first periods, going over to straight line for good once that is the larger; left is the life
  the straight line spreads over }
function VdbUpTo(cost, salvage, life, left, period, factor: Double): Double;
var i, last: Integer; rest, d, sl: Double; straight: Boolean;
begin
  Result := 0;
  last := Ceil(period);
  rest := cost - salvage;
  straight := False;
  sl := 0;
  for i := 1 to last do
  begin
    if not straight then
    begin
      d := DdbOf(cost, salvage, life, factor, i);
      if left - (i - 1) > 0 then sl := rest / (left - (i - 1)) else sl := rest;
      if sl > d then begin d := sl; straight := True; end
      else rest := rest - d;
    end
    else d := sl;
    if i = last then d := d * (period + 1 - last);
    Result := Result + d;
  end;
end;

{ VDB(cost; salvage; life; start; end; factor; no switch to straight line) }
function FnVdb(const a: TNodeArray; s: TCellSource): TValue;
var x: array[0..6] of Double; bad: TValue; cost, salvage, life, first, last, factor, sum, part, book: Double; i: Integer;
begin
  x[5] := 2; x[6] := 0;
  if not Numbers_(a, s, x, bad) then exit(bad);
  cost := x[0]; salvage := x[1]; life := x[2]; first := x[3]; last := x[4]; factor := x[5];
  if (cost < 0) or (salvage < 0) or (life <= 0) or (life > 100000) or (first < 0) or (last < first) or (last > life) or (factor <= 0) then exit(NumErr);
  if x[6] <> 0 then
  begin
    sum := 0;
    for i := Trunc(first) + 1 to Ceil(last) do
    begin
      part := DdbOf(cost, salvage, life, factor, i);
      if i = Trunc(first) + 1 then part := part * (Min(last, i) - first)
      else if i = Ceil(last) then part := part * (last - (i - 1));
      sum := sum + part;
    end;
    exit(NumValue(sum));
  end;
  { what the asset is worth when the stretch starts, then the stretch with the life that is left, as Excel does }
  book := cost - VdbUpTo(cost, salvage, life, life, first, factor);
  Result := NumValue(VdbUpTo(book, salvage, life, life - first, last - first, factor));
end;

{ DOLLARDE and DOLLARFR: a price written with its fraction after the point, 1.02 = 1 2/16 }
function DollarParts(const a: TNodeArray; s: TCellSource; toDecimal: Boolean): TValue;
var x: array[0..1] of Double; bad: TValue; f, whole, part, scale: Double;
begin
  if not Numbers_(a, s, x, bad) then exit(bad);
  f := Int(x[1]);
  if f < 0 then exit(NumErr);
  if f < 1 then exit(ErrValueOf(ecDiv0));
  whole := Int(x[0]);
  part := x[0] - whole;
  scale := IntPower(10, Ceil(Log10(f) - 1e-12));
  if toDecimal then Result := NumValue(whole + part * scale / f)
  else Result := NumValue(whole + part * f / scale);
end;

function FnDollarDe(const a: TNodeArray; s: TCellSource): TValue; begin Result := DollarParts(a, s, True); end;
function FnDollarFr(const a: TNodeArray; s: TCellSource): TValue; begin Result := DollarParts(a, s, False); end;

{ -------------------------------------------------------------- about a cell }

function FnFormulaText(const a: TNodeArray; s: TCellSource): TValue;
var r1, c1, r2, c2: Integer; t: string;
begin
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  t := s.FormulaText(r1, c1);
  if t = '' then exit(NAValue);
  if t[1] = '+' then t := '=' + Copy(t, 2, MaxInt);
  if t[1] <> '=' then t := '=' + t;
  Result := StrValue(t);
end;

function FnIsFormula(const a: TNodeArray; s: TCellSource): TValue;
var r1, c1, r2, c2: Integer;
begin
  if not RectOf(a[0], s, r1, c1, r2, c2) then exit(ErrValue);
  Result := Bool(s.FormulaText(r1, c1) <> '');
end;

{ GETPIVOTDATA(data field; a cell of the pivot table; field; item; ...) }
function FnGetPivotData(const a: TNodeArray; s: TCellSource): TValue;
var
  data: string;
  bad: TValue;
  r1, c1, r2, c2, i, n: Integer;
  fields, items: array of string;
begin
  if Odd(Length(a)) then exit(ErrValueOf(ecRef));
  if not ArgString(a[0], s, data, bad) then exit(bad);
  n := (Length(a) - 2) div 2;
  SetLength(fields, n);
  SetLength(items, n);
  for i := 0 to n - 1 do
  begin
    if not ArgString(a[2 + 2 * i], s, fields[i], bad) then exit(bad);
    if not ArgString(a[3 + 2 * i], s, items[i], bad) then exit(bad);
  end;
  if not RectOf(a[1], s, r1, c1, r2, c2) then exit(ErrValueOf(ecRef));
  Result := s.PivotData(r1, c1, data, fields, items);
end;

function FnIsRef(const a: TNodeArray; s: TCellSource): TValue;
var r1, c1, r2, c2: Integer;
begin
  Result := Bool(RectOf(a[0], s, r1, c1, r2, c2));
end;

{ -------------------------------------------------------------- CONVERT }

type
  TUnit = record
    Name: string;
    Kind: Char;          { units of one kind convert to each other }
    Size: Double;        { in the kind's base unit }
    Metric: Boolean;     { takes k, m, M ... in front }
  end;

const
  UnitCount = 106;
  Units: array[0..UnitCount - 1] of TUnit = (
    { mass, grams }
    (Name: 'g'; Kind: 'm'; Size: 1; Metric: True), (Name: 'sg'; Kind: 'm'; Size: 14593.9029372064; Metric: False),
    (Name: 'lbm'; Kind: 'm'; Size: 453.59237; Metric: False), (Name: 'u'; Kind: 'm'; Size: 1.660538782e-24; Metric: True),
    (Name: 'ozm'; Kind: 'm'; Size: 28.349523125; Metric: False), (Name: 'grain'; Kind: 'm'; Size: 0.06479891; Metric: False),
    (Name: 'cwt'; Kind: 'm'; Size: 45359.237; Metric: False), (Name: 'uk_cwt'; Kind: 'm'; Size: 50802.34544; Metric: False),
    (Name: 'stone'; Kind: 'm'; Size: 6350.29318; Metric: False), (Name: 'ton'; Kind: 'm'; Size: 907184.74; Metric: False),
    (Name: 'uk_ton'; Kind: 'm'; Size: 1016046.9088; Metric: False),
    { distance, metres }
    (Name: 'm'; Kind: 'd'; Size: 1; Metric: True), (Name: 'mi'; Kind: 'd'; Size: 1609.344; Metric: False),
    (Name: 'Nmi'; Kind: 'd'; Size: 1852; Metric: False), (Name: 'in'; Kind: 'd'; Size: 0.0254; Metric: False),
    (Name: 'ft'; Kind: 'd'; Size: 0.3048; Metric: False), (Name: 'yd'; Kind: 'd'; Size: 0.9144; Metric: False),
    (Name: 'ang'; Kind: 'd'; Size: 1e-10; Metric: True), (Name: 'Pica'; Kind: 'd'; Size: 0.0254 / 72; Metric: False),
    (Name: 'pica'; Kind: 'd'; Size: 0.0254 / 6; Metric: False), (Name: 'ell'; Kind: 'd'; Size: 1.143; Metric: False),
    (Name: 'ly'; Kind: 'd'; Size: 9.4607304725808e15; Metric: True), (Name: 'parsec'; Kind: 'd'; Size: 3.08567758128155e16; Metric: True),
    (Name: 'survey_mi'; Kind: 'd'; Size: 1609.34721869444; Metric: False),
    (Name: 'Picapt'; Kind: 'd'; Size: 0.0254 / 72; Metric: False),
    { time, seconds }
    (Name: 'yr'; Kind: 't'; Size: 31557600; Metric: False), (Name: 'day'; Kind: 't'; Size: 86400; Metric: False),
    (Name: 'd'; Kind: 't'; Size: 86400; Metric: False), (Name: 'hr'; Kind: 't'; Size: 3600; Metric: False),
    (Name: 'mn'; Kind: 't'; Size: 60; Metric: False), (Name: 'min'; Kind: 't'; Size: 60; Metric: False),
    (Name: 'sec'; Kind: 't'; Size: 1; Metric: True), (Name: 's'; Kind: 't'; Size: 1; Metric: True),
    { pressure, pascals }
    (Name: 'Pa'; Kind: 'p'; Size: 1; Metric: True), (Name: 'p'; Kind: 'p'; Size: 1; Metric: True),
    (Name: 'atm'; Kind: 'p'; Size: 101325; Metric: True), (Name: 'at'; Kind: 'p'; Size: 101325; Metric: True),
    (Name: 'mmHg'; Kind: 'p'; Size: 133.322; Metric: True), (Name: 'psi'; Kind: 'p'; Size: 6894.75729316836; Metric: False),
    (Name: 'Torr'; Kind: 'p'; Size: 133.322368421053; Metric: False),
    { force, newtons }
    (Name: 'N'; Kind: 'f'; Size: 1; Metric: True), (Name: 'dyn'; Kind: 'f'; Size: 1e-5; Metric: True),
    (Name: 'lbf'; Kind: 'f'; Size: 4.4482216152605; Metric: False), (Name: 'pond'; Kind: 'f'; Size: 0.00980665; Metric: True),
    { energy, joules }
    (Name: 'J'; Kind: 'e'; Size: 1; Metric: True), (Name: 'e'; Kind: 'e'; Size: 1e-7; Metric: True),
    (Name: 'c'; Kind: 'e'; Size: 4.184; Metric: True), (Name: 'cal'; Kind: 'e'; Size: 4.1868; Metric: True),
    (Name: 'eV'; Kind: 'e'; Size: 1.602176487e-19; Metric: True), (Name: 'HPh'; Kind: 'e'; Size: 2684519.53769617; Metric: False),
    (Name: 'Wh'; Kind: 'e'; Size: 3600; Metric: True), (Name: 'flb'; Kind: 'e'; Size: 1.3558179483314; Metric: False),
    (Name: 'BTU'; Kind: 'e'; Size: 1055.05585262; Metric: False),
    { power, watts }
    (Name: 'HP'; Kind: 'w'; Size: 745.699871582270; Metric: False), (Name: 'W'; Kind: 'w'; Size: 1; Metric: True),
    (Name: 'PS'; Kind: 'w'; Size: 735.49875; Metric: False),
    { magnetism, teslas }
    (Name: 'T'; Kind: 'g'; Size: 1; Metric: True), (Name: 'ga'; Kind: 'g'; Size: 1e-4; Metric: True),
    { volume, litres }
    (Name: 'tsp'; Kind: 'v'; Size: 0.00492892159375; Metric: False), (Name: 'tbs'; Kind: 'v'; Size: 0.01478676478125; Metric: False),
    (Name: 'oz'; Kind: 'v'; Size: 0.0295735295625; Metric: False), (Name: 'cup'; Kind: 'v'; Size: 0.2365882365; Metric: False),
    (Name: 'pt'; Kind: 'v'; Size: 0.473176473; Metric: False), (Name: 'uk_pt'; Kind: 'v'; Size: 0.56826125; Metric: False),
    (Name: 'qt'; Kind: 'v'; Size: 0.946352946; Metric: False), (Name: 'gal'; Kind: 'v'; Size: 3.785411784; Metric: False),
    (Name: 'l'; Kind: 'v'; Size: 1; Metric: True), (Name: 'L'; Kind: 'v'; Size: 1; Metric: True),
    (Name: 'lt'; Kind: 'v'; Size: 1; Metric: True), (Name: 'm3'; Kind: 'v'; Size: 1000; Metric: True),
    (Name: 'ft3'; Kind: 'v'; Size: 28.316846592; Metric: False), (Name: 'in3'; Kind: 'v'; Size: 0.016387064; Metric: False),
    (Name: 'yd3'; Kind: 'v'; Size: 764.554857984; Metric: False), (Name: 'barrel'; Kind: 'v'; Size: 158.987294928; Metric: False),
    (Name: 'uk_gal'; Kind: 'v'; Size: 4.54609; Metric: False), (Name: 'uk_qt'; Kind: 'v'; Size: 1.1365225; Metric: False),
    (Name: 'tspm'; Kind: 'v'; Size: 0.005; Metric: False), (Name: 'bushel'; Kind: 'v'; Size: 35.23907016688; Metric: False),
    (Name: 'regton'; Kind: 'v'; Size: 2831.6846592; Metric: False), (Name: 'GRT'; Kind: 'v'; Size: 2831.6846592; Metric: False),
    (Name: 'MTON'; Kind: 'v'; Size: 1132.67386368; Metric: False),
    { area, square metres }
    (Name: 'Morgen'; Kind: 'a'; Size: 2500; Metric: False),
    (Name: 'uk_acre'; Kind: 'a'; Size: 4046.8564224; Metric: False), (Name: 'us_acre'; Kind: 'a'; Size: 4046.87260987425; Metric: False),
    (Name: 'ha'; Kind: 'a'; Size: 10000; Metric: False), (Name: 'ar'; Kind: 'a'; Size: 100; Metric: True),
    (Name: 'm2'; Kind: 'a'; Size: 1; Metric: True), (Name: 'ft2'; Kind: 'a'; Size: 0.09290304; Metric: False),
    (Name: 'in2'; Kind: 'a'; Size: 0.00064516; Metric: False), (Name: 'mi2'; Kind: 'a'; Size: 2589988.110336; Metric: False),
    (Name: 'yd2'; Kind: 'a'; Size: 0.83612736; Metric: False),
    { other spellings }
    (Name: 'shweight'; Kind: 'm'; Size: 45359.237; Metric: False), (Name: 'lcwt'; Kind: 'm'; Size: 50802.34544; Metric: False),
    (Name: 'hweight'; Kind: 'm'; Size: 50802.34544; Metric: False), (Name: 'brton'; Kind: 'm'; Size: 1016046.9088; Metric: False),
    (Name: 'LTON'; Kind: 'm'; Size: 1016046.9088; Metric: False), (Name: 'hh'; Kind: 'e'; Size: 2684519.53769617; Metric: False),
    (Name: 'h'; Kind: 'w'; Size: 745.699871582270; Metric: False),
    { information, bits }
    (Name: 'bit'; Kind: 'i'; Size: 1; Metric: True), (Name: 'byte'; Kind: 'i'; Size: 8; Metric: True),
    { speed, metres a second }
    (Name: 'm/s'; Kind: 's'; Size: 1; Metric: True), (Name: 'm/h'; Kind: 's'; Size: 1 / 3600; Metric: True),
    (Name: 'mph'; Kind: 's'; Size: 0.44704; Metric: False), (Name: 'kn'; Kind: 's'; Size: 1852 / 3600; Metric: False),
    (Name: 'admkn'; Kind: 's'; Size: 0.514773333333333; Metric: False),
    { temperature: by their own rule }
    (Name: 'C'; Kind: 'T'; Size: 1; Metric: False));

{ the unit a name says, with its prefix; temperatures other than C are matched apart }
function FindUnit(const name: string; out kind: Char; out size: Double): Boolean;
const
  Prefix: array[0..19] of string = ('Y', 'Z', 'E', 'P', 'T', 'G', 'M', 'k', 'h', 'da', 'd', 'c', 'm', 'u', 'n', 'p', 'f', 'a', 'z', 'y');
  Power_: array[0..19] of Integer = (24, 21, 18, 15, 12, 9, 6, 3, 2, 1, -1, -2, -3, -6, -9, -12, -15, -18, -21, -24);
  Binary: array[0..7] of string = ('ki', 'Mi', 'Gi', 'Ti', 'Pi', 'Ei', 'Zi', 'Yi');
var
  i, p: Integer;
  rest, n: string;
  exp: Integer;
begin
  Result := False;
  n := StringReplace(name, '^', '', []);
  if n = 'pc' then n := 'parsec';
  for i := 0 to UnitCount - 1 do
    if Units[i].Name = n then
    begin
      kind := Units[i].Kind; size := Units[i].Size;
      exit(True);
    end;
  { a length with 2 after it is an area, with 3 a volume (held in litres) }
  if (Length(n) > 1) and (n[Length(n)] in ['2', '3']) then
  begin
    rest := Copy(n, 1, Length(n) - 1);
    if (rest <> 'm') and FindUnit(rest, kind, size) and (kind = 'd') then
    begin
      if n[Length(n)] = '2' then begin kind := 'a'; size := size * size; end
      else begin kind := 'v'; size := size * size * size * 1000; end;
      exit(True);
    end;
  end;
  for i := 0 to High(Binary) do
    if Copy(n, 1, 2) = Binary[i] then
    begin
      rest := Copy(n, 3, MaxInt);
      if (rest <> 'bit') and (rest <> 'byte') then continue;
      kind := 'i';
      size := IntPower(1024, i + 1);
      if rest = 'byte' then size := size * 8;
      exit(True);
    end;
  for p := 0 to High(Prefix) do
    if Copy(n, 1, Length(Prefix[p])) = Prefix[p] then
    begin
      rest := Copy(n, Length(Prefix[p]) + 1, MaxInt);
      for i := 0 to UnitCount - 1 do
        if Units[i].Metric and (Units[i].Name = rest) then
        begin
          exp := Power_[p];
          { a kilometre squared is a million square metres }
          if (rest <> '') and (rest[Length(rest)] = '2') then exp := exp * 2;
          if (rest <> '') and (rest[Length(rest)] = '3') then exp := exp * 3;
          kind := Units[i].Kind;
          size := Units[i].Size * IntPower(10, exp);
          exit(True);
        end;
    end;
end;

function Temperature(const name: string; v: Double; toKelvin: Boolean; out r: Double): Boolean;
begin
  Result := True;
  if (name = 'C') or (name = 'cel') then begin if toKelvin then r := v + 273.15 else r := v - 273.15; end
  else if (name = 'F') or (name = 'fah') then begin if toKelvin then r := (v - 32) / 1.8 + 273.15 else r := (v - 273.15) * 1.8 + 32; end
  else if (name = 'K') or (name = 'kel') then r := v
  else if name = 'Rank' then begin if toKelvin then r := v / 1.8 else r := v * 1.8; end
  else if name = 'Reau' then begin if toKelvin then r := v * 1.25 + 273.15 else r := (v - 273.15) / 1.25; end
  else Result := False;
end;

function FnConvert(const a: TNodeArray; s: TCellSource): TValue;
var
  v, k, r, s1, s2: Double;
  from, into: string;
  k1, k2: Char;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, v, bad) then exit(bad);
  if not ArgString(a[1], s, from, bad) then exit(bad);
  if not ArgString(a[2], s, into, bad) then exit(bad);
  if Temperature(from, v, True, k) then
  begin
    if not Temperature(into, k, False, r) then exit(NAValue);
    exit(NumValue(r));
  end;
  if not FindUnit(from, k1, s1) or not FindUnit(into, k2, s2) or (k1 <> k2) then exit(NAValue);
  Result := NumValue(v * s1 / s2);
end;

procedure RegisterStatFunctions;
begin
  RegisterOFFunc('GAMMA', 1, 1, @FnGamma);
  RegisterOFFunc('GAMMALN', 1, 1, @FnGammaLn);
  RegisterOFFunc('GAMMALN.PRECISE', 1, 1, @FnGammaLn);
  RegisterOFFunc('GAMMA.DIST', 4, 4, @FnGammaDist);
  RegisterOFFunc('GAMMADIST', 4, 4, @FnGammaDist);
  RegisterOFFunc('GAMMA.INV', 3, 3, @FnGammaInv);
  RegisterOFFunc('GAMMAINV', 3, 3, @FnGammaInv);
  RegisterOFFunc('CHISQ.DIST', 3, 3, @FnChiDist);
  RegisterOFFunc('CHISQ.DIST.RT', 2, 2, @FnChiRight);
  RegisterOFFunc('CHIDIST', 2, 2, @FnChiRight);
  RegisterOFFunc('CHISQ.INV', 2, 2, @FnChiInv);
  RegisterOFFunc('CHISQ.INV.RT', 2, 2, @FnChiInvRight);
  RegisterOFFunc('CHIINV', 2, 2, @FnChiInvRight);
  RegisterOFFunc('BETA.DIST', 4, 6, @FnBetaDistNew);
  RegisterOFFunc('BETADIST', 3, 5, @FnBetaDistOld);
  RegisterOFFunc('BETA.INV', 3, 5, @FnBetaInv);
  RegisterOFFunc('BETAINV', 3, 5, @FnBetaInv);
  RegisterOFFunc('T.DIST', 3, 3, @FnTDistNew);
  RegisterOFFunc('T.DIST.RT', 2, 2, @FnTDistRight);
  RegisterOFFunc('T.DIST.2T', 2, 2, @FnTDist2);
  RegisterOFFunc('TDIST', 3, 3, @FnTDistOld);
  RegisterOFFunc('T.INV', 2, 2, @FnTInv);
  RegisterOFFunc('T.INV.2T', 2, 2, @FnTInv2);
  RegisterOFFunc('TINV', 2, 2, @FnTInv2);
  RegisterOFFunc('F.DIST', 4, 4, @FnFDistNew);
  RegisterOFFunc('F.DIST.RT', 3, 3, @FnFDistRight);
  RegisterOFFunc('FDIST', 3, 3, @FnFDistRight);
  RegisterOFFunc('F.INV', 3, 3, @FnFInv);
  RegisterOFFunc('F.INV.RT', 3, 3, @FnFInvRight);
  RegisterOFFunc('FINV', 3, 3, @FnFInvRight);
  RegisterOFFunc('BINOM.DIST', 4, 4, @FnBinomDist);
  RegisterOFFunc('BINOMDIST', 4, 4, @FnBinomDist);
  RegisterOFFunc('BINOM.DIST.RANGE', 3, 4, @FnBinomRange);
  RegisterOFFunc('BINOM.INV', 3, 3, @FnBinomInv);
  RegisterOFFunc('CRITBINOM', 3, 3, @FnBinomInv);
  RegisterOFFunc('NEGBINOM.DIST', 4, 4, @FnNegBinom);
  RegisterOFFunc('NEGBINOMDIST', 3, 3, @FnNegBinomOld);
  RegisterOFFunc('POISSON.DIST', 3, 3, @FnPoisson);
  RegisterOFFunc('POISSON', 3, 3, @FnPoisson);
  RegisterOFFunc('HYPGEOM.DIST', 5, 5, @FnHypGeom);
  RegisterOFFunc('HYPGEOMDIST', 4, 4, @FnHypGeomOld);
  RegisterOFFunc('EXPON.DIST', 3, 3, @FnExponDist);
  RegisterOFFunc('EXPONDIST', 3, 3, @FnExponDist);
  RegisterOFFunc('WEIBULL.DIST', 4, 4, @FnWeibull);
  RegisterOFFunc('WEIBULL', 4, 4, @FnWeibull);
  RegisterOFFunc('LOGNORM.DIST', 4, 4, @FnLogNormDist);
  RegisterOFFunc('LOGNORMDIST', 3, 3, @FnLogNormDist);
  RegisterOFFunc('LOGNORM.INV', 3, 3, @FnLogInv);
  RegisterOFFunc('LOGINV', 3, 3, @FnLogInv);
  RegisterOFFunc('ERF', 1, 2, @FnErf);
  RegisterOFFunc('ERF.PRECISE', 1, 1, @FnErf);
  RegisterOFFunc('ERFC', 1, 1, @FnErfc);
  RegisterOFFunc('ERFC.PRECISE', 1, 1, @FnErfc);
  RegisterOFFunc('Z.TEST', 2, 3, @FnZTest);
  RegisterOFFunc('ZTEST', 2, 3, @FnZTest);
  RegisterOFFunc('T.TEST', 4, 4, @FnTTest);
  RegisterOFFunc('TTEST', 4, 4, @FnTTest);
  RegisterOFFunc('F.TEST', 2, 2, @FnFTest);
  RegisterOFFunc('FTEST', 2, 2, @FnFTest);
  RegisterOFFunc('CHISQ.TEST', 2, 2, @FnChiTest);
  RegisterOFFunc('CHITEST', 2, 2, @FnChiTest);
  RegisterOFFunc('CONFIDENCE.T', 3, 3, @FnConfidenceT);
  RegisterOFFunc('PERCENTRANK', 2, 3, @FnPercentRank);
  RegisterOFFunc('PERCENTRANK.INC', 2, 3, @FnPercentRank);
  RegisterOFFunc('PERCENTRANK.EXC', 2, 3, @FnPercentRankExc);
  RegisterOFFunc('PROB', 3, 4, @FnProb);
  RegisterOFFunc('VARA', 1, 255, @FnVarA);
  RegisterOFFunc('VARPA', 1, 255, @FnVarPA);
  RegisterOFFunc('STDEVA', 1, 255, @FnStdevA);
  RegisterOFFunc('STDEVPA', 1, 255, @FnStdevPA);
  RegisterOFFunc('MULTINOMIAL', 1, 255, @FnMultinomial);
  RegisterOFFunc('SERIESSUM', 4, 4, @FnSeriesSum);
  RegisterOFFunc('SQRTPI', 1, 1, @FnSqrtPi);
  RegisterOFFunc('SEC', 1, 1, @FnSec);
  RegisterOFFunc('CSC', 1, 1, @FnCsc);
  RegisterOFFunc('COT', 1, 1, @FnCot);
  RegisterOFFunc('SECH', 1, 1, @FnSech);
  RegisterOFFunc('CSCH', 1, 1, @FnCsch);
  RegisterOFFunc('COTH', 1, 1, @FnCoth);
  RegisterOFFunc('ACOT', 1, 1, @FnAcot);
  RegisterOFFunc('ACOTH', 1, 1, @FnAcoth);
  RegisterOFFunc('COMBINA', 2, 2, @FnCombinA);
  RegisterOFFunc('PERMUTATIONA', 2, 2, @FnPermutationA);
  RegisterOFFunc('RRI', 3, 3, @FnRri);
  RegisterOFFunc('PDURATION', 3, 3, @FnPDuration);
  RegisterOFFunc('ISPMT', 4, 4, @FnIsPmt);
  RegisterOFFunc('FVSCHEDULE', 2, 2, @FnFvSchedule);
  RegisterOFFunc('DB', 4, 5, @FnDb);
  RegisterOFFunc('VDB', 5, 7, @FnVdb);
  RegisterOFFunc('DOLLARDE', 2, 2, @FnDollarDe);
  RegisterOFFunc('DOLLARFR', 2, 2, @FnDollarFr);
  RegisterOFFunc('FORMULATEXT', 1, 1, @FnFormulaText);
  RegisterOFFunc('ISFORMULA', 1, 1, @FnIsFormula);
  RegisterOFFunc('ISREF', 1, 1, @FnIsRef);
  RegisterOFFunc('GETPIVOTDATA', 2, 254, @FnGetPivotData);
  RegisterOFFunc('CONVERT', 3, 3, @FnConvert);
end;
