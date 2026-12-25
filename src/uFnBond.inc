{ included by uFnOpen: coupon dates, bonds and bills, as Excel reckons them }

{ days from a to b by a day-count basis: 0 US 30/360, 4 European 30/360, else as the calendar has them }
function BasisDays(a, b, basis: Integer): Integer;
var
  y1, m1, d1, y2, m2, d2: Integer;
begin
  if not (basis in [0, 4]) then exit(b - a);
  if not SerialToDate(a, y1, m1, d1) or not SerialToDate(b, y2, m2, d2) then exit(0);
  if basis = 4 then
  begin
    d1 := Min(d1, 30);
    d2 := Min(d2, 30);
  end
  else
  begin
    if (m1 = 2) and (d1 = LastDay(y1, 2)) then
    begin
      if (m2 = 2) and (d2 = LastDay(y2, 2)) then d2 := 30;
      d1 := 30;
    end;
    if (d2 = 31) and (d1 >= 30) then d2 := 30;
    if d1 = 31 then d1 := 30;
  end;
  Result := (y2 - y1) * 360 + (m2 - m1) * 30 + d2 - d1;
end;

{ a date so many months from anchor, keeping to the month's end when the anchor is one }
function CouponStep(anchor, months: Integer): Integer;
var
  y, m, d, n, last: Integer;
  atEnd: Boolean;
begin
  SerialToDate(anchor, y, m, d);
  atEnd := d = LastDay(y, m);
  n := y * 12 + m - 1 + months;
  y := n div 12;
  m := n mod 12 + 1;
  if (y < 1900) or (y > LastYear) then exit(0);
  last := LastDay(y, m);
  if atEnd or (d > last) then d := last;
  Result := DateToSerial(y, m, d);
end;

{ the coupon dates on either side of settlement, and the coupons still to come }
function Coupons(settle, maturity, freq: Integer; out before, after, count: Integer): Boolean;
var
  step, k: Integer;
begin
  Result := False;
  if (settle >= maturity) or not ((freq = 1) or (freq = 2) or (freq = 4)) then exit;
  step := 12 div freq;
  k := 1;
  repeat
    before := CouponStep(maturity, -k * step);
    if before = 0 then exit;
    if before <= settle then break;
    Inc(k);
  until False;
  after := CouponStep(maturity, -(k - 1) * step);
  count := k;
  Result := True;
end;

{ the days in the coupon period, and from its start to settlement and on to its end }
procedure PeriodDays(settle, before, after, freq, basis: Integer; out whole, gone, left: Double);
begin
  case basis of
    1: whole := after - before;
    3: whole := 365 / freq;
  else
    whole := 360 / freq;
  end;
  gone := BasisDays(before, settle, basis);
  if basis = 0 then left := whole - gone
  else left := BasisDays(settle, after, basis);
end;

{ settlement, maturity, then the rest as numbers; dates as whole days }
function BondArgs(const a: TNodeArray; s: TCellSource; dates: Integer; var d: array of Integer; var x: array of Double;
  out bad: TValue): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to dates - 1 do
    if not ArgDate(a[i], s, d[i], bad) then exit;
  for i := dates to Min(High(a), dates + High(x)) do
    if not IsOmitted(a[i]) then
      if not ArgNumber(a[i], s, x[i - dates], bad) then exit;
  Result := True;
end;

{ what: 0 COUPDAYBS, 1 COUPDAYS, 2 COUPDAYSNC, 3 COUPNCD, 4 COUPNUM, 5 COUPPCD }
function Coupon(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  d: array[0..1] of Integer;
  x: array[0..1] of Double;
  bad: TValue;
  freq, basis, before, after, count: Integer;
  whole, gone, left: Double;
begin
  x[0] := 0; x[1] := 0;
  if not BondArgs(a, s, 2, d, x, bad) then exit(bad);
  freq := Trunc(x[0]); basis := Trunc(x[1]);
  if (basis < 0) or (basis > 4) or not Coupons(d[0], d[1], freq, before, after, count) then exit(NumErr);
  PeriodDays(d[0], before, after, freq, basis, whole, gone, left);
  case what of
    0: Result := NumValue(gone);
    1: Result := NumValue(whole);
    2: Result := NumValue(left);
    3: Result := NumValue(after);
    4: Result := NumValue(count);
  else
    Result := NumValue(before);
  end;
end;

function FnCoupDayBs(const a: TNodeArray; s: TCellSource): TValue; begin Result := Coupon(a, s, 0); end;
function FnCoupDays(const a: TNodeArray; s: TCellSource): TValue; begin Result := Coupon(a, s, 1); end;
function FnCoupDaysNc(const a: TNodeArray; s: TCellSource): TValue; begin Result := Coupon(a, s, 2); end;
function FnCoupNcd(const a: TNodeArray; s: TCellSource): TValue; begin Result := Coupon(a, s, 3); end;
function FnCoupNum(const a: TNodeArray; s: TCellSource): TValue; begin Result := Coupon(a, s, 4); end;
function FnCoupPcd(const a: TNodeArray; s: TCellSource): TValue; begin Result := Coupon(a, s, 5); end;

function PriceAt(rate, yld, redemption, whole, gone: Double; freq, count: Integer): Double;
var
  k: Integer;
  coupon, base, t: Double;
begin
  coupon := 100 * rate / freq;
  if count = 1 then
    exit((redemption + coupon) / (1 + (whole - gone) / whole * yld / freq) - gone / whole * coupon);
  base := 1 + yld / freq;
  t := (whole - gone) / whole;
  Result := redemption / Power(base, count - 1 + t);
  for k := 1 to count do Result := Result + coupon / Power(base, k - 1 + t);
  Result := Result - coupon * gone / whole;
end;

{ PRICE and YIELD: settlement, maturity, rate, yield or price, redemption, frequency, basis }
function PriceOrYield(const a: TNodeArray; s: TCellSource; yields: Boolean): TValue;
var
  d: array[0..1] of Integer;
  x: array[0..4] of Double;
  bad: TValue;
  freq, basis, before, after, count, i: Integer;
  whole, gone, left, pr, paid, lo, hi, mid: Double;
begin
  x[3] := 0; x[4] := 0;
  if not BondArgs(a, s, 2, d, x, bad) then exit(bad);
  freq := Trunc(x[3]); basis := Trunc(x[4]);
  if (x[0] < 0) or (x[1] < 0) or (x[2] <= 0) or (yields and (x[1] = 0)) or (basis < 0) or (basis > 4) or
    not Coupons(d[0], d[1], freq, before, after, count) then exit(NumErr);
  PeriodDays(d[0], before, after, freq, basis, whole, gone, left);
  if not yields then exit(NumValue(PriceAt(x[0], x[1], x[2], whole, gone, freq, count)));
  pr := x[1];
  if count = 1 then
  begin
    { in the last period Excel counts the days left as they are: by the calendar for bases 1 to 3 }
    if basis in [1, 2, 3] then whole := after - before;
    left := BasisDays(d[0], after, basis);
    paid := pr / 100 + gone / whole * x[0] / freq;
    exit(NumValue((x[2] / 100 + x[0] / freq - paid) / paid * freq * whole / left));
  end;
  { the price falls as the yield rises }
  lo := -0.99 * freq; hi := 1;
  for i := 1 to 60 do
    if PriceAt(x[0], hi, x[2], whole, gone, freq, count) > pr then hi := hi * 2 else break;
  for i := 1 to 200 do
  begin
    mid := (lo + hi) / 2;
    if PriceAt(x[0], mid, x[2], whole, gone, freq, count) > pr then lo := mid else hi := mid;
  end;
  Result := NumValue((lo + hi) / 2);
end;

function FnPrice(const a: TNodeArray; s: TCellSource): TValue; begin Result := PriceOrYield(a, s, False); end;
function FnYield(const a: TNodeArray; s: TCellSource): TValue; begin Result := PriceOrYield(a, s, True); end;

{ DURATION and MDURATION: settlement, maturity, coupon, yield, frequency, basis }
function Duration_(const a: TNodeArray; s: TCellSource; modified: Boolean): TValue;
var
  d: array[0..1] of Integer;
  x: array[0..3] of Double;
  bad: TValue;
  freq, basis, before, after, count, k: Integer;
  whole, gone, left, t, flow, worth, total, weighted: Double;
begin
  x[3] := 0;
  if not BondArgs(a, s, 2, d, x, bad) then exit(bad);
  freq := Trunc(x[2]); basis := Trunc(x[3]);
  if (x[0] < 0) or (x[1] < 0) or (basis < 0) or (basis > 4) or not Coupons(d[0], d[1], freq, before, after, count) then exit(NumErr);
  PeriodDays(d[0], before, after, freq, basis, whole, gone, left);
  total := 0;
  weighted := 0;
  for k := 1 to count do
  begin
    t := k - 1 + (whole - gone) / whole;
    flow := 100 * x[0] / freq;
    if k = count then flow := flow + 100;
    worth := flow / Power(1 + x[1] / freq, t);
    total := total + worth;
    weighted := weighted + t * worth;
  end;
  t := weighted / total / freq;
  if modified then t := t / (1 + x[1] / freq);
  Result := NumValue(t);
end;

function FnDuration(const a: TNodeArray; s: TCellSource): TValue; begin Result := Duration_(a, s, False); end;
function FnMDuration(const a: TNodeArray; s: TCellSource): TValue; begin Result := Duration_(a, s, True); end;

{ the share of a year from a to b }
function YearShare(a, b, basis: Integer): Double;
var
  y1, m1, d1, y2, m2, d2, days: Integer;
begin
  case basis of
    0, 4: Result := BasisDays(a, b, basis) / 360;
    2: Result := (b - a) / 360;
    3: Result := (b - a) / 365;
  else
    SerialToDate(a, y1, m1, d1);
    SerialToDate(b, y2, m2, d2);
    if (y1 = y2) or ((y2 = y1 + 1) and ((m2 < m1) or ((m2 = m1) and (d2 <= d1)))) then
    begin
      if (IsLeapYear(y1) and (y1 = y2)) or (IsLeapYear(y1) and (m1 <= 2)) or
        (IsLeapYear(y2) and ((m2 > 2) or ((m2 = 2) and (d2 = 29)))) then days := 366 else days := 365;
      Result := (b - a) / days;
    end
    else Result := (b - a) / ((DateToSerial(y2 + 1, 1, 1) - DateToSerial(y1, 1, 1)) / (y2 - y1 + 1));
  end;
end;

{ what: 0 DISC, 1 INTRATE, 2 RECEIVED, 3 PRICEDISC, 4 YIELDDISC: settlement, maturity, two figures, basis }
function Discounted(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  d: array[0..1] of Integer;
  x: array[0..2] of Double;
  bad: TValue;
  basis: Integer;
  share, r: Double;
begin
  x[2] := 0;
  if not BondArgs(a, s, 2, d, x, bad) then exit(bad);
  basis := Trunc(x[2]);
  if (basis < 0) or (basis > 4) or (d[0] >= d[1]) or (x[0] <= 0) or (x[1] <= 0) then exit(NumErr);
  share := YearShare(d[0], d[1], basis);
  case what of
    0: r := (x[1] - x[0]) / x[1] / share;
    1: r := (x[1] - x[0]) / x[0] / share;
    2: if x[1] * share >= 1 then exit(NumErr) else r := x[0] / (1 - x[1] * share);
    3: r := x[1] - x[0] * x[1] * share;
  else
    r := (x[1] - x[0]) / x[0] / share;
  end;
  Result := NumValue(r);
end;

function FnDisc(const a: TNodeArray; s: TCellSource): TValue; begin Result := Discounted(a, s, 0); end;
function FnIntRate(const a: TNodeArray; s: TCellSource): TValue; begin Result := Discounted(a, s, 1); end;
function FnReceived(const a: TNodeArray; s: TCellSource): TValue; begin Result := Discounted(a, s, 2); end;
function FnPriceDisc(const a: TNodeArray; s: TCellSource): TValue; begin Result := Discounted(a, s, 3); end;
function FnYieldDisc(const a: TNodeArray; s: TCellSource): TValue; begin Result := Discounted(a, s, 4); end;

{ PRICEMAT and YIELDMAT: settlement, maturity, issue, rate, yield or price, basis }
function AtMaturity(const a: TNodeArray; s: TCellSource; yields: Boolean): TValue;
var
  d: array[0..2] of Integer;
  x: array[0..2] of Double;
  bad: TValue;
  basis: Integer;
  life, togo, run, paid: Double;
begin
  x[2] := 0;
  if not BondArgs(a, s, 3, d, x, bad) then exit(bad);
  basis := Trunc(x[2]);
  if (basis < 0) or (basis > 4) or (d[0] >= d[1]) or (d[2] > d[0]) or (x[0] < 0) or (x[1] < 0) or (yields and (x[1] = 0)) then exit(NumErr);
  life := YearShare(d[2], d[1], basis);
  togo := YearShare(d[0], d[1], basis);
  run := YearShare(d[2], d[0], basis);
  if not yields then
    Result := NumValue((100 + life * x[0] * 100) / (1 + togo * x[1]) - run * x[0] * 100)
  else
  begin
    paid := x[1] / 100 + run * x[0];
    Result := NumValue((1 + life * x[0] - paid) / paid / togo);
  end;
end;

function FnPriceMat(const a: TNodeArray; s: TCellSource): TValue; begin Result := AtMaturity(a, s, False); end;
function FnYieldMat(const a: TNodeArray; s: TCellSource): TValue; begin Result := AtMaturity(a, s, True); end;

{ ACCRINTM(issue; settlement; rate; par; basis) }
function FnAccrIntM(const a: TNodeArray; s: TCellSource): TValue;
var
  d: array[0..1] of Integer;
  x: array[0..2] of Double;
  bad: TValue;
begin
  x[1] := 1000; x[2] := 0;
  if not BondArgs(a, s, 2, d, x, bad) then exit(bad);
  if (x[0] <= 0) or (x[1] <= 0) or (x[2] < 0) or (x[2] >= 5) or (d[0] >= d[1]) then exit(NumErr);
  Result := NumValue(x[1] * x[0] * YearShare(d[0], d[1], Trunc(x[2])));
end;

{ ACCRINT(issue; first interest; settlement; rate; par; frequency; basis; from issue) }
function FnAccrInt(const a: TNodeArray; s: TCellSource): TValue;
var
  d: array[0..2] of Integer;
  x: array[0..4] of Double;
  bad: TValue;
  freq, basis, step, k, from, lo, hi: Integer;
  whole, sum, gone: Double;
begin
  x[1] := 1000; x[2] := 0; x[3] := 0; x[4] := 1;
  if not BondArgs(a, s, 3, d, x, bad) then exit(bad);
  freq := Trunc(x[2]); basis := Trunc(x[3]);
  if (x[0] <= 0) or (x[1] <= 0) or not ((freq = 1) or (freq = 2) or (freq = 4)) or (basis < 0) or (basis > 4) or (d[0] >= d[2]) then exit(NumErr);
  from := d[0];
  if (x[4] = 0) and (d[2] > d[1]) then from := d[1];
  step := 12 div freq;
  { the last coupon date, counted from the first interest, at or before the start }
  k := 0;
  while CouponStep(d[1], k * step) > from do Dec(k);
  while CouponStep(d[1], (k + 1) * step) <= from do Inc(k);
  sum := 0;
  repeat
    lo := CouponStep(d[1], k * step);
    hi := CouponStep(d[1], (k + 1) * step);
    if (lo = 0) or (hi = 0) then exit(NumErr);
    case basis of
      1: whole := hi - lo;
      3: whole := 365 / freq;
    else
      whole := 360 / freq;
    end;
    gone := BasisDays(Max(from, lo), Min(d[2], hi), basis);
    { by the calendar, the periods after the first interest are measured by the one that ends there }
    if (basis = 1) and (lo >= d[1]) then whole := d[1] - CouponStep(d[1], -step);
    { a whole period counts as one }
    if (Max(from, lo) = lo) and (Min(d[2], hi) = hi) then sum := sum + 1
    else sum := sum + gone / whole;
    Inc(k);
  until hi >= d[2];
  Result := NumValue(x[1] * x[0] / freq * sum);
end;

{ what: 0 TBILLEQ, 1 TBILLPRICE, 2 TBILLYIELD }
function Bill(const a: TNodeArray; s: TCellSource; what: Integer): TValue;
var
  d: array[0..1] of Integer;
  x: array[0..0] of Double;
  bad: TValue;
  days: Integer;
  price, t, r: Double;
begin
  x[0] := 0;
  if not BondArgs(a, s, 2, d, x, bad) then exit(bad);
  days := d[1] - d[0];
  if (days <= 0) or (days > 366) or (x[0] <= 0) then exit(NumErr);
  case what of
    0:
      if days <= 182 then r := 365 * x[0] / (360 - x[0] * days)
      else
      begin
        { more than half a year: the bond equivalent with its one interim interest }
        price := (100 - x[0] * 100 * days / 360) / 100;
        if days = 366 then t := days / 366 else t := days / 365;
        r := (-2 * t + 2 * Sqrt(t * t - (2 * t - 1) * (1 - 1 / price))) / (2 * t - 1);
      end;
    1: r := 100 * (1 - x[0] * days / 360);
  else
    r := (100 - x[0]) / x[0] * 360 / days;
  end;
  if (what = 1) and (r <= 0) then exit(NumErr);
  Result := NumValue(r);
end;

function FnTBillEq(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bill(a, s, 0); end;
function FnTBillPrice(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bill(a, s, 1); end;
function FnTBillYield(const a: TNodeArray; s: TCellSource): TValue; begin Result := Bill(a, s, 2); end;

procedure RegisterBondFunctions;
begin
  RegisterOFFunc('COUPDAYBS', 3, 4, @FnCoupDayBs);
  RegisterOFFunc('COUPDAYS', 3, 4, @FnCoupDays);
  RegisterOFFunc('COUPDAYSNC', 3, 4, @FnCoupDaysNc);
  RegisterOFFunc('COUPNCD', 3, 4, @FnCoupNcd);
  RegisterOFFunc('COUPNUM', 3, 4, @FnCoupNum);
  RegisterOFFunc('COUPPCD', 3, 4, @FnCoupPcd);
  RegisterOFFunc('PRICE', 6, 7, @FnPrice);
  RegisterOFFunc('YIELD', 6, 7, @FnYield);
  RegisterOFFunc('DURATION', 5, 6, @FnDuration);
  RegisterOFFunc('MDURATION', 5, 6, @FnMDuration);
  RegisterOFFunc('DISC', 4, 5, @FnDisc);
  RegisterOFFunc('INTRATE', 4, 5, @FnIntRate);
  RegisterOFFunc('RECEIVED', 4, 5, @FnReceived);
  RegisterOFFunc('PRICEDISC', 4, 5, @FnPriceDisc);
  RegisterOFFunc('YIELDDISC', 4, 5, @FnYieldDisc);
  RegisterOFFunc('PRICEMAT', 5, 6, @FnPriceMat);
  RegisterOFFunc('YIELDMAT', 5, 6, @FnYieldMat);
  RegisterOFFunc('ACCRINTM', 3, 5, @FnAccrIntM);
  RegisterOFFunc('ACCRINT', 6, 8, @FnAccrInt);
  RegisterOFFunc('TBILLEQ', 3, 3, @FnTBillEq);
  RegisterOFFunc('TBILLPRICE', 3, 3, @FnTBillPrice);
  RegisterOFFunc('TBILLYIELD', 3, 3, @FnTBillYield);
end;
