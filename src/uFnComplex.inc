{ included by uFnOpen: the complex numbers of Excel's IM functions.  A complex number is the text
  "3+4i" (or with j), or a plain number }

type
  TComplex = record
    Re, Im: Double;
  end;

  TValueList = class(TAccumulator)
  public
    Items: array of TValue;
    procedure Add(const v: TValue); override;
  end;

procedure TValueList.Add(const v: TValue);
begin
  SetLength(Items, Length(Items) + 1);
  Items[High(Items)] := v;
end;

function Cx(re, im: Double): TComplex;
begin
  Result.Re := re;
  Result.Im := im;
end;

{ suffix: '' until one is met; two different ones do not go together }
function ParseComplex(const v: TValue; out z: TComplex; var suffix: string; out bad: TValue): Boolean;
var
  t, left, right: string;
  i, split: Integer;
begin
  Result := False;
  z := Cx(0, 0);
  if v.Kind in [vkErr, vkNA] then begin bad := v; exit; end;
  bad := ErrValueOf(ecNum);
  if v.Kind = vkNum then
  begin
    if v.IsBool then begin bad := ErrValue; exit; end;
    z.Re := v.Num;
    exit(True);
  end;
  t := v.Str;
  if t = '' then begin exit(v.IsEmpty); end;
  if not (t[Length(t)] in ['i', 'j']) then exit(IsNumberLiteral(t, z.Re));
  if (suffix <> '') and (suffix <> t[Length(t)]) then begin bad := ErrValue; exit; end;
  suffix := t[Length(t)];
  SetLength(t, Length(t) - 1);
  { where the imaginary part starts: the last sign that does not belong to an exponent }
  split := 0;
  for i := Length(t) downto 2 do
    if (t[i] in ['+', '-']) and not (t[i - 1] in ['e', 'E']) then begin split := i; break; end;
  if split > 0 then begin left := Copy(t, 1, split - 1); right := Copy(t, split, MaxInt); end
  else begin left := ''; right := t; end;
  if (left <> '') and not IsNumberLiteral(left, z.Re) then exit;
  if (right = '') or (right = '+') then z.Im := 1
  else if right = '-' then z.Im := -1
  else
  begin
    if right[1] = '+' then Delete(right, 1, 1);
    if not IsNumberLiteral(right, z.Im) then exit;
  end;
  Result := True;
end;

function ComplexText(const z: TComplex; const suffix: string): TValue;
var
  t, s: string;
begin
  if IsNan(z.Re) or IsNan(z.Im) or IsInfinite(z.Re) or IsInfinite(z.Im) then exit(ErrValueOf(ecNum));
  s := suffix;
  if s = '' then s := 'i';
  if z.Im = 0 then exit(StrValue(NumToText(z.Re)));
  t := '';
  if z.Re <> 0 then t := NumToText(z.Re);
  if z.Im = 1 then begin if t <> '' then t := t + '+'; end
  else if z.Im = -1 then t := t + '-'
  else
  begin
    if (t <> '') and (z.Im > 0) then t := t + '+';
    t := t + NumToText(z.Im);
  end;
  Result := StrValue(t + s);
end;

function CxArg(node: TNode; s: TCellSource; out z: TComplex; var suffix: string; out bad: TValue): Boolean;
begin
  Result := ParseComplex(node.Eval(s), z, suffix, bad);
end;

function CxMul(const a, b: TComplex): TComplex;
begin
  Result := Cx(a.Re * b.Re - a.Im * b.Im, a.Re * b.Im + a.Im * b.Re);
end;

function CxDiv(const a, b: TComplex; out r: TComplex): Boolean;
var
  d: Double;
begin
  d := Sqr(b.Re) + Sqr(b.Im);
  Result := d <> 0;
  if Result then r := Cx((a.Re * b.Re + a.Im * b.Im) / d, (a.Im * b.Re - a.Re * b.Im) / d);
end;

function CxExp(const z: TComplex): TComplex;
begin
  Result := Cx(Exp(z.Re) * Cos(z.Im), Exp(z.Re) * Sin(z.Im));
end;

function CxSin(const z: TComplex): TComplex;
begin
  Result := Cx(Sin(z.Re) * Cosh(z.Im), Cos(z.Re) * Sinh(z.Im));
end;

function CxCos(const z: TComplex): TComplex;
begin
  Result := Cx(Cos(z.Re) * Cosh(z.Im), -Sin(z.Re) * Sinh(z.Im));
end;

function CxSinh(const z: TComplex): TComplex;
begin
  Result := Cx(Sinh(z.Re) * Cos(z.Im), Cosh(z.Re) * Sin(z.Im));
end;

function CxCosh(const z: TComplex): TComplex;
begin
  Result := Cx(Cosh(z.Re) * Cos(z.Im), Sinh(z.Re) * Sin(z.Im));
end;

type
  TCxOne = (cxReal, cxImag, cxAbs, cxArgument, cxConjugate, cxSqrt, cxExpo, cxLn, cxLog10, cxLog2, cxSine, cxCosine,
    cxTangent, cxSec, cxCsc, cxCot, cxSineH, cxCosineH, cxSecH, cxCscH);

{ the functions of one complex number }
function ComplexOne(const a: TNodeArray; s: TCellSource; which: TCxOne): TValue;
var
  z, r, one: TComplex;
  suffix: string;
  bad: TValue;
  m: Double;

  function Over(const num, den: TComplex): TValue;
  var
    q: TComplex;
  begin
    if not CxDiv(num, den, q) then exit(ErrValueOf(ecNum));
    Result := ComplexText(q, suffix);
  end;

begin
  suffix := '';
  if not CxArg(a[0], s, z, suffix, bad) then exit(bad);
  one := Cx(1, 0);
  m := Sqrt(Sqr(z.Re) + Sqr(z.Im));
  case which of
    cxReal: exit(NumValue(z.Re));
    cxImag: exit(NumValue(z.Im));
    cxAbs: exit(NumValue(m));
    cxArgument:
      begin
        if m = 0 then exit(ErrValueOf(ecDiv0));
        exit(NumValue(ArcTan2(z.Im, z.Re)));
      end;
    cxConjugate: r := Cx(z.Re, -z.Im);
    cxSqrt: r := Cx(Sqrt(m) * Cos(ArcTan2(z.Im, z.Re) / 2), Sqrt(m) * Sin(ArcTan2(z.Im, z.Re) / 2));
    cxExpo: r := CxExp(z);
    cxLn, cxLog10, cxLog2:
      begin
        if m = 0 then exit(ErrValueOf(ecNum));
        r := Cx(Ln(m), ArcTan2(z.Im, z.Re));
        if which = cxLog10 then r := Cx(r.Re / Ln(10), r.Im / Ln(10));
        if which = cxLog2 then r := Cx(r.Re / Ln(2), r.Im / Ln(2));
      end;
    cxSine: r := CxSin(z);
    cxCosine: r := CxCos(z);
    cxTangent: exit(Over(CxSin(z), CxCos(z)));
    cxSec: exit(Over(one, CxCos(z)));
    cxCsc: exit(Over(one, CxSin(z)));
    cxCot: exit(Over(CxCos(z), CxSin(z)));
    cxSineH: r := CxSinh(z);
    cxCosineH: r := CxCosh(z);
    cxSecH: exit(Over(one, CxCosh(z)));
    cxCscH: exit(Over(one, CxSinh(z)));
  end;
  Result := ComplexText(r, suffix);
end;

function FnImReal(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxReal); end;
function FnImaginary(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxImag); end;
function FnImAbs(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxAbs); end;
function FnImArgument(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxArgument); end;
function FnImConjugate(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxConjugate); end;
function FnImSqrt(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxSqrt); end;
function FnImExp(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxExpo); end;
function FnImLn(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxLn); end;
function FnImLog10(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxLog10); end;
function FnImLog2(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxLog2); end;
function FnImSin(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxSine); end;
function FnImCos(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxCosine); end;
function FnImTan(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxTangent); end;
function FnImSec(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxSec); end;
function FnImCsc(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxCsc); end;
function FnImCot(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxCot); end;
function FnImSinh(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxSineH); end;
function FnImCosh(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxCosineH); end;
function FnImSech(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxSecH); end;
function FnImCsch(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexOne(a, s, cxCscH); end;

{ COMPLEX(real; imaginary; "i" or "j") }
function FnComplex(const a: TNodeArray; s: TCellSource): TValue;
var
  re, im: Double;
  suffix: string;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, re, bad) or not ArgNumber(a[1], s, im, bad) then exit(bad);
  suffix := 'i';
  if Length(a) > 2 then
  begin
    if not ArgString(a[2], s, suffix, bad) then exit(bad);
    if suffix = '' then suffix := 'i';
    if (suffix <> 'i') and (suffix <> 'j') then exit(ErrValue);
  end;
  Result := ComplexText(Cx(re, im), suffix);
end;

{ IMSUB, IMDIV, IMPOWER }
function ComplexTwo(const a: TNodeArray; s: TCellSource; which: Integer): TValue;
var
  x, y, r: TComplex;
  suffix: string;
  bad: TValue;
  n, m, angle: Double;
begin
  suffix := '';
  if not CxArg(a[0], s, x, suffix, bad) then exit(bad);
  if which = 2 then
  begin
    if not ArgNumber(a[1], s, n, bad) then exit(bad);
    m := Sqrt(Sqr(x.Re) + Sqr(x.Im));
    if m = 0 then
    begin
      if n <= 0 then exit(ErrValueOf(ecNum));
      exit(StrValue('0'));
    end;
    angle := ArcTan2(x.Im, x.Re) * n;
    m := Power(m, n);
    exit(ComplexText(Cx(m * Cos(angle), m * Sin(angle)), suffix));
  end;
  if not CxArg(a[1], s, y, suffix, bad) then exit(bad);
  if which = 0 then r := Cx(x.Re - y.Re, x.Im - y.Im)
  else if not CxDiv(x, y, r) then exit(ErrValueOf(ecNum));
  Result := ComplexText(r, suffix);
end;

function FnImSub(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexTwo(a, s, 0); end;
function FnImDiv(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexTwo(a, s, 1); end;
function FnImPower(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexTwo(a, s, 2); end;

{ IMSUM and IMPRODUCT of values and ranges }
function ComplexAll(const a: TNodeArray; s: TCellSource; times: Boolean): TValue;
var
  list: TValueList;
  i, r1, c1, r2, c2: Integer;
  z, r: TComplex;
  suffix: string;
  bad: TValue;
begin
  list := TValueList.Create;
  try
    for i := 0 to High(a) do
      if RectOf(a[i], s, r1, c1, r2, c2) then s.Accumulate(r1, c1, r2, c2, list)
      else list.Add(a[i].Eval(s));
    suffix := '';
    r := Cx(Ord(times), 0);
    for i := 0 to High(list.Items) do
    begin
      if not ParseComplex(list.Items[i], z, suffix, bad) then exit(bad);
      if times then r := CxMul(r, z) else r := Cx(r.Re + z.Re, r.Im + z.Im);
    end;
    Result := ComplexText(r, suffix);
  finally
    list.Free;
  end;
end;

function FnImSum(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexAll(a, s, False); end;
function FnImProduct(const a: TNodeArray; s: TCellSource): TValue; begin Result := ComplexAll(a, s, True); end;

procedure RegisterComplexFunctions;
begin
  RegisterOFFunc('COMPLEX', 2, 3, @FnComplex);
  RegisterOFFunc('IMREAL', 1, 1, @FnImReal);
  RegisterOFFunc('IMAGINARY', 1, 1, @FnImaginary);
  RegisterOFFunc('IMABS', 1, 1, @FnImAbs);
  RegisterOFFunc('IMARGUMENT', 1, 1, @FnImArgument);
  RegisterOFFunc('IMCONJUGATE', 1, 1, @FnImConjugate);
  RegisterOFFunc('IMSQRT', 1, 1, @FnImSqrt);
  RegisterOFFunc('IMEXP', 1, 1, @FnImExp);
  RegisterOFFunc('IMLN', 1, 1, @FnImLn);
  RegisterOFFunc('IMLOG10', 1, 1, @FnImLog10);
  RegisterOFFunc('IMLOG2', 1, 1, @FnImLog2);
  RegisterOFFunc('IMSIN', 1, 1, @FnImSin);
  RegisterOFFunc('IMCOS', 1, 1, @FnImCos);
  RegisterOFFunc('IMTAN', 1, 1, @FnImTan);
  RegisterOFFunc('IMSEC', 1, 1, @FnImSec);
  RegisterOFFunc('IMCSC', 1, 1, @FnImCsc);
  RegisterOFFunc('IMCOT', 1, 1, @FnImCot);
  RegisterOFFunc('IMSINH', 1, 1, @FnImSinh);
  RegisterOFFunc('IMCOSH', 1, 1, @FnImCosh);
  RegisterOFFunc('IMSECH', 1, 1, @FnImSech);
  RegisterOFFunc('IMCSCH', 1, 1, @FnImCsch);
  RegisterOFFunc('IMSUB', 2, 2, @FnImSub);
  RegisterOFFunc('IMDIV', 2, 2, @FnImDiv);
  RegisterOFFunc('IMPOWER', 2, 2, @FnImPower);
  RegisterOFFunc('IMSUM', 1, 255, @FnImSum);
  RegisterOFFunc('IMPRODUCT', 1, 255, @FnImProduct);
end;
