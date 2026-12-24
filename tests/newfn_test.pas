program newfn_test;
{ Excel's database functions, AGGREGATE, working days, the normal distribution, number bases, and wildcards.
  With a folder given, writes newfn.xlsx there with every formula, for a spreadsheet to work out again. }
{$mode objfpc}{$H+}
uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits, uXlsx;

var
  total, bad, at: Integer;
  b: TWorkbook;
  sh: TSheet;
  calc: TCalc;

procedure Eq(const formula, expected: string);
var
  cell: TCell;
  got: string;
begin
  Inc(at);
  sh.Put(at, 11, formula);
  calc.Recalc;
  cell := sh.Find(at, 11);
  if (cell = nil) or (cell.Formula = nil) then got := '(not a formula)'
  else
    case cell.Val.Kind of
      vkNum: got := FormatFloat('0.######', cell.Val.Num);
      vkStr: got := cell.Val.Str;
      vkNA: got := '#N/A';
      vkErr: got := '#ERR';
    else got := '';
    end;
  Inc(total);
  if got <> expected then begin Inc(bad); WriteLn('FAIL: ', formula, ' gives ', got, ', not ', expected); end;
end;

procedure Row(r: Integer; const a: array of string);
var
  i: Integer;
begin
  for i := 0 to High(a) do
    if a[i] <> '' then sh.Put(r, i + 1, a[i]);
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  sh := b.Add('S');
  calc := TCalc.CreateBook(b);
  { A1:D7 the data, F1:H3 criteria }
  Row(1, ['''Tree', '''Height', '''Age', '''Yield']);
  Row(2, ['''Apple', '18', '20', '14']);
  Row(3, ['''Pear', '12', '12', '10']);
  Row(4, ['''Cherry', '13', '14', '9']);
  Row(5, ['''Apple', '14', '15', '10']);
  Row(6, ['''Pear', '9', '8', '8']);
  Row(7, ['''Apple', '8', '9', '6']);
  sh.Put(1, 6, '''Tree'); sh.Put(1, 7, '''Height'); sh.Put(1, 8, '''Height');
  sh.Put(2, 6, '''Apple'); sh.Put(2, 7, '''>10'); sh.Put(2, 8, '''<16');
  sh.Put(3, 6, '''Pear');

  Eq('=DSUM(A1:D7;"Yield";F1:H3)', '28');
  Eq('=DSUM(A1:D7;4;F1:F2)', '30');
  Eq('=DAVERAGE(A1:D7;"yield";F1:F2)', '10');
  Eq('=DCOUNT(A1:D7;"Age";F1:H2)', '1');
  Eq('=DCOUNTA(A1:D7;"Tree";F1:F3)', '5');
  Eq('=DMAX(A1:D7;"Height";F1:F3)', '18');
  Eq('=DMIN(A1:D7;"Height";F1:F2)', '8');
  Eq('=DPRODUCT(A1:D7;"Yield";F1:H2)', '10');
  Eq('=DGET(A1:D7;"Yield";F1:H2)', '10');
  Eq('=DGET(A1:D7;"Yield";F1:F2)', '#ERR');
  Eq('=DSTDEV(A1:D7;"Yield";F1:F2)', '4');
  Eq('=DVARP(A1:D7;"Yield";F1:F2)', '10.666667');

  { wildcards }
  Eq('=COUNTIF(A2:A7;"a*")', '3');
  Eq('=COUNTIF(A2:A7;"?ear")', '2');
  Eq('=COUNTIF(A2:A7;"*rr*")', '1');
  Eq('=COUNTIF(A2:A7;"<>*a*")', '1');
  Eq('=SUMIF(A2:A7;"app*";D2:D7)', '30');
  Eq('=COUNTIFS(A2:A7;"*e";B2:B7;">10")', '2');
  Eq('=MATCH("che*";A2:A7;0)', '3');
  Eq('=VLOOKUP("p*r";A2:D7;4;FALSE())', '10');
  Eq('=XLOOKUP("che*";A2:A7;D2:D7;"none";2)', '9');
  Eq('=XLOOKUP("che*";A2:A7;D2:D7;"none")', 'none');
  Eq('=XMATCH("*ry";A2:A7;2)', '3');

  Eq('=AGGREGATE(9;6;D2:D7)', '57');
  Eq('=AGGREGATE(1;6;D2:D7)', '9.5');
  Eq('=AGGREGATE(14;6;D2:D7;2)', '10');
  Eq('=AGGREGATE(15;6;D2:D7;1)', '6');
  Eq('=AGGREGATE(12;6;D2:D7)', '9.5');
  sh.Put(8, 4, '=1/0');
  Eq('=AGGREGATE(9;6;D2:D8)', '57');
  Eq('=AGGREGATE(9;4;D2:D8)', '#ERR');
  Eq('=AGGREGATE(4;6;D2:D8)', '14');
  Eq('=PERCENTILE.EXC(D2:D7;0.25)', '7.5');
  Eq('=QUARTILE.EXC(D2:D7;2)', '9.5');
  Eq('=MODE.SNGL(D2:D7)', '10');

  Eq('=NETWORKDAYS.INTL(DATE(2026;1;1);DATE(2026;1;31))', '22');
  Eq('=NETWORKDAYS.INTL(DATE(2026;1;1);DATE(2026;1;31);11)', '27');
  Eq('=NETWORKDAYS.INTL(DATE(2026;1;1);DATE(2026;1;31);"0000111")', '17');
  Eq('=WORKDAY.INTL(DATE(2026;1;1);10;7)', '46037');
  Eq('=WORKDAY.INTL(DATE(2026;1;1);-5;2)', '46016');
  Eq('=DAYS360(DATE(2026;1;30);DATE(2026;3;31))', '60');
  Eq('=DAYS360(DATE(2026;2;28);DATE(2026;3;31);TRUE())', '32');

  Eq('=NORM.DIST(42;40;1.5;TRUE())', '0.908789');
  Eq('=NORM.DIST(42;40;1.5;FALSE())', '0.10934');
  Eq('=NORMSDIST(1.333333)', '0.908789');
  Eq('=NORM.S.DIST(-5;TRUE())*10000000', '2.866516');
  Eq('=NORM.INV(0.908789;40;1.5)', '42.000002');
  Eq('=NORMSINV(0.975)', '1.959964');
  Eq('=NORM.S.INV(0.001)', '-3.090232');
  Eq('=CONFIDENCE.NORM(0.05;2.5;50)', '0.692952');
  Eq('=STANDARDIZE(42;40;1.5)', '1.333333');
  Eq('=FISHER(0.75)', '0.972955');
  Eq('=FISHERINV(0.972955)', '0.75');
  Eq('=PHI(0.75)', '0.301137');
  Eq('=GAUSS(2)', '0.47725');
  Eq('=SKEW(D2:D7)', '0.713586');
  Eq('=SKEW.P(D2:D7)', '0.521129');
  Eq('=KURT(D2:D7)', '1.600873');

  Eq('=BASE(255;16;4)', '00FF');
  Eq('=DECIMAL("FF";16)', '255');
  Eq('=DEC2BIN(9;6)', '001001');
  Eq('=DEC2BIN(-3)', '1111111101');
  Eq('=DEC2HEX(-1)', 'FFFFFFFFFF');
  Eq('=DEC2OCT(64)', '100');
  Eq('=BIN2DEC("1111111111")', '-1');
  Eq('=HEX2DEC("A5")', '165');
  Eq('=OCT2DEC("17")', '15');
  Eq('=BITAND(13;25)', '9');
  Eq('=BITOR(13;25)', '29');
  Eq('=BITXOR(13;25)', '20');
  Eq('=BITLSHIFT(4;2)', '16');
  Eq('=BITRSHIFT(16;3)', '2');
  Eq('=ROMAN(2026)', 'MMXXVI');
  Eq('=ARABIC("MCMXCIV")', '1994');
  Eq('=FACTDOUBLE(7)', '105');
  Eq('=DELTA(5;5)+GESTEP(5;6)', '1');
  Eq('=NUMBERVALUE("2.500,27";",";".")', '2500.27');
  Eq('=NUMBERVALUE("3.5%")', '0.035');
  Eq('=ERROR.TYPE(D8)', '2');
  Eq('=ERROR.TYPE(NA())', '7');

  if ParamCount > 0 then SaveXlsx(b, IncludeTrailingPathDelimiter(ParamStr(1)) + 'newfn.xlsx');
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
