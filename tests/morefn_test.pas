program morefn_test;
{ the further Excel functions, against values Excel gives }
{$mode objfpc}{$H+}
uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib;

var
  total, bad, at: Integer;
  b: TWorkbook;
  calc: TCalc;
  sh: TSheet;

function ValueOf(const formula: string): string;
var
  cell: TCell;
begin
  Inc(at);
  sh.Put(at, 10, formula);
  calc.Recalc;
  cell := sh.Find(at, 10);
  if cell = nil then exit('(none)');
  if cell.Formula = nil then exit('(not a formula)');
  case cell.Val.Kind of
    vkNum: Result := FormatFloat('0.######', cell.Val.Num);
    vkStr: Result := cell.Val.Str;
    vkNA: Result := '#N/A';
    vkErr: Result := '#ERR';
  else Result := '';
  end;
end;

procedure Gives(const formula, expected: string);
var
  got: string;
begin
  Inc(total);
  got := ValueOf(formula);
  if got <> expected then begin Inc(bad); WriteLn('FAIL: ', formula, ' gives ', got, ', not ', expected); end;
end;

const
  Y: array[1..7] of string = ('2', '3', '9', '1', '8', '7', '5');
  X: array[1..7] of string = ('6', '5', '11', '7', '5', '4', '4');
  K: array[1..5] of string = ('apple', 'banana', 'cherry', 'date', 'elder');
var
  i: Integer;
begin
  FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  sh := b.Add('S');
  b.Activate;
  calc := TCalc.CreateBook(b);
  for i := 1 to 7 do begin sh.Put(i, 1, Y[i]); sh.Put(i, 2, X[i]); end;
  for i := 1 to 5 do begin sh.Put(i, 3, '''' + K[i]); sh.Put(i, 4, IntToStr(i * 10)); end;
  sh.Put(8, 1, '''text');

  Gives('=AVERAGEIF(B1:B7;">5";A1:A7)', '4');
  Gives('=AVERAGEIF(A1:A7;">5")', '8');
  Gives('=AVERAGEIF(A1:A7;">50")', '#ERR');
  Gives('=LOOKUP("cherry";C1:C5;D1:D5)', '30');
  Gives('=LOOKUP("coconut";C1:D5)', '30');
  Gives('=LOOKUP(1;D1:D5)', '#N/A');
  Gives('=XMATCH("date";C1:C5)', '4');
  Gives('=XMATCH(25;D1:D5;-1)', '2');
  Gives('=XMATCH(25;D1:D5;1)', '3');
  Gives('=XMATCH(25;D1:D5)', '#N/A');
  Gives('=N(A8)+N(5)', '5');
  Gives('=NA()', '#N/A');
  Gives('=TYPE(A8)', '2');
  Gives('=TYPE(1)', '1');
  Gives('=ISEVEN(4)', '1');
  Gives('=ISODD(4)', '0');
  Gives('=ISNONTEXT(A8)', '0');
  Gives('=FIXED(1234.567;1)', '1,234.6');
  Gives('=FIXED(1234.567;-2;1)', '1200');
  Gives('=DOLLAR(-1234.5)', '($1,234.50)');
  Gives('=HYPERLINK("http://x";"go")', 'go');
  Gives('=SLOPE(A1:A7;B1:B7)', '0.305556');
  Gives('=INTERCEPT(A1:A7;B1:B7)', '3.166667');
  sh.Put(10, 1, '3'); sh.Put(10, 2, '2'); sh.Put(10, 3, '4'); sh.Put(10, 4, '5'); sh.Put(10, 5, '6');
  sh.Put(11, 1, '9'); sh.Put(11, 2, '7'); sh.Put(11, 3, '12'); sh.Put(11, 4, '15'); sh.Put(11, 5, '17');
  Gives('=CORREL(A10:E10;A11:E11)', '0.997054');
  Gives('=COVARIANCE.P(A10:E10;A11:E11)', '5.2');
  Gives('=COVARIANCE.S(A10:E10;A11:E11)', '6.5');
  Gives('=FORECAST(30;A10:E10;A11:E11)', '10.882353');
  Gives('=COMBIN(8;2)', '28');
  Gives('=PERMUT(100;3)', '970200');
  Gives('=TEXTBEFORE("a-b-c";"-")', 'a');
  Gives('=TEXTBEFORE("a-b-c";"-";2)', 'a-b');
  Gives('=TEXTAFTER("a-b-c";"-";-1)', 'c');
  Gives('=TEXTAFTER("a-b-c";"/")', '#N/A');
  Gives('=UNICODE(UNICHAR(128512))', '128512');
  Gives('=COSH(0)+TANH(0)+ASINH(0)', '1');
  Gives('=SUMXMY2(A10:E10;A11:E11)', '346');
  Gives('=GEOMEAN(4;5;8;7;11;4;3)', '5.476987');
  Gives('=HARMEAN(4;5;8;7;11;4;3)', '5.028376');
  Gives('=AVEDEV(4;5;6;7;5;4;3)', '1.020408');
  Gives('=DEVSQ(4;5;8;7;11;4;3)', '48');
  Gives('=TRIMMEAN(A1:A7;0.4)', '5');
  Gives('=AVERAGEA(A7:A8)', '2.5');
  Gives('=MAXA(A7:A8)', '5');
  Gives('=MINA(A7:A8)', '0');
  Gives('=EFFECT(0.0525;4)', '0.053543');
  Gives('=NOMINAL(0.053543;4)', '0.0525');
  Gives('=CUMIPMT(0.09/12;360;125000;13;24;0)', '-11135.232131');
  Gives('=CUMPRINC(0.09/12;360;125000;13;24;0)', '-934.107123');
  Gives('=SYD(30000;7500;10;1)', '4090.909091');
  Gives('=DDB(2400;300;10;1)', '480');
  sh.Put(12, 1, '-120000'); sh.Put(13, 1, '39000'); sh.Put(14, 1, '30000'); sh.Put(15, 1, '21000'); sh.Put(16, 1, '37000'); sh.Put(17, 1, '46000');
  Gives('=MIRR(A12:A17;0.1;0.12)', '0.126094');
  Gives('=DATEVALUE("2026-03-01")-DATEVALUE("2026-02-28")', '1');

  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
