{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Answers that were not Excel's: letters beyond A to Z, rounding and 15 digits, lookups, dates, units. }
program excelmore_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits, uDates, uXlsx;

var
  r: Integer;
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  calc: TCalc;
  row, y, m, d: Integer;

{ what a formula shows: a number to 15 digits, a text in quotes, #N/A or #ERR }
function Answer(const f: string): string;
var
  cell: TCell;
begin
  Inc(row);
  s.Put(row, 8, f);
  calc.Recalc;
  cell := s.Find(row, 8);
  if cell.Formula = nil then exit('not read');
  case cell.Val.Kind of
    vkNum: Result := FloatToStrF(cell.Val.Num, ffGeneral, 12, 0);
    vkStr: Result := '"' + cell.Val.Str + '"';
    vkNA: Result := '#N/A';
  else
    Result := '#ERR';
  end;
end;

procedure Gives(const f, want: string);
var
  got: string;
begin
  Inc(Total);
  got := Answer(f);
  if got <> want then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', f, ' gives ', got, ', not ', want);
  end;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  s := b.Add('S');
  { A1:A3 = 1 2 3, B1:B3 = 4 5 6, C1 a number with many digits }
  s.Put(1, 1, '1'); s.Put(2, 1, '2'); s.Put(3, 1, '3');
  s.Put(1, 2, '4'); s.Put(2, 2, '5'); s.Put(3, 2, '6');
  s.Put(1, 3, '=1/999');
  calc := TCalc.CreateBook(b);
  row := 0;

  Gives('=LOWER("ĄČ")', '"ąč"');
  Gives('=UPPER("éą")', '"ÉĄ"');
  Gives('=PROPER("éCOLE ÉTÉ")', '"École Été"');
  Gives('=FIND("č";"ĄĄč")', '3');
  Gives('=SEARCH("Č";"Ąč")', '2');
  Gives('=MID("Ąčx";2;1)', '"č"');
  Gives('=REPLACE("Ąčx";2;1;"é")', '"Ąéx"');
  Gives('=CHAR(128)', '"€"');
  Gives('=CODE("€")', '128');
  Gives('=CLEAN("a"&CHAR(9)&"b")', '"ab"');

  Gives('=0.1+0.2-0.3', '0');
  Gives('=ROUND(1.005;2)', '1.01');
  Gives('=ROUNDUP(8.06-8;2)', '0.07');
  Gives('=ROUNDDOWN(4.35;2)', '4.35');
  Gives('=COUNTIF(C1;"="&C1)', '1');
  Gives('=MOD(-7;3)', '2');
  Gives('=MOD(26^15;77)', '#ERR');

  Gives('=LOOKUP(1;1)', '1');
  Gives('=LOOKUP(4;A1:A3*2;B1:B3)', '5');
  Gives('=LOOKUP(2;A1:A3;A1:B3)', '#N/A');
  Gives('=MATCH(5;{20,11,6,6,5,5,4};-1)', '5');
  Gives('=SUM(XLOOKUP(2;A1:A3;A1:B3))', '7');
  Gives('=INDEX(XLOOKUP(3;A1:A3;A1:B3);2)', '6');
  Gives('=INDEX({1,2;3,4};0;2)', '2');
  Gives('=NPV(0.5;A1:B3)', '4.94650205761');              { along the rows }
  Gives('=SWITCH(1=1;1;"one";"none")', '"none"');
  Gives('=TEXTJOIN(;1;"a";"b")', '"ab"');
  Gives('=ADDRESS(4;5;1;0)', '"R4C5"');
  Gives('=ADDRESS(2;-3;2;0)', '"R2C[-3]"');

  Gives('=WEEKDAY(DATE(2016;7;24);11)', '7');
  Gives('=WEEKDAY(DATE(2016;7;24);17)', '1');
  Gives('=DATE(1900;2;28)', '59');
  Gives('=EOMONTH(0;1)', '59');
  Gives('=ISOWEEKNUM(0)', '52');
  Gives('=DATEVALUE("1954-07-20 16:30:01")', '19925');
  Gives('=NETWORKDAYS(DATE(2014;11;1);DATE(2014;11;30);{"2014-11-11";"2014-11-28";"2014-11-27"})', '17');

  Gives('=ROUND(CONVERT(1;"us_acre";"ang2")/1E23;6)', '4.046873');
  Gives('=ROUND(CONVERT(1;"ft3";"l");6)', '28.316847');
  Gives('=ROUND(CONVERT(1;"Nmi";"pc")*1E14;4)', '6.0019');

  { Excel's dates go on to 9999 }
  Gives('=DATE(2100;1;1)', '73051');
  Gives('=DATE(9999;12;31)', '2958465');
  Gives('=EDATE(DATE(2099;12;31);1)', '73081');
  Gives('=TEXT(DATE(2150;3;4);"yyyy-mm-dd dddd")', '"2150-03-04 Wednesday"');
  Gives('=DATEVALUE("1/1/2150")', '91313');
  { the worksheet dialect stops at 2099 }
  Inc(Total);
  FormulaDialect := fdClassic;
  if (DateToSerial(2100, 1, 1) <> 0) or SerialToDate(73051, y, m, d) then
  begin
    Inc(Fails);
    WriteLn('FAIL: a date after 2099 in the worksheet dialect');
  end;
  FormulaDialect := fdOpen;

  { A1# : the block spilled from a cell }
  s.Put(1, 5, '=SPILLFORMULA(A1:A3*10;3;1;0;0)');
  s.Put(2, 5, '=SPILLFORMULA(A1:A3*10;3;1;1;0)');
  s.Put(3, 5, '=SPILLFORMULA(A1:A3*10;3;1;2;0)');
  Gives('=SUM(E1#)', '60');
  Gives('=ROWS(E1#)', '3');
  Gives('=SUM(A2#)', '#ERR');
  { a range from one reference to another }
  Gives('=SUM(A1:INDEX(A1:A3;2))', '3');
  Gives('=SUM(INDEX(A1:A3;2):INDEX(B1:B3;3))', '16');
  Gives('=SUM(INDEX(A1:A3;1):A3)', '6');
  { LAMBDA and its helpers }
  Gives('=LAMBDA(x;x*2)(21)', '42');
  Gives('=LET(f;LAMBDA(x;y;x+y);f(A1;A3))', '4');
  Gives('=SUM(MAP(A1:A3;LAMBDA(v;v*v)))', '14');
  Gives('=SUM(MAP(A1:A3;B1:B3;LAMBDA(p;q;p*q)))', '32');
  Gives('=REDUCE(0;A1:B3;LAMBDA(t;v;t+v))', '21');
  Gives('=INDEX(SCAN(0;A1:A3;LAMBDA(t;v;t+v));3)', '6');
  Gives('=SUM(BYROW(A1:B3;LAMBDA(r;MAX(r))))', '15');
  Gives('=INDEX(BYCOL(A1:B3;LAMBDA(c;SUM(c)));1;2)', '15');
  Gives('=SUM(MAKEARRAY(2;3;LAMBDA(r;c;r*c)))', '18');
  Gives('=LAMBDA(x;y;ISOMITTED(y))(1)', '1');
  b.SetNamedFormula('FACT2', '=LAMBDA(n;IF(n<=1;1;n*FACT2(n-1)))', s);
  b.SetNamedFormula('TWICE', '=LAMBDA(x;x*2)', s);
  Gives('=FACT2(5)', '120');
  Gives('=TWICE(TWICE(A3))', '12');
  Gives('=SUM(MAP(A1:A3;TWICE))', '12');
  Gives('=NOSUCH(1)', 'not read');
  { as written in a file, and back }
  Inc(Total);
  if (OpenToExcelFormula('SUM(E1#)+SUM(''My S''.B2#)') <> 'SUM(_xlfn.ANCHORARRAY(E1))+SUM(_xlfn.ANCHORARRAY(''My S''!B2))') or
     (OpenToExcelFormula('LAMBDA(F;X;F(X))(TWICE;2)') <> '_xlfn.LAMBDA(_xlpm.F,_xlpm.X,_xlpm.F(_xlpm.X))(TWICE,2)') then
  begin
    Inc(Fails);
    WriteLn('FAIL: file form: ', OpenToExcelFormula('SUM(E1#)+SUM(''My S''.B2#)'), '  ',
      OpenToExcelFormula('LAMBDA(F;X;F(X))(TWICE;2)'));
  end;
  Gives('=SUM(_XLFN.ANCHORARRAY(E1))', '60');

  { Bessel functions, against the published values }
  Gives('=ROUND(BESSELJ(1.9;2);6)', '0.329926');
  Gives('=ROUND(BESSELY(2.5;1);6)', '0.145918');
  Gives('=ROUND(BESSELI(1.5;1);6)', '0.981666');
  Gives('=ROUND(BESSELK(1.5;1);6)', '0.277388');
  Gives('=ROUND(BESSELJ(-1;1);6)', '-0.440051');
  Gives('=BESSELK(0;1)', '#ERR');
  { forecasting: a straight line is carried on, and a season of four is found and followed }
  Gives('=ROUND(FORECAST.ETS(4;A1:A3;A1:A3);9)', '4');
  Gives('=ROUND(FORECAST.ETS(5;B1:B3;A1:A3);9)', '8');
  for r := 1 to 24 do
  begin
    s.Put(r, 10, IntToStr(r));
    case r mod 4 of
      0: s.Put(r, 11, IntToStr(100 + r));
      1: s.Put(r, 11, IntToStr(120 + r));
      2: s.Put(r, 11, IntToStr(90 + r));
      3: s.Put(r, 11, IntToStr(80 + r));
    end;
  end;
  Gives('=FORECAST.ETS.SEASONALITY(K1:K24;J1:J24)', '4');
  Gives('=ROUND(FORECAST.ETS(25;K1:K24;J1:J24);0)', '145');
  Gives('=ROUND(FORECAST.ETS(27;K1:K24;J1:J24);0)', '107');
  Gives('=FORECAST.ETS.STAT(K1:K24;J1:J24;8)', '1');
  Gives('=ROUND(FORECAST.ETS.CONFINT(25;K1:K24;J1:J24);0)', '0');
  Gives('=FORECAST.ETS(0;K1:K24;J1:J24)', '#ERR');

  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
