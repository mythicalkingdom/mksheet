{ SPDX-License-Identifier: GPL-3.0-or-later }
{ The OpenFormula dialect: reading, writing back, calculating. }
program open_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib;

var
  Fails, Total: Integer;

procedure Check(cond: Boolean; const what: string);
begin
  Inc(Total);
  if not cond then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

var
  ev: TValue;
  book: TWorkbook;
  calc: TCalc;
  s1, s2: TSheet;

function V(sh: TSheet; r, c: Integer): TValue;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  if (cell = nil) then exit(EmptyValue);
  if cell.Formula = nil then exit(StrValue(cell.Raw));
  Result := cell.Val;
end;

function N(sh: TSheet; r, c: Integer): Double;
var
  x: TValue;
begin
  x := V(sh, r, c);
  if x.Kind <> vkNum then exit(-999999);
  Result := x.Num;
end;

function T(sh: TSheet; r, c: Integer): string;
var
  x: TValue;
begin
  x := V(sh, r, c);
  if x.Kind = vkStr then Result := x.Str else Result := '<' + IntToStr(Ord(x.Kind)) + '>';
end;

function Raw(sh: TSheet; r, c: Integer): string;
begin
  if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
end;

{ put a formula in A1 of s1, calculate, give the number }
function F(const text: string): Double;
begin
  s1.Put(20, 1, text);
  calc.Recalc;
  Result := N(s1, 20, 1);
end;

function Parses(const text: string): Boolean;
var
  f: TFormula;
  p: Integer;
begin
  Result := CompileFormula(text, f, p);
  if Result then f.Free;
end;

function Canon(const text: string): string;
var
  f: TFormula;
  p: Integer;
begin
  if not CompileFormula(text, f, p) then exit('FAIL@' + IntToStr(p));
  Result := f.Text;
  f.Free;
end;

begin
  FormulaDialect := fdOpen;
  book := TWorkbook.Create;
  s1 := book.Add('Sheet1');
  s2 := book.Add('Costs');
  calc := TCalc.CreateBook(book);

  { reading and writing text }
  Check(Canon('=1+2*3') = '=1+2*3', 'arithmetic');
  Check(Canon('=SUM(A1:B2;C3)') = '=SUM(A1:B2;C3)', 'SUM with a range: ' + Canon('=SUM(A1:B2;C3)'));
  Check(Canon('=SUM(A1:B2,C3)') = '=SUM(A1:B2;C3)', 'a comma separator is read, a semicolon written');
  Check(Canon('=Costs.A1+$Costs.B$2') = '=Costs.A1+Costs.B$2', 'sheet references: ' + Canon('=Costs.A1+$Costs.B$2'));
  Check(Canon('=SUM(Costs.A1:B3)') = '=SUM(Costs.A1:B3)', 'a range on a sheet');
  Check(Canon('=SUM(Costs.A1:Costs.B3)') = '=SUM(Costs.A1:B3)', 'the same sheet twice');
  Check(Canon('=SUM([.A1:.B2])') = '=SUM(A1:B2)', 'the file form with brackets');
  Check(Canon('=[Costs.A1]+[$Costs.B2]') = '=Costs.A1+Costs.B2', 'brackets and sheets');
  Check(Canon('="a""b"&"c"') = '="a""b"&"c"', 'a string with a quote');
  Check(Canon('=50%*2') = '=50%*2', 'percent');
  Check(Canon('=-2^2') = '=-2^2', 'minus and power');
  Check(Canon('=IF(A1>1;TRUE;FALSE)') = '=IF(A1>1;TRUE();FALSE())', 'booleans: ' + Canon('=IF(A1>1;TRUE;FALSE)'));
  Check(Canon('=LEN("x")+PI()') = '=LEN("x")+PI()', 'functions without arguments');
  Check(Canon('=mylist+1') = '=MYLIST+1', 'a name');
  Check(not Parses('=SUM('), 'an open bracket');
  Check(not Parses('=NOSUCH(1)'), 'an unknown function');
  Check(not Parses('=1+'), 'a missing operand');
  Check(not Parses('1+2'), 'no equals sign');
  Check(not Parses('=Nothing.A1'), 'a sheet that does not exist');
  Check(FormulaStart('=') and not FormulaStart('+'), 'what starts a formula');

  { calculating }
  Check(F('=1+2*3') = 7, '1+2*3');
  Check(F('=-2^2') = 4, 'unary minus binds tighter than power');
  Check(F('=2^3^2') = 64, 'power is left to right');
  Check(F('=50%') = 0.5, 'percent');
  Check(F('=10-4-3') = 3, 'subtraction');
  Check(F('=2+3&"x"') = -999999, 'text is not a number');
  s1.Put(1, 1, '10');
  s1.Put(2, 1, '20');
  s1.Put(3, 1, '30');
  s2.Put(1, 1, '5');
  Check(F('=SUM(A1:A3)') = 60, 'SUM of a range');
  Check(F('=SUM(A1:A3;Costs.A1)') = 65, 'a range and a cell on another sheet');
  Check(F('=AVERAGE(A1:A3)') = 20, 'AVERAGE');
  Check(F('=MAX(A1:A3)-MIN(A1:A3)') = 20, 'MAX and MIN');
  Check(F('=IF(A1>5;1;2)') = 1, 'IF true');
  Check(F('=IF(A1>50;1)') = 0, 'IF without else');
  Check(V(s1, 20, 1).IsBool, 'a result that is a truth value');
  s1.Put(20, 1, '=A1>5');
  calc.Recalc;
  Check(V(s1, 20, 1).IsBool and (N(s1, 20, 1) = 1), 'a comparison gives a truth value');
  Check(F('=AND(A1>5;A2>5)') = 1, 'AND');
  Check(F('=OR(A1>50;A2>50)') = 0, 'OR');
  Check(F('=NOT(A1>50)') = 1, 'NOT');
  Check(F('=INT(-1.5)') = -2, 'INT rounds down');
  Check(F('=MOD(-7;3)') = 2, 'MOD has the sign of the divisor');
  Check(Abs(F('=ROUND(2.567;2)') - 2.57) < 1e-12, 'ROUND');
  Check(F('=ROUND(2.5)') = 3, 'ROUND with one argument');
  Check(Abs(F('=ROUNDUP(2.01;1)') - 2.1) < 1e-12, 'ROUNDUP');
  Check(Abs(F('=ROUNDDOWN(-2.99;1)') + 2.9) < 1e-12, 'ROUNDDOWN');
  Check(F('=POWER(2;10)') = 1024, 'POWER');
  Check(F('=PRODUCT(A1:A2;2)') = 400, 'PRODUCT');
  Check(F('=COUNT(A1:A3)') = 3, 'COUNT');
  Check(F('=CHOOSE(2;10;20;30)') = 20, 'CHOOSE counts from 1');
  Check(F('=FIND("b";"abc")') = 2, 'FIND counts from 1');
  Check(F('=LEN(MID("hello";2;3))') = 3, 'MID');
  Check(F('=IFERROR(1/0;7)') = 7, 'IFERROR');
  Check(F('=COUNTA(A1:A3;Costs.A1)') = 4, 'COUNTA');

  s1.Put(20, 1, '=CONCATENATE("a";"b";1)');
  calc.Recalc;
  Check(T(s1, 20, 1) = 'ab1', 'CONCATENATE');
  s1.Put(20, 1, '="x"&A1');
  calc.Recalc;
  Check(T(s1, 20, 1) = 'x10', 'concatenation with a number');

  { a formula on a sheet follows the sheet's name; the text is OpenFormula }
  s1.Put(5, 1, '=Costs.A1*2');
  calc.Recalc;
  Check(N(s1, 5, 1) = 10, 'a cross sheet formula');
  book.Rename(s2, 'My costs');
  Check(Raw(s1, 5, 1) = '=''My costs''.A1*2', 'rename: ' + Raw(s1, 5, 1));
  s2.Put(1, 1, '6');
  calc.RecalcChanged;
  Check(N(s1, 5, 1) = 12, 'and it is still calculated');

  { lookups, statistics, conditions }
  s1.Put(30, 1, 'a'); s1.Put(30, 2, '1');
  s1.Put(31, 1, 'b'); s1.Put(31, 2, '2');
  s1.Put(32, 1, 'c'); s1.Put(32, 2, '3');
  s1.Put(30, 1, '''a'); s1.Put(31, 1, '''b'); s1.Put(32, 1, '''c');
  Check(F('=VLOOKUP("b";A30:B32;2;0)') = 2, 'VLOOKUP exact');
  Check(F('=INDEX(A30:B32;3;2)') = 3, 'INDEX');
  Check(F('=MATCH("c";A30:A32;0)') = 3, 'MATCH');
  Check(F('=ROWS(A30:B32)*10+COLUMNS(A30:B32)') = 32, 'ROWS and COLUMNS');
  Check(F('=SUMIF(B30:B32;">1")') = 5, 'SUMIF');
  Check(F('=SUMIF(A30:A32;"b";B30:B32)') = 2, 'SUMIF with a sum range');
  Check(F('=COUNTIF(B30:B32;"<3")') = 2, 'COUNTIF');
  Check(F('=MEDIAN(B30:B32;10)') = 2.5, 'MEDIAN');
  Check(Abs(F('=STDEV(B30:B32)') - 1) < 1e-12, 'STDEV');
  Check(F('=LARGE(B30:B32;1)') = 3, 'LARGE');
  Check(F('=SMALL(B30:B32;2)') = 2, 'SMALL');
  Check(F('=SIGN(-5)') = -1, 'SIGN');
  Check(F('=TRUNC(-2.7)') = -2, 'TRUNC');
  Check(F('=FACT(5)') = 120, 'FACT');
  Check(F('=LOG(8;2)') = 3, 'LOG with a base');
  Check(F('=WEEKDAY(36526)') = 7, 'WEEKDAY: 1 Jan 2000 was a Saturday');
  Check(F('=LEN(SUBSTITUTE("aXbXc";"X";"--"))') = 7, 'SUBSTITUTE');
  Check(F('=SEARCH("B";"abc")') = 2, 'SEARCH ignores case');
  Check(F('=LEN(REPLACE("abcdef";2;3;"X"))') = 4, 'REPLACE');
  Check(F('=XOR(TRUE;FALSE)') = 1, 'XOR');
  Check(F('=TODAY()') >= 46000, 'TODAY');

  { error kinds }
  s1.Put(21, 1, '=1/0');
  s1.Put(22, 1, '=NOSUCHNAME+1');
  s1.Put(23, 1, '=A21+1');
  s1.Put(24, 1, '=SQRT(-1)');
  s1.Put(25, 1, '=''My costs''.A1');
  calc.Recalc;
  Check(ErrText(V(s1, 21, 1)) = '#DIV/0!', 'division by zero: ' + ErrText(V(s1, 21, 1)));
  Check(ErrText(V(s1, 22, 1)) = '#NAME?', 'an unknown name');
  Check(ErrText(V(s1, 23, 1)) = '#DIV/0!', 'an error passes on through arithmetic');
  Check(V(s1, 24, 1).Kind = vkErr, 'the square root of a negative number');
  book.Delete(s2);
  calc.RecalcChanged;
  s1.Put(26, 1, '=ISERROR(A21)');
  calc.Recalc;
  Check(N(s1, 26, 1) = 1, 'ISERROR');
  s1.Put(26, 1, '=IFERROR(A21;"x")');
  calc.Recalc;
  Check(T(s1, 26, 1) = 'x', 'IFERROR on an error value');
  Check(Raw(s1, 25, 1) = '=#REF!', 'a deleted sheet in the text: ' + Raw(s1, 25, 1));

  { text typed at a prompt }
  Check(calc.EvalText('A1+1', ev) and (ev.Num = 11), 'a prompt formula without the equals sign');

  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
