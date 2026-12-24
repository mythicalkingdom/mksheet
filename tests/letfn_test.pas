{ SPDX-License-Identifier: GPL-3.0-or-later }
{ LET, text splitting, block shaping and a few others: the results are what Excel itself gave. }
program letfn_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits, uXlsx;

var
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  c: TCalc;

procedure Gives(const f, want: string);
var
  cell: TCell;
  got: string;
begin
  Inc(Total);
  s.Put(1, 1, '=' + f);
  c.Recalc;
  cell := s.Find(1, 1);
  if cell.Formula = nil then got := 'not read'
  else if cell.Val.Kind = vkStr then got := cell.Val.Str
  else if cell.Val.Kind = vkNum then got := FloatToStr(cell.Val.Num)
  else got := 'error';
  if got <> want then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', f, ' gave ', got, ' not ', want);
  end;
end;

{ what is written to a file and read back is the same formula }
procedure Trips(const f: string);
var
  was, written: string;
begin
  Inc(Total);
  s.Put(1, 1, '=' + f);
  was := s.Find(1, 1).Formula.Text;
  written := OpenToExcelFormula(was);
  s.Put(2, 1, ExcelToOpenFormula(written));
  if (Pos('_xlpm.', written) = 0) or (s.Find(2, 1).Formula = nil) or (s.Find(2, 1).Formula.Text <> was) then
  begin
    Inc(Fails);
    WriteLn('FAIL: written as ', written);
  end;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  DefaultFormatSettings.DecimalSeparator := '.';
  b := TWorkbook.Create;
  s := b.Add('x');
  c := TCalc.CreateBook(b);
  Gives('LET(x;5;x*x)', '25');
  Gives('LET(x;5;y;x+1;x*y)', '30');
  Gives('LET(data;{1,2,3};SUM(data))', '6');
  Gives('LET(a;"hi";a&" there")', 'hi there');
  Gives('LET(n;3;SUM(SEQUENCE(n)))', '6');
  Gives('LET(v;{5,1,4};INDEX(SORT(v;;1;TRUE);1;1))', '1');
  Gives('INDEX(TEXTSPLIT("a,b,c";",");1;2)', 'b');
  Gives('COLUMNS(TEXTSPLIT("a,b;c,d";",";";"))', '2');
  Gives('INDEX(TEXTSPLIT("a,b;c";",";";");2;2)', 'error');
  Gives('COUNTA(TEXTSPLIT("a,,b";",";;TRUE))', '2');
  Gives('INDEX(TEXTSPLIT("aXbxc";"x";;;1);1;3)', 'c');
  Gives('INDEX(EXPAND({1,2};2;3;0);2;3)', '0');
  Gives('INDEX(WRAPROWS({1,2,3,4,5};2;"-");3;2)', '-');
  Gives('INDEX(WRAPCOLS({1,2,3,4,5};2;0);2;2)', '4');
  Gives('VALUETOTEXT("a";1)', '"a"');
  Gives('VALUETOTEXT(12.5)', '12.5');
  Gives('ARRAYTOTEXT({1,"a";TRUE,2})', '1, a, TRUE, 2');
  Gives('ARRAYTOTEXT({1,"a";TRUE,2};1)', '{1,"a";TRUE,2}');
  Gives('ENCODEURL("a b&c=d/é~_.-")', 'a%20b%26c%3Dd%2F%C3%A9%7E_.-');
  Gives('INDEX(MODE.MULT({1,2,2,3,3});2;1)', '3');
  Gives('CEILING.PRECISE(-4.3;-2)', '-4');
  Gives('ISO.CEILING(4.3)', '5');
  Gives('FLOOR.PRECISE(-4.3;2)', '-6');
  Gives('BIN2HEX("11111011";4)', '00FB');
  Gives('BIN2OCT("1111111111")', '7777777777');
  Gives('HEX2BIN("F";8)', '00001111');
  Gives('HEX2OCT("FFFFFFFFFF")', '7777777777');
  Gives('OCT2BIN("7")', '111');
  Gives('OCT2HEX("100")', '40');
  Gives('SUM(SEQUENCE(20000))', '200010000');
  Gives('COUNTA(UNIQUE({1,2,2,3}))', '4');
  Gives('ROWS(UNIQUE({1;2;2;3}))', '3');
  Gives('SUM(FILTER({1,2,3};{1,2,3}>1))', '5');
  Trips('LET(x;5;y;x+1;x*y)');
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
