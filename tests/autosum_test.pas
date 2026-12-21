{ SPDX-License-Identifier: GPL-3.0-or-later }
program autosum_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uCsv, uPointing, uAutoSum;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  cells: TAutoSumCells;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);
  sh.Put(1, 1, 'Item'); sh.Put(2, 1, '5'); sh.Put(3, 1, '7'); sh.Put(4, 1, '=A2+A3');
  sh.Put(2, 2, '1'); sh.Put(3, 2, '2');
  calc.Recalc;

  Check(AutoSum(sh, NormRange(5, 1, 5, 1), cells) and (Length(cells) = 1) and (cells[0].Formula = '=SUM(A2:A4)'), 'the numbers above, results of formulas too');
  Check(AutoSum(sh, NormRange(4, 2, 4, 2), cells) and (cells[0].Formula = '=SUM(B2:B3)'), 'stops at the end of the numbers');
  Check(AutoSum(sh, NormRange(3, 3, 3, 3), cells) and (cells[0].Formula = '=SUM(A3:B3)'), 'else the numbers to the left');
  Check(not AutoSum(sh, NormRange(9, 9, 9, 9), cells), 'nothing to add');
  Check(AutoSum(sh, NormRange(2, 1, 4, 2), cells) and (Length(cells) = 2) and (cells[1].R = 5) and (cells[1].C = 2) and (cells[1].Formula = '=SUM(B2:B4)'), 'a block: a sum under each column');
  Check(AutoSum(sh, NormRange(2, 1, 2, 2), cells) and (cells[0].R = 2) and (cells[0].C = 3) and (cells[0].Formula = '=SUM(A2:B2)'), 'one row: at its right end');

  { typed entries }
  Check(TypedEntry('+A1+B1') = '=+A1+B1', 'plus starts a formula');
  Check(TypedEntry('-A1*2') = '=-A1*2', 'minus starts a formula');
  Check(TypedEntry('+5') = '5', 'plus five is five');
  Check(TypedEntry('-5') = '-5', 'minus five is a number');
  Check(TypedEntry('-5/3') = '=-5/3', 'an expression');
  Check(TypedEntry('+44 20 7946 0958') = '+44 20 7946 0958', 'a phone number stays as typed');
  Check(TypedEntry('- item') = '- item', 'a dash and a word stay as typed');
  Check(TypedEntry('-') = '-', 'a lone minus');
  Check(TypedEntry('=A1') = '=A1', 'an equals sign is left alone');
  Check(TypedEntry('hello') = 'hello', 'text');
  Check(TypedEntry('+SUM(A1:A3)') = '=+SUM(A1:A3)', 'a function');

  { pointing after + and - }
  Check(CanPoint('+', 2), 'pointing after a plus at the start');
  Check(CanPoint('-', 2), 'pointing after a minus at the start');
  Check(CanPoint('+A1*', 5), 'and after an operator');
  Check(not CanPoint('-5', 3), 'not after a number');
  Check(not CanPoint('5+', 3), 'a number that starts the entry is no formula');

  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
