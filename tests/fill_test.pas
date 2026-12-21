{ SPDX-License-Identifier: GPL-3.0-or-later }
program fill_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uFill, uCsv;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

function Raw(sh: TSheet; r, c: Integer): string;
begin
  if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  st: TCellStyle;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);

  { down and right }
  sh.Put(1, 1, '5'); sh.Put(1, 2, '=A1*2');
  st := sh.Layout.StyleOf(1, 1); st.Bold := True; sh.Layout.SetStyle(1, 1, st);
  Check(FillDown(sh, NormRange(1, 1, 4, 2)) = '', 'fill down');
  calc.Recalc;
  Check((Raw(sh, 4, 1) = '5') and (Raw(sh, 4, 2) = '=A4*2'), 'the first row is copied, formulas shifted: ' + Raw(sh, 4, 2));
  Check(sh.Layout.StyleOf(3, 1).Bold, 'with its look');
  Check(FillDown(sh, NormRange(5, 1, 5, 1)) = '', 'one cell takes the one above');
  Check(Raw(sh, 5, 2) = '', 'only the cell selected');
  sh.Put(8, 1, 'x'); sh.Put(8, 2, '=A8');
  Check(FillRight(sh, NormRange(8, 1, 8, 4)) = '', 'fill right');
  Check((Raw(sh, 8, 4) = 'x') and (Raw(sh, 8, 3) = 'x'), 'the first cell is copied along the row');
  Check(FillRight(sh, NormRange(9, 1, 9, 1)) <> '', 'nothing at the left of column A');

  { series }
  sh.Put(11, 1, '1');
  Check(FillSeries(sh, NormRange(11, 1, 15, 1), False) = '', 'series down');
  Check((Raw(sh, 12, 1) = '2') and (Raw(sh, 15, 1) = '5'), 'one number counts up by one');
  sh.Put(11, 2, '10'); sh.Put(12, 2, '20');
  FillSeries(sh, NormRange(11, 2, 15, 2), False);
  Check(Raw(sh, 15, 2) = '50', 'two numbers give the step: ' + Raw(sh, 15, 2));
  sh.Put(11, 3, '5'); sh.Put(12, 3, '3');
  FillSeries(sh, NormRange(11, 3, 14, 3), False);
  Check(Raw(sh, 14, 3) = '-1', 'a falling step: ' + Raw(sh, 14, 3));
  sh.Put(11, 4, '''Jan');
  FillSeries(sh, NormRange(11, 4, 14, 4), False);
  Check((Raw(sh, 12, 4) = '''Feb') and (Raw(sh, 14, 4) = '''Apr'), 'months: ' + Raw(sh, 14, 4));
  sh.Put(11, 5, '''Nov');
  FillSeries(sh, NormRange(11, 5, 14, 5), False);
  Check(Raw(sh, 13, 5) = '''Jan', 'months wrap round: ' + Raw(sh, 13, 5));
  sh.Put(11, 6, '''MONDAY');
  FillSeries(sh, NormRange(11, 6, 13, 6), False);
  Check(Raw(sh, 13, 6) = '''WEDNESDAY', 'days keep their case: ' + Raw(sh, 13, 6));
  sh.Put(11, 7, '''Item 008');
  FillSeries(sh, NormRange(11, 7, 13, 7), False);
  Check(Raw(sh, 13, 7) = '''Item 010', 'text with a number keeps the width: ' + Raw(sh, 13, 7));
  sh.Put(11, 8, '''Q1'); sh.Put(12, 8, '''Q3');
  FillSeries(sh, NormRange(11, 8, 13, 8), False);
  Check(Raw(sh, 13, 8) = '''Q5', 'a step in text: ' + Raw(sh, 13, 8));
  sh.Put(11, 9, '''red'); sh.Put(12, 9, '''blue');
  FillSeries(sh, NormRange(11, 9, 15, 9), False);
  Check((Raw(sh, 13, 9) = '''red') and (Raw(sh, 14, 9) = '''blue') and (Raw(sh, 15, 9) = '''red'), 'other text is repeated');
  sh.Put(20, 1, '1'); sh.Put(20, 2, '=A20+1');
  FillSeries(sh, NormRange(20, 1, 20, 5), True);
  calc.Recalc;
  Check((Raw(sh, 20, 3) = '1') and (Raw(sh, 20, 4) = '=C20+1'), 'a pattern with a formula is repeated, references shifted: ' + Raw(sh, 20, 4));
  Check(FillSeries(sh, NormRange(30, 1, 30, 1), True) <> '', 'one cell: asks for a selection');
  sh.Put(40, 1, '3');
  Check(FillSeries(sh, NormRange(40, 1, 40, 1 + 3), True) = '', 'to the right');
  Check(Raw(sh, 40, 4) = '6', 'numbers along the row: ' + Raw(sh, 40, 4));

  { seeds that include an empty cell (a dragged selection) }
  sh.Put(50, 1, '1'); sh.Put(51, 1, '2');
  Check(FillSeriesFrom(sh, NormRange(50, 1, 55, 1), False, 3) = '', 'seeds given');
  Check((Raw(sh, 53, 1) = '1') and (Raw(sh, 54, 1) = '2') and (Raw(sh, 55, 1) = ''), 'the pattern 1 2 empty repeats: ' + Raw(sh, 53, 1));
  sh.Put(60, 1, '4'); sh.Put(61, 1, '6'); sh.Put(62, 1, '8');
  FillSeriesFrom(sh, NormRange(60, 1, 65, 1), False, 3);
  Check(Raw(sh, 65, 1) = '14', 'three numbers keep their step: ' + Raw(sh, 65, 1));

  { @ }
  Check(TypedEntry('@SUM(A1..A3)') = '=SUM(A1:A3)', 'the classic way');
  Check(TypedEntry('@SUM(A1:A3)+@AVG(B1..B2)') <> '', 'something else');
  Check(TypedEntry('@home') = '@home', 'not a formula: stays');
  Check(TypedEntry('@') = '@', 'a lone at');

  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
