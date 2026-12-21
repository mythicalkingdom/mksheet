{ SPDX-License-Identifier: GPL-3.0-or-later }
program filter_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uFilter;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

function Shown(sh: TSheet; r1, r2: Integer): string;
var
  r: Integer;
begin
  Result := '';
  for r := r1 to r2 do if not sh.Layout.RowHidden(r) then Result := Result + IntToStr(r) + ' ';
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  g: TRange;
  vals: TStringList;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);
  sh.Put(1, 1, '''Name'); sh.Put(1, 2, '''Qty');
  sh.Put(2, 1, '''pear');  sh.Put(2, 2, '5');
  sh.Put(3, 1, '''Apple'); sh.Put(3, 2, '12');
  sh.Put(4, 1, '''fig');   sh.Put(4, 2, '=B2*2');
  sh.Put(5, 1, '''Pearl'); sh.Put(5, 2, '');
  sh.Put(6, 1, '''kiwi');  sh.Put(6, 2, '30');
  calc.Recalc;
  g := NormRange(1, 1, 6, 2);

  Check(FilterRows(sh, g, True, 1, foContains, 'PEAR') = 2, 'contains, any case');
  Check(Shown(sh, 1, 6) = '1 2 5 ', 'the title row and the matches stay: ' + Shown(sh, 1, 6));
  ShowAllRows(sh, g);
  Check(Shown(sh, 1, 6) = '1 2 3 4 5 6 ', 'show all');
  Check(FilterRows(sh, g, True, 2, foGreater, '8') = 3, 'greater than a number: 12, the formula 10, 30');
  Check(Shown(sh, 1, 6) = '1 3 4 6 ', 'rows ' + Shown(sh, 1, 6));
  Check(FilterRows(sh, g, True, 2, foLess, '20') = 2, 'a second filter works on what is shown');
  Check(Shown(sh, 1, 6) = '1 3 4 ', 'rows ' + Shown(sh, 1, 6));
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 2, foEmpty, '') = 1, 'empty');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 2, foNotEmpty, '') = 4, 'not empty');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 1, foBeginsWith, 'p') = 2, 'begins with');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 1, foEquals, 'fig') = 1, 'equals text');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 2, foEquals, '5') = 1, 'equals a number');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 2, foNotEquals, '5') = 4, 'does not equal (the empty one too)');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, True, 1, foGreater, '3') = 0, 'a word is not greater than a number');
  ShowAllRows(sh, g);
  Check(FilterRows(sh, g, False, 1, foEquals, 'Name') = 1, 'without titles the first row is tested too');

  { AutoFilter }
  ShowAllRows(sh, g);
  sh.Layout.AutoR1 := 1; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 6; sh.Layout.AutoC2 := 2;
  vals := TStringList.Create;
  AutoValues(sh, 2, vals);
  Check(vals.Count = 4, 'the values of a column, no empty one, each once: ' + vals.CommaText);
  sh.Layout.SetAutoCrit(2, '12', True);
  Check(ApplyAutoFilter(sh) = 1, 'one row shows 12');
  Check(Shown(sh, 1, 6) = '1 3 ', 'the others are hidden: ' + Shown(sh, 1, 6));
  sh.Layout.SetAutoCrit(1, 'apple', True);
  Check(ApplyAutoFilter(sh) = 1, 'two columns together, case does not matter');
  sh.Layout.SetAutoCrit(2, '', False);
  sh.Layout.SetAutoCrit(1, '', False);
  Check((ApplyAutoFilter(sh) = 5) and (Shown(sh, 1, 6) = '1 2 3 4 5 6 '), 'no criteria shows all');
  sh.Layout.InsertLines(True, 2, 2);
  Check((sh.Layout.AutoR1 = 1) and (sh.Layout.AutoR2 = 8), 'the range grows with inserted rows');
  sh.Layout.DeleteLines(True, 1, 1);
  Check(not sh.Layout.AutoOn, 'and goes when its header row is deleted');
  vals.Free;
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
