{ SPDX-License-Identifier: GPL-3.0-or-later }
program condfmt_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uCondFmt, uEditOps;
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
  q: TCondRule;
  st: TCellStyle;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);
  sh.Put(1, 1, '5'); sh.Put(2, 1, '12'); sh.Put(3, 1, '''apple'); sh.Put(4, 1, '30'); sh.Put(5, 1, '=A1*10');
  calc.Recalc;
  q := NewCondRule(NormRange(1, 1, 5, 1), 4, '10', '');
  q.BackColor := $FFC7CE; q.Bold := True;
  sh.Layout.AddCond(q);
  Check(CondRuleAt(sh, 1, 1) = -1, 'below the limit: no rule');
  Check(CondRuleAt(sh, 2, 1) = 0, 'above it: rule 0');
  Check(CondRuleAt(sh, 3, 1) = -1, 'a word is not greater than a number');
  Check(CondRuleAt(sh, 5, 1) = 0, 'a formula by its result (50)');
  Check(CondRuleAt(sh, 2, 2) = -1, 'outside the range');
  st := sh.Layout.StyleOf(2, 1);
  ApplyCondLook(sh.Layout.Cond(0), st);
  Check(st.Bold and (st.BackColor = $FFC7CE), 'the look is applied');
  q := NewCondRule(NormRange(1, 1, 5, 1), 10, '10', '20');
  sh.Layout.AddCond(q);
  Check(CondRuleAt(sh, 2, 1) = 0, 'the first matching rule wins');
  sh.Layout.DeleteCond(0);
  Check(CondRuleAt(sh, 2, 1) = 0, 'between 10 and 20 holds 12');
  Check(CondRuleAt(sh, 4, 1) = -1, 'but not 30');
  q := NewCondRule(NormRange(3, 1, 3, 1), 12, 'LE', '');
  sh.Layout.AddCond(q);
  Check(CondRuleAt(sh, 3, 1) = 1, 'ends with, any case');
  { the ranges follow row changes }
  InsertRows(sh, 1, 2);
  Check((sh.Layout.Cond(0).R1 = 3) and (sh.Layout.Cond(0).R2 = 7), 'rows inserted above: the range moves');
  Check(CondRuleAt(sh, 4, 1) = 0, 'and keeps working');
  DeleteRows(sh, 3, 7);
  Check(sh.Layout.CondCount = 0, 'rules whose cells are all deleted go');
  sh.Layout.SetRowHidden(10, True);
  InsertRows(sh, 5, 1);
  Check(sh.Layout.RowHidden(11) and not sh.Layout.RowHidden(10), 'hidden rows move with the rows');
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
