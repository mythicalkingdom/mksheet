program keep_test;
{ tab colours, grouped rows and columns, sheet protection: kept through a save and a load, and moved with their lines }
{$mode objfpc}{$H+}
uses SysUtils, Classes, uSheet, uWorkbook, uCalc, uFormula, uStyles, uXlsx, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

var
  b, c: TWorkbook;
  lay: TSheetLayout;
  st: TCellStyle;
  fn: string;
begin
  FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  b.Add('One');
  lay := b[0].Layout;
  b[0].Put(1, 1, '1');
  b[0].Put(2, 1, '2');
  lay.TabColor := $00B050;
  lay.SummaryAbove := True;
  lay.SetGroupLevel(True, 3, 1);
  lay.SetGroupLevel(True, 4, 2);
  lay.SetGroupLevel(True, 5, 1);
  lay.SetRowHidden(4, True);
  lay.SetGroupLevel(False, 3, 1);
  lay.Protection := ' sheet="1" formatCells="0"';
  st := lay.StyleOf(2, 1);
  st.Unlocked := True;
  lay.SetStyle(2, 1, st);

  fn := GetTempDir + 'mksheet-keep-test.xlsx';
  SaveXlsx(b, fn);
  c := TWorkbook.Create;
  c.Add('x');
  LoadXlsx(c, fn);
  DeleteFile(fn);
  lay := c[0].Layout;
  Check(lay.TabColor = $00B050, 'the tab colour');
  Check(lay.SummaryAbove and not lay.SummaryLeft, 'where the summary lines are');
  Check((lay.GroupLevel(True, 3) = 1) and (lay.GroupLevel(True, 4) = 2) and (lay.GroupLevel(True, 6) = 0), 'row groups');
  Check(lay.RowHidden(4) and not lay.RowHidden(5), 'the folded row');
  Check(lay.GroupLevel(False, 3) = 1, 'column groups');
  Check(lay.IsProtected and (Pos('formatCells="0"', lay.Protection) > 0), 'the protection');
  Check(lay.StyleOf(2, 1).Unlocked and not lay.StyleOf(1, 1).Unlocked, 'unlocked cells');
  lay.InsertLines(True, 4, 1);
  Check((lay.GroupLevel(True, 4) = 1) and (lay.GroupLevel(True, 5) = 2), 'a row put inside a group joins it');
  lay.DeleteLines(True, 3, 5);
  Check((lay.GroupLevel(True, 3) = 1) and (lay.GroupLevel(True, 4) = 0), 'deleted rows take their groups with them');
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
