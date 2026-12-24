program keep_test;
{ tab colours, grouped rows and columns, sheet protection: kept through a save and a load, and moved with their lines }
{$mode objfpc}{$H+}
uses SysUtils, Classes, uSheet, uWorkbook, uCalc, uFormula, uStyles, uXlsx, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uProtect, uPageSetup;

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
  lay.HideGrid := True;
  lay.HideZeros := True;
  lay.HideHeadings := True;
  lay.Page := ExcelPageSetup;
  lay.Page.Headings := True;
  lay.Zoom := 85;
  lay.DefaultColWidth := 77.25;
  lay.SetBreak(True, 10, True);
  lay.SetBreak(True, 4, True);
  lay.SetBreak(False, 3, True);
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
  Check(lay.HideGrid and lay.HideZeros and (lay.Zoom = 85), 'gridlines, zeros and zoom');
  Check(lay.HideHeadings, 'hidden headings');
  Check(lay.Page.Headings, 'headings on the printed page');
  Check(Abs(lay.DefaultColWidth - 77.25) < 0.5, 'the usual column width');
  Check((Length(lay.RowBreaks) = 2) and (lay.RowBreaks[0] = 4) and (lay.RowBreaks[1] = 10) and lay.HasBreak(False, 3), 'page breaks');
  lay.DeleteLines(True, 2, 2);
  Check(lay.HasBreak(True, 3) and lay.HasBreak(True, 9), 'a deleted row moves the breaks up');
  lay.InsertLines(True, 2, 1);
  lay.InsertLines(True, 4, 1);
  Check((lay.GroupLevel(True, 4) = 1) and (lay.GroupLevel(True, 5) = 2), 'a row put inside a group joins it');
  lay.DeleteLines(True, 3, 5);
  Check((lay.GroupLevel(True, 3) = 1) and (lay.GroupLevel(True, 4) = 0), 'deleted rows take their groups with them');
  { a pivot table that cannot be rebuilt: written back, and it moves with its rows }
  b.Free;
  b := TWorkbook.Create;
  b.Add('One');
  lay := b[0].Layout;
  SetLength(lay.KeptPivots, 1);
  with lay.KeptPivots[0] do
  begin
    R1 := 3; C1 := 1; R2 := 6; C2 := 2;
    Table := '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="P" cacheId="9">' +
      '<location ref="A3:B6" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="0"/></pivotTableDefinition>';
    Cache := '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="One"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>';
    Records := '';
  end;
  lay.InsertLines(True, 1, 2);
  Check((Length(lay.KeptPivots) = 1) and (lay.KeptPivots[0].R1 = 5) and (lay.KeptPivots[0].R2 = 8), 'a kept pivot table moves');
  fn := GetTempDir + 'mksheet-keep-pivot.xlsx';
  SaveXlsx(b, fn);
  c.Free;
  c := TWorkbook.Create;
  c.Add('x');
  LoadXlsx(c, fn);
  DeleteFile(fn);
  lay := c[0].Layout;
  Check((Length(lay.KeptPivots) = 1) and (lay.KeptPivots[0].R1 = 5) and (Pos('name="P"', lay.KeptPivots[0].Table) > 0),
    'and is written back');
  lay.DeleteLines(True, 6, 6);
  Check(Length(lay.KeptPivots) = 0, 'one that loses a row is only cells');
  { a password: as Excel keeps it, both ways }
  fn := MakeProtection('secret');
  Check(HasPassword(fn) and CheckPassword(fn, 'secret') and not CheckPassword(fn, 'Secret'), 'a password');
  Check(CheckPassword(' password="83AF" sheet="1"', 'password') and not CheckPassword(' password="83AF"', 'x'), 'the old kind');
  Check(not HasPassword(MakeProtection('')), 'none');
  { made with Python's hashlib the way the file format describes it }
  Check(CheckPassword(' algorithmName="SHA-512" hashValue="'
    + 'OWeITFrS5ccaErQTIJlLhxru1noZM+E6S8z7gsxMN3MNBqkhUErXSRwN688kzYUESWwGqvy3vHFQm/kw4ydKnw==" saltValue="AAECAwQFBgcICQoLDA0ODw==" spinCount="100" sheet="1"',
    'pass'), 'a hash made elsewhere');
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
