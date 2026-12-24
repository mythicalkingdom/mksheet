program bookset_test;
{ Workbook settings of Excel files are carried, and dates counted from 1904 are moved to the usual count. }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uXlsx, uDates, uLimits;
var
  b: TWorkbook; s: TSheet; st: TCellStyle; left: TStringList; fails, checks: Integer; f: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(checks);
  if not ok then begin Inc(fails); WriteLn('FAIL: ', what); end;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  fails := 0; checks := 0;
  f := GetTempDir + 'mks-book.xlsx';
  b := TWorkbook.Create; s := b.Add('x');
  s.Put(1, 1, '40000');
  st := s.Layout.StyleOf(1, 1); st.NumFmt := 'yyyy-mm-dd'; s.Layout.SetStyle(1, 1, st);
  s.Put(2, 1, '40000');
  s.Put(3, 1, '0.5');
  st := s.Layout.StyleOf(3, 1); st.NumFmt := 'h:mm'; s.Layout.SetStyle(3, 1, st);
  b.XlBookPr := ' date1904="1"';
  b.XlProtection := ' lockStructure="1"';
  b.XlCalc := ' calcMode="manual"';
  SaveXlsx(b, f);
  b.Free;
  left := TStringList.Create;
  b := TWorkbook.Create; b.Add('x');
  LoadXlsx(b, f, left);
  Check(b[0].Find(1, 1).Raw = '41462', 'a date moves by 1462 days: ' + b[0].Find(1, 1).Raw);
  Check((b[0].Find(2, 1).Raw = '40000') and (b[0].Find(3, 1).Raw = '0.5'), 'plain numbers and times of day do not');
  Check((Pos('1904', left.Text) > 0) and (b.XlBookPr = ''), 'it is said, and the file is saved the usual way');
  Check((b.XlProtection = ' lockStructure="1"') and (b.XlCalc = ' calcMode="manual"'), 'the other settings are carried');
  DeleteFile(f);
  WriteLn(checks - fails, '/', checks, ' checks passed');
  if fails > 0 then Halt(1);
end.
