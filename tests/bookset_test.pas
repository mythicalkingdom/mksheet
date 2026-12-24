program bookset_test;
{ Workbook settings of Excel files are carried, and a workbook counting its dates from 1904 keeps its numbers. }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uXlsx, uOds, uDates, uNumFmt, uLimits;
var
  b: TWorkbook; s: TSheet; st: TCellStyle; left: TStringList; fails, checks, i: Integer; f: string;
  calc: TCalc; y, m, d: Integer; color: string;

function Shown(row: Integer): string;
var
  c: TCell;
begin
  c := b[0].Find(row, 1);
  if c = nil then exit('');
  if c.Formula = nil then exit(c.Raw);
  if c.Val.Kind = vkNum then Result := FloatToStr(c.Val.Num) else Result := c.Val.Str;
end;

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
  Check(b.Date1904 and (b[0].Find(1, 1).Raw = '40000') and (b[0].Find(2, 1).Raw = '40000'), 'the numbers are kept');
  Check(Pos('1904', left.Text) = 0, 'nothing is left out');
  Check((b.XlProtection = ' lockStructure="1"') and (b.XlCalc = ' calcMode="manual"'), 'the other settings are carried');
  Check(FormatByCode(40000, 'yyyy-mm-dd', color) = '2013-07-07', 'shown counting from 1904: ' + FormatByCode(40000, 'yyyy-mm-dd', color));
  Check(FormatByCode(1.5, '[h]:mm', color) = '36:00', 'elapsed time is not moved');
  Check(SerialToDate(0, y, m, d) and (y = 1904) and (m = 1) and (d = 1), 'day 0 is 1-Jan-1904');
  Check(DateToSerial(2013, 7, 7) = 40000, 'and back');
  { formulas }
  b[0].Put(10, 1, '=TEXT(A1;"d mmm yyyy")');
  b[0].Put(11, 1, '=YEAR(A1)');
  b[0].Put(12, 1, '=WEEKDAY(A1)');
  b[0].Put(13, 1, '=DATE(2013;7;7)');
  b[0].Put(14, 1, '=DATEVALUE("2013-07-07")');
  b[0].Put(15, 1, '=EDATE(A1;1)-A1');
  b[0].Put(16, 1, '=DATE(2013;7;7.0)+0');
  b[0].Put(17, 1, '=TODAY()');
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check(Shown(10) = '7 Jul 2013', 'TEXT: ' + Shown(10));
  Check((Shown(11) = '2013') and (Shown(12) = '1'), 'YEAR, WEEKDAY (a Sunday): ' + Shown(11) + ' ' + Shown(12));
  Check((Shown(13) = '40000') and (Shown(14) = '40000') and (Shown(15) = '31'), 'DATE, DATEVALUE, EDATE: ' + Shown(13) + ' ' + Shown(14) + ' ' + Shown(15));
  Check(StrToInt(Shown(17)) = Trunc(Date) - 1462, 'TODAY');
  calc.Free;
  { saved and read again, in both formats; the other workbook in front does not change what is written }
  for i := 0 to 1 do
  begin
    s := nil;
    if i = 0 then f := GetTempDir + 'mks-book.xlsx' else f := GetTempDir + 'mks-book.ods';
    with TWorkbook.Create do Free;
    if i = 0 then SaveXlsx(b, f) else SaveOds(b, f);
    b.Free;
    b := TWorkbook.Create; b.Add('x');
    if i = 0 then LoadXlsx(b, f, left) else LoadOds(b, f);
    Check(b.Date1904 and (b[0].Find(1, 1).Raw = '40000') and (b[0].Find(2, 1).Raw = '40000'), 'kept through a save, format ' + IntToStr(i));
  end;
  b.Free;
  b := TWorkbook.Create; b.Add('x');
  Check((not b.Date1904) and (FormatByCode(40000, 'yyyy-mm-dd', color) = '2009-07-06'), 'another workbook counts from 1900');
  b.Free;
  DeleteFile(f);
  WriteLn(checks - fails, '/', checks, ' checks passed');
  if fails > 0 then Halt(1);
end.
