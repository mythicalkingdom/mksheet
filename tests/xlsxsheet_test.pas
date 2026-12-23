program xlsxsheet_test;
{ comments, hidden rows and columns and AutoFilter through .xlsx }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uSheet, uWorkbook, uStyles, uOds, uXlsx, uFilter, uChart, uLimits, uFormula;
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

procedure Verify(const name, what: string);
var
  b: TWorkbook;
  lay: TSheetLayout;
  left: TStringList;
begin
  b := TWorkbook.Create; b.Add('x');
  left := TStringList.Create;
  if ExtractFileExt(name) = '.ods' then LoadOds(b, name) else LoadXlsx(b, name, left);
  lay := b[0].Layout;
  Check((lay.NoteCount = 2) and (lay.NoteAt(2, 1) = 'A note'#10'on two <lines> & more') and (lay.NoteAt(9, 4) = 'far one'),
    what + ': comments ' + IntToStr(lay.NoteCount) + ' [' + lay.NoteAt(2, 1) + ']');
  Check(lay.RowHidden(8) and lay.RowHidden(12) and not lay.RowHidden(2), what + ': hidden rows');
  Check(lay.ColHidden(6) and lay.ColHidden(9) and not lay.ColHidden(1), what + ': hidden columns');
  Check((lay.AutoR1 = 1) and (lay.AutoC2 = 2) and (lay.AutoR2 = 5), what + ': the filter range');
  if ExtractFileExt(name) <> '.ods' then
  begin
    Check((lay.AutoCrit(1) >= 0) and (lay.AutoVals[lay.AutoCrit(1)] = 'pear') and lay.RowHidden(3) and not lay.RowHidden(4), what + ': the chosen value');
    Check(left.Count = 0, what + ': nothing left out: ' + left.CommaText);
  end;
  Check(b[1].Layout.NoteAt(1, 1) = 'second sheet', what + ': a comment on the second sheet');
  left.Free;
  b.Free;
end;

var
  b: TWorkbook;
  s: TSheet;
  i: Integer;
  lo, out_: string;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxsheet' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  b := TWorkbook.Create;
  s := b.Add('One');
  s.Put(1, 1, '''Fruit'); s.Put(1, 2, '''Qty');
  for i := 2 to 5 do begin if Odd(i) then s.Put(i, 1, '''apple') else s.Put(i, 1, '''pear'); s.Put(i, 2, IntToStr(i)); end;
  s.Layout.AutoR1 := 1; s.Layout.AutoC1 := 1; s.Layout.AutoR2 := 5; s.Layout.AutoC2 := 2;
  s.Layout.SetAutoCrit(1, 'pear', True);
  ApplyAutoFilter(s);
  s.Layout.SetNote(2, 1, 'A note'#10'on two <lines> & more');
  s.Layout.SetNote(9, 4, 'far one');
  s.Layout.SetRowHidden(8, True); s.Layout.SetRowHidden(12, True);
  s.Layout.SetColHidden(6, True); s.Layout.SetColWidth(9, 100); s.Layout.SetColHidden(9, True);
  s := b.Add('Two');
  s.Layout.SetNote(1, 1, 'second sheet');
  SaveXlsx(b, dir + 's.xlsx');
  Verify(dir + 's.xlsx', 'our xlsx');
  if ParamCount > 1 then Verify(ParamStr(2), 'the other program''s copy');
  if FileExists('/usr/bin/soffice') then
  begin
    lo := dir + 'lo' + PathDelim;
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', lo, dir + 's.xlsx'], out_), 'LibreOffice opens it');
    Verify(lo + 's.ods', 'as LibreOffice reads it');
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', lo, lo + 's.ods'], out_), 'and writes an xlsx');
    Verify(lo + 's.xlsx', 'LibreOffice''s xlsx');
  end;
  b.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
