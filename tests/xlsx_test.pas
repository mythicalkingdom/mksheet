{ SPDX-License-Identifier: GPL-3.0-or-later }
{ XLSX files: our own round trip, LibreOffice reading our file, and our reading of the files LibreOffice saves. }
program xlsx_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, Process, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uFnOpen, uStyles, uNumFmt, uOds, uXlsx;

var
  Fails, Total: Integer;

procedure Check(cond: Boolean; const what: string);
begin
  Inc(Total);
  if not cond then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

function Raw(sh: TSheet; r, c: Integer): string;
begin
  if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
end;

function Num(sh: TSheet; r, c: Integer): Double;
var
  cell: TCell;
  d: Double;
begin
  cell := sh.Find(r, c);
  if cell = nil then exit(-999999);
  if cell.Formula <> nil then
  begin
    if cell.Val.Kind <> vkNum then exit(-999998);
    exit(cell.Val.Num);
  end;
  if IsNumberLiteral(cell.Raw, d) then exit(d);
  Result := -999997;
end;

function RunTool(const exe: string; const args: array of string): Boolean;
var
  p: TProcess;
  i: Integer;
begin
  p := TProcess.Create(nil);
  try
    p.Executable := exe;
    for i := 0 to High(args) do p.Parameters.Add(args[i]);
    p.Options := [poWaitOnExit, poUsePipes];
    try
      p.Execute;
      Result := p.ExitStatus = 0;
    except
      Result := False;
    end;
  finally
    p.Free;
  end;
end;

var
  book, b2: TWorkbook;
  calc, calc2: TCalc;
  s1, s2, t1: TSheet;
  dir, f1, g: string;
  st, st2: TCellStyle;
  m: TMerge;
  r: Integer;
  lines, fields: TStringList;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;

  Check(OpenToExcelFormula('SUM(A1:B2;Sheet2.C3)') = 'SUM(A1:B2,Sheet2!C3)', 'to Excel: ' + OpenToExcelFormula('SUM(A1:B2;Sheet2.C3)'));
  Check(OpenToExcelFormula('''My costs''.A1+Data.A1*2') = '''My costs''!A1+Data!A1*2', 'to Excel, quoted: ' + OpenToExcelFormula('''My costs''.A1+Data.A1*2'));
  Check(OpenToExcelFormula('CONCATENATE("a;b.c";1.5)') = 'CONCATENATE("a;b.c",1.5)', 'to Excel, a string: ' + OpenToExcelFormula('CONCATENATE("a;b.c";1.5)'));
  Check(ExcelToOpenFormula('SUM(A1:B2,Sheet2!C3)') = 'SUM(A1:B2;Sheet2.C3)', 'from Excel');
  Check(ExcelToOpenFormula('''My costs''!A1:B3') = '''My costs''.A1:B3', 'from Excel, quoted');
  Check(ExcelToOpenFormula('STDEV.S(A1:A3)') = 'STDEV.S(A1:A3)', 'a function with a dot stays');

  dir := GetTempDir + 'mksheet-xlsx-test' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  book := TWorkbook.Create;
  s1 := book.Add('Data');
  s2 := book.Add('My costs');
  calc := TCalc.CreateBook(book);
  for r := 1 to 5 do s1.Put(r, 1, IntToStr(r * 10));
  s1.Put(1, 2, '''hello  world');
  s1.Put(2, 2, '''a & b <c> "q"');
  s1.Put(1, 3, '=SUM(A1:A5)');
  s1.Put(2, 3, '=A1*2+$A$2');
  s1.Put(3, 3, '=IF(A3>20;"big";"small")');
  s1.Put(4, 3, '=''My costs''.A1+Data.A1');
  s1.Put(5, 3, '=SUM(''My costs''.A1:B3)');
  s1.Put(6, 3, '=1/0');
  s1.Put(7, 3, '=A1>5');
  s1.Put(8, 3, '=VLOOKUP(30;A1:A5;1;0)');
  s1.Put(9, 3, '=ROUND(2.675;2)+50%');
  s1.Put(1000, 5, '5');
  s1.Put(1000, 8, '=E1000+1');
  s2.Put(1, 1, '7');
  s2.Put(2, 2, '8');
  s2.Put(3, 1, '=Data.A5-A1');
  st := DefaultCellStyle;
  st.FontName := 'Liberation Serif'; st.FontSize := 14; st.Bold := True; st.Italic := True; st.Underline := True;
  st.FontColor := $FF0000; st.BackColor := $FFFF00; st.HAlign := haCenter; st.VAlign := vaTop; st.Wrap := True;
  st.Borders[0].Kind := bkThin; st.Borders[0].Color := $0000FF; st.Borders[3].Kind := bkThick; st.Borders[2].Kind := bkDouble;
  s1.Layout.SetStyle(1, 2, st);
  st := DefaultCellStyle;
  st.NumFmt := '#,##0.00';
  s1.Layout.SetStyle(1, 1, st);
  st.NumFmt := '0.0%';
  s1.Layout.SetStyle(2, 1, st);
  st.NumFmt := 'yyyy-mm-dd';
  s1.Layout.SetStyle(3, 1, st);
  s1.Layout.SetColWidth(2, 100);
  s1.Layout.SetRowHeight(4, 30);
  s1.Layout.AddMerge(20, 1, 21, 3);
  s1.Put(20, 1, '''merged');
  s1.Layout.FreezeRows := 1;
  s1.Layout.FreezeCols := 2;
  calc.Recalc;
  f1 := dir + 'one.xlsx';
  SaveXlsx(book, f1);
  Check(FileExists(f1), 'written');

  b2 := TWorkbook.Create;
  b2.Add('x');
  calc2 := TCalc.CreateBook(b2);
  LoadXlsx(b2, f1);
  calc2.Recalc;
  t1 := b2[0];
  Check((b2.Count = 2) and (b2.Names[0] = 'Data') and (b2.Names[1] = 'My costs'), 'sheets');
  Check(Num(t1, 1, 3) = 150, 'sum');
  Check(Raw(t1, 4, 3) = '=''My costs''.A1+Data.A1', 'cross sheet text: ' + Raw(t1, 4, 3));
  Check(Raw(t1, 5, 3) = '=SUM(''My costs''.A1:B3)', 'range text: ' + Raw(t1, 5, 3));
  Check(Raw(t1, 9, 3) = '=ROUND(2.675;2)+50%', 'percent: ' + Raw(t1, 9, 3));
  Check(Raw(t1, 1, 2) = '''hello  world', 'text with two spaces');
  Check(Raw(t1, 2, 2) = '''a & b <c> "q"', 'text with markup');
  Check(Num(b2[1], 3, 1) = 43, 'second sheet formula');
  Check(Num(t1, 1000, 8) = 6, 'far cell');
  st2 := b2.Styles.Get(t1.Layout.StyleIndex(1, 2));
  Check((st2.FontName = 'Liberation Serif') and (st2.FontSize = 14) and st2.Bold and st2.Italic and st2.Underline, 'font');
  Check((st2.FontColor = $FF0000) and (st2.BackColor = $FFFF00) and (st2.HAlign = haCenter) and (st2.VAlign = vaTop) and st2.Wrap, 'colours and alignment');
  Check((st2.Borders[0].Kind = bkThin) and (st2.Borders[0].Color = $0000FF) and (st2.Borders[3].Kind = bkThick) and (st2.Borders[2].Kind = bkDouble), 'borders');
  Check((b2.Styles.Get(t1.Layout.StyleIndex(1, 1)).NumFmt = '#,##0.00') and (b2.Styles.Get(t1.Layout.StyleIndex(2, 1)).NumFmt = '0.0%') and
        (b2.Styles.Get(t1.Layout.StyleIndex(3, 1)).NumFmt = 'yyyy-mm-dd'), 'number formats');
  Check(Abs(t1.Layout.ColWidth(2) - 100) < 1, 'column width: ' + FloatToStr(t1.Layout.ColWidth(2)));
  Check(Abs(t1.Layout.RowHeight(4) - 30) < 0.01, 'row height');
  Check(t1.Layout.MergeAt(21, 2, m) and (m.R1 = 20) and (m.C2 = 3), 'merge');
  Check((t1.Layout.FreezeRows = 1) and (t1.Layout.FreezeCols = 2), 'frozen panes');
  calc2.Free;
  b2.Free;

  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,true,false,false,1', '--outdir', dir, f1]), 'LibreOffice converts our xlsx');
    if FileExists(dir + 'one-Data.csv') then g := dir + 'one-Data.csv' else g := dir + 'one.csv';
    lines := TStringList.Create;
    fields := TStringList.Create;
    try
      if FileExists(g) then
      begin
        lines.LoadFromFile(g);
        fields.Delimiter := ',';
        fields.StrictDelimiter := True;
        fields.DelimitedText := lines[0];
        Check(fields[0] = '10.00', 'LibreOffice shows A1 with its format: ' + fields[0]);
        Check(fields[2] = '150', 'LibreOffice calculates the sum: ' + fields[2]);
        fields.DelimitedText := lines[3];
        Check(fields[2] = '17', 'across sheets: ' + fields[2]);
        fields.DelimitedText := lines[4];
        Check(fields[2] = '58', 'a range on another sheet: ' + fields[2]);
        fields.DelimitedText := lines[2];
        Check(StringReplace(fields[2], '"', '', [rfReplaceAll]) = 'big', 'IF: ' + fields[2]);
        fields.DelimitedText := lines[5];
        Check(Pos('#DIV/0!', fields[2]) > 0, 'error: ' + fields[2]);
      end
      else
        Check(False, 'LibreOffice wrote the csv');
    finally
      fields.Free;
      lines.Free;
    end;
    { what LibreOffice saves as xlsx we read }
    g := dir + 'lo' + PathDelim;
    ForceDirectories(g);
    SheetDirectory := book;
    SaveOds(book, dir + 'two.ods');
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', g, dir + 'two.ods']), 'LibreOffice saves an xlsx');
    b2 := TWorkbook.Create;
    b2.Add('x');
    calc2 := TCalc.CreateBook(b2);
    if FileExists(g + 'two.xlsx') then
    begin
      LoadXlsx(b2, g + 'two.xlsx');
      calc2.Recalc;
      t1 := b2[0];
      Check(b2.Count = 2, 'its sheets');
      Check(Num(t1, 1, 3) = 150, 'its sum');
      Check(Raw(t1, 5, 3) = '=SUM(''My costs''.A1:B3)', 'its range: ' + Raw(t1, 5, 3));
      Check(Num(b2[1], 3, 1) = 43, 'its second sheet: ' + FloatToStr(Num(b2[1], 3, 1)) + ' ' + Raw(b2[1], 3, 1));
      Check(Raw(t1, 1, 2) = '''hello  world', 'its text: ' + Raw(t1, 1, 2));
      Check(Num(t1, 1000, 8) = 6, 'its far cell');
      st2 := b2.Styles.Get(t1.Layout.StyleIndex(1, 2));
      Check(st2.Bold and st2.Italic and (st2.FontColor = $FF0000) and (st2.BackColor = $FFFF00) and (st2.HAlign = haCenter), 'its style');
      Check(b2.Styles.Get(t1.Layout.StyleIndex(1, 1)).NumFmt = '#,##0.00', 'its number format: ' + b2.Styles.Get(t1.Layout.StyleIndex(1, 1)).NumFmt);
      Check(t1.Layout.MergeAt(21, 2, m), 'its merge');
      Check(Abs(t1.Layout.ColWidth(2) - 100) < 3, 'its column width: ' + FloatToStr(t1.Layout.ColWidth(2)));
    end
    else
      Check(False, 'LibreOffice wrote the xlsx');
    calc2.Free;
    b2.Free;
  end;
  { errors written in formulas, such as the table of a lookup on a deleted sheet }
  Check(ExcelToOpenFormula('VLOOKUP(A1,#REF!,2,0)') = 'VLOOKUP(A1;#REF!;2;0)', 'from Excel, #REF!: ' + ExcelToOpenFormula('VLOOKUP(A1,#REF!,2,0)'));
  Check(OpenToExcelFormula('IF(A1=#N/A;#DIV/0!;1)') = 'IF(A1=#N/A,#DIV/0!,1)', 'to Excel, errors');
  b2 := TWorkbook.Create;
  s1 := b2.Add('Errors');
  s1.Put(1, 1, '=VLOOKUP(B1;#REF!;2;0)');
  s1.Put(2, 1, '=#N/A');
  s1.Put(3, 1, '=ISERROR(#DIV/0!)');
  for r := 0 to High(ErrorNames) do
  begin
    s1.Put(4, 1, '=ISERROR(' + ErrorNames[r] + ')');
    Check(s1.Find(4, 1).Formula <> nil, 'read: ' + ErrorNames[r]);
  end;
  Check((s1.Find(1, 1).Formula <> nil) and (s1.Find(2, 1).Formula <> nil) and (s1.Find(3, 1).Formula <> nil), 'formulas with errors in them are read');
  SaveXlsx(b2, dir + 'err.xlsx');
  SaveOds(b2, dir + 'err.ods');
  b2.Free;
  for r := 0 to 1 do
  begin
    b2 := TWorkbook.Create;
    b2.Add('x');
    calc2 := TCalc.CreateBook(b2);
    if r = 0 then LoadXlsx(b2, dir + 'err.xlsx') else LoadOds(b2, dir + 'err.ods');
    calc2.Recalc;
    Check(Raw(b2[0], 1, 1) = '=VLOOKUP(B1;#REF!;2;0)', 'kept through a save: ' + Raw(b2[0], 1, 1));
    Check(Raw(b2[0], 2, 1) = '=#N/A', 'and #N/A: ' + Raw(b2[0], 2, 1));
    calc2.Free;
    b2.Free;
  end;
  { hidden sheets, print areas and print titles come back from both kinds of file; they move with the rows }
  b2 := TWorkbook.Create;
  s1 := b2.Add('Seen');
  s2 := b2.Add('Not ''this'' one');
  s1.Put(1, 1, '1');
  s2.Put(1, 1, '2');
  b2.Add('Never').Put(1, 1, '3');
  b2[1].Layout.Visibility := svHidden;
  b2[2].Layout.Visibility := svVeryHidden;
  SetLength(s2.Layout.PrintAreas, 2);
  s2.Layout.PrintAreas[0].R1 := 1; s2.Layout.PrintAreas[0].C1 := 1; s2.Layout.PrintAreas[0].R2 := 9; s2.Layout.PrintAreas[0].C2 := 3;
  s2.Layout.PrintAreas[1].R1 := 12; s2.Layout.PrintAreas[1].C1 := 2; s2.Layout.PrintAreas[1].R2 := 15; s2.Layout.PrintAreas[1].C2 := 4;
  s2.Layout.TitleRow1 := 1; s2.Layout.TitleRow2 := 2; s2.Layout.TitleCol1 := 1; s2.Layout.TitleCol2 := 1;
  SaveXlsx(b2, dir + 'hid.xlsx');
  SaveOds(b2, dir + 'hid.ods');
  b2.Free;
  for r := 0 to 1 do
  begin
    b2 := TWorkbook.Create;
    b2.Add('x');
    if r = 0 then LoadXlsx(b2, dir + 'hid.xlsx') else LoadOds(b2, dir + 'hid.ods');
    Check((b2[0].Layout.Visibility = svShown) and (b2[1].Layout.Visibility = svHidden) and (b2[2].Layout.Visibility = svVeryHidden), 'hidden sheets stay hidden');
    s2 := b2[1];
    Check((Length(s2.Layout.PrintAreas) = 2) and (s2.Layout.PrintAreas[0].R2 = 9) and (s2.Layout.PrintAreas[0].C2 = 3) and (s2.Layout.PrintAreas[1].R1 = 12), 'print areas');
    Check((s2.Layout.TitleRow1 = 1) and (s2.Layout.TitleRow2 = 2) and (s2.Layout.TitleCol1 = 1) and (s2.Layout.TitleCol2 = 1), 'print titles');
    Check((Length(b2[0].Layout.PrintAreas) = 0) and (b2[0].Layout.TitleRow1 = 0), 'and none where there were none');
    b2.Free;
  end;
  b2 := TWorkbook.Create;
  s1 := b2.Add('One');
  SetLength(s1.Layout.PrintAreas, 1);
  s1.Layout.PrintAreas[0].R1 := 3; s1.Layout.PrintAreas[0].C1 := 1; s1.Layout.PrintAreas[0].R2 := 9; s1.Layout.PrintAreas[0].C2 := 3;
  s1.Layout.TitleRow1 := 2; s1.Layout.TitleRow2 := 2;
  s1.Layout.InsertLines(True, 1, 2);
  Check((s1.Layout.PrintAreas[0].R1 = 5) and (s1.Layout.PrintAreas[0].R2 = 11) and (s1.Layout.TitleRow1 = 4), 'they move down with inserted rows');
  s1.Layout.DeleteLines(True, 4, 6);
  Check((s1.Layout.PrintAreas[0].R1 = 4) and (s1.Layout.PrintAreas[0].R2 = 8) and (s1.Layout.TitleRow1 = 0), 'and shrink or go with deleted ones');
  b2.Free;
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
