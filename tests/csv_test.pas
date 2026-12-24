{ SPDX-License-Identifier: GPL-3.0-or-later }
program csv_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uOds, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uCsv;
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
  book: TWorkbook;
  dir: string;
  f: TStringList;
  sh: TSheet;
  calc: TCalc;
  opt: TCsvOptions;
  rows: TList;
  i, r: Integer;
  fmt, s: string;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  Check(GuessDelimiter('a;b;c'#10'1;2;3'#10) = ';', 'semicolon');
  Check(GuessDelimiter('a'#9'b'#10'1'#9'2'#10) = #9, 'tab');
  Check(GuessDelimiter('a,b,c'#10'1,2,3'#10) = ',', 'comma');
  Check(GuessDelimiter('"a,b";c'#10'1;2'#10) = ';', 'a comma inside quotes does not count');
  Check(GuessDelimiter('hello') = ',', 'one word');

  rows := TList.Create;
  ParseCsv('a,"b,c","say ""hi""",'#13#10'"line'#10'two",x'#10#10'last', ',', '"', rows);
  Check(rows.Count = 4, 'four rows: ' + IntToStr(rows.Count));
  Check((TStringList(rows[0]).Count = 4) and (TStringList(rows[0])[1] = 'b,c') and (TStringList(rows[0])[2] = 'say "hi"') and (TStringList(rows[0])[3] = ''), 'quotes');
  Check(TStringList(rows[1])[0] = 'line'#10'two', 'a line break in quotes');
  Check((TStringList(rows[2]).Count = 1) and (TStringList(rows[2])[0] = ''), 'an empty line is a row with an empty field');
  Check(TStringList(rows[3])[0] = 'last', 'no final newline');
  for i := 0 to rows.Count - 1 do TObject(rows[i]).Free;
  rows.Free;

  Check((EntryToRaw('1,234.5', True, True, fmt) = '1234.5') and (fmt = '#,##0.00'), 'thousands');
  Check((EntryToRaw('$1,200', True, True, fmt) = '1200') and (fmt = '$#,##0'), 'money');
  Check((EntryToRaw('-$5.50', True, True, fmt) = '-5.5') and (fmt = '$#,##0.00'), 'negative money');
  Check((EntryToRaw('(25)', True, True, fmt) = '-25') and (fmt = ''), 'brackets mean negative');
  Check((EntryToRaw('3/4/2026', True, True, fmt) = '46085') and (fmt = 'm/d/yyyy'), 'month/day/year');
  Check((EntryToRaw('3/4/26', True, True, fmt) = '46085') and (fmt = 'm/d/yyyy'), 'two-figure year');
  Check((EntryToRaw('March 4, 2026', True, True, fmt) = '46085') and (fmt = 'd-mmm-yy'), 'month by name');
  Check((EntryToRaw('4-Mar-2026', True, True, fmt) = '46085') and (fmt = 'd-mmm-yy'), 'day-month-year');
  Check((EntryToRaw('Mar-26', True, True, fmt) = '46082') and (fmt = 'mmm-yy'), 'month and year');
  Check(EntryToRaw('1,23', True, True, fmt) = '''1,23', '1,23 stays text');
  Check(EntryToRaw('1,2345', True, True, fmt) = '''1,2345', '1,2345 stays text');
  Check(EntryToRaw('2/30/2026', True, True, fmt) = '''2/30/2026', '2/30/2026 stays text');
  Check(EntryToRaw('1/2', True, True, fmt) = '''1/2', '1/2 stays text');
  Check(EntryToRaw('Marble 4', True, True, fmt) = '''Marble 4', 'Marble 4 stays text');
  Check(EntryToRaw('007', True, True, fmt) = '''007', '007 stays text');
  Check(EntryToRaw('42', True, True, fmt) = '42', 'number');
  Check(EntryToRaw('-3.5', True, True, fmt) = '-3.5', 'negative number');
  Check(EntryToRaw('007', True, True, fmt) = '''007', 'leading zeros stay text');
  Check(EntryToRaw('1.5e3', True, True, fmt) = '1500', 'exponent');
  Check((EntryToRaw('12%', True, True, fmt) = '0.12') and (fmt = '0%'), 'percent');
  Check((EntryToRaw('2020-05-17', True, True, fmt) = '43968') and (fmt = 'yyyy-mm-dd'), 'a date: ' + EntryToRaw('2020-05-17', True, True, fmt));
  Check((EntryToRaw('13:30', True, True, fmt) = '0.5625') and (fmt = 'hh:mm:ss'), 'a time');
  Check(EntryToRaw('true', True, True, fmt) = '=TRUE()', 'truth value');
  Check(EntryToRaw('=A1+1', True, True, fmt) = '=A1+1', 'formula');
  Check(EntryToRaw('=A1+1', True, False, fmt) = '''=A1+1', 'formula text when formulas are off');
  Check(EntryToRaw('hello', True, True, fmt) = '''hello', 'text');
  Check(EntryToRaw('42', False, True, fmt) = '''42', 'numbers off');
  Check(EntryToRaw('''42', True, True, fmt) = '''42', 'forced text');
  Check(EntryToRaw('', True, True, fmt) = '', 'empty');

  sh := TSheet.Create;
  calc := TCalc.Create(sh);
  opt := DefaultCsvOptions;
  opt.Formulas := True;
  Check(LoadCsvText(sh, 'name;qty;price'#10'apple;3;1.5'#10'"pear;x";2;2,5'#10'sum;=B2+B3;'#10, opt) = 11, 'cells loaded');
  calc.Recalc;
  Check(Raw(sh, 1, 1) = '''name', 'header text');
  Check(Raw(sh, 2, 2) = '3', 'number');
  Check(Raw(sh, 3, 1) = '''pear;x', 'quoted field with the delimiter');
  Check(Raw(sh, 3, 3) = '''2,5', 'a decimal comma stays text');
  Check(sh.Find(4, 2).Val.Num = 5, 'formula');
  s := SheetToCsv(sh, ',', False);
  Check(s = 'name,qty,price'#10'apple,3,1.5'#10'pear;x,2,"2,5"'#10'sum,5,'#10, 'saved: ' + s);
  sh.Put(5, 1, '''he said "hi"');
  sh.Put(5, 2, '''  padded');
  sh.Put(6, 1, '0.256');
  Check(Pos('"he said ""hi"""', SheetToCsv(sh, ',', False)) > 0, 'quotes are doubled');
  Check(Pos('"  padded"', SheetToCsv(sh, ',', False)) > 0, 'leading spaces are quoted');

  { formats in the text }
  sh.Put(6, 1, '0.256');
  sh.Layout.SetStyle(6, 1, DefaultCellStyle);
  opt := DefaultCsvOptions;
  PasteText(sh, 10, 1, '12%'#9'2020-05-17'#10'1234.5'#9'x', opt);
  Check(CellText(sh, 10, 1, True) = '12%', 'pasted percent shown: ' + CellText(sh, 10, 1, True));
  Check(CellText(sh, 10, 1, False) = '0.12', 'and as a value');
  Check(CellText(sh, 10, 2, True) = '2020-05-17', 'pasted date shown');
  Check(CellText(sh, 11, 1, True) = '1234.5', 'a number');
  Check(RangeToCsv(sh, 10, 1, 11, 2, #9, True) = '12%'#9'2020-05-17'#10'1234.5'#9'x'#10, 'the same text back');
  calc.Free;
  sh.Free;

  { LibreOffice reads the same text the same way }
  if FileExists('/usr/bin/soffice') then
  begin
    dir := GetTempDir + 'mksheet-csv-test' + IntToStr(GetProcessID) + PathDelim;
    ForceDirectories(dir);
    f := TStringList.Create;
    f.Text := 'a,"b,c",1.5,12%,2020-05-17'#10'"x""y",hello,-4,1234.5,13:30';
    f.SaveToFile(dir + 't.csv');
    f.Free;
    Check(RunTool('/usr/bin/soffice', ['--headless', '--infilter=Text - txt - csv (StarCalc):44,34,76,1', '--convert-to', 'ods', '--outdir', dir + 'o', dir + 't.csv']), 'LibreOffice reads the csv');
    book := TWorkbook.Create;
    book.Add('x');
    calc := TCalc.CreateBook(book);
    if FileExists(dir + 'o' + PathDelim + 't.ods') then
    begin
      LoadOds(book, dir + 'o' + PathDelim + 't.ods');
      sh := TSheet.Create;
      PasteText(sh, 1, 1, 'a,"b,c",1.5,12%,2020-05-17'#10'"x""y",hello,-4,1234.5,13:30', DefaultCsvOptions);
      for i := 1 to 2 do
        for r := 1 to 5 do
          Check(Raw(sh, i, r) = Raw(book[0], i, r), 'cell ' + IntToStr(i) + ',' + IntToStr(r) + ': we read [' + Raw(sh, i, r) + '], LibreOffice [' + Raw(book[0], i, r) + ']');
      sh.Free;
    end
    else
      Check(False, 'LibreOffice wrote the file');
    calc.Free;
    book.Free;
  end;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
