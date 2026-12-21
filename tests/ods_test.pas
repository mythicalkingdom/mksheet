{ SPDX-License-Identifier: GPL-3.0-or-later }
{ ODS files: our own round trip and, when LibreOffice is installed, its reading of our file. }
program ods_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, Process, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uOds;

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

var
  book, b2: TWorkbook;
  calc, calc2: TCalc;
  s1, s2: TSheet;
  dir, f1, f2, csv: string;
  out: string;
  lines: TStringList;
  i, r: Integer;
  fields: TStringList;
  x: Double;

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

begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  dir := GetTempDir + 'mksheet-ods-test' + IntToStr(GetProcessID) + PathDelim;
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
  s1.Put(10, 3, '=CONCATENATE(B1;"|";A2)');
  s1.Put(11, 3, '=MEDIAN(A1:A5)*LEN(B1)');
  s1.Put(1000, 5, '5');              { a gap of rows }
  s1.Put(1000, 8, '=E1000+1');       { and of columns }
  s2.Put(1, 1, '7');
  s2.Put(2, 2, '8');
  s2.Put(3, 1, '=Data.A5-A1');
  calc.Recalc;

  f1 := dir + 'one.ods';
  SaveOds(book, f1);
  Check(FileExists(f1), 'the file is written');

  { our own round trip }
  b2 := TWorkbook.Create;
  b2.Add('x');
  calc2 := TCalc.CreateBook(b2);
  LoadOds(b2, f1);
  calc2.Recalc;
  Check((b2.Count = 2) and (b2.Names[0] = 'Data') and (b2.Names[1] = 'My costs'), 'the sheets and their names');
  Check(Raw(b2[0], 1, 1) = '10', 'a number');
  Check(Raw(b2[0], 1, 2) = '''hello  world', 'text with two spaces: ' + Raw(b2[0], 1, 2));
  Check(Raw(b2[0], 2, 2) = '''a & b <c> "q"', 'text with markup characters: ' + Raw(b2[0], 2, 2));
  Check(Raw(b2[0], 4, 3) = '=''My costs''.A1+Data.A1', 'a formula across sheets: ' + Raw(b2[0], 4, 3));
  Check(Raw(b2[0], 5, 3) = '=SUM(''My costs''.A1:B3)', 'a range across sheets: ' + Raw(b2[0], 5, 3));
  Check(Raw(b2[0], 9, 3) = '=ROUND(2.675;2)+50%', 'a formula with percent: ' + Raw(b2[0], 9, 3));
  Check(Num(b2[0], 1, 3) = 150, 'a sum');
  Check(Num(b2[1], 3, 1) = 43, 'a formula on the second sheet');
  Check(Num(b2[0], 1000, 8) = 6, 'cells after a gap');
  for i := 1 to 11 do
    if Raw(book[0], i, 3) <> '' then Check(Raw(b2[0], i, 3) = Raw(book[0], i, 3), 'formula ' + IntToStr(i) + ': ' + Raw(b2[0], i, 3));
  calc2.Free;
  b2.Free;

  { LibreOffice reads the file: the numbers it calculates are ours }
  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,1', '--outdir', dir, f1]),
          'LibreOffice converts the file');
    csv := dir + 'one-Data.csv';
    if not FileExists(csv) then csv := dir + 'one.csv';
    Check(FileExists(csv), 'LibreOffice wrote the csv');
    if FileExists(csv) then
    begin
      lines := TStringList.Create;
      fields := TStringList.Create;
      try
        lines.LoadFromFile(csv);
        fields.Delimiter := ',';
        fields.StrictDelimiter := True;
        fields.DelimitedText := lines[0];
        Check(fields.Count >= 3, 'the first row has cells: ' + lines[0]);
        Check(Trim(fields[0]) = '10', 'LibreOffice sees A1 = 10');
        { C column of the rows 1..11 }
        for i := 1 to 11 do
        begin
          fields.DelimitedText := lines[i - 1];
          if (i <= 2) or (i = 4) or (i = 5) or (i = 9) or (i = 11) then
          begin
            x := StrToFloatDef(StringReplace(StringReplace(fields[2], '"', '', [rfReplaceAll]), '%', '', []), -12345, DefaultFormatSettings);
            if Pos('%', fields[2]) > 0 then x := x / 100;       { LibreOffice shows a formula with % as a percentage }
            Check(Abs(x - Num(s1, i, 3)) < 1e-6 * (1 + Abs(x)), 'LibreOffice and we agree on C' + IntToStr(i) + ': ' + fields[2] + ' / ' + FloatToStr(Num(s1, i, 3)));
          end;
        end;
        fields.DelimitedText := lines[2];
        Check(StringReplace(fields[2], '"', '', [rfReplaceAll]) = 'big', 'LibreOffice: IF gives text: ' + fields[2]);
        fields.DelimitedText := lines[5];
        Check(Pos('#DIV/0!', fields[2]) > 0, 'LibreOffice: division by zero: ' + fields[2]);
        fields.DelimitedText := lines[6];
        Check(UpperCase(StringReplace(fields[2], '"', '', [rfReplaceAll])) = 'TRUE', 'LibreOffice: a truth value: ' + fields[2]);
      finally
        fields.Free;
        lines.Free;
      end;
    end;

    { and what LibreOffice saves we read }
    f2 := dir + 'out' + PathDelim;
    ForceDirectories(f2);
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', f2, f1]), 'LibreOffice saves it again');
    if FileExists(f2 + 'one.ods') then
    begin
      b2 := TWorkbook.Create;
      b2.Add('x');
      calc2 := TCalc.CreateBook(b2);
      LoadOds(b2, f2 + 'one.ods');
      calc2.Recalc;
      Check(b2.Count = 2, 'the sheets of the file LibreOffice saved');
      Check(Num(b2[0], 1, 3) = 150, 'its sum');
      Check(Raw(b2[0], 5, 3) = '=SUM(''My costs''.A1:B3)', 'its cross sheet range: ' + Raw(b2[0], 5, 3));
      Check(Num(b2[1], 3, 1) = 43, 'its second sheet');
      Check(Raw(b2[0], 1, 2) = '''hello  world', 'its text: ' + Raw(b2[0], 1, 2));
      Check(Num(b2[0], 1000, 8) = 6, 'its cells after a gap');
      calc2.Free;
      b2.Free;
    end
    else
      Check(False, 'the file LibreOffice saved is there');
  end
  else
    WriteLn('(LibreOffice is not installed: its part is skipped)');

  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
