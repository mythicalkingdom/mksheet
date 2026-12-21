{ SPDX-License-Identifier: GPL-3.0-or-later }
{ ODS files: our own round trip and, when LibreOffice is installed, its reading of our file. }
program ods_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, Process, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uOds, uStyles, uNumFmt, uCondFmt, uValidate;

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

{ looks: styles, formats, widths, heights, merged cells; number formats against what LibreOffice shows }
procedure NameAndFreezeTests(const dir: string);
var
  bk, b2: TWorkbook;
  calc, calc2: TCalc;
  sh: TSheet;
  g: TRange;
  lines: TStringList;
  f: string;
begin
  bk := TWorkbook.Create;
  sh := bk.Add('Costs');
  bk.Add('My other');
  calc := TCalc.CreateBook(bk);
  sh.Put(1, 1, '10'); sh.Put(2, 1, '20'); sh.Put(3, 1, '30');
  sh.SetName('Prices', NormRange(1, 1, 3, 1));
  sh.SetName('Corner', NormRange(2, 2, 2, 2));
  sh.Put(1, 3, '=SUM(Prices)');
  sh.Layout.FreezeRows := 2;
  sh.Layout.FreezeCols := 1;
  bk[1].Layout.FreezeRows := 1;
  calc.Recalc;
  f := dir + 'names.ods';
  SaveOds(bk, f);
  b2 := TWorkbook.Create;
  b2.Add('x');
  calc2 := TCalc.CreateBook(b2);
  LoadOds(b2, f);
  calc2.Recalc;
  Check(b2[0].FindName('Prices', g) and (g.R1 = 1) and (g.R2 = 3) and (g.C1 = 1) and (g.C2 = 1), 'a name comes back');
  Check(b2[0].FindName('Corner', g) and (g.R1 = 2) and (g.C1 = 2), 'a one cell name');
  Check(Num(b2[0], 1, 3) = 60, 'the formula with the name');
  Check((b2[0].Layout.FreezeRows = 2) and (b2[0].Layout.FreezeCols = 1) and (b2[1].Layout.FreezeRows = 1) and (b2[1].Layout.FreezeCols = 0), 'frozen panes come back');
  calc2.Free;
  b2.Free;
  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,true,false,false,1', '--outdir', dir, f]), 'LibreOffice reads the names file');
    lines := TStringList.Create;
    try
      if FileExists(dir + 'names-Costs.csv') then lines.LoadFromFile(dir + 'names-Costs.csv')
      else if FileExists(dir + 'names.csv') then lines.LoadFromFile(dir + 'names.csv');
      Check((lines.Count > 0) and (Pos('60', lines[0]) > 0), 'LibreOffice resolves the name: ' + lines.Text);
    finally
      lines.Free;
    end;
    { and LibreOffice keeps the names when it saves again }
    ForceDirectories(dir + 'again');
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'again', f]), 'LibreOffice saves it again');
    b2 := TWorkbook.Create;
    b2.Add('x');
    calc2 := TCalc.CreateBook(b2);
    if FileExists(dir + 'again' + PathDelim + 'names.ods') then
    begin
      LoadOds(b2, dir + 'again' + PathDelim + 'names.ods');
      calc2.Recalc;
      Check(b2[0].FindName('Prices', g) and (g.R2 = 3), 'its name: ' + IntToStr(b2[0].NameCount));
      { headless LibreOffice has no view, so it writes no view settings: the frozen panes cannot be checked this way }
    end
    else
      Check(False, 'LibreOffice wrote the file again');
    calc2.Free;
    b2.Free;
  end;
  calc.Free;
  bk.Free;
end;

procedure StyleTests(const dir: string);
const
  Codes: array[0..15] of string = ('0.00', '#,##0', '0%', '0.0%', '000', '#,##0.00', '0.00E+00', '"Total: "0.0',
    'yyyy-mm-dd', 'dd/mm/yyyy', 'd mmm yyyy', 'dddd, mmmm d, yyyy', 'hh:mm:ss', 'h:mm AM/PM', 'yyyy-mm-dd hh:mm', '0.0#');
  Vals: array[0..15] of Double = (1234.5678, 1234567.891, 0.456, 0.4567, 7, -1234.5, 12345.678, 12.34,
    36526, 44000.5, 45000, 45123, 0.75, 0.75, 44000.5, 3.14159);
var
  bk, b2: TWorkbook;
  calc, calc2: TCalc;
  sh, sh2: TSheet;
  st, s2: TCellStyle;
  i: Integer;
  f, g, csv, col: string;
  lines: TStringList;
  fields: TStringList;
  m: TMerge;
  q: TCondRule;
  vq: TValRule;
  want, got: string;
begin
  bk := TWorkbook.Create;
  sh := bk.Add('Looks');
  calc := TCalc.CreateBook(bk);
  for i := 0 to High(Codes) do
  begin
    sh.Put(i + 1, 1, FloatToStr(Vals[i], DefaultFormatSettings));
    st := DefaultCellStyle;
    st.NumFmt := Codes[i];
    sh.Layout.SetStyle(i + 1, 1, st);
  end;
  st := DefaultCellStyle;
  st.FontName := 'Liberation Serif'; st.FontSize := 14; st.Bold := True; st.Italic := True; st.Underline := True; st.Strike := True;
  st.FontColor := $FF0000; st.BackColor := $FFFF00; st.HAlign := haCenter; st.VAlign := vaTop; st.Wrap := True; st.Indent := 0;
  st.Borders[0].Kind := bkThin; st.Borders[0].Color := $0000FF;
  st.Borders[3].Kind := bkThick; st.Borders[3].Color := -1;
  st.Borders[2].Kind := bkDouble; st.Borders[2].Color := $00FF00;
  sh.Put(20, 2, '''styled');
  sh.Layout.SetStyle(20, 2, st);
  sh.Layout.SetStyle(22, 4, st);                         { a style on an empty cell }
  sh.Layout.SetColWidth(2, 100);
  sh.Layout.SetColWidth(3, 100);
  sh.Layout.SetColWidth(5, 30.5);
  sh.Layout.SetRowHeight(20, 40);
  sh.Layout.SetRowHeight(30, 25);                        { a row with a height only }
  with sh.Layout do
  begin
    AddCond(NewCondRule(NormRange(1, 1, 10, 1), 4, '5', ''));
    SetCond(0, Cond(0));
  end;
  q := sh.Layout.Cond(0); q.BackColor := $FFC7CE; q.FontColor := $9C0006; q.Bold := True; sh.Layout.SetCond(0, q);
  q := NewCondRule(NormRange(1, 2, 3, 2), 10, '1', '9'); q.BackColor := $C6EFCE; sh.Layout.AddCond(q);
  q := NewCondRule(NormRange(5, 2, 8, 2), 2, 'foo', ''); q.Italic := True; q.FontColor := $0000FF; sh.Layout.AddCond(q);
  q := NewCondRule(NormRange(1, 3, 4, 3), 8, '', ''); q.BackColor := $FFFF00; sh.Layout.AddCond(q);
  q := NewCondRule(NormRange(1, 4, 4, 4), 0, 'abc', ''); q.Underline := True; sh.Layout.AddCond(q);
  sh.Layout.AutoR1 := 3; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 20; sh.Layout.AutoC2 := 4;
  sh.Layout.AddVal(NewValRule(NormRange(2, 6, 4, 6), 0, 0, '1', '10'));
  vq := NewValRule(NormRange(2, 7, 3, 8), 2, 0, 'red,green,blue', ''); vq.Style := 1; vq.Title := 'Colour'; vq.Msg := 'Pick one'; vq.AllowBlank := False;
  sh.Layout.AddVal(vq);
  sh.Layout.AddVal(NewValRule(NormRange(2, 9, 2, 9), 3, 7, '5', ''));
  sh.Layout.AddVal(NewValRule(NormRange(2, 10, 5, 10), 1, 4, '1.5', ''));
  sh.Layout.AddVal(NewValRule(NormRange(2, 11, 3, 11), 2, 0, 'A1:A3', ''));
  sh.Layout.SetNote(2, 2, 'first line' + #10 + 'second');
  sh.Layout.SetNote(30, 5, 'a note on an empty cell');
  sh.Layout.SetRowHidden(40, True);
  sh.Layout.SetRowHidden(41, True);
  sh.Layout.SetColHidden(3, True);
  sh.Layout.SetColHidden(7, True);
  sh.Put(25, 1, '''merged');
  Check(sh.Layout.AddMerge(25, 1, 26, 3), 'a merge');
  Check(not sh.Layout.AddMerge(26, 3, 27, 4), 'a merge that overlaps');
  calc.Recalc;
  f := dir + 'looks.ods';
  SaveOds(bk, f);

  b2 := TWorkbook.Create;
  b2.Add('x');
  calc2 := TCalc.CreateBook(b2);
  LoadOds(b2, f);
  sh2 := b2[0];
  for i := 0 to High(Codes) do
    Check(b2.Styles.Get(sh2.Layout.StyleIndex(i + 1, 1)).NumFmt = Codes[i],
          'number format ' + Codes[i] + ' comes back as ' + b2.Styles.Get(sh2.Layout.StyleIndex(i + 1, 1)).NumFmt);
  s2 := b2.Styles.Get(sh2.Layout.StyleIndex(20, 2));
  Check((s2.FontName = 'Liberation Serif') and (s2.FontSize = 14) and s2.Bold and s2.Italic and s2.Underline and s2.Strike, 'font');
  Check((s2.FontColor = $FF0000) and (s2.BackColor = $FFFF00), 'colours');
  Check((s2.HAlign = haCenter) and (s2.VAlign = vaTop) and s2.Wrap, 'alignment');
  Check((s2.Borders[0].Kind = bkThin) and (s2.Borders[0].Color = $0000FF) and (s2.Borders[3].Kind = bkThick) and (s2.Borders[2].Kind = bkDouble), 'borders');
  Check(sh2.Layout.StyleIndex(22, 4) = sh2.Layout.StyleIndex(20, 2), 'a style on an empty cell');
  Check((Abs(sh2.Layout.ColWidth(2) - 100) < 0.01) and (Abs(sh2.Layout.ColWidth(5) - 30.5) < 0.01) and not sh2.Layout.ColWidthIsSet(4), 'column widths');
  Check((Abs(sh2.Layout.RowHeight(20) - 40) < 0.01) and (Abs(sh2.Layout.RowHeight(30) - 25) < 0.01), 'row heights');
  Check(sh2.Layout.AutoOn and (sh2.Layout.AutoR1 = 3) and (sh2.Layout.AutoR2 = 20) and (sh2.Layout.AutoC2 = 4), 'the AutoFilter range comes back');
  Check(sh2.Layout.ValCount = 5, 'validation rules come back: ' + IntToStr(sh2.Layout.ValCount));
  if sh2.Layout.ValCount = 5 then
  begin
    vq := sh2.Layout.Val(0);
    Check((vq.R1 = 2) and (vq.R2 = 4) and (vq.C1 = 6) and (vq.Kind = 0) and (vq.Op = 0) and (vq.V1 = '1') and (vq.V2 = '10') and vq.AllowBlank, 'a whole number between');
    vq := sh2.Layout.Val(1);
    Check((vq.R1 = 2) and (vq.R2 = 3) and (vq.C1 = 7) and (vq.C2 = 8) and (vq.Kind = 2) and (vq.V1 = 'red,green,blue') and (vq.Style = 1) and
      (vq.Title = 'Colour') and (vq.Msg = 'Pick one') and not vq.AllowBlank, 'a list over a block with its message');
    Check((sh2.Layout.Val(2).Kind = 3) and (sh2.Layout.Val(2).Op = 7) and (sh2.Layout.Val(2).V1 = '5'), 'text length');
    Check((sh2.Layout.Val(3).Kind = 1) and (sh2.Layout.Val(3).Op = 4) and (sh2.Layout.Val(3).R2 = 5), 'decimal greater than');
    Check((sh2.Layout.Val(4).Kind = 2) and (sh2.Layout.Val(4).V1 = 'A1:A3'), 'a list from cells');
  end;
  Check(sh2.Layout.NoteAt(2, 2) = 'first line' + #10 + 'second', 'a note with two lines');
  Check(sh2.Layout.NoteAt(30, 5) = 'a note on an empty cell', 'a note on an empty cell');
  Check(sh2.Layout.CondCount = 5, 'conditional formats come back: ' + IntToStr(sh2.Layout.CondCount));
  if sh2.Layout.CondCount = 5 then
  begin
    q := sh2.Layout.Cond(0);
    Check((q.R1 = 1) and (q.R2 = 10) and (q.C1 = 1) and (q.Op = 4) and (q.V1 = '5') and (q.BackColor = $FFC7CE) and (q.FontColor = $9C0006) and q.Bold, 'a greater-than rule with its look');
    q := sh2.Layout.Cond(1);
    Check((q.Op = 10) and (q.V1 = '1') and (q.V2 = '9') and (q.BackColor = $C6EFCE), 'a between rule');
    q := sh2.Layout.Cond(2);
    Check((q.Op = 2) and (q.V1 = 'foo') and q.Italic, 'a contains rule');
    Check((sh2.Layout.Cond(3).Op = 8) and (sh2.Layout.Cond(4).Op = 0) and (sh2.Layout.Cond(4).V1 = 'abc') and sh2.Layout.Cond(4).Underline, 'empty and equals rules');
  end;
  Check(sh2.Layout.RowHidden(40) and sh2.Layout.RowHidden(41) and not sh2.Layout.RowHidden(39) and not sh2.Layout.RowHidden(42), 'hidden rows');
  Check(sh2.Layout.ColHidden(3) and sh2.Layout.ColHidden(7) and not sh2.Layout.ColHidden(2) and not sh2.Layout.ColHidden(4), 'hidden columns');
  Check(Abs(sh2.Layout.ColWidth(3) - 100) < 0.01, 'a hidden column keeps its width');
  Check(sh2.Layout.MergeAt(26, 2, m) and (m.R1 = 25) and (m.C1 = 1) and (m.R2 = 26) and (m.C2 = 3), 'the merged cells');
  calc2.Free;
  b2.Free;

  { what LibreOffice shows for the formats is what we show }
  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,true,false,false,1', '--outdir', dir, f]), 'LibreOffice converts the styled file');
    csv := dir + 'looks-Looks.csv';
    if not FileExists(csv) then csv := dir + 'looks.csv';
    if FileExists(csv) then
    begin
      lines := TStringList.Create;
      fields := TStringList.Create;
      try
        lines.LoadFromFile(csv);
        for i := 0 to High(Codes) do
        begin
          fields.Delimiter := ',';
          fields.StrictDelimiter := True;
          fields.DelimitedText := lines[i];
          got := fields[0];
          want := FormatByCode(Vals[i], Codes[i], col);
          Check(got = want, 'format ' + Codes[i] + ' of ' + FloatToStr(Vals[i], DefaultFormatSettings) + ': LibreOffice shows [' + got + '], we show [' + want + ']');
        end;
      finally
        fields.Free;
        lines.Free;
      end;
    end
    else
      Check(False, 'LibreOffice wrote the csv of the styled file');
    { and its own file read back }
    g := dir + 'lo' + PathDelim;
    ForceDirectories(g);
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', g, f]), 'LibreOffice saves the styled file');
    b2 := TWorkbook.Create;
    b2.Add('x');
    calc2 := TCalc.CreateBook(b2);
    LoadOds(b2, g + 'looks.ods');
    sh2 := b2[0];
    for i := 0 to High(Codes) do
      if i <> 15 then
        Check(IsDateCode(b2.Styles.Get(sh2.Layout.StyleIndex(i + 1, 1)).NumFmt) = IsDateCode(Codes[i]), 'LibreOffice kept the kind of format ' + Codes[i] + ': ' + b2.Styles.Get(sh2.Layout.StyleIndex(i + 1, 1)).NumFmt);
    s2 := b2.Styles.Get(sh2.Layout.StyleIndex(20, 2));
    Check(s2.Bold and s2.Italic and (s2.FontColor = $FF0000) and (s2.BackColor = $FFFF00) and (s2.HAlign = haCenter), 'its text style');
    Check(sh2.Layout.MergeAt(25, 3, m) and (m.R2 = 26), 'its merged cells');
    Check(Abs(sh2.Layout.ColWidth(2) - 100) < 1, 'its column width');
    calc2.Free;
    b2.Free;
  end;
  calc.Free;
  bk.Free;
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
    Check(RunTool('/usr/bin/soffice', ['--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,true,false,false,1', '--outdir', dir, f1]),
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
  StyleTests(dir);
  NameAndFreezeTests(dir);
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
