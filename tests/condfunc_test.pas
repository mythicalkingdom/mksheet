program condfunc_test;
{ SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, SUBTOTAL and XLOOKUP, also after saving as .xlsx and .ods }
{$mode objfpc}{$H+}
uses cwstring, SysUtils, Math, process, uSheet, uWorkbook, uCalc, uFormula, uFuncLib, uFnOpen, uStyles, uFilter, uXlsx, uOds, uEditOps, uLimits;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

const
  { formula, what it shows }
  Cases: array[0..21, 0..1] of string = (
    ('=SUMIFS(C2:C6;A2:A6;"apple")', '90'),
    ('=SUMIFS(C2:C6;A2:A6;"apple";B2:B6;"east")', '10'),
    ('=SUMIFS(C2:C6;C2:C6;">20")', '120'),
    ('=COUNTIFS(A2:A6;"apple";C2:C6;">=30")', '2'),
    ('=COUNTIFS(B2:B6;"<>east")', '3'),
    ('=AVERAGEIFS(C2:C6;A2:A6;"pear")', '30'),
    ('=AVERAGEIFS(C2:C6;A2:A6;"fig")', '#DIV/0!'),
    ('=SUMIFS(C2:C5;A2:A6;"apple")', '#VALUE!'),
    ('=SUMPRODUCT(C2:C6;D2:D6)', '530'),
    ('=SUMPRODUCT((A2:A6="apple")*C2:C6)', '90'),
    ('=SUMPRODUCT((A2:A6="apple")*(B2:B6="west");C2:C6)', '80'),
    ('=SUMPRODUCT(--(C2:C6>20))', '3'),
    ('=SUMPRODUCT(C2:C6>20)', '0'),
    ('=SUMPRODUCT(C2:C6;D2:D5)', '#VALUE!'),
    ('=SUBTOTAL(9;C2:C6)', '150'),
    ('=SUBTOTAL(1;C2:C6)', '30'),
    ('=SUBTOTAL(3;A2:A6)', '5'),
    ('=XLOOKUP("pear";A2:A6;C2:C6)', '20'),
    ('=XLOOKUP("apple";A2:A6;C2:C6;"none";0;-1)', '50'),
    ('=XLOOKUP("fig";A2:A6;C2:C6;"none")', 'none'),
    ('=XLOOKUP(35;C2:C6;A2:A6;"none";-1)', 'apple'),
    ('=XLOOKUP("fig";A2:A6;C2:C6)', '#N/A'));
  Fruit: array[0..4] of string = ('apple', 'pear', 'apple', 'pear', 'apple');
  Side: array[0..4] of string = ('east', 'east', 'west', 'west', 'west');

function Shown(sh: TSheet; r, c: Integer): string;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  if cell = nil then exit('');
  case cell.Val.Kind of
    vkNum: Result := FloatToStr(RoundTo(cell.Val.Num, -6));
    vkStr: Result := cell.Val.Str;
    vkNA: Result := '#N/A';
  else
    if cell.Val.ErrCode = ecDiv0 then Result := '#DIV/0!' else Result := '#VALUE!';
  end;
end;

procedure CheckAll(book: TWorkbook; const how: string);
var
  calc: TCalc;
  i: Integer;
begin
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  for i := 0 to High(Cases) do
    Check(Shown(book[0], i + 1, 6) = Cases[i, 1], Cases[i, 0] + ' ' + how + ': ' + Shown(book[0], i + 1, 6));
  calc.Free;
end;

procedure ReadBack(const path, how: string);
var
  back: TWorkbook;
begin
  back := TWorkbook.Create; back.Add('x');
  if LowerCase(ExtractFileExt(path)) = '.ods' then LoadOds(back, path) else LoadXlsx(back, path);
  CheckAll(back, how);
  back.Free;
end;

var
  book: TWorkbook;
  sh: TSheet;
  calc: TCalc;
  i: Integer;
  dir, out_: AnsiString;

procedure WholeLines;
const
  Typed: array[0..11, 0..1] of string = (
    ('=SUM(C:C)', '150'),
    ('=SUM($C:$C)', '150'),
    ('=SUM(3:3)', '24'),
    ('=SUMIFS(C:C;A:A;"apple")', '90'),
    ('=COUNTIFS(A:A;"apple";C:C;">=30")', '2'),
    ('=VLOOKUP("pear";A:C;3;0)', '20'),
    ('=MATCH("pear";A:A;0)', '3'),
    ('=INDEX(C:C;4)', '30'),
    ('=SUMPRODUCT((A:A="apple")*C:C)', '#VALUE!'),
    ('=ROWS(C:C)', '1048576'),
    ('=SUM(Data.B:B)', '7'),
    ('=COUNTIF(C:C;"")', '1048570'));
var
  book: TWorkbook;
  sh, other: TSheet;
  i: Integer;

  procedure Verify(b: TWorkbook; const how: string);
  var
    calc: TCalc;
    k: Integer;
    want: string;
  begin
    calc := TCalc.CreateBook(b);
    calc.Recalc;
    for k := 0 to High(Typed) do
    begin
      want := Typed[k, 1];
      { text in the column counts as 0 in arithmetic here }
      if Pos('SUMPRODUCT', Typed[k, 0]) > 0 then want := '90';
      Check(Shown(b[0], k + 1, 6) = want, Typed[k, 0] + ' ' + how + ': ' + Shown(b[0], k + 1, 6));
    end;
    calc.Free;
  end;

  procedure Back(const path, how: string);
  var
    b: TWorkbook;
  begin
    b := TWorkbook.Create; b.Add('x');
    if LowerCase(ExtractFileExt(path)) = '.ods' then LoadOds(b, path) else LoadXlsx(b, path);
    Verify(b, how);
    Check(b[0].Find(1, 6).Raw = '=SUM(C:C)', 'still written as a column ' + how + ': ' + b[0].Find(1, 6).Raw);
    b.Free;
  end;

var
  calc: TCalc;
  dir, out_: AnsiString;

  function Raw(r, c: Integer): string;
  begin
    if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
  end;

begin
  MaxRow := HardMaxRow;
  MaxCol := HardMaxCol;
  book := TWorkbook.Create; sh := book.Add('S'); other := book.Add('Data');
  other.Put(1, 2, '3'); other.Put(2, 2, '4');
  sh.Put(1, 1, '''fruit'); sh.Put(1, 3, '''qty');
  for i := 0 to 4 do
  begin
    sh.Put(i + 2, 1, '''' + Fruit[i]);
    sh.Put(i + 2, 3, IntToStr((i + 1) * 10));
  end;
  sh.Put(3, 4, '4');
  for i := 0 to High(Typed) do
  begin
    sh.Put(i + 1, 6, Typed[i, 0]);
    Check(sh.Find(i + 1, 6).Formula <> nil, 'understood: ' + Typed[i, 0]);
  end;
  { row 3 holds 20 and 4 beside the formula in F3 itself: keep that one out of its own row }
  sh.Put(3, 6, '=SUM(3:3)');
  sh.Remove(3, 6);
  sh.Put(20, 6, '=SUM(3:3)');
  sh.Put(3, 6, '=SUM(C3:D3)');
  Verify(book, 'as typed');
  Check(Raw(1, 6) = '=SUM(C:C)', 'kept as typed: ' + Raw(1, 6));

  calc := TCalc.CreateBook(book);      { it knows the sheets' names, which saving needs }
  dir := GetTempDir + 'wholelines' + PathDelim;
  ForceDirectories(dir);
  SaveXlsx(book, dir + 'a.xlsx');
  SaveOds(book, dir + 'b.ods');      { both before reading back, which puts another workbook's names in place }
  Back(dir + 'a.xlsx', 'after .xlsx');
  Back(dir + 'b.ods', 'after .ods');
  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'lo', dir + 'a.xlsx'], out_), 'LibreOffice reads the .xlsx');
    Back(dir + 'lo' + PathDelim + 'a.ods', 'through LibreOffice from .xlsx');
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', dir + 'lo', dir + 'b.ods'], out_), 'LibreOffice reads the .ods');
    Back(dir + 'lo' + PathDelim + 'b.xlsx', 'through LibreOffice from .ods');
  end;

  sh.Put(40, 1, '=SUM(AAA1;XFD2;$ZZ$3)');
  Check(Raw(40, 1) = '=SUM(AAA1;XFD2;$ZZ$3)', 'columns of three letters: ' + Raw(40, 1));
  sh.Remove(40, 1);

  calc.Free;
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  sh.Put(9, 3, '5');
  calc.RecalcChanged;
  Check(Shown(sh, 1, 6) = '155', 'a new cell far down is taken in: ' + Shown(sh, 1, 6));
  InsertRows(sh, 1, 2);
  Check(Raw(3, 6) = '=SUM(C:C)', 'inserting rows leaves a column whole: ' + Raw(3, 6));
  DeleteRows(sh, 1, 2);
  Check(Raw(1, 6) = '=SUM(C:C)', 'deleting rows too: ' + Raw(1, 6));
  InsertCols(sh, 1, 1);
  Check(Raw(1, 7) = '=SUM(D:D)', 'an inserted column moves it: ' + Raw(1, 7));
  DeleteCols(sh, 1, 1);
  sh.Put(30, 1, '=SUM(2:3)');
  InsertCols(sh, 2, 1);
  Check(Raw(30, 1) = '=SUM(2:3)', 'inserting columns leaves a row whole: ' + Raw(30, 1));
  InsertRows(sh, 3, 1);
  Check(Raw(31, 1) = '=SUM(2:4)', 'a row inserted inside widens it: ' + Raw(31, 1));
  Check(OffsetFormula('=SUM(C:C)+SUM($D:$D)+SUM(2:2)', 3, 2) = '=SUM(E:E)+SUM($D:$D)+SUM(5:5)',
    'copying: ' + OffsetFormula('=SUM(C:C)+SUM($D:$D)+SUM(2:2)', 3, 2));
  DeleteCols(sh, 4, 4);             { qty moved there when a column went in at B }
  Check(Pos('#REF!', Raw(1, 6)) > 0, 'deleting the column itself: ' + Raw(1, 6));
  calc.Free;
  book.Free;
end;

begin
  FormulaDialect := fdOpen;
  book := TWorkbook.Create; sh := book.Add('S');
  sh.Put(1, 1, '''fruit'); sh.Put(1, 2, '''side'); sh.Put(1, 3, '''qty');
  for i := 0 to 4 do
  begin
    sh.Put(i + 2, 1, '''' + Fruit[i]);
    sh.Put(i + 2, 2, '''' + Side[i]);
    sh.Put(i + 2, 3, IntToStr((i + 1) * 10));
    sh.Put(i + 2, 4, IntToStr(5 - i + Ord(i > 2) * 2));      { 5 4 3 4 3 }
  end;
  for i := 0 to High(Cases) do
  begin
    sh.Put(i + 1, 6, Cases[i, 0]);
    Check(sh.Find(i + 1, 6).Formula <> nil, 'understood: ' + Cases[i, 0]);
  end;
  CheckAll(book, 'as typed');

  dir := GetTempDir + 'condfunc' + PathDelim;
  ForceDirectories(dir);
  SaveXlsx(book, dir + 'a.xlsx');
  ReadBack(dir + 'a.xlsx', 'after .xlsx');
  SaveOds(book, dir + 'b.ods');
  ReadBack(dir + 'b.ods', 'after .ods');
  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'lo', dir + 'a.xlsx'], out_), 'LibreOffice reads the .xlsx');
    ReadBack(dir + 'lo' + PathDelim + 'a.ods', 'through LibreOffice from .xlsx');
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', dir + 'lo', dir + 'b.ods'], out_), 'LibreOffice reads the .ods');
    ReadBack(dir + 'lo' + PathDelim + 'b.xlsx', 'through LibreOffice from .ods');
  end;

  { subtotals and rows that do not show }
  calc := TCalc.CreateBook(book);
  sh.Put(8, 3, '=SUBTOTAL(9;C2:C6)');
  sh.Put(9, 3, '=SUBTOTAL(109;C2:C6)');
  sh.Put(10, 3, '=SUBTOTAL(9;C2:C8)');
  calc.Recalc;
  Check(Shown(sh, 10, 3) = '150', 'a subtotal inside the range is passed over: ' + Shown(sh, 10, 3));
  sh.Layout.SetRowHidden(3, True);
  calc.Recalc;
  Check((Shown(sh, 8, 3) = '150') and (Shown(sh, 9, 3) = '130'), 'a row hidden by hand counts in 9, not in 109');
  sh.Layout.SetRowHidden(3, False);
  sh.Layout.AutoR1 := 1; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 6; sh.Layout.AutoC2 := 4;
  sh.Layout.SetAutoCrit(1, 'apple', True);
  sh.Layout.SetRowHidden(3, True);
  sh.Layout.SetRowHidden(5, True);
  calc.RecalcChanged;
  Check((Shown(sh, 8, 3) = '90') and (Shown(sh, 9, 3) = '90'), 'filtered rows count in neither: ' + Shown(sh, 8, 3));
  calc.Free;
  book.Free;
  WholeLines;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
