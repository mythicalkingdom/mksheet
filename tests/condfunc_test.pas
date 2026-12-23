program condfunc_test;
{ SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, SUBTOTAL and XLOOKUP, also after saving as .xlsx and .ods }
{$mode objfpc}{$H+}
uses cwstring, SysUtils, Math, process, uSheet, uWorkbook, uCalc, uFormula, uFuncLib, uFnOpen, uStyles, uFilter, uXlsx, uOds;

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
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
