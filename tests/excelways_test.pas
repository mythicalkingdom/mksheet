program excelways_test;
{ things workbooks made in Excel rely on, found with sample workbooks: text against numbers, formulas with line breaks,
  lookups in lists that are not quite sorted, and deliberate circles }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, uSheet, uWorkbook, uCalc, uXlsx, uOds, uFormula;
var
  cell: TCell;
  got: string;
  book, back, b2: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  left: TStringList;
  file_: string;
  total, fails, i: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

function Num(s: TSheet; r, c: Integer): Double;
begin
  if s.Find(r, c).Val.Kind = vkNum then Num := s.Find(r, c).Val.Num else Num := -12345;
end;

const
  more: array[0..21, 0..1] of string = (
    ('=USDOLLAR(1)', '$1.00'), ('=DBCS("abc")', 'abc'),
    ('="2024-03-15"-45000', '366'), ('="$1,234.50"+0', '1234.5'), ('="50%"+0', '0.5'), ('="(5)"+0', '-5'),
    ('="3:30 PM"*24', '15.5'), ('="March 5, 2024"+0', '45356'), ('="2024-03-15 06:00"+0', '45366.25'), ('="1 1/2"+0', '1.5'),
    ('=IFERROR("1,00"+0;"no")', 'no'), ('=DOLLAR("$1.00")', '$1.00'), ('=ROW()', '22'), ('=COLUMN()', '1'),
    ('=WEEKNUM(39516;11)', '10'), ('=WEEKNUM(39516;17)', '11'), ('=HLOOKUP("z";B1:F2;2;TRUE())', '5'),
    ('=HLOOKUP(K1;B3:D3;1;FALSE())', '0'), ('=IFERROR(MODE("1";1);"none")', 'none'), ('=T(B1:C1)', 'a'),
    ('=SUMIF(B1:E1;"d";B2)', '4'), ('=TEXT(-0.001;"[s]")', '-86'));

const
  sums: array[0..21, 0..1] of string = (
    ('=AVERAGE(A1:A4)', '3'), ('=MIN(A1:A4)', '1'), ('=ARRAYFORMULA(MIN(IF(A1:A3="word";9;A1:A3)))', '1'), ('=SUM(INDEX(A1:B3;0;1))', '6'),
    ('=COUNTIF(B1;1)', '1'), ('=ISNUMBER(H1)+ISNUMBER(TRUE())', '0'), ('=("3"+1)', '4'), ('=--(TRUE()=1)', '0'),
    ('=ERROR.TYPE(A7)', '1'), ('=ERROR.TYPE(A6)', '6'), ('=COUNTA(A1;A6;A7)', '3'), ('=COUNTIF(A5:A7;1/0)', '0'),
    ('=HOUR(TIME(27;0;0))', '3'), ('=YEAR(0)', '1900'), ('=IF("tRue";2;3)', '2'), ('=--AND("1";1)', '1'),
    ('=SUMXMY2(2;4)', '4'), ('=IMABS("3+4i")', '5'),
    ('=ARABIC(ROMAN(499;4))', '499'), ('=LEN(ROMAN(499;1))', '6'), ('=--(IMSUM("1+i";"2-3i")="3-2i")', '1'), ('=LEN(TEXT(1234567.891;"# ??/??"))', '13'));
  names: array[0..6] of string = ('US Average', 'AKGD', 'AKMS', 'AZNM', 'CAMX', 'ERCT', 'FRCC');
begin
  FormulaDialect := fdOpen;
  book := TWorkbook.Create;
  book.Add('S');
  sh := book[0];
  sh.Put(1, 1, '=1="a"');
  sh.Put(2, 1, '="a">100');
  sh.Put(3, 1, '=IF(E1=0;1;2)');
  sh.Put(1, 5, '''Advertising');
  sh.Put(4, 1, '=IF(1>0;' + #13#10 + '2;' + #10 + '3)');
  for i := 0 to High(names) do
  begin
    sh.Put(10 + i, 1, '''' + names[i]);
    sh.Put(10 + i, 2, IntToStr(i));
  end;
  sh.Put(5, 1, '=LOOKUP("CAMX";A10:A16;B10:B16)');
  sh.Put(6, 1, '=VLOOKUP("AKMS";A10:B16;2)');
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  Check(Num(sh, 1, 1) = 0, 'a number is not a text');
  Check(Num(sh, 2, 1) = 1, 'text comes after numbers');
  Check(Num(sh, 3, 1) = 2, 'a word is not zero');
  Check(Num(sh, 4, 1) = 2, 'line breaks in a formula');
  Check(Num(sh, 5, 1) = 4, 'LOOKUP past an entry out of place');
  Check(Num(sh, 6, 1) = 2, 'VLOOKUP past an entry out of place');
  calc.Free;

  { a circle: x = y / 2 + 10, y = x, which settles at 20; and a division that is by nothing only on the first turn }
  sh.Put(20, 1, '=B20/2+10');
  sh.Put(20, 2, '=A20');
  sh.Put(21, 1, '=10+B22');
  sh.Put(22, 2, '=100/A21');
  book.XlCalc := ' iterate="1"';
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  Check(Abs(Num(sh, 20, 1) - 20) < 0.01, 'a circle settles');
  Check(Abs(Num(sh, 21, 1) - 16.18) < 0.01, 'a division in a circle does not stick as an error');
  calc.Free;

  file_ := GetTempDir + 'excelways.xlsx';
  left := TStringList.Create;
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  SaveXlsx(book, file_);
  back := TWorkbook.Create;
  back.Add('x');
  LoadXlsx(back, file_, left);
  Check(Pos('iterate', back.XlCalc) > 0, 'iteration is kept in the file');
  Check(Abs(Num(back[0], 20, 1) - 20) < 0.01, 'a circle starts from what was saved');
  DeleteFile(file_);
  calc.Free;
  back.Free;
  left.Free;
  book.Free;
  { one formula, what Excel makes of it }
  b2 := TWorkbook.Create;
  b2.Add('S');
  b2[0].Put(1, 1, '1'); b2[0].Put(2, 1, '''word'); b2[0].Put(3, 1, '5'); b2[0].Put(4, 1, '=1=1');
  b2[0].Put(1, 2, '''1'); b2[0].Put(6, 1, '=#NUM!'); b2[0].Put(7, 1, '=#NULL!');
  for i := 0 to High(sums) do b2[0].Put(1 + i, 4, sums[i, 0]);
  calc := TCalc.CreateBook(b2);
  calc.Recalc;
  for i := 0 to High(sums) do
    Check(Abs(Num(b2[0], 1 + i, 4) - StrToFloat(sums[i, 1])) < 1e-9, sums[i, 0] + ' is ' + sums[i, 1] + ', not ' +
      FloatToStr(Num(b2[0], 1 + i, 4)));
  { names that hold a list, whole rows through INDIRECT, COUNTIF of blanks, a column or row repeated in an array formula }
  b2[0].Put(10, 2, '3'); b2[0].Put(10, 3, '4');
  Check(b2.SetNamedFormula('Flows', '={-100;60;70}', b2[0]) = '', 'a list can be named');
  b2[0].Put(12, 1, '=ROUND(NPV(0.1;Flows);2)'); b2[0].Put(10, 1, '=INDIRECT("8:8")'); b2[0].Put(8, 2, '9');
  b2[0].Put(13, 1, '=COUNTIF(C20:C21;"=")*10+COUNTIF(C20:C21;"<>")'); b2[0].Put(20, 3, '''');
  b2[0].Put(14, 1, '=ARRAYFORMULA(TRANSPOSE(B10:C10);2;2;1;1)');
  calc.Free;
  calc := TCalc.CreateBook(b2);
  calc.Recalc;
  Check(Abs(Num(b2[0], 12, 1) - 11.27) < 1e-9, 'a name for a list: ' + FloatToStr(Num(b2[0], 12, 1)));
  Check(Num(b2[0], 13, 1) = 11, 'COUNTIF = and <>: ' + FloatToStr(Num(b2[0], 13, 1)));
  Check(Num(b2[0], 14, 1) = 4, 'one column of a result goes across');
  { an error typed into a cell is written and read as that error }
  SaveXlsx(b2, 'excelways_err.xlsx');
  back := TWorkbook.Create;
  back.Add('x');
  LoadXlsx(back, 'excelways_err.xlsx', nil);
  Check((back[0].Find(6, 1).Raw = '=#NUM!') and (back[0].Find(7, 1).Raw = '=#NULL!'), 'error constants go round');
  DeleteFile('excelways_err.xlsx');
  calc.Free;
  { the same cell of several sheets, and a sheet named like a cell }
  b2 := TWorkbook.Create;
  b2.Add('Sum'); b2.Add('Jan'); b2.Add('Feb'); b2.Add('Mar');
  for i := 1 to 3 do b2[i].Put(1, 2, IntToStr(i));
  b2[0].Put(1, 1, '=SUM(Jan:Mar.B1)');
  b2[0].Put(2, 1, '=SUM(Jan:Mar.B1:B2;100)');
  calc := TCalc.CreateBook(b2);
  calc.Recalc;
  Check((Num(b2[0], 1, 1) = 6) and (Num(b2[0], 2, 1) = 106), 'a span of sheets adds up');
  b2[2].Put(1, 2, '20');
  calc.Recalc;
  Check(Num(b2[0], 1, 1) = 24, 'a sheet inside a span is watched');
  Check(b2.Rename(b2[3], 'My Mar'), 'rename');
  Check(b2[0].Find(1, 1).Raw = '=SUM(''Jan:My Mar''.B1)', 'the span follows the name: ' + b2[0].Find(1, 1).Raw);
  SaveXlsx(b2, 'excelways_span.xlsx');
  SaveOds(b2, 'excelways_span.ods');
  calc.Free;
  for i := 0 to 1 do
  begin
    back := TWorkbook.Create;
    back.Add('x');
    if i = 0 then LoadXlsx(back, 'excelways_span.xlsx', nil) else LoadOds(back, 'excelways_span.ods');
    calc := TCalc.CreateBook(back);
    calc.Recalc;
    Check(Num(back[0], 1, 1) = 24, 'a span goes round, format ' + IntToStr(i));
    calc.Free;
  end;
  DeleteFile('excelways_span.xlsx');
  DeleteFile('excelways_span.ods');
  { text read as a number, the functions that look further, and a span that loses its end sheet }
  b2 := TWorkbook.Create;
  b2.Add('x');
  for i := 0 to High(more) do b2[0].Put(i + 10, 1, more[i, 0]);
  b2[0].Put(1, 2, '''a'); b2[0].Put(1, 3, '''b'); b2[0].Put(1, 4, '''d'); b2[0].Put(1, 5, '''c');
  for i := 2 to 5 do b2[0].Put(2, i, IntToStr(i));
  b2[0].Put(3, 2, '-5'); b2[0].Put(3, 3, '0'); b2[0].Put(3, 4, '5');
  calc := TCalc.CreateBook(b2);
  calc.Recalc;
  for i := 0 to High(more) do
  begin
    cell := b2[0].Find(i + 10, 1);
    if cell.Val.Kind = vkNum then got := FloatToStr(cell.Val.Num)
    else if cell.Val.Kind = vkStr then got := cell.Val.Str else got := 'error';
    Check(got = more[i, 1], more[i, 0] + ' gives ' + more[i, 1] + ', not ' + got);
  end;
  calc.Free;
  b2.Free;
  b2 := TWorkbook.Create;
  b2.Add('Sum'); b2.Add('Jan'); b2.Add('Feb'); b2.Add('Mar');
  for i := 1 to 3 do b2[i].Put(1, 2, IntToStr(i));
  b2[0].Put(1, 1, '=SUM(Jan:Mar.B1)');
  b2.Delete(b2[3]);
  Check(b2[0].Find(1, 1).Raw = '=SUM(Jan:Feb.B1)', 'the last sheet goes: ' + b2[0].Find(1, 1).Raw);
  b2.Delete(b2[1]);
  Check(b2[0].Find(1, 1).Raw = '=SUM(Feb:Feb.B1)', 'the first sheet goes: ' + b2[0].Find(1, 1).Raw);
  calc := TCalc.CreateBook(b2);
  calc.Recalc;
  Check(Num(b2[0], 1, 1) = 2, 'one sheet left');
  calc.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
