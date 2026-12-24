program excelways_test;
{ things workbooks made in Excel rely on, found with sample workbooks: text against numbers, formulas with line breaks,
  lookups in lists that are not quite sorted, and deliberate circles }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, uSheet, uWorkbook, uCalc, uXlsx, uFormula;
var
  book, back: TWorkbook;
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
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
