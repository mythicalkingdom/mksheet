{ SPDX-License-Identifier: GPL-3.0-or-later }
{ A workbook: several sheets, references between them, rename, delete, recalculation across sheets. }
program book_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib;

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

function Num(sh: TSheet; r, c: Integer): Double;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Val.Kind <> vkNum) then exit(-999999);
  Result := cell.Val.Num;
end;

function RawOf(sh: TSheet; r, c: Integer): string;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  if cell = nil then Result := '' else Result := cell.Raw;
end;

var
  book: TWorkbook;
  calc: TCalc;
  s1, s2, s3: TSheet;
  i: Integer;

begin
  book := TWorkbook.Create;
  s1 := book.Add('Sheet1');
  s2 := book.Add('Costs');
  s3 := book.Add('Q 1');
  Check((book.Count = 3) and (book.IdOf('costs') = s2.SheetId) and (book.NameOf(s3.SheetId) = 'Q 1'), 'sheets and names');
  Check(book.Add('COSTS') = nil, 'a name that is taken');
  Check(book.Add('B7') = nil, 'a name that reads as a cell');
  Check(book.Add('a:b') = nil, 'a name with a colon');

  calc := TCalc.CreateBook(book);
  s1.Put(1, 1, '10');
  s2.Put(1, 1, '5');
  s2.Put(2, 1, '7');
  s1.Put(1, 2, '+Costs.A1*2');
  s1.Put(1, 3, '@SUM(Costs.A1..A2)');
  s1.Put(1, 4, '+''Q 1''.A1+1');
  s3.Put(1, 1, '+Costs.A2+Sheet1.A1');
  calc.Recalc;
  Check(Num(s1, 1, 2) = 10, 'a cell on another sheet');
  Check(Num(s1, 1, 3) = 12, 'a range on another sheet');
  Check(Num(s3, 1, 1) = 17, 'a quoted name and two sheets in a formula');
  Check(Num(s1, 1, 4) = 18, 'a chain across sheets');
  Check(RawOf(s1, 1, 4) = '+''Q 1''.A1+1', 'the text keeps the quoted name: ' + RawOf(s1, 1, 4));

  { changes reach other sheets }
  s2.Put(1, 1, '100');
  calc.RecalcChanged;
  Check(Num(s1, 1, 2) = 200, 'a change on Costs reaches Sheet1');
  Check(Num(s1, 1, 3) = 107, 'also through a range');
  s1.Put(1, 1, '1');
  calc.RecalcChanged;
  Check(Num(s3, 1, 1) = 8, 'and the other way, through two steps');
  Check(Num(s1, 1, 4) = 9, 'and back');

  { an unqualified reference means the sheet it is on }
  s2.Put(5, 1, '+A1+1');
  calc.RecalcChanged;
  Check(Num(s2, 5, 1) = 101, 'a plain reference stays on its own sheet');

  { rename: the text of the formulas follows }
  Check(book.Rename(s2, 'Expenses'), 'rename');
  Check(RawOf(s1, 1, 2) = '+Expenses.A1*2', 'the formulas show the new name: ' + RawOf(s1, 1, 2));
  s2.Put(1, 1, '3');
  calc.RecalcChanged;
  Check(Num(s1, 1, 2) = 6, 'still calculated');
  Check(not book.Rename(s2, 'Sheet1'), 'rename to a name that is taken');
  Check(book.Rename(s2, 'My costs'), 'a name with a space');
  Check(RawOf(s1, 1, 3) = '@SUM(''My costs''.A1..A2)', 'quoted in the text: ' + RawOf(s1, 1, 3));

  { a text that was typed is read against the names }
  s1.Put(2, 1, '+''My costs''.A2*10');
  calc.RecalcChanged;
  Check(Num(s1, 2, 1) = 70, 'typed with a quoted name');
  s1.Put(2, 2, '+Nothing.A1');
  Check(s1.Find(2, 2).Formula = nil, 'an unknown sheet is not a formula');

  { delete: references become errors }
  book.Delete(s3);
  calc.RecalcChanged;
  Check(RawOf(s1, 1, 4) = '+@ERR+1', 'a deleted sheet in the text: ' + RawOf(s1, 1, 4));
  Check(book.Count = 2, 'one sheet less');
  Check(s1.Find(1, 4).Val.Kind = vkErr, 'and the value is an error');

  { move: the numbers stay }
  book.Move(1, 0);
  calc.RecalcChanged;
  Check(Num(book[1], 1, 2) = 6, 'order changed, values the same');

  { a copy of a formula with a sheet keeps it (the text is mapped, references on other sheets are not moved) }
  Check(book.Find('Sheet1') = s1, 'find');

  { circle across sheets is noticed }
  s1.Put(3, 1, '+''My costs''.C1');
  s2.Put(1, 3, '+Sheet1.A3');
  calc.RecalcChanged;
  Check(calc.Circular, 'a circle across two sheets');

  { a lot of sheets }
  for i := 1 to 30 do book.Add('S' + IntToStr(i) + 'x').Put(1, 1, IntToStr(i));
  book.Find('Sheet1').Put(9, 9, '+S30x.A1+S1x.A1');
  calc.RecalcChanged;
  Check(Num(s1, 9, 9) = 31, 'thirty more sheets');

  calc.Free;
  book.Free;

  { a calculator on one sheet: no names of sheets in formulas }
  s1 := TSheet.Create;
  calc := TCalc.Create(s1);
  s1.Put(1, 1, '+Sheet1.A2');
  Check(s1.Find(1, 1).Formula = nil, 'a single sheet has no sheet names in formulas');
  calc.Free;
  s1.Free;

  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
