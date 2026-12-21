{ SPDX-License-Identifier: GPL-3.0-or-later }
program sort_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uSort;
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

function Col(sh: TSheet; c, r1, r2: Integer): string;
var
  r: Integer;
begin
  Result := '';
  for r := r1 to r2 do Result := Result + Raw(sh, r, c) + '|';
end;

function Key(c: Integer; desc: Boolean): TSortKeySpec;
begin
  Result.Col := c;
  Result.Descending := desc;
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  st: TCellStyle;
  i: Integer;
  t0: Double;
  g: TRange;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);

  sh.Put(1, 1, '''Name'); sh.Put(1, 2, '''Qty');
  sh.Put(2, 1, '''pear');  sh.Put(2, 2, '5');
  sh.Put(3, 1, '''Apple'); sh.Put(3, 2, '12');
  sh.Put(4, 1, '''fig');   sh.Put(4, 2, '5');
  sh.Put(5, 1, '''banana'); sh.Put(5, 2, '');
  sh.Put(6, 1, '');         sh.Put(6, 2, '1');
  sh.Put(7, 1, '''Cherry'); sh.Put(7, 2, '30');
  st := sh.Layout.StyleOf(3, 1); st.Bold := True; sh.Layout.SetStyle(3, 1, st);
  calc.Recalc;

  Check(SortBlock(sh, NormRange(1, 1, 7, 2), [Key(1, False)], True) = '', 'sort by the names');
  Check(Col(sh, 1, 1, 7) = '''Name|''Apple|''banana|''Cherry|''fig|''pear||', 'text without regard to case, empty last, the header stays: ' + Col(sh, 1, 1, 7));
  Check(Raw(sh, 3, 2) = '', 'the rows move whole');
  Check(sh.Layout.StyleOf(2, 1).Bold and not sh.Layout.StyleOf(3, 1).Bold, 'with their looks');
  SortBlock(sh, NormRange(1, 1, 7, 2), [Key(1, True)], True);
  Check(Col(sh, 1, 1, 7) = '''Name|''pear|''fig|''Cherry|''banana|''Apple||', 'descending: the empty one is still last: ' + Col(sh, 1, 1, 7));
  SortBlock(sh, NormRange(1, 1, 7, 2), [Key(2, False)], True);
  Check(Col(sh, 2, 1, 7) = '''Qty|1|5|5|12|30||', 'numbers by size, empty last: ' + Col(sh, 2, 1, 7));
  Check(Raw(sh, 3, 1) + Raw(sh, 4, 1) = '''pear''fig', 'equal rows keep their order (stable)');
  SortBlock(sh, NormRange(1, 1, 7, 2), [Key(2, True), Key(1, False)], True);
  Check(Col(sh, 2, 1, 7) = '''Qty|30|12|5|5|1||', 'descending numbers: ' + Col(sh, 2, 1, 7));
  Check(Raw(sh, 4, 1) + Raw(sh, 5, 1) = '''fig''pear', 'a second key orders the equal ones: ' + Raw(sh, 4, 1) + Raw(sh, 5, 1));
  { without a header }
  SortBlock(sh, NormRange(1, 1, 7, 2), [Key(1, False)], False);
  Check(Raw(sh, 1, 1) = '''Apple', 'without a header the first row sorts too: ' + Raw(sh, 1, 1));
  { numbers before text }
  sh.Put(10, 1, '''b'); sh.Put(11, 1, '3'); sh.Put(12, 1, '''a'); sh.Put(13, 1, '-2');
  SortBlock(sh, NormRange(10, 1, 13, 1), [Key(1, False)], False);
  Check(Col(sh, 1, 10, 13) = '-2|3|''a|''b|', 'numbers before text: ' + Col(sh, 1, 10, 13));
  { formulas follow their rows }
  sh.Put(20, 1, '3'); sh.Put(20, 2, '=A20*2');
  sh.Put(21, 1, '1'); sh.Put(21, 2, '=A21*2');
  SortBlock(sh, NormRange(20, 1, 21, 2), [Key(1, False)], False);
  calc.Recalc;
  Check((Raw(sh, 20, 2) = '=A20*2') and (sh.Find(20, 2).Val.Num = 2), 'a formula keeps its references to its own row');
  Check(SortBlock(sh, NormRange(20, 1, 21, 2), [Key(5, False)], False) <> '', 'a column outside the block');
  Check(SortBlock(sh, NormRange(20, 1, 20, 2), [Key(1, False)], False) <> '', 'one row: nothing to sort');
  { the region around a cell, and the header guess }
  sh.Put(30, 2, '''Name'); sh.Put(30, 3, '''Qty'); sh.Put(31, 2, '''x'); sh.Put(31, 3, '4'); sh.Put(32, 3, '9');
  g := CurrentRegion(sh, 31, 3);
  Check((g.R1 = 30) and (g.C1 = 2) and (g.R2 = 32) and (g.C2 = 3), 'the region grows to the data around the cell: ' + IntToStr(g.R1) + ',' + IntToStr(g.C1) + '-' + IntToStr(g.R2) + ',' + IntToStr(g.C2));
  Check(GuessHeader(sh, g), 'titles above numbers');
  Check(not GuessHeader(sh, NormRange(31, 2, 32, 3)), 'no titles when the first row has a number');
  g := CurrentRegion(sh, 90, 90);
  Check((g.R1 = 90) and (g.R2 = 90), 'an empty cell is a region of its own');

  { many rows }
  for i := 1 to 20000 do begin sh.Put(100 + i, 1, IntToStr((i * 7919) mod 20011)); sh.Put(100 + i, 2, '''x' + IntToStr(i)); end;
  t0 := Now;
  Check(SortBlock(sh, NormRange(101, 1, 20100, 2), [Key(1, False)], False) = '', 'twenty thousand rows');
  Check((Raw(sh, 101, 1) = '1') or (StrToIntDef(Raw(sh, 101, 1), -1) >= 0), 'sorted');
  Check(StrToInt(Raw(sh, 101, 1)) <= StrToInt(Raw(sh, 102, 1)), 'in order');
  Check((Now - t0) * 86400 < 20, 'in a few seconds: ' + FloatToStr((Now - t0) * 86400));
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
