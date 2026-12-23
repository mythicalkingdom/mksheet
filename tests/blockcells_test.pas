program blockcells_test;
{ a block of cells put in or taken out, and references from other sheets when lines move }
{$mode objfpc}{$H+}
uses SysUtils, uSheet, uWorkbook, uStyles, uCalc, uFormula, uEditOps, uLimits;

var
  total, bad: Integer;
  book: TWorkbook;
  calc: TCalc;
  sh, other: TSheet;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Raw(s: TSheet; r, c: Integer): string;
begin
  if s.Find(r, c) = nil then Result := '' else Result := s.Find(r, c).Raw;
end;

procedure Same(const got, want, what: string);
begin
  Check(got = want, what + ': got "' + got + '", wanted "' + want + '"');
end;

{ A1:C6 holds 11..63 }
procedure Fresh;
var
  r, c: Integer;
begin
  calc.Free;
  book.Free;
  book := TWorkbook.Create;
  sh := book.Add('A');
  other := book.Add('B');
  calc := TCalc.CreateBook(book);
  for r := 1 to 6 do
    for c := 1 to 3 do sh.Put(r, c, IntToStr(r * 10 + c));
end;

function Col(c: Integer; last: Integer = 8): string;
var
  r: Integer;
begin
  Result := '';
  for r := 1 to last do Result := Result + Raw(sh, r, c) + ',';
end;

var
  s: TCellStyle;
  q: TCondRule;
  v: TValRule;
  r: TRange;
begin
  FormulaDialect := fdOpen;
  total := 0;
  bad := 0;
  MaxRow := HardMaxRow;
  MaxCol := HardMaxCol;

  Fresh;
  s := sh.Layout.StyleOf(3, 2); s.Bold := True; sh.Layout.SetStyle(3, 2, s);
  sh.Layout.SetNote(4, 2, 'n');
  sh.Layout.AddMerge(5, 2, 5, 3);
  sh.SetName('pick', NormRange(3, 2, 4, 2));
  sh.Put(1, 5, '=B3+A3+SUM(B2:B4)+SUM(A2:B4)+SUM(B:B)');
  other.Put(1, 1, '=A.B3+A.A3');
  Same(InsertCells(sh, NormRange(2, 2, 3, 3), True), '', 'a block goes in');
  Same(Col(2), '12,,,22,32,42,52,62,', 'cells below move down');
  Same(Col(1), '11,21,31,41,51,61,,,', 'the column beside it stays');
  Same(Raw(sh, 1, 5), '=B5+A3+SUM(B4:B6)+SUM(A2:B4)+SUM(B:B)', 'formulas follow');
  Same(Raw(other, 1, 1), '=A.B5+A.A3', 'and those of another sheet');
  Check(sh.Layout.StyleOf(5, 2).Bold and not sh.Layout.StyleOf(3, 2).Bold, 'the look moves');
  Same(sh.Layout.NoteAt(6, 2) + '/' + sh.Layout.NoteAt(4, 2), 'n/', 'the comment moves');
  Check((sh.Layout.MergeCount = 1) and (sh.Layout.Merge(0).R1 = 7), 'the merged cells move');
  Check(sh.FindName('pick', r) and (r.R1 = 5) and (r.R2 = 6), 'the name moves');

  Same(DeleteCells(sh, NormRange(2, 2, 3, 3), True), '', 'and comes out again');
  Same(Col(2), '12,22,32,42,52,62,,,', 'cells move back up');
  Same(Raw(sh, 1, 5), '=B3+A3+SUM(B2:B4)+SUM(A2:B4)+SUM(B:B)', 'formulas back');
  Check(sh.Layout.StyleOf(3, 2).Bold and (sh.Layout.NoteAt(4, 2) = 'n') and (sh.Layout.Merge(0).R1 = 5), 'the rest back');
  sh.Put(2, 5, '=B3+SUM(B3:B4)+SUM(B2:B5)');
  Same(DeleteCells(sh, NormRange(3, 2, 4, 3), True), '', 'deleting what is referred to');
  Check(Pos('#REF!', Raw(sh, 2, 5)) > 0, 'leaves an error: ' + Raw(sh, 2, 5));
  Check(Pos('SUM(B2:B3)', Raw(sh, 2, 5)) > 0, 'a range shrinks: ' + Raw(sh, 2, 5));

  Fresh;
  sh.Put(8, 1, '=C2+SUM(B2:C2)+SUM(C1:C3)');
  Same(InsertCells(sh, NormRange(2, 2, 2, 2), False), '', 'cells go in to the right');
  Same(Raw(sh, 2, 1) + ',' + Raw(sh, 2, 2) + ',' + Raw(sh, 2, 3) + ',' + Raw(sh, 2, 4), '21,,22,23', 'the row moves along');
  Same(Raw(sh, 8, 1), '=D2+SUM(C2:D2)+SUM(C1:C3)', 'its references too');
  Same(DeleteCells(sh, NormRange(2, 2, 2, 2), False), '', 'and out');
  Same(Raw(sh, 2, 2) + ',' + Raw(sh, 2, 3), '22,23', 'back again');

  Fresh;
  q := Default(TCondRule);
  q.R1 := 1; q.C1 := 1; q.R2 := 4; q.C2 := 2; q.Op := 13; q.V1 := '=A1>5';
  sh.Layout.AddCond(q);
  v := Default(TValRule);
  v.R1 := 2; v.C1 := 2; v.R2 := 3; v.C2 := 2; v.Kind := 2; v.V1 := '=C2:C3';
  sh.Layout.AddVal(v);
  Same(InsertCells(sh, NormRange(2, 2, 2, 2), True), '', 'among rules');
  Check(sh.Layout.ValCount = 1, 'the validation is still one');
  Check((sh.Layout.Val(0).R1 = 3) and (sh.Layout.Val(0).R2 = 4), 'and moved down');
  Check(sh.Layout.CondCount >= 2, 'the format rule is split');

  Fresh;
  sh.Layout.AddMerge(4, 1, 4, 2);
  Check(InsertCells(sh, NormRange(2, 2, 2, 2), True) <> '', 'a merged cell is not torn');
  Same(Col(2), '12,22,32,42,52,62,,,', 'and nothing moved');
  Fresh;
  sh.Layout.AutoR1 := 1; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 6; sh.Layout.AutoC2 := 3;
  Check(DeleteCells(sh, NormRange(2, 2, 2, 2), True) <> '', 'a filtered list is not torn');

  { lines, with references from another sheet }
  Fresh;
  other.Put(1, 1, '=A.A5+SUM(A.B2:B4)');
  sh.Put(1, 5, '=A.A5+A5');
  InsertRows(sh, 3, 1);
  Same(Raw(other, 1, 1), '=A.A6+SUM(A.B2:B5)', 'a row put in, seen from another sheet');
  Same(Raw(sh, 1, 5), '=A.A6+A6', 'and by the sheet''s own name');
  DeleteRows(sh, 3, 3);
  InsertCols(sh, 1, 1);
  Same(Raw(other, 1, 1), '=A.B5+SUM(A.C2:C4)', 'a column too');

  calc.Free;
  book.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
