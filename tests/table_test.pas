program table_test;
{ Excel tables: references to them in formulas }
{$mode objfpc}{$H+}
uses SysUtils, Classes, uSheet, uWorkbook, uCalc, uFormula, uLimits, uStyles, uTable, uEditOps, uFilter, uXlsx, uOds, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib;

var
  total, bad: Integer;
  b: TWorkbook;
  calc: TCalc;
  sh, other: TSheet;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Num(s: TSheet; r, c: Integer): Double;
var
  cell: TCell;
begin
  calc.Recalc;
  cell := s.Find(r, c);
  if (cell = nil) or (cell.Val.Kind <> vkNum) then Result := -999 else Result := cell.Val.Num;
end;

function Text(s: TSheet; r, c: Integer): string;
begin
  if s.Find(r, c) = nil then Result := '' else Result := s.Find(r, c).Raw;
end;

{ Sales in A1:D5: a header, three rows of data and a totals row }
procedure Build;
var
  d: TTableDef;
  i: Integer;
  names: array[0..3] of string = ('Item', 'Qty', 'Unit Price', 'Amount');
begin
  b := TWorkbook.Create;
  sh := b.Add('Data');
  other := b.Add('Other');
  calc := TCalc.CreateBook(b);
  d := Default(TTableDef);
  d.Name := 'Sales';
  d.R1 := 1; d.C1 := 1; d.R2 := 5; d.C2 := 4;
  d.Header := True;
  d.Totals := True;
  SetLength(d.Columns, 4);
  for i := 0 to 3 do
  begin
    d.Columns[i].Name := names[i];
    sh.Put(1, i + 1, '''' + names[i]);
  end;
  SetLength(sh.Layout.Tables, 1);
  sh.Layout.Tables[0] := d;
  Inc(sh.Layout.TablesVersion);
  for i := 2 to 4 do
  begin
    sh.Put(i, 1, '''item ' + IntToStr(i));
    sh.Put(i, 2, IntToStr(i));
    sh.Put(i, 3, '10');
  end;
  sh.Put(2, 4, '=Sales[[#This Row];[Qty]]*Sales[[#This Row];[Unit Price]]');
  sh.Put(3, 4, '=[@Qty]*[@[Unit Price]]');
  sh.Put(4, 4, '=Sales[@Qty]*Sales[@Unit Price]');
  sh.Put(5, 4, '=SUBTOTAL(109;Sales[Amount])');
end;

procedure Formula(const f: string; want: Double);
begin
  other.Put(1, 1, f);
  Check(Abs(Num(other, 1, 1) - want) < 1e-9, f + ' gave ' + FloatToStr(Num(other, 1, 1)) + ', not ' + FloatToStr(want));
end;

var
  i: Integer;
  again: TWorkbook;
  c2: TCalc;
  dir: string;
  area: TFilterArea;
  before: TTableDefs;
  back, font: Integer;
  strong: Boolean;
  g: TRange;
  pick: TStringList;
begin
  if ParamCount > 0 then dir := ParamStr(1) else dir := GetTempDir;
  FormulaDialect := fdOpen;
  MaxRow := HardMaxRow;
  MaxCol := HardMaxCol;
  Build;
  Check((Num(sh, 2, 4) = 20) and (Num(sh, 3, 4) = 30) and (Num(sh, 4, 4) = 40), 'the three ways of writing this row');
  Check(Num(sh, 5, 4) = 90, 'the totals row');
  Formula('=SUM(Sales[Amount])', 90);
  Formula('=SUM(sales[amount])', 90);
  sh.Layout.Tables[0].Name := 'Ümsatz';
  { (a column of typed numbers: the others name the table by its old name) }
  Formula('=SUM(Ümsatz[Qty])', 9);
  Formula('=1+SUM(Ümsatz[[#Data];[Unit Price]])', 31);
  sh.Layout.Tables[0].Name := 'Sales';
  Formula('=SUM(Sales[[Qty]:[Unit Price]])', 39);
  Formula('=SUM(Sales[[#Totals];[Amount]])', 90);
  Formula('=Sales[[#Totals];[Amount]]*2', 180);
  Formula('=ROWS(Sales[#All])', 5);
  Formula('=ROWS(Sales[#Data])', 3);
  Formula('=ROWS(Sales[])', 3);
  Formula('=COLUMNS(Sales[#Headers])', 4);
  Formula('=ROWS(Sales[[#Headers];[#Data]])', 4);
  Formula('=SUMIF(Sales[Qty];">2";Sales[Amount])', 70);
  Formula('=INDEX(Sales[Amount];2)', 30);
  Formula('=SUMPRODUCT(Sales[Qty];Sales[Unit Price])', 90);

  { a change in the table reaches the formulas that use it }
  other.Put(2, 1, '=SUM(Sales[Amount])');
  Check(Num(other, 2, 1) = 90, 'sum from another sheet');
  sh.Put(2, 2, '5');
  Check((Num(other, 2, 1) = 120) and (Num(sh, 5, 4) = 120), 'recalculated after a change');
  sh.Put(2, 2, '2');

  { rows put inside the table belong to it }
  InsertRows(sh, 3, 1);
  Check(sh.Layout.Tables[0].R2 = 6, 'a row put in makes it longer');
  sh.Put(3, 4, '100');
  Check(Num(other, 2, 1) = 190, 'and is counted: ' + FloatToStr(Num(other, 2, 1)));
  DeleteRows(sh, 3, 3);
  Check((sh.Layout.Tables[0].R2 = 5) and (Num(other, 2, 1) = 90), 'and taken out again');

  { a renamed header renames the column, and the formulas follow }
  sh.Put(1, 2, '''Count');
  Check(b.SyncTables, 'a header changed');
  Check(sh.Layout.Tables[0].Columns[1].Name = 'Count', 'the column has the new name');
  Check(Pos('[Count]', Text(sh, 2, 4)) > 0, 'a full reference follows: ' + Text(sh, 2, 4));
  Check(Text(sh, 3, 4) = '=[@Count]*[@[Unit Price]]', 'the short one too: ' + Text(sh, 3, 4));
  Check((Num(sh, 2, 4) = 20) and (Num(sh, 3, 4) = 30), 'and they still work');
  Check(not b.SyncTables, 'nothing more to do');

  { a column put in gets a name }
  InsertCols(sh, 2, 1);
  b.SyncTables;
  Check((Length(sh.Layout.Tables[0].Columns) = 5) and (sh.Layout.Tables[0].Columns[1].Name = 'Column2') and (Text(sh, 1, 2) = '''Column2'),
    'a new column is named: ' + sh.Layout.Tables[0].Columns[1].Name);
  Check(Num(other, 2, 1) = 90, 'the sum is still right');
  DeleteCols(sh, 2, 2);
  Check((Length(sh.Layout.Tables[0].Columns) = 4) and (Num(other, 2, 1) = 90), 'and taken out again');

  { what is not there }
  other.Put(3, 1, '=SUM(Sales[Nothing])');
  calc.Recalc;
  Check(other.Find(3, 1).Val.Kind = vkErr, 'an unknown column is an error');
  other.Put(3, 1, '=SUM(Nothing[Amount])');
  calc.Recalc;
  Check(other.Find(3, 1).Val.Kind = vkErr, 'an unknown table is an error');

  { through an .xlsx file and back; an .ods file gets the cells instead }
  other.Put(3, 1, '=SUM(Sales[Amount])');
  sh.Put(3, 4, '=[@Count]*[@[Unit Price]]');
  sh.Layout.Tables[0].Style := 'TableStyleMedium2';
  sh.Layout.Tables[0].RowStripes := True;
  sh.Layout.Tables[0].Filter := True;
  SaveXlsx(b, dir + 't.xlsx');
  SaveOds(b, dir + 't.ods');
  again := TWorkbook.Create;
  again.Add('x');
  LoadXlsx(again, dir + 't.xlsx');
  Check(Length(again[0].Layout.Tables) = 1, 'the table is read back');
  if Length(again[0].Layout.Tables) = 1 then
    with again[0].Layout.Tables[0] do
      Check((Name = 'Sales') and Header and Totals and Filter and RowStripes and (R2 = 5) and (C2 = 4) and (Columns[1].Name = 'Count') and
        (Style = 'TableStyleMedium2'), 'as it was');
  Check(Text(again[0], 3, 4) = '=Sales[[#This Row];[Count]]*Sales[[#This Row];[Unit Price]]', 'the short form is written in full: ' + Text(again[0], 3, 4));
  c2 := TCalc.CreateBook(again);
  c2.Recalc;
  Check((again[1].Find(3, 1).Val.Num = 90) and (again[0].Find(5, 4).Val.Num = 90), 'and calculates');
  c2.Free;
  again.Free;
  again := TWorkbook.Create;
  again.Add('x');
  LoadOds(again, dir + 't.ods');
  Check(Pos('[', Text(again[0], 3, 4) + Text(again[1], 3, 1)) = 0, 'no table references in .ods: ' + Text(again[0], 3, 4) + '  ' + Text(again[1], 3, 1));
  c2 := TCalc.CreateBook(again);
  c2.Recalc;
  Check((again[1].Find(3, 1).Val.Num = 90) and (again[0].Find(3, 4).Val.Num = 30), 'the cells say the same');
  c2.Free;
  again.Free;

  { the filter buttons of a table }
  Build;
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  sh.Layout.Tables[0].Filter := True;
  sh.Layout.Tables[0].Style := 'TableStyleMedium2';
  sh.Layout.Tables[0].RowStripes := True;
  Check(FilterAreaAt(sh, 1, 2, area) and (area.Head = 1) and (area.Last = 4) and (area.Table = 0), 'the header row has the buttons');
  before := Copy(sh.Layout.Tables);
  SetAreaCriterion(sh, area, 2, '3', True);
  Check((ApplyFilters(sh, area) = 1) and sh.Layout.RowHidden(2) and not sh.Layout.RowHidden(3) and sh.Layout.RowHidden(4)
    and not sh.Layout.RowHidden(5), 'one row passes, the totals stay');
  Check(FilteredOut(sh, 2), 'and the others are filtered out');
  Check(Num(sh, 5, 4) = 30, 'a SUBTOTAL leaves them out: ' + FloatToStr(Num(sh, 5, 4)));
  Check(not before[0].Columns[1].Filtered, 'a copy taken before is left as it was');
  SaveXlsx(b, dir + 'f.xlsx');
  again := TWorkbook.Create;
  again.Add('x');
  LoadXlsx(again, dir + 'f.xlsx');
  Check(again[0].Layout.Tables[0].Columns[1].Filtered and (again[0].Layout.Tables[0].Columns[1].Criterion = '3'), 'the choice is saved');
  again.Free;
  b.Activate;
  SetAreaCriterion(sh, area, 2, '', False);
  Check((ApplyFilters(sh, area) = 3) and not sh.Layout.RowHidden(2), 'and cleared');
  TableLook(sh.Layout.Tables[0], 1, 1, False, back, font, strong);
  Check((back = $4472C4) and (font = $FFFFFF) and strong, 'the header is coloured');
  TableLook(sh.Layout.Tables[0], 2, 1, False, back, font, strong);
  i := back;
  TableLook(sh.Layout.Tables[0], 3, 1, False, back, font, strong);
  Check((i >= 0) and (back < 0), 'and every other row');

  { a row typed under a table (with no totals row) }
  Build;
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check(TableBelow(sh, 6, 1) < 0, 'not under a totals row');
  sh.Layout.Tables[0].Totals := False;
  sh.Layout.Tables[0].R2 := 4;
  for i := 1 to 3 do sh.Put(5, i, '');
  for i := 1 to 3 do sh.Put(i + 1, 3, '=B' + IntToStr(i + 1) + '*2');
  Check((TableBelow(sh, 5, 1) = 0) and (TableBelow(sh, 5, 4) < 0) and (TableBelow(sh, 6, 1) < 0) and (TableBelow(sh, 4, 1) < 0),
    'only the row just under its columns');
  ExtendTable(sh, 0, 1);
  Check((sh.Layout.Tables[0].R2 = 5) and (sh.Find(5, 3) <> nil) and (sh.Find(5, 3).Formula <> nil) and (sh.Find(5, 3).Raw = '=B5*2'),
    'the row is added with the column''s formula');
  Check((sh.Find(5, 2) = nil) or (sh.Find(5, 2).Raw = ''), 'and no typed value is copied');
  sh.Put(5, 1, 'd');
  sh.Put(5, 2, '7');
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  SaveXlsx(b, dir + 'g.xlsx');

  { several values at once }
  Build;
  sh.Layout.Tables[0].Filter := True;
  area := TableFilterArea(sh, 0);
  pick := TStringList.Create;
  pick.Add('2'); pick.Add('4');
  SetAreaCriterion(sh, area, 2, ChoiceOf(pick), True);
  Check((ApplyFilters(sh, area) = 2) and not sh.Layout.RowHidden(2) and sh.Layout.RowHidden(3) and not sh.Layout.RowHidden(4),
    'either of two values passes');
  SaveXlsx(b, dir + 'k.xlsx');
  again := TWorkbook.Create;
  again.Add('x');
  LoadXlsx(again, dir + 'k.xlsx');
  Check(again[0].Layout.Tables[0].Columns[1].Criterion = ChoiceOf(pick), 'and is read again');
  again.Free;
  b.Activate;
  { the sheet's own AutoFilter too, with blanks, in both file kinds }
  b.Free;
  b := TWorkbook.Create;
  sh := b.Add('Data');
  b.Activate;
  sh.Put(1, 1, 'Kind'); sh.Put(2, 1, 'a'); sh.Put(3, 1, 'b'); sh.Put(5, 1, 'c'); sh.Put(5, 2, 'x');
  sh.Layout.AutoR1 := 1; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 5; sh.Layout.AutoC2 := 2;
  pick.Clear; pick.Add('a'); pick.Add('c'); pick.Add('');
  sh.Layout.SetAutoCrit(1, ChoiceOf(pick), True);
  Check((ApplyAutoFilter(sh) = 3) and sh.Layout.RowHidden(3) and not sh.Layout.RowHidden(4), 'values and blanks');
  for i := 0 to 1 do
  begin
    if i = 0 then SaveXlsx(b, dir + 'l.xlsx') else SaveOds(b, dir + 'l.ods');
    again := TWorkbook.Create;
    again.Add('x');
    if i = 0 then LoadXlsx(again, dir + 'l.xlsx') else LoadOds(again, dir + 'l.ods');
    again[0].Layout.SetRowHidden(3, False);
    again.Activate;
    Check((again[0].Layout.AutoCrit(1) >= 0) and (ApplyAutoFilter(again[0]) = 3) and again[0].Layout.RowHidden(3),
      'saved in ' + Copy('xlsxods ', 1 + i * 4, 4) + ' and read again');
    again.Free;
    b.Activate;
  end;
  pick.Free;

  { without its header row it is no table }
  DeleteRows(sh, 1, 1);
  Check(Length(sh.Layout.Tables) = 0, 'gone with its header');

  { making one: with names in the first row, and without }
  b.Free;
  b := TWorkbook.Create;
  sh := b.Add('Data');
  b.Activate;
  sh.Put(1, 1, 'Name'); sh.Put(1, 2, '2025'); sh.Put(2, 1, 'fig'); sh.Put(2, 2, '4'); sh.Put(3, 1, 'date'); sh.Put(3, 2, '6');
  g := NormRange(1, 1, 3, 2);
  Check(MakeTable(sh, g, True, 'Table1') = '', 'a table is made');
  b.SyncTables;
  Check((sh.Layout.Tables[0].Columns[0].Name = 'Name') and (sh.Layout.Tables[0].Columns[1].Name = '2025')
    and (sh.Find(1, 2).Raw = '''2025'), 'a number among the column names becomes text');
  Check(CanMakeTable(sh, NormRange(2, 2, 6, 6), True) <> '', 'not over another');
  sh.Put(6, 1, '7'); sh.Put(6, 2, '8'); sh.Put(7, 1, '9'); sh.Put(7, 2, '10');
  g := NormRange(6, 1, 7, 2);
  Check(MakeTable(sh, g, False, 'Table2') = '', 'one without names');
  b.SyncTables;
  Check((g.R1 = 6) and (g.R2 = 8) and (sh.Find(6, 1).Raw = '''Column1') and (sh.Find(7, 1).Raw = '7') and (sh.Find(8, 2).Raw = '10'),
    'gets a row of names, the data moving down');
  g := NormRange(12, 1, 12, 2);
  sh.Put(12, 1, 'x'); sh.Put(12, 2, 'y');
  Check((MakeTable(sh, g, True, 'Table3') = '') and (sh.Layout.Tables[2].R2 = 13), 'names alone get an empty row of data');
  b.SyncTables;
  SaveXlsx(b, dir + 'h.xlsx');
  { settings: a totals row, another name, and back to plain cells }
  Check(SetTableTotals(sh, 0, True) = '', 'a totals row');
  Check((sh.Layout.Tables[0].R2 = 4) and (sh.Find(4, 1).Raw = '''Total') and (sh.Find(4, 2).Formula <> nil), 'added up');
  sh.Put(20, 1, '=SUM(Table1[2025])+ROWS(Table2[#All])');
  Check(b.RenameTable(sh, 0, 'Table2') <> '', 'not another table''s name');
  Check((b.RenameTable(sh, 0, 'R2C3') <> '') and (b.RenameTable(sh, 0, 'my table') <> ''), 'nor a cell or a space');
  Check((b.RenameTable(sh, 0, 'Fruit') = '') and (sh.Find(20, 1).Formula.Text = '=SUM(Fruit[2025])+ROWS(Table2[#All])'),
    'renamed: ' + sh.Find(20, 1).Formula.Text);
  SaveXlsx(b, dir + 'i.xlsx');
  b.ConvertTable(sh, 0);
  Check((Length(sh.Layout.Tables) = 2) and (sh.Find(20, 1).Formula.Text = '=SUM($B$2:$B$3)+ROWS(Table2[#All])'),
    'converted: ' + sh.Find(20, 1).Formula.Text);
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check(Num(sh, 20, 1) = 13, 'and they still add up: ' + FloatToStr(Num(sh, 20, 1)));
  Check((SetTableTotals(sh, 0, True) = '') and (SetTableTotals(sh, 0, False) = '') and (sh.Layout.Tables[0].R2 = 8),
    'a totals row on and off again');
  SaveXlsx(b, dir + 'j.xlsx');


  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
