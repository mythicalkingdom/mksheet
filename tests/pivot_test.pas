program pivot_test;
{ pivot tables: the totals, the cells, rows put into the source, and keeping them in .ods }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uSheet, uWorkbook, uStyles, uPivot, uOds, uEditOps, uUndo, uChart, uLimits, uFormula, uFnOpen;
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

{ the block of a table as text: cells by '|', rows by '/' }
function Block(s: TSheet; const d: TPivotDef): string;
var
  i, j: Integer;
  c: TCell;
  t: string;
begin
  Result := '';
  for i := 0 to d.Rows - 1 do
  begin
    for j := 0 to d.Cols - 1 do
    begin
      c := s.Find(d.R + i, d.C + j);
      if c = nil then t := '' else t := c.Raw;
      if Copy(t, 1, 1) = '''' then Delete(t, 1, 1);
      if j > 0 then Result := Result + '|';
      Result := Result + t;
    end;
    Result := Result + '/';
  end;
end;

var
  b: TWorkbook;
  data, out_: TSheet;
  d: TPivotDef;
  g: TPivotGrid;
  err, s: string;

procedure Row(r: Integer; const region, item: string; qty: Integer);
begin
  if region <> '' then data.Put(r, 1, '''' + region);
  data.Put(r, 2, '''' + item);
  data.Put(r, 3, IntToStr(qty));
end;

procedure Make(const rows, cols: string; func: TPivotFunc; const hidden: string);
begin
  d.RowFields := nil;
  d.ColFields := nil;
  if rows <> '' then d.RowFields := rows.Split([',']);
  if cols <> '' then d.ColFields := cols.Split([',']);
  SetLength(d.Values, 1);
  d.Values[0].Field := 'Qty';
  d.Values[0].Func := func;
  d.Filters := nil;
  if hidden <> '' then
  begin
    SetLength(d.Filters, 1);
    d.Filters[0].Field := 'Item';
    d.Filters[0].Hidden := hidden;
  end;
  err := PivotCompute(b, d, g);
  if err = '' then err := PivotWrite(out_, d, g);
  Check(err = '', 'made: ' + err);
  s := Block(out_, d);
end;

{ one filter on the labels or the values of a row field }
procedure Cond(const field: string; byValue: Boolean; op: TPivotOp; const a, bb: string);
begin
  SetLength(d.Conds, 1);
  d.Conds[0] := Default(TPivotCond);
  d.Conds[0].Field := field;
  d.Conds[0].ByValue := byValue;
  d.Conds[0].Op := op;
  d.Conds[0].A := a;
  d.Conds[0].B := bb;
  Make(field, '', pfSum, '');
end;

var
  left: TPivotDef;
  lo, o: string;
  j, k: Integer;
  st: TCellStyle;
  w: TWorkbook;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'pivot' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  b := TWorkbook.Create;
  data := b.Add('My Data');
  out_ := b.Add('Totals');
  data.Put(1, 1, '''Region'); data.Put(1, 2, '''Item'); data.Put(1, 3, '''Qty');
  Row(2, 'North', 'apple', 5); Row(3, 'South', 'apple', 2); Row(4, 'north', 'pear', 3); Row(5, 'South', 'pear', 4);
  Row(6, 'North', 'apple', 1); Row(7, '', 'fig', 10);
  d := Default(TPivotDef);
  d.Name := 'Pivot 1';
  d.SourceSheet := data.SheetId; d.SR1 := 1; d.SC1 := 1; d.SR2 := 7; d.SC2 := 3;
  d.R := 1; d.C := 1;
  Make('Region', '', pfSum, '');
  Check(s = 'Region|Sum of Qty/North|9/South|6/(blank)|10/Grand total|25/', 'one row field: ' + s);
  Make('Region,Item', '', pfSum, '');
  Check(s = 'Region|Item|Sum of Qty/North|apple|6/|pear|3/North total||9/South|apple|2/|pear|4/South total||6/(blank)|fig|10/(blank) total||10/Grand total||25/',
    'two row fields with subtotals: ' + s);
  Make('Region', 'Item', pfSum, '');
  Check(s = 'Item|apple|fig|pear|Total/Region|Sum of Qty|Sum of Qty|Sum of Qty|Sum of Qty/North|6||3|9/South|2||4|6/(blank)||10||10/Grand total|8|10|7|25/',
    'rows by columns: ' + s);
  Make('Item', '', pfAverage, '');
  Check(Pos('apple|2.6666666666', s) > 0, 'an average: ' + s);
  Make('Region', '', pfCount, '');
  Check(Pos('North|3/', s) > 0, 'a count: ' + s);
  Make('Region', '', pfMax, 'fig'#10'pear');
  Check(s = 'Region|Sum of Qty/North|5/South|2/Grand total|5/'.Replace('Sum', 'Max'), 'items left out, and the smaller block clears the larger: ' + s);
  Check((out_.Find(5, 1) = nil) and (out_.Find(4, 3) = nil), 'nothing is left of the larger one');
  Make('', '', pfSum, '');
  Check(s = '|Sum of Qty/Grand total|25/', 'no row field: ' + s);
  Make('Region', '', pfSum, '');

  { shown as shares of a total }
  Make('Region', 'Item', pfSum, '');
  d.Values[0].Show := shOfTotal;
  err := PivotCompute(b, d, g);
  Check((err = '') and (Abs(g[2][1].Num - 6 / 25) < 1e-9) and (g[2][1].NumFmt = '0.00%') and (Abs(g[5][4].Num - 1) < 1e-9), 'of the grand total');
  d.Values[0].Show := shOfRow;
  err := PivotCompute(b, d, g);
  Check((err = '') and (Abs(g[2][1].Num - 6 / 9) < 1e-9) and (Abs(g[2][4].Num - 1) < 1e-9), 'of the row');
  d.Values[0].Show := shOfColumn;
  err := PivotCompute(b, d, g);
  Check((err = '') and (Abs(g[2][1].Num - 6 / 8) < 1e-9) and (Abs(g[5][1].Num - 1) < 1e-9), 'of the column');
  d.Values[0].Show := shPlain;
  Make('Region', '', pfSum, '');

  { order by total, and lines that come to nothing }
  Row(8, 'East', 'apple', 7); Row(9, 'East', 'pear', -7);
  d.SR2 := 9;
  d.Sort := psLargest;
  Make('Region', '', pfSum, '');
  Check(s = 'Region|Sum of Qty/(blank)|10/North|9/South|6/East|0/Grand total|25/', 'largest first: ' + s);
  d.Sort := psSmallest; d.HideZero := True;
  Make('Region', '', pfSum, '');
  Check(s = 'Region|Sum of Qty/South|6/North|9/(blank)|10/Grand total|25/', 'smallest first, without the zero line: ' + s);
  Make('Region,Item', '', pfSum, '');
  Check(Pos('South|apple|2/|pear|4/South total||6/North|pear|3/|apple|6/', s) > 0, 'ordered within and between groups: ' + s);
  Check((Pos('East|pear|-7', s) > 0) and (Pos('East total||0', s) > 0), 'a group of zero whose lines are not zero stays: ' + s);
  d.Sort := psLabel; d.HideZero := False;
  d.SR2 := 7;
  data.Remove(8, 1); data.Remove(8, 2); data.Remove(8, 3); data.Remove(9, 1); data.Remove(9, 2); data.Remove(9, 3);
  Make('Region', '', pfSum, '');

  { rows added below the data are taken in, as far as a gap or a line of totals }
  Row(8, 'North', 'fig', 1); Row(9, 'South', 'fig', 1); Row(11, 'North', 'fig', 100);
  Check((PivotGrowSource(b, d) = 2) and (d.SR2 = 9), 'two rows taken, not the one past the gap: ' + IntToStr(d.SR2));
  data.Put(10, 3, '=SUM(C2:C9)');
  Check(PivotGrowSource(b, d) = 0, 'a line of totals is no data');
  data.Put(10, 3, '=C9*2');
  Check((PivotGrowSource(b, d) = 2) and (d.SR2 = 11), 'other formulas are');
  d.SR2 := 12;
  data.Put(13, 3, '5');
  Check(PivotGrowSource(b, d) = 0, 'nothing joins past an empty last row');
  d.SR2 := 7;
  for k := 8 to 13 do
    for j := 1 to 3 do data.Remove(k, j);

  { filters on labels and on values }
  Make('Region', '', pfSum, '');
  Check(s = 'Region|Sum of Qty/North|9/South|6/(blank)|10/Grand total|25/', 'unfiltered: ' + s);
  Cond('Region', False, poBegins, 'no', '');
  Check(s = 'Region|Sum of Qty/North|9/Grand total|9/', 'label begins: ' + s);
  Cond('Region', False, poNotContains, 'ORT', '');
  Check(s = 'Region|Sum of Qty/South|6/(blank)|10/Grand total|16/', 'label does not contain: ' + s);
  Cond('Region', False, poLess, 'p', '');
  Check(s = 'Region|Sum of Qty/North|9/Grand total|9/', 'label before: ' + s);
  Cond('Region', True, poGreater, '8', '');
  Check(s = 'Region|Sum of Qty/North|9/(blank)|10/Grand total|19/', 'value greater: ' + s);
  Cond('Region', True, poBetween, '6', '9');
  Check(s = 'Region|Sum of Qty/North|9/South|6/Grand total|15/', 'value between: ' + s);
  Cond('Region', True, poTop, '1', '');
  Check(s = 'Region|Sum of Qty/(blank)|10/Grand total|10/', 'top 1: ' + s);
  Cond('Region', True, poBottom, '2', '');
  Check(s = 'Region|Sum of Qty/North|9/South|6/Grand total|15/', 'bottom 2: ' + s);
  d.Conds := nil;

  { grouped by date: 2024 and 2025, one row with no date }
  data.Put(1, 4, '''When');
  data.Put(2, 4, '45306'); data.Put(3, 4, '45400'); data.Put(4, 4, '45672'); data.Put(5, 4, '45306'); data.Put(6, 4, '45950');
  for k := 2 to 6 do
  begin
    st := data.Layout.StyleOf(k, 4);
    st.NumFmt := 'yyyy-mm-dd';
    data.Layout.SetStyle(k, 4, st);
  end;
  d.SC2 := 4;
  Check(PivotHasDates(data, d, 'When') and not PivotHasDates(data, d, 'Region'), 'which columns hold dates');
  Make(PivotGrouped('When', ppYear), '', pfSum, '');
  Check(s = 'When (year)|Sum of Qty/2024|11/2025|4/(blank)|10/Grand total|25/', 'by year: ' + s);
  Make(PivotGrouped('When', ppQuarter), '', pfSum, '');
  Check(s = 'When (quarter)|Sum of Qty/Qtr1|12/Qtr2|2/Qtr4|1/(blank)|10/Grand total|25/', 'by quarter: ' + s);
  Make(PivotGrouped('When', ppYear) + ',' + PivotGrouped('When', ppMonth), '', pfSum, '');
  Check(Pos('When (year)|When (month)|Sum of Qty/2024|Jan|9/|Apr|2/2024 total||11/2025|Jan|3/|Oct|1/', s) = 1, 'years then months: ' + s);
  Make('Region', PivotGrouped('When', ppMonth), pfSum, '');
  Check(Pos('When (month)|Jan|Apr|Oct|', s) = 1, 'months across, in the order of the year: ' + s);
  SetLength(out_.Layout.Pivots, 1);
  out_.Layout.Pivots[0] := d;
  SaveOds(b, dir + 'g.ods');
  w := TWorkbook.Create; w.Add('x');
  LoadOds(w, dir + 'g.ods');
  Check((Length(w[1].Layout.Pivots) = 1) and (w[1].Layout.Pivots[0].ColFields[0] = PivotGrouped('When', ppMonth)), 'the grouping is kept in .ods');
  w.Free;
  { LibreOffice puts a date format on the column, not on each cell }
  if FileExists('/usr/bin/soffice') then
  begin
    RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'lodates', dir + 'g.ods'], s);
    w := TWorkbook.Create; w.Add('x');
    LoadOds(w, dir + 'lodates/g.ods');
    Check(PivotHasDates(w[0], d, 'When'), 'dates saved by LibreOffice are still dates');
    w.Free;
  end;
  SheetDirectory := b;             { loading the other book took this over }
  out_.Layout.Pivots := nil;
  d.SC2 := 3;
  for k := 1 to 6 do data.Remove(k, 4);
  Make('Region', '', pfSum, '');

  { rows put into the data, and a column before it, move the source }
  SetLength(out_.Layout.Pivots, 1);
  out_.Layout.Pivots[0] := d;
  InsertRows(data, 3, 1);
  Row(3, 'West', 'kiwi', 100);
  InsertCols(data, 1, 1);
  d := out_.Layout.Pivots[0];
  Check((d.SR2 = 8) and (d.SC1 = 2) and (d.SC2 = 4), 'the source follows: ' + Format('%d %d %d', [d.SR2, d.SC1, d.SC2]));
  Make('Region', '', pfSum, '');
  Check(Pos('West|100/(blank)', s) > 0, 'a new item: ' + s);
  out_.Layout.Pivots[0] := d;
  InsertRows(out_, 1, 2);
  Check((out_.Layout.Pivots[0].R = 3) and (out_.Layout.PivotAt(3, 1) = 0), 'the table moves with rows');

  d := out_.Layout.Pivots[0];
  d.Values[0].Show := shOfColumn;
  out_.Layout.Pivots[0] := d;
  SaveOds(b, dir + 'p.ods');
  w := TWorkbook.Create; w.Add('x');
  LoadOds(w, dir + 'p.ods');
  Check(Length(w[1].Layout.Pivots) = 1, 'kept in .ods');
  Check(w[1].Layout.Pivots[0].Values[0].Show = shOfColumn, 'with how its values are shown');
  if Length(w[1].Layout.Pivots) = 1 then
  begin
    left := w[1].Layout.Pivots[0];
    Check((left.R = 3) and (left.C = 1) and (left.SR2 = 8) and (left.SC1 = 2) and (Length(left.RowFields) = 1) and
      (left.Values[0].Func = pfSum) and (left.SourceSheet = w[0].SheetId), 'as it was');
  end;
  w.Free;
  { filters and several fields, through LibreOffice }
  d := out_.Layout.Pivots[0];
  Make('Region', 'Item', pfAverage, 'fig');
  SetLength(d.Values, 2);
  d.Values[1].Field := 'Qty'; d.Values[1].Func := pfCount;
  out_.Layout.Pivots[0] := d;
  SaveOds(b, dir + 'p2.ods');
  if FileExists('/usr/bin/soffice') then
  begin
    lo := dir + 'lo' + PathDelim;
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', lo, dir + 'p2.ods'], o), 'LibreOffice opens it');
    w := TWorkbook.Create; w.Add('x');
    LoadOds(w, lo + 'p2.ods');
    Check(Length(w[1].Layout.Pivots) = 1, 'and keeps the pivot table');
    if Length(w[1].Layout.Pivots) = 1 then
    begin
      left := w[1].Layout.Pivots[0];
      Check((Length(left.RowFields) = 1) and (left.RowFields[0] = 'Region') and (Length(left.ColFields) = 1) and (Length(left.Values) = 2) and
        (left.Values[0].Func = pfAverage) and (left.Values[1].Func = pfCount), 'with its fields');
      Check((Length(left.Filters) = 1) and (left.Filters[0].Hidden = 'fig'), 'and its filter');
    end;
    w.Free;
  end;
  b.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
