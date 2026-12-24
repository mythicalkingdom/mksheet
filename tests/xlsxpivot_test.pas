program xlsxpivot_test;
{ pivot tables into an Excel file and back; with a copy Excel saved, that Excel built them with the same totals
  (arguments: a folder, and the copy) }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uSheet, uWorkbook, uStyles, uPivot, uXlsx, uCalc, uCellFmt, uLimits, uFormula, uFnOpen;
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

function Book: TWorkbook;
var
  data: TSheet;
  d: TPivotDef;
  g: TPivotGrid;
  i: Integer;
  st: TCellStyle;

  procedure Row(r: Integer; const region, item: string; qty: Double);
  begin
    if region <> '' then data.Put(r, 1, '''' + region);
    data.Put(r, 2, '''' + item);
    data.Put(r, 3, NumToRaw(qty));
    data.Put(r, 4, IntToStr(2024 + r mod 2));
    { dates over two years; one row has none }
    if r <> 7 then
    begin
      data.Put(r, 5, IntToStr(45300 + (r - 2) * 130));
      st := data.Layout.StyleOf(r, 5);
      st.NumFmt := 'yyyy-mm-dd';
      data.Layout.SetStyle(r, 5, st);
    end;
  end;

  procedure Add(sheet: Integer; const name: string; r, c: Integer);
  var
    n: Integer;
  begin
    d.Name := name; d.R := r; d.C := c; d.Rows := 0; d.Cols := 0;
    Check(PivotCompute(Result, d, g) = '', 'computes ' + name);
    Check(PivotWrite(Result[sheet], d, g) = '', 'writes ' + name);
    n := Length(Result[sheet].Layout.Pivots);
    SetLength(Result[sheet].Layout.Pivots, n + 1);
    Result[sheet].Layout.Pivots[n] := d;
  end;

begin
  Result := TWorkbook.Create;
  data := Result.Add('My Data');
  Result.Add('Totals');
  Result.Add('More');
  data.Put(1, 1, '''Region'); data.Put(1, 2, '''Item'); data.Put(1, 3, '''Qty'); data.Put(1, 4, '''Year'); data.Put(1, 5, '''When');
  Row(2, 'North', 'apple', 5); Row(3, 'South', 'apple', 2.5); Row(4, 'North', 'pear', 3); Row(5, 'South', 'pear', 4);
  Row(6, 'North', 'apple', 1); Row(7, '', 'fig', 10);
  d := Default(TPivotDef);
  d.SourceSheet := data.SheetId; d.SR1 := 1; d.SC1 := 1; d.SR2 := 7; d.SC2 := 5;
  SetLength(d.RowFields, 1); d.RowFields[0] := 'Region';
  SetLength(d.Values, 1); d.Values[0].Field := 'Qty'; d.Values[0].Func := pfSum;
  Add(1, 'Plain', 1, 1);
  { a line that comes to nothing, ordered by total }
  Row(8, 'East', 'apple', 7); Row(9, 'East', 'pear', -7);
  d.SR2 := 9; d.HideZero := True; d.Sort := psLargest;
  Add(1, 'Tidy', 12, 1);
  d.SR2 := 7; d.HideZero := False; d.Sort := psLabel;
  SetLength(d.ColFields, 1); d.ColFields[0] := 'Item';
  SetLength(d.Values, 2); d.Values[1].Field := 'Qty'; d.Values[1].Func := pfCount; d.Values[1].Title := 'How many';
  SetLength(d.Filters, 1); d.Filters[0].Field := 'Year'; d.Filters[0].Hidden := '2024';
  Add(2, 'Across', 5, 1);
  d.ColFields := nil;
  d.Values := nil; SetLength(d.Values, 1); d.Values[0].Field := 'Qty'; d.Values[0].Func := pfMax;
  SetLength(d.RowFields, 2); d.RowFields[0] := 'Region'; d.RowFields[1] := 'Item';
  d.Filters := nil; SetLength(d.Filters, 1);        { a list of its own: the table above keeps the old one }
  d.Filters[0].Field := 'Item'; d.Filters[0].Hidden := 'fig';
  Add(2, 'Two deep', 20, 1);
  { filters on labels and on values }
  Result.Add('Filtered');
  d.Filters := nil; d.ColFields := nil; d.HideZero := False; d.Sort := psLabel;
  d.RowFields := nil; SetLength(d.RowFields, 1); d.RowFields[0] := 'Region';
  d.Values := nil; SetLength(d.Values, 1); d.Values[0].Field := 'Qty';
  SetLength(d.Conds, 1);
  d.Conds[0] := Default(TPivotCond); d.Conds[0].Field := 'Region'; d.Conds[0].Op := poBegins; d.Conds[0].A := 'no';
  Add(3, 'Begins', 1, 1);
  SetLength(d.Conds, 1);                             { a list of its own for the next }
  d.Conds[0].Op := poNotContains; d.Conds[0].A := 'ort';
  Add(3, 'Lacks', 20, 1);
  SetLength(d.Conds, 1);                             { a list of its own for the next }
  d.Conds[0].ByValue := True; d.Conds[0].Op := poGreater; d.Conds[0].A := '8';
  Add(3, 'Over', 40, 1);
  SetLength(d.Conds, 1);                             { a list of its own for the next }
  d.Conds[0].Op := poBetween; d.Conds[0].A := '6'; d.Conds[0].B := '9';
  Add(3, 'Range', 60, 1);
  SetLength(d.Conds, 1);                             { a list of its own for the next }
  d.Conds[0].Op := poTop; d.Conds[0].A := '1'; d.Conds[0].B := '';
  Add(3, 'Top', 80, 1);
  SetLength(d.Conds, 1);                             { a list of its own for the next }
  d.Conds[0].Op := poBottom; d.Conds[0].A := '2';
  SetLength(d.Conds, 2);
  d.Conds[1] := Default(TPivotCond); d.Conds[1].Field := 'Region'; d.Conds[1].Op := poNotEquals; d.Conds[1].A := 'north';
  Add(3, 'Both', 100, 1);
  { an inner field, a column field, months by their labels, and beside "not zero" }
  d.RowFields := nil; SetLength(d.RowFields, 2); d.RowFields[0] := 'Region'; d.RowFields[1] := 'Item';
  SetLength(d.Conds, 1); d.Conds[0] := Default(TPivotCond); d.Conds[0].Field := 'Item'; d.Conds[0].ByValue := True;
  d.Conds[0].Op := poTop; d.Conds[0].A := '1';
  Add(3, 'Inner top', 120, 1);
  d.RowFields := nil; SetLength(d.RowFields, 1); d.RowFields[0] := 'Region';
  d.ColFields := nil; SetLength(d.ColFields, 1); d.ColFields[0] := 'Item';
  SetLength(d.Conds, 1); d.Conds[0].Op := poGreater; d.Conds[0].A := '5';
  Add(3, 'Across over', 140, 1);
  d.ColFields := nil; d.RowFields := nil; SetLength(d.RowFields, 1); d.RowFields[0] := PivotGrouped('When', ppMonth);
  SetLength(d.Conds, 1); d.Conds[0] := Default(TPivotCond); d.Conds[0].Field := d.RowFields[0]; d.Conds[0].Op := poBetween;
  d.Conds[0].A := 'Feb'; d.Conds[0].B := 'Sep';
  Add(3, 'Months between', 160, 1);
  d.RowFields := nil; SetLength(d.RowFields, 1); d.RowFields[0] := 'Region'; d.HideZero := True;
  SetLength(d.Conds, 1); d.Conds[0].Field := 'Region'; d.Conds[0].ByValue := True; d.Conds[0].Op := poLess; d.Conds[0].A := '10';
  d.Conds[0].B := '';
  Add(3, 'Under and not zero', 180, 1);
  d.HideZero := False;
  d.Conds := nil;
  Result.Add('Dates');
  d.Filters := nil;
  d.RowFields := nil; SetLength(d.RowFields, 2);
  d.RowFields[0] := PivotGrouped('When', ppYear); d.RowFields[1] := PivotGrouped('When', ppMonth);
  d.Values := nil; SetLength(d.Values, 1); d.Values[0].Field := 'Qty';
  Add(4, 'Years and months', 1, 1);
  SetLength(d.RowFields, 1); d.RowFields[0] := PivotGrouped('When', ppQuarter);
  Add(4, 'Quarters', 25, 1);
  d.RowFields := nil; SetLength(d.RowFields, 1); d.RowFields[0] := 'Region';
  d.ColFields := nil; SetLength(d.ColFields, 1); d.ColFields[0] := PivotGrouped('When', ppYear);
  Add(4, 'Years across', 40, 1);
  { running totals and differences down the inner field }
  Result.Add('Running');
  d.Conds := nil; d.Filters := nil; d.ColFields := nil; d.HideZero := False; d.Sort := psLabel;
  d.SR2 := 7;
  SetLength(d.RowFields, 2); d.RowFields[0] := 'Region'; d.RowFields[1] := 'Item';
  d.Values := nil; SetLength(d.Values, 2);
  d.Values[0].Field := 'Qty'; d.Values[0].Func := pfSum; d.Values[0].Show := shRunning;
  d.Values[1].Field := 'Qty'; d.Values[1].Func := pfSum; d.Values[1].Show := shDifference; d.Values[1].Title := 'Change';
  Add(Result.Count - 1, 'Runs', 1, 1);
end;

{ ordered: LibreOffice drops the order by total and the zero-line filter when it saves a .xlsx }
function Same(const a, b: TPivotDef; ordered: Boolean): string;
var
  i: Integer;
begin
  Result := '';
  if String.Join(',', a.RowFields) <> String.Join(',', b.RowFields) then Result := 'rows ' + String.Join(',', b.RowFields)
  else if String.Join(',', a.ColFields) <> String.Join(',', b.ColFields) then Result := 'columns ' + String.Join(',', b.ColFields)
  else if Length(a.Values) <> Length(b.Values) then Result := 'values'
  else if ordered and (a.Sort <> b.Sort) then Result := 'order'
  else if ordered and (a.HideZero <> b.HideZero) then Result := 'zero lines'
  else if (a.SR2 <> b.SR2) or (a.SC2 <> b.SC2) then Result := 'source';
  if Result <> '' then exit;
  for i := 0 to High(a.Values) do
    if (a.Values[i].Func <> b.Values[i].Func) or (PivotValueTitle(a.Values[i]) <> PivotValueTitle(b.Values[i])) then
      exit('value ' + PivotValueTitle(b.Values[i]));
  { a filter on the labels of grouped dates comes back as items left out, which the totals show }
  if (Length(a.Conds) = 1) and not a.Conds[0].ByValue and (PivotPart(a.Conds[0].Field) <> ppNone) then
  begin
    if (Length(b.Conds) <> 0) or (Length(b.Filters) = 0) then exit('grouped label filter');
    exit('');
  end;
  if Length(a.Filters) <> Length(b.Filters) then exit(Format('%d filters', [Length(b.Filters)]));
  if Length(a.Conds) <> Length(b.Conds) then exit(Format('%d conditions', [Length(b.Conds)]));
  for i := 0 to High(a.Conds) do
    if (a.Conds[i].Field <> b.Conds[i].Field) or (a.Conds[i].Op <> b.Conds[i].Op) or (a.Conds[i].ByValue <> b.Conds[i].ByValue) or
       (a.Conds[i].A <> b.Conds[i].A) or (a.Conds[i].B <> b.Conds[i].B) then exit('condition on ' + b.Conds[i].Field);
  for i := 0 to High(a.Filters) do
    if (a.Filters[i].Field <> b.Filters[i].Field) or (a.Filters[i].Hidden <> b.Filters[i].Hidden) then exit('filter ' + b.Filters[i].Field);
end;

procedure Compare(const fn, what: string; rebuilt: Boolean);
var
  want, got: TWorkbook;
  left: TStringList;
  i, j, k, r, c: Integer;
  a, b: TPivotDef;
  g: TPivotGrid;
  found: Boolean;
  cell: TCell;
  x: Double;
begin
  want := Book;
  got := TWorkbook.Create; got.Add('x');
  left := TStringList.Create;
  LoadXlsx(got, fn, left);
  with TCalc.CreateBook(got) do begin Recalc; Free; end;
  Check(Pos('pivot', left.CommaText) = 0, what + ': nothing left out: ' + left.CommaText);
  { LibreOffice drops the grouping of dates, even from a file Excel saved: it has no filters on labels or values either: those tables are on the last two sheets }
  for i := 1 to 4 - 2 * Ord(what = 'LibreOffice') do
  begin
    Check(Length(got[i].Layout.Pivots) = Length(want[i].Layout.Pivots), what + Format(': %d tables on sheet %d', [Length(got[i].Layout.Pivots), i]));
    for j := 0 to High(want[i].Layout.Pivots) do
    begin
      a := want[i].Layout.Pivots[j];
      found := False;
      for k := 0 to High(got[i].Layout.Pivots) do
        if got[i].Layout.Pivots[k].Name = a.Name then
        begin
          found := True;
          b := got[i].Layout.Pivots[k];
          Check(Same(a, b, what <> 'LibreOffice') = '', what + ': ' + a.Name + ' ' + Same(a, b, what <> 'LibreOffice'));
          if (a.Name = 'Months between') and (what <> 'LibreOffice') then
          begin
            { worked out again from what was read, it says the same }
            Check(PivotCompute(got, b, g) = '', 'works out as read');
            x := g[High(g)][High(g[0])].Num;
            Check((PivotCompute(want, a, g) = '') and (Abs(x - g[High(g)][High(g[0])].Num) < 1e-9), what + ': months as read');
          end;
          if rebuilt then
          begin
            { Excel lays it out its own way: the grand total is the bottom right figure of its block }
            Check(PivotCompute(want, a, g) = '', 'computes again');
            x := 0;
            cell := got[i].Find(b.R + b.Rows - 1, b.C + b.Cols - 1);
            Check((cell <> nil) and CellNumber(cell, x) and (Abs(x - g[High(g)][High(g[0])].Num) < 1e-9),
              what + Format(': %s grand total %g, ours %g (block %d %d %dx%d)', [a.Name, x, g[High(g)][High(g[0])].Num, b.R, b.C, b.Rows, b.Cols]));
          end;
        end;
      Check(found, what + ': ' + a.Name + ' is there');
    end;
  end;
  got.Free; want.Free; left.Free;
end;

var
  b: TWorkbook;
  o, lo: string;
var
  i, n: Integer;
  pd: TPivotDef;
{ calculated fields: a formula on the totals of other columns }
procedure Calculated;
var
  book, back: TWorkbook;
  live: TCalc;
  data, out_: TSheet;
  d, e: TPivotDef;
  g, h: TPivotGrid;
  names: TStringArray;

  procedure Row(r: Integer; const region: string; qty, price: Double);
  begin
    data.Put(r, 1, '''' + region);
    data.Put(r, 2, NumToRaw(qty));
    data.Put(r, 3, NumToRaw(price));
  end;

  function Near(const c: TPivotCell; x: Double): Boolean;
  begin
    Result := (c.Kind = pcNumber) and (Abs(c.Num - x) < 1e-9);
  end;

begin
  book := TWorkbook.Create;
  data := book.Add('Data');
  out_ := book.Add('Out');
  data.Put(1, 1, '''Region'); data.Put(1, 2, '''Qty'); data.Put(1, 3, '''Unit Price');
  Row(2, 'North', 2, 10); Row(3, 'North', 3, 20); Row(4, 'South', 4, 5); Row(5, 'East', 0, 7);
  d := Default(TPivotDef);
  d.Name := 'Calc'; d.SourceSheet := data.SheetId; d.SR1 := 1; d.SC1 := 1; d.SR2 := 5; d.SC2 := 3; d.R := 1; d.C := 1;
  SetLength(d.RowFields, 1); d.RowFields[0] := 'Region';
  SetLength(d.Calcs, 3);
  d.Calcs[0].Name := 'Value'; d.Calcs[0].Formula := 'Qty*''Unit Price''';
  d.Calcs[1].Name := 'Each'; d.Calcs[1].Formula := '''Unit Price''/Qty';
  d.Calcs[2].Name := 'Taxed'; d.Calcs[2].Formula := 'Value*1.5';
  SetLength(d.Values, 4);
  d.Values[0].Field := 'Qty'; d.Values[1].Field := 'Value'; d.Values[2].Field := 'Each'; d.Values[3].Field := 'Taxed';
  names := PivotFieldNames(data, 1, 1, 5, 3);
  Check(PivotCalcCheck(book, d, names, 'Qty*2+Value') = '', 'a formula that names columns is taken');
  Check(PivotCalcCheck(book, d, names, 'Nothing*2') <> '', 'and one that names something else is not');
  Check(PivotCalcCheck(book, d, names, 'IF(Qty>1,Qty,0)') = '', 'functions are not taken for columns');
  Check(PivotCompute(book, d, g) = '', 'calculated fields compute');
  { East, North, South, then the grand total; the totals are of the columns first, then the formula }
  Check(Near(g[1][1], 0) and Near(g[1][2], 0), 'nothing sold');
  Check((g[1][3].Kind = pcText) and (g[1][3].Text = '#DIV/0!'), 'a division by nothing is said: ' + g[1][3].Text);
  Check(Near(g[2][2], 5 * 30) and Near(g[2][3], 6) and Near(g[2][4], 225), 'the formula on the totals of a group');
  Check(Near(g[4][2], 9 * 42), 'and on the grand totals, not the sum of the lines');
  d.Sort := psLargest;
  SetLength(d.Values, 1); d.Values[0].Field := 'Value';
  Check((PivotCompute(book, d, h) = '') and (h[1][0].Text = 'North') and Near(h[1][1], 150), 'ordered by a calculated value');
  d.Sort := psLabel;
  SetLength(d.Values, 4);
  d.Values[0].Field := 'Qty'; d.Values[1].Field := 'Value'; d.Values[2].Field := 'Each'; d.Values[3].Field := 'Taxed';
  Check(PivotWrite(out_, d, g) = '', 'written to the sheet');
  SetLength(out_.Layout.Pivots, 1); out_.Layout.Pivots[0] := d;
  { working one out leaves the workbook's own calculator following changes }
  live := TCalc.CreateBook(book);
  data.Put(2, 10, '=B2*2');
  live.RecalcChanged;
  PivotCompute(book, d, h);
  PivotCalcCheck(book, d, names, 'Qty*2');
  data.Put(2, 2, '7');
  live.RecalcChanged;
  Check(data.Find(2, 10).Val.Num = 14, 'formulas still follow their cells');
  data.Put(2, 2, '2');
  live.RecalcChanged;
  data.Put(2, 10, '');
  live.Free;
  SaveXlsx(book, dir + 'mkcalc-calcs.xlsx');
  back := TWorkbook.Create;
  back.Add('x');
  LoadXlsx(back, dir + 'mkcalc-calcs.xlsx');
  Check(Length(back[1].Layout.Pivots) = 1, 'read back as a pivot table');
  if Length(back[1].Layout.Pivots) = 1 then
  begin
    e := back[1].Layout.Pivots[0];
    Check((Length(e.Calcs) = 3) and (Length(e.Values) = 4), 'with its calculated fields');
    Check((PivotCompute(back, e, h) = '') and Near(h[2][2], 150) and Near(h[2][4], 225), 'that give the same figures');
  end;
  back.Free;
  book.Free;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxpivot' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  { values shown as shares come back that way }
  b := Book;
  for i := 0 to b.Count - 1 do
    if Length(b[i].Layout.Pivots) > 0 then
    begin
      pd := b[i].Layout.Pivots[0];
      pd.Values[0].Show := shOfTotal;
      b[i].Layout.Pivots[0] := pd;
    end;
  SaveXlsx(b, dir + 'shares.xlsx');
  b.Free;
  b := TWorkbook.Create;
  b.Add('x');
  LoadXlsx(b, dir + 'shares.xlsx');
  n := 0;
  for i := 0 to b.Count - 1 do
    if (Length(b[i].Layout.Pivots) > 0) and (b[i].Layout.Pivots[0].Values[0].Show = shOfTotal) then Inc(n);
  Check(n > 0, 'shares of the total are kept');
  i := b.Count - 1;
  Check((Length(b[i].Layout.Pivots) = 1) and (b[i].Layout.Pivots[0].Values[1].Show = shDifference), 'running totals and differences are kept');
  b.Free;
  b := Book;
  SaveXlsx(b, dir + 'mkcalc-pivot.xlsx');
  b.Free;
  Compare(dir + 'mkcalc-pivot.xlsx', 'ours', False);
  if ParamCount > 1 then Compare(ParamStr(2), 'Excel', True)
  else if FileExists('/usr/bin/soffice') then
  begin
    lo := dir + 'lo' + PathDelim;
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', lo, dir + 'mkcalc-pivot.xlsx'], o), 'LibreOffice opens it');
    Compare(lo + 'mkcalc-pivot.xlsx', 'LibreOffice', False);
  end;
  Calculated;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
