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
  Result.Add('Dates');
  d.Filters := nil;
  d.RowFields := nil; SetLength(d.RowFields, 2);
  d.RowFields[0] := PivotGrouped('When', ppYear); d.RowFields[1] := PivotGrouped('When', ppMonth);
  d.Values := nil; SetLength(d.Values, 1); d.Values[0].Field := 'Qty';
  Add(3, 'Years and months', 1, 1);
  SetLength(d.RowFields, 1); d.RowFields[0] := PivotGrouped('When', ppQuarter);
  Add(3, 'Quarters', 25, 1);
  d.RowFields := nil; SetLength(d.RowFields, 1); d.RowFields[0] := 'Region';
  d.ColFields := nil; SetLength(d.ColFields, 1); d.ColFields[0] := PivotGrouped('When', ppYear);
  Add(3, 'Years across', 40, 1);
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
  if Length(a.Filters) <> Length(b.Filters) then exit(Format('%d filters', [Length(b.Filters)]));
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
  { LibreOffice drops the grouping of dates, even from a file Excel saved: the tables with it are on the third sheet }
  for i := 1 to 3 - Ord(what = 'LibreOffice') do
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
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxpivot' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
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
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
