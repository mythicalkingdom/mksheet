{ SPDX-License-Identifier: GPL-3.0-or-later }
program chart_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uEditOps, uUndo, uChart;
type
  TM = class
    function Measure(const s: string; size: Integer; bold: Boolean): Double;
  end;

function TM.Measure(const s: string; size: Integer; bold: Boolean): Double;
begin
  Result := Length(s) * size * 0.55;
end;

var
  Fails, Total: Integer;
  m: TM;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

function CountKind(const l: TDrawList; k: TDrawKind; color: Integer = -99): Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to High(l) do
    if (l[i].Kind = k) and ((color = -99) or (l[i].Color = color)) then Inc(Result);
end;

function HasText(const l: TDrawList; const s: string): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(l) do
    if (l[i].Kind = dkText) and (l[i].Text = s) then exit(True);
  Result := False;
end;

{ everything drawn stays inside the chart }
function Inside(const l: TDrawList; w, h: Double): Boolean;
var
  i, k: Integer;
begin
  Result := True;
  for i := 0 to High(l) do
    case l[i].Kind of
      dkRect, dkFrame, dkLine:
        if (l[i].X1 < -0.5) or (l[i].X2 > w + 0.5) or (l[i].Y1 < -0.5) or (l[i].Y2 > h + 0.5) then Result := False;
      dkPoly:
        for k := 0 to High(l[i].Pts) do
          if (l[i].Pts[k].X < -0.5) or (l[i].Pts[k].X > w + 0.5) or (l[i].Pts[k].Y < -0.5) or (l[i].Pts[k].Y > h + 0.5) then Result := False;
      dkText, dkDot:
        if (l[i].X1 < 0) or (l[i].X1 > w) or (l[i].Y1 < 0) or (l[i].Y1 > h) then Result := False;
    end;
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh, s2, back: TSheet;
  u: TUndoStack;
  d, e: TChartDef;
  data: TChartData;
  l: TDrawList;
  inRows, firstRow, firstCol: Boolean;
  g: TRange;
  id, i: Integer;
  k: TChartKind;
  lg: TChartLegend;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  m := TM.Create;
  book := TWorkbook.Create;
  sh := book.Add('Data');
  s2 := book.Add('Other');
  calc := TCalc.CreateBook(book);
  sh.Put(1, 1, '''Month'); sh.Put(1, 2, '''North'); sh.Put(1, 3, '''South');
  sh.Put(2, 1, '''Jan'); sh.Put(2, 2, '10'); sh.Put(2, 3, '20');
  sh.Put(3, 1, '''Feb'); sh.Put(3, 2, '30'); sh.Put(3, 3, '=B3-40');
  sh.Put(4, 1, '''Mar'); sh.Put(4, 2, '25'); sh.Put(4, 3, '''n/a');
  calc.Recalc;

  g := NormRange(1, 1, 4, 3);
  GuessChartBlock(sh, g, inRows, firstRow, firstCol);
  Check((not inRows) and firstRow and firstCol, 'the block has names in its first row and column, series in columns');
  d := NewChart(ckColumn);
  ChartFromBlock(sh, g, inRows, firstRow, firstCol, d);
  Check((Length(d.Series) = 2) and (d.Categories.R1 = 2) and (d.Categories.R2 = 4) and (d.Series[1].Values.C1 = 3), 'two series');
  data := ReadChartData(book, sh, d);
  Check((data.Points = 3) and (data.Cats[1] = 'Feb') and (data.Series[1].Name = 'South'), 'names and categories');
  Check((data.Series[1].V[1] = -10) and not data.Series[1].Has[2] and data.Series[0].Has[2], 'values: a formula, and text is a gap');
  Check(ChartToBlock(d, id, g, inRows, firstRow, firstCol) and (id = sh.SheetId) and (g.R1 = 1) and (g.C1 = 1) and (g.R2 = 4) and
    (g.C2 = 3) and firstRow and firstCol and not inRows, 'the block is found again');

  { series in rows }
  e := NewChart(ckLine);
  ChartFromBlock(sh, NormRange(1, 1, 4, 3), True, True, True, e);
  Check((Length(e.Series) = 3) and (e.Categories.R1 = 1) and (e.Categories.C1 = 2) and (e.Series[0].NameRef.C1 = 1), 'series in rows');
  Check(ChartToBlock(e, id, g, inRows, firstRow, firstCol) and inRows and (g.C1 = 1) and (g.R2 = 4), 'and found again');

  d.Title := 'Sales';
  d.XTitle := 'Month';
  d.YTitle := 'Units';
  l := LayoutChart(data, d, 480, 300, @m.Measure);
  Check(HasText(l, 'Sales') and HasText(l, 'Month') and HasText(l, 'Units') and HasText(l, 'Jan') and HasText(l, 'South'), 'titles and names are written');
  { three north bars and two south ones, and the legend's square for each }
  Check((CountKind(l, dkRect, ChartColor(0)) = 4) and (CountKind(l, dkRect, ChartColor(1)) = 3), 'one bar for each number');
  Check(HasText(l, '-20') or HasText(l, '-10'), 'the axis goes below zero');

  { every kind, stacked or not, every legend place, big and tiny, stays inside }
  for k := Low(TChartKind) to High(TChartKind) do
    for lg := Low(TChartLegend) to High(TChartLegend) do
    begin
      d.Kind := k;
      d.Legend := lg;
      d.Labels := Ord(lg) mod 2 = 1;
      d.Stacked := Ord(lg) >= 2;
      ChartFromBlock(sh, NormRange(1, 1, 4, 3), False, True, True, d);
      data := ReadChartData(book, sh, d);
      for i := 0 to 2 do
      begin
        l := LayoutChart(data, d, 480 - i * 210, 300 - i * 125, @m.Measure);
        if i < 2 then Check(Inside(l, 480 - i * 210, 300 - i * 125), Format('%s legend %d size %d stays inside', [ChartKindNames[k], Ord(lg), i]))
        else Check(Length(l) >= 2, 'a tiny chart does not fail');
      end;
    end;

  { pie and scatter specifics }
  d := NewChart(ckPie);
  ChartFromBlock(sh, NormRange(1, 1, 4, 2), False, True, True, d);
  l := LayoutChart(ReadChartData(book, sh, d), d, 400, 300, @m.Measure);
  Check((CountKind(l, dkPoly) = 3) and HasText(l, 'Mar'), 'a slice for each positive number, named in the legend');
  d := NewChart(ckScatter);
  sh.Put(6, 1, '1'); sh.Put(6, 2, '5'); sh.Put(7, 1, '3'); sh.Put(7, 2, '9'); sh.Put(8, 1, '10'); sh.Put(8, 2, '2');
  ChartFromBlock(sh, NormRange(6, 1, 8, 2), False, False, False, d);
  data := ReadChartData(book, sh, d);
  Check((Length(data.Series) = 1) and (data.Series[0].X[2] = 10) and (data.Series[0].V[2] = 2), 'a scatter takes its x from the first column');
  l := LayoutChart(data, d, 400, 300, @m.Measure);
  Check(CountKind(l, dkDot) = 3, 'three points');
  Check(ChartToBlock(d, id, g, inRows, firstRow, firstCol) and (g.C1 = 1) and (g.C2 = 2), 'the scatter block is found again');
  e := d;
  ChartFromBlock(sh, g, inRows, firstRow, firstCol, e);
  Check((Length(e.Series) = 1) and (e.Series[0].XValues.C1 = 1) and (e.Series[0].Values.C1 = 2) and (e.Series[0].Values.R1 = 6),
    'and its choices give the same series');

  { nothing to show }
  d := NewChart(ckColumn);
  l := LayoutChart(ReadChartData(book, sh, d), d, 300, 200, @m.Measure);
  Check(HasText(l, 'No data'), 'an empty chart says so');

  { rows and columns move the data, on the chart's own sheet and on another }
  d := NewChart(ckColumn);
  ChartFromBlock(sh, NormRange(1, 1, 4, 3), False, True, True, d);
  d.Name := sh.Layout.NewChartName;
  d.Row := 6; d.Col := 5;
  sh.Layout.AddChart(d);
  s2.Layout.AddChart(d);
  u := TUndoStack.Create(book);
  u.RememberAll('Insert rows', sh);
  InsertRows(sh, 3, 3);
  e := s2.Layout.Chart(0);
  Check((e.Series[0].Values.R1 = 2) and (e.Series[0].Values.R2 = 7), 'the other sheet''s chart follows');
  e := sh.Layout.Chart(0);
  Check((e.Row = 9) and (e.Series[0].Values.R2 = 7) and (e.Categories.R2 = 7), 'and its own moves too');
  Check(u.Undo(back) and (back = sh), 'undo');
  Check((sh.Layout.Chart(0).Row = 6) and (sh.Layout.Chart(0).Series[0].Values.R2 = 4) and (s2.Layout.Chart(0).Series[0].Values.R2 = 4),
    'both charts are as before');
  Check(u.Redo(back) and (s2.Layout.Chart(0).Series[0].Values.R2 = 7), 'and redo');
  Check(u.Undo(back), 'undo again');
  u.RememberAll('Delete columns', sh);
  DeleteCols(sh, 2, 2);
  e := s2.Layout.Chart(0);
  Check((e.Series[0].Values.R1 = 0) and (e.Series[1].Values.C1 = 2), 'a deleted series has no cells, the next moves left');
  Check(u.Undo(back) and (s2.Layout.Chart(0).Series[0].Values.C1 = 2), 'undone');

  { a chart of its own entry: add, then undo; a cell edit's undo leaves charts alone }
  u.RememberCharts('Delete chart', sh);
  sh.Layout.DeleteChart(0);
  u.Remember('Edit', sh, NormRange(2, 2, 2, 2));
  sh.Put(2, 2, '99');
  Check(u.Undo(back) and (sh.Layout.ChartCount = 0), 'the edit undone, the chart still gone');
  Check(u.Undo(back) and (sh.Layout.ChartCount = 1) and (sh.Layout.Chart(0).Name = 'Chart 1'), 'the chart comes back');
  Check(sh.Layout.NewChartName = 'Chart 2', 'a new name');

  u.Free;
  calc.Free;
  book.Free;
  m.Free;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
