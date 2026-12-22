{ SPDX-License-Identifier: GPL-3.0-or-later }
program chart_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uEditOps, uUndo, uChart, uOds, uXlsx, Math;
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
  fn: string;
{ the further kinds: made from blocks of cells, and through both file formats }
procedure MoreKinds;
const
  Kinds: array[0..5] of TChartKind = (ckColumnLine, ckDoughnut, ckRadar, ckBubble, ckStock, ckStock);
var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  d: TChartDef;
  i, r, c, id: Integer;
  g: TRange;
  inRows, fr, fc: Boolean;
  fn, what, keep: string;
  pass: Integer;

  procedure Row(r, c: Integer; const cells: array of string);
  var
    k: Integer;
  begin
    for k := 0 to High(cells) do sh.Put(r, c + k, cells[k]);
  end;

  procedure Verify;
  var
    i: Integer;
    d: TChartDef;
    what: string;
  begin
    sh := book[0];
    Check(sh.Layout.ChartCount = 6, fn + ': six more charts: ' + IntToStr(sh.Layout.ChartCount));
    if sh.Layout.ChartCount <> 6 then exit;
    for i := 0 to 5 do
    begin
      d := sh.Layout.Chart(i);
      what := ExtractFileExt(fn) + ' ' + ChartKindNames[Kinds[i]] + ' ' + IntToStr(i);
      Check(d.Kind = Kinds[i], what + ': kind, got ' + ChartKindNames[d.Kind]);
      case i of
        0: Check((Length(d.Series) = 3) and (d.Series[2].Values.C1 = 4) and (d.Series[0].Values.C1 = 2) and (d.Series[2].Color = -1),
             what + ': the line stays last');
        1: Check((Length(d.Series) = 3) and (d.Categories.R2 = 4), what + ': three rings');
        2: Check((Length(d.Series) = 3) and (d.Series[1].NameRef.C1 = 3), what + ': series');
        3: Check((Length(d.Series) = 2) and (d.Series[0].XValues.C1 = 7) and (d.Series[0].Values.C1 = 8) and (d.Series[0].Sizes.C1 = 9) and
             (d.Series[1].XValues.C1 = 7) and (d.Series[1].Values.C1 = 10) and (d.Series[1].Sizes.C1 = 11) and (d.Series[1].NameRef.C1 = 10),
             what + ': x, y and sizes');
        4: Check((Length(d.Series) = 4) and (d.Series[0].Values.C1 = 2) and (d.Series[1].Values.C1 = 3) and (d.Series[2].Values.C1 = 4) and
             (d.Series[3].Values.C1 = 5), what + ': open, high, low, close in order');
        5: Check((Length(d.Series) = 3) and (d.Series[0].Values.C1 = 3) and (d.Series[1].Values.C1 = 4) and (d.Series[2].Values.C1 = 5),
             what + ': high, low, close in order');
      end;
    end;
  end;

begin
  book := TWorkbook.Create;
  book.Add('More');
  calc := TCalc.CreateBook(book);
  sh := book[0];
  Row(1, 1, ['Month', 'North', 'South', 'Target']);
  Row(2, 1, ['Jan', '10', '20', '25']);
  Row(3, 1, ['Feb', '30', '15', '32']);
  Row(4, 1, ['Mar', '25', '18', '40']);
  Row(1, 7, ['x', 'Apples', 'size', 'Pears', 'size']);
  Row(2, 7, ['1', '10', '3', '20', '5']);
  Row(3, 7, ['2', '25', '9', '12', '2']);
  Row(4, 7, ['4', '18', '6', '30', '8']);
  Row(7, 1, ['Day', 'Open', 'High', 'Low', 'Close']);
  Row(8, 1, ['Mon', '50', '58', '47', '55']);
  Row(9, 1, ['Tue', '55', '57', '49', '51']);
  Row(10, 1, ['Wed', '51', '63', '50', '62']);
  Row(11, 1, ['Thu', '62', '66', '58', '59']);
  calc.Recalc;
  for i := 0 to 5 do
  begin
    d := NewChart(Kinds[i]);
    case i of
      0, 1, 2: g := NormRange(1, 1, 4, 4);
      3: g := NormRange(1, 7, 4, 11);
      4: g := NormRange(7, 1, 11, 5);
    else g := NormRange(7, 3, 11, 5);
    end;
    ChartFromBlock(sh, g, False, True, (i < 3) or (i = 4), d);
    if Kinds[i] = ckStock then d.Legend := lgBottom;
    Check(ChartToBlock(d, id, g, inRows, fr, fc) and (g.C2 >= 4) and not inRows and fr, ChartKindNames[Kinds[i]] + ': back to its block');
    d.Name := 'M' + IntToStr(i);
    d.Title := ChartKindNames[Kinds[i]];
    d.Row := 13 + i * 15; d.Col := 1; d.W := 300; d.H := 200;
    sh.Layout.AddChart(d);
  end;
  for pass := 0 to 1 do
  begin
    if pass = 0 then fn := GetTempDir + 'chart_more_' + IntToStr(Random(1000000)) + '.ods'
    else fn := ChangeFileExt(fn, '.xlsx');
    if pass = 0 then SaveOds(book, fn) else SaveXlsx(book, fn);
    keep := ParamStr(3 + pass);
    calc.Free;
    book.Free;
    book := TWorkbook.Create;
    book.Add('x');
    calc := TCalc.CreateBook(book);
    if pass = 0 then LoadOds(book, fn) else LoadXlsx(book, fn);
    calc.Recalc;
    if keep = '' then DeleteFile(fn) else RenameFile(fn, keep);
    Verify;
  end;
  calc.Free;
  book.Free;
end;

{ percent stacking, 3D looks and stock charts with volume, through both formats }
procedure Variations;
const
  N = 9;
  Kinds: array[0..N - 1] of TChartKind = (ckColumn, ckBar, ckArea, ckColumn, ckLine, ckPie, ckColumn, ckStock, ckStock);
var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  d: TChartDef;
  i, pass: Integer;
  g: TRange;
  fn, keep: string;

  procedure Row(r, c: Integer; const cells: array of string);
  var
    k: Integer;
  begin
    for k := 0 to High(cells) do sh.Put(r, c + k, cells[k]);
  end;

  { which of the variations chart i has }
  function Percent(i: Integer): Boolean;
  begin
    Result := i <= 2;
  end;

  function Deep(i: Integer): Boolean;
  begin
    Result := (i >= 3) and (i <= 6) or (i = 0);
  end;

  procedure Verify;
  var
    i: Integer;
    d: TChartDef;
    what: string;
  begin
    sh := book[0];
    Check(sh.Layout.ChartCount = N, fn + ': variations: ' + IntToStr(sh.Layout.ChartCount));
    if sh.Layout.ChartCount <> N then exit;
    for i := 0 to N - 1 do
    begin
      d := sh.Layout.Chart(i);
      what := ExtractFileExt(fn) + ' variation ' + IntToStr(i) + ' ' + ChartKindNames[Kinds[i]];
      Check(d.Kind = Kinds[i], what + ': kind, got ' + ChartKindNames[d.Kind]);
      Check(d.Percent = Percent(i), what + ': percent');
      Check(d.Depth = Deep(i), what + ': 3D');
      Check(d.Volume = (i >= 7), what + ': volume');
      if i = 6 then Check(not d.Stacked, what + ': not stacked');
      if i = 7 then Check((Length(d.Series) = 5) and (d.Series[0].Values.C1 = 2) and (d.Series[1].Values.C1 = 3) and
        (d.Series[2].Values.C1 = 4) and (d.Series[3].Values.C1 = 5) and (d.Series[4].Values.C1 = 6),
        what + ': volume, open, high, low, close in order');
      if i = 8 then Check((Length(d.Series) = 4) and (d.Series[0].Values.C1 = 2) and (d.Series[1].Values.C1 = 4) and
        (d.Series[2].Values.C1 = 5) and (d.Series[3].Values.C1 = 6), what + ': volume, high, low, close in order');
    end;
  end;

begin
  book := TWorkbook.Create;
  book.Add('Var');
  calc := TCalc.CreateBook(book);
  sh := book[0];
  Row(1, 1, ['Month', 'North', 'South', 'East']);
  Row(2, 1, ['Jan', '10', '20', '30']);
  Row(3, 1, ['Feb', '30', '15', '5']);
  Row(4, 1, ['Mar', '25', '25', '50']);
  Row(7, 1, ['Day', 'Volume', 'Open', 'High', 'Low', 'Close']);
  Row(8, 1, ['Mon', '1200', '50', '58', '47', '55']);
  Row(9, 1, ['Tue', '900', '55', '57', '49', '51']);
  Row(10, 1, ['Wed', '2100', '51', '63', '50', '62']);
  Row(11, 1, ['Thu', '1500', '62', '66', '58', '59']);
  calc.Recalc;
  for i := 0 to N - 1 do
  begin
    d := NewChart(Kinds[i]);
    if i < 7 then g := NormRange(1, 1, 4, 4) else g := NormRange(7, 1, 11, 6);
    ChartFromBlock(sh, g, False, True, True, d);
    if i = 8 then
    begin
      { leave the open out: volume, high, low, close }
      d.Series[1] := d.Series[2];
      d.Series[2] := d.Series[3];
      d.Series[3] := d.Series[4];
      SetLength(d.Series, 4);
    end;
    d.Stacked := Percent(i);
    d.Percent := Percent(i);
    d.Depth := Deep(i);
    d.Volume := i >= 7;
    d.Name := 'V' + IntToStr(i);
    d.Title := 'Variation ' + IntToStr(i);
    d.Row := 13 + i * 15; d.Col := 1; d.W := 300; d.H := 200;
    sh.Layout.AddChart(d);
  end;
  fn := GetTempDir + 'chart_var_' + IntToStr(Random(1000000));
  for pass := 0 to 1 do
  begin
    { xlsx first: it can be kept and looked at even when the other fails }
    if pass = 0 then fn := fn + '.xlsx' else fn := ChangeFileExt(fn, '.ods');
    if pass = 0 then SaveXlsx(book, fn) else SaveOds(book, fn);
    keep := ParamStr(5 + pass);
    calc.Free;
    book.Free;
    book := TWorkbook.Create;
    book.Add('x');
    calc := TCalc.CreateBook(book);
    if pass = 0 then LoadXlsx(book, fn) else LoadOds(book, fn);
    calc.Recalc;
    if keep = '' then DeleteFile(fn) else RenameFile(fn, keep);
    Verify;
  end;
  calc.Free;
  book.Free;
end;

{ a right hand axis, trend lines and colours, through both formats }
procedure SeriesLooks;
const
  N = 4;
  Kinds: array[0..N - 1] of TChartKind = (ckColumn, ckLine, ckColumnLine, ckScatter);
var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  d: TChartDef;
  i, pass, s: Integer;
  fn, keep: string;

  procedure Row(r, c: Integer; const cells: array of string);
  var
    k: Integer;
  begin
    for k := 0 to High(cells) do sh.Put(r, c + k, cells[k]);
  end;

  function Wanted(i, s: Integer): TChartTrend;
  begin
    Result := trNone;
    case i of
      0: if s = 0 then Result := trLinear else if s = 1 then Result := trAverage;
      1: if s = 0 then Result := trExponential else if s = 2 then Result := trLogarithmic;
      2: if s = 0 then Result := trPower;
      3: if s = 1 then Result := trLinear;
    end;
  end;

  { the height of the highest axis label at one side; the title and legend are left off }
  function TopLabel(d: TChartDef; atRight: Boolean): Double;
  var
    l: TDrawList;
    m: TM;
    k: Integer;
  begin
    d.Title := '';
    d.Legend := lgNone;
    m := TM.Create;
    l := LayoutChart(ReadChartData(book, sh, d), d, 400, 300, @m.Measure);
    m.Free;
    Result := 1000;
    for k := 0 to High(l) do
      if (l[k].Kind = dkText) and (((l[k].X1 < 80) and not atRight) or ((l[k].X1 > 320) and atRight)) and (l[k].Text <> '') and (l[k].Text[1] in ['0'..'9']) then
        Result := Min(Result, l[k].Y1);
  end;

  procedure Verify;
  var
    i, s: Integer;
    d: TChartDef;
    what: string;
  begin
    sh := book[0];
    Check(sh.Layout.ChartCount = N, fn + ': series looks: ' + IntToStr(sh.Layout.ChartCount));
    if sh.Layout.ChartCount <> N then exit;
    for i := 0 to N - 1 do
    begin
      d := sh.Layout.Chart(i);
      what := ExtractFileExt(fn) + ' looks ' + ChartKindNames[Kinds[i]];
      Check(d.Kind = Kinds[i], what + ': kind, got ' + ChartKindNames[d.Kind]);
      if i = 3 then s := 2 else s := 3;
      Check(Length(d.Series) = s, what + ': series ' + IntToStr(Length(d.Series)));
      for s := 0 to High(d.Series) do
      begin
        Check(d.Series[s].Values.C1 = 2 + s, what + ': order of series ' + IntToStr(s));
        Check(d.Series[s].Trend = Wanted(i, s), what + ': trend of series ' + IntToStr(s));
        Check(d.Series[s].Secondary = (((i < 2) and (s = 1)) or ((i = 2) and (s = 2)) or ((i = 3) and (s = 1))),
          what + ': axis of series ' + IntToStr(s));
      end;
      if i = 0 then Check(d.Series[2].Color = $AA22CC, what + ': colour');
      for s := 0 to High(d.Series) do
        if not ((i = 0) and (s = 2)) then Check(d.Series[s].Color = -1, what + ': series ' + IntToStr(s) + ' keeps the automatic colour');
      { each axis spreads its labels over the whole height }
      Check(Abs(TopLabel(d, False) - TopLabel(d, True)) < 1, what + ': the right hand labels reach as high as the left');
    end;
  end;

begin
  book := TWorkbook.Create;
  book.Add('Looks');
  calc := TCalc.CreateBook(book);
  sh := book[0];
  Row(1, 1, ['x', 'Sales', 'Margin', 'Cost']);
  Row(2, 1, ['1', '100', '0.2', '80']);
  Row(3, 1, ['2', '150', '0.25', '95']);
  Row(4, 1, ['3', '170', '0.22', '120']);
  Row(5, 1, ['4', '260', '0.3', '130']);
  Row(6, 1, ['5', '390', '0.28', '170']);
  calc.Recalc;
  for i := 0 to N - 1 do
  begin
    d := NewChart(Kinds[i]);
    if i = 3 then ChartFromBlock(sh, NormRange(1, 1, 6, 3), False, True, False, d)
    else ChartFromBlock(sh, NormRange(1, 2, 6, 4), False, True, False, d);
    if i = 3 then begin d.Series[0].Values.C1 := 2; end;
    for s := 0 to High(d.Series) do
    begin
      d.Series[s].Trend := Wanted(i, s);
      d.Series[s].Secondary := ((i < 2) and (s = 1)) or ((i = 2) and (s = 2)) or ((i = 3) and (s = 1));
    end;
    if i = 0 then d.Series[2].Color := $AA22CC;
    d.Name := 'L' + IntToStr(i);
    d.Title := 'Looks ' + IntToStr(i);
    d.Row := 9 + i * 15; d.Col := 1; d.W := 300; d.H := 200;
    sh.Layout.AddChart(d);
  end;
  fn := GetTempDir + 'chart_looks_' + IntToStr(Random(1000000));
  for pass := 0 to 1 do
  begin
    if pass = 0 then fn := fn + '.xlsx' else fn := ChangeFileExt(fn, '.ods');
    if pass = 0 then SaveXlsx(book, fn) else SaveOds(book, fn);
    keep := ParamStr(7 + pass);
    calc.Free;
    book.Free;
    book := TWorkbook.Create;
    book.Add('x');
    calc := TCalc.CreateBook(book);
    if pass = 0 then LoadXlsx(book, fn) else LoadOds(book, fn);
    calc.Recalc;
    if keep = '' then DeleteFile(fn) else RenameFile(fn, keep);
    Verify;
  end;
  calc.Free;
  book.Free;
end;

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
  for k := ckColumn to ckScatter do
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

  { saved and read again: every kind and setting, data of another sheet, a sheet name with a quote }
  while sh.Layout.ChartCount > 0 do sh.Layout.DeleteChart(0);
  while s2.Layout.ChartCount > 0 do s2.Layout.DeleteChart(0);
  book.Rename(sh, 'My ''data''');
  for k := ckColumn to ckScatter do
  begin
    d := NewChart(k);
    ChartFromBlock(sh, NormRange(1, 1, 4, 3), False, True, True, d);
    d.Name := 'C' + IntToStr(Ord(k));
    d.Title := 'T & <' + IntToStr(Ord(k)) + '>';
    d.XTitle := 'along';
    d.YTitle := 'up';
    d.Stacked := k in [ckBar, ckArea];
    d.Labels := k in [ckColumn, ckPie];
    d.Legend := TChartLegend(Ord(k) mod 4);
    d.Row := 2 + Ord(k) * 15; d.Col := 2; d.DX := 4.5; d.DY := 3; d.W := 300; d.H := 180;
    if k = ckLine then d.Series[1].Color := $112233;
    s2.Layout.AddChart(d);
  end;
  s2.Put(2, 2, '''under a chart');
  fn := GetTempDir + 'chart_test_' + IntToStr(Random(1000000)) + '.ods';
  SaveOds(book, fn);
  calc.Free;
  book.Free;
  book := TWorkbook.Create;
  book.Add('x');
  calc := TCalc.CreateBook(book);
  LoadOds(book, fn);
  calc.Recalc;
  if ParamStr(1) = '' then DeleteFile(fn) else RenameFile(fn, ParamStr(1));
  sh := book[0];
  s2 := book[1];
  Check((s2.Layout.ChartCount = 6) and (sh.Layout.ChartCount = 0), 'six charts read back: ' + IntToStr(s2.Layout.ChartCount));
  if s2.Layout.ChartCount = 6 then
    for i := 0 to 5 do
    begin
      d := s2.Layout.Chart(i);
      k := TChartKind(i);
      Check((d.Kind = k) and (d.Name = 'C' + IntToStr(i)) and (d.Title = 'T & <' + IntToStr(i) + '>'), ChartKindNames[k] + ': kind, name, title');
      Check((d.XTitle = 'along') and (d.YTitle = 'up') and (d.Stacked = (k in [ckBar, ckArea])) and (d.Labels = (k in [ckColumn, ckPie])) and
        (d.Legend = TChartLegend(i mod 4)), ChartKindNames[k] + ': settings');
      Check((d.Row = 2 + i * 15) and (d.Col = 2) and (Abs(d.DX - 4.5) < 0.01) and (Abs(d.W - 300) < 0.01) and (Abs(d.H - 180) < 0.01),
        ChartKindNames[k] + ': place and size');
      if k = ckScatter then
        Check((Length(d.Series) = 2) and (d.Series[1].XValues.C1 = 1) and (d.Series[1].XValues.SheetId = sh.SheetId) and (d.Series[1].Values.C1 = 3),
          'scatter: series and x values')
      else if k = ckPie then
        Check((Length(d.Series) = 1) and (d.Categories.R1 = 2) and (d.Series[0].Values.SheetId = sh.SheetId), 'pie: its one series')
      else
        Check((Length(d.Series) = 2) and (d.Categories.R1 = 2) and (d.Categories.R2 = 4) and (d.Series[1].NameRef.C1 = 3) and
          (d.Series[1].Values.SheetId = sh.SheetId) and (d.Series[0].Color = -1), ChartKindNames[k] + ': series');
      if k = ckLine then Check(d.Series[1].Color = $112233, 'a chosen colour stays');
    end;
  Check((s2.Find(2, 2) <> nil) and (s2.Find(2, 2).Raw = '''under a chart'), 'the cell under a chart keeps its text');

  { the same charts through an Excel workbook }
  fn := GetTempDir + 'chart_test_' + IntToStr(Random(1000000)) + '.xlsx';
  SaveXlsx(book, fn);
  calc.Free;
  book.Free;
  book := TWorkbook.Create;
  book.Add('x');
  calc := TCalc.CreateBook(book);
  LoadXlsx(book, fn);
  calc.Recalc;
  if ParamStr(2) = '' then DeleteFile(fn) else RenameFile(fn, ParamStr(2));
  sh := book[0];
  s2 := book[1];
  Check((s2.Layout.ChartCount = 6) and (sh.Layout.ChartCount = 0), 'xlsx: six charts read back: ' + IntToStr(s2.Layout.ChartCount));
  if s2.Layout.ChartCount = 6 then
    for i := 0 to 5 do
    begin
      d := s2.Layout.Chart(i);
      k := TChartKind(i);
      Check((d.Kind = k) and (d.Title = 'T & <' + IntToStr(i) + '>'), 'xlsx ' + ChartKindNames[k] + ': kind and title');
      Check(((k = ckPie) or ((d.XTitle = 'along') and (d.YTitle = 'up'))) and (d.Stacked = (k in [ckBar, ckArea])) and
        (d.Labels = (k in [ckColumn, ckPie])) and (d.Legend = TChartLegend(i mod 4)), 'xlsx ' + ChartKindNames[k] + ': settings');
      Check((d.Row = 2 + i * 15) and (d.Col = 2) and (Abs(d.DX - 4.5) < 0.01) and (Abs(d.W - 300) < 0.01) and (Abs(d.H - 180) < 0.01),
        'xlsx ' + ChartKindNames[k] + ': place and size');
      if k = ckScatter then
        Check((Length(d.Series) = 2) and (d.Series[1].XValues.C1 = 1) and (d.Series[1].XValues.SheetId = sh.SheetId) and
          (d.Series[1].Values.C1 = 3), 'xlsx scatter: series and x values')
      else if k = ckPie then
        Check((Length(d.Series) = 1) and (d.Categories.R1 = 2) and (d.Series[0].Values.SheetId = sh.SheetId), 'xlsx pie: its one series')
      else
        Check((Length(d.Series) = 2) and (d.Categories.R1 = 2) and (d.Categories.R2 = 4) and (d.Series[1].NameRef.C1 = 3) and
          (d.Series[1].Values.SheetId = sh.SheetId) and (d.Series[0].Color = -1), 'xlsx ' + ChartKindNames[k] + ': series');
      if k = ckLine then Check(d.Series[1].Color = $112233, 'xlsx: a chosen colour stays');
    end;

  calc.Free;
  book.Free;
  m.Free;
  MoreKinds;
  Variations;
  SeriesLooks;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
