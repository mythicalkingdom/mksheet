{ Reading charts (part of uXlsx; see uXlsxChart.inc).  SPDX-License-Identifier: GPL-3.0-or-later }

{ ------------------------------------------------------------------ reading }

{ the name without its prefix: files differ in which they use }
function Local(n: TDOMNode): string;
var
  i: Integer;
begin
  Result := UTF8Encode(n.NodeName);
  i := Pos(':', Result);
  if i > 0 then Delete(Result, 1, i);
end;

{ the child element with this local name, down a path "a/b/c" }
function Kid(n: TDOMNode; const path: string): TDOMNode;
var
  c: TDOMNode;
  head, tail: string;
  i: Integer;
begin
  Result := nil;
  if n = nil then exit;
  i := Pos('/', path);
  if i = 0 then begin head := path; tail := ''; end
  else begin head := Copy(path, 1, i - 1); tail := Copy(path, i + 1, MaxInt); end;
  c := n.FirstChild;
  while c <> nil do
  begin
    if (c.NodeType = ELEMENT_NODE) and (Local(c) = head) then
    begin
      if tail = '' then exit(c);
      exit(Kid(c, tail));
    end;
    c := c.NextSibling;
  end;
end;

function KidVal(n: TDOMNode; const path: string): string;
var
  c: TDOMNode;
begin
  c := Kid(n, path);
  if c = nil then Result := '' else Result := Attr(c, 'val');
end;

{ all the a:t of a title }
function RunText(n: TDOMNode): string;
var
  c: TDOMNode;
begin
  Result := '';
  if n = nil then exit;
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then
      if (Local(c) = 't') or (Local(c) = 'v') then Result := Result + AllText(c)
      else Result := Result + RunText(c);
    c := c.NextSibling;
  end;
end;

function ParseChartRef(book: TWorkbook; host: TSheet; s: string): TChartRef;
var
  i, r1, c1, r2, c2: Integer;
  sheet, a, b: string;
  sh: TSheet;
begin
  Result := NoChartRef;
  i := LastDelimiter('!', s);
  sheet := Copy(s, 1, i - 1);
  Delete(s, 1, i);
  if (Length(sheet) > 1) and (sheet[1] = '''') then
    sheet := StringReplace(Copy(sheet, 2, Length(sheet) - 2), '''''', '''', [rfReplaceAll]);
  if sheet = '' then sh := host else sh := book.Find(sheet);
  if sh = nil then exit;
  s := StringReplace(s, '$', '', [rfReplaceAll]);
  i := Pos(':', s);
  if i = 0 then begin a := s; b := s; end
  else begin a := Copy(s, 1, i - 1); b := Copy(s, i + 1, MaxInt); end;
  if not ParseRef(a, r1, c1) or not ParseRef(b, r2, c2) then exit;
  if (r1 < 1) or (c1 < 1) or (r2 < 1) or (c2 < 1) then exit;
  Result := ChartRef(sh.SheetId, Min(r1, r2), Min(c1, c2), Max(r1, r2), Max(c1, c2));
end;

{ False: a kind of chart this program does not have }
function ParseChartPart(book: TWorkbook; host: TSheet; doc: TXMLDocument; var d: TChartDef): Boolean;
var
  chart, area, plot, first, n: TDOMNode;
  tag, pos, v: string;
  columns, lines, stocks: Boolean;
  family: string;
  orders: array of Integer;

  function RefOf(node: TDOMNode): TChartRef;
  var
    f: TDOMNode;
  begin
    f := Kid(node, 'numRef/f');
    if f = nil then f := Kid(node, 'strRef/f');
    if f = nil then f := Kid(node, 'multiLvlStrRef/f');
    if f = nil then Result := NoChartRef else Result := ParseChartRef(book, host, AllText(f));
  end;

  function Flag(node: TDOMNode): Boolean;
  begin
    Result := (node <> nil) and (KidVal(node, 'showVal') = '1');
  end;

  { the series of one chart of the plot area }
  procedure ReadPlot(plot: TDOMNode; asLine: Boolean);
  var
    n, k, t: TDOMNode;
    v: string;
    s: TChartSeries;
    color, i, at: Integer;
    onRight: Boolean;
    x, ax: TDOMNode;

    { whether the value axis with this number stands at the right }
    function AtRight(const id: string): Boolean;
    var
      a: TDOMNode;
    begin
      Result := False;
      a := area.FirstChild;
      while a <> nil do
      begin
        if (a.NodeType = ELEMENT_NODE) and (Local(a) = 'valAx') and (KidVal(a, 'axId') = id) then exit(KidVal(a, 'axPos') = 'r');
        a := a.NextSibling;
      end;
    end;

  begin
    onRight := False;
    x := plot.FirstChild;
    while x <> nil do
    begin
      if (x.NodeType = ELEMENT_NODE) and (Local(x) = 'axId') and AtRight(Attr(x, 'val')) then onRight := True;
      x := x.NextSibling;
    end;
    v := KidVal(plot, 'grouping');
    if (d.Kind in [ckColumn, ckBar, ckArea, ckColumnLine]) and ((v = 'stacked') or (v = 'percentStacked')) then d.Stacked := True;
    if ChartHasPercent(d.Kind) and (v = 'percentStacked') then d.Percent := True;
    if Flag(Kid(plot, 'dLbls')) then d.Labels := True;
    n := plot.FirstChild;
    while n <> nil do
    begin
      if (n.NodeType = ELEMENT_NODE) and (Local(n) = 'ser') and (Length(d.Series) < MaxChartSeries) then
      begin
        s := Default(TChartSeries);
        s.NameRef := NoChartRef;
        s.XValues := NoChartRef;
        s.Sizes := NoChartRef;
        s.Color := -1;
        s.Trend := trNone;
        s.Secondary := onRight and ChartHasSecondary(d);
        v := KidVal(n, 'trendline/trendlineType');
        if Kid(n, 'trendline') <> nil then
          if v = 'exp' then s.Trend := trExponential
          else if v = 'log' then s.Trend := trLogarithmic
          else if v = 'power' then s.Trend := trPower
          else if v = 'movingAvg' then s.Trend := trAverage
          else s.Trend := trLinear;
        s.Equation := (s.Trend <> trNone) and (Kid(n, 'trendline/dispEq') <> nil) and (KidVal(n, 'trendline/dispEq') <> '0');
        t := Kid(n, 'tx');
        if t <> nil then
          if Kid(t, 'strRef/f') <> nil then s.NameRef := RefOf(t)
          else s.NameText := RunText(t);
        if d.Kind in [ckScatter, ckBubble] then
        begin
          s.XValues := RefOf(Kid(n, 'xVal'));
          s.Values := RefOf(Kid(n, 'yVal'));
          if d.Kind = ckBubble then s.Sizes := RefOf(Kid(n, 'bubbleSize'));
        end
        else
        begin
          s.Values := RefOf(Kid(n, 'val'));
          if d.Categories.R1 = 0 then d.Categories := RefOf(Kid(n, 'cat'));
        end;
        if not (d.Kind in [ckPie, ckDoughnut, ckStock]) then
        begin
          if (d.Kind in [ckLine, ckRadar]) or asLine then k := Kid(n, 'spPr/ln/solidFill/srgbClr')
          else if d.Kind = ckScatter then k := Kid(n, 'marker/spPr/solidFill/srgbClr')
          else k := Kid(n, 'spPr/solidFill/srgbClr');
          if k <> nil then
          begin
            color := StrToIntDef('$' + Attr(k, 'val'), -1);
            if color <> ChartColor(StrToIntDef(KidVal(n, 'order'), Length(d.Series))) then s.Color := color;
          end;
        end;
        if Flag(Kid(n, 'dLbls')) then d.Labels := True;
        if s.Values.R1 > 0 then
        begin
          SetLength(d.Series, Length(d.Series) + 1);
          d.Series[High(d.Series)] := s;
          SetLength(orders, Length(d.Series));
          orders[High(orders)] := StrToIntDef(KidVal(n, 'order'), High(orders));
          { charts laid over each other: the file's own numbers give the order of the series }
          i := High(d.Series);
          while (i > 0) and (orders[i - 1] > orders[i]) and not asLine do
          begin
            s := d.Series[i]; d.Series[i] := d.Series[i - 1]; d.Series[i - 1] := s;
            at := orders[i]; orders[i] := orders[i - 1]; orders[i - 1] := at;
            Dec(i);
          end;
        end;
      end;
      n := n.NextSibling;
    end;
  end;

begin
  Result := False;
  chart := Kid(doc.DocumentElement, 'chart');
  area := Kid(chart, 'plotArea');
  if area = nil then exit;
  { a plot area may hold several charts over the same axes: columns and a line is the one such mix there is here }
  first := nil;
  columns := False;
  lines := False;
  stocks := False;
  plot := area.FirstChild;
  while plot <> nil do
  begin
    if plot.NodeType = ELEMENT_NODE then
    begin
      tag := Local(plot);
      if Copy(tag, Length(tag) - 4, 5) = 'Chart' then
      begin
        if first = nil then first := plot;
        if ((tag = 'barChart') or (tag = 'bar3DChart')) and (KidVal(plot, 'barDir') <> 'bar') then columns := True;
        if tag = 'lineChart' then lines := True;
        if tag = 'stockChart' then stocks := True;
      end;
    end;
    plot := plot.NextSibling;
  end;
  if first = nil then exit;
  tag := Local(first);
  if stocks then
  begin
    { a stock chart, with columns for the volume if it has any }
    d.Kind := ckStock;
    d.Volume := columns;
  end
  else if columns and lines then
  begin
    d.Kind := ckColumnLine;
    tag := 'barChart';
  end
  else if (tag = 'barChart') or (tag = 'bar3DChart') then
  begin
    if KidVal(first, 'barDir') = 'bar' then d.Kind := ckBar else d.Kind := ckColumn;
  end
  else if (tag = 'lineChart') or (tag = 'line3DChart') then d.Kind := ckLine
  else if (tag = 'areaChart') or (tag = 'area3DChart') then d.Kind := ckArea
  else if (tag = 'pieChart') or (tag = 'pie3DChart') then d.Kind := ckPie
  else if tag = 'doughnutChart' then d.Kind := ckDoughnut
  else if tag = 'radarChart' then d.Kind := ckRadar
  else if tag = 'scatterChart' then d.Kind := ckScatter
  else if tag = 'bubbleChart' then d.Kind := ckBubble
  else exit;
  tag := Local(first);
  d.Depth := ChartHasDepth(d.Kind) and (System.Pos('3DChart', tag) > 0);
  if d.Kind = ckStock then
  begin
    plot := area.FirstChild;
    while plot <> nil do
    begin
      if (plot.NodeType = ELEMENT_NODE) and d.Volume and (Local(plot) = 'barChart') then ReadPlot(plot, False);
      plot := plot.NextSibling;
    end;
  end;
  family := Local(first);
  { columns first, so that the line stays the last series }
  plot := area.FirstChild;
  while plot <> nil do
  begin
    if (plot.NodeType = ELEMENT_NODE) and ((((d.Kind <> ckStock) and (Local(plot) = family))) or (d.Kind = ckColumnLine) or
      ((d.Kind = ckStock) and (Local(plot) = 'stockChart'))) then
    begin
      tag := Local(plot);
      if (d.Kind <> ckColumnLine) or (tag = 'barChart') or (tag = 'bar3DChart') then ReadPlot(plot, False);
    end;
    plot := plot.NextSibling;
  end;
  if d.Kind = ckColumnLine then
  begin
    plot := area.FirstChild;
    while plot <> nil do
    begin
      if (plot.NodeType = ELEMENT_NODE) and (Local(plot) = 'lineChart') then ReadPlot(plot, True);
      plot := plot.NextSibling;
    end;
  end;
  if Length(d.Series) = 0 then exit;

  d.Title := RunText(Kid(chart, 'title/tx'));
  { axis titles: the one along the categories first }
  n := area.FirstChild;
  while n <> nil do
  begin
    if (n.NodeType = ELEMENT_NODE) and ((Local(n) = 'catAx') or (Local(n) = 'valAx') or (Local(n) = 'dateAx')) then
    begin
      v := RunText(Kid(n, 'title/tx'));
      if (d.Kind = ckStock) and d.Volume and ((KidVal(n, 'axId') = '3') or (KidVal(n, 'axId') = '4')) then
      begin
        n := n.NextSibling;
        continue;
      end;
      pos := KidVal(n, 'axPos');
      if (Local(n) <> 'valAx') or ((d.Kind in [ckScatter, ckBubble]) and ((pos = 'b') or (pos = 't'))) then
      begin
        { a second axis of categories is only there to carry the second values }
        if (v <> '') or (d.XTitle = '') then d.XTitle := v;
      end
      else if (pos = 'r') and (d.Kind <> ckBar) then d.Y2Title := v
      else d.YTitle := v;
    end;
    n := n.NextSibling;
  end;
  d.Legend := lgNone;
  if Kid(chart, 'legend') <> nil then
  begin
    v := KidVal(chart, 'legend/legendPos');
    if v = 'b' then d.Legend := lgBottom else if v = 't' then d.Legend := lgTop else d.Legend := lgRight;
  end;
  Result := True;
end;

{ Id -> the part it names, as a path in the package }
procedure ReadRels(sink: TZipSink; const part: string; list: TStrings);
var
  doc: TXMLDocument;
  n: TDOMNode;
  dir, target: string;
  i: Integer;
begin
  list.Clear;
  i := LastDelimiter('/', part);
  dir := Copy(part, 1, i);
  if sink.Get(dir + '_rels/' + Copy(part, i + 1, MaxInt) + '.rels') = nil then exit;
  doc := ParseXml(sink.Get(dir + '_rels/' + Copy(part, i + 1, MaxInt) + '.rels'));
  try
    n := doc.DocumentElement.FirstChild;
    while n <> nil do
    begin
      if n.NodeType = ELEMENT_NODE then
      begin
        target := Attr(n, 'Target');
        if (target <> '') and (target[1] = '/') then Delete(target, 1, 1)
        else
        begin
          target := dir + target;
          while Pos('../', target) > 1 do
          begin
            i := Pos('../', target);
            { drop the folder before the dots }
            Delete(target, LastDelimiter('/', Copy(target, 1, i - 2)) + 1, i + 3 - LastDelimiter('/', Copy(target, 1, i - 2)) - 1);
          end;
        end;
        list.Values[Attr(n, 'Id')] := target;
      end;
      n := n.NextSibling;
    end;
  finally
    doc.Free;
  end;
end;

{ the charts of one sheet; call when every sheet is read, so that sizes and names are known }
procedure ReadSheetCharts(book: TWorkbook; sh: TSheet; sink: TZipSink; const sheetPart: string);
var
  sheetRels, drawRels: TStringList;
  i: Integer;
  drawing, cdoc: TXMLDocument;
  part, chartPart, tag: string;
  anchor, c, from, ext: TDOMNode;
  d: TChartDef;

  function Num1(node: TDOMNode; const name: string): Int64;
  var
    x: TDOMNode;
  begin
    x := Kid(node, name);
    if x = nil then Result := 0 else Result := StrToInt64Def(Trim(AllText(x)), 0);
  end;

  { points from the left of column a to the left of column b }
  function Across(a, b: Integer): Double;
  var
    k: Integer;
  begin
    Result := 0;
    for k := a to Min(b, a + 2000) - 1 do Result := Result + sh.Layout.ColWidth(k);
  end;

  function Down(a, b: Integer): Double;
  var
    k: Integer;
  begin
    Result := 0;
    for k := a to Min(b, a + 20000) - 1 do Result := Result + sh.Layout.RowHeight(k);
  end;

  { the chart id somewhere inside an anchor }
  function ChartId(node: TDOMNode): string;
  var
    x: TDOMNode;
  begin
    Result := '';
    x := node.FirstChild;
    while (x <> nil) and (Result = '') do
    begin
      if x.NodeType = ELEMENT_NODE then
        if (Local(x) = 'chart') and (Attr(x, 'r:id') <> '') then Result := Attr(x, 'r:id')
        else Result := ChartId(x);
      x := x.NextSibling;
    end;
  end;

begin
  sheetRels := TStringList.Create;
  drawRels := TStringList.Create;
  try
    ReadRels(sink, sheetPart, sheetRels);
    for i := 0 to sheetRels.Count - 1 do
    begin
      part := sheetRels.ValueFromIndex[i];
      if (Pos('drawing', part) = 0) or (Pos('.vml', part) > 0) or (sink.Get(part) = nil) then continue;
      ReadRels(sink, part, drawRels);
      drawing := ParseXml(sink.Get(part));
      try
        anchor := drawing.DocumentElement.FirstChild;
        while anchor <> nil do
        begin
          if anchor.NodeType = ELEMENT_NODE then
          begin
            chartPart := drawRels.Values[ChartId(anchor)];
            if (chartPart <> '') and (sink.Get(chartPart) <> nil) then
            begin
              d := NewChart(ckColumn);
              tag := Local(anchor);
              from := Kid(anchor, 'from');
              if from <> nil then
              begin
                d.Col := Num1(from, 'col') + 1;
                d.Row := Num1(from, 'row') + 1;
                d.DX := Num1(from, 'colOff') / EmuPerPt;
                d.DY := Num1(from, 'rowOff') / EmuPerPt;
              end
              else begin d.Col := 1; d.Row := 1; end;
              d.Col := Max(1, Min(MaxCol, d.Col));
              d.Row := Max(1, Min(MaxRow, d.Row));
              c := Kid(anchor, 'to');
              ext := Kid(anchor, 'ext');
              { the frame may carry its true size (LibreOffice writes it; Excel leaves noughts) }
              if (ext = nil) and (Kid(anchor, 'graphicFrame/xfrm/ext') <> nil) and
                (StrToInt64Def(Attr(Kid(anchor, 'graphicFrame/xfrm/ext'), 'cx'), 0) > 0) then ext := Kid(anchor, 'graphicFrame/xfrm/ext');
              if (tag = 'twoCellAnchor') and (c <> nil) and (ext = nil) then
              begin
                d.W := Across(d.Col, Num1(c, 'col') + 1) + Num1(c, 'colOff') / EmuPerPt - d.DX;
                d.H := Down(d.Row, Num1(c, 'row') + 1) + Num1(c, 'rowOff') / EmuPerPt - d.DY;
              end
              else if ext <> nil then
              begin
                d.W := StrToInt64Def(Attr(ext, 'cx'), 0) / EmuPerPt;
                d.H := StrToInt64Def(Attr(ext, 'cy'), 0) / EmuPerPt;
              end;
              if (d.W < 20) or (d.H < 20) then begin d.W := 360; d.H := 216; end;
              cdoc := ParseXml(sink.Get(chartPart));
              try
                if ParseChartPart(book, sh, cdoc, d) then
                begin
                  d.Name := sh.Layout.NewChartName;
                  sh.Layout.AddChart(d);
                end;
              finally
                cdoc.Free;
              end;
            end;
          end;
          anchor := anchor.NextSibling;
        end;
      finally
        drawing.Free;
      end;
    end;
  finally
    sheetRels.Free;
    drawRels.Free;
  end;
end;
