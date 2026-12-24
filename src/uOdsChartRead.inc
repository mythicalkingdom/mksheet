{ Reading charts (part of uOds; see uOdsChart.inc).  SPDX-License-Identifier: GPL-3.0-or-later }

{ ------------------------------------------------------------------ reading }

function ChildElement(n: TDOMNode; const name: string): TDOMNode;
begin
  Result := nil;
  if n <> nil then Result := n.FindNode(name);
end;

{ "$'My sheet'.$A$1:.$A$5" as cells of the workbook; host is the sheet of a part without a sheet name }
function ParseOdsRange(book: TWorkbook; host: TSheet; const s: string): TChartRef;
var
  i, cut: Integer;
  quoted: Boolean;
  a, b, sheet, sheet2: string;
  r1, c1, r2, c2: Integer;
  sh: TSheet;
begin
  Result := NoChartRef;
  if s = '' then exit;
  cut := 0;
  quoted := False;
  for i := 1 to Length(s) do
    if s[i] = '''' then quoted := not quoted
    else if (s[i] = ':') and not quoted then begin cut := i; break; end
    else if (s[i] = ' ') and not quoted then break;          { a list of ranges: not ours }
  if cut = 0 then begin a := s; b := s; end
  else begin a := Copy(s, 1, cut - 1); b := Copy(s, cut + 1, MaxInt); end;
  if not ParseOdsAddr(a, sheet, r1, c1) or not ParseOdsAddr(b, sheet2, r2, c2) then exit;
  if sheet = '' then sh := host else sh := book.Find(sheet);
  if sh = nil then exit;
  Result := ChartRef(sh.SheetId, Min(r1, r2), Min(c1, c2), Max(r1, r2), Max(c1, c2));
end;

function ParseChartObject(book: TWorkbook; host: TSheet; doc: TXMLDocument; var d: TChartDef): Boolean;
var
  styleList, chartNode, plot, n, k, m: TDOMNode;
  cls, dim, pos, styleName, v: string;
  s: TChartSeries;
  i: Integer;
  labels, asLine: Boolean;
  lineAt: Integer;

  { a property of a chart style, whichever group of properties it is in }
  function Prop(const style, what: string): string;
  var
    st, p: TDOMNode;
  begin
    Result := '';
    if (styleList = nil) or (style = '') then exit;
    st := styleList.FirstChild;
    while st <> nil do
    begin
      if (st.NodeType = ELEMENT_NODE) and (Attr(st, 'style:name') = style) then
      begin
        p := st.FirstChild;
        while p <> nil do
        begin
          if (p.NodeType = ELEMENT_NODE) and HasAttr(p, what) then exit(Attr(p, what));
          p := p.NextSibling;
        end;
        exit;
      end;
      st := st.NextSibling;
    end;
  end;

  function TitleOf(parent: TDOMNode): string;
  var
    t: TDOMNode;
  begin
    t := ChildElement(parent, 'chart:title');
    if t = nil then Result := '' else Result := CellText(t);
  end;

begin
  Result := False;
  styleList := ChildElement(doc.DocumentElement, 'office:automatic-styles');
  chartNode := ChildElement(ChildElement(ChildElement(doc.DocumentElement, 'office:body'), 'office:chart'), 'chart:chart');
  plot := ChildElement(chartNode, 'chart:plot-area');
  if plot = nil then exit;
  cls := Attr(chartNode, 'chart:class');
  styleName := Attr(plot, 'chart:style-name');
  if cls = 'chart:bar' then
  begin
    if Prop(styleName, 'chart:vertical') = 'true' then d.Kind := ckBar else d.Kind := ckColumn;
  end
  else if cls = 'chart:line' then d.Kind := ckLine
  else if cls = 'chart:area' then d.Kind := ckArea
  else if cls = 'chart:circle' then d.Kind := ckPie
  else if cls = 'chart:ring' then d.Kind := ckDoughnut
  else if cls = 'chart:scatter' then d.Kind := ckScatter
  else if (cls = 'chart:radar') or (cls = 'chart:filled-radar') then d.Kind := ckRadar
  else if cls = 'chart:bubble' then d.Kind := ckBubble
  else if cls = 'chart:stock' then d.Kind := ckStock
  else exit;                                      { a kind there is none of here }
  d.Stacked := (Prop(styleName, 'chart:stacked') = 'true') or (Prop(styleName, 'chart:percentage') = 'true');
  d.Percent := ChartHasPercent(d.Kind) and (Prop(styleName, 'chart:percentage') = 'true');
  d.Depth := ChartHasDepth(d.Kind) and (Prop(styleName, 'chart:three-dimensional') = 'true');
  labels := Prop(styleName, 'chart:data-label-number') = 'value';
  d.Title := TitleOf(chartNode);
  d.Legend := lgNone;
  n := ChildElement(chartNode, 'chart:legend');
  if n <> nil then
  begin
    pos := Attr(n, 'chart:legend-position');
    if pos = 'bottom' then d.Legend := lgBottom else if pos = 'top' then d.Legend := lgTop else d.Legend := lgRight;
  end;
  d.Categories := NoChartRef;
  d.Series := nil;
  lineAt := -1;
  n := plot.FirstChild;
  while n <> nil do
  begin
    if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'chart:axis') and (Attr(n, 'chart:name') = 'secondary-y') then
      d.Y2Title := TitleOf(n);
    if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'chart:axis') and
      (Copy(Attr(n, 'chart:name'), 1, 9) <> 'secondary') then
    begin
      dim := Attr(n, 'chart:dimension');
      if dim = 'x' then
      begin
        d.XTitle := TitleOf(n);
        k := ChildElement(n, 'chart:categories');
        if k <> nil then d.Categories := ParseOdsRange(book, host, Attr(k, 'table:cell-range-address'));
      end
      else if dim = 'y' then d.YTitle := TitleOf(n);
    end
    else if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'chart:series') and (Length(d.Series) < MaxChartSeries) then
    begin
      s := Default(TChartSeries);
      asLine := (d.Kind = ckColumn) and (Attr(n, 'chart:class') = 'chart:line');
      { columns in a stock chart are the volume traded }
      if (d.Kind = ckStock) and (Attr(n, 'chart:class') = 'chart:bar') then d.Volume := True;
      s.Values := ParseOdsRange(book, host, Attr(n, 'chart:values-cell-range-address'));
      s.NameRef := ParseOdsRange(book, host, Attr(n, 'chart:label-cell-address'));
      k := ChildElement(n, 'chart:domain');
      if d.Kind = ckBubble then
      begin
        { the values are the sizes; the first domain is y, the second (or the first series') x }
        s.Sizes := s.Values;
        s.XValues := NoChartRef;
        if k <> nil then
        begin
          s.Values := ParseOdsRange(book, host, Attr(k, 'table:cell-range-address'));
          m := k.NextSibling;
          while (m <> nil) and (UTF8Encode(m.NodeName) <> 'chart:domain') do m := m.NextSibling;
          if m <> nil then s.XValues := ParseOdsRange(book, host, Attr(m, 'table:cell-range-address'))
          else if Length(d.Series) > 0 then s.XValues := d.Series[0].XValues;
        end;
      end
      else if k <> nil then s.XValues := ParseOdsRange(book, host, Attr(k, 'table:cell-range-address'))
      else if (d.Kind = ckScatter) and (Length(d.Series) > 0) then s.XValues := d.Series[0].XValues   { later series share it }
      else s.XValues := NoChartRef;
      s.Secondary := ChartHasSecondary(d) and (Copy(Attr(n, 'chart:attached-axis'), 1, 9) = 'secondary');
      s.Trend := trNone;
      s.Equation := False;
      k := ChildElement(n, 'chart:regression-curve');
      if k <> nil then
      begin
        v := Prop(Attr(k, 'chart:style-name'), 'chart:regression-type');
        if v = 'linear' then s.Trend := trLinear
        else if v = 'exponential' then s.Trend := trExponential
        else if v = 'logarithmic' then s.Trend := trLogarithmic
        else if v = 'power' then s.Trend := trPower
        else if v = 'moving-average' then s.Trend := trAverage;
        k := ChildElement(k, 'chart:equation');
        s.Equation := (s.Trend <> trNone) and (k <> nil) and (Attr(k, 'chart:display-equation') = 'true');
      end;
      styleName := Attr(n, 'chart:style-name');
      if (d.Kind in [ckLine, ckScatter, ckRadar]) or asLine then v := Prop(styleName, 'svg:stroke-color') else v := Prop(styleName, 'draw:fill-color');
      s.Color := TextToColor(v);
      if (s.Color = ChartColor(Length(d.Series))) or (d.Kind = ckStock) then s.Color := -1;
      if Prop(styleName, 'chart:data-label-number') = 'value' then labels := True;
      if s.Values.R1 > 0 then
      begin
        i := Length(d.Series);
        SetLength(d.Series, i + 1);
        d.Series[i] := s;
        if asLine then lineAt := i;
      end;
    end;
    n := n.NextSibling;
  end;
  if (lineAt >= 0) and (Length(d.Series) > 1) then
  begin
    { a column chart with a line: here the line is the last series }
    d.Kind := ckColumnLine;
    s := d.Series[lineAt];
    for i := lineAt to High(d.Series) - 1 do d.Series[i] := d.Series[i + 1];
    d.Series[High(d.Series)] := s;
  end;
  if (d.Kind = ckStock) and (Length(d.Series) >= 3) then
  begin
    { (volume,) open, low, high, close in the file: high comes before low here }
    i := Ord(d.Volume);
    i := i + Ord(Length(d.Series) - i >= 4);
    s := d.Series[i];
    d.Series[i] := d.Series[i + 1];
    d.Series[i + 1] := s;
  end;
  d.Labels := labels;
  Result := Length(d.Series) > 0;
end;

{ one draw:frame at cell (row, col) of sheet sh; row 0: placed on the sheet, not in a cell }
procedure ReadChartFrame(book: TWorkbook; sh: TSheet; frame: TDOMNode; row, col: Integer; sink: TZipSink);
var
  obj: TDOMNode;
  href: string;
  ms: TMemoryStream;
  doc: TXMLDocument;
  d: TChartDef;
  x, y: Double;
begin
  obj := frame.FindNode('draw:object');
  if obj = nil then exit;
  href := Attr(obj, 'xlink:href');
  if Copy(href, 1, 2) = './' then Delete(href, 1, 2);
  ms := sink.Get(href + '/content.xml');
  if ms = nil then exit;
  d := NewChart(ckColumn);
  x := LengthToPt(Attr(frame, 'svg:x'));
  y := LengthToPt(Attr(frame, 'svg:y'));
  d.W := Max(36, LengthToPt(Attr(frame, 'svg:width')));
  d.H := Max(36, LengthToPt(Attr(frame, 'svg:height')));
  if row = 0 then
  begin
    { from the top left of the sheet: find the cell that is there }
    row := 1; col := 1;
    while (col < MaxCol) and (x >= sh.Layout.ColWidth(col)) do
    begin
      if not sh.Layout.ColHidden(col) then x := x - sh.Layout.ColWidth(col);
      Inc(col);
    end;
    while (row < MaxRow) and (y >= sh.Layout.RowHeight(row)) do
    begin
      if not sh.Layout.RowHidden(row) then y := y - sh.Layout.RowHeight(row);
      Inc(row);
    end;
  end;
  d.Row := row;
  d.Col := col;
  d.DX := Max(0, x);
  d.DY := Max(0, y);
  d.Name := Attr(frame, 'draw:name');
  if d.Name = '' then d.Name := sh.Layout.NewChartName;
  doc := ParseXml(ms);
  try
    if ParseChartObject(book, sh, doc, d) then sh.Layout.AddChart(d);
  finally
    doc.Free;
  end;
end;

{ the charts of one table: in its cells and on the sheet itself }
procedure ReadCharts(book: TWorkbook; sh: TSheet; tableNode: TDOMNode; sink: TZipSink);
var
  row: Integer;

  procedure Frames(parent: TDOMNode; r, c: Integer);
  var
    f: TDOMNode;
  begin
    f := parent.FirstChild;
    while f <> nil do
    begin
      if (f.NodeType = ELEMENT_NODE) and (UTF8Encode(f.NodeName) = 'draw:frame') then ReadChartFrame(book, sh, f, r, c, sink);
      f := f.NextSibling;
    end;
  end;

  procedure Rows(parent: TDOMNode);
  var
    n, cn: TDOMNode;
    nm: string;
    col: Integer;
  begin
    n := parent.FirstChild;
    while n <> nil do
    begin
      nm := '';
      if n.NodeType = ELEMENT_NODE then nm := UTF8Encode(n.NodeName);
      if nm = 'table:table-row' then
      begin
        col := 0;
        cn := n.FirstChild;
        while cn <> nil do
        begin
          if cn.NodeType = ELEMENT_NODE then
          begin
            if (row + 1 <= MaxRow) and (col + 1 <= MaxCol) then Frames(cn, row + 1, col + 1);
            Inc(col, StrToIntDef(Attr(cn, 'table:number-columns-repeated'), 1));
          end;
          cn := cn.NextSibling;
        end;
        Inc(row, StrToIntDef(Attr(n, 'table:number-rows-repeated'), 1));
      end
      else if (nm = 'table:table-header-rows') or (nm = 'table:table-row-group') or (nm = 'table:table-rows') then
        Rows(n);
      n := n.NextSibling;
    end;
  end;

var
  shapes: TDOMNode;
begin
  row := 0;
  Rows(tableNode);
  shapes := tableNode.FindNode('table:shapes');
  if shapes <> nil then Frames(shapes, 0, 0);
end;
