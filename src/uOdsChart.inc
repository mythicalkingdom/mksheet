{ Charts in OpenDocument (part of uOds).  A chart is a frame anchored in a cell that shows an embedded object,
  "Object n/content.xml", of the chart class; its series name their cells.  SPDX-License-Identifier: GPL-3.0-or-later }

const
  OdsChartClass: array[TChartKind] of string = ('chart:bar', 'chart:bar', 'chart:line', 'chart:area', 'chart:circle', 'chart:scatter',
    'chart:bar', 'chart:ring', 'chart:radar', 'chart:bubble', 'chart:stock');
  OdsLegendPos: array[TChartLegend] of string = ('', 'end', 'bottom', 'top');

function OdsRange(book: TWorkbook; const ref: TChartRef): string;
var
  sh: TSheet;
  n: string;
begin
  Result := '';
  if ref.R1 = 0 then exit;
  sh := book.ById(ref.SheetId);
  if sh = nil then exit;
  n := book.Names[book.IndexOf(sh)];
  Result := OdsAddr(n, ref.R1, ref.C1);
  if (ref.R2 <> ref.R1) or (ref.C2 <> ref.C1) then Result := Result + ':' + OdsAddr(n, ref.R2, ref.C2);
end;

{ the content of one chart object }
function ChartContentXml(book: TWorkbook; sh: TSheet; const d: TChartDef): string;
var
  styles, series: string;
  data: TChartData;
  i, k, points: Integer;

  function Hex(c: Integer): string;
  begin
    Result := '#' + LowerCase(IntToHex(c and $FFFFFF, 6));
  end;

  procedure Style(const name, chartProps, graphicProps: string; const textProps: string = '');
  begin
    styles := styles + '<style:style style:name="' + name + '" style:family="chart">';
    if chartProps <> '' then styles := styles + '<style:chart-properties ' + chartProps + '/>';
    if graphicProps <> '' then styles := styles + '<style:graphic-properties ' + graphicProps + '/>';
    if textProps <> '' then styles := styles + '<style:text-properties ' + textProps + '/>';
    styles := styles + '</style:style>';
  end;

  function Title(const tag, style, text: string): string;
  begin
    if text = '' then Result := ''
    else Result := '<' + tag + ' chart:style-name="' + style + '"><text:p>' + XmlEsc(text) + '</text:p></' + tag + '>';
  end;

  function RangeAttr(const attr: string; const ref: TChartRef): string;
  var
    s: string;
  begin
    s := OdsRange(book, ref);
    if s = '' then Result := '' else Result := ' ' + attr + '="' + XmlEsc(s) + '"';
  end;

  function TextCell(const s: string): string;
  begin
    Result := '<table:table-cell office:value-type="string"><text:p>' + XmlEsc(s) + '</text:p></table:table-cell>';
  end;

  function NumberCell(v: Double; has: Boolean): string;
  begin
    if not has then exit('<table:table-cell/>');
    Result := '<table:table-cell office:value-type="float" office:value="' + NumToRaw(v) + '"><text:p>' + NumToRaw(v) + '</text:p></table:table-cell>';
  end;

  { a copy of the numbers, for programs that do not read the cells }
  function LocalTable: string;
  var
    r, s, n: Integer;
  begin
    n := Length(data.Series);
    Result := '<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns>' +
      '<table:table-columns><table:table-column table:number-columns-repeated="' + IntToStr(Max(1, n + Ord(d.Kind in [ckScatter, ckBubble]))) + '"/></table:table-columns>' +
      '<table:table-header-rows><table:table-row><table:table-cell/>';
    if d.Kind in [ckScatter, ckBubble] then Result := Result + '<table:table-cell/>';
    for s := 0 to n - 1 do Result := Result + TextCell(data.Series[s].Name);
    Result := Result + '</table:table-row></table:table-header-rows><table:table-rows>';
    for r := 0 to data.Points - 1 do
    begin
      Result := Result + '<table:table-row>' + TextCell(data.Cats[r]);
      if (d.Kind in [ckScatter, ckBubble]) and (n > 0) then
        if r <= High(data.Series[0].X) then Result := Result + NumberCell(data.Series[0].X[r], True)
        else Result := Result + '<table:table-cell/>';
      for s := 0 to n - 1 do
        if r <= High(data.Series[s].V) then Result := Result + NumberCell(data.Series[s].V[r], data.Series[s].Has[r])
        else Result := Result + '<table:table-cell/>';
      Result := Result + '</table:table-row>';
    end;
    Result := Result + '</table:table-rows></table:table>';
  end;

const
  AxisLine = 'svg:stroke-color="#b3b3b3"';
  Small = 'fo:font-size="9pt"';
var
  plot, labels, s, color, cls, markers: string;
  order: array of Integer;
  j: Integer;
  asLine, volume, right: Boolean;
  curve: string;
  attach: string;
begin
  data := ReadChartData(book, sh, d);
  styles := '';
  Style('chBg', '', 'draw:stroke="none" draw:fill="solid" draw:fill-color="#ffffff"');
  Style('chTitle', '', '', 'fo:font-size="12pt" fo:font-weight="bold"');
  plot := 'chart:include-hidden-cells="false"';
  if d.Kind = ckBar then plot := plot + ' chart:vertical="true"';
  if d.Stacked and (d.Kind in [ckColumn, ckBar, ckArea, ckColumnLine]) then plot := plot + ' chart:stacked="true"';
  volume := (d.Kind = ckStock) and d.Volume and (Length(d.Series) >= 4);
  if (d.Kind = ckStock) and (Length(d.Series) - Ord(volume) >= 4) then plot := plot + ' chart:japanese-candle-stick="true"';
  if d.Stacked and d.Percent and ChartHasPercent(d.Kind) then plot := plot + ' chart:percentage="true"';
  if d.Depth and ChartHasDepth(d.Kind) then plot := plot + ' chart:three-dimensional="true" chart:deep="false"';
  if d.Kind in [ckLine, ckScatter, ckRadar] then plot := plot + ' chart:symbol-type="automatic"';
  { pies start at the top and go round clockwise }
  if d.Kind in [ckPie, ckDoughnut] then plot := plot + ' chart:angle-offset="90"';
  labels := '';
  if d.Labels then labels := ' chart:data-label-number="value"';
  Style('chPlot', plot + ' chart:treat-empty-cells="leave-gap"', '');
  if d.Kind in [ckPie, ckDoughnut] then Style('chAxis', 'chart:display-label="true" chart:reverse-direction="true"', AxisLine, Small)
  else Style('chAxis', 'chart:display-label="true"', AxisLine, Small);
  { a radar goes round clockwise, as on screen }
  if d.Kind in [ckBar, ckRadar] then Style('chCats', 'chart:display-label="true" chart:reverse-direction="true"', AxisLine, Small)
  else Style('chCats', 'chart:display-label="true"', AxisLine, Small);
  Style('chGrid', '', AxisLine);
  Style('chText', '', '', Small);
  Style('chLegend', '', 'draw:stroke="none" draw:fill="none"', Small);
  Style('chWall', '', 'draw:stroke="none" draw:fill="none"');

  { the order in which the file holds the series: for a stock chart open, low, high, close }
  SetLength(order, Length(d.Series));
  for i := 0 to High(order) do order[i] := i;
  if (d.Kind = ckStock) and (Length(order) >= 3) then
  begin
    { after the volume, if any, the open if any; then low before high }
    k := Ord(volume);
    j := Ord(Length(order) - k >= 4);
    order[k + j] := k + j + 1;
    order[k + j + 1] := k + j;
    SetLength(order, k + 3 + j);
  end;

  right := False;
  if ChartHasSecondary(d) then
    for i := 0 to High(d.Series) do
      if d.Series[i].Secondary then
        for k := 0 to High(d.Series) do
          if not d.Series[k].Secondary then right := True;

  series := '';
  for j := 0 to High(order) do
  begin
    i := order[j];
    color := Hex(data.Series[i].Color);
    asLine := (d.Kind in [ckLine, ckRadar]) or ((d.Kind = ckColumnLine) and (i = High(d.Series)) and (i > 0));
    if asLine and d.Depth and ChartHasDepth(d.Kind) then
      Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
        'draw:stroke="solid" svg:stroke-color="' + color + '" draw:fill="solid" draw:fill-color="' + color + '"')
    else if asLine then
      Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
        'draw:stroke="solid" svg:stroke-color="' + color + '" draw:fill="none" draw:fill-color="' + color + '" svg:stroke-width="0.06cm"')
    else if d.Kind = ckScatter then
      Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
        'draw:stroke="none" svg:stroke-color="' + color + '" draw:fill-color="' + color + '"')
    else if (d.Kind = ckStock) and volume and (i = 0) then
      Style('chS0', 'chart:link-data-style-to-source="true"' + labels, 'draw:stroke="none" draw:fill="solid" draw:fill-color="#a9bedd"')
    else if d.Kind = ckStock then
      Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels, 'draw:stroke="solid" svg:stroke-color="#555555"')
    else
      Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
        'draw:stroke="none" draw:fill="solid" draw:fill-color="' + color + '"');
    cls := OdsChartClass[d.Kind];
    if (d.Kind = ckColumnLine) and asLine then cls := 'chart:line';
    { the rings of a doughnut are circles to LibreOffice }
    if d.Kind = ckDoughnut then cls := 'chart:circle';
    attach := '';
    if volume then
      if i = 0 then
      begin
        cls := 'chart:bar';
        attach := ' chart:attached-axis="primary-y"';
      end
      else attach := ' chart:attached-axis="secondary-y"';
    if right and d.Series[i].Secondary then attach := ' chart:attached-axis="secondary-y"';
    curve := '';
    if (d.Series[i].Trend <> trNone) and ChartHasTrend(d) then
    begin
      case d.Series[i].Trend of
        trExponential: curve := 'exponential';
        trLogarithmic: curve := 'logarithmic';
        trPower: curve := 'power';
        trAverage: curve := 'moving-average';
      else curve := 'linear';
      end;
      Style('chT' + IntToStr(i), 'chart:regression-type="' + curve + '"' ,
        'draw:stroke="dash" svg:stroke-color="' + color + '" svg:stroke-width="0.04cm"');
      if d.Series[i].Equation and (d.Series[i].Trend <> trAverage) then
        curve := '<chart:regression-curve chart:style-name="chT' + IntToStr(i) +
          '"><chart:equation chart:display-equation="true" chart:display-r-square="false"/></chart:regression-curve>'
      else curve := '<chart:regression-curve chart:style-name="chT' + IntToStr(i) + '"/>';
    end;
    s := '<chart:series chart:style-name="chS' + IntToStr(i) + '" chart:class="' + cls + '"' + attach;
    { the values of a bubble series are its sizes; y and x are its domains }
    if d.Kind = ckBubble then s := s + RangeAttr('chart:values-cell-range-address', d.Series[i].Sizes)
    else s := s + RangeAttr('chart:values-cell-range-address', d.Series[i].Values);
    s := s + RangeAttr('chart:label-cell-address', d.Series[i].NameRef) + '>';
    if d.Kind = ckBubble then s := s + '<chart:domain' + RangeAttr('table:cell-range-address', d.Series[i].Values) + '/>';
    if d.Kind in [ckScatter, ckBubble] then
      if d.Series[i].XValues.R1 > 0 then s := s + '<chart:domain' + RangeAttr('table:cell-range-address', d.Series[i].XValues) + '/>';
    s := s + curve;
    points := Length(data.Series[i].V);
    if d.Kind in [ckPie, ckDoughnut] then
    begin
      for k := 0 to Min(points, 200) - 1 do
      begin
        if (d.Kind = ckPie) or (j = 0) then
          Style('chP' + IntToStr(k), '', 'draw:fill="solid" draw:fill-color="' + Hex(ChartColor(k)) + '"');
        s := s + '<chart:data-point chart:style-name="chP' + IntToStr(k) + '"/>';
      end;
    end
    else if points > 0 then s := s + '<chart:data-point chart:repeated="' + IntToStr(points) + '"/>';
    series := series + s + '</chart:series>';
    if d.Kind = ckPie then break;          { one disc: the first series }
  end;
  markers := '';
  if d.Kind = ckStock then
  begin
    Style('chUp', '', 'draw:fill="solid" draw:fill-color="#5a9e46" svg:stroke-color="#555555"');
    Style('chDown', '', 'draw:fill="solid" draw:fill-color="#c4433f" svg:stroke-color="#555555"');
    Style('chRange', '', 'svg:stroke-color="#555555"');
    markers := '<chart:stock-gain-marker chart:style-name="chUp"/><chart:stock-loss-marker chart:style-name="chDown"/>' +
      '<chart:stock-range-line chart:style-name="chRange"/>';
  end;

  Result := '<?xml version="1.0" encoding="UTF-8"?>'#10 +
    '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"' +
    ' xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"' +
    ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"' +
    ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"' +
    ' xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.2">' +
    '<office:automatic-styles>' + styles + '</office:automatic-styles><office:body><office:chart>' +
    '<chart:chart svg:width="' + Pt(d.W) + '" svg:height="' + Pt(d.H) + '" chart:class="' + OdsChartClass[d.Kind] + '" chart:style-name="chBg" xlink:href=".." xlink:type="simple">';
  Result := Result + Title('chart:title', 'chTitle', d.Title);
  if d.Legend <> lgNone then
    Result := Result + '<chart:legend chart:legend-position="' + OdsLegendPos[d.Legend] + '" chart:style-name="chLegend"/>';
  Result := Result + '<chart:plot-area chart:style-name="chPlot">' +
    '<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="chCats">' + Title('chart:title', 'chText', d.XTitle);
  if d.Categories.R1 > 0 then Result := Result + '<chart:categories' + RangeAttr('table:cell-range-address', d.Categories) + '/>';
  Result := Result + '</chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="chAxis">' +
    Title('chart:title', 'chText', d.YTitle) + '<chart:grid chart:style-name="chGrid" chart:class="major"/></chart:axis>';
  if volume or right then Result := Result + '<chart:axis chart:dimension="y" chart:name="secondary-y" chart:style-name="chAxis">' +
    Title('chart:title', 'chText', d.Y2Title) + '</chart:axis>';
  Result := Result +
    series + markers + '<chart:wall chart:style-name="chWall"/></chart:plot-area>' + LocalTable + '</chart:chart></office:chart></office:body></office:document-content>'#10;
end;

{ the ranges a chart reads, for a program to draw it again when they change }
function ChartRanges(book: TWorkbook; const d: TChartDef): string;
var
  i: Integer;

  procedure Add(const ref: TChartRef);
  var
    s: string;
  begin
    s := OdsRange(book, ref);
    if s = '' then exit;
    if Result <> '' then Result := Result + ' ';
    Result := Result + s;
  end;

begin
  Result := '';
  Add(d.Categories);
  for i := 0 to High(d.Series) do
  begin
    Add(d.Series[i].NameRef);
    Add(d.Series[i].XValues);
    Add(d.Series[i].Values);
    Add(d.Series[i].Sizes);
  end;
end;

{ the frame of a chart, to go into its corner cell; objName is the folder of its object }
function ChartFrameXml(book: TWorkbook; const d: TChartDef; const objName: string; z: Integer): string;
begin
  { no end cell: the chart keeps its size whatever the widths of the columns under it }
  Result := '<draw:frame draw:name="' + XmlEsc(d.Name) + '" draw:z-index="' + IntToStr(z) + '" svg:x="' + Pt(d.DX) + '" svg:y="' + Pt(d.DY) +
    '" svg:width="' + Pt(d.W) + '" svg:height="' + Pt(d.H) + '">' +
    '<draw:object draw:notify-on-update-of-ranges="' + XmlEsc(ChartRanges(book, d)) + '" xlink:href="./' + objName +
    '" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>';
end;
