{ Charts in OpenDocument (part of uOds).  A chart is a frame anchored in a cell that shows an embedded object,
  "Object n/content.xml", of the chart class; its series name their cells.  SPDX-License-Identifier: GPL-3.0-or-later }

const
  OdsChartClass: array[TChartKind] of string = ('chart:bar', 'chart:bar', 'chart:line', 'chart:area', 'chart:circle', 'chart:scatter');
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
      '<table:table-columns><table:table-column table:number-columns-repeated="' + IntToStr(Max(1, n + Ord(d.Kind = ckScatter))) + '"/></table:table-columns>' +
      '<table:table-header-rows><table:table-row><table:table-cell/>';
    if d.Kind = ckScatter then Result := Result + '<table:table-cell/>';
    for s := 0 to n - 1 do Result := Result + TextCell(data.Series[s].Name);
    Result := Result + '</table:table-row></table:table-header-rows><table:table-rows>';
    for r := 0 to data.Points - 1 do
    begin
      Result := Result + '<table:table-row>' + TextCell(data.Cats[r]);
      if (d.Kind = ckScatter) and (n > 0) then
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
  plot, labels, s, color: string;
begin
  data := ReadChartData(book, sh, d);
  styles := '';
  Style('chBg', '', 'draw:stroke="none" draw:fill="solid" draw:fill-color="#ffffff"');
  Style('chTitle', '', '', 'fo:font-size="12pt" fo:font-weight="bold"');
  plot := 'chart:include-hidden-cells="false"';
  if d.Kind = ckBar then plot := plot + ' chart:vertical="true"';
  if d.Stacked and (d.Kind in [ckColumn, ckBar, ckArea]) then plot := plot + ' chart:stacked="true"';
  if d.Kind in [ckLine, ckScatter] then plot := plot + ' chart:symbol-type="automatic"';
  labels := '';
  if d.Labels then labels := ' chart:data-label-number="value"';
  Style('chPlot', plot + ' chart:treat-empty-cells="leave-gap"', '');
  Style('chAxis', 'chart:display-label="true"', AxisLine, Small);
  if d.Kind = ckBar then Style('chCats', 'chart:display-label="true" chart:reverse-direction="true"', AxisLine, Small)
  else Style('chCats', 'chart:display-label="true"', AxisLine, Small);
  Style('chGrid', '', AxisLine);
  Style('chText', '', '', Small);
  Style('chLegend', '', 'draw:stroke="none" draw:fill="none"', Small);
  Style('chWall', '', 'draw:stroke="none" draw:fill="none"');

  series := '';
  for i := 0 to High(d.Series) do
  begin
    color := Hex(data.Series[i].Color);
    case d.Kind of
      ckLine: Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
                'draw:stroke="solid" svg:stroke-color="' + color + '" draw:fill-color="' + color + '" svg:stroke-width="0.06cm"');
      ckScatter: Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
                'draw:stroke="none" svg:stroke-color="' + color + '" draw:fill-color="' + color + '"');
    else
      Style('chS' + IntToStr(i), 'chart:link-data-style-to-source="true"' + labels,
        'draw:stroke="none" draw:fill="solid" draw:fill-color="' + color + '"');
    end;
    s := '<chart:series chart:style-name="chS' + IntToStr(i) + '" chart:class="' + OdsChartClass[d.Kind] + '"' +
      RangeAttr('chart:values-cell-range-address', d.Series[i].Values) + RangeAttr('chart:label-cell-address', d.Series[i].NameRef) + '>';
    if d.Kind = ckScatter then
      if d.Series[i].XValues.R1 > 0 then s := s + '<chart:domain' + RangeAttr('table:cell-range-address', d.Series[i].XValues) + '/>';
    points := Length(data.Series[i].V);
    if d.Kind = ckPie then
    begin
      for k := 0 to Min(points, 200) - 1 do
      begin
        Style('chP' + IntToStr(k), '', 'draw:fill="solid" draw:fill-color="' + Hex(ChartColor(k)) + '"');
        s := s + '<chart:data-point chart:style-name="chP' + IntToStr(k) + '"/>';
      end;
    end
    else if points > 0 then s := s + '<chart:data-point chart:repeated="' + IntToStr(points) + '"/>';
    series := series + s + '</chart:series>';
    if d.Kind = ckPie then break;          { one ring: the first series }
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
    Title('chart:title', 'chText', d.YTitle) + '<chart:grid chart:style-name="chGrid" chart:class="major"/></chart:axis>' +
    series + '<chart:wall chart:style-name="chWall"/></chart:plot-area>' + LocalTable + '</chart:chart></office:chart></office:body></office:document-content>'#10;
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
