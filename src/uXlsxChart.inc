{ Charts in Excel workbooks (part of uXlsx): DrawingML drawings and charts.  SPDX-License-Identifier: GPL-3.0-or-later }

const
  EmuPerPt = 12700;
  NsDrawing = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  NsA = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  NsC = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  RelDrawing = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
  RelChart = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
  XmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10;
  RelsHead = XmlHead + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';

{ ------------------------------------------------------------------ writing }

function RelXml(n: Integer; const kind, target: string): string;
begin
  Result := '<Relationship Id="rId' + IntToStr(n) + '" Type="' + kind + '" Target="' + target + '"/>';
end;

function Emu(points: Double): string;
begin
  Result := IntToStr(Round(points * EmuPerPt));
end;

{ 'Sheet 1'!$A$1:$A$5 }
function ChartRefText(book: TWorkbook; const ref: TChartRef): string;
var
  sh: TSheet;
begin
  Result := '';
  if ref.R1 = 0 then exit;
  sh := book.ById(ref.SheetId);
  if sh = nil then exit;
  Result := '''' + StringReplace(book.Names[book.IndexOf(sh)], '''', '''''', [rfReplaceAll]) + '''!$' + ColLetters(ref.C1) + '$' + IntToStr(ref.R1);
  if (ref.R1 <> ref.R2) or (ref.C1 <> ref.C2) then
    Result := Result + ':$' + ColLetters(ref.C2) + '$' + IntToStr(ref.R2);
end;

function FillXml(color: Integer): string;
begin
  Result := '<a:solidFill><a:srgbClr val="' + IntToHex(color and $FFFFFF, 6) + '"/></a:solidFill>';
end;

function RichXml(const text: string; size: Integer): string;
begin
  Result := '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="' + IntToStr(size) + '"/></a:pPr><a:r><a:rPr sz="' +
    IntToStr(size) + '"/><a:t>' + XmlEsc(text) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>';
end;

function DrawingXml(sh: TSheet): string;
var
  i: Integer;
  d: TChartDef;
begin
  Result := XmlHead + '<xdr:wsDr xmlns:xdr="' + NsDrawing + '" xmlns:a="' + NsA + '">';
  for i := 0 to sh.Layout.ChartCount - 1 do
  begin
    d := sh.Layout.Chart(i);
    Result := Result + '<xdr:oneCellAnchor><xdr:from><xdr:col>' + IntToStr(d.Col - 1) + '</xdr:col><xdr:colOff>' + Emu(d.DX) +
      '</xdr:colOff><xdr:row>' + IntToStr(d.Row - 1) + '</xdr:row><xdr:rowOff>' + Emu(d.DY) + '</xdr:rowOff></xdr:from>' +
      '<xdr:ext cx="' + Emu(d.W) + '" cy="' + Emu(d.H) + '"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' +
      IntToStr(i + 2) + '" name="' + XmlEsc(d.Name) + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="' + NsC + '">' +
      '<c:chart xmlns:c="' + NsC + '" xmlns:r="' + NsRel + '" r:id="rId' + IntToStr(i + 1) + '"/>' +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>';
  end;
  Result := Result + '</xdr:wsDr>';
end;

function ChartXml(book: TWorkbook; const d: TChartDef): string;
var
  i, bars: Integer;
  plot, ser, f, labels, axes, grid: string;
  kind: TChartKind;
  deep, volume, percent, right: Boolean;
  three, gone, ser2: string;

  function Val1(const tag, v: string): string;
  begin
    Result := '<c:' + tag + ' val="' + v + '"/>';
  end;

  { the numbers as they are now, stored beside the reference: without them Excel drops the high-low lines of a stock chart }
  function CacheXml(const ref: TChartRef): string;
  var
    sh: TSheet;
    i, n, r, c: Integer;
    v: Double;
    pts: string;
  begin
    Result := '';
    sh := book.ById(ref.SheetId);
    if sh = nil then exit;
    n := Min(MaxChartPoints, Max(ref.R2 - ref.R1, ref.C2 - ref.C1) + 1);
    pts := '';
    for i := 0 to n - 1 do
    begin
      if ref.C2 > ref.C1 then begin r := ref.R1; c := ref.C1 + i; end
      else begin r := ref.R1 + i; c := ref.C1; end;
      if CellNum(sh, r, c, v) then pts := pts + '<c:pt idx="' + IntToStr(i) + '"><c:v>' + Num(v) + '</c:v></c:pt>';
    end;
    Result := '<c:numCache><c:formatCode>General</c:formatCode>' + Val1('ptCount', IntToStr(n)) + pts + '</c:numCache>';
  end;

  function RefXml(const tag, kind: string; const ref: TChartRef): string;
  var
    cache: string;
  begin
    Result := '';
    if ref.R1 = 0 then exit;
    if kind = 'numRef' then cache := CacheXml(ref) else cache := '';
    Result := '<c:' + tag + '><c:' + kind + '><c:f>' + XmlEsc(ChartRefText(book, ref)) + '</c:f>' + cache + '</c:' + kind + '></c:' + tag + '>';
  end;

  { series i as it is written for a chart of the kind "as" }
  function SerXml(i: Integer; as_: TChartKind): string;
  var
    s: TChartSeries;
    k, n, color: Integer;
  begin
    s := d.Series[i];
    if s.Color < 0 then color := ChartColor(i) else color := s.Color;
    if volume and (i = 0) then color := $A9BEDD;
    Result := '<c:ser>' + Val1('idx', IntToStr(i)) + Val1('order', IntToStr(i));
    if s.NameRef.R1 > 0 then Result := Result + RefXml('tx', 'strRef', s.NameRef)
    else if s.NameText <> '' then Result := Result + '<c:tx><c:v>' + XmlEsc(s.NameText) + '</c:v></c:tx>';
    case as_ of
      ckLine, ckRadar:
        if deep then
          { a ribbon: filled, and no marks }
          Result := Result + '<c:spPr>' + FillXml(color) + '<a:ln w="9525">' + FillXml(color) + '</a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
        else
        Result := Result + '<c:spPr><a:ln w="22225">' + FillXml(color) + '</a:ln></c:spPr><c:marker><c:symbol val="circle"/>' +
          '<c:size val="5"/><c:spPr>' + FillXml(color) + '</c:spPr></c:marker>';
      ckScatter:
        Result := Result + '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>' +
          FillXml(color) + '</c:spPr></c:marker>';
      ckStock:
        begin
          { only the close, the last series, has a mark of its own: the tick }
          Result := Result + '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker>';
          if i = bars - 1 then
            Result := Result + '<c:symbol val="dash"/><c:size val="7"/><c:spPr>' + FillXml($333333) + '<a:ln w="9525">' + FillXml($333333) + '</a:ln></c:spPr></c:marker>'
          else
            Result := Result + '<c:symbol val="none"/></c:marker>';
        end;
      ckPie, ckDoughnut: ;
    else
      Result := Result + '<c:spPr>' + FillXml(color) + '</c:spPr>';
    end;
    if as_ in [ckColumn, ckBar, ckBubble] then Result := Result + Val1('invertIfNegative', '0');
    if as_ in [ckPie, ckDoughnut] then
    begin
      { each slice its own colour, the same ones as on screen }
      n := Min(MaxChartSeries, Max(s.Values.R2 - s.Values.R1, s.Values.C2 - s.Values.C1) + 1);
      for k := 0 to n - 1 do
        Result := Result + '<c:dPt>' + Val1('idx', IntToStr(k)) + Val1('bubble3D', '0') + '<c:spPr>' + FillXml(ChartColor(k)) +
          '</c:spPr></c:dPt>';
    end;
    Result := Result + labels;
    if (s.Trend <> trNone) and ChartHasTrend(d) then
    begin
      Result := Result + '<c:trendline><c:spPr><a:ln w="15875">' + FillXml(color) + '<a:prstDash val="dash"/></a:ln></c:spPr>';
      case s.Trend of
        trExponential: Result := Result + Val1('trendlineType', 'exp');
        trLogarithmic: Result := Result + Val1('trendlineType', 'log');
        trPower: Result := Result + Val1('trendlineType', 'power');
        trAverage: Result := Result + Val1('trendlineType', 'movingAvg') + Val1('period', '3');
      else Result := Result + Val1('trendlineType', 'linear');
      end;
      Result := Result + Val1('dispRSqr', '0') + Val1('dispEq', IntToStr(Ord(s.Equation and (s.Trend <> trAverage)))) + '</c:trendline>';
    end;
    if as_ in [ckScatter, ckBubble] then
    begin
      Result := Result + RefXml('xVal', 'numRef', s.XValues) + RefXml('yVal', 'numRef', s.Values);
      if as_ = ckBubble then Result := Result + RefXml('bubbleSize', 'numRef', s.Sizes) + Val1('bubble3D', '0')
      else Result := Result + Val1('smooth', '0');
    end
    else
    begin
      Result := Result + RefXml('cat', 'strRef', d.Categories) + RefXml('val', 'numRef', s.Values);
      if as_ in [ckLine, ckStock] then Result := Result + Val1('smooth', '0');
    end;
    Result := Result + '</c:ser>';
  end;

  function OnRight(i: Integer): Boolean;
  begin
    Result := right and d.Series[i].Secondary;
  end;

  { the series that have the right hand axis: a chart of their own over the other }
  function RightChart: string;
  begin
    Result := '';
    if ser2 = '' then exit;
    case kind of
      ckColumn, ckColumnLine:
        Result := '<c:barChart>' + Val1('barDir', 'col') + Val1('grouping', 'clustered') + Val1('varyColors', '0') + ser2 +
          Val1('axId', '3') + Val1('axId', '4') + '</c:barChart>';
      ckLine:
        Result := '<c:lineChart>' + Val1('grouping', 'standard') + Val1('varyColors', '0') + ser2 + Val1('marker', '1') +
          Val1('axId', '3') + Val1('axId', '4') + '</c:lineChart>';
      ckScatter:
        Result := '<c:scatterChart>' + Val1('scatterStyle', 'lineMarker') + Val1('varyColors', '0') + ser2 +
          Val1('axId', '3') + Val1('axId', '4') + '</c:scatterChart>';
    end;
  end;

  function AxisIds: string;
  begin
    Result := Val1('axId', '1') + Val1('axId', '2');
  end;

  function Axis(const tag, id, other, pos, title, extra: string; reversed: Boolean; const crosses: string): string;
  var
    labelsAt: string;
  begin
    { the labels of the categories stay at the edge, clear of bars below zero }
    if id = '1' then labelsAt := 'low' else labelsAt := 'nextTo';
    Result := '<c:' + tag + '>' + Val1('axId', id) + '<c:scaling>';
    if reversed then Result := Result + Val1('orientation', 'maxMin') else Result := Result + Val1('orientation', 'minMax');
    Result := Result + '</c:scaling>' + Val1('delete', gone) + Val1('axPos', pos);
    if (tag = 'valAx') and (id = '2') then Result := Result + grid;
    if title <> '' then Result := Result + RichXml(title, 1000);
    Result := Result + Val1('majorTickMark', 'out') + Val1('minorTickMark', 'none') + Val1('tickLblPos', labelsAt) +
      '<c:spPr><a:ln w="9525">' + FillXml($808080) + '</a:ln></c:spPr>' + Val1('crossAx', other) + Val1('crosses', crosses) + extra + '</c:' + tag + '>';
  end;

begin
  labels := '';
  if d.Labels then
    labels := '<c:dLbls>' + Val1('showLegendKey', '0') + Val1('showVal', '1') + Val1('showCatName', '0') +
      Val1('showSerName', '0') + Val1('showPercent', '0') + Val1('showBubbleSize', '0') + '</c:dLbls>';
  kind := d.Kind;
  { Excel wants three or four series for a stock chart }
  if (kind = ckStock) and (Length(d.Series) < 3) then kind := ckLine;
  if (kind = ckColumnLine) and (Length(d.Series) < 2) then kind := ckColumn;
  volume := (kind = ckStock) and d.Volume and (Length(d.Series) >= 4);
  percent := d.Stacked and d.Percent and ChartHasPercent(kind);
  deep := d.Depth and ChartHasDepth(kind);
  gone := '0';
  bars := Length(d.Series);
  if kind = ckColumnLine then Dec(bars);
  if kind = ckStock then bars := Min(bars, 4 + Ord(volume));
  if kind = ckColumnLine then f := 'clustered' else f := 'standard';
  if kind in [ckColumn, ckBar] then f := 'clustered';
  if d.Stacked then f := 'stacked';
  if percent then f := 'percentStacked';
  right := False;
  if ChartHasSecondary(d) and (kind = d.Kind) then
    for i := 0 to High(d.Series) do
      if d.Series[i].Secondary then
        for bars := 0 to High(d.Series) do
          if not d.Series[bars].Secondary then right := True;
  bars := Length(d.Series);
  if kind = ckColumnLine then Dec(bars);
  if kind = ckStock then bars := Min(bars, 4 + Ord(volume));
  ser := '';
  ser2 := '';
  for i := Ord(volume) to bars - 1 do
  begin
    if kind = ckColumnLine then three := SerXml(i, ckColumn) else three := SerXml(i, kind);
    if OnRight(i) then ser2 := ser2 + three else ser := ser + three;
  end;

  case kind of
    ckColumn, ckBar, ckColumnLine:
      begin
        if kind = ckBar then plot := Val1('barDir', 'bar') else plot := Val1('barDir', 'col');
        if deep then
          plot := '<c:bar3DChart>' + plot + Val1('grouping', f) + Val1('varyColors', '0') + ser + Val1('shape', 'box') +
            AxisIds + '</c:bar3DChart>'
        else
        begin
          plot := '<c:barChart>' + plot + Val1('grouping', f) + Val1('varyColors', '0') + ser;
          if d.Stacked then plot := plot + Val1('overlap', '100');
          plot := plot + AxisIds + '</c:barChart>';
        end;
        if kind = ckColumnLine then
        begin
          plot := plot + RightChart + '<c:lineChart>' + Val1('grouping', 'standard') + Val1('varyColors', '0') + SerXml(bars, ckLine) +
            Val1('marker', '1');
          if OnRight(bars) then plot := plot + Val1('axId', '3') + Val1('axId', '4') + '</c:lineChart>'
          else plot := plot + AxisIds + '</c:lineChart>';
        end;
      end;
    ckLine:
      if deep then
        plot := '<c:line3DChart>' + Val1('grouping', 'standard') + Val1('varyColors', '0') + ser + AxisIds + Val1('axId', '3') +
          '</c:line3DChart>'
      else
        plot := '<c:lineChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + Val1('marker', '1') + AxisIds + '</c:lineChart>';
    ckArea:
      if deep then
        plot := '<c:area3DChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + AxisIds + '</c:area3DChart>'
      else
        plot := '<c:areaChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + AxisIds + '</c:areaChart>';
    ckPie:
      if deep then plot := '<c:pie3DChart>' + Val1('varyColors', '1') + ser + '</c:pie3DChart>'
      else plot := '<c:pieChart>' + Val1('varyColors', '1') + ser + Val1('firstSliceAng', '0') + '</c:pieChart>';
    ckDoughnut:
      plot := '<c:doughnutChart>' + Val1('varyColors', '1') + ser + Val1('firstSliceAng', '0') + Val1('holeSize', '50') +
        '</c:doughnutChart>';
    ckRadar:
      plot := '<c:radarChart>' + Val1('radarStyle', 'marker') + Val1('varyColors', '0') + ser + AxisIds + '</c:radarChart>';
    ckScatter:
      plot := '<c:scatterChart>' + Val1('scatterStyle', 'lineMarker') + Val1('varyColors', '0') + ser + AxisIds + '</c:scatterChart>';
    ckBubble:
      plot := '<c:bubbleChart>' + Val1('varyColors', '0') + ser + Val1('bubbleScale', '50') + Val1('showNegBubbles', '0') +
        AxisIds + '</c:bubbleChart>';
    ckStock:
      begin
        plot := '<c:stockChart>' + ser + '<c:hiLowLines><c:spPr><a:ln w="9525">' + FillXml($555555) + '</a:ln></c:spPr></c:hiLowLines>';
        if bars - Ord(volume) = 4 then
          plot := plot + '<c:upDownBars>' + Val1('gapWidth', '150') + '<c:upBars><c:spPr>' + FillXml($5A9E46) + '</c:spPr></c:upBars>' +
            '<c:downBars><c:spPr>' + FillXml($C4433F) + '</c:spPr></c:downBars></c:upDownBars>';
        if volume then
        begin
          { the volume as columns on the left axis, the prices on an axis of their own at the right }
          plot := plot + Val1('axId', '3') + Val1('axId', '4') + '</c:stockChart>';
          plot := '<c:barChart>' + Val1('barDir', 'col') + Val1('grouping', 'clustered') + Val1('varyColors', '0') +
            SerXml(0, ckColumn) + AxisIds + '</c:barChart>' + plot;
        end
        else
          plot := plot + AxisIds + '</c:stockChart>';
      end;
  end;

  if right and (kind <> ckColumnLine) then plot := plot + RightChart;

  grid := '<c:majorGridlines><c:spPr><a:ln w="9525">' + FillXml($D0D0D0) + '</a:ln></c:spPr></c:majorGridlines>';
  case kind of
    ckPie, ckDoughnut: axes := '';
    ckScatter, ckBubble:
      axes := Axis('valAx', '1', '2', 'b', d.XTitle, '', False, 'autoZero') + Axis('valAx', '2', '1', 'l', d.YTitle, '', False, 'autoZero');
    ckBar:
      { the first category at the top, and the numbers still along the bottom }
      axes := Axis('catAx', '1', '2', 'l', d.XTitle, '', True, 'autoZero') + Axis('valAx', '2', '1', 'b', d.YTitle, '', False, 'max');
  else
    axes := Axis('catAx', '1', '2', 'b', d.XTitle, '', False, 'autoZero') + Axis('valAx', '2', '1', 'l', d.YTitle, '', False, 'autoZero');
  end;
  if volume or right then
  begin
    gone := '1';
    if kind = ckScatter then axes := axes + Axis('valAx', '3', '4', 'b', '', '', False, 'autoZero')
    else axes := axes + Axis('catAx', '3', '4', 'b', '', '', False, 'autoZero');
    gone := '0';
    grid := '';
    axes := axes + Axis('valAx', '4', '3', 'r', d.Y2Title, '', False, 'max');
  end;
  if deep and (kind = ckLine) then
    axes := axes + '<c:serAx>' + Val1('axId', '3') + '<c:scaling>' + Val1('orientation', 'minMax') + '</c:scaling>' +
      Val1('delete', '1') + Val1('axPos', 'b') + Val1('tickLblPos', 'nextTo') + Val1('crossAx', '2') + '</c:serAx>';
  three := '';
  if deep then
    if kind = ckPie then three := '<c:view3D>' + Val1('rotX', '30') + Val1('rotY', '0') + Val1('rAngAx', '0') + '</c:view3D>'
    else three := '<c:view3D>' + Val1('rotX', '15') + Val1('rotY', '20') + Val1('rAngAx', '1') + '</c:view3D>';

  Result := XmlHead + '<c:chartSpace xmlns:c="' + NsC + '" xmlns:a="' + NsA + '" xmlns:r="' + NsRel + '"><c:roundedCorners val="0"/><c:chart>';
  if d.Title <> '' then Result := Result + RichXml(d.Title, 1400) + Val1('autoTitleDeleted', '0')
  else Result := Result + Val1('autoTitleDeleted', '1');
  Result := Result + three + '<c:plotArea><c:layout/>' + plot + axes + '</c:plotArea>';
  if (d.Legend <> lgNone) and (kind <> ckStock) then
  begin
    case d.Legend of
      lgBottom: f := 'b';
      lgTop: f := 't';
    else f := 'r';
    end;
    Result := Result + '<c:legend>' + Val1('legendPos', f) + Val1('overlay', '0') + '</c:legend>';
  end;
  Result := Result + Val1('plotVisOnly', '1') + Val1('dispBlanksAs', 'gap') + '</c:chart></c:chartSpace>';
end;
