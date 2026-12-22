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

  function Val1(const tag, v: string): string;
  begin
    Result := '<c:' + tag + ' val="' + v + '"/>';
  end;

  function RefXml(const tag, kind: string; const ref: TChartRef): string;
  begin
    Result := '';
    if ref.R1 = 0 then exit;
    Result := '<c:' + tag + '><c:' + kind + '><c:f>' + XmlEsc(ChartRefText(book, ref)) + '</c:f></c:' + kind + '></c:' + tag + '>';
  end;

  { series i as it is written for a chart of the kind "as" }
  function SerXml(i: Integer; as_: TChartKind): string;
  var
    s: TChartSeries;
    k, n, color: Integer;
  begin
    s := d.Series[i];
    if s.Color < 0 then color := ChartColor(i) else color := s.Color;
    Result := '<c:ser>' + Val1('idx', IntToStr(i)) + Val1('order', IntToStr(i));
    if s.NameRef.R1 > 0 then Result := Result + RefXml('tx', 'strRef', s.NameRef)
    else if s.NameText <> '' then Result := Result + '<c:tx><c:v>' + XmlEsc(s.NameText) + '</c:v></c:tx>';
    case as_ of
      ckLine, ckRadar:
        Result := Result + '<c:spPr><a:ln w="22225">' + FillXml(color) + '</a:ln></c:spPr><c:marker><c:symbol val="circle"/>' +
          '<c:size val="5"/><c:spPr>' + FillXml(color) + '</c:spPr></c:marker>';
      ckScatter:
        Result := Result + '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>' +
          FillXml(color) + '</c:spPr></c:marker>';
      ckStock:
        begin
          { only the close, the last series, has a mark of its own: the tick }
          Result := Result + '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker>';
          if i = Min(Length(d.Series), 4) - 1 then
            Result := Result + '<c:symbol val="dash"/><c:size val="7"/><c:spPr>' + FillXml($333333) + '</c:spPr></c:marker>'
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
    Result := Result + '</c:scaling>' + Val1('delete', '0') + Val1('axPos', pos);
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
  bars := Length(d.Series);
  if kind = ckColumnLine then Dec(bars);
  if kind = ckStock then bars := Min(bars, 4);
  if kind = ckColumnLine then f := 'clustered' else f := 'standard';
  if kind in [ckColumn, ckBar] then f := 'clustered';
  if d.Stacked then f := 'stacked';
  ser := '';
  for i := 0 to bars - 1 do
    if kind = ckColumnLine then ser := ser + SerXml(i, ckColumn) else ser := ser + SerXml(i, kind);

  case kind of
    ckColumn, ckBar, ckColumnLine:
      begin
        if kind = ckBar then plot := Val1('barDir', 'bar') else plot := Val1('barDir', 'col');
        plot := '<c:barChart>' + plot + Val1('grouping', f) + Val1('varyColors', '0') + ser;
        if d.Stacked then plot := plot + Val1('overlap', '100');
        plot := plot + AxisIds + '</c:barChart>';
        if kind = ckColumnLine then
          plot := plot + '<c:lineChart>' + Val1('grouping', 'standard') + Val1('varyColors', '0') + SerXml(bars, ckLine) +
            Val1('marker', '1') + AxisIds + '</c:lineChart>';
      end;
    ckLine:
      plot := '<c:lineChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + Val1('marker', '1') + AxisIds + '</c:lineChart>';
    ckArea:
      plot := '<c:areaChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + AxisIds + '</c:areaChart>';
    ckPie:
      plot := '<c:pieChart>' + Val1('varyColors', '1') + ser + Val1('firstSliceAng', '0') + '</c:pieChart>';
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
        if bars = 4 then
          plot := plot + '<c:upDownBars>' + Val1('gapWidth', '150') + '<c:upBars><c:spPr>' + FillXml($5A9E46) + '</c:spPr></c:upBars>' +
            '<c:downBars><c:spPr>' + FillXml($C4433F) + '</c:spPr></c:downBars></c:upDownBars>';
        plot := plot + AxisIds + '</c:stockChart>';
      end;
  end;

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

  Result := XmlHead + '<c:chartSpace xmlns:c="' + NsC + '" xmlns:a="' + NsA + '" xmlns:r="' + NsRel + '"><c:roundedCorners val="0"/><c:chart>';
  if d.Title <> '' then Result := Result + RichXml(d.Title, 1400) + Val1('autoTitleDeleted', '0')
  else Result := Result + Val1('autoTitleDeleted', '1');
  Result := Result + '<c:plotArea><c:layout/>' + plot + axes + '</c:plotArea>';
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
