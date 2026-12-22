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
  i, k, n, color: Integer;
  s: TChartSeries;
  plot, ser, f, labels, axes, grid: string;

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
  ser := '';
  for i := 0 to High(d.Series) do
  begin
    s := d.Series[i];
    if s.Color < 0 then color := ChartColor(i) else color := s.Color;
    ser := ser + '<c:ser>' + Val1('idx', IntToStr(i)) + Val1('order', IntToStr(i));
    if s.NameRef.R1 > 0 then ser := ser + RefXml('tx', 'strRef', s.NameRef)
    else if s.NameText <> '' then ser := ser + '<c:tx><c:v>' + XmlEsc(s.NameText) + '</c:v></c:tx>';
    case d.Kind of
      ckLine:
        ser := ser + '<c:spPr><a:ln w="22225">' + FillXml(color) + '</a:ln></c:spPr><c:marker><c:symbol val="circle"/>' +
          '<c:size val="5"/><c:spPr>' + FillXml(color) + '</c:spPr></c:marker>';
      ckScatter:
        ser := ser + '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>' +
          FillXml(color) + '</c:spPr></c:marker>';
      ckPie: ;
    else
      ser := ser + '<c:spPr>' + FillXml(color) + '</c:spPr>';
    end;
    if d.Kind in [ckColumn, ckBar] then ser := ser + Val1('invertIfNegative', '0');
    if d.Kind = ckPie then
    begin
      { each slice its own colour, the same ones as on screen }
      n := Min(MaxChartSeries, Max(s.Values.R2 - s.Values.R1, s.Values.C2 - s.Values.C1) + 1);
      for k := 0 to n - 1 do
        ser := ser + '<c:dPt>' + Val1('idx', IntToStr(k)) + Val1('bubble3D', '0') + '<c:spPr>' + FillXml(ChartColor(k)) + '</c:spPr></c:dPt>';
    end;
    ser := ser + labels;
    if d.Kind = ckScatter then
      ser := ser + RefXml('xVal', 'numRef', s.XValues) + RefXml('yVal', 'numRef', s.Values) + Val1('smooth', '0')
    else
    begin
      ser := ser + RefXml('cat', 'strRef', d.Categories) + RefXml('val', 'numRef', s.Values);
      if d.Kind = ckLine then ser := ser + Val1('smooth', '0');
    end;
    ser := ser + '</c:ser>';
  end;

  if d.Stacked then f := 'stacked' else if d.Kind in [ckColumn, ckBar] then f := 'clustered' else f := 'standard';
  case d.Kind of
    ckColumn, ckBar:
      begin
        if d.Kind = ckBar then plot := Val1('barDir', 'bar') else plot := Val1('barDir', 'col');
        plot := '<c:barChart>' + plot + Val1('grouping', f) + Val1('varyColors', '0') + ser;
        if d.Stacked then plot := plot + Val1('overlap', '100');
        plot := plot + Val1('axId', '1') + Val1('axId', '2') + '</c:barChart>';
      end;
    ckLine:
      plot := '<c:lineChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + Val1('marker', '1') +
        Val1('axId', '1') + Val1('axId', '2') + '</c:lineChart>';
    ckArea:
      plot := '<c:areaChart>' + Val1('grouping', f) + Val1('varyColors', '0') + ser + Val1('axId', '1') + Val1('axId', '2') + '</c:areaChart>';
    ckPie:
      plot := '<c:pieChart>' + Val1('varyColors', '1') + ser + Val1('firstSliceAng', '0') + '</c:pieChart>';
    ckScatter:
      plot := '<c:scatterChart>' + Val1('scatterStyle', 'lineMarker') + Val1('varyColors', '0') + ser +
        Val1('axId', '1') + Val1('axId', '2') + '</c:scatterChart>';
  end;

  grid := '<c:majorGridlines><c:spPr><a:ln w="9525">' + FillXml($D0D0D0) + '</a:ln></c:spPr></c:majorGridlines>';
  case d.Kind of
    ckPie: axes := '';
    ckScatter:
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
  if d.Legend <> lgNone then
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
