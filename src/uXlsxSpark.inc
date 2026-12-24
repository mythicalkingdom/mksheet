{ sparklines in an .xlsx file: x14:sparklineGroups in the sheet's extension list (included by uXlsx) }

const
  SparkExt = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
  SparkAttrs: array[TSparkMark] of string = ('markers', 'high', 'low', 'first', 'last', 'negative');

function SparkXml(book: TWorkbook; sh: TSheet): string;
var
  lay: TSheetLayout;
  done: array of Boolean;
  i, j: Integer;
  d, e: TSparkline;
  m: TSparkMark;
  x, items: string;

  function Color(const tag: string; c: Integer): string;
  begin
    Result := '<x14:color' + tag + ' rgb="FF' + IntToHex(c and $FFFFFF, 6) + '"/>';
  end;

begin
  Result := '';
  lay := sh.Layout;
  if lay.SparkCount = 0 then exit;
  done := nil;
  SetLength(done, lay.SparkCount);
  for i := 0 to lay.SparkCount - 1 do
  begin
    if done[i] then continue;
    d := lay.Spark(i);
    items := '';
    { those that look alike are one group }
    for j := i to lay.SparkCount - 1 do
    begin
      e := lay.Spark(j);
      if done[j] or (e.Kind <> d.Kind) or (e.Color <> d.Color) or (e.MarkColor <> d.MarkColor) or (e.Marks <> d.Marks) then continue;
      done[j] := True;
      items := items + '<x14:sparkline>';
      if e.Data.R1 > 0 then items := items + '<xm:f>' + XmlEsc(StringReplace(ChartRefText(book, e.Data), '$', '', [rfReplaceAll])) + '</xm:f>';
      items := items + '<xm:sqref>' + ColLetters(e.Col) + IntToStr(e.Row) + '</xm:sqref></x14:sparkline>';
    end;
    x := '<x14:sparklineGroup displayEmptyCellsAs="gap"';
    if d.Kind = spColumn then x := x + ' type="column"' else if d.Kind = spWinLoss then x := x + ' type="stacked"';
    for m := Low(TSparkMark) to High(TSparkMark) do
      if m in d.Marks then x := x + ' ' + SparkAttrs[m] + '="1"';
    x := x + '>' + Color('Series', d.Color) + Color('Negative', d.MarkColor) + Color('Axis', 0) + Color('Markers', d.MarkColor) +
      Color('First', d.MarkColor) + Color('Last', d.MarkColor) + Color('High', d.MarkColor) + Color('Low', d.MarkColor);
    Result := Result + x + '<x14:sparklines>' + items + '</x14:sparklines></x14:sparklineGroup>';
  end;
  Result := '<extLst><ext uri="' + SparkExt + '" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
    '<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' + Result +
    '</x14:sparklineGroups></ext></extLst>';
end;

procedure ReadSparks(book: TWorkbook; sh: TSheet; doc: TXMLDocument);
var
  exts, groups, items: TList;
  i, j, k, r, c: Integer;
  g, f: TDOMNode;
  d: TSparkline;
  m: TSparkMark;
  v: string;
begin
  exts := NodeChildren(Child(doc.DocumentElement, 'extLst'), 'ext');
  try
    for i := 0 to exts.Count - 1 do
    begin
      groups := NodeChildren(Child(TDOMNode(exts[i]), 'x14:sparklineGroups'), 'x14:sparklineGroup');
      try
        for j := 0 to groups.Count - 1 do
        begin
          g := TDOMNode(groups[j]);
          d := Default(TSparkline);
          if Attr(g, 'type') = 'column' then d.Kind := spColumn
          else if Attr(g, 'type') = 'stacked' then d.Kind := spWinLoss;
          for m := Low(TSparkMark) to High(TSparkMark) do
          begin
            v := Attr(g, SparkAttrs[m]);
            if (v = '1') or (v = 'true') then Include(d.Marks, m);
          end;
          d.Color := RgbOf(Child(g, 'x14:colorSeries'));
          if d.Color < 0 then d.Color := $376092;
          d.MarkColor := RgbOf(Child(g, 'x14:colorNegative'));
          if d.MarkColor < 0 then d.MarkColor := $D00000;
          items := NodeChildren(Child(g, 'x14:sparklines'), 'x14:sparkline');
          try
            for k := 0 to items.Count - 1 do
            begin
              f := Child(TDOMNode(items[k]), 'xm:sqref');
              if (f = nil) or not ParseRef(UTF8Encode(f.TextContent), r, c) then continue;
              d.Row := r;
              d.Col := c;
              f := Child(TDOMNode(items[k]), 'xm:f');
              if f = nil then d.Data := NoChartRef else d.Data := ParseChartRef(book, sh, UTF8Encode(f.TextContent));
              sh.Layout.AddSpark(d);
            end;
          finally
            items.Free;
          end;
        end;
      finally
        groups.Free;
      end;
    end;
  finally
    exts.Free;
  end;
end;
