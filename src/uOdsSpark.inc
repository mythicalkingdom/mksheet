{ sparklines in an .ods file, as LibreOffice writes them: calcext:sparkline-groups in the table (included by uOds) }

const
  OdsSparkAttrs: array[TSparkMark] of string = ('markers', 'high', 'low', 'first', 'last', 'negative');

function SparkOdsXml(book: TWorkbook; sh: TSheet): string;
var
  lay: TSheetLayout;
  done: array of Boolean;
  i, j: Integer;
  d, e: TSparkline;
  m: TSparkMark;
  x, items, name: string;

  function Color(const tag: string; c: Integer): string;
  begin
    Result := ' calcext:color-' + tag + '="#' + LowerCase(IntToHex(c and $FFFFFF, 6)) + '"';
  end;

begin
  Result := '';
  lay := sh.Layout;
  if lay.SparkCount = 0 then exit;
  name := book.Names[book.IndexOf(sh)];
  done := nil;
  SetLength(done, lay.SparkCount);
  for i := 0 to lay.SparkCount - 1 do
  begin
    if done[i] then continue;
    d := lay.Spark(i);
    items := '';
    for j := i to lay.SparkCount - 1 do
    begin
      e := lay.Spark(j);
      if done[j] or (e.Kind <> d.Kind) or (e.Color <> d.Color) or (e.MarkColor <> d.MarkColor) or (e.Marks <> d.Marks) then continue;
      done[j] := True;
      items := items + '<calcext:sparkline calcext:cell-address="' + XmlEsc(OdsAddr(name, e.Row, e.Col)) + '"';
      if e.Data.R1 > 0 then items := items + ' calcext:data-range="' + XmlEsc(OdsRange(book, e.Data)) + '"';
      items := items + '/>';
    end;
    x := '<calcext:sparkline-group calcext:type="';
    if d.Kind = spColumn then x := x + 'column' else if d.Kind = spWinLoss then x := x + 'stacked' else x := x + 'line';
    x := x + '" calcext:line-width="0.75pt" calcext:display-empty-cells-as="gap"';
    for m := Low(TSparkMark) to High(TSparkMark) do
      if m in d.Marks then x := x + ' calcext:' + OdsSparkAttrs[m] + '="true"';
    x := x + Color('series', d.Color) + Color('negative', d.MarkColor) + Color('axis', 0) + Color('markers', d.MarkColor) +
      Color('first', d.MarkColor) + Color('last', d.MarkColor) + Color('high', d.MarkColor) + Color('low', d.MarkColor);
    Result := Result + x + '><calcext:sparklines>' + items + '</calcext:sparklines></calcext:sparkline-group>';
  end;
  Result := '<calcext:sparkline-groups>' + Result + '</calcext:sparkline-groups>'#10;
end;

procedure ReadOdsSparks(book: TWorkbook; sh: TSheet; tableNode: TDOMNode);
var
  list, g, holder, n: TDOMNode;
  d: TSparkline;
  m: TSparkMark;
  at: TChartRef;

  function Rgb(const attr_: string; otherwise_: Integer): Integer;
  var
    v: string;
  begin
    v := Attr(g, attr_);
    if (Length(v) = 7) and (v[1] = '#') then Result := StrToIntDef('$' + Copy(v, 2, 6), otherwise_)
    else Result := otherwise_;
  end;

begin
  list := tableNode.FindNode('calcext:sparkline-groups');
  if list = nil then exit;
  g := list.FirstChild;
  while g <> nil do
  begin
    if (g.NodeType = ELEMENT_NODE) and (UTF8Encode(g.NodeName) = 'calcext:sparkline-group') then
    begin
      d := Default(TSparkline);
      if Attr(g, 'calcext:type') = 'column' then d.Kind := spColumn
      else if Attr(g, 'calcext:type') = 'stacked' then d.Kind := spWinLoss;
      for m := Low(TSparkMark) to High(TSparkMark) do
        if Attr(g, 'calcext:' + OdsSparkAttrs[m]) = 'true' then Include(d.Marks, m);
      d.Color := Rgb('calcext:color-series', $376092);
      d.MarkColor := Rgb('calcext:color-negative', $D00000);
      holder := g.FindNode('calcext:sparklines');
      if holder <> nil then
      begin
        n := holder.FirstChild;
        while n <> nil do
        begin
          if n.NodeType = ELEMENT_NODE then
          begin
            at := ParseOdsRange(book, sh, Attr(n, 'calcext:cell-address'));
            if at.R1 > 0 then
            begin
              d.Row := at.R1;
              d.Col := at.C1;
              d.Data := ParseOdsRange(book, sh, Attr(n, 'calcext:data-range'));
              sh.Layout.AddSpark(d);
            end;
          end;
          n := n.NextSibling;
        end;
      end;
    end;
    g := g.NextSibling;
  end;
end;
