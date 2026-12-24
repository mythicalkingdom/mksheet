{ ---- slicers ---- }

const
  NsX14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  NsX15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
  NsSlicerDraw = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
  RelSlicer = 'http://schemas.microsoft.com/office/2007/relationships/slicer';
  RelSlicerCache = 'http://schemas.microsoft.com/office/2007/relationships/slicerCache';
  EmuPerPixel = 9525;

{ the first element of this local name below node, or node itself }
function Within(node: TDOMNode; const name: string): TDOMNode;
var
  c: TDOMNode;
begin
  if node = nil then exit(nil);
  if (node.NodeType = ELEMENT_NODE) and (LocalName(node) = name) then exit(node);
  c := node.FirstChild;
  while c <> nil do
  begin
    Result := Within(c, name);
    if Result <> nil then exit;
    c := c.NextSibling;
  end;
  Result := nil;
end;

{ every element of this local name below node }
procedure AllWithin(node: TDOMNode; const name: string; found: TList);
var
  c: TDOMNode;
begin
  if (node.NodeType = ELEMENT_NODE) and (LocalName(node) = name) then found.Add(node);
  c := node.FirstChild;
  while c <> nil do
  begin
    AllWithin(c, name, found);
    c := c.NextSibling;
  end;
end;

function KindEnds(const kind, tail: string): Boolean;
begin
  Result := Copy(kind, Length(kind) - Length(tail) + 1, MaxInt) = tail;
end;

type
  TReadCache = record
    Name: string;
    Slicer: TSlicer;        { Table, Pivot, PivotSheet and Field }
  end;

function SlicerItemsKnown(book: TWorkbook; const s: TSlicer): Boolean;
var
  items: TStringList;
begin
  items := TStringList.Create;
  try
    Result := ((s.Table <> '') or (s.Pivot <> '')) and SlicerItems(book, s, items);
  finally
    items.Free;
  end;
end;

{ the names the workbook gives the choices of slicers and timelines are not names of the user's: taken out before the
  names are read }
procedure DropSlicerNames(sink: TZipSink; wdoc: TXMLDocument);
var
  rels: TRelList;
  i, j: Integer;
  doc: TXMLDocument;
  list, c, next: TDOMNode;
  caches: TStringList;
begin
  list := Child(wdoc.DocumentElement, 'definedNames');
  if list = nil then exit;
  caches := TStringList.Create;
  try
    caches.CaseSensitive := False;
    rels := PartRels(sink, 'xl/workbook.xml');
    for i := 0 to High(rels) do
      if (KindEnds(rels[i].Kind, '/slicerCache') or KindEnds(rels[i].Kind, '/timelineCache')) and (sink.Get(rels[i].Target) <> nil) then
      begin
        doc := ParseXml(sink.Get(rels[i].Target));
        caches.Add(Attr(doc.DocumentElement, 'name'));
        doc.Free;
      end;
    c := list.FirstChild;
    while c <> nil do
    begin
      next := c.NextSibling;
      if (c.NodeType = ELEMENT_NODE) and (caches.IndexOf(Attr(c, 'name')) >= 0) then list.RemoveChild(c).Free;
      c := next;
    end;
  finally
    caches.Free;
  end;
end;

procedure ReadSlicers(book: TWorkbook; sink: TZipSink; wdoc: TXMLDocument; targets: TStrings; left: TStrings);
var
  caches: array of TReadCache;
  tables: array of record Id: Integer; Name: string; Ids: array of Integer; Columns: array of string; end;
  rels, srels, wrels: TRelList;
  doc, drawing: TXMLDocument;
  root, e, x: TDOMNode;
  found, anchors: TList;
  i, j, k, m, t, col: Integer;
  s: TSlicer;
  list: TSlicerArray;
  c: TReadCache;
  lost: Boolean;
  fields: TStringList;

  { the sheet (our SheetId) whose sheetId in the workbook is this }
  function SheetOf(const id: string): Integer;
  var
    sheets: TList;
    q: Integer;
  begin
    Result := 0;
    sheets := NodeChildren(Child(wdoc.DocumentElement, 'sheets'), 'sheet');
    for q := 0 to sheets.Count - 1 do
      if (Attr(TDOMNode(sheets[q]), 'sheetId') = id) and (q < book.Count) then Result := book[q].SheetId;
    sheets.Free;
  end;

  function Place(node: TDOMNode; const part, field, off: string): Integer;
  var
    p: TDOMNode;
  begin
    p := Within(Within(node, part), field);
    if p = nil then exit(0);
    Result := StrToIntDef(AllText(p), 0);
    if off <> '' then Result := Result div EmuPerPixel else Inc(Result);
  end;

begin
  caches := nil;
  tables := nil;
  lost := False;
  { the tables by the numbers the file gives them and their columns }
  for i := 0 to targets.Count - 1 do
  begin
    rels := PartRels(sink, targets[i]);
    for j := 0 to High(rels) do
      if (rels[j].Kind = RelTable) and (sink.Get(rels[j].Target) <> nil) then
      begin
        doc := ParseXml(sink.Get(rels[j].Target));
        t := Length(tables);
        SetLength(tables, t + 1);
        root := doc.DocumentElement;
        tables[t].Id := StrToIntDef(Attr(root, 'id'), -1);
        tables[t].Name := Attr(root, 'displayName');
        found := TList.Create;
        AllWithin(root, 'tableColumn', found);
        SetLength(tables[t].Ids, found.Count);
        SetLength(tables[t].Columns, found.Count);
        for k := 0 to found.Count - 1 do
        begin
          tables[t].Ids[k] := StrToIntDef(Attr(TDOMNode(found[k]), 'id'), -1);
          tables[t].Columns[k] := TableNameIn(Attr(TDOMNode(found[k]), 'name'));
        end;
        found.Free;
        doc.Free;
      end;
  end;
  { what each choice is among }
  wrels := PartRels(sink, 'xl/workbook.xml');
  for i := 0 to High(wrels) do
  begin
    if not KindEnds(wrels[i].Kind, '/slicerCache') or (sink.Get(wrels[i].Target) = nil) then continue;
    doc := ParseXml(sink.Get(wrels[i].Target));
    root := doc.DocumentElement;
    c := Default(TReadCache);
    c.Name := Attr(root, 'name');
    c.Slicer.Field := Attr(root, 'sourceName');
    x := Within(root, 'tableSlicerCache');
    if x <> nil then
    begin
      for t := 0 to High(tables) do
        if IntToStr(tables[t].Id) = Attr(x, 'tableId') then
          for col := 0 to High(tables[t].Ids) do
            if IntToStr(tables[t].Ids[col]) = Attr(x, 'column') then
            begin
              c.Slicer.Table := tables[t].Name;
              c.Slicer.Field := tables[t].Columns[col];
            end;
    end
    else
    begin
      found := TList.Create;
      AllWithin(root, 'pivotTable', found);
      { one pivot table that is read as such: a choice shared by several is not worked yet }
      if (found.Count = 1) and (Within(root, 'tabular') <> nil) then
      begin
        c.Slicer.PivotSheet := SheetOf(Attr(TDOMNode(found[0]), 'tabId'));
        c.Slicer.Pivot := Attr(TDOMNode(found[0]), 'name');
      end;
      found.Free;
    end;
    SetLength(caches, Length(caches) + 1);
    caches[High(caches)] := c;
    doc.Free;
  end;
  for i := 0 to targets.Count - 1 do
  begin
    if i >= book.Count then break;
    list := nil;
    rels := PartRels(sink, targets[i]);
    for j := 0 to High(rels) do
    begin
      if not KindEnds(rels[j].Kind, '/slicer') or (sink.Get(rels[j].Target) = nil) then continue;
      doc := ParseXml(sink.Get(rels[j].Target));
      found := TList.Create;
      AllWithin(doc.DocumentElement, 'slicer', found);
      for k := 0 to found.Count - 1 do
      begin
        e := TDOMNode(found[k]);
        m := 0;
        while (m < Length(caches)) and not SameText(caches[m].Name, Attr(e, 'cache')) do Inc(m);
        if m = Length(caches) then begin lost := True; continue; end;
        s := caches[m].Slicer;
        s.Name := Attr(e, 'name');
        s.Cache := caches[m].Name;
        s.Caption := Attr(e, 'caption');
        s.Columns := StrToIntDef(Attr(e, 'columnCount'), 0);
        s.RowHeight := StrToIntDef(Attr(e, 'rowHeight'), 0);
        s.Style := Attr(e, 'style');
        { where it is: the frame of its name in the sheet's drawing }
        s.R1 := 0;
        for t := 0 to High(rels) do
        begin
          if not KindEnds(rels[t].Kind, '/drawing') or (sink.Get(rels[t].Target) = nil) then continue;
          drawing := ParseXml(sink.Get(rels[t].Target));
          anchors := TList.Create;
          AllWithin(drawing.DocumentElement, 'twoCellAnchor', anchors);
          for col := 0 to anchors.Count - 1 do
          begin
            x := Within(TDOMNode(anchors[col]), 'graphicData');
            if x <> nil then x := Within(x, 'slicer');
            if (x = nil) or (Attr(x, 'name') <> s.Name) then continue;
            x := TDOMNode(anchors[col]);
            s.C1 := Place(x, 'from', 'col', ''); s.R1 := Place(x, 'from', 'row', '');
            s.DX1 := Place(x, 'from', 'colOff', 'off'); s.DY1 := Place(x, 'from', 'rowOff', 'off');
            s.C2 := Place(x, 'to', 'col', ''); s.R2 := Place(x, 'to', 'row', '');
            s.DX2 := Place(x, 'to', 'colOff', 'off'); s.DY2 := Place(x, 'to', 'rowOff', 'off');
          end;
          anchors.Free;
          drawing.Free;
        end;
        { what it filters has to be here }
        if (s.R1 > 0) and SlicerItemsKnown(book, s) then
        begin
          SetLength(list, Length(list) + 1);
          list[High(list)] := s;
        end
        else lost := True;
      end;
      found.Free;
      doc.Free;
    end;
    book[i].Layout.SetSlicerList(list);
  end;
  { a field left out of a table only by way of a slicer: without one, Excel does not apply it }
  for i := 0 to book.Count - 1 do
    for k := 0 to High(book[i].Layout.Pivots) do
    begin
      fields := TStringList.Create;
      SlicerFields(book, book[i], book[i].Layout.Pivots[k].Name, fields);
      fields.CaseSensitive := False;
      m := 0;
      with book[i].Layout.Pivots[k] do
      begin
        for t := 0 to High(Filters) do
          if not Filters[t].BySlicer or (fields.IndexOf(Filters[t].Field) >= 0) then
          begin
            Filters[m] := Filters[t];
            Inc(m);
          end;
      end;
      SetLength(book[i].Layout.Pivots[k].Filters, m);
      fields.Free;
    end;
  if lost then LeftOut(left, 'slicers on what is not read here (not kept)');
end;

{ ---- writing ---- }

{ whether a slicer can be written: what it filters is there and is written too }
function SlicerWritable(book: TWorkbook; const s: TSlicer): Boolean;
var
  sh: TSheet;
  p: Integer;
begin
  if not SlicerItemsKnown(book, s) then exit(False);
  if s.Table <> '' then exit(True);
  p := SlicerPivot(book, s, sh);
  Result := (p >= 0) and PivotWritable(book, sh.Layout.Pivots[p]);
end;

function HasSlicers(book: TWorkbook; sh: TSheet): Boolean;
var
  list: TSlicerArray;
  k: Integer;
begin
  Result := False;
  list := sh.Layout.SlicerList;
  for k := 0 to High(list) do
    if SlicerWritable(book, list[k]) then exit(True);
end;

{ the fields of a pivot table that slicers choose in, each of which needs its items written }
procedure SlicerFields(book: TWorkbook; sheet: TSheet; const pivot: string; fields: TStrings);
var
  i, k: Integer;
  list: TSlicerArray;
begin
  fields.Clear;
  for i := 0 to book.Count - 1 do
  begin
    list := book[i].Layout.SlicerList;
    for k := 0 to High(list) do
      if (list[k].Table = '') and (list[k].PivotSheet = sheet.SheetId) and SameText(list[k].Pivot, pivot) then
        fields.Add(list[k].Field);
  end;
end;

function SlicerAnchor(const s: TSlicer; id: Integer): string;
var
  ns: string;

  function Corner(const tag: string; c, dx, r, dy: Integer): string;
  begin
    Result := '<xdr:' + tag + '><xdr:col>' + IntToStr(Max(0, c - 1)) + '</xdr:col><xdr:colOff>' + IntToStr(dx * EmuPerPixel) +
      '</xdr:colOff><xdr:row>' + IntToStr(Max(0, r - 1)) + '</xdr:row><xdr:rowOff>' + IntToStr(dy * EmuPerPixel) + '</xdr:rowOff></xdr:' + tag + '>';
  end;

begin
  if s.Table <> '' then ns := 'xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"'
  else ns := 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"';
  Result := '<xdr:twoCellAnchor editAs="oneCell">' + Corner('from', s.C1, s.DX1, s.R1, s.DY1) + Corner('to', s.C2, s.DX2, s.R2, s.DY2) +
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice ' + ns + '>' +
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + IntToStr(id) + '" name="' + XmlEsc(s.Name) +
    '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    '<a:graphic><a:graphicData uri="' + NsSlicerDraw + '"><sle:slicer xmlns:sle="' + NsSlicerDraw + '" name="' + XmlEsc(s.Name) +
    '"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr>' +
    '<xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>' +
    '<a:t>This is a slicer, which this program does not show.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback>' +
    '</mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>';
end;

{ the slicers of the workbook as the parts of the file.  pivotIds: for each pivot table written, "sheet index|name" and
  the number its cache is known by }
function SlicerParts(book: TWorkbook; pivotIds: TStrings): TSlicerOut;
var
  i, k, t, q, col, p, caches, parts, n: Integer;
  list: TSlicerArray;
  s: TSlicer;
  sh: TSheet;
  body, tableList, pivotList, x, tableRefs, pivotRefs: string;
  done, items: TStringList;

  procedure Part(const name, text, kind: string);
  begin
    SetLength(Result.Parts, Length(Result.Parts) + 1);
    Result.Parts[High(Result.Parts)].Name := name;
    Result.Parts[High(Result.Parts)].Text := text;
    Result.Types := Result.Types + '<Override PartName="/' + name + '" ContentType="application/vnd.ms-excel.' + kind + '+xml"/>';
  end;

  { the list of one kind of slicer on a sheet }
  procedure SheetList(sheet: Integer; const slicers: string; forTable: Boolean);
  var
    id: string;
  begin
    if slicers = '' then exit;
    Inc(parts);
    Part('xl/slicers/slicer' + IntToStr(parts) + '.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10 +
      '<slicers xmlns="' + NsX14 + '">' + slicers + '</slicers>', 'slicer');
    id := 'rIdSl' + IntToStr(parts);
    Result.Rels[sheet] := Result.Rels[sheet] + '<Relationship Id="' + id + '" Type="' + RelSlicer + '" Target="../slicers/slicer' +
      IntToStr(parts) + '.xml"/>';
    if forTable then
      Result.Ext[sheet] := Result.Ext[sheet] + '<ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" xmlns:x15="' + NsX15 +
        '"><x14:slicerList xmlns:x14="' + NsX14 + '"><x14:slicer r:id="' + id + '"/></x14:slicerList></ext>'
    else
      Result.Ext[sheet] := Result.Ext[sheet] + '<ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="' + NsX14 +
        '"><x14:slicerList><x14:slicer r:id="' + id + '"/></x14:slicerList></ext>';
  end;

begin
  Result := Default(TSlicerOut);
  SetLength(Result.Rels, book.Count);
  SetLength(Result.Ext, book.Count);
  SetLength(Result.Anchors, book.Count);
  caches := 0;
  parts := 0;
  tableRefs := '';
  pivotRefs := '';
  done := TStringList.Create;
  items := TStringList.Create;
  try
    done.CaseSensitive := False;
    for i := 0 to book.Count - 1 do
    begin
      list := book[i].Layout.SlicerList;
      tableList := '';
      pivotList := '';
      for k := 0 to High(list) do
      begin
        s := list[k];
        if not SlicerWritable(book, s) then continue;
        x := '<slicer name="' + XmlEsc(s.Name) + '" cache="' + XmlEsc(s.Cache) + '" caption="' + XmlEsc(s.Caption) + '"';
        if s.Columns > 1 then x := x + ' columnCount="' + IntToStr(s.Columns) + '"';
        if s.Style <> '' then x := x + ' style="' + XmlEsc(s.Style) + '"';
        if s.RowHeight > 0 then x := x + ' rowHeight="' + IntToStr(s.RowHeight) + '"' else x := x + ' rowHeight="241300"';
        x := x + '/>';
        if s.Table <> '' then tableList := tableList + x else pivotList := pivotList + x;
        Result.Anchors[i] := Result.Anchors[i] + SlicerAnchor(s, 3000 + k);
        { the choice, written once }
        if done.IndexOf(s.Cache) >= 0 then continue;
        done.Add(s.Cache);
        Inc(caches);
        body := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<slicerCacheDefinition xmlns="' + NsX14 +
          '" xmlns:x="' + NsMain + '" name="' + XmlEsc(s.Cache) + '" sourceName="' + XmlEsc(s.Field) + '">';
        if s.Table <> '' then
        begin
          { the tables are numbered through the workbook, as they are written }
          t := 0;
          col := 0;
          p := 0;
          for q := 0 to book.Count - 1 do
            for n := 0 to High(book[q].Layout.Tables) do
            begin
              Inc(p);
              if SameText(book[q].Layout.Tables[n].Name, s.Table) then
              begin
                t := p;
                for col := 0 to High(book[q].Layout.Tables[n].Columns) do
                  if SameText(book[q].Layout.Tables[n].Columns[col].Name, s.Field) then break;
              end;
              if t > 0 then break;
            end;
          body := body + '<extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="' + NsX15 +
            '"><x15:tableSlicerCache tableId="' + IntToStr(t) + '" column="' + IntToStr(col + 1) + '"/></x:ext></extLst>';
        end
        else
        begin
          p := SlicerPivot(book, s, sh);
          SlicerItems(book, s, items);
          q := book.IndexOf(sh);
          body := body + '<pivotTables><pivotTable tabId="' + IntToStr(q + 1) + '" name="' + XmlEsc(sh.Layout.Pivots[p].Name) +
            '"/></pivotTables><data><tabular pivotCacheId="' + pivotIds.Values[IntToStr(q) + '|' + sh.Layout.Pivots[p].Name] +
            '"><items count="' + IntToStr(items.Count) + '">';
          for n := 0 to items.Count - 1 do
          begin
            body := body + '<i x="' + IntToStr(n) + '"';
            if items.Objects[n] <> nil then body := body + ' s="1"';
            body := body + '/>';
          end;
          body := body + '</items></tabular></data>';
        end;
        Part('xl/slicerCaches/slicerCache' + IntToStr(caches) + '.xml', body + '</slicerCacheDefinition>', 'slicerCache');
        Result.BookRels := Result.BookRels + '<Relationship Id="rIdSc' + IntToStr(caches) + '" Type="' + RelSlicerCache +
          '" Target="slicerCaches/slicerCache' + IntToStr(caches) + '.xml"/>';
        Result.Names := Result.Names + '<definedName name="' + XmlEsc(s.Cache) + '">#N/A</definedName>';
        if s.Table <> '' then tableRefs := tableRefs + '<x14:slicerCache r:id="rIdSc' + IntToStr(caches) + '"/>'
        else pivotRefs := pivotRefs + '<x14:slicerCache r:id="rIdSc' + IntToStr(caches) + '"/>';
      end;
      SheetList(i, tableList, True);
      SheetList(i, pivotList, False);
    end;
  finally
    done.Free;
    items.Free;
  end;
  if pivotRefs <> '' then
    Result.BookExt := '<ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="' + NsX14 + '"><x14:slicerCaches>' + pivotRefs +
      '</x14:slicerCaches></ext>';
  if tableRefs <> '' then
    Result.BookExt := Result.BookExt + '<ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="' + NsX15 +
      '"><x15:slicerCaches xmlns:x14="' + NsX14 + '">' + tableRefs + '</x15:slicerCaches></ext>';
  if Result.BookExt <> '' then Result.BookExt := '<extLst>' + Result.BookExt + '</extLst>';
end;
