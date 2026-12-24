{ Links, pictures and shapes of an Excel file, held and written back (included by uXlsx). }

{ xl/a/b.xml with '../c/d.xml' is xl/c/d.xml }
function PartPath(const from, target: string): string;
var
  base, t: string;
begin
  t := target;
  if Copy(t, 1, 1) = '/' then exit(Copy(t, 2, MaxInt));
  base := Copy(from, 1, LastDelimiter('/', from) - 1);
  while Copy(t, 1, 3) = '../' do
  begin
    Delete(t, 1, 3);
    base := Copy(base, 1, LastDelimiter('/', base) - 1);
  end;
  if base = '' then Result := t else Result := base + '/' + t;
end;

{ the relationships of a part; inside targets are given as paths in the file }
function PartRels(sink: TZipSink; const part: string): TRelList;
var
  doc: TXMLDocument;
  list: TList;
  name: string;
  i, p: Integer;
  e: TDOMNode;
begin
  Result := nil;
  p := LastDelimiter('/', part);
  name := Copy(part, 1, p) + '_rels/' + Copy(part, p + 1, MaxInt) + '.rels';
  if sink.Get(name) = nil then exit;
  doc := ParseXml(sink.Get(name));
  try
    list := NodeChildren(doc.DocumentElement, 'Relationship');
    SetLength(Result, list.Count);
    for i := 0 to list.Count - 1 do
    begin
      e := TDOMNode(list[i]);
      Result[i].Id := Attr(e, 'Id');
      Result[i].Kind := Attr(e, 'Type');
      Result[i].External := Attr(e, 'TargetMode') = 'External';
      Result[i].Target := Attr(e, 'Target');
      if not Result[i].External then Result[i].Target := PartPath(part, Result[i].Target);
    end;
    list.Free;
  finally
    doc.Free;
  end;
end;

function RelById(const rels: TRelList; const id: string; out rel: TKeptRel): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(rels) do
    if rels[i].Id = id then
    begin
      rel := rels[i];
      exit(True);
    end;
  rel := Default(TKeptRel);
  Result := False;
end;

procedure AddKept(sh: TSheet; const item: TKeptItem);
begin
  SetLength(sh.Layout.Kept, Length(sh.Layout.Kept) + 1);
  sh.Layout.Kept[High(sh.Layout.Kept)] := item;
end;

procedure ReadLinks(book: TWorkbook; sh: TSheet; doc: TXMLDocument; const rels: TRelList; left: TStrings);
var
  list: TList;
  e: TDOMNode;
  i: Integer;
  rects: TRects;
  item: TKeptItem;
  rel: TKeptRel;
begin
  list := NodeChildren(Child(doc.DocumentElement, 'hyperlinks'), 'hyperlink');
  try
    for i := 0 to list.Count - 1 do
    begin
      e := TDOMNode(list[i]);
      rects := ReadSqref(Attr(e, 'ref'));
      if rects = nil then Continue;
      item := Default(TKeptItem);
      item.IsLink := True;
      item.R1 := rects[0].R1; item.C1 := rects[0].C1; item.R2 := rects[0].R2; item.C2 := rects[0].C2;
      if RelById(rels, Attr(e, 'r:id'), rel) then item.Target := rel.Target;
      item.Location := SheetsToNumbers(book, Attr(e, 'location'));
      item.Display := Attr(e, 'display');
      item.Tip := Attr(e, 'tooltip');
      AddKept(sh, item);
      LeftOut(left, 'links (they work here, and are saved to .xlsx and .ods)');
    end;
  finally
    list.Free;
  end;
end;

function LocalName(n: TDOMNode): string;
begin
  Result := UTF8Encode(n.NodeName);
  Result := Copy(Result, Pos(':', Result) + 1, MaxInt);
end;

function ChildLocal(n: TDOMNode; const name: string): TDOMNode;
begin
  Result := nil;
  if n = nil then exit;
  Result := n.FirstChild;
  while (Result <> nil) and ((Result.NodeType <> ELEMENT_NODE) or (LocalName(Result) <> name)) do Result := Result.NextSibling;
end;

{ the relationship ids an element and those under it speak of }
procedure RelIds(n: TDOMNode; ids: TStrings);
var
  i: Integer;
  name: string;
  c: TDOMNode;
begin
  if n.NodeType <> ELEMENT_NODE then exit;
  for i := 0 to n.Attributes.Length - 1 do
  begin
    name := UTF8Encode(n.Attributes[i].NodeName);
    if ((name = 'r:embed') or (name = 'r:link') or (name = 'r:id') or (name = 'r:pict')) and (n.Attributes[i].NodeValue <> '') and
       (ids.IndexOf(UTF8Encode(n.Attributes[i].NodeValue)) < 0) then ids.Add(UTF8Encode(n.Attributes[i].NodeValue));
  end;
  c := n.FirstChild;
  while c <> nil do
  begin
    RelIds(c, ids);
    c := c.NextSibling;
  end;
end;

{ the pictures and shapes of the sheet's drawing; charts are read elsewhere.  media collects the files taken along }
{ whether an element of that name is anywhere below the node }
function HoldsElement(n: TDOMNode; const local: string): Boolean;
var
  c: TDOMNode;
  s: string;
begin
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then
    begin
      s := UTF8Encode(c.NodeName);
      if (Copy(s, Pos(':', s) + 1, MaxInt) = local) or HoldsElement(c, local) then exit(True);
    end;
    c := c.NextSibling;
  end;
  Result := False;
end;

procedure ReadPictures(sh: TSheet; sink: TZipSink; const part: string; doc: TXMLDocument; const rels: TRelList;
  media: TStringList; left: TStrings);
var
  drawing: TXMLDocument;
  rel, inner: TKeptRel;
  drels: TRelList;
  root, anchor, c, pos_: TDOMNode;
  item: TKeptItem;
  ids: TStringList;
  i, k, n: Integer;
  kind, name: string;
  ok, chart: Boolean;
  out_: TStringStream;

  function Num(node: TDOMNode; const tag: string): Int64;
  var
    e: TDOMNode;
  begin
    e := ChildLocal(node, tag);
    if e = nil then Result := 0 else Result := StrToInt64Def(Trim(UTF8Encode(e.TextContent)), 0);
  end;

begin
  if Child(doc.DocumentElement, 'drawing') = nil then exit;
  if not RelById(rels, Attr(Child(doc.DocumentElement, 'drawing'), 'r:id'), rel) or (sink.Get(rel.Target) = nil) then exit;
  drels := PartRels(sink, rel.Target);
  drawing := ParseXml(sink.Get(rel.Target));
  ids := TStringList.Create;
  try
    root := drawing.DocumentElement;
    anchor := root.FirstChild;
    while anchor <> nil do
    begin
      if anchor.NodeType = ELEMENT_NODE then
      begin
        kind := LocalName(anchor);
        item := Default(TKeptItem);
        ids.Clear;
        ok := (kind = 'twoCellAnchor') or (kind = 'oneCellAnchor');
        chart := False;
        { the shape that goes with a form button: the button is read from the sheet's other drawing }
        if (kind = 'AlternateContent') and HoldsElement(anchor, 'compatExt') then chart := True;
        { slicers are read and written as such }
        if HoldsElement(anchor, 'slicer') or HoldsElement(anchor, 'timeslicer') then
        begin
          chart := True;
          ok := False;
        end;
        if ok then
        begin
          item.OneCell := kind = 'oneCellAnchor';
          item.EditAs := Attr(anchor, 'editAs');
          pos_ := ChildLocal(anchor, 'from');
          item.C1 := Num(pos_, 'col') + 1; item.R1 := Num(pos_, 'row') + 1;
          item.DX1 := Num(pos_, 'colOff'); item.DY1 := Num(pos_, 'rowOff');
          if item.OneCell then
          begin
            pos_ := ChildLocal(anchor, 'ext');
            item.DX2 := StrToInt64Def(Attr(pos_, 'cx'), 0); item.DY2 := StrToInt64Def(Attr(pos_, 'cy'), 0);
            item.R2 := item.R1; item.C2 := item.C1;
          end
          else
          begin
            pos_ := ChildLocal(anchor, 'to');
            item.C2 := Num(pos_, 'col') + 1; item.R2 := Num(pos_, 'row') + 1;
            item.DX2 := Num(pos_, 'colOff'); item.DY2 := Num(pos_, 'rowOff');
          end;
          c := anchor.FirstChild;
          while c <> nil do
          begin
            if c.NodeType = ELEMENT_NODE then
            begin
              name := LocalName(c);
              if (name <> 'from') and (name <> 'to') and (name <> 'ext') and (name <> 'clientData') then
              begin
                if (name = 'graphicFrame') and (ChildLocal(ChildLocal(ChildLocal(c, 'graphic'), 'graphicData'), 'chart') <> nil) then
                  chart := True
                else
                begin
                  RelIds(c, ids);
                  { the namespaces the drawing declared go along }
                  for i := 0 to root.Attributes.Length - 1 do
                  begin
                    name := UTF8Encode(root.Attributes[i].NodeName);
                    if (Copy(name, 1, 5) = 'xmlns') and (name <> 'xmlns:xdr') and (name <> 'xmlns:a') and
                       (TDOMElement(c).GetAttribute(UTF8Decode(name)) = '') then
                      TDOMElement(c).SetAttribute(UTF8Decode(name), root.Attributes[i].NodeValue);
                  end;
                  out_ := TStringStream.Create('');
                  WriteXML(c, out_);
                  item.Xml := item.Xml + out_.DataString;
                  out_.Free;
                end;
              end;
            end;
            c := c.NextSibling;
          end;
        end;
        { only pictures and outside links can come along; a diagram and the like has parts of its own }
        SetLength(item.Rels, ids.Count);
        n := 0;
        for k := 0 to ids.Count - 1 do
        begin
          if not RelById(drels, ids[k], inner) then ok := False
          else if not inner.External then
          begin
            if (Pos('/image', inner.Kind) = 0) or (sink.Get(inner.Target) = nil) then ok := False
            else
            begin
              SetString(inner.Data, PAnsiChar(sink.Get(inner.Target).Memory), sink.Get(inner.Target).Size);
              if media.IndexOf(inner.Target) < 0 then media.Add(inner.Target);
            end;
          end;
          item.Rels[k] := inner;
        end;
        if ok and (item.Xml <> '') and (item.R1 <= MaxRow) and (item.C1 <= MaxCol) then
        begin
          AddKept(sh, item);
          { a picture is shown; anything else is only held }
          if not IsPicture(item) then LeftOut(left, 'shapes (not shown; saved back to .xlsx)');
        end
        else if not chart then LeftOut(left, 'drawings');
      end;
      anchor := anchor.NextSibling;
    end;
  finally
    ids.Free;
    drawing.Free;
  end;
end;

{ ---- writing ---- }

function HasPictures(sh: TSheet): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to High(sh.Layout.Kept) do Result := Result or not sh.Layout.Kept[i].IsLink;
end;

{ the links of a sheet; rels collects the outside addresses, numbered from rId10 }
function LinksXml(book: TWorkbook; sh: TSheet; var rels: string): string;
var
  i, n: Integer;
  k: TKeptItem;
  location: string;
begin
  Result := '';
  n := 10;
  for i := 0 to High(sh.Layout.Kept) do
  begin
    k := sh.Layout.Kept[i];
    if not k.IsLink or (k.R2 < k.R1) or (k.C2 < k.C1) then Continue;
    location := k.Location;
    if book <> nil then location := NumbersToSheets(book, location);
    if (k.Target = '') and (location = '') then Continue;
    Result := Result + '<hyperlink ref="' + RangeRef(k.R1, k.C1, k.R2, k.C2) + '"';
    if k.Target <> '' then
    begin
      Result := Result + ' r:id="rId' + IntToStr(n) + '"';
      rels := rels + '<Relationship Id="rId' + IntToStr(n) + '" Type="' + NsRel + '/hyperlink" Target="' + XmlEsc(k.Target) +
        '" TargetMode="External"/>';
      Inc(n);
    end;
    if location <> '' then Result := Result + ' location="' + XmlEsc(location) + '"';
    if k.Display <> '' then Result := Result + ' display="' + XmlEsc(k.Display) + '"';
    if k.Tip <> '' then Result := Result + ' tooltip="' + XmlEsc(k.Tip) + '"';
    Result := Result + '/>';
  end;
  if Result <> '' then Result := '<hyperlinks>' + Result + '</hyperlinks>';
end;

{ the anchors of a sheet's pictures for its drawing part; next: the first free rId.  The files are added to the package
  to files (Target the name in the package) and the drawing's relationships to rels }
function PicturesXml(sh: TSheet; next: Integer; var rels: string; var files: TRelList; var mediaCount: Integer;
  exts: TStringList): string;
var
  i, j, p, q, id: Integer;
  k: TKeptItem;
  x, ext, name: string;

  function Place(const tag: string; c, r: Integer; dx, dy: Int64): string;
  begin
    Result := '<xdr:' + tag + '><xdr:col>' + IntToStr(c - 1) + '</xdr:col><xdr:colOff>' + IntToStr(dx) + '</xdr:colOff><xdr:row>' +
      IntToStr(r - 1) + '</xdr:row><xdr:rowOff>' + IntToStr(dy) + '</xdr:rowOff></xdr:' + tag + '>';
  end;

begin
  Result := '';
  id := 1000;
  for i := 0 to High(sh.Layout.Kept) do
  begin
    k := sh.Layout.Kept[i];
    if k.IsLink then Continue;
    x := k.Xml;
    { new relationship ids, by way of marks so that an old one is not taken for a new one }
    for j := 0 to High(k.Rels) do
      for name in TStringArray.Create('r:embed', 'r:link', 'r:id', 'r:pict') do
        x := StringReplace(x, name + '="' + k.Rels[j].Id + '"', name + '="'#1 + IntToStr(j) + #1'"', [rfReplaceAll]);
    for j := 0 to High(k.Rels) do
    begin
      x := StringReplace(x, #1 + IntToStr(j) + #1, 'rId' + IntToStr(next), [rfReplaceAll]);
      if k.Rels[j].External then
        rels := rels + '<Relationship Id="rId' + IntToStr(next) + '" Type="' + k.Rels[j].Kind + '" Target="' + XmlEsc(k.Rels[j].Target) +
          '" TargetMode="External"/>'
      else
      begin
        ext := LowerCase(Copy(ExtractFileExt(k.Rels[j].Target), 2, MaxInt));
        if exts.IndexOf(ext) < 0 then exts.Add(ext);
        Inc(mediaCount);
        name := 'image' + IntToStr(mediaCount) + '.' + ext;
        SetLength(files, Length(files) + 1);
        files[High(files)].Target := 'xl/media/' + name;
        files[High(files)].Data := k.Rels[j].Data;
        rels := rels + '<Relationship Id="rId' + IntToStr(next) + '" Type="' + k.Rels[j].Kind + '" Target="../media/' + name + '"/>';
      end;
      Inc(next);
    end;
    { every object of a drawing has its own number }
    p := Pos('cNvPr id="', x);
    while p > 0 do
    begin
      Inc(p, Length('cNvPr id="'));
      q := PosEx('"', x, p);
      x := Copy(x, 1, p - 1) + IntToStr(id) + Copy(x, q, MaxInt);
      Inc(id);
      p := PosEx('cNvPr id="', x, p);
    end;
    if k.OneCell then
      Result := Result + '<xdr:oneCellAnchor>' + Place('from', k.C1, k.R1, k.DX1, k.DY1) + '<xdr:ext cx="' + IntToStr(k.DX2) +
        '" cy="' + IntToStr(k.DY2) + '"/>' + x + '<xdr:clientData/></xdr:oneCellAnchor>'
    else
    begin
      Result := Result + '<xdr:twoCellAnchor';
      if k.EditAs <> '' then Result := Result + ' editAs="' + k.EditAs + '"';
      Result := Result + '>' + Place('from', k.C1, k.R1, k.DX1, k.DY1) + Place('to', k.C2, k.R2, k.DX2, k.DY2) + x +
        '<xdr:clientData/></xdr:twoCellAnchor>';
    end;
  end;
end;

function MediaType(const ext: string): string;
begin
  case ext of
    'jpg', 'jpeg': Result := 'image/jpeg';
    'svg': Result := 'image/svg+xml';
    'emf': Result := 'image/x-emf';
    'wmf': Result := 'image/x-wmf';
    'tif', 'tiff': Result := 'image/tiff';
  else
    Result := 'image/' + ext;
  end;
end;
