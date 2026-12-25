{ ActiveX controls of an Excel file: neither shown nor run here, held with their sheet and written back (included by uXlsx).

  A control is a kept item that moves with rows and columns:
    Target   its name
    Tip      what else its <control> element says, Display what its <controlPr> says, Location what its <anchor> says
    Xml      its shape in the sheet's old (VML) drawing
    EditAs   the shape that goes with it in the sheet's drawing, when there is one
    Rels     0 the control's part, 1 its binary data, 2 the picture of it, 3 the picture of the old drawing }

const
  RelControl = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/control';
  RelImage = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

{ a picture (or other file of bytes) is written once however many places use it; the name it has in the package }
function SharedMedia(const data: RawByteString; const ext: string; var files: TRelList; var mediaCount: Integer;
  exts, seen: TStringList): string;
var
  key: string;
  i: Integer;
begin
  key := ext + ':' + MD5Print(MD5String(data));
  i := seen.IndexOfName(key);
  if i >= 0 then exit(seen.ValueFromIndex[i]);
  if exts.IndexOf(ext) < 0 then exts.Add(ext);
  Inc(mediaCount);
  Result := 'image' + IntToStr(mediaCount) + '.' + ext;
  seen.Add(key + '=' + Result);
  SetLength(files, Length(files) + 1);
  files[High(files)].Target := 'xl/media/' + Result;
  files[High(files)].Data := data;
end;

function ControlCount(sh: TSheet): Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to High(sh.Layout.Kept) do
    if sh.Layout.Kept[i].Control then Inc(Result);
end;

{ whether the sheet has a drawing of the old kind: for notes, buttons or ActiveX controls }
function HasOldDrawing(sh: TSheet): Boolean;
begin
  Result := (sh.Layout.NoteCount > 0) or (sh.Layout.ButtonList <> nil) or (ControlCount(sh) > 0);
end;

{ the number of the old drawing of sheet i, which is also the block its shapes are numbered in }
function OldDrawingNumber(book: TWorkbook; i: Integer): Integer;
var
  k: Integer;
begin
  Result := 0;
  for k := 0 to i do
    if HasOldDrawing(book[k]) then Inc(Result);
end;

{ the number of the j-th control's shape }
function ControlShapeId(sh: TSheet; block, j: Integer): Integer;
begin
  Result := block * 1024 + sh.Layout.NoteCount + Length(sh.Layout.ButtonList) + j + 1;
end;

{ ---- reading ---- }

procedure FindLocal(n: TDOMNode; const name: string; found: TList);
var
  c: TDOMNode;
begin
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then
      if LocalName(c) = name then found.Add(c)
      else if LocalName(c) <> 'sheetData' then FindLocal(c, name, found);
    c := c.NextSibling;
  end;
end;

{ the attributes of an element as they are written, leaving out those named in skip (' a b ') }
function AttrText(n: TDOMNode; const skip: string): string;
var
  i: Integer;
  name: string;
begin
  Result := '';
  for i := 0 to n.Attributes.Length - 1 do
  begin
    name := UTF8Encode(n.Attributes[i].NodeName);
    if (Pos(' ' + name + ' ', skip) = 0) and (Copy(name, 1, 5) <> 'xmlns') then
      Result := Result + ' ' + name + '="' + XmlEsc(UTF8Encode(n.Attributes[i].NodeValue)) + '"';
  end;
end;

function SinkText(sink: TZipSink; const name: string): RawByteString;
begin
  Result := '';
  if sink.Get(name) <> nil then SetString(Result, PAnsiChar(sink.Get(name).Memory), sink.Get(name).Size);
end;

{ the shape of the old drawing with that number, the picture it shows and where it comes among the shapes }
function VmlShape(sink: TZipSink; const srels: TRelList; const num: string; out picture: TKeptRel; out place: Integer): string;
var
  i, p, q, a: Integer;
  text, shape, rid: string;
  rels: TRelList;
begin
  Result := '';
  picture := Default(TKeptRel);
  place := 0;
  for i := 0 to High(srels) do
  begin
    if srels[i].Kind <> RelVml then continue;
    text := SinkText(sink, srels[i].Target);
    p := Pos('<v:shape ', text);
    while p > 0 do
    begin
      q := PosEx('</v:shape>', text, p);
      if q = 0 then break;
      shape := Copy(text, p, q - p + Length('</v:shape>'));
      if Pos('_x0000_s' + num + '"', shape) > 0 then
      begin
        a := Pos('o:relid="', shape);
        if a > 0 then
        begin
          Inc(a, Length('o:relid="'));
          rid := Copy(shape, a, PosEx('"', shape, a) - a);
          rels := PartRels(sink, srels[i].Target);
          if RelById(rels, rid, picture) then picture.Data := SinkText(sink, picture.Target);
        end;
        place := p;
        exit(shape);
      end;
      p := PosEx('<v:shape ', text, q);
    end;
  end;
end;

{ the ActiveX controls of the sheet at part; taken collects the parts of those kept, media their pictures }
procedure ReadControls(sh: TSheet; sink: TZipSink; const part: string; doc: TXMLDocument; const srels: TRelList;
  taken, media: TStringList; left: TStrings);
var
  list, anchors: TList;
  drawing: TXMLDocument;
  e, pr, anchor, at: TDOMNode;
  rel, inner: TKeptRel;
  item: TKeptItem;
  orels: TRelList;
  i, k: Integer;
  num, shape, s: string;
  out_: TStringStream;
  found: array of TKeptItem;
  places: array of Integer;
  place, j: Integer;

  function Num_(node: TDOMNode; const tag: string): Int64;
  var
    c: TDOMNode;
  begin
    c := ChildLocal(node, tag);
    if c = nil then Result := 0 else Result := StrToInt64Def(Trim(UTF8Encode(c.TextContent)), 0);
  end;

begin
  list := TList.Create;
  anchors := TList.Create;
  drawing := nil;
  try
    FindLocal(doc.DocumentElement, 'control', list);
    if list.Count = 0 then exit;
    e := Child(doc.DocumentElement, 'drawing');
    if (e <> nil) and RelById(srels, Attr(e, 'r:id'), rel) and (sink.Get(rel.Target) <> nil) then
    begin
      drawing := ParseXml(sink.Get(rel.Target));
      FindLocal(drawing.DocumentElement, 'AlternateContent', anchors);
    end;
    found := nil;
    places := nil;
    for i := 0 to list.Count - 1 do
    begin
      e := TDOMNode(list[i]);
      pr := ChildLocal(e, 'controlPr');          { (the same control without one stands in the fallback) }
      anchor := ChildLocal(pr, 'anchor');
      if anchor = nil then continue;
      if not RelById(srels, Attr(e, 'r:id'), rel) or (rel.Kind <> RelControl) or (sink.Get(rel.Target) = nil) then continue;
      num := Attr(e, 'shapeId');
      item := Default(TKeptItem);
      item.Control := True;
      item.Target := Attr(e, 'name');
      item.Tip := AttrText(e, ' shapeId r:id name ');
      item.Display := AttrText(pr, ' r:id ');
      item.Location := AttrText(anchor, ' ');
      at := ChildLocal(anchor, 'from');
      item.C1 := Num_(at, 'col') + 1; item.R1 := Num_(at, 'row') + 1;
      item.DX1 := Num_(at, 'colOff'); item.DY1 := Num_(at, 'rowOff');
      at := ChildLocal(anchor, 'to');
      item.C2 := Num_(at, 'col') + 1; item.R2 := Num_(at, 'row') + 1;
      item.DX2 := Num_(at, 'colOff'); item.DY2 := Num_(at, 'rowOff');
      SetLength(item.Rels, 4);
      item.Rels[0] := rel;
      item.Rels[0].Data := SinkText(sink, rel.Target);
      orels := PartRels(sink, rel.Target);
      if Length(orels) > 0 then
      begin
        item.Rels[1] := orels[0];
        item.Rels[1].Data := SinkText(sink, orels[0].Target);
      end;
      if RelById(srels, Attr(pr, 'r:id'), inner) and (sink.Get(inner.Target) <> nil) then
      begin
        item.Rels[2] := inner;
        item.Rels[2].Data := SinkText(sink, inner.Target);
      end;
      item.Xml := VmlShape(sink, srels, num, item.Rels[3], place);
      if (item.Xml = '') or (item.R1 > MaxRow) or (item.C1 > MaxCol) then continue;
      for k := 0 to anchors.Count - 1 do
      begin
        out_ := TStringStream.Create('');
        try
          WriteXML(TDOMNode(anchors[k]), out_);
          s := out_.DataString;
        finally
          out_.Free;
        end;
        if Pos('spid="_x0000_s' + num + '"', s) > 0 then
        begin
          item.EditAs := s;
          break;
        end;
      end;
      { in the order of the drawing, which is the order they lie on one another }
      j := Length(found);
      SetLength(found, j + 1);
      SetLength(places, j + 1);
      while (j > 0) and (places[j - 1] > place) do
      begin
        found[j] := found[j - 1];
        places[j] := places[j - 1];
        Dec(j);
      end;
      found[j] := item;
      places[j] := place;
      taken.Add(rel.Target);
      for k := 2 to 3 do
        if (item.Rels[k].Data <> '') and (media.IndexOf(item.Rels[k].Target) < 0) then media.Add(item.Rels[k].Target);
      LeftOut(left, 'ActiveX controls (not shown or run here; saved back to .xlsx and .xlsm, but not to .ods)');
    end;
    for i := 0 to High(found) do AddKept(sh, found[i]);
  finally
    drawing.Free;
    anchors.Free;
    list.Free;
  end;
end;

{ ---- writing ---- }

function ControlPlace(const tag, prefix: string; c, r: Integer; dx, dy: Int64): string;
begin
  Result := '<' + tag + '><' + prefix + 'col>' + IntToStr(c - 1) + '</' + prefix + 'col><' + prefix + 'colOff>' + IntToStr(dx) +
    '</' + prefix + 'colOff><' + prefix + 'row>' + IntToStr(r - 1) + '</' + prefix + 'row><' + prefix + 'rowOff>' + IntToStr(dy) +
    '</' + prefix + 'rowOff></' + tag + '>';
end;

{ the <controls> of the worksheet; their relationships are rIdAx<n> and rIdAxI<n> }
function ControlsXml(sh: TSheet; block: Integer): string;
var
  i, j: Integer;
  k: TKeptItem;
  head: string;
begin
  Result := '';
  j := 0;
  for i := 0 to High(sh.Layout.Kept) do
  begin
    k := sh.Layout.Kept[i];
    if not k.Control then continue;
    head := '<control shapeId="' + IntToStr(ControlShapeId(sh, block, j)) + '" r:id="rIdAx' + IntToStr(j) + '" name="' +
      XmlEsc(k.Target) + '"' + k.Tip;
    Result := Result + '<mc:AlternateContent><mc:Choice Requires="x14">' + head + '><controlPr' + k.Display;
    if k.Rels[2].Data <> '' then Result := Result + ' r:id="rIdAxI' + IntToStr(j) + '"';
    Result := Result + '><anchor' + k.Location + '>' + ControlPlace('from', 'xdr:', k.C1, k.R1, k.DX1, k.DY1) +
      ControlPlace('to', 'xdr:', k.C2, k.R2, k.DX2, k.DY2) + '</anchor></controlPr></control></mc:Choice><mc:Fallback>' +
      head + '/></mc:Fallback></mc:AlternateContent>';
    Inc(j);
  end;
  if Result <> '' then Result := '<controls>' + Result + '</controls>';
end;

{ the text between open_ and close_ put in place of what was there }
function Between_(const s, open_, close_, what: string): string;
var
  a, e: Integer;
begin
  Result := s;
  a := Pos(open_, s);
  if a = 0 then exit;
  Inc(a, Length(open_));
  e := PosEx(close_, s, a);
  if e > 0 then Result := Copy(s, 1, a - 1) + what + Copy(s, e, MaxInt);
end;

{ the files of a sheet's controls, their relationships from the sheet (srels) and from the old drawing (vrels), their
  shapes for that drawing (vml) and for the other one (anchors); parts counts the controls of the whole workbook }
procedure WriteControls(sh: TSheet; block: Integer; var parts, mediaCount: Integer; exts, seen: TStringList;
  var files: TRelList; var srels, vrels, vml, anchors, types: string);
var
  i, j, id, a, e: Integer;
  k: TKeptItem;
  x, name, media, old: string;

  procedure AddFile(const target: string; const data: RawByteString);
  begin
    SetLength(files, Length(files) + 1);
    files[High(files)].Target := target;
    files[High(files)].Data := data;
  end;

  function Image(const rel: TKeptRel): string;
  begin
    Result := '../media/' + SharedMedia(rel.Data, LowerCase(Copy(ExtractFileExt(rel.Target), 2, MaxInt)), files, mediaCount,
      exts, seen);
  end;

begin
  j := 0;
  for i := 0 to High(sh.Layout.Kept) do
  begin
    k := sh.Layout.Kept[i];
    if not k.Control then continue;
    Inc(parts);
    id := ControlShapeId(sh, block, j);
    name := 'activeX' + IntToStr(parts);
    AddFile('xl/activeX/' + name + '.xml', k.Rels[0].Data);
    types := types + '<Override PartName="/xl/activeX/' + name + '.xml" ContentType="application/vnd.ms-office.activeX+xml"/>';
    if k.Rels[1].Data <> '' then
    begin
      AddFile('xl/activeX/' + name + '.bin', k.Rels[1].Data);
      types := types + '<Override PartName="/xl/activeX/' + name + '.bin" ContentType="application/vnd.ms-office.activeX"/>';
      AddFile('xl/activeX/_rels/' + name + '.xml.rels', RelsHead + '<Relationship Id="' + k.Rels[1].Id + '" Type="' +
        k.Rels[1].Kind + '" Target="' + name + '.bin"/></Relationships>');
    end;
    srels := srels + '<Relationship Id="rIdAx' + IntToStr(j) + '" Type="' + RelControl + '" Target="../activeX/' + name + '.xml"/>';
    if k.Rels[2].Data <> '' then
      srels := srels + '<Relationship Id="rIdAxI' + IntToStr(j) + '" Type="' + RelImage + '" Target="' + Image(k.Rels[2]) + '"/>';
    { the old drawing's shape: its number, its picture and where it stands (in pixels there) }
    x := k.Xml;
    a := Pos('_x0000_s', x);
    old := '';
    if a > 0 then
    begin
      e := a + Length('_x0000_s');
      while (e <= Length(x)) and (x[e] in ['0'..'9']) do Inc(e);
      old := Copy(x, a + Length('_x0000_s'), e - a - Length('_x0000_s'));
      x := StringReplace(x, '_x0000_s' + old + '"', '_x0000_s' + IntToStr(id) + '"', [rfReplaceAll]);
    end;
    a := Pos('o:relid="', x);
    if (a > 0) and (k.Rels[3].Data <> '') then
    begin
      x := Between_(x, 'o:relid="', '"', 'rIdAx' + IntToStr(j));
      media := Image(k.Rels[3]);
      vrels := vrels + '<Relationship Id="rIdAx' + IntToStr(j) + '" Type="' + RelImage + '" Target="' + media + '"/>';
    end;
    x := Between_(x, '<x:Anchor>', '</x:Anchor>', Format('%d, %d, %d, %d, %d, %d, %d, %d', [k.C1 - 1, k.DX1 div 9525,
      k.R1 - 1, k.DY1 div 9525, k.C2 - 1, k.DX2 div 9525, k.R2 - 1, k.DY2 div 9525]));
    vml := vml + x;
    if (k.EditAs <> '') and (old <> '') then
    begin
      x := StringReplace(k.EditAs, '_x0000_s' + old + '"', '_x0000_s' + IntToStr(id) + '"', [rfReplaceAll]);
      x := StringReplace(x, 'cNvPr id="' + old + '"', 'cNvPr id="' + IntToStr(id) + '"', [rfReplaceAll]);
      a := Pos('<xdr:from>', x);
      e := Pos('</xdr:to>', x);
      if (a > 0) and (e > a) then
        x := Copy(x, 1, a - 1) + ControlPlace('xdr:from', 'xdr:', k.C1, k.R1, k.DX1, k.DY1) +
          ControlPlace('xdr:to', 'xdr:', k.C2, k.R2, k.DX2, k.DY2) + Copy(x, e + Length('</xdr:to>'), MaxInt);
      anchors := anchors + x;
    end;
    Inc(j);
  end;
end;
