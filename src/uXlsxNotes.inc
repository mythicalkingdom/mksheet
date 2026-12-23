{ Cell notes as .xlsx comments (included by uXlsx). }

function CommentsXml(sh: TSheet): string;
var
  i: Integer;
  n: TNote;
begin
  Result := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<comments xmlns="' + NsMain + '"><authors><author/></authors><commentList>';
  for i := 0 to sh.Layout.NoteCount - 1 do
  begin
    n := sh.Layout.NoteItem(i);
    Result := Result + '<comment ref="' + ColLetters(n.C) + IntToStr(n.R) + '" authorId="0"><text><r><t xml:space="preserve">' +
      XmlEsc(n.Text) + '</t></r></text></comment>';
  end;
  Result := Result + '</commentList></comments>'#10;
end;

{ the boxes of the comments, hidden until the mouse is over the cell; drawing is the number of the part, for the shape ids }
function NotesVml(sh: TSheet; drawing: Integer): string;
var
  i: Integer;
  n: TNote;
begin
  Result := '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ' +
    'xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="' + IntToStr(drawing) +
    '"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">' +
    '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
  for i := 0 to sh.Layout.NoteCount - 1 do
  begin
    n := sh.Layout.NoteItem(i);
    Result := Result + '<v:shape id="_x0000_s' + IntToStr(drawing * 1024 + i + 1) + '" type="#_x0000_t202" ' +
      'style="position:absolute;width:160pt;height:70pt;z-index:' + IntToStr(i + 1) + ';visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">' +
      '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox/>' +
      '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>' + IntToStr(n.R - 1) +
      '</x:Row><x:Column>' + IntToStr(n.C - 1) + '</x:Column></x:ClientData></v:shape>';
  end;
  Result := Result + '</xml>'#10;
end;

{ the comments of the sheet at part (xl/worksheets/sheet1.xml), found through its relationships }
procedure ReadComments(sh: TSheet; sink: TZipSink; const part: string);
var
  rels, doc: TXMLDocument;
  list: TList;
  e: TDOMNode;
  relsName, target, text: string;
  i, r, c: Integer;
begin
  relsName := ExtractFilePath(StringReplace(part, '/', PathDelim, [rfReplaceAll]));
  relsName := StringReplace(relsName, PathDelim, '/', [rfReplaceAll]) + '_rels/' + ExtractFileName(StringReplace(part, '/', PathDelim, [rfReplaceAll])) + '.rels';
  if sink.Get(relsName) = nil then exit;
  target := '';
  rels := ParseXml(sink.Get(relsName));
  try
    list := NodeChildren(rels.DocumentElement, 'Relationship');
    for i := 0 to list.Count - 1 do
      if Attr(TDOMNode(list[i]), 'Type') = RelComments then target := Attr(TDOMNode(list[i]), 'Target');
    list.Free;
  finally
    rels.Free;
  end;
  if target = '' then exit;
  if target[1] = '/' then Delete(target, 1, 1)
  else if Copy(target, 1, 3) = '../' then target := 'xl/' + Copy(target, 4, MaxInt)
  else target := 'xl/worksheets/' + target;
  if sink.Get(target) = nil then exit;
  doc := ParseXml(sink.Get(target));
  try
    list := NodeChildren(Child(doc.DocumentElement, 'commentList'), 'comment');
    for i := 0 to list.Count - 1 do
    begin
      e := TDOMNode(list[i]);
      if not ParseRef(Attr(e, 'ref'), r, c) or (r > MaxRow) or (c > MaxCol) or (Child(e, 'text') = nil) then Continue;
      text := SiText(Child(e, 'text'));
      if text <> '' then sh.Layout.SetNote(r, c, text);
    end;
    list.Free;
  finally
    doc.Free;
  end;
end;
