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

{ a control other than a button as Excel's older drawing has it, which current Excel reads }
function ControlVml(sh: TSheet; const list: TFormButtonArray; i, id, z: Integer): string;
var
  b: TFormButton;
  k: Integer;
  data, box: string;
  first: Boolean;

  procedure Tag(const name, value: string);
  begin
    data := data + '<x:' + name + '>' + XmlEsc(value) + '</x:' + name + '>';
  end;

begin
  b := list[i];
  data := '<x:Anchor>' + Format('%d, %d, %d, %d, %d, %d, %d, %d', [b.C1 - 1, b.DX1, b.R1 - 1, b.DY1, b.C2 - 1, b.DX2, b.R2 - 1, b.DY2]) +
    '</x:Anchor><x:AutoFill>False</x:AutoFill>';
  if b.Macro <> '' then Tag('FmlaMacro', b.Macro);
  case b.Kind of
    ctCheck, ctOption:
      begin
        data := data + '<x:TextVAlign>Center</x:TextVAlign>';
        if b.Value <> 0 then Tag('Checked', IntToStr(b.Value));
      end;
    ctDrop, ctList:
      begin
        Tag('Val', '0'); Tag('Min', '0'); Tag('Max', '0'); Tag('Inc', '1'); Tag('Page', '8'); Tag('Dx', '22');
        if b.Source <> '' then Tag('FmlaRange', OpenToExcelFormula(b.Source));
        Tag('Sel', IntToStr(b.Value));
        Tag('SelType', 'Single'); Tag('LCT', 'Normal');
        if b.Kind = ctDrop then
        begin
          Tag('DropStyle', 'Combo');
          if b.Lines > 0 then Tag('DropLines', IntToStr(b.Lines)) else Tag('DropLines', '8');
        end;
      end;
    ctSpin, ctScroll:
      begin
        Tag('Val', IntToStr(b.Value)); Tag('Min', IntToStr(b.Min)); Tag('Max', IntToStr(b.Max));
        Tag('Inc', IntToStr(b.Step)); Tag('Page', IntToStr(b.Page)); Tag('Dx', '22');
        if (b.Kind = ctScroll) and (b.C2 - b.C1 > b.R2 - b.R1) then data := data + '<x:Horiz/>';
      end;
  end;
  { the cell of a group of option buttons is said by its first one }
  if b.Kind = ctOption then
  begin
    first := True;
    for k := 0 to i - 1 do
      if (list[k].Kind = ctOption) and (ControlGroup(list, k) = ControlGroup(list, i)) then first := False;
    if first then
    begin
      if ControlLink(list, i) <> '' then Tag('FmlaLink', OpenToExcelFormula(ControlLink(list, i)));
      data := data + '<x:FirstButton/>';
    end;
  end
  else if b.Link <> '' then Tag('FmlaLink', OpenToExcelFormula(b.Link));
  box := '';
  if b.Kind in [ctCheck, ctOption, ctGroup, ctLabel] then
    box := '<v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left"><font face="Calibri" size="200" color="auto">' +
      XmlEsc(b.Caption) + '</font></div></v:textbox>';
  Result := '<v:shape id="_x0000_s' + IntToStr(id) + '" type="#_x0000_t201" style="position:absolute;width:96pt;height:18pt;z-index:' +
    IntToStr(z) + '"';
  if b.Kind in [ctCheck, ctOption, ctLabel, ctGroup] then Result := Result + ' filled="f" stroked="f"';
  Result := Result + ' o:insetmode="auto"><o:lock v:ext="edit" rotation="t" text="t"/>' + box +
    '<x:ClientData ObjectType="' + ControlNames[b.Kind] + '">' + data + '</x:ClientData></v:shape>';
end;

{ the boxes of the comments, hidden until the mouse is over the cell; drawing is the number of the part, for the shape ids }
function NotesVml(sh: TSheet; drawing: Integer): string;
var
  i, id: Integer;
  n: TNote;
  buttons: TFormButtonArray;
  b: TFormButton;
  macro: string;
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
  { the buttons that run macros }
  buttons := sh.Layout.ButtonList;
  if (buttons <> nil) or (ControlCount(sh) > 0) then
    Result := Result + '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">' +
      '<v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>' +
      '<o:lock v:ext="edit" shapetype="t"/></v:shapetype>';
  for i := 0 to High(buttons) do
  begin
    b := buttons[i];
    if b.Kind <> ctButton then
    begin
      Result := Result + ControlVml(sh, buttons, i, drawing * 1024 + sh.Layout.NoteCount + i + 1, sh.Layout.NoteCount + i + 1);
      continue;
    end;
    id := drawing * 1024 + sh.Layout.NoteCount + i + 1;
    macro := b.Macro;
    Result := Result + '<v:shape id="_x0000_s' + IntToStr(id) + '" type="#_x0000_t201" style="position:absolute;width:96pt;height:30pt;z-index:' +
      IntToStr(sh.Layout.NoteCount + i + 1) + ';mso-wrap-style:tight" o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto">' +
      '<v:fill color2="buttonFace [67]" o:detectmouseclick="t"/><o:lock v:ext="edit" rotation="t"/>' +
      '<v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:center"><font face="Calibri" size="220" color="#000000">' +
      XmlEsc(b.Caption) + '</font></div></v:textbox><x:ClientData ObjectType="Button"><x:Anchor>' +
      Format('%d, %d, %d, %d, %d, %d, %d, %d', [b.C1 - 1, b.DX1, b.R1 - 1, b.DY1, b.C2 - 1, b.DX2, b.R2 - 1, b.DY2]) +
      '</x:Anchor><x:PrintObject>False</x:PrintObject><x:AutoFill>False</x:AutoFill>';
    if macro <> '' then Result := Result + '<x:FmlaMacro>' + XmlEsc(macro) + '</x:FmlaMacro>';
    Result := Result + '<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign></x:ClientData></v:shape>';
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

{ a part of a shape's markup as plain words: tags and line breaks taken out, entities read }
function VmlWords(const s: string): string;
var
  i: Integer;
  inTag, space: Boolean;
begin
  Result := '';
  inTag := False;
  space := False;
  for i := 1 to Length(s) do
    if s[i] = '<' then inTag := True
    else if s[i] = '>' then inTag := False
    else if not inTag then
    begin
      if s[i] in [' ', #9, #10, #13] then space := Result <> ''
      else
      begin
        if space then Result := Result + ' ';
        space := False;
        Result := Result + s[i];
      end;
    end;
  Result := StringReplace(Result, '&lt;', '<', [rfReplaceAll]);
  Result := StringReplace(Result, '&gt;', '>', [rfReplaceAll]);
  Result := StringReplace(Result, '&quot;', '"', [rfReplaceAll]);
  Result := StringReplace(Result, '&apos;', '''', [rfReplaceAll]);
  Result := StringReplace(Result, '&amp;', '&', [rfReplaceAll]);
end;

{ the buttons in the sheet's VML drawing.  Excel's VML is not always well formed, so it is searched as text. }
procedure ReadButtons(sh: TSheet; sink: TZipSink; const part: string);
var
  text, shape, anchor: string;
  k: Integer;
  vmls: TStringList;
  relsName: string;
  rels: TXMLDocument;
  list: TList;
  target: string;
  p, q, i, kind: Integer;
  b: TFormButton;
  nums: TStringArray;
  v: array[0..7] of Integer;

  function Between(const s, open_, close_: string): string;
  var
    a, e: Integer;
  begin
    Result := '';
    a := Pos(open_, s);
    if a = 0 then exit;
    a := PosEx('>', s, a) + 1;
    e := PosEx(close_, s, a);
    if (a > 1) and (e > a) then Result := Copy(s, a, e - a);
  end;

  function Number(const tag: string; otherwise_: Integer): Integer;
  begin
    Result := StrToIntDef(Trim(VmlWords(Between(shape, '<x:' + tag, '</x:' + tag + '>'))), otherwise_);
  end;

  { a cell or block as the program writes it }
  function Refs(const tag: string): string;
  begin
    Result := Trim(VmlWords(Between(shape, '<x:' + tag, '</x:' + tag + '>')));
    if Result <> '' then Result := ExcelToOpenFormula(Result);
  end;

begin
  relsName := ExtractFileName(StringReplace(part, '/', PathDelim, [rfReplaceAll]));
  relsName := Copy(part, 1, Length(part) - Length(relsName)) + '_rels/' + relsName + '.rels';
  if sink.Get(relsName) = nil then exit;
  vmls := TStringList.Create;
  try
    rels := ParseXml(sink.Get(relsName));
    try
      list := NodeChildren(rels.DocumentElement, 'Relationship');
      for k := 0 to list.Count - 1 do
        if Attr(TDOMNode(list[k]), 'Type') = RelVml then
        begin
          target := Attr(TDOMNode(list[k]), 'Target');
          if (target <> '') and (target[1] = '/') then Delete(target, 1, 1)
          else if Copy(target, 1, 3) = '../' then target := 'xl/' + Copy(target, 4, MaxInt)
          else target := 'xl/worksheets/' + target;
          vmls.Add(target);
        end;
      list.Free;
    finally
      rels.Free;
    end;
    for k := 0 to vmls.Count - 1 do
    begin
  if sink.Get(vmls[k]) = nil then continue;
  SetString(text, PAnsiChar(sink.Get(vmls[k]).Memory), sink.Get(vmls[k]).Size);
  p := Pos('<v:shape ', text);
  while p > 0 do
  begin
    q := PosEx('</v:shape>', text, p);
    if q = 0 then break;
    shape := Copy(text, p, q - p);
    p := PosEx('<v:shape ', text, q);
    kind := -1;
    for i := ctButton to ctLabel do
      if Pos('ObjectType="' + ControlNames[i] + '"', shape) > 0 then kind := i;
    if kind < 0 then continue;
    anchor := Between(shape, '<x:Anchor', '</x:Anchor>');
    nums := anchor.Split([',']);
    if Length(nums) <> 8 then continue;
    for i := 0 to 7 do v[i] := StrToIntDef(Trim(nums[i]), 0);
    b := Default(TFormButton);
    b.C1 := v[0] + 1; b.DX1 := v[1]; b.R1 := v[2] + 1; b.DY1 := v[3];
    b.C2 := v[4] + 1; b.DX2 := v[5]; b.R2 := v[6] + 1; b.DY2 := v[7];
    if (b.R1 < 1) or (b.C1 < 1) or (b.R2 > MaxRow) or (b.C2 > MaxCol) then continue;
    b.Macro := VmlWords(Between(shape, '<x:FmlaMacro', '</x:FmlaMacro>'));
    b.Caption := VmlWords(Between(shape, '<v:textbox', '</v:textbox>'));
    b.Kind := kind;
    if kind <> ctButton then
    begin
      b.Link := Refs('FmlaLink');
      b.Source := Refs('FmlaRange');
      if kind in [ctCheck, ctOption] then b.Value := Number('Checked', 0)
      else if kind in [ctDrop, ctList] then b.Value := Number('Sel', 0)
      else if kind in [ctSpin, ctScroll] then b.Value := Number('Val', 0);
      b.Min := Number('Min', 0);
      b.Max := Number('Max', 100);
      b.Step := Number('Inc', 1);
      b.Page := Number('Page', 10);
      b.Lines := Number('DropLines', 0);
    end;
    sh.Layout.AddButton(b);
  end;
    end;
  finally
    vmls.Free;
  end;
end;
