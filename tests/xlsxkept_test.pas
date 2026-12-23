program xlsxkept_test;
{ links and pictures of an Excel file: held, moved with rows and columns, and written back }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, Zipper, base64, uEditOps, uSheet, uWorkbook, uStyles, uXlsx, uChart, uLimits, uFormula, uExternal;
const
  Ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  NsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  Pk = 'http://schemas.openxmlformats.org/package/2006/relationships';
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

{ written by hand, the way other programs write it (no prefix on the drawing's own names): nothing of ours is in it }
procedure WriteSource(const name: string);
var
  z: TZipper;
  held: TList;
  i: Integer;
  png: string;

  procedure Add(const n, s: string);
  var
    m: TStringStream;
  begin
    m := TStringStream.Create(s);
    held.Add(m);
    z.Entries.AddFileEntry(m, n);
  end;

  function Rels(const s: string): string;
  begin
    Result := '<Relationships xmlns="' + Pk + '">' + s + '</Relationships>';
  end;

  function Rel(const id, kind, target: string): string;
  begin
    Result := '<Relationship Id="' + id + '" Type="' + NsR + '/' + kind + '" Target="' + target + '"/>';
  end;

  function Drawing(row: Integer): string;
  begin
    Result := '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><oneCellAnchor><from><col>2</col><colOff>0</colOff><row>' +
      IntToStr(row) + '</row><rowOff>0</rowOff></from><ext cx="762000" cy="381000"/><pic><nvPicPr><cNvPr id="1" name="Image 1" descr="Picture"/><cNvPicPr/></nvPicPr>' +
      '<blipFill><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + NsR + '" cstate="print" r:embed="rId1"/>' +
      '<a:stretch xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:fillRect/></a:stretch></blipFill>' +
      '<spPr><a:prstGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="rect"/></spPr></pic><clientData/></oneCellAnchor></wsDr>';
  end;

begin
  { a red rectangle of 40 by 20 }
  png := '';
  with TStringStream.Create('') do
  begin
    png := DecodeStringBase64('iVBORw0KGgoAAAANSUhEUgAAACgAAAAUCAIAAABwJOjsAAAAIklEQVR42mP4z8AwIIhh1OJRi0ctHrV41OJRi0ctHtEWAwBGmcp2K6MKSQAAAABJRU5ErkJggg==');
    Free;
  end;
  z := TZipper.Create;
  held := TList.Create;
  Add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  Add('_rels/.rels', Rels(Rel('rId1', 'officeDocument', 'xl/workbook.xml')));
  Add('xl/workbook.xml', '<workbook xmlns="' + Ns + '" xmlns:r="' + NsR + '"><sheets><sheet name="First" sheetId="1" r:id="rId1"/>' +
    '<sheet name="Two words" sheetId="2" r:id="rId2"/></sheets></workbook>');
  Add('xl/_rels/workbook.xml.rels', Rels(Rel('rId1', 'worksheet', 'worksheets/sheet1.xml') + Rel('rId2', 'worksheet', 'worksheets/sheet2.xml')));
  Add('xl/worksheets/sheet1.xml', '<worksheet xmlns="' + Ns + '" xmlns:r="' + NsR + '"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>site</t></is></c></row></sheetData>' +
    '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" location="''Two words''!B2" tooltip="go there"/></hyperlinks><drawing r:id="rId2"/></worksheet>');
  Add('xl/worksheets/_rels/sheet1.xml.rels', Rels('<Relationship Id="rId1" Type="' + NsR + '/hyperlink" Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"/>' +
    Rel('rId2', 'drawing', '/xl/drawings/drawing1.xml')));
  Add('xl/worksheets/sheet2.xml', '<worksheet xmlns="' + Ns + '" xmlns:r="' + NsR + '"><sheetData/><drawing r:id="rId1"/></worksheet>');
  Add('xl/worksheets/_rels/sheet2.xml.rels', Rels(Rel('rId1', 'drawing', '../drawings/drawing2.xml')));
  Add('xl/drawings/drawing1.xml', Drawing(4));
  Add('xl/drawings/drawing2.xml', Drawing(2));
  Add('xl/drawings/_rels/drawing1.xml.rels', Rels(Rel('rId1', 'image', '../media/image1.png')));
  Add('xl/drawings/_rels/drawing2.xml.rels', Rels(Rel('rId1', 'image', '../media/image1.png')));
  Add('xl/media/image1.png', png);
  z.FileName := name;
  z.ZipAllFiles;
  z.Free;
  for i := 0 to held.Count - 1 do TStream(held[i]).Free;
  held.Free;
end;

procedure Verify(const name, what: string; links, shift: Integer);
var
  b: TWorkbook;
  left: TStringList;
  i, l, p: Integer;
  k: TKeptItem;
begin
  b := TWorkbook.Create; b.Add('x');
  left := TStringList.Create;
  LoadXlsx(b, name, left);
  l := 0; p := 0;
  for i := 0 to High(b[0].Layout.Kept) do
  begin
    k := b[0].Layout.Kept[i];
    if k.IsLink then
    begin
      Inc(l);
      if k.R1 = 1 + shift then Check(k.Target = 'https://example.com/a?b=1&c=2', what + ': the address ' + k.Target);
      if k.R1 = 2 + shift then Check((k.Location = #1 + IntToStr(b[1].SheetId) + #1 + 'B2') and (k.Tip = 'go there'), what + ': the place ' + k.Location);
    end
    else
    begin
      Inc(p);
      Check((k.R1 = 5 + shift) and (k.C1 = 3) and (Length(k.Rels) = 1) and (Length(k.Rels[0].Data) > 30), what + ': the picture at row ' + IntToStr(k.R1));
    end;
  end;
  Check((l = links) and (p = 1), what + ': ' + IntToStr(l) + ' links, ' + IntToStr(p) + ' pictures');
  Check((Length(b[1].Layout.Kept) = 1) and (b[1].Layout.Kept[0].R1 = 3), what + ': the picture of the second sheet');
  b.Free;
  left.Free;
end;

{ the first sheet, with its pictures, links and chart, moved into another workbook }
procedure Moved;
var
  from, into: TWorkbook;
  made: TSheet;
  a: TSheetTransfer;
  left: TStringList;
  d: TChartDef;
  rule: TCondRule;
  i, links, pictures: Integer;
begin
  left := TStringList.Create;
  from := TWorkbook.Create; from.Add('x');
  LoadXlsx(from, dir + 'src.xlsx', left);
  d := Default(TChartDef);
  d.Name := 'own'; d.Row := 6; d.Col := 2; d.W := 200; d.H := 120;
  SetLength(d.Series, 1);
  d.Series[0].Values := ChartRef(from[0].SheetId, 1, 1, 2, 1);
  from[0].Layout.AddChart(d);
  d.Name := 'other';
  d.Series[0].Values := ChartRef(from[1].SheetId, 1, 1, 2, 1);
  from[0].Layout.AddChart(d);
  rule := Default(TCondRule);
  rule.R1 := 1; rule.C1 := 1; rule.R2 := 1; rule.C2 := 1;
  rule.Op := 13;
  rule.V1 := '''Two words''.A1>0';
  from[0].Layout.AddCond(rule);
  rule.V1 := '$B$1>0';
  from[0].Layout.AddCond(rule);
  into := TWorkbook.Create; into.Add('Keep');
  a.SrcBook := from; a.DstBook := into;
  a.SrcFile := dir + 'src.xlsx'; a.DstFile := dir + 'moved.xlsx';
  made := TransferSheet(a, from[0], 1);
  Check((made <> nil) and (into.Count = 2) and (into.Names[1] = 'First'), 'the sheet arrives');
  Check((made.Layout.ChartCount = 1) and (a.ChartsLeft = 1) and (made.Layout.Chart(0).Series[0].Values.SheetId = made.SheetId),
    'its own chart comes, the other is left out');
  Check((made.Layout.CondCount = 1) and (made.Layout.Cond(0).V1 = '=$B$1>0') and (a.RulesLeft = 1),
    'a rule that reads a sheet which stayed is left out');
  Check(a.LinksDropped = 1, 'the hyperlink to a sheet that stayed is dropped');
  SaveXlsx(into, dir + 'moved.xlsx');
  into.Free; into := TWorkbook.Create; into.Add('x');
  LoadXlsx(into, dir + 'moved.xlsx', left);
  links := 0; pictures := 0;
  for i := 0 to High(into[1].Layout.Kept) do
    if into[1].Layout.Kept[i].IsLink then Inc(links)
    else if (Length(into[1].Layout.Kept[i].Rels) = 1) and (Length(into[1].Layout.Kept[i].Rels[0].Data) > 30) then Inc(pictures);
  Check((links = 1) and (pictures = 1), Format('saved: %d links, %d pictures', [links, pictures]));
  Check(into[1].Layout.ChartCount = 1, 'and the chart');
  into.Free; from.Free; left.Free;
end;

var
  b: TWorkbook;
  left: TStringList;
  d: TChartDef;
  bytes: RawByteString;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxkept' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  if ParamCount > 1 then
    Verify(ParamStr(2), 'the other program''s copy', 2, 2)
  else
  begin
    WriteSource(dir + 'src.xlsx');
    Verify(dir + 'src.xlsx', 'as made', 2, 0);
  end;
  b := TWorkbook.Create; b.Add('x');
  left := TStringList.Create;
  if FileExists(dir + 'src.xlsx') then
  begin
    LoadXlsx(b, dir + 'src.xlsx', left);
    Check(left.Count = 2, 'said on opening: ' + left.CommaText);
    { rows put in above move everything down; a chart shares the drawing with the picture }
    InsertRows(b[0], 1, 2);
    d := Default(TChartDef);
    d.Name := 'c1'; d.Row := 12; d.Col := 2; d.W := 200; d.H := 120;
    SetLength(d.Series, 1);
    d.Series[0].Values.SheetId := b[0].SheetId;
    d.Series[0].Values.R1 := 3; d.Series[0].Values.R2 := 4; d.Series[0].Values.C1 := 1; d.Series[0].Values.C2 := 1;
    b[0].Layout.AddChart(d);
    b[0].Layout.SetNote(3, 1, 'a note too');
    SaveXlsx(b, dir + 'k.xlsx');
    if ParamCount <= 1 then
    begin
      Verify(dir + 'k.xlsx', 'saved', 2, 2);
      b.Free; b := TWorkbook.Create; b.Add('x');
      LoadXlsx(b, dir + 'k.xlsx', left);
      Check(b[0].Layout.ChartCount = 1, 'the chart is there beside the picture');
      DeleteRows(b[0], 3, 3);
      Check((Length(b[0].Layout.Kept) = 2), 'a link goes with its deleted row');
    end;
  end;
  { a macro project goes along into a .xlsm, untouched; a .xlsx has none }
  if ParamCount <= 1 then
  begin
    b.Free; b := TWorkbook.Create; b.Add('x');
    LoadXlsx(b, dir + 'src.xlsx', left);
    b.Macros := #$D0#$CF#$11#$E0#0#1#2'stand-in for a macro project'#255;
    b.CodeName := 'ThisWorkbook';
    b[0].Layout.CodeName := 'Sheet1';
    SaveXlsx(b, dir + 'm.xlsm');
    bytes := b.Macros;
    b.Free; b := TWorkbook.Create; b.Add('x');
    left.Clear;
    LoadXlsx(b, dir + 'm.xlsm', left);
    Check((b.Macros = bytes) and (b.CodeName = 'ThisWorkbook') and (b[0].Layout.CodeName = 'Sheet1'), 'the macros and code names come back from a .xlsm');
    Check(Pos('macros', left.CommaText) > 0, 'and are said: ' + left.CommaText);
    SaveXlsx(b, dir + 'm.xlsx');
    b.Free; b := TWorkbook.Create; b.Add('x');
    LoadXlsx(b, dir + 'm.xlsx', left);
    Check((b.Macros = '') and (b.CodeName = ''), 'a .xlsx has none');
  end;
  b.Free;
  left.Free;
  if ParamCount <= 1 then Moved;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
