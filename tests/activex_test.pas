program activex_test;
{ ActiveX controls are written back to .xlsx and move with their rows; a picture used twice is stored once }
{$mode objfpc}{$H+}
uses cwstring, Classes, SysUtils, Zipper, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin,
  uFuncLib, uLimits, uPictures, uXlsx;
var
  b: TWorkbook;
  s: TSheet;
  k: TKeptItem;
  left: TStringList;
  dir: string;
  Total, Fails: Integer;

procedure Check(const what: string; ok: Boolean);
begin
  Inc(Total);
  if not ok then begin Inc(Fails); WriteLn('FAIL: ', what); end;
end;

function Entries(const fn, prefix: string): Integer;
var
  z: TUnZipper;
  i: Integer;
begin
  Result := 0;
  z := TUnZipper.Create;
  try
    z.FileName := fn;
    z.Examine;
    for i := 0 to z.Entries.Count - 1 do
      if Pos(prefix, z.Entries[i].ArchiveFileName) = 1 then Inc(Result);
  finally
    z.Free;
  end;
end;

procedure Add(const item: TKeptItem);
begin
  SetLength(s.Layout.Kept, Length(s.Layout.Kept) + 1);
  s.Layout.Kept[High(s.Layout.Kept)] := item;
end;

procedure Reload(const fn: string);
begin
  b := TWorkbook.Create;
  b.Add('x');
  left.Clear;
  LoadXlsx(b, fn, left);
  s := b[0];
end;

function Control(const lay: TSheetLayout): TKeptItem;
var
  i: Integer;
begin
  Result := Default(TKeptItem);
  for i := 0 to High(lay.Kept) do
    if lay.Kept[i].Control then exit(lay.Kept[i]);
end;

begin
  FormulaDialect := fdOpen; MaxCol := HardMaxCol; MaxRow := HardMaxRow;
  left := TStringList.Create;
  dir := IncludeTrailingPathDelimiter(GetTempDir) + 'mkactivex';
  ForceDirectories(dir);
  b := TWorkbook.Create;
  s := b.Add('S');
  s.Put(1, 1, '1');
  k := Default(TKeptItem);
  k.Control := True;
  k.Target := 'CommandButton1';
  k.Display := ' autoLine="0"';
  k.Location := ' moveWithCells="1"';
  k.R1 := 3; k.C1 := 2; k.R2 := 5; k.C2 := 4; k.DY1 := 19050;
  k.Xml := '<v:shape id="CommandButton1" o:spid="_x0000_s999" type="#_x0000_t201" style="position:absolute">' +
    '<v:imagedata o:relid="rId1"/><x:ClientData ObjectType="Pict"><x:Anchor>1, 0, 2, 2, 3, 0, 4, 0</x:Anchor></x:ClientData></v:shape>';
  SetLength(k.Rels, 4);
  k.Rels[0].Data := '<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX"/>';
  k.Rels[1].Id := 'rId1';
  k.Rels[1].Kind := 'http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary';
  k.Rels[1].Data := 'bytes';
  k.Rels[2].Target := 'x.emf'; k.Rels[2].Data := 'picture';
  k.Rels[3].Target := 'x.emf'; k.Rels[3].Data := 'picture';
  Add(k);
  { the same picture twice }
  Add(NewPicture('same picture', 'png', 1, 8, 1, 40, 40));
  Add(NewPicture('same picture', 'png', 2, 12, 1, 40, 40));
  SaveXlsx(b, dir + '/a.xlsx');
  Check('control part written', Entries(dir + '/a.xlsx', 'xl/activeX/activeX1.') = 2);
  Check('each picture stored once', Entries(dir + '/a.xlsx', 'xl/media/') = 2);
  Reload(dir + '/a.xlsx');
  k := Control(s.Layout);
  Check('control read back', (k.Target = 'CommandButton1') and (k.R1 = 3) and (k.C2 = 4) and (k.DY1 = 19050));
  Check('its parts read back', (Length(k.Rels) = 4) and (k.Rels[1].Data = 'bytes') and (k.Rels[2].Data = 'picture'));
  Check('it is said what happens to it', Pos('saved back', left.Text) > 0);
  Check('nothing is said to be lost', Pos('LOST', left.Text) = 0);
  Check('pictures still two', PictureCount(s.Layout) = 2);
  s.Layout.InsertLines(True, 1, 2);
  SaveXlsx(b, dir + '/b.xlsx');
  Reload(dir + '/b.xlsx');
  k := Control(s.Layout);
  Check('control moved with its rows', (k.R1 = 5) and (k.R2 = 7));
  DeleteFile(dir + '/a.xlsx');
  DeleteFile(dir + '/b.xlsx');
  RemoveDir(dir);
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
