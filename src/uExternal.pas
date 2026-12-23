unit uExternal;
{ The cells that formulas read from another workbook that is open: their values are brought across, and only theirs, so
  that nothing else of the other file is held here or written with this one. }
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook, uFormula;

{ does a formula of book read the file whose name is given? }
function ReadsFile(book: TWorkbook; const fileName: string): Boolean;

{ brings the values book reads from the file up to date from source (that file, open and calculated).
  True when something changed: book is then to be recalculated (its Version is raised for that) }
function RefreshExternals(book, source: TWorkbook; const fileName: string): Boolean;

type
  { cells copied from one workbook into another.  What a formula reads within the copied sheet moves with it; what it
    reads elsewhere in its workbook becomes a link back to that file, and a link to the destination's own file
    becomes a plain reference.  Where no link can be made (the source was never saved, or the destination already
    reads another file of that name) the cell gets the value instead }
  TAcrossCopy = record
    SrcBook, DstBook: TWorkbook;
    SrcSheet, DstSheet: TSheet;
    SrcFile, DstFile: string;          { '' = never saved }
    Cell: TRange;                      { the block of the source that is being copied }
    AsValues: Boolean;
    KeptAsValue: Integer;              { formulas that became values because no link could be made }
  end;

{ the cell (r, c) of the source to (toR, toC) of the destination; the looks are not touched.  Leaves the destination
  workbook the active one }
procedure CopyCellAcross(var a: TAcrossCopy; r, c, toR, toC: Integer);

implementation

uses uCellFmt, uLimits, uEditOps;


type
  TWanted = class(TRefCollector)
    Id: Integer;
    Areas: array of TRange;
    procedure AddCell(r, c: Integer); override;
    procedure AddRange(r1, c1, r2, c2: Integer); override;
    procedure AddName(const name: string); override;
    procedure AddVolatile; override;
    procedure AddCellOn(sheet, r, c: Integer); override;
    procedure AddRangeOn(sheet, r1, c1, r2, c2: Integer); override;
  end;

procedure TWanted.AddCell(r, c: Integer); begin end;
procedure TWanted.AddRange(r1, c1, r2, c2: Integer); begin end;
procedure TWanted.AddName(const name: string); begin end;
procedure TWanted.AddVolatile; begin end;

procedure TWanted.AddCellOn(sheet, r, c: Integer);
begin
  AddRangeOn(sheet, r, c, r, c);
end;

procedure TWanted.AddRangeOn(sheet, r1, c1, r2, c2: Integer);
begin
  if sheet <> Id then exit;
  SetLength(Areas, Length(Areas) + 1);
  Areas[High(Areas)] := NormRange(r1, c1, r2, c2);
end;

procedure CollectCell(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TFormula(cell.Formula).CollectRefs(TWanted(data));
end;

procedure Wanted(book: TWorkbook; w: TWanted);
var
  i: Integer;
begin
  w.Areas := nil;
  for i := 0 to book.Count - 1 do book[i].EachCell(@CollectCell, w);
end;

function ReadsFile(book: TWorkbook; const fileName: string): Boolean;
var
  i: Integer;
  w: TWanted;
begin
  Result := False;
  w := TWanted.Create;
  try
    for i := 0 to book.ExternalCount - 1 do
      if SameText(book.Externals[i].Book, ExtractFileName(fileName)) then
      begin
        w.Id := book.Externals[i].Id;
        Wanted(book, w);
        if Length(w.Areas) > 0 then exit(True);
      end;
  finally
    w.Free;
  end;
end;

{ the value of a cell of the source, typed into the copy }
procedure CopyValue(src, dst: TSheet; r, c: Integer);
var
  cell, made: TCell;
  d: Double;
  p: Char;
  t: string;
begin
  cell := src.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit;
  if CellNumber(cell, d) then dst.Put(r, c, NumToRaw(d)).Fmt := cell.Fmt
  else if TextOf(cell, p, t) then dst.Put(r, c, '''' + t)
  else if cell.Formula <> nil then
  begin
    { an error }
    made := dst.Put(r, c, '=' + ErrText(cell.Val));
    made.Val := cell.Val;
    made.Dirty := False;
  end
  else dst.Put(r, c, cell.Raw);
end;

type
  { the sheet names as the destination writes them }
  TAcrossNames = class(TSheetDirectory)
    Src, Dst: TWorkbook;
    SrcFile, DstFile: string;
    Failed: Boolean;                   { some sheet cannot be named from the destination }
    function IdOf(const name: string): Integer; override;
    function NameOf(id: Integer): string; override;
    function Linked(sheet: Integer): string;
  end;

  TAcrossMapper = class(TCopyMapper)
    Names: TAcrossNames;
    SrcSheet, DstSheet: TSheet;
    Block: TRange;
    function NameText(const name: string): string; override;
  end;

function TAcrossNames.IdOf(const name: string): Integer;
begin
  Result := Src.IdOf(name);
end;

{ '[file]Sheet' for a sheet of the source; '' (and Failed) when no link can say it }
function TAcrossNames.Linked(sheet: Integer): string;
var
  i: Integer;
  e: TExternalSheet;
begin
  Result := '';
  i := 0;
  while (i < Src.Count) and (Src[i].SheetId <> sheet) do Inc(i);
  if i >= Src.Count then exit;
  if SrcFile = '' then Failed := True
  else
  begin
    for i := 0 to Dst.ExternalCount - 1 do
    begin
      e := Dst.Externals[i];
      if SameText(e.Book, ExtractFileName(SrcFile)) and (e.Path <> '') and not SameText(e.Path, ExpandFileName(SrcFile))
        and FileExists(e.Path) then Failed := True;
    end;
  end;
  i := 0;
  while Src[i].SheetId <> sheet do Inc(i);
  { still a name when it failed, so that the reference is not taken for a lost one }
  Result := '[' + ExtractFileName(SrcFile) + ']' + Src.Names[i];
end;

function TAcrossNames.NameOf(id: Integer): string;
var
  e: TExternalSheet;
begin
  e := Src.ExternalById(id);
  if e = nil then exit(Linked(id));
  if (DstFile <> '') and SameText(e.Book, ExtractFileName(DstFile)) and (Dst.Find(e.Sheet) <> nil) then Result := e.Sheet
  else Result := '[' + e.Book + ']' + e.Sheet;
end;

{ a range name the destination sheet lacks: given to it when its cells are copied too, else spelled out as a link }
function TAcrossMapper.NameText(const name: string): string;
var
  g, have: TRange;
  s: string;
begin
  Result := name;
  if DstSheet.FindName(name, have) or not SrcSheet.FindName(name, g) then exit;
  if (g.R1 >= Block.R1) and (g.R2 <= Block.R2) and (g.C1 >= Block.C1) and (g.C2 <= Block.C2) then
  begin
    DstSheet.SetName(name, NormRange(g.R1 + DR, g.C1 + DC, g.R2 + DR, g.C2 + DC));
    exit;
  end;
  s := Names.Linked(SrcSheet.SheetId);
  if s = '' then exit;
  s := '''' + StringReplace(s, '''', '''''', [rfReplaceAll]) + '''.';
  Result := s + '$' + ColName(g.C1) + '$' + IntToStr(g.R1);
  if (g.R1 <> g.R2) or (g.C1 <> g.C2) then Result := Result + ':$' + ColName(g.C2) + '$' + IntToStr(g.R2);
end;

procedure CopyCellAcross(var a: TAcrossCopy; r, c, toR, toC: Integer);
var
  cell, made: TCell;
  names: TAcrossNames;
  m: TAcrossMapper;
  f: TFormula;
  pos: Integer;
  raw, t: string;
  d: Double;
  p: Char;
  asValue: Boolean;
begin
  cell := a.SrcSheet.Find(r, c);
  a.DstBook.Activate;
  if cell = nil then
  begin
    a.DstSheet.Remove(toR, toC);
    exit;
  end;
  raw := cell.Raw;
  asValue := a.AsValues;
  if (cell.Formula <> nil) and not asValue then
  begin
    a.SrcBook.Activate;
    names := TAcrossNames.Create;
    m := TAcrossMapper.Create;
    f := nil;
    try
      names.Src := a.SrcBook;
      names.Dst := a.DstBook;
      names.SrcFile := a.SrcFile;
      names.DstFile := a.DstFile;
      m.Names := names;
      m.SrcSheet := a.SrcSheet;
      m.DstSheet := a.DstSheet;
      m.Block := a.Cell;
      m.DR := toR - r;
      m.DC := toC - c;
      if CompileFormula(raw, f, pos) then
      begin
        SheetDirectory := names;
        raw := f.MappedText(m);
        if names.Failed then
        begin
          asValue := True;
          Inc(a.KeptAsValue);
        end;
      end;
    finally
      f.Free;
      m.Free;
      names.Free;
      a.DstBook.Activate;
    end;
  end;
  if (cell.Formula <> nil) and asValue then
  begin
    if CellNumber(cell, d) then raw := NumToRaw(d)
    else if TextOf(cell, p, t) then raw := '''' + t
    else raw := '=' + ErrText(cell.Val);
  end;
  made := a.DstSheet.Put(toR, toC, raw);
  made.Fmt := cell.Fmt;
end;

function RefreshExternals(book, source: TWorkbook; const fileName: string): Boolean;
var
  i, k, r, c: Integer;
  e: TExternalSheet;
  w: TWanted;
  src, data: TSheet;
  g: TRange;
begin
  Result := False;
  w := TWanted.Create;
  try
    for i := 0 to book.ExternalCount - 1 do
    begin
      e := book.Externals[i];
      if not SameText(e.Book, ExtractFileName(fileName)) then continue;
      { a file of the same name in another folder is not the one that is linked }
      if (e.Path <> '') and not SameText(e.Path, ExpandFileName(fileName)) and FileExists(e.Path) then continue;
      w.Id := e.Id;
      Wanted(book, w);
      if Length(w.Areas) = 0 then continue;
      { the file may have been moved together with the one that reads it }
      if (e.Path = '') or not FileExists(e.Path) then e.Path := ExpandFileName(fileName);
      src := source.Find(e.Sheet);
      data := nil;
      if src <> nil then
      begin
        data := TSheet.Create;
        for k := 0 to High(w.Areas) do
        begin
          g := w.Areas[k];
          if g.R2 > src.HighRow then g.R2 := src.HighRow;
          if g.C2 > src.HighCol then g.C2 := src.HighCol;
          for r := g.R1 to g.R2 do
            for c := g.C1 to g.C2 do CopyValue(src, data, r, c);
        end;
      end;
      if e.SetData(data) then Result := True;
    end;
  finally
    w.Free;
  end;
  if Result then Inc(book.Version);
end;

end.
