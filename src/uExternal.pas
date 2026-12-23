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

implementation

uses uCellFmt, uLimits;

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
