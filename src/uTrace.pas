{ mksheet - the spreadsheet layer of the MK programs (no GUI, no terminal).
  Copyright (C) 2026 The mksheet authors

  This program is free software: you can redistribute it and/or modify
  it under the terms of the GNU General Public License as published by
  the Free Software Foundation, either version 3 of the License, or
  (at your option) any later version.

  This program is distributed in the hope that it will be useful,
  but WITHOUT ANY WARRANTY; without even the implied warranty of
  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
  GNU General Public License for more details.

  You should have received a copy of the GNU General Public License
  along with this program.  If not, see <https://www.gnu.org/licenses/>. }

{ Which cells a formula reads, and which formulas read a cell }
unit uTrace;
{$mode objfpc}{$H+}

interface

uses uSheet, uWorkbook;

type
  TTracedArea = record
    Sheet: TSheet;
    R1, C1, R2, C2: Integer;
  end;
  TTracedAreas = array of TTracedArea;

{ the areas the formula in (r, c) refers to, in the order it names them; none when the cell has no formula }
function TracePrecedents(book: TWorkbook; sheet: TSheet; r, c: Integer): TTracedAreas;
{ the formula cells (each as an area of one cell) that refer to (r, c), sheet by sheet; limit: at most so many }
function TraceDependents(book: TWorkbook; sheet: TSheet; r, c: Integer; limit: Integer = 2000): TTracedAreas;

implementation

uses uFormula;

type
  TRefList = class(TRefCollector)
  public
    Book: TWorkbook;
    Home: TSheet;
    List: TTracedAreas;
    procedure Take(sheet: TSheet; r1, c1, r2, c2: Integer);
    procedure AddCell(r, c: Integer); override;
    procedure AddRange(r1, c1, r2, c2: Integer); override;
    procedure AddCellOn(sheet, r, c: Integer); override;
    procedure AddRangeOn(sheet, r1, c1, r2, c2: Integer); override;
    procedure AddName(const name: string); override;
    procedure AddVolatile; override;
  end;

procedure TRefList.Take(sheet: TSheet; r1, c1, r2, c2: Integer);
var
  i, n: Integer;
begin
  if sheet = nil then exit;
  for i := 0 to High(List) do
    if (List[i].Sheet = sheet) and (List[i].R1 = r1) and (List[i].C1 = c1) and (List[i].R2 = r2) and (List[i].C2 = c2) then exit;
  n := Length(List);
  SetLength(List, n + 1);
  List[n].Sheet := sheet;
  List[n].R1 := r1;
  List[n].C1 := c1;
  List[n].R2 := r2;
  List[n].C2 := c2;
end;

procedure TRefList.AddCell(r, c: Integer);
begin
  Take(Home, r, c, r, c);
end;

procedure TRefList.AddRange(r1, c1, r2, c2: Integer);
begin
  Take(Home, r1, c1, r2, c2);
end;

procedure TRefList.AddCellOn(sheet, r, c: Integer);
begin
  AddRangeOn(sheet, r, c, r, c);
end;

procedure TRefList.AddRangeOn(sheet, r1, c1, r2, c2: Integer);
begin
  if sheet = 0 then Take(Home, r1, c1, r2, c2) else Take(Book.ById(sheet), r1, c1, r2, c2);
end;

procedure TRefList.AddName(const name: string);
var
  on_: TSheet;
  g: TRange;
begin
  if Book.FindName(Home, name, on_, g) then Take(on_, g.R1, g.C1, g.R2, g.C2);
end;

procedure TRefList.AddVolatile;
begin
end;

function TracePrecedents(book: TWorkbook; sheet: TSheet; r, c: Integer): TTracedAreas;
var
  list: TRefList;
  cell: TCell;
begin
  Result := nil;
  cell := sheet.Find(r, c);
  if (cell = nil) or (cell.Formula = nil) then exit;
  list := TRefList.Create;
  try
    list.Book := book;
    list.Home := sheet;
    cell.Formula.CollectRefs(list);
    Result := list.List;
  finally
    list.Free;
  end;
end;

type
  PSearch = ^TSearch;
  TSearch = record
    List: TRefList;
    Target: TSheet;
    R, C, Limit, Count: Integer;
    Found: TTracedAreas;
  end;

function Before(const a, b: TTracedArea): Boolean;
begin
  Result := (a.R1 < b.R1) or ((a.R1 = b.R1) and (a.C1 < b.C1));
end;

procedure Look(cell: TCell; data: Pointer);
var
  p: PSearch;
  i: Integer;
begin
  p := PSearch(data);
  if (cell.Formula = nil) or (p^.Count >= p^.Limit) then exit;
  p^.List.List := nil;
  cell.Formula.CollectRefs(p^.List);
  for i := 0 to High(p^.List.List) do
    with p^.List.List[i] do
      if (Sheet = p^.Target) and (p^.R >= R1) and (p^.R <= R2) and (p^.C >= C1) and (p^.C <= C2) then
      begin
        if p^.Count >= Length(p^.Found) then SetLength(p^.Found, p^.Count * 2 + 16);
        p^.Found[p^.Count].Sheet := p^.List.Home;
        p^.Found[p^.Count].R1 := cell.Row;
        p^.Found[p^.Count].C1 := cell.Col;
        p^.Found[p^.Count].R2 := cell.Row;
        p^.Found[p^.Count].C2 := cell.Col;
        Inc(p^.Count);
        break;
      end;
end;

function TraceDependents(book: TWorkbook; sheet: TSheet; r, c: Integer; limit: Integer): TTracedAreas;
var
  s: TSearch;
  i, k, first, n: Integer;
  t: TTracedArea;
begin
  s := Default(TSearch);
  s.Target := sheet;
  s.R := r;
  s.C := c;
  s.Limit := limit;
  s.List := TRefList.Create;
  try
    s.List.Book := book;
    for i := 0 to book.Count - 1 do
    begin
      s.List.Home := book[i];
      first := s.Count;
      book[i].EachCell(@Look, @s);
      { the cells come in no order: put each sheet's in reading order }
      for n := first + 1 to s.Count - 1 do
      begin
        t := s.Found[n];
        k := n - 1;
        while (k >= first) and Before(t, s.Found[k]) do
        begin
          s.Found[k + 1] := s.Found[k];
          Dec(k);
        end;
        s.Found[k + 1] := t;
      end;
    end;
  finally
    s.List.Free;
  end;
  SetLength(s.Found, s.Count);
  Result := s.Found;
end;

end.
