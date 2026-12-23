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

{ Several sheets that formulas can refer to by name (Sheet2.A1, 'Q 1'.B2..C9).

  Every sheet has a number that it keeps when it is renamed or moved; the formula tree
  holds the number, the formula text the name.  A workbook that is created with
  Names = True is the one formulas are read against (SheetDirectory in uFormula): one
  such workbook at a time.  A program that holds several calls Activate before it works on
  another one (making or loading a workbook activates it). }
unit uWorkbook;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uFormula, uStyles;

type
  { a name of an Excel file that means nothing here (a constant, a calculation): held so that saving as .xlsx writes it
    back.  In Text the sheets are written as #1number#1, so that they may be renamed; Sheet is the number of the sheet it
    belongs to, 0 for the whole book. }
  TKeptName = record
    Name, Text, Comment: string;
    Hidden: Boolean;
    Sheet: Integer;
  end;

  TWorkbook = class(TSheetDirectory)
  private
    FSheets: TList;
    FNames: TStringList;        { parallel to FSheets }
    FOwned: array of Boolean;
    FNextId: Integer;
    FNamed: Boolean;
    function GetCount: Integer;
    function GetSheet(i: Integer): TSheet;
    function GetName(i: Integer): string;
    procedure Retext;
  public
    KeptNames: array of TKeptName;
    { the macro project of an Excel file (never run or looked into), written back to a .xlsm; and the name macros know
      the workbook by }
    Macros: RawByteString;
    CodeName: string;
    { raised on every change of the sheet list, name or order (the calculator rebuilds its index) }
    Version: Cardinal;
    { the styles of all the sheets (a style has the same number on every sheet) }
    Styles: TStyleTable;
    constructor Create(named: Boolean = True);
    destructor Destroy; override;
    { formulas entered, shown or calculated from now on read their sheet names here }
    procedure Activate;
    function IdOf(const name: string): Integer; override;
    function NameOf(id: Integer): string; override;
    { a new empty sheet; name '' gives Sheet1, Sheet2 ...; nil when the name is taken or not usable }
    function Add(const name: string = ''): TSheet;
    { takes a sheet that exists (not owned: the caller frees it) }
    function Adopt(sheet: TSheet; const name: string): Boolean;
    function ById(id: Integer): TSheet;
    function Find(const name: string): TSheet;
    function IndexOf(sheet: TSheet): Integer;
    function Rename(sheet: TSheet; const newName: string): Boolean;
    { the formulas that refer to the sheet become @ERR }
    procedure Delete(sheet: TSheet);
    { a range name as a formula on home reads it: one of that sheet, else the first sheet's that has it }
    function FindName(home: TSheet; const name: string; out sheet: TSheet; out r: TRange): Boolean;
    { like Delete, but the sheet lives on with the caller, who may Attach it again; owned: the book was to free it }
    function Detach(sheet: TSheet; out owned: Boolean): Boolean;
    { puts a detached sheet back at its place, with its number }
    procedure Attach(sheet: TSheet; const name: string; at: Integer; owned: Boolean);
    procedure Move(from, to_: Integer);
    function UsableName(const name: string): Boolean;
    property Count: Integer read GetCount;
    property Sheets[i: Integer]: TSheet read GetSheet; default;
    property Names[i: Integer]: string read GetName;
  end;

implementation

procedure CollectFormulaCells(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TList(data).Add(cell);
end;

constructor TWorkbook.Create(named: Boolean);
begin
  inherited Create;
  FSheets := TList.Create;
  FNames := TStringList.Create;
  FNextId := 1;
  FNamed := named;
  Styles := TStyleTable.Create;
  if named then SheetDirectory := Self;
end;

procedure TWorkbook.Activate;
begin
  if FNamed then SheetDirectory := Self;
end;

destructor TWorkbook.Destroy;
var
  i: Integer;
begin
  if SheetDirectory = Self then SheetDirectory := nil;
  for i := 0 to FSheets.Count - 1 do
    if FOwned[i] then TSheet(FSheets[i]).Free;
  FSheets.Free;
  FNames.Free;
  Styles.Free;
  inherited Destroy;
end;

function TWorkbook.GetCount: Integer;
begin
  Result := FSheets.Count;
end;

function TWorkbook.GetSheet(i: Integer): TSheet;
begin
  Result := TSheet(FSheets[i]);
end;

function TWorkbook.GetName(i: Integer): string;
begin
  Result := FNames[i];
end;

function TWorkbook.IdOf(const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to FNames.Count - 1 do
    if SameText(FNames[i], name) then exit(TSheet(FSheets[i]).SheetId);
  Result := 0;
end;

function TWorkbook.NameOf(id: Integer): string;
var
  i: Integer;
begin
  for i := 0 to FSheets.Count - 1 do
    if TSheet(FSheets[i]).SheetId = id then exit(FNames[i]);
  Result := '';
end;

function TWorkbook.UsableName(const name: string): Boolean;
var
  i: Integer;
begin
  Result := (name <> '') and (Length(name) <= 31) and (Find(name) = nil) and not IsCellAddress(name);
  if not Result then exit;
  for i := 1 to Length(name) do
    if name[i] in ['[', ']', ':', '*', '?', '/', '\', #0..#31] then exit(False);
  if (name[1] = '''') or (name[Length(name)] = '''') then exit(False);
end;

function TWorkbook.Add(const name: string): TSheet;
var
  n: string;
  i: Integer;
begin
  n := name;
  if n = '' then
  begin
    i := FSheets.Count + 1;
    repeat
      n := 'Sheet' + IntToStr(i);
      Inc(i);
    until Find(n) = nil;
  end;
  if not UsableName(n) then exit(nil);
  Result := TSheet.Create;
  Result.SheetId := FNextId;
  Inc(FNextId);
  Result.Layout.Free;
  Result.Layout := TSheetLayout.Create(Styles);
  FSheets.Add(Result);
  FNames.Add(n);
  SetLength(FOwned, FSheets.Count);
  FOwned[FSheets.Count - 1] := True;
  Inc(Version);
end;

function TWorkbook.Adopt(sheet: TSheet; const name: string): Boolean;
begin
  Result := UsableName(name) and (IndexOf(sheet) < 0);
  if not Result then exit;
  sheet.SheetId := FNextId;
  Inc(FNextId);
  sheet.Layout.Free;
  sheet.Layout := TSheetLayout.Create(Styles);
  FSheets.Add(sheet);
  FNames.Add(name);
  SetLength(FOwned, FSheets.Count);
  FOwned[FSheets.Count - 1] := False;
  Inc(Version);
end;

function TWorkbook.ById(id: Integer): TSheet;
var
  i: Integer;
begin
  for i := 0 to FSheets.Count - 1 do
    if TSheet(FSheets[i]).SheetId = id then exit(TSheet(FSheets[i]));
  Result := nil;
end;

function TWorkbook.Find(const name: string): TSheet;
var
  i: Integer;
begin
  for i := 0 to FNames.Count - 1 do
    if SameText(FNames[i], name) then exit(TSheet(FSheets[i]));
  Result := nil;
end;

function TWorkbook.IndexOf(sheet: TSheet): Integer;
begin
  Result := FSheets.IndexOf(sheet);
end;

{ the text of every formula again (after a rename or a delete) }
procedure TWorkbook.Retext;
var
  i: Integer;
  sh: TSheet;
  list: TList;
  cell: TCell;
  txt: string;
  k: Integer;
begin
  list := TList.Create;
  try
    for i := 0 to FSheets.Count - 1 do
    begin
      sh := TSheet(FSheets[i]);
      list.Clear;
      sh.EachCell(@CollectFormulaCells, list);
      for k := 0 to list.Count - 1 do
      begin
        cell := TCell(list[k]);
        txt := cell.Formula.Refresh;
        if txt <> cell.Raw then sh.Put(cell.Row, cell.Col, txt);
      end;
    end;
  finally
    list.Free;
  end;
end;

function TWorkbook.Rename(sheet: TSheet; const newName: string): Boolean;
var
  i: Integer;
begin
  i := IndexOf(sheet);
  if i < 0 then exit(False);
  if SameText(FNames[i], newName) then
    Result := newName <> ''
  else
    Result := UsableName(newName);
  if not Result then exit;
  FNames[i] := newName;
  Inc(Version);
  Retext;
end;

function TWorkbook.FindName(home: TSheet; const name: string; out sheet: TSheet; out r: TRange): Boolean;
var
  i: Integer;
begin
  sheet := home;
  if (home <> nil) and home.FindName(name, r) then exit(True);
  for i := 0 to FSheets.Count - 1 do
  begin
    sheet := TSheet(FSheets[i]);
    if (sheet <> home) and sheet.FindName(name, r) then exit(True);
  end;
  sheet := nil;
  Result := False;
end;

function TWorkbook.Detach(sheet: TSheet; out owned: Boolean): Boolean;
var
  i: Integer;
begin
  owned := False;
  i := IndexOf(sheet);
  Result := (i >= 0) and (FSheets.Count > 1);
  if not Result then exit;
  owned := FOwned[i];
  FSheets.Delete(i);
  FNames.Delete(i);
  System.Move(FOwned[i + 1], FOwned[i], (FSheets.Count - i) * SizeOf(Boolean));
  SetLength(FOwned, FSheets.Count);
  Inc(Version);
  Retext;
end;

procedure TWorkbook.Delete(sheet: TSheet);
var
  owned: Boolean;
begin
  if Detach(sheet, owned) and owned then sheet.Free;
end;

procedure TWorkbook.Attach(sheet: TSheet; const name: string; at: Integer; owned: Boolean);
var
  i: Integer;
begin
  if (at < 0) or (at > FSheets.Count) then at := FSheets.Count;
  FSheets.Insert(at, sheet);
  FNames.Insert(at, name);
  SetLength(FOwned, FSheets.Count);
  for i := FSheets.Count - 1 downto at + 1 do FOwned[i] := FOwned[i - 1];
  FOwned[at] := owned;
  Inc(Version);
  Retext;
end;

procedure TWorkbook.Move(from, to_: Integer);
var
  o: Boolean;
begin
  if (from < 0) or (from >= FSheets.Count) or (to_ < 0) or (to_ >= FSheets.Count) or (from = to_) then exit;
  o := FOwned[from];
  FSheets.Move(from, to_);
  FNames.Move(from, to_);
  if from < to_ then
    System.Move(FOwned[from + 1], FOwned[from], (to_ - from) * SizeOf(Boolean))
  else
    System.Move(FOwned[to_], FOwned[to_ + 1], (from - to_) * SizeOf(Boolean));
  FOwned[to_] := o;
  Inc(Version);
end;

end.
