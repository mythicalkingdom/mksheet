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

uses Classes, SysUtils, uSheet, uFormula, uStyles, uTable, uCellFmt;

type
  { a name of an Excel file that means nothing here (a constant, a calculation): held so that saving as .xlsx writes it
    back.  In Text the sheets are written as #1number#1, so that they may be renamed; Sheet is the number of the sheet it
    belongs to, 0 for the whole book. }
  TKeptName = record
    Name, Text, Comment: string;
    Hidden: Boolean;
    Sheet: Integer;
    { the name worked out as a formula (nil: it is only carried), and whether inserting or deleting has moved its
      references, so that Text is out of date }
    F: TFormula;
    Moved: Boolean;
  end;

  { a sheet of another file that formulas here read: '[Prices.xlsx]Sheet1'.A1.  Data holds only the cells that are read,
    as their values; nil until something is known of it (the formulas are #REF! then) }
  TExternalSheet = class
    Book, Path, Sheet: string;      { the file's name, its full path ('' not known), the sheet in it }
    Id: Integer;                    { a sheet number like those of this workbook's own sheets }
    Data: TSheet;
    destructor Destroy; override;
    { the values as they are to be from now on; takes NewData over; True when they differ }
    function SetData(NewData: TSheet): Boolean;
  end;

  TWorkbook = class(TSheetDirectory)
  private
    FSheets: TList;
    FNames: TStringList;        { parallel to FSheets }
    FOwned: array of Boolean;
    FNextId: Integer;
    FNamed: Boolean;
    FExternals: TList;
    function GetCount: Integer;
    function GetExternal(i: Integer): TExternalSheet;
    function GetExternalCount: Integer;
    function GetSheet(i: Integer): TSheet;
    function GetName(i: Integer): string;
    procedure Retext;
    procedure ShrinkSpans(sheet: TSheet);
    procedure ForgetColumnFormulas;
    procedure RewriteTables(m: TRefMapper; only: TSheet; tableSheet: TSheet; index: Integer);
  public
    { the folder that relative names of other files are read against: the file being loaded or saved }
    BaseFile: string;
    KeptNames: array of TKeptName;
    { the macro project of an Excel file (never run or looked into), written back to a .xlsm; and the name macros know
      the workbook by }
    Macros: RawByteString;
    { the password of a protected Excel file: saving as .xlsx or .xlsm protects with it; '' none }
    FilePassword: string;
    CodeName: string;
    { settings of an Excel file that are only carried: the attributes of fileSharing, of workbookPr (but the code name
      and the date system), of workbookProtection and of calcPr }
    XlSharing, XlBookPr, XlProtection, XlCalc: string;
    { a file's title, author, keywords and other properties, as their parts were written }
    XlCoreProps, XlCustomProps: string;
    { raised on every change of the sheet list, name or order (the calculator rebuilds its index) }
    Version: Cardinal;
    { the styles of all the sheets (a style has the same number on every sheet) }
    Styles: TStyleTable;
    { the formula a name stands for, for a formula on that sheet (its own name first); nil when it is none }
    function NamedFormula(sheetId: Integer; const name: string): TFormula;
    procedure ClearKeptNames;
    { a name for a constant or a calculation, as typed: references without a sheet are those of 'home'.  It takes the
      place of one of the same name; '' when done, else why not }
    function SetNamedFormula(const name, typed: string; home: TSheet): string;
    function DeleteNamedFormula(const name: string): Boolean;
    constructor Create(named: Boolean = True);
    destructor Destroy; override;
    { the entry for a sheet of another file, made when it is new; book may be a path }
    function ExternalFor(const book, sheet: string): TExternalSheet;
    function ExternalById(id: Integer): TExternalSheet;
    property ExternalCount: Integer read GetExternalCount;
    property Externals[i: Integer]: TExternalSheet read GetExternal;
    { the sheet of the other file was renamed: the formulas say so (the workbook is to be the active one) }
    procedure RenameExternal(e: TExternalSheet; const newName: string);
    { formulas entered, shown or calculated from now on read their sheet names here }
    procedure Activate;
    function IdOf(const name: string): Integer; override;
    function Between(first, last: Integer): TSheetIds; override;
  public
    { set while a file is read: Excel allows a sheet a name that reads as a cell (S2), which is not to be typed here }
    AnyName: Boolean;
    function NameOf(id: Integer): string; override;
    function FileSheet(id: Integer): string; override;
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
    { Excel tables, wherever they are }
    function FindTable(const name: string; out sheet: TSheet; out index: Integer): Boolean;
    { the cells Table1[...] means to a formula in cell (atRow, atCol) of home }
    function ResolveTable(home: TSheet; atRow, atCol: Integer; const text: string; out sheet: TSheet; out r: TRange): Boolean;
    function TablesVersion: Integer;
    { brings table and column names in step with what the sheets hold, and the formulas with them; True: something changed }
    function SyncTables: Boolean;
    { the formula of a cell as a file takes it: [@Column] with its table's name, or (asRanges) every table
      reference as the cells it means }
    function TableFormula(sheet: TSheet; cell: TCell; asRanges: Boolean): string;
    { gives a table another name, the formulas following; '' or why that name will not do }
    function RenameTable(sheet: TSheet; index: Integer; const newName: string): string;
    { turns a table back into plain cells: formulas that named it name the cells, and its colours stay with them }
    procedure ConvertTable(sheet: TSheet; index: Integer);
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
  FExternals := TList.Create;
  FNextId := 1;
  FNamed := named;
  Styles := TStyleTable.Create;
  if named then SheetDirectory := Self;
end;

procedure TWorkbook.Activate;
begin
  if FNamed then SheetDirectory := Self;
end;

destructor TExternalSheet.Destroy;
begin
  Data.Free;
  inherited Destroy;
end;

procedure CellText_(cell: TCell; data: Pointer);
begin
  TStringList(data).Add(IntToStr(cell.Row) + ':' + IntToStr(cell.Col) + '=' + cell.Raw);
end;

function TExternalSheet.SetData(NewData: TSheet): Boolean;
var
  a, b: TStringList;
begin
  Result := (Data = nil) <> (NewData = nil);
  if (Data <> nil) and (NewData <> nil) then
  begin
    a := TStringList.Create;
    b := TStringList.Create;
    try
      Data.EachCell(@CellText_, a);
      NewData.EachCell(@CellText_, b);
      a.Sort;
      b.Sort;
      Result := a.Text <> b.Text;
    finally
      a.Free;
      b.Free;
    end;
  end;
  Data.Free;
  Data := NewData;
  if Data <> nil then Data.SheetId := Id;
end;

function TWorkbook.GetExternalCount: Integer;
begin
  Result := FExternals.Count;
end;

function TWorkbook.GetExternal(i: Integer): TExternalSheet;
begin
  Result := TExternalSheet(FExternals[i]);
end;

function TWorkbook.ExternalById(id: Integer): TExternalSheet;
var
  i: Integer;
begin
  for i := 0 to FExternals.Count - 1 do
    if TExternalSheet(FExternals[i]).Id = id then exit(TExternalSheet(FExternals[i]));
  Result := nil;
end;

function TWorkbook.ExternalFor(const book, sheet: string): TExternalSheet;
var
  i: Integer;
  name, path: string;
begin
  name := ExtractFileName(StringReplace(book, '\', '/', [rfReplaceAll]));
  path := '';
  if name <> book then
  begin
    path := StringReplace(book, '\', '/', [rfReplaceAll]);
    { LibreOffice counts from the file itself, so that ../x is a neighbour of it }
    if (path <> '') and (path[1] <> '/') and (Pos(':', path) = 0) then
      if Copy(path, 1, 3) = '../' then path := ExpandFileName(IncludeTrailingPathDelimiter(BaseFile) + path)
      else path := ExpandFileName(ExtractFilePath(BaseFile) + path);
  end;
  for i := 0 to FExternals.Count - 1 do
  begin
    Result := TExternalSheet(FExternals[i]);
    if SameText(Result.Book, name) and SameText(Result.Sheet, sheet) then
    begin
      if Result.Path = '' then Result.Path := path;
      exit;
    end;
  end;
  Result := TExternalSheet.Create;
  Result.Book := name;
  Result.Path := path;
  Result.Sheet := sheet;
  Result.Id := FNextId;
  Inc(FNextId);
  FExternals.Add(Result);
end;

procedure TWorkbook.RenameExternal(e: TExternalSheet; const newName: string);
begin
  e.Sheet := newName;
  Inc(Version);
  Retext;
end;

function TWorkbook.NamedFormula(sheetId: Integer; const name: string): TFormula;
var
  i: Integer;
begin
  Result := nil;
  for i := 0 to High(KeptNames) do
    if (KeptNames[i].F <> nil) and ((KeptNames[i].Sheet = 0) or (KeptNames[i].Sheet = sheetId)) and
       SameText(KeptNames[i].Name, name) then
    begin
      Result := KeptNames[i].F;
      if KeptNames[i].Sheet <> 0 then exit;
    end;
end;

type
  { puts the sheet on every reference that names none }
  TSheetGiver = class(TRefMapper)
  public
    Id: Integer;
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    procedure Resheet(var onSheet: Integer); override;
  end;

function TSheetGiver.Applies(refSheet: Integer): Boolean;
begin
  Result := True;
end;

function TSheetGiver.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  Result := True;
end;

procedure TSheetGiver.Resheet(var onSheet: Integer);
begin
  if onSheet = 0 then onSheet := Id;
end;

function TWorkbook.SetNamedFormula(const name, typed: string; home: TSheet): string;
var
  f, g: TFormula;
  at, i: Integer;
  giver: TSheetGiver;
  taken: TRange;
  k: TKeptName;
begin
  if not IsValidName(name) then
    exit('A name has up to 64 letters, digits and underscores, starts with a letter, and is not a cell address');
  for i := 0 to Count - 1 do
    if Sheets[i].FindName(name, taken) then exit(UpperCase(name) + ' already names cells');
  { a name for a LAMBDA is called like a function, from its own calculation too }
  if SameText(Copy(typed, 1, 8), '=LAMBDA(') then NoteLambdaName(name);
  if not CompileFormula(typed, f, at) then exit('That formula cannot be read');
  giver := TSheetGiver.Create;
  try
    giver.Id := home.SheetId;
    if CompileFormula(f.MappedText(giver), g, at) then
    begin
      f.Free;
      f := g;
    end;
  finally
    giver.Free;
  end;
  k := Default(TKeptName);
  k.Name := name;
  k.F := f;
  k.Moved := True;              { the writer makes the file's text from the formula }
  i := 0;
  while (i <= High(KeptNames)) and not ((KeptNames[i].Sheet = 0) and SameText(KeptNames[i].Name, name)) do Inc(i);
  if i > High(KeptNames) then SetLength(KeptNames, i + 1)
  else KeptNames[i].F.Free;
  KeptNames[i] := k;
  Result := '';
end;

function TWorkbook.DeleteNamedFormula(const name: string): Boolean;
var
  i, j: Integer;
begin
  for i := 0 to High(KeptNames) do
    if (KeptNames[i].F <> nil) and SameText(KeptNames[i].Name, name) then
    begin
      KeptNames[i].F.Free;
      for j := i to High(KeptNames) - 1 do KeptNames[j] := KeptNames[j + 1];
      SetLength(KeptNames, Length(KeptNames) - 1);
      exit(True);
    end;
  Result := False;
end;

procedure TWorkbook.ClearKeptNames;
var
  i: Integer;
begin
  for i := 0 to High(KeptNames) do KeptNames[i].F.Free;
  KeptNames := nil;
end;

destructor TWorkbook.Destroy;
var
  i: Integer;
begin
  ClearKeptNames;
  if SheetDirectory = Self then SheetDirectory := nil;
  for i := 0 to FSheets.Count - 1 do
    if FOwned[i] then TSheet(FSheets[i]).Free;
  FSheets.Free;
  FNames.Free;
  for i := 0 to FExternals.Count - 1 do TExternalSheet(FExternals[i]).Free;
  FExternals.Free;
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

function TWorkbook.Between(first, last: Integer): TSheetIds;
var
  i, a, b: Integer;
begin
  a := -1;
  b := -1;
  for i := 0 to FSheets.Count - 1 do
  begin
    if TSheet(FSheets[i]).SheetId = first then a := i;
    if TSheet(FSheets[i]).SheetId = last then b := i;
  end;
  Result := nil;
  if (a < 0) or (b < 0) then exit;
  if a > b then begin i := a; a := b; b := i; end;
  SetLength(Result, b - a + 1);
  for i := a to b do Result[i - a] := TSheet(FSheets[i]).SheetId;
end;

function TWorkbook.IdOf(const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to FNames.Count - 1 do
    if SameText(FNames[i], name) then exit(TSheet(FSheets[i]).SheetId);
  Result := 0;
  { '[file]Sheet' is a sheet of another file }
  i := LastDelimiter(']', name);
  if (Length(name) > 3) and (name[1] = '[') and (i > 2) and (i < Length(name)) then
    Result := ExternalFor(Copy(name, 2, i - 2), Copy(name, i + 1, MaxInt)).Id;
end;

function TWorkbook.NameOf(id: Integer): string;
var
  i: Integer;
begin
  for i := 0 to FSheets.Count - 1 do
    if TSheet(FSheets[i]).SheetId = id then exit(FNames[i]);
  Result := '';
  if ExternalById(id) <> nil then
    with ExternalById(id) do Result := '[' + Book + ']' + Sheet;
end;

function TWorkbook.FileSheet(id: Integer): string;
var
  e: TExternalSheet;
  p: string;
begin
  e := ExternalById(id);
  if e = nil then exit('');
  p := e.Path;
  if p = '' then p := ExtractFilePath(BaseFile) + e.Book;
  if (p <> '') and (p[1] = '/') then p := 'file://' + p;
  p := StringReplace(p, '%', '%25', [rfReplaceAll]);
  p := StringReplace(p, ' ', '%20', [rfReplaceAll]);
  p := StringReplace(p, '#', '%23', [rfReplaceAll]);
  p := StringReplace(p, '''', '%27', [rfReplaceAll]);
  Result := '''' + p + '''#$' + e.Sheet;
  if (Pos(' ', e.Sheet) > 0) or (Pos('.', e.Sheet) > 0) or (Pos('''', e.Sheet) > 0) then
    Result := '''' + p + '''#$''' + StringReplace(e.Sheet, '''', '''''', [rfReplaceAll]) + '''';
end;

function TWorkbook.UsableName(const name: string): Boolean;
var
  i: Integer;
begin
  Result := (name <> '') and (Length(name) <= 31) and (Find(name) = nil) and (AnyName or not IsCellAddress(name));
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
  { (asked for every cell a formula reads on another sheet: straight from the list) }
  for i := 0 to FSheets.Count - 1 do
    if TSheet(FSheets.List^[i]).SheetId = id then exit(TSheet(FSheets.List^[i]));
  Result := nil;
  if ExternalById(id) <> nil then Result := ExternalById(id).Data;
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

function TWorkbook.FindTable(const name: string; out sheet: TSheet; out index: Integer): Boolean;
var
  i, k: Integer;
begin
  for i := 0 to FSheets.Count - 1 do
  begin
    sheet := TSheet(FSheets[i]);
    for k := 0 to High(sheet.Layout.Tables) do
      if SameText(sheet.Layout.Tables[k].Name, name) then
      begin
        index := k;
        exit(True);
      end;
  end;
  sheet := nil;
  index := -1;
  Result := False;
end;

function TWorkbook.ResolveTable(home: TSheet; atRow, atCol: Integer; const text: string; out sheet: TSheet; out r: TRange): Boolean;
var
  ref: TTableRef;
  k, r1, c1, r2, c2: Integer;
begin
  Result := False;
  sheet := nil;
  if not ParseTableRef(text, ref) then exit;
  if ref.Table = '' then
  begin
    { the table the formula is in }
    if home = nil then exit;
    sheet := home;
    k := home.Layout.TableAt(atRow, atCol);
    if k < 0 then exit;
  end
  else if not FindTable(ref.Table, sheet, k) then exit;
  Result := TableArea(sheet.Layout.Tables[k], ref, atRow, r1, c1, r2, c2);
  if Result then r := NormRange(r1, c1, r2, c2);
end;

function TWorkbook.TablesVersion: Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to FSheets.Count - 1 do Inc(Result, TSheet(FSheets[i]).Layout.TablesVersion);
end;

type
  { rewrites the table references of one formula after a table or some of its columns were renamed }
  TTableRenamer = class(TRefMapper)
    Table, NewTable: string;                 { the table concerned, and what it is called now }
    OldCols, NewCols: array of string;
    Inside: Boolean;                         { the formula is in that table }
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    function NameText(const name: string): string; override;
  end;

function TTableRenamer.Applies(refSheet: Integer): Boolean;
begin
  Result := False;                           { cell references stay as they are }
end;

function TTableRenamer.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  Result := True;
end;

function TTableRenamer.NameText(const name: string): string;
var
  ref: TTableRef;
  changed: Boolean;

  procedure Col(var s: string);
  var
    i: Integer;
  begin
    for i := 0 to High(OldCols) do
      if SameText(s, OldCols[i]) then
      begin
        s := NewCols[i];
        changed := True;
        exit;
      end;
  end;

begin
  Result := name;
  if not IsTableRef(name) or not ParseTableRef(name, ref) then exit;
  if (ref.Table = '') and not Inside then exit;
  if (ref.Table <> '') and not SameText(ref.Table, Table) then exit;
  changed := False;
  if (ref.Table <> '') and (ref.Table <> NewTable) and not SameText(Table, NewTable) then
  begin
    ref.Table := NewTable;
    changed := True;
  end;
  Col(ref.Col1);
  Col(ref.Col2);
  if changed then Result := TableRefText(ref, ';');
end;

type
  TTableSpeller = class(TTableRenamer)
    Book: TWorkbook;
    At: TSheet;
    Row, Col: Integer;
    AsRanges: Boolean;
    function NameText(const name: string): string; override;
  end;

function TTableSpeller.NameText(const name: string): string;
var
  ref: TTableRef;
  sh: TSheet;
  r: TRange;
  k: Integer;
begin
  Result := name;
  if not IsTableRef(name) or not ParseTableRef(name, ref) then exit;
  if AsRanges then
  begin
    if not Book.ResolveTable(At, Row, Col, name, sh, r) then exit('#REF!');
    Result := '';
    if sh <> At then
    begin
      k := Book.IndexOf(sh);
      Result := '$''' + StringReplace(Book.Names[k], '''', '''''', [rfReplaceAll]) + '''.';
    end;
    Result := Result + '$' + ColLetter(r.C1) + '$' + IntToStr(r.R1);
    if (r.R1 <> r.R2) or (r.C1 <> r.C2) then Result := Result + ':$' + ColLetter(r.C2) + '$' + IntToStr(r.R2);
  end
  else
  begin
    if ref.Table = '' then
    begin
      k := At.Layout.TableAt(Row, Col);
      if k < 0 then exit;
      ref.Table := At.Layout.Tables[k].Name;
    end;
    Result := TableRefText(ref, ';');
  end;
end;

procedure CollectFormula(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TList(data).Add(cell);
end;

type
  { the references of one table as cells; those of other tables stay }
  TTableUnmaker = class(TTableSpeller)
    function NameText(const name: string): string; override;
  end;

function TTableUnmaker.NameText(const name: string): string;
var
  ref: TTableRef;
  i: Integer;
begin
  Result := name;
  if not IsTableRef(name) or not ParseTableRef(name, ref) then exit;
  if (ref.Table = '') and not Inside then exit;
  if (ref.Table <> '') and not SameText(ref.Table, Table) then exit;
  Result := inherited NameText(name);
  { a reference to the same row goes on following its row when copied }
  if ref.Items = [tiThisRow] then
  begin
    i := Length(Result);
    while i > 1 do
    begin
      if (Result[i] = '$') and (Result[i + 1] in ['0'..'9']) then Delete(Result, i, 1);
      Dec(i);
    end;
  end;
end;

procedure TWorkbook.ConvertTable(sheet: TSheet; index: Integer);
var
  lay: TSheetLayout;
  d: TTableDef;
  m: TTableUnmaker;
  i, k, r, c, n, back, font: Integer;
  strong, changed: Boolean;
  sh: TSheet;
  cells: TList;
  cell: TCell;
  s: string;
  st: TCellStyle;
  old: TSheetDirectory;
begin
  lay := sheet.Layout;
  d := lay.Tables[index];
  old := SheetDirectory;
  SheetDirectory := Self;
  m := TTableUnmaker.Create;
  cells := TList.Create;
  try
    m.Book := Self;
    m.Table := d.Name;
    m.AsRanges := True;
    for i := 0 to FSheets.Count - 1 do
    begin
      sh := TSheet(FSheets[i]);
      cells.Clear;
      sh.EachCell(@CollectFormula, Pointer(cells));
      for k := 0 to cells.Count - 1 do
      begin
        cell := TCell(cells[k]);
        if Pos('[', cell.Raw) = 0 then continue;
        m.At := sh;
        m.Row := cell.Row;
        m.Col := cell.Col;
        m.Inside := (sh = sheet) and (lay.TableAt(cell.Row, cell.Col) = index);
        s := cell.Formula.MappedText(m);
        if s <> cell.Formula.Text then sh.Put(cell.Row, cell.Col, s);
      end;
    end;
  finally
    cells.Free;
    m.Free;
    SheetDirectory := old;
  end;
  for r := d.R1 to d.R2 do
    for c := d.C1 to d.C2 do
    begin
      TableLook(d, r, c, False, back, font, strong);
      if (back < 0) and (font < 0) and not strong then continue;
      st := lay.StyleOf(r, c);
      changed := False;
      if (back >= 0) and (st.BackColor < 0) then begin st.BackColor := back; changed := True; end;
      if (font >= 0) and (st.FontColor < 0) then begin st.FontColor := font; changed := True; end;
      if strong and not st.Bold then begin st.Bold := True; changed := True; end;
      if changed then lay.SetStyle(r, c, st);
    end;
  { rows its filter hid are shown }
  for c := 0 to High(d.Columns) do
    if d.Columns[c].Filtered or (d.Columns[c].FilterRaw <> '') then
    begin
      for r := d.R1 + Ord(d.Header) to d.R2 - Ord(d.Totals) do lay.SetRowHidden(r, False);
      break;
    end;
  n := Length(lay.Tables);
  for i := index to n - 2 do lay.Tables[i] := lay.Tables[i + 1];
  SetLength(lay.Tables, n - 1);
  Inc(lay.TablesVersion);
end;

function TWorkbook.RenameTable(sheet: TSheet; index: Integer; const newName: string): string;
var
  m: TTableRenamer;
  old: string;
  sh: TSheet;
  g: TRange;
  i, k, letters: Integer;
  upper: string;

  function Digits(const s: string): Boolean;
  var
    j: Integer;
  begin
    for j := 1 to Length(s) do
      if not (s[j] in ['0'..'9']) then exit(False);
    Result := True;
  end;

begin
  Result := '';
  old := sheet.Layout.Tables[index].Name;
  if newName = old then exit;
  if (newName = '') or (Length(newName) > 255) then exit('A table needs a name of up to 255 characters');
  if not (newName[1] in ['A'..'Z', 'a'..'z', '_', #128..#255]) then exit('A table name starts with a letter or _');
  for i := 1 to Length(newName) do
    if not (newName[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', #128..#255]) then
      exit('A table name has letters, digits, _ and . only');
  { nothing that reads as a cell: A1, XFD5, R, C, R2C3 }
  upper := UpperCase(newName);
  letters := 0;
  while (letters < Length(upper)) and (upper[letters + 1] in ['A'..'Z']) do Inc(letters);
  if ((letters in [1..3]) and (letters < Length(upper)) and Digits(Copy(upper, letters + 1, MaxInt)))
    or (upper = 'R') or (upper = 'C') then exit('That name reads as a cell address');
  if (upper[1] = 'R') and (Pos('C', upper) > 0) and Digits(Copy(upper, 2, Pos('C', upper) - 2))
    and Digits(Copy(upper, Pos('C', upper) + 1, MaxInt)) then exit('That name reads as a cell address');
  if FindTable(newName, sh, k) and ((sh <> sheet) or (k <> index)) then exit('Another table has that name');
  for i := 0 to FSheets.Count - 1 do
    if TSheet(FSheets[i]).FindName(newName, g) then exit('A named range has that name');
  m := TTableRenamer.Create;
  try
    m.Table := old;
    m.NewTable := newName;
    sheet.Layout.Tables[index].Name := newName;
    Inc(sheet.Layout.TablesVersion);
    RewriteTables(m, nil, sheet, index);
    ForgetColumnFormulas;
  finally
    m.Free;
  end;
end;

function TWorkbook.TableFormula(sheet: TSheet; cell: TCell; asRanges: Boolean): string;
var
  m: TTableSpeller;
  old: TSheetDirectory;
begin
  Result := cell.Formula.Text;
  if Pos('[', Result) = 0 then exit;
  old := SheetDirectory;
  SheetDirectory := Self;
  m := TTableSpeller.Create;
  try
    m.Book := Self;
    m.At := sheet;
    m.Row := cell.Row;
    m.Col := cell.Col;
    m.AsRanges := asRanges;
    Result := cell.Formula.MappedText(m);
  finally
    m.Free;
    SheetDirectory := old;
  end;
end;

{ the formulas of the sheets given (nil: all) rewritten by m; only is the table a formula has to be in to count as inside }
procedure TWorkbook.RewriteTables(m: TRefMapper; only: TSheet; tableSheet: TSheet; index: Integer);
var
  i, k: Integer;
  sh: TSheet;
  cells: TList;
  cell: TCell;
  s: string;
  old: TSheetDirectory;
begin
  old := SheetDirectory;
  SheetDirectory := Self;
  cells := TList.Create;
  try
    for i := 0 to FSheets.Count - 1 do
    begin
      sh := TSheet(FSheets[i]);
      if (only <> nil) and (sh <> only) then continue;
      cells.Clear;
      sh.EachCell(@CollectFormula, Pointer(cells));
      for k := 0 to cells.Count - 1 do
      begin
        cell := TCell(cells[k]);
        if Pos('[', cell.Raw) = 0 then continue;
        TTableRenamer(m).Inside := (sh = tableSheet) and (sh.Layout.TableAt(cell.Row, cell.Col) = index);
        s := cell.Formula.MappedText(m);
        if s <> cell.Formula.Text then sh.Put(cell.Row, cell.Col, s);
      end;
    end;
  finally
    cells.Free;
    SheetDirectory := old;
  end;
end;

procedure TWorkbook.ForgetColumnFormulas;
var
  i, t, c: Integer;
begin
  for i := 0 to FSheets.Count - 1 do
    with TSheet(FSheets[i]).Layout do
      for t := 0 to High(Tables) do
        for c := 0 to High(Tables[t].Columns) do
        begin
          Tables[t].Columns[c].Calculated := '';
          Tables[t].Columns[c].TotalsFormula := '';
        end;
end;

function TWorkbook.SyncTables: Boolean;
var
  i, t, c, k, n: Integer;
  sh, other: TSheet;
  taken: TStringList;
  m: TTableRenamer;
  d: TTableDef;
  cell: TCell;
  p: Char;
  text, name, old: string;

  function Used(const s: string; upto: Integer): Boolean;
  var
    j: Integer;
  begin
    for j := 0 to upto - 1 do
      if SameText(d.Columns[j].Name, s) then exit(True);
    Result := False;
  end;

begin
  Result := False;
  taken := TStringList.Create;
  m := TTableRenamer.Create;
  try
    for i := 0 to FSheets.Count - 1 do
    begin
      sh := TSheet(FSheets[i]);
      for t := 0 to High(sh.Layout.Tables) do
      begin
        d := sh.Layout.Tables[t];
        d.Columns := Copy(d.Columns);
        { a copied sheet brings tables whose names are taken: its own formulas follow the new name }
        name := d.Name;
        n := 2;
        while taken.IndexOf(UpperCase(name)) >= 0 do
        begin
          name := d.Name + '_' + IntToStr(n);
          Inc(n);
        end;
        taken.Add(UpperCase(name));
        old := d.Name;
        if name <> old then
        begin
          d.Name := name;
          sh.Layout.Tables[t] := d;
          m.Table := old;
          m.NewTable := name;
          m.OldCols := nil;
          m.NewCols := nil;
          RewriteTables(m, sh, sh, t);
          ForgetColumnFormulas;
          d := sh.Layout.Tables[t];
          d.Columns := Copy(d.Columns);
          Result := True;
          Inc(sh.Layout.TablesVersion);
        end;
        if not d.Header then continue;
        { the columns are called what their header cells say }
        SetLength(d.Columns, d.C2 - d.C1 + 1);
        m.OldCols := nil;
        m.NewCols := nil;
        k := 0;
        for c := 0 to High(d.Columns) do
        begin
          cell := sh.Find(d.R1, d.C1 + c);
          text := '';
          if cell <> nil then
            if not TextOf(cell, p, text) then
              if cell.Formula = nil then text := cell.Raw else text := d.Columns[c].Name;
          name := text;
          if name = '' then
          begin
            name := d.Columns[c].Name;
            if name = '' then name := 'Column' + IntToStr(c + 1);
          end;
          n := 2;
          old := name;
          while Used(name, c) do
          begin
            name := old + IntToStr(n);
            Inc(n);
          end;
          if (name <> text) or (cell = nil) or (cell.Formula <> nil) or not TextOf(cell, p, old) then
          begin
            { a header cell left empty or the same as another is given the name, as Excel does }
            sh.Put(d.R1, d.C1 + c, '''' + name);
            Result := True;
          end;
          if name <> d.Columns[c].Name then
          begin
            if d.Columns[c].Name <> '' then
            begin
              SetLength(m.OldCols, k + 1);
              SetLength(m.NewCols, k + 1);
              m.OldCols[k] := d.Columns[c].Name;
              m.NewCols[k] := name;
              Inc(k);
            end;
            d.Columns[c].Name := name;
            Result := True;
            Inc(sh.Layout.TablesVersion);
          end;
        end;
        sh.Layout.Tables[t] := d;
        if k > 0 then
        begin
          ForgetColumnFormulas;
          m.Table := d.Name;
          m.NewTable := d.Name;
          RewriteTables(m, nil, sh, t);
        end;
      end;
    end;
  finally
    m.Free;
    taken.Free;
  end;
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

{ Jan:Dec loses a sheet at one of its ends: the formulas name the next one in instead }
procedure TWorkbook.ShrinkSpans(sheet: TSheet);
var
  shrink: TSpanShrinker;
  i, k: Integer;
  list: TList;
  cell: TCell;
  old: TSheetDirectory;
  txt: string;
begin
  shrink := TSpanShrinker.Create;
  list := TList.Create;
  old := SheetDirectory;
  SheetDirectory := Self;
  try
    shrink.Gone := sheet.SheetId;
    SetLength(shrink.Order, FSheets.Count);
    for i := 0 to FSheets.Count - 1 do shrink.Order[i] := TSheet(FSheets[i]).SheetId;
    for i := 0 to FSheets.Count - 1 do
    begin
      if TSheet(FSheets[i]) = sheet then continue;
      list.Clear;
      TSheet(FSheets[i]).EachCell(@CollectFormulaCells, list);
      for k := 0 to list.Count - 1 do
      begin
        cell := TCell(list[k]);
        shrink.Changed := False;
        cell.Formula.CollectRefs(shrink);
        if not shrink.Changed then continue;
        txt := cell.Formula.Refresh;
        TSheet(FSheets[i]).Put(cell.Row, cell.Col, txt);
      end;
    end;
  finally
    SheetDirectory := old;
    list.Free;
    shrink.Free;
  end;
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
  ShrinkSpans(sheet);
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
