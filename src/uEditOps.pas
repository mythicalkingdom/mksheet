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

{ Structural editing of a worksheet: copy, move, insert, delete, transpose and
  convert-to-values, with the reference rewriting each one needs.  Every
  change goes through the sheet's journalled methods, so Undo covers it. }
unit uEditOps;
{$mode objfpc}{$H+}

interface

uses uWorkbook, uLimits, uSheet, uStyles, uFormula, uTable, uArray;

const
  MaxEditCells = 300000;

{ Each returns '' on success or a short message describing why it refused. }
function CopyRange(sh: TSheet; const src, dst: TRange): string;

{ The table that typing into the empty cell (r, c) makes a row longer: the one ending just above it, with no
  totals row and nothing of another table or a merge in the way; -1 when there is none }
function TableBelow(sh: TSheet; r, c: Integer): Integer;
{ makes it that row longer, before the cell is filled: the formatting of the row above comes down, and the formula
  of each column that has one in every row of the data }
procedure ExtendTable(sh: TSheet; t, typedCol: Integer);
{ the same to the right: typing beside a table, where its rows have nothing yet, adds a column }
function TableBeside(sh: TSheet; r, c: Integer): Integer;
procedure WidenTable(sh: TSheet; t: Integer);
{ puts a totals row under the table, or takes it away.  '' or why it cannot be done. }
function SetTableTotals(sh: TSheet; t: Integer; on_: Boolean): string;

{ Makes the cells of g a table called name.  Without a header row one is put in, the cells below moving down
  (g comes back as what the table covers).  '' or why it cannot be done. }
function MakeTable(sh: TSheet; var g: TRange; hasHeader: Boolean; const name: string): string;
{ what stands in the way of one, without changing anything }
function CanMakeTable(sh: TSheet; const g: TRange; hasHeader: Boolean): string;

function MoveRange(sh: TSheet; const src: TRange; toR, toC: Integer): string;
{ the same to another sheet of the workbook: formulas anywhere that named the cells follow them, the moved formulas
  go on reading what they read, and range names within the block go too.  Cells and their looks only: see uCarry for
  the rest, which takes CutMapper for the wording of rules }
function MoveBetween(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer): string;
{ after cells of sheet from were cut to another workbook: formulas of book that named them name the outside sheet
  called outside ('[file]Sheet') instead.  Returns how many formulas changed }
function RedirectOutside(book: TObject; from: TSheet; const g: TRange; const outside: string; toR, toC: Integer): Integer;
function ValuesRange(sh: TSheet; const src: TRange; toR, toC: Integer): string;
function TransposeRange(sh: TSheet; const src: TRange; toR, toC: Integer): string;
function InsertRows(sh: TSheet; at, count: Integer): string;
function InsertCols(sh: TSheet; at, count: Integer): string;
function DeleteRows(sh: TSheet; r1, r2: Integer): string;
function DeleteCols(sh: TSheet; c1, c2: Integer): string;

{ A block of cells goes in or out, those below it (down) or right of it moving along within its columns or rows.
  Refused when that would tear a merged area, a filtered list, or a block a pivot table, query or helper fills. }
function InsertCells(sh: TSheet; const g: TRange; down: Boolean): string;
function DeleteCells(sh: TSheet; const g: TRange; up: Boolean): string;

{ Rewrites the rows of g: target row i gets the contents of source row order[i]
  (an offset into g, or -1 for an empty row).  Formulas move like /Copy: their
  relative references shift with the row. }
function ReorderRows(sh: TSheet; const g: TRange; const order: array of Integer): string;

{ Copy a range of src into dst with its top left at (toR, toC).  Formulas are
  shifted like /Copy does; with asValues they are replaced by their values.
  Column widths of fully copied columns come along when copyWidths is set. }
type
  TCopyMapper = class(TRefMapper)
  public
    DR, DC: Integer;
    OwnOnly: Boolean;         { leave references that name another sheet as they are (sorting) }
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
  end;

  { cells going from one sheet to another.  From: that sheet; Block: what goes; DR, DC: how far; There: the id of the
    sheet they go to.  NewHome is where the formula being re-written will be.  OverSheet, Over: where they land, whose
    old cells are gone (0: none) }
  TCutMapper = class(TRefMapper)
  private
    FRef, FOn: Integer;
    FMoved: Boolean;
  public
    From, There, NewHome, OverSheet, DR, DC: Integer;
    Block, Over: TRange;
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    function MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean; override;
    procedure Resheet(var id: Integer); override;
  end;

  TRefsMoved = procedure(sh: TSheet; m: TRefMapper) of object;

{ told after the formulas followed cells of sh that moved, so that other workbooks can follow too }
var
  RefsMoved: TRefsMoved = nil;

{ the formulas of book that read the outside sheet extId follow the same move (book is to be the active one) }
procedure FollowExternal(book: TWorkbook; extId: Integer; m: TRefMapper);

{ a formula re-written by m; anything that is not one comes back as it was }
function RemapText(const raw: string; m: TRefMapper): string;

function CopyBetween(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer;
                     asValues, copyWidths: Boolean): string;

{ a formula as it reads dr rows and dc columns further on: its relative references move with it }
function OffsetFormula(const raw: string; dr, dc: Integer): string;

implementation

uses Classes, SysUtils, Math, uCellFmt;

type
  TSnap = record
    Exists: Boolean;
    Raw: string;
    Fmt: TCellFormat;
    Formula: TFormula;     { not owned: only valid while the source cell lives }
  end;
  TSnapArray = array of TSnap;

{ ---------------------------------------------------------------- mappers }

type
  TMoveMapper = class(TRefMapper)
  public
    Src, Dst: TRange;
    DR, DC: Integer;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
  end;

  TInsertMapper = class(TRefMapper)
  public
    IsRow: Boolean;
    At, Count: Integer;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
  end;

  { cells move along rows (IsRow) or columns, only within Lo..Hi of the other direction: at At, Count come or go }
  TBlockMapper = class(TRefMapper)
  public
    IsRow, Del: Boolean;
    Lo, Hi, At, Count: Integer;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    function MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean; override;
  end;

  TDeleteMapper = class(TRefMapper)
  public
    IsRow: Boolean;
    First, Last: Integer;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    function MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean; override;
  end;

{ copying shifts every relative reference, whichever sheet it names }
function TCopyMapper.Applies(refSheet: Integer): Boolean;
begin
  Result := not OwnOnly or inherited Applies(refSheet);
end;

function TCopyMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  if not absR then Inc(r, DR);
  if not absC then Inc(c, DC);
  Result := InBounds(r, c);
end;

function MappedRaw(const raw: string; m: TRefMapper): string; forward;

function OffsetFormula(const raw: string; dr, dc: Integer): string;
var
  m: TCopyMapper;
begin
  m := TCopyMapper.Create;
  try
    m.DR := dr;
    m.DC := dc;
    Result := MappedRaw(raw, m);
  finally
    m.Free;
  end;
end;

procedure ShiftOwnConds(sh: TSheet; m: TRefMapper); forward;
procedure ShiftOwnVals(sh: TSheet; m: TRefMapper); forward;
procedure ShiftOwnControls(sh: TSheet; m: TRefMapper); forward;
function RuleText(const v: string; m: TRefMapper): string; forward;
function BookOf(sh: TSheet): TWorkbook; forward;

{ the formulas of conditional formats and validation rules follow inserted and deleted lines, like those in cells
  (after RewriteAll) }
procedure ShiftCondFormulas(sh: TSheet; m: TRefMapper);
var
  book: TWorkbook;
  i, home: Integer;
begin
  home := m.Home;
  book := BookOf(sh);
  if book <> nil then
    for i := 0 to book.Count - 1 do
      if book[i] <> sh then
      begin
        m.Home := book[i].SheetId;
        ShiftOwnConds(book[i], m);
        ShiftOwnVals(book[i], m);
        ShiftOwnControls(book[i], m);
      end;
  m.Home := home;
  ShiftOwnConds(sh, m);
  ShiftOwnVals(sh, m);
  ShiftOwnControls(sh, m);
end;

{ is a rule's text, written without =, a cell or a block, perhaps of another sheet: D5, $D$5:$D$9, Lists.A1:A4, A:A }
function RefLike(const s: string): Boolean;

  function Corner(t: string; out letters, digits: Boolean): Boolean;
  var
    i, n: Integer;
  begin
    i := Length(t);
    while (i > 0) and not (t[i] in ['.', '!']) do Dec(i);
    if i = 1 then exit(False);
    Delete(t, 1, i);
    i := 1;
    if (i <= Length(t)) and (t[i] = '$') then Inc(i);
    n := 0;
    while (i <= Length(t)) and (t[i] in ['A'..'Z', 'a'..'z']) do begin Inc(i); Inc(n); end;
    letters := n > 0;
    if n > 3 then exit(False);
    if (i <= Length(t)) and (t[i] = '$') then Inc(i);
    n := 0;
    while (i <= Length(t)) and (t[i] in ['0'..'9']) do begin Inc(i); Inc(n); end;
    digits := n > 0;
    Result := (i > Length(t)) and (letters or digits);
  end;

var
  p, i: Integer;
  quoted, l1, d1, l2, d2: Boolean;
begin
  p := 0;
  quoted := False;
  for i := 1 to Length(s) do
    if s[i] = '''' then quoted := not quoted
    else if not quoted and (s[i] = ',') then exit(False)
    else if not quoted and (s[i] = ':') then
    begin
      if p > 0 then exit(False);
      p := i;
    end;
  if p = 0 then exit(Corner(s, l1, d1) and l1 and d1);
  Result := Corner(Copy(s, 1, p - 1), l1, d1) and Corner(Copy(s, p + 1, MaxInt), l2, d2) and (l1 = l2) and (d1 = d2);
end;

{ a value of a rule rewritten: a formula, or a reference written without =; anything else (a number, a date, a list
  of words) is left as it is }
function RuleText(const v: string; m: TRefMapper): string;
begin
  Result := v;
  if v = '' then exit;
  if v[1] = '=' then exit(MappedRaw(v, m));
  if not RefLike(v) then exit;
  Result := MappedRaw('=' + v, m);
  if Copy(Result, 1, 1) = '=' then Delete(Result, 1, 1);
end;

{ the linked cells and list cells of form controls follow too }
procedure ShiftOwnControls(sh: TSheet; m: TRefMapper);
var
  list: TFormButtonArray;
  i: Integer;
  a, b: string;
  changed: Boolean;
begin
  list := sh.Layout.ButtonList;
  changed := False;
  for i := 0 to High(list) do
  begin
    a := RuleText(list[i].Link, m);
    b := RuleText(list[i].Source, m);
    changed := changed or (a <> list[i].Link) or (b <> list[i].Source);
    list[i].Link := a;
    list[i].Source := b;
  end;
  if changed then sh.Layout.SetButtonList(list);
end;

procedure ShiftOwnVals(sh: TSheet; m: TRefMapper);
var
  i: Integer;
  v: TValRule;
  a, b: string;
begin
  for i := 0 to sh.Layout.ValCount - 1 do
  begin
    v := sh.Layout.Val(i);
    a := RuleText(v.V1, m);
    b := RuleText(v.V2, m);
    if (a = v.V1) and (b = v.V2) then continue;
    v.V1 := a;
    v.V2 := b;
    sh.Layout.SetVal(i, v);
  end;
end;

procedure ShiftOwnConds(sh: TSheet; m: TRefMapper);
var
  i: Integer;
  q: TCondRule;
begin
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    if q.Op = 13 then
    begin
      if q.V1 = '' then continue;
      if q.V1[1] <> '=' then q.V1 := '=' + q.V1;
      q.V1 := MappedRaw(q.V1, m);
    end
    else
    begin
      { a condition that compares with a cell, such as "greater than $D$1" }
      q.V1 := RuleText(q.V1, m);
      q.V2 := RuleText(q.V2, m);
    end;
    sh.Layout.SetCond(i, q);
  end;
end;

function InRect(const g: TRange; r, c: Integer): Boolean;
begin
  Result := (r >= g.R1) and (r <= g.R2) and (c >= g.C1) and (c <= g.C2);
end;

{ References into the moved block follow it; references to cells the move
  overwrote (and that were not themselves moved) become ERR. }
function TMoveMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  Result := True;
  if InRect(Src, r, c) then
  begin
    Inc(r, DR);
    Inc(c, DC);
  end
  else if InRect(Dst, r, c) then
    Result := False;
end;

function TInsertMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  if IsRow then
  begin
    if r >= At then Inc(r, Count);
  end
  else if c >= At then Inc(c, Count);
  Result := InBounds(r, c);
end;

function TDeleteMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
var
  v: ^Integer;
begin
  if IsRow then v := @r else v := @c;
  Result := True;
  if (v^ >= First) and (v^ <= Last) then
    Result := False
  else if v^ > Last then
    Dec(v^, Last - First + 1);
end;

{ A range shrinks around deleted cells; it is only lost if all of it goes. }
function TDeleteMapper.MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean;
var
  a, b, n: Integer;
begin
  if IsRow then begin a := r1; b := r2; end else begin a := c1; b := c2; end;
  n := Last - First + 1;
  if (a >= First) and (b <= Last) then exit(False);        { wholly deleted }
  if a > Last then Dec(a, n)
  else if a >= First then a := First;                       { start was inside: first survivor }
  if b > Last then Dec(b, n)
  else if b >= First then b := First - 1;                   { end was inside: last survivor }
  if IsRow then begin r1 := a; r2 := b; end else begin c1 := a; c2 := b; end;
  Result := a <= b;
end;

{ ---------------------------------------------------------------- helpers }

procedure Snapshot(sh: TSheet; const g: TRange; out snap: TSnapArray);
var
  r, c, i, w: Integer;
  cell: TCell;
begin
  w := g.C2 - g.C1 + 1;
  SetLength(snap, (g.R2 - g.R1 + 1) * w);
  i := 0;
  for r := g.R1 to g.R2 do
    for c := g.C1 to g.C2 do
    begin
      cell := sh.Find(r, c);
      snap[i].Exists := cell <> nil;
      snap[i].Formula := nil;
      if cell <> nil then
      begin
        snap[i].Raw := cell.Raw;
        snap[i].Fmt := cell.Fmt;
        { the formula object dies with a removed cell, so keep only its text }
      end
      else
        snap[i].Raw := '';
      Inc(i);
    end;
end;

procedure Store(sh: TSheet; r, c: Integer; const s: TSnap; const raw: string);
var
  cell: TCell;
begin
  if not s.Exists then
  begin
    sh.Remove(r, c);
    exit;
  end;
  cell := sh.Put(r, c, raw);
  cell.Fmt := s.Fmt;
end;

function SizeOf(const g: TRange): Int64;
begin
  Result := Int64(g.R2 - g.R1 + 1) * (g.C2 - g.C1 + 1);
end;

{ text of a snapshot's formula after mapping, or the raw text when it is not one }
function MappedRaw(const raw: string; m: TRefMapper): string;
var
  f: TFormula;
  pos: Integer;
  d: Double;
begin
  Result := raw;
  if (raw = '') or not FormulaStart(raw[1]) or IsNumberLiteral(raw, d) then exit;
  if CompileFormula(raw, f, pos) then
  begin
    Result := f.MappedText(m);
    f.Free;
  end;
end;

{ Re-map every formula in the sheet (and the range names) with m. }
type
  TRewriteCtx = record
    List: TList;
  end;
  PRewriteCtx = ^TRewriteCtx;

procedure CollectFormulas(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then PRewriteCtx(data)^.List.Add(cell);
end;

procedure RewriteCells(sh: TSheet; m: TRefMapper);
var
  ctx: TRewriteCtx;
  cells: TList;
  i: Integer;
  cell: TCell;
  fresh: string;
  rows, cols: TList;
  r, c: Integer;
  txt: TStringList;
begin
  cells := TList.Create;
  txt := TStringList.Create;
  rows := TList.Create;
  cols := TList.Create;
  try
    ctx.List := cells;
    sh.EachCell(@CollectFormulas, @ctx);
    { work out every new text first: Put replaces the formula objects }
    for i := 0 to cells.Count - 1 do
    begin
      cell := TCell(cells[i]);
      txt.Add(cell.Formula.MappedText(m));
      rows.Add(Pointer(PtrInt(cell.Row)));
      cols.Add(Pointer(PtrInt(cell.Col)));
    end;
    for i := 0 to cells.Count - 1 do
    begin
      r := PtrInt(rows[i]);
      c := PtrInt(cols[i]);
      cell := sh.Find(r, c);
      if (cell <> nil) and (cell.Raw <> txt[i]) then
      begin
        fresh := txt[i];
        sh.Put(r, c, fresh);
      end;
    end;
  finally
    cols.Free;
    rows.Free;
    txt.Free;
    cells.Free;
  end;
end;

{ the book that holds the sheet, or nil (declared above) }
function BookOf(sh: TSheet): TWorkbook;
begin
  Result := nil;
  if (SheetDirectory is TWorkbook) and (TWorkbook(SheetDirectory).IndexOf(sh) >= 0) then Result := TWorkbook(SheetDirectory);
end;

{ the formulas that names stand for follow inserted and deleted lines too }
procedure MoveNamedFormulas(book: TWorkbook; sh: TSheet; m: TRefMapper);
var
  i, home, at: Integer;
  text: string;
  f: TFormula;
  moved: Boolean;
begin
  home := m.Home;
  m.Home := 0;                      { their references all name a sheet }
  moved := False;
  for i := 0 to High(book.KeptNames) do
  begin
    if book.KeptNames[i].F = nil then continue;
    text := book.KeptNames[i].F.MappedText(m);
    if text = book.KeptNames[i].F.Text then continue;
    if not CompileFormula(text, f, at) then continue;
    book.KeptNames[i].F.Free;
    book.KeptNames[i].F := f;
    book.KeptNames[i].Moved := True;
    moved := True;
  end;
  { so that what uses them is looked at afresh }
  if moved then Inc(sh.NamesVersion);
  m.Home := home;
end;

{ every formula that refers to cells of sh, on it or on another sheet of its book, and sh's range names.  Leaves m
  set for formulas of sh itself. }
procedure RewriteAll(sh: TSheet; m: TRefMapper);
var
  book: TWorkbook;
  i: Integer;
begin
  book := BookOf(sh);
  m.Sheet := 0;
  m.Home := 0;
  if book <> nil then
  begin
    m.Sheet := sh.SheetId;
    for i := 0 to book.Count - 1 do
      if book[i] <> sh then
      begin
        m.Home := book[i].SheetId;
        RewriteCells(book[i], m);
      end;
    m.Home := sh.SheetId;
  end;
  RewriteCells(sh, m);
  sh.RemapNames(m);
  if book <> nil then MoveNamedFormulas(book, sh, m);
  if (book <> nil) and Assigned(RefsMoved) then RefsMoved(sh, m);
end;

procedure FollowExternal(book: TWorkbook; extId: Integer; m: TRefMapper);
var
  i, sheet, home: Integer;
begin
  sheet := m.Sheet;
  home := m.Home;
  m.Sheet := extId;
  for i := 0 to book.Count - 1 do
  begin
    m.Home := book[i].SheetId;
    RewriteCells(book[i], m);
  end;
  m.Sheet := sheet;
  m.Home := home;
end;

{ ---------------------------------------------------------------- cut to another sheet }

function TCutMapper.Applies(refSheet: Integer): Boolean;
begin
  FRef := refSheet;
  Result := True;
end;

function TCutMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
var
  r2, c2: Integer;
begin
  r2 := r;
  c2 := c;
  Result := MapRange(r, c, r2, c2, absR, absC, absR, absC);
end;

function TCutMapper.MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean;

  function Inside(const g: TRange): Boolean;
  begin
    Result := (r1 >= g.R1) and (c1 >= g.C1) and (r2 <= g.R2) and (c2 <= g.C2);
  end;

begin
  Result := True;
  if FRef = 0 then FOn := Home else FOn := FRef;
  FMoved := (FOn = From) and Inside(Block);
  if FMoved then
  begin
    Inc(r1, DR); Inc(r2, DR);
    Inc(c1, DC); Inc(c2, DC);
    FOn := There;
  end
  else if (OverSheet <> 0) and (FOn = OverSheet) and Inside(Over) then
    Result := False;
end;

procedure TCutMapper.Resheet(var id: Integer);
begin
  if FOn <> NewHome then id := FOn
  else if FMoved then id := 0;       { (else it says the id or not as it did) }
end;

function RemapText(const raw: string; m: TRefMapper): string;
begin
  Result := raw;
  if (raw <> '') and (raw[1] = '=') then Result := MappedRaw(raw, m);
end;

procedure CollectForCut(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TList(data).Add(cell);
end;

{ the formulas of one sheet }
procedure CutRewrite(sh: TSheet; m: TCutMapper; var changed: Integer);
var
  cells: TList;
  k: Integer;
  cell: TCell;
  s: string;
  f: TCellFormat;
begin
  m.Home := sh.SheetId;
  m.NewHome := sh.SheetId;
  cells := TList.Create;
  try
    sh.EachCell(@CollectForCut, Pointer(cells));
    for k := 0 to cells.Count - 1 do
    begin
      cell := TCell(cells[k]);
      s := cell.Formula.MappedText(m);
      if s = cell.Formula.Text then continue;
      f := cell.Fmt;
      sh.Put(cell.Row, cell.Col, s).Fmt := f;
      Inc(changed);
    end;
  finally
    cells.Free;
  end;
end;

{ and the wording of its rules that stay where they are }
procedure CutRules(sh: TSheet; m: TCutMapper);
var
  i: Integer;
  q: TCondRule;
  g: TRange;
  v: TValRule;
begin
  m.Home := sh.SheetId;
  m.NewHome := sh.SheetId;
  for i := 0 to sh.Layout.ValCount - 1 do
  begin
    v := sh.Layout.Val(i);
    g := NormRange(v.R1, v.C1, v.R2, v.C2);
    if (sh.SheetId = m.From) and (g.R1 <= m.Block.R2) and (g.R2 >= m.Block.R1) and (g.C1 <= m.Block.C2) and (g.C2 >= m.Block.C1) then
      continue;
    v.V1 := RuleText(v.V1, m);
    v.V2 := RuleText(v.V2, m);
    sh.Layout.SetVal(i, v);
  end;
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    g := NormRange(q.R1, q.C1, q.R2, q.C2);
    { those that go along are re-worded as they are carried; those written over go }
    if (sh.SheetId = m.From) and (g.R1 <= m.Block.R2) and (g.R2 >= m.Block.R1) and (g.C1 <= m.Block.C2) and (g.C2 >= m.Block.C1) then
      continue;
    if (sh.SheetId = m.OverSheet) and (g.R1 >= m.Over.R1) and (g.R2 <= m.Over.R2) and (g.C1 >= m.Over.C1) and (g.C2 <= m.Over.C2) then
      continue;
    q.V1 := RuleText(q.V1, m);
    q.V2 := RuleText(q.V2, m);
    sh.Layout.SetCond(i, q);
  end;
end;

function MoveBetween(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer): string;
var
  book: TWorkbook;
  m: TCutMapper;
  old: TSheetDirectory;
  h, w, i, j, k, changed: Integer;
  raws: array of string;
  fmts: array of TCellFormat;
  sty: array of Word;
  has: array of Boolean;
  cell: TCell;
  names: TStringList;
  r: TRange;
begin
  Result := '';
  h := g.R2 - g.R1 + 1;
  w := g.C2 - g.C1 + 1;
  book := BookOf(src);
  if (book = nil) or (BookOf(dst) <> book) then exit('Cannot move there');
  if (toR + h - 1 > MaxRow) or (toC + w - 1 > MaxCol) then exit('Cannot move there: it would leave the worksheet');
  if Int64(h) * w > MaxEditCells then exit('Range too large for this version');
  old := SheetDirectory;
  SheetDirectory := book;
  m := TCutMapper.Create;
  try
    m.From := src.SheetId;
    m.There := dst.SheetId;
    m.Block := g;
    m.DR := toR - g.R1;
    m.DC := toC - g.C1;
    m.OverSheet := dst.SheetId;
    m.Over := NormRange(toR, toC, toR + h - 1, toC + w - 1);
    SetLength(raws, h * w);
    SetLength(fmts, h * w);
    SetLength(sty, h * w);
    SetLength(has, h * w);
    { read, with the formulas worded for the sheet they go to }
    m.Home := src.SheetId;
    m.NewHome := dst.SheetId;
    for i := 0 to h - 1 do
      for j := 0 to w - 1 do
      begin
        k := i * w + j;
        sty[k] := src.Layout.StyleIndex(g.R1 + i, g.C1 + j);
        cell := src.Find(g.R1 + i, g.C1 + j);
        has[k] := cell <> nil;
        if cell = nil then continue;
        fmts[k] := cell.Fmt;
        raws[k] := cell.Raw;
        if cell.Formula <> nil then raws[k] := cell.Formula.MappedText(m);
      end;
    for i := 0 to h - 1 do
      for j := 0 to w - 1 do
      begin
        src.Remove(g.R1 + i, g.C1 + j);
        src.Layout.SetStyleIndex(g.R1 + i, g.C1 + j, 0);
        dst.Remove(toR + i, toC + j);
      end;
    changed := 0;
    for i := 0 to book.Count - 1 do
    begin
      CutRewrite(book[i], m, changed);
      CutRules(book[i], m);
    end;
    for i := 0 to h - 1 do
      for j := 0 to w - 1 do
      begin
        k := i * w + j;
        if has[k] then dst.Put(toR + i, toC + j, raws[k]).Fmt := fmts[k];
        dst.Layout.SetStyleIndex(toR + i, toC + j, sty[k]);
      end;
    names := TStringList.Create;
    try
      src.NameList(names);
      for i := 0 to names.Count - 1 do
        if src.FindName(names[i], r) and (r.R1 >= g.R1) and (r.R2 <= g.R2) and (r.C1 >= g.C1) and (r.C2 <= g.C2) then
        begin
          src.DeleteName(names[i]);
          dst.SetName(names[i], NormRange(r.R1 + m.DR, r.C1 + m.DC, r.R2 + m.DR, r.C2 + m.DC));
        end;
    finally
      names.Free;
    end;
  finally
    m.Free;
    SheetDirectory := old;
  end;
end;

function RedirectOutside(book: TObject; from: TSheet; const g: TRange; const outside: string; toR, toC: Integer): Integer;
var
  b: TWorkbook;
  m: TCutMapper;
  old: TSheetDirectory;
  i: Integer;
begin
  Result := 0;
  b := TWorkbook(book);
  old := SheetDirectory;
  SheetDirectory := b;
  m := TCutMapper.Create;
  try
    m.From := from.SheetId;
    m.Block := g;
    m.DR := toR - g.R1;
    m.DC := toC - g.C1;
    m.There := b.IdOf(outside);
    if m.There = 0 then exit;
    for i := 0 to b.Count - 1 do CutRewrite(b[i], m, Result);
  finally
    m.Free;
    SheetDirectory := old;
  end;
end;

{ ---------------------------------------------------------------- between sheets }

function CopyBetween(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer;
                     asValues, copyWidths: Boolean): string;
var
  r, c, nr, nc: Integer;
  cell: TCell;
  m: TCopyMapper;
  raw: string;
  d: Double;
  p: Char;
  t: string;
begin
  Result := '';
  if (toR + (g.R2 - g.R1) > MaxRow) or (toC + (g.C2 - g.C1) > MaxCol) then
    exit('Cannot copy there: it would leave the worksheet');
  if SizeOf(g) > MaxEditCells then exit('Range too large for this version');
  m := TCopyMapper.Create;
  try
    m.DR := toR - g.R1;
    m.DC := toC - g.C1;
    for r := g.R1 to g.R2 do
      for c := g.C1 to g.C2 do
      begin
        cell := src.Find(r, c);
        nr := toR + (r - g.R1);
        nc := toC + (c - g.C1);
        if cell = nil then
        begin
          dst.Remove(nr, nc);
          continue;
        end;
        raw := cell.Raw;
        if cell.Formula <> nil then
        begin
          if asValues then
          begin
            if CellNumber(cell, d) then raw := NumToRaw(d)
            else if TextOf(cell, p, t) then raw := '''' + t
            else raw := '';
          end
          else
            raw := MappedRaw(raw, m);
        end;
        dst.Put(nr, nc, raw).Fmt := cell.Fmt;
      end;
    if copyWidths then
      for c := g.C1 to g.C2 do
        if src.ColWidthIsSet(c) then dst.SetColWidth(toC + (c - g.C1), src.ColWidthSetting(c));
  finally
    m.Free;
  end;
end;

{ ---------------------------------------------------------------- reorder rows }

function ReorderRows(sh: TSheet; const g: TRange; const order: array of Integer): string;
var
  snap: TSnapArray;
  m: TCopyMapper;
  i, j, w, s: Integer;
  raw: string;
  sty: array of Word;
begin
  Result := '';
  w := g.C2 - g.C1 + 1;
  if Length(order) <> g.R2 - g.R1 + 1 then exit('Internal error: bad row order');
  if Int64(Length(order)) * w > MaxEditCells then exit('Range too large for this version');
  Snapshot(sh, g, snap);
  if sh.Layout.StyleCount > 0 then
  begin
    SetLength(sty, Length(order) * w);
    for i := 0 to High(order) do
      for j := 0 to w - 1 do
        if order[i] >= 0 then sty[i * w + j] := sh.Layout.StyleIndex(g.R1 + order[i], g.C1 + j) else sty[i * w + j] := 0;
    for i := 0 to High(order) do
      for j := 0 to w - 1 do sh.Layout.SetStyleIndex(g.R1 + i, g.C1 + j, sty[i * w + j]);
  end;
  m := TCopyMapper.Create;
  try
    m.OwnOnly := True;
    m.DC := 0;
    for i := 0 to High(order) do
    begin
      s := order[i];
      m.DR := i - s;
      for j := 0 to w - 1 do
      begin
        if (s < 0) or not snap[s * w + j].Exists then
        begin
          sh.Remove(g.R1 + i, g.C1 + j);
          continue;
        end;
        raw := MappedRaw(snap[s * w + j].Raw, m);
        Store(sh, g.R1 + i, g.C1 + j, snap[s * w + j], raw);
      end;
    end;
  finally
    m.Free;
  end;
end;

{ ---------------------------------------------------------------- copy }

function TableBelow(sh: TSheet; r, c: Integer): Integer;
var
  t, col: Integer;
  cell: TCell;
  m: TMerge;
begin
  Result := -1;
  cell := sh.Find(r, c);
  if (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) then exit;
  if sh.Layout.TableAt(r, c) >= 0 then exit;
  for t := 0 to High(sh.Layout.Tables) do
    with sh.Layout.Tables[t] do
      if (not Totals) and (R2 = r - 1) and (c >= C1) and (c <= C2) then
      begin
        for col := C1 to C2 do
          if (sh.Layout.TableAt(r, col) >= 0) or sh.Layout.MergeAt(r, col, m) then exit;
        exit(t);
      end;
end;

procedure ExtendTable(sh: TSheet; t, typedCol: Integer);
var
  def: TTableDef;
  lay: TSheetLayout;
  c, r, first, last: Integer;
  cell, own: TCell;
  everyRow: Boolean;
begin
  lay := sh.Layout;
  def := lay.Tables[t];
  lay.Tables[t].R2 := def.R2 + 1;
  Inc(lay.TablesVersion);
  first := def.R1 + Ord(def.Header);
  last := def.R2;
  if last < first then exit;           { no rows yet: nothing to take after }
  for c := def.C1 to def.C2 do
  begin
    everyRow := c <> typedCol;
    r := first;
    while everyRow and (r <= last) do
    begin
      cell := sh.Find(r, c);
      everyRow := (cell <> nil) and (cell.Formula <> nil);
      Inc(r);
    end;
    own := sh.Find(last + 1, c);
    if everyRow and ((own = nil) or ((own.Formula = nil) and (own.Raw = ''))) then
      CopyRange(sh, NormRange(last, c, last, c), NormRange(last + 1, c, last + 1, c))
    else if (lay.StyleIndex(last + 1, c) = 0) and (lay.StyleIndex(last, c) <> 0) then
      lay.SetStyle(last + 1, c, lay.StyleOf(last, c));
  end;
end;

function TableBeside(sh: TSheet; r, c: Integer): Integer;
var
  t, row: Integer;
  cell: TCell;
  m: TMerge;
begin
  Result := -1;
  if sh.Layout.TableAt(r, c) >= 0 then exit;
  for t := 0 to High(sh.Layout.Tables) do
    with sh.Layout.Tables[t] do
      if (C2 = c - 1) and (r >= R1) and (r <= R2 - Ord(Totals)) then
      begin
        for row := R1 to R2 do
        begin
          cell := sh.Find(row, c);
          if (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) then exit;
          if (sh.Layout.TableAt(row, c) >= 0) or sh.Layout.MergeAt(row, c, m) then exit;
        end;
        exit(t);
      end;
end;

procedure WidenTable(sh: TSheet; t: Integer);
var
  lay: TSheetLayout;
  cols: array of TTableColumn;
  n: Integer;
begin
  lay := sh.Layout;
  n := Length(lay.Tables[t].Columns);
  cols := Copy(lay.Tables[t].Columns);
  SetLength(cols, n + 1);
  cols[n] := Default(TTableColumn);      { (named from its header cell by the workbook) }
  lay.Tables[t].Columns := cols;
  Inc(lay.Tables[t].C2);
  Inc(lay.TablesVersion);
end;

function SetTableTotals(sh: TSheet; t: Integer; on_: Boolean): string;
var
  lay: TSheetLayout;
  d: TTableDef;
  r, c, i: Integer;
  cell: TCell;
  m: TMerge;
  free, numbers: Boolean;
  v: Double;
  ref: TTableRef;
  code: string;
begin
  Result := '';
  lay := sh.Layout;
  d := lay.Tables[t];
  if d.Totals = on_ then exit;
  if not on_ then
  begin
    for c := d.C1 to d.C2 do
    begin
      sh.Put(d.R2, c, '');
      if lay.StyleIndex(d.R2, c) <> 0 then lay.SetStyle(d.R2, c, DefaultCellStyle);
    end;
    lay.Tables[t].Totals := False;
    Dec(lay.Tables[t].R2);
    Inc(lay.TablesVersion);
    exit;
  end;
  r := d.R2 + 1;
  if r > MaxRow then exit('There is no room below for a totals row');
  free := True;
  for c := d.C1 to d.C2 do
  begin
    cell := sh.Find(r, c);
    if (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) then free := False;
    if (lay.TableAt(r, c) >= 0) or lay.MergeAt(r, c, m) then free := False;
  end;
  if not free then
  begin
    Result := InsertCells(sh, NormRange(r, d.C1, r, d.C2), True);
    if Result <> '' then exit;
  end;
  lay.Tables[t].Totals := True;
  lay.Tables[t].R2 := r;
  Inc(lay.TablesVersion);
  { as Excel does: a word at the left, and the last column added up, or counted when it is not all numbers }
  if d.C2 > d.C1 then sh.Put(r, d.C1, '''Total');
  numbers := True;
  for i := d.R1 + Ord(d.Header) to d.R2 do
  begin
    cell := sh.Find(i, d.C2);
    if cell = nil then continue;
    if cell.Formula <> nil then numbers := numbers and (cell.Val.Kind = vkNum)
    else if cell.Raw <> '' then numbers := numbers and IsNumberLiteral(cell.Raw, v);
  end;
  if numbers then code := '109' else code := '103';
  ref := Default(TTableRef);
  ref.Table := d.Name;
  ref.Col1 := d.Columns[d.C2 - d.C1].Name;
  sh.Put(r, d.C2, '=SUBTOTAL(' + code + ';' + TableRefText(ref, ';') + ')');
  if (d.R2 > d.R1) and (lay.StyleIndex(d.R2, d.C2) <> 0) then lay.SetStyle(r, d.C2, lay.StyleOf(d.R2, d.C2));
end;

function CanMakeTable(sh: TSheet; const g: TRange; hasHeader: Boolean): string;
var
  lay: TSheetLayout;
  area: TRange;
  i, r, c: Integer;
  m: TMerge;
  a: TArrayPlace;

  function Over(r1, c1, rows, cols: Integer): Boolean;
  begin
    Result := (rows > 0) and (cols > 0) and (r1 <= area.R2) and (r1 + rows - 1 >= area.R1)
      and (c1 <= area.C2) and (c1 + cols - 1 >= area.C1);
  end;

begin
  Result := '';
  lay := sh.Layout;
  { a row of names with nothing below gets one empty row to hold data }
  area := g;
  if (not hasHeader) or (area.R1 = area.R2) then Inc(area.R2);
  if area.R2 > MaxRow then exit('There is no room below for the table');
  for i := 0 to High(lay.Tables) do
    with lay.Tables[i] do
      if Over(R1, C1, R2 - R1 + 1, C2 - C1 + 1) then exit('That overlaps another table');
  for i := 0 to lay.MergeCount - 1 do
  begin
    m := lay.Merge(i);
    if Over(m.R1, m.C1, m.R2 - m.R1 + 1, m.C2 - m.C1 + 1) then exit('A table cannot hold merged cells');
  end;
  for i := 0 to High(lay.Pivots) do
    if Over(lay.Pivots[i].R, lay.Pivots[i].C, lay.Pivots[i].Rows, lay.Pivots[i].Cols) then exit('That overlaps a pivot table');
  for i := 0 to lay.QueryCount - 1 do
    if Over(lay.Query(i).R, lay.Query(i).C, Max(1, lay.Query(i).Rows), Max(1, lay.Query(i).Cols)) then
      exit('That overlaps the rows of a database query');
  for i := 0 to lay.RunCount - 1 do
    if Over(lay.HelperRun(i).R, lay.HelperRun(i).C, lay.HelperRun(i).Rows, lay.HelperRun(i).Cols) then
      exit('That overlaps what a helper filled');
  for r := g.R1 to g.R2 do
    for c := g.C1 to g.C2 do
      if ArrayOf(sh.Find(r, c), a) then exit('A table cannot hold array formulas');
end;

function MakeTable(sh: TSheet; var g: TRange; hasHeader: Boolean; const name: string): string;
var
  lay: TSheetLayout;
  area: TRange;
  d: TTableDef;
  r, c, n: Integer;

  function Over(r1, c1, rows, cols: Integer): Boolean;
  begin
    Result := (rows > 0) and (cols > 0) and (r1 <= area.R2) and (r1 + rows - 1 >= area.R1)
      and (c1 <= area.C2) and (c1 + cols - 1 >= area.C1);
  end;

begin
  Result := CanMakeTable(sh, g, hasHeader);
  if Result <> '' then exit;
  lay := sh.Layout;
  area := g;
  if (not hasHeader) or (area.R1 = area.R2) then Inc(area.R2);
  { the sheet's one AutoFilter gives way to the table's own buttons }
  if lay.AutoOn and Over(lay.AutoR1, lay.AutoC1, lay.AutoR2 - lay.AutoR1 + 1, lay.AutoC2 - lay.AutoC1 + 1) then
  begin
    for r := lay.AutoR1 + 1 to lay.AutoR2 do lay.SetRowHidden(r, False);
    lay.AutoR1 := 0;
    SetLength(lay.AutoCols, 0);
    SetLength(lay.AutoVals, 0);
  end;
  if not hasHeader then
  begin
    Result := InsertCells(sh, NormRange(g.R1, g.C1, g.R1, g.C2), True);
    if Result <> '' then exit;
    for c := g.C1 to g.C2 do sh.Put(g.R1, c, '''Column' + IntToStr(c - g.C1 + 1));
  end;
  g := area;
  d := Default(TTableDef);
  d.Name := name;
  d.R1 := g.R1; d.C1 := g.C1; d.R2 := g.R2; d.C2 := g.C2;
  d.Header := True;
  d.Filter := True;
  d.Style := 'TableStyleMedium2';
  d.RowStripes := True;
  SetLength(d.Columns, g.C2 - g.C1 + 1);      { (named from the header cells by the workbook) }
  n := Length(lay.Tables);
  SetLength(lay.Tables, n + 1);
  lay.Tables[n] := d;
  Inc(lay.TablesVersion);
end;

{ cells a formula spilled into, copied without that formula, are copied as what they show }
procedure SpillAsValues(sh: TSheet; const g: TRange; var snap: TSnapArray);
var
  r, c, i: Integer;
  cell: TCell;
  a: TArrayPlace;
begin
  i := -1;
  for r := g.R1 to g.R2 do
    for c := g.C1 to g.C2 do
    begin
      Inc(i);
      cell := sh.Find(r, c);
      if not ArrayOf(cell, a) or not a.Spill or ((r - a.Row >= g.R1) and (c - a.Col >= g.C1)) then continue;
      snap[i].Raw := ValueRaw(cell.Val);
      snap[i].Formula := nil;
    end;
end;

function CopyRange(sh: TSheet; const src, dst: TRange): string;
var
  h, w, tr, tc, i, j, k, nr, nc, rowsT, colsT: Integer;
  snap: TSnapArray;
  m: TCopyMapper;
  targetsR, targetsC: array of Integer;
  nT, t: Integer;
  texts: array of string;
  sty: array of Word;
begin
  Result := '';
  h := src.R2 - src.R1 + 1;
  w := src.C2 - src.C1 + 1;
  rowsT := dst.R2 - dst.R1 + 1;
  colsT := dst.C2 - dst.C1 + 1;
  { where copies go: every cell for a single-cell source, along the target
    for a single row or column source, otherwise just the top left }
  nT := 0;
  SetLength(targetsR, 0);
  SetLength(targetsC, 0);
  if (h = 1) and (w = 1) then
    { one cell fills the whole target }
  else if h = 1 then
    colsT := 1                       { a row is repeated down the target }
  else if w = 1 then
    rowsT := 1                       { a column is repeated across the target }
  else
  begin
    rowsT := 1;                      { a block: only the target's top left counts }
    colsT := 1;
  end;
  if Int64(rowsT) * colsT * h * w > MaxEditCells then exit('Range too large for this version');
  SetLength(targetsR, rowsT * colsT);
  SetLength(targetsC, rowsT * colsT);
  for i := 0 to rowsT - 1 do
    for j := 0 to colsT - 1 do
    begin
      targetsR[nT] := dst.R1 + i * h;
      targetsC[nT] := dst.C1 + j * w;
      Inc(nT);
    end;

  Snapshot(sh, src, snap);
  SpillAsValues(sh, src, snap);
  m := TCopyMapper.Create;
  try
    { compute everything before writing: the target may overlap the source }
    SetLength(texts, nT * h * w);
    k := 0;
    for t := 0 to nT - 1 do
    begin
      m.DR := targetsR[t] - src.R1;
      m.DC := targetsC[t] - src.C1;
      for i := 0 to h * w - 1 do
      begin
        if snap[i].Exists then texts[k] := MappedRaw(snap[i].Raw, m) else texts[k] := '';
        Inc(k);
      end;
    end;
    k := 0;
    for t := 0 to nT - 1 do
      for i := 0 to h - 1 do
        for j := 0 to w - 1 do
        begin
          nr := targetsR[t] + i;
          nc := targetsC[t] + j;
          if InBounds(nr, nc) then Store(sh, nr, nc, snap[i * w + j], texts[k]);
          Inc(k);
        end;
    if sh.Layout.StyleCount > 0 then
    begin
      SetLength(sty, h * w);
      for i := 0 to h - 1 do
        for j := 0 to w - 1 do sty[i * w + j] := sh.Layout.StyleIndex(src.R1 + i, src.C1 + j);
      for t := 0 to nT - 1 do
        for i := 0 to h - 1 do
          for j := 0 to w - 1 do
            if InBounds(targetsR[t] + i, targetsC[t] + j) then sh.Layout.SetStyleIndex(targetsR[t] + i, targetsC[t] + j, sty[i * w + j]);
    end;
  finally
    m.Free;
  end;
end;

{ ---------------------------------------------------------------- move }

function MoveRange(sh: TSheet; const src: TRange; toR, toC: Integer): string;
var
  h, w, i, j: Integer;
  snap: TSnapArray;
  m: TMoveMapper;
begin
  Result := '';
  h := src.R2 - src.R1 + 1;
  w := src.C2 - src.C1 + 1;
  if (toR + h - 1 > MaxRow) or (toC + w - 1 > MaxCol) then exit('Cannot move there: it would leave the worksheet');
  if (toR = src.R1) and (toC = src.C1) then exit;
  if Int64(h) * w > MaxEditCells then exit('Range too large for this version');
  Snapshot(sh, src, snap);
  m := TMoveMapper.Create;
  try
    m.Src := src;
    m.Dst := NormRange(toR, toC, toR + h - 1, toC + w - 1);
    m.DR := toR - src.R1;
    m.DC := toC - src.C1;
    for i := 0 to h - 1 do
      for j := 0 to w - 1 do
        sh.Remove(src.R1 + i, src.C1 + j);
    for i := 0 to h - 1 do
      for j := 0 to w - 1 do
        Store(sh, toR + i, toC + j, snap[i * w + j], snap[i * w + j].Raw);
    sh.Layout.CopyStyles(src.R1, src.C1, src.R2, src.C2, toR, toC, True);
    { cells vacated by the move are not "overwritten": only the destination
      cells that were not part of the source are }
    RewriteAll(sh, m);
    ShiftCondFormulas(sh, m);
  finally
    m.Free;
  end;
end;

{ ---------------------------------------------------------------- value, transpose }

function ValuesRange(sh: TSheet; const src: TRange; toR, toC: Integer): string;
var
  h, w, i, j: Integer;
  snap: TSnapArray;
  vals: array of string;
  cell: TCell;
  d: Double;
  p: Char;
  t: string;
begin
  Result := '';
  h := src.R2 - src.R1 + 1;
  w := src.C2 - src.C1 + 1;
  if (toR + h - 1 > MaxRow) or (toC + w - 1 > MaxCol) then exit('Cannot copy there: it would leave the worksheet');
  if Int64(h) * w > MaxEditCells then exit('Range too large for this version');
  Snapshot(sh, src, snap);
  SetLength(vals, h * w);
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do
    begin
      cell := sh.Find(src.R1 + i, src.C1 + j);
      vals[i * w + j] := '';
      if cell = nil then continue;
      if cell.Formula <> nil then
      begin
        if CellNumber(cell, d) then vals[i * w + j] := NumToRaw(d)
        else if TextOf(cell, p, t) then vals[i * w + j] := '''' + t
        else vals[i * w + j] := '';             { ERR / NA have no value to keep }
      end
      else
        vals[i * w + j] := cell.Raw;
    end;
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do
    begin
      if snap[i * w + j].Exists then
        Store(sh, toR + i, toC + j, snap[i * w + j], vals[i * w + j])
      else
        sh.Remove(toR + i, toC + j);
    end;
end;

function TransposeRange(sh: TSheet; const src: TRange; toR, toC: Integer): string;
var
  h, w, i, j: Integer;
  snap: TSnapArray;
  vals: array of string;
  cell: TCell;
  d: Double;
  p: Char;
  t: string;
begin
  Result := '';
  h := src.R2 - src.R1 + 1;
  w := src.C2 - src.C1 + 1;
  if (toR + w - 1 > MaxRow) or (toC + h - 1 > MaxCol) then exit('Cannot copy there: it would leave the worksheet');
  if Int64(h) * w > MaxEditCells then exit('Range too large for this version');
  Snapshot(sh, src, snap);
  SetLength(vals, h * w);
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do
    begin
      cell := sh.Find(src.R1 + i, src.C1 + j);
      vals[i * w + j] := '';
      if cell = nil then continue;
      { transposing, like Range Value, keeps values rather than formulas }
      if cell.Formula <> nil then
      begin
        if CellNumber(cell, d) then vals[i * w + j] := NumToRaw(d)
        else if TextOf(cell, p, t) then vals[i * w + j] := '''' + t;
      end
      else
        vals[i * w + j] := cell.Raw;
    end;
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do
      Store(sh, toR + j, toC + i, snap[i * w + j], vals[i * w + j]);
end;

{ ---------------------------------------------------------------- insert, delete }

{ the data of the charts follows, on whatever sheet the chart is }
procedure ShiftCharts(sh: TSheet; isRow: Boolean; at, lines: Integer; del: Boolean);
var
  i: Integer;
  book: TWorkbook;
begin
  book := BookOf(sh);
  if book = nil then sh.Layout.ShiftChartData(sh.SheetId, isRow, at, lines, del)
  else
    for i := 0 to book.Count - 1 do book[i].Layout.ShiftChartData(sh.SheetId, isRow, at, lines, del);
end;

procedure AdjustTitles(sh: TSheet; isRow: Boolean; at, count: Integer);
begin
  { count > 0: insert before 'at'; count < 0: delete -count lines starting at 'at' }
  if isRow then
  begin
    if sh.TitleR2 = 0 then exit;
    if count > 0 then
    begin
      if sh.TitleR1 >= at then Inc(sh.TitleR1, count);
      if sh.TitleR2 >= at then Inc(sh.TitleR2, count);
    end
    else
      sh.TitleR1 := 0;
    if count < 0 then sh.TitleR2 := 0;
  end
  else
  begin
    if sh.TitleC2 = 0 then exit;
    if count > 0 then
    begin
      if sh.TitleC1 >= at then Inc(sh.TitleC1, count);
      if sh.TitleC2 >= at then Inc(sh.TitleC2, count);
    end
    else
    begin
      sh.TitleC1 := 0;
      sh.TitleC2 := 0;
    end;
  end;
end;

type
  TShiftItem = record
    R, C: Integer;
    Snap: TSnap;
  end;
  TShiftList = array of TShiftItem;

type
  TDetachCtx = record
    IsRow: Boolean;
    First, Last: Integer;
    Items: ^TShiftList;
    N: Integer;
  end;
  PDetachCtx = ^TDetachCtx;

procedure CollectInLines(cell: TCell; data: Pointer);
var
  ctx: PDetachCtx;
  v: Integer;
begin
  ctx := PDetachCtx(data);
  if ctx^.IsRow then v := cell.Row else v := cell.Col;
  if (v < ctx^.First) or (v > ctx^.Last) then exit;
  SetLength(ctx^.Items^, ctx^.N + 1);
  with ctx^.Items^[ctx^.N] do
  begin
    R := cell.Row;
    C := cell.Col;
    Snap.Exists := True;
    Snap.Raw := cell.Raw;
    Snap.Fmt := cell.Fmt;
    Snap.Formula := nil;
  end;
  Inc(ctx^.N);
end;

{ Collects every stored cell in rows (or columns) first..last. }
procedure Detach(sh: TSheet; isRow: Boolean; first, last: Integer; out items: TShiftList);
var
  ctx: TDetachCtx;
begin
  SetLength(items, 0);
  ctx.IsRow := isRow;
  ctx.First := first;
  ctx.Last := last;
  ctx.Items := @items;
  ctx.N := 0;
  sh.EachCell(@CollectInLines, @ctx);
end;

function InsertRows(sh: TSheet; at, count: Integer): string;
var
  items: TShiftList;
  i, maxR, maxC: Integer;
  m: TInsertMapper;
begin
  Result := '';
  sh.UsedExtent(maxR, maxC);
  if maxR + count > MaxRow then exit('Worksheet full: cannot insert that many rows');
  Detach(sh, True, at, MaxRow, items);
  for i := 0 to High(items) do sh.Remove(items[i].R, items[i].C);
  for i := 0 to High(items) do
    Store(sh, items[i].R + count, items[i].C, items[i].Snap, items[i].Snap.Raw);
  m := TInsertMapper.Create;
  try
    m.IsRow := True;
    m.Along := 1;
    m.At := at;
    m.Count := count;
    RewriteAll(sh, m);
    ShiftCondFormulas(sh, m);
  finally
    m.Free;
  end;
  AdjustTitles(sh, True, at, count);
  sh.Layout.InsertLines(True, at, count);
  ShiftCharts(sh, True, at, count, False);
end;

function InsertCols(sh: TSheet; at, count: Integer): string;
var
  items: TShiftList;
  i, maxR, maxC, c: Integer;
  m: TInsertMapper;
begin
  Result := '';
  sh.UsedExtent(maxR, maxC);
  if maxC + count > MaxCol then exit('Worksheet full: cannot insert that many columns');
  for c := MaxCol downto at + count do
    if sh.ColWidthSetting(c) <> sh.ColWidthSetting(c - count) then
      sh.SetColWidth(c, sh.ColWidthSetting(c - count));
  for c := at to at + count - 1 do
    if sh.ColWidthSetting(c) <> 0 then sh.SetColWidth(c, 0);
  Detach(sh, False, at, MaxCol, items);
  for i := 0 to High(items) do sh.Remove(items[i].R, items[i].C);
  for i := 0 to High(items) do
    Store(sh, items[i].R, items[i].C + count, items[i].Snap, items[i].Snap.Raw);
  m := TInsertMapper.Create;
  try
    m.IsRow := False;
    m.Along := 2;
    m.At := at;
    m.Count := count;
    RewriteAll(sh, m);
    ShiftCondFormulas(sh, m);
  finally
    m.Free;
  end;
  AdjustTitles(sh, False, at, count);
  sh.Layout.InsertLines(False, at, count);
  ShiftCharts(sh, False, at, count, False);
end;

function DeleteRows(sh: TSheet; r1, r2: Integer): string;
var
  items: TShiftList;
  i, n: Integer;
  m: TDeleteMapper;
begin
  Result := '';
  n := r2 - r1 + 1;
  Detach(sh, True, r1, MaxRow, items);
  for i := 0 to High(items) do sh.Remove(items[i].R, items[i].C);
  for i := 0 to High(items) do
    if items[i].R > r2 then
      Store(sh, items[i].R - n, items[i].C, items[i].Snap, items[i].Snap.Raw);
  m := TDeleteMapper.Create;
  try
    m.IsRow := True;
    m.Along := 1;
    m.First := r1;
    m.Last := r2;
    RewriteAll(sh, m);
    ShiftCondFormulas(sh, m);
  finally
    m.Free;
  end;
  AdjustTitles(sh, True, r1, -n);
  sh.Layout.DeleteLines(True, r1, r2);
  ShiftCharts(sh, True, r1, n, True);
end;

function DeleteCols(sh: TSheet; c1, c2: Integer): string;
var
  items: TShiftList;
  i, n, c: Integer;
  m: TDeleteMapper;
begin
  Result := '';
  n := c2 - c1 + 1;
  Detach(sh, False, c1, MaxCol, items);
  for i := 0 to High(items) do sh.Remove(items[i].R, items[i].C);
  for i := 0 to High(items) do
    if items[i].C > c2 then
      Store(sh, items[i].R, items[i].C - n, items[i].Snap, items[i].Snap.Raw);
  for c := c1 to MaxCol do
    if c + n <= MaxCol then
    begin
      if sh.ColWidthSetting(c) <> sh.ColWidthSetting(c + n) then
        sh.SetColWidth(c, sh.ColWidthSetting(c + n));
    end
    else if sh.ColWidthSetting(c) <> 0 then
      sh.SetColWidth(c, 0);
  m := TDeleteMapper.Create;
  try
    m.IsRow := False;
    m.Along := 2;
    m.First := c1;
    m.Last := c2;
    RewriteAll(sh, m);
    ShiftCondFormulas(sh, m);
  finally
    m.Free;
  end;
  AdjustTitles(sh, False, c1, -n);
  sh.Layout.DeleteLines(False, c1, c2);
  ShiftCharts(sh, False, c1, n, True);
end;

{ ---------------------------------------------------------------- blocks of cells }

function TBlockMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
var
  a, x: ^Integer;
begin
  Result := True;
  if IsRow then begin a := @r; x := @c; end else begin a := @c; x := @r; end;
  if (x^ < Lo) or (x^ > Hi) or (a^ < At) then exit;
  if not Del then
  begin
    Inc(a^, Count);
    Result := InBounds(r, c);
  end
  else if a^ < At + Count then
    Result := False
  else
    Dec(a^, Count);
end;

{ a range follows only when all of it is within the band; one that sticks out sideways stays as it is }
function TBlockMapper.MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean;
var
  a, b, x1, x2, limit, last: Integer;
begin
  Result := True;
  if IsRow then begin a := r1; b := r2; x1 := c1; x2 := c2; limit := MaxRow; end
  else begin a := c1; b := c2; x1 := r1; x2 := r2; limit := MaxCol; end;
  if (x1 < Lo) or (x2 > Hi) or ((a = 1) and (b >= limit)) then exit;
  if not Del then
  begin
    if a >= At then Inc(a, Count);
    if b >= At then Inc(b, Count);
    if a > limit then exit(False);
    if b > limit then b := limit;
  end
  else
  begin
    last := At + Count - 1;
    if (a >= At) and (b <= last) then exit(False);
    if a > last then Dec(a, Count) else if a >= At then a := At;
    if b > last then Dec(b, Count) else if b >= At then b := At - 1;
    if a > b then exit(False);
  end;
  if IsRow then begin r1 := a; r2 := b; end else begin c1 := a; c2 := b; end;
end;

function Meets(const a, b: TRange): Boolean;
begin
  Result := (a.R1 <= b.R2) and (a.R2 >= b.R1) and (a.C1 <= b.C2) and (a.C2 >= b.C1);
end;

{ the parts of a outside b; inside: what they have in common (False: nothing) }
function Split(const a, b: TRange; out rest: array of TRange; out n: Integer; out inside: TRange): Boolean;

  procedure Add(r1, c1, r2, c2: Integer);
  begin
    if (r1 > r2) or (c1 > c2) then exit;
    rest[n] := NormRange(r1, c1, r2, c2);
    Inc(n);
  end;

begin
  n := 0;
  inside := a;
  Result := Meets(a, b);
  if not Result then
  begin
    Add(a.R1, a.C1, a.R2, a.C2);
    exit;
  end;
  inside := NormRange(Max(a.R1, b.R1), Max(a.C1, b.C1), Min(a.R2, b.R2), Min(a.C2, b.C2));
  Add(a.R1, a.C1, b.R1 - 1, a.C2);
  Add(b.R2 + 1, a.C1, a.R2, a.C2);
  Add(inside.R1, a.C1, inside.R2, b.C1 - 1);
  Add(inside.R1, b.C2 + 1, inside.R2, a.C2);
end;

{ conditional formats and validations: the parts in the cells that move go with them }
procedure BlockRules(sh: TSheet; const zone: TRange; m: TBlockMapper);
var
  conds: array of TCondRule;
  vals: array of TValRule;
  moved: array of Boolean;
  q: TCondRule;
  v: TValRule;
  rest: array[0..3] of TRange;
  inside: TRange;
  i, k, n: Integer;
  hit: Boolean;

  function Shifted(const f: string; dr, dc: Integer): string;
  begin
    if Copy(f, 1, 1) = '=' then Result := OffsetFormula(f, dr, dc) else Result := f;
  end;

  procedure PutCond(const g: TRange; move: Boolean);
  var
    c: TCondRule;
  begin
    c := q;
    if (q.Op = 13) and (q.V1 <> '') then
    begin
      if c.V1[1] <> '=' then c.V1 := '=' + c.V1;
      c.V1 := Shifted(c.V1, g.R1 - q.R1, g.C1 - q.C1);
    end;
    c.R1 := g.R1; c.C1 := g.C1; c.R2 := g.R2; c.C2 := g.C2;
    SetLength(conds, Length(conds) + 1);
    SetLength(moved, Length(conds));
    conds[High(conds)] := c;
    moved[High(conds)] := move;
  end;

  procedure PutVal(g: TRange; move: Boolean);
  var
    c: TValRule;
  begin
    c := v;
    c.V1 := RuleText(Shifted(c.V1, g.R1 - v.R1, g.C1 - v.C1), m);
    c.V2 := RuleText(Shifted(c.V2, g.R1 - v.R1, g.C1 - v.C1), m);
    if move and not m.MapRange(g.R1, g.C1, g.R2, g.C2, False, False, False, False) then exit;
    c.R1 := g.R1; c.C1 := g.C1; c.R2 := g.R2; c.C2 := g.C2;
    SetLength(vals, Length(vals) + 1);
    vals[High(vals)] := c;
  end;

var
  g: TRange;
begin
  conds := nil;
  moved := nil;
  vals := nil;
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    hit := Split(NormRange(q.R1, q.C1, q.R2, q.C2), zone, rest, n, inside);
    for k := 0 to n - 1 do PutCond(rest[k], False);
    if hit then PutCond(inside, True);
  end;
  sh.Layout.ClearConds;
  for i := 0 to High(conds) do sh.Layout.AddCond(conds[i]);
  { the formulas follow their cells, then the rules themselves }
  ShiftOwnConds(sh, m);
  n := 0;
  for i := 0 to High(conds) do
  begin
    q := sh.Layout.Cond(n);
    g := NormRange(q.R1, q.C1, q.R2, q.C2);
    if moved[i] then
    begin
      if not m.MapRange(g.R1, g.C1, g.R2, g.C2, False, False, False, False) then
      begin
        sh.Layout.DeleteCond(n);
        continue;
      end;
      q.R1 := g.R1; q.C1 := g.C1; q.R2 := g.R2; q.C2 := g.C2;
      sh.Layout.SetCond(n, q);
    end;
    Inc(n);
  end;
  for i := 0 to sh.Layout.ValCount - 1 do
  begin
    v := sh.Layout.Val(i);
    hit := Split(NormRange(v.R1, v.C1, v.R2, v.C2), zone, rest, n, inside);
    for k := 0 to n - 1 do PutVal(rest[k], False);
    if hit then PutVal(inside, True);
  end;
  while sh.Layout.ValCount > 0 do sh.Layout.DeleteVal(sh.Layout.ValCount - 1);
  for i := 0 to High(vals) do sh.Layout.AddVal(vals[i]);
end;

type
  TBandCtx = record
    G: TRange;
    Items: TShiftList;
    N, LastR, LastC: Integer;
  end;
  PBandCtx = ^TBandCtx;

procedure CollectInBand(cell: TCell; data: Pointer);
var
  ctx: PBandCtx;
begin
  ctx := PBandCtx(data);
  if (cell.Row < ctx^.G.R1) or (cell.Row > ctx^.G.R2) or (cell.Col < ctx^.G.C1) or (cell.Col > ctx^.G.C2) then exit;
  if cell.Row > ctx^.LastR then ctx^.LastR := cell.Row;
  if cell.Col > ctx^.LastC then ctx^.LastC := cell.Col;
  if ctx^.N >= Length(ctx^.Items) then SetLength(ctx^.Items, ctx^.N * 2 + 16);
  with ctx^.Items[ctx^.N] do
  begin
    R := cell.Row;
    C := cell.Col;
    Snap.Exists := True;
    Snap.Raw := cell.Raw;
    Snap.Fmt := cell.Fmt;
    Snap.Formula := nil;
  end;
  Inc(ctx^.N);
end;

function ShiftCells(sh: TSheet; const g: TRange; isRow, del: Boolean): string;
const
  MaxStyled = 2000000;
var
  zone, part: TRange;
  ctx: TBandCtx;
  m: TBlockMapper;
  lay: TSheetLayout;
  merges: array of TMerge;
  notes: array of TNote;
  mg: TMerge;
  nt: TNote;
  keys: TInt64Array;
  sty: array of Word;
  i, r, c, count, limit, h, w, sr, sc: Integer;

  { does the thing at a block stand in the way: it is in the cells that move, or in those taken out }
  function Stands(r1, c1, rows, cols: Integer): Boolean;
  begin
    Result := (rows > 0) and (cols > 0) and Meets(NormRange(r1, c1, r1 + rows - 1, c1 + cols - 1), zone);
  end;

begin
  Result := '';
  lay := sh.Layout;
  zone := g;
  if isRow then
  begin
    zone.R2 := MaxRow;
    count := g.R2 - g.R1 + 1;
    limit := MaxRow;
  end
  else
  begin
    zone.C2 := MaxCol;
    count := g.C2 - g.C1 + 1;
    limit := MaxCol;
  end;
  { what may not be torn apart }
  for i := 0 to lay.MergeCount - 1 do
  begin
    mg := lay.Merge(i);
    part := NormRange(mg.R1, mg.C1, mg.R2, mg.C2);
    if not Meets(part, zone) then continue;
    if isRow then
    begin
      if (part.C1 < g.C1) or (part.C2 > g.C2) or (part.R1 < g.R1) then exit('That would split a merged cell');
      if del and (part.R1 <= g.R2) and (part.R2 > g.R2) then exit('That would split a merged cell');
    end
    else
    begin
      if (part.R1 < g.R1) or (part.R2 > g.R2) or (part.C1 < g.C1) then exit('That would split a merged cell');
      if del and (part.C1 <= g.C2) and (part.C2 > g.C2) then exit('That would split a merged cell');
    end;
  end;
  if lay.AutoOn and Stands(lay.AutoR1, lay.AutoC1, lay.AutoR2 - lay.AutoR1 + 1, lay.AutoC2 - lay.AutoC1 + 1) then
    exit('That would move part of a filtered list: take the AutoFilter off first');
  for i := 0 to High(lay.Pivots) do
    if Stands(lay.Pivots[i].R, lay.Pivots[i].C, lay.Pivots[i].Rows, lay.Pivots[i].Cols) then exit('That would move part of a pivot table');
  for i := 0 to lay.QueryCount - 1 do
    if Stands(lay.Query(i).R, lay.Query(i).C, Max(1, lay.Query(i).Rows), Max(1, lay.Query(i).Cols)) then
      exit('That would move part of the result of a database query');
  for i := 0 to lay.RunCount - 1 do
    if Stands(lay.HelperRun(i).R, lay.HelperRun(i).C, lay.HelperRun(i).Rows, lay.HelperRun(i).Cols) then
      exit('That would move part of what a helper filled');

  ctx.G := zone;
  ctx.Items := nil;
  ctx.N := 0;
  ctx.LastR := 0;
  ctx.LastC := 0;
  sh.EachCell(@CollectInBand, @ctx);
  if isRow then h := ctx.LastR else h := ctx.LastC;
  if not del and (h > 0) and (h + count > limit) then exit('Worksheet full: cells would be pushed off the sheet');
  { how far the looks that move reach }
  keys := lay.StyledKeys;
  for i := 0 to High(keys) do
  begin
    r := Integer(keys[i] shr 16);
    c := Integer(keys[i] and $FFFF);
    if (r >= zone.R1) and (r <= zone.R2) and (c >= zone.C1) and (c <= zone.C2) then
    begin
      if r > ctx.LastR then ctx.LastR := r;
      if c > ctx.LastC then ctx.LastC := c;
    end;
  end;
  for i in lay.StyledLines(isRow) do
    if isRow then begin if i > ctx.LastR then ctx.LastR := i; end
    else if i > ctx.LastC then ctx.LastC := i;
  { the block of cells whose looks move, as it is now }
  if isRow then
  begin
    h := Min(limit, ctx.LastR) - g.R1 + 1;
    w := g.C2 - g.C1 + 1;
  end
  else
  begin
    h := g.R2 - g.R1 + 1;
    w := Min(limit, ctx.LastC) - g.C1 + 1;
  end;
  h := Max(h, 0);
  w := Max(w, 0);
  if Int64(h) * w > MaxStyled then exit('Range too large for this version');
  SetLength(sty, h * w);
  for r := 0 to h - 1 do
    for c := 0 to w - 1 do sty[r * w + c] := lay.StyleIndex(g.R1 + r, g.C1 + c);

  { the cells }
  for i := 0 to ctx.N - 1 do sh.Remove(ctx.Items[i].R, ctx.Items[i].C);
  for i := 0 to ctx.N - 1 do
  begin
    r := ctx.Items[i].R;
    c := ctx.Items[i].C;
    if del then
    begin
      if isRow then begin if r <= g.R2 then continue; Dec(r, count); end
      else begin if c <= g.C2 then continue; Dec(c, count); end;
    end
    else if isRow then Inc(r, count)
    else Inc(c, count);
    Store(sh, r, c, ctx.Items[i].Snap, ctx.Items[i].Snap.Raw);
  end;

  m := TBlockMapper.Create;
  try
    m.IsRow := isRow;
    m.Del := del;
    m.At := IfThen(isRow, g.R1, g.C1);
    m.Lo := IfThen(isRow, g.C1, g.R1);
    m.Hi := IfThen(isRow, g.C2, g.R2);
    m.Count := count;
    if isRow then m.Along := 1 else m.Along := 2;
    RewriteAll(sh, m);
    { conditional formats: those of other sheets have only their formulas to follow }
    if BookOf(sh) <> nil then
      for i := 0 to BookOf(sh).Count - 1 do
        if BookOf(sh)[i] <> sh then
        begin
          m.Home := BookOf(sh)[i].SheetId;
          ShiftOwnConds(BookOf(sh)[i], m);
          ShiftOwnVals(BookOf(sh)[i], m);
        end;
    if BookOf(sh) <> nil then m.Home := sh.SheetId;
    BlockRules(sh, zone, m);
  finally
    m.Free;
  end;

  { the looks: what moves, and nothing of its own where cells came in or were left behind }
  if del then
  begin
    for r := 0 to h - 1 do
      for c := 0 to w - 1 do
      begin
        if isRow then begin sr := r + count; sc := c; end else begin sr := r; sc := c + count; end;
        if (sr < h) and (sc < w) then lay.SetStyleIndex(g.R1 + r, g.C1 + c, sty[sr * w + sc])
        else lay.ResetStyle(g.R1 + r, g.C1 + c);
      end;
  end
  else
    for r := 0 to h - 1 + IfThen(isRow, count, 0) do
      for c := 0 to w - 1 + IfThen(isRow, 0, count) do
      begin
        if (g.R1 + r > MaxRow) or (g.C1 + c > MaxCol) then continue;
        if isRow then begin sr := r - count; sc := c; end else begin sr := r; sc := c - count; end;
        if (sr >= 0) and (sc >= 0) then lay.SetStyleIndex(g.R1 + r, g.C1 + c, sty[sr * w + sc])
        else lay.ResetStyle(g.R1 + r, g.C1 + c);
      end;

  { merged cells and comments }
  merges := nil;
  for i := lay.MergeCount - 1 downto 0 do
  begin
    mg := lay.Merge(i);
    if not Meets(NormRange(mg.R1, mg.C1, mg.R2, mg.C2), zone) then continue;
    SetLength(merges, Length(merges) + 1);
    merges[High(merges)] := mg;
    lay.RemoveMergeAt(mg.R1, mg.C1);
  end;
  for i := 0 to High(merges) do
  begin
    mg := merges[i];
    if del and Meets(NormRange(mg.R1, mg.C1, mg.R2, mg.C2), g) then continue;
    r := IfThen(del, -count, count);
    if isRow then lay.AddMerge(mg.R1 + r, mg.C1, mg.R2 + r, mg.C2)
    else lay.AddMerge(mg.R1, mg.C1 + r, mg.R2, mg.C2 + r);
  end;
  notes := nil;
  for i := lay.NoteCount - 1 downto 0 do
  begin
    nt := lay.NoteItem(i);
    if not Meets(NormRange(nt.R, nt.C, nt.R, nt.C), zone) then continue;
    SetLength(notes, Length(notes) + 1);
    notes[High(notes)] := nt;
    lay.SetNote(nt.R, nt.C, '');
  end;
  for i := 0 to High(notes) do
  begin
    nt := notes[i];
    if del and Meets(NormRange(nt.R, nt.C, nt.R, nt.C), g) then continue;
    r := IfThen(del, -count, count);
    if isRow then Inc(nt.R, r) else Inc(nt.C, r);
    lay.SetNote(nt.R, nt.C, nt.Text);
  end;
  sh.MarkChanged;
end;

function InsertCells(sh: TSheet; const g: TRange; down: Boolean): string;
begin
  Result := ShiftCells(sh, g, down, False);
end;

function DeleteCells(sh: TSheet; const g: TRange; up: Boolean): string;
begin
  Result := ShiftCells(sh, g, up, True);
end;

end.
