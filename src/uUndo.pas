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

{ Undo and redo for a workbook of the OpenFormula programs: what a cell holds and how it looks.

  Before a change the program remembers the block of cells the change can touch (Remember), or the
  whole sheet when rows or columns come in or go out, or things move (RememberAll).  Undo puts the
  block back and keeps what was there for Redo.  Sheets that are added, deleted or renamed are not
  undone: the program calls Clear then.  After Undo or Redo the program recalculates. }
unit uUndo;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook, uStyles;

type
  TSnapCell = record
    R, C: Integer;
    Raw: string;          { '' with a style: only the look }
    Style: Word;
  end;

  TSheetSnap = class
  private
    FFull, FSizes: Boolean;
    FArea: TRange;
    FCells: array of TSnapCell;
    FColW: array of record C: Integer; W: Double; end;
    FRowH: array of record R: Integer; H: Double; end;
    FMerges: array of TMerge;
    FNames: array of record Name: string; Rng: TRange; end;
    FFreezeRows, FFreezeCols: Integer;
    { what else a sheet holds (kept by TakeAll) }
    FHidRows, FHidCols, FAutoCols: TIntArray;
    FAutoVals: array of string;
    FAutoR1, FAutoC1, FAutoR2, FAutoC2: Integer;
    FConds: array of TCondRule;
    FVals: array of TValRule;
    FNotes: array of TNote;
    FCharts: TChartDefArray;
    FChartsOnly: Boolean;
    FQueries: TQueryDefArray;      { the sizes of the blocks go with the cells }
    FColNames: array of record Name: string; Rng: TRange; end;   { and the range names of their columns }
    procedure SaveColumnNames(sh: TSheet);
    procedure DropColumnNames(sh: TSheet);
  public
    { the cells and styles inside g }
    constructor Take(sh: TSheet; const g: TRange);
    { everything of the sheet: cells, styles, sizes, merged cells, names, frozen panes }
    constructor TakeAll(sh: TSheet);
    { only the charts }
    constructor TakeCharts(sh: TSheet);
    { only the widths of columns and the heights of rows }
    constructor TakeSizes(sh: TSheet);
    procedure Restore(sh: TSheet);
    function Size: Integer;                       { cells held, for the memory budget }
    property Full: Boolean read FFull;
    property Sizes: Boolean read FSizes;
    property ChartsOnly: Boolean read FChartsOnly;
    property Area: TRange read FArea;
  end;

  TUndoEntry = class
    What: string;
    SheetId: Integer;
    Snap: TSheetSnap;
    More: Boolean;        { part of one action with the entry below it: undone together }
    destructor Destroy; override;
  end;

  TUndoStack = class
  private
    FBook: TWorkbook;
    FUndo, FRedo: TList;
    FMaxEntries, FMaxCells: Integer;
    procedure Trim;
    procedure FreeList(l: TList);
    function CellsHeld: Integer;
    function SwapOne(from, to_: TList; out sh: TSheet): Boolean;
    function Swap(from, to_: TList; out sh: TSheet): Boolean;
  public
    constructor Create(ABook: TWorkbook; AMaxEntries: Integer = 200; AMaxCells: Integer = 2000000);
    destructor Destroy; override;
    procedure Remember(const what: string; sh: TSheet; const g: TRange);
    procedure RememberAll(const what: string; sh: TSheet);
    { the charts of a sheet only: before one is added, changed, moved or taken away }
    procedure RememberCharts(const what: string; sh: TSheet);
    { the column widths and row heights only (dragging a border): cheap, whatever the size of the sheet }
    procedure RememberSizes(const what: string; sh: TSheet);
    { like Remember, for a second place that the same action changed (a cut to another sheet): Undo and Redo handle both }
    procedure RememberAlso(const what: string; sh: TSheet; const g: TRange);
    procedure Clear;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    function UndoText: string;
    function RedoText: string;
    { puts the block back; sh is the sheet it was on (the program shows it) }
    function Undo(out sh: TSheet): Boolean;
    function Redo(out sh: TSheet): Boolean;
  end;

implementation

uses uLimits;

type
  TGather = record
    G: TRange;
    List: TList;
  end;
  PGather = ^TGather;

procedure GatherCell(cell: TCell; data: Pointer);
begin
  with PGather(data)^ do
    if (cell.Row >= G.R1) and (cell.Row <= G.R2) and (cell.Col >= G.C1) and (cell.Col <= G.C2) then List.Add(cell);
end;

constructor TSheetSnap.Take(sh: TSheet; const g: TRange);
var
  n, r, c, i: Integer;
  keys: TInt64Array;
  seen: TStringList;
  cell: TCell;
  gt: TGather;
  lay: TSheetLayout;

  procedure Add(rr, cc: Integer);
  var
    cl: TCell;
  begin
    cl := sh.Find(rr, cc);
    SetLength(FCells, n + 1);
    FCells[n].R := rr;
    FCells[n].C := cc;
    FCells[n].Style := lay.StyleIndex(rr, cc);
    if cl <> nil then FCells[n].Raw := cl.Raw else FCells[n].Raw := '';
    Inc(n);
  end;

begin
  inherited Create;
  FFull := False;
  FArea := g;
  lay := sh.Layout;
  FQueries := lay.QueryList;
  FCharts := lay.ChartList;
  SaveColumnNames(sh);
  n := 0;
  if (Int64(g.R2 - g.R1 + 1) * (g.C2 - g.C1 + 1)) <= 4000 then
  begin
    for r := g.R1 to g.R2 do
      for c := g.C1 to g.C2 do
        if (sh.Find(r, c) <> nil) or (lay.StyleIndex(r, c) <> 0) then Add(r, c);
    Exit;
  end;
  { a big block: the cells there are, from the sheet's own tables }
  gt.G := g;
  gt.List := TList.Create;
  seen := TStringList.Create;
  seen.Sorted := True;
  seen.Duplicates := dupIgnore;
  try
    sh.EachCell(@GatherCell, @gt);
    for i := 0 to gt.List.Count - 1 do
    begin
      cell := TCell(gt.List[i]);
      seen.Add(IntToHex((Int64(cell.Row) shl 16) or cell.Col, 12));
      Add(cell.Row, cell.Col);
    end;
    keys := lay.StyledKeys;
    for i := 0 to High(keys) do
    begin
      r := Integer(keys[i] shr 16);
      c := Integer(keys[i] and $FFFF);
      if (r >= g.R1) and (r <= g.R2) and (c >= g.C1) and (c <= g.C2) and (seen.IndexOf(IntToHex(keys[i], 12)) < 0) then Add(r, c);
    end;
  finally
    seen.Free;
    gt.List.Free;
  end;
end;

constructor TSheetSnap.TakeAll(sh: TSheet);
var
  g: TRange;
  i, n: Integer;
  cols, rows: TIntArray;
  names: TStringList;
  lay: TSheetLayout;
begin
  g.R1 := 1; g.C1 := 1; g.R2 := MaxRow; g.C2 := MaxCol;
  Take(sh, g);
  FFull := True;
  lay := sh.Layout;
  cols := lay.ColsSet;
  SetLength(FColW, Length(cols));
  for i := 0 to High(cols) do begin FColW[i].C := cols[i]; FColW[i].W := lay.ColWidth(cols[i]); end;
  rows := lay.RowsSet;
  SetLength(FRowH, Length(rows));
  for i := 0 to High(rows) do begin FRowH[i].R := rows[i]; FRowH[i].H := lay.RowHeight(rows[i]); end;
  SetLength(FMerges, lay.MergeCount);
  for i := 0 to lay.MergeCount - 1 do FMerges[i] := lay.Merge(i);
  FFreezeRows := lay.FreezeRows;
  FFreezeCols := lay.FreezeCols;
  FHidRows := lay.HiddenRows;
  n := 0;
  SetLength(FHidCols, lay.LastHiddenCol);
  for i := 1 to lay.LastHiddenCol do
    if lay.ColHidden(i) then begin FHidCols[n] := i; Inc(n); end;
  SetLength(FHidCols, n);
  FAutoR1 := lay.AutoR1; FAutoC1 := lay.AutoC1; FAutoR2 := lay.AutoR2; FAutoC2 := lay.AutoC2;
  SetLength(FAutoCols, Length(lay.AutoCols));
  for i := 0 to High(lay.AutoCols) do FAutoCols[i] := lay.AutoCols[i];
  SetLength(FAutoVals, Length(lay.AutoVals));
  for i := 0 to High(lay.AutoVals) do FAutoVals[i] := lay.AutoVals[i];
  SetLength(FConds, lay.CondCount);
  for i := 0 to lay.CondCount - 1 do FConds[i] := lay.Cond(i);
  SetLength(FVals, lay.ValCount);
  for i := 0 to lay.ValCount - 1 do FVals[i] := lay.Val(i);
  SetLength(FNotes, lay.NoteCount);
  for i := 0 to lay.NoteCount - 1 do FNotes[i] := lay.NoteItem(i);
  names := TStringList.Create;
  try
    sh.NameList(names);
    n := 0;
    SetLength(FNames, names.Count);
    for i := 0 to names.Count - 1 do
      if sh.FindName(names[i], g) then
      begin
        FNames[n].Name := names[i];
        FNames[n].Rng := g;
        Inc(n);
      end;
    SetLength(FNames, n);
  finally
    names.Free;
  end;
end;

constructor TSheetSnap.TakeCharts(sh: TSheet);
begin
  inherited Create;
  FChartsOnly := True;
  FArea.R1 := 1; FArea.C1 := 1; FArea.R2 := 0; FArea.C2 := 0;
  FCharts := sh.Layout.ChartList;
end;

constructor TSheetSnap.TakeSizes(sh: TSheet);
var
  i: Integer;
  cols, rows: TIntArray;
  lay: TSheetLayout;
begin
  inherited Create;
  FSizes := True;
  FArea.R1 := 1; FArea.C1 := 1; FArea.R2 := 0; FArea.C2 := 0;
  lay := sh.Layout;
  cols := lay.ColsSet;
  SetLength(FColW, Length(cols));
  for i := 0 to High(cols) do begin FColW[i].C := cols[i]; FColW[i].W := lay.ColWidth(cols[i]); end;
  rows := lay.RowsSet;
  SetLength(FRowH, Length(rows));
  for i := 0 to High(rows) do begin FRowH[i].R := rows[i]; FRowH[i].H := lay.RowHeight(rows[i]); end;
end;

function TSheetSnap.Size: Integer;
begin
  Result := Length(FCells) + 1;
end;

type
  TWipe = record
    G: TRange;
    List: TList;
  end;

{ the range names that the sheet's queries made }
function QueryNames(sh: TSheet): TStringArray;
var
  i: Integer;
  s: string;
begin
  s := '';
  for i := 0 to sh.Layout.QueryCount - 1 do
    if sh.Layout.Query(i).ColNames <> '' then s := s + sh.Layout.Query(i).ColNames + ';';
  Result := s.Split([';'], TStringSplitOptions.ExcludeEmpty);
end;

procedure TSheetSnap.SaveColumnNames(sh: TSheet);
var
  s: string;
  g: TRange;
begin
  FColNames := nil;
  for s in QueryNames(sh) do
    if sh.FindName(s, g) then
    begin
      SetLength(FColNames, Length(FColNames) + 1);
      FColNames[High(FColNames)].Name := s;
      FColNames[High(FColNames)].Rng := g;
    end;
end;

procedure TSheetSnap.DropColumnNames(sh: TSheet);
var
  s: string;
begin
  for s in QueryNames(sh) do sh.DeleteName(s);
end;

procedure TSheetSnap.Restore(sh: TSheet);
var
  i, r, c: Integer;
  keys: TInt64Array;
  lay: TSheetLayout;
  gt: TGather;
  cell: TCell;
  rs, cs: array of Integer;
begin
  lay := sh.Layout;
  if FChartsOnly then
  begin
    lay.SetChartList(FCharts);
    Exit;
  end;
  if not FSizes then
  begin
    DropColumnNames(sh);           { those of the queries as they are now }
    lay.SetQueryList(FQueries);
    for i := 0 to High(FColNames) do sh.SetName(FColNames[i].Name, FColNames[i].Rng);
  end;
  if FSizes then
  begin
    for r in lay.ColsSet do lay.SetColWidth(r, 0);
    for r in lay.RowsSet do lay.SetRowHeight(r, 0);
    for i := 0 to High(FColW) do lay.SetColWidth(FColW[i].C, FColW[i].W);
    for i := 0 to High(FRowH) do lay.SetRowHeight(FRowH[i].R, FRowH[i].H);
    Exit;
  end;
  if FFull then
  begin
    { everything goes, then comes back as it was }
    gt.G := FArea;
    gt.List := TList.Create;
    try
      sh.EachCell(@GatherCell, @gt);
      SetLength(rs, gt.List.Count);
      SetLength(cs, gt.List.Count);
      for i := 0 to gt.List.Count - 1 do begin rs[i] := TCell(gt.List[i]).Row; cs[i] := TCell(gt.List[i]).Col; end;
    finally
      gt.List.Free;
    end;
    for i := 0 to High(rs) do sh.Remove(rs[i], cs[i]);
    lay.Clear;
    sh.ClearNames;
    lay.SetQueryList(FQueries);
    for i := 0 to High(FHidRows) do lay.SetRowHidden(FHidRows[i], True);
    for i := 0 to High(FHidCols) do lay.SetColHidden(FHidCols[i], True);
    lay.AutoR1 := FAutoR1; lay.AutoC1 := FAutoC1; lay.AutoR2 := FAutoR2; lay.AutoC2 := FAutoC2;
    SetLength(lay.AutoCols, Length(FAutoCols));
    for i := 0 to High(FAutoCols) do lay.AutoCols[i] := FAutoCols[i];
    SetLength(lay.AutoVals, Length(FAutoVals));
    for i := 0 to High(FAutoVals) do lay.AutoVals[i] := FAutoVals[i];
    for i := 0 to High(FConds) do lay.AddCond(FConds[i]);
    for i := 0 to High(FVals) do lay.AddVal(FVals[i]);
    for i := 0 to High(FNotes) do lay.SetNote(FNotes[i].R, FNotes[i].C, FNotes[i].Text);
    lay.SetChartList(FCharts);
    for i := 0 to High(FColW) do lay.SetColWidth(FColW[i].C, FColW[i].W);
    for i := 0 to High(FRowH) do lay.SetRowHeight(FRowH[i].R, FRowH[i].H);
    for i := 0 to High(FMerges) do lay.AddMerge(FMerges[i].R1, FMerges[i].C1, FMerges[i].R2, FMerges[i].C2);
    lay.FreezeRows := FFreezeRows;
    lay.FreezeCols := FFreezeCols;
    for i := 0 to High(FNames) do sh.SetName(FNames[i].Name, FNames[i].Rng);
  end
  else
  begin
    gt.G := FArea;
    gt.List := TList.Create;
    try
      if Int64(FArea.R2 - FArea.R1 + 1) * (FArea.C2 - FArea.C1 + 1) <= 4000 then
      begin
        for r := FArea.R1 to FArea.R2 do
          for c := FArea.C1 to FArea.C2 do
          begin
            if sh.Find(r, c) <> nil then sh.Remove(r, c);
            if lay.StyleIndex(r, c) <> 0 then lay.SetStyleIndex(r, c, 0);
          end;
      end
      else
      begin
        sh.EachCell(@GatherCell, @gt);
        SetLength(rs, gt.List.Count);
        SetLength(cs, gt.List.Count);
        for i := 0 to gt.List.Count - 1 do begin rs[i] := TCell(gt.List[i]).Row; cs[i] := TCell(gt.List[i]).Col; end;
        for i := 0 to High(rs) do sh.Remove(rs[i], cs[i]);
        keys := lay.StyledKeys;
        for i := 0 to High(keys) do
        begin
          r := Integer(keys[i] shr 16);
          c := Integer(keys[i] and $FFFF);
          if (r >= FArea.R1) and (r <= FArea.R2) and (c >= FArea.C1) and (c <= FArea.C2) then lay.SetStyleIndex(r, c, 0);
        end;
      end;
    finally
      gt.List.Free;
    end;
  end;
  for i := 0 to High(FCells) do
  begin
    if FCells[i].Raw <> '' then
    begin
      cell := sh.Put(FCells[i].R, FCells[i].C, FCells[i].Raw);
      if cell = nil then Continue;
    end;
    if FCells[i].Style <> 0 then lay.SetStyleIndex(FCells[i].R, FCells[i].C, FCells[i].Style);
  end;
end;

{ ---------------------------------------------------------------- the stack }

destructor TUndoEntry.Destroy;
begin
  Snap.Free;
  inherited Destroy;
end;

constructor TUndoStack.Create(ABook: TWorkbook; AMaxEntries: Integer; AMaxCells: Integer);
begin
  inherited Create;
  FBook := ABook;
  FMaxEntries := AMaxEntries;
  FMaxCells := AMaxCells;
  FUndo := TList.Create;
  FRedo := TList.Create;
end;

destructor TUndoStack.Destroy;
begin
  FreeList(FUndo);
  FreeList(FRedo);
  FUndo.Free;
  FRedo.Free;
  inherited Destroy;
end;

procedure TUndoStack.FreeList(l: TList);
var
  i: Integer;
begin
  for i := 0 to l.Count - 1 do TObject(l[i]).Free;
  l.Clear;
end;

procedure TUndoStack.Clear;
begin
  FreeList(FUndo);
  FreeList(FRedo);
end;

function TUndoStack.CellsHeld: Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to FUndo.Count - 1 do Inc(Result, TUndoEntry(FUndo[i]).Snap.Size);
  for i := 0 to FRedo.Count - 1 do Inc(Result, TUndoEntry(FRedo[i]).Snap.Size);
end;

procedure TUndoStack.Trim;
begin
  { the oldest go first, when there are too many or they hold too much }
  while (FUndo.Count > 1) and ((FUndo.Count > FMaxEntries) or (CellsHeld > FMaxCells)) do
  begin
    TObject(FUndo[0]).Free;
    FUndo.Delete(0);
  end;
end;

procedure TUndoStack.Remember(const what: string; sh: TSheet; const g: TRange);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := TUndoEntry.Create;
  e.What := what;
  e.SheetId := sh.SheetId;
  e.Snap := TSheetSnap.Take(sh, g);
  FUndo.Add(e);
  Trim;
end;

procedure TUndoStack.RememberCharts(const what: string; sh: TSheet);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := TUndoEntry.Create;
  e.What := what;
  e.SheetId := sh.SheetId;
  e.Snap := TSheetSnap.TakeCharts(sh);
  FUndo.Add(e);
  Trim;
end;

procedure TUndoStack.RememberSizes(const what: string; sh: TSheet);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := TUndoEntry.Create;
  e.What := what;
  e.SheetId := sh.SheetId;
  e.Snap := TSheetSnap.TakeSizes(sh);
  FUndo.Add(e);
  Trim;
end;

procedure TUndoStack.RememberAlso(const what: string; sh: TSheet; const g: TRange);
begin
  Remember(what, sh, g);
  if FUndo.Count > 1 then TUndoEntry(FUndo[FUndo.Count - 1]).More := True;
end;

procedure TUndoStack.RememberAll(const what: string; sh: TSheet);
var
  e: TUndoEntry;
  i: Integer;
begin
  FreeList(FRedo);
  e := TUndoEntry.Create;
  e.What := what;
  e.SheetId := sh.SheetId;
  e.Snap := TSheetSnap.TakeAll(sh);
  FUndo.Add(e);
  { charts of other sheets that show this one move with it }
  for i := 0 to FBook.Count - 1 do
    if (FBook[i] <> sh) and FBook[i].Layout.ChartsUse(sh.SheetId) then
    begin
      e := TUndoEntry.Create;
      e.What := what;
      e.SheetId := FBook[i].SheetId;
      e.Snap := TSheetSnap.TakeCharts(FBook[i]);
      e.More := True;
      FUndo.Add(e);
    end;
  Trim;
end;

function TUndoStack.CanUndo: Boolean;
begin
  Result := FUndo.Count > 0;
end;

function TUndoStack.CanRedo: Boolean;
begin
  Result := FRedo.Count > 0;
end;

function TUndoStack.UndoText: string;
begin
  if FUndo.Count > 0 then Result := TUndoEntry(FUndo[FUndo.Count - 1]).What else Result := '';
end;

function TUndoStack.RedoText: string;
begin
  if FRedo.Count > 0 then Result := TUndoEntry(FRedo[FRedo.Count - 1]).What else Result := '';
end;

function TUndoStack.SwapOne(from, to_: TList; out sh: TSheet): Boolean;
var
  e, o: TUndoEntry;
begin
  Result := False;
  sh := nil;
  if from.Count = 0 then Exit;
  e := TUndoEntry(from[from.Count - 1]);
  from.Delete(from.Count - 1);
  sh := FBook.ById(e.SheetId);
  if sh = nil then begin e.Free; Exit; end;
  { what is there now is what the other direction puts back }
  o := TUndoEntry.Create;
  o.What := e.What;
  o.SheetId := e.SheetId;
  if e.Snap.ChartsOnly then o.Snap := TSheetSnap.TakeCharts(sh)
  else if e.Snap.Sizes then o.Snap := TSheetSnap.TakeSizes(sh)
  else if e.Snap.Full then o.Snap := TSheetSnap.TakeAll(sh) else o.Snap := TSheetSnap.Take(sh, e.Snap.Area);
  e.Snap.Restore(sh);
  e.Free;
  to_.Add(o);
  Result := True;
end;

function TUndoStack.Swap(from, to_: TList; out sh: TSheet): Boolean;
var
  n, k, i: Integer;
begin
  Result := False;
  sh := nil;
  if from.Count = 0 then Exit;
  n := 1;
  k := from.Count - 1;
  while (k > 0) and TUndoEntry(from[k]).More do begin Dec(k); Inc(n); end;
  for i := 1 to n do
  begin
    if not SwapOne(from, to_, sh) then Exit;
    Result := True;
    { in the other list the oldest of the group has no More, the others have it }
    TUndoEntry(to_[to_.Count - 1]).More := i > 1;
  end;
end;

function TUndoStack.Undo(out sh: TSheet): Boolean;
begin
  Result := Swap(FUndo, FRedo, sh);
end;

function TUndoStack.Redo(out sh: TSheet): Boolean;
begin
  Result := Swap(FRedo, FUndo, sh);
end;

end.
