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
  block back and keeps what was there for Redo.  A change to a sheet's settings (hidden rows, filter,
  rules, notes, names) is taken with LayoutSnap before it and given to Keep when something did change.
  Sheets are added, deleted and renamed through AddedSheet, DeleteSheet and RenamedSheet; after an
  Undo or Redo with SheetsChanged the program sets up its sheets again.  After Undo or Redo the
  program recalculates. }
unit uUndo;
{$mode objfpc}{$H+}

interface

uses uPageSetup, uTable, Classes, SysUtils, uSheet, uWorkbook, uStyles;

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
    FRowSt, FColSt: array of record I: Integer; S: Word; end;    { rows and columns with a style }
    FMerges: array of TMerge;
    FNames: array of record Name: string; Rng: TRange; end;
    FFreezeRows, FFreezeCols, FSplitRows, FSplitCols: Integer;
    FOutRows, FOutCols: array of record I, Level: Integer; end;
    FTabColor: Integer;
    FTabColorXml, FProtection: string;
    FSummaryAbove, FSummaryLeft, FHideGrid, FHideZeros: Boolean;
    FRowBreaks, FColBreaks: TIntArray;
    FVisibility, FTitleRow1, FTitleRow2, FTitleCol1, FTitleCol2: Integer;
    FPrintAreas: array of TMerge;
    FPage: TPageSetup;
    FTables: TTableDefs;
    { what else a sheet holds (kept by TakeAll) }
    FHidRows, FHidCols, FAutoCols: TIntArray;
    FAutoVals: array of string;
    FAutoR1, FAutoC1, FAutoR2, FAutoC2: Integer;
    FConds: array of TCondRule;
    FVals: array of TValRule;
    FNotes: array of TNote;
    FKept: TKeptItems;
    FSparks: TSparklineArray;
    FData: TDataTableArray;
    { the workbook's names that are not cells, with the text of those that stand for formulas: inserting and deleting
      move those, and they can be made and deleted }
    FHasNames: Boolean;
    FWasNames: array of TKeptName;
    FNamed: array of string;
    FScenarios: TScenarioArray;
    FRangesXml, FIgnoredXml: string;
    FRich: TRichTextArray;
    FButtons: TFormButtonArray;
    FSlicers: TSlicerArray;
    FCharts: TChartDefArray;
    FChartsOnly: Boolean;
    FLayoutOnly: Boolean;
    FQueries: TQueryDefArray;      { the sizes of the blocks go with the cells }
    FPivots: TPivotDefArray;
    FKeptPivots: TKeptPivots;
    FRuns: THelperRunArray;
    FColNames: array of record Name: string; Rng: TRange; end;   { and the range names of their columns }
    procedure SaveColumnNames(sh: TSheet);
    procedure SaveLineStyles(sh: TSheet);
    procedure RestoreLineStyles(sh: TSheet);
    procedure DropColumnNames(sh: TSheet);
    procedure RestoreNamed(sh: TSheet);
    procedure SaveSettings(sh: TSheet);
    procedure RestoreSettings(sh: TSheet);
  public
    { the cells and styles inside g }
    constructor Take(sh: TSheet; const g: TRange);
    { everything of the sheet: cells, styles, sizes, merged cells, names, frozen panes }
    constructor TakeAll(sh: TSheet);
    { only the charts }
    constructor TakeCharts(sh: TSheet);
    { only the settings: hidden rows and columns, AutoFilter, rules, notes, range names }
    constructor TakeLayout(sh: TSheet);
    { whether the sheet now hides other rows or columns, or filters otherwise, than when this was taken }
    function ViewDiffers(sh: TSheet): Boolean;
    { only the widths of columns and the heights of rows }
    constructor TakeSizes(sh: TSheet);
    procedure Restore(sh: TSheet);
    function Size: Integer;                       { cells held, for the memory budget }
    property Full: Boolean read FFull;
    property Sizes: Boolean read FSizes;
    property ChartsOnly: Boolean read FChartsOnly;
    property LayoutOnly: Boolean read FLayoutOnly;
    property Area: TRange read FArea;
  end;

  { a sheet step: the sheet came in, went out, or was called something else }
  TUndoKind = (ukCells, ukAdded, ukRemoved, ukRenamed, ukMoved);

  { a formula of another sheet that a deletion turned into an error }
  TUndoFormula = record
    SheetId, R, C: Integer;
    Raw: string;
  end;

  TUndoEntry = class
    Kind: TUndoKind;
    Held: TSheet;         { ukRemoved: the sheet that is out of the book, freed with this entry if Owned }
    Owned: Boolean;
    Index: Integer;       { where it was }
    Name: string;         { its name (ukRemoved), or the one to give back (ukRenamed) }
    Formulas: array of TUndoFormula;
    Cells: Integer;       { of the held sheet, for the memory budget }
    What: string;
    SheetId: Integer;
    Snap: TSheetSnap;
    More: Boolean;        { part of one action with the entry below it: undone together }
    Link: Integer;        { the program's number for what else the step changed (other workbooks), 0 nothing }
    destructor Destroy; override;
  end;

  TUndoStack = class
  private
    FBook: TWorkbook;
    FUndo, FRedo: TList;
    FMaxEntries, FMaxCells: Integer;
    FSheetsChanged: Boolean;
    function TakeOut(sh: TSheet): TUndoEntry;
    function NewEntry(const what: string; sh: TSheet; kind: TUndoKind): TUndoEntry;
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
    { before a change of a sheet's settings; then give it to Keep, or free it when nothing changed }
    function LayoutSnap(sh: TSheet): TSheetSnap;
    { takes the snapshot over; more: one action with the step before it }
    procedure Keep(const what: string; sh: TSheet; snap: TSheetSnap; more: Boolean = False);
    { a sheet has just been added }
    { more: one action with the step before it }
    procedure AddedSheet(const what: string; sh: TSheet; more: Boolean = False);
    { deletes the sheet, keeping it for Undo (not the only sheet of a book) }
    procedure DeleteSheet(const what: string; sh: TSheet; more: Boolean = False);
    { a sheet has just been moved from where it was }
    procedure MovedSheet(const what: string; sh: TSheet; from: Integer; more: Boolean = False);
    { a sheet has just been renamed }
    procedure RenamedSheet(const what: string; sh: TSheet; const oldName: string; more: Boolean = False);
    { the last Undo or Redo added, removed or renamed a sheet }
    property SheetsChanged: Boolean read FSheetsChanged;
    procedure Clear;
    { numbers the step just kept; the number goes with it between Undo and Redo }
    procedure LinkTop(id: Integer);
    function NextLink(redo: Boolean): Integer;
    { the steps kept after Mark was asked become one with the first of them }
    function Mark: Pointer;
    procedure JoinAfter(amark: Pointer);
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    function UndoText: string;
    function RedoText: string;
    { puts the block back; sh is the sheet it was on (the program shows it) }
    function Undo(out sh: TSheet): Boolean;
    function Redo(out sh: TSheet): Boolean;
  end;

implementation

uses uLimits, uFormula, Math;

procedure GatherFormula(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TList(data).Add(cell);
end;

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

procedure TSheetSnap.SaveLineStyles(sh: TSheet);
var
  list: TIntArray;
  i: Integer;
begin
  list := sh.Layout.StyledLines(True);
  SetLength(FRowSt, Length(list));
  for i := 0 to High(list) do begin FRowSt[i].I := list[i]; FRowSt[i].S := sh.Layout.LineStyle(True, list[i]); end;
  list := sh.Layout.StyledLines(False);
  SetLength(FColSt, Length(list));
  for i := 0 to High(list) do begin FColSt[i].I := list[i]; FColSt[i].S := sh.Layout.LineStyle(False, list[i]); end;
end;

procedure TSheetSnap.RestoreLineStyles(sh: TSheet);
var
  list: TIntArray;
  i: Integer;
begin
  list := sh.Layout.StyledLines(True);
  for i := 0 to High(list) do sh.Layout.SetLineStyle(True, list[i], 0);
  list := sh.Layout.StyledLines(False);
  for i := 0 to High(list) do sh.Layout.SetLineStyle(False, list[i], 0);
  for i := 0 to High(FRowSt) do sh.Layout.SetLineStyle(True, FRowSt[i].I, FRowSt[i].S);
  for i := 0 to High(FColSt) do sh.Layout.SetLineStyle(False, FColSt[i].I, FColSt[i].S);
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
  FPivots := Copy(lay.Pivots);
  FKeptPivots := Copy(lay.KeptPivots);
  FRuns := lay.RunList;
  FCharts := lay.ChartList;
  SaveColumnNames(sh);
  SaveLineStyles(sh);
  n := 0;
  if (Int64(g.R2 - g.R1 + 1) * (g.C2 - g.C1 + 1)) <= 4000 then
  begin
    for r := g.R1 to g.R2 do
      for c := g.C1 to g.C2 do
        if (sh.Find(r, c) <> nil) or (lay.StyleIndex(r, c) <> 0) or lay.HasOwnStyle(r, c) then Add(r, c);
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

procedure TSheetSnap.RestoreNamed(sh: TSheet);
var
  i, at: Integer;
  f: TFormula;
begin
  if not FHasNames or not (SheetDirectory is TWorkbook) or (TWorkbook(SheetDirectory).IndexOf(sh) < 0) then exit;
  with TWorkbook(SheetDirectory) do
  begin
    ClearKeptNames;
    SetLength(KeptNames, Length(FWasNames));
    for i := 0 to High(FWasNames) do
    begin
      KeptNames[i] := FWasNames[i];
      if (FNamed[i] <> '') and CompileFormula(FNamed[i], f, at) then KeptNames[i].F := f;
    end;
  end;
  Inc(sh.NamesVersion);
end;

procedure TSheetSnap.SaveSettings(sh: TSheet);
var
  g: TRange;
  i, n: Integer;
  names: TStringList;
  lay: TSheetLayout;
  rows: TIntArray;
begin
  FWasNames := nil;
  FNamed := nil;
  FHasNames := (SheetDirectory is TWorkbook) and (TWorkbook(SheetDirectory).IndexOf(sh) >= 0);
  if FHasNames then
    with TWorkbook(SheetDirectory) do
    begin
      SetLength(FWasNames, Length(KeptNames));
      SetLength(FNamed, Length(KeptNames));
      for i := 0 to High(KeptNames) do
      begin
        FWasNames[i] := KeptNames[i];
        FWasNames[i].F := nil;
        if KeptNames[i].F <> nil then FNamed[i] := KeptNames[i].F.Text;
      end;
    end;
  lay := sh.Layout;
  FVisibility := lay.Visibility;
  FTabColor := lay.TabColor;
  FTabColorXml := lay.TabColorXml;
  FProtection := lay.Protection;
  FSummaryAbove := lay.SummaryAbove;
  FSummaryLeft := lay.SummaryLeft;
  FHideGrid := lay.HideGrid;
  FHideZeros := lay.HideZeros;
  FRowBreaks := Copy(lay.RowBreaks);
  FColBreaks := Copy(lay.ColBreaks);
  rows := lay.Grouped(True);
  SetLength(FOutRows, Length(rows));
  for i := 0 to High(rows) do begin FOutRows[i].I := rows[i]; FOutRows[i].Level := lay.GroupLevel(True, rows[i]); end;
  rows := lay.Grouped(False);
  SetLength(FOutCols, Length(rows));
  for i := 0 to High(rows) do begin FOutCols[i].I := rows[i]; FOutCols[i].Level := lay.GroupLevel(False, rows[i]); end;
  FPrintAreas := Copy(lay.PrintAreas);
  FPage := lay.Page;
  FTables := Copy(lay.Tables);
  FTitleRow1 := lay.TitleRow1; FTitleRow2 := lay.TitleRow2; FTitleCol1 := lay.TitleCol1; FTitleCol2 := lay.TitleCol2;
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
  FKept := Copy(lay.Kept);
  FSparks := lay.SparkList;
  FData := lay.DataList;
  FScenarios := lay.ScenarioList;
  FRangesXml := lay.RangesXml;
  FIgnoredXml := lay.IgnoredXml;
  FRich := lay.RichList;
  FButtons := lay.ButtonList;
  FSlicers := lay.SlicerList;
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

{ onto a sheet that has none of them any more, or over the ones it has }
procedure TSheetSnap.RestoreSettings(sh: TSheet);
var
  i: Integer;
  rows: TIntArray;
  lay: TSheetLayout;
  note: TNote;
begin
  lay := sh.Layout;
  lay.PrintAreas := Copy(FPrintAreas);
  lay.TabColor := FTabColor;
  lay.TabColorXml := FTabColorXml;
  lay.Protection := FProtection;
  lay.SummaryAbove := FSummaryAbove;
  lay.SummaryLeft := FSummaryLeft;
  lay.HideGrid := FHideGrid;
  lay.HideZeros := FHideZeros;
  lay.RowBreaks := Copy(FRowBreaks);
  lay.ColBreaks := Copy(FColBreaks);
  lay.ClearLevels;
  for i := 0 to High(FOutRows) do lay.SetGroupLevel(True, FOutRows[i].I, FOutRows[i].Level);
  for i := 0 to High(FOutCols) do lay.SetGroupLevel(False, FOutCols[i].I, FOutCols[i].Level);
  lay.Page := FPage;
  lay.Tables := Copy(FTables);
  Inc(lay.TablesVersion);
  lay.TitleRow1 := FTitleRow1; lay.TitleRow2 := FTitleRow2; lay.TitleCol1 := FTitleCol1; lay.TitleCol2 := FTitleCol2;
  { showing and hiding a sheet is not undone, so only a sheet put back whole takes its old state }
  if FFull then lay.Visibility := FVisibility;
  rows := lay.HiddenRows;
  for i := 0 to High(rows) do lay.SetRowHidden(rows[i], False);
  for i := lay.LastHiddenCol downto 1 do lay.SetColHidden(i, False);
  for i := 0 to High(FHidRows) do lay.SetRowHidden(FHidRows[i], True);
  for i := 0 to High(FHidCols) do lay.SetColHidden(FHidCols[i], True);
  lay.AutoR1 := FAutoR1; lay.AutoC1 := FAutoC1; lay.AutoR2 := FAutoR2; lay.AutoC2 := FAutoC2;
  SetLength(lay.AutoCols, Length(FAutoCols));
  for i := 0 to High(FAutoCols) do lay.AutoCols[i] := FAutoCols[i];
  SetLength(lay.AutoVals, Length(FAutoVals));
  for i := 0 to High(FAutoVals) do lay.AutoVals[i] := FAutoVals[i];
  lay.ClearConds;
  for i := 0 to High(FConds) do lay.AddCond(FConds[i]);
  while lay.ValCount > 0 do lay.DeleteVal(lay.ValCount - 1);
  for i := 0 to High(FVals) do lay.AddVal(FVals[i]);
  while lay.NoteCount > 0 do
  begin
    note := lay.NoteItem(lay.NoteCount - 1);
    lay.SetNote(note.R, note.C, '');
  end;
  for i := 0 to High(FNotes) do lay.SetNote(FNotes[i].R, FNotes[i].C, FNotes[i].Text);
  lay.Kept := Copy(FKept);
  lay.SetSparkList(FSparks);
  lay.SetDataList(FData);
  RestoreNamed(sh);
  lay.SetScenarioList(FScenarios);
  lay.RangesXml := FRangesXml;
  lay.IgnoredXml := FIgnoredXml;
  lay.SetRichList(FRich);
  lay.SetButtonList(FButtons);
  lay.SetSlicerList(FSlicers);
  sh.ClearNames;
  for i := 0 to High(FNames) do sh.SetName(FNames[i].Name, FNames[i].Rng);
end;

constructor TSheetSnap.TakeLayout(sh: TSheet);
begin
  inherited Create;
  FLayoutOnly := True;
  FArea.R1 := 1; FArea.C1 := 1; FArea.R2 := 0; FArea.C2 := 0;
  SaveSettings(sh);
end;

function TSheetSnap.ViewDiffers(sh: TSheet): Boolean;
var
  i, n: Integer;
  rows: TIntArray;
  lay: TSheetLayout;
begin
  lay := sh.Layout;
  rows := lay.HiddenRows;
  if (Length(rows) <> Length(FHidRows)) or (lay.AutoR1 <> FAutoR1) or (lay.AutoC1 <> FAutoC1) or (lay.AutoR2 <> FAutoR2) or
    (lay.AutoC2 <> FAutoC2) or (Length(lay.AutoCols) <> Length(FAutoCols)) then exit(True);
  for i := 0 to High(rows) do
    if rows[i] <> FHidRows[i] then exit(True);
  for i := 0 to High(FAutoCols) do
    if (lay.AutoCols[i] <> FAutoCols[i]) or (lay.AutoVals[i] <> FAutoVals[i]) then exit(True);
  n := 0;
  for i := 1 to lay.LastHiddenCol do
    if lay.ColHidden(i) then
    begin
      if (n > High(FHidCols)) or (FHidCols[n] <> i) then exit(True);
      Inc(n);
    end;
  Result := n <> Length(FHidCols);
end;

constructor TSheetSnap.TakeAll(sh: TSheet);
var
  g: TRange;
  i: Integer;
  cols, rows: TIntArray;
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
  FSplitRows := lay.SplitRows;
  FSplitCols := lay.SplitCols;
  SaveSettings(sh);
end;

constructor TSheetSnap.TakeCharts(sh: TSheet);
begin
  inherited Create;
  FChartsOnly := True;
  FArea.R1 := 1; FArea.C1 := 1; FArea.R2 := 0; FArea.C2 := 0;
  FCharts := sh.Layout.ChartList;
  FKept := Copy(sh.Layout.Kept);          { pictures are changed like charts }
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
  if FLayoutOnly then
  begin
    RestoreSettings(sh);
    Exit;
  end;
  if FChartsOnly then
  begin
    lay.SetChartList(FCharts);
    lay.Kept := Copy(FKept);
    Exit;
  end;
  if not FSizes then
  begin
    DropColumnNames(sh);           { those of the queries as they are now }
    lay.SetQueryList(FQueries);
    lay.Pivots := Copy(FPivots);
    lay.KeptPivots := Copy(FKeptPivots);
    lay.SetRunList(FRuns);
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
    RestoreLineStyles(sh);          { before the cells: theirs are kept against these }
    lay.SetQueryList(FQueries);
    lay.Pivots := Copy(FPivots);
    lay.KeptPivots := Copy(FKeptPivots);
    lay.SetRunList(FRuns);
    RestoreSettings(sh);
    lay.SetChartList(FCharts);
    for i := 0 to High(FColW) do lay.SetColWidth(FColW[i].C, FColW[i].W);
    for i := 0 to High(FRowH) do lay.SetRowHeight(FRowH[i].R, FRowH[i].H);
    for i := 0 to High(FMerges) do lay.AddMerge(FMerges[i].R1, FMerges[i].C1, FMerges[i].R2, FMerges[i].C2);
    lay.FreezeRows := FFreezeRows;
    lay.FreezeCols := FFreezeCols;
    lay.SplitRows := FSplitRows;
    lay.SplitCols := FSplitCols;
  end
  else
  begin
    RestoreLineStyles(sh);
    gt.G := FArea;
    gt.List := TList.Create;
    try
      if Int64(FArea.R2 - FArea.R1 + 1) * (FArea.C2 - FArea.C1 + 1) <= 4000 then
      begin
        for r := FArea.R1 to FArea.R2 do
          for c := FArea.C1 to FArea.C2 do
          begin
            if sh.Find(r, c) <> nil then sh.Remove(r, c);
            lay.ResetStyle(r, c);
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
          if (r >= FArea.R1) and (r <= FArea.R2) and (c >= FArea.C1) and (c <= FArea.C2) then lay.ResetStyle(r, c);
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
    lay.SetStyleIndex(FCells[i].R, FCells[i].C, FCells[i].Style);
  end;
end;

{ ---------------------------------------------------------------- the stack }

destructor TUndoEntry.Destroy;
begin
  if Owned then Held.Free;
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
  for i := 0 to FUndo.Count - 1 do
    with TUndoEntry(FUndo[i]) do
      if Snap <> nil then Inc(Result, Snap.Size) else Inc(Result, Cells + 1);
  for i := 0 to FRedo.Count - 1 do
    with TUndoEntry(FRedo[i]) do
      if Snap <> nil then Inc(Result, Snap.Size) else Inc(Result, Cells + 1);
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

function TUndoStack.LayoutSnap(sh: TSheet): TSheetSnap;
begin
  Result := TSheetSnap.TakeLayout(sh);
end;

function TUndoStack.NewEntry(const what: string; sh: TSheet; kind: TUndoKind): TUndoEntry;
begin
  Result := TUndoEntry.Create;
  Result.Kind := kind;
  Result.What := what;
  Result.SheetId := sh.SheetId;
end;

function TUndoStack.Mark: Pointer;
begin
  if FUndo.Count = 0 then Result := nil else Result := FUndo[FUndo.Count - 1];
end;

procedure TUndoStack.JoinAfter(amark: Pointer);
var
  i, first: Integer;
begin
  first := 0;
  if amark <> nil then first := FUndo.IndexOf(amark) + 1;
  for i := first + 1 to FUndo.Count - 1 do TUndoEntry(FUndo[i]).More := True;
end;

procedure TUndoStack.Keep(const what: string; sh: TSheet; snap: TSheetSnap; more: Boolean);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := NewEntry(what, sh, ukCells);
  e.Snap := snap;
  e.More := more and (FUndo.Count > 0);
  FUndo.Add(e);
  Trim;
end;

procedure CountCell(cell: TCell; data: Pointer);
begin
  Inc(PInteger(data)^);
end;

{ takes the sheet out of the book into an entry that can put it back }
function TUndoStack.TakeOut(sh: TSheet): TUndoEntry;
var
  i, k, n: Integer;
  list: TList;
  other: TSheet;
  cell: TCell;
begin
  Result := NewEntry('', sh, ukRemoved);
  Result.Index := FBook.IndexOf(sh);
  Result.Name := FBook.Names[Result.Index];
  n := 0;
  sh.EachCell(@CountCell, @n);
  Result.Cells := n;
  { the formulas of the other sheets as they are now: those that name this one are about to become errors }
  n := 0;
  list := TList.Create;
  try
    for i := 0 to FBook.Count - 1 do
    begin
      other := FBook[i];
      if other = sh then continue;
      list.Clear;
      other.EachCell(@GatherFormula, list);
      for k := 0 to list.Count - 1 do
      begin
        cell := TCell(list[k]);
        if n >= Length(Result.Formulas) then SetLength(Result.Formulas, n * 2 + 16);
        Result.Formulas[n].SheetId := other.SheetId;
        Result.Formulas[n].R := cell.Row;
        Result.Formulas[n].C := cell.Col;
        Result.Formulas[n].Raw := cell.Raw;
        Inc(n);
      end;
    end;
  finally
    list.Free;
  end;
  if not FBook.Detach(sh, Result.Owned) then begin Result.Free; exit(nil); end;
  Result.Held := sh;
  { only the changed ones are worth keeping }
  k := 0;
  for i := 0 to n - 1 do
  begin
    cell := FBook.ById(Result.Formulas[i].SheetId).Find(Result.Formulas[i].R, Result.Formulas[i].C);
    if (cell <> nil) and (cell.Raw <> Result.Formulas[i].Raw) then
    begin
      Result.Formulas[k] := Result.Formulas[i];
      Inc(k);
    end;
  end;
  SetLength(Result.Formulas, k);
end;

procedure TUndoStack.AddedSheet(const what: string; sh: TSheet; more: Boolean);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := NewEntry(what, sh, ukAdded);
  e.More := more and (FUndo.Count > 0);
  FUndo.Add(e);
  Trim;
end;

procedure TUndoStack.MovedSheet(const what: string; sh: TSheet; from: Integer; more: Boolean);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := NewEntry(what, sh, ukMoved);
  e.Index := from;
  e.More := more and (FUndo.Count > 0);
  FUndo.Add(e);
  Trim;
end;

procedure TUndoStack.DeleteSheet(const what: string; sh: TSheet; more: Boolean);
var
  e: TUndoEntry;
begin
  if (FBook.Count <= 1) or (FBook.IndexOf(sh) < 0) then exit;
  FreeList(FRedo);
  e := TakeOut(sh);
  e.What := what;
  e.More := more and (FUndo.Count > 0);
  FUndo.Add(e);
  Trim;
end;

procedure TUndoStack.RenamedSheet(const what: string; sh: TSheet; const oldName: string; more: Boolean);
var
  e: TUndoEntry;
begin
  FreeList(FRedo);
  e := NewEntry(what, sh, ukRenamed);
  e.Name := oldName;
  e.More := more and (FUndo.Count > 0);
  FUndo.Add(e);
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
  other: TSheet;
  i: Integer;
begin
  Result := False;
  sh := nil;
  if from.Count = 0 then Exit;
  e := TUndoEntry(from[from.Count - 1]);
  from.Delete(from.Count - 1);
  if e.Kind = ukRemoved then
  begin
    { the sheet comes back, then the formulas that named it }
    sh := e.Held;
    FBook.Attach(sh, e.Name, e.Index, e.Owned);
    e.Held := nil;
    e.Owned := False;
    for i := 0 to High(e.Formulas) do
    begin
      other := FBook.ById(e.Formulas[i].SheetId);
      if other <> nil then other.Put(e.Formulas[i].R, e.Formulas[i].C, e.Formulas[i].Raw);
    end;
    to_.Add(NewEntry(e.What, sh, ukAdded));
    e.Free;
    FSheetsChanged := True;
    exit(True);
  end;
  sh := FBook.ById(e.SheetId);
  if sh = nil then begin e.Free; Exit; end;
  if e.Kind = ukAdded then
  begin
    o := TakeOut(sh);
    if o = nil then begin e.Free; sh := nil; exit; end;
    o.What := e.What;
    to_.Add(o);
    { the program shows the sheet that took its place }
    if o.Index < FBook.Count then sh := FBook[o.Index] else sh := FBook[FBook.Count - 1];
    e.Free;
    FSheetsChanged := True;
    exit(True);
  end;
  if e.Kind = ukMoved then
  begin
    o := NewEntry(e.What, sh, ukMoved);
    o.Index := FBook.IndexOf(sh);
    FBook.Move(o.Index, e.Index);
    to_.Add(o);
    e.Free;
    FSheetsChanged := True;
    exit(True);
  end;
  if e.Kind = ukRenamed then
  begin
    o := NewEntry(e.What, sh, ukRenamed);
    o.Name := FBook.Names[FBook.IndexOf(sh)];
    FBook.Rename(sh, e.Name);
    to_.Add(o);
    e.Free;
    FSheetsChanged := True;
    exit(True);
  end;
  { what is there now is what the other direction puts back }
  o := TUndoEntry.Create;
  o.What := e.What;
  o.SheetId := e.SheetId;
  if e.Snap.LayoutOnly then o.Snap := TSheetSnap.TakeLayout(sh)
  else if e.Snap.ChartsOnly then o.Snap := TSheetSnap.TakeCharts(sh)
  else if e.Snap.Sizes then o.Snap := TSheetSnap.TakeSizes(sh)
  else if e.Snap.Full then o.Snap := TSheetSnap.TakeAll(sh) else o.Snap := TSheetSnap.Take(sh, e.Snap.Area);
  e.Snap.Restore(sh);
  e.Free;
  to_.Add(o);
  Result := True;
end;

function TUndoStack.Swap(from, to_: TList; out sh: TSheet): Boolean;
var
  n, k, i, link: Integer;
  main: TSheet;
begin
  Result := False;
  sh := nil;
  FSheetsChanged := False;
  if from.Count = 0 then Exit;
  n := 1;
  k := from.Count - 1;
  while (k > 0) and TUndoEntry(from[k]).More do begin Dec(k); Inc(n); end;
  main := nil;
  link := TUndoEntry(from[from.Count - 1]).Link;
  for i := 1 to n do
  begin
    if not SwapOne(from, to_, sh) then Exit;
    TUndoEntry(to_[to_.Count - 1]).Link := link;
    Result := True;
    { in the other list the oldest of the group has no More, the others have it }
    TUndoEntry(to_[to_.Count - 1]).More := i > 1;
    { the program shows the sheet of the step that was kept first: the last to be undone, the first to be redone }
    if (from = FUndo) or (main = nil) then main := sh;
  end;
  sh := main;
end;

procedure TUndoStack.LinkTop(id: Integer);
begin
  if FUndo.Count > 0 then TUndoEntry(FUndo[FUndo.Count - 1]).Link := id;
end;

function TUndoStack.NextLink(redo: Boolean): Integer;
var
  l: TList;
begin
  if redo then l := FRedo else l := FUndo;
  if l.Count = 0 then Result := 0 else Result := TUndoEntry(l[l.Count - 1]).Link;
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
