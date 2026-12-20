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

{ Recalculation of a worksheet's formulas.

  Natural order evaluates each formula after the cells it refers to (found on
  demand, so no separate dependency graph is kept; a cell revisited while it is
  still being evaluated is a circular reference).  Columnwise and rowwise
  order simply sweep the formula cells in that order, using whatever values
  the cells have at that moment, as many times as the iteration count says.
  Every recalculation covers all formulas; incremental recalculation can be
  added later behind the same interface. }
unit uCalc;
{$mode objfpc}{$H+}

interface

uses Classes, uSheet, uFormula, uDepGraph;

type
  TCalc = class
  private
    FSheet: TSheet;
    FSource: TCellSource;
    FPass: Integer;
    FCircular: Boolean;
    FNaturalPass: Boolean;
    FGraph: TDepGraph;
    FGraphValid: Boolean;
    FNamesVer: Cardinal;
    procedure Evaluate(cell: TCell);
    function ResolveName(const name: string; out r1, c1, r2, c2: Integer): Boolean;
    procedure RunNatural(full: Boolean);
    procedure RunSweeps;
  public
    NeedsCalc: Boolean;               { manual mode and something changed }
    constructor Create(ASheet: TSheet);
    destructor Destroy; override;
    procedure Recalc;                 { everything, now }
    { what the changes since the last calculation affect, and the volatile @functions (@NOW, @RAND ...) }
    procedure RecalcChanged;
    { the value of a formula in the context of this worksheet (for macros) }
    function EvalFormula(f: TFormula): TValue;
    { a number, formula or quoted text typed by the user; False if it makes no sense }
    function EvalText(const text: string; out v: TValue): Boolean;
    { Called after a command: recalculates (automatic) or flags (manual). }
    procedure SheetChanged;
    property Circular: Boolean read FCircular;
  end;

implementation

uses SysUtils, Generics.Collections, uFuncLib, uCellFmt;

type
  TCalcSource = class(TCellSource)
  private
    FCalc: TCalc;
    FSheet: TSheet;
  public
    constructor Create(ACalc: TCalc; ASheet: TSheet);
    function CellValue(r, c: Integer): TValue; override;
    function LookupName(const name: string; out r1, c1, r2, c2: Integer): Boolean; override;
    function CellInfo(const attr: string; r, c: Integer): TValue; override;
    procedure PointerCell(out r, c: Integer); override;
    procedure Accumulate(r1, c1, r2, c2: Integer; acc: TAccumulator); override;
  end;

  TCollect = record
    List: TList;
  end;
  PCollect = ^TCollect;

constructor TCalcSource.Create(ACalc: TCalc; ASheet: TSheet);
begin
  inherited Create;
  FCalc := ACalc;
  FSheet := ASheet;
end;

function ValueOfCell(cell: TCell; calc: TCalc): TValue; forward;

function TCalcSource.CellInfo(const attr: string; r, c: Integer): TValue;
var
  cell: TCell;
  p: Char;
  t, a: string;
  d: Double;
begin
  cell := FSheet.Find(r, c);
  if attr = 'address' then
    exit(StrValue('$' + ColLetter(c) + '$' + IntToStr(r)));
  if attr = 'col' then exit(NumValue(c));
  if attr = 'row' then exit(NumValue(r));
  if attr = 'width' then exit(NumValue(FSheet.ColWidth(c)));
  if attr = 'protect' then exit(NumValue(1));          { cells are protected by default }
  if attr = 'filename' then exit(StrValue(FSheet.FileName));
  if attr = 'type' then
  begin
    if (cell = nil) or (cell.Raw = '') then exit(StrValue('b'));
    if TextOf(cell, p, t) then exit(StrValue('l'));
    exit(StrValue('v'));
  end;
  if attr = 'prefix' then
  begin
    if (cell <> nil) and TextOf(cell, p, t) and (cell.Formula = nil) then exit(StrValue(p));
    exit(StrValue(''));
  end;
  if attr = 'contents' then
  begin
    if (cell = nil) or (cell.Raw = '') then exit(EmptyValue);
    exit(ValueOfCell(cell, FCalc));
  end;
  if attr = 'format' then
  begin
    if cell = nil then a := FormatTag(FSheet.GlobalFmt)
    else a := FormatTag(EffectiveFormat(cell, FSheet));
    exit(StrValue(a));
  end;
  Result := ErrValue;
end;

procedure TCalcSource.PointerCell(out r, c: Integer);
begin
  r := FSheet.PointerRow;
  c := FSheet.PointerCol;
end;

function TCalcSource.LookupName(const name: string; out r1, c1, r2, c2: Integer): Boolean;
var
  r: TRange;
begin
  Result := FSheet.FindName(name, r);
  if Result then
  begin
    r1 := r.R1; c1 := r.C1; r2 := r.R2; c2 := r.C2;
  end;
end;

function TCalcSource.CellValue(r, c: Integer): TValue;
var
  cell: TCell;
begin
  cell := FSheet.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit(EmptyValue);
  Result := ValueOfCell(cell, FCalc);
end;

type
  TRangeCtx = record
    R1, C1, R2, C2: Integer;
    Acc: TAccumulator;
    Src: TCalcSource;
  end;
  PRangeCtx = ^TRangeCtx;

procedure VisitInRange(cell: TCell; data: Pointer);
var
  ctx: PRangeCtx;
begin
  ctx := PRangeCtx(data);
  if (cell.Row < ctx^.R1) or (cell.Row > ctx^.R2) or (cell.Col < ctx^.C1) or (cell.Col > ctx^.C2) then exit;
  if cell.Raw = '' then exit;
  ctx^.Acc.Add(ValueOfCell(cell, ctx^.Src.FCalc));
end;

procedure TCalcSource.Accumulate(r1, c1, r2, c2: Integer; acc: TAccumulator);
var
  r, c: Integer;
  cell: TCell;
  ctx: TRangeCtx;
  area: Int64;
begin
  area := Int64(r2 - r1 + 1) * (c2 - c1 + 1);
  if area <= 4 * Int64(FSheet.Count) + 64 then
  begin
    for c := c1 to c2 do
      for r := r1 to r2 do
      begin
        cell := FSheet.Find(r, c);
        if (cell <> nil) and (cell.Raw <> '') then acc.Add(ValueOfCell(cell, FCalc));
      end;
  end
  else
  begin
    { a huge, mostly empty rectangle: walk the stored cells instead }
    ctx.R1 := r1; ctx.C1 := c1; ctx.R2 := r2; ctx.C2 := c2;
    ctx.Acc := acc;
    ctx.Src := Self;
    FSheet.EachCell(@VisitInRange, @ctx);
  end;
end;

function ValueOfCell(cell: TCell; calc: TCalc): TValue;
var
  d: Double;
begin
  if cell.Formula <> nil then
  begin
    calc.Evaluate(cell);
    exit(cell.Val);
  end;
  if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then
  begin
    Result := StrValue(Copy(cell.Raw, 2, MaxInt));
    Result.IsLabel := True;
    exit;
  end;
  if IsNumberLiteral(cell.Raw, d) then
    Result := NumValue(d)
  else
    Result := ErrValue;                { text that is not a valid formula }
end;

{ ------------------------------------------------------------------ TCalc }

constructor TCalc.Create(ASheet: TSheet);
begin
  inherited Create;
  FSheet := ASheet;
  FSource := TCalcSource.Create(Self, ASheet);
  FGraph := TDepGraph.Create(@ResolveName);
  ASheet.TrackChanges := True;
end;

destructor TCalc.Destroy;
begin
  FSheet.TrackChanges := False;
  FGraph.Free;
  FSource.Free;
  inherited Destroy;
end;

function TCalc.ResolveName(const name: string; out r1, c1, r2, c2: Integer): Boolean;
var
  r: TRange;
begin
  Result := FSheet.FindName(name, r);
  if Result then
  begin
    r1 := r.R1; c1 := r.C1; r2 := r.R2; c2 := r.C2;
  end;
end;

function TCalc.EvalText(const text: string; out v: TValue): Boolean;
var
  t: string;
  f: TFormula;
  pos: Integer;
  d: Double;
begin
  Result := False;
  v := EmptyValue;
  t := Trim(text);
  if t = '' then exit;
  if IsNumberLiteral(t, d) then
  begin
    v := NumValue(d);
    exit(True);
  end;
  if not (t[1] in ValueStarts) then t := '+' + t;
  if CompileFormula(t, f, pos) then
  begin
    try
      v := EvalFormula(f);
      Result := True;
    finally
      f.Free;
    end;
  end;
end;

function TCalc.EvalFormula(f: TFormula): TValue;
begin
  { what a macro or a prompt sees is up to date, unless the worksheet is in manual mode }
  if (not FSheet.RecalcManual) and ((FSheet.ChangeCount > 0) or FSheet.AllChanged) then RecalcChanged;
  FNaturalPass := FSheet.RecalcOrder = roNatural;
  Result := f.Eval(FSource);
end;

procedure TCalc.Evaluate(cell: TCell);
begin
  if not FNaturalPass then exit;        { ordered sweeps use current values }
  if not cell.Dirty then exit;
  if cell.Visiting then
  begin
    FCircular := True;                  { keep the value it had before }
    exit;
  end;
  cell.Visiting := True;
  cell.Val := cell.Formula.Eval(FSource);
  cell.Visiting := False;
  cell.Dirty := False;
end;

procedure Collect(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then PCollect(data)^.List.Add(cell);
end;

function ByColumn(a, b: Pointer): Integer;
begin
  Result := TCell(a).Col - TCell(b).Col;
  if Result = 0 then Result := TCell(a).Row - TCell(b).Row;
end;

function ByRow(a, b: Pointer): Integer;
begin
  Result := TCell(a).Row - TCell(b).Row;
  if Result = 0 then Result := TCell(a).Col - TCell(b).Col;
end;

{ columnwise and rowwise order: sweep the formulas in that order with whatever the cells
  hold at that moment, as many times as the iteration count says }
procedure TCalc.RunSweeps;
var
  cells: TList;
  col: TCollect;
  it, i: Integer;
  cell: TCell;
begin
  FCircular := False;
  NeedsCalc := False;
  cells := TList.Create;
  try
    col.List := cells;
    FSheet.EachCell(@Collect, @col);
    if FSheet.RecalcOrder = roColumnwise then cells.Sort(@ByColumn) else cells.Sort(@ByRow);
    FNaturalPass := False;
    for it := 1 to FSheet.Iterations do
      for i := 0 to cells.Count - 1 do
      begin
        cell := TCell(cells[i]);
        cell.Val := cell.Formula.Eval(FSource);
      end;
  finally
    cells.Free;
  end;
  FGraphValid := False;                 { the index is not kept in the ordered modes }
  FSheet.ClearChangeLog;
end;

type
  TKeyMap = specialize TDictionary<Int64, Integer>;

{ Natural order: only the cells that can be affected are calculated, in the order of their
  dependencies, without recursion (a chain a million cells long is fine).  Cells that are part of
  a circle, or depend on one, are calculated afterwards the old way (on demand, noticing the
  circle), as often as the iteration count says.  full: every formula, not only what changed. }
procedure TCalc.RunNatural(full: Boolean);
var
  all, cellList, rest: TList;
  col: TCollect;
  keys, work, deps, changed: TKeyList;
  idx, seen: TKeyMap;
  eFrom, eTo: array of Integer;
  eCount: Integer;
  indeg, start, adj, queue, pos: array of Integer;
  done: array of Boolean;
  i, j, m, head, tail, srcIdx, dst, it: Integer;
  key, dkey: Int64;
  cell, c2: TCell;
  vol: TInt64Array;

  { the place of the formula in keys; it is added (and marked) when it is new; -1: not a formula }
  function Place(k: Int64; out c: TCell): Integer;
  begin
    c := FSheet.Find(Integer(k shr 16), Integer(k and $FFFF));
    if (c = nil) or (c.Formula = nil) then exit(-1);
    if not idx.TryGetValue(k, Result) then
    begin
      Result := keys.Count;
      idx.Add(k, Result);
      keys.Add(k);
      cellList.Add(c);
      c.Dirty := True;
      work.Add(k);
    end;
  end;

  procedure AddEdge(a, b: Integer);
  begin
    if eCount = Length(eFrom) then
    begin
      SetLength(eFrom, eCount * 2 + 64);
      SetLength(eTo, eCount * 2 + 64);
    end;
    eFrom[eCount] := a;
    eTo[eCount] := b;
    Inc(eCount);
  end;

begin
  FCircular := False;
  NeedsCalc := False;
  FNaturalPass := True;
  all := TList.Create;
  cellList := TList.Create;
  rest := TList.Create;
  keys := TKeyList.Create;
  work := TKeyList.Create;
  deps := TKeyList.Create;
  changed := TKeyList.Create;
  idx := TKeyMap.Create;
  seen := TKeyMap.Create;
  try
    col.List := all;
    { 1. the index of what depends on what, brought up to date with what changed }
    if (not FGraphValid) or (FNamesVer <> FSheet.NamesVersion) or FSheet.AllChanged or
       (FGraph.Stale > 2 * FGraph.Live + 100000) then
    begin
      FGraph.Clear;
      FSheet.EachCell(@Collect, @col);
      for i := 0 to all.Count - 1 do
      begin
        cell := TCell(all[i]);
        FGraph.Add((Int64(cell.Row) shl 16) or cell.Col, cell.Formula);
      end;
      FSheet.ClearChangeLog;
      FNamesVer := FSheet.NamesVersion;
      FGraphValid := True;
      full := True;
    end
    else
    begin
      for i := 0 to FSheet.ChangeCount - 1 do
      begin
        key := FSheet.ChangeLog[i];
        if seen.ContainsKey(key) then continue;
        seen.Add(key, 0);
        changed.Add(key);
        cell := FSheet.Find(Integer(key shr 16), Integer(key and $FFFF));
        if (cell <> nil) and (cell.Formula <> nil) then FGraph.Add(key, cell.Formula)
        else FGraph.Remove(key);
      end;
      FSheet.ClearChangeLog;
      if full then FSheet.EachCell(@Collect, @col);
    end;

    { 2. the cells to calculate: the changed formulas, the volatile ones, or all }
    if full then
    begin
      for i := 0 to all.Count - 1 do
      begin
        cell := TCell(all[i]);
        Place((Int64(cell.Row) shl 16) or cell.Col, c2);
      end;
    end
    else
    begin
      for i := 0 to changed.Count - 1 do
        if Place(changed[i], c2) < 0 then work.Add(changed[i]);       { a value that changed: only a source }
      vol := FGraph.VolatileKeys;
      for i := 0 to High(vol) do Place(vol[i], c2);
    end;

    { 3. what depends on what among them: work is a queue that grows while it is read }
    eCount := 0;
    head := 0;
    while head < work.Count do
    begin
      key := work[head];
      Inc(head);
      if not idx.TryGetValue(key, srcIdx) then srcIdx := -1;
      deps.Clear;
      FGraph.Dependents(Integer(key shr 16), Integer(key and $FFFF), deps);
      for j := 0 to deps.Count - 1 do
      begin
        dkey := deps[j];
        dst := Place(dkey, c2);
        if (dst >= 0) and (srcIdx >= 0) then AddEdge(srcIdx, dst);
      end;
    end;
    m := keys.Count;

    { 4. calculate in the order of the dependencies }
    SetLength(indeg, m);
    SetLength(start, m + 1);
    SetLength(adj, eCount);
    SetLength(queue, m);
    SetLength(done, m);
    for i := 0 to eCount - 1 do
    begin
      Inc(indeg[eTo[i]]);
      Inc(start[eFrom[i] + 1]);
    end;
    for i := 1 to m do Inc(start[i], start[i - 1]);
    SetLength(pos, m);
    for i := 0 to m - 1 do pos[i] := start[i];
    for i := 0 to eCount - 1 do
    begin
      adj[pos[eFrom[i]]] := eTo[i];
      Inc(pos[eFrom[i]]);
    end;
    head := 0;
    tail := 0;
    for i := 0 to m - 1 do
      if indeg[i] = 0 then
      begin
        queue[tail] := i;
        Inc(tail);
      end;
    while head < tail do
    begin
      i := queue[head];
      Inc(head);
      cell := TCell(cellList[i]);
      if cell.Dirty then
      begin
        cell.Val := cell.Formula.Eval(FSource);
        cell.Dirty := False;
      end;
      done[i] := True;
      for j := start[i] to start[i + 1] - 1 do
      begin
        dst := adj[j];
        Dec(indeg[dst]);
        if indeg[dst] = 0 then
        begin
          queue[tail] := dst;
          Inc(tail);
        end;
      end;
    end;

    { 5. what is left is in a circle or depends on one: on demand, with the iterations }
    for i := 0 to m - 1 do
      if not done[i] then rest.Add(cellList[i]);
    if rest.Count > 0 then
    begin
      rest.Sort(@ByRow);
      for it := 1 to FSheet.Iterations do
      begin
        if it > 1 then
          for i := 0 to rest.Count - 1 do TCell(rest[i]).Dirty := True;
        for i := 0 to rest.Count - 1 do Evaluate(TCell(rest[i]));
      end;
    end;
    for i := 0 to m - 1 do TCell(cellList[i]).Dirty := False;
  finally
    seen.Free;
    idx.Free;
    changed.Free;
    deps.Free;
    work.Free;
    keys.Free;
    rest.Free;
    cellList.Free;
    all.Free;
  end;
end;

procedure TCalc.Recalc;
begin
  if FSheet.RecalcOrder = roNatural then RunNatural(True) else RunSweeps;
end;

procedure TCalc.RecalcChanged;
begin
  if FSheet.RecalcOrder = roNatural then RunNatural(False) else RunSweeps;
end;

procedure TCalc.SheetChanged;
begin
  if not FSheet.Changed then exit;
  FSheet.Changed := False;
  if FSheet.RecalcManual then NeedsCalc := True else RecalcChanged;
end;

end.
