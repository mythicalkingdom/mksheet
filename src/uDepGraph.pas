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

{ Which formula cells depend on which cells: the index the calculator uses to find
  what a change affects.  A formula is registered with the cells and ranges it refers
  to; the question asked is the other way round: "which formulas use cell (r, c)?".

  A single cell reference is kept under the key of the cell.  Each different range is
  kept once, with the list of the formulas that use it: thousands of formulas that
  look through the same columns are one entry, to be searched and to be calculated
  after.  The ranges are found by blocks of 128 rows (a range that is taller than
  that is in several blocks; a very tall one is in a list of its own), so asking
  about a cell looks at one block.
  A formula that is registered again, or removed, does not take its old entries away:
  they carry the number of the registration and are ignored (and thrown away on a
  rebuild) once the formula has another. }
unit uDepGraph;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, Generics.Collections, uFormula;

type
  { resolves a range name for the formulas that use it }
  TNameResolver = function(sheet, row, col: Integer; const name: string; out onSheet, r1, c1, r2, c2: Integer): Boolean of object;
  { the formula a name stands for, when it names no cells; nil: none }
  TNamedOf = function(sheet: Integer; const name: string): TFormula of object;

  TDepEntry = record
    Formula: Int64;
    Ver: Integer;
  end;

  TDepVec = class
  public
    Items: array of TDepEntry;
    Count: Integer;
    procedure Add(const e: TDepEntry);
  end;

  TRangeRef = record
    Sheet, R1, C1, R2, C2: Integer;
  end;

  { one range and the formulas that use it }
  TRangeUse = record
    Area: TRangeRef;
    Users: TDepVec;
  end;

  TRangeList = specialize TList<Integer>;       { places in the graph's ranges }

  TFormulaReg = record
    Ver: Integer;
    Volatile: Boolean;
  end;

  TInt64Array = array of Int64;
  TKeyList = specialize TList<Int64>;
  TRegMap = specialize TDictionary<Int64, TFormulaReg>;
  TVecMap = specialize TDictionary<Int64, TDepVec>;
  TBlockMap = specialize TDictionary<Int64, TRangeList>;
  TRangeMap = specialize TDictionary<TRangeRef, Integer>;

  TDepGraph = class
  private
    FReg: TRegMap;
    FPoint: TVecMap;
    FRanges: array of TRangeUse;
    FRangeCount: Integer;
    FRangeIds: TRangeMap;
    FBlocks: TBlockMap;           { which ranges reach into a block of rows }
    FBig: TRangeList;             { the very tall ones }
    FResolve: TNameResolver;
    FNamed: TNamedOf;
    FStale: Integer;
    FVer: Integer;
    procedure AddRange(f: Int64; ver, sheet, r1, c1, r2, c2: Integer);
  public
    property Named: TNamedOf read FNamed write FNamed;
    constructor Create(resolve: TNameResolver);
    destructor Destroy; override;
    procedure Clear;
    { (re)register the formula of the cell with this key }
    procedure Add(key: Int64; f: TFormula);
    procedure Remove(key: Int64);
    function IsRegistered(key: Int64): Boolean;
    { who uses cell (r, c) of a sheet: in d the keys of the formulas that name it by itself, in ranges the ranges that
      hold it (RangeUsers gives the formulas of one) }
    procedure Dependents(sheet, r, c: Integer; d: TKeyList; ranges: TRangeList);
    procedure RangeUsers(range: Integer; d: TKeyList);
    property RangeCount: Integer read FRangeCount;
    function VolatileKeys: TInt64Array;
    property Stale: Integer read FStale;
    function Live: Integer;
  end;

implementation

const
  BlockRows = 128;
  MaxBlocksPerRange = 64;

function CellKey(sheet, r, c: Integer): Int64; inline;
begin
  Result := (Int64(sheet) shl 40) or (Int64(r) shl 16) or c;
end;

procedure TDepVec.Add(const e: TDepEntry);
begin
  if Count = Length(Items) then SetLength(Items, Count * 2 + 4);
  Items[Count] := e;
  Inc(Count);
end;

type
  TCollect = class(TRefCollector)
  public
    G: TDepGraph;
    Key: Int64;
    Ver: Integer;
    Volatile: Boolean;
    Resolve: TNameResolver;
    Named: TNamedOf;
    Depth: Integer;
    procedure AddCell(r, c: Integer); override;
    procedure AddRange(r1, c1, r2, c2: Integer); override;
    procedure AddCellOn(sheet, r, c: Integer); override;
    procedure AddRangeOn(sheet, r1, c1, r2, c2: Integer); override;
    procedure AddName(const name: string); override;
    procedure AddVolatile; override;
  end;

{ ------------------------------------------------------------------ the collector }

procedure TCollect.AddCell(r, c: Integer);
begin
  AddRangeOn(0, r, c, r, c);
end;

procedure TCollect.AddRange(r1, c1, r2, c2: Integer);
begin
  AddRangeOn(0, r1, c1, r2, c2);
end;

procedure TCollect.AddCellOn(sheet, r, c: Integer);
begin
  AddRangeOn(sheet, r, c, r, c);
end;

procedure TCollect.AddRangeOn(sheet, r1, c1, r2, c2: Integer);
begin
  if sheet = 0 then sheet := Integer(Key shr 40);
  G.AddRange(Key, Ver, sheet, r1, c1, r2, c2);
end;

procedure TCollect.AddName(const name: string);
var
  onSheet, r1, c1, r2, c2: Integer;
  f: TFormula;
begin
  if Assigned(Resolve) and Resolve(Integer(Key shr 40), Integer((Key shr 16) and $FFFFFF), Integer(Key and $FFFF), name, onSheet, r1, c1, r2, c2) then
    G.AddRange(Key, Ver, onSheet, r1, c1, r2, c2)
  else if Assigned(Named) and (Depth < 16) then
  begin
    f := Named(Integer(Key shr 40), name);
    if f = nil then exit;
    Inc(Depth);
    f.CollectRefs(Self);
    Dec(Depth);
  end;
end;

procedure TCollect.AddVolatile;
begin
  Volatile := True;
end;

{ ------------------------------------------------------------------ the graph }

constructor TDepGraph.Create(resolve: TNameResolver);
begin
  inherited Create;
  FResolve := resolve;
  FReg := TRegMap.Create;
  FPoint := TVecMap.Create;
  FRangeIds := TRangeMap.Create;
  FBlocks := TBlockMap.Create;
  FBig := TRangeList.Create;
end;

destructor TDepGraph.Destroy;
begin
  Clear;
  FReg.Free;
  FPoint.Free;
  FBlocks.Free;
  FBig.Free;
  FRangeIds.Free;
  inherited Destroy;
end;

procedure TDepGraph.Clear;
var
  v: TDepVec;
  l: TRangeList;
  i: Integer;
begin
  for v in FPoint.Values do v.Free;
  FPoint.Clear;
  for l in FBlocks.Values do l.Free;
  FBlocks.Clear;
  FBig.Clear;
  for i := 0 to FRangeCount - 1 do FRanges[i].Users.Free;
  SetLength(FRanges, 0);
  FRangeCount := 0;
  FRangeIds.Clear;
  FReg.Clear;
  FStale := 0;
end;

procedure TDepGraph.AddRange(f: Int64; ver, sheet, r1, c1, r2, c2: Integer);
var
  e: TDepEntry;
  v: TDepVec;
  l: TRangeList;
  a: TRangeRef;
  id, b, b1, b2: Integer;
begin
  e.Formula := f;
  e.Ver := ver;
  if (r1 = r2) and (c1 = c2) then
  begin
    if not FPoint.TryGetValue(CellKey(sheet, r1, c1), v) then
    begin
      v := TDepVec.Create;
      FPoint.Add(CellKey(sheet, r1, c1), v);
    end;
    v.Add(e);
    exit;
  end;
  a.Sheet := sheet;
  a.R1 := r1; a.C1 := c1; a.R2 := r2; a.C2 := c2;
  if not FRangeIds.TryGetValue(a, id) then
  begin
    id := FRangeCount;
    if id = Length(FRanges) then SetLength(FRanges, id * 2 + 16);
    FRanges[id].Area := a;
    FRanges[id].Users := TDepVec.Create;
    Inc(FRangeCount);
    FRangeIds.Add(a, id);
    b1 := (r1 - 1) div BlockRows;
    b2 := (r2 - 1) div BlockRows;
    if b2 - b1 >= MaxBlocksPerRange then FBig.Add(id)
    else
      for b := b1 to b2 do
      begin
        if not FBlocks.TryGetValue((Int64(sheet) shl 24) or b, l) then
        begin
          l := TRangeList.Create;
          FBlocks.Add((Int64(sheet) shl 24) or b, l);
        end;
        l.Add(id);
      end;
  end;
  FRanges[id].Users.Add(e);
end;

procedure TDepGraph.Add(key: Int64; f: TFormula);
var
  col: TCollect;
  reg: TFormulaReg;
begin
  if FReg.ContainsKey(key) then Inc(FStale);
  Inc(FVer);
  reg.Ver := FVer;
  col := TCollect.Create;
  try
    col.G := Self;
    col.Key := key;
    col.Ver := reg.Ver;
    col.Resolve := FResolve;
    col.Named := FNamed;
    f.CollectRefs(col);
    reg.Volatile := col.Volatile;
  finally
    col.Free;
  end;
  FReg.AddOrSetValue(key, reg);
end;

procedure TDepGraph.Remove(key: Int64);
begin
  if FReg.ContainsKey(key) then
  begin
    FReg.Remove(key);
    Inc(FStale);
  end;
end;

function TDepGraph.IsRegistered(key: Int64): Boolean;
begin
  Result := FReg.ContainsKey(key);
end;

function TDepGraph.Live: Integer;
begin
  Result := FReg.Count;
end;

procedure TDepGraph.RangeUsers(range: Integer; d: TKeyList);
var
  v: TDepVec;
  reg: TFormulaReg;
  j: Integer;
begin
  v := FRanges[range].Users;
  for j := 0 to v.Count - 1 do
    if FReg.TryGetValue(v.Items[j].Formula, reg) and (reg.Ver = v.Items[j].Ver) then d.Add(v.Items[j].Formula);
end;

procedure TDepGraph.Dependents(sheet, r, c: Integer; d: TKeyList; ranges: TRangeList);
var
  v: TDepVec;
  l: TRangeList;
  reg: TFormulaReg;
  j: Integer;

  procedure Look(list: TRangeList);
  var
    i, id: Integer;
  begin
    for i := 0 to list.Count - 1 do
    begin
      id := list[i];
      if (FRanges[id].Area.Sheet = sheet) and (r >= FRanges[id].Area.R1) and (r <= FRanges[id].Area.R2) and
        (c >= FRanges[id].Area.C1) and (c <= FRanges[id].Area.C2) then ranges.Add(id);
    end;
  end;

begin
  if FPoint.TryGetValue(CellKey(sheet, r, c), v) then
    for j := 0 to v.Count - 1 do
      if FReg.TryGetValue(v.Items[j].Formula, reg) and (reg.Ver = v.Items[j].Ver) then d.Add(v.Items[j].Formula);
  if FBlocks.TryGetValue((Int64(sheet) shl 24) or ((r - 1) div BlockRows), l) then Look(l);
  Look(FBig);
end;

function TDepGraph.VolatileKeys: TInt64Array;
var
  p: TRegMap.TDictionaryPair;
  n: Integer;
begin
  SetLength(Result, 0);
  n := 0;
  for p in FReg do
    if p.Value.Volatile then
    begin
      SetLength(Result, n + 1);
      Result[n] := p.Key;
      Inc(n);
    end;
end;

end.
