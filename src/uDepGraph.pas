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

  A single cell reference is kept under the key of the cell.  A range is kept in
  blocks of 128 rows (a range that is taller than that spans several blocks; a very
  tall one is in a list of its own), so asking about a cell looks at one block.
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
    Sheet: Integer;
    R1, C1, R2, C2: Integer;      { a range entry; for a point entry unused }
  end;

  TDepVec = class
  public
    Items: array of TDepEntry;
    Count: Integer;
    procedure Add(const e: TDepEntry);
  end;

  TFormulaReg = record
    Ver: Integer;
    Volatile: Boolean;
  end;

  TInt64Array = array of Int64;
  TKeyList = specialize TList<Int64>;
  TRegMap = specialize TDictionary<Int64, TFormulaReg>;
  TVecMap = specialize TDictionary<Int64, TDepVec>;
  TBlockMap = specialize TDictionary<Int64, TDepVec>;

  TDepGraph = class
  private
    FReg: TRegMap;
    FPoint: TVecMap;
    FBlocks: TBlockMap;
    FBig: TDepVec;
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
    { the keys of the formulas that use cell (r, c) of a sheet, each once per reference }
    procedure Dependents(sheet, r, c: Integer; d: TKeyList);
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
  FBlocks := TBlockMap.Create;
  FBig := TDepVec.Create;
end;

destructor TDepGraph.Destroy;
begin
  Clear;
  FReg.Free;
  FPoint.Free;
  FBlocks.Free;
  FBig.Free;
  inherited Destroy;
end;

procedure TDepGraph.Clear;
var
  v: TDepVec;
begin
  for v in FPoint.Values do v.Free;
  FPoint.Clear;
  for v in FBlocks.Values do v.Free;
  FBlocks.Clear;
  FBig.Count := 0;
  SetLength(FBig.Items, 0);
  FReg.Clear;
  FStale := 0;
end;

procedure TDepGraph.AddRange(f: Int64; ver, sheet, r1, c1, r2, c2: Integer);
var
  e: TDepEntry;
  v: TDepVec;
  b, b1, b2: Integer;
begin
  e.Formula := f;
  e.Ver := ver;
  e.Sheet := sheet;
  e.R1 := r1; e.C1 := c1; e.R2 := r2; e.C2 := c2;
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
  b1 := (r1 - 1) div BlockRows;
  b2 := (r2 - 1) div BlockRows;
  if b2 - b1 >= MaxBlocksPerRange then
  begin
    FBig.Add(e);
    exit;
  end;
  for b := b1 to b2 do
  begin
    if not FBlocks.TryGetValue((Int64(sheet) shl 24) or b, v) then
    begin
      v := TDepVec.Create;
      FBlocks.Add((Int64(sheet) shl 24) or b, v);
    end;
    v.Add(e);
  end;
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

procedure TDepGraph.Dependents(sheet, r, c: Integer; d: TKeyList);
var
  v: TDepVec;
  e: TDepEntry;
  reg: TFormulaReg;

  procedure Scan(vec: TDepVec; ranges: Boolean);
  var
    j: Integer;
  begin
    for j := 0 to vec.Count - 1 do
    begin
      e := vec.Items[j];
      if ranges and ((e.Sheet <> sheet) or (r < e.R1) or (r > e.R2) or (c < e.C1) or (c > e.C2)) then continue;
      if FReg.TryGetValue(e.Formula, reg) and (reg.Ver = e.Ver) then d.Add(e.Formula);
    end;
  end;

begin
  if FPoint.TryGetValue(CellKey(sheet, r, c), v) then Scan(v, False);
  if FBlocks.TryGetValue((Int64(sheet) shl 24) or ((r - 1) div BlockRows), v) then Scan(v, True);
  if FBig.Count > 0 then Scan(FBig, True);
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
