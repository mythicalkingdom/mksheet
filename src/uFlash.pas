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

{ Filling a column by example: what is typed beside some rows is taken apart into pieces of the other columns (a whole
  entry, a word, a run of digits or letters, the first or last few characters, in capitals or not) and fixed text, so
  that the same pieces put together give every example.  The other rows then get theirs the same way. }
unit uFlash;
{$mode objfpc}{$H+}

interface

uses SysUtils;

type
  TFlashRow = array of string;

{ rows: what the other columns hold, line by line; given: what has been typed in the column being filled ('' to be
  filled).  results gets a value for every line that was empty and can be made.  False when no rule fits. }
function FlashFill(const rows: array of TFlashRow; const given: array of string; out results: TFlashRow): Boolean;

implementation

uses Classes;

type
  TPick = (pkWhole, pkWord, pkWordEnd, pkDigits, pkLetters, pkFirst, pkLast,
    pkMid);     { N: 100 times where it starts, plus how many }
  TCasing = (csAsIs, csUpper, csLower, csProper);
  TAtom = record
    Col: Integer;
    Pick: TPick;
    N: Integer;
    Casing: TCasing;
    Cost: Integer;
  end;

const
  LiteralCost = 9;
  MaxExamples = 8;

{ the n-th run (from 1) of characters of a set; fromEnd counts from the other end }
function Run_(const s: string; kind, n: Integer; fromEnd: Boolean): string;
var
  runs: TStringList;
  i, start: Integer;

  function InSet(c: Char): Boolean;
  begin
    case kind of
      0: Result := c in ['A'..'Z', 'a'..'z', '0'..'9', #128..#255, ''''];
      1: Result := c in ['0'..'9'];
    else
      Result := c in ['A'..'Z', 'a'..'z', #128..#255];
    end;
  end;

begin
  Result := '';
  runs := TStringList.Create;
  try
    i := 1;
    while i <= Length(s) do
      if InSet(s[i]) then
      begin
        start := i;
        while (i <= Length(s)) and InSet(s[i]) do Inc(i);
        runs.Add(Copy(s, start, i - start));
      end
      else Inc(i);
    if n <= runs.Count then
      if fromEnd then Result := runs[runs.Count - n] else Result := runs[n - 1];
  finally
    runs.Free;
  end;
end;

function Proper(const s: string): string;
var
  u: UnicodeString;
  i: Integer;
  first: Boolean;
begin
  u := UTF8Decode(s);
  first := True;
  for i := 1 to Length(u) do
  begin
    if first then u[i] := UnicodeUpperCase(u[i])[1] else u[i] := UnicodeLowerCase(u[i])[1];
    first := (Ord(u[i]) < 128) and not (Chr(Ord(u[i])) in ['A'..'Z', 'a'..'z', '0'..'9', '''']);
  end;
  Result := UTF8Encode(u);
end;

function Value(const a: TAtom; const row: TFlashRow): string;
var
  s: string;
  u: UnicodeString;
begin
  Result := '';
  if a.Col > High(row) then exit;
  s := row[a.Col];
  case a.Pick of
    pkWhole: Result := s;
    pkWord: Result := Run_(s, 0, a.N, False);
    pkWordEnd: Result := Run_(s, 0, a.N, True);
    pkDigits: Result := Run_(s, 1, a.N, False);
    pkLetters: Result := Run_(s, 2, a.N, False);
    pkFirst, pkLast:
      begin
        u := UTF8Decode(s);
        if Length(u) < a.N then exit;
        if a.Pick = pkFirst then Result := UTF8Encode(Copy(u, 1, a.N))
        else Result := UTF8Encode(Copy(u, Length(u) - a.N + 1, a.N));
      end;
    pkMid:
      begin
        u := UTF8Decode(s);
        if Length(u) >= a.N div 100 + a.N mod 100 - 1 then Result := UTF8Encode(Copy(u, a.N div 100, a.N mod 100));
      end;
  end;
  case a.Casing of
    csUpper: Result := UTF8Encode(UnicodeUpperCase(UTF8Decode(Result)));
    csLower: Result := UTF8Encode(UnicodeLowerCase(UTF8Decode(Result)));
    csProper: Result := Proper(Result);
  end;
end;

{ the first letter of each of the first words of an entry: an initial }
type
  TPart = record
    IsText: Boolean;
    Text: string;
    Atom: TAtom;
    Initial: Boolean;       { only the first character of the atom's value }
  end;

function FirstChar(const s: string): string;
var
  u: UnicodeString;
begin
  u := UTF8Decode(s);
  Result := UTF8Encode(Copy(u, 1, 1));
end;

function PartValue(const p: TPart; const row: TFlashRow): string;
begin
  if p.IsText then exit(p.Text);
  Result := Value(p.Atom, row);
  if p.Initial then Result := FirstChar(Result);
end;

function FlashFill(const rows: array of TFlashRow; const given: array of string; out results: TFlashRow): Boolean;
var
  atoms: array of TPart;
  ex: array of Integer;         { the rows that have an example }
  values: array of array of string;   { atom, example }
  stack, best: array of TPart;
  bestCost, steps, cols, i, j, n, e: Integer;
  dead: TStringList;
  s: string;
  ok, anyAtom: Boolean;

  procedure AddAtom(col: Integer; pick: TPick; n_, cost: Integer; initial: Boolean);
  var
    c: TCasing;
    p: TPart;
    k, m: Integer;
    v: array of string;
    same, empty: Boolean;
  begin
    for c := Low(TCasing) to High(TCasing) do
    begin
      p := Default(TPart);
      p.Atom.Col := col;
      p.Atom.Pick := pick;
      p.Atom.N := n_;
      p.Atom.Casing := c;
      p.Atom.Cost := cost;
      if c <> csAsIs then Inc(p.Atom.Cost);
      p.Initial := initial;
      SetLength(v, Length(ex));
      empty := False;
      for k := 0 to High(ex) do
      begin
        v[k] := PartValue(p, rows[ex[k]]);
        if (v[k] = '') or (Pos(v[k], given[ex[k]]) = 0) then empty := True;
      end;
      if empty then continue;
      { one that gives the same in every example as a cheaper one adds nothing }
      same := False;
      for m := 0 to High(atoms) do
      begin
        same := True;
        for k := 0 to High(ex) do
          if values[m][k] <> v[k] then same := False;
        if same and (atoms[m].Atom.Cost <= p.Atom.Cost) then break;
        same := False;
      end;
      if same then continue;
      SetLength(atoms, Length(atoms) + 1);
      SetLength(values, Length(atoms));
      atoms[High(atoms)] := p;
      values[High(atoms)] := Copy(v);
    end;
  end;

  procedure Search(const at: array of Integer; cost, depth: Integer);
  var
    k, m: Integer;
    next: array of Integer;
    done, fits, joined: Boolean;
    key: string;
    ch: Char;
    p: TPart;
  begin
    if (cost >= bestCost) or (depth > 40) then exit;
    Dec(steps);
    if steps < 0 then exit;
    done := True;
    for k := 0 to High(ex) do
      if at[k] <= Length(given[ex[k]]) then done := False;
    if done then
    begin
      bestCost := cost;
      best := Copy(stack, 0, depth);
      exit;
    end;
    key := '';
    for k := 0 to High(ex) do key := key + IntToStr(at[k]) + ',';
    m := dead.IndexOf(key);
    if (m >= 0) and (PtrInt(dead.Objects[m]) <= cost) then exit;
    if m >= 0 then dead.Objects[m] := TObject(PtrInt(cost)) else dead.AddObject(key, TObject(PtrInt(cost)));
    SetLength(next, Length(ex));
    for m := 0 to High(atoms) do
    begin
      fits := True;
      for k := 0 to High(ex) do
      begin
        if Copy(given[ex[k]], at[k], Length(values[m][k])) <> values[m][k] then
        begin
          fits := False;
          break;
        end;
        next[k] := at[k] + Length(values[m][k]);
      end;
      if not fits then continue;
      if Length(stack) <= depth then SetLength(stack, depth + 8);
      stack[depth] := atoms[m];
      Search(next, cost + atoms[m].Atom.Cost, depth + 1);
    end;
    { fixed text: the same character next in every example }
    fits := at[0] <= Length(given[ex[0]]);
    if not fits then exit;
    ch := given[ex[0]][at[0]];
    for k := 0 to High(ex) do
    begin
      if (at[k] > Length(given[ex[k]])) or (given[ex[k]][at[k]] <> ch) then exit;
      next[k] := at[k] + 1;
    end;
    p := Default(TPart);
    p.IsText := True;
    p.Text := ch;
    if Length(stack) <= depth then SetLength(stack, depth + 8);
    stack[depth] := p;
    { punctuation costs little to set between pieces; letters and figures that must be typed cost more }
    if ch in ['A'..'Z', 'a'..'z', '0'..'9'] then Search(next, cost + LiteralCost, depth + 1)
    else Search(next, cost + 2, depth + 1);
  end;

var
  start: array of Integer;
  k: Integer;
begin
  Result := False;
  results := nil;
  ex := nil;
  cols := 0;
  for i := 0 to High(rows) do
    if Length(rows[i]) > cols then cols := Length(rows[i]);
  for i := 0 to High(given) do
    if (given[i] <> '') and (Length(ex) < MaxExamples) and (Length(given[i]) <= 200) then
    begin
      SetLength(ex, Length(ex) + 1);
      ex[High(ex)] := i;
    end;
  if (Length(ex) = 0) or (cols = 0) then exit;
  atoms := nil;
  values := nil;
  for i := 0 to cols - 1 do
  begin
    AddAtom(i, pkWhole, 0, 2, False);
    { the first word and the last are what is most often meant }
    AddAtom(i, pkWord, 1, 3, False);
    AddAtom(i, pkWordEnd, 1, 3, False);
    for n := 2 to 4 do AddAtom(i, pkWord, n, 4, False);
    AddAtom(i, pkWordEnd, 2, 4, False);
    for n := 1 to 3 do AddAtom(i, pkDigits, n, 4, False);
    for n := 1 to 3 do AddAtom(i, pkLetters, n, 4, False);
    for n := 1 to 3 do AddAtom(i, pkWord, n, 5, True);
    AddAtom(i, pkWordEnd, 1, 5, True);
    for n := 2 to 6 do
    begin
      AddAtom(i, pkFirst, n, 10, False);
      AddAtom(i, pkLast, n, 10, False);
    end;
    for n := 2 to 8 do
      for e := 2 to 4 do AddAtom(i, pkMid, n * 100 + e, 11, False);
  end;
  bestCost := MaxInt;
  steps := 60000;
  stack := nil;
  best := nil;
  dead := TStringList.Create;
  try
    dead.Sorted := True;
    dead.CaseSensitive := True;
    SetLength(start, Length(ex));
    for i := 0 to High(start) do start[i] := 1;
    Search(start, 0, 0);
  finally
    dead.Free;
  end;
  if bestCost = MaxInt then exit;
  { a rule that only types the same thing again has learnt nothing }
  anyAtom := False;
  for i := 0 to High(best) do
    if not best[i].IsText then anyAtom := True;
  if not anyAtom then exit;
  SetLength(results, Length(given));
  for i := 0 to High(given) do
  begin
    results[i] := '';
    if (given[i] <> '') or (i > High(rows)) then continue;
    s := '';
    ok := True;
    for k := 0 to High(best) do
    begin
      if not best[k].IsText and (PartValue(best[k], rows[i]) = '') then ok := False;
      s := s + PartValue(best[k], rows[i]);
    end;
    if ok then
    begin
      results[i] := s;
      Result := True;
    end;
  end;
end;

end.
