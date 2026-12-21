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


{ Entering a formula by pointing: while a formula is typed, a click or the arrow keys on a cell put its address into the text.
  This unit is the text side of that (no GUI): where a reference may go, which reference is at the caret, what text a cell or a
  block of cells becomes, the cycle of F4 (A1, $A$1, A$1, $A1), and the references of a formula for showing them in colour.
  OpenFormula spelling: A1, $A$1, A1:B2, Sheet2.A1, 'My sheet'.A1:B3. }
unit uPointing;
{$mode objfpc}{$H+}

interface

type
  TRefSpan = record
    Start, Stop: Integer;            { 1-based, Stop is one past the end; the sheet prefix is part of it }
    Sheet: string;                   { as written with its dot, '' for the own sheet }
    R1, C1, R2, C2: Integer;         { 1-based; the second pair equals the first for one cell }
    IsRange: Boolean;
    AbsC1, AbsR1, AbsC2, AbsR2: Boolean;
  end;
  TRefSpans = array of TRefSpan;

{ the references of a formula, not those inside text in quotes }
function FindReferences(const text: string): TRefSpans;

{ may a cell address be put at the caret? (the text is a formula: it starts with =, + or -, and the caret is after = ( , ; or an operator, or at a reference) }
function CanPoint(const text: string; caret: Integer): Boolean;

{ the part of the text that a new address replaces: the reference at the caret, or nothing at the caret }
procedure PointSpan(const text: string; caret: Integer; out start, stop: Integer);

{ the text of a block (r1, c1, r2, c2 as given; swapped when needed); flags and sheet of the reference it replaces are kept
  when old is given }
function ReferenceText(r1, c1, r2, c2: Integer; const old: TRefSpan; useOld: Boolean; const sheet: string = ''): string;

{ F4: the reference at the caret goes through A1, $A$1, A$1, $A1; False when the caret is not at a reference }
function CycleReference(var text: string; var caret: Integer): Boolean;

implementation

uses SysUtils, uLimits;

function IsIdent(c: Char): Boolean;
begin
  Result := c in ['A'..'Z', 'a'..'z', '0'..'9', '_'];
end;

{ a cell address at i: [$]letters[$]digits; i moves past it }
function ParseCell(const t: string; var i: Integer; out r, c: Integer; out ac, ar: Boolean): Boolean;
var
  j, n: Integer;
begin
  Result := False;
  j := i;
  ac := False; ar := False;
  if (j <= Length(t)) and (t[j] = '$') then begin ac := True; Inc(j); end;
  c := 0;
  n := 0;
  while (j <= Length(t)) and (t[j] in ['A'..'Z', 'a'..'z']) do
  begin
    c := c * 26 + Ord(UpCase(t[j])) - 64;
    Inc(j);
    Inc(n);
    if n > 3 then Exit;
  end;
  if n = 0 then Exit;
  if (j <= Length(t)) and (t[j] = '$') then begin ar := True; Inc(j); end;
  r := 0;
  n := 0;
  while (j <= Length(t)) and (t[j] in ['0'..'9']) do
  begin
    r := r * 10 + Ord(t[j]) - 48;
    Inc(j);
    Inc(n);
    if n > 7 then Exit;
  end;
  if n = 0 then Exit;
  if (j <= Length(t)) and (IsIdent(t[j]) or (t[j] = '(') or (t[j] = '!')) then Exit;
  if (c < 1) or (c > HardMaxCol) or (r < 1) or (r > HardMaxRow) then Exit;
  i := j;
  Result := True;
end;

{ Sheet. or 'Sheet name'. at i }
function ParseSheet(const t: string; var i: Integer; out sheet: string): Boolean;
var
  j: Integer;
begin
  Result := False;
  sheet := '';
  j := i;
  if (j <= Length(t)) and (t[j] = '''') then
  begin
    Inc(j);
    while j <= Length(t) do
    begin
      if t[j] = '''' then
      begin
        if (j < Length(t)) and (t[j + 1] = '''') then begin Inc(j, 2); Continue; end;
        Break;
      end;
      Inc(j);
    end;
    if (j > Length(t)) or (j >= Length(t)) or (t[j + 1] <> '.') then Exit;
    sheet := Copy(t, i, j - i + 2);
    i := j + 2;
    Exit(True);
  end;
  if (j <= Length(t)) and (t[j] = '$') then Inc(j);
  if (j > Length(t)) or not (t[j] in ['A'..'Z', 'a'..'z', '_']) then Exit;
  while (j <= Length(t)) and IsIdent(t[j]) do Inc(j);
  if (j > Length(t)) or (t[j] <> '.') then Exit;
  sheet := Copy(t, i, j - i + 1);
  i := j + 1;
  Result := True;
end;

function FindReferences(const text: string): TRefSpans;
var
  i, j, k, n, s: Integer;
  sp: TRefSpan;
  sheet, sheet2: string;
  ok: Boolean;
begin
  SetLength(Result, 0);
  n := 0;
  i := 1;
  while i <= Length(text) do
  begin
    if text[i] = '"' then
    begin
      Inc(i);
      while i <= Length(text) do
      begin
        if text[i] = '"' then
        begin
          if (i < Length(text)) and (text[i + 1] = '"') then begin Inc(i, 2); Continue; end;
          Break;
        end;
        Inc(i);
      end;
      Inc(i);
      Continue;
    end;
    if (text[i] in ['A'..'Z', 'a'..'z', '$', '''', '_']) and ((i = 1) or not (IsIdent(text[i - 1]) or (text[i - 1] = '.'))) then
    begin
      s := i;
      j := i;
      sheet := '';
      FillChar(sp, SizeOf(sp), 0);
      ParseSheet(text, j, sheet);
      ok := ParseCell(text, j, sp.R1, sp.C1, sp.AbsC1, sp.AbsR1);
      if ok then
      begin
        sp.Start := s;
        sp.Sheet := sheet;
        sp.R2 := sp.R1; sp.C2 := sp.C1; sp.AbsC2 := sp.AbsC1; sp.AbsR2 := sp.AbsR1;
        if (j <= Length(text)) and (text[j] = ':') then
        begin
          k := j + 1;
          ParseSheet(text, k, sheet2);
          if ParseCell(text, k, sp.R2, sp.C2, sp.AbsC2, sp.AbsR2) then
          begin
            sp.IsRange := True;
            j := k;
          end;
        end;
        sp.Stop := j;
        SetLength(Result, n + 1);
        Result[n] := sp;
        Inc(n);
        i := j;
        Continue;
      end;
      { not a reference: skip the word }
      Inc(i);
      while (i <= Length(text)) and IsIdent(text[i]) do Inc(i);
      Continue;
    end;
    Inc(i);
  end;
end;

function InString(const text: string; caret: Integer): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 1 to caret - 1 do
    if (i <= Length(text)) and (text[i] = '"') then Result := not Result;
end;

procedure PointSpan(const text: string; caret: Integer; out start, stop: Integer);
var
  refs: TRefSpans;
  i: Integer;
begin
  start := caret;
  stop := caret;
  refs := FindReferences(text);
  for i := 0 to High(refs) do
    if (caret >= refs[i].Start) and (caret <= refs[i].Stop) then
    begin
      start := refs[i].Start;
      stop := refs[i].Stop;
      Exit;
    end;
end;

function CanPoint(const text: string; caret: Integer): Boolean;
var
  s, e, i: Integer;
begin
  Result := False;
  if (text = '') or not (text[1] in ['=', '+', '-', '@']) or (caret < 2) then Exit;       { + - and @ start a formula too }
  if InString(text, caret) then Exit;
  PointSpan(text, caret, s, e);
  if e > s then Exit(True);
  i := caret - 1;
  while (i >= 1) and (text[i] = ' ') do Dec(i);
  if i < 1 then Exit;
  Result := text[i] in ['=', '(', ',', ';', '+', '-', '*', '/', '^', '&', '<', '>', ':'];
end;

function AddrText(r, c: Integer; ac, ar: Boolean): string;
begin
  Result := '';
  if ac then Result := '$';
  Result := Result + ColName(c);
  if ar then Result := Result + '$';
  Result := Result + IntToStr(r);
end;

function ReferenceText(r1, c1, r2, c2: Integer; const old: TRefSpan; useOld: Boolean; const sheet: string): string;
var
  t: Integer;
  ac1, ar1, ac2, ar2: Boolean;
  sh: string;
begin
  if r2 < r1 then begin t := r1; r1 := r2; r2 := t; end;
  if c2 < c1 then begin t := c1; c1 := c2; c2 := t; end;
  ac1 := False; ar1 := False; ac2 := False; ar2 := False;
  sh := sheet;
  if useOld then
  begin
    ac1 := old.AbsC1; ar1 := old.AbsR1;
    if old.IsRange then begin ac2 := old.AbsC2; ar2 := old.AbsR2; end else begin ac2 := ac1; ar2 := ar1; end;
    if sh = '' then sh := old.Sheet;
  end;
  Result := sh + AddrText(r1, c1, ac1, ar1);
  if (r1 <> r2) or (c1 <> c2) then Result := Result + ':' + AddrText(r2, c2, ac2, ar2);
end;

function CycleReference(var text: string; var caret: Integer): Boolean;
var
  refs: TRefSpans;
  i: Integer;
  sp: TRefSpan;
  ac, ar: Boolean;
  nt: string;
begin
  Result := False;
  refs := FindReferences(text);
  for i := 0 to High(refs) do
    if (caret >= refs[i].Start) and (caret <= refs[i].Stop) then
    begin
      sp := refs[i];
      { A1 -> $A$1 -> A$1 -> $A1 -> A1 }
      if (not sp.AbsC1) and (not sp.AbsR1) then begin ac := True; ar := True; end
      else if sp.AbsC1 and sp.AbsR1 then begin ac := False; ar := True; end
      else if (not sp.AbsC1) and sp.AbsR1 then begin ac := True; ar := False; end
      else begin ac := False; ar := False; end;
      sp.AbsC1 := ac; sp.AbsR1 := ar;
      sp.AbsC2 := ac; sp.AbsR2 := ar;
      nt := ReferenceText(sp.R1, sp.C1, sp.R2, sp.C2, sp, True);
      text := Copy(text, 1, refs[i].Start - 1) + nt + Copy(text, refs[i].Stop, MaxInt);
      caret := refs[i].Start + Length(nt);
      Exit(True);
    end;
end;

end.
