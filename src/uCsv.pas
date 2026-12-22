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

{ Text in, text out: comma, semicolon, tab or bar separated values (CSV, TSV and the text that
  a spreadsheet puts on the clipboard), and what a typed entry becomes.  For the OpenFormula
  dialect (FormulaDialect = fdOpen): a number is a number, = starts a formula, text keeps a
  leading apostrophe as its label mark. }
unit uCsv;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet;

type
  TCsvOptions = record
    Delimiter: Char;          { #0: find out from the text }
    Quote: Char;              { '"' }
    DetectNumbers: Boolean;   { numbers, percent, truth values, ISO dates and times become values }
    Formulas: Boolean;        { text starting with = is a formula }
    TrimSpaces: Boolean;
  end;

function DefaultCsvOptions: TCsvOptions;

{ the delimiter that fits the text best: tab, semicolon, comma or bar }
function GuessDelimiter(const text: string): Char;

{ splits the text into rows and fields; handles quotes, doubled quotes and line breaks inside quotes }
procedure ParseCsv(const text: string; delim, quote: Char; rows: TList);
{ rows: TList of TStringList (the caller frees them) }

{ what typing text into a cell means: the raw text to Put, and a number format for the cell
  (percent, date, time) or '' }
{ what is typed into a cell (not imported text): + or - at the start of something that is not a plain number makes a formula
  (+A1+B1 is =+A1+B1, -A1*2 is =-A1*2), +5 is 5; when it would not be a formula, or the sign is followed by a space
  (+44 20 7946, - item), it stays as typed.  The classic @SUM(A1..A3) is =SUM(A1:A3). }
function TypedEntry(const text: string): string;

{ 2026-12-31, with 18:00[:00] behind it or a time alone, as a day number }
function IsoToSerial(const s: string; out v: Double; out hasDate, hasTime: Boolean): Boolean;

function EntryToRaw(const text: string; detect, formulas: Boolean; out numFmt: string): string;

{ put the text into the sheet from cell (r0, c0); returns the number of cells written }
function PasteText(sh: TSheet; r0, c0: Integer; const text: string; const opt: TCsvOptions): Integer;
function LoadCsvText(sh: TSheet; const text: string; const opt: TCsvOptions): Integer;

{ the cells of a range as text (a row per line); shown: with the number formats, else the plain values }
function RangeToCsv(sh: TSheet; r1, c1, r2, c2: Integer; delim: Char; shown: Boolean): string;
function SheetToCsv(sh: TSheet; delim: Char; shown: Boolean): string;

{ the text of one cell }
function CellText(sh: TSheet; r, c: Integer; shown: Boolean): string;

implementation

uses uLimits, uFormula, uStyles, uNumFmt, uDates;

function DefaultCsvOptions: TCsvOptions;
begin
  Result.Delimiter := #0;
  Result.Quote := '"';
  Result.DetectNumbers := True;
  Result.Formulas := False;
  Result.TrimSpaces := False;
end;

function GuessDelimiter(const text: string): Char;
const
  Cands: array[0..3] of Char = (#9, ';', ',', '|');
var
  counts: array[0..3] of Integer;
  lines, i, k, best, bestN: Integer;
  q: Boolean;
  perLine: array[0..3] of Integer;
  consistent: array[0..3] of Boolean;
  firstSeen: array[0..3] of Integer;
  ln: Integer;
begin
  { count each candidate outside quotes, line by line (at most the first 20 lines) }
  for k := 0 to 3 do begin counts[k] := 0; perLine[k] := 0; consistent[k] := True; firstSeen[k] := -1; end;
  q := False;
  lines := 0;
  ln := 0;
  i := 1;
  while (i <= Length(text)) and (lines < 20) do
  begin
    if text[i] = '"' then q := not q
    else if not q then
    begin
      if text[i] = #10 then
      begin
        for k := 0 to 3 do
        begin
          if firstSeen[k] < 0 then firstSeen[k] := perLine[k]
          else if firstSeen[k] <> perLine[k] then consistent[k] := False;
          Inc(counts[k], perLine[k]);
          perLine[k] := 0;
        end;
        Inc(lines);
      end
      else
        for k := 0 to 3 do if text[i] = Cands[k] then Inc(perLine[k]);
    end;
    Inc(i);
  end;
  for k := 0 to 3 do
  begin
    if firstSeen[k] < 0 then firstSeen[k] := perLine[k];
    Inc(counts[k], perLine[k]);
  end;
  best := -1;
  bestN := 0;
  for k := 0 to 3 do
    if (counts[k] > 0) and consistent[k] and (firstSeen[k] > 0) and (counts[k] > bestN) then
    begin
      best := k;
      bestN := counts[k];
    end;
  if best < 0 then
    for k := 0 to 3 do
      if counts[k] > bestN then begin best := k; bestN := counts[k]; end;
  if best < 0 then Result := ',' else Result := Cands[best];
  ln := 0;
  if ln = 1 then;
end;

procedure ParseCsv(const text: string; delim, quote: Char; rows: TList);
var
  i, n: Integer;
  row: TStringList;
  field: string;
  inQ, wasQuoted, any: Boolean;

  procedure EndField;
  begin
    row.Add(field);
    field := '';
    wasQuoted := False;
  end;

  procedure EndRow;
  begin
    EndField;
    rows.Add(row);
    row := TStringList.Create;
    any := False;
  end;

begin
  n := Length(text);
  row := TStringList.Create;
  field := '';
  inQ := False;
  wasQuoted := False;
  any := False;
  i := 1;
  { a byte order mark }
  if Copy(text, 1, 3) = #$EF#$BB#$BF then i := 4;
  while i <= n do
  begin
    if inQ then
    begin
      if text[i] = quote then
      begin
        if (i < n) and (text[i + 1] = quote) then begin field := field + quote; Inc(i); end
        else inQ := False;
      end
      else
        field := field + text[i];
    end
    else if text[i] = quote then
    begin
      if field = '' then begin inQ := True; wasQuoted := True; any := True; end
      else field := field + text[i];
    end
    else if text[i] = delim then
    begin
      EndField;
      any := True;
    end
    else if text[i] = #13 then
    begin
      if (i < n) and (text[i + 1] = #10) then Inc(i);
      EndRow;
    end
    else if text[i] = #10 then
      EndRow
    else
    begin
      field := field + text[i];
      any := True;
    end;
    Inc(i);
  end;
  if any or (field <> '') or wasQuoted or (row.Count > 0) then EndRow;
  row.Free;
end;

function IsInt(const s: string; from, len: Integer): Boolean;
var
  i: Integer;
begin
  Result := (len > 0) and (from + len - 1 <= Length(s));
  if not Result then exit;
  for i := from to from + len - 1 do if not (s[i] in ['0'..'9']) then exit(False);
end;

{ yyyy-mm-dd, yyyy-mm-dd hh:mm[:ss], hh:mm[:ss] as a serial number }
function IsoToSerial(const s: string; out v: Double; out hasDate, hasTime: Boolean): Boolean;
var
  y, m, d, hh, mi, ss, p: Integer;
  t: string;
  day: TDateTime;
begin
  Result := False;
  hasDate := False;
  hasTime := False;
  v := 0;
  t := s;
  if (Length(t) >= 10) and IsInt(t, 1, 4) and (t[5] = '-') and IsInt(t, 6, 2) and (t[8] = '-') and IsInt(t, 9, 2) then
  begin
    y := StrToInt(Copy(t, 1, 4)); m := StrToInt(Copy(t, 6, 2)); d := StrToInt(Copy(t, 9, 2));
    if not TryEncodeDate(y, m, d, day) then exit;          { no 30th of February }
    v := day - EncodeDate(1899, 12, 30);
    hasDate := True;
    t := Copy(t, 11, MaxInt);
    if (t <> '') and (t[1] in [' ', 'T']) then t := Copy(t, 2, MaxInt) else if t <> '' then exit;
    if t = '' then exit(True);
  end;
  { time }
  p := Pos(':', t);
  if (p < 2) or (p > 3) or not IsInt(t, 1, p - 1) then exit;
  hh := StrToInt(Copy(t, 1, p - 1));
  if not IsInt(t, p + 1, 2) then exit;
  mi := StrToInt(Copy(t, p + 1, 2));
  ss := 0;
  if Length(t) > p + 2 then
  begin
    if (t[p + 3] <> ':') or not IsInt(t, p + 4, 2) or (Length(t) <> p + 5) then exit;
    ss := StrToInt(Copy(t, p + 4, 2));
  end;
  if (hh > 23) or (mi > 59) or (ss > 59) then exit;
  v := v + (hh * 3600 + mi * 60 + ss) / 86400;
  hasTime := True;
  Result := True;
end;

function TypedEntry(const text: string): string;
var
  d: Double;
  f: TFormula;
  perr, i: Integer;
  t: string;
  q: Boolean;
begin
  Result := text;
  if (FormulaDialect = fdOpen) and (Length(text) > 2) and (text[1] = '@') and (text[2] in ['A'..'Z', 'a'..'z']) and (Pos('(', text) > 0) then
  begin
    { the classic way: @SUM(A1..A3) }
    t := '=' + Copy(text, 2, MaxInt);
    q := False;
    i := 1;
    while i < Length(t) do
    begin
      if t[i] = '"' then q := not q
      else if (not q) and (t[i] = '.') and (t[i + 1] = '.') then begin t[i] := ':'; Delete(t, i + 1, 1); end;
      Inc(i);
    end;
    if CompileFormula(t, f, perr) then
    begin
      f.Free;
      Result := t;
    end;
    Exit;
  end;
  if (FormulaDialect <> fdOpen) or (Length(text) < 2) or not (text[1] in ['+', '-']) or (text[2] = ' ') then Exit;
  if IsNumberLiteral(text, d) then
  begin
    if text[1] = '+' then Result := Copy(text, 2, MaxInt);
    Exit;
  end;
  if CompileFormula('=' + text, f, perr) then
  begin
    f.Free;
    Result := '=' + text;
  end;
end;

function EntryToRaw(const text: string; detect, formulas: Boolean; out numFmt: string): string;
var
  d, v: Double;
  t, u: string;
  hasD, hasT: Boolean;
begin
  numFmt := '';
  Result := '''' + text;
  if text = '' then exit('');
  if (text[1] = '''') then exit(text);                              { forced text: keeps its label mark }
  if formulas and (FormulaDialect = fdOpen) and (text[1] = '=') and (Length(text) > 1) then exit(text);
  if not detect then exit;
  t := Trim(text);
  if IsNumberLiteral(t, d) and (t <> '') and not (t[1] = '+') and (t[Length(t)] <> '.') and (Pos('..', t) = 0) then
  begin
    { a number: but not 007 (a code with leading zeros), which stays text }
    u := t;
    if (u[1] = '-') then Delete(u, 1, 1);
    if (Length(u) > 1) and (u[1] = '0') and (u[2] <> '.') then exit;
    exit(NumToRaw(d));
  end;
  if (t <> '') and (t[Length(t)] = '%') and IsNumberLiteral(Copy(t, 1, Length(t) - 1), d) then
  begin
    numFmt := '0%';
    if Pos('.', t) > 0 then numFmt := '0.0%';
    exit(NumToRaw(d / 100));
  end;
  if SameText(t, 'TRUE') then exit('=TRUE()');
  if SameText(t, 'FALSE') then exit('=FALSE()');
  if IsoToSerial(t, v, hasD, hasT) then
  begin
    if hasD and hasT then numFmt := 'yyyy-mm-dd hh:mm:ss'
    else if hasD then numFmt := 'yyyy-mm-dd'
    else numFmt := 'hh:mm:ss';
    exit(NumToRaw(v));
  end;
end;

function PutEntry(sh: TSheet; r, c: Integer; const text: string; const opt: TCsvOptions): Boolean;
var
  raw, fmt: string;
  st: TCellStyle;
begin
  Result := False;
  if (r > MaxRow) or (c > MaxCol) then exit;
  raw := text;
  if opt.TrimSpaces then raw := Trim(raw);
  if raw = '' then exit;
  raw := EntryToRaw(raw, opt.DetectNumbers, opt.Formulas, fmt);
  sh.Put(r, c, raw);
  if fmt <> '' then
  begin
    st := sh.Layout.StyleOf(r, c);
    st.NumFmt := fmt;
    sh.Layout.SetStyle(r, c, st);
  end;
  Result := True;
end;

function PasteText(sh: TSheet; r0, c0: Integer; const text: string; const opt: TCsvOptions): Integer;
var
  rows: TList;
  i, j: Integer;
  d: Char;
  row: TStringList;
begin
  Result := 0;
  d := opt.Delimiter;
  if d = #0 then d := GuessDelimiter(text);
  rows := TList.Create;
  try
    ParseCsv(text, d, opt.Quote, rows);
    for i := 0 to rows.Count - 1 do
    begin
      row := TStringList(rows[i]);
      for j := 0 to row.Count - 1 do
        if PutEntry(sh, r0 + i, c0 + j, row[j], opt) then Inc(Result);
    end;
  finally
    for i := 0 to rows.Count - 1 do TObject(rows[i]).Free;
    rows.Free;
  end;
end;

function LoadCsvText(sh: TSheet; const text: string; const opt: TCsvOptions): Integer;
begin
  sh.Clear;
  sh.Layout.Clear;
  Result := PasteText(sh, 1, 1, text, opt);
end;

function CellText(sh: TSheet; r, c: Integer; shown: Boolean): string;
var
  cell: TCell;
  v: TValue;
  d: Double;
  fmt, col: string;
begin
  Result := '';
  cell := sh.Find(r, c);
  if cell = nil then exit;
  if cell.Formula <> nil then
  begin
    v := cell.Val;
    case v.Kind of
      vkStr: exit(v.Str);
      vkNum:
        begin
          if v.IsBool then exit(BoolToStr(v.Num <> 0, 'TRUE', 'FALSE'));
          d := v.Num;
        end;
    else
      exit(ErrText(v));
    end;
  end
  else if IsNumberLiteral(cell.Raw, d) then
  begin
  end
  else
  begin
    if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then exit(Copy(cell.Raw, 2, MaxInt));
    exit(cell.Raw);
  end;
  if shown then
  begin
    fmt := sh.Layout.Styles.Get(sh.Layout.StyleIndex(r, c)).NumFmt;
    if fmt <> '' then exit(FormatByCode(d, fmt, col));
    exit(GeneralText(d));
  end;
  Result := NumToRaw(d);
end;

function Quoted(const s: string; delim: Char): string;
begin
  if (Pos(delim, s) > 0) or (Pos('"', s) > 0) or (Pos(#10, s) > 0) or (Pos(#13, s) > 0) or
     ((s <> '') and ((s[1] = ' ') or (s[Length(s)] = ' '))) then
    Result := '"' + StringReplace(s, '"', '""', [rfReplaceAll]) + '"'
  else
    Result := s;
end;

function RangeToCsv(sh: TSheet; r1, c1, r2, c2: Integer; delim: Char; shown: Boolean): string;
var
  r, c: Integer;
  line: string;
begin
  Result := '';
  for r := r1 to r2 do
  begin
    line := '';
    for c := c1 to c2 do
    begin
      if c > c1 then line := line + delim;
      line := line + Quoted(CellText(sh, r, c, shown), delim);
    end;
    Result := Result + line + #10;
  end;
end;

type
  TExtent = record
    R, C: Integer;
  end;
  PExtent = ^TExtent;

procedure Extent(cell: TCell; data: Pointer);
begin
  if cell.Raw = '' then exit;
  if cell.Row > PExtent(data)^.R then PExtent(data)^.R := cell.Row;
  if cell.Col > PExtent(data)^.C then PExtent(data)^.C := cell.Col;
end;

function SheetToCsv(sh: TSheet; delim: Char; shown: Boolean): string;
var
  e: TExtent;
begin
  e.R := 0;
  e.C := 0;
  sh.EachCell(@Extent, @e);
  if e.R = 0 then exit('');
  Result := RangeToCsv(sh, 1, 1, e.R, e.C, delim, shown);
end;

end.
