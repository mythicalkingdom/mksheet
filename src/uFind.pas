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

{ Find and replace (no GUI).  What is searched is the text of a cell as the program shows it for editing (a formula, a number as
  stored, text without its label mark: Formulas = True) or as it is displayed (formatted numbers, the result of a formula:
  Formulas = False).  Replace always works on the stored text, so a formula is changed as text and a formatted number is
  left alone when the displayed text does not occur in what is stored.  Upper and lower case are told apart for ASCII letters. }
unit uFind;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook;

type
  TFindOptions = record
    Text: string;
    MatchCase: Boolean;
    WholeCell: Boolean;        { the whole cell is the text, not a part of it }
    Formulas: Boolean;         { search the stored text (formulas); otherwise the displayed values }
    ByColumns: Boolean;        { the order is down the columns first, otherwise along the rows }
    AllSheets: Boolean;        { every sheet, in the order of the tabs, from the one given }
    UseArea: Boolean;          { only inside Area (of the sheet given) }
    Area: TRange;
  end;

  TFindHit = record
    Sheet: TSheet;
    R, C: Integer;
  end;

function DefaultFindOptions: TFindOptions;

{ the text of a cell as it is edited: formula, number as stored, text without its label mark }
function StoredText(sh: TSheet; r, c: Integer): string;

function TextMatches(const hay: string; const o: TFindOptions): Boolean;

{ the next cell after (r, c) of sh that matches, in the order of the options, wrapping round to the beginning; with
  after = False the cell (r, c) itself counts.  False when nothing matches. }
function FindNext(book: TWorkbook; sh: TSheet; r, c: Integer; after: Boolean; const o: TFindOptions; out hit: TFindHit): Boolean;

{ the same, going backwards: the nearest match before (r, c), wrapping round to the end }
function FindPrevious(book: TWorkbook; sh: TSheet; r, c: Integer; const o: TFindOptions; out hit: TFindHit): Boolean;

{ all the matches in the order of the options }
function FindAll(book: TWorkbook; sh: TSheet; const o: TFindOptions; hits: TList): Integer;     { hits holds PFindHit (freed by the caller) }

{ the text of a cell after replacing; False when it does not change }
function ReplacedText(const stored: string; const o: TFindOptions; const repl: string; out res: string): Boolean;

{ replaces in one cell; True when the cell changed }
function ReplaceCell(sh: TSheet; r, c: Integer; const o: TFindOptions; const repl: string): Boolean;

{ replaces everywhere the options say; returns the number of cells changed (the program recalculates) }
function ReplaceAll(book: TWorkbook; sh: TSheet; const o: TFindOptions; const repl: string): Integer;

type
  PFindHit = ^TFindHit;

implementation

uses uCsv, uCellFmt, uLimits, uFormula, uStyles, uFilter;

function DefaultFindOptions: TFindOptions;
begin
  Result := Default(TFindOptions);
  Result.Formulas := True;
end;

function StoredText(sh: TSheet; r, c: Integer): string;
var
  cell: TCell;
  d: Double;
begin
  Result := '';
  cell := sh.Find(r, c);
  if cell = nil then Exit;
  if cell.Formula <> nil then Exit(cell.Raw);
  if IsNumberLiteral(cell.Raw, d) then Exit(cell.Raw);
  if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then Exit(Copy(cell.Raw, 2, MaxInt));
  Result := cell.Raw;
end;

function Fold(const s: string; matchCase: Boolean): string;
begin
  if matchCase then Result := s else Result := LowerCase(s);
end;

function TextMatches(const hay: string; const o: TFindOptions): Boolean;
begin
  if o.Text = '' then Exit(False);
  if o.WholeCell then Result := Fold(hay, o.MatchCase) = Fold(o.Text, o.MatchCase)
  else Result := Pos(Fold(o.Text, o.MatchCase), Fold(hay, o.MatchCase)) > 0;
end;

function CellMatches(sh: TSheet; r, c: Integer; const o: TFindOptions): Boolean;
begin
  if o.Formulas then Result := TextMatches(StoredText(sh, r, c), o)
  else Result := TextMatches(CellText(sh, r, c, True), o);
end;

type
  TCollect = record
    Sh: TSheet;
    O: ^TFindOptions;
    List: TList;
  end;
  PCollect = ^TCollect;

procedure Collect(cell: TCell; data: Pointer);
var
  h: PFindHit;
begin
  with PCollect(data)^ do
  begin
    if O^.UseArea and ((cell.Row < O^.Area.R1) or (cell.Row > O^.Area.R2) or (cell.Col < O^.Area.C1) or (cell.Col > O^.Area.C2)) then Exit;
    if cell.Raw = '' then Exit;
    if FilteredOut(Sh, cell.Row) then Exit;      { a filtered list is searched as it is shown }
    if not CellMatches(Sh, cell.Row, cell.Col, O^) then Exit;
    New(h);
    h^.Sheet := Sh;
    h^.R := cell.Row;
    h^.C := cell.Col;
    List.Add(h);
  end;
end;

var
  SortByColumns: Boolean;
  SortBook: TWorkbook;

function Compare(a, b: Pointer): Integer;
var
  x, y: PFindHit;
  ia, ib: Integer;
begin
  x := PFindHit(a);
  y := PFindHit(b);
  ia := SortBook.IndexOf(x^.Sheet);
  ib := SortBook.IndexOf(y^.Sheet);
  if ia <> ib then Exit(ia - ib);
  if SortByColumns then
  begin
    if x^.C <> y^.C then Exit(x^.C - y^.C);
    Result := x^.R - y^.R;
  end
  else
  begin
    if x^.R <> y^.R then Exit(x^.R - y^.R);
    Result := x^.C - y^.C;
  end;
end;

function FindAll(book: TWorkbook; sh: TSheet; const o: TFindOptions; hits: TList): Integer;
var
  ctx: TCollect;
  i: Integer;
  oo: TFindOptions;
begin
  hits.Clear;
  oo := o;
  ctx.O := @oo;
  ctx.List := hits;
  if o.AllSheets then
  begin
    for i := 0 to book.Count - 1 do
    begin
      { a hidden sheet is neither searched nor changed, unless it is the one in front }
      if (book[i].Layout.Visibility <> svShown) and (book[i] <> sh) then continue;
      ctx.Sh := book[i];
      oo.UseArea := o.UseArea and (book[i] = sh);
      book[i].EachCell(@Collect, @ctx);
    end;
  end
  else
  begin
    ctx.Sh := sh;
    sh.EachCell(@Collect, @ctx);
  end;
  SortByColumns := o.ByColumns;
  SortBook := book;
  hits.Sort(@Compare);
  Result := hits.Count;
end;

function FindNext(book: TWorkbook; sh: TSheet; r, c: Integer; after: Boolean; const o: TFindOptions; out hit: TFindHit): Boolean;
var
  hits: TList;
  i, k: Integer;
  here: TFindHit;
begin
  Result := False;
  hits := TList.Create;
  try
    if FindAll(book, sh, o, hits) = 0 then Exit;
    here.Sheet := sh;
    here.R := r;
    here.C := c;
    SortByColumns := o.ByColumns;
    SortBook := book;
    k := -1;
    for i := 0 to hits.Count - 1 do
      if (Compare(hits[i], @here) > 0) or ((not after) and (Compare(hits[i], @here) = 0)) then begin k := i; Break; end;
    if k < 0 then k := 0;                                    { wrapped round }
    hit := PFindHit(hits[k])^;
    Result := True;
  finally
    for i := 0 to hits.Count - 1 do Dispose(PFindHit(hits[i]));
    hits.Free;
  end;
end;

function FindPrevious(book: TWorkbook; sh: TSheet; r, c: Integer; const o: TFindOptions; out hit: TFindHit): Boolean;
var
  hits: TList;
  i, k: Integer;
  here: TFindHit;
begin
  Result := False;
  hits := TList.Create;
  try
    if FindAll(book, sh, o, hits) = 0 then Exit;
    here.Sheet := sh;
    here.R := r;
    here.C := c;
    SortByColumns := o.ByColumns;
    SortBook := book;
    k := -1;
    for i := hits.Count - 1 downto 0 do
      if Compare(hits[i], @here) < 0 then begin k := i; Break; end;
    if k < 0 then k := hits.Count - 1;
    hit := PFindHit(hits[k])^;
    Result := True;
  finally
    for i := 0 to hits.Count - 1 do Dispose(PFindHit(hits[i]));
    hits.Free;
  end;
end;

function ReplacedText(const stored: string; const o: TFindOptions; const repl: string; out res: string): Boolean;
var
  hay, nd: string;
  p, from: Integer;
begin
  res := stored;
  Result := False;
  if o.Text = '' then Exit;
  if o.WholeCell then
  begin
    if Fold(stored, o.MatchCase) = Fold(o.Text, o.MatchCase) then
    begin
      res := repl;
      Result := res <> stored;
    end;
    Exit;
  end;
  hay := Fold(stored, o.MatchCase);
  nd := Fold(o.Text, o.MatchCase);
  if Length(hay) <> Length(stored) then begin hay := stored; nd := o.Text; end;     { not ASCII: case counts }
  res := '';
  from := 1;
  repeat
    p := Pos(nd, Copy(hay, from, MaxInt));
    if p = 0 then Break;
    res := res + Copy(stored, from, p - 1) + repl;
    Inc(from, p - 1 + Length(nd));
    Result := True;
  until False;
  res := res + Copy(stored, from, MaxInt);
  if res = stored then Result := False;
end;

function ReplaceCell(sh: TSheet; r, c: Integer; const o: TFindOptions; const repl: string): Boolean;
var
  stored, res, fmt, raw: string;
  st: TCellStyle;
begin
  Result := False;
  stored := StoredText(sh, r, c);
  if not ReplacedText(stored, o, repl, res) then Exit;
  if res = '' then
    sh.Put(r, c, '')
  else
  begin
    raw := EntryToRaw(res, True, True, fmt);
    sh.Put(r, c, raw);
    if fmt <> '' then
    begin
      st := sh.Layout.StyleOf(r, c);
      if st.NumFmt = '' then
      begin
        st.NumFmt := fmt;
        sh.Layout.SetStyle(r, c, st);
      end;
    end;
  end;
  Result := True;
end;

function ReplaceAll(book: TWorkbook; sh: TSheet; const o: TFindOptions; const repl: string): Integer;
var
  hits: TList;
  i: Integer;
  h: PFindHit;
  oo: TFindOptions;
begin
  Result := 0;
  hits := TList.Create;
  try
    { the cells are found as the replace sees them: in the stored text }
    oo := o;
    oo.Formulas := True;
    FindAll(book, sh, oo, hits);
    for i := 0 to hits.Count - 1 do
    begin
      h := PFindHit(hits[i]);
      if ReplaceCell(h^.Sheet, h^.R, h^.C, o, repl) then Inc(Result);
    end;
  finally
    for i := 0 to hits.Count - 1 do Dispose(PFindHit(hits[i]));
    hits.Free;
  end;
end;

end.
