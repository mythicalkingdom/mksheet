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

{ Database queries: the SQL and its :parameters, the values taken from cells, and the result put into
  the sheet.  The database itself is in uQuerySqlite (and later others).

  Parameters are always sent apart from the SQL text, never written into it.  Only one statement is
  accepted.  What a database returns is data: a text stays a text even when it starts with '='. }
unit uQuery;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook, uStyles, uCellHelper;

const
  DefaultRowLimit = 5000;
  ParamMark = #1;

type
  TSqlDialect = (sdSqlite, sdPostgres, sdMysql);
  { for MySQL a parameter's place in the SQL is this character, its number, and this character again }
  TQueryValues = array of THelperValue;         { hvEmpty is NULL }

  TQueryResult = record
    Ok, Cancelled: Boolean;
    Error: string;
    Columns: array of string;
    ColFormats: array of string;                { a number format per column, '' = none }
    Rows: array of THelperRow;
    Truncated: Boolean;                         { there were more rows than the limit }
  end;

  { asked now and then while a query runs; True stops it }
  TCancelCheck = function: Boolean of object;

{ The SQL with :name replaced by the database's numbered parameters; names lists them in number order.
  False (with err) when it is empty or holds more than one statement. }
function PrepareSql(const sql: string; dialect: TSqlDialect; out native: string; names: TStrings; out err: string): Boolean;

{ the values of the parameters of q, in the order of names; sheetName is the sheet the query is on }
function ParamValues(book: TWorkbook; const sheetName: string; const q: TQueryDef; names: TStrings;
  out values: TQueryValues; out err: string): Boolean;
{ the same values as one string, to see later whether they changed }
function ValuesText(const values: TQueryValues): string;

{ how many filled cells outside the query's own last block the result would write over }
function QueryOverwrites(sh: TSheet; const q: TQueryDef; const res: TQueryResult): Integer;
{ clears the last block, writes the header and the rows, and updates q; '' or why it could not }
function PutQueryResult(sh: TSheet; var q: TQueryDef; const res: TQueryResult): string;

{ a database's 'YYYY-MM-DD', with ' HH:MM:SS' behind it, as a day number; False for anything else }
function DateNumber(const s: string; out x: Double; out hasTime: Boolean): Boolean;
{ significant digits of a number: with more than a cell holds it stays a text }
function Digits(const s: string): Integer;

implementation

uses Math, uLimits, uFormula, uCsv, uDates, uNumFmt;

{ 'YYYY-MM-DD', with ' HH:MM:SS' and more behind it, as a day number; False for anything else }
function DateNumber(const s: string; out x: Double; out hasTime: Boolean): Boolean;
var
  y, m, d, h, n, sec, serial: Integer;
begin
  Result := False;
  hasTime := False;
  if (Length(s) < 10) or (s[5] <> '-') or (s[8] <> '-') then exit;
  if not (TryStrToInt(Copy(s, 1, 4), y) and TryStrToInt(Copy(s, 6, 2), m) and TryStrToInt(Copy(s, 9, 2), d)) then exit;
  serial := DateToSerial(y, m, d);
  if serial <= 0 then exit;
  x := serial;
  if Length(s) = 10 then exit(True);
  if (Length(s) < 19) or (s[11] <> ' ') or not (TryStrToInt(Copy(s, 12, 2), h) and TryStrToInt(Copy(s, 15, 2), n) and
     TryStrToInt(Copy(s, 18, 2), sec)) then exit;
  x := x + (h * 3600 + n * 60 + sec) / 86400;
  hasTime := True;
  Result := True;
end;

{ more digits than a cell's number holds: the value stays a text }
function Digits(const s: string): Integer;
var
  i: Integer;
  lead: Boolean;
begin
  Result := 0;
  lead := True;
  for i := 1 to Length(s) do
  begin
    if s[i] in ['e', 'E'] then break;
    if s[i] in ['1'..'9'] then lead := False;
    if (s[i] in ['0'..'9']) and not lead then Inc(Result);
  end;
end;

function IsNameStart(c: Char): Boolean; inline;
begin
  Result := c in ['A'..'Z', 'a'..'z', '_'];
end;

function IsNameChar(c: Char): Boolean; inline;
begin
  Result := c in ['A'..'Z', 'a'..'z', '0'..'9', '_'];
end;

function PrepareSql(const sql: string; dialect: TSqlDialect; out native: string; names: TStrings; out err: string): Boolean;
var
  i, n, j, k, depth: Integer;
  c, q: Char;
  ended, any, backslash: Boolean;
  tag, name: string;

  function At(p: Integer): Char;
  begin
    if p <= n then Result := sql[p] else Result := #0;
  end;

  { the text from i up to and including position last goes over unchanged }
  procedure Keep(last: Integer);
  begin
    if last > n then last := n;
    native := native + Copy(sql, i, last - i + 1);
    i := last + 1;
  end;

  function Token: Boolean;            { something other than space and comments: not allowed after ';' }
  begin
    Result := not ended;
    any := True;
  end;

begin
  Result := False;
  native := '';
  err := '';
  names.Clear;
  n := Length(sql);
  if Pos(ParamMark, sql) > 0 then begin err := 'The SQL holds a control character.'; exit; end;
  i := 1;
  ended := False;
  any := False;
  while i <= n do
  begin
    c := sql[i];
    { MySQL runs what is in /*! */ and /*M! */ although it looks like a comment }
    if (dialect = sdMysql) and (c = '/') and (At(i + 1) = '*') and ((At(i + 2) = '!') or ((UpCase(At(i + 2)) = 'M') and (At(i + 3) = '!'))) then
    begin
      err := 'Comments that MySQL runs (/*! ... */) are not allowed.';
      exit;
    end;
    { '--' starts a comment in MySQL only with a space behind it; '#' starts one too }
    if ((c = '-') and (At(i + 1) = '-') and ((dialect <> sdMysql) or (At(i + 2) <= ' '))) or ((dialect = sdMysql) and (c = '#')) then
    begin
      j := i;
      while (j <= n) and (sql[j] <> #10) do Inc(j);
      Keep(j);
    end
    else if (c = '/') and (At(i + 1) = '*') then
    begin
      { PostgreSQL comments nest }
      depth := 1;
      j := i + 2;
      while (j <= n) and (depth > 0) do
        if (sql[j] = '*') and (At(j + 1) = '/') then begin Dec(depth); Inc(j, 2); end
        else if (dialect = sdPostgres) and (sql[j] = '/') and (At(j + 1) = '*') then begin Inc(depth); Inc(j, 2); end
        else Inc(j);
      if depth > 0 then begin err := 'A comment is not closed.'; exit; end;
      Keep(j - 1);
    end
    else if c in [' ', #9, #10, #13] then Keep(i)
    else if c = ';' then
    begin
      ended := True;
      Inc(i);
    end
    else
    begin
      if not Token then
      begin
        err := 'Only one statement can be run.';
        exit;
      end;
      if (c in ['''', '"']) or ((dialect = sdSqlite) and (c in ['`', '['])) or ((dialect = sdMysql) and (c = '`')) then
      begin
        if c = '[' then q := ']' else q := c;
        { E'...' in PostgreSQL takes \' as a quote }
        backslash := ((dialect = sdPostgres) and (c = '''') and (i > 1) and (UpCase(sql[i - 1]) = 'E') and
                      ((i = 2) or not IsNameChar(sql[i - 2]))) or ((dialect = sdMysql) and (c <> '`'));
        j := i + 1;
        while j <= n do
          if backslash and (sql[j] = '\') then Inc(j, 2)
          else if sql[j] = q then
          begin
            if (At(j + 1) = q) and (q <> ']') then Inc(j, 2) else break;
          end
          else Inc(j);
        if j > n then begin err := 'A quote is not closed.'; exit; end;
        Keep(j);
      end
      else if (dialect = sdPostgres) and (c = '$') and ((i = 1) or not IsNameChar(sql[i - 1])) then
      begin
        { $tag$ ... $tag$ }
        j := i + 1;
        while (j <= n) and IsNameChar(sql[j]) do Inc(j);
        if (At(j) <> '$') or ((j > i + 1) and (sql[i + 1] in ['0'..'9'])) then
        begin
          err := 'Write parameters as :name, not as $1.';
          exit;
        end;
        tag := Copy(sql, i, j - i + 1);
        k := Pos(tag, sql, j + 1);
        if k = 0 then begin err := 'A ' + tag + ' quote is not closed.'; exit; end;
        Keep(k + Length(tag) - 1);
      end
      else if ((dialect = sdSqlite) and (c in ['?', '$', '@'])) or ((dialect = sdMysql) and (c = '?')) then
      begin
        err := 'Write parameters as :name.';
        exit;
      end
      else if (c = ':') and (At(i + 1) = ':') then Keep(i + 1)          { a cast }
      else if (c = ':') and IsNameStart(At(i + 1)) and ((i = 1) or not (IsNameChar(sql[i - 1]) or (sql[i - 1] in [']', ')']))) then
      begin
        j := i + 1;
        while (j <= n) and IsNameChar(sql[j]) do Inc(j);
        name := LowerCase(Copy(sql, i + 1, j - i - 1));
        k := names.IndexOf(name);
        if k < 0 then k := names.Add(name);
        case dialect of
          sdPostgres: native := native + '$' + IntToStr(k + 1);
          sdSqlite: native := native + '?' + IntToStr(k + 1);
          sdMysql: native := native + ParamMark + IntToStr(k + 1) + ParamMark;
        end;
        i := j;
      end
      else if IsNameChar(c) then
      begin
        j := i;
        while (j <= n) and IsNameChar(sql[j]) do Inc(j);
        Keep(j - 1);
      end
      else Keep(i);
    end;
  end;
  if not any then
  begin
    err := 'There is no SQL.';
    exit;
  end;
  Result := True;
end;

function NullValue: THelperValue;
begin
  Result := Default(THelperValue);
end;

{ what a cell holds, as a parameter; False (err) for an error value }
function CellParam(sh: TSheet; r, c: Integer; out v: THelperValue; out err: string): Boolean;
var
  cell: TCell;
  d: Double;
  y, m, day, secs: Integer;

  procedure Number(x: Double);
  var
    fmt: string;
  begin
    fmt := sh.Layout.StyleOf(r, c).NumFmt;
    { a date goes as a date, not as the day number the sheet keeps }
    if (fmt <> '') and IsDateCode(fmt) and (x >= 1) and (x < 2958466) and SerialToDate(Trunc(x), y, m, day) then
    begin
      v.Kind := hvText;
      v.Text := Format('%.4d-%.2d-%.2d', [y, m, day]);
      secs := Round(Frac(x) * 86400);
      if (secs > 0) and (secs < 86400) then
        v.Text := v.Text + Format(' %.2d:%.2d:%.2d', [secs div 3600, secs div 60 mod 60, secs mod 60]);
    end
    else
    begin
      v.Kind := hvNumber;
      v.Num := x;
    end;
  end;

begin
  Result := True;
  err := '';
  v := NullValue;
  cell := sh.Find(r, c);
  if (cell = nil) or ((cell.Formula = nil) and (cell.Raw = '')) then exit;
  if cell.Formula <> nil then
  begin
    if cell.Val.Kind = vkNum then
    begin
      if cell.Val.IsBool then begin v.Kind := hvBool; v.Num := cell.Val.Num; end
      else Number(cell.Val.Num);
    end
    else if cell.Val.Kind = vkStr then
    begin
      v.Kind := hvText;
      v.Text := cell.Val.Str;
    end
    else
    begin
      err := ColName(c) + IntToStr(r) + ' holds an error.';
      Result := False;
    end;
    exit;
  end;
  if IsNumberLiteral(cell.Raw, d) then Number(d)
  else
  begin
    v.Kind := hvText;
    v.Text := CellText(sh, r, c, False);
  end;
end;

function ParamValues(book: TWorkbook; const sheetName: string; const q: TQueryDef; names: TStrings;
  out values: TQueryValues; out err: string): Boolean;
var
  i, j, k, p, r, c: Integer;
  src, sn: string;
  sh: TSheet;
  g: TRange;
  found: Boolean;
begin
  Result := False;
  err := '';
  values := nil;
  SetLength(values, names.Count);
  for i := 0 to names.Count - 1 do
  begin
    k := -1;
    for j := 0 to High(q.Params) do
      if SameText(q.Params[j].Name, names[i]) then k := j;
    if (k < 0) or (Trim(q.Params[k].Source) = '') then
    begin
      err := 'No cell is chosen for :' + names[i] + '.';
      exit;
    end;
    src := Trim(q.Params[k].Source);
    values[i] := NullValue;
    if SameText(src, 'NULL') then continue;
    sn := sheetName;
    p := Pos('!', src);
    if p > 0 then
    begin
      sn := Trim(Copy(src, 1, p - 1));
      if (Length(sn) > 1) and (sn[1] = '''') then sn := Copy(sn, 2, Length(sn) - 2);
      src := Trim(Copy(src, p + 1, MaxInt));
    end;
    sh := book.Find(sn);
    found := (sh <> nil) and ParseRangeText(sh, StringReplace(src, '$', '', [rfReplaceAll]), g);
    if not found or (g.R1 <> g.R2) or (g.C1 <> g.C2) then
    begin
      err := ':' + names[i] + ': ' + q.Params[k].Source + ' is not one cell.';
      exit;
    end;
    r := g.R1;
    c := g.C1;
    if not CellParam(sh, r, c, values[i], err) then
    begin
      err := ':' + names[i] + ': ' + err;
      exit;
    end;
    if (values[i].Kind = hvEmpty) and not q.Params[k].EmptyNull then
    begin
      err := ':' + names[i] + ': the cell ' + q.Params[k].Source + ' is empty.';
      exit;
    end;
  end;
  Result := True;
end;

function ValuesText(const values: TQueryValues): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to High(values) do
    case values[i].Kind of
      hvEmpty: Result := Result + 'N;';
      hvNumber, hvBool: Result := Result + 'n' + NumToRaw(values[i].Num) + ';';
    else
      Result := Result + 't' + IntToStr(Length(values[i].Text)) + ':' + values[i].Text + ';';
    end;
end;

function Filled(sh: TSheet; r, c: Integer): Boolean;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  Result := (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> ''));
end;

function QueryOverwrites(sh: TSheet; const q: TQueryDef; const res: TQueryResult): Integer;
var
  i, j: Integer;
begin
  Result := 0;
  for i := 0 to Length(res.Rows) do
    for j := 0 to High(res.Columns) do
      if ((i >= q.Rows) or (j >= q.Cols)) and Filled(sh, q.R + i, q.C + j) then Inc(Result);
end;

{ how wide a column has to be, in points, for a text of its cells to show }
function TextPoints(const s: string): Double;
var
  i, n: Integer;
begin
  n := 0;
  for i := 1 to Length(s) do
    if (Ord(s[i]) and $C0) <> $80 then Inc(n);          { characters, not bytes of UTF-8 }
  Result := n * 6 + 8;
end;

{ columns are widened to what was filled, never narrowed.  A width somebody has set stays for texts, but not
  where it would cut off a number or a date: the rest of one reads as another value. }
procedure WidenColumns(sh: TSheet; const q: TQueryDef; const res: TQueryResult);
const
  Widest = 240;
var
  i, j, c: Integer;
  text, numbers, need: Double;
  v: THelperValue;
begin
  for j := 0 to High(res.Columns) do
  begin
    c := q.C + j;
    text := TextPoints(res.Columns[j]);
    numbers := 0;
    for i := 0 to High(res.Rows) do
    begin
      if j >= Length(res.Rows[i]) then continue;
      v := res.Rows[i][j];
      if v.Kind = hvText then text := Max(text, TextPoints(v.Text))
      else if v.Kind = hvNumber then
        if (j < Length(res.ColFormats)) and (res.ColFormats[j] <> '') then numbers := Max(numbers, TextPoints(res.ColFormats[j]))
        else numbers := Max(numbers, TextPoints(NumToRaw(v.Num)));
    end;
    if sh.Layout.ColWidthIsSet(c) then need := numbers else need := Max(text, numbers);
    need := Min(need, Widest);
    if need > sh.Layout.ColWidth(c) then sh.Layout.SetColWidth(c, need);
  end;
end;

{ letters, digits and '_' of a text, one '_' for anything between them }
function NamePart(const s: string): string;
var
  i: Integer;
  gap: Boolean;
begin
  Result := '';
  gap := False;
  for i := 1 to Length(s) do
    if IsNameChar(s[i]) then
    begin
      if gap and (Result <> '') then Result := Result + '_';
      Result := Result + s[i];
      gap := False;
    end
    else gap := True;
end;

{ Every column gets the range name query_column over its data rows, so that formulas follow the result as it
  grows and shrinks.  A name that stands for something else is left alone and the column gets a number. }
procedure NameColumns(sh: TSheet; var q: TQueryDef; const res: TQueryResult);
var
  old, mine: TStringList;
  j, k, c, last: Integer;
  base, nm, head, tail: string;
  g: TRange;

  function Free_(const n: string): Boolean;
  var
    r: TRange;
  begin
    if mine.IndexOf(UpperCase(n)) >= 0 then exit(False);       { two columns of one heading }
    if not sh.FindName(n, r) then exit(True);
    { left by a query that was removed from here: it is this column's }
    Result := (r.C1 = c) and (r.C2 = c) and (r.R1 = q.R + 1);
  end;

begin
  old := TStringList.Create;
  mine := TStringList.Create;
  try
    old.Delimiter := ';';
    old.StrictDelimiter := True;
    old.DelimitedText := q.ColNames;
    for j := 0 to old.Count - 1 do
      if old[j] <> '' then sh.DeleteName(old[j]);
    q.ColNames := '';
    last := q.R + Max(1, Length(res.Rows));        { with no rows the name is the empty cell below the header }
    if last > MaxRow then exit;
    for j := 0 to High(res.Columns) do
    begin
      c := q.C + j;
      head := NamePart(q.Name);
      tail := NamePart(res.Columns[j]);
      if tail = '' then tail := 'column' + IntToStr(j + 1);
      if head = '' then base := tail else base := head + '_' + tail;
      if not (base[1] in ['A'..'Z', 'a'..'z', '_']) or IsCellAddress(base) then base := '_' + base;
      nm := Copy(base, 1, MaxNameLength);
      k := 1;
      while IsValidName(nm) and not Free_(nm) do
      begin
        Inc(k);
        nm := Copy(base, 1, MaxNameLength - 1 - Length(IntToStr(k))) + '_' + IntToStr(k);
      end;
      if IsValidName(nm) then
      begin
        g := NormRange(q.R + 1, c, last, c);
        sh.SetName(nm, g);
        mine.Add(UpperCase(nm));
      end;
    end;
    for j := 0 to mine.Count - 1 do
      if j = 0 then q.ColNames := mine[j] else q.ColNames := q.ColNames + ';' + mine[j];
  finally
    old.Free;
    mine.Free;
  end;
end;

function PutQueryResult(sh: TSheet; var q: TQueryDef; const res: TQueryResult): string;
var
  i, j, h, w: Integer;
  v: THelperValue;
  raw: string;
  st: TCellStyle;
begin
  Result := '';
  h := Length(res.Rows) + 1;
  w := Length(res.Columns);
  if w = 0 then exit('The query returned no columns.');
  if (q.R + h - 1 > MaxRow) or (q.C + w - 1 > MaxCol) then
    exit('The result (' + IntToStr(h) + ' rows by ' + IntToStr(w) + ' columns) does not fit on the sheet here.');
  for i := 0 to q.Rows - 1 do
    for j := 0 to q.Cols - 1 do
      if Filled(sh, q.R + i, q.C + j) then sh.Put(q.R + i, q.C + j, '');
  for j := 0 to w - 1 do
    sh.Put(q.R, q.C + j, '''' + res.Columns[j]);
  for i := 0 to High(res.Rows) do
    for j := 0 to w - 1 do
    begin
      v := Default(THelperValue);
      if j < Length(res.Rows[i]) then v := res.Rows[i][j];
      case v.Kind of
        hvEmpty: raw := '';
        hvNumber: raw := NumToRaw(v.Num);
        hvBool: if v.Num <> 0 then raw := '=TRUE()' else raw := '=FALSE()';
      else
        raw := '''' + v.Text;           { never a formula: it came from a database }
      end;
      if raw <> '' then sh.Put(q.R + 1 + i, q.C + j, raw);
      if (v.Kind = hvNumber) and (j < Length(res.ColFormats)) and (res.ColFormats[j] <> '') then
      begin
        st := sh.Layout.StyleOf(q.R + 1 + i, q.C + j);
        if st.NumFmt = '' then
        begin
          st.NumFmt := res.ColFormats[j];
          sh.Layout.SetStyle(q.R + 1 + i, q.C + j, st);
        end;
      end;
    end;
  q.Rows := h;
  q.Cols := w;
  q.Incomplete := res.Truncated;
  WidenColumns(sh, q, res);
  NameColumns(sh, q, res);
end;

end.
