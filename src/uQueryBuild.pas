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

{ A query put together from choices - tables joined by their keys, columns, totals, filters, order - and the
  SQL for it.  One way only: SQL is never read back into choices. }
unit uQueryBuild;
{$mode objfpc}{$H+}

interface

uses uQuery, uCatalog, uStyles;

type
  TBuildTotal = (qtNone, qtSum, qtCount, qtAverage, qtMin, qtMax);
  TBuildSort = (qsNone, qsUp, qsDown);
  TBuildOp = (boEqual, boNotEqual, boLess, boAtMost, boMore, boAtLeast, boContains, boStarts, boEmpty, boNotEmpty);

  TBuildTable = record
    Table: Integer;                { index into TDbTables }
    Parent: Integer;               { the table of this query it is joined to; -1 the first }
    ParentColumns, Columns: array of string;   { equal in the two }
    Keep: Boolean;                 { rows of the parent stay when nothing matches }
  end;

  TBuildColumn = record
    T: Integer;                    { index into Tables of the query }
    Name: string;
    Total: TBuildTotal;
    Sort: TBuildSort;
  end;

  TBuildFilter = record
    T: Integer;
    Name: string;
    Op: TBuildOp;
    FromCell: Boolean;
    Value: string;                 { the value, or the cell that holds it }
    SkipEmpty: Boolean;            { an empty cell switches the filter off }
  end;

  TQueryBuild = record
    Tables: array of TBuildTable;
    Columns: array of TBuildColumn;
    Filters: array of TBuildFilter;
    CountRows: Boolean;
  end;

  TQueryParams = array of TQueryParam;

  { queries whose results are put one after the other: the columns of each, in order, go under those of the first,
    which names them and whose sorting is that of the whole }
  TBuildUnion = record
    Parts: array of TQueryBuild;
    KeepSame: Boolean;             { rows that are the same are all kept }
  end;

const
  TotalNames: array[TBuildTotal] of string = ('Show', 'Sum', 'Count', 'Average', 'Smallest', 'Largest');
  OpNames: array[TBuildOp] of string = ('is', 'is not', 'less than', 'at most', 'more than', 'at least', 'contains',
    'starts with', 'is empty', 'is not empty');

{ '' and the SQL with its parameters, or what is still missing }
function BuildSql(dialect: TSqlDialect; const tables: TDbTables; const b: TQueryBuild; out sql: string;
  out params: TQueryParams): string;

{ the same for several queries combined; with one it is BuildSql }
function BuildUnionSql(dialect: TSqlDialect; const tables: TDbTables; const u: TBuildUnion; out sql: string;
  out params: TQueryParams): string;

{ the choices as text, to keep with a query: tables by their names, as the list may differ next time }
function BuildToText(const tables: TDbTables; const u: TBuildUnion): string;

{ the choices back, against the tables there are now; '' or why they no longer fit }
function BuildFromText(const s: string; const tables: TDbTables; out u: TBuildUnion): string;

{ cells chosen since for the builder's parameters (now, by name) go back into the filters they came from }
procedure TakeCells(dialect: TSqlDialect; const tables: TDbTables; var u: TBuildUnion; const now: array of TQueryParam);

{ whether sql is still what the builder gave: line ends and blanks at the end do not count }
function SameSql(const sql, built: string): Boolean;

{ a copy that can be changed without changing b }
function CopyBuild(const b: TQueryBuild): TQueryBuild;

{ whether a column of this type can be added up.  SQLite holds anything in any column, so there it always can }
function CanAdd(dialect: TSqlDialect; const typeName: string): Boolean;

{ takes table i out of the query, with the tables joined through it and everything chosen from them }
procedure RemoveBuildTable(var b: TQueryBuild; i: Integer);

implementation

uses SysUtils, fpjson, jsonparser;

function SameSql(const sql, built: string): Boolean;
begin
  Result := TrimRight(StringReplace(sql, #13, '', [rfReplaceAll])) = TrimRight(StringReplace(built, #13, '', [rfReplaceAll]));
end;

function BuildToText(const tables: TDbTables; const u: TBuildUnion): string;
var
  o, q, x: TJSONObject;
  parts, list: TJSONArray;
  i, k: Integer;
  part: TQueryBuild;

  function Names(const a: array of string): TJSONArray;
  var
    j: Integer;
  begin
    Result := TJSONArray.Create;
    for j := 0 to High(a) do Result.Add(a[j]);
  end;

begin
  o := TJSONObject.Create;
  try
    o.Add('keepSame', u.KeepSame);
    parts := TJSONArray.Create;
    o.Add('parts', parts);
    for i := 0 to High(u.Parts) do
      begin
        part := u.Parts[i];
        q := TJSONObject.Create;
        parts.Add(q);
        q.Add('countRows', part.CountRows);
        list := TJSONArray.Create;
        q.Add('tables', list);
        for k := 0 to High(part.Tables) do
        begin
          x := TJSONObject.Create;
          list.Add(x);
          x.Add('schema', tables[part.Tables[k].Table].Schema);
          x.Add('name', tables[part.Tables[k].Table].Name);
          x.Add('parent', part.Tables[k].Parent);
          x.Add('parentColumns', Names(part.Tables[k].ParentColumns));
          x.Add('columns', Names(part.Tables[k].Columns));
          x.Add('keep', part.Tables[k].Keep);
        end;
        list := TJSONArray.Create;
        q.Add('columns', list);
        for k := 0 to High(part.Columns) do
        begin
          x := TJSONObject.Create;
          list.Add(x);
          x.Add('table', part.Columns[k].T);
          x.Add('name', part.Columns[k].Name);
          x.Add('total', Ord(part.Columns[k].Total));
          x.Add('sort', Ord(part.Columns[k].Sort));
        end;
        list := TJSONArray.Create;
        q.Add('filters', list);
        for k := 0 to High(part.Filters) do
        begin
          x := TJSONObject.Create;
          list.Add(x);
          x.Add('table', part.Filters[k].T);
          x.Add('name', part.Filters[k].Name);
          x.Add('op', Ord(part.Filters[k].Op));
          x.Add('cell', part.Filters[k].FromCell);
          x.Add('value', part.Filters[k].Value);
          x.Add('skipEmpty', part.Filters[k].SkipEmpty);
        end;
      end;
    Result := o.AsJSON;
  finally
    o.Free;
  end;
end;

{ the text comes from a file: everything in it is checked before it is used as a number of anything }
function BuildFromText(const s: string; const tables: TDbTables; out u: TBuildUnion): string;
const
  Damaged = 'The choices kept with the query cannot be read.';
var
  d: TJSONData;
  o, q, x: TJSONObject;
  parts, list: TJSONArray;
  i, k: Integer;
  why: string;

  function Arr(from: TJSONObject; const name: string): TJSONArray;
  begin
    if from.Find(name) is TJSONArray then Result := TJSONArray(from.Find(name))
    else raise Exception.Create(Damaged);
  end;

  function Obj(from: TJSONArray; n: Integer): TJSONObject;
  begin
    if from[n] is TJSONObject then Result := TJSONObject(from[n])
    else raise Exception.Create(Damaged);
  end;

  function Within(n, top: Integer): Integer;
  begin
    if (n < 0) or (n > top) then raise Exception.Create(Damaged);
    Result := n;
  end;

  function TableNamed(const schema, name: string): Integer;
  var
    j: Integer;
  begin
    for j := 0 to High(tables) do
      if (tables[j].Schema = schema) and (tables[j].Name = name) then exit(j);
    { the same table under another schema, where no schema has to be written for it }
    for j := 0 to High(tables) do
      if tables[j].Current and (tables[j].Name = name) then exit(j);
    raise Exception.Create('There is no table "' + name + '" here.');
  end;

  { a column of table n of the part being read }
  function Column(const b: TQueryBuild; n: Integer; const col: string): string;
  var
    j: Integer;
  begin
    with tables[b.Tables[n].Table] do
      for j := 0 to High(Columns) do
        if Columns[j].Name = col then exit(col);
    raise Exception.Create('Table "' + tables[b.Tables[n].Table].Name + '" has no column "' + col + '" now.');
  end;

  procedure ReadPart(var b: TQueryBuild);
  var
    j, k, n: Integer;
    own, theirs: TJSONArray;
  begin
    b.CountRows := q.Get('countRows', False);
    list := Arr(q, 'tables');
    SetLength(b.Tables, list.Count);
    for k := 0 to list.Count - 1 do
    begin
      x := Obj(list, k);
      b.Tables[k].Table := TableNamed(x.Get('schema', ''), x.Get('name', ''));
      b.Tables[k].Keep := x.Get('keep', False);
      n := x.Get('parent', -1);
      if k = 0 then b.Tables[k].Parent := -1
      else
      begin
        b.Tables[k].Parent := Within(n, k - 1);
        own := Arr(x, 'columns');
        theirs := Arr(x, 'parentColumns');
        if (own.Count = 0) or (own.Count <> theirs.Count) then raise Exception.Create(Damaged);
        SetLength(b.Tables[k].Columns, own.Count);
        SetLength(b.Tables[k].ParentColumns, own.Count);
        for j := 0 to own.Count - 1 do
        begin
          b.Tables[k].Columns[j] := Column(b, k, own.Strings[j]);
          b.Tables[k].ParentColumns[j] := Column(b, n, theirs.Strings[j]);
        end;
      end;
    end;
    list := Arr(q, 'columns');
    SetLength(b.Columns, list.Count);
    for k := 0 to list.Count - 1 do
    begin
      x := Obj(list, k);
      b.Columns[k].T := Within(x.Get('table', -1), High(b.Tables));
      b.Columns[k].Name := Column(b, b.Columns[k].T, x.Get('name', ''));
      b.Columns[k].Total := TBuildTotal(Within(x.Get('total', 0), Ord(High(TBuildTotal))));
      b.Columns[k].Sort := TBuildSort(Within(x.Get('sort', 0), Ord(High(TBuildSort))));
    end;
    list := Arr(q, 'filters');
    SetLength(b.Filters, list.Count);
    for k := 0 to list.Count - 1 do
    begin
      x := Obj(list, k);
      b.Filters[k].T := Within(x.Get('table', -1), High(b.Tables));
      b.Filters[k].Name := Column(b, b.Filters[k].T, x.Get('name', ''));
      b.Filters[k].Op := TBuildOp(Within(x.Get('op', 0), Ord(High(TBuildOp))));
      b.Filters[k].FromCell := x.Get('cell', False);
      b.Filters[k].Value := x.Get('value', '');
      b.Filters[k].SkipEmpty := x.Get('skipEmpty', False);
    end;
  end;

begin
  u := Default(TBuildUnion);
  Result := '';
  d := nil;
  try
    try
      d := GetJSON(s);
      if not (d is TJSONObject) then exit(Damaged);
      o := TJSONObject(d);
      u.KeepSame := o.Get('keepSame', False);
      parts := Arr(o, 'parts');
      SetLength(u.Parts, parts.Count);
      for i := 0 to parts.Count - 1 do
      begin
        q := Obj(parts, i);
        ReadPart(u.Parts[i]);
      end;
    except
      on e: Exception do
      begin
        why := e.Message;
        if not ((Pos('There is no', why) = 1) or (Pos('Table "', why) = 1)) then why := Damaged;
        u := Default(TBuildUnion);
        Result := why;
      end;
    end;
  finally
    d.Free;
  end;
end;

procedure TakeCells(dialect: TSqlDialect; const tables: TDbTables; var u: TBuildUnion; const now: array of TQueryParam);
var
  sql: string;
  params: TQueryParams;
  i, k, n, j: Integer;
begin
  if BuildUnionSql(dialect, tables, u, sql, params) <> '' then exit;
  { the parameters are in the order of the filters that made them }
  n := 0;
  for i := 0 to High(u.Parts) do
    for k := 0 to High(u.Parts[i].Filters) do
      with u.Parts[i].Filters[k] do
        if FromCell and not (Op in [boEmpty, boNotEmpty]) and (n <= High(params)) then
        begin
          for j := 0 to High(now) do
            if SameText(now[j].Name, params[n].Name) and (Trim(now[j].Source) <> '') then Value := Trim(now[j].Source);
          Inc(n);
        end;
end;

function CopyBuild(const b: TQueryBuild): TQueryBuild;
begin
  Result := b;
  Result.Tables := Copy(b.Tables);
  Result.Columns := Copy(b.Columns);
  Result.Filters := Copy(b.Filters);
end;

procedure RemoveBuildTable(var b: TQueryBuild; i: Integer);
var
  map: array of Integer;
  k, n: Integer;
  nb: TQueryBuild;
begin
  SetLength(map, Length(b.Tables));
  nb := Default(TQueryBuild);
  nb.CountRows := b.CountRows;
  n := 0;
  { a parent always comes before the tables joined to it }
  for k := 0 to High(b.Tables) do
    if (k = i) or ((b.Tables[k].Parent >= 0) and (map[b.Tables[k].Parent] < 0)) then map[k] := -1
    else
    begin
      map[k] := n;
      SetLength(nb.Tables, n + 1);
      nb.Tables[n] := b.Tables[k];
      if nb.Tables[n].Parent >= 0 then nb.Tables[n].Parent := map[nb.Tables[n].Parent];
      Inc(n);
    end;
  for k := 0 to High(b.Columns) do
    if map[b.Columns[k].T] >= 0 then
    begin
      SetLength(nb.Columns, Length(nb.Columns) + 1);
      nb.Columns[High(nb.Columns)] := b.Columns[k];
      nb.Columns[High(nb.Columns)].T := map[b.Columns[k].T];
    end;
  for k := 0 to High(b.Filters) do
    if map[b.Filters[k].T] >= 0 then
    begin
      SetLength(nb.Filters, Length(nb.Filters) + 1);
      nb.Filters[High(nb.Filters)] := b.Filters[k];
      nb.Filters[High(nb.Filters)].T := map[b.Filters[k].T];
    end;
  b := nb;
end;

function Quoted(dialect: TSqlDialect; const s: string): string;
var
  t: string;
begin
  t := s;
  if dialect = sdMysql then t := StringReplace(t, '\', '\\', [rfReplaceAll]);
  Result := '''' + StringReplace(t, '''', '''''', [rfReplaceAll]) + '''';
end;

function TypeHas(const typeName: string; const words: array of string): Boolean;
var
  w: string;
begin
  for w in words do
    if Pos(w, LowerCase(typeName)) = 1 then exit(True);
  Result := False;
end;

function CanAdd(dialect: TSqlDialect; const typeName: string): Boolean;
begin
  Result := (dialect = sdSqlite) or (TypeHas(typeName, ['int', 'smallint', 'bigint', 'numeric', 'decimal', 'real', 'double',
    'float', 'tinyint', 'mediumint', 'money']) and not TypeHas(typeName, ['interval']));
end;

{ a fixed value as SQL, for a column of this type }
function Literal(dialect: TSqlDialect; const typeName, value: string): string;
var
  d: Double;
  code: Integer;
  v: string;
begin
  v := Trim(value);
  Val(v, d, code);
  if (code = 0) and (v <> '') and (v[1] in ['0'..'9', '-', '.']) and
     TypeHas(typeName, ['int', 'smallint', 'bigint', 'numeric', 'decimal', 'real', 'double', 'float', 'tinyint', 'mediumint']) then
    exit(v);
  if TypeHas(typeName, ['bool', 'tinyint(1)']) and (SameText(v, 'true') or SameText(v, 'false')) then exit(LowerCase(v));
  Result := Quoted(dialect, value);
end;

{ a parameter's name from a column's: small letters, not taken yet }
function ParamName(const column: string; const taken: TQueryParams): string;
var
  i, k: Integer;
  base: string;

  function Used(const s: string): Boolean;
  var
    j: Integer;
  begin
    for j := 0 to High(taken) do
      if taken[j].Name = s then exit(True);
    Result := False;
  end;

begin
  base := '';
  for i := 1 to Length(column) do
    if column[i] in ['a'..'z', 'A'..'Z', '0'..'9', '_'] then base := base + LowerCase(column[i])
    else if (base <> '') and (base[Length(base)] <> '_') then base := base + '_';
  if (base = '') or (base[1] in ['0'..'9']) then base := 'p_' + base;
  Result := base;
  k := 1;
  while Used(Result) do
  begin
    Inc(k);
    Result := base + '_' + IntToStr(k);
  end;
end;

{ what a column holds, roughly: what can stand under what in a union; '' not known }
function Kind(const typeName: string): string;
begin
  if TypeHas(typeName, ['interval']) then Result := 'a span of time'
  else if TypeHas(typeName, ['int', 'smallint', 'bigint', 'numeric', 'decimal', 'real', 'double', 'float', 'tinyint',
    'mediumint', 'money']) then Result := 'a number'
  else if TypeHas(typeName, ['char', 'varchar', 'text', 'nvarchar', 'nchar', 'enum', 'tinytext', 'mediumtext', 'longtext']) then Result := 'text'
  else if TypeHas(typeName, ['date', 'timestamp', 'datetime']) then Result := 'a date'
  else if TypeHas(typeName, ['time']) then Result := 'a time of day'
  else if TypeHas(typeName, ['bool']) then Result := 'true or false'
  else Result := '';
end;

{ one select without its "order by"; its parameters are added to params; order is what would sort it,
  output the headings and kinds what they hold }
function BuildPart(dialect: TSqlDialect; const tables: TDbTables; const b: TQueryBuild; out sql, order: string;
  var params: TQueryParams; out output, kinds: TStringArray): string;
var
  alias: array of string;
  keep: array of Boolean;

  { short names for the tables: the first letters of their words, numbered when that is taken }
  procedure MakeAliases;
  var
    i, j, k: Integer;
    name, base, a: string;
    start, clash: Boolean;
  begin
    SetLength(alias, Length(b.Tables));
    for i := 0 to High(b.Tables) do
    begin
      name := tables[b.Tables[i].Table].Name;
      base := '';
      start := True;
      for j := 1 to Length(name) do
        if name[j] in ['a'..'z', 'A'..'Z'] then
        begin
          if start then base := base + LowerCase(name[j]);
          start := False;
        end
        else start := True;
      if base = '' then base := 't';
      a := base;
      k := 1;
      repeat
        clash := SqlName(dialect, a) <> a;           { a word of SQL, such as "as" or "on" }
        for j := 0 to i - 1 do
          if alias[j] = a then clash := True;
        if clash then
        begin
          Inc(k);
          a := base + IntToStr(k);
        end;
      until not clash;
      alias[i] := a;
    end;
  end;

  function Col(t: Integer; const name: string): string;
  begin
    Result := SqlName(dialect, name);
    if Length(b.Tables) > 1 then Result := alias[t] + '.' + Result;
  end;

  function TypeOf(t: Integer; const column: string): string;
  var
    j, k: Integer;
  begin
    Result := '';
    k := b.Tables[t].Table;
    for j := 0 to High(tables[k].Columns) do
      if tables[k].Columns[j].Name = column then exit(tables[k].Columns[j].TypeName);
  end;

  { the headings of the result: the column's name, with its table's when two are alike }
  procedure MakeOutputNames;
  const
    Prefix: array[TBuildTotal] of string = ('', 'sum_', 'count_', 'average_', 'smallest_', 'largest_');
  var
    i, j, k: Integer;
    base: string;
    twice, clash: Boolean;
  begin
    SetLength(output, Length(b.Columns));
    for i := 0 to High(b.Columns) do
    begin
      twice := False;
      for j := 0 to High(b.Columns) do
        if (j <> i) and SameText(b.Columns[j].Name, b.Columns[i].Name) and (b.Columns[j].Total = b.Columns[i].Total) then twice := True;
      base := b.Columns[i].Name;
      if twice then base := tables[b.Tables[b.Columns[i].T].Table].Name + '_' + base;
      base := Prefix[b.Columns[i].Total] + base;
      output[i] := base;
      k := 1;
      repeat
        clash := b.CountRows and SameText(output[i], 'row_count');
        for j := 0 to i - 1 do
          if SameText(output[j], output[i]) then clash := True;
        if clash then
        begin
          Inc(k);
          output[i] := base + '_' + IntToStr(k);
        end;
      until not clash;
    end;
  end;

  function Aggregate(const c: TBuildColumn): string;
  const
    Fn: array[TBuildTotal] of string = ('', 'sum', 'count', 'avg', 'min', 'max');
  begin
    Result := Col(c.T, c.Name);
    if c.Total <> qtNone then Result := Fn[c.Total] + '(' + Result + ')';
  end;

  function Condition(const f: TBuildFilter): string;
  const
    Sign: array[boEqual..boAtLeast] of string = ('=', '<>', '<', '<=', '>', '>=');
  var
    column, value, asText: string;
    k: Integer;
  begin
    column := Col(f.T, f.Name);
    if f.Op = boEmpty then exit(column + ' is null');
    if f.Op = boNotEmpty then exit(column + ' is not null');
    if f.FromCell then
    begin
      k := Length(params);
      SetLength(params, k + 1);
      params[k] := Default(TQueryParam);
      params[k].Source := Trim(f.Value);
      params[k].EmptyNull := f.SkipEmpty;
      params[k].Name := '';
      params[k].Name := ParamName(f.Name, params);
      value := ':' + params[k].Name;
    end
    else
      value := Literal(dialect, TypeOf(f.T, f.Name), f.Value);
    if f.Op in [boContains, boStarts] then
    begin
      { looked for as it is: no character has a special meaning }
      if not f.FromCell then value := Quoted(dialect, f.Value);
      case dialect of
        sdPostgres:
          begin
            if f.FromCell then value := 'cast(' + value + ' as text)';
            asText := value;
            Result := 'strpos(lower(cast(' + column + ' as text)), lower(' + value + '))';
          end;
        sdSqlite:
          begin
            asText := value;
            Result := 'instr(lower(' + column + '), lower(' + value + '))';
          end;
      else
        asText := value;
        Result := 'instr(lower(' + column + '), lower(' + value + '))';
      end;
      if f.Op = boStarts then Result := Result + ' = 1' else Result := Result + ' > 0';
    end
    else
    begin
      asText := value;
      Result := column + ' ' + Sign[f.Op] + ' ' + value;
    end;
    { the comparison first: PostgreSQL learns the parameter's type from where it is first used }
    if f.FromCell and f.SkipEmpty then Result := '(' + Result + ' or ' + asText + ' is null)';
  end;

var
  i, j: Integer;
  list, from, where, group, one, join: string;
  totals: Boolean;

  procedure Add(var s: string; const item, between: string);
  begin
    if s <> '' then s := s + between;
    s := s + item;
  end;

begin
  Result := '';
  sql := '';
  order := '';
  output := nil;
  kinds := nil;
  if Length(b.Tables) = 0 then exit('Choose a table.');
  if (Length(b.Columns) = 0) and not b.CountRows then exit('Tick the columns to show.');
  for i := 0 to High(b.Filters) do
    if not (b.Filters[i].Op in [boEmpty, boNotEmpty]) and (Trim(b.Filters[i].Value) = '') then
      if b.Filters[i].FromCell then exit('A filter on ' + b.Filters[i].Name + ' needs a cell.')
      else if b.Filters[i].Op in [boContains, boStarts] then exit('A filter on ' + b.Filters[i].Name + ' needs a value.');
  for i := 0 to High(b.Columns) do
    if (b.Columns[i].Total in [qtSum, qtAverage]) and not CanAdd(dialect, TypeOf(b.Columns[i].T, b.Columns[i].Name)) then
      exit(b.Columns[i].Name + ' is not a number: it can be counted, but not added up or averaged.');
  MakeAliases;
  MakeOutputNames;
  SetLength(kinds, Length(b.Columns));
  for i := 0 to High(b.Columns) do
    case b.Columns[i].Total of
      qtSum, qtCount, qtAverage: kinds[i] := 'a number';
    else kinds[i] := Kind(TypeOf(b.Columns[i].T, b.Columns[i].Name));
    end;
  if b.CountRows then
  begin
    SetLength(output, Length(output) + 1);
    output[High(output)] := 'row_count';
    SetLength(kinds, Length(output));
    kinds[High(kinds)] := 'a number';
  end;
  totals := b.CountRows;
  for i := 0 to High(b.Columns) do
    if b.Columns[i].Total <> qtNone then totals := True;
  list := '';
  group := '';
  for i := 0 to High(b.Columns) do
  begin
    one := Aggregate(b.Columns[i]);
    if (b.Columns[i].Total <> qtNone) or not SameText(output[i], b.Columns[i].Name) then
      one := one + ' as ' + SqlName(dialect, output[i]);
    Add(list, one, ', ');
    if totals and (b.Columns[i].Total = qtNone) then Add(group, Col(b.Columns[i].T, b.Columns[i].Name), ', ');
    if b.Columns[i].Sort <> qsNone then
    begin
      one := Aggregate(b.Columns[i]);
      if b.Columns[i].Sort = qsDown then one := one + ' desc';
      Add(order, one, ', ');
    end;
  end;
  if b.CountRows then Add(list, 'count(*) as row_count', ', ');

  { a table joined to one that keeps unmatched rows has to keep them too }
  SetLength(keep, Length(b.Tables));
  from := '';
  for i := 0 to High(b.Tables) do
  begin
    one := TableRef(dialect, tables[b.Tables[i].Table]);
    if Length(b.Tables) > 1 then one := one + ' ' + alias[i];
    keep[i] := b.Tables[i].Keep;
    if i = 0 then from := 'from ' + one
    else
    begin
      j := b.Tables[i].Parent;
      if keep[j] then keep[i] := True;
      join := '';
      for j := 0 to High(b.Tables[i].Columns) do
        Add(join, Col(i, b.Tables[i].Columns[j]) + ' = ' + Col(b.Tables[i].Parent, b.Tables[i].ParentColumns[j]), ' and ');
      if join = '' then exit('A joined table has no columns to join on.');
      if keep[i] then from := from + #10 + 'left join ' + one + ' on ' + join
      else from := from + #10 + 'join ' + one + ' on ' + join;
    end;
  end;

  where := '';
  for i := 0 to High(b.Filters) do
    Add(where, Condition(b.Filters[i]), #10 + '  and ');
  sql := 'select ' + list + #10 + from;
  if where <> '' then sql := sql + #10 + 'where ' + where;
  if group <> '' then sql := sql + #10 + 'group by ' + group;
end;

function BuildSql(dialect: TSqlDialect; const tables: TDbTables; const b: TQueryBuild; out sql: string;
  out params: TQueryParams): string;
var
  order: string;
  output, kinds: TStringArray;
begin
  params := nil;
  Result := BuildPart(dialect, tables, b, sql, order, params, output, kinds);
  if Result <> '' then sql := ''
  else if order <> '' then sql := sql + #10 + 'order by ' + order;
end;

function BuildUnionSql(dialect: TSqlDialect; const tables: TDbTables; const u: TBuildUnion; out sql: string;
  out params: TQueryParams): string;
var
  i, k: Integer;
  part, order, why: string;
  output, kinds, heads, holds: TStringArray;

  function Columns(n: Integer): string;
  begin
    if n = 1 then Result := '1 column' else Result := IntToStr(n) + ' columns';
  end;

begin
  if Length(u.Parts) = 0 then
  begin
    sql := '';
    params := nil;
    exit('Choose a table.');
  end;
  if Length(u.Parts) = 1 then exit(BuildSql(dialect, tables, u.Parts[0], sql, params));
  Result := '';
  sql := '';
  params := nil;
  heads := nil;
  holds := nil;
  for i := 0 to High(u.Parts) do
  begin
    why := BuildPart(dialect, tables, u.Parts[i], part, order, params, output, kinds);
    if why = '' then
      if i = 0 then
      begin
        heads := output;
        holds := kinds;
      end
      else if Length(output) <> Length(heads) then
        why := 'It shows ' + Columns(Length(output)) + ' and query 1 shows ' + Columns(Length(heads)) + '. They must match, in order.'
      else
        for k := 0 to High(output) do
        begin
          { SQLite holds anything anywhere }
          if (dialect <> sdSqlite) and (kinds[k] <> '') and (holds[k] <> '') and (kinds[k] <> holds[k]) then
          begin
            why := 'Column ' + IntToStr(k + 1) + ' is ' + kinds[k] + ' here and ' + holds[k] + ' in query 1.';
            break;
          end;
          if holds[k] = '' then holds[k] := kinds[k];
        end;
    if why <> '' then
    begin
      sql := '';
      params := nil;
      exit('Query ' + IntToStr(i + 1) + ': ' + why);
    end;
    if i > 0 then
      if u.KeepSame then sql := sql + #10 + 'union all' + #10 else sql := sql + #10 + 'union' + #10;
    sql := sql + part;
  end;
  { the sorting of the first, by the headings of the whole }
  order := '';
  for k := 0 to High(u.Parts[0].Columns) do
    if u.Parts[0].Columns[k].Sort <> qsNone then
    begin
      if order <> '' then order := order + ', ';
      order := order + SqlName(dialect, heads[k]);
      if u.Parts[0].Columns[k].Sort = qsDown then order := order + ' desc';
    end;
  if order <> '' then sql := sql + #10 + 'order by ' + order;
end;

end.
