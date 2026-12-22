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

{ What tables and columns a database has: the query that asks each kind of database for them, and how a
  name is written in SQL for it. }
unit uCatalog;
{$mode objfpc}{$H+}

interface

uses uQuery;

const
  CatalogLimit = 100000;           { columns of all tables together }

type
  TDbColumn = record
    Name, TypeName: string;
  end;

  TDbTable = record
    Schema, Name: string;          { Schema '' for SQLite }
    Current: Boolean;              { found without its schema being written }
    Columns: array of TDbColumn;
  end;
  TDbTables = array of TDbTable;

  { a foreign key: the columns of one table that point at columns of another }
  TDbKey = record
    Table, Target: Integer;        { indexes into TDbTables }
    Columns, TargetColumns: array of string;
  end;
  TDbKeys = array of TDbKey;

{ one row for each column: schema, table, column, type, 1 when the schema need not be written }
function CatalogSql(dialect: TSqlDialect): string;
function CatalogTables(const res: TQueryResult): TDbTables;

{ one row for each column of each foreign key: schema, table, column, target schema, target table, target
  column, the key's name or number }
function KeysSql(dialect: TSqlDialect): string;
{ keys whose tables are both in the list }
function CatalogKeys(const res: TQueryResult; const tables: TDbTables): TDbKeys;

{ a name as it goes into SQL: quoted when it has to be }
function SqlName(dialect: TSqlDialect; const name: string): string;
{ the same for a table, with its schema when that is needed }
function TableRef(dialect: TSqlDialect; const t: TDbTable): string;

implementation

uses SysUtils, uCellHelper;

const
  { words that cannot be a name as they stand in at least one of the databases }
  Reserved = ' add all alter analyse analyze and any array as asc authorization between binary both by case cast check ' +
    'collate column condition constraint create cross current current_date current_time current_timestamp current_user ' +
    'database default deferrable delete desc describe distinct div do drop else end except exists explain false fetch ' +
    'filter for foreign freeze from full grant group having if ilike in index initially inner insert intersect interval ' +
    'into is isnull join key keys lateral leading left like limit localtime localtimestamp lock natural not notnull null ' +
    'offset on only or order outer over overlaps placing primary range rank read references returning right row rows ' +
    'schema select session_user set show similar some symmetric table tablesample then to trailing transaction trigger ' +
    'true union unique update usage user using values variadic verbose when where window with write ';

function CatalogSql(dialect: TSqlDialect): string;
begin
  case dialect of
    sdSqlite:
      Result := 'select '''', m.name, p.name, p.type, 1 from sqlite_master m, pragma_table_info(m.name) p ' +
        'where m.type in (''table'', ''view'') and m.name not like ''sqlite\_%'' escape ''\'' order by m.name, p.cid';
    sdPostgres:
      Result := 'select n.nspname, c.relname, a.attname, pg_catalog.format_type(a.atttypid, a.atttypmod), ' +
        'case when n.nspname = any (pg_catalog.current_schemas(false)) then 1 else 0 end ' +
        'from pg_catalog.pg_class c ' +
        'join pg_catalog.pg_namespace n on n.oid = c.relnamespace ' +
        'join pg_catalog.pg_attribute a on a.attrelid = c.oid and a.attnum > 0 and not a.attisdropped ' +
        'where c.relkind in (''r'', ''p'', ''v'', ''m'', ''f'') and not c.relispartition ' +
        'and n.nspname not in (''pg_catalog'', ''information_schema'') and n.nspname not like ''pg\_toast%'' ' +
        'and pg_catalog.has_schema_privilege(n.oid, ''usage'') ' +
        'and pg_catalog.has_column_privilege(c.oid, a.attnum, ''select'') ' +
        'order by 1, 2, a.attnum';
    sdMysql:
      { with a database named in the connection, its tables; else all the login may see }
      Result := 'select table_schema, table_name, column_name, column_type, ' +
        'case when table_schema = database() then 1 else 0 end from information_schema.columns ' +
        'where (database() is null and table_schema not in (''information_schema'', ''mysql'', ''performance_schema'', ''sys'')) ' +
        'or table_schema = database() order by table_schema, table_name, ordinal_position';
  end;
end;

function CatalogTables(const res: TQueryResult): TDbTables;

  function Str(const v: THelperValue): string;
  begin
    case v.Kind of
      hvEmpty: Result := '';
      hvNumber, hvBool: Result := FloatToStr(v.Num);
    else
      Result := v.Text;
    end;
  end;

var
  i, n, k: Integer;
  schema, name: string;
begin
  Result := nil;
  n := 0;
  for i := 0 to High(res.Rows) do
  begin
    if Length(res.Rows[i]) < 5 then continue;
    schema := Str(res.Rows[i][0]);
    name := Str(res.Rows[i][1]);
    if (n = 0) or (Result[n - 1].Name <> name) or (Result[n - 1].Schema <> schema) then
    begin
      if n >= Length(Result) then SetLength(Result, n * 2 + 32);
      Result[n] := Default(TDbTable);
      Result[n].Schema := schema;
      Result[n].Name := name;
      Result[n].Current := Str(res.Rows[i][4]) = '1';
      Inc(n);
    end;
    k := Length(Result[n - 1].Columns);
    SetLength(Result[n - 1].Columns, k + 1);
    Result[n - 1].Columns[k].Name := Str(res.Rows[i][2]);
    Result[n - 1].Columns[k].TypeName := Str(res.Rows[i][3]);
  end;
  SetLength(Result, n);
end;

function KeysSql(dialect: TSqlDialect): string;
begin
  case dialect of
    sdSqlite:
      { a key that names no columns points at the primary key }
      Result := 'select '''', m.name, f."from", '''', f."table", coalesce(f."to", (select p.name from ' +
        'pragma_table_info(f."table") p where p.pk = f.seq + 1)), f.id from sqlite_master m, ' +
        'pragma_foreign_key_list(m.name) f where m.type = ''table'' order by m.name, f.id, f.seq';
    sdPostgres:
      Result := 'select n.nspname, c.relname, a.attname, tn.nspname, t.relname, ta.attname, k.conname ' +
        'from pg_catalog.pg_constraint k ' +
        'join pg_catalog.pg_class c on c.oid = k.conrelid join pg_catalog.pg_namespace n on n.oid = c.relnamespace ' +
        'join pg_catalog.pg_class t on t.oid = k.confrelid join pg_catalog.pg_namespace tn on tn.oid = t.relnamespace ' +
        'cross join lateral unnest(k.conkey, k.confkey) with ordinality as u(own, other, place) ' +
        'join pg_catalog.pg_attribute a on a.attrelid = c.oid and a.attnum = u.own ' +
        'join pg_catalog.pg_attribute ta on ta.attrelid = t.oid and ta.attnum = u.other ' +
        'where k.contype = ''f'' and not c.relispartition order by 1, 2, k.conname, u.place';
    sdMysql:
      Result := 'select table_schema, table_name, column_name, referenced_table_schema, referenced_table_name, ' +
        'referenced_column_name, constraint_name from information_schema.key_column_usage ' +
        'where referenced_table_name is not null and (database() is null or table_schema = database()) ' +
        'order by table_schema, table_name, constraint_name, ordinal_position';
  end;
end;

function CatalogKeys(const res: TQueryResult; const tables: TDbTables): TDbKeys;

  function Str(i, j: Integer): string;
  begin
    case res.Rows[i][j].Kind of
      hvEmpty: Result := '';
      hvNumber, hvBool: Result := FloatToStr(res.Rows[i][j].Num);
    else
      Result := res.Rows[i][j].Text;
    end;
  end;

  function TableAt(const schema, name: string): Integer;
  var
    k: Integer;
  begin
    for k := 0 to High(tables) do
      if SameText(tables[k].Name, name) and SameText(tables[k].Schema, schema) then exit(k);
    Result := -1;
  end;

var
  i, t, target, n, k: Integer;
  key, last: string;
begin
  Result := nil;
  n := 0;
  last := '';
  for i := 0 to High(res.Rows) do
  begin
    if Length(res.Rows[i]) < 7 then continue;
    t := TableAt(Str(i, 0), Str(i, 1));
    target := TableAt(Str(i, 3), Str(i, 4));
    if (t < 0) or (target < 0) or (Str(i, 5) = '') then continue;
    key := IntToStr(t) + '/' + Str(i, 6);
    if key <> last then
    begin
      SetLength(Result, n + 1);
      Result[n] := Default(TDbKey);
      Result[n].Table := t;
      Result[n].Target := target;
      Inc(n);
      last := key;
    end;
    k := Length(Result[n - 1].Columns);
    SetLength(Result[n - 1].Columns, k + 1);
    SetLength(Result[n - 1].TargetColumns, k + 1);
    Result[n - 1].Columns[k] := Str(i, 2);
    Result[n - 1].TargetColumns[k] := Str(i, 5);
  end;
end;

function SqlName(dialect: TSqlDialect; const name: string): string;
var
  i: Integer;
  plain: Boolean;
  q: Char;
begin
  plain := (name <> '') and not (name[1] in ['0'..'9']) and (Pos(' ' + LowerCase(name) + ' ', Reserved) = 0);
  for i := 1 to Length(name) do
    { PostgreSQL reads a name without quotes as small letters }
    if not ((name[i] in ['a'..'z', '0'..'9', '_']) or ((dialect <> sdPostgres) and (name[i] in ['A'..'Z']))) then plain := False;
  if plain then exit(name);
  if dialect = sdMysql then q := '`' else q := '"';
  Result := q + StringReplace(name, q, q + q, [rfReplaceAll]) + q;
end;

function TableRef(dialect: TSqlDialect; const t: TDbTable): string;
begin
  Result := SqlName(dialect, t.Name);
  if (t.Schema <> '') and not t.Current then Result := SqlName(dialect, t.Schema) + '.' + Result;
end;

end.
