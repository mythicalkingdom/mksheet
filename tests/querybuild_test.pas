program querybuild_test;
{$mode objfpc}{$H+}
{ The builder's SQL is run, not only compared: on SQLite always (sqlite3 makes the file), on PostgreSQL and
  MariaDB when MKSHEET_PGTEST / MKSHEET_MYTEST are set (with mkcalc's sample data). }
uses Classes, SysUtils, Process, uCellHelper, uStyles, uQuery, uCatalog, uQueryBuild, uQuerySqlite, uQueryPg, uQueryMy;

var
  passed, total: Integer;
  dialect: TSqlDialect;
  dbf, prefix, what: string;
  pg: TPgServer;
  my: TMyServer;
  tables: TDbTables;
  keys: TDbKeys;

procedure Check(ok: Boolean; const msg: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL ', what, msg);
end;

function Run(const sql: string; const values: TQueryValues; own: Boolean = False): TQueryResult;
var
  need: Boolean;
begin
  case dialect of
    sdSqlite: Result := RunSqlite(dbf, sql, values, CatalogLimit, nil, own);
    sdPostgres: Result := RunPostgres(pg, sql, values, CatalogLimit, nil, need);
    sdMysql: Result := RunMysql(my, sql, values, CatalogLimit, nil, need);
  end;
end;

{ builds, and runs with these values for the parameters; '<null>' for an empty cell }
function Go(const b: TQueryBuild; const args: array of string; out sql: string): TQueryResult;
var
  params: TQueryParams;
  native, err: string;
  names: TStringList;
  values: TQueryValues;
  i, j: Integer;
begin
  Result := Default(TQueryResult);
  Result.Error := BuildSql(dialect, tables, b, sql, params);
  if Result.Error <> '' then exit;
  names := TStringList.Create;
  try
    if not PrepareSql(sql, dialect, native, names, err) then begin Result.Error := err; exit; end;
    SetLength(values, names.Count);
    for i := 0 to names.Count - 1 do
      for j := 0 to High(params) do
        if params[j].Name = names[i] then
        begin
          values[i] := Default(THelperValue);
          if args[j] <> '<null>' then begin values[i].Kind := hvText; values[i].Text := args[j]; end;
        end;
  finally
    names.Free;
  end;
  Result := Run(native, values);
  if not Result.Ok then Result.Error := Result.Error + LineEnding + sql;
end;

function T(const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(tables) do
    if tables[i].Name = prefix + name then exit(i);
  Result := -1;
end;

{ joins the table the key from 'from' to 'to' leads to, at the query's table parent }
procedure Join(var b: TQueryBuild; parent: Integer; const target: string);
var
  i, n, j: Integer;
begin
  for i := 0 to High(keys) do
  begin
    n := Length(b.Tables);
    if (keys[i].Table = b.Tables[parent].Table) and (keys[i].Target = T(target)) then
    begin
      SetLength(b.Tables, n + 1);
      b.Tables[n].Table := keys[i].Target;
      b.Tables[n].Parent := parent;
      for j := 0 to High(keys[i].Columns) do
      begin
        Insert(keys[i].Columns[j], b.Tables[n].ParentColumns, j);
        Insert(keys[i].TargetColumns[j], b.Tables[n].Columns, j);
      end;
      exit;
    end;
    if (keys[i].Target = b.Tables[parent].Table) and (keys[i].Table = T(target)) then
    begin
      SetLength(b.Tables, n + 1);
      b.Tables[n].Table := keys[i].Table;
      b.Tables[n].Parent := parent;
      for j := 0 to High(keys[i].Columns) do
      begin
        Insert(keys[i].TargetColumns[j], b.Tables[n].ParentColumns, j);
        Insert(keys[i].Columns[j], b.Tables[n].Columns, j);
      end;
      exit;
    end;
  end;
  Check(False, 'no key to ' + target);
end;

procedure Column(var b: TQueryBuild; t_: Integer; const name: string; total_: TBuildTotal = qtNone; sort: TBuildSort = qsNone);
var
  n: Integer;
begin
  n := Length(b.Columns);
  SetLength(b.Columns, n + 1);
  b.Columns[n].T := t_;
  b.Columns[n].Name := name;
  b.Columns[n].Total := total_;
  b.Columns[n].Sort := sort;
end;

procedure Filter(var b: TQueryBuild; t_: Integer; const name: string; op: TBuildOp; const value: string;
  cell: Boolean = False; skip: Boolean = False);
var
  n: Integer;
begin
  n := Length(b.Filters);
  SetLength(b.Filters, n + 1);
  b.Filters[n].T := t_;
  b.Filters[n].Name := name;
  b.Filters[n].Op := op;
  b.Filters[n].Value := value;
  b.Filters[n].FromCell := cell;
  b.Filters[n].SkipEmpty := skip;
end;

function Str(const v: THelperValue): string;
begin
  if v.Kind in [hvNumber, hvBool] then Result := FloatToStr(v.Num) else Result := v.Text;
end;

function GoUnion(const u: TBuildUnion; const args: array of string; out sql: string): TQueryResult;
var
  params: TQueryParams;
  native, err: string;
  names: TStringList;
  values: TQueryValues;
  i, j: Integer;
begin
  Result := Default(TQueryResult);
  Result.Error := BuildUnionSql(dialect, tables, u, sql, params);
  if Result.Error <> '' then exit;
  names := TStringList.Create;
  try
    if not PrepareSql(sql, dialect, native, names, err) then begin Result.Error := err; exit; end;
    SetLength(values, names.Count);
    for i := 0 to names.Count - 1 do
      for j := 0 to High(params) do
        if params[j].Name = names[i] then
        begin
          values[i] := Default(THelperValue);
          if args[j] <> '<null>' then begin values[i].Kind := hvText; values[i].Text := args[j]; end;
        end;
  finally
    names.Free;
  end;
  Result := Run(native, values);
  if not Result.Ok then Result.Error := Result.Error + LineEnding + sql;
end;

procedure Unions;
var
  u: TBuildUnion;
  b: TQueryBuild;
  res: TQueryResult;
  sql: string;

  function Part(const table, shown, filterOn, value: string; cell: Boolean = False): TQueryBuild;
  begin
    Result := Default(TQueryBuild);
    SetLength(Result.Tables, 1);
    Result.Tables[0].Table := T(table);
    Result.Tables[0].Parent := -1;
    Column(Result, 0, shown);
    if filterOn <> '' then Filter(Result, 0, filterOn, boEqual, value, cell);
  end;

begin
  u := Default(TBuildUnion);
  SetLength(u.Parts, 2);
  u.Parts[0] := Part('customers', 'name', '', '');
  u.Parts[0].Columns[0].Sort := qsDown;
  u.Parts[1] := Part('products', 'name', '', '');
  res := GoUnion(u, [], sql);
  Check(res.Ok and (Length(res.Rows) > 40) and (res.Columns[0] = 'name') and (Pos(#10'union'#10, sql) > 0) and
    (Pos('order by name desc', sql) > 0), 'two tables, one list: ' + res.Error);
  Check(res.Ok and (Length(res.Rows) > 1) and (LowerCase(Str(res.Rows[0][0])) >= LowerCase(Str(res.Rows[1][0]))), 'sorted as a whole');

  { the same rows twice: once, or all of them }
  u.Parts[0] := Part('customers', 'id', 'region', 'north');
  u.Parts[1] := Part('customers', 'id', 'region', 'north');
  res := GoUnion(u, [], sql);
  Check(res.Ok and (Length(res.Rows) = 10), 'same rows once: ' + res.Error);
  u.KeepSame := True;
  res := GoUnion(u, [], sql);
  Check(res.Ok and (Length(res.Rows) = 20) and (Pos('union all', sql) > 0), 'or all of them: ' + res.Error);

  { a cell in each: two parameters, though the columns are called alike }
  u.Parts[0] := Part('customers', 'id', 'region', 'B1', True);
  u.Parts[1] := Part('customers', 'id', 'region', 'B2', True);
  res := GoUnion(u, ['north', 'south'], sql);
  Check(res.Ok and (Length(res.Rows) = 20) and (Pos(':region_2', sql) > 0), 'a cell each: ' + res.Error + sql);

  { totals in both, the headings from the first }
  u.Parts[0] := Part('customers', 'region', '', '');
  u.Parts[0].CountRows := True;
  u.Parts[1] := Part('customers', 'region', '', '');
  u.Parts[1].CountRows := True;
  res := GoUnion(u, [], sql);
  Check(res.Ok and (Length(res.Rows) = 8) and (res.Columns[1] = 'row_count'), 'counted by group, twice: ' + res.Error);

  u.Parts[1] := Part('products', 'name', '', '');
  res := GoUnion(u, [], sql);
  Check(not res.Ok and (Pos('Query 2: It shows 1 column and query 1 shows 2', res.Error) = 1), 'columns must match: ' + res.Error);
  u.Parts[0] := Part('customers', 'id', '', '');
  res := GoUnion(u, [], sql);
  if dialect = sdSqlite then Check(res.Ok, 'SQLite mixes: ' + res.Error)
  else Check(not res.Ok and (Pos('text here and a number in query 1', res.Error) > 0), 'and their kinds: ' + res.Error);
  u.Parts[1] := Default(TQueryBuild);
  res := GoUnion(u, [], sql);
  Check(not res.Ok and (res.Error = 'Query 2: Choose a table.'), 'an empty query is named: ' + res.Error);

  SetLength(u.Parts, 1);
  res := GoUnion(u, [], sql);
  Check(res.Ok and (Pos('union', sql) = 0), 'one query is just that: ' + res.Error);

  b := CopyBuild(u.Parts[0]);
  b.Columns[0].Name := 'name';
  Check(u.Parts[0].Columns[0].Name = 'id', 'a copy is its own');
end;

procedure Kept;
var
  u, v: TBuildUnion;
  text, a, b, moved: string;
  params: TQueryParams;
  now: array of TQueryParam;
  other: TDbTables;
  i: Integer;
begin
  u := Default(TBuildUnion);
  SetLength(u.Parts, 2);
  for i := 0 to 1 do
  begin
    SetLength(u.Parts[i].Tables, 1);
    u.Parts[i].Tables[0].Table := T('customers');
    u.Parts[i].Tables[0].Parent := -1;
    Join(u.Parts[i], 0, 'orders');
    u.Parts[i].Tables[1].Keep := True;
    Column(u.Parts[i], 0, 'name', qtNone, qsDown);
    Column(u.Parts[i], 1, 'id', qtCount);
    Filter(u.Parts[i], 0, 'region', boEqual, 'B' + IntToStr(i + 1), True, i = 1);
  end;
  u.KeepSame := True;
  Check(BuildUnionSql(dialect, tables, u, a, params) = '', 'choices to keep');
  text := BuildToText(tables, u);
  Check((BuildFromText(text, tables, v) = '') and (BuildUnionSql(dialect, tables, v, b, params) = '') and (a = b),
    'kept and read back, the same SQL');

  { the list in another order }
  other := Copy(tables);
  other[0] := tables[High(tables)];
  other[High(other)] := tables[0];
  Check((BuildFromText(text, other, v) = '') and (BuildUnionSql(dialect, other, v, b, params) = '') and (a = b), 'tables are found by name');

  SetLength(now, 1);
  now[0].Name := 'region_2';
  now[0].Source := 'D9';
  TakeCells(dialect, tables, v, now);
  BuildFromText(text, tables, v);
  TakeCells(dialect, tables, v, now);
  Check((v.Parts[0].Filters[0].Value = 'B1') and (v.Parts[1].Filters[0].Value = 'D9'), 'a cell changed since goes to its filter');

  moved := StringReplace(text, '"region"', '"gone"', [rfReplaceAll]);
  Check(Pos('no column "gone"', BuildFromText(moved, tables, v)) > 0, 'a column that went is said');
  Check((Pos('There is no table', BuildFromText(text, nil, v)) = 1) and (Length(v.Parts) = 0), 'and a table');
  Check(BuildFromText('{"parts":[{"tables":[],"columns":[{"table":7}],"filters":[]}]}', tables, v) <> '', 'a number out of range');
  Check(BuildFromText('nonsense', tables, v) <> '', 'not choices at all');
  Check(SameSql('select 1'#13#10'from x  '#10, 'select 1'#10'from x') and not SameSql('select 2', 'select 1'), 'the same SQL or edited');
end;

{ the same questions of the sample data, whichever database holds it }
procedure Questions;
var
  b, c: TQueryBuild;
  res: TQueryResult;
  sql: string;
begin
  res := Run(CatalogSql(dialect), nil, True);
  tables := CatalogTables(res);
  Check(res.Ok, 'tables: ' + res.Error);
  res := Run(KeysSql(dialect), nil, True);
  keys := CatalogKeys(res, tables);
  Check(res.Ok and (Length(keys) = 3), 'three foreign keys: ' + res.Error + IntToStr(Length(keys)));
  if (T('orders') < 0) or (Length(keys) <> 3) then exit;

  b := Default(TQueryBuild);
  SetLength(b.Tables, 1);
  b.Tables[0].Table := T('orders');
  b.Tables[0].Parent := -1;
  Column(b, 0, 'id', qtNone, qsDown);
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 400) and (Str(res.Rows[0][0]) = '400') and (Pos('.id', sql) = 0), 'one table: ' + res.Error);

  Join(b, 0, 'customers');
  Join(b, 0, 'order_items');
  Join(b, 2, 'products');
  b.Columns := nil;
  Column(b, 1, 'name', qtNone, qsUp);
  Column(b, 3, 'name');
  Column(b, 2, 'quantity', qtSum);
  Filter(b, 1, 'region', boEqual, 'north');
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) > 0) and (res.Columns[0] = prefix + 'customers_name') and
    (res.Columns[1] = prefix + 'products_name') and (res.Columns[2] = 'sum_quantity'), 'joins and totals: ' + res.Error);

  b.Columns := nil;
  b.Filters := nil;
  b.CountRows := True;
  Column(b, 1, 'region', qtNone, qsUp);
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 4) and (res.Columns[1] = 'row_count'), 'rows counted by group: ' + res.Error);

  c := b;
  SetLength(c.Tables, Length(b.Tables));
  RemoveBuildTable(c, 2);
  Check((Length(c.Tables) = 2) and (Length(c.Columns) = 1), 'removing a table takes what hangs on it');

  b := Default(TQueryBuild);
  SetLength(b.Tables, 1);
  b.Tables[0].Table := T('customers');
  b.Tables[0].Parent := -1;
  Column(b, 0, 'id');
  Filter(b, 0, 'region', boEqual, 'B1', True);
  res := Go(b, ['north'], sql);
  Check(res.Ok and (Length(res.Rows) = 10), 'a filter from a cell: ' + res.Error);
  b.Filters[0].SkipEmpty := True;
  res := Go(b, ['north'], sql);
  Check(res.Ok and (Length(res.Rows) = 10), 'optional, filled: ' + res.Error);
  res := Go(b, ['<null>'], sql);
  Check(res.Ok and (Length(res.Rows) = 40), 'optional, empty: ' + res.Error);
  b.Filters := nil;
  Filter(b, 0, 'id', boAtMost, 'B1', True, True);
  res := Go(b, ['5'], sql);
  Check(res.Ok and (Length(res.Rows) = 5), 'optional number: ' + res.Error);
  res := Go(b, ['<null>'], sql);
  Check(res.Ok and (Length(res.Rows) = 40), 'optional number, empty: ' + res.Error);
  b.Filters := nil;
  Filter(b, 0, 'since', boAtLeast, '2024-01-01');
  Filter(b, 0, 'id', boMore, '3');
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) > 0) and (Length(res.Rows) < 40), 'fixed date and number: ' + res.Error);
  Check((Pos('id > 3', sql) > 0) and (Pos('since >= ''2024-01-01''', sql) > 0), 'a number as it is, a date in quotes: ' + sql);
  b.Filters := nil;
  Filter(b, 0, 'name', boContains, 'BIRCH');
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 4), 'contains, any case: ' + res.Error);
  b.Filters := nil;
  Filter(b, 0, 'name', boStarts, 'B1', True, True);
  res := Go(b, ['fir'], sql);
  Check(res.Ok and (Length(res.Rows) = 4), 'starts with a cell: ' + res.Error);
  res := Go(b, ['<null>'], sql);
  Check(res.Ok and (Length(res.Rows) = 40), 'starts with, empty: ' + res.Error);
  b.Filters := nil;
  Filter(b, 0, 'name', boContains, '%');
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 0), 'a percent sign is only itself: ' + res.Error);
  b.Filters := nil;
  Filter(b, 0, 'name', boEqual, 'x'' or ''1''=''1 \');
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 0), 'a value stays a value: ' + res.Error);
  b.Filters := nil;
  Filter(b, 0, 'name', boNotEmpty, '');
  Filter(b, 0, 'id', boNotEqual, '1');
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 39), 'not empty, is not: ' + res.Error);

  if dialect <> sdSqlite then
  begin
    c := b;
    c.Columns := nil;
    Column(c, 0, 'name', qtSum);
    res := Go(c, [], sql);
    Check(not res.Ok and (Pos('not a number', res.Error) > 0), 'no sum of a text: ' + res.Error);
  end;

  { customers without any order stay with a left join: none here, but it has to run }
  b.Filters := nil;
  Join(b, 0, 'orders');
  b.Tables[1].Keep := True;
  Join(b, 1, 'order_items');
  Column(b, 1, 'id', qtCount);
  Column(b, 2, 'quantity', qtMax);
  res := Go(b, [], sql);
  Check(res.Ok and (Length(res.Rows) = 40) and (Pos('left join', sql) > 0) and
    (Pos('left join', Copy(sql, Pos('left join', sql) + 5, MaxInt)) > 0), 'left join, and what hangs on it: ' + res.Error);
  Unions;
  Kept;
end;

var
  parts: TStringArray;
  script, ignored: string;
  lines: TStringList;

begin
  dbf := GetTempDir(False) + 'mkbuild_test.db';
  DeleteFile(dbf);
  script := 'create table customers(id integer primary key, name text, region text, since date);' +
    'create table products(id integer primary key, name text, price real);' +
    'create table orders(id integer primary key, customer_id integer references customers, ordered date);' +
    'create table order_items(order_id integer references orders(id), line integer, product_id integer references products(id), quantity integer);' +
    'with recursive n(i) as (select 1 union all select i + 1 from n where i < 40) insert into customers select i, ' +
    'case (i - 1) % 10 when 1 then ''Birch'' when 5 then ''Fir'' else ''Elm'' end || '' '' || i, ' +
    'case (i * 7) % 4 when 0 then ''north'' when 1 then ''south'' when 2 then ''east'' else ''west'' end, date(''2019-01-15'', ''+'' || (i * 53) || '' days'') from n;' +
    'insert into products values (1, ''Pen'', 1.5), (2, ''Pad'', 3);' +
    'with recursive n(i) as (select 1 union all select i + 1 from n where i < 400) insert into orders select i, 1 + (i * 13) % 40, ''2026-01-01'' from n;' +
    'insert into order_items select id, 1, 1 + id % 2, 1 + id % 12 from orders;';
  what := 'sqlite: ';
  dialect := sdSqlite;
  prefix := '';
  if RunCommand('sqlite3', [dbf, script], ignored) then Questions else Check(False, 'sqlite3 could not make the database');
  DeleteFile(dbf);
  if GetEnvironmentVariable('MKSHEET_PGTEST') <> '' then
  begin
    parts := GetEnvironmentVariable('MKSHEET_PGTEST').Split('|');
    pg := Default(TPgServer);
    pg.Host := parts[0]; pg.Database := parts[1]; pg.User := parts[2]; pg.Password := parts[3];
    what := 'postgres: ';
    dialect := sdPostgres;
    Questions;
  end;
  if GetEnvironmentVariable('MKSHEET_MYTEST') <> '' then
  begin
    parts := GetEnvironmentVariable('MKSHEET_MYTEST').Split('|');
    my := Default(TMyServer);
    my.Host := parts[0]; my.Database := parts[1]; my.User := parts[2]; my.Password := parts[3];
    what := 'mariadb: ';
    dialect := sdMysql;
    prefix := 'sample_';
    Questions;
  end;
  WriteLn(passed, '/', total, ' checks passed');
  if passed <> total then Halt(1);
end.
