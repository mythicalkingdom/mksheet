program catalog_test;
{$mode objfpc}{$H+}
{ Names and the list of tables: SQLite always (sqlite3 makes the file), PostgreSQL and MariaDB when
  MKSHEET_PGTEST / MKSHEET_MYTEST are set (host|database|user|password, with mkcalc's sample data). }
uses Classes, SysUtils, Process, uQuery, uCatalog, uQuerySqlite, uQueryPg, uQueryMy;

var
  passed, total: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL ', what);
end;

function Find(const t: TDbTables; const name: string): Integer;
var
  i: Integer;
begin
  Result := -1;
  for i := 0 to High(t) do
    if t[i].Name = name then exit(i);
end;

{ every table the database lists can be read with the names as written for it }
function AllReadable(dialect: TSqlDialect; const t: TDbTables; const run: string; const pg: TPgServer; const my: TMyServer): string;
var
  i, j: Integer;
  sql, cols: string;
  res: TQueryResult;
  need: Boolean;
begin
  Result := '';
  for i := 0 to High(t) do
  begin
    cols := '';
    for j := 0 to High(t[i].Columns) do
    begin
      if j > 0 then cols := cols + ', ';
      cols := cols + SqlName(dialect, t[i].Columns[j].Name);
    end;
    sql := 'select ' + cols + ' from ' + TableRef(dialect, t[i]);
    case dialect of
      sdSqlite: res := RunSqlite(run, sql, nil, 1, nil);
      sdPostgres: res := RunPostgres(pg, sql, nil, 1, nil, need);
      sdMysql: res := RunMysql(my, sql, nil, 1, nil, need);
    end;
    if not res.Ok then exit(sql + ': ' + res.Error);
  end;
end;

var
  t: TDbTables;
  res: TQueryResult;
  dbf, why: string;
  parts: TStringArray;
  pg: TPgServer;
  my: TMyServer;
  need: Boolean;
  tb: TDbTable;
  ignored: string;

begin
  Check((SqlName(sdPostgres, 'orders') = 'orders') and (SqlName(sdPostgres, 'Orders') = '"Orders"') and
    (SqlName(sdSqlite, 'Orders') = 'Orders') and (SqlName(sdMysql, 'order') = '`order`') and
    (SqlName(sdPostgres, 'a b"c') = '"a b""c"') and (SqlName(sdMysql, 'a`b') = '`a``b`') and
    (SqlName(sdPostgres, '2024') = '"2024"'), 'names quoted when needed');
  tb := Default(TDbTable);
  tb.Schema := 'sample';
  tb.Name := 'orders';
  Check(TableRef(sdPostgres, tb) = 'sample.orders', 'schema written');
  tb.Current := True;
  Check(TableRef(sdPostgres, tb) = 'orders', 'schema left out');

  dbf := GetTempDir(False) + 'mkcatalog_test.db';
  DeleteFile(dbf);
  Check(RunCommand('sqlite3', [dbf, 'create table "order"("Select" integer, "two words" text); create table t(a real, b);' +
    'create view v as select a from t;'], ignored), 'sqlite3 made the database');
  res := RunSqlite(dbf, CatalogSql(sdSqlite), nil, CatalogLimit, nil, True);
  t := CatalogTables(res);
  Check(res.Ok and (Length(t) = 3), 'sqlite tables and a view: ' + res.Error);
  if Length(t) = 3 then
    Check((t[0].Name = 'order') and (Length(t[0].Columns) = 2) and (t[0].Columns[1].Name = 'two words') and
      (LowerCase(t[0].Columns[0].TypeName) = 'integer'), 'columns and types');
  why := AllReadable(sdSqlite, t, dbf, pg, my);
  Check(why = '', why);
  Check(not RunSqlite(dbf, CatalogSql(sdSqlite), nil, CatalogLimit, nil).Ok, 'a user''s query still has no pragma');
  DeleteFile(dbf);

  if GetEnvironmentVariable('MKSHEET_PGTEST') <> '' then
  begin
    parts := GetEnvironmentVariable('MKSHEET_PGTEST').Split('|');
    pg := Default(TPgServer);
    pg.Host := parts[0]; pg.Database := parts[1]; pg.User := parts[2]; pg.Password := parts[3];
    res := RunPostgres(pg, CatalogSql(sdPostgres), nil, CatalogLimit, nil, need);
    t := CatalogTables(res);
    Check(res.Ok and (Find(t, 'order_items') >= 0), 'postgres tables: ' + res.Error);
    if Find(t, 'orders') >= 0 then
      Check((TableRef(sdPostgres, t[Find(t, 'orders')]) = 'sample.orders') and (t[Find(t, 'orders')].Columns[2].TypeName = 'date'),
        'postgres schema and type');
    why := AllReadable(sdPostgres, t, '', pg, my);
    Check(why = '', why);
  end;
  if GetEnvironmentVariable('MKSHEET_MYTEST') <> '' then
  begin
    parts := GetEnvironmentVariable('MKSHEET_MYTEST').Split('|');
    my := Default(TMyServer);
    my.Host := parts[0]; my.Database := parts[1]; my.User := parts[2]; my.Password := parts[3];
    res := RunMysql(my, CatalogSql(sdMysql), nil, CatalogLimit, nil, need);
    t := CatalogTables(res);
    Check(res.Ok and (Find(t, 'sample_order_items') >= 0), 'mariadb tables: ' + res.Error);
    if Find(t, 'sample_orders') >= 0 then
      Check((TableRef(sdMysql, t[Find(t, 'sample_orders')]) = 'sample_orders') and
        (t[Find(t, 'sample_orders')].Columns[2].TypeName = 'date'), 'mariadb names and type');
    why := AllReadable(sdMysql, t, '', pg, my);
    Check(why = '', why);
  end;
  WriteLn(passed, '/', total, ' checks passed');
  if passed <> total then Halt(1);
end.
