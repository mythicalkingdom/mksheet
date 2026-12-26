{ Nothing that changes a database gets through a query, on any of the three.  PostgreSQL when MKSHEET_PGTEST
  holds host|database|user|password, MariaDB when MKSHEET_MYTEST does; SQLite when the sqlite3 program is there. }
program queryrefuse_test;
{$mode objfpc}{$H+}

uses Classes, SysUtils, Process, uCellHelper, uQuery, uQuerySqlite, uQueryPg, uQueryMy;

const
  Table = 'mkcalc_refuse';

var
  total, passed: Integer;
  pg: TPgServer;
  my: TMyServer;
  dbf: string;
  dialect: TSqlDialect;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL: ', what);
end;

{ as a query of the user's is run: prepared first, then sent }
function Run(const sql: string): TQueryResult;
var
  native, err: string;
  names: TStringList;
  need: Boolean;
begin
  Result := Default(TQueryResult);
  names := TStringList.Create;
  try
    if not PrepareSql(sql, dialect, native, names, err) then
    begin
      Result.Error := err;
      exit;
    end;
  finally
    names.Free;
  end;
  case dialect of
    sdSqlite: Result := RunSqlite(dbf, native, nil, 10, nil);
    sdPostgres: Result := RunPostgres(pg, native, nil, 10, nil, need);
    sdMysql: Result := RunMysql(my, native, nil, 10, nil, need);
  end;
end;

{ the server's own program, to make and remove the table }
function Outside(const sql: string): Boolean;
var
  p: TProcess;
  i: Integer;
begin
  p := TProcess.Create(nil);
  try
    for i := 1 to GetEnvironmentVariableCount do p.Environment.Add(GetEnvironmentString(i));
    case dialect of
      sdSqlite:
        begin
          p.Executable := ExeSearch('sqlite3', GetEnvironmentVariable('PATH'));
          p.Parameters.AddStrings([dbf, sql]);
        end;
      sdPostgres:
        begin
          p.Executable := 'psql';
          p.Parameters.AddStrings(['-q', '-v', 'ON_ERROR_STOP=1', '-h', pg.Host, '-U', pg.User, '-d', pg.Database, '-c', sql]);
          p.Environment.Add('PGPASSWORD=' + pg.Password);
        end;
      sdMysql:
        begin
          p.Executable := 'mariadb';
          p.Parameters.AddStrings(['-h', my.Host, '-u', my.User, my.Database, '-e', sql]);
          p.Environment.Add('MYSQL_PWD=' + my.Password);
        end;
    end;
    p.Options := [poWaitOnExit];
    p.Execute;
    Result := p.ExitStatus = 0;
  finally
    p.Free;
  end;
end;

procedure Refusals(const name: string);
const
  Writing: array[0..6] of string = (
    'insert into ' + Table + ' values (2)',
    'update ' + Table + ' set i = 3',
    'delete from ' + Table,
    'drop table ' + Table,
    'with x as (select 1) delete from ' + Table,
    'with d as (delete from ' + Table + ' returning i) select i from d',
    'select i into outfile ''/tmp/mkcalc_refuse.txt'' from ' + Table);
var
  i: Integer;
  res: TQueryResult;
  made: Boolean;
begin
  made := Outside('drop table if exists ' + Table) and Outside('create table ' + Table + '(i int)');
  { a server's user may be allowed to read only, which leaves nothing to try the refusals on }
  if not made and (dialect <> sdSqlite) and Outside('select 1') then
  begin
    WriteLn(name, ': this user cannot create a table, refusal tests skipped');
    exit;
  end;
  Check(made and Outside('insert into ' + Table + ' values (1)'), name + ': test data');
  for i := 0 to High(Writing) do
  begin
    res := Run(Writing[i]);
    Check(not res.Ok and (res.Error <> ''), name + ' refuses: ' + Writing[i]);
  end;
  res := Run('select count(*), sum(i) from ' + Table);
  Check(res.Ok and (Length(res.Rows) = 1) and (res.Rows[0][0].Num = 1) and (res.Rows[0][1].Num = 1),
    name + ': the table is as it was: ' + res.Error);
  Check(Outside('drop table ' + Table), name + ': cleaned up');
end;

var
  parts: TStringArray;
begin
  if ExeSearch('sqlite3', GetEnvironmentVariable('PATH')) <> '' then
  begin
    dbf := GetTempDir + 'mkcalc-refuse-' + IntToStr(GetProcessID) + '.db';
    dialect := sdSqlite;
    Refusals('sqlite');
    DeleteFile(dbf);
  end;
  if GetEnvironmentVariable('MKSHEET_PGTEST') <> '' then
  begin
    parts := GetEnvironmentVariable('MKSHEET_PGTEST').Split('|');
    pg := Default(TPgServer);
    pg.Host := parts[0]; pg.Database := parts[1]; pg.User := parts[2]; pg.Password := parts[3];
    dialect := sdPostgres;
    Refusals('postgres');
  end;
  if GetEnvironmentVariable('MKSHEET_MYTEST') <> '' then
  begin
    parts := GetEnvironmentVariable('MKSHEET_MYTEST').Split('|');
    my := Default(TMyServer);
    my.Host := parts[0]; my.Database := parts[1]; my.User := parts[2]; my.Password := parts[3];
    dialect := sdMysql;
    Refusals('mariadb');
  end;
  WriteLn(passed, '/', total, ' checks passed');
  if passed <> total then Halt(1);
end.
