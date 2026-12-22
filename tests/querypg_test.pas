program querypg_test;
{$mode objfpc}{$H+}
{ Against a real server, only when MKSHEET_PGTEST is set: host|database|user|password
  The user must be able to create a schema; the test makes mkcalc_test and drops it again. }
uses Classes, SysUtils, Process, uCellHelper, uQuery, uQueryPg;

var
  passed, total: Integer;
  server: TPgServer;
  parts: TStringArray;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL ', what);
end;

function Psql(const sql: string): Boolean;
var
  p: TProcess;
  i: Integer;
begin
  p := TProcess.Create(nil);
  try
    p.Executable := 'psql';
    p.Parameters.AddStrings(['-q', '-v', 'ON_ERROR_STOP=1', '-h', server.Host, '-U', server.User, '-d', server.Database, '-c', sql]);
    for i := 1 to GetEnvironmentVariableCount do p.Environment.Add(GetEnvironmentString(i));
    p.Environment.Add('PGPASSWORD=' + server.Password);
    p.Options := [poWaitOnExit];
    p.Execute;
    Result := p.ExitStatus = 0;
  finally
    p.Free;
  end;
end;

function Run(const sql: string; const v: array of string; limit: Integer = DefaultRowLimit): TQueryResult;
var
  native, err: string;
  names: TStringList;
  values: TQueryValues;
  i: Integer;
  need: Boolean;
begin
  Result := Default(TQueryResult);
  names := TStringList.Create;
  try
    if not PrepareSql(sql, sdPostgres, native, names, err) then begin Result.Error := err; exit; end;
  finally
    names.Free;
  end;
  SetLength(values, Length(v));
  for i := 0 to High(v) do
  begin
    values[i] := Default(THelperValue);
    if v[i] <> '<null>' then begin values[i].Kind := hvText; values[i].Text := v[i]; end;
  end;
  Result := RunPostgres(server, native, values, limit, nil, need);
end;

type
  TStop = class
    From: QWord;
    function Check: Boolean;
  end;

function TStop.Check: Boolean;
begin
  Result := GetTickCount64 - From > 300;
end;

var
  res: TQueryResult;
  need: Boolean;
  bad: TPgServer;
  stop: TStop;
  none: TQueryValues;

begin
  if GetEnvironmentVariable('MKSHEET_PGTEST') = '' then
  begin
    WriteLn('MKSHEET_PGTEST not set: PostgreSQL tests skipped');
    Halt(0);
  end;
  parts := GetEnvironmentVariable('MKSHEET_PGTEST').Split('|');
  server := Default(TPgServer);
  server.Host := parts[0];
  server.Database := parts[1];
  server.User := parts[2];
  server.Password := parts[3];
  Check(Psql('drop schema if exists mkcalc_test cascade; create schema mkcalc_test;' +
    'create table mkcalc_test.o(id int primary key, region text, amount numeric(12,2), day date, at timestamp, paid boolean, big bigint, note text);' +
    'insert into mkcalc_test.o values (1,''north'',10.50,''2026-03-01'',''2026-03-01 13:30:00'',true,9007199254740993,''=1+1''),' +
    '(2,''south'',20,null,null,false,5,null),(3,''north'',30,''2026-12-31'',null,null,null,''it''''s'');'), 'test data');

  res := Run('select id, amount, day, at, paid, big, note from mkcalc_test.o where region = :r order by id', ['north']);
  Check(res.Ok and (Length(res.Rows) = 2) and (Length(res.Columns) = 7), 'rows: ' + res.Error);
  if res.Ok and (Length(res.Rows) = 2) then
  begin
    Check((res.Rows[0][1].Kind = hvNumber) and (res.Rows[0][1].Num = 10.5), 'numeric');
    Check((res.Rows[0][2].Kind = hvNumber) and (res.ColFormats[2] = 'YYYY-MM-DD') and (res.Rows[0][2].Num = 46082), 'date');
    Check(Abs(res.Rows[0][3].Num - (46082 + 13.5 / 24)) < 1e-6, 'timestamp');
    Check((res.Rows[0][4].Kind = hvBool) and (res.Rows[0][4].Num = 1), 'boolean');
    Check((res.Rows[0][5].Kind = hvText) and (res.Rows[0][5].Text = '9007199254740993'), 'a long number stays text');
    Check((res.Rows[0][6].Kind = hvText) and (res.Rows[0][6].Text = '=1+1'), 'text');
    Check(res.Rows[1][4].Kind = hvEmpty, 'null');
  end;
  res := Run('select id from mkcalc_test.o where id = :i and day = :d', ['1', '2026-03-01']);
  Check(res.Ok and (Length(res.Rows) = 1), 'number and date parameters: ' + res.Error);
  res := Run('select id from mkcalc_test.o where (:r::text is null or region = :r)', ['<null>']);
  Check(res.Ok and (Length(res.Rows) = 3), 'optional filter: ' + res.Error);
  res := Run('select id from mkcalc_test.o where region = :r', ['nowhere']);
  Check(res.Ok and (Length(res.Rows) = 0) and (Length(res.Columns) = 1), 'no rows keeps the header: ' + res.Error);
  res := Run('select generate_series(1, 100000)', [], 10);
  Check(res.Ok and res.Truncated and (Length(res.Rows) = 10), 'row limit: ' + res.Error);
  res := Run('select generate_series(1, 10)', [], 10);
  Check(res.Ok and not res.Truncated and (Length(res.Rows) = 10), 'exactly the limit');
  res := Run('delete from mkcalc_test.o', []);
  Check(not res.Ok and (Pos('read-only', res.Error) > 0), 'delete refused: ' + res.Error);
  res := Run('create table mkcalc_test.x(i int)', []);
  Check(not res.Ok, 'create refused');
  res := Run('set transaction read write', []);
  Check(not res.Ok, 'a command is not a query');
  res := Run('select 1; delete from mkcalc_test.o', []);
  Check(not res.Ok and (Pos('one statement', res.Error) > 0), 'two statements');
  res := RunPostgres(server, 'select 1; delete from mkcalc_test.o', nil, 10, nil, need);
  Check(not res.Ok, 'two statements are refused by the server too');
  res := Run('select count(*) from mkcalc_test.o', []);
  Check(res.Ok and (res.Rows[0][0].Num = 3), 'nothing was deleted');
  res := Run('select nothing from nowhere', []);
  Check(not res.Ok and (res.Error <> ''), 'an error is reported');

  stop := TStop.Create;
  stop.From := GetTickCount64;
  none := nil;
  res := RunPostgres(server, 'select pg_sleep(20)', none, 10, @stop.Check, need);
  Check(res.Cancelled and (GetTickCount64 - stop.From < 5000), 'cancel');
  stop.Free;

  bad := server;
  bad.Password := '';
  res := RunPostgres(bad, 'select 1', nil, 10, nil, need);
  Check(not res.Ok and need, 'asks for a password');
  bad.Password := 'wrong';
  res := RunPostgres(bad, 'select 1', nil, 10, nil, need);
  Check(not res.Ok and not need and (res.Error <> ''), 'wrong password');

  Check(Psql('drop schema mkcalc_test cascade'), 'cleaned up');
  WriteLn(passed, '/', total, ' checks passed');
  if passed <> total then Halt(1);
end.
