program querymy_test;
{$mode objfpc}{$H+}
{ Against a real server, only when MKSHEET_MYTEST is set: host|database|user|password
  The user must be able to create tables; the test makes tables mkcalc_test_* and drops them again. }
uses Classes, SysUtils, Process, uCellHelper, uQuery, uQueryMy;

var
  passed, total: Integer;
  server: TMyServer;
  parts: TStringArray;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL ', what);
end;

function Sql(const q: string): Boolean;
var
  p: TProcess;
  i: Integer;
begin
  p := TProcess.Create(nil);
  try
    p.Executable := 'mariadb';
    p.Parameters.AddStrings(['-h', server.Host, '-u', server.User, server.Database, '-e', q]);
    for i := 1 to GetEnvironmentVariableCount do p.Environment.Add(GetEnvironmentString(i));
    p.Environment.Add('MYSQL_PWD=' + server.Password);
    p.Options := [poWaitOnExit];
    p.Execute;
    Result := p.ExitStatus = 0;
  finally
    p.Free;
  end;
end;

function Run(const q: string; const v: array of string; limit: Integer = DefaultRowLimit): TQueryResult;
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
    if not PrepareSql(q, sdMysql, native, names, err) then begin Result.Error := err; exit; end;
  finally
    names.Free;
  end;
  SetLength(values, Length(v));
  for i := 0 to High(v) do
  begin
    values[i] := Default(THelperValue);
    if v[i] <> '<null>' then begin values[i].Kind := hvText; values[i].Text := v[i]; end;
  end;
  Result := RunMysql(server, native, values, limit, nil, need);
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
  bad: TMyServer;
  stop: TStop;
  none: TQueryValues;
  native, err: string;
  names: TStringList;

begin
  { the scanner and the writing of values need no server }
  names := TStringList.Create;
  Check(PrepareSql('select "a\" :no", ''it\'' :no'', `:no`, 1--:yes'#10'# :no'#10'-- :no'#10'from t where x = :two', sdMysql, native, names, err) and
    (names.Count = 2) and (names[0] = 'yes') and (names[1] = 'two'), 'quotes and comments: ' + err);
  Check(not PrepareSql('select 1 /*! , 2 */', sdMysql, native, names, err), 'comment that runs');
  Check(not PrepareSql('select 1 /*M! , 2 */', sdMysql, native, names, err), 'comment that MariaDB runs');
  Check(not PrepareSql('select ?', sdMysql, native, names, err), 'native parameter refused');
  names.Free;

  if GetEnvironmentVariable('MKSHEET_MYTEST') = '' then
  begin
    WriteLn(passed, '/', total, ' checks passed (MKSHEET_MYTEST not set: server tests skipped)');
    if passed <> total then Halt(1);
    Halt(0);
  end;
  parts := GetEnvironmentVariable('MKSHEET_MYTEST').Split('|');
  server := Default(TMyServer);
  server.Host := parts[0];
  server.Database := parts[1];
  server.User := parts[2];
  server.Password := parts[3];
  Check(Sql('drop table if exists mkcalc_test_o; create table mkcalc_test_o(id int primary key, region varchar(20), amount decimal(12,2), ' +
    'day date, at datetime, paid boolean, big bigint, note text, raw varbinary(8)) charset utf8mb4;' +
    'insert into mkcalc_test_o values (1,''north'',10.50,''2026-03-01'',''2026-03-01 13:30:00'',true,9007199254740993,''=1+1'',x''0102''),' +
    '(2,''south'',20,null,null,false,5,null,null),(3,''north'',30,''2026-12-31'',null,null,null,''it''''s'',null);'), 'test data');

  res := Run('select id, amount, day, at, paid, big, note, raw from mkcalc_test_o where region = :r order by id', ['north']);
  Check(res.Ok and (Length(res.Rows) = 2) and (Length(res.Columns) = 8), 'rows: ' + res.Error);
  if res.Ok and (Length(res.Rows) = 2) then
  begin
    Check((res.Rows[0][1].Kind = hvNumber) and (res.Rows[0][1].Num = 10.5), 'decimal');
    Check((res.Rows[0][2].Kind = hvNumber) and (res.ColFormats[2] = 'YYYY-MM-DD') and (res.Rows[0][2].Num = 46082), 'date');
    Check(Abs(res.Rows[0][3].Num - (46082 + 13.5 / 24)) < 1e-6, 'datetime');
    Check((res.Rows[0][4].Kind = hvBool) and (res.Rows[0][4].Num = 1), 'boolean');
    Check((res.Rows[0][5].Kind = hvText) and (res.Rows[0][5].Text = '9007199254740993'), 'a long number stays text');
    Check((res.Rows[0][6].Kind = hvText) and (res.Rows[0][6].Text = '=1+1'), 'text');
    Check(res.Rows[0][7].Text = '(binary, 2 bytes)', 'binary: ' + res.Rows[0][7].Text);
    Check(res.Rows[1][4].Kind = hvEmpty, 'null');
  end;
  res := Run('select id from mkcalc_test_o where id = :i and day = :d', ['1', '2026-03-01']);
  Check(res.Ok and (Length(res.Rows) = 1), 'number and date as texts: ' + res.Error);
  res := Run('select id from mkcalc_test_o where (:r is null or region = :r)', ['<null>']);
  Check(res.Ok and (Length(res.Rows) = 3), 'optional filter: ' + res.Error);
  res := Run('select id from mkcalc_test_o where region = :r', [''' or 1=1 -- ']);
  Check(res.Ok and (Length(res.Rows) = 0), 'a value stays a value: ' + res.Error);
  res := Run('select :a, :b', ['é \ " '' ☃', '']);
  Check(res.Ok and (res.Rows[0][0].Text = 'é \ " '' ☃') and (res.Rows[0][1].Text = ''), 'any text comes back as sent: ' + res.Error);
  res := Run('select id from mkcalc_test_o where region = :r', ['nowhere']);
  Check(res.Ok and (Length(res.Rows) = 0) and (Length(res.Columns) = 1), 'no rows keeps the header: ' + res.Error);
  res := Run('with recursive n(i) as (select 1 union all select i + 1 from n where i < 900) select a.i from n a, n b', [], 10);
  Check(res.Ok and res.Truncated and (Length(res.Rows) = 10), 'row limit: ' + res.Error);
  res := Run('select id from mkcalc_test_o', [], 3);
  Check(res.Ok and not res.Truncated and (Length(res.Rows) = 3), 'exactly the limit');
  Check(not Run('delete from mkcalc_test_o', []).Ok, 'delete refused');
  Check(not Run('drop table mkcalc_test_o', []).Ok, 'drop refused');
  Check(not Run('set session transaction read write', []).Ok, 'a command is not a query');
  Check(not Run('select * from mkcalc_test_o into outfile ''/tmp/x''', []).Ok, 'outfile refused');
  Check(not Run('select 1; delete from mkcalc_test_o', []).Ok, 'two statements');
  none := nil;
  Check(not RunMysql(server, 'select 1; delete from mkcalc_test_o', none, 10, nil, need).Ok, 'two statements are refused by the server too');
  { a function that writes, called from a select, meets the read-only transaction }
  res := Run('select count(*) from mkcalc_test_o', []);
  Check(res.Ok and (res.Rows[0][0].Num = 3), 'nothing was deleted: ' + res.Error);
  res := Run('select nothing from nowhere', []);
  Check(not res.Ok and (res.Error <> ''), 'an error is reported');
  res := Run('show tables', []);
  Check(res.Ok and (Length(res.Rows) >= 1), 'show tables: ' + res.Error);

  stop := TStop.Create;
  stop.From := GetTickCount64;
  res := RunMysql(server, 'select sleep(20)', none, 10, @stop.Check, need);
  Check(res.Cancelled and (GetTickCount64 - stop.From < 5000), 'cancel: ' + res.Error);
  stop.Free;

  bad := server;
  bad.Password := '';
  res := RunMysql(bad, 'select 1', none, 10, nil, need);
  Check(not res.Ok and need, 'asks for a password');
  bad := server;
  bad.SslMode := 'require';
  res := RunMysql(bad, 'select 1', none, 10, nil, need);
  WriteLn('encryption required: ok=', res.Ok, ' ', res.Error);
  Check(res.Ok or (res.Error <> ''), 'encryption: an answer either way');
  bad := server;
  bad.Host := '127.0.0.1';
  res := RunMysql(bad, 'select 1', none, 10, nil, need);
  Check(res.Ok, 'over TCP: ' + res.Error);

  Check(Sql('drop table mkcalc_test_o'), 'cleaned up');
  WriteLn(passed, '/', total, ' checks passed');
  if passed <> total then Halt(1);
end.
