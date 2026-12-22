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

{ A query on a PostgreSQL server through libpq, which is loaded when first used.  The statement runs in a
  read-only transaction that is always rolled back.  It is sent with the protocol that takes exactly one
  statement, with its parameters apart. }
unit uQueryPg;
{$mode objfpc}{$H+}

interface

uses uQuery;

type
  TPgServer = record
    Host: string;            { '' the local socket }
    Port: Integer;           { 0 the usual one }
    Database, User: string;
    Password: string;        { '' none given: libpq may find one in ~/.pgpass }
    SslMode: string;         { '' prefer }
  end;

{ sql holds $1, $2 (PrepareSql) and values follow their numbers.  needPassword: the server asked for one and
  none was given. }
function RunPostgres(const server: TPgServer; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; out needPassword: Boolean): TQueryResult;

implementation

uses SysUtils, dynlibs, uCellHelper, uDates, uFormula, uSheet;

type
  PConn = Pointer;
  PRes = Pointer;
  PPAnsi = ^PAnsiChar;

var
  Lib: TLibHandle = NilHandle;
  PQconnectdbParams: function(keywords, values: PPAnsi; expand: Integer): PConn; cdecl;
  PQstatus: function(c: PConn): Integer; cdecl;
  PQerrorMessage: function(c: PConn): PAnsiChar; cdecl;
  PQfinish: procedure(c: PConn); cdecl;
  PQconnectionNeedsPassword: function(c: PConn): Integer; cdecl;
  PQsetNoticeProcessor: function(c: PConn; proc, arg: Pointer): Pointer; cdecl;
  PQexec: function(c: PConn; q: PAnsiChar): PRes; cdecl;
  PQsendQueryParams: function(c: PConn; command: PAnsiChar; n: Integer; types: Pointer; values: PPAnsi;
    lengths, formats: Pointer; resultFormat: Integer): Integer; cdecl;
  PQsetSingleRowMode: function(c: PConn): Integer; cdecl;
  PQconsumeInput: function(c: PConn): Integer; cdecl;
  PQisBusy: function(c: PConn): Integer; cdecl;
  PQgetResult: function(c: PConn): PRes; cdecl;
  PQresultStatus: function(r: PRes): Integer; cdecl;
  PQresultErrorMessage: function(r: PRes): PAnsiChar; cdecl;
  PQntuples: function(r: PRes): Integer; cdecl;
  PQnfields: function(r: PRes): Integer; cdecl;
  PQfname: function(r: PRes; col: Integer): PAnsiChar; cdecl;
  PQftype: function(r: PRes; col: Integer): LongWord; cdecl;
  PQgetisnull: function(r: PRes; row, col: Integer): Integer; cdecl;
  PQgetlength: function(r: PRes; row, col: Integer): Integer; cdecl;
  PQgetvalue: function(r: PRes; row, col: Integer): PAnsiChar; cdecl;
  PQclear: procedure(r: PRes); cdecl;
  PQgetCancel: function(c: PConn): Pointer; cdecl;
  PQcancel: function(cancel: Pointer; errbuf: PAnsiChar; size: Integer): Integer; cdecl;
  PQfreeCancel: procedure(cancel: Pointer); cdecl;

const
  ConnectionOk = 0;
  CommandOk = 1;
  TuplesOk = 2;
  SingleTuple = 9;

function LoadLib(out err: string): Boolean;
var
  missing: Boolean;

  function P(const name: string): Pointer;
  begin
    Result := GetProcedureAddress(Lib, name);
    if Result = nil then missing := True;
  end;

begin
  err := '';
  if Lib <> NilHandle then exit(True);
  {$IFDEF WINDOWS}
  Lib := LoadLibrary('libpq.dll');
  {$ELSE}{$IFDEF DARWIN}
  Lib := LoadLibrary('libpq.5.dylib');
  {$ELSE}
  Lib := LoadLibrary('libpq.so.5');
  {$ENDIF}{$ENDIF}
  missing := Lib = NilHandle;
  if not missing then
  begin
    Pointer(PQconnectdbParams) := P('PQconnectdbParams');
    Pointer(PQstatus) := P('PQstatus');
    Pointer(PQerrorMessage) := P('PQerrorMessage');
    Pointer(PQfinish) := P('PQfinish');
    Pointer(PQconnectionNeedsPassword) := P('PQconnectionNeedsPassword');
    Pointer(PQsetNoticeProcessor) := P('PQsetNoticeProcessor');
    Pointer(PQexec) := P('PQexec');
    Pointer(PQsendQueryParams) := P('PQsendQueryParams');
    Pointer(PQsetSingleRowMode) := P('PQsetSingleRowMode');
    Pointer(PQconsumeInput) := P('PQconsumeInput');
    Pointer(PQisBusy) := P('PQisBusy');
    Pointer(PQgetResult) := P('PQgetResult');
    Pointer(PQresultStatus) := P('PQresultStatus');
    Pointer(PQresultErrorMessage) := P('PQresultErrorMessage');
    Pointer(PQntuples) := P('PQntuples');
    Pointer(PQnfields) := P('PQnfields');
    Pointer(PQfname) := P('PQfname');
    Pointer(PQftype) := P('PQftype');
    Pointer(PQgetisnull) := P('PQgetisnull');
    Pointer(PQgetlength) := P('PQgetlength');
    Pointer(PQgetvalue) := P('PQgetvalue');
    Pointer(PQclear) := P('PQclear');
    Pointer(PQgetCancel) := P('PQgetCancel');
    Pointer(PQcancel) := P('PQcancel');
    Pointer(PQfreeCancel) := P('PQfreeCancel');
  end;
  if missing then
  begin
    if Lib <> NilHandle then UnloadLibrary(Lib);
    Lib := NilHandle;
    err := 'The PostgreSQL client library (libpq) is not installed.';
  end;
  Result := not missing;
end;

procedure Quiet(arg: Pointer; msg: PAnsiChar); cdecl;
begin
end;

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

function Value(r: PRes; row, col: Integer; kind: LongWord; var fmt: string): THelperValue;
var
  s: string;
  d: Double;
  code: Integer;
  hasTime: Boolean;
begin
  Result := Default(THelperValue);
  if PQgetisnull(r, row, col) <> 0 then exit;
  SetString(s, PQgetvalue(r, row, col), PQgetlength(r, row, col));
  Result.Kind := hvText;
  Result.Text := s;
  case kind of
    16:                             { boolean }
      begin
        Result.Kind := hvBool;
        Result.Num := Ord(s = 't');
      end;
    20, 21, 23, 26, 700, 701, 1700: { integers, floats, numeric }
      begin
        Val(s, d, code);
        if (code = 0) and (Digits(s) <= 17) and ((Digits(s) <= 15) or (kind in [700, 701])) and (d = d) and (Abs(d) < 1.0E308) then
        begin
          Result.Kind := hvNumber;
          Result.Num := d;
        end;
      end;
    1082:                           { date }
      if DateNumber(s, d, hasTime) then
      begin
        Result.Kind := hvNumber;
        Result.Num := d;
        fmt := 'YYYY-MM-DD';
      end;
    1114, 1184:                     { timestamp, with and without time zone (shown in the session's zone) }
      if DateNumber(Copy(s, 1, 19), d, hasTime) then
      begin
        Result.Kind := hvNumber;
        Result.Num := d;
        fmt := 'YYYY-MM-DD HH:MM:SS';
      end;
    17: Result.Text := '(binary, ' + IntToStr((Length(s) - 2) div 2) + ' bytes)';
  end;
end;

function RunPostgres(const server: TPgServer; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; out needPassword: Boolean): TQueryResult;
var
  conn: PConn;
  r: PRes;
  keys, vals: array[0..8] of PAnsiChar;
  texts: array[0..8] of AnsiString;
  params: array of AnsiString;
  pointers: array of PAnsiChar;
  stopper: Pointer;
  stopped, failed: Boolean;
  errbuf: array[0..255] of AnsiChar;
  n, k, i, status, cols: Integer;

  procedure Setting(const key, v: AnsiString);
  begin
    if v = '' then exit;
    texts[k] := v;
    keys[k] := PAnsiChar(key);
    vals[k] := PAnsiChar(texts[k]);
    Inc(k);
  end;

  procedure Stop;
  begin
    if stopper <> nil then PQcancel(stopper, @errbuf[0], SizeOf(errbuf));
  end;

  { waits for the next result, asking now and then whether to give up }
  function Next: PRes;
  begin
    while (PQisBusy(conn) <> 0) do
    begin
      if Assigned(cancel) and cancel() and not stopped then
      begin
        stopped := True;
        Stop;
      end;
      Sleep(10);
      if PQconsumeInput(conn) = 0 then break;
    end;
    Result := PQgetResult(conn);
  end;

  { one row of the answer }
  procedure Take(rr: PRes; row: Integer);
  var
    j: Integer;
    one: THelperRow;
  begin
    if n >= limit then
    begin
      if not Result.Truncated then
      begin
        Result.Truncated := True;
        Stop;                          { the rest is not wanted }
      end;
      exit;
    end;
    SetLength(one, cols);
    for j := 0 to cols - 1 do one[j] := Value(rr, row, j, PQftype(rr, j), Result.ColFormats[j]);
    if n >= Length(Result.Rows) then SetLength(Result.Rows, n * 2 + 64);
    Result.Rows[n] := one;
    Inc(n);
  end;

  procedure Columns(rr: PRes);
  var
    j: Integer;
  begin
    if Length(Result.Columns) > 0 then exit;
    cols := PQnfields(rr);
    SetLength(Result.Columns, cols);
    SetLength(Result.ColFormats, cols);
    for j := 0 to cols - 1 do Result.Columns[j] := StrPas(PQfname(rr, j));
  end;

begin
  Result := Default(TQueryResult);
  needPassword := False;
  if not LoadLib(Result.Error) then exit;
  FillChar(keys, SizeOf(keys), 0);
  FillChar(vals, SizeOf(vals), 0);
  k := 0;
  Setting('host', server.Host);
  if server.Port > 0 then Setting('port', IntToStr(server.Port));
  Setting('dbname', server.Database);
  Setting('user', server.User);
  Setting('password', server.Password);
  Setting('sslmode', server.SslMode);
  Setting('connect_timeout', '10');
  Setting('client_encoding', 'UTF8');
  Setting('options', '-c default_transaction_read_only=on -c datestyle=ISO');
  conn := PQconnectdbParams(@keys[0], @vals[0], 0);       { 0: the database name is never read as more settings }
  stopper := nil;
  try
    if PQstatus(conn) <> ConnectionOk then
    begin
      needPassword := (PQconnectionNeedsPassword(conn) <> 0) and (server.Password = '');
      Result.Error := Trim(StrPas(PQerrorMessage(conn)));
      exit;
    end;
    PQsetNoticeProcessor(conn, @Quiet, nil);
    r := PQexec(conn, 'BEGIN TRANSACTION READ ONLY');
    status := PQresultStatus(r);
    PQclear(r);
    if status <> CommandOk then
    begin
      Result.Error := Trim(StrPas(PQerrorMessage(conn)));
      exit;
    end;
    SetLength(params, Length(values));
    SetLength(pointers, Length(values) + 1);
    for i := 0 to High(values) do
    begin
      case values[i].Kind of
        hvEmpty: params[i] := '';
        hvNumber: params[i] := NumToRaw(values[i].Num);
        hvBool: if values[i].Num <> 0 then params[i] := 'true' else params[i] := 'false';
      else
        params[i] := values[i].Text;
      end;
      if values[i].Kind = hvEmpty then pointers[i] := nil else pointers[i] := PAnsiChar(params[i]);
    end;
    stopper := PQgetCancel(conn);
    stopped := False;
    failed := False;
    n := 0;
    cols := 0;
    if PQsendQueryParams(conn, PAnsiChar(AnsiString(sql)), Length(values), nil, @pointers[0], nil, nil, 0) = 0 then
    begin
      Result.Error := Trim(StrPas(PQerrorMessage(conn)));
      exit;
    end;
    PQsetSingleRowMode(conn);
    repeat
      r := Next;
      if r = nil then break;
      status := PQresultStatus(r);
      if status = SingleTuple then
      begin
        Columns(r);
        Take(r, 0);
      end
      else if status = TuplesOk then
      begin
        Columns(r);                                   { the end of the rows, or a result with none }
        for i := 0 to PQntuples(r) - 1 do Take(r, i);
      end
      else if not (stopped or Result.Truncated) and not failed then
      begin
        failed := True;
        if status = CommandOk then Result.Error := 'Only queries that read (SELECT) can be run.'
        else Result.Error := Trim(StrPas(PQresultErrorMessage(r)));
      end;
      PQclear(r);
    until False;
    SetLength(Result.Rows, n);
    Result.Cancelled := stopped;
    if not stopped and not failed then
    begin
      if cols = 0 then Result.Error := 'Only queries that read (SELECT) can be run.'
      else Result.Ok := True;
    end;
  finally
    if stopper <> nil then PQfreeCancel(stopper);
    if PQstatus(conn) = ConnectionOk then
    begin
      r := PQexec(conn, 'ROLLBACK');                  { nothing is ever committed }
      PQclear(r);
    end;
    PQfinish(conn);
  end;
end;

end.
