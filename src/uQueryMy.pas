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

{ A query on a MariaDB or MySQL server through the client library, which is loaded when first used.

  Only a statement that reads is sent (SELECT, WITH, VALUES, SHOW), one at a time, in a read-only session
  and transaction that is rolled back.  The library's way of sending parameters apart needs its internal
  records, which differ between the two, so each value is written into the SQL in a form that cannot be
  anything but a value: a text as hexadecimal digits, a number from the number itself. }
unit uQueryMy;
{$mode objfpc}{$H+}

interface

uses uQuery;

type
  TMyServer = record
    Host: string;            { '' or localhost: the local socket }
    Port: Integer;           { 0 the usual one }
    Database, User, Password: string;
    SslMode: string;         { '' as the library does, 'require', 'verify-full' }
  end;

{ sql holds the marks PrepareSql made for MySQL and values follow their numbers.  needPassword: the server
  refused the login. }
function RunMysql(const server: TMyServer; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; out needPassword: Boolean): TQueryResult;

{ the SQL as it is sent: the values written into their places }
function MysqlSql(const sql: string; const values: TQueryValues): string;

implementation

uses SysUtils, dynlibs, {$IFDEF UNIX}BaseUnix,{$ELSE}WinSock,{$ENDIF} uCellHelper, uFormula, uSheet;

type
  PMysql = Pointer;
  PRes = Pointer;
  PRow = ^PAnsiChar;
  PLongs = ^PtrUInt;
  {$PACKRECORDS C}
  { the start of MYSQL_FIELD, the same in both libraries }
  PField = ^TField;
  TField = record
    Name, OrgName, Table, OrgTable, Db, Catalog, Def: PAnsiChar;
    Length, MaxLength: PtrUInt;
    NameLength, OrgNameLength, TableLength, OrgTableLength, DbLength, CatalogLength, DefLength: LongWord;
    Flags, Decimals, Charset: LongWord;
    Kind: LongInt;
  end;
  {$PACKRECORDS DEFAULT}

var
  Lib: TLibHandle = NilHandle;
  mysql_init: function(h: PMysql): PMysql; cdecl;
  mysql_options: function(h: PMysql; option: LongInt; arg: Pointer): LongInt; cdecl;
  mysql_real_connect: function(h: PMysql; host, user, password, db: PAnsiChar; port: LongWord; socket: PAnsiChar; flags: PtrUInt): PMysql; cdecl;
  mysql_errno: function(h: PMysql): LongWord; cdecl;
  mysql_error: function(h: PMysql): PAnsiChar; cdecl;
  mysql_close: procedure(h: PMysql); cdecl;
  mysql_real_query: function(h: PMysql; q: PAnsiChar; len: PtrUInt): LongInt; cdecl;
  mysql_send_query: function(h: PMysql; q: PAnsiChar; len: PtrUInt): LongInt; cdecl;
  mysql_read_query_result: function(h: PMysql): ByteBool; cdecl;
  mysql_ssl_set: function(h: PMysql; key, cert, ca, capath, cipher: PAnsiChar): ByteBool; cdecl;
  mysql_get_socket: function(h: PMysql): PtrInt; cdecl;
  mysql_get_ssl_cipher: function(h: PMysql): PAnsiChar; cdecl;
  mysql_thread_id: function(h: PMysql): PtrUInt; cdecl;
  mysql_use_result: function(h: PMysql): PRes; cdecl;
  mysql_field_count: function(h: PMysql): LongWord; cdecl;
  mysql_fetch_row: function(r: PRes): PRow; cdecl;
  mysql_fetch_lengths: function(r: PRes): PLongs; cdecl;
  mysql_fetch_field_direct: function(r: PRes; i: LongWord): PField; cdecl;
  mysql_free_result: procedure(r: PRes); cdecl;

const
  OptConnectTimeout = 0;
  OptCharset = 7;
  OptLocalInfile = 8;
  OptVerifyServerCert = 21;
  AccessDenied = 1045;
  AccessDeniedNoPassword = 1698;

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
  Lib := LoadLibrary('libmariadb.dll');
  {$ELSE}{$IFDEF DARWIN}
  Lib := LoadLibrary('libmariadb.3.dylib');
  {$ELSE}
  Lib := LoadLibrary('libmariadb.so.3');      { also speaks to MySQL servers }
  {$ENDIF}{$ENDIF}
  missing := Lib = NilHandle;
  if not missing then
  begin
    Pointer(mysql_init) := P('mysql_init');
    Pointer(mysql_options) := P('mysql_options');
    Pointer(mysql_real_connect) := P('mysql_real_connect');
    Pointer(mysql_errno) := P('mysql_errno');
    Pointer(mysql_error) := P('mysql_error');
    Pointer(mysql_close) := P('mysql_close');
    Pointer(mysql_real_query) := P('mysql_real_query');
    Pointer(mysql_send_query) := P('mysql_send_query');
    Pointer(mysql_read_query_result) := P('mysql_read_query_result');
    Pointer(mysql_thread_id) := P('mysql_thread_id');
    Pointer(mysql_use_result) := P('mysql_use_result');
    Pointer(mysql_ssl_set) := P('mysql_ssl_set');
    Pointer(mysql_get_socket) := P('mysql_get_socket');
    Pointer(mysql_get_ssl_cipher) := P('mysql_get_ssl_cipher');
    Pointer(mysql_field_count) := P('mysql_field_count');
    Pointer(mysql_fetch_row) := P('mysql_fetch_row');
    Pointer(mysql_fetch_lengths) := P('mysql_fetch_lengths');
    Pointer(mysql_fetch_field_direct) := P('mysql_fetch_field_direct');
    Pointer(mysql_free_result) := P('mysql_free_result');
  end;
  if missing then
  begin
    if Lib <> NilHandle then UnloadLibrary(Lib);
    Lib := NilHandle;
    err := 'The MariaDB client library (libmariadb) is not installed.';
  end;
  Result := not missing;
end;

function MysqlSql(const sql: string; const values: TQueryValues): string;
const
  Hex: array[0..15] of Char = '0123456789ABCDEF';
var
  i, j, k, m, n: Integer;
  s, h: string;
begin
  Result := '';
  i := 1;
  n := Length(sql);
  while i <= n do
  begin
    if sql[i] <> ParamMark then
    begin
      Result := Result + sql[i];
      Inc(i);
      continue;
    end;
    j := Pos(ParamMark, sql, i + 1);
    k := StrToIntDef(Copy(sql, i + 1, j - i - 1), 0) - 1;
    s := 'NULL';
    if (k >= 0) and (k <= High(values)) then
      case values[k].Kind of
        hvEmpty: ;
        hvNumber: s := NumToRaw(values[k].Num);
        hvBool: if values[k].Num <> 0 then s := 'TRUE' else s := 'FALSE';
      else
        begin
          SetLength(h, Length(values[k].Text) * 2);
          for m := 1 to Length(values[k].Text) do
          begin
            h[m * 2 - 1] := Hex[Ord(values[k].Text[m]) shr 4];
            h[m * 2] := Hex[Ord(values[k].Text[m]) and 15];
          end;
          s := '_utf8mb4 X''' + h + '''';
        end;
      end;
    Result := Result + ' ' + s + ' ';         { the spaces keep "a-:x" from turning into a comment }
    i := j + 1;
  end;
end;

{ the first word of the SQL, past comments and brackets }
function FirstWord(const sql: string): string;
var
  i, n, p: Integer;
begin
  i := 1;
  n := Length(sql);
  while i <= n do
    if sql[i] in [' ', #9, #10, #13, '('] then Inc(i)
    else if (sql[i] = '#') or (Copy(sql, i, 2) = '--') then
      while (i <= n) and (sql[i] <> #10) do Inc(i)
    else if Copy(sql, i, 2) = '/*' then
    begin
      p := Pos('*/', sql, i + 2);
      if p = 0 then break;
      i := p + 2;
    end
    else break;
  p := i;
  while (i <= n) and (sql[i] in ['a'..'z', 'A'..'Z']) do Inc(i);
  Result := LowerCase(Copy(sql, p, i - p));
end;

{ INTO OUTFILE and INTO DUMPFILE write files on the server, which no read-only transaction stops }
function WritesFile(const sql: string): Boolean;
var
  i, j, n: Integer;
  q: Char;
  word, last: string;
begin
  Result := False;
  i := 1;
  n := Length(sql);
  last := '';
  while i <= n do
  begin
    if sql[i] in ['''', '"', '`'] then
    begin
      q := sql[i];
      Inc(i);
      while (i <= n) and (sql[i] <> q) do
        if (sql[i] = '\') and (q <> '`') then Inc(i, 2) else Inc(i);
      Inc(i);
      last := '';
    end
    else if (sql[i] = '#') or ((Copy(sql, i, 2) = '--') and ((i + 2 > n) or (sql[i + 2] <= ' '))) then
      while (i <= n) and (sql[i] <> #10) do Inc(i)
    else if Copy(sql, i, 2) = '/*' then
    begin
      j := Pos('*/', sql, i + 2);
      if j = 0 then break;
      i := j + 2;
    end
    else if sql[i] in ['a'..'z', 'A'..'Z', '_'] then
    begin
      j := i;
      while (i <= n) and (sql[i] in ['a'..'z', 'A'..'Z', '0'..'9', '_']) do Inc(i);
      word := LowerCase(Copy(sql, j, i - j));
      if (last = 'into') and ((word = 'outfile') or (word = 'dumpfile')) then exit(True);
      last := word;
    end
    else
    begin
      if sql[i] > ' ' then last := '';
      Inc(i);
    end;
  end;
end;

{ something to read on the socket within a hundredth of a second }
function Readable(socket: PtrInt): Boolean;
var
{$IFDEF UNIX}
  p: tpollfd;
begin
  p.fd := socket;
  p.events := POLLIN;
  p.revents := 0;
  Result := FpPoll(@p, 1, 10) <> 0;
end;
{$ELSE}
  fds: TFDSet;
  t: TTimeVal;
begin
  FD_ZERO(fds);
  FD_SET(socket, fds);
  t.tv_sec := 0;
  t.tv_usec := 10000;
  Result := select(0, @fds, nil, nil, @t) <> 0;
end;
{$ENDIF}

function Open(const server: TMyServer): PMysql;
var
  timeout, off, verify: LongWord;

  function Z(const s: AnsiString): PAnsiChar;
  begin
    if s = '' then Result := nil else Result := PAnsiChar(s);
  end;

begin
  Result := mysql_init(nil);
  timeout := 10;
  off := 0;
  mysql_options(Result, OptConnectTimeout, @timeout);
  mysql_options(Result, OptCharset, PAnsiChar('utf8mb4'));
  mysql_options(Result, OptLocalInfile, @off);      { a server must not be able to ask for our files }
  if (server.SslMode = 'require') or (server.SslMode = 'verify-full') then
    mysql_ssl_set(Result, nil, nil, nil, nil, nil);
  if server.SslMode <> '' then
  begin
    verify := Ord(server.SslMode = 'verify-full');
    mysql_options(Result, OptVerifyServerCert, @verify);
  end;
  { no flags: in particular not the one for several statements }
  if mysql_real_connect(Result, Z(server.Host), Z(server.User), Z(server.Password), Z(server.Database),
    server.Port, nil, 0) = nil then exit;
end;

function RunMysql(const server: TMyServer; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; out needPassword: Boolean): TQueryResult;
var
  h: PMysql;
  res: PRes;
  row: PRow;
  lens: PLongs;
  f: array of PField;
  stopped, over: Boolean;
  text: AnsiString;
  word: string;
  n, cols, j: Integer;
  one: THelperRow;

  function Problem: string;
  begin
    Result := Trim(StrPas(mysql_error(h)));
  end;

  function Exec(const q: AnsiString): Boolean;
  begin
    Result := mysql_real_query(h, PAnsiChar(q), Length(q)) = 0;
  end;

  { stops the running statement, over a connection of its own }
  procedure Kill;
  var
    other: PMysql;
    q: AnsiString;
  begin
    other := Open(server);
    if mysql_errno(other) = 0 then
    begin
      q := 'KILL QUERY ' + IntToStr(mysql_thread_id(h));
      mysql_real_query(other, PAnsiChar(q), Length(q));
    end;
    mysql_close(other);
  end;

  procedure Ask;
  begin
    if not stopped and Assigned(cancel) and cancel() then
    begin
      stopped := True;
      Kill;
    end;
  end;

  function Value(j: Integer): THelperValue;
  var
    s: string;
    d: Double;
    code: Integer;
    hasTime: Boolean;
  begin
    Result := Default(THelperValue);
    if row[j] = nil then exit;
    SetString(s, row[j], lens[j]);
    Result.Kind := hvText;
    Result.Text := s;
    case f[j]^.Kind of
      0, 1, 2, 3, 4, 5, 8, 9, 13, 246:        { decimals, integers, floats, year }
        if (f[j]^.Kind = 1) and (f[j]^.Length = 1) then
        begin
          Result.Kind := hvBool;              { BOOLEAN is TINYINT(1) }
          Result.Num := Ord(s <> '0');
        end
        else
        begin
          Val(s, d, code);
          if (code = 0) and (Digits(s) <= 17) and ((Digits(s) <= 15) or (f[j]^.Kind in [4, 5])) then
          begin
            Result.Kind := hvNumber;
            Result.Num := d;
          end;
        end;
      10, 14:                                 { date }
        if DateNumber(s, d, hasTime) then
        begin
          Result.Kind := hvNumber;
          Result.Num := d;
        end;
      7, 12:                                  { timestamp, datetime }
        if DateNumber(Copy(s, 1, 19), d, hasTime) then
        begin
          Result.Kind := hvNumber;
          Result.Num := d;
        end;
      16:                                     { bits }
        if f[j]^.Length = 1 then
        begin
          Result.Kind := hvBool;
          Result.Num := Ord((s <> '') and (s[1] <> #0));
        end
        else Result.Text := '(binary, ' + IntToStr(Length(s)) + ' bytes)';
      249..254:                               { texts and blobs: character set 63 is bytes }
        if f[j]^.Charset = 63 then Result.Text := '(binary, ' + IntToStr(Length(s)) + ' bytes)';
    end;
  end;

begin
  Result := Default(TQueryResult);
  needPassword := False;
  if not LoadLib(Result.Error) then exit;
  word := FirstWord(sql);
  if not ((word = 'select') or (word = 'with') or (word = 'values') or (word = 'show')) or WritesFile(sql) then
  begin
    Result.Error := 'Only queries that read (SELECT) can be run.';
    exit;
  end;
  h := Open(server);
  res := nil;
  try
    if mysql_errno(h) <> 0 then
    begin
      needPassword := (mysql_errno(h) = AccessDenied) or (mysql_errno(h) = AccessDeniedNoPassword);
      Result.Error := Problem;
      exit;
    end;
    if ((server.SslMode = 'require') or (server.SslMode = 'verify-full')) and
       (mysql_get_ssl_cipher(h) = nil) then
    begin
      Result.Error := 'The connection asks for encryption, which this server does not give.';
      exit;
    end;
    { the quoting rules the SQL was read with, and nothing that writes }
    if not (Exec('SET SESSION sql_mode = REPLACE(REPLACE(@@sql_mode, ''NO_BACKSLASH_ESCAPES'', ''''), ''ANSI_QUOTES'', '''')') and
       Exec('SET SESSION TRANSACTION READ ONLY') and Exec('START TRANSACTION READ ONLY')) then
    begin
      Result.Error := Problem;
      exit;
    end;
    text := MysqlSql(sql, values);
    stopped := False;
    over := False;
    if mysql_send_query(h, PAnsiChar(text), Length(text)) <> 0 then begin Result.Error := Problem; exit; end;
    while not Readable(mysql_get_socket(h)) do Ask;
    if mysql_read_query_result(h) then
    begin
      if not stopped then Result.Error := Problem;
      Result.Cancelled := stopped;
      exit;
    end;
    res := mysql_use_result(h);
    if res = nil then
    begin
      if mysql_field_count(h) = 0 then Result.Error := 'Only queries that read (SELECT) can be run.'
      else Result.Error := Problem;
      exit;
    end;
    cols := mysql_field_count(h);
    SetLength(f, cols);
    SetLength(Result.Columns, cols);
    SetLength(Result.ColFormats, cols);
    for j := 0 to cols - 1 do
    begin
      f[j] := mysql_fetch_field_direct(res, j);
      Result.Columns[j] := StrPas(f[j]^.Name);
      if f[j]^.Kind in [10, 14] then Result.ColFormats[j] := 'YYYY-MM-DD';
      if f[j]^.Kind in [7, 12] then Result.ColFormats[j] := 'YYYY-MM-DD HH:MM:SS';
    end;
    n := 0;
    repeat
      row := mysql_fetch_row(res);
      if row = nil then break;
      if over or stopped then continue;           { the rest has to be read before the connection is free }
      if n >= limit then
      begin
        over := True;
        Result.Truncated := True;
        Kill;
        continue;
      end;
      lens := mysql_fetch_lengths(res);
      SetLength(one, 0);
      SetLength(one, cols);
      for j := 0 to cols - 1 do one[j] := Value(j);
      if n >= Length(Result.Rows) then SetLength(Result.Rows, n * 2 + 64);
      Result.Rows[n] := one;
      Inc(n);
      if n mod 200 = 0 then Ask;
    until False;
    SetLength(Result.Rows, n);
    Result.Cancelled := stopped;
    if not stopped then
    begin
      if (mysql_errno(h) <> 0) and not over then Result.Error := Problem
      else Result.Ok := True;
    end;
  finally
    if res <> nil then mysql_free_result(res);
    if mysql_errno(h) = 0 then Exec('ROLLBACK');
    mysql_close(h);
  end;
end;

end.
