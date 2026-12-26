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

{ A query on a MariaDB or MySQL server, through mkdb.

  Only a statement that reads is sent (SELECT, WITH, VALUES, SHOW), one at a time, in a read-only session
  and transaction that is rolled back.  The library's way of sending parameters apart needs its internal
  records, which differ between MariaDB and MySQL, so each value is written into the SQL in a form that cannot be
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

uses SysUtils, uCellHelper, uFormula, uSheet, uDbTypes, uDbSession, uDbMy, uQueryDb;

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

type
  TMyRun = class(TQueryRun)
  protected
    procedure Describe; override;
    function Cell(const v: TDbValue; col: Integer): THelperValue; override;
  end;

procedure TMyRun.Describe;
var
  i: Integer;
begin
  for i := 0 to High(FCols) do
    case FCols[i].Kind of
      dkDate: FResult.ColFormats[i] := 'YYYY-MM-DD';
      dkTimestamp, dkTimestampTz: FResult.ColFormats[i] := 'YYYY-MM-DD HH:MM:SS';
    end;
end;

function TMyRun.Cell(const v: TDbValue; col: Integer): THelperValue;
var
  s: string;
  d: Double;
  code: Integer;
  hasTime: Boolean;
begin
  Result := Default(THelperValue);
  s := v.Text;
  Result.Kind := hvText;
  Result.Text := s;
  case v.Kind of
    dkBool:                                     { BOOLEAN is TINYINT(1); a single bit too }
      begin
        Result.Kind := hvBool;
        Result.Num := Ord(s <> '0');
      end;
    dkInteger, dkDecimal, dkFloat:
      begin
        Val(s, d, code);
        if (code = 0) and (Digits(s) <= 17) and ((Digits(s) <= 15) or (v.Kind = dkFloat)) then
        begin
          Result.Kind := hvNumber;
          Result.Num := d;
        end;
      end;
    dkDate:
      if DateNumber(s, d, hasTime) then
      begin
        Result.Kind := hvNumber;
        Result.Num := d;
      end;
    dkTimestamp, dkTimestampTz:
      if DateNumber(Copy(s, 1, 19), d, hasTime) then
      begin
        Result.Kind := hvNumber;
        Result.Num := d;
      end;
    { mkdb gives bits as noughts and ones, one for each }
    dkBits: Result.Text := '(binary, ' + IntToStr((Length(s) + 7) div 8) + ' bytes)';
    dkBinary: Result.Text := '(binary, ' + IntToStr(Length(s)) + ' bytes)';
  end;
end;

function RunMysql(const server: TMyServer; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; out needPassword: Boolean): TQueryResult;
const
  OnlyReading = 'Only queries that read (SELECT) can be run.';
var
  session: TMySession;
  run: TMyRun;
  conn: TDbConn;
  word: string;
begin
  Result := Default(TQueryResult);
  needPassword := False;
  word := FirstWord(sql);
  if not ((word = 'select') or (word = 'with') or (word = 'values') or (word = 'show')) or WritesFile(sql) then
  begin
    Result.Error := OnlyReading;
    exit;
  end;
  session := TMySession.Create;
  run := TMyRun.Create(session, limit, cancel);
  try
    try
      conn := Default(TDbConn);
      conn.Kind := skMysql;
      conn.Host := server.Host;
      conn.Port := server.Port;
      conn.Database := server.Database;
      conn.User := server.User;
      conn.SslMode := server.SslMode;
      session.Connect(conn, server.Password, True);    { a read-only session, one statement at a time }
      session.BeginRead;
      run.Run(MysqlSql(sql, values), nil);
      Result := run.Outcome;
      if not Result.Cancelled then
        if Length(Result.Columns) = 0 then Result.Error := OnlyReading
        else Result.Ok := True;
    except
      on E: EDbError do
      begin
        { the server refused the login }
        needPassword := not session.Connected and ((E.Code = '1045') or (E.Code = '1698'));
        Result := run.Outcome;
        if not Result.Cancelled then Result.Error := E.Message;
      end;
    end;
    if session.Connected then
      try
        session.Rollback;
      except
        on EDbError do ;
      end;
  finally
    run.Free;
  end;
end;

end.
