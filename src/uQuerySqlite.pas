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

{ A query on an SQLite file, reading only.  The library is loaded when first used.  The file is opened
  read-only, and SQLite itself is told to refuse everything but reading (no ATTACH, PRAGMA or writes). }
unit uQuerySqlite;
{$mode objfpc}{$H+}

interface

uses uQuery;

{ sql holds :name parameters already turned into ?1, ?2 (PrepareSql) and values follow their numbers }
{ ownSql: the program's own statement (the list of tables), which may use what a user's query may not }
function RunSqlite(const fileName, sql: string; const values: TQueryValues; limit: Integer; cancel: TCancelCheck;
  ownSql: Boolean = False): TQueryResult;

implementation

uses SysUtils, ctypes, sqlite3dyn, uCellHelper;

var
  Loaded: Boolean = False;

function LoadLib(out err: string): Boolean;
begin
  err := '';
  if not Loaded then
    try
      {$IFDEF UNIX}
      InitializeSqlite('libsqlite3.so.0');
      {$ELSE}
      InitializeSqlite;
      {$ENDIF}
      Loaded := Assigned(sqlite3_open_v2);
    except
      on E: Exception do err := E.Message;
    end;
  Result := Loaded;
  if not Result then err := 'The SQLite library is not installed. ' + err;
end;

function Allow(user: pointer; code: cint; s1, s2, s3, s4: PAnsiChar): cint; cdecl;
begin
  case code of
    SQLITE_SELECT, SQLITE_READ, SQLITE_FUNCTION, SQLITE_RECURSIVE: Result := SQLITE_OK;
  else
    Result := SQLITE_DENY;
  end;
end;

type
  TCancelBox = record
    Check: TCancelCheck;
    Stopped: Boolean;
  end;
  PCancelBox = ^TCancelBox;

function Progress(user: pointer): cint; cdecl;
var
  box: PCancelBox;
begin
  box := PCancelBox(user);
  if Assigned(box^.Check) and box^.Check() then box^.Stopped := True;
  Result := Ord(box^.Stopped);
end;

function ColumnValue(st: psqlite3_stmt; i: Integer): THelperValue;
var
  n: Int64;
  s: string;
  p: PAnsiChar;
begin
  Result := Default(THelperValue);
  case sqlite3_column_type(st, i) of
    SQLITE_NULL: ;
    SQLITE_INTEGER:
      begin
        n := sqlite3_column_int64(st, i);
        { more digits than a cell's number holds: keep them as text }
        if (n > 999999999999999) or (n < -999999999999999) then
        begin
          Result.Kind := hvText;
          Result.Text := IntToStr(n);
        end
        else
        begin
          Result.Kind := hvNumber;
          Result.Num := n;
        end;
      end;
    SQLITE_FLOAT:
      begin
        Result.Kind := hvNumber;
        Result.Num := sqlite3_column_double(st, i);
      end;
    SQLITE_BLOB:
      begin
        Result.Kind := hvText;
        Result.Text := '(binary, ' + IntToStr(sqlite3_column_bytes(st, i)) + ' bytes)';
      end;
  else
    begin
      p := PAnsiChar(sqlite3_column_text(st, i));
      SetString(s, p, sqlite3_column_bytes(st, i));
      Result.Kind := hvText;
      Result.Text := s;
    end;
  end;
end;

function RunSqlite(const fileName, sql: string; const values: TQueryValues; limit: Integer; cancel: TCancelCheck;
  ownSql: Boolean): TQueryResult;
var
  db: psqlite3;
  st: psqlite3_stmt;
  tail: PAnsiChar;
  box: TCancelBox;
  i, n, cols, rc: Integer;
  row: THelperRow;

  function Fail: string;
  begin
    if box.Stopped then begin Result := ''; exit; end;
    Result := StrPas(sqlite3_errmsg(db));
    if Pos('not authorized', Result) > 0 then Result := 'Only queries that read (SELECT) can be run.';
  end;

begin
  Result := Default(TQueryResult);
  if not LoadLib(Result.Error) then exit;
  if not FileExists(fileName) then
  begin
    Result.Error := 'There is no database file ' + fileName + '.';
    exit;
  end;
  db := nil;
  st := nil;
  box.Check := cancel;
  box.Stopped := False;
  try
    if sqlite3_open_v2(PAnsiChar(AnsiString(fileName)), @db, SQLITE_OPEN_READONLY, nil) <> SQLITE_OK then
    begin
      Result.Error := 'Could not open ' + fileName + '.';
      exit;
    end;
    sqlite3_busy_timeout(db, 5000);
    if not ownSql then sqlite3_set_authorizer(db, @Allow, nil);
    sqlite3_progress_handler(db, 1000, @Progress, @box);
    tail := nil;
    if sqlite3_prepare_v2(db, PAnsiChar(AnsiString(sql)), -1, @st, @tail) <> SQLITE_OK then
    begin
      Result.Error := Fail;
      exit;
    end;
    for i := 0 to High(values) do
      case values[i].Kind of
        hvEmpty: sqlite3_bind_null(st, i + 1);
        hvNumber:
          if (Frac(values[i].Num) = 0) and (Abs(values[i].Num) < 1e15) then sqlite3_bind_int64(st, i + 1, Trunc(values[i].Num))
          else sqlite3_bind_double(st, i + 1, values[i].Num);
        hvBool: sqlite3_bind_int64(st, i + 1, Ord(values[i].Num <> 0));
      else
        { the values outlive the statement, so SQLite need not copy them (nil) }
        sqlite3_bind_text(st, i + 1, PAnsiChar(values[i].Text), Length(values[i].Text), nil);
      end;
    cols := sqlite3_column_count(st);
    SetLength(Result.Columns, cols);
    SetLength(Result.ColFormats, cols);
    for i := 0 to cols - 1 do Result.Columns[i] := StrPas(sqlite3_column_name(st, i));
    n := 0;
    repeat
      rc := sqlite3_step(st);
      if rc <> SQLITE_ROW then break;
      if n >= limit then
      begin
        Result.Truncated := True;
        rc := SQLITE_DONE;
        break;
      end;
      SetLength(row, cols);
      for i := 0 to cols - 1 do row[i] := ColumnValue(st, i);
      if n >= Length(Result.Rows) then SetLength(Result.Rows, n * 2 + 64);
      Result.Rows[n] := Copy(row);
      Inc(n);
    until False;
    SetLength(Result.Rows, n);
    Result.Cancelled := box.Stopped;
    if not box.Stopped then
    begin
      if rc <> SQLITE_DONE then Result.Error := Fail
      else Result.Ok := True;
    end;
  finally
    if st <> nil then sqlite3_finalize(st);
    if db <> nil then sqlite3_close(db);
  end;
end;

end.
