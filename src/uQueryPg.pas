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

{ A query on a PostgreSQL server, through mkdb.  The statement runs in a read-only transaction that is always
  rolled back.  It is sent with the protocol that takes exactly one statement, with its parameters apart. }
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

uses SysUtils, uCellHelper, uFormula, uSheet, uDbTypes, uDbSession, uDbPg, uQueryDb;

type
  TPgRun = class(TQueryRun)
  protected
    function Cell(const v: TDbValue; col: Integer): THelperValue; override;
  end;

function TPgRun.Cell(const v: TDbValue; col: Integer): THelperValue;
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
    dkBool:
      begin
        Result.Kind := hvBool;
        Result.Num := Ord(s = 't');
      end;
    dkInteger, dkDecimal, dkFloat:
      begin
        Val(s, d, code);
        if (code = 0) and (Digits(s) <= 15) and (d = d) and (Abs(d) < 1.0E308) then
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
        FResult.ColFormats[col] := 'YYYY-MM-DD';
      end;
    dkTimestamp, dkTimestampTz:                 { shown in the session's zone }
      if DateNumber(Copy(s, 1, 19), d, hasTime) then
      begin
        Result.Kind := hvNumber;
        Result.Num := d;
        FResult.ColFormats[col] := 'YYYY-MM-DD HH:MM:SS';
      end;
    dkBinary: Result.Text := '(binary, ' + IntToStr(Length(v.Text)) + ' bytes)';
  end;
end;

{ a parameter from a cell, as text: the server reads it as what the statement asks for }
function Param(const v: THelperValue): TDbValue;
begin
  case v.Kind of
    hvEmpty: Result := DbNull;
    hvNumber: Result := DbText(NumToRaw(v.Num));
    hvBool: if v.Num <> 0 then Result := DbText('true') else Result := DbText('false');
  else
    Result := DbText(v.Text);
  end;
end;

function RunPostgres(const server: TPgServer; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; out needPassword: Boolean): TQueryResult;
const
  OnlyReading = 'Only queries that read (SELECT) can be run.';
var
  session: TPgSession;
  run: TPgRun;
  conn: TDbConn;
  params: TDbValues;
  i: Integer;
begin
  needPassword := False;
  session := TPgSession.Create;
  run := TPgRun.Create(session, limit, cancel);
  try
    try
      conn := Default(TDbConn);
      conn.Kind := skPostgres;
      conn.Host := server.Host;
      conn.Port := server.Port;
      conn.Database := server.Database;
      conn.User := server.User;
      conn.SslMode := server.SslMode;
      conn.AppName := 'mksheet';
      session.Connect(conn, server.Password, True);
      session.BeginRead;
      params := nil;
      SetLength(params, Length(values));
      for i := 0 to High(values) do params[i] := Param(values[i]);
      run.Run(sql, params);
      Result := run.Outcome;
      if not Result.Cancelled then
        { a statement that is no query answers with no columns }
        if Length(Result.Columns) = 0 then Result.Error := OnlyReading
        else Result.Ok := True;
    except
      on E: EDbError do
      begin
        needPassword := E.NeedPassword;
        Result := run.Outcome;
        if not Result.Cancelled then
          if E.Full <> '' then Result.Error := E.Full else Result.Error := E.Message;
      end;
    end;
    if session.Connected then
      try
        session.Rollback;                             { nothing is ever committed }
      except
        on EDbError do ;
      end;
  finally
    run.Free;
  end;
end;

end.
