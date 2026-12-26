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

uses SysUtils, uCellHelper, uDbTypes, uDbSession, uDbLite, uQueryDb;

type
  TLiteRun = class(TQueryRun)
  protected
    function Cell(const v: TDbValue; col: Integer): THelperValue; override;
  end;

function TLiteRun.Cell(const v: TDbValue; col: Integer): THelperValue;
var
  n: Int64;
  point: TFormatSettings;
begin
  Result := Default(THelperValue);
  case v.Kind of
    dkInteger, dkBool:
      begin
        n := StrToInt64(v.Text);
        { more digits than a cell's number holds: keep them as text }
        if (n > 999999999999999) or (n < -999999999999999) then
        begin
          Result.Kind := hvText;
          Result.Text := v.Text;
        end
        else
        begin
          Result.Kind := hvNumber;
          Result.Num := n;
        end;
      end;
    dkFloat:
      begin
        point := DefaultFormatSettings;
        point.DecimalSeparator := '.';
        Result.Kind := hvNumber;
        Result.Num := StrToFloat(v.Text, point);
      end;
    dkBinary:
      begin
        Result.Kind := hvText;
        Result.Text := '(binary, ' + IntToStr(Length(v.Text)) + ' bytes)';
      end;
  else
    begin
      Result.Kind := hvText;
      Result.Text := v.Text;
    end;
  end;
end;

{ a parameter from a cell, as SQLite is to bind it }
function Param(const v: THelperValue): TDbValue;
var
  point: TFormatSettings;
begin
  case v.Kind of
    hvEmpty: Result := DbNull;
    hvNumber:
      if (Frac(v.Num) = 0) and (Abs(v.Num) < 1e15) then Result := DbText(IntToStr(Trunc(v.Num)), dkInteger)
      else
      begin
        point := DefaultFormatSettings;
        point.DecimalSeparator := '.';
        Result := DbText(FloatToStrF(v.Num, ffGeneral, 17, 0, point), dkFloat);
      end;
    hvBool: Result := DbText(IntToStr(Ord(v.Num <> 0)), dkBool);
  else
    Result := DbText(v.Text);
  end;
end;

function RunSqlite(const fileName, sql: string; const values: TQueryValues; limit: Integer; cancel: TCancelCheck;
  ownSql: Boolean): TQueryResult;
var
  session: TLiteSession;
  run: TLiteRun;
  conn: TDbConn;
  params: TDbValues;
  i: Integer;
  msg: string;
begin
  session := TLiteSession.Create;
  run := TLiteRun.Create(session, limit, cancel);
  try
    try
      conn := Default(TDbConn);
      conn.Kind := skSqlite;
      conn.Database := fileName;
      session.Connect(conn, '', True);                    { read-only }
      if not ownSql then session.SelectOnly := True;      { nothing but reading: no ATTACH, PRAGMA or writes }
      params := nil;
      SetLength(params, Length(values));
      for i := 0 to High(values) do params[i] := Param(values[i]);
      run.Run(sql, params);
      Result := run.Outcome;
      Result.Ok := not Result.Cancelled;
    except
      on E: EDbError do
      begin
        msg := E.Message;
        if Pos('not authorized', msg) > 0 then msg := 'Only queries that read (SELECT) can be run.';
        Result := run.Outcome;
        if not Result.Cancelled then Result.Error := msg;
      end;
    end;
  finally
    run.Free;
  end;
end;

end.
