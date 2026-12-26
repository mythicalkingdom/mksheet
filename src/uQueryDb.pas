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

{ What the three kinds of database have in common: a statement run on an mkdb session, its rows gathered up to the
  limit, stopped when asked.  Each kind says itself what a value becomes in a cell. }
unit uQueryDb;
{$mode objfpc}{$H+}

interface

uses uQuery, uCellHelper, uDbTypes, uDbSession;

type
  TQueryRun = class
  private
    FCancel: TCancelCheck;
    FLimit, FCount: Integer;
    FStopped: Boolean;
    function GiveUp: Boolean;
    procedure Take(const row: TDbRow; var stop: Boolean);
    procedure Columns;
  protected
    FCols: TDbResultColumns;
    FResult: TQueryResult;
    { a value that is not NULL, as a cell holds it }
    function Cell(const v: TDbValue; col: Integer): THelperValue; virtual; abstract;
    { once, when the columns are known }
    procedure Describe; virtual;
  public
    Session: TDbSession;                       { freed with the run }
    constructor Create(ASession: TDbSession; limit: Integer; cancel: TCancelCheck);
    destructor Destroy; override;
    { raises EDbError when the statement fails; being stopped, by the limit or by the user, is no failure }
    procedure Run(const sql: string; const params: TDbValues);
    { the columns and rows as far as they came; Ok is left to the caller }
    function Outcome: TQueryResult;
    property Stopped: Boolean read FStopped;   { by the user }
  end;

implementation

uses uSqlText;

constructor TQueryRun.Create(ASession: TDbSession; limit: Integer; cancel: TCancelCheck);
begin
  inherited Create;
  Session := ASession;
  FLimit := limit;
  FCancel := cancel;
  if Assigned(cancel) then Session.OnWait := @GiveUp;
end;

destructor TQueryRun.Destroy;
begin
  Session.Free;
  inherited Destroy;
end;

function TQueryRun.GiveUp: Boolean;
begin
  if not FStopped then FStopped := FCancel();
  Result := FStopped;
end;

procedure TQueryRun.Describe;
begin
end;

procedure TQueryRun.Columns;
var
  i: Integer;
begin
  if (Length(FResult.Columns) > 0) or (Length(FCols) = 0) then exit;
  SetLength(FResult.Columns, Length(FCols));
  SetLength(FResult.ColFormats, Length(FCols));
  for i := 0 to High(FCols) do FResult.Columns[i] := FCols[i].Name;
  Describe;
end;

procedure TQueryRun.Take(const row: TDbRow; var stop: Boolean);
var
  i: Integer;
  one: THelperRow;
begin
  Columns;
  if FCount >= FLimit then
  begin
    FResult.Truncated := True;
    stop := True;
    if Session.Dialect <> sdSqlite then Session.Cancel;     { a server is told that the rest is not wanted }
    exit;
  end;
  one := nil;
  SetLength(one, Length(row));
  for i := 0 to High(row) do
    if row[i].State = dsNull then one[i] := Default(THelperValue)
    else one[i] := Cell(row[i], i);
  if FCount >= Length(FResult.Rows) then SetLength(FResult.Rows, FCount * 2 + 64);
  FResult.Rows[FCount] := one;
  Inc(FCount);
end;

procedure TQueryRun.Run(const sql: string; const params: TDbValues);
begin
  try
    Session.Run(sql, params, @Take, FCols);
  except
    on EDbError do
      if not (FStopped or FResult.Truncated) then
      begin
        Columns;
        raise;
      end;
  end;
  Columns;
end;

function TQueryRun.Outcome: TQueryResult;
begin
  SetLength(FResult.Rows, FCount);
  FResult.Cancelled := FStopped;
  Result := FResult;
end;

end.
