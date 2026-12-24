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

{ VBScript.RegExp, which macros make for matching patterns.  It only works on text, so it is safe to give them. }
unit uVbaRegExp;
{$mode objfpc}{$H+}

interface

uses SysUtils, uVbaValue;

function NewRegExp(pool: TVbaPool): TVal;

implementation

uses RegExpr;

type
  { a match, or the list of them, or the groups of one }
  TMatchObj = class(TVbaObject)
  public
    Pool_: TVbaPool;
    Value: string;
    First: Integer;                 { from 0 }
    Groups: array of string;
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  TListObj = class(TVbaObject)
  public
    List: TVals;
    Kind: string;
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Items(out values: TVals): Boolean; override;
  end;

  TRegExpObj = class(TVbaObject)
  private
    FPool: TVbaPool;
    FPattern: string;
    FGlobal, FIgnoreCase, FMultiline: Boolean;
    function Engine: TRegExpr;
    function Matches(const s: string): TVal;
  public
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

const
  MostMatches = 100000;

function NewRegExp(pool: TVbaPool): TVal;
var
  o: TRegExpObj;
begin
  o := TRegExpObj.Create(pool);
  o.FPool := pool;
  Result := VObj(o);
end;

function TMatchObj.TypeName: string;
begin
  Result := 'Match';
end;

function TMatchObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  list: TListObj;
  i: Integer;
begin
  Result := True;
  case name of
    '', 'value': v := VStr(Value);
    'firstindex': v := VNum(First);
    'length': v := VNum(Length(UTF8Decode(Value)));
    'submatches':
      begin
        list := TListObj.Create(Pool_);
        SetLength(list.List, Length(Groups));
        for i := 0 to High(Groups) do list.List[i] := VStr(Groups[i]);
        v := VObj(list);
        if Length(args) > 0 then Result := list.Get('item', args, v);
      end;
  else
    Result := False;
  end;
end;

function TListObj.TypeName: string;
begin
  Result := 'MatchCollection';
end;

function TListObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  i: Integer;
begin
  Result := True;
  case name of
    'count': v := VNum(Length(List));
    '', 'item':
      begin
        i := ToLong(Arg(args, 0));
        if (i < 0) or (i > High(List)) then VbaFail(5, 'There is no such match');
        v := List[i];
      end;
  else
    Result := False;
  end;
end;

function TListObj.Items(out values: TVals): Boolean;
begin
  values := Copy(List);
  Result := True;
end;

function TRegExpObj.TypeName: string;
begin
  Result := 'RegExp';
end;

function TRegExpObj.Engine: TRegExpr;
begin
  Result := TRegExpr.Create;
  try
    Result.ModifierI := FIgnoreCase;
    Result.ModifierM := FMultiline;
    Result.ModifierS := False;
    Result.Expression := FPattern;
    Result.Compile;
  except
    on E: Exception do
    begin
      Result.Free;
      VbaFail(5017, 'This pattern cannot be read: ' + E.Message);
    end;
  end;
end;

function TRegExpObj.Matches(const s: string): TVal;
var
  re: TRegExpr;
  list: TListObj;
  m: TMatchObj;
  i, n: Integer;
  found: Boolean;
begin
  list := TListObj.Create(FPool);
  re := Engine;
  try
    n := 0;
    found := re.Exec(s);
    while found do
    begin
      m := TMatchObj.Create(FPool);
      m.Pool_ := FPool;
      m.Value := re.Match[0];
      m.First := Length(UTF8Decode(Copy(s, 1, re.MatchPos[0] - 1)));
      SetLength(m.Groups, re.SubExprMatchCount);
      for i := 1 to re.SubExprMatchCount do m.Groups[i - 1] := re.Match[i];
      SetLength(list.List, n + 1);
      list.List[n] := VObj(m);
      Inc(n);
      if not FGlobal or (n >= MostMatches) then break;
      found := re.ExecNext;
    end;
  finally
    re.Free;
  end;
  Result := VObj(list);
end;

function TRegExpObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  re: TRegExpr;
  s, with_, out_: string;
  from, len: Integer;
begin
  Result := True;
  case name of
    'pattern': v := VStr(FPattern);
    'global': v := VBool(FGlobal);
    'ignorecase': v := VBool(FIgnoreCase);
    'multiline': v := VBool(FMultiline);
    'test':
      begin
        re := Engine;
        try
          v := VBool(re.Exec(ToStr(Arg(args, 0))));
        finally
          re.Free;
        end;
      end;
    'execute': v := Matches(ToStr(Arg(args, 0)));
    'replace':
      begin
        s := ToStr(Arg(args, 0));
        with_ := ToStr(Arg(args, 1));
        re := Engine;
        try
          if FGlobal then v := VStr(re.Replace(s, with_, True))
          else if re.Exec(s) then
          begin
            { only the first: the parts around it are kept as they are }
            from := re.MatchPos[0];
            len := re.MatchLen[0];            { (the next call moves the engine on) }
            out_ := re.Replace(Copy(s, from, len), with_, True);
            v := VStr(Copy(s, 1, from - 1) + out_ + Copy(s, from + len, MaxInt));
          end
          else v := VStr(s);
        finally
          re.Free;
        end;
      end;
  else
    Result := False;
  end;
end;

function TRegExpObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := True;
  case name of
    'pattern': FPattern := ToStr(v);
    'global': FGlobal := ToBool(v);
    'ignorecase': FIgnoreCase := ToBool(v);
    'multiline': FMultiline := ToBool(v);
  else
    Result := False;
  end;
end;

end.
