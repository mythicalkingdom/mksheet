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


{ Data validation (no GUI): is what is typed into a cell allowed by the rule that covers it?  The rules live in the sheet's layout. }
unit uValidate;
{$mode objfpc}{$H+}

interface

uses Classes, uSheet, uStyles;

const
  ValKindNames: array[0..5] of string = ('Whole number', 'Decimal number', 'List', 'Text length', 'Date', 'Any value');
  ValOpNames: array[0..7] of string = (
    'between', 'not between', 'equal to', 'not equal to', 'greater than', 'less than',
    'greater than or equal to', 'less than or equal to');
  ValStyleNames: array[0..2] of string = ('Stop', 'Warning', 'Information');

function NewValRule(const g: TRange; kind, op: Integer; const v1, v2: string): TValRule;

{ the items of a list rule: the comma separated words, or the cell values when V1 is a range (empty cells left out) }
procedure ValListItems(sh: TSheet; const rule: TValRule; list: TStrings);

{ may the cell be given this text (what is typed, with a formula never refused)?  False means the rule is broken;
  msg is then the text to show (the rule's own, or one made up) }
function ValAllows(sh: TSheet; const rule: TValRule; const text: string; out msg: string): Boolean;

{ a date written 2026-12-31 as its day number; False for anything else }
function ValDate(const s: string; out day: Double): Boolean;

{ how a rule reads, as a short sentence for a list }
function ValRuleText(const rule: TValRule): string;

implementation

uses SysUtils, uFormula, uLimits, uFilter, uCsv;

function NewValRule(const g: TRange; kind, op: Integer; const v1, v2: string): TValRule;
begin
  Result := Default(TValRule);
  Result.R1 := g.R1; Result.C1 := g.C1; Result.R2 := g.R2; Result.C2 := g.C2;
  Result.Kind := kind;
  Result.Op := op;
  Result.V1 := v1;
  Result.V2 := v2;
  Result.AllowBlank := True;
end;

procedure ValListItems(sh: TSheet; const rule: TValRule; list: TStrings);
var
  g: TRange;
  r, c, i: Integer;
  s: string;
  parts: TStringList;
begin
  list.Clear;
  if ParseRangeText(sh, StringReplace(Trim(rule.V1), ':', '..', []), g) then
  begin
    for r := g.R1 to g.R2 do
      for c := g.C1 to g.C2 do
      begin
        s := AutoText(sh, r, c);
        if s <> '' then list.Add(s);
      end;
    exit;
  end;
  parts := TStringList.Create;
  try
    parts.Delimiter := ',';
    parts.StrictDelimiter := True;
    parts.DelimitedText := rule.V1;
    for i := 0 to parts.Count - 1 do
    begin
      s := Trim(parts[i]);
      if s <> '' then list.Add(s);
    end;
  finally
    parts.Free;
  end;
end;

function Num(const s: string; out v: Double): Boolean;
begin
  Result := IsNumberLiteral(Trim(s), v);
end;

function ValDate(const s: string; out day: Double): Boolean;
var
  hasDate, hasTime: Boolean;
begin
  Result := IsoToSerial(Trim(s), day, hasDate, hasTime) and hasDate;
  if Result then day := Int(day);
end;

{ a date of a rule as the number Compare takes }
function DayText(const s: string): string;
var
  day: Double;
begin
  if ValDate(s, day) then Result := IntToStr(Trunc(day)) else Result := '';
end;

function Compare(op: Integer; x: Double; const v1, v2: string): Boolean;
var
  a, b: Double;
begin
  Result := True;
  if not Num(v1, a) then exit;
  case op of
    0, 1:
      begin
        if not Num(v2, b) then b := a;
        Result := (x >= a) and (x <= b);
        if op = 1 then Result := not Result;
      end;
    2: Result := x = a;
    3: Result := x <> a;
    4: Result := x > a;
    5: Result := x < a;
    6: Result := x >= a;
    7: Result := x <= a;
  end;
end;

function ValRuleText(const rule: TValRule): string;
begin
  Result := ValKindNames[rule.Kind];
  if rule.Kind = 5 then exit;
  if rule.Kind = 2 then Result := Result + ': ' + rule.V1
  else
  begin
    Result := Result + ' ' + ValOpNames[rule.Op] + ' ' + rule.V1;
    if rule.Op in [0, 1] then Result := Result + ' and ' + rule.V2;
  end;
end;

function ValAllows(sh: TSheet; const rule: TValRule; const text: string; out msg: string): Boolean;
var
  t: string;
  x: Double;
  items: TStringList;
  i: Integer;
begin
  msg := rule.Msg;
  Result := True;
  t := text;
  if rule.Kind = 5 then exit;
  if t = '' then exit(rule.AllowBlank);
  if (t[1] = '=') and (rule.Kind <> 3) then exit;      { a formula is not judged }
  case rule.Kind of
    0, 1:
      begin
        Result := Num(t, x);
        if Result and (rule.Kind = 0) then Result := Frac(x) = 0;
        if Result then Result := Compare(rule.Op, x, rule.V1, rule.V2);
        if (not Result) and (msg = '') then
        begin
          if rule.Kind = 0 then msg := 'Enter a whole number ' else msg := 'Enter a number ';
          msg := msg + ValOpNames[rule.Op] + ' ' + rule.V1;
          if rule.Op in [0, 1] then msg := msg + ' and ' + rule.V2;
          msg := msg + '.';
        end;
      end;
    2:
      begin
        items := TStringList.Create;
        try
          ValListItems(sh, rule, items);
          Result := False;
          for i := 0 to items.Count - 1 do
            if CompareText(items[i], t) = 0 then Result := True;
        finally
          items.Free;
        end;
        if (not Result) and (msg = '') then msg := 'Choose one of the values of the list.';
      end;
    4:
      begin
        Result := ValDate(t, x);
        if Result then Result := Compare(rule.Op, x, DayText(rule.V1), DayText(rule.V2));
        if (not Result) and (msg = '') then
        begin
          msg := 'Enter a date (like 2026-12-31) ' + ValOpNames[rule.Op] + ' ' + rule.V1;
          if rule.Op in [0, 1] then msg := msg + ' and ' + rule.V2;
          msg := msg + '.';
        end;
      end;
    3:
      begin
        Result := Compare(rule.Op, Length(UTF8Decode(t)), rule.V1, rule.V2);
        if (not Result) and (msg = '') then
        begin
          msg := 'The text must be ' + ValOpNames[rule.Op] + ' ' + rule.V1;
          if rule.Op in [0, 1] then msg := msg + ' and ' + rule.V2;
          msg := msg + ' characters long.';
        end;
      end;
  end;
end;

end.
