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

uses Classes, uSheet, uStyles, uCalc;

const
  ValKindNames: array[0..7] of string = ('Whole number', 'Decimal number', 'List', 'Text length', 'Date', 'Any value', 'Time',
    'Custom formula');
  ValOpNames: array[0..7] of string = (
    'between', 'not between', 'equal to', 'not equal to', 'greater than', 'less than',
    'greater than or equal to', 'less than or equal to');
  ValStyleNames: array[0..2] of string = ('Stop', 'Warning', 'Information');

function NewValRule(const g: TRange; kind, op: Integer; const v1, v2: string): TValRule;

{ A limit (V1, V2) may also be a formula ('=B1', '=TODAY()'), and a list '=Sheet.A1:A5' or '=name'; a custom rule has its
  formula in V1.  Formulas are written for the first cell of the rule's range.  They need calc: without it they let
  everything pass.  r, c are the cell asked about (0: the first of the range). }

{ the items of a list rule: the comma separated words, or the cell values when V1 is a range (empty cells left out) }
procedure ValListItems(sh: TSheet; const rule: TValRule; list: TStrings; calc: TCalc = nil);

{ may the cell be given this text (what is typed, with a formula never refused)?  False means the rule is broken;
  msg is then the text to show (the rule's own, or one made up) }
function ValAllows(sh: TSheet; const rule: TValRule; const text: string; out msg: string; calc: TCalc = nil;
  r: Integer = 0; c: Integer = 0): Boolean;

{ a date written 2026-12-31 as its day number; False for anything else }
function ValDate(const s: string; out day: Double): Boolean;

{ a time of day written 14:30 or 14:30:15, as the part of a day; False for anything else }
function ValTime(const s: string; out frac: Double): Boolean;

{ "Sheet.A1:B5", "'Two words'!$A$1" or "A1:A9" (on home) as a sheet and a range; False for anything else }
function ValRef(home: TSheet; const s: string; calc: TCalc; out sheet: TSheet; out g: TRange): Boolean;

{ how a rule reads, as a short sentence for a list }
function ValRuleText(const rule: TValRule): string;

implementation

uses SysUtils, uFormula, uLimits, uFilter, uCsv, uWorkbook, uEditOps;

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

function ValRef(home: TSheet; const s: string; calc: TCalc; out sheet: TSheet; out g: TRange): Boolean;
var
  t, name: string;
  p, i: Integer;
begin
  sheet := home;
  t := StringReplace(StringReplace(Trim(s), '$', '', [rfReplaceAll]), '..', ':', []);
  p := LastDelimiter('!.', t);
  if p > 0 then
  begin
    name := Copy(t, 1, p - 1);
    Delete(t, 1, p);
    if (Length(name) >= 2) and (name[1] = '''') and (name[Length(name)] = '''') then
      name := StringReplace(Copy(name, 2, Length(name) - 2), '''''', '''', [rfReplaceAll]);
    sheet := nil;
    if calc <> nil then
      for i := 0 to calc.Book.Count - 1 do
        if SameText(calc.Book.Names[i], name) then sheet := calc.Book[i];
    if sheet = nil then exit(False);
  end;
  Result := ParseRangeText(sheet, StringReplace(t, ':', '..', []), g);
end;

procedure ValListItems(sh: TSheet; const rule: TValRule; list: TStrings; calc: TCalc);
var
  g: TRange;
  r, c, i: Integer;
  s, v: string;
  parts: TStringList;
  from: TSheet;
  found: Boolean;
begin
  list.Clear;
  v := Trim(rule.V1);
  if Copy(v, 1, 1) = '=' then
  begin
    Delete(v, 1, 1);
    found := ValRef(sh, v, calc, from, g);
    if (not found) and (calc <> nil) then found := calc.Book.FindName(sh, v, from, g);
    if not found then exit;
  end
  else found := ValRef(sh, v, calc, from, g);
  if found then
  begin
    for r := g.R1 to g.R2 do
      for c := g.C1 to g.C2 do
      begin
        s := AutoText(from, r, c);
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

{ what a formula of the rule gives for the cell (r, c); False when there is nothing to go by }
function RuleValue(sh: TSheet; const rule: TValRule; const formula: string; r, c: Integer; calc: TCalc; out v: TValue): Boolean;
var
  f: TFormula;
  pos: Integer;
begin
  Result := False;
  if (calc = nil) or not CompileFormula(OffsetFormula(formula, r - rule.R1, c - rule.C1), f, pos) then exit;
  try
    v := calc.EvalFormulaOn(sh, f);
    Result := True;
  finally
    f.Free;
  end;
end;

{ a limit as the number Compare takes: '' (no limit) when there is none to be had }
function Limit(sh: TSheet; const rule: TValRule; const s: string; r, c: Integer; calc: TCalc): string;
var
  v: TValue;
  d: Double;
  fs: TFormatSettings;
begin
  Result := '';
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  if Copy(s, 1, 1) = '=' then
  begin
    if RuleValue(sh, rule, s, r, c, calc, v) and (v.Kind = vkNum) then Result := FloatToStr(v.Num, fs);
  end
  else if rule.Kind = 4 then
  begin
    if ValDate(s, d) then Result := IntToStr(Trunc(d));
  end
  else if rule.Kind = 6 then
  begin
    if ValTime(s, d) then Result := FloatToStr(d, fs);
  end
  else Result := s;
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

function ValTime(const s: string; out frac: Double): Boolean;
var
  hasDate, hasTime: Boolean;
begin
  Result := IsoToSerial(Trim(s), frac, hasDate, hasTime) and hasTime and not hasDate;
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
  if rule.Kind in [2, 7] then Result := Result + ': ' + rule.V1
  else
  begin
    Result := Result + ' ' + ValOpNames[rule.Op] + ' ' + rule.V1;
    if rule.Op in [0, 1] then Result := Result + ' and ' + rule.V2;
  end;
end;

function Seconds(const part: string): string;
var
  d: Double;
begin
  if Num(part, d) then Result := IntToStr(Round(Frac(d) * 86400)) else Result := '';
end;

{ is the formula of a custom rule true with the text in the cell? }
function FormulaAllows(sh: TSheet; const rule: TValRule; const text: string; r, c: Integer; calc: TCalc): Boolean;
var
  cell: TCell;
  old, fmt: string;
  v: TValue;
begin
  Result := True;
  if calc = nil then exit;
  { the formula looks at the cell itself, so the entry goes there for the moment }
  cell := sh.Find(r, c);
  if cell = nil then old := '' else old := cell.Raw;
  sh.Put(r, c, EntryToRaw(TypedEntry(text), True, True, fmt));
  calc.RecalcChanged;
  if RuleValue(sh, rule, rule.V1, r, c, calc, v) then Result := (v.Kind = vkNum) and (v.Num <> 0);
  { a cell that was not there goes again }
  if cell = nil then sh.Remove(r, c) else sh.Put(r, c, old);
  calc.RecalcChanged;
end;

function ValAllows(sh: TSheet; const rule: TValRule; const text: string; out msg: string; calc: TCalc; r, c: Integer): Boolean;
var
  t, v1, v2: string;
  x: Double;
  items: TStringList;
  i: Integer;

  function Limits: string;
  begin
    Result := ValOpNames[rule.Op] + ' ' + rule.V1;
    if rule.Op in [0, 1] then Result := Result + ' and ' + rule.V2;
  end;

begin
  msg := rule.Msg;
  Result := True;
  t := text;
  if rule.Kind = 5 then exit;
  if t = '' then exit(rule.AllowBlank);
  if (t[1] = '=') and (rule.Kind <> 3) then exit;      { a formula is not judged }
  if r = 0 then begin r := rule.R1; c := rule.C1; end;
  v1 := '';
  v2 := '';
  if not (rule.Kind in [2, 7]) then
  begin
    v1 := Limit(sh, rule, rule.V1, r, c, calc);
    if rule.Op in [0, 1] then v2 := Limit(sh, rule, rule.V2, r, c, calc);
  end;
  case rule.Kind of
    0, 1:
      begin
        Result := Num(t, x);
        if Result and (rule.Kind = 0) then Result := Frac(x) = 0;
        if Result then Result := Compare(rule.Op, x, v1, v2);
        if (not Result) and (msg = '') then
        begin
          if rule.Kind = 0 then msg := 'Enter a whole number ' else msg := 'Enter a number ';
          msg := msg + Limits + '.';
        end;
      end;
    2:
      begin
        items := TStringList.Create;
        try
          ValListItems(sh, rule, items, calc);
          { a list that cannot be read here holds nothing back }
          Result := (items.Count = 0) and (Copy(rule.V1, 1, 1) = '=') and (calc = nil);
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
        if Result then Result := Compare(rule.Op, x, v1, v2);
        if (not Result) and (msg = '') then msg := 'Enter a date (like 2026-12-31) ' + Limits + '.';
      end;
    6:
      begin
        Result := ValTime(t, x);
        { a second of slack for what the clock times come to as parts of a day }
        if Result then Result := Compare(rule.Op, Round(x * 86400), Seconds(v1), Seconds(v2));
        if (not Result) and (msg = '') then msg := 'Enter a time (like 14:30) ' + Limits + '.';
      end;
    3:
      begin
        Result := Compare(rule.Op, Length(UTF8Decode(t)), v1, v2);
        if (not Result) and (msg = '') then msg := 'The text must be ' + Limits + ' characters long.';
      end;
    7:
      begin
        Result := FormulaAllows(sh, rule, t, r, c, calc);
        if (not Result) and (msg = '') then msg := 'This value does not meet the rule of the cell.';
      end;
  end;
end;

end.
