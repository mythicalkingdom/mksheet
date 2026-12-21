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

{ Conditional formats (no GUI): which rule, if any, makes a cell look different.  The rules live in the sheet's layout. }
unit uCondFmt;
{$mode objfpc}{$H+}

interface

uses uSheet, uStyles;

const
  CondOpNames: array[0..12] of string = (
    'equals', 'does not equal', 'contains', 'begins with', 'is greater than', 'is less than',
    'is greater than or equal to', 'is less than or equal to', 'is empty', 'is not empty',
    'is between', 'is not between', 'ends with');

function NewCondRule(const g: TRange; op: Integer; const v1, v2: string): TCondRule;

{ does the cell meet the rule's condition (whatever the range) }
function CondMeets(sh: TSheet; r, c: Integer; const rule: TCondRule): Boolean;

{ the first rule (in the order they were made) whose range holds the cell and whose condition is met; its number, or -1 }
function CondRuleAt(sh: TSheet; r, c: Integer): Integer;

{ takes the rule's looks over the style (colours that are -1 leave it as it is) }
procedure ApplyCondLook(const rule: TCondRule; var st: TCellStyle);

implementation

uses SysUtils, uFilter;

function NewCondRule(const g: TRange; op: Integer; const v1, v2: string): TCondRule;
begin
  Result := Default(TCondRule);
  Result.R1 := g.R1; Result.C1 := g.C1; Result.R2 := g.R2; Result.C2 := g.C2;
  Result.Op := op;
  Result.V1 := v1;
  Result.V2 := v2;
  Result.FontColor := -1;
  Result.BackColor := -1;
end;

function CondMeets(sh: TSheet; r, c: Integer; const rule: TCondRule): Boolean;
begin
  case rule.Op of
    0..9: Result := CellMeets(sh, r, c, TFilterOp(rule.Op), rule.V1);
    10: Result := CellMeets(sh, r, c, foGreaterEq, rule.V1) and CellMeets(sh, r, c, foLessEq, rule.V2);
    11: Result := not (CellMeets(sh, r, c, foGreaterEq, rule.V1) and CellMeets(sh, r, c, foLessEq, rule.V2)) and CellMeets(sh, r, c, foNotEmpty, '');
    12: Result := CellMeets(sh, r, c, foEndsWith, rule.V1);
  else
    Result := False;
  end;
end;

function CondRuleAt(sh: TSheet; r, c: Integer): Integer;
var
  i: Integer;
  lay: TSheetLayout;
  q: TCondRule;
begin
  lay := sh.Layout;
  for i := 0 to lay.CondCount - 1 do
  begin
    q := lay.Cond(i);
    if (r >= q.R1) and (r <= q.R2) and (c >= q.C1) and (c <= q.C2) and CondMeets(sh, r, c, q) then Exit(i);
  end;
  Result := -1;
end;

procedure ApplyCondLook(const rule: TCondRule; var st: TCellStyle);
begin
  if rule.FontColor >= 0 then st.FontColor := rule.FontColor;
  if rule.BackColor >= 0 then st.BackColor := rule.BackColor;
  if rule.Bold then st.Bold := True;
  if rule.Italic then st.Italic := True;
  if rule.Underline then st.Underline := True;
  if rule.Strike then st.Strike := True;
end;

end.
