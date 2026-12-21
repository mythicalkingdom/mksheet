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

{ Turning stored cell contents into the text shown on screen. }
unit uCellFmt;
{$mode objfpc}{$H+}

interface

uses uSheet, uFormula;

function IsLabel(cell: TCell): Boolean;

{ Cells that show text: labels and formulas that produced text.  prefix is the
  alignment character (' " ^ \) and text what is displayed. }
function TextOf(cell: TCell; out prefix: Char; out text: string): Boolean;

{ The numeric value of a cell, when it has one (a number, or a formula whose
  result is a number). }
function CellNumber(cell: TCell; out d: Double): Boolean;

{ what a cell holds as a value (formulas use their last computed value) }
function CellValueOf(cell: TCell): TValue;

function EffectiveFormat(cell: TCell; sh: TSheet): TCellFormat;

{ "F2", "C0", ",2", "G", "+", "D1" ... (no parentheses) }
function FormatTag(const f: TCellFormat): string;

function FormatNumber(d: Double; const f: TCellFormat; width: Integer): string;

{ What a value cell displays in a column of the given width (before the
  overflow check that turns too-wide text into asterisks). }
function ValueText(cell: TCell; sh: TSheet; width: Integer): string;

{ What a value cell shows on the screen and in print: like ValueText, but with the
  blank column that the original program keeps at the right of numbers, errors and
  right-aligned text (not after percentages or negatives in parentheses). }
function ValueDisplay(cell: TCell; sh: TSheet; width: Integer): string;

implementation

uses SysUtils, Math, uDates;

function IsLabel(cell: TCell): Boolean;
begin
  Result := (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes);
end;

function CellNumber(cell: TCell; out d: Double): Boolean;
begin
  d := 0;
  if cell.Formula <> nil then
  begin
    Result := cell.Val.Kind = vkNum;
    if Result then d := cell.Val.Num;
    exit;
  end;
  Result := IsNumberLiteral(cell.Raw, d);
end;

function CellValueOf(cell: TCell): TValue;
var
  d: Double;
  p: Char;
  t: string;
begin
  if (cell = nil) or (cell.Raw = '') then exit(EmptyValue);
  if cell.Formula <> nil then exit(cell.Val);
  if TextOf(cell, p, t) then
  begin
    Result := StrValue(t);
    Result.IsLabel := True;
  end
  else if IsNumberLiteral(cell.Raw, d) then
    Result := NumValue(d)
  else
    Result := ErrValue;
end;

function TextOf(cell: TCell; out prefix: Char; out text: string): Boolean;
begin
  Result := True;
  if cell.Formula <> nil then
  begin
    if cell.Val.Kind <> vkStr then exit(False);
    prefix := '''';
    text := cell.Val.Str;
  end
  else if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then
  begin
    prefix := cell.Raw[1];
    text := Copy(cell.Raw, 2, MaxInt);
  end
  else
    Result := False;
end;

function EffectiveFormat(cell: TCell; sh: TSheet): TCellFormat;
begin
  if cell.Fmt.UseGlobal then Result := sh.GlobalFmt else Result := cell.Fmt;
end;

function FormatTag(const f: TCellFormat): string;
begin
  case f.Kind of
    fkGeneral:  Result := 'G';
    fkFixed:    Result := 'F' + IntToStr(f.Dec);
    fkSci:      Result := 'S' + IntToStr(f.Dec);
    fkCurrency: Result := 'C' + IntToStr(f.Dec);
    fkComma:    Result := ',' + IntToStr(f.Dec);
    fkPercent:  Result := 'P' + IntToStr(f.Dec);
    fkPlusMinus: Result := '+';
    fkDate:     Result := 'D' + IntToStr(f.Dec);
    fkText:     Result := 'T';
    fkHidden:   Result := 'H';
  end;
end;

function Commas(const digits: string): string;
var
  k: Integer;
begin
  Result := digits;
  k := Length(Result) - 2;
  while k > 1 do
  begin
    Insert(',', Result, k);
    Dec(k, 3);
  end;
end;

{ fixed-point text of |d| with dec decimals, optionally with thousands commas }
function FixedAbs(d: Double; dec: Integer; withCommas: Boolean): string;
var
  s, ip, fp: string;
  k: Integer;
begin
  Str(Abs(d):0:dec, s);
  k := Pos('.', s);
  if k > 0 then
  begin
    ip := Copy(s, 1, k - 1);
    fp := Copy(s, k, MaxInt);
  end
  else
  begin
    ip := s;
    fp := '';
  end;
  if withCommas then ip := Commas(ip);
  Result := ip + fp;
end;

function SciText(d: Double; dec: Integer): string;
var
  e: Integer;
  m: Double;
  ms: string;
begin
  if d = 0 then
  begin
    e := 0;
    m := 0;
  end
  else
  begin
    e := Floor(Log10(Abs(d)));
    m := d / Power(10, e);
    Str(Abs(m):0:dec, ms);
    if StrToFloat(ms) >= 10 then       { rounding carried: 9.99 -> 10.0 }
    begin
      Inc(e);
      m := d / Power(10, e);
    end;
  end;
  Str(m:0:dec, ms);
  if e < 0 then Result := ms + 'E-' else Result := ms + 'E+';
  if Abs(e) < 10 then Result := Result + '0';
  Result := Result + IntToStr(Abs(e));
end;

function GeneralText(d: Double; width: Integer): string;
var
  ip: Int64;
  intDigits, neg, avail: Integer;
  s: string;
begin
  if d = 0 then exit('0');
  if d < 0 then neg := 1 else neg := 0;
  if Abs(d) >= 1e15 then
    intDigits := 99
  else
  begin
    ip := Trunc(Abs(d));
    intDigits := Length(IntToStr(ip));
  end;
  if intDigits + neg <= width then
  begin
    avail := width - neg - intDigits - 1;
    if avail > 10 then avail := 10;           { General shows up to 10 decimals (observed) }
    if avail < 0 then avail := 0;
    Str(d:0:avail, s);
    if Pos('.', s) > 0 then
    begin
      while s[Length(s)] = '0' do Delete(s, Length(s), 1);
      if s[Length(s)] = '.' then Delete(s, Length(s), 1);
    end;
    if (s <> '0') and (s <> '-0') then exit(s);
  end;
  avail := width - 7;                 { room for a sign is kept even for positive numbers (observed) }
  if avail < 0 then avail := 0;
  if avail > 5 then avail := 5;
  Result := SciText(d, avail);
  { trim the mantissa's trailing zeros }
  s := Copy(Result, 1, Pos('E', Result) - 1);
  if Pos('.', s) > 0 then
  begin
    while s[Length(s)] = '0' do Delete(s, Length(s), 1);
    if s[Length(s)] = '.' then Delete(s, Length(s), 1);
  end;
  Result := s + Copy(Result, Pos('E', Result), MaxInt);
end;

{ swaps the decimal point and the thousands comma for the chosen punctuation }
function Localize(const s: string): string;
var
  i: Integer;
begin
  Result := s;
  if (Intl.Decimal = '.') and (Intl.Thousands = ',') then exit;
  for i := 1 to Length(Result) do
    if Result[i] = '.' then Result[i] := Intl.Decimal
    else if Result[i] = ',' then Result[i] := Intl.Thousands;
end;

function Money(const digits: string; neg: Boolean; withSymbol: Boolean): string;
var
  body: string;
begin
  body := digits;
  if withSymbol then
    if Intl.CurrencyAfter then body := body + Intl.CurrencySym else body := Intl.CurrencySym + body;
  if neg then
    if Intl.NegParen then Result := '(' + body + ')' else Result := '-' + body + ' '
  else
    Result := body + ' ';             { room for the ) that negatives have (observed) }
end;

function FormatNumberRaw(d: Double; const f: TCellFormat; width: Integer): string; forward;

function FormatNumber(d: Double; const f: TCellFormat; width: Integer): string;
begin
  Result := FormatNumberRaw(d, f, width);
  if f.Kind in [fkGeneral, fkFixed, fkSci, fkPercent] then Result := Localize(Result)
  else if f.Kind in [fkCurrency, fkComma] then Result := Localize(Result);
end;

function FormatNumberRaw(d: Double; const f: TCellFormat; width: Integer): string;
var
  n: Integer;
begin
  case f.Kind of
    fkGeneral: Result := GeneralText(d, width);
    fkFixed:
      begin
        Result := FixedAbs(d, f.Dec, False);
        if d < 0 then Result := '-' + Result;
      end;
    fkSci: Result := SciText(d, f.Dec);
    fkCurrency: Result := Money(FixedAbs(d, f.Dec, True), d < 0, True);
    fkComma: Result := Money(FixedAbs(d, f.Dec, True), d < 0, False);
    fkPercent:
      begin
        Result := FixedAbs(d * 100, f.Dec, False) + '%';
        if d < 0 then Result := '-' + Result;
      end;
    fkPlusMinus:
      begin
        n := Round(Abs(d));
        if n > 240 then n := 240;
        if n = 0 then Result := '.'
        else if d > 0 then Result := StringOfChar('+', n)
        else Result := StringOfChar('-', n);
      end;
    fkDate: Result := FormatSerial(d, f.Dec);
  else
    Result := GeneralText(d, width);
  end;
end;

function ValueText(cell: TCell; sh: TSheet; width: Integer): string;
var
  f: TCellFormat;
  d: Double;
begin
  f := EffectiveFormat(cell, sh);
  if f.Kind = fkHidden then exit('');
  if f.Kind = fkText then exit(cell.Raw);
  if (cell.Formula <> nil) and (cell.Val.Kind = vkNum) and cell.Val.IsBool then
    exit(BoolToStr(cell.Val.Num <> 0, 'TRUE', 'FALSE'));
  if CellNumber(cell, d) then
  begin
    if (d = 0) and not sh.ZeroDisplay then exit('');
    exit(FormatNumber(d, f, width));
  end;
  if cell.Formula <> nil then
    case cell.Val.Kind of
      vkStr: Result := cell.Val.Str;
    else
      Result := ErrText(cell.Val);
    end
  else if (cell.Raw <> '') and FormulaStart(cell.Raw[1]) then
    Result := 'ERR'                  { text that is neither a number nor a valid formula }
  else
    Result := cell.Raw;
end;

function ValueDisplay(cell: TCell; sh: TSheet; width: Integer): string;
var
  f: TCellFormat;
  d: Double;
begin
  f := EffectiveFormat(cell, sh);
  if (f.Kind = fkHidden) or (f.Kind = fkText) then exit(ValueText(cell, sh, width));
  if CellNumber(cell, d) then
  begin
    if (d = 0) and not sh.ZeroDisplay then exit('');
    case f.Kind of
      fkGeneral: exit(FormatNumber(d, f, width - 1) + ' ');
      fkFixed, fkSci, fkDate:
        begin
          Result := FormatNumber(d, f, width);
          if (Result <> '') and (Result[Length(Result)] <> ')') then Result := Result + ' ';
          exit;
        end;
    end;
    exit(FormatNumber(d, f, width));
  end;
  Result := ValueText(cell, sh, width);
  if (Result = 'ERR') or (Result = 'NA') then Result := Result + ' ';
end;

end.
