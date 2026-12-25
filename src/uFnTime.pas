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

{ @functions: dates and times.  Dates are serial numbers (see dates.pas). }
unit uFnTime;
{$mode objfpc}{$H+}

interface

var
  { the clock @NOW reads; tests replace it }
  ClockNow: function: Double;

{ text to date serial / time fraction, as @DATEVALUE and @TIMEVALUE read them }
function ParseDate(const text: string; out serial: Integer): Boolean;
function ParseTime(const text: string; out fraction: Double): Boolean;

implementation

uses SysUtils, Math, uFormula, uDates;

function SystemClock: Double;
begin
  Result := Now;
end;

{ ------------------------------------------------------------------ parsing text }

const
  Months: array[1..12] of string =
    ('JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC');

function MonthOf(const s: string): Integer;
var
  i: Integer;
begin
  for i := 1 to 12 do
    if s = Months[i] then exit(i);
  Result := 0;
end;

function Digits(const s: string; out n: Integer): Boolean;
begin
  Result := (s <> '') and (Length(s) <= 4);
  if Result then
    n := StrToIntDef(s, -1);
  Result := Result and (n >= 0);
end;

{ a number written with a currency sign, thousands separators, parentheses or a percent sign; or "1 1/2" }
function ReadAmount(t: string; out d: Double): Boolean;
var
  negative, percent, money: Boolean;
  i, p, n, m: Integer;
  whole, frac: string;
  w: Double;

  procedure Sign;
  begin
    if (t <> '') and (t[1] in ['-', '+']) then
    begin
      if t[1] = '-' then negative := not negative;
      t := Trim(Copy(t, 2, MaxInt));
    end;
  end;

begin
  Result := False;
  d := 0;
  negative := False;
  percent := False;
  money := False;
  if (Length(t) > 2) and (t[1] = '(') and (t[Length(t)] = ')') then
  begin
    negative := True;
    t := Trim(Copy(t, 2, Length(t) - 2));
  end;
  Sign;
  if (t <> '') and (t[1] = '$') then
  begin
    money := True;
    t := Trim(Copy(t, 2, MaxInt));
    Sign;
  end;
  if (t <> '') and (t[Length(t)] = '%') then
  begin
    percent := True;
    t := Trim(Copy(t, 1, Length(t) - 1));
  end;
  if (t = '') or not (t[1] in ['0'..'9', '.']) then exit;
  { a fraction after a whole number }
  p := Pos(' ', t);
  if p > 0 then
  begin
    if money or percent then exit;
    whole := Copy(t, 1, p - 1);
    frac := Trim(Copy(t, p + 1, MaxInt));
    p := Pos('/', frac);
    if (p < 2) or not IsNumberLiteral(whole, w) then exit;
    n := StrToIntDef(Copy(frac, 1, p - 1), -1);
    m := StrToIntDef(Copy(frac, p + 1, MaxInt), -1);
    if (n < 0) or (m <= 0) or (m > 32767) then exit;
    d := w + n / m;
    if negative then d := -d;
    exit(True);
  end;
  { separators only between groups of three figures before the point }
  p := Pos(',', t);
  if p > 0 then
  begin
    if p > 4 then exit;
    i := p;
    while (i <= Length(t)) and (t[i] = ',') do
    begin
      for n := 1 to 3 do
        if (i + n > Length(t)) or not (t[i + n] in ['0'..'9']) then exit;
      Inc(i, 4);
    end;
    if (i <= Length(t)) and (t[i] <> '.') then exit;
    t := StringReplace(t, ',', '', [rfReplaceAll]);
  end;
  if not IsNumberLiteral(t, d) then exit;
  if percent then d := d / 100;
  if negative then d := -d;
  Result := True;
end;

{ January, Jan or Sept as a month number, 0 otherwise }
function MonthNamed(const s: string): Integer;
const
  Full: array[1..12] of string = ('JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER',
    'OCTOBER', 'NOVEMBER', 'DECEMBER');
var
  i: Integer;
begin
  for i := 1 to 12 do
    if (Length(s) >= 3) and (Copy(Full[i], 1, Length(s)) = s) then exit(i);
  Result := 0;
end;

{ 2024-03-15, 3/15/2024, 3/15, 15-Mar-24, March 15, 2024, Mar 2024: the day as a number of the workbook }
function ReadDay(const text: string; out d: Double): Boolean;
var
  part: array[0..2] of string;
  n, i, day, month, year, a, b, c: Integer;
  ch: Char;
  run: string;
  wasDigit, numeric: Boolean;
  nowY, nowM, nowD: Word;

  function Add: Boolean;
  begin
    Result := (run = '') or (n < 3);
    if Result and (run <> '') then
    begin
      part[n] := run;
      Inc(n);
    end;
    run := '';
  end;

  function Short(y: Integer): Integer;
  begin
    if y < 30 then Result := y + 2000 else if y < 100 then Result := y + 1900 else Result := y;
  end;

begin
  Result := False;
  d := 0;
  n := 0;
  run := '';
  wasDigit := False;
  for i := 1 to Length(text) do
  begin
    ch := text[i];
    if ch in ['0'..'9', 'A'..'Z'] then
    begin
      if (run <> '') and (wasDigit <> (ch in ['0'..'9'])) and not Add then exit;
      wasDigit := ch in ['0'..'9'];
      run := run + ch;
    end
    else if ch in ['/', '-', ' ', ','] then
    begin
      if not Add then exit;
    end
    else
      exit;
  end;
  if not Add or (n < 2) then exit;
  DecodeDate(ClockNow(), nowY, nowM, nowD);
  year := nowY;
  day := 1;
  numeric := True;
  for i := 0 to n - 1 do
    if (Length(part[i]) > 4) and (part[i][1] in ['0'..'9']) then exit
    else if not (part[i][1] in ['0'..'9']) then numeric := False;
  a := StrToIntDef(part[0], -1);
  b := StrToIntDef(part[1], -1);
  c := -1;
  if n = 3 then c := StrToIntDef(part[2], -1);
  if numeric then
  begin
    { numbers alone are not set apart by blanks }
    if (Pos('/', text) = 0) and (Pos('-', text) = 0) then exit;
    if (n = 3) and (Length(part[0]) = 4) then begin year := a; month := b; day := c; end
    else if n = 3 then begin month := a; day := b; year := Short(c); end
    else if Length(part[1]) = 4 then begin month := a; year := b; end
    else begin month := a; day := b; end;
  end
  else if a >= 0 then
  begin
    { 15 Mar 2024 }
    month := MonthNamed(part[1]);
    day := a;
    if n = 3 then
    begin
      if c < 0 then exit;
      year := Short(c);
    end;
  end
  else
  begin
    { March 15, 2024; Mar 15; Mar 2024 }
    month := MonthNamed(part[0]);
    if b < 0 then exit;
    if (n = 2) and ((b > 31) or (Length(part[1]) = 4)) then year := Short(b)
    else begin day := b; if n = 3 then begin if c < 0 then exit; year := Short(c); end; end;
  end;
  if (month < 1) or (day < 1) then exit;
  i := DateToSerial1900(year, month, day);
  if i <= 0 then exit;
  d := i - DateShift;
  Result := d >= 0;
end;

{ 14:30, 2:30:15.5 PM, 3 PM: the part of a day }
function ReadClock(t: string; out d: Double): Boolean;
var
  parts: TStringArray;
  h, m: Integer;
  sec: Double;
  half: Integer;           { 0 none, 1 AM, 2 PM }
begin
  Result := False;
  d := 0;
  half := 0;
  if (Length(t) > 2) and (t[Length(t)] = 'M') and (t[Length(t) - 1] in ['A', 'P']) then
  begin
    if t[Length(t) - 1] = 'A' then half := 1 else half := 2;
    t := Trim(Copy(t, 1, Length(t) - 2));
  end;
  parts := t.Split([':']);
  if (Length(parts) > 3) or ((Length(parts) < 2) and (half = 0)) then exit;
  m := 0;
  sec := 0;
  h := StrToIntDef(parts[0], -1);
  if Length(parts) > 1 then m := StrToIntDef(parts[1], -1);
  if (Length(parts) > 2) and not IsNumberLiteral(parts[2], sec) then exit;
  if (h < 0) or (h > 9999) or (m < 0) or (m > 59) or (sec < 0) or (sec >= 60) then exit;
  if half > 0 then
  begin
    if (h < 1) or (h > 12) then exit;
    h := h mod 12;
    if half = 2 then Inc(h, 12);
  end;
  d := (h * 3600 + m * 60 + sec) / 86400;
  Result := True;
end;

function TextValue(const text: string; out d: Double): Boolean;
var
  t: string;
  p, i: Integer;
  day, clock: Double;
begin
  t := UpperCase(Trim(text));
  d := 0;
  if (t = '') or (Length(t) > 40) then exit(False);
  if ReadAmount(t, d) then exit(True);
  if ReadClock(t, d) then exit(True);
  if ReadDay(t, d) then exit(True);
  { a day and a time: the time is the part with the colon, and an AM or PM after it }
  p := Pos(':', t);
  if p = 0 then exit(False);
  i := p;
  while (i > 1) and (t[i - 1] in ['0'..'9']) do Dec(i);
  if (i < 3) or not (t[i - 1] in [' ', 'T']) then exit(False);
  Result := ReadDay(Trim(Copy(t, 1, i - 2)), day) and ReadClock(Trim(Copy(t, i, MaxInt)), clock);
  if Result then d := day + clock;
end;

{ the date formats: DD-MMM-YY, DD-MMM, MMM-YY, MM/DD/YY, MM/DD }
function ParseDate(const text: string; out serial: Integer): Boolean;
var
  t: string;
  parts: TStringArray;
  d, m, y, cy, cm, cd: Integer;
  nowD: Word;
  yy, mm, dd: Word;
begin
  Result := False;
  t := UpperCase(Trim(text));
  DecodeDate(ClockNow(), yy, mm, dd);
  cy := yy;                                      { a missing year is this year }
  if Pos('/', t) > 0 then
  begin
    parts := t.Split(['/']);
    if (Length(parts) < 2) or (Length(parts) > 3) then exit;
    if not (Digits(parts[0], m) and Digits(parts[1], d)) then exit;
    if Length(parts) = 3 then
    begin
      if not Digits(parts[2], y) then exit;
    end
    else
      y := cy;
  end
  else
  begin
    parts := t.Split(['-']);
    { 2026-03-01, as dates are written here }
    if (Length(parts) = 3) and (Length(parts[0]) = 4) and Digits(parts[0], y) and Digits(parts[1], m) and Digits(parts[2], d) then
    else
    if Length(parts) = 3 then
    begin
      if not (Digits(parts[0], d) and Digits(parts[2], y)) then exit;
      m := MonthOf(parts[1]);
    end
    else if Length(parts) = 2 then
    begin
      if Digits(parts[0], d) then
      begin
        m := MonthOf(parts[1]);
        y := cy;
      end
      else
      begin
        m := MonthOf(parts[0]);
        d := 1;
        if not Digits(parts[1], y) then exit;
      end;
    end
    else
      exit;
  end;
  if m = 0 then exit;
  if y < 100 then y := y + 1900;
  serial := DateToSerial(y, m, d);
  Result := serial > 0;
end;

function ParseTime(const text: string; out fraction: Double): Boolean;
var
  t, ap: string;
  parts: TStringArray;
  h, mi, se, p: Integer;
begin
  Result := False;
  t := UpperCase(Trim(text));
  ap := '';
  if (Length(t) > 2) and (Copy(t, Length(t) - 1, 2) = 'AM') then ap := 'AM'
  else if (Length(t) > 2) and (Copy(t, Length(t) - 1, 2) = 'PM') then ap := 'PM';
  if ap <> '' then t := Trim(Copy(t, 1, Length(t) - 2));
  parts := t.Split([':']);
  if (Length(parts) < 2) or (Length(parts) > 3) then exit;
  if not (Digits(parts[0], h) and Digits(parts[1], mi)) then exit;
  se := 0;
  if (Length(parts) = 3) and not Digits(parts[2], se) then exit;
  if (mi > 59) or (se > 59) then exit;
  if ap <> '' then
  begin
    if (h < 1) or (h > 12) then exit;
    if h = 12 then h := 0;
    if ap = 'PM' then Inc(h, 12);
  end;
  if h > 23 then exit;
  p := h * 3600 + mi * 60 + se;
  fraction := p / 86400;
  Result := True;
end;

{ ------------------------------------------------------------------ functions }

{ @DATE(year, month, day): the year is counted from 1900 (0..199) }
function FnDate(const a: TNodeArray; s: TCellSource): TValue;
var
  y, m, d: Double;
  bad: TValue;
  n: Integer;
begin
  if not ArgNumber(a[0], s, y, bad) then exit(bad);
  if not ArgNumber(a[1], s, m, bad) then exit(bad);
  if not ArgNumber(a[2], s, d, bad) then exit(bad);
  y := Trunc(y); m := Trunc(m); d := Trunc(d);
  if FormulaDialect = fdOpen then
  begin
    { as Excel and LibreOffice: the year in full (a small one counts from 1900), and months and days run on into the next }
    if (y < 0) or (y > 9999) or (Abs(m) > 120000) or (Abs(d) > 3650000) then exit(ErrValue);
    if y < 1900 then y := y + 1900;
    n := Trunc(y) * 12 + Trunc(m) - 1;
    if n < 0 then exit(ErrValue);
    n := DateToSerial1900(n div 12, n mod 12 + 1, 1);
    if n = 0 then exit(ErrValue);
    d := n + d - 1 - DateShift;
    if (d < 0) or ((d = 0) and (DateShift = 0)) then exit(ErrValue);
    exit(NumValue(d));
  end;
  if (y < 0) or (y > 199) or (m < 1) or (m > 12) or (d < 1) or (d > 31) then exit(ErrValue);
  n := DateToSerial(Trunc(y) + 1900, Trunc(m), Trunc(d));
  if n = 0 then exit(ErrValue);
  Result := NumValue(n);
end;

function DatePart(const a: TNodeArray; s: TCellSource; which: Integer): TValue;
var
  x: Double;
  bad: TValue;
  y, m, d: Integer;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  { day 0 is Excel's "0 January 1900" }
  if (Trunc(x) = 0) and (x >= 0) and (FormulaDialect = fdOpen) and (DateShift = 0) then begin y := 1900; m := 1; d := 0; end
  else if not SerialToDate(Trunc(x), y, m, d) then exit(ErrValue);
  case which of
    1: Result := NumValue(d);
    2: Result := NumValue(m);
  else
    { a Lotus formula counts the years from 1900 }
    if FormulaDialect = fdOpen then Result := NumValue(y) else Result := NumValue(y - 1900);
  end;
end;

function FnDay(const a: TNodeArray; s: TCellSource): TValue; begin Result := DatePart(a, s, 1); end;
function FnMonth(const a: TNodeArray; s: TCellSource): TValue; begin Result := DatePart(a, s, 2); end;
function FnYear(const a: TNodeArray; s: TCellSource): TValue; begin Result := DatePart(a, s, 3); end;

function FnNow(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := NumValue(ClockNow() - DateShift);
end;

function FnTime(const a: TNodeArray; s: TCellSource): TValue;
var
  h, m, sec: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, h, bad) then exit(bad);
  if not ArgNumber(a[1], s, m, bad) then exit(bad);
  if not ArgNumber(a[2], s, sec, bad) then exit(bad);
  h := Trunc(h); m := Trunc(m); sec := Trunc(sec);
  if FormulaDialect = fdOpen then
  begin
    { Excel carries what is over into the next part, and drops whole days }
    if (Abs(h) > 32767) or (Abs(m) > 32767) or (Abs(sec) > 32767) then exit(ErrValueOf(ecNum));
    sec := h * 3600 + m * 60 + sec;
    if sec < 0 then exit(ErrValueOf(ecNum));
    exit(NumValue(Frac(sec / 86400)));
  end;
  if (h < 0) or (h > 23) or (m < 0) or (m > 59) or (sec < 0) or (sec > 59) then exit(ErrValue);
  Result := NumValue((h * 3600 + m * 60 + sec) / 86400);
end;

function TimePart(const a: TNodeArray; s: TCellSource; which: Integer): TValue;
var
  x: Double;
  bad: TValue;
  secs: Integer;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if x < 0 then exit(ErrValue);
  secs := Round(Frac(x) * 86400) mod 86400;
  case which of
    1: Result := NumValue(secs div 3600);
    2: Result := NumValue((secs div 60) mod 60);
  else
    Result := NumValue(secs mod 60);
  end;
end;

function FnHour(const a: TNodeArray; s: TCellSource): TValue; begin Result := TimePart(a, s, 1); end;
function FnMinute(const a: TNodeArray; s: TCellSource): TValue; begin Result := TimePart(a, s, 2); end;
function FnSecond(const a: TNodeArray; s: TCellSource): TValue; begin Result := TimePart(a, s, 3); end;

function FnDateValue(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  bad: TValue;
  n, p: Integer;
  f: Double;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ParseDate(t, n) then
  begin
    { a date with a time after it: the date counts }
    p := Pos(' ', Trim(t));
    if (p = 0) or not ParseTime(Copy(Trim(t), p + 1, MaxInt), f) or not ParseDate(Copy(Trim(t), 1, p - 1), n) then
      exit(ErrValue);
  end;
  Result := NumValue(n);
end;

function FnTimeValue(const a: TNodeArray; s: TCellSource): TValue;
var
  t: string;
  bad: TValue;
  f: Double;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  if not ParseTime(t, f) then exit(ErrValue);
  Result := NumValue(f);
end;

initialization
  ClockNow := @SystemClock;
  ReadTextNumber := @TextValue;
  RegisterFunc('DATE', 3, 3, 54, False, @FnDate);
  RegisterFunc('NOW', 0, 0, 55, False, @FnNow);
  RegisterFunc('DAY', 1, 1, 60, False, @FnDay);
  RegisterFunc('MONTH', 1, 1, 61, False, @FnMonth);
  RegisterFunc('YEAR', 1, 1, 62, False, @FnYear);
  RegisterFunc('TIME', 3, 3, 64, False, @FnTime);
  RegisterFunc('HOUR', 1, 1, 65, False, @FnHour);
  RegisterFunc('MINUTE', 1, 1, 66, False, @FnMinute);
  RegisterFunc('SECOND', 1, 1, 67, False, @FnSecond);
  RegisterFunc('DATEVALUE', 1, 1, 77, False, @FnDateValue);
  RegisterFunc('TIMEVALUE', 1, 1, 78, False, @FnTimeValue);
end.
