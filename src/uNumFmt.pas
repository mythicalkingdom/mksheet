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

{ Number format codes as spreadsheets write them:  0.00   #,##0   0%   0.00E+00   "Total: "0
  yyyy-mm-dd   hh:mm:ss   h:mm AM/PM   General   and up to four sections (positive;negative;zero;text).
  The code is the format; this unit shows a number the way a code says. }
unit uNumFmt;
{$mode objfpc}{$H+}

interface

{ the text of a number; color gets the name from a [Red] style tag ('' if none) }
function FormatByCode(value: Double; const code: string; out color: string): string;
{ the text of a text cell under the code (its 4th section, @ stands for the text) }
function FormatTextByCode(const text, code: string): string;
{ the code with one decimal place more (delta 1) or fewer (-1), in every section that shows digits; a code without digits
  (text, dates) comes back as it is }
function ChangeDecimals(const code: string; delta: Integer): string;
{ does the code show a date or a time }
function IsDateCode(const code: string): Boolean;
{ the default text of a number (General) }
function GeneralText(value: Double): string;
{ the code as an OpenDocument number style element (the first section only); '' for General }
function CodeToOdfXml(const styleName, code: string): string;

implementation

uses SysUtils, Math, uDates;

type
  TTokKind = (tkLit, tkDigit, tkPoint, tkComma, tkPercent, tkExp, tkDate, tkText);
  TTok = record
    Kind: TTokKind;
    S: string;           { literal text; for tkDigit the placeholder; for tkDate the letters (yyyy, mm ...) }
    Plus: Boolean;       { tkExp: E+ }
  end;
  TToks = array of TTok;

const
  MonthLong: array[1..12] of string = ('January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
    'September', 'October', 'November', 'December');
  DayLong: array[0..6] of string = ('Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday');

function LC(c: Char): Char;
begin
  if c in ['A'..'Z'] then Result := Chr(Ord(c) + 32) else Result := c;
end;

function GeneralText(value: Double): string;
var
  a: Double;
begin
  a := Abs(value);
  if (a <> 0) and ((a >= 1E11) or (a < 1E-9)) then
    Result := FloatToStrF(value, ffExponent, 6, 2, DefaultFormatSettings)
  else
  begin
    Result := FloatToStrF(value, ffGeneral, 10, 0, DefaultFormatSettings);
    if Pos('E', Result) > 0 then Result := FloatToStrF(value, ffFixed, 15, 10, DefaultFormatSettings);
  end;
end;

{ the sections, split at ; outside quotes and brackets }
function Sections(const code: string): TStringArray;
var
  i, n: Integer;
  q: Boolean;
  br: Integer;
  cur: string;
begin
  SetLength(Result, 0);
  q := False;
  br := 0;
  cur := '';
  i := 1;
  while i <= Length(code) do
  begin
    if q then
    begin
      if code[i] = '"' then q := False;
      cur := cur + code[i];
    end
    else if code[i] = '"' then begin q := True; cur := cur + code[i]; end
    else if code[i] = '\' then begin cur := cur + code[i]; Inc(i); if i <= Length(code) then cur := cur + code[i]; end
    else if code[i] = '[' then begin Inc(br); cur := cur + code[i]; end
    else if code[i] = ']' then begin Dec(br); cur := cur + code[i]; end
    else if (code[i] = ';') and (br = 0) then
    begin
      n := Length(Result);
      SetLength(Result, n + 1);
      Result[n] := cur;
      cur := '';
    end
    else
      cur := cur + code[i];
    Inc(i);
  end;
  n := Length(Result);
  SetLength(Result, n + 1);
  Result[n] := cur;
end;

procedure AddTok(var t: TToks; k: TTokKind; const s: string; plus: Boolean = False);
var
  n: Integer;
begin
  n := Length(t);
  SetLength(t, n + 1);
  t[n].Kind := k;
  t[n].S := s;
  t[n].Plus := plus;
end;

{ the tokens of one section; color from [Red] etc. }
function Tokenize(const sec: string; var color: string): TToks;
var
  i, j: Integer;
  ch, low: Char;
  w: string;
begin
  SetLength(Result, 0);
  i := 1;
  while i <= Length(sec) do
  begin
    ch := sec[i];
    case ch of
      '"':
        begin
          j := i + 1;
          w := '';
          while (j <= Length(sec)) and (sec[j] <> '"') do begin w := w + sec[j]; Inc(j); end;
          AddTok(Result, tkLit, w);
          i := j;
        end;
      '\':
        begin
          Inc(i);
          if i <= Length(sec) then AddTok(Result, tkLit, sec[i]);
        end;
      '_':
        begin
          Inc(i);
          AddTok(Result, tkLit, ' ');
        end;
      '*':
        Inc(i);
      '[':
        begin
          j := i + 1;
          w := '';
          while (j <= Length(sec)) and (sec[j] <> ']') do begin w := w + sec[j]; Inc(j); end;
          if (w <> '') and (w[1] = '$') then
          begin
            { [$EUR-407]: the currency symbol is what stands before the dash }
            w := Copy(w, 2, MaxInt);
            if Pos('-', w) > 0 then w := Copy(w, 1, Pos('-', w) - 1);
            AddTok(Result, tkLit, w);
          end
          else if (w <> '') and (w = StringOfChar(w[1], Length(w))) and (LowerCase(w)[1] in ['h', 'm', 's']) then
            AddTok(Result, tkDate, '[' + LowerCase(w))      { [h] [mm] [s]: elapsed time }
          else if (w <> '') and (UpCase(w[1]) in ['A'..'Z']) then
            color := w;                                     { ([<10] and its like are read by SectionCondition) }
          i := j;
        end;
      '0', '#', '?': AddTok(Result, tkDigit, ch);
      '.': AddTok(Result, tkPoint, '.');
      ',': AddTok(Result, tkComma, ',');
      '%': AddTok(Result, tkPercent, '%');
      '@': AddTok(Result, tkText, '@');
      'E', 'e':
        if (i < Length(sec)) and (sec[i + 1] in ['+', '-']) then
        begin
          AddTok(Result, tkExp, 'E', sec[i + 1] = '+');
          Inc(i);
        end
        else
          AddTok(Result, tkLit, ch);
      'y', 'Y', 'm', 'M', 'd', 'D', 'h', 'H', 's', 'S':
        begin
          low := LC(ch);
          j := i;
          while (j <= Length(sec)) and (LC(sec[j]) = low) do Inc(j);
          AddTok(Result, tkDate, StringOfChar(low, j - i));
          i := j - 1;
        end;
      'A', 'a':
        begin
          if SameText(Copy(sec, i, 5), 'AM/PM') then begin AddTok(Result, tkDate, 'ampm'); Inc(i, 4); end
          else if SameText(Copy(sec, i, 3), 'A/P') then begin AddTok(Result, tkDate, 'ap' + sec[i] + sec[i + 2]); Inc(i, 2); end
          else AddTok(Result, tkLit, ch);
        end;
    else
      AddTok(Result, tkLit, ch);
    end;
    Inc(i);
  end;
end;

function HasKind(const t: TToks; k: TTokKind): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to High(t) do if t[i].Kind = k then exit(True);
end;

function IsDateCode(const code: string): Boolean;
var
  sec: TStringArray;
  t: TToks;
  c: string;
begin
  sec := Sections(code);
  c := '';
  t := Tokenize(sec[0], c);
  Result := HasKind(t, tkDate);
end;

{ round x to 15 significant digits first, so that 2.675 * 100 is 267.5 }
function Clean(x: Double): Double;
begin
  Result := StrToFloat(FloatToStrF(x, ffGeneral, 15, 0, DefaultFormatSettings), DefaultFormatSettings);
end;

function DigitsAfterRound(a: Double; dec: Integer; out intPart, fracPart: string): Boolean;
var
  scale, y: Double;
  s: string;
begin
  scale := IntPower(10, dec);
  y := Int(Clean(a * scale) + 0.5);
  s := FloatToStrF(y, ffFixed, 30, 0, DefaultFormatSettings);
  while Length(s) <= dec do s := '0' + s;
  intPart := Copy(s, 1, Length(s) - dec);
  fracPart := Copy(s, Length(s) - dec + 1, dec);
  Result := True;
end;

function RenderNumber(const t: TToks; v: Double; negativeSign: Boolean): string;
var
  i, intPh, decPh, expPh, scaleCommas, pct, firstDigit, lastDigit: Integer;
  seenPoint, thousands, hasExp, plus: Boolean;
  a, m: Double;
  e: Integer;
  ip, fp, ex, num, ipat, dpat, out_: string;
  k: Integer;
  inExp: Boolean;
  step, n, idx: Integer;
  ch: Char;
  slot, dec_: array of string;
  lastInt: Integer;
begin
  intPh := 0; decPh := 0; expPh := 0; pct := 0; scaleCommas := 0;
  seenPoint := False; thousands := False; hasExp := False; plus := False; inExp := False;
  firstDigit := -1; lastDigit := -1; lastInt := -1;
  ipat := ''; dpat := '';
  for i := 0 to High(t) do
    case t[i].Kind of
      tkDigit:
        begin
          if firstDigit < 0 then firstDigit := i;
          lastDigit := i;
          if not inExp and not seenPoint then lastInt := i;
          if inExp then Inc(expPh)
          else if seenPoint then begin Inc(decPh); dpat := dpat + t[i].S; end
          else begin Inc(intPh); ipat := ipat + t[i].S; end;
        end;
      tkPoint: if not hasExp then seenPoint := True;
      tkComma:
        if (firstDigit >= 0) and not seenPoint then
        begin
          { between digit placeholders: thousands separator; after the last one: a factor of 1000 }
          k := i + 1;
          while (k <= High(t)) and (t[k].Kind = tkComma) do Inc(k);
          if (k <= High(t)) and (t[k].Kind = tkDigit) then thousands := True
          else if (firstDigit >= 0) then Inc(scaleCommas);
        end
        else if seenPoint and (i > lastDigit) and (lastDigit >= 0) then Inc(scaleCommas);
      tkPercent: Inc(pct);
      tkExp: begin hasExp := True; plus := t[i].Plus; inExp := True; end;
    end;
  a := Abs(v) * IntPower(100, pct) / IntPower(1000, scaleCommas);
  ex := '';
  if hasExp then
  begin
    e := 0;
    if a <> 0 then
    begin
      { with several digits before the point the exponent goes in steps of that many (##0.0E+0: thousands) }
      step := Max(intPh, 1);
      e := Floor(Log10(a) / step) * step;
      m := a / IntPower(10, e);
      { rounding may carry into the next step }
      if Clean(m) >= IntPower(10, step) - 0.5 / IntPower(10, decPh) then Inc(e, step);
    end;
    a := a / IntPower(10, e);
    if e < 0 then ex := '-' else if plus then ex := '+' else ex := '';
    ex := ex + Format('%.*d', [Max(expPh, 1), Abs(e)]);
    if a = 0 then ipat := StringOfChar('0', intPh);
  end;
  DigitsAfterRound(a, decPh, ip, fp);
  if (ip = '0') then ip := '';
  { nothing but zeros left: no minus sign }
  if (ip = '') and (fp = StringOfChar('0', Length(fp))) then negativeSign := False;
  if (ip = '') and (intPh = 0) and (decPh = 0) and (firstDigit >= 0) then ip := '0';
  { each placeholder before the point takes one digit, from the right; the leftmost takes all that are left }
  SetLength(slot, Length(t));
  k := Length(ip);
  n := 0;                                   { digits placed, for the thousands separators }
  idx := intPh - 1;
  for i := High(t) downto 0 do
  begin
    slot[i] := '';
    if (t[i].Kind <> tkDigit) or (i > lastInt) then continue;
    repeat
      if k > 0 then begin ch := ip[k]; Dec(k); end
      else if ipat[idx + 1] = '0' then ch := '0'
      else if ipat[idx + 1] = '?' then ch := ' '
      else break;
      if thousands and (n > 0) and (n mod 3 = 0) and (ch <> ' ') then slot[i] := ',' + slot[i];
      slot[i] := ch + slot[i];
      if ch <> ' ' then Inc(n);
    until (idx > 0) or (k = 0);
    Dec(idx);
  end;
  { decimals: # drops trailing zeros, ? makes them spaces }
  SetLength(dec_, Length(fp));
  for i := 0 to High(dec_) do dec_[i] := fp[i + 1];
  for i := Length(fp) downto 1 do
    if (i <= Length(dpat)) and (fp[i] = '0') and (dpat[i] <> '0') then
    begin
      if dpat[i] = '#' then dec_[i - 1] := '' else dec_[i - 1] := ' ';
    end
    else break;
  out_ := '';
  idx := 0;
  inExp := False;
  for i := 0 to High(t) do
    case t[i].Kind of
      tkLit: out_ := out_ + t[i].S;
      tkPercent: out_ := out_ + '%';
      tkDigit:
        if inExp then
        else if (i <= lastInt) then out_ := out_ + slot[i]
        else if idx < Length(dec_) then begin out_ := out_ + dec_[idx]; Inc(idx); end;
      tkPoint:
        begin
          { a point with no placeholder before it shows the whole part first }
          if (intPh = 0) and (firstDigit >= 0) then out_ := out_ + ip;
          out_ := out_ + '.';
        end;
      tkExp: begin out_ := out_ + 'E' + ex; inExp := True; end;
    end;
  if negativeSign then out_ := '-' + out_;
  Result := out_;
end;

function IsMinuteAt(const t: TToks; i: Integer): Boolean; forward;

function RenderDate(const t: TToks; v: Double): string;
var
  y, mo, d, h, mi, s: Word;
  i, places, dow: Integer;
  k: Int64;
  twelve: Boolean;
  tk, frac: string;
  unitsPerDay, total, day, elapsed, rest, scale: Int64;
begin
  if v < 0 then exit('#VALUE!');
  if v >= 2958466 - DateShift then exit('#VALUE!');
  { rounded to the last place the code shows }
  places := 0;
  for i := 0 to High(t) - 1 do
    if (t[i].Kind = tkDate) and ((t[i].S[1] = 's') or (Copy(t[i].S, 1, 2) = '[s')) and (t[i + 1].Kind = tkPoint) then
    begin
      k := i + 2;
      while (k <= High(t)) and (t[k].Kind = tkDigit) and (t[k].S = '0') and (places < 3) do begin Inc(places); Inc(k); end;
    end;
  scale := 1;
  for i := 1 to places do scale := scale * 10;
  unitsPerDay := 86400 * scale;
  total := Trunc(Int(Clean(v * unitsPerDay) + 0.5));
  day := total div unitsPerDay;
  rest := total mod unitsPerDay;
  { (elapsed time is told from the number as it is) }
  elapsed := day;
  day := day + DateShift;
  { the days before March 1900 are those of a calendar that had a 29 February 1900 }
  if day = 0 then begin y := 1900; mo := 1; d := 0; end
  else if day = 60 then begin y := 1900; mo := 2; d := 29; end
  else if day < 60 then DecodeDate(day + 1, y, mo, d)
  else DecodeDate(day, y, mo, d);
  dow := (day + 6) mod 7;
  frac := IntToStr(rest mod scale);
  while Length(frac) < places do frac := '0' + frac;
  rest := rest div scale;
  h := rest div 3600;
  mi := rest div 60 mod 60;
  s := rest mod 60;
  twelve := False;
  for i := 0 to High(t) do
    if (t[i].Kind = tkDate) and ((t[i].S = 'ampm') or (Copy(t[i].S, 1, 2) = 'ap')) then twelve := True;
  Result := '';
  i := 0;
  while i <= High(t) do
  begin
    case t[i].Kind of
      tkLit, tkComma, tkPercent, tkDigit: Result := Result + t[i].S;
      tkPoint:
        begin
          Result := Result + '.';
          { .000 after the seconds }
          if (places > 0) and (i > 0) and (t[i - 1].Kind = tkDate) and (Pos('s', t[i - 1].S) > 0) then
          begin
            Result := Result + frac;
            Inc(i, places);
          end;
        end;
      tkDate:
        begin
          tk := t[i].S;
          if tk[1] = '[' then
          begin
            if tk[2] = 'h' then k := elapsed * 24 + h
            else if tk[2] = 'm' then k := elapsed * 1440 + h * 60 + mi
            else k := elapsed * 86400 + h * 3600 + mi * 60 + s;
            Result := Result + Format('%.*d', [Length(tk) - 1, k]);
          end
          else if tk[1] = 'y' then
          begin
            if Length(tk) <= 2 then Result := Result + Format('%.2d', [y mod 100]) else Result := Result + Format('%.4d', [y]);
          end
          else if tk[1] = 'm' then
          begin
            { minute when it follows an hour or precedes seconds }
            if IsMinuteAt(t, i) then
            begin
              if Length(tk) = 1 then Result := Result + IntToStr(mi) else Result := Result + Format('%.2d', [mi]);
            end
            else
              case Length(tk) of
                1: Result := Result + IntToStr(mo);
                2: Result := Result + Format('%.2d', [mo]);
                3: Result := Result + Copy(MonthLong[mo], 1, 3);
                4: Result := Result + MonthLong[mo];
              else
                Result := Result + Copy(MonthLong[mo], 1, 1);
              end;
          end
          else if tk[1] = 'd' then
            case Length(tk) of
              1: Result := Result + IntToStr(d);
              2: Result := Result + Format('%.2d', [d]);
              3: Result := Result + Copy(DayLong[dow], 1, 3);
            else
              Result := Result + DayLong[dow];
            end
          else if tk[1] = 'h' then
          begin
            k := h;
            if twelve then begin k := h mod 12; if k = 0 then k := 12; end;
            if Length(tk) = 1 then Result := Result + IntToStr(k) else Result := Result + Format('%.2d', [k]);
          end
          else if tk[1] = 's' then
          begin
            if Length(tk) = 1 then Result := Result + IntToStr(s) else Result := Result + Format('%.2d', [s]);
          end
          else if tk = 'ampm' then
          begin
            if h < 12 then Result := Result + 'AM' else Result := Result + 'PM';
          end
          else if Copy(tk, 1, 2) = 'ap' then
            { a/p is shown in the case it is written in }
            if h < 12 then Result := Result + tk[3] else Result := Result + tk[4];
        end;
    end;
    Inc(i);
  end;
end;

{ [<10], [>=100] ... at the start of a section }
function SectionCondition(const sec: string; out op: string; out bound: Double): Boolean;
var
  i, j: Integer;
  w: string;
begin
  Result := False;
  op := '';
  bound := 0;
  i := 1;
  while i <= Length(sec) do
  begin
    if sec[i] = '"' then
      repeat Inc(i) until (i > Length(sec)) or (sec[i] = '"')
    else if sec[i] = '\' then Inc(i)
    else if sec[i] = '[' then
    begin
      j := i + 1;
      while (j <= Length(sec)) and (sec[j] <> ']') do Inc(j);
      w := Copy(sec, i + 1, j - i - 1);
      if (w <> '') and (w[1] in ['<', '>', '=']) then
      begin
        op := w[1];
        Delete(w, 1, 1);
        if (w <> '') and (w[1] in ['=', '>']) then begin op := op + w[1]; Delete(w, 1, 1); end;
        exit(TryStrToFloat(w, bound, DefaultFormatSettings));
      end;
      i := j;
    end;
    Inc(i);
  end;
end;

function Holds(v: Double; const op: string; bound: Double): Boolean;
begin
  case op of
    '<': Result := v < bound;
    '<=': Result := v <= bound;
    '>': Result := v > bound;
    '>=': Result := v >= bound;
    '=': Result := v = bound;
    '<>': Result := v <> bound;
  else
    Result := False;
  end;
end;

{ # ?/?   # ??/??   ?/8 : slash is where the "/" stands }
function RenderFraction(const t: TToks; slash: Integer; v: Double): string;
var
  i, numFrom, denWidth, numWidth, bestD, maxD, fixedD: Integer;
  a, whole, frac, bestN, x, an, p0, p1, p2, q0, q1, q2: Double;
  hasWhole: Boolean;
  lead, between_, tail, num, den, ip: string;
begin
  { the numerator is the run of placeholders before the /; placeholders further left take the whole part }
  i := slash - 1;
  while (i >= 0) and (t[i].Kind = tkDigit) do Dec(i);
  numFrom := i + 1;
  numWidth := slash - numFrom;
  hasWhole := False;
  for i := 0 to numFrom - 1 do if t[i].Kind = tkDigit then hasWhole := True;
  den := '';
  i := slash + 1;
  while (i <= High(t)) and ((t[i].Kind = tkDigit) or ((t[i].Kind = tkLit) and (Length(t[i].S) = 1) and (t[i].S[1] in ['0'..'9']))) do
  begin
    den := den + t[i].S;
    Inc(i);
  end;
  tail := '';
  while i <= High(t) do begin if t[i].Kind in [tkLit, tkDigit] then tail := tail + t[i].S; Inc(i); end;
  denWidth := Length(den);
  fixedD := 0;
  if (den <> '') and (den[1] in ['1'..'9']) then fixedD := StrToIntDef(den, 0);
  a := Abs(v);
  whole := 0;
  if hasWhole then whole := Int(a);
  frac := a - whole;
  if fixedD > 0 then begin bestD := fixedD; bestN := Int(Clean(frac * fixedD) + 0.5); end
  else
  begin
    maxD := 9;
    if denWidth = 2 then maxD := 99 else if denWidth = 3 then maxD := 999 else if denWidth >= 4 then maxD := 9999;
    { the closest step of the continued fraction whose denominator still fits, as Excel takes it }
    x := frac;
    p0 := 0; q0 := 1; p1 := 1; q1 := 0;
    bestN := 0; bestD := 1;
    repeat
      an := Int(x);
      p2 := an * p1 + p0;
      q2 := an * q1 + q0;
      if q2 > maxD then break;
      bestN := p2; bestD := Round(q2);
      p0 := p1; q0 := q1; p1 := p2; q1 := q2;
      x := x - an;
      if (x < 1e-12) or (Abs(frac - p2 / q2) < 1e-12) then break;
      x := 1 / x;
    until False;
  end;
  if hasWhole and (bestN >= bestD) then begin whole := whole + 1; bestN := 0; end;
  lead := '';
  between_ := '';
  for i := 0 to numFrom - 1 do
    if t[i].Kind <> tkDigit then
      if hasWhole and (between_ = '') and (i = numFrom - 1) and (t[i].Kind = tkLit) then between_ := t[i].S
      else lead := lead + t[i].S;
  ip := '';
  if hasWhole and ((whole <> 0) or (bestN = 0)) then ip := FloatToStrF(whole, ffFixed, 30, 0, DefaultFormatSettings);
  num := FloatToStrF(bestN, ffFixed, 30, 0, DefaultFormatSettings);
  while Length(num) < numWidth do num := ' ' + num;
  den := IntToStr(bestD);
  while (fixedD = 0) and (Length(den) < denWidth) do den := den + ' ';
  if hasWhole and (bestN = 0) then
    Result := lead + ip + between_ + StringOfChar(' ', Length(num) + 1 + Length(den)) + tail
  else
    Result := lead + ip + between_ + num + '/' + den + tail;
  if (v < 0) and ((whole <> 0) or (bestN <> 0) or hasWhole) then Result := '-' + Result;
end;

function FormatByCode(value: Double; const code: string; out color: string): string;
var
  sec: TStringArray;
  idx, i, slash: Integer;
  t: TToks;
  neg, zero, has1, has2, minus: Boolean;
  op1, op2, op: string;
  b1, b2, bound: Double;
begin
  color := '';
  if (code = '') or SameText(code, 'General') then exit(GeneralText(value));
  if Pos('[$-F800]', UpperCase(code)) > 0 then exit(FormatByCode(value, 'dddd, mmmm d, yyyy', color));
  if Pos('[$-F400]', UpperCase(code)) > 0 then exit(FormatByCode(value, 'h:mm:ss AM/PM', color));
  sec := Sections(code);
  neg := value < 0;
  zero := value = 0;
  idx := 0;
  has1 := SectionCondition(sec[0], op1, b1);
  has2 := (Length(sec) >= 2) and SectionCondition(sec[1], op2, b2);
  if has1 or has2 then
  begin
    if not has1 then begin op1 := '>'; b1 := 0; end;
    if Holds(value, op1, b1) then idx := 0
    else if has2 and Holds(value, op2, b2) then idx := 1
    else if (Length(sec) = 2) and not has2 then idx := 1
    else if Length(sec) >= 3 then idx := 2
    else exit(GeneralText(value));
    { the minus sign is left out where the condition lets only negative numbers in }
    op := ''; bound := 0;
    if idx = 0 then begin op := op1; bound := b1; end
    else if (idx = 1) and has2 then begin op := op2; bound := b2; end;
    minus := neg and not (((op = '<') or ((idx = 1) and (op = '<='))) and (bound <= 0));
    { a second section after one for the positive numbers is the negative section }
    if (idx = 1) and not has2 and ((op1 = '>') or (op1 = '>=')) and (b1 <= 0) then minus := False;
  end
  else
  begin
    if neg and (Length(sec) >= 2) then idx := 1;
    if zero and (Length(sec) >= 3) then idx := 2;
    minus := neg and (idx = 0);
  end;
  t := Tokenize(sec[idx], color);
  if (Length(sec) = 1) and SameText(Trim(sec[0]), 'General') then exit(GeneralText(value));
  if HasKind(t, tkDate) then exit(RenderDate(t, value));
  if HasKind(t, tkText) and not HasKind(t, tkDigit) then exit(FormatTextByCode(GeneralText(value), sec[idx]));
  if SameText(sec[idx], 'General') or ((Length(t) = 1) and (t[0].Kind = tkLit) and SameText(t[0].S, 'General')) then
    exit(GeneralText(value));
  slash := -1;
  for i := 1 to High(t) - 1 do
    if (slash < 0) and (t[i].Kind = tkLit) and (t[i].S = '/') and (t[i - 1].Kind = tkDigit) then slash := i;
  if slash >= 0 then
  begin
    if minus then exit(RenderFraction(t, slash, value));
    exit(RenderFraction(t, slash, Abs(value)));
  end;
  Result := RenderNumber(t, value, minus);
end;

function XmlText(const s: string): string;
begin
  Result := StringReplace(StringReplace(StringReplace(s, '&', '&amp;', [rfReplaceAll]), '<', '&lt;', [rfReplaceAll]), '>', '&gt;', [rfReplaceAll]);
end;

function LongAttr(isLong: Boolean): string;
begin
  if isLong then Result := ' number:style="long"' else Result := '';
end;

{ is the m at this place a minute (after an hour, before seconds) rather than a month }
function IsMinuteAt(const t: TToks; i: Integer): Boolean;
var
  k: Integer;
  prevDate, nextDate: string;
begin
  prevDate := '';
  nextDate := '';
  for k := i - 1 downto 0 do if t[k].Kind = tkDate then begin prevDate := t[k].S; break; end;
  for k := i + 1 to High(t) do if t[k].Kind = tkDate then begin nextDate := t[k].S; break; end;
  Result := ((prevDate <> '') and ((prevDate[1] = 'h') or (Copy(prevDate, 1, 2) = '[h'))) or ((nextDate <> '') and (nextDate[1] = 's'));
end;

function CodeToOdfXml(const styleName, code: string): string;
var
  sec: TStringArray;
  t: TToks;
  col, body, lit, root, tk: string;
  i, intPh, decPh, minInt, expPh, mode, minDec: Integer;
  thousands, isDate, pct, hasExp, done: Boolean;

  procedure FlushLit;
  begin
    if lit <> '' then body := body + '<number:text>' + XmlText(lit) + '</number:text>';
    lit := '';
  end;

begin
  Result := '';
  if (code = '') or SameText(code, 'General') then exit;
  sec := Sections(code);
  col := '';
  t := Tokenize(sec[0], col);
  isDate := HasKind(t, tkDate);
  pct := HasKind(t, tkPercent);
  hasExp := HasKind(t, tkExp);
  intPh := 0; decPh := 0; minInt := 0; expPh := 0; minDec := 0;
  thousands := False;
  mode := 0;                          { 0 integer part, 1 decimals, 2 exponent }
  for i := 0 to High(t) do
    case t[i].Kind of
      tkDigit:
        case mode of
          0: begin Inc(intPh); if t[i].S = '0' then Inc(minInt); end;
          1: begin Inc(decPh); if t[i].S = '0' then Inc(minDec); end;
          2: Inc(expPh);
        end;
      tkPoint: if mode = 0 then mode := 1;
      tkExp: mode := 2;
      tkComma: if (mode = 0) and (i < High(t)) and (t[i + 1].Kind = tkDigit) then thousands := True;
    end;
  body := '';
  lit := '';
  done := False;
  for i := 0 to High(t) do
    case t[i].Kind of
      tkLit: lit := lit + t[i].S;
      tkComma, tkPoint: if isDate then lit := lit + t[i].S;
      tkPercent:
        begin
          FlushLit;
          body := body + '<number:text>%</number:text>';
        end;
      tkDigit, tkExp:
        if not done then
        begin
          FlushLit;
          done := True;
          if hasExp then
            body := body + '<number:scientific-number number:decimal-places="' + IntToStr(decPh) + '" number:min-decimal-places="' + IntToStr(minDec) + '" number:min-integer-digits="' +
              IntToStr(Max(minInt, 1)) + '" number:min-exponent-digits="' + IntToStr(Max(expPh, 1)) + '"/>'
          else
          begin
            body := body + '<number:number number:decimal-places="' + IntToStr(decPh) + '" number:min-decimal-places="' + IntToStr(minDec) + '" number:min-integer-digits="' + IntToStr(minInt) + '"';
            if thousands then body := body + ' number:grouping="true"';
            body := body + '/>';
          end;
        end;
      tkDate:
        begin
          FlushLit;
          tk := t[i].S;
          if tk[1] = '[' then Delete(tk, 1, 1);
          if tk[1] = 'y' then
            body := body + '<number:year' + LongAttr(Length(tk) > 2) + '/>'
          else if tk[1] = 'm' then
          begin
            if IsMinuteAt(t, i) then body := body + '<number:minutes' + LongAttr(Length(tk) = 2) + '/>'
            else if Length(tk) >= 3 then body := body + '<number:month number:textual="true"' + LongAttr(Length(tk) > 3) + '/>'
            else body := body + '<number:month' + LongAttr(Length(tk) = 2) + '/>';
          end
          else if tk[1] = 'd' then
          begin
            if Length(tk) >= 3 then body := body + '<number:day-of-week' + LongAttr(Length(tk) > 3) + '/>'
            else body := body + '<number:day' + LongAttr(Length(tk) = 2) + '/>';
          end
          else if tk[1] = 'h' then body := body + '<number:hours' + LongAttr(Length(tk) = 2) + '/>'
          else if tk[1] = 's' then body := body + '<number:seconds' + LongAttr(Length(tk) = 2) + '/>'
          else if (tk = 'ampm') or (Copy(tk, 1, 2) = 'ap') then body := body + '<number:am-pm/>';
        end;
    end;
  FlushLit;
  if isDate then root := 'date-style'
  else if pct then root := 'percentage-style'
  else root := 'number-style';
  Result := '<number:' + root + ' style:name="' + styleName + '">' + body + '</number:' + root + '>';
end;

function FormatTextByCode(const text, code: string): string;
var
  sec: TStringArray;
  t: TToks;
  c: string;
  i: Integer;
begin
  Result := text;
  if code = '' then exit;
  sec := Sections(code);
  if Length(sec) < 4 then
  begin
    { one text token in the first section (@) also applies }
    t := Tokenize(sec[0], c);
    if not HasKind(t, tkText) then exit;
  end
  else
    t := Tokenize(sec[3], c);
  Result := '';
  for i := 0 to High(t) do
    if t[i].Kind = tkText then Result := Result + text
    else if t[i].Kind = tkLit then Result := Result + t[i].S;
end;

function ChangeDecimals(const code: string; delta: Integer): string;
var
  i, start, lastDigit, point, n: Integer;
  parts: string;

  { one section, code[start..stop] }
  function Section(const s: string): string;
  var
    k: Integer;
  begin
    Result := s;
    lastDigit := 0; point := 0;
    k := 1;
    while k <= Length(s) do
    begin
      case s[k] of
        '"': begin repeat Inc(k) until (k > Length(s)) or (s[k] = '"'); end;
        '\', '_', '*': Inc(k);
        '[': begin while (k <= Length(s)) and (s[k] <> ']') do Inc(k); end;
        'E', 'e': if (k < Length(s)) and (s[k + 1] in ['+', '-']) then Break;
        '0', '#', '?': lastDigit := k;
        '.': if point = 0 then point := k;
      end;
      Inc(k);
    end;
    if (lastDigit = 0) and (point = 0) then Exit;
    if delta > 0 then
    begin
      if point = 0 then Insert('.0', Result, lastDigit + 1)
      else
      begin
        n := point;
        while (n < Length(s)) and (s[n + 1] in ['0', '#', '?']) do Inc(n);
        if n - point < 30 then Insert('0', Result, n + 1);
      end;
    end
    else if point > 0 then
    begin
      n := point;
      while (n < Length(s)) and (s[n + 1] in ['0', '#', '?']) do Inc(n);
      if n > point then Delete(Result, n, 1);
      { the point goes with the last place }
      if n <= point + 1 then Delete(Result, point, 1);
    end;
  end;

begin
  if IsDateCode(code) or (code = '') or (code = '@') or SameText(code, 'General') then Exit(code);
  Result := '';
  start := 1;
  i := 1;
  while i <= Length(code) do
  begin
    case code[i] of
      '"': begin repeat Inc(i) until (i > Length(code)) or (code[i] = '"'); end;
      '\': Inc(i);
      '[': begin while (i <= Length(code)) and (code[i] <> ']') do Inc(i); end;
      ';':
        begin
          parts := Copy(code, start, i - start);
          Result := Result + Section(parts) + ';';
          start := i + 1;
        end;
    end;
    Inc(i);
  end;
  Result := Result + Section(Copy(code, start, MaxInt));
end;

end.
