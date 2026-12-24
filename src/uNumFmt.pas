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

uses SysUtils, Math;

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
          else if (w <> '') and (UpCase(w[1]) in ['A'..'Z']) and (Length(w) > 1) and not (LowerCase(w[1]) in ['h', 'm', 's']) then
            color := w
          else if (w <> '') and (LowerCase(w[1]) in ['h', 'm', 's']) then
            AddTok(Result, tkDate, LowerCase(w));      { [h] elapsed hours: treated as hours }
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
          else if SameText(Copy(sec, i, 3), 'A/P') then begin AddTok(Result, tkDate, 'ap'); Inc(i, 2); end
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
  groups: string;
begin
  intPh := 0; decPh := 0; expPh := 0; pct := 0; scaleCommas := 0;
  seenPoint := False; thousands := False; hasExp := False; plus := False; inExp := False;
  firstDigit := -1; lastDigit := -1;
  ipat := ''; dpat := '';
  for i := 0 to High(t) do
    case t[i].Kind of
      tkDigit:
        begin
          if firstDigit < 0 then firstDigit := i;
          lastDigit := i;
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
      e := Floor(Log10(a)) - (Max(intPh, 1) - 1);
      m := a / IntPower(10, e);
      { rounding may carry into the next power }
      if Clean(m) >= IntPower(10, Max(intPh, 1)) - 0.5 / IntPower(10, decPh) then begin Inc(e); end;
    end;
    a := a / IntPower(10, e);
    if e < 0 then ex := '-' else if plus then ex := '+' else ex := '';
    ex := ex + Format('%.*d', [Max(expPh, 1), Abs(e)]);
  end;
  DigitsAfterRound(a, decPh, ip, fp);
  { the integer part under its placeholders }
  if (ip = '0') then ip := '';
  num := '';
  k := Length(ip);
  { leading placeholders: 0 pads, ? pads with a space, # nothing }
  i := Length(ipat);
  while Length(ip) < intPh do
  begin
    i := Length(ipat) - Length(ip);
    if (i >= 1) and (i <= Length(ipat)) then
      case ipat[i] of
        '0': ip := '0' + ip;
        '?': ip := ' ' + ip;
      else
        break;
      end
    else
      break;
  end;
  if (ip = '') and (intPh = 0) and (decPh = 0) then ip := '0';
  if thousands then
  begin
    groups := '';
    k := 0;
    for i := Length(ip) downto 1 do
    begin
      if (ip[i] in ['0'..'9']) then
      begin
        if (k > 0) and (k mod 3 = 0) then groups := ',' + groups;
        Inc(k);
      end;
      groups := ip[i] + groups;
    end;
    ip := groups;
  end;
  { decimals: # drops trailing zeros, ? makes them spaces }
  for i := Length(fp) downto 1 do
    if (i <= Length(dpat)) and (fp[i] = '0') and (dpat[i] <> '0') then
    begin
      if dpat[i] = '#' then SetLength(fp, i - 1) else fp[i] := ' ';
    end
    else if i <= Length(dpat) then break
    else break;
  out_ := '';
  for i := 0 to High(t) do
    case t[i].Kind of
      tkLit: out_ := out_ + t[i].S;
      tkPercent: out_ := out_ + '%';
      tkDigit:
        if i = firstDigit then
        begin
          out_ := out_ + ip;
        end;
      tkPoint:
        if (decPh > 0) and not hasExp then out_ := out_ + '.' + fp
        else if (decPh = 0) and (firstDigit < 0) then out_ := out_ + '.'
        else if hasExp and (decPh > 0) then out_ := out_ + '.' + fp;
      tkExp: out_ := out_ + 'E' + ex;
    end;
  if hasExp and (Pos('E', out_) = 0) then out_ := out_ + 'E' + ex;
  if negativeSign then out_ := '-' + out_;
  Result := out_;
end;

function IsMinuteAt(const t: TToks; i: Integer): Boolean; forward;

function RenderDate(const t: TToks; v: Double): string;
var
  dt: TDateTime;
  y, mo, d, h, mi, s, ms: Word;
  i, k: Integer;
  twelve, isMinute: Boolean;
  tk, prevDate, nextDate: string;
  secs: Double;
  dow: Integer;
begin
  if v < 0 then exit('#VALUE!');
  secs := Int(Clean(v * 86400) + 0.5);               { round to the second }
  dt := Int(secs / 86400);
  secs := secs - dt * 86400;
  if (dt > 0) and (dt < 61) then dt := dt + 1;       { the serial numbers before March 1900 carry the 1900 leap day error }
  if dt > 2958465 then exit('#VALUE!');
  DecodeDate(dt, y, mo, d);
  h := Trunc(secs / 3600);
  mi := Trunc((secs - h * 3600) / 60);
  s := Trunc(secs - h * 3600 - mi * 60);
  ms := 0;
  dow := DayOfWeek(dt) - 1;
  twelve := False;
  for i := 0 to High(t) do
    if (t[i].Kind = tkDate) and ((t[i].S = 'ampm') or (t[i].S = 'ap')) then twelve := True;
  Result := '';
  for i := 0 to High(t) do
  begin
    case t[i].Kind of
      tkLit, tkComma, tkPoint, tkPercent: Result := Result + t[i].S;
      tkDate:
        begin
          tk := t[i].S;
          if tk[1] = 'y' then
          begin
            if Length(tk) <= 2 then Result := Result + Format('%.2d', [y mod 100]) else Result := Result + Format('%.4d', [y]);
          end
          else if tk[1] = 'm' then
          begin
            { minute when it follows an hour or precedes seconds }
            isMinute := IsMinuteAt(t, i);
            if isMinute then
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
            if h < 12 then Result := Result + 'AM' else Result := Result + 'PM'
          else if tk = 'ap' then
            if h < 12 then Result := Result + 'A' else Result := Result + 'P';
        end;
    end;
  end;
  if ms = 0 then;
end;

function FormatByCode(value: Double; const code: string; out color: string): string;
var
  sec: TStringArray;
  idx: Integer;
  t: TToks;
  neg, zero: Boolean;
begin
  color := '';
  if (code = '') or SameText(code, 'General') then exit(GeneralText(value));
  sec := Sections(code);
  neg := value < 0;
  zero := value = 0;
  idx := 0;
  if neg and (Length(sec) >= 2) then idx := 1;
  if zero and (Length(sec) >= 3) then idx := 2;
  t := Tokenize(sec[idx], color);
  if (Length(sec) = 1) and SameText(Trim(sec[0]), 'General') then exit(GeneralText(value));
  if HasKind(t, tkDate) then exit(RenderDate(t, value));
  if HasKind(t, tkText) and not HasKind(t, tkDigit) then exit(FormatTextByCode(GeneralText(value), sec[idx]));
  if (Length(t) = 1) and (t[0].Kind = tkLit) and SameText(t[0].S, 'General') then exit(GeneralText(value));
  Result := RenderNumber(t, value, neg and (idx = 0));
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
  Result := ((prevDate <> '') and (prevDate[1] = 'h')) or ((nextDate <> '') and (nextDate[1] = 's'));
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
          else if (tk = 'ampm') or (tk = 'ap') then body := body + '<number:am-pm/>';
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
