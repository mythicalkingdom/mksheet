{ VBA's own constants and functions (included by uVbaRun) }

const
  MonthWords: array[1..12] of string = ('January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September',
    'October', 'November', 'December');
  DayWords: array[1..7] of string = ('Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday');

function Constant(const name: string; out v: TVal): Boolean;
type
  TC = record N: string; V: Integer; end;
const
  Nums: array[0..27] of TC = (
    (N: 'vbokonly'; V: 0), (N: 'vbokcancel'; V: 1), (N: 'vbabortretryignore'; V: 2), (N: 'vbyesnocancel'; V: 3),
    (N: 'vbyesno'; V: 4), (N: 'vbretrycancel'; V: 5), (N: 'vbcritical'; V: 16), (N: 'vbquestion'; V: 32),
    (N: 'vbexclamation'; V: 48), (N: 'vbinformation'; V: 64), (N: 'vbdefaultbutton1'; V: 0), (N: 'vbdefaultbutton2'; V: 256),
    (N: 'vbok'; V: 1), (N: 'vbcancel'; V: 2), (N: 'vbyes'; V: 6), (N: 'vbno'; V: 7), (N: 'vbbinarycompare'; V: 0),
    (N: 'vbtextcompare'; V: 1), (N: 'vbuppercase'; V: 1), (N: 'vblowercase'; V: 2), (N: 'vbpropercase'; V: 3), (N: 'vbsunday'; V: 1), (N: 'vbmonday'; V: 2), (N: 'vbred'; V: 255),
    (N: 'vbgreen'; V: 65280), (N: 'vbblue'; V: 16711680), (N: 'vbwhite'; V: 16777215), (N: 'vbblack'; V: 0));
var
  i: Integer;
begin
  Result := True;
  for i := 0 to High(Nums) do
    if Nums[i].N = name then
    begin
      v := VNum(Nums[i].V);
      exit;
    end;
  case name of
    'vbyellow': v := VNum(65535);
    'vbcrlf', 'vbnewline', 'vblf', 'vbcr': v := VStr(#10);
    'vbtab': v := VStr(#9);
    'vbnullstring': v := VStr('');
    'vbnullchar': v := VStr(#0);
  else
    v := VEmpty;
    Result := False;
  end;
end;

{ characters, not bytes }
function U(const s: string): UnicodeString;
begin
  Result := UTF8Decode(s);
end;

function E(const s: UnicodeString): string;
begin
  Result := UTF8Encode(s);
end;

function TVbaRunner.Builtin(const name: string; const a: TVbaArgs; out v: TVal): Boolean;
var
  p: TVal;
  wide: Int64;
  s, t, sep, title: string;
  w: UnicodeString;
  n, i, k, start, count: Integer;
  d, f: Double;
  parts: TStringList;
  arr: TVbaArray;
  y, mo, day, h, mi, sec, ms: Word;

  function X(idx: Integer; const argName: string = ''): TVal;
  begin
    Result := Arg(a, idx, argName);
    if Result.K = vtMissing then VbaFail(449, 'Argument missing for ' + name);
    Result := Plain(Result);
  end;

  function Opt(idx: Integer; const argName: string; const def: TVal): TVal;
  begin
    Result := Arg(a, idx, argName);
    if Result.K = vtMissing then exit(def);
    Result := Plain(Result);
  end;

  function N0(idx: Integer): Double;
  begin
    Result := ToNum(X(idx));
  end;

  function S0(idx: Integer): string;
  begin
    Result := ToStr(X(idx));
  end;

  function W0(idx: Integer): UnicodeString;
  begin
    Result := U(S0(idx));
  end;

  function Count0(idx: Integer): Integer;
  var
    l: Int64;
  begin
    l := ToLong(X(idx));
    if (l < 0) or (l > 1000000) then VbaFail(5, 'Invalid procedure call or argument');
    Result := l;
  end;

  function DateOf(idx: Integer): Double;
  var
    q: TVal;
  begin
    q := X(idx);
    if q.K = vtStr then Result := TextToDate(q.S) else Result := ToNum(q);
    if (Result < -600000) or (Result > 2958465) then VbaFail(5, 'Not a date');
  end;

  { the position of sub in s from start, 0 when not there }
  function Find(const hay, needle: UnicodeString; from: Integer; textCompare: Boolean): Integer;
  begin
    if textCompare then Result := PosEx(UnicodeLowerCase(needle), UnicodeLowerCase(hay), from)
    else Result := PosEx(needle, hay, from);
  end;

begin
  Result := True;
  v := VEmpty;
  case name of
    'msgbox':
      begin
        title := ToStr(Opt(2, 'title', VStr('')));
        v := VNum(FHost.MessageBox(ToStr(X(0, 'prompt')), title, ToLong(Opt(1, 'buttons', VNum(0)))));
      end;
    'inputbox':
      begin
        if not FHost.InputBox(ToStr(X(0, 'prompt')), ToStr(Opt(1, 'title', VStr(''))), ToStr(Opt(2, 'default', VStr(''))), s) then s := '';
        v := VStr(s);
      end;
    'len': if X(0).K = vtNull then v := VNull else v := VNum(Length(W0(0)));
    'left': v := VStr(E(Copy(W0(0), 1, Count0(1))));
    'right':
      begin
        w := W0(0);
        n := Min(Count0(1), Length(w));
        v := VStr(E(Copy(w, Length(w) - n + 1, n)));
      end;
    'mid':
      begin
        w := W0(0);
        start := ToLong(X(1));
        if start < 1 then VbaFail(5, 'Invalid procedure call or argument');
        count := Length(w);
        if Has(a, 2) then count := Count0(2);
        v := VStr(E(Copy(w, start, count)));
      end;
    'instr':
      begin
        { InStr(string, sub) or InStr(start, string, sub, compare) }
        k := 0;
        start := 1;
        if Length(a) >= 3 then
        begin
          start := ToLong(X(0));
          k := 1;
        end;
        if start < 1 then VbaFail(5, 'Invalid procedure call or argument');
        v := VNum(Find(W0(k), W0(k + 1), start, ToLong(Opt(3, 'compare', VNum(0))) = 1));
      end;
    'instrrev':
      begin
        w := W0(0);
        start := ToLong(Opt(2, 'start', VNum(-1)));
        if start < 0 then start := Length(w);
        k := 0;
        i := Find(w, W0(1), 1, ToLong(Opt(3, 'compare', VNum(0))) = 1);
        while (i > 0) and (i + Length(W0(1)) - 1 <= start) do
        begin
          k := i;
          i := Find(w, W0(1), i + 1, ToLong(Opt(3, 'compare', VNum(0))) = 1);
        end;
        v := VNum(k);
      end;
    'ucase': v := VStr(E(UnicodeUpperCase(W0(0))));
    'lcase': v := VStr(E(UnicodeLowerCase(W0(0))));
    'trim', 'ltrim', 'rtrim':
      begin
        s := S0(0);
        if name <> 'rtrim' then while (s <> '') and (s[1] = ' ') do Delete(s, 1, 1);
        if name <> 'ltrim' then while (s <> '') and (s[Length(s)] = ' ') do SetLength(s, Length(s) - 1);
        v := VStr(s);
      end;
    'replace':
      begin
        s := S0(0);
        t := S0(1);
        if t = '' then v := VStr(s)
        else
        begin
          if ToLong(Opt(5, 'compare', VNum(0))) = 1 then s := StringReplace(s, t, S0(2), [rfReplaceAll, rfIgnoreCase])
          else s := StringReplace(s, t, S0(2), [rfReplaceAll]);
          if Length(s) > 4000000 then VbaFail(14, 'Out of string space');
          v := VStr(s);
        end;
      end;
    'split':
      begin
        s := S0(0);
        sep := ToStr(Opt(1, 'delimiter', VStr(' ')));
        arr := TVbaArray.Create(Pool);
        SetLength(arr.Lo, 1);
        SetLength(arr.Len, 1);
        if s <> '' then
        begin
          k := 1;
          repeat
            if sep = '' then i := 0 else i := PosEx(sep, s, k);
            SetLength(arr.Data, Length(arr.Data) + 1);
            if i = 0 then arr.Data[High(arr.Data)] := VStr(Copy(s, k, MaxInt))
            else arr.Data[High(arr.Data)] := VStr(Copy(s, k, i - k));
            k := i + Length(sep);
            if Length(arr.Data) > 100000 then VbaFail(7, 'Out of memory');
          until i = 0;
        end;
        arr.Len[0] := Length(arr.Data);
        v := VArr(arr);
      end;
    'filter':
      begin
        p := Plain(X(0));
        if p.K <> vtArray then VbaFail(13, 'Filter needs an array');
        s := ToStr(X(1));
        arr := TVbaArray.Create(Pool);
        SetLength(arr.Lo, 1);
        SetLength(arr.Len, 1);
        for i := 0 to High(p.A.Data) do
        begin
          t := ToStr(p.A.Data[i]);
          if ToLong(Opt(3, 'compare', VNum(0))) = 1 then k := Pos(UTF8Encode(UnicodeLowerCase(UTF8Decode(s))), UTF8Encode(UnicodeLowerCase(UTF8Decode(t))))
          else k := Pos(s, t);
          if (k > 0) = ToBool(Opt(2, 'include', VBool(True))) then
          begin
            SetLength(arr.Data, Length(arr.Data) + 1);
            arr.Data[High(arr.Data)] := VStr(t);
          end;
        end;
        arr.Len[0] := Length(arr.Data);
        v := VArr(arr);
      end;
    'datepart':
      begin
        s := LowerCase(S0(0));
        d := DateOf(1);
        DecodeDate(d, y, mo, day);
        case s of
          'yyyy': v := VNum(y);
          'q': v := VNum((mo - 1) div 3 + 1);
          'm': v := VNum(mo);
          'y': v := VNum(Floor(d) - Floor(EncodeDate(y, 1, 1)) + 1);
          'd': v := VNum(day);
          'w': v := VNum(DayOfWeek(d));
          'ww': v := VNum((Floor(d) - Floor(EncodeDate(y, 1, 1)) + DayOfWeek(EncodeDate(y, 1, 1)) - 1) div 7 + 1);
          'h': v := VNum(HourOf(d));
          'n': v := VNum(MinuteOf(d));
          's': v := VNum(SecondOf(d));
        else
          VbaFail(5, 'Invalid procedure call or argument');
        end;
      end;
    'join':
      begin
        if X(0).K <> vtArray then VbaFail(13, 'Type mismatch: Join needs an array');
        arr := X(0).A;
        sep := ToStr(Opt(1, 'delimiter', VStr(' ')));
        s := '';
        for i := 0 to High(arr.Data) do
        begin
          if i > 0 then s := s + sep;
          s := s + ToStr(arr.Data[i]);
          if Length(s) > 4000000 then VbaFail(14, 'Out of string space');
        end;
        v := VStr(s);
      end;
    'space': v := VStr(StringOfChar(' ', Count0(0)));
    'string':
      begin
        s := S0(1);
        if s = '' then VbaFail(5, 'Invalid procedure call or argument');
        v := VStr(StringOfChar(s[1], Count0(0)));
      end;
    'strreverse':
      begin
        w := W0(0);
        for i := 1 to Length(w) div 2 do
        begin
          s := E(w[i]);
          w[i] := w[Length(w) - i + 1];
          w[Length(w) - i + 1] := U(s)[1];
        end;
        v := VStr(E(w));
      end;
    'strcomp':
      if ToLong(Opt(2, 'compare', VNum(0))) = 1 then v := VNum(Sign(CompareText(S0(0), S0(1))))
      else v := VNum(Sign(CompareStr(S0(0), S0(1))));
    'asc', 'ascw':
      begin
        w := W0(0);
        if w = '' then VbaFail(5, 'Invalid procedure call or argument');
        v := VNum(Ord(w[1]));
      end;
    'chr', 'chrw':
      begin
        n := ToLong(X(0));
        if (n < 0) or (n > 65535) then VbaFail(5, 'Invalid procedure call or argument');
        if n = 13 then v := VStr('') else v := VStr(E(WideChar(n)));
      end;
    'val':
      begin
        { the number the text starts with }
        s := Trim(S0(0));
        t := '';
        for i := 1 to Length(s) do
          if s[i] <> ' ' then
          begin
            if not ((s[i] in ['0'..'9', '.']) or ((s[i] in ['-', '+']) and (t = '')) or
              ((s[i] in ['e', 'E', '-', '+']) and (t <> ''))) then break;
            t := t + s[i];
          end;
        d := 0;
        while (t <> '') and not TryStrToFloat(t, d, PlainFmt) do SetLength(t, Length(t) - 1);
        v := VNum(d);
      end;
    'str':
      begin
        d := N0(0);
        if d >= 0 then v := VStr(' ' + NumText(d)) else v := VStr(NumText(d));
      end;
    'cstr': v := VStr(S0(0));
    'clng', 'clnglng': v := VNum(ToLong(X(0)));
    'cint':
      begin
        v := VNum(ToLong(X(0)));
        if (v.N < -32768) or (v.N > 32767) then VbaFail(6, 'Overflow');
      end;
    'cbyte':
      begin
        v := VNum(ToLong(X(0)));
        if (v.N < 0) or (v.N > 255) then VbaFail(6, 'Overflow');
      end;
    'cdbl', 'csng', 'ccur', 'cdec': v := VNum(N0(0));
    'cbool': v := VBool(ToBool(X(0)));
    'cdate', 'datevalue', 'timevalue':
      begin
        d := DateOf(0);
        if name = 'datevalue' then d := Int(d) else if name = 'timevalue' then d := Frac(d);
        v := VDateV(d);
      end;
    'cvar': v := X(0);
    'int': v := VNum(Floor(N0(0)));
    'fix': v := VNum(Int(N0(0)));
    'abs': v := VNum(Abs(N0(0)));
    'sgn': v := VNum(Sign(N0(0)));
    'sqr':
      begin
        d := N0(0);
        if d < 0 then VbaFail(5, 'Invalid procedure call or argument');
        v := VNum(Sqrt(d));
      end;
    'exp': v := VNum(Exp(Min(N0(0), 709)));
    'log':
      begin
        d := N0(0);
        if d <= 0 then VbaFail(5, 'Invalid procedure call or argument');
        v := VNum(Ln(d));
      end;
    'sin': v := VNum(Sin(N0(0)));
    'cos': v := VNum(Cos(N0(0)));
    'tan': v := VNum(Tan(N0(0)));
    'atn': v := VNum(ArcTan(N0(0)));
    'round':
      begin
        { to even, as VBA does }
        n := ToLong(Opt(1, 'numdigitsafterdecimal', VNum(0)));
        if (n < 0) or (n > 15) then VbaFail(5, 'Invalid procedure call or argument');
        f := IntPower(10, n);
        d := N0(0) * f;
        if Abs(d) < 9E15 then d := Round(d);
        v := VNum(d / f);
      end;
    'rnd': v := VNum(Random);
    'randomize': Randomize;
    'isnumeric':
      begin
        v := X(0);
        v := VBool((v.K in [vtNum, vtBool, vtEmpty]) or ((v.K = vtStr) and IsNumberText(v.S, d)));
      end;
    'isempty': v := VBool(X(0).K = vtEmpty);
    'isnull': v := VBool(X(0).K = vtNull);
    'iserror': v := VBool(X(0).K = vtErr);
    'isarray': v := VBool(X(0).K = vtArray);
    'isobject': v := VBool(Arg(a, 0).K in [vtObj, vtNothing]);
    'ismissing': v := VBool(Arg(a, 0).K = vtMissing);
    'isdate':
      begin
        v := X(0);
        v := VBool((v.K = vtDate) or ((v.K = vtStr) and TryTextToDate(v.S, d)));
      end;
    'vartype':
      begin
        v := Arg(a, 0);
        case v.K of
          vtEmpty: k := 0;
          vtNull: k := 1;
          vtBool: k := 11;
          vtNum: if (Frac(v.N) = 0) and (Abs(v.N) < 2147483647) then k := 3 else k := 5;
          vtStr: k := 8;
          vtDate: k := 7;
          vtObj, vtNothing: k := 9;
          vtArray: k := 8204;
        else
          k := 10;
        end;
        v := VNum(k);
      end;
    'typename':
      begin
        v := Arg(a, 0);
        case v.K of
          vtEmpty: s := 'Empty';
          vtNull: s := 'Null';
          vtBool: s := 'Boolean';
          vtNum: if (Frac(v.N) = 0) and (Abs(v.N) < 2147483647) then s := 'Long' else s := 'Double';
          vtStr: s := 'String';
          vtDate: s := 'Date';
          vtObj: s := v.O.TypeName;
          vtNothing: s := 'Nothing';
          vtArray: s := 'Variant()';
          vtErr: s := 'Error';
        else
          s := 'Missing';
        end;
        v := VStr(s);
      end;
    'ubound', 'lbound':
      begin
        v := Arg(a, 0);
        if v.K <> vtArray then VbaFail(13, 'Type mismatch: not an array');
        arr := v.A;
        n := ToLong(Opt(1, 'dimension', VNum(1))) - 1;
        if (n < 0) or (n > High(arr.Len)) then VbaFail(9, 'Subscript out of range');
        if name = 'lbound' then v := VNum(arr.Lo[n]) else v := VNum(arr.Lo[n] + arr.Len[n] - 1);
      end;
    'array':
      begin
        arr := TVbaArray.Create(Pool);
        SetLength(arr.Lo, 1);
        SetLength(arr.Len, 1);
        SetLength(arr.Data, Length(a));
        for i := 0 to High(a) do arr.Data[i] := a[i].V;
        arr.Len[0] := Length(a);
        v := VArr(arr);
      end;
    'iif': if ToBool(X(0)) then v := X(1) else v := X(2);
    'switch':
      begin
        v := VNull;
        i := 0;
        while i + 1 < Length(a) do
        begin
          if ToBool(X(i)) then
          begin
            v := X(i + 1);
            break;
          end;
          Inc(i, 2);
        end;
      end;
    'cverr':
      begin
        v := VNum(ToNum(X(0)));
        v.K := vtErr;
      end;
    'choose':
      begin
        n := ToLong(X(0));
        if (n >= 1) and (n <= High(a)) then v := X(n) else v := VNull;
      end;
    'date': v := VDateV(SysUtils.Date);
    'now': v := VDateV(SysUtils.Now);
    'time': v := VDateV(SysUtils.Time);
    'timer': v := VNum(Frac(SysUtils.Now) * 86400);
    'year', 'month', 'day':
      begin
        DecodeDate(DateOf(0), y, mo, day);
        if name = 'year' then v := VNum(y) else if name = 'month' then v := VNum(mo) else v := VNum(day);
      end;
    'hour', 'minute', 'second':
      begin
        DecodeTime(DateOf(0), h, mi, sec, ms);
        if name = 'hour' then v := VNum(h) else if name = 'minute' then v := VNum(mi) else v := VNum(sec);
      end;
    'weekday':
      v := VNum((DayOfWeek(DateOf(0)) - ToLong(Opt(1, 'firstdayofweek', VNum(1))) + 7) mod 7 + 1);
    'monthname', 'weekdayname':
      begin
        n := ToLong(X(0));
        if name = 'monthname' then
        begin
          if (n < 1) or (n > 12) then VbaFail(5, 'Invalid procedure call or argument');
          s := MonthWords[n];
        end
        else
        begin
          k := ToLong(Opt(2, 'firstdayofweek', VNum(1)));
          if (n < 1) or (n > 7) or (k < 1) or (k > 7) then VbaFail(5, 'Invalid procedure call or argument');
          s := DayWords[(n + k - 2) mod 7 + 1];
        end;
        if ToBool(Opt(1, 'abbreviate', VBool(False))) then s := Copy(s, 1, 3);
        v := VStr(s);
      end;
    'hex', 'oct':
      begin
        n := ToLong(X(0));
        if name = 'hex' then v := VStr(IntToHex(Int64(n) and $FFFFFFFF, 1))
        else
        begin
          s := '';
          wide := Int64(n) and $FFFFFFFF;
          repeat
            s := Chr(Ord('0') + wide and 7) + s;
            wide := wide shr 3;
          until wide = 0;
          v := VStr(s);
        end;
      end;
    'strconv':
      begin
        w := W0(0);
        case ToLong(X(1)) of
          1: v := VStr(UTF8Encode(UnicodeUpperCase(w)));
          2: v := VStr(UTF8Encode(UnicodeLowerCase(w)));
          3:
            begin
              w := UnicodeLowerCase(w);
              for i := 1 to Length(w) do
                if (i = 1) or (w[i - 1] = ' ') or (w[i - 1] = #9) or (w[i - 1] = #10) then w[i] := UnicodeUpperCase(Copy(w, i, 1))[1];
              v := VStr(UTF8Encode(w));
            end;
        else
          VbaFail(5, 'This StrConv conversion is not supported');
        end;
      end;
    'dateserial':
      begin
        { months and days past the end run on into the next }
        n := ToLong(X(0));
        if (n >= 0) and (n < 30) then Inc(n, 2000) else if n < 100 then Inc(n, 1900);
        k := ToLong(X(1)) - 1;
        Inc(n, Floor(k / 12));
        k := k - Floor(k / 12) * 12;
        if (n < 100) or (n > 9999) or (Abs(N0(2)) > 1000000) then VbaFail(5, 'Not a date');
        v := VDateV(EncodeDate(n, k + 1, 1) + ToLong(X(2)) - 1);
      end;
    'timeserial': v := VDateV((N0(0) * 3600 + N0(1) * 60 + N0(2)) / 86400);
    'dateadd':
      begin
        s := LowerCase(S0(0));
        n := ToLong(X(1));
        d := DateOf(2);
        if Abs(n) > 10000000 then VbaFail(5, 'Invalid procedure call or argument');
        case s of
          'yyyy': d := IncMonth(d, n * 12);
          'q': d := IncMonth(d, n * 3);
          'm': d := IncMonth(d, n);
          'd', 'y', 'w': d := d + n;
          'ww': d := d + n * 7;
          'h': d := d + n / 24;
          'n': d := d + n / 1440;
          's': d := d + n / 86400;
        else
          VbaFail(5, 'Invalid procedure call or argument');
        end;
        v := VDateV(d);
      end;
    'datediff':
      begin
        s := LowerCase(S0(0));
        d := DateOf(1);
        f := DateOf(2);
        DecodeDate(d, y, mo, day);
        n := y * 12 + mo;
        k := y;
        DecodeDate(f, y, mo, day);
        case s of
          'yyyy': v := VNum(y - k);
          'm': v := VNum(y * 12 + mo - n);
          'q': v := VNum((y * 12 + mo - 1) div 3 - (n - 1) div 3);
          'd', 'y': v := VNum(Floor(f) - Floor(d));
          'ww': v := VNum(Trunc((Floor(f) - Floor(d)) / 7));
          'h': v := VNum(Round((f - d) * 24));
          'n': v := VNum(Round((f - d) * 1440));
          's': v := VNum(Round((f - d) * 86400));
        else
          VbaFail(5, 'Invalid procedure call or argument');
        end;
      end;
    'format':
      begin
        v := X(0);
        t := ToStr(Opt(1, 'format', VStr('')));
        if t = '' then v := VStr(ToStr(v)) else v := VStr(FHost.FormatValue(v, t));
      end;
    'formatnumber', 'formatcurrency', 'formatpercent':
      begin
        n := ToLong(Opt(1, 'numdigitsafterdecimal', VNum(2)));
        if (n < 0) or (n > 15) then n := 2;
        s := '#,##0';
        if n > 0 then s := s + '.' + StringOfChar('0', n);
        if name = 'formatcurrency' then s := '"$"' + s else if name = 'formatpercent' then s := s + '%';
        v := VStr(FHost.FormatValue(X(0), s));
      end;
    'rgb':
      v := VNum((ToLong(X(0)) and 255) + (ToLong(X(1)) and 255) * 256 + (ToLong(X(2)) and 255) * 65536);
    'doevents': if not FHost.KeepRunning then raise EVbaStop.Create('The macro was stopped');
    'createobject':
      begin
        s := LowerCase(S0(0));
        if s = 'scripting.dictionary' then v := NewObject(Pool, 'dictionary')
        else if s = 'vbscript.regexp' then v := NewRegExp(Pool)
        else VbaFail(429, 'Macros here cannot start other programs or objects (' + S0(0) + ')');
      end;
    'shell', 'environ', 'dir', 'getobject', 'filelen', 'filedatetime', 'curdir', 'getsetting', 'savesetting', 'deletesetting', 'freefile':
      VbaFail(70, 'Permission denied: macros here have no access to the computer (' + name + ')');
  else
    Result := False;
  end;
end;
