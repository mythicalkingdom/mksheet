{ included by uFnOpen: LET, the text splitting and block shaping functions, and a few odds and ends }

{ LET(name; value; ... ; result): each name stands for its value in what follows }
function FnLet(const a: TNodeArray; s: TCellSource): TValue;
var
  i, held, arrays, r1, c1, r2, c2, old: Integer;
  b: TBlock;
  name: string;
begin
  if not Odd(Length(a)) then exit(ErrValue);
  held := Length(s.Binds);
  arrays := Length(s.Arrays);
  old := s.Active;
  try
    for i := 0 to (Length(a) div 2) - 1 do
    begin
      name := NodeName(a[2 * i]);
      if name = '' then exit(ErrValueOf(ecName));
      s.Active := 0;
      if RectOf(a[2 * i + 1], s, r1, c1, r2, c2) then
        s.Bind(name, s.Active, r1, c1, r2, c2)
      else
      begin
        { worked out once, and lent to the source as a block of its own }
        if not ArgBlock(a[2 * i + 1], s, b) then exit(ErrValue);
        SetLength(s.Arrays, Length(s.Arrays) + 1);
        s.Arrays[High(s.Arrays)].Rows := b.Rows;
        s.Arrays[High(s.Arrays)].Cols := b.Cols;
        s.Arrays[High(s.Arrays)].V := b.V;
        s.Bind(name, -Length(s.Arrays), 1, 1, b.Rows, b.Cols);
      end;
    end;
    s.Active := 0;
    { a result that is a block of its own gives its first where one cell asks }
    if not s.ArrayMode and RectOf(a[High(a)], s, r1, c1, r2, c2) and ((r1 <> r2) or (c1 <> c2)) then
      Result := s.CellValue(r1, c1)
    else
      Result := a[High(a)].Eval(s);
  finally
    SetLength(s.Binds, held);
    SetLength(s.Arrays, arrays);
    s.Active := old;
  end;
end;

{ a value as the text a cell would join: numbers written out, TRUE and FALSE as words }
function PlainText(const v: TValue): string;
begin
  if v.Kind = vkStr then exit(v.Str);
  if v.IsEmpty or (v.Kind <> vkNum) then exit('');
  if v.IsBool then
  begin
    if v.Num <> 0 then exit('TRUE') else exit('FALSE');
  end;
  Result := NumToText(v.Num);
end;

{ where each piece of s ends, cut at any of the delimiters }
function SplitAt(const s: string; const delims: array of string; skipEmpty, noCase: Boolean): TStringArray;
var
  i, k, start, n, len: Integer;
  hay, d: string;

  procedure Take(upTo: Integer);
  begin
    if skipEmpty and (upTo = start) then exit;
    SetLength(Result, n + 1);
    Result[n] := Copy(s, start, upTo - start);
    Inc(n);
  end;

begin
  Result := nil;
  n := 0;
  start := 1;
  i := 1;
  if noCase then hay := LowerCase(s) else hay := s;
  while (i <= Length(s)) and (n < 100000) do
  begin
    len := 0;
    { the longest delimiter that starts here }
    for k := 0 to High(delims) do
      if (delims[k] <> '') and (Length(delims[k]) > len) then
      begin
        d := delims[k];
        if noCase then d := LowerCase(d);
        if Copy(hay, i, Length(d)) = d then len := Length(d);
      end;
    if len > 0 then
    begin
      Take(i);
      Inc(i, len);
      start := i;
    end
    else Inc(i);
  end;
  Take(Length(s) + 1);
end;

function Delimiters(node: TNode; s: TCellSource; out list: TStringArray): Boolean;
var
  b: TBlock;
  i: Integer;
begin
  Result := False;
  list := nil;
  if IsOmitted(node) then exit(True);
  if not ArgBlock(node, s, b) then exit;
  SetLength(list, Length(b.V));
  for i := 0 to High(b.V) do list[i] := PlainText(b.V[i]);
  Result := True;
end;

{ TEXTSPLIT(text; column delimiter; [row delimiter]; [ignore empty]; [match mode]; [pad]) }
function FnTextSplit(const a: TNodeArray; s: TCellSource): TValue;
var
  text: string;
  bad, pad: TValue;
  cols, rows, lines: TStringArray;
  parts: array of TStringArray;
  i, k, wide: Integer;
  skip, mode: Double;
  b: TBlock;
begin
  if not ArgString(a[0], s, text, bad) then exit(bad);
  if not Delimiters(a[1], s, cols) then exit(ErrValue);
  rows := nil;
  if (Length(a) > 2) and not Delimiters(a[2], s, rows) then exit(ErrValue);
  if not OptNum(a, s, 3, 0, skip, bad) or not OptNum(a, s, 4, 0, mode, bad) then exit(bad);
  pad := NAValue;
  if (Length(a) > 5) and not IsOmitted(a[5]) then pad := a[5].Eval(s);
  if (Length(cols) = 0) and (Length(rows) = 0) then exit(ErrValue);
  if Length(rows) > 0 then lines := SplitAt(text, rows, skip <> 0, mode <> 0)
  else
  begin
    SetLength(lines, 1);
    lines[0] := text;
  end;
  SetLength(parts, Length(lines));
  wide := 0;
  for i := 0 to High(lines) do
  begin
    if Length(cols) > 0 then parts[i] := SplitAt(lines[i], cols, skip <> 0, mode <> 0)
    else
    begin
      SetLength(parts[i], 1);
      parts[i][0] := lines[i];
    end;
    wide := Max(wide, Length(parts[i]));
  end;
  if (wide = 0) or (Length(lines) = 0) or (Int64(wide) * Length(lines) > BlockLimit) then exit(ErrValue);
  SizeBlock(b, Length(lines), wide);
  for i := 0 to High(lines) do
    for k := 0 to wide - 1 do
      if k < Length(parts[i]) then b.V[i * wide + k] := StrValue(parts[i][k]) else b.V[i * wide + k] := pad;
  Result := GiveBlock(s, b);
end;

{ EXPAND(array; rows; [cols]; [pad]) }
function FnExpand(const a: TNodeArray; s: TCellSource): TValue;
var
  x, y: TBlock;
  rows, cols: Double;
  bad, pad: TValue;
  r, c: Integer;
begin
  if not ArgBlock(a[0], s, x) then exit(ErrValue);
  if not OptNum(a, s, 1, x.Rows, rows, bad) or not OptNum(a, s, 2, x.Cols, cols, bad) then exit(bad);
  if (rows < x.Rows) or (cols < x.Cols) or (rows * cols > BlockLimit) then exit(ErrValue);
  pad := NAValue;
  if (Length(a) > 3) and not IsOmitted(a[3]) then pad := a[3].Eval(s);
  SizeBlock(y, Trunc(rows), Trunc(cols));
  for r := 0 to y.Rows - 1 do
    for c := 0 to y.Cols - 1 do
      if (r < x.Rows) and (c < x.Cols) then y.V[r * y.Cols + c] := At_(x, r, c) else y.V[r * y.Cols + c] := pad;
  Result := GiveBlock(s, y);
end;

{ WRAPROWS and WRAPCOLS: a list folded into rows or columns of n }
function Wrap(const a: TNodeArray; s: TCellSource; byRows: Boolean): TValue;
var
  x, y: TBlock;
  d: Double;
  bad, pad: TValue;
  n, groups, i: Integer;
  v: TValue;
begin
  if not ArgBlock(a[0], s, x) or ((x.Rows > 1) and (x.Cols > 1)) then exit(ErrValue);
  if not ArgNumber(a[1], s, d, bad) then exit(bad);
  if (d < 1) or (d > BlockLimit) then exit(ErrValueOf(ecNum));
  n := Trunc(d);
  pad := NAValue;
  if (Length(a) > 2) and not IsOmitted(a[2]) then pad := a[2].Eval(s);
  groups := (Length(x.V) + n - 1) div n;
  if Int64(groups) * n > BlockLimit then exit(ErrValue);
  if byRows then SizeBlock(y, groups, n) else SizeBlock(y, n, groups);
  for i := 0 to groups * n - 1 do
  begin
    if i < Length(x.V) then v := x.V[i] else v := pad;
    if byRows then y.V[i] := v else y.V[(i mod n) * groups + i div n] := v;
  end;
  Result := GiveBlock(s, y);
end;

function FnWrapRows(const a: TNodeArray; s: TCellSource): TValue; begin Result := Wrap(a, s, True); end;
function FnWrapCols(const a: TNodeArray; s: TCellSource): TValue; begin Result := Wrap(a, s, False); end;

{ a value as VALUETOTEXT and ARRAYTOTEXT write it: strict puts quotes on text }
function Written(const v: TValue; strict: Boolean): string;
begin
  if v.Kind in [vkErr, vkNA] then
  begin
    if v.Kind = vkNA then exit('#N/A');
    exit(ErrText(v));
  end;
  if v.IsEmpty then exit('');
  Result := PlainText(v);
  if strict and (v.Kind = vkStr) then Result := '"' + StringReplace(Result, '"', '""', [rfReplaceAll]) + '"';
end;

function FnValueToText(const a: TNodeArray; s: TCellSource): TValue;
var
  format: Double;
  bad: TValue;
begin
  if not OptNum(a, s, 1, 0, format, bad) then exit(bad);
  if (format <> 0) and (format <> 1) then exit(ErrValue);
  Result := StrValue(Written(a[0].Eval(s), format = 1));
end;

function FnArrayToText(const a: TNodeArray; s: TCellSource): TValue;
var
  x: TBlock;
  format: Double;
  bad: TValue;
  r, c: Integer;
  t: string;
begin
  if not ArgBlock(a[0], s, x) then exit(ErrValue);
  if not OptNum(a, s, 1, 0, format, bad) then exit(bad);
  if (format <> 0) and (format <> 1) then exit(ErrValue);
  t := '';
  for r := 0 to x.Rows - 1 do
    for c := 0 to x.Cols - 1 do
    begin
      if (r > 0) or (c > 0) then
        if format = 0 then t := t + ', ' else if c = 0 then t := t + ';' else t := t + ',';
      t := t + Written(At_(x, r, c), format = 1);
      if Length(t) > 32767 then exit(ErrValue);
    end;
  if format = 1 then t := '{' + t + '}';
  Result := StrValue(t);
end;

function FnEncodeUrl(const a: TNodeArray; s: TCellSource): TValue;
var
  t, r: string;
  bad: TValue;
  i: Integer;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  r := '';
  for i := 1 to Length(t) do
    if t[i] in ['A'..'Z', 'a'..'z', '0'..'9', '-', '_', '.'] then r := r + t[i]
    else r := r + '%' + IntToHex(Ord(t[i]), 2);
  Result := StrValue(r);
end;

{ every value that comes most often, one under the other }
function FnModeMult(const a: TNodeArray; s: TCellSource): TValue;
var
  acc: TCollectAcc;
  i, j, n, best, found: Integer;
  b: TBlock;
begin
  acc := TCollectAcc.Create;
  try
    if not Gather(a, s, acc) then exit(ErrValue);
    if Length(acc.Vals) > 100000 then exit(ErrValue);
    best := 1;
    for i := 0 to High(acc.Vals) do
    begin
      n := 0;
      for j := i to High(acc.Vals) do if acc.Vals[j] = acc.Vals[i] then Inc(n);
      best := Max(best, n);
    end;
    if best = 1 then exit(NAValue);
    SizeBlock(b, Length(acc.Vals), 1);
    found := 0;
    for i := 0 to High(acc.Vals) do
    begin
      n := 0;
      for j := i to High(acc.Vals) do if acc.Vals[j] = acc.Vals[i] then Inc(n);
      if n = best then
      begin
        b.V[found] := NumValue(acc.Vals[i]);
        Inc(found);
      end;
    end;
    b.Rows := found;
    SetLength(b.V, found);
    Result := GiveBlock(s, b);
  finally
    acc.Free;
  end;
end;

{ CEILING.PRECISE, ISO.CEILING and FLOOR.PRECISE: the sign of the step does not matter }
function Precise(const a: TNodeArray; s: TCellSource; up: Boolean): TValue;
var
  x, step: Double;
  bad: TValue;
begin
  if not ArgNumber(a[0], s, x, bad) then exit(bad);
  if not OptNum(a, s, 1, 1, step, bad) then exit(bad);
  if step = 0 then exit(NumValue(0));
  Result := NumValue(Multiple(x, Abs(step), up));
end;

function FnCeilingPrecise(const a: TNodeArray; s: TCellSource): TValue; begin Result := Precise(a, s, True); end;
function FnFloorPrecise(const a: TNodeArray; s: TCellSource): TValue; begin Result := Precise(a, s, False); end;

{ BIN2HEX and the like: through the number, with ten digits of either }
function Rebase(const a: TNodeArray; s: TCellSource; from, into_: Integer): TValue;
var
  t: string;
  n, all: Int64;
  places: Double;
  bad: TValue;
  i: Integer;
begin
  if not ArgString(a[0], s, t, bad) then exit(bad);
  t := Trim(t);
  n := 0;
  if t <> '' then
    if (Length(t) > 10) or not FromBase(t, from, n) then exit(ErrValueOf(ecNum));
  all := 1;
  for i := 1 to 10 do all := all * from;
  if n >= all div 2 then n := n - all;
  all := 1;
  for i := 1 to 10 do all := all * into_;
  if (n < -(all div 2)) or (n >= all div 2) then exit(ErrValueOf(ecNum));
  if n < 0 then exit(StrValue(InBase(all + n, into_)));
  t := InBase(n, into_);
  if (Length(a) > 1) and not IsOmitted(a[1]) then
  begin
    if not ArgNumber(a[1], s, places, bad) then exit(bad);
    if (Trunc(places) < Length(t)) or (places > 10) then exit(ErrValueOf(ecNum));
    t := StringOfChar('0', Trunc(places) - Length(t)) + t;
  end;
  Result := StrValue(t);
end;

function FnBin2Hex(const a: TNodeArray; s: TCellSource): TValue; begin Result := Rebase(a, s, 2, 16); end;
function FnBin2Oct(const a: TNodeArray; s: TCellSource): TValue; begin Result := Rebase(a, s, 2, 8); end;
function FnHex2Bin(const a: TNodeArray; s: TCellSource): TValue; begin Result := Rebase(a, s, 16, 2); end;
function FnHex2Oct(const a: TNodeArray; s: TCellSource): TValue; begin Result := Rebase(a, s, 16, 8); end;
function FnOct2Bin(const a: TNodeArray; s: TCellSource): TValue; begin Result := Rebase(a, s, 8, 2); end;
function FnOct2Hex(const a: TNodeArray; s: TCellSource): TValue; begin Result := Rebase(a, s, 8, 16); end;

{ SHEET([reference or name]) and SHEETS([reference]) }
function FnSheet(const a: TNodeArray; s: TCellSource): TValue;
var
  r1, c1, r2, c2, n, count: Integer;
  t: string;
  bad: TValue;
begin
  s.Active := 0;
  if Length(a) = 0 then n := s.SheetPosition(0, '', count)
  else if RectOf(a[0], s, r1, c1, r2, c2) then n := s.SheetPosition(s.Active, '', count)
  else
  begin
    if not ArgString(a[0], s, t, bad) then exit(bad);
    n := s.SheetPosition(0, t, count);
  end;
  s.Active := 0;
  if n = 0 then exit(NAValue);
  Result := NumValue(n);
end;

function FnSheets(const a: TNodeArray; s: TCellSource): TValue;
var
  count, r1, c1, r2, c2: Integer;
begin
  s.SheetPosition(0, '', count);
  { one reference covers one sheet here }
  if Length(a) > 0 then
    if RectOf(a[0], s, r1, c1, r2, c2) then count := 1 else exit(ErrValueOf(ecRef));
  s.Active := 0;
  Result := NumValue(count);
end;

procedure RegisterLetFunctions;
begin
  RegisterOFFunc('LET', 3, 255, @FnLet);
  RegisterOFFunc('TEXTSPLIT', 2, 6, @FnTextSplit);
  RegisterOFFunc('EXPAND', 2, 4, @FnExpand);
  RegisterOFFunc('WRAPROWS', 2, 3, @FnWrapRows);
  RegisterOFFunc('WRAPCOLS', 2, 3, @FnWrapCols);
  RegisterOFFunc('VALUETOTEXT', 1, 2, @FnValueToText);
  RegisterOFFunc('ARRAYTOTEXT', 1, 2, @FnArrayToText);
  RegisterOFFunc('ENCODEURL', 1, 1, @FnEncodeUrl);
  RegisterOFFunc('MODE.MULT', 1, 255, @FnModeMult);
  RegisterOFFunc('CEILING.PRECISE', 1, 2, @FnCeilingPrecise);
  RegisterOFFunc('ISO.CEILING', 1, 2, @FnCeilingPrecise);
  RegisterOFFunc('FLOOR.PRECISE', 1, 2, @FnFloorPrecise);
  RegisterOFFunc('BIN2HEX', 1, 2, @FnBin2Hex);
  RegisterOFFunc('BIN2OCT', 1, 2, @FnBin2Oct);
  RegisterOFFunc('HEX2BIN', 1, 2, @FnHex2Bin);
  RegisterOFFunc('HEX2OCT', 1, 2, @FnHex2Oct);
  RegisterOFFunc('OCT2BIN', 1, 2, @FnOct2Bin);
  RegisterOFFunc('OCT2HEX', 1, 2, @FnOct2Hex);
  RegisterOFFunc('SHEET', 0, 1, @FnSheet);
  RegisterOFFunc('SHEETS', 0, 1, @FnSheets);
end;
