{ included by uFnOpen: LET, the text splitting and block shaping functions, and a few odds and ends }

{ what a name of LET or a parameter is given: cells, a block of values, a LAMBDA, or nothing }
type
  TGiven = record
    IsRef, Omitted: Boolean;
    Sheet, R1, C1, R2, C2: Integer;
    Block: TBlock;
    Lambda: TObject;
  end;

function GivenBlock(const b: TBlock): TGiven;
begin
  Result := Default(TGiven);
  Result.Block := b;
end;

function GivenValue(const v: TValue): TGiven;
var
  b: TBlock;
begin
  SizeBlock(b, 1, 1);
  b.V[0] := v;
  Result := GivenBlock(b);
end;

{ an argument worked out, before any of the names it may use are covered by new ones }
function Prepare(node: TNode; s: TCellSource; out g: TGiven): Boolean;
var
  parts: TNodeArray;
  old: Integer;
begin
  g := Default(TGiven);
  Result := True;
  if IsOmitted(node) then
  begin
    g := GivenValue(EmptyValue);
    g.Omitted := True;
    exit;
  end;
  if LambdaParts(node, s, g.Lambda, parts) then exit;
  old := s.Active;
  s.Active := 0;
  if RectOf(node, s, g.R1, g.C1, g.R2, g.C2) then
  begin
    g.IsRef := True;
    g.Sheet := s.Active;
  end
  else Result := ArgBlock(node, s, g.Block);
  s.Active := old;
end;

{ the caller puts s.Binds and s.Arrays back to their lengths }
procedure BindGiven(const name: string; const g: TGiven; s: TCellSource);
begin
  if g.Lambda <> nil then s.Bind(name, 0, 1, 1, 1, 1)
  else if g.IsRef then s.Bind(name, g.Sheet, g.R1, g.C1, g.R2, g.C2)
  else
  begin
    { worked out once, and lent to the source as a block of its own }
    SetLength(s.Arrays, Length(s.Arrays) + 1);
    s.Arrays[High(s.Arrays)].Rows := g.Block.Rows;
    s.Arrays[High(s.Arrays)].Cols := g.Block.Cols;
    s.Arrays[High(s.Arrays)].V := g.Block.V;
    s.Bind(name, -Length(s.Arrays), 1, 1, g.Block.Rows, g.Block.Cols);
  end;
  s.Binds[High(s.Binds)].Lambda := g.Lambda;
  s.Binds[High(s.Binds)].Omitted := g.Omitted;
end;

{ what LET and a call give: the calculation, where its names stand for what they were given }
function BoundResult(body: TNode; s: TCellSource): TValue;
var
  r1, c1, r2, c2: Integer;
begin
  s.Active := 0;
  { a result that is a block of its own gives its first where one cell asks }
  if not s.ArrayMode and RectOf(body, s, r1, c1, r2, c2) and ((r1 <> r2) or (c1 <> c2)) then
    Result := s.CellValue(r1, c1)
  else
    Result := body.Eval(s);
end;

{ LET(name; value; ... ; result): each name stands for its value in what follows }
function FnLet(const a: TNodeArray; s: TCellSource): TValue;
var
  i, held, arrays, old: Integer;
  g: TGiven;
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
      if not Prepare(a[2 * i + 1], s, g) then exit(ErrValue);
      BindGiven(name, g, s);
    end;
    Result := BoundResult(a[High(a)], s);
  finally
    SetLength(s.Binds, held);
    SetLength(s.Arrays, arrays);
    s.Active := old;
  end;
end;

{ ---------------------------------------------------------------- LAMBDA }

const
  CallLimit = 512;           { how many calls may be open, one inside another }

{ parts are the arguments of a LAMBDA: its parameters, then its calculation }
function BindCall(const parts: TNodeArray; const given: array of TGiven; s: TCellSource): Boolean;
var
  i: Integer;
  name: string;
  g: TGiven;
begin
  Result := Length(given) <= High(parts);
  if not Result then exit;
  for i := 0 to High(parts) - 1 do
  begin
    name := NodeName(parts[i]);
    if name = '' then exit(False);
    if i <= High(given) then BindGiven(name, given[i], s)
    else
    begin
      g := GivenValue(EmptyValue);
      g.Omitted := True;
      BindGiven(name, g, s);
    end;
  end;
end;

{ a call written in a formula }
function CallLambda(const parts, args: TNodeArray; s: TCellSource): TValue;
var
  given: array of TGiven;
  i, held, arrays, old: Integer;
begin
  if (s.CallDepth >= CallLimit) or (Length(parts) = 0) then exit(ErrValueOf(ecNum));
  SetLength(given, Length(args));
  for i := 0 to High(args) do
    if not Prepare(args[i], s, given[i]) then exit(ErrValue);
  held := Length(s.Binds);
  arrays := Length(s.Arrays);
  old := s.Active;
  Inc(s.CallDepth);
  try
    if not BindCall(parts, given, s) then exit(ErrValue);
    Result := BoundResult(parts[High(parts)], s);
  finally
    Dec(s.CallDepth);
    SetLength(s.Binds, held);
    SetLength(s.Arrays, arrays);
    s.Active := old;
  end;
end;

{ a call made by MAP and its like: the whole block the calculation gives }
function Apply(const parts: TNodeArray; const given: array of TGiven; s: TCellSource; out b: TBlock): Boolean;
var
  held, arrays, old: Integer;
begin
  b := Default(TBlock);
  if (s.CallDepth >= CallLimit) or (Length(parts) = 0) then exit(False);
  held := Length(s.Binds);
  arrays := Length(s.Arrays);
  old := s.Active;
  Inc(s.CallDepth);
  try
    Result := BindCall(parts, given, s);
    if Result then
    begin
      s.Active := 0;
      Result := ArgBlock(parts[High(parts)], s, b);
    end;
  finally
    Dec(s.CallDepth);
    SetLength(s.Binds, held);
    SetLength(s.Arrays, arrays);
    s.Active := old;
  end;
end;

{ one value out of a call: a block where one value is wanted is an error }
function ApplyOne(const parts: TNodeArray; const given: array of TGiven; s: TCellSource): TValue;
var
  b: TBlock;
begin
  if not Apply(parts, given, s, b) or (Length(b.V) <> 1) then exit(ErrValue);
  Result := b.V[0];
end;

function LambdaArg(node: TNode; s: TCellSource; out parts: TNodeArray): Boolean;
var
  def: TObject;
begin
  Result := LambdaParts(node, s, def, parts);
end;

{ a LAMBDA that is not called has no value to show }
function FnLambda(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := ErrValue;
end;

function FnIsOmitted(const a: TNodeArray; s: TCellSource): TValue;
var
  i: Integer;
  name: string;
begin
  name := NodeName(a[0]);
  for i := High(s.Binds) downto 0 do
    if SameText(s.Binds[i].Name, name) then exit(NumValue(Ord(s.Binds[i].Omitted)));
  Result := NumValue(0);
end;

{ MAP(array; ...; LAMBDA): the calculation for each element }
function FnMap(const a: TNodeArray; s: TCellSource): TValue;
var
  parts: TNodeArray;
  blocks: array of TBlock;
  given: array of TGiven;
  y: TBlock;
  i, r, c, n: Integer;
begin
  n := High(a);
  if not LambdaArg(a[n], s, parts) then exit(ErrValue);
  SetLength(blocks, n);
  SetLength(given, n);
  for i := 0 to n - 1 do
    if not ArgBlock(a[i], s, blocks[i]) then exit(ErrValue);
  SizeBlock(y, blocks[0].Rows, blocks[0].Cols);
  for r := 0 to y.Rows - 1 do
    for c := 0 to y.Cols - 1 do
    begin
      for i := 0 to n - 1 do
        if (r < blocks[i].Rows) and (c < blocks[i].Cols) then given[i] := GivenValue(At_(blocks[i], r, c))
        else given[i] := GivenValue(NAValue);
      y.V[r * y.Cols + c] := ApplyOne(parts, given, s);
    end;
  Result := GiveBlock(s, y);
end;

{ REDUCE([start]; array; LAMBDA(so far; value)) and SCAN, which keeps what there was at each step }
function Fold(const a: TNodeArray; s: TCellSource; keep: Boolean): TValue;
var
  parts: TNodeArray;
  x, acc, next, y: TBlock;
  given: array[0..1] of TGiven;
  i: Integer;
begin
  if not LambdaArg(a[2], s, parts) then exit(ErrValue);
  if not ArgBlock(a[1], s, x) then exit(ErrValue);
  if IsOmitted(a[0]) then
  begin
    SizeBlock(acc, 1, 1);
    acc.V[0] := EmptyValue;
  end
  else if not ArgBlock(a[0], s, acc) then exit(ErrValue);
  if keep then SizeBlock(y, x.Rows, x.Cols);
  for i := 0 to High(x.V) do
  begin
    given[0] := GivenBlock(acc);
    given[1] := GivenValue(x.V[i]);
    if not Apply(parts, given, s, next) then exit(ErrValue);
    acc := next;
    if keep then
    begin
      if Length(acc.V) <> 1 then exit(ErrValue);
      y.V[i] := acc.V[0];
    end;
  end;
  if keep then Result := GiveBlock(s, y)
  else if Length(acc.V) = 1 then Result := acc.V[0]
  else Result := GiveBlock(s, acc);
end;

function FnReduce(const a: TNodeArray; s: TCellSource): TValue; begin Result := Fold(a, s, False); end;
function FnScan(const a: TNodeArray; s: TCellSource): TValue; begin Result := Fold(a, s, True); end;

{ BYROW(array; LAMBDA(row)) and BYCOL: one answer for each }
function ByLine(const a: TNodeArray; s: TCellSource; rows: Boolean): TValue;
var
  parts: TNodeArray;
  x, line, y: TBlock;
  given: array[0..0] of TGiven;
  i, j, n: Integer;
begin
  if not LambdaArg(a[1], s, parts) then exit(ErrValue);
  if not ArgBlock(a[0], s, x) then exit(ErrValue);
  if rows then begin n := x.Rows; SizeBlock(y, n, 1); end
  else begin n := x.Cols; SizeBlock(y, 1, n); end;
  for i := 0 to n - 1 do
  begin
    if rows then SizeBlock(line, 1, x.Cols) else SizeBlock(line, x.Rows, 1);
    for j := 0 to High(line.V) do
      if rows then line.V[j] := At_(x, i, j) else line.V[j] := At_(x, j, i);
    given[0] := GivenBlock(line);
    y.V[i] := ApplyOne(parts, given, s);
  end;
  Result := GiveBlock(s, y);
end;

function FnByRow(const a: TNodeArray; s: TCellSource): TValue; begin Result := ByLine(a, s, True); end;
function FnByCol(const a: TNodeArray; s: TCellSource): TValue; begin Result := ByLine(a, s, False); end;

{ MAKEARRAY(rows; columns; LAMBDA(row; column)) }
function FnMakeArray(const a: TNodeArray; s: TCellSource): TValue;
var
  parts: TNodeArray;
  rows, cols: Double;
  bad: TValue;
  y: TBlock;
  given: array[0..1] of TGiven;
  r, c: Integer;
begin
  if not ArgNumber(a[0], s, rows, bad) or not ArgNumber(a[1], s, cols, bad) then exit(bad);
  if not LambdaArg(a[2], s, parts) then exit(ErrValue);
  if (rows < 1) or (cols < 1) or (Trunc(rows) * Trunc(cols) > 100000) then exit(ErrValue);
  SizeBlock(y, Trunc(rows), Trunc(cols));
  for r := 0 to y.Rows - 1 do
    for c := 0 to y.Cols - 1 do
    begin
      given[0] := GivenValue(NumValue(r + 1));
      given[1] := GivenValue(NumValue(c + 1));
      y.V[r * y.Cols + c] := ApplyOne(parts, given, s);
    end;
  Result := GiveBlock(s, y);
end;

{ A1# : the block spilled from a cell }
function RefAnchor(const a: TNodeArray; s: TCellSource; out r1, c1, r2, c2: Integer): Boolean;
var
  rows, cols: Integer;
begin
  Result := RectOf(a[0], s, r1, c1, r2, c2) and (r1 = r2) and (c1 = c2) and s.SpillExtent(r1, c1, rows, cols);
  if not Result then exit;
  r2 := r1 + rows - 1;
  c2 := c1 + cols - 1;
end;

function FnAnchorArray(const a: TNodeArray; s: TCellSource): TValue;
var
  t: TTable;
  b: TBlock;
  r1, c1, r2, c2, sheet: Integer;
begin
  if not RefAnchor(a, s, r1, c1, r2, c2) then exit(ErrValueOf(ecRef));
  if (r1 = r2) and (c1 = c2) then exit(s.CellValue(r1, c1));
  sheet := s.Active;
  SizeBlock(b, r2 - r1 + 1, c2 - c1 + 1);
  for r2 := 0 to b.Rows - 1 do
    for c2 := 0 to b.Cols - 1 do
    begin
      s.Active := sheet;
      b.V[r2 * b.Cols + c2] := s.CellValue(r1 + r2, c1 + c2);
    end;
  Result := GiveBlock(s, b);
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
