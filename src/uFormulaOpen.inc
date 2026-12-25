{ The OpenFormula reader: included by uFormula.pas (it builds the same formula tree as the
  classic reader).  Text such as  =SUM(A1:B2;Sheet2.C3)*2%  ; the ODF form with square brackets
  ( [.A1:.B2], [$Sheet1.A1] ) is read too. }

type
  TOParser = class
  private
    S: string;
    P: Integer;
    Pool: TList;
    H: TParser;                  { the classic reader's pieces: cell addresses and numbers }
    Locals: array of string;     { the names of the LET and LAMBDA being read, which may be called }
    procedure Fail(at: Integer);
    function New(n: TNode): TNode;
    procedure SkipWs;
    function Peek: Char;
    function Binary(const op: string; l, r: TNode): TNode;
    function ParseCmp: TNode;
    function ParseConcat: TNode;
    function ParseAdd: TNode;
    function ParseMul: TNode;
    function ParsePow: TNode;
    function ParseUnary: TNode;
    function ParsePostfix: TNode;
    function ParseArgs: TNodeArray;
    function IsLocal(const name: string): Boolean;
    function ParsePrimary: TNode;
    function SpanAt(out first, last: Integer): Boolean;
    function LinesAt(out rg: TRangeNode; bracket: Boolean): Boolean;
    function ParseString: TNode;
    function ParseArray: TNode;
    function ParseRefOrName: TNode;
    function ParseBracket: TNode;
    function TableName(start, bracket: Integer): TNode;
    function CallFunc(const name: string; start: Integer): TNode;
    function MayJoin(node: TNode): Boolean;
    function Anchored(node: TNode): TNode;
    function RefAt(out ref: TRefNode; bracket: Boolean): Boolean;
    function FuncNamed(const name: string): TFuncNode;
  public
    constructor Create(const text: string; apool: TList);
    destructor Destroy; override;
    function Parse: TNode;
  end;

constructor TOParser.Create(const text: string; apool: TList);
begin
  inherited Create;
  S := text;
  Pool := apool;
  P := 1;
  H := TParser.Create(text, apool);
end;

destructor TOParser.Destroy;
begin
  H.Free;
  inherited Destroy;
end;

procedure TOParser.Fail(at: Integer);
var
  e: EFormula;
begin
  e := EFormula.Create('invalid formula');
  e.Pos := at;
  raise e;
end;

function TOParser.New(n: TNode): TNode;
begin
  Pool.Add(n);
  Result := n;
end;

procedure TOParser.SkipWs;
begin
  while (P <= Length(S)) and (S[P] in [' ', #9, #10, #13]) do Inc(P);
end;

function TOParser.Peek: Char;
begin
  SkipWs;
  if P <= Length(S) then Result := S[P] else Result := #0;
end;

function TOParser.Binary(const op: string; l, r: TNode): TNode;
var
  b: TBinaryNode;
begin
  b := TBinaryNode.Create;
  New(b);
  b.Op := op;
  b.Left := l;
  b.Right := r;
  Result := b;
end;

function TOParser.Parse: TNode;
begin
  if (S = '') or (S[1] <> '=') then Fail(1);
  P := 2;
  Result := ParseCmp;
  SkipWs;
  if P <= Length(S) then Fail(P);
end;

function TOParser.ParseCmp: TNode;
var
  op: string;
begin
  Result := ParseConcat;
  repeat
    SkipWs;
    op := '';
    if P <= Length(S) then
      case S[P] of
        '=': op := '=';
        '<':
          if (P < Length(S)) and (S[P + 1] = '>') then op := '<>'
          else if (P < Length(S)) and (S[P + 1] = '=') then op := '<='
          else op := '<';
        '>':
          if (P < Length(S)) and (S[P + 1] = '=') then op := '>=' else op := '>';
      end;
    if op = '' then break;
    Inc(P, Length(op));
    Result := Binary(op, Result, ParseConcat);
  until False;
end;

function TOParser.ParseConcat: TNode;
begin
  Result := ParseAdd;
  while Peek = '&' do
  begin
    Inc(P);
    Result := Binary('&', Result, ParseAdd);
  end;
end;

function TOParser.ParseAdd: TNode;
var
  c: Char;
begin
  Result := ParseMul;
  repeat
    c := Peek;
    if (c <> '+') and (c <> '-') then break;
    Inc(P);
    Result := Binary(c, Result, ParseMul);
  until False;
end;

function TOParser.ParseMul: TNode;
var
  c: Char;
begin
  Result := ParsePow;
  repeat
    c := Peek;
    if (c <> '*') and (c <> '/') then break;
    Inc(P);
    Result := Binary(c, Result, ParsePow);
  until False;
end;

function TOParser.ParsePow: TNode;
begin
  Result := ParseUnary;
  while Peek = '^' do
  begin
    Inc(P);
    Result := Binary('^', Result, ParseUnary);
  end;
end;

function TOParser.ParseUnary: TNode;
var
  u: TUnaryNode;
  operand: TNode;
  c: Char;
begin
  c := Peek;
  if (c = '-') or (c = '+') then
  begin
    Inc(P);
    operand := ParseUnary();
    u := TUnaryNode.Create;
    New(u);
    u.Op := c;
    u.Operand := operand;
    exit(u);
  end;
  Result := ParsePostfix;
end;

function TOParser.MayJoin(node: TNode): Boolean;
begin
  Result := (node is TRefNode) or (node is TRangeNode) or (node is TNameNode) or (node is TJoinNode) or
    ((node is TFuncNode) and Assigned(Funcs[TFuncNode(node).Def].Ref));
end;

function TOParser.Anchored(node: TNode): TNode;
var
  f: TFuncNode;
begin
  f := FuncNamed('ANCHORARRAY');
  if f = nil then Fail(P);
  SetLength(f.Args, 1);
  f.Args[0] := node;
  Result := f;
end;

function TOParser.IsLocal(const name: string): Boolean;
var
  i: Integer;
begin
  for i := High(Locals) downto 0 do
    if SameText(Locals[i], name) then exit(True);
  Result := False;
end;

{ the arguments of a call, P just past the ( }
function TOParser.ParseArgs: TNodeArray;
var
  arg: TNode;
begin
  Result := nil;
  if Peek = ')' then
  begin
    Inc(P);
    exit;
  end;
  repeat
    if (Peek = ';') or (Peek = ',') or (Peek = ')') then
    begin
      arg := TOmittedNode.Create;
      New(arg);
    end
    else
      arg := ParseCmp;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := arg;
    if (Peek = ';') or (Peek = ',') then
      Inc(P)
    else if Peek = ')' then
    begin
      Inc(P);
      break;
    end
    else
      Fail(P);
  until False;
end;

function TOParser.ParsePostfix: TNode;
var
  u: TUnaryNode;
  join: TJoinNode;
  call: TCallNode;
begin
  Result := ParsePrimary;
  repeat
    { A1# : the block spilled from A1 (no space before the #) }
    if (P <= Length(S)) and (S[P] = '#') and (Result is TRefNode) then
    begin
      Inc(P);
      Result := Anchored(Result);
    end
    { a reference joined to another: A1:INDEX(A:A;5), INDEX(..):INDEX(..) }
    else if (Peek = ':') and MayJoin(Result) then
    begin
      Inc(P);
      join := TJoinNode.Create;
      New(join);
      join.Left := Result;
      join.Right := ParsePrimary;
      if not MayJoin(join.Right) then Fail(P);
      Result := join;
    end
    { LAMBDA(x; x+1)(2) }
    else if (Peek = '(') and ((Result is TCallNode) or (LambdaNode(Result) <> nil)) then
    begin
      call := TCallNode.Create;
      New(call);
      call.Target := Result;
      Inc(P);
      call.Args := ParseArgs;
      Result := call;
    end
    else break;
  until False;
  while Peek = '%' do
  begin
    Inc(P);
    u := TUnaryNode.Create;
    New(u);
    u.Op := '%';
    u.Operand := Result;
    Result := u;
  end;
end;

function TOParser.ParseString: TNode;
var
  n: TStrNode;
  t: string;
begin
  Inc(P);
  t := '';
  while True do
  begin
    if P > Length(S) then Fail(P);
    if S[P] = '"' then
    begin
      if (P < Length(S)) and (S[P + 1] = '"') then
      begin
        t := t + '"';
        Inc(P, 2);
        continue;
      end;
      Inc(P);
      break;
    end;
    t := t + S[P];
    Inc(P);
  end;
  n := TStrNode.Create;
  New(n);
  n.Value := t;
  Result := n;
end;

function TOParser.FuncNamed(const name: string): TFuncNode;
var
  i: Integer;
begin
  { the prefixes files put before the newer functions }
  if Copy(name, 1, 12) = '_XLFN._XLWS.' then i := FindOFFunc(Copy(name, 13, MaxInt))
  else if Copy(name, 1, 6) = '_XLFN.' then i := FindOFFunc(Copy(name, 7, MaxInt))
  else if Copy(name, 1, 14) = 'COM.MICROSOFT.' then i := FindOFFunc(Copy(name, 15, MaxInt))
  else if Copy(name, 1, 7) = 'LEGACY.' then i := FindOFFunc(Copy(name, 8, MaxInt))
  else if name = 'B' then i := FindOFFunc('BINOM.DIST.RANGE')
  else if name = 'FORMULA' then i := FindOFFunc('FORMULATEXT')
  else i := FindOFFunc(name);
  if i < 0 then exit(nil);
  Result := TFuncNode.Create;
  New(Result);
  Result.Def := i;
end;

function TOParser.CallFunc(const name: string; start: Integer): TNode;
var
  f: TFuncNode;
  arg: TNode;
  call: TCallNode;
  lambda, naming: Boolean;
  held: Integer;
begin
  f := FuncNamed(name);
  if f = nil then
  begin
    { not a function: a LAMBDA, when a name of that kind is known here }
    if not (IsLocal(name) or LambdaNoted(name)) then Fail(start);
    call := TCallNode.Create;
    New(call);
    call.Name := name;
    Inc(P);
    call.Args := ParseArgs;
    exit(call);
  end;
  lambda := Funcs[f.Def].OFName = 'LAMBDA';
  naming := lambda or (Funcs[f.Def].OFName = 'LET');
  held := Length(Locals);
  { P is at the ( }
  Inc(P);
  if Peek = ')' then
    Inc(P)
  else
    repeat
      if (Peek = ';') or (Peek = ',') or (Peek = ')') then
      begin
        arg := TOmittedNode.Create;
        New(arg);
      end
      else
        arg := ParseCmp;
      SetLength(f.Args, Length(f.Args) + 1);
      f.Args[High(f.Args)] := arg;
      if (Peek = ';') or (Peek = ',') then
      begin
        Inc(P);
        { what LAMBDA and LET name may be called further on }
        if naming and (arg is TNameNode) and (lambda or Odd(Length(f.Args))) then
        begin
          SetLength(Locals, Length(Locals) + 1);
          Locals[High(Locals)] := TNameNode(arg).Name;
        end;
      end
      else if Peek = ')' then
      begin
        Inc(P);
        break;
      end
      else
        Fail(P);
    until False;
  SetLength(Locals, held);
  if (Length(f.Args) < Funcs[f.Def].MinArgs) or (Length(f.Args) > Funcs[f.Def].MaxArgs) then Fail(start);
  Result := f;
end;

{ [Sheet.]ref at P (inside brackets a sheet-less reference starts with a dot) }
function TOParser.RefAt(out ref: TRefNode; bracket: Boolean): Boolean;
var
  sid: Integer;
begin
  Result := False;
  ref := nil;
  sid := 0;
  H.P := P;
  if bracket and (P <= Length(S)) and (S[P] = '.') then
    H.P := P + 1
  else if (P <= Length(S)) and (S[P] <> '.') then
    H.TrySheet(sid);
  if not H.TryRef(ref) then exit;
  ref.Sheet := sid;
  P := H.P;
  Result := True;
end;

{ Jan:Dec. or 'Jan 1:Dec'. at P: two sheets named as one.  P is left after the point }
function TOParser.SpanAt(out first, last: Integer): Boolean;
var
  q, colon: Integer;
  n: string;

  function Word: string;
  var
    st: Integer;
  begin
    st := q;
    while (q <= Length(S)) and (S[q] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) do Inc(q);
    Result := Copy(S, st, q - st);
  end;

begin
  Result := False;
  first := 0;
  last := 0;
  if (SheetDirectory = nil) or (P > Length(S)) then exit;
  q := P;
  if S[q] = '''' then
  begin
    Inc(q);
    n := '';
    while q <= Length(S) do
    begin
      if S[q] = '''' then
      begin
        if (q < Length(S)) and (S[q + 1] = '''') then begin n := n + ''''; Inc(q, 2); continue; end;
        break;
      end;
      n := n + S[q];
      Inc(q);
    end;
    Inc(q);
    colon := Pos(':', n);
    { (a ':' is in no sheet's name; one of another file has its drive's) }
    if (colon = 0) or (Pos('[', n) > 0) or (Pos('/', n) > 0) then exit;
    first := SheetDirectory.IdOf(Copy(n, 1, colon - 1));
    last := SheetDirectory.IdOf(Copy(n, colon + 1, MaxInt));
  end
  else
  begin
    n := Word;
    if (n = '') or (q > Length(S)) or (S[q] <> ':') then exit;
    Inc(q);
    first := SheetDirectory.IdOf(n);
    n := Word;
    if n = '' then exit;
    last := SheetDirectory.IdOf(n);
  end;
  if (first = 0) or (last = 0) or (q > Length(S)) or (S[q] <> '.') then exit;
  P := q + 1;
  Result := True;
end;

{ whole columns or rows at P: A:C, $2:$5, Sheet2.B:B; inside brackets .A:.C.  The full side is held as fixed, so that
  copying leaves it alone }
function TOParser.LinesAt(out rg: TRangeNode; bracket: Boolean): Boolean;
var
  q, sid, n1, n2: Integer;
  cols1, cols2, abs1, abs2: Boolean;
  a, b: TRefNode;

  function Line(out n: Integer; out isCol, fixed: Boolean): Boolean;
  var
    count: Integer;
  begin
    n := 0;
    count := 0;
    fixed := (q <= Length(S)) and (S[q] = '$');
    if fixed then Inc(q);
    isCol := (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z']);
    while (q <= Length(S)) and (count <= MaxRowDigits) and
      ((isCol and (UpCase(S[q]) in ['A'..'Z'])) or (not isCol and (S[q] in ['0'..'9']))) do
    begin
      if isCol then n := n * 26 + Ord(UpCase(S[q])) - 64 else n := n * 10 + Ord(S[q]) - 48;
      Inc(q);
      Inc(count);
      if isCol and (count > MaxColLetters) then exit(False);
    end;
    if isCol then Result := (count > 0) and (n <= MaxCol) else Result := (count > 0) and (n >= 1) and (n <= MaxRow);
  end;

  function Node(r, c: Integer; absR, absC: Boolean): TRefNode;
  begin
    Result := TRefNode.Create;
    New(Result);
    Result.Sheet := sid;
    Result.Row := r;
    Result.Col := c;
    Result.AbsRow := absR;
    Result.AbsCol := absC;
  end;

begin
  Result := False;
  rg := nil;
  sid := 0;
  H.P := P;
  if bracket and (P <= Length(S)) and (S[P] = '.') then H.P := P + 1
  else if (P <= Length(S)) and (S[P] <> '.') then H.TrySheet(sid);
  q := H.P;
  if not Line(n1, cols1, abs1) then exit;
  if (q > Length(S)) or (S[q] <> ':') then exit;
  Inc(q);
  if bracket and (q <= Length(S)) and (S[q] = '.') then Inc(q);
  if not Line(n2, cols2, abs2) or (cols1 <> cols2) then exit;
  if (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9', '_', '(', '.']) then exit;
  if n2 < n1 then
  begin
    n1 := n1 + n2; n2 := n1 - n2; n1 := n1 - n2;
  end;
  if cols1 then
  begin
    a := Node(1, n1, True, abs1);
    b := Node(MaxRow, n2, True, abs2);
  end
  else
  begin
    a := Node(n1, 1, abs1, True);
    b := Node(n2, MaxCol, abs2, True);
  end;
  rg := TRangeNode.Create;
  New(rg);
  rg.A := a;
  rg.B := b;
  P := q;
  Result := True;
end;

function TOParser.ParseRefOrName: TNode;
var
  ref, ref2: TRefNode;
  rg: TRangeNode;
  q, start: Integer;
  id: string;
  r, c: Integer;
  f: TFuncNode;
  span: TSpanNode;
begin
  start := P;
  { an identifier followed by ( is a function }
  q := P;
  while (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9', '_', '.']) do Inc(q);
  id := UpperCase(Copy(S, P, q - P));
  while (q <= Length(S)) and (S[q] in [' ', #9, #10, #13]) do Inc(q);
  if (id <> '') and (q <= Length(S)) and (S[q] = '(') and (S[start] <> '$') then
  begin
    P := q;
    exit(CallFunc(id, start));
  end;
  { Table1[Column]: held as a name, which whoever looks it up takes apart }
  { (a table's name may have letters of any language) }
  q := start;
  while (q <= Length(S)) and (S[q] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '\', #128..#255]) do Inc(q);
  if (q > start) and (q <= Length(S)) and (S[q] = '[') then exit(TableName(start, q));
  if (id = 'TRUE') or (id = 'FALSE') then
  begin
    f := FuncNamed(id);
    if f = nil then Fail(start);
    P := start + Length(id);
    exit(f);
  end;
  if SpanAt(r, c) then
  begin
    span := TSpanNode.Create;
    New(span);
    span.First := r;
    span.Last := c;
    span.Inner := ParseRefOrName();
    if not (((span.Inner is TRefNode) and (TRefNode(span.Inner).Sheet = 0)) or
       ((span.Inner is TRangeNode) and (TRangeNode(span.Inner).A.Sheet = 0))) then Fail(start);
    exit(span);
  end;
  if LinesAt(rg, False) then exit(rg);
  if RefAt(ref, False) then
  begin
    if Peek = ':' then
    begin
      q := P;
      Inc(P);
      { (not a second cell: a function that gives a reference, joined further out) }
      if not RefAt(ref2, False) then
      begin
        P := q;
        exit(ref);
      end;
      if (ref2.Sheet <> 0) and (ref2.Sheet <> ref.Sheet) then Fail(start);
      ref2.Sheet := ref.Sheet;
      rg := TRangeNode.Create;
      New(rg);
      r := ref.Row; c := ref.Col;
      if ref2.Row < r then begin ref.Row := ref2.Row; ref2.Row := r; end;
      if ref2.Col < c then begin ref.Col := ref2.Col; ref2.Col := c; end;
      rg.A := ref;
      rg.B := ref2;
      exit(rg);
    end;
    exit(ref);
  end;
  { a name }
  if (id = '') or (Pos('.', id) > 0) or not (id[1] in ['A'..'Z', '_']) then Fail(start);
  P := start + Length(id);
  Result := New(TNameNode.Create);
  TNameNode(Result).Name := id;
end;

function TOParser.TableName(start, bracket: Integer): TNode;
var
  e: Integer;
  ref: TTableRef;
  text: string;
begin
  e := BracketEnd(S, bracket);
  if e = 0 then Fail(bracket);
  text := Copy(S, start, e - start);
  if not ParseTableRef(text, ref) then Fail(start);
  P := e;
  Result := New(TNameNode.Create);
  TNameNode(Result).Name := text;
end;

{ [.A1]  [.A1:.B2]  [$Sheet1.A1:.B2]  [Sheet1.A1:Sheet1.B2] }
function TOParser.ParseBracket: TNode;
var
  ref, ref2: TRefNode;
  rg: TRangeNode;
  start, r, c: Integer;
  span: TSpanNode;
begin
  start := P;
  { [@Column], inside the table itself }
  if (P < Length(S)) and (S[P + 1] = '@') then exit(TableName(start, start));
  Inc(P);
  if LinesAt(rg, True) then
  begin
    if (P > Length(S)) or (S[P] <> ']') then Fail(P);
    Inc(P);
    exit(rg);
  end;
  if not RefAt(ref, True) then Fail(P);
  Result := ref;
  if (P <= Length(S)) and (S[P] = ':') then
  begin
    Inc(P);
    if not RefAt(ref2, True) then Fail(P);
    if ref2.Sheet = 0 then ref2.Sheet := ref.Sheet;
    if (ref2.Sheet <> ref.Sheet) and (ref.Sheet <> 0) then
    begin
      { [Jan.B5:Dec.B5], as .ods files write a span of sheets }
      span := TSpanNode.Create;
      New(span);
      span.First := ref.Sheet;
      span.Last := ref2.Sheet;
      ref.Sheet := 0;
      ref2.Sheet := 0;
      if (ref2.Row <> ref.Row) or (ref2.Col <> ref.Col) then
      begin
        rg := TRangeNode.Create;
        New(rg);
        rg.A := ref;
        rg.B := ref2;
        span.Inner := rg;
      end
      else span.Inner := ref;
      if (P > Length(S)) or (S[P] <> ']') then Fail(P);
      Inc(P);
      exit(span);
    end;
    if ref2.Sheet <> ref.Sheet then Fail(start);
    rg := TRangeNode.Create;
    New(rg);
    r := ref.Row; c := ref.Col;
    if ref2.Row < r then begin ref.Row := ref2.Row; ref2.Row := r; end;
    if ref2.Col < c then begin ref.Col := ref2.Col; ref2.Col := c; end;
    rg.A := ref;
    rg.B := ref2;
    Result := rg;
  end;
  if (P > Length(S)) or (S[P] <> ']') then Fail(P);
  Inc(P);
end;

function TOParser.ParsePrimary: TNode;
var
  paren: TParenNode;
  err: TErrNode;
  lines: TRangeNode;
  w: string;
begin
  SkipWs;
  if P > Length(S) then Fail(P);
  if S[P] = '#' then
    for w in ErrorNames do
      if SameText(Copy(S, P, Length(w)), w) then
      begin
        err := TErrNode.Create;
        New(err);
        err.Name := w;
        Inc(P, Length(w));
        exit(err);
      end;
  case S[P] of
    '0'..'9':
      if LinesAt(lines, False) then Result := lines
      else
      begin
        H.P := P;
        Result := H.ParseNumber;
        P := H.P;
      end;
    '.':
      if (P < Length(S)) and (S[P + 1] in ['0'..'9']) then
      begin
        H.P := P;
        Result := H.ParseNumber;
        P := H.P;
      end
      else
        Fail(P);
    '"': Result := ParseString;
    '(':
      begin
        Inc(P);
        paren := TParenNode.Create;
        New(paren);
        paren.Inner := ParseCmp;
        if Peek <> ')' then Fail(P);
        Inc(P);
        Result := paren;
      end;
    '[': Result := ParseBracket;
    '{': Result := ParseArray;
    '$', 'A'..'Z', 'a'..'z', '_', '''', #128..#255: Result := ParseRefOrName;
  else
    Fail(P);
  end;
end;

{ an array written out: constants only, columns apart by ',' and rows by ';' or '|' (with '|' there, ';' parts the
  columns, as OpenDocument files have it) }
function TOParser.ParseArray: TNode;
var
  a: TArrayNode;
  n, inRow, start, i: Integer;
  x: TValue;
  fileForm_: Boolean;
  name: string;
  minus, quoted: Boolean;
begin
  a := TArrayNode.Create;
  New(a);
  { which of the two ways of writing it this is }
  fileForm_ := False;
  quoted := False;
  i := P + 1;
  while (i <= Length(S)) and (quoted or (S[i] <> '}')) do
  begin
    if S[i] = '"' then quoted := not quoted
    else if (S[i] = '|') and not quoted then fileForm_ := True;
    Inc(i);
  end;
  Inc(P);
  n := 0;
  inRow := 0;
  a.Rows := 0;
  a.Cols := 0;
  repeat
    SkipWs;
    start := P;
    minus := False;
    while (P <= Length(S)) and (S[P] in ['-', '+']) do
    begin
      if S[P] = '-' then minus := not minus;
      Inc(P);
      SkipWs;
    end;
    if P > Length(S) then Fail(P);
    if S[P] in ['0'..'9', '.'] then
    begin
      H.P := P;
      x := NumValue(TNumNode(H.ParseNumber).Value);
      P := H.P;
      if minus then x.Num := -x.Num;
    end
    else if P > start then Fail(P)
    else if S[P] = '"' then x := StrValue(TStrNode(ParseString).Value)
    else
    begin
      name := '';
      while (P <= Length(S)) and (S[P] in ['A'..'Z', 'a'..'z', '#', '/', '0'..'9', '!', '?', '_']) do
      begin
        name := name + UpCase(S[P]);
        Inc(P);
      end;
      if (name = 'TRUE') or (name = 'FALSE') then
      begin
        x := NumValue(Ord(name = 'TRUE'));
        x.IsBool := True;
        if Copy(S, P, 2) = '()' then Inc(P, 2);
      end
      else if name = '#N/A' then x := NAValue
      else if name = '#DIV/0!' then x := ErrValueOf(ecDiv0)
      else if name = '#VALUE!' then x := ErrValueOf(ecGeneric)
      else if name = '#REF!' then x := ErrValueOf(ecRef)
      else if name = '#NUM!' then x := ErrValueOf(ecNum)
      else if name = '#NAME?' then x := ErrValueOf(ecName)
      else Fail(start);
    end;
    if n >= 65536 then Fail(P);
    SetLength(a.V, n + 1);
    a.V[n] := x;
    Inc(n);
    Inc(inRow);
    SkipWs;
    if P > Length(S) then Fail(P);
    if (S[P] = '|') or (S[P] = '}') or ((S[P] = ';') and not fileForm_) then
    begin
      { every row as long as the first }
      if a.Rows = 0 then a.Cols := inRow else if inRow <> a.Cols then Fail(P);
      Inc(a.Rows);
      inRow := 0;
    end
    else if not ((S[P] = ',') or (S[P] = ';')) then Fail(P);
    Inc(P);
  until S[P - 1] = '}';
  Result := a;
end;

function CompileOpen(const text: string; out f: TFormula; out errPos: Integer): Boolean;
var
  parser: TOParser;
begin
  f := TFormula.Create;
  errPos := 0;
  parser := TOParser.Create(text, f.FPool);
  try
    try
      f.FRoot := parser.Parse;
      f.FText := '=' + f.FRoot.ToText;
      Result := True;
    except
      on e: EFormula do
      begin
        errPos := e.Pos;
        FreeAndNil(f);
        Result := False;
      end;
    end;
  finally
    parser.Free;
  end;
end;
