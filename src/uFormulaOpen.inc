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
    function ParsePrimary: TNode;
    function ParseString: TNode;
    function ParseRefOrName: TNode;
    function ParseBracket: TNode;
    function CallFunc(const name: string; start: Integer): TNode;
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
  while (P <= Length(S)) and (S[P] = ' ') do Inc(P);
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

function TOParser.ParsePostfix: TNode;
var
  u: TUnaryNode;
begin
  Result := ParsePrimary;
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
  if Copy(name, 1, 6) = '_XLFN.' then i := FindOFFunc(Copy(name, 7, MaxInt))
  else if Copy(name, 1, 14) = 'COM.MICROSOFT.' then i := FindOFFunc(Copy(name, 15, MaxInt))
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
begin
  f := FuncNamed(name);
  if f = nil then Fail(start);
  { P is at the ( }
  Inc(P);
  if Peek = ')' then
    Inc(P)
  else
    repeat
      arg := ParseCmp;
      SetLength(f.Args, Length(f.Args) + 1);
      f.Args[High(f.Args)] := arg;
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

function TOParser.ParseRefOrName: TNode;
var
  ref, ref2: TRefNode;
  rg: TRangeNode;
  q, start: Integer;
  id: string;
  r, c: Integer;
  f: TFuncNode;
begin
  start := P;
  { an identifier followed by ( is a function }
  q := P;
  while (q <= Length(S)) and (UpCase(S[q]) in ['A'..'Z', '0'..'9', '_', '.']) do Inc(q);
  id := UpperCase(Copy(S, P, q - P));
  while (q <= Length(S)) and (S[q] = ' ') do Inc(q);
  if (id <> '') and (q <= Length(S)) and (S[q] = '(') and (S[start] <> '$') then
  begin
    P := q;
    exit(CallFunc(id, start));
  end;
  if (id = 'TRUE') or (id = 'FALSE') then
  begin
    f := FuncNamed(id);
    if f = nil then Fail(start);
    P := start + Length(id);
    exit(f);
  end;
  if RefAt(ref, False) then
  begin
    if Peek = ':' then
    begin
      Inc(P);
      if not RefAt(ref2, False) then Fail(P);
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

{ [.A1]  [.A1:.B2]  [$Sheet1.A1:.B2]  [Sheet1.A1:Sheet1.B2] }
function TOParser.ParseBracket: TNode;
var
  ref, ref2: TRefNode;
  rg: TRangeNode;
  start, r, c: Integer;
begin
  start := P;
  Inc(P);
  if not RefAt(ref, True) then Fail(P);
  Result := ref;
  if (P <= Length(S)) and (S[P] = ':') then
  begin
    Inc(P);
    if not RefAt(ref2, True) then Fail(P);
    if ref2.Sheet = 0 then ref2.Sheet := ref.Sheet;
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
    '$', 'A'..'Z', 'a'..'z', '_', '''': Result := ParseRefOrName;
  else
    Fail(P);
  end;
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
