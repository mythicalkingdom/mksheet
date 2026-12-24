{ VBA source into a tree.  Written from Microsoft's public language description ([MS-VBAL]); only the part of the
  language a first interpreter needs.  A procedure that cannot be read is kept with the reason, so the others in its
  module still run. }
unit uVbaParse;

{$mode objfpc}{$H+}

interface

uses SysUtils, Classes, uVbaValue;

type
  TExprKind = (ekLit, ekName, ekMember, ekCall, ekUnary, ekBinary, ekNew, ekTypeOf);

  TExpr = class
    Kind: TExprKind;
    Name: string;               { the identifier or operator, lower case }
    Val: TVal;                  { ekLit }
    Obj: TExpr;                 { ekMember (nil: of the With object), ekCall (what is called), operand }
    Right: TExpr;
    Args: array of TExpr;       { nil entry: an argument left out }
    Names: array of string;     { the name given with name:=, else '' }
    Line: Integer;
  end;
  TExprs = array of TExpr;

  TStmtKind = (skDim, skAssign, skCall, skIf, skSelect, skFor, skForEach, skDo, skWith, skExit, skOnError, skGoto,
               skLabel, skResume, skEnd, skErase, skUnsupported);

  TStmt = class;
  TBlock = array of TStmt;

  TDecl = class
    Name, TypeName: string;     { lower case }
    Dims: TExprs;               { pairs lower, upper (lower nil: by Option Base); empty: not an array }
    IsArray, IsNew: Boolean;
    Init: TExpr;                { a constant's value }
  end;

  TCaseTest = record
    Low, High: TExpr;           { High set: Low To High }
    Op: string;                 { set: Is <op> Low }
  end;

  TCaseArm = record
    Tests: array of TCaseTest;  { none: Case Else }
    Body: TBlock;
  end;

  TStmt = class
    Kind: TStmtKind;
    Line: Integer;
    Target, Value: TExpr;       { assignment; For variable and start; With object; condition }
    ToExpr, StepExpr: TExpr;
    Body, ElseBody: TBlock;
    Conds: TExprs;              { If / ElseIf }
    Blocks: array of TBlock;
    Arms: array of TCaseArm;
    Decls: array of TDecl;
    Text: string;               { label, message, exit kind }
    IsSet, IsConst, IsRedim, Preserve, TestAtEnd, IsUntil: Boolean;
  end;

  TParam = record
    Name, TypeName: string;
    ByVal, IsOptional, IsParamArray, IsArray: Boolean;
    Default_: TExpr;
  end;

  TProc = class
    Name: string;               { as written }
    Module: Integer;
    IsFunction, IsPrivate: Boolean;
    PropKind: Integer;          { 0 a Sub or Function; Property 1 Get, 2 Let, 3 Set }
    RetType: string;
    Params: array of TParam;
    Body: TBlock;
    Line: Integer;
    Error: string;              { why it cannot run ('' when it was read) }
    ErrorLine: Integer;
  end;

  { Type ... End Type: each entry is a Dim of one or more of its fields }
  TTypeDef = record
    Name: string;               { lower case }
    Fields: TBlock;
  end;

  TVbaModuleTree = class
  private
    FOwned: TList;
  public
    Name: string;
    Explicit: Boolean;
    Base: Integer;
    Decls: TBlock;              { module level Dim and Const }
    Procs: array of TProc;
    Types: array of TTypeDef;
    Enums: array of string;     { the names of its Enum blocks, lower case }
    constructor Create;
    destructor Destroy; override;
  end;

function ParseVbaModule(const name, source: string; moduleNo: Integer): TVbaModuleTree;

implementation

type
  TTokKind = (tIdent, tNum, tStr, tDate, tOp, tEOL, tEOF);
  TTok = record
    Kind: TTokKind;
    Text: string;               { identifiers as written; operators; string contents }
    Low: string;
    Num: Double;
    Line: Integer;
    Spaced: Boolean;            { white space before it }
  end;

  EParse = class(Exception);

  TParser = class
    T: array of TTok;
    P: Integer;
    M: TVbaModuleTree;
    Depth: Integer;
    procedure Lex(const src: string);
    function Cur: TTok;
    function Peek(n: Integer = 1): TTok;
    function Line: Integer;
    procedure Fail(const msg: string);
    function IsWord(const w: string): Boolean;
    function IsOp(const o: string): Boolean;
    function Take(const w: string): Boolean;
    function TakeOp(const o: string): Boolean;
    procedure Expect(const w: string);
    procedure ExpectOp(const o: string);
    function Ident: string;
    function AtEnd: Boolean;            { at the end of a statement }
    procedure SkipLine;
    procedure SkipBlank;

    function NewExpr(k: TExprKind): TExpr;
    function NewStmt(k: TStmtKind): TStmt;
    function Expr: TExpr;
    function BinaryLevel(level: Integer): TExpr;
    function Unary: TExpr;
    function Postfix(spacedCall: Boolean): TExpr;
    procedure ArgList(e: TExpr; const closer: string);
    procedure TypeBlock;
    procedure EnumBlock;

    function Block(const stops: array of string): TBlock;
    function AtStop(const stops: array of string): Boolean;
    procedure Statement(var b: TBlock);
    function SimpleStatement: TStmt;
    function IfStatement: TStmt;
    function SelectStatement: TStmt;
    function ForStatement: TStmt;
    function DoStatement: TStmt;
    function DimStatement(isConst: Boolean): TStmt;
    function TypeRef(out isNew: Boolean): string;
    procedure Procedure_(isPrivate: Boolean; moduleNo: Integer);
    procedure Module(moduleNo: Integer);
  end;

constructor TVbaModuleTree.Create;
begin
  FOwned := TList.Create;
end;

destructor TVbaModuleTree.Destroy;
var
  i: Integer;
begin
  for i := 0 to FOwned.Count - 1 do TObject(FOwned[i]).Free;
  FOwned.Free;
  inherited Destroy;
end;

procedure TParser.Lex(const src: string);
var
  i, n, line_, count, j: Integer;
  spaced: Boolean;
  c: Char;
  s: string;
  d: Double;
  h: Int64;

  procedure Add(k: TTokKind; const text: string; num: Double = 0);
  begin
    if count >= Length(T) then SetLength(T, count * 2 + 64);
    T[count].Kind := k;
    T[count].Text := text;
    T[count].Low := LowerCase(text);
    T[count].Num := num;
    T[count].Line := line_;
    T[count].Spaced := spaced;
    Inc(count);
    spaced := False;
  end;

begin
  n := Length(src);
  i := 1;
  line_ := 1;
  count := 0;
  spaced := False;
  while i <= n do
  begin
    c := src[i];
    if c in [' ', #9, #13] then
    begin
      { a line carried on with a space and an underscore }
      j := i + 1;
      if (j <= n) and (src[j] = '_') then
      begin
        Inc(j);
        while (j <= n) and (src[j] in [' ', #9, #13]) do Inc(j);
        if (j <= n) and (src[j] = #10) then
        begin
          i := j + 1;
          Inc(line_);
          spaced := True;
          continue;
        end;
      end;
      spaced := True;
      Inc(i);
      continue;
    end;
    if c = #10 then
    begin
      Add(tEOL, '');
      Inc(line_);
      Inc(i);
      continue;
    end;
    if c = '''' then
    begin
      while (i <= n) and (src[i] <> #10) do Inc(i);
      continue;
    end;
    if c = '"' then
    begin
      s := '';
      Inc(i);
      while i <= n do
      begin
        if src[i] = '"' then
        begin
          if (i < n) and (src[i + 1] = '"') then Inc(i)
          else break;
        end;
        if src[i] = #10 then break;
        s := s + src[i];
        Inc(i);
      end;
      if (i <= n) and (src[i] = '"') then Inc(i);
      Add(tStr, s);
      continue;
    end;
    if (c in ['A'..'Z', 'a'..'z', '_']) or (c >= #128) then
    begin
      j := i;
      while (j <= n) and ((src[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) or (src[j] >= #128)) do Inc(j);
      s := Copy(src, i, j - i);
      i := j;
      { a type mark: name$, total& (not the & that joins, which has a space before it) }
      if (i <= n) and (src[i] in ['$', '%', '&', '#', '@']) and ((i = n) or not (src[i + 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '"'])) then Inc(i);
      if SameText(s, 'rem') and ((count = 0) or (T[count - 1].Kind = tEOL) or (T[count - 1].Text = ':')) then
      begin
        while (i <= n) and (src[i] <> #10) do Inc(i);
        continue;
      end;
      Add(tIdent, s);
      continue;
    end;
    if (c in ['0'..'9']) or ((c = '.') and (i < n) and (src[i + 1] in ['0'..'9'])) then
    begin
      j := i;
      while (j <= n) and (src[j] in ['0'..'9', '.']) do Inc(j);
      if (j < n) and (src[j] in ['e', 'E']) and (src[j + 1] in ['0'..'9', '+', '-']) then
      begin
        Inc(j, 2);
        while (j <= n) and (src[j] in ['0'..'9']) do Inc(j);
      end;
      s := Copy(src, i, j - i);
      if not TryStrToFloat(s, d, PlainFmt) then d := 0;
      i := j;
      if (i <= n) and (src[i] in ['&', '#', '!', '%', '@']) then Inc(i);
      Add(tNum, s, d);
      continue;
    end;
    if (c = '&') and (i < n) and (src[i + 1] in ['H', 'h']) then
    begin
      j := i + 2;
      while (j <= n) and (src[j] in ['0'..'9', 'A'..'F', 'a'..'f']) do Inc(j);
      if not TryStrToInt64('$' + Copy(src, i + 2, j - i - 2), h) then h := 0;
      i := j;
      if (i <= n) and (src[i] = '&') then Inc(i);
      Add(tNum, '', h);
      continue;
    end;
    { #1/31/2026# }
    if (c = '#') and (i < n) and (src[i + 1] in ['0'..'9']) then
    begin
      j := i + 1;
      while (j <= n) and (src[j] in ['0'..'9', '/', '-', ':', ' ', 'A', 'P', 'M', 'a', 'p', 'm']) do Inc(j);
      if (j <= n) and (src[j] = '#') then
      begin
        Add(tDate, Copy(src, i + 1, j - i - 1));
        i := j + 1;
        continue;
      end;
    end;
    { [A1] is a short way to write a range }
    if c = '[' then
    begin
      j := i + 1;
      while (j <= n) and (src[j] <> ']') and (src[j] <> #10) do Inc(j);
      Add(tOp, '[');
      Add(tStr, Copy(src, i + 1, j - i - 1));
      i := j + 1;
      continue;
    end;
    s := c;
    if i < n then
      if ((c = '<') and (src[i + 1] in ['>', '='])) or ((c = '>') and (src[i + 1] = '=')) or ((c = ':') and (src[i + 1] = '=')) then
        s := c + src[i + 1];
    Inc(i, Length(s));
    Add(tOp, s);
  end;
  Add(tEOL, '');
  Add(tEOF, '');
  SetLength(T, count);
end;

function TParser.Cur: TTok;
begin
  Result := T[P];
end;

function TParser.Peek(n: Integer): TTok;
begin
  if P + n <= High(T) then Result := T[P + n] else Result := T[High(T)];
end;

function TParser.Line: Integer;
begin
  Result := T[P].Line;
end;

procedure TParser.Fail(const msg: string);
begin
  raise EParse.Create(msg);
end;

function TParser.IsWord(const w: string): Boolean;
begin
  Result := (T[P].Kind = tIdent) and (T[P].Low = w);
end;

function TParser.IsOp(const o: string): Boolean;
begin
  Result := (T[P].Kind = tOp) and (T[P].Text = o);
end;

function TParser.Take(const w: string): Boolean;
begin
  Result := IsWord(w);
  if Result then Inc(P);
end;

function TParser.TakeOp(const o: string): Boolean;
begin
  Result := IsOp(o);
  if Result then Inc(P);
end;

procedure TParser.Expect(const w: string);
begin
  if not Take(w) then Fail('"' + w + '" expected');
end;

procedure TParser.ExpectOp(const o: string);
begin
  if not TakeOp(o) then Fail('"' + o + '" expected');
end;

function TParser.Ident: string;
begin
  if Cur.Kind <> tIdent then Fail('a name expected');
  Result := Cur.Text;
  Inc(P);
end;

function TParser.AtEnd: Boolean;
begin
  Result := (Cur.Kind in [tEOL, tEOF]) or IsOp(':') or IsWord('else');
end;

procedure TParser.SkipLine;
begin
  while not (Cur.Kind in [tEOL, tEOF]) do Inc(P);
  if Cur.Kind = tEOL then Inc(P);
end;

procedure TParser.SkipBlank;
begin
  while (Cur.Kind = tEOL) or IsOp(':') do Inc(P);
end;

function TParser.NewExpr(k: TExprKind): TExpr;
begin
  Result := TExpr.Create;
  Result.Kind := k;
  Result.Line := Line;
  M.FOwned.Add(Result);
end;

function TParser.NewStmt(k: TStmtKind): TStmt;
begin
  Result := TStmt.Create;
  Result.Kind := k;
  Result.Line := Line;
  M.FOwned.Add(Result);
end;

{ from the loosest: Imp Eqv Xor Or And Not comparison & +- Mod \ */ unary^ }
function TParser.BinaryLevel(level: Integer): TExpr;
var
  e: TExpr;
  op: string;

  function Operator_: string;
  var
    s: string;
  begin
    Result := '';
    if Cur.Kind = tOp then s := Cur.Text else if Cur.Kind = tIdent then s := Cur.Low else exit;
    case level of
      0: if s = 'imp' then Result := s;
      1: if s = 'eqv' then Result := s;
      2: if s = 'xor' then Result := s;
      3: if s = 'or' then Result := s;
      4: if s = 'and' then Result := s;
      6: if (s = '=') or (s = '<>') or (s = '<') or (s = '>') or (s = '<=') or (s = '>=') or (s = 'like') or (s = 'is') then Result := s;
      7: if s = '&' then Result := s;
      8: if (s = '+') or (s = '-') then Result := s;
      9: if s = 'mod' then Result := s;
      10: if s = '\' then Result := s;
      11: if (s = '*') or (s = '/') then Result := s;
    end;
  end;

begin
  if level = 5 then
  begin
    if Take('not') then
    begin
      Result := NewExpr(ekUnary);
      Result.Name := 'not';
      Result.Obj := BinaryLevel(5);
      exit;
    end;
    exit(BinaryLevel(6));
  end;
  if level = 12 then exit(Unary);
  Result := BinaryLevel(level + 1);
  repeat
    op := Operator_;
    if op = '' then exit;
    Inc(P);
    e := NewExpr(ekBinary);
    e.Name := op;
    e.Obj := Result;
    e.Right := BinaryLevel(level + 1);
    Result := e;
  until False;
end;

function TParser.Unary: TExpr;
var
  e: TExpr;
begin
  if IsOp('-') or IsOp('+') then
  begin
    e := NewExpr(ekUnary);
    e.Name := Cur.Text;
    Inc(P);
    e.Obj := Unary();
    exit(e);
  end;
  Result := Postfix(True);
  while TakeOp('^') do
  begin
    e := NewExpr(ekBinary);
    e.Name := '^';
    e.Obj := Result;
    if IsOp('-') then e.Right := Unary() else e.Right := Postfix(True);
    Result := e;
  end;
end;

function TParser.Expr: TExpr;
begin
  Inc(Depth);
  if Depth > 100 then Fail('an expression nested too deeply');
  Result := BinaryLevel(0);
  Dec(Depth);
end;

procedure TParser.ArgList(e: TExpr; const closer: string);
var
  n: Integer;
  arg: TExpr;
  name: string;

  function AtClose: Boolean;
  begin
    if closer = ')' then Result := IsOp(')') else Result := AtEnd;
  end;

begin
  n := 0;
  if AtClose then exit;
  repeat
    arg := nil;
    name := '';
    if (Cur.Kind = tIdent) and (Peek.Kind = tOp) and (Peek.Text = ':=') then
    begin
      name := Cur.Low;
      Inc(P, 2);
    end;
    if not (IsOp(',') or AtClose) then
    begin
      Take('byval');
      arg := Expr;
      { Dim-like "1 To 5" in ReDim }
      if Take('to') then
      begin
        SetLength(e.Args, n + 1);
        SetLength(e.Names, n + 1);
        e.Args[n] := arg;
        e.Names[n] := '#to';
        Inc(n);
        arg := Expr;
      end;
    end;
    SetLength(e.Args, n + 1);
    SetLength(e.Names, n + 1);
    e.Args[n] := arg;
    e.Names[n] := name;
    Inc(n);
  until not TakeOp(',');
end;

{ a name with what follows it: members, argument lists.  spacedCall False: "Foo (x)" is Foo given (x), not Foo(x) }
function TParser.Postfix(spacedCall: Boolean): TExpr;
var
  e: TExpr;
  isNew: Boolean;
  s: string;
  parts: TStringArray;
  y, mo, d: Integer;
  when: TDateTime;
begin
  case Cur.Kind of
    tNum:
      begin
        Result := NewExpr(ekLit);
        Result.Val := VNum(Cur.Num);
        Inc(P);
        exit;
      end;
    tStr:
      begin
        Result := NewExpr(ekLit);
        Result.Val := VStr(Cur.Text);
        Inc(P);
        exit;
      end;
    tDate:
      begin
        Result := NewExpr(ekLit);
        parts := Trim(Cur.Text).Split(['/', '-']);
        when := 0;
        if Length(parts) = 3 then
        begin
          mo := StrToIntDef(parts[0], 0);
          d := StrToIntDef(parts[1], 0);
          y := StrToIntDef(parts[2], -1);
          if not TryEncodeDate(y, mo, d, when) then Fail('a date that cannot be read');
        end
        else
          Fail('a date or time written this way is not supported');
        Result.Val := VDateV(when);
        Inc(P);
        exit;
      end;
    tIdent:
      begin
        s := Cur.Low;
        if (s = 'true') or (s = 'false') or (s = 'nothing') or (s = 'empty') or (s = 'null') then
        begin
          Result := NewExpr(ekLit);
          case s of
            'true': Result.Val := VBool(True);
            'false': Result.Val := VBool(False);
            'nothing': Result.Val := VNothing;
            'empty': Result.Val := VEmpty;
          else
            Result.Val := VNull;
          end;
          Inc(P);
          exit;
        end;
        if s = 'new' then
        begin
          Inc(P);
          Result := NewExpr(ekNew);
          Result.Name := TypeRef(isNew);
          exit;
        end;
        if s = 'typeof' then
        begin
          Inc(P);
          Result := NewExpr(ekTypeOf);
          Result.Obj := Postfix(True);
          Expect('is');
          Result.Name := TypeRef(isNew);
          exit;
        end;
        Result := NewExpr(ekName);
        Result.Name := s;
        Inc(P);
      end;
    tOp:
      if IsOp('(') then
      begin
        Inc(P);
        { brackets take the value: ByRef is not passed through them }
        Result := NewExpr(ekUnary);
        Result.Name := '(';
        Result.Obj := Expr;
        ExpectOp(')');
      end
      else if IsOp('.') then
        Result := nil                   { a member of the With object }
      else if IsOp('[') then
      begin
        Inc(P);
        Result := NewExpr(ekCall);
        e := NewExpr(ekName);
        e.Name := 'evaluate';
        Result.Obj := e;
        SetLength(Result.Args, 1);
        SetLength(Result.Names, 1);
        e := NewExpr(ekLit);
        e.Val := VStr(Cur.Text);
        Result.Args[0] := e;
        Inc(P);
      end
      else
        Fail('something is missing before "' + Cur.Text + '"');
  else
    Fail('the line ends too soon');
  end;
  repeat
    if IsOp('.') and ((Result = nil) or not Cur.Spaced) then
    begin
      Inc(P);
      e := NewExpr(ekMember);
      e.Obj := Result;
      e.Name := LowerCase(Ident);
      Result := e;
    end
    else if IsOp('(') and (spacedCall or not Cur.Spaced) then
    begin
      Inc(P);
      e := NewExpr(ekCall);
      e.Obj := Result;
      ArgList(e, ')');
      ExpectOp(')');
      Result := e;
    end
    else
      break;
  until False;
  if Result = nil then Fail('a name expected');
end;

function TParser.TypeRef(out isNew: Boolean): string;
begin
  isNew := Take('new');
  Result := LowerCase(Ident);
  while TakeOp('.') do Result := LowerCase(Ident);       { Excel.Range, Scripting.Dictionary }
  if TakeOp('*') then Expr;                              { String * 10 }
end;

function TParser.DimStatement(isConst: Boolean): TStmt;
var
  d: TDecl;
  e: TExpr;
  i, n: Integer;
begin
  Result := NewStmt(skDim);
  Result.IsConst := isConst;
  repeat
    Take('withevents');
    d := TDecl.Create;
    M.FOwned.Add(d);
    d.Name := LowerCase(Ident);
    if TakeOp('(') then
    begin
      d.IsArray := True;
      e := NewExpr(ekCall);
      ArgList(e, ')');
      ExpectOp(')');
      i := 0;
      n := 0;
      while i <= High(e.Args) do
      begin
        SetLength(d.Dims, n + 2);
        if e.Names[i] = '#to' then begin d.Dims[n] := e.Args[i]; Inc(i); end else d.Dims[n] := nil;
        d.Dims[n + 1] := e.Args[i];
        Inc(n, 2);
        Inc(i);
      end;
    end;
    if Take('as') then d.TypeName := TypeRef(d.IsNew);
    if isConst then
    begin
      ExpectOp('=');
      d.Init := Expr;
    end;
    SetLength(Result.Decls, Length(Result.Decls) + 1);
    Result.Decls[High(Result.Decls)] := d;
  until not TakeOp(',');
end;

function TParser.AtStop(const stops: array of string): Boolean;
var
  s, two: string;
begin
  Result := False;
  if Cur.Kind <> tIdent then exit;
  two := Cur.Low;
  if Peek.Kind = tIdent then two := two + ' ' + Peek.Low;
  for s in stops do
    if (s = Cur.Low) or (s = two) then exit(True);
end;

{ the statements up to one of the stop words, which is left unread }
function TParser.Block(const stops: array of string): TBlock;
begin
  Result := nil;
  Inc(Depth);
  if Depth > 100 then Fail('blocks nested too deeply');
  repeat
    SkipBlank;
    { Excel keeps hidden notes about a macro inside it, as Attribute lines; they are not statements }
    if IsWord('attribute') then
    begin
      SkipLine;
      continue;
    end;
    if Cur.Kind = tEOF then Fail('"' + stops[0] + '" is missing');
    if AtStop(stops) then break;
    if IsWord('end') and ((Peek.Low = 'sub') or (Peek.Low = 'function') or (Peek.Low = 'property')) then Fail('"' + stops[0] + '" is missing');
    Statement(Result);
  until False;
  Dec(Depth);
end;

procedure TParser.Statement(var b: TBlock);
var
  s: TStmt;

  procedure Add(x: TStmt);
  begin
    if x = nil then exit;
    SetLength(b, Length(b) + 1);
    b[High(b)] := x;
  end;

begin
  { a label, or a line number }
  if ((P = 0) or (T[P - 1].Kind = tEOL)) and (((Cur.Kind = tIdent) and (Peek.Kind = tOp) and (Peek.Text = ':') and
    (Cur.Low <> 'else')) or (Cur.Kind = tNum)) then
  begin
    s := NewStmt(skLabel);
    if Cur.Kind = tNum then s.Text := NumText(Cur.Num) else s.Text := Cur.Low;
    Inc(P);
    TakeOp(':');
    Add(s);
    exit;
  end;
  if IsWord('if') then Add(IfStatement)
  else if IsWord('for') then Add(ForStatement)
  else if IsWord('do') or IsWord('while') then Add(DoStatement)
  else if IsWord('select') then Add(SelectStatement)
  else if IsWord('with') then
  begin
    s := NewStmt(skWith);
    Inc(P);
    s.Value := Expr;
    s.Body := Block(['end with']);
    Inc(P, 2);
    Add(s);
  end
  else
    Add(SimpleStatement);
  if not ((Cur.Kind in [tEOL, tEOF]) or IsOp(':') or IsWord('else')) then Fail('this line is not understood from "' + Cur.Text + '"');
end;

function TParser.IfStatement: TStmt;
var
  n: Integer;

  procedure Arm(c: TExpr; const body: TBlock);
  begin
    SetLength(Result.Conds, n + 1);
    SetLength(Result.Blocks, n + 1);
    Result.Conds[n] := c;
    Result.Blocks[n] := body;
    Inc(n);
  end;

  { the statements of a one line If, up to Else or the end of the line }
  function Rest: TBlock;
  begin
    Result := nil;
    repeat
      while TakeOp(':') do ;
      if (Cur.Kind in [tEOL, tEOF]) or IsWord('else') then break;
      Statement(Result);
    until False;
  end;

var
  c: TExpr;
begin
  Result := NewStmt(skIf);
  Inc(P);
  n := 0;
  c := Expr;
  Expect('then');
  if Cur.Kind <> tEOL then
  begin
    Arm(c, Rest);
    if Take('else') then Result.ElseBody := Rest;
    exit;
  end;
  Arm(c, Block(['end if', 'elseif', 'else']));
  while Take('elseif') do
  begin
    c := Expr;
    Expect('then');
    Arm(c, Block(['end if', 'elseif', 'else']));
  end;
  if Take('else') then Result.ElseBody := Block(['end if']);
  Expect('end');
  Expect('if');
end;

function TParser.ForStatement: TStmt;
begin
  Inc(P);
  if Take('each') then
  begin
    Result := NewStmt(skForEach);
    Result.Target := Postfix(True);
    Expect('in');
    Result.Value := Expr;
  end
  else
  begin
    Result := NewStmt(skFor);
    Result.Target := Postfix(True);
    ExpectOp('=');
    Result.Value := Expr;
    Expect('to');
    Result.ToExpr := Expr;
    if Take('step') then Result.StepExpr := Expr;
  end;
  Result.Body := Block(['next']);
  Inc(P);
  if Cur.Kind = tIdent then
  begin
    Inc(P);
    if IsOp(',') then Fail('"Next i, j" is not supported: give each loop its own Next');
  end;
end;

function TParser.DoStatement: TStmt;
begin
  Result := NewStmt(skDo);
  if Take('while') then
  begin
    Result.Value := Expr;
    Result.Body := Block(['wend']);
    Inc(P);
    exit;
  end;
  Inc(P);                               { do }
  if Take('while') then Result.Value := Expr
  else if Take('until') then begin Result.Value := Expr; Result.IsUntil := True; end;
  Result.Body := Block(['loop']);
  Inc(P);
  if Take('while') then begin Result.Value := Expr; Result.TestAtEnd := True; end
  else if Take('until') then begin Result.Value := Expr; Result.TestAtEnd := True; Result.IsUntil := True; end;
end;

function TParser.SelectStatement: TStmt;
var
  arm: TCaseArm;
  test: TCaseTest;
begin
  Result := NewStmt(skSelect);
  Inc(P);
  Expect('case');
  Result.Value := Expr;
  SkipBlank;
  while Take('case') do
  begin
    arm.Tests := nil;
    if not Take('else') then
      repeat
        test.Low := nil;
        test.High := nil;
        test.Op := '';
        if Take('is') or ((Cur.Kind = tOp) and ((Cur.Text = '<') or (Cur.Text = '>') or (Cur.Text = '=') or (Cur.Text = '<=') or (Cur.Text = '>=') or (Cur.Text = '<>'))) then
        begin
          if Cur.Kind <> tOp then Fail('a comparison expected after Is');
          test.Op := Cur.Text;
          Inc(P);
          test.Low := Expr;
        end
        else
        begin
          test.Low := Expr;
          if Take('to') then test.High := Expr;
        end;
        SetLength(arm.Tests, Length(arm.Tests) + 1);
        arm.Tests[High(arm.Tests)] := test;
      until not TakeOp(',');
    arm.Body := Block(['case', 'end select']);
    SetLength(Result.Arms, Length(Result.Arms) + 1);
    Result.Arms[High(Result.Arms)] := arm;
  end;
  Expect('end');
  Expect('select');
end;

function TParser.SimpleStatement: TStmt;
var
  w, what: string;
  e, call: TExpr;

  function Unsupported(const msg: string): TStmt;
  begin
    Result := NewStmt(skUnsupported);
    Result.Text := msg;
    while not (Cur.Kind in [tEOL, tEOF]) do Inc(P);
  end;

begin
  if Cur.Kind = tIdent then w := Cur.Low else w := '';
  { a word that starts a statement, unless it is used as a name: "Name = 1" }
  if (w <> '') and not ((Peek.Kind = tOp) and ((Peek.Text = '=') or ((Peek.Text = '.') and not Peek.Spaced))) then
    case w of
      'dim', 'static':
        begin
          Inc(P);
          exit(DimStatement(False));
        end;
      'const':
        begin
          Inc(P);
          exit(DimStatement(True));
        end;
      'redim':
        begin
          Inc(P);
          what := '';
          if Take('preserve') then what := 'p';
          Result := DimStatement(False);
          Result.IsRedim := True;
          Result.Preserve := what <> '';
          exit;
        end;
      'erase':
        begin
          Inc(P);
          Result := NewStmt(skErase);
          Result.Target := Postfix(True);
          exit;
        end;
      'set', 'let':
        begin
          Result := NewStmt(skAssign);
          Result.IsSet := w = 'set';
          Inc(P);
          Result.Target := Postfix(True);
          ExpectOp('=');
          Result.Value := Expr;
          exit;
        end;
      'call':
        begin
          Inc(P);
          Result := NewStmt(skCall);
          Result.Target := Postfix(True);
          exit;
        end;
      'exit':
        begin
          Inc(P);
          Result := NewStmt(skExit);
          Result.Text := LowerCase(Ident);
          exit;
        end;
      'end':
        if (Peek.Kind = tEOL) or ((Peek.Kind = tOp) and (Peek.Text = ':')) then
        begin
          Inc(P);
          exit(NewStmt(skEnd));
        end
        else
          Fail('"End ' + Peek.Text + '" has nothing to end');
      'stop':
        begin
          Inc(P);
          exit(NewStmt(skEnd));
        end;
      'goto':
        begin
          Inc(P);
          Result := NewStmt(skGoto);
          if Cur.Kind = tNum then Result.Text := NumText(Cur.Num) else Result.Text := LowerCase(Cur.Text);
          Inc(P);
          exit;
        end;
      'on':
        begin
          Inc(P);
          if not Take('error') then exit(Unsupported('On ... GoTo is not supported'));
          Result := NewStmt(skOnError);
          if Take('resume') then
          begin
            Expect('next');
            Result.Text := '*';
          end
          else
          begin
            Expect('goto');
            if Cur.Kind = tNum then Result.Text := NumText(Cur.Num) else Result.Text := LowerCase(Cur.Text);
            Inc(P);
            if Result.Text = '0' then Result.Text := '';
          end;
          exit;
        end;
      'resume':
        begin
          Inc(P);
          Result := NewStmt(skResume);
          { Resume, Resume Next or Resume label }
          if not AtEnd then
          begin
            if Cur.Kind = tNum then Result.Text := NumText(Cur.Num) else Result.Text := LowerCase(Cur.Text);
            if Result.Text = '0' then Result.Text := '';
            Inc(P);
          end;
          exit;
        end;
      'open', 'close', 'kill', 'mkdir', 'rmdir', 'chdir', 'chdrive', 'name', 'lock', 'unlock', 'seek', 'put', 'get', 'filecopy', 'setattr':
        if not ((Peek.Kind = tOp) and (Peek.Text = '(')) then exit(Unsupported('Macros here have no access to files (' + Cur.Text + ')'));
      'print', 'write', 'line', 'input':
        if (Peek.Kind = tOp) and (Peek.Text = '#') then exit(Unsupported('Macros here have no access to files'));
      'raiseevent', 'load', 'unload', 'sendkeys', 'appactivate', 'gosub', 'return', 'lset', 'rset', 'mid':
        if not ((Peek.Kind = tOp) and (Peek.Text = '(')) then exit(Unsupported('"' + Cur.Text + '" is not supported'));
    end;
  { an assignment or a call of a procedure }
  e := Postfix(False);
  if TakeOp('=') then
  begin
    Result := NewStmt(skAssign);
    Result.Line := e.Line;
    Result.Target := e;
    Result.Value := Expr;
    exit;
  end;
  Result := NewStmt(skCall);
  Result.Line := e.Line;
  { Debug.Print a; b }
  if (e.Kind = ekMember) and (e.Name = 'print') and (e.Obj <> nil) and (e.Obj.Kind = ekName) and (e.Obj.Name = 'debug') then
  begin
    call := NewExpr(ekCall);
    call.Obj := e;
    while not AtEnd do
    begin
      SetLength(call.Args, Length(call.Args) + 1);
      SetLength(call.Names, Length(call.Args));
      call.Args[High(call.Args)] := Expr;
      if not (TakeOp(';') or TakeOp(',')) then break;
    end;
    Result.Target := call;
    exit;
  end;
  if AtEnd then
  begin
    Result.Target := e;
    exit;
  end;
  call := NewExpr(ekCall);
  call.Obj := e;
  ArgList(call, '');
  Result.Target := call;
end;

procedure TParser.Procedure_(isPrivate: Boolean; moduleNo: Integer);
var
  pr: TProc;
  par: TParam;
  isNew: Boolean;
  start: Integer;
begin
  pr := TProc.Create;
  M.FOwned.Add(pr);
  pr.Module := moduleNo;
  pr.IsPrivate := isPrivate;
  pr.Line := Line;
  pr.IsFunction := Cur.Low = 'function';
  if Cur.Low = 'property' then
  begin
    Inc(P);
    if Cur.Low = 'get' then pr.PropKind := 1 else if Cur.Low = 'let' then pr.PropKind := 2 else pr.PropKind := 3;
    pr.IsFunction := pr.PropKind = 1;
  end;
  Inc(P);
  start := P;
  try
    pr.Name := Ident;
    if TakeOp('(') then
    begin
      while not TakeOp(')') do
      begin
        par := Default(TParam);
        repeat
          if Take('optional') then par.IsOptional := True
          else if Take('byval') then par.ByVal := True
          else if Take('byref') then
          else if Take('paramarray') then par.IsParamArray := True
          else break;
        until False;
        par.Name := LowerCase(Ident);
        if TakeOp('(') then begin ExpectOp(')'); par.IsArray := True; end;
        if Take('as') then par.TypeName := TypeRef(isNew);
        if TakeOp('=') then par.Default_ := Expr;
        SetLength(pr.Params, Length(pr.Params) + 1);
        pr.Params[High(pr.Params)] := par;
        if not TakeOp(',') then
        begin
          ExpectOp(')');
          break;
        end;
      end;
    end;
    if Take('as') then
    begin
      pr.RetType := TypeRef(isNew);
      if TakeOp('(') then ExpectOp(')');
    end;
    Depth := 0;
    if pr.PropKind > 0 then pr.Body := Block(['end property'])
    else if pr.IsFunction then pr.Body := Block(['end function'])
    else pr.Body := Block(['end sub']);
    Inc(P, 2);
  except
    on e: EParse do
    begin
      pr.Error := e.Message;
      pr.ErrorLine := Line;
      pr.Body := nil;
      if pr.Name = '' then pr.Name := '?';
      { on to the end of this procedure }
      P := start;
      while (Cur.Kind <> tEOF) and not (IsWord('end') and ((Peek.Low = 'sub') or (Peek.Low = 'function') or
        (Peek.Low = 'property'))) do Inc(P);
      SkipLine;
    end;
  end;
  SetLength(M.Procs, Length(M.Procs) + 1);
  M.Procs[High(M.Procs)] := pr;
end;

procedure TParser.TypeBlock;
var
  def: TTypeDef;
  s: TStmt;
begin
  def := Default(TTypeDef);
  def.Name := LowerCase(Ident);
  repeat
    SkipBlank;
    if Cur.Kind = tEOF then Fail('"End Type" is missing');
    if IsWord('end') and (Peek.Low = 'type') then break;
    s := DimStatement(False);
    SetLength(def.Fields, Length(def.Fields) + 1);
    def.Fields[High(def.Fields)] := s;
  until False;
  SkipLine;
  SetLength(M.Types, Length(M.Types) + 1);
  M.Types[High(M.Types)] := def;
end;

{ Enum: a constant for each name, one more than the one before unless it says otherwise }
procedure TParser.EnumBlock;
var
  s: TStmt;
  d: TDecl;
  last, name: string;
  e, one, prev: TExpr;
begin
  SetLength(M.Enums, Length(M.Enums) + 1);
  M.Enums[High(M.Enums)] := LowerCase(Ident);
  last := '';
  repeat
    SkipBlank;
    if Cur.Kind = tEOF then Fail('"End Enum" is missing');
    if IsWord('end') and (Peek.Low = 'enum') then break;
    name := LowerCase(Ident);
    if TakeOp('=') then e := Expr
    else
    begin
      one := NewExpr(ekLit);
      if last = '' then
      begin
        one.Val := VNum(0);
        e := one;
      end
      else
      begin
        one.Val := VNum(1);
        prev := NewExpr(ekName);
        prev.Name := last;
        e := NewExpr(ekBinary);
        e.Name := '+';
        e.Obj := prev;
        e.Right := one;
      end;
    end;
    s := NewStmt(skDim);
    s.IsConst := True;
    d := TDecl.Create;
    M.FOwned.Add(d);
    d.Name := name;
    d.Init := e;
    SetLength(s.Decls, 1);
    s.Decls[0] := d;
    SetLength(M.Decls, Length(M.Decls) + 1);
    M.Decls[High(M.Decls)] := s;
    last := name;
    SkipLine;
  until False;
  SkipLine;
end;

procedure TParser.Module(moduleNo: Integer);
var
  isPrivate: Boolean;
  s: TStmt;
begin
  repeat
    SkipBlank;
    if Cur.Kind = tEOF then break;
    try
      if IsWord('attribute') then begin SkipLine; continue; end;
      if Take('option') then
      begin
        if Take('explicit') then M.Explicit := True
        else if Take('base') then begin M.Base := Round(Cur.Num); end;
        SkipLine;
        continue;
      end;
      isPrivate := False;
      s := nil;
      if Take('private') then isPrivate := True
      else if Take('public') or Take('global') or Take('friend') then ;
      Take('static');
      if IsWord('sub') or IsWord('function') or IsWord('property') then Procedure_(isPrivate, moduleNo)
      else if Take('type') then TypeBlock
      else if Take('enum') then EnumBlock
      else if IsWord('declare') or IsWord('event') or IsWord('implements') then
        { calls into Windows and events of its own have no place here }
        SkipLine
      else if Take('const') then s := DimStatement(True)
      else
      begin
        Take('dim');
        s := DimStatement(False);
      end;
      if s <> nil then
      begin
        SetLength(M.Decls, Length(M.Decls) + 1);
        M.Decls[High(M.Decls)] := s;
      end;
    except
      on e: EParse do SkipLine;
    end;
  until False;
end;

function ParseVbaModule(const name, source: string; moduleNo: Integer): TVbaModuleTree;
var
  parser: TParser;
begin
  if Length(source) > 2 * 1024 * 1024 then VbaFail(7, 'The module is too large');
  Result := TVbaModuleTree.Create;
  Result.Name := name;
  parser := TParser.Create;
  try
    parser.M := Result;
    parser.Lex(source);
    parser.P := 0;
    parser.Module(moduleNo);
  finally
    parser.Free;
  end;
end;

end.
