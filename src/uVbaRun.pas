{ Runs a macro.  The interpreter knows the VBA language and its own functions; everything else (the workbook, the
  message box) it asks of a TVbaHost.  A macro is code from whoever made the file: it is given no files, no other
  programs and no network, and is stopped when it runs too long. }
unit uVbaRun;

{$mode objfpc}{$H+}

interface

uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Generics.Collections, uVbaValue, uVbaParse;

type
  EVbaStop = class(Exception);        { the user stopped it, or it ran too long: On Error does not catch this }

  TVbaHost = class
  public
    { a name the program does not have: Range, ActiveSheet, xlUp ... }
    function Global(const name: string; const args: TVbaArgs; out v: TVal): Boolean; virtual;
    function SetGlobal(const name: string; const args: TVbaArgs; const v: TVal): Boolean; virtual;
    function MessageBox(const text, title: string; buttons: Integer): Integer; virtual;
    function InputBox(const prompt, title, default_: string; out value: string): Boolean; virtual;
    procedure DebugPrint(const s: string); virtual;
    { called now and then; False stops the macro }
    function KeepRunning: Boolean; virtual;
    { a value formatted by a number format code, for Format() }
    function FormatValue(const v: TVal; const code: string): string; virtual;
  end;

  TVbaProcInfo = record
    Module, Name: string;
    Line: Integer;
  end;

  TVbaVar = class
    V: TVal;
    TypeName: string;
    IsConst: Boolean;
  end;
  TVbaVars = specialize TDictionary<string, TVbaVar>;

  TSignal = (sgNone, sgExitFor, sgExitDo, sgExitProc, sgGoto, sgEnd, sgResume, sgResumeNext);

  TFrame = class
    Inst: TVbaObject;           { the object of a class module whose code this is, or nil }
    Proc: TProc;
    Vars: TVbaVars;
    Withs: array of TVal;
    OnError: string;            { '' none, '*' resume next, else a label }
    Handling: Boolean;
    GotoLabel: string;
  end;

  TVbaArgsOut = array of TVal;

  TVbaRunner = class
  private
    FHost: TVbaHost;
    FModules: TList;                   { TVbaModuleTree }
    FModVars: array of TVbaVars;
    FVarList: TList;
    FSteps: Int64;
    FDepth: Integer;
    FLine: Integer;
    FNextInst: TVbaObject;             { the object the next procedure called belongs to }
    FClasses: array of Boolean;        { which modules are class modules }
    FSources: TStringList;
    FWatch: TObject;                   { the event handler whose arguments are read back }
    FOut: TVbaArgsOut;
    function TypeDef(const name: string; out def: TTypeDef): Boolean;
    function ClassNo(const name: string): Integer;
    function NewOf(const name: string): TVal;
    function CopyOf(const v: TVal): TVal;
    procedure FindClasses;
    function FindMember(m: Integer; const name: string; kind: Integer): TProc;
    function CallOn(inst: TVbaObject; pr: TProc; caller: TFrame; call: TExpr; const given: array of TVal): TVal;
    function IsEnum(const name: string): Boolean;
    function NewRecord(const def: TTypeDef): TVal;
    function Module(i: Integer): TVbaModuleTree;
    function NewVar(vars: TVbaVars; const name, typeName: string): TVbaVar;
    function Default_(const typeName: string): TVal;
    function Coerce(const v: TVal; const typeName: string): TVal;
    function LookupVar(f: TFrame; const name: string): TVbaVar;
    function FindProc(const name: string; fromModule: Integer): TProc;
    procedure Declare(f: TFrame; vars: TVbaVars; s: TStmt);
    function Eval(f: TFrame; e: TExpr): TVal;
    function EvalArgs(f: TFrame; e: TExpr): TVbaArgs;
    function EvalName(f: TFrame; const name: string; const args: TVbaArgs; hasArgs: Boolean): TVal;
    function Binary(f: TFrame; e: TExpr): TVal;
    function MemberOf(f: TFrame; e: TExpr): TVbaObject;      { the object a member is asked of }
    function CalledProc(f: TFrame; e: TExpr): TProc;
    function Member(obj: TVbaObject; const name: string; const args: TVbaArgs): TVal;
    function Index(const v: TVal; const args: TVbaArgs): TVal;
    procedure Assign(f: TFrame; s: TStmt);
    function CallProc(pr: TProc; caller: TFrame; call: TExpr; const given: array of TVal): TVal;
    { Application.Run "name", arguments }
    function RunNamed(f: TFrame; const args: TVbaArgs): TVal;
    function Run(f: TFrame; const b: TBlock; from: Integer = 0): TSignal;
    function Exec(f: TFrame; s: TStmt): TSignal;
    procedure Step;
    function Builtin(const name: string; const a: TVbaArgs; out v: TVal): Boolean;
  public
    Pool: TVbaPool;
    MaxSteps: Int64;
    ErrObject: TVbaObject;
    { what stopped the last run: '' when it ran to its end }
    ErrorText, ErrorModule: string;
    ErrorLine: Integer;
    constructor Create(host: TVbaHost);
    destructor Destroy; override;
    procedure AddModule(const name, source: string);
    { the Subs without arguments that a user may start }
    function Macros: specialize TArray<TVbaProcInfo>;
    { runs "Name" or "Module.Name"; False with ErrorText set when it did not finish }
    function Execute(const name: string): Boolean;
    { whether there is a procedure "Module.Name" }
    function HasProc(const name: string): Boolean;
    { an event handler: run with these arguments, which come back as it leaves them (Cancel) }
    function ExecuteEvent(const name: string; var args: array of TVal): Boolean;
    { for tests: a function of the program, with arguments }
    function CallFunction(const name: string; const args: array of TVal): TVal;
  end;

implementation

uses uVbaRegExp, Math, StrUtils, DateUtils, uVbaLib;

{$I uVbaBuiltins.inc}

type
  { a variable of a Type: its fields by name }
  TRecObj = class(TVbaObject)
    Runner: TVbaRunner;
    Name: string;
    Vars: TVbaVars;
    destructor Destroy; override;
    function TypeName: string; override;
    function Get(const member_: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const member_: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    function TakesObject(const member_: string): Boolean; override;
  end;

  { an object of a class module }
  TClassObj = class(TVbaObject)
    Runner: TVbaRunner;
    No: Integer;
    Vars: TVbaVars;
    destructor Destroy; override;
    function TypeName: string; override;
    function Get(const member_: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const member_: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    function TakesObject(const member_: string): Boolean; override;
  end;

destructor TRecObj.Destroy;
begin
  Vars.Free;
  inherited Destroy;
end;

function TRecObj.TypeName: string;
begin
  Result := Name;
end;

function TRecObj.TakesObject(const member_: string): Boolean;
begin
  Result := True;
end;

function TRecObj.Get(const member_: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  x: TVbaVar;
begin
  Result := Vars.TryGetValue(member_, x);
  if not Result then exit;
  if Length(args) > 0 then v := Runner.Index(x.V, args) else v := x.V;
end;

{ an element of an array held by a field or a variable }
procedure PutElement(runner: TVbaRunner; x: TVbaVar; const args: TVbaArgs; const v: TVal);
var
  idx: array of Integer;
  i: Integer;
begin
  if x.V.K <> vtArray then VbaFail(13, 'Type mismatch: this is not an array');
  SetLength(idx, Length(args));
  for i := 0 to High(args) do idx[i] := ToLong(args[i].V);
  x.V.A.Data[x.V.A.Index(idx)] := runner.Coerce(runner.CopyOf(v), x.TypeName);
end;

function TRecObj.Put(const member_: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  x: TVbaVar;
begin
  Result := Vars.TryGetValue(member_, x);
  if not Result then exit;
  if Length(args) > 0 then PutElement(Runner, x, args, v)
  else x.V := Runner.Coerce(Runner.CopyOf(v), x.TypeName);
end;

destructor TClassObj.Destroy;
begin
  Vars.Free;
  inherited Destroy;
end;

function TClassObj.TypeName: string;
begin
  Result := Runner.Module(No).Name;
end;

function TClassObj.TakesObject(const member_: string): Boolean;
begin
  Result := True;
end;

function TClassObj.Get(const member_: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  x: TVbaVar;
  pr: TProc;
  vals: array of TVal;
  i: Integer;
begin
  v := VEmpty;
  if Vars.TryGetValue(member_, x) then
  begin
    if Length(args) > 0 then v := Runner.Index(x.V, args) else v := x.V;
    exit(True);
  end;
  pr := Runner.FindMember(No, member_, 1);
  if pr = nil then pr := Runner.FindMember(No, member_, 0);
  Result := pr <> nil;
  if not Result then exit;
  SetLength(vals, Length(args));
  for i := 0 to High(args) do vals[i] := args[i].V;
  v := Runner.CallOn(Self, pr, nil, nil, vals);
end;

function TClassObj.Put(const member_: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  x: TVbaVar;
  pr: TProc;
  vals: array of TVal;
  i: Integer;
begin
  if Vars.TryGetValue(member_, x) then
  begin
    if Length(args) > 0 then PutElement(Runner, x, args, v)
    else if v.K in [vtObj, vtNothing] then x.V := Runner.CopyOf(v)
    else x.V := Runner.Coerce(v, x.TypeName);
    exit(True);
  end;
  pr := nil;
  if v.K in [vtObj, vtNothing] then pr := Runner.FindMember(No, member_, 3);
  if pr = nil then pr := Runner.FindMember(No, member_, 2);
  if pr = nil then pr := Runner.FindMember(No, member_, 3);
  Result := pr <> nil;
  if not Result then exit;
  SetLength(vals, Length(args) + 1);
  for i := 0 to High(args) do vals[i] := args[i].V;
  vals[High(vals)] := v;
  Runner.CallOn(Self, pr, nil, nil, vals);
end;

function TVbaRunner.TypeDef(const name: string; out def: TTypeDef): Boolean;
var
  m, i: Integer;
begin
  for m := 0 to FModules.Count - 1 do
    for i := 0 to High(Module(m).Types) do
      if Module(m).Types[i].Name = name then
      begin
        def := Module(m).Types[i];
        exit(True);
      end;
  Result := False;
end;

function TVbaRunner.ClassNo(const name: string): Integer;
var
  m: Integer;
begin
  for m := 0 to FModules.Count - 1 do
    if FClasses[m] and SameText(Module(m).Name, name) then exit(m);
  Result := -1;
end;

{ New name: an object of a class module, else one of the library's }
function TVbaRunner.NewOf(const name: string): TVal;
var
  m: Integer;
  o: TClassObj;
  f: TFrame;
  i: Integer;
  pr: TProc;
begin
  m := ClassNo(name);
  if m < 0 then exit(NewObject(Pool, name));
  Step;
  o := TClassObj.Create(Pool);
  o.Runner := Self;
  o.No := m;
  o.Vars := TVbaVars.Create;
  f := TFrame.Create;
  f.Proc := TProc.Create;
  f.Proc.Module := m;
  f.Vars := o.Vars;
  f.Inst := o;
  try
    for i := 0 to High(Module(m).Decls) do Declare(f, o.Vars, Module(m).Decls[i]);
  finally
    f.Proc.Free;
    f.Free;
  end;
  pr := FindMember(m, 'class_initialize', 0);
  if pr <> nil then CallOn(o, pr, nil, nil, []);
  Result := VObj(o);
end;

{ a variable of a Type is copied when it is assigned; everything else is as it is }
function TVbaRunner.CopyOf(const v: TVal): TVal;
var
  from, to_: TRecObj;
  x, y: TVbaVar;
  pair: specialize TPair<string, TVbaVar>;
  a: TVbaArray;
  i: Integer;
begin
  Result := v;
  if (v.K <> vtObj) or not (v.O is TRecObj) then exit;
  from := TRecObj(v.O);
  to_ := TRecObj.Create(Pool);
  to_.Runner := Self;
  to_.Name := from.Name;
  to_.Vars := TVbaVars.Create;
  for pair in from.Vars do
  begin
    x := pair.Value;
    y := NewVar(to_.Vars, pair.Key, x.TypeName);
    if x.V.K = vtArray then
    begin
      a := TVbaArray.Create(Pool);
      a.Lo := Copy(x.V.A.Lo);
      a.Len := Copy(x.V.A.Len);
      SetLength(a.Data, Length(x.V.A.Data));
      for i := 0 to High(a.Data) do a.Data[i] := CopyOf(x.V.A.Data[i]);
      y.V := VArr(a);
    end
    else y.V := CopyOf(x.V);
  end;
  Result := VObj(to_);
end;

{ a member of a class module: kind 0 Sub or Function, 1 to 3 Property Get, Let, Set }
function TVbaRunner.FindMember(m: Integer; const name: string; kind: Integer): TProc;
var
  i: Integer;
begin
  for i := 0 to High(Module(m).Procs) do
    if (Module(m).Procs[i].PropKind = kind) and SameText(Module(m).Procs[i].Name, name) then exit(Module(m).Procs[i]);
  Result := nil;
end;

function TVbaRunner.CallOn(inst: TVbaObject; pr: TProc; caller: TFrame; call: TExpr; const given: array of TVal): TVal;
begin
  FNextInst := inst;
  Result := CallProc(pr, caller, call, given);
end;

function TVbaHost.Global(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  v := VEmpty;
  Result := False;
end;

function TVbaHost.SetGlobal(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := False;
end;

function TVbaHost.MessageBox(const text, title: string; buttons: Integer): Integer;
begin
  Result := 1;
end;

function TVbaHost.InputBox(const prompt, title, default_: string; out value: string): Boolean;
begin
  value := '';
  Result := False;
end;

procedure TVbaHost.DebugPrint(const s: string);
begin
end;

function TVbaHost.KeepRunning: Boolean;
begin
  Result := True;
end;

function TVbaHost.FormatValue(const v: TVal; const code: string): string;
begin
  Result := ToStr(v);
end;

constructor TVbaRunner.Create(host: TVbaHost);
begin
  FHost := host;
  FModules := TList.Create;
  FVarList := TList.Create;
  FSources := TStringList.Create;
  Pool := TVbaPool.Create;
  MaxSteps := 20000000;
  ErrObject := TErrObject.Create(Pool);
end;

destructor TVbaRunner.Destroy;
var
  i: Integer;
begin
  for i := 0 to FModules.Count - 1 do TObject(FModules[i]).Free;
  FModules.Free;
  for i := 0 to High(FModVars) do FModVars[i].Free;
  for i := 0 to FVarList.Count - 1 do TObject(FVarList[i]).Free;
  FVarList.Free;
  FSources.Free;
  Pool.Free;
  inherited Destroy;
end;

function TVbaRunner.Module(i: Integer): TVbaModuleTree;
begin
  Result := TVbaModuleTree(FModules[i]);
end;

procedure TVbaRunner.AddModule(const name, source: string);
begin
  FModules.Add(ParseVbaModule(name, source, FModules.Count));
  SetLength(FModVars, FModules.Count);
  FModVars[High(FModVars)] := nil;
  SetLength(FClasses, FModules.Count);
  FSources.Add(source);
end;

{ A class module says of itself that it has a global name space but, unlike a sheet's module, no base; without such
  lines, one that the code makes an object of with New is one. }
procedure TVbaRunner.FindClasses;
var
  i, k, p, e: Integer;
  text, name: string;
begin
  for k := 0 to FModules.Count - 1 do
  begin
    FClasses[k] := (Pos('Attribute VB_GlobalNameSpace', FSources[k]) > 0) and (Pos('Attribute VB_Base', FSources[k]) = 0);
    if FClasses[k] then continue;
    name := LowerCase(Module(k).Name);
    for i := 0 to FSources.Count - 1 do
    begin
      text := LowerCase(FSources[i]);
      p := Pos('new ' + name, text);
      while p > 0 do
      begin
        e := p + 4 + Length(name);
        if ((p = 1) or (text[p - 1] in [' ', #9, '=', '('])) and ((e > Length(text)) or not (text[e] in ['a'..'z', '0'..'9', '_'])) then
          FClasses[k] := True;
        p := PosEx('new ' + name, text, p + 1);
      end;
    end;
  end;
end;

function TVbaRunner.Macros: specialize TArray<TVbaProcInfo>;
var
  m, i, n: Integer;
  pr: TProc;
begin
  Result := nil;
  n := 0;
  FindClasses;
  for m := 0 to FModules.Count - 1 do
    for i := 0 to High(Module(m).Procs) do
    begin
      pr := Module(m).Procs[i];
      { as in Excel: public Subs that need nothing; and event handlers are not for starting by hand }
      if FClasses[m] or (pr.PropKind > 0) or pr.IsFunction or pr.IsPrivate or ((Length(pr.Params) > 0) and not pr.Params[0].IsOptional) then continue;
      SetLength(Result, n + 1);
      Result[n].Module := Module(m).Name;
      Result[n].Name := pr.Name;
      Result[n].Line := pr.Line;
      Inc(n);
    end;
end;

function TVbaRunner.FindProc(const name: string; fromModule: Integer): TProc;
var
  m, i: Integer;
  low, modName: string;
  p: Integer;
begin
  low := LowerCase(name);
  modName := '';
  p := Pos('.', low);
  if p > 0 then
  begin
    modName := Copy(low, 1, p - 1);
    low := Copy(low, p + 1, MaxInt);
  end;
  { its own module first }
  if (modName = '') and (fromModule >= 0) then
    for i := 0 to High(Module(fromModule).Procs) do
      if (Module(fromModule).Procs[i].PropKind < 2) and (LowerCase(Module(fromModule).Procs[i].Name) = low) then exit(Module(fromModule).Procs[i]);
  for m := 0 to FModules.Count - 1 do
  begin
    if (modName <> '') and (LowerCase(Module(m).Name) <> modName) then continue;
    for i := 0 to High(Module(m).Procs) do
      if (Module(m).Procs[i].PropKind < 2) and not ((modName = '') and FClasses[m]) and
        (LowerCase(Module(m).Procs[i].Name) = low) and ((modName <> '') or not Module(m).Procs[i].IsPrivate) then
        exit(Module(m).Procs[i]);
  end;
  Result := nil;
end;

function TVbaRunner.NewVar(vars: TVbaVars; const name, typeName: string): TVbaVar;
begin
  Result := TVbaVar.Create;
  FVarList.Add(Result);
  Result.TypeName := typeName;
  Result.V := Default_(typeName);
  vars.AddOrSetValue(name, Result);
end;

function TVbaRunner.Default_(const typeName: string): TVal;
var
  def: TTypeDef;
begin
  case typeName of
    'integer', 'long', 'longlong', 'byte', 'double', 'single', 'currency', 'decimal': Result := VNum(0);
    'string': Result := VStr('');
    'boolean': Result := VBool(False);
    'date': Result := VDateV(0);
    '', 'variant': Result := VEmpty;
  else
    if TypeDef(typeName, def) then Result := NewRecord(def) else Result := VNothing;
  end;
end;

function TVbaRunner.IsEnum(const name: string): Boolean;
var
  m, i: Integer;
begin
  for m := 0 to FModules.Count - 1 do
    for i := 0 to High(Module(m).Enums) do
      if Module(m).Enums[i] = name then exit(True);
  Result := False;
end;

function TVbaRunner.NewRecord(const def: TTypeDef): TVal;
var
  o: TRecObj;
  f: TFrame;
  i: Integer;
begin
  Step;
  Inc(FDepth);
  if FDepth > 200 then VbaFail(28, 'A Type that holds itself');
  o := TRecObj.Create(Pool);
  o.Runner := Self;
  o.Name := def.Name;
  o.Vars := TVbaVars.Create;
  f := TFrame.Create;
  f.Proc := TProc.Create;
  f.Vars := o.Vars;
  try
    for i := 0 to High(def.Fields) do Declare(f, o.Vars, def.Fields[i]);
  finally
    f.Proc.Free;
    f.Free;
    Dec(FDepth);
  end;
  Result := VObj(o);
end;

function TVbaRunner.Coerce(const v: TVal; const typeName: string): TVal;

  function Whole(lo, hi: Double): TVal;
  var
    d: Double;
  begin
    d := ToNum(v);
    if (d < lo - 0.5) or (d > hi + 0.5) then VbaFail(6, 'Overflow');
    Result := VNum(Round(d));
  end;

begin
  case typeName of
    'integer': Result := Whole(-32768, 32767);
    'long': Result := Whole(-2147483648.0, 2147483647.0);
    'byte': Result := Whole(0, 255);
    'longlong': Result := Whole(-9E15, 9E15);
    'double', 'single', 'currency', 'decimal': Result := VNum(ToNum(v));
    'string': Result := VStr(ToStr(v));
    'boolean': Result := VBool(ToBool(v));
    'date':
      if v.K = vtStr then Result := VDateV(TextToDate(v.S)) else Result := VDateV(ToNum(v));
  else
    Result := v;
  end;
end;

function TVbaRunner.LookupVar(f: TFrame; const name: string): TVbaVar;
var
  m: Integer;
begin
  if (f <> nil) and f.Vars.TryGetValue(name, Result) then exit;
  if (f <> nil) and (f.Inst <> nil) and TClassObj(f.Inst).Vars.TryGetValue(name, Result) then exit;
  if (f <> nil) and (f.Proc <> nil) then
    if (FModVars[f.Proc.Module] <> nil) and FModVars[f.Proc.Module].TryGetValue(name, Result) then exit;
  { a Public one of another module }
  for m := 0 to High(FModVars) do
    if (FModVars[m] <> nil) and FModVars[m].TryGetValue(name, Result) then exit;
  Result := nil;
end;

procedure TVbaRunner.Step;
begin
  Inc(FSteps);
  if FSteps > MaxSteps then raise EVbaStop.Create('The macro ran too long and was stopped');
  if (FSteps and 1023 = 0) and not FHost.KeepRunning then raise EVbaStop.Create('The macro was stopped');
end;

procedure TVbaRunner.Declare(f: TFrame; vars: TVbaVars; s: TStmt);
var
  i, k, n, total, lo, hi: Integer;
  d: TDecl;
  x: TVbaVar;
  a: TVbaArray;
  old: TVbaArray;
  j, keep: Integer;
begin
  for i := 0 to High(s.Decls) do
  begin
    d := s.Decls[i];
    x := nil;
    vars.TryGetValue(d.Name, x);
    if s.IsRedim then
    begin
      if x = nil then x := LookupVar(f, d.Name);
      if x = nil then x := NewVar(vars, d.Name, d.TypeName);
    end
    else
    begin
      { a Dim met again (in a loop) keeps what the variable holds }
      if x <> nil then continue;
      x := NewVar(vars, d.Name, d.TypeName);
    end;
    if s.IsConst then
    begin
      x.V := Eval(f, d.Init);
      if d.TypeName <> '' then x.V := Coerce(x.V, d.TypeName);
      x.IsConst := True;
      continue;
    end;
    if d.IsArray then
    begin
      old := nil;
      if (x.V.K = vtArray) then old := x.V.A;
      a := TVbaArray.Create(Pool);
      n := Length(d.Dims) div 2;
      if n = 0 then
      begin
        { a dynamic array, not yet sized }
        x.V := VArr(a);
        continue;
      end;
      SetLength(a.Lo, n);
      SetLength(a.Len, n);
      total := 1;
      for k := 0 to n - 1 do
      begin
        if d.Dims[k * 2] <> nil then lo := ToLong(Eval(f, d.Dims[k * 2]))
        else if (f <> nil) and (f.Proc <> nil) then lo := Module(f.Proc.Module).Base
        else lo := 0;
        hi := ToLong(Eval(f, d.Dims[k * 2 + 1]));
        if (hi < lo - 1) or (Int64(hi) - lo >= 1000000) then VbaFail(9, 'Subscript out of range');
        a.Lo[k] := lo;
        a.Len[k] := hi - lo + 1;
        if Int64(total) * a.Len[k] > 1000000 then VbaFail(7, 'Out of memory: the array is too large');
        total := total * a.Len[k];
      end;
      SetLength(a.Data, total);
      for k := 0 to total - 1 do a.Data[k] := Default_(d.TypeName);
      if s.IsRedim and s.Preserve and (old <> nil) and (Length(old.Len) > 0) then
      begin
        if Length(old.Len) <> n then VbaFail(9, 'Subscript out of range');
        if n = 1 then
          for j := 0 to Min(old.Len[0], a.Len[0]) - 1 do a.Data[j] := old.Data[j]
        else
        begin
          { only the last dimension may change }
          for k := 0 to n - 2 do
            if (old.Len[k] <> a.Len[k]) then VbaFail(9, 'Subscript out of range');
          keep := Min(old.Len[n - 1], a.Len[n - 1]);
          for j := 0 to Length(old.Data) div Max(1, old.Len[n - 1]) - 1 do
            for k := 0 to keep - 1 do a.Data[j * a.Len[n - 1] + k] := old.Data[j * old.Len[n - 1] + k];
        end;
      end;
      x.V := VArr(a);
    end
    else if d.IsNew then
      x.V := NewOf(d.TypeName);
  end;
end;

function TVbaRunner.EvalArgs(f: TFrame; e: TExpr): TVbaArgs;
var
  i: Integer;
begin
  SetLength(Result, Length(e.Args));
  for i := 0 to High(e.Args) do
  begin
    Result[i].Name := e.Names[i];
    if e.Args[i] = nil then Result[i].V := VMissing else Result[i].V := Eval(f, e.Args[i]);
  end;
end;

function TVbaRunner.Index(const v: TVal; const args: TVbaArgs): TVal;
var
  idx: array of Integer;
  i: Integer;
begin
  if v.K = vtArray then
  begin
    SetLength(idx, Length(args));
    for i := 0 to High(args) do idx[i] := ToLong(args[i].V);
    exit(v.A.Data[v.A.Index(idx)]);
  end;
  if v.K = vtObj then exit(Member(v.O, '', args));
  VbaFail(13, 'Type mismatch: this is not an array');
  Result := VEmpty;
end;

function TVbaRunner.Member(obj: TVbaObject; const name: string; const args: TVbaArgs): TVal;
begin
  if not obj.Get(name, args, Result) then
  begin
    if name = '' then VbaFail(438, obj.TypeName + ' has no default value');
    VbaFail(438, '"' + name + '" of ' + obj.TypeName + ' is not supported');
  end;
end;

function TVbaRunner.MemberOf(f: TFrame; e: TExpr): TVbaObject;
var
  v: TVal;
begin
  if e.Obj = nil then
  begin
    if Length(f.Withs) = 0 then VbaFail(91, 'A name starting with a point outside With');
    v := f.Withs[High(f.Withs)];
  end
  else
    v := Eval(f, e.Obj);
  Result := ToObj(v);
end;

function TVbaRunner.EvalName(f: TFrame; const name: string; const args: TVbaArgs; hasArgs: Boolean): TVal;
var
  x: TVbaVar;
  pr: TProc;
  vals: array of TVal;
  i: Integer;
begin
  { inside a function its name is the value it returns; with brackets it calls itself }
  x := LookupVar(f, name);
  if (x <> nil) and not (hasArgs and (f.Proc <> nil) and f.Proc.IsFunction and (LowerCase(f.Proc.Name) = name)) then
  begin
    if hasArgs and (Length(args) > 0) then exit(Index(x.V, args));
    exit(x.V);
  end;
  pr := FindProc(name, f.Proc.Module);
  if pr <> nil then
  begin
    SetLength(vals, Length(args));
    for i := 0 to High(args) do vals[i] := args[i].V;
    exit(CallProc(pr, f, nil, vals));
  end;
  if name = 'err' then exit(VObj(ErrObject));
  if (name = 'me') and (f.Inst <> nil) then exit(VObj(f.Inst));
  if FHost.Global(name, args, Result) then exit;
  if Builtin(name, args, Result) then exit;
  if Constant(name, Result) then exit;
  if Module(f.Proc.Module).Explicit or hasArgs then VbaFail(35, '"' + name + '" is not defined or not supported');
  Result := NewVar(f.Vars, name, '').V;
end;

{ the procedure of the program that e calls with arguments, or nil }
function TVbaRunner.CalledProc(f: TFrame; e: TExpr): TProc;
var
  x: TVbaVar;
begin
  Result := nil;
  if e.Obj.Kind = ekName then
  begin
    x := LookupVar(f, e.Obj.Name);
    if (x = nil) or (f.Proc.IsFunction and (LowerCase(f.Proc.Name) = e.Obj.Name)) then Result := FindProc(e.Obj.Name, f.Proc.Module);
  end
  else if (e.Obj.Kind = ekMember) and (e.Obj.Obj <> nil) and (e.Obj.Obj.Kind = ekName) and (LookupVar(f, e.Obj.Obj.Name) = nil) then
    Result := FindProc(e.Obj.Obj.Name + '.' + e.Obj.Name, -1);
end;

function TVbaRunner.RunNamed(f: TFrame; const args: TVbaArgs): TVal;
var
  name: string;
  pr: TProc;
  vals: array of TVal;
  i: Integer;
begin
  if Length(args) = 0 then VbaFail(449, 'Application.Run needs the name of a macro');
  name := ToStr(args[0].V);
  { 'Book.xlsm'!Module1.Name }
  name := Copy(name, LastDelimiter('!', name) + 1, MaxInt);
  pr := FindProc(name, -1);
  if pr = nil then VbaFail(1004, 'There is no macro called ' + name);
  SetLength(vals, Length(args) - 1);
  for i := 1 to High(args) do vals[i - 1] := args[i].V;
  Result := CallProc(pr, f, nil, vals);
end;

function TVbaRunner.Eval(f: TFrame; e: TExpr): TVal;
var
  v: TVal;
  name: string;
  obj: TVbaObject;
  pr: TProc;
begin
  FLine := e.Line;
  case e.Kind of
    ekLit: Result := e.Val;
    ekName: Result := EvalName(f, e.Name, nil, False);
    ekMember:
      begin
        { a module named in front: Module1.Total }
        if (e.Obj <> nil) and (e.Obj.Kind = ekName) and (LookupVar(f, e.Obj.Name) = nil) and (FindProc(e.Obj.Name + '.' + e.Name, -1) <> nil) then
          exit(CallProc(FindProc(e.Obj.Name + '.' + e.Name, -1), f, nil, []));
        { Colour.Red of an Enum }
        if (e.Obj <> nil) and (e.Obj.Kind = ekName) and IsEnum(e.Obj.Name) then exit(EvalName(f, e.Name, nil, False));
        { VBA.Trim and the like }
        if (e.Obj <> nil) and (e.Obj.Kind = ekName) and (e.Obj.Name = 'vba') then exit(EvalName(f, e.Name, nil, False));
        Result := Member(MemberOf(f, e), e.Name, nil);
      end;
    ekCall:
      if CalledProc(f, e) <> nil then Result := CallProc(CalledProc(f, e), f, e, [])
      else if e.Obj.Kind = ekName then Result := EvalName(f, e.Obj.Name, EvalArgs(f, e), True)
      else if e.Obj.Kind = ekMember then
      begin
        name := e.Obj.Name;
        if (e.Obj.Obj <> nil) and (e.Obj.Obj.Kind = ekName) and (e.Obj.Obj.Name = 'vba') then exit(EvalName(f, name, EvalArgs(f, e), True));
        if (name = 'run') and (e.Obj.Obj <> nil) and (e.Obj.Obj.Kind = ekName) and (e.Obj.Obj.Name = 'application') then
          Result := RunNamed(f, EvalArgs(f, e))
        else
        begin
          obj := MemberOf(f, e.Obj);
          pr := nil;
          if obj is TClassObj then pr := FindMember(TClassObj(obj).No, name, 0);
          if pr <> nil then Result := CallOn(obj, pr, f, e, [])
          else Result := Member(obj, name, EvalArgs(f, e));
        end;
      end
      else
        Result := Index(Eval(f, e.Obj), EvalArgs(f, e));
    ekUnary:
      begin
        v := Eval(f, e.Obj);
        if e.Name = '(' then Result := Plain(v)
        else if e.Name = 'not' then
        begin
          v := Plain(v);
          if v.K = vtBool then Result := VBool(v.N = 0) else Result := VNum(not ToLong(v));
        end
        else if e.Name = '-' then Result := VNum(-ToNum(v))
        else Result := VNum(ToNum(v));
      end;
    ekBinary: Result := Binary(f, e);
    ekNew: Result := NewOf(e.Name);
    ekTypeOf:
      begin
        v := Eval(f, e.Obj);
        Result := VBool((v.K = vtObj) and SameText(v.O.TypeName, e.Name));
      end;
  end;
end;

function TVbaRunner.Binary(f: TFrame; e: TExpr): TVal;
var
  a, b: TVal;
  op: string;
  c: Integer;
  x, y: Int64;
  d: Double;

  function Compare: Integer;
  var
    da, db: Double;
  begin
    if (a.K = vtStr) and (b.K in [vtStr, vtEmpty]) or (b.K = vtStr) and (a.K = vtEmpty) then
      Result := Sign(CompareStr(ToStr(a), ToStr(b)))
    else
    begin
      { a number and a text that is not one: the number is the smaller }
      if (a.K = vtStr) and not IsNumberText(a.S, da) then exit(1);
      if (b.K = vtStr) and not IsNumberText(b.S, db) then exit(-1);
      da := ToNum(a);
      db := ToNum(b);
      Result := Sign(da - db);
    end;
  end;

begin
  op := e.Name;
  a := Eval(f, e.Obj);
  b := Eval(f, e.Right);
  if op = 'is' then
  begin
    if not (a.K in [vtObj, vtNothing]) or not (b.K in [vtObj, vtNothing]) then VbaFail(424, 'Object required');
    exit(VBool((a.K = b.K) and ((a.K = vtNothing) or (a.O = b.O))));
  end;
  a := Plain(a);
  b := Plain(b);
  if (a.K = vtErr) or (b.K = vtErr) then VbaFail(13, 'Type mismatch: the cell holds an error value');
  if (a.K = vtArray) or (b.K = vtArray) then VbaFail(13, 'Type mismatch: an array where one value is needed');
  if op = '&' then
  begin
    if a.K = vtNull then a := VStr('');
    if b.K = vtNull then b := VStr('');
    a := VStr(ToStr(a) + ToStr(b));
    if Length(a.S) > 4000000 then VbaFail(14, 'Out of string space');
    exit(a);
  end;
  if (a.K = vtNull) or (b.K = vtNull) then exit(VNull);
  case op of
    '+':
      if (a.K = vtStr) and (b.K in [vtStr, vtEmpty]) or (b.K = vtStr) and (a.K = vtEmpty) then Result := VStr(ToStr(a) + ToStr(b))
      else if (a.K = vtDate) or (b.K = vtDate) then Result := VDateV(ToNum(a) + ToNum(b))
      else Result := VNum(ToNum(a) + ToNum(b));
    '-':
      if (a.K = vtDate) and (b.K <> vtDate) then Result := VDateV(ToNum(a) - ToNum(b))
      else Result := VNum(ToNum(a) - ToNum(b));
    '*': Result := VNum(ToNum(a) * ToNum(b));
    '/':
      begin
        d := ToNum(b);
        if d = 0 then VbaFail(11, 'Division by zero');
        Result := VNum(ToNum(a) / d);
      end;
    '\', 'mod':
      begin
        x := ToLong(a);
        y := ToLong(b);
        if y = 0 then VbaFail(11, 'Division by zero');
        if op = '\' then Result := VNum(x div y) else Result := VNum(x mod y);
      end;
    '^':
      begin
        d := ToNum(a);
        if (d < 0) and (Frac(ToNum(b)) <> 0) then VbaFail(5, 'Invalid procedure call or argument');
        Result := VNum(Power(d, ToNum(b)));
      end;
    '=', '<>', '<', '>', '<=', '>=':
      begin
        c := Compare;
        case op of
          '=': Result := VBool(c = 0);
          '<>': Result := VBool(c <> 0);
          '<': Result := VBool(c < 0);
          '>': Result := VBool(c > 0);
          '<=': Result := VBool(c <= 0);
        else
          Result := VBool(c >= 0);
        end;
      end;
    'like': Result := VBool(LikeMatch(ToStr(a), ToStr(b)));
    'and', 'or', 'xor', 'eqv', 'imp':
      begin
        x := ToLong(a);
        y := ToLong(b);
        case op of
          'and': x := x and y;
          'or': x := x or y;
          'xor': x := x xor y;
          'eqv': x := not (x xor y);
        else
          x := (not x) or y;
        end;
        if (a.K = vtBool) and (b.K = vtBool) then Result := VBool(x <> 0) else Result := VNum(x);
      end;
  else
    VbaFail(5, 'Unknown operator ' + op);
  end;
  if (Result.K in [vtNum, vtDate]) and (IsNan(Result.N) or IsInfinite(Result.N)) then VbaFail(6, 'Overflow');
end;

procedure TVbaRunner.Assign(f: TFrame; s: TStmt);
var
  v: TVal;
  t, callee: TExpr;
  x: TVbaVar;
  obj: TVbaObject;
  args: TVbaArgs;
  name: string;
  idx: array of Integer;
  i: Integer;

  { what is stored: the object itself with Set, else its value; an array is copied }
  function Stored: TVal;
  var
    a: TVbaArray;
  begin
    if s.IsSet then
    begin
      if not (v.K in [vtObj, vtNothing]) then VbaFail(424, 'Object required');
      exit(v);
    end;
    if (v.K = vtObj) and (v.O is TRecObj) then exit(CopyOf(v));
    Result := Plain(v);
    if Result.K = vtArray then
    begin
      a := TVbaArray.Create(Pool);
      a.Lo := Copy(Result.A.Lo);
      a.Len := Copy(Result.A.Len);
      a.Data := Copy(Result.A.Data);
      Result := VArr(a);
    end;
  end;

  procedure PutValue(o: TVbaObject; const member_: string; const a: TVbaArgs);
  var
    r: TVal;
  begin
    if o.TakesObject(member_) and (v.K = vtObj) and o.Put(member_, a, v) then exit;
    if (o is TClassObj) or (o is TRecObj) then
    begin
      if o.Put(member_, a, Plain(v)) then exit;
      VbaFail(438, '"' + member_ + '" of ' + o.TypeName + ' cannot be set');
    end;
    if o.Put(member_, a, Plain(v)) then exit;
    { Cells(1, 2).Font(…) = : the member is an object whose value is set }
    if (member_ <> '') and o.Get(member_, a, r) and (r.K = vtObj) and r.O.Put('', nil, Plain(v)) then exit;
    VbaFail(438, 'Setting "' + member_ + '" of ' + o.TypeName + ' is not supported');
  end;

begin
  v := Eval(f, s.Value);
  t := s.Target;
  case t.Kind of
    ekName:
      begin
        x := LookupVar(f, t.Name);
        { a property of its own, set by its bare name inside a class }
        if (x = nil) and (f.Inst <> nil) and ((FindMember(f.Proc.Module, t.Name, 2) <> nil) or (FindMember(f.Proc.Module, t.Name, 3) <> nil)) then
        begin
          PutValue(f.Inst, t.Name, nil);
          exit;
        end;
        if x = nil then
        begin
          if not s.IsSet and FHost.SetGlobal(t.Name, nil, Plain(v)) then exit;
          if Module(f.Proc.Module).Explicit then VbaFail(35, 'Variable "' + t.Name + '" is not declared');
          x := NewVar(f.Vars, t.Name, '');
        end;
        if x.IsConst then VbaFail(10, '"' + t.Name + '" is a constant');
        if s.IsSet then x.V := Stored
        else if (x.V.K = vtObj) and (x.TypeName <> '') and (x.TypeName <> 'variant') and not (x.V.O is TRecObj) then
          PutValue(x.V.O, '', nil)
        else if Stored.K = vtArray then x.V := Stored
        else x.V := Coerce(Stored, x.TypeName);
      end;
    ekMember:
      begin
        obj := MemberOf(f, t);
        if s.IsSet then
        begin
          if not obj.Put(t.Name, nil, Stored) then VbaFail(438, 'Setting "' + t.Name + '" is not supported');
        end
        else
          PutValue(obj, t.Name, nil);
      end;
    ekCall:
      begin
        callee := t.Obj;
        args := EvalArgs(f, t);
        if callee.Kind = ekName then
        begin
          name := callee.Name;
          x := LookupVar(f, name);
          if x <> nil then
          begin
            if x.V.K = vtArray then
            begin
              SetLength(idx, Length(args));
              for i := 0 to High(args) do idx[i] := ToLong(args[i].V);
              if x.TypeName = '' then x.V.A.Data[x.V.A.Index(idx)] := Stored
              else x.V.A.Data[x.V.A.Index(idx)] := Coerce(Stored, x.TypeName);
              exit;
            end;
            obj := ToObj(x.V);
            PutValue(obj, '', args);
            exit;
          end;
          if not s.IsSet and FHost.SetGlobal(name, args, Plain(v)) then exit;
          obj := ToObj(EvalName(f, name, args, True));
          PutValue(obj, '', nil);
        end
        else if callee.Kind = ekMember then
          PutValue(MemberOf(f, callee), callee.Name, args)
        else
          PutValue(ToObj(Index(Eval(f, callee), args)), '', nil);
      end;
  else
    VbaFail(5, 'This cannot be assigned to');
  end;
end;

function TVbaRunner.CallProc(pr: TProc; caller: TFrame; call: TExpr; const given: array of TVal): TVal;
var
  f: TFrame;
  i, j, n: Integer;
  par: TParam;
  x, outer: TVbaVar;
  v: TVal;
  a: TExpr;
  args: array of TExpr;
  a2: TVbaArray;
  sig: TSignal;
  line: Integer;
begin
  if pr.Error <> '' then
  begin
    FLine := pr.ErrorLine;
    ErrorModule := Module(pr.Module).Name;
    raise EVbaStop.Create(pr.Name + ' cannot run: ' + pr.Error);
  end;
  Inc(FDepth);
  if FDepth > 200 then VbaFail(28, 'Out of stack space');
  line := FLine;
  f := TFrame.Create;
  f.Proc := pr;
  f.Vars := TVbaVars.Create;
  if FNextInst <> nil then f.Inst := FNextInst
  else if (caller <> nil) and (caller.Inst <> nil) and (pr.Module = caller.Proc.Module) then f.Inst := caller.Inst;
  FNextInst := nil;
  try
    { the arguments in the order of the parameters }
    SetLength(args, Length(pr.Params));
    if call <> nil then
    begin
      n := 0;
      for i := 0 to High(call.Args) do
      begin
        j := n;
        if call.Names[i] <> '' then
        begin
          j := High(pr.Params);
          while (j >= 0) and (pr.Params[j].Name <> call.Names[i]) do Dec(j);
          if j < 0 then VbaFail(448, 'Named argument not found: ' + call.Names[i]);
        end;
        if (j <= High(pr.Params)) and pr.Params[j].IsParamArray then break;
        if (High(pr.Params) >= 0) and (j > High(args)) and pr.Params[High(pr.Params)].IsParamArray then break;
        if j > High(args) then VbaFail(450, 'Wrong number of arguments for ' + pr.Name);
        args[j] := call.Args[i];
        Inc(n);
      end;
    end
    else if Length(given) > Length(pr.Params) then
      VbaFail(450, 'Wrong number of arguments for ' + pr.Name);
    for i := 0 to High(pr.Params) do
    begin
      par := pr.Params[i];
      if par.IsParamArray then
      begin
        a2 := TVbaArray.Create(Pool);
        SetLength(a2.Lo, 1);
        SetLength(a2.Len, 1);
        if call <> nil then
          for j := i to High(call.Args) do
          begin
            SetLength(a2.Data, Length(a2.Data) + 1);
            a2.Data[High(a2.Data)] := Eval(caller, call.Args[j]);
          end
        else
          for j := i to High(given) do
          begin
            SetLength(a2.Data, Length(a2.Data) + 1);
            a2.Data[High(a2.Data)] := given[j];
          end;
        a2.Len[0] := Length(a2.Data);
        NewVar(f.Vars, par.Name, '').V := VArr(a2);
        continue;
      end;
      a := args[i];
      if (a <> nil) or ((call = nil) and (i <= High(given))) then
      begin
        { a variable given ByRef is the parameter itself }
        outer := nil;
        if (a <> nil) and (a.Kind = ekName) and not par.ByVal then outer := LookupVar(caller, a.Name);
        if (outer <> nil) and not outer.IsConst and ((par.TypeName = '') or (par.TypeName = outer.TypeName)) then
        begin
          f.Vars.AddOrSetValue(par.Name, outer);
          continue;
        end;
        if a <> nil then v := Eval(caller, a) else v := given[i];
        x := NewVar(f.Vars, par.Name, par.TypeName);
        if v.K in [vtObj, vtNothing, vtArray] then x.V := v else x.V := Coerce(v, par.TypeName);
      end
      else
      begin
        if not par.IsOptional then VbaFail(449, 'Argument not optional: ' + par.Name + ' of ' + pr.Name);
        x := NewVar(f.Vars, par.Name, par.TypeName);
        if par.Default_ <> nil then x.V := Eval(f, par.Default_)
        else if (par.TypeName = '') or (par.TypeName = 'variant') then x.V := VMissing;
      end;
    end;
    if pr.IsFunction then NewVar(f.Vars, LowerCase(pr.Name), pr.RetType);
    sig := Run(f, pr.Body);
    if pr = FWatch then
      for i := 0 to High(pr.Params) do
        if i <= High(FOut) then FOut[i] := f.Vars[pr.Params[i].Name].V;
    if sig = sgGoto then VbaFail(35, 'Label not found: ' + f.GotoLabel);
    Result := VEmpty;
    if pr.IsFunction then Result := f.Vars[LowerCase(pr.Name)].V;
    if sig = sgEnd then raise EAbort.Create('End');
    FLine := line;
  finally
    Dec(FDepth);
    f.Vars.Free;
    f.Free;
  end;
end;

{ the statements of a block, with what a jump and an error do }
function TVbaRunner.Run(f: TFrame; const b: TBlock; from: Integer): TSignal;
var
  i, k: Integer;

  function LabelAt(const list: TBlock; const name: string): Integer;
  var
    j: Integer;
  begin
    for j := 0 to High(list) do
      if (list[j].Kind = skLabel) and (list[j].Text = name) then exit(j);
    Result := -1;
  end;

  { the handler of On Error GoTo runs from here, at the statement that failed, so that Resume can go back to it }
  function Handle: TSignal;
  var
    at: Integer;
  begin
    at := LabelAt(f.Proc.Body, f.OnError);
    if at < 0 then VbaFail(35, 'Label not found: ' + f.OnError);
    f.Handling := True;
    Result := Run(f, f.Proc.Body, at);
    { a handler that reaches the end of the procedure leaves it }
    if Result = sgNone then Result := sgExitProc;
  end;

var
  failed: Boolean;
begin
  i := from;
  while i <= High(b) do
  begin
    failed := False;
    try
      Result := Exec(f, b[i]);
    except
      on e: EVbaError do
      begin
        if e.Line = 0 then e.Line := FLine;
        if (f.OnError = '') or f.Handling then raise;
        TErrObject(ErrObject).Raised(e.Number, e.Message);
        failed := True;
      end;
    end;
    if failed then
    begin
      if f.OnError = '*' then
      begin
        Inc(i);
        continue;
      end;
      Result := Handle;
      if Result in [sgResume, sgResumeNext] then
      begin
        if Result = sgResumeNext then Inc(i);
        continue;
      end;
    end;
    if Result = sgGoto then
    begin
      k := LabelAt(b, f.GotoLabel);
      if k < 0 then exit;             { an outer block has it }
      i := k;
      continue;
    end;
    if Result <> sgNone then exit;
    Inc(i);
  end;
  Result := sgNone;
end;

function TVbaRunner.Exec(f: TFrame; s: TStmt): TSignal;
var
  i, k: Integer;
  v, sel: TVal;
  d, stop_, step_: Double;
  x: TVbaVar;
  list: TVals;
  arm: TCaseArm;
  hit: Boolean;
  t, fn, n: TExpr;
  pr: TProc;
  a: TVbaArray;
  obj: TVbaObject;
  r: TVal;

  function Cmp(const l: TVal; const op: string; h: TExpr): Boolean;
  var
    e: TExpr;
    lit: TExpr;
  begin
    e := TExpr.Create;
    lit := TExpr.Create;
    try
      lit.Kind := ekLit;
      lit.Val := l;
      lit.Line := h.Line;
      e.Kind := ekBinary;
      e.Name := op;
      e.Obj := lit;
      e.Right := h;
      e.Line := h.Line;
      Result := Binary(f, e).N <> 0;
    finally
      e.Free;
      lit.Free;
    end;
  end;

  function LoopVar(e: TExpr): TVbaVar;
  begin
    if e.Kind <> ekName then VbaFail(5, 'The loop needs a simple variable');
    Result := LookupVar(f, e.Name);
    if Result = nil then
    begin
      if Module(f.Proc.Module).Explicit then VbaFail(35, 'Variable "' + e.Name + '" is not declared');
      Result := NewVar(f.Vars, e.Name, '');
    end;
  end;

begin
  Step;
  FLine := s.Line;
  Result := sgNone;
  case s.Kind of
    skDim: Declare(f, f.Vars, s);
    skAssign: Assign(f, s);
    skLabel: ;
    skCall:
      begin
        t := s.Target;
        fn := t;
        if t.Kind = ekCall then fn := t.Obj;
        { a procedure of the program: its variables may be passed by reference }
        pr := nil;
        if (fn.Kind = ekName) and (LookupVar(f, fn.Name) = nil) then pr := FindProc(fn.Name, f.Proc.Module)
        else if (fn.Kind = ekMember) and (fn.Obj <> nil) and (fn.Obj.Kind = ekName) and (LookupVar(f, fn.Obj.Name) = nil) then
          pr := FindProc(fn.Obj.Name + '.' + fn.Name, -1);
        if pr <> nil then
        begin
          if t.Kind = ekCall then CallProc(pr, f, t, [])
          else
          begin
            n := TExpr.Create;
            try
              CallProc(pr, f, n, []);
            finally
              n.Free;
            end;
          end;
        end
        else if (fn.Kind = ekMember) and (fn.Name = 'print') and (fn.Obj <> nil) and (fn.Obj.Kind = ekName) and (fn.Obj.Name = 'debug') then
        begin
          r := VStr('');
          if t.Kind = ekCall then
            for i := 0 to High(t.Args) do
            begin
              if i > 0 then r.S := r.S + ' ';
              r.S := r.S + ToStr(Eval(f, t.Args[i]));
            end;
          FHost.DebugPrint(r.S);
        end
        else
          Eval(f, t);
      end;
    skIf:
      begin
        for i := 0 to High(s.Conds) do
          if ToBool(Eval(f, s.Conds[i])) then exit(Run(f, s.Blocks[i]));
        Result := Run(f, s.ElseBody);
      end;
    skSelect:
      begin
        sel := Plain(Eval(f, s.Value));
        for i := 0 to High(s.Arms) do
        begin
          arm := s.Arms[i];
          hit := Length(arm.Tests) = 0;
          for k := 0 to High(arm.Tests) do
          begin
            if arm.Tests[k].Op <> '' then hit := Cmp(sel, arm.Tests[k].Op, arm.Tests[k].Low)
            else if arm.Tests[k].High <> nil then hit := Cmp(sel, '>=', arm.Tests[k].Low) and Cmp(sel, '<=', arm.Tests[k].High)
            else hit := Cmp(sel, '=', arm.Tests[k].Low);
            if hit then break;
          end;
          if hit then exit(Run(f, arm.Body));
        end;
      end;
    skFor:
      begin
        x := LoopVar(s.Target);
        v := Plain(Eval(f, s.Value));
        stop_ := ToNum(Eval(f, s.ToExpr));
        step_ := 1;
        if s.StepExpr <> nil then step_ := ToNum(Eval(f, s.StepExpr));
        d := ToNum(v);
        x.V := Coerce(VNum(d), x.TypeName);
        repeat
          d := ToNum(x.V);
          if (step_ >= 0) and (d > stop_) or (step_ < 0) and (d < stop_) then break;
          Result := Run(f, s.Body);
          if Result = sgExitFor then exit(sgNone);
          if Result <> sgNone then exit;
          Step;
          FLine := s.Line;
          x.V := Coerce(VNum(ToNum(x.V) + step_), x.TypeName);
        until False;
      end;
    skForEach:
      begin
        x := LoopVar(s.Target);
        v := Eval(f, s.Value);
        if v.K = vtArray then list := Copy(v.A.Data)
        else if not ToObj(v).Items(list) then VbaFail(438, 'For Each cannot go through this object');
        for i := 0 to High(list) do
        begin
          x.V := list[i];
          Result := Run(f, s.Body);
          if Result = sgExitFor then exit(sgNone);
          if Result <> sgNone then exit;
          Step;
        end;
      end;
    skDo:
      repeat
        if (s.Value <> nil) and not s.TestAtEnd and (ToBool(Eval(f, s.Value)) = s.IsUntil) then break;
        Result := Run(f, s.Body);
        if Result = sgExitDo then exit(sgNone);
        if Result <> sgNone then exit;
        Step;
        FLine := s.Line;
        if (s.Value <> nil) and s.TestAtEnd and (ToBool(Eval(f, s.Value)) = s.IsUntil) then break;
      until False;
    skWith:
      begin
        v := Eval(f, s.Value);
        ToObj(v);
        SetLength(f.Withs, Length(f.Withs) + 1);
        f.Withs[High(f.Withs)] := v;
        try
          Result := Run(f, s.Body);
        finally
          SetLength(f.Withs, Length(f.Withs) - 1);
        end;
      end;
    skExit:
      if s.Text = 'for' then Result := sgExitFor
      else if s.Text = 'do' then Result := sgExitDo
      else Result := sgExitProc;
    skOnError:
      begin
        f.OnError := s.Text;
        f.Handling := False;
        TErrObject(ErrObject).Clear;
      end;
    skGoto:
      begin
        f.GotoLabel := s.Text;
        Result := sgGoto;
      end;
    skResume:
      begin
        if not f.Handling then VbaFail(20, 'Resume without an error');
        f.Handling := False;
        TErrObject(ErrObject).Clear;
        if s.Text = '' then Result := sgResume
        else if s.Text = 'next' then Result := sgResumeNext
        else
        begin
          f.GotoLabel := s.Text;
          Result := sgGoto;
        end;
      end;
    skEnd: Result := sgEnd;
    skErase:
      if s.Target.Kind = ekName then
      begin
        x := LookupVar(f, s.Target.Name);
        if (x <> nil) and (x.V.K = vtArray) then
        begin
          a := TVbaArray.Create(Pool);
          x.V := VArr(a);
        end;
      end;
    skUnsupported: VbaFail(445, s.Text);
  end;
  { sgExitProc ends the procedure wherever it is met }
end;

function TVbaRunner.HasProc(const name: string): Boolean;
begin
  FindClasses;
  Result := FindProc(name, -1) <> nil;
end;

function TVbaRunner.ExecuteEvent(const name: string; var args: array of TVal): Boolean;
var
  i: Integer;
begin
  SetLength(FOut, Length(args));
  for i := 0 to High(args) do FOut[i] := args[i];
  FWatch := FindProc(name, -1);
  try
    Result := Execute(name);
  finally
    FWatch := nil;
  end;
  for i := 0 to High(args) do args[i] := FOut[i];
end;

function TVbaRunner.Execute(const name: string): Boolean;
var
  pr: TProc;
  m, i: Integer;
  f: TFrame;
begin
  Result := False;
  ErrorText := '';
  ErrorModule := '';
  ErrorLine := 0;
  FSteps := 0;
  FDepth := 0;
  FLine := 0;
  pr := FindProc(name, -1);
  if pr = nil then
  begin
    ErrorText := 'There is no macro called ' + name;
    exit;
  end;
  ErrorModule := Module(pr.Module).Name;
  FNextInst := nil;
  FindClasses;
  try
    { the variables of the modules; those of a class module belong to each of its objects }
    for m := 0 to FModules.Count - 1 do
      if (FModVars[m] = nil) and not FClasses[m] then
      begin
        FModVars[m] := TVbaVars.Create;
        f := TFrame.Create;
        f.Proc := TProc.Create;
        f.Proc.Module := m;
        f.Vars := FModVars[m];
        try
          for i := 0 to High(Module(m).Decls) do Declare(f, FModVars[m], Module(m).Decls[i]);
        finally
          f.Proc.Free;
          f.Free;
        end;
      end;
    { (an event handler may take fewer arguments than the event has) }
    if pr = FWatch then CallProc(pr, nil, nil, Copy(FOut, 0, Length(pr.Params)))
    else CallProc(pr, nil, nil, []);
    Result := True;
  except
    on EAbort do Result := True;               { End, or Stop }
    on e: EVbaError do
    begin
      ErrorText := e.Message;
      ErrorLine := e.Line;
      if ErrorLine = 0 then ErrorLine := FLine;
    end;
    on e: EVbaStop do
    begin
      ErrorText := e.Message;
      ErrorLine := FLine;
    end;
    on e: Exception do
    begin
      { whatever else went wrong must not take the program with it }
      ErrorText := e.Message;
      ErrorLine := FLine;
    end;
  end;
end;

function TVbaRunner.CallFunction(const name: string; const args: array of TVal): TVal;
begin
  FSteps := 0;
  FNextInst := nil;
  FindClasses;
  Result := CallProc(FindProc(name, -1), nil, nil, args);
end;

end.
