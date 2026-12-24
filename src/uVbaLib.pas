{ The objects a macro has without any workbook: Err, Collection and a Dictionary; and Like, and dates from text. }
unit uVbaLib;

{$mode objfpc}{$H+}

interface

uses SysUtils, Classes, uVbaValue;

type
  TErrObject = class(TVbaObject)
    Number: Integer;
    Description: string;
    procedure Raised(n: Integer; const msg: string);
    procedure Clear;
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  { Collection, and Scripting.Dictionary when Dictionary is set }
  TCollectionObject = class(TVbaObject)
  private
    FKeys: TStringList;         { in step with FItems; '' for none }
    FPool: TVbaPool;
    FItems: TVals;
    FCount: Integer;
    FNoCase: Boolean;
    function KeyAt(const k: string): Integer;
    function Position(const v: TVal): Integer;
    procedure Append(const item: TVal; const key: string);
    procedure Delete(i: Integer);
  public
    Dictionary: Boolean;
    constructor CreateKind(pool: TVbaPool; dict: Boolean);
    destructor Destroy; override;
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

function NewObject(pool: TVbaPool; const typeName: string): TVal;
function LikeMatch(const s, pattern: string): Boolean;
{ a date written as 2026-01-31 or 1/31/2026 (with or without a time) }
function TextToDate(const s: string): Double;
function TryTextToDate(const s: string; out d: Double): Boolean;

implementation

function NewObject(pool: TVbaPool; const typeName: string): TVal;
begin
  if (typeName = 'collection') then exit(VObj(TCollectionObject.CreateKind(pool, False)));
  if (typeName = 'dictionary') then exit(VObj(TCollectionObject.CreateKind(pool, True)));
  VbaFail(429, 'Objects of the kind "' + typeName + '" cannot be made here');
  Result := VNothing;
end;

procedure TErrObject.Raised(n: Integer; const msg: string);
begin
  Number := n;
  Description := msg;
end;

procedure TErrObject.Clear;
begin
  Number := 0;
  Description := '';
end;

function TErrObject.TypeName: string;
begin
  Result := 'ErrObject';
end;

function TErrObject.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  n: Integer;
  msg: string;
begin
  Result := True;
  v := VEmpty;
  case name of
    '', 'number': v := VNum(Number);
    'description': v := VStr(Description);
    'clear': Clear;
    'raise':
      begin
        n := ToLong(Arg(args, 0, 'number'));
        if Has(args, 2, 'description') then msg := ToStr(Arg(args, 2, 'description'))
        else msg := 'Error ' + IntToStr(n);
        VbaFail(n, msg);
      end;
  else
    Result := False;
  end;
end;

function TErrObject.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := True;
  case name of
    'number': Number := ToLong(v);
    'description': Description := ToStr(v);
  else
    Result := False;
  end;
end;

constructor TCollectionObject.CreateKind(pool: TVbaPool; dict: Boolean);
begin
  FPool := pool;
  inherited Create(pool);
  Dictionary := dict;
  FKeys := TStringList.Create;
  FNoCase := not dict;         { a Collection's keys do not mind case, a Dictionary's do }
end;

destructor TCollectionObject.Destroy;
begin
  FKeys.Free;
  inherited Destroy;
end;

function TCollectionObject.TypeName: string;
begin
  if Dictionary then Result := 'Dictionary' else Result := 'Collection';
end;

function TCollectionObject.KeyAt(const k: string): Integer;
var
  i: Integer;
begin
  for i := 0 to FCount - 1 do
    if FNoCase and SameText(FKeys[i], k) or (FKeys[i] = k) then exit(i);
  Result := -1;
end;

{ Collection(2) is by position (from 1), Collection("x") by key; a Dictionary is always by key }
function TCollectionObject.Position(const v: TVal): Integer;
begin
  if Dictionary then exit(KeyAt(ToStr(v)));
  if v.K = vtStr then Result := KeyAt(v.S) else Result := ToLong(v) - 1;
  if (Result < 0) or (Result >= FCount) then VbaFail(5, 'The collection has no such item');
end;

procedure TCollectionObject.Append(const item: TVal; const key: string);
begin
  if FCount >= 100000 then VbaFail(7, 'Out of memory: the collection is too large');
  if FCount >= Length(FItems) then SetLength(FItems, FCount * 2 + 8);
  FItems[FCount] := item;
  FKeys.Add(key);
  Inc(FCount);
end;

procedure TCollectionObject.Delete(i: Integer);
var
  k: Integer;
begin
  for k := i to FCount - 2 do FItems[k] := FItems[k + 1];
  FKeys.Delete(i);
  Dec(FCount);
end;

function TCollectionObject.Items(out list: TVals): Boolean;
var
  i: Integer;
begin
  SetLength(list, FCount);
  for i := 0 to FCount - 1 do
    { For Each over a Dictionary gives its keys }
    if Dictionary then list[i] := VStr(FKeys[i]) else list[i] := FItems[i];
  Result := True;
end;

function TCollectionObject.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  at: Integer;
  held: TVal;
  i: Integer;
  a: TVbaArray;
  key: string;
begin
  Result := True;
  v := VEmpty;
  case name of
    'count': v := VNum(FCount);
    'keys', 'items':
      if not Dictionary then Result := False
      else
      begin
        a := TVbaArray.Create(FPool);
        SetLength(a.Lo, 1);
        SetLength(a.Len, 1);
        a.Lo[0] := 0;
        a.Len[0] := FCount;
        SetLength(a.Data, FCount);
        for i := 0 to FCount - 1 do
          if name = 'keys' then a.Data[i] := VStr(FKeys[i]) else a.Data[i] := FItems[i];
        v := VArr(a);
        { d.Keys()(0) }
        if Length(args) > 0 then
        begin
          i := ToLong(args[0].V);
          if (i < 0) or (i >= FCount) then VbaFail(9, 'Subscript out of range');
          v := a.Data[i];
        end;
      end;
    '', 'item':
      begin
        i := Position(Arg(args, 0));
        if i >= 0 then v := FItems[i];
      end;
    'add':
      if Dictionary then
      begin
        key := ToStr(Arg(args, 0, 'key'));
        if KeyAt(key) >= 0 then VbaFail(457, 'The dictionary already has the key ' + key);
        Append(Arg(args, 1, 'item'), key);
      end
      else
      begin
        key := '';
        if Has(args, 1, 'key') then key := ToStr(Arg(args, 1, 'key'));
        if (key <> '') and (KeyAt(key) >= 0) then VbaFail(457, 'The collection already has the key ' + key);
        at := -1;
        if Has(args, 2, 'before') then at := Position(Arg(args, 2, 'before'))
        else if Has(args, 3, 'after') then at := Position(Arg(args, 3, 'after')) + 1;
        Append(Arg(args, 0, 'item'), key);
        if at >= 0 then
        begin
          held := FItems[FCount - 1];
          for i := FCount - 1 downto at + 1 do FItems[i] := FItems[i - 1];
          FItems[at] := held;
          FKeys.Move(FCount - 1, at);
        end;
      end;
    'remove': Delete(Position(Arg(args, 0)));
    'exists':
      if Dictionary then v := VBool(KeyAt(ToStr(Arg(args, 0))) >= 0) else Result := False;
    'removeall':
      if Dictionary then
      begin
        FCount := 0;
        FKeys.Clear;
      end
      else
        Result := False;
    else
      Result := False;
  end;
end;

function TCollectionObject.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  i: Integer;
begin
  Result := False;
  if not Dictionary then exit;
  if (name = '') or (name = 'item') then
  begin
    i := Position(Arg(args, 0));
    if i < 0 then Append(v, ToStr(Arg(args, 0))) else FItems[i] := v;
    Result := True;
  end
  else if name = 'comparemode' then
  begin
    FNoCase := ToLong(v) = 1;
    Result := True;
  end;
end;

{ * any run, ? one character, # one digit, [abc] [a-z] [!abc] }
function LikeMatch(const s, pattern: string): Boolean;
var
  steps: Integer;

  function Match(i, j: Integer): Boolean;
  var
    k: Integer;
    neg, found: Boolean;
  begin
    while j <= Length(pattern) do
    begin
      Inc(steps);
      if steps > 1000000 then VbaFail(5, 'The Like pattern is too slow to match');
      if pattern[j] = '*' then
      begin
        while (j < Length(pattern)) and (pattern[j + 1] = '*') do Inc(j);
        for k := i to Length(s) + 1 do
          if Match(k, j + 1) then exit(True);
        exit(False);
      end;
      if i > Length(s) then exit(False);
      case pattern[j] of
        '?': ;
        '#': if not (s[i] in ['0'..'9']) then exit(False);
        '[':
          begin
            Inc(j);
            neg := (j <= Length(pattern)) and (pattern[j] = '!');
            if neg then Inc(j);
            found := False;
            while (j <= Length(pattern)) and (pattern[j] <> ']') do
              if (j + 2 <= Length(pattern)) and (pattern[j + 1] = '-') and (pattern[j + 2] <> ']') then
              begin
                if (s[i] >= pattern[j]) and (s[i] <= pattern[j + 2]) then found := True;
                Inc(j, 3);
              end
              else
              begin
                if s[i] = pattern[j] then found := True;
                Inc(j);
              end;
            if found = neg then exit(False);
          end;
      else
        if s[i] <> pattern[j] then exit(False);
      end;
      Inc(i);
      Inc(j);
    end;
    Result := i > Length(s);
  end;

begin
  steps := 0;
  Result := Match(1, 1);
end;

function TryTextToDate(const s: string; out d: Double): Boolean;
var
  t, datePart, timePart: string;
  parts: TStringArray;
  p, y, mo, day, h, mi, sec: Integer;
  dt, tm: TDateTime;
begin
  Result := False;
  d := 0;
  t := Trim(s);
  datePart := t;
  timePart := '';
  p := Pos(' ', t);
  if p > 0 then
  begin
    datePart := Copy(t, 1, p - 1);
    timePart := Trim(Copy(t, p + 1, MaxInt));
  end;
  if Pos(':', datePart) > 0 then
  begin
    timePart := t;
    datePart := '';
  end;
  dt := 0;
  if datePart <> '' then
  begin
    parts := datePart.Split(['/', '-']);
    if Length(parts) <> 3 then exit;
    if Length(parts[0]) = 4 then
    begin
      y := StrToIntDef(parts[0], -1); mo := StrToIntDef(parts[1], -1); day := StrToIntDef(parts[2], -1);
    end
    else
    begin
      mo := StrToIntDef(parts[0], -1); day := StrToIntDef(parts[1], -1); y := StrToIntDef(parts[2], -1);
      if (y >= 0) and (y < 30) then Inc(y, 2000) else if (y >= 30) and (y < 100) then Inc(y, 1900);
    end;
    if (y < 100) or (mo < 0) or (day < 0) or not TryEncodeDate(y, mo, day, dt) then exit;
  end;
  tm := 0;
  if timePart <> '' then
  begin
    parts := timePart.Split([':']);
    if (Length(parts) < 2) or (Length(parts) > 3) then exit;
    h := StrToIntDef(parts[0], -1);
    mi := StrToIntDef(parts[1], -1);
    sec := 0;
    if Length(parts) = 3 then sec := StrToIntDef(parts[2], -1);
    if (h < 0) or (mi < 0) or (sec < 0) or not TryEncodeTime(h, mi, sec, 0, tm) then exit;
  end;
  if (datePart = '') and (timePart = '') then exit;
  d := dt + tm;
  Result := True;
end;

function TextToDate(const s: string): Double;
begin
  if not TryTextToDate(s, Result) then VbaFail(13, 'Type mismatch: "' + Copy(s, 1, 30) + '" is not a date');
end;

end.
