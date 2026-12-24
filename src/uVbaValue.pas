{ The values a macro works with (VBA's Variant), and what an object of the host looks like to it. }
unit uVbaValue;

{$mode objfpc}{$H+}

interface

uses SysUtils, Classes, Math;

type
  EVbaError = class(Exception)
  public
    Number, Line: Integer;
    constructor CreateNum(n: Integer; const msg: string);
  end;

  TVbaKind = (vtEmpty, vtNull, vtBool, vtNum, vtStr, vtDate, vtObj, vtNothing, vtArray, vtMissing, vtErr);

  TVbaObject = class;
  TVbaArray = class;

  TVal = record
    K: TVbaKind;
    N: Double;                  { numbers, dates, truth values (-1 or 0), error numbers }
    S: string;
    O: TVbaObject;
    A: TVbaArray;
  end;
  TVals = array of TVal;

  TVbaArg = record
    Name: string;               { '' for one given by position; lower case }
    V: TVal;
  end;
  TVbaArgs = array of TVbaArg;

  { everything a macro holds by reference lives until the run ends }
  TVbaPool = class
  private
    FItems: TList;
  public
    constructor Create;
    destructor Destroy; override;
    procedure Add(o: TObject);
  end;

  { an object of the host or of the library.  Names come in lower case; '' is the default member }
  TVbaObject = class
  public
    constructor Create(pool: TVbaPool);
    function TypeName: string; virtual; abstract;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; virtual;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; virtual;
    { what For Each goes through }
    function Items(out list: TVals): Boolean; virtual;
    { True for a property that is given an object (a range) without Set }
    function TakesObject(const name: string): Boolean; virtual;
  end;

  TVbaArray = class
  public
    Lo, Len: array of Integer;
    Data: TVals;
    constructor Create(pool: TVbaPool);
    function Index(const idx: array of Integer): Integer;
  end;

function VEmpty: TVal;
function VNull: TVal;
function VMissing: TVal;
function VNothing: TVal;
function VNum(d: Double): TVal;
function VDateV(d: Double): TVal;
function VBool(b: Boolean): TVal;
function VStr(const s: string): TVal;
function VObj(o: TVbaObject): TVal;
function VArr(a: TVbaArray): TVal;

function ToNum(const v: TVal): Double;
function ToLong(const v: TVal): Int64;
function ToStr(const v: TVal): string;
function ToBool(const v: TVal): Boolean;
function ToObj(const v: TVal): TVbaObject;
{ an object's value (its default member), anything else as it is }
function Plain(const v: TVal): TVal;
function IsNumberText(const s: string; out d: Double): Boolean;
function NumText(d: Double): string;

{ the argument called name, else the one at position i; vtMissing when neither was given }
function Arg(const args: TVbaArgs; i: Integer; const name: string = ''): TVal;
function Has(const args: TVbaArgs; i: Integer; const name: string = ''): Boolean;
function Args0: TVbaArgs;
function Args1(const v: TVal): TVbaArgs;

procedure VbaFail(number: Integer; const msg: string);

var
  PlainFmt: TFormatSettings;      { a point for decimals, whatever the machine says }

implementation

constructor EVbaError.CreateNum(n: Integer; const msg: string);
begin
  inherited Create(msg);
  Number := n;
end;

procedure VbaFail(number: Integer; const msg: string);
begin
  raise EVbaError.CreateNum(number, msg);
end;

constructor TVbaPool.Create;
begin
  FItems := TList.Create;
end;

destructor TVbaPool.Destroy;
var
  i: Integer;
begin
  for i := 0 to FItems.Count - 1 do TObject(FItems[i]).Free;
  FItems.Free;
  inherited Destroy;
end;

procedure TVbaPool.Add(o: TObject);
begin
  { a loop that makes objects without end is stopped before the memory goes }
  if FItems.Count > 2000000 then VbaFail(7, 'Out of memory: the macro made too many objects');
  FItems.Add(o);
end;

constructor TVbaObject.Create(pool: TVbaPool);
begin
  pool.Add(Self);
end;

function TVbaObject.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  v := VEmpty;
  Result := False;
end;

function TVbaObject.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := False;
end;

function TVbaObject.TakesObject(const name: string): Boolean;
begin
  Result := False;
end;

function TVbaObject.Items(out list: TVals): Boolean;
begin
  list := nil;
  Result := False;
end;

constructor TVbaArray.Create(pool: TVbaPool);
begin
  pool.Add(Self);
end;

function TVbaArray.Index(const idx: array of Integer): Integer;
var
  i, k: Integer;
begin
  if Length(idx) <> Length(Len) then VbaFail(9, 'Subscript out of range');
  Result := 0;
  for i := 0 to High(idx) do
  begin
    k := idx[i] - Lo[i];
    if (k < 0) or (k >= Len[i]) then VbaFail(9, 'Subscript out of range');
    Result := Result * Len[i] + k;
  end;
end;

function VOf(kind: TVbaKind): TVal;
begin
  Result := Default(TVal);
  Result.K := kind;
end;

function VEmpty: TVal; begin Result := VOf(vtEmpty); end;
function VNull: TVal; begin Result := VOf(vtNull); end;
function VMissing: TVal; begin Result := VOf(vtMissing); end;
function VNothing: TVal; begin Result := VOf(vtNothing); end;
function VNum(d: Double): TVal; begin Result := VOf(vtNum); Result.N := d; end;
function VDateV(d: Double): TVal; begin Result := VOf(vtDate); Result.N := d; end;
function VBool(b: Boolean): TVal; begin Result := VOf(vtBool); if b then Result.N := -1; end;
function VStr(const s: string): TVal; begin Result := VOf(vtStr); Result.S := s; end;
function VObj(o: TVbaObject): TVal; begin if o = nil then exit(VNothing); Result := VOf(vtObj); Result.O := o; end;
function VArr(a: TVbaArray): TVal; begin Result := VOf(vtArray); Result.A := a; end;

function IsNumberText(const s: string; out d: Double): Boolean;
var
  t: string;
  h: Int64;
begin
  t := Trim(s);
  d := 0;
  if t = '' then exit(False);
  if (Length(t) > 2) and (t[1] = '&') and (UpCase(t[2]) = 'H') then
  begin
    Result := TryStrToInt64('$' + Copy(t, 3, MaxInt), h);
    d := h;
    exit;
  end;
  Result := (t[1] in ['0'..'9', '+', '-', '.']) and TryStrToFloat(t, d, PlainFmt) and not IsNan(d) and not IsInfinite(d);
end;

function NumText(d: Double): string;
begin
  if (Frac(d) = 0) and (Abs(d) < 1E15) then exit(IntToStr(Round(d)));
  Result := FloatToStrF(d, ffGeneral, 15, 0, PlainFmt);
end;

function Plain(const v: TVal): TVal;
var
  i: Integer;
begin
  Result := v;
  for i := 1 to 4 do
  begin
    if Result.K <> vtObj then exit;
    if not Result.O.Get('', nil, Result) then VbaFail(438, 'Object doesn''t support this property or method');
  end;
end;

function ToNum(const v: TVal): Double;
begin
  case v.K of
    vtEmpty, vtMissing: Result := 0;
    vtBool, vtNum, vtDate: Result := v.N;
    vtStr: if not IsNumberText(v.S, Result) then VbaFail(13, 'Type mismatch: "' + Copy(v.S, 1, 40) + '" is not a number');
    vtObj: Result := ToNum(Plain(v));
  else
    VbaFail(13, 'Type mismatch');
    Result := 0;
  end;
end;

function ToLong(const v: TVal): Int64;
var
  d: Double;
begin
  d := ToNum(v);
  if Abs(d) > 9E15 then VbaFail(6, 'Overflow');
  Result := Round(d);         { to even, as VBA's CLng }
end;

function ToStr(const v: TVal): string;
begin
  case v.K of
    vtEmpty, vtMissing: Result := '';
    vtBool: if v.N <> 0 then Result := 'True' else Result := 'False';
    vtNum: Result := NumText(v.N);
    vtDate:
      if Frac(v.N) = 0 then Result := FormatDateTime('mm"/"dd"/"yyyy', v.N)
      else if Trunc(v.N) = 0 then Result := FormatDateTime('hh":"nn":"ss', v.N)
      else Result := FormatDateTime('mm"/"dd"/"yyyy hh":"nn":"ss', v.N);
    vtStr: Result := v.S;
    vtObj: Result := ToStr(Plain(v));
    vtNull: begin VbaFail(94, 'Invalid use of Null'); Result := ''; end;
    vtErr: Result := 'Error ' + NumText(v.N);
  else
    VbaFail(13, 'Type mismatch');
    Result := '';
  end;
end;

function ToBool(const v: TVal): Boolean;
begin
  case v.K of
    vtStr:
      if SameText(v.S, 'True') then Result := True
      else if SameText(v.S, 'False') then Result := False
      else Result := ToNum(v) <> 0;
    vtNull: Result := False;
    vtObj: Result := ToBool(Plain(v));
  else
    Result := ToNum(v) <> 0;
  end;
end;

function ToObj(const v: TVal): TVbaObject;
begin
  if v.K <> vtObj then VbaFail(91, 'Object variable or With block variable not set');
  Result := v.O;
end;

function Find(const args: TVbaArgs; i: Integer; const name: string): Integer;
var
  k: Integer;
begin
  if name <> '' then
    for k := 0 to High(args) do
      if args[k].Name = name then exit(k);
  if (i >= 0) and (i <= High(args)) and (args[i].Name = '') then exit(i);
  Result := -1;
end;

function Arg(const args: TVbaArgs; i: Integer; const name: string): TVal;
var
  k: Integer;
begin
  k := Find(args, i, name);
  if k < 0 then Result := VMissing else Result := args[k].V;
end;

function Has(const args: TVbaArgs; i: Integer; const name: string): Boolean;
begin
  Result := Arg(args, i, name).K <> vtMissing;
end;

function Args0: TVbaArgs;
begin
  Result := nil;
end;

function Args1(const v: TVal): TVbaArgs;
begin
  SetLength(Result, 1);
  Result[0].Name := '';
  Result[0].V := v;
end;

initialization
  PlainFmt := DefaultFormatSettings;
  PlainFmt.DecimalSeparator := '.';
  PlainFmt.ThousandSeparator := #0;
end.
