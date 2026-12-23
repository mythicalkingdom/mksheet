{ The source text of the macros in a vbaProject.bin, as Excel keeps it inside a .xlsm file.  Read only.
  Written from Microsoft's published formats: [MS-CFB] (the container) and [MS-OVBA] (the compression and the
  "dir" stream). }
unit uVbaProj;

{$mode objfpc}{$H+}

interface

uses SysUtils;

type
  TVbaModule = record
    Name: string;
    Source: string;               { UTF-8, lines ended by #10 }
    IsDocument: Boolean;          { a sheet's, the workbook's or a class module, not a plain one }
  end;
  TVbaModules = array of TVbaModule;

  EVbaProject = class(Exception);

{ the modules of the project; raises EVbaProject when the data is not one }
function ReadVbaProject(const data: RawByteString): TVbaModules;

implementation

uses Math;

type
  TDirEntry = record
    Name: string;
    Kind: Byte;
    Left, Right, Child, Start: LongWord;
    Size: Int64;
  end;

  TCompound = class
  private
    FData: RawByteString;
    FSector, FMini: Integer;
    FCutoff: LongWord;
    FFat, FMiniFat: array of LongWord;
    FMiniStream: RawByteString;
    function U16(at: Int64): Word;
    function U32(at: Int64): LongWord;
    function Chain(start: LongWord; size: Int64): RawByteString;
  public
    Entries: array of TDirEntry;
    constructor Create(const data: RawByteString);
    function Stream(i: Integer): RawByteString;
    { the entry of that name in the storage (an entry index), or -1 }
    function Find(storage: Integer; const name: string): Integer;
  end;

const
  MaxSect = $FFFFFFFA;
  NoEntry = $FFFFFFFF;

procedure Bad;
begin
  raise EVbaProject.Create('The macro project cannot be read');
end;

function TCompound.U16(at: Int64): Word;
begin
  if (at < 0) or (at + 2 > Length(FData)) then Bad;
  Result := Byte(FData[at + 1]) or (Word(Byte(FData[at + 2])) shl 8);
end;

function TCompound.U32(at: Int64): LongWord;
begin
  Result := U16(at) or (LongWord(U16(at + 2)) shl 16);
end;

constructor TCompound.Create(const data: RawByteString);
var
  i, j, n, difat, count, guard: Integer;
  sect: LongWord;
  fatSects: array of LongWord;
  dir, mf: RawByteString;
  at, k: Integer;
  e: TDirEntry;
  ch: Word;

  procedure AddFatSector(s: LongWord);
  begin
    if s > MaxSect then exit;
    SetLength(fatSects, Length(fatSects) + 1);
    fatSects[High(fatSects)] := s;
  end;

  function D32(const s: RawByteString; p: Integer): LongWord;
  begin
    Result := Byte(s[p + 1]) or (LongWord(Byte(s[p + 2])) shl 8) or (LongWord(Byte(s[p + 3])) shl 16) or (LongWord(Byte(s[p + 4])) shl 24);
  end;

begin
  FData := data;
  if (Length(data) < 512) or (Copy(data, 1, 8) <> #$D0#$CF#$11#$E0#$A1#$B1#$1A#$E1) then Bad;
  n := U16($1E);
  if (n <> 9) and (n <> 12) then Bad;
  FSector := 1 shl n;
  FMini := 1 shl Min(U16($20), 12);
  FCutoff := U32($38);
  fatSects := nil;
  for i := 0 to 108 do AddFatSector(U32($4C + i * 4));
  sect := U32($44);
  difat := Min(U32($48), 4096);
  for i := 1 to difat do
  begin
    if sect > MaxSect then break;
    for j := 0 to FSector div 4 - 2 do AddFatSector(U32((Int64(sect) + 1) * FSector + j * 4));
    sect := U32((Int64(sect) + 1) * FSector + FSector - 4);
  end;
  SetLength(FFat, Length(fatSects) * (FSector div 4));
  for i := 0 to High(fatSects) do
    for j := 0 to FSector div 4 - 1 do
      FFat[i * (FSector div 4) + j] := U32((Int64(fatSects[i]) + 1) * FSector + j * 4);
  dir := Chain(U32($30), -1);
  count := Length(dir) div 128;
  if count = 0 then Bad;
  SetLength(Entries, count);
  for i := 0 to count - 1 do
  begin
    at := i * 128;
    e := Default(TDirEntry);
    k := Min((Byte(dir[at + 65]) div 2) - 1, 31);
    for j := 0 to k - 1 do
    begin
      ch := Byte(dir[at + j * 2 + 1]) or (Word(Byte(dir[at + j * 2 + 2])) shl 8);
      if ch < 128 then e.Name := e.Name + Chr(ch) else e.Name := e.Name + UTF8Encode(UnicodeString(WideChar(ch)));
    end;
    e.Kind := Byte(dir[at + 67]);
    e.Left := D32(dir, at + 68);
    e.Right := D32(dir, at + 72);
    e.Child := D32(dir, at + 76);
    e.Start := D32(dir, at + 116);
    e.Size := D32(dir, at + 120);
    Entries[i] := e;
  end;
  mf := Chain(U32($3C), -1);
  SetLength(FMiniFat, Length(mf) div 4);
  for i := 0 to High(FMiniFat) do FMiniFat[i] := D32(mf, i * 4);
  guard := 0;
  if Entries[0].Size > 0 then FMiniStream := Chain(Entries[0].Start, Entries[0].Size);
end;

{ the bytes of a chain of sectors; size -1: all of it }
function TCompound.Chain(start: LongWord; size: Int64): RawByteString;
var
  steps: Integer;
  at: Int64;
  got, take: Integer;
  buf: RawByteString;
begin
  Result := '';
  got := 0;
  steps := 0;
  buf := '';
  while (start <= MaxSect) and ((size < 0) or (got < size)) do
  begin
    at := (Int64(start) + 1) * FSector;
    if at >= Length(FData) then Bad;
    take := Min(FSector, Length(FData) - at);
    if got + take > Length(buf) then SetLength(buf, Max(Length(buf) * 2, got + take));
    Move(FData[at + 1], buf[got + 1], take);
    Inc(got, take);
    Inc(steps);
    if (start >= LongWord(Length(FFat))) or (steps > Length(FFat)) then Bad;
    start := FFat[start];
  end;
  if (size >= 0) and (got > size) then got := size;
  SetLength(buf, got);
  Result := buf;
end;

function TCompound.Stream(i: Integer): RawByteString;
var
  s: LongWord;
  steps: Integer;
begin
  if Entries[i].Size >= FCutoff then exit(Chain(Entries[i].Start, Entries[i].Size));
  Result := '';
  s := Entries[i].Start;
  steps := 0;
  while (s <= MaxSect) and (Length(Result) < Entries[i].Size) do
  begin
    Result := Result + Copy(FMiniStream, Int64(s) * FMini + 1, FMini);
    Inc(steps);
    if (s >= LongWord(Length(FMiniFat))) or (steps > Length(FMiniFat)) then Bad;
    s := FMiniFat[s];
  end;
  SetLength(Result, Min(Length(Result), Entries[i].Size));
end;

function TCompound.Find(storage: Integer; const name: string): Integer;
var
  seen: Integer;

  function Walk(n: LongWord): Integer;
  begin
    Result := -1;
    if (n = NoEntry) or (n >= LongWord(Length(Entries))) then exit;
    Inc(seen);
    if seen > Length(Entries) then Bad;
    if SameText(Entries[n].Name, name) then exit(n);
    Result := Walk(Entries[n].Left);
    if Result < 0 then Result := Walk(Entries[n].Right);
  end;

begin
  seen := 0;
  Result := Walk(Entries[storage].Child);
end;

{ [MS-OVBA] 2.4.1: the data from byte "from" (0 based) }
function Decompress(const s: RawByteString; from: Integer): RawByteString;
var
  p, chunkEnd, chunkStart, len, got, bits, i, b, offset, count, token: Integer;
  header: Word;
  flags: Byte;
  buf: RawByteString;

  procedure Put(c: AnsiChar);
  begin
    if got >= Length(buf) then SetLength(buf, Length(buf) * 2 + 4096);
    Inc(got);
    if got > 16 * 1024 * 1024 then Bad;
    buf[got] := c;
  end;

begin
  len := Length(s);
  p := from + 1;
  if (p < 1) or (p > len) or (s[p] <> #1) then Bad;
  Inc(p);
  got := 0;
  buf := '';
  while p + 1 <= len do
  begin
    header := Byte(s[p]) or (Word(Byte(s[p + 1])) shl 8);
    chunkEnd := Min(p + (header and $0FFF) + 3, len + 1);
    Inc(p, 2);
    chunkStart := got;
    if header and $8000 = 0 then
    begin
      for i := 1 to 4096 do
      begin
        if p > len then break;
        Put(s[p]);
        Inc(p);
      end;
      continue;
    end;
    while p < chunkEnd do
    begin
      flags := Byte(s[p]);
      Inc(p);
      for b := 0 to 7 do
      begin
        if p >= chunkEnd then break;
        if flags and (1 shl b) = 0 then
        begin
          Put(s[p]);
          Inc(p);
        end
        else
        begin
          if p + 1 >= chunkEnd then Bad;
          token := Byte(s[p]) or (Byte(s[p + 1]) shl 8);
          Inc(p, 2);
          bits := 4;
          while (1 shl bits) < got - chunkStart do Inc(bits);
          count := (token and ($FFFF shr bits)) + 3;
          offset := (token shr (16 - bits)) + 1;
          if offset > got then Bad;
          for i := 1 to count do Put(buf[got - offset + 1]);
        end;
      end;
    end;
    p := chunkEnd;
  end;
  SetLength(buf, got);
  Result := buf;
end;

{ Windows-1252 (close enough for the other single byte pages' Latin letters) to UTF-8 }
function ToUtf8(const s: RawByteString): string;
const
  High80: array[$80..$9F] of Word = ($20AC, $81, $201A, $0192, $201E, $2026, $2020, $2021, $02C6, $2030, $0160, $2039,
    $0152, $8D, $017D, $8F, $90, $2018, $2019, $201C, $201D, $2022, $2013, $2014, $02DC, $2122, $0161, $203A, $0153,
    $9D, $017E, $0178);
var
  i: Integer;
  c: Byte;
  u: Word;
begin
  Result := '';
  for i := 1 to Length(s) do
  begin
    c := Byte(s[i]);
    if c < 128 then
    begin
      if c <> 13 then Result := Result + Chr(c);
      continue;
    end;
    if c <= $9F then u := High80[c] else u := c;
    Result := Result + UTF8Encode(UnicodeString(WideChar(u)));
  end;
end;

function ReadVbaProject(const data: RawByteString): TVbaModules;
var
  cf: TCompound;
  vba, d, i, p, n, id, size, offset, k: Integer;
  dir, body: RawByteString;
  name, stream: RawByteString;
  isDoc: Boolean;
  m: TVbaModule;

  function W(at: Integer): Integer;
  begin
    Result := Byte(dir[at]) or (Byte(dir[at + 1]) shl 8);
  end;

  function L(at: Integer): Integer;
  begin
    Result := W(at) or (W(at + 2) shl 16);
  end;

begin
  Result := nil;
  cf := TCompound.Create(data);
  try
    vba := cf.Find(0, 'VBA');
    if vba < 0 then Bad;
    d := cf.Find(vba, 'dir');
    if d < 0 then Bad;
    dir := Decompress(cf.Stream(d), 0);
    p := 1;
    n := Length(dir);
    name := '';
    stream := '';
    offset := 0;
    isDoc := False;
    while p + 5 <= n do
    begin
      id := W(p);
      size := L(p + 2);
      { the version record says 4 and holds 6 }
      if id = $0009 then size := 6;
      Inc(p, 6);
      if (size < 0) or (p + size - 1 > n) then break;
      body := Copy(dir, p, size);
      Inc(p, size);
      case id of
        $0019: name := body;
        $001A: stream := body;
        $0031: if size = 4 then offset := Byte(body[1]) or (Byte(body[2]) shl 8) or (Byte(body[3]) shl 16) or (Byte(body[4]) shl 24);
        $0021: isDoc := False;
        $0022: isDoc := True;
        $002B:
          begin
            if stream = '' then stream := name;
            k := cf.Find(vba, ToUtf8(stream));
            if k >= 0 then
            begin
              m.Name := ToUtf8(name);
              m.Source := ToUtf8(Decompress(cf.Stream(k), offset));
              m.IsDocument := isDoc;
              i := Length(Result);
              SetLength(Result, i + 1);
              Result[i] := m;
            end;
            name := '';
            stream := '';
            offset := 0;
            isDoc := False;
          end;
      end;
    end;
  finally
    cf.Free;
  end;
end;

end.
