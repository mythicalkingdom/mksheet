{ The container of streams and folders that older Office files are made of: the macros of a .xlsm file are in one,
  and so is a password-protected .xlsx.  Written from Microsoft's published format, [MS-CFB]. }
unit uCompound;

{$mode objfpc}{$H+}

interface

uses SysUtils;

type
  ECompound = class(Exception);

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

{ whether the data starts as a compound file does }
function IsCompound(const data: RawByteString): Boolean;

{ a compound file of the streams named; a name with '/' in it is in folders of those names }
function WriteCompound(const names: array of string; const data: array of RawByteString): RawByteString;

implementation

uses Classes, Math;

const
  MaxSect = $FFFFFFFA;
  NoEntry = $FFFFFFFF;

procedure Bad;
begin
  raise ECompound.Create('The file is damaged and cannot be read');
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

function IsCompound(const data: RawByteString): Boolean;
begin
  Result := Copy(data, 1, 8) = #$D0#$CF#$11#$E0#$A1#$B1#$1A#$E1;
end;

type
  TNode = record
    Name: UnicodeString;
    Kind: Byte;                   { 1 a folder, 2 a stream, 5 the root }
    Parent, Left, Right, Child: Integer;
    Data: RawByteString;
    Start: LongWord;
    Size: Int64;
  end;

function WriteCompound(const names: array of string; const data: array of RawByteString): RawByteString;
const
  Sector = 512;
  MiniSize = 64;
  Cutoff = 4096;
  PerSector = Sector div 4;
  EndChain = $FFFFFFFE;
  Free_ = $FFFFFFFF;
  FatMark = $FFFFFFFD;
  DifMark = $FFFFFFFC;
var
  nodes: array of TNode;
  fat, miniFat: array of LongWord;
  body, mini: TMemoryStream;
  i, j, n, at, parent, count, fatSectors, difSectors, total, dirStart, miniFatStart, miniFatCount: Integer;
  part: string;
  parts: TStringArray;
  head, sec: RawByteString;
  fatStart, difStart: LongWord;

  { the order the folders are searched in: shorter names first, then by the letters in upper case }
  function Before(a, b: Integer): Boolean;
  var
    i: Integer;
    x, y: Word;
  begin
    if Length(nodes[a].Name) <> Length(nodes[b].Name) then exit(Length(nodes[a].Name) < Length(nodes[b].Name));
    for i := 1 to Length(nodes[a].Name) do
    begin
      { the names used here are plain letters }
      x := Ord(nodes[a].Name[i]); if (x >= Ord('a')) and (x <= Ord('z')) then Dec(x, 32);
      y := Ord(nodes[b].Name[i]); if (y >= Ord('a')) and (y <= Ord('z')) then Dec(y, 32);
      if x <> y then exit(x < y);
    end;
    Result := False;
  end;

  { the children of a folder as a balanced tree; its top }
  function Tree(const list: array of Integer; first, last: Integer): Integer;
  var
    mid: Integer;
  begin
    if first > last then exit(-1);
    mid := (first + last) div 2;
    Result := list[mid];
    nodes[Result].Left := Tree(list, first, mid - 1);
    nodes[Result].Right := Tree(list, mid + 1, last);
  end;

  procedure Arrange(folder: Integer);
  var
    list: array of Integer;
    i, j, t, n: Integer;
  begin
    list := nil;
    n := 0;
    for i := 1 to High(nodes) do
      if nodes[i].Parent = folder then
      begin
        SetLength(list, n + 1);
        list[n] := i;
        Inc(n);
      end;
    for i := 1 to n - 1 do
    begin
      t := list[i];
      j := i - 1;
      while (j >= 0) and Before(t, list[j]) do begin list[j + 1] := list[j]; Dec(j); end;
      list[j + 1] := t;
    end;
    nodes[folder].Child := Tree(list, 0, n - 1);
  end;

  { puts data in sectors (or mini sectors) of its own, chained in the table; the first of them }
  function Place(const s: RawByteString; into: TMemoryStream; var table: array of LongWord; size: Integer; var used: Integer): LongWord;
  var
    i, sectors: Integer;
    zero: array[0..Sector - 1] of Byte;
  begin
    if s = '' then exit(EndChain);
    sectors := (Length(s) + size - 1) div size;
    Result := used;
    for i := 0 to sectors - 1 do
      if i = sectors - 1 then table[used + i] := EndChain else table[used + i] := used + i + 1;
    Inc(used, sectors);
    into.WriteBuffer(s[1], Length(s));
    FillChar(zero, SizeOf(zero), 0);
    if Length(s) mod size <> 0 then into.WriteBuffer(zero, size - Length(s) mod size);
  end;

  procedure Put16(var s: RawByteString; at: Integer; v: Word);
  begin
    s[at + 1] := AnsiChar(v and $FF);
    s[at + 2] := AnsiChar(v shr 8);
  end;

  procedure Put32(var s: RawByteString; at: Integer; v: LongWord);
  begin
    Put16(s, at, v and $FFFF);
    Put16(s, at + 2, v shr 16);
  end;

  function Words(const table: array of LongWord; len: Integer): RawByteString;
  var
    i: Integer;
  begin
    SetLength(Result, len * 4);
    for i := 0 to len - 1 do Put32(Result, i * 4, table[i]);
  end;

var
  used, miniUsed, room, miniRoom: Integer;
begin
  nodes := nil;
  SetLength(nodes, 1);
  nodes[0].Name := 'Root Entry';
  nodes[0].Kind := 5;
  nodes[0].Parent := -1;
  for i := 0 to High(names) do
  begin
    parts := names[i].Split(['/']);
    parent := 0;
    for j := 0 to High(parts) do
    begin
      part := parts[j];
      at := -1;
      for n := 1 to High(nodes) do
        if (nodes[n].Parent = parent) and (nodes[n].Name = UTF8Decode(part)) then at := n;
      if at < 0 then
      begin
        at := Length(nodes);
        SetLength(nodes, at + 1);
        nodes[at].Name := UTF8Decode(part);
        nodes[at].Parent := parent;
        if j = High(parts) then begin nodes[at].Kind := 2; nodes[at].Data := data[i]; end else nodes[at].Kind := 1;
      end;
      parent := at;
    end;
  end;
  for i := 0 to High(nodes) do
  begin
    nodes[i].Left := -1; nodes[i].Right := -1; nodes[i].Child := -1;
    nodes[i].Start := 0;
    nodes[i].Size := Length(nodes[i].Data);
  end;
  for i := 0 to High(nodes) do
    if nodes[i].Kind <> 2 then Arrange(i);

  room := 16;
  miniRoom := 16;
  for i := 0 to High(nodes) do
    if nodes[i].Size >= Cutoff then Inc(room, nodes[i].Size div Sector + 1)
    else Inc(miniRoom, nodes[i].Size div MiniSize + 1);
  Inc(room, miniRoom div (Sector div MiniSize) + miniRoom div PerSector + Length(nodes) div 4 + 8);
  SetLength(fat, room + room div 64 + 16);
  SetLength(miniFat, miniRoom);
  body := TMemoryStream.Create;
  mini := TMemoryStream.Create;
  try
    used := 0;
    miniUsed := 0;
    for i := 1 to High(nodes) do
      if nodes[i].Kind = 2 then
        if nodes[i].Size >= Cutoff then nodes[i].Start := Place(nodes[i].Data, body, fat, Sector, used)
        else nodes[i].Start := Place(nodes[i].Data, mini, miniFat, MiniSize, miniUsed);
    { the small streams are one stream of the root }
    nodes[0].Size := mini.Size;
    SetLength(head, mini.Size);
    if mini.Size > 0 then Move(mini.Memory^, head[1], mini.Size);
    nodes[0].Start := Place(head, body, fat, Sector, used);
    miniFatStart := EndChain;
    miniFatCount := 0;
    if miniUsed > 0 then
    begin
      miniFatCount := (miniUsed + PerSector - 1) div PerSector;
      SetLength(miniFat, miniFatCount * PerSector);
      for i := miniUsed to High(miniFat) do miniFat[i] := Free_;
      miniFatStart := Place(Words(miniFat, Length(miniFat)), body, fat, Sector, used);
    end;
    { the folders' entries, four to a sector }
    count := ((Length(nodes) + 3) div 4) * 4;
    SetLength(sec, count * 128);
    FillChar(sec[1], Length(sec), 0);
    for i := 0 to count - 1 do
    begin
      at := i * 128;
      Put32(sec, at + 68, Free_); Put32(sec, at + 72, Free_); Put32(sec, at + 76, Free_);
      if i > High(nodes) then continue;
      for j := 1 to Min(Length(nodes[i].Name), 31) do Put16(sec, at + (j - 1) * 2, Ord(nodes[i].Name[j]));
      Put16(sec, at + 64, (Min(Length(nodes[i].Name), 31) + 1) * 2);
      sec[at + 67] := AnsiChar(nodes[i].Kind);
      sec[at + 68] := #1;                                   { all black }
      if nodes[i].Left >= 0 then Put32(sec, at + 68, nodes[i].Left);
      if nodes[i].Right >= 0 then Put32(sec, at + 72, nodes[i].Right);
      if nodes[i].Child >= 0 then Put32(sec, at + 76, nodes[i].Child);
      if nodes[i].Kind <> 1 then
      begin
        Put32(sec, at + 116, nodes[i].Start);
        Put32(sec, at + 120, nodes[i].Size);
      end;
    end;
    dirStart := Place(sec, body, fat, Sector, used);
    { the table of sectors holds itself, and past 109 of its sectors a list of them }
    fatSectors := 0;
    difSectors := 0;
    repeat
      total := used + fatSectors + difSectors;
      n := (total + PerSector - 1) div PerSector;
      j := 0;
      if n > 109 then j := (n - 109 + PerSector - 2) div (PerSector - 1);
      if (n = fatSectors) and (j = difSectors) then break;
      fatSectors := n;
      difSectors := j;
    until False;
    fatStart := used;
    difStart := used + fatSectors;
    SetLength(fat, fatSectors * PerSector);
    for i := 0 to fatSectors - 1 do fat[used + i] := FatMark;
    for i := 0 to difSectors - 1 do fat[difStart + i] := DifMark;
    for i := used + fatSectors + difSectors to High(fat) do fat[i] := Free_;

    SetLength(head, Sector);
    FillChar(head[1], Sector, 0);
    Move(PAnsiChar(#$D0#$CF#$11#$E0#$A1#$B1#$1A#$E1)^, head[1], 8);
    Put16(head, $18, $3E);
    Put16(head, $1A, 3);
    Put16(head, $1C, $FFFE);
    Put16(head, $1E, 9);
    Put16(head, $20, 6);
    Put32(head, $2C, fatSectors);
    Put32(head, $30, dirStart);
    Put32(head, $38, Cutoff);
    Put32(head, $3C, miniFatStart);
    Put32(head, $40, miniFatCount);
    if difSectors > 0 then Put32(head, $44, difStart) else Put32(head, $44, EndChain);
    Put32(head, $48, difSectors);
    for i := 0 to 108 do
      if i < fatSectors then Put32(head, $4C + i * 4, fatStart + LongWord(i)) else Put32(head, $4C + i * 4, Free_);

    SetLength(sec, difSectors * Sector);
    for i := 0 to difSectors - 1 do
    begin
      for j := 0 to PerSector - 2 do
      begin
        n := 109 + i * (PerSector - 1) + j;
        if n < fatSectors then Put32(sec, i * Sector + j * 4, fatStart + LongWord(n)) else Put32(sec, i * Sector + j * 4, Free_);
      end;
      if i < difSectors - 1 then Put32(sec, i * Sector + (PerSector - 1) * 4, difStart + LongWord(i) + 1)
      else Put32(sec, i * Sector + (PerSector - 1) * 4, EndChain);
    end;

    SetLength(Result, body.Size);
    if body.Size > 0 then Move(body.Memory^, Result[1], body.Size);
    Result := head + Result + Words(fat, Length(fat)) + sec;
  finally
    body.Free;
    mini.Free;
  end;
end;

end.
