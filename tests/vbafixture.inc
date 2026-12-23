{ SPDX-License-Identifier: GPL-3.0-or-later }
{ a project built by hand (MS-CFB and MS-OVBA): a header, one FAT sector, one directory sector and two streams in the
  small-stream area }
function Fixture(const macroSource: AnsiString = ''): RawByteString;

  function Le16(v: Integer): RawByteString;
  begin
    SetLength(Result, 2);
    Result[1] := AnsiChar(v and 255);
    Result[2] := AnsiChar((v shr 8) and 255);
  end;

  function Le32(v: LongWord): RawByteString;
  begin
    Result := Le16(v and $FFFF) + Le16(v shr 16);
  end;

  { compressed with literal tokens only }
  function Packed_(const s: RawByteString): RawByteString;
  var
    chunk: RawByteString;
    i: Integer;
  begin
    chunk := '';
    for i := 1 to Length(s) do
    begin
      if (i - 1) mod 8 = 0 then chunk := chunk + #0;
      chunk := chunk + s[i];
    end;
    Result := #1 + Le16($B000 or (Length(chunk) + 2 - 3)) + chunk;
  end;

  function Rec(id: Integer; const data: RawByteString): RawByteString;
  begin
    Result := Le16(id) + Le32(Length(data)) + data;
  end;

  function Entry(const name: string; kind, left, right, child: LongWord; start, size: LongWord): RawByteString;
  var
    i: Integer;
    w: RawByteString;
  begin
    w := '';
    for i := 1 to Length(name) do w := w + name[i] + #0;
    Result := w + StringOfChar(#0, 64 - Length(w)) + Le16(Length(w) + 2) + AnsiChar(kind) + #1 + Le32(left) + Le32(right) + Le32(child) +
      StringOfChar(#0, 36) + Le32(start) + Le32(size) + Le32(0);
  end;

const
  None = $FFFFFFFF;
  Src = 'Attribute VB_Name = "Module1"'#13#10'Sub Hello()'#13#10'Range("A1") = "hi"'#13#10'End Sub'#13#10;
var
  text: AnsiString;
  dir, module, mini, header, fat, dirSect, miniFat: RawByteString;
  dirAt, modAt, dirSecs, modSecs, miniCount, i: Integer;

  function Pad(const s: RawByteString; n: Integer): RawByteString;
  begin
    Result := s + StringOfChar(#0, (n - Length(s) mod n) mod n);
  end;

begin
  dir := Rec($0003, Le16(1252)) + Rec($0019, 'Module1') + Rec($001A, 'Module1') + Rec($0031, Le32(0)) + Rec($0021, '') +
    Rec($002B, '') + Le16($0010) + Le32(0);
  dir := Packed_(dir);
  text := macroSource;
  if text = '' then text := Src;
  module := Packed_(text);
  dirSecs := (Length(dir) + 63) div 64;
  modSecs := (Length(module) + 63) div 64;
  mini := Pad(dir, 64) + Pad(module, 64);
  miniCount := dirSecs + modSecs;
  Assert(miniCount <= 8, 'the fixture is small');
  { sectors: 0 FAT, 1 directory, 2 mini FAT, 3 the mini stream }
  fat := Le32($FFFFFFFD) + Le32($FFFFFFFE) + Le32($FFFFFFFE) + Le32($FFFFFFFE);
  while Length(fat) < 512 do fat := fat + Le32($FFFFFFFF);
  miniFat := '';
  for i := 0 to miniCount - 1 do
    if (i = dirSecs - 1) or (i = miniCount - 1) then miniFat := miniFat + Le32($FFFFFFFE)
    else miniFat := miniFat + Le32(i + 1);
  while Length(miniFat) < 512 do miniFat := miniFat + Le32($FFFFFFFF);
  dirSect := Entry('Root Entry', 5, None, None, 1, 3, Length(mini)) + Entry('VBA', 1, None, None, 2, 0, 0) +
    Entry('dir', 2, None, 3, None, 0, Length(dir)) + Entry('Module1', 2, None, None, None, dirSecs, Length(module));
  header := #$D0#$CF#$11#$E0#$A1#$B1#$1A#$E1 + StringOfChar(#0, 16) + Le16($3E) + Le16(3) + Le16($FFFE) + Le16(9) + Le16(6) +
    StringOfChar(#0, 6) + Le32(0) + Le32(1) + Le32(1) + Le32(0) + Le32(4096) + Le32(2) + Le32(1) + Le32($FFFFFFFE) + Le32(0) + Le32(0);
  while Length(header) < 512 do header := header + Le32($FFFFFFFF);
  Result := header + fat + Pad(dirSect, 512) + miniFat + Pad(mini, 512);
end;

