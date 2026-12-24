{ The hashes and the cipher that password-protected Office files use: SHA-1, SHA-512, HMAC and AES with blocks chained
  (CBC) or on their own (ECB).  Written from the published standards, FIPS 180-4, FIPS 197 and RFC 2104. }
unit uCrypto;

{$mode objfpc}{$H+}
{$Q-}{$R-}

interface

type
  THashKind = (hkSha1, hkSha512);

  TAes = object
  private
    FKeys: array[0..239] of Byte;
    FRounds: Integer;
    procedure AddKey(var s: array of Byte; round: Integer);
  public
    procedure Init(const key: RawByteString);            { 16, 24 or 32 bytes }
    procedure EncryptBlock(var s: array of Byte);
    procedure DecryptBlock(var s: array of Byte);
  end;

function Hash(kind: THashKind; const data: RawByteString): RawByteString;
function Hmac(kind: THashKind; const key, data: RawByteString): RawByteString;
{ data is a whole number of 16 byte blocks; iv '' : each block on its own }
function AesEncrypt(const key, iv, data: RawByteString): RawByteString;
function AesDecrypt(const key, iv, data: RawByteString): RawByteString;
{ n bytes nobody can guess }
function RandomBytes(n: Integer): RawByteString;

implementation

uses SysUtils, Classes, sha1;

const
  K512: array[0..79] of QWord = (
    QWord($428a2f98d728ae22), QWord($7137449123ef65cd), QWord($b5c0fbcfec4d3b2f), QWord($e9b5dba58189dbbc),
    QWord($3956c25bf348b538), QWord($59f111f1b605d019), QWord($923f82a4af194f9b), QWord($ab1c5ed5da6d8118),
    QWord($d807aa98a3030242), QWord($12835b0145706fbe), QWord($243185be4ee4b28c), QWord($550c7dc3d5ffb4e2),
    QWord($72be5d74f27b896f), QWord($80deb1fe3b1696b1), QWord($9bdc06a725c71235), QWord($c19bf174cf692694),
    QWord($e49b69c19ef14ad2), QWord($efbe4786384f25e3), QWord($0fc19dc68b8cd5b5), QWord($240ca1cc77ac9c65),
    QWord($2de92c6f592b0275), QWord($4a7484aa6ea6e483), QWord($5cb0a9dcbd41fbd4), QWord($76f988da831153b5),
    QWord($983e5152ee66dfab), QWord($a831c66d2db43210), QWord($b00327c898fb213f), QWord($bf597fc7beef0ee4),
    QWord($c6e00bf33da88fc2), QWord($d5a79147930aa725), QWord($06ca6351e003826f), QWord($142929670a0e6e70),
    QWord($27b70a8546d22ffc), QWord($2e1b21385c26c926), QWord($4d2c6dfc5ac42aed), QWord($53380d139d95b3df),
    QWord($650a73548baf63de), QWord($766a0abb3c77b2a8), QWord($81c2c92e47edaee6), QWord($92722c851482353b),
    QWord($a2bfe8a14cf10364), QWord($a81a664bbc423001), QWord($c24b8b70d0f89791), QWord($c76c51a30654be30),
    QWord($d192e819d6ef5218), QWord($d69906245565a910), QWord($f40e35855771202a), QWord($106aa07032bbd1b8),
    QWord($19a4c116b8d2d0c8), QWord($1e376c085141ab53), QWord($2748774cdf8eeb99), QWord($34b0bcb5e19b48a8),
    QWord($391c0cb3c5c95a63), QWord($4ed8aa4ae3418acb), QWord($5b9cca4f7763e373), QWord($682e6ff3d6b2b8a3),
    QWord($748f82ee5defb2fc), QWord($78a5636f43172f60), QWord($84c87814a1f0ab72), QWord($8cc702081a6439ec),
    QWord($90befffa23631e28), QWord($a4506cebde82bde9), QWord($bef9a3f7b2c67915), QWord($c67178f2e372532b),
    QWord($ca273eceea26619c), QWord($d186b8c721c0c207), QWord($eada7dd6cde0eb1e), QWord($f57d4f7fee6ed178),
    QWord($06f067aa72176fba), QWord($0a637dc5a2c898a6), QWord($113f9804bef90dae), QWord($1b710b35131c471b),
    QWord($28db77f523047d84), QWord($32caab7b40c72493), QWord($3c9ebe0a15c9bebc), QWord($431d67c49c100d4c),
    QWord($4cc5d4becb3e42b6), QWord($597f299cfc657e2a), QWord($5fcb6fab3ad6faec), QWord($6c44198c4a475817));

function Ror(x: QWord; n: Integer): QWord; inline;
begin
  Result := (x shr n) or (x shl (64 - n));
end;

function Sha512(const data: RawByteString): RawByteString;
var
  h: array[0..7] of QWord;
  w: array[0..79] of QWord;
  a, b, c, d, e, f, g, hh, t1, t2: QWord;
  msg: RawByteString;
  len, total, at, i, j: Integer;
begin
  h[0] := QWord($6a09e667f3bcc908); h[1] := QWord($bb67ae8584caa73b); h[2] := QWord($3c6ef372fe94f82b); h[3] := QWord($a54ff53a5f1d36f1);
  h[4] := QWord($510e527fade682d1); h[5] := QWord($9b05688c2b3e6c1f); h[6] := QWord($1f83d9abfb41bd6b); h[7] := QWord($5be0cd19137e2179);
  len := Length(data);
  total := ((len + 17 + 127) div 128) * 128;
  SetLength(msg, total);
  FillChar(msg[1], total, 0);
  if len > 0 then Move(data[1], msg[1], len);
  msg[len + 1] := #$80;
  for i := 0 to 7 do msg[total - i] := AnsiChar((QWord(len) * 8) shr (8 * i) and $FF);
  at := 1;
  while at <= total do
  begin
    for i := 0 to 15 do
    begin
      w[i] := 0;
      for j := 0 to 7 do w[i] := (w[i] shl 8) or Byte(msg[at + i * 8 + j]);
    end;
    for i := 16 to 79 do
      w[i] := w[i - 16] + (Ror(w[i - 15], 1) xor Ror(w[i - 15], 8) xor (w[i - 15] shr 7)) + w[i - 7] +
        (Ror(w[i - 2], 19) xor Ror(w[i - 2], 61) xor (w[i - 2] shr 6));
    a := h[0]; b := h[1]; c := h[2]; d := h[3]; e := h[4]; f := h[5]; g := h[6]; hh := h[7];
    for i := 0 to 79 do
    begin
      t1 := hh + (Ror(e, 14) xor Ror(e, 18) xor Ror(e, 41)) + ((e and f) xor ((not e) and g)) + K512[i] + w[i];
      t2 := (Ror(a, 28) xor Ror(a, 34) xor Ror(a, 39)) + ((a and b) xor (a and c) xor (b and c));
      hh := g; g := f; f := e; e := d + t1; d := c; c := b; b := a; a := t1 + t2;
    end;
    h[0] := h[0] + a; h[1] := h[1] + b; h[2] := h[2] + c; h[3] := h[3] + d;
    h[4] := h[4] + e; h[5] := h[5] + f; h[6] := h[6] + g; h[7] := h[7] + hh;
    Inc(at, 128);
  end;
  SetLength(Result, 64);
  for i := 0 to 7 do
    for j := 0 to 7 do Result[i * 8 + j + 1] := AnsiChar(h[i] shr (56 - 8 * j) and $FF);
end;

function Hash(kind: THashKind; const data: RawByteString): RawByteString;
var
  d: TSHA1Digest;
  nothing: Byte = 0;
begin
  if kind = hkSha512 then exit(Sha512(data));
  if data = '' then d := SHA1Buffer(nothing, 0) else d := SHA1Buffer(data[1], Length(data));
  SetLength(Result, 20);
  Move(d[0], Result[1], 20);
end;

function Hmac(kind: THashKind; const key, data: RawByteString): RawByteString;
var
  block, i: Integer;
  k, inner, outer: RawByteString;
begin
  if kind = hkSha512 then block := 128 else block := 64;
  k := key;
  if Length(k) > block then k := Hash(kind, k);
  SetLength(inner, block);
  SetLength(outer, block);
  for i := 1 to block do
  begin
    if i <= Length(k) then begin inner[i] := AnsiChar(Byte(k[i]) xor $36); outer[i] := AnsiChar(Byte(k[i]) xor $5C); end
    else begin inner[i] := #$36; outer[i] := #$5C; end;
  end;
  Result := Hash(kind, outer + Hash(kind, inner + data));
end;

{ ---- AES ---- }

var
  SBox, Inverse: array[0..255] of Byte;
  Mul: array[0..15, 0..255] of Byte;         { products in the cipher's field, for the factors it uses }

function Times2(x: Byte): Byte;
begin
  Result := Byte(x shl 1);
  if x and $80 <> 0 then Result := Result xor $1B;
end;

procedure MakeTables;
var
  p, q, x: Byte;
  f, i, bit: Integer;
  product, power: Byte;
begin
  { the substitution table: the inverse in the field, then the affine step }
  p := 1; q := 1;
  repeat
    p := p xor Times2(p);                                   { p * 3 }
    q := q xor Byte(q shl 1);
    q := q xor Byte(q shl 2);
    q := q xor Byte(q shl 4);
    if q and $80 <> 0 then q := q xor $09;                  { q / 3 }
    x := q xor Byte((q shl 1) or (q shr 7)) xor Byte((q shl 2) or (q shr 6)) xor Byte((q shl 3) or (q shr 5)) xor
      Byte((q shl 4) or (q shr 4));
    SBox[p] := x xor $63;
  until p = 1;
  SBox[0] := $63;
  for i := 0 to 255 do Inverse[SBox[i]] := i;
  for f := 0 to 15 do
    for i := 0 to 255 do
    begin
      product := 0;
      power := i;
      for bit := 0 to 3 do
      begin
        if f and (1 shl bit) <> 0 then product := product xor power;
        power := Times2(power);
      end;
      Mul[f, i] := product;
    end;
end;

procedure TAes.Init(const key: RawByteString);
var
  words, total, i, j: Integer;
  t: array[0..3] of Byte;
  swap, rcon: Byte;
begin
  words := Length(key) div 4;
  FRounds := words + 6;
  total := 4 * (FRounds + 1);
  Move(key[1], FKeys[0], words * 4);
  rcon := 1;
  for i := words to total - 1 do
  begin
    Move(FKeys[(i - 1) * 4], t[0], 4);
    if i mod words = 0 then
    begin
      swap := t[0];
      t[0] := SBox[t[1]] xor rcon; t[1] := SBox[t[2]]; t[2] := SBox[t[3]]; t[3] := SBox[swap];
      rcon := Times2(rcon);
    end
    else if (words > 6) and (i mod words = 4) then
      for j := 0 to 3 do t[j] := SBox[t[j]];
    for j := 0 to 3 do FKeys[i * 4 + j] := FKeys[(i - words) * 4 + j] xor t[j];
  end;
end;

procedure TAes.AddKey(var s: array of Byte; round: Integer);
var
  i: Integer;
begin
  for i := 0 to 15 do s[i] := s[i] xor FKeys[round * 16 + i];
end;

procedure TAes.EncryptBlock(var s: array of Byte);
var
  round, c, r: Integer;
  t: array[0..15] of Byte;
  a0, a1, a2, a3: Byte;
begin
  AddKey(s, 0);
  for round := 1 to FRounds do
  begin
    { substitute, and shift row r left by r }
    for c := 0 to 3 do
      for r := 0 to 3 do t[c * 4 + r] := SBox[s[((c + r) and 3) * 4 + r]];
    if round < FRounds then
      for c := 0 to 3 do
      begin
        a0 := t[c * 4]; a1 := t[c * 4 + 1]; a2 := t[c * 4 + 2]; a3 := t[c * 4 + 3];
        t[c * 4] := Mul[2, a0] xor Mul[3, a1] xor a2 xor a3;
        t[c * 4 + 1] := a0 xor Mul[2, a1] xor Mul[3, a2] xor a3;
        t[c * 4 + 2] := a0 xor a1 xor Mul[2, a2] xor Mul[3, a3];
        t[c * 4 + 3] := Mul[3, a0] xor a1 xor a2 xor Mul[2, a3];
      end;
    for c := 0 to 15 do s[c] := t[c];
    AddKey(s, round);
  end;
end;

procedure TAes.DecryptBlock(var s: array of Byte);
var
  round, c, r: Integer;
  t: array[0..15] of Byte;
  a0, a1, a2, a3: Byte;
begin
  AddKey(s, FRounds);
  for round := FRounds - 1 downto 0 do
  begin
    for c := 0 to 3 do
      for r := 0 to 3 do t[((c + r) and 3) * 4 + r] := Inverse[s[c * 4 + r]];
    for c := 0 to 15 do s[c] := t[c];
    AddKey(s, round);
    if round > 0 then
      for c := 0 to 3 do
      begin
        a0 := s[c * 4]; a1 := s[c * 4 + 1]; a2 := s[c * 4 + 2]; a3 := s[c * 4 + 3];
        s[c * 4] := Mul[14, a0] xor Mul[11, a1] xor Mul[13, a2] xor Mul[9, a3];
        s[c * 4 + 1] := Mul[9, a0] xor Mul[14, a1] xor Mul[11, a2] xor Mul[13, a3];
        s[c * 4 + 2] := Mul[13, a0] xor Mul[9, a1] xor Mul[14, a2] xor Mul[11, a3];
        s[c * 4 + 3] := Mul[11, a0] xor Mul[13, a1] xor Mul[9, a2] xor Mul[14, a3];
      end;
  end;
end;

function AesEncrypt(const key, iv, data: RawByteString): RawByteString;
var
  aes: TAes;
  at, i: Integer;
  s, last: array[0..15] of Byte;
begin
  aes.Init(key);
  SetLength(Result, Length(data) - Length(data) mod 16);
  FillChar(last, 16, 0);
  if iv <> '' then Move(iv[1], last, 16);
  at := 1;
  while at + 15 <= Length(data) do
  begin
    Move(data[at], s, 16);
    if iv <> '' then for i := 0 to 15 do s[i] := s[i] xor last[i];
    aes.EncryptBlock(s);
    last := s;
    Move(s, Result[at], 16);
    Inc(at, 16);
  end;
end;

function AesDecrypt(const key, iv, data: RawByteString): RawByteString;
var
  aes: TAes;
  at, i: Integer;
  s, last, read: array[0..15] of Byte;
begin
  aes.Init(key);
  SetLength(Result, Length(data) - Length(data) mod 16);
  FillChar(last, 16, 0);
  if iv <> '' then Move(iv[1], last, 16);
  at := 1;
  while at + 15 <= Length(data) do
  begin
    Move(data[at], s, 16);
    read := s;
    aes.DecryptBlock(s);
    if iv <> '' then for i := 0 to 15 do s[i] := s[i] xor last[i];
    last := read;
    Move(s, Result[at], 16);
    Inc(at, 16);
  end;
end;

function RandomBytes(n: Integer): RawByteString;
var
  i: Integer;
  g: TGUID;
  pool: RawByteString;
{$IFDEF UNIX}
  f: TFileStream;
{$ENDIF}
begin
  SetLength(Result, n);
  if n = 0 then exit;
{$IFDEF UNIX}
  f := TFileStream.Create('/dev/urandom', fmOpenRead or fmShareDenyNone);
  try
    f.ReadBuffer(Result[1], n);
  finally
    f.Free;
  end;
{$ELSE}
  { Windows makes a GUID from its own secure source }
  pool := '';
  while Length(pool) < n do
  begin
    if CreateGUID(g) <> 0 then raise Exception.Create('No random numbers can be had');
    SetLength(pool, Length(pool) + SizeOf(g));
    Move(g, pool[Length(pool) - SizeOf(g) + 1], SizeOf(g));
    pool := Sha512(pool + IntToStr(GetTickCount64)) + Copy(pool, Length(pool) - 15, 16);
  end;
  for i := 1 to n do Result[i] := pool[i];
{$ENDIF}
end;

initialization
  MakeTables;
end.
