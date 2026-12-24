unit uProtect;
{ Sheet protection as Excel keeps it: the attributes of its sheetProtection element, with the password as the old 16-bit
  number or as a salted SHA-512.  It keeps a sheet from being changed by mistake; it is not a way to keep a secret. }
{$mode objfpc}{$H+}

interface

uses uSheet;

{ what protects a sheet; password '' for none }
function MakeProtection(const password: string): string;
function HasPassword(const protection: string): Boolean;
{ False when the password is wrong, or kept in a way this program does not know }
function CheckPassword(const protection, password: string): Boolean;
{ does the range hold a cell that may not be changed while the sheet is protected? }
function AnyLocked(sh: TSheet; r1, c1, r2, c2: Integer): Boolean;
function CellLocked(sh: TSheet; r, c: Integer): Boolean;

implementation

uses SysUtils, base64, uStyles;

type
  TSha512 = array[0..63] of Byte;

{$push}{$Q-}{$R-}
function Ror64(x: QWord; n: Integer): QWord; inline;
begin
  Result := (x shr n) or (x shl (64 - n));
end;

function Sha512(const data: RawByteString): TSha512;
const
  K: array[0..79] of QWord = (
    QWord($428a2f98d728ae22), QWord($7137449123ef65cd), QWord($b5c0fbcfec4d3b2f), QWord($e9b5dba58189dbbc), QWord($3956c25bf348b538),
    QWord($59f111f1b605d019), QWord($923f82a4af194f9b), QWord($ab1c5ed5da6d8118), QWord($d807aa98a3030242), QWord($12835b0145706fbe),
    QWord($243185be4ee4b28c), QWord($550c7dc3d5ffb4e2), QWord($72be5d74f27b896f), QWord($80deb1fe3b1696b1), QWord($9bdc06a725c71235),
    QWord($c19bf174cf692694), QWord($e49b69c19ef14ad2), QWord($efbe4786384f25e3), QWord($0fc19dc68b8cd5b5), QWord($240ca1cc77ac9c65),
    QWord($2de92c6f592b0275), QWord($4a7484aa6ea6e483), QWord($5cb0a9dcbd41fbd4), QWord($76f988da831153b5), QWord($983e5152ee66dfab),
    QWord($a831c66d2db43210), QWord($b00327c898fb213f), QWord($bf597fc7beef0ee4), QWord($c6e00bf33da88fc2), QWord($d5a79147930aa725),
    QWord($06ca6351e003826f), QWord($142929670a0e6e70), QWord($27b70a8546d22ffc), QWord($2e1b21385c26c926), QWord($4d2c6dfc5ac42aed),
    QWord($53380d139d95b3df), QWord($650a73548baf63de), QWord($766a0abb3c77b2a8), QWord($81c2c92e47edaee6), QWord($92722c851482353b),
    QWord($a2bfe8a14cf10364), QWord($a81a664bbc423001), QWord($c24b8b70d0f89791), QWord($c76c51a30654be30), QWord($d192e819d6ef5218),
    QWord($d69906245565a910), QWord($f40e35855771202a), QWord($106aa07032bbd1b8), QWord($19a4c116b8d2d0c8), QWord($1e376c085141ab53),
    QWord($2748774cdf8eeb99), QWord($34b0bcb5e19b48a8), QWord($391c0cb3c5c95a63), QWord($4ed8aa4ae3418acb), QWord($5b9cca4f7763e373),
    QWord($682e6ff3d6b2b8a3), QWord($748f82ee5defb2fc), QWord($78a5636f43172f60), QWord($84c87814a1f0ab72), QWord($8cc702081a6439ec),
    QWord($90befffa23631e28), QWord($a4506cebde82bde9), QWord($bef9a3f7b2c67915), QWord($c67178f2e372532b), QWord($ca273eceea26619c),
    QWord($d186b8c721c0c207), QWord($eada7dd6cde0eb1e), QWord($f57d4f7fee6ed178), QWord($06f067aa72176fba), QWord($0a637dc5a2c898a6),
    QWord($113f9804bef90dae), QWord($1b710b35131c471b), QWord($28db77f523047d84), QWord($32caab7b40c72493), QWord($3c9ebe0a15c9bebc),
    QWord($431d67c49c100d4c), QWord($4cc5d4becb3e42b6), QWord($597f299cfc657e2a), QWord($5fcb6fab3ad6faec), QWord($6c44198c4a475817));
var
  h: array[0..7] of QWord;
  w: array[0..79] of QWord;
  v: array[0..7] of QWord;
  msg: RawByteString;
  bits, t1, t2: QWord;
  len, blocks, b, i, j: Integer;
begin
  h[0] := QWord($6a09e667f3bcc908); h[1] := QWord($bb67ae8584caa73b); h[2] := QWord($3c6ef372fe94f82b);
  h[3] := QWord($a54ff53a5f1d36f1); h[4] := QWord($510e527fade682d1); h[5] := QWord($9b05688c2b3e6c1f);
  h[6] := QWord($1f83d9abfb41bd6b); h[7] := QWord($5be0cd19137e2179);
  len := Length(data);
  blocks := (len + 1 + 16 + 127) div 128;
  msg := data + #$80;
  SetLength(msg, blocks * 128);
  for i := len + 2 to blocks * 128 do msg[i] := #0;
  bits := QWord(len) * 8;
  for i := 0 to 7 do msg[blocks * 128 - i] := AnsiChar((bits shr (8 * i)) and $FF);
  for b := 0 to blocks - 1 do
  begin
    for i := 0 to 15 do
    begin
      w[i] := 0;
      for j := 1 to 8 do w[i] := (w[i] shl 8) or Ord(msg[b * 128 + i * 8 + j]);
    end;
    for i := 16 to 79 do
      w[i] := w[i - 16] + (Ror64(w[i - 15], 1) xor Ror64(w[i - 15], 8) xor (w[i - 15] shr 7)) + w[i - 7] +
        (Ror64(w[i - 2], 19) xor Ror64(w[i - 2], 61) xor (w[i - 2] shr 6));
    for i := 0 to 7 do v[i] := h[i];
    for i := 0 to 79 do
    begin
      t1 := v[7] + (Ror64(v[4], 14) xor Ror64(v[4], 18) xor Ror64(v[4], 41)) + ((v[4] and v[5]) xor ((not v[4]) and v[6])) + K[i] + w[i];
      t2 := (Ror64(v[0], 28) xor Ror64(v[0], 34) xor Ror64(v[0], 39)) + ((v[0] and v[1]) xor (v[0] and v[2]) xor (v[1] and v[2]));
      v[7] := v[6]; v[6] := v[5]; v[5] := v[4]; v[4] := v[3] + t1;
      v[3] := v[2]; v[2] := v[1]; v[1] := v[0]; v[0] := t1 + t2;
    end;
    for i := 0 to 7 do h[i] := h[i] + v[i];
  end;
  for i := 0 to 7 do
    for j := 0 to 7 do Result[i * 8 + j] := (h[i] shr (56 - 8 * j)) and $FF;
end;
{$pop}

{ Excel's: the password as UTF-16 behind the salt, then the hash hashed again with the round number, "spin" times }
function SaltedHash(const password: string; const salt: RawByteString; spin: Integer): RawByteString;
var
  u: UnicodeString;
  data: RawByteString;
  d: TSha512;
  i, k: Integer;
begin
  u := UTF8Decode(password);
  data := salt;
  for i := 1 to Length(u) do data := data + AnsiChar(Ord(u[i]) and $FF) + AnsiChar(Ord(u[i]) shr 8);
  d := Sha512(data);
  SetLength(data, 68);
  for i := 0 to spin - 1 do
  begin
    Move(d[0], data[1], 64);
    for k := 0 to 3 do data[65 + k] := AnsiChar((i shr (8 * k)) and $FF);
    d := Sha512(data);
  end;
  SetLength(Result, 64);
  Move(d[0], Result[1], 64);
end;

{ the old 16-bit number }
function ShortHash(const password: string): Integer;
var
  i, h: Integer;
begin
  h := 0;
  for i := Length(password) downto 1 do
  begin
    h := ((h shr 14) and 1) or ((h shl 1) and $7FFF);
    h := h xor Ord(password[i]);
  end;
  h := ((h shr 14) and 1) or ((h shl 1) and $7FFF);
  Result := h xor Length(password) xor $CE4B;
end;

function AttrOf(const attrs, name: string): string;
var
  p, q: Integer;
begin
  p := Pos(' ' + name + '="', attrs);
  if p = 0 then exit('');
  Inc(p, Length(name) + 3);
  q := Pos('"', attrs, p);
  Result := Copy(attrs, p, q - p);
end;

function MakeProtection(const password: string): string;
var
  salt: RawByteString;
  i: Integer;
begin
  Result := '';
  if password <> '' then
  begin
    SetLength(salt, 16);
    for i := 1 to 16 do salt[i] := AnsiChar(Random(256));
    Result := ' algorithmName="SHA-512" hashValue="' + EncodeStringBase64(SaltedHash(password, salt, 100000)) +
      '" saltValue="' + EncodeStringBase64(salt) + '" spinCount="100000"';
  end;
  Result := Result + ' sheet="1" objects="1" scenarios="1"';
end;

function HasPassword(const protection: string): Boolean;
begin
  Result := (AttrOf(protection, 'password') <> '') or (AttrOf(protection, 'hashValue') <> '');
end;

function CheckPassword(const protection, password: string): Boolean;
var
  want: string;
begin
  if not HasPassword(protection) then exit(True);
  want := AttrOf(protection, 'password');
  if want <> '' then exit(StrToIntDef('$' + want, -1) = ShortHash(password));
  if AttrOf(protection, 'algorithmName') <> 'SHA-512' then exit(False);
  Result := EncodeStringBase64(SaltedHash(password, DecodeStringBase64(AttrOf(protection, 'saltValue')),
    StrToIntDef(AttrOf(protection, 'spinCount'), 100000))) = AttrOf(protection, 'hashValue');
end;

function CellLocked(sh: TSheet; r, c: Integer): Boolean;
begin
  Result := not sh.Layout.StyleOf(r, c).Unlocked;
end;

function AnyLocked(sh: TSheet; r1, c1, r2, c2: Integer): Boolean;
var
  r, c: Integer;
begin
  if Int64(r2 - r1 + 1) * (c2 - c1 + 1) > 100000 then exit(True);
  for r := r1 to r2 do
    for c := c1 to c2 do
      if CellLocked(sh, r, c) then exit(True);
  Result := False;
end;

end.
