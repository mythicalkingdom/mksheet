{ Password-protected Office files: a compound file holding the workbook encrypted.  Both ways Excel has done it since
  2007 are read, "standard" (AES, SHA-1) and "agile" (AES, SHA-512); files are written the agile way, as current Excel
  does.  Written from Microsoft's published formats, [MS-OFFCRYPTO]. }
unit uOfficeCrypt;

{$mode objfpc}{$H+}
{$Q-}{$R-}

interface

uses SysUtils;

type
  EOfficeCrypt = class(Exception);
  EPasswordNeeded = class(EOfficeCrypt);
  EWrongPassword = class(EOfficeCrypt);

{ whether the file is a password-protected one }
function IsEncryptedFile(const fileName: string): Boolean;
function IsEncryptedData(const data: RawByteString): Boolean;
{ the workbook inside; raises EPasswordNeeded when password is '' and EWrongPassword }
function DecryptPackage(const data: RawByteString; const password: string): RawByteString;
function EncryptPackage(const package: RawByteString; const password: string): RawByteString;

implementation

uses Classes, Math, base64, uCrypto, uCompound;

const
  SegmentSize = 4096;
  NsEnc = 'http://schemas.microsoft.com/office/2006/encryption';

  BlockVerifierInput: array[0..7] of Byte = ($fe, $a7, $d2, $76, $3b, $4b, $9e, $79);
  BlockVerifierHash: array[0..7] of Byte = ($d7, $aa, $0f, $6d, $30, $61, $34, $4e);
  BlockKeyValue: array[0..7] of Byte = ($14, $6e, $0b, $e7, $ab, $ac, $d0, $d6);
  BlockHmacKey: array[0..7] of Byte = ($5f, $b2, $ad, $01, $0c, $b9, $e1, $f6);
  BlockHmacValue: array[0..7] of Byte = ($a0, $67, $7f, $02, $b2, $2c, $84, $33);

procedure Damaged;
begin
  raise EOfficeCrypt.Create('The protected file is damaged and cannot be read');
end;

procedure Unsupported;
begin
  raise EOfficeCrypt.Create('The file is protected in a way this program cannot open');
end;

function Bytes(const a: array of Byte): RawByteString;
begin
  SetLength(Result, Length(a));
  Move(a[0], Result[1], Length(a));
end;

function LE32(v: LongWord): RawByteString;
var
  i: Integer;
begin
  SetLength(Result, 4);
  for i := 0 to 3 do Result[i + 1] := AnsiChar(v shr (8 * i) and $FF);
end;

function LE64(v: QWord): RawByteString;
begin
  Result := LE32(v and $FFFFFFFF) + LE32(v shr 32);
end;

function Get32(const s: RawByteString; at: Integer): LongWord;
var
  i: Integer;
begin
  if (at < 0) or (at + 4 > Length(s)) then Damaged;
  Result := 0;
  for i := 3 downto 0 do Result := (Result shl 8) or Byte(s[at + i + 1]);
end;

function Wide(const s: string): RawByteString;
var
  u: UnicodeString;
begin
  u := UTF8Decode(s);
  SetLength(Result, Length(u) * 2);
  if u <> '' then Move(u[1], Result[1], Length(Result));
end;

{ cut or filled with b to n bytes }
function Fit(const s: RawByteString; n: Integer; b: Byte = $36): RawByteString;
var
  i: Integer;
begin
  Result := Copy(s, 1, n);
  i := Length(Result);
  SetLength(Result, n);
  while i < n do begin Inc(i); Result[i] := AnsiChar(b); end;
end;

{ the whole file, when it starts as a compound file does }
function IsEncryptedData(const data: RawByteString): Boolean;
var
  cf: TCompound;
begin
  Result := False;
  if not IsCompound(data) then exit;
  try
    cf := TCompound.Create(data);
    try
      Result := (cf.Find(0, 'EncryptionInfo') >= 0) and (cf.Find(0, 'EncryptedPackage') >= 0);
    finally
      cf.Free;
    end;
  except
    on ECompound do Result := False;
  end;
end;

function IsEncryptedFile(const fileName: string): Boolean;
var
  f: TFileStream;
  data: RawByteString;
begin
  Result := False;
  if not FileExists(fileName) then exit;
  f := TFileStream.Create(fileName, fmOpenRead or fmShareDenyNone);
  try
    if (f.Size < 512) or (f.Size > 1024 * 1024 * 1024) then exit;
    SetLength(data, 8);
    f.ReadBuffer(data[1], 8);
    if not IsCompound(data) then exit;
    SetLength(data, f.Size);
    f.Position := 0;
    f.ReadBuffer(data[1], Length(data));
  finally
    f.Free;
  end;
  Result := IsEncryptedData(data);
end;

{ ---- the key from the password ---- }

{ agile: the password hashed with the salt, spin times over }
function Stretch(kind: THashKind; const salt: RawByteString; const password: string; spin: Integer): RawByteString;
var
  i: Integer;
begin
  Result := Hash(kind, salt + Wide(password));
  for i := 0 to spin - 1 do Result := Hash(kind, LE32(i) + Result);
end;

{ ---- the agile way ---- }

type
  TCipher = record
    Kind: THashKind;
    HashSize, KeyBytes, BlockSize: Integer;
    Salt: RawByteString;
  end;

{ the value of an attribute of the first element of that name (with or without a prefix) }
function XmlAttr(const xml, element, attr: string): string;
var
  a, z, p, q: Integer;
begin
  Result := '';
  a := Pos('<' + element + ' ', xml);
  if a = 0 then
  begin
    a := Pos(':' + element + ' ', xml);
    if a = 0 then exit;
  end;
  z := a;
  while (z <= Length(xml)) and (xml[z] <> '>') do Inc(z);
  p := Pos(' ' + attr + '="', Copy(xml, a, z - a));
  if p = 0 then exit;
  p := a + p + Length(attr) + 2;
  q := p;
  while (q <= Length(xml)) and (xml[q] <> '"') do Inc(q);
  Result := Copy(xml, p, q - p);
end;

function CipherOf(const xml, element: string): TCipher;
var
  name: string;
begin
  name := UpperCase(XmlAttr(xml, element, 'hashAlgorithm'));
  if name = 'SHA512' then Result.Kind := hkSha512
  else if (name = 'SHA1') or (name = 'SHA-1') then Result.Kind := hkSha1
  else Unsupported;
  if (XmlAttr(xml, element, 'cipherAlgorithm') <> 'AES') or (XmlAttr(xml, element, 'cipherChaining') <> 'ChainingModeCBC') then
    Unsupported;
  Result.HashSize := StrToIntDef(XmlAttr(xml, element, 'hashSize'), 0);
  Result.KeyBytes := StrToIntDef(XmlAttr(xml, element, 'keyBits'), 0) div 8;
  Result.BlockSize := StrToIntDef(XmlAttr(xml, element, 'blockSize'), 0);
  Result.Salt := DecodeStringBase64(XmlAttr(xml, element, 'saltValue'));
  if not (Result.KeyBytes in [16, 24, 32]) or (Result.BlockSize <> 16) or (Result.HashSize < 20) or (Result.HashSize > 64) or
     (Result.Salt = '') then Unsupported;
end;

function DecryptAgile(const xml: string; const package: RawByteString; const password: string): RawByteString;
var
  data, key: TCipher;
  spin, segment, at, n: Integer;
  h, secret, input, check, part: RawByteString;
  size: QWord;
  got: TMemoryStream;

  function Unlock(const block: array of Byte; const attr: string): RawByteString;
  begin
    Result := AesDecrypt(Fit(Hash(key.Kind, h + Bytes(block)), key.KeyBytes), Fit(key.Salt, key.BlockSize),
      DecodeStringBase64(XmlAttr(xml, 'encryptedKey', attr)));
  end;

begin
  data := CipherOf(xml, 'keyData');
  key := CipherOf(xml, 'encryptedKey');
  spin := StrToIntDef(XmlAttr(xml, 'encryptedKey', 'spinCount'), -1);
  if (spin < 0) or (spin > 10000000) then Unsupported;
  h := Stretch(key.Kind, key.Salt, password, spin);
  input := Unlock(BlockVerifierInput, 'encryptedVerifierHashInput');
  check := Unlock(BlockVerifierHash, 'encryptedVerifierHashValue');
  if (Length(check) < key.HashSize) or
     (Copy(check, 1, key.HashSize) <> Hash(key.Kind, Copy(input, 1, Length(key.Salt)))) then
    raise EWrongPassword.Create('The password is not the one the file was saved with');
  secret := Fit(Unlock(BlockKeyValue, 'encryptedKeyValue'), data.KeyBytes);

  if Length(package) < 8 then Damaged;
  size := Get32(package, 0) or (QWord(Get32(package, 4)) shl 32);
  if size > QWord(Length(package)) then Damaged;
  got := TMemoryStream.Create;
  try
    segment := 0;
    at := 9;
    while at <= Length(package) do
    begin
      n := Min(SegmentSize, Length(package) - at + 1);
      part := AesDecrypt(secret, Fit(Hash(data.Kind, data.Salt + LE32(segment)), data.BlockSize), Copy(package, at, n));
      if part <> '' then got.WriteBuffer(part[1], Length(part));
      Inc(at, n);
      Inc(segment);
    end;
    if QWord(got.Size) < size then Damaged;
    SetLength(Result, size);
    if size > 0 then Move(got.Memory^, Result[1], size);
  finally
    got.Free;
  end;
end;

{ ---- the standard way ---- }

function DecryptStandard(const info, package: RawByteString; const password: string): RawByteString;
var
  headerSize, at, keyBytes, saltSize, i: Integer;
  alg, algHash: LongWord;
  salt, verifier, verifierHash, h, x1, x2, key, plain: RawByteString;
  size: QWord;

  function Derived(b: Byte): RawByteString;
  var
    buf: RawByteString;
    i: Integer;
  begin
    buf := StringOfChar(AnsiChar(b), 64);
    for i := 1 to Length(h) do buf[i] := AnsiChar(Byte(buf[i]) xor Byte(h[i]));
    Result := Hash(hkSha1, buf);
  end;

begin
  headerSize := Get32(info, 8);
  if (headerSize < 32) or (headerSize > Length(info)) then Damaged;
  alg := Get32(info, 12 + 8);
  algHash := Get32(info, 12 + 12);
  keyBytes := Get32(info, 12 + 16) div 8;
  if ((alg <> $660E) and (alg <> $660F) and (alg <> $6610)) or ((algHash <> $8004) and (algHash <> 0)) or
     not (keyBytes in [16, 24, 32]) then Unsupported;
  at := 12 + headerSize;
  saltSize := Get32(info, at);
  if saltSize <> 16 then Unsupported;
  salt := Copy(info, at + 5, 16);
  verifier := Copy(info, at + 21, 16);
  verifierHash := Copy(info, at + 41, 32);
  if Length(verifierHash) < 32 then Damaged;

  h := Stretch(hkSha1, salt, password, 50000);
  h := Hash(hkSha1, h + LE32(0));
  x1 := Derived($36);
  x2 := Derived($5C);
  key := Copy(x1 + x2, 1, keyBytes);
  if Copy(AesDecrypt(key, '', verifierHash), 1, 20) <> Hash(hkSha1, AesDecrypt(key, '', verifier)) then
    raise EWrongPassword.Create('The password is not the one the file was saved with');

  if Length(package) < 8 then Damaged;
  size := Get32(package, 0) or (QWord(Get32(package, 4)) shl 32);
  plain := AesDecrypt(key, '', Copy(package, 9, MaxInt));
  if size > QWord(Length(plain)) then Damaged;
  i := size;
  SetLength(plain, i);
  Result := plain;
end;

function DecryptPackage(const data: RawByteString; const password: string): RawByteString;
var
  cf: TCompound;
  info, package: RawByteString;
  i, p: Integer;
  major, minor: Word;
begin
  try
    cf := TCompound.Create(data);
    try
      i := cf.Find(0, 'EncryptionInfo');
      p := cf.Find(0, 'EncryptedPackage');
      if (i < 0) or (p < 0) then Unsupported;
      info := cf.Stream(i);
      package := cf.Stream(p);
    finally
      cf.Free;
    end;
  except
    on ECompound do Damaged;
  end;
  if password = '' then raise EPasswordNeeded.Create('The file is protected by a password');
  major := Get32(info, 0) and $FFFF;
  minor := Get32(info, 0) shr 16;
  if (major = 4) and (minor = 4) then Result := DecryptAgile(Copy(info, 9, MaxInt), package, password)
  else if (minor = 2) and (major >= 2) and (major <= 4) then Result := DecryptStandard(info, package, password)
  else Unsupported;
end;

{ ---- writing ---- }

{ a text with its length in bytes before it, padded to four }
function Counted(const s: string): RawByteString;
var
  w: RawByteString;
begin
  w := Wide(s);
  Result := LE32(Length(w)) + w;
  while Length(Result) mod 4 <> 0 do Result := Result + #0;
end;

function EncryptPackage(const package: RawByteString; const password: string): RawByteString;
const
  Spin = 100000;
  Versions = #1#0#0#0#1#0#0#0#1#0#0#0;      { reader, updater and writer, each 1.0 }
  Params = 'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" ' +
    'cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
var
  keySalt, passSalt, secret, verifier, hmacKey, h, encrypted, info, xml, entry, map, transform, primary: RawByteString;
  at, segment, n: Integer;
  out_: TMemoryStream;
  part: RawByteString;

  function Lock(const block: array of Byte; const value: RawByteString): string;
  begin
    Result := EncodeStringBase64(AesEncrypt(Fit(Hash(hkSha512, h + Bytes(block)), 32), passSalt, value));
  end;

  function Sealed(const block: array of Byte; const value: RawByteString): string;
  begin
    Result := EncodeStringBase64(AesEncrypt(secret, Fit(Hash(hkSha512, keySalt + Bytes(block)), 16), value));
  end;

begin
  keySalt := RandomBytes(16);
  passSalt := RandomBytes(16);
  secret := RandomBytes(32);
  verifier := RandomBytes(16);
  hmacKey := RandomBytes(64);

  out_ := TMemoryStream.Create;
  try
    part := LE64(Length(package));
    out_.WriteBuffer(part[1], 8);
    at := 1;
    segment := 0;
    while at <= Length(package) do
    begin
      n := Min(SegmentSize, Length(package) - at + 1);
      part := Copy(package, at, n);
      if n mod 16 <> 0 then part := part + StringOfChar(#0, 16 - n mod 16);
      part := AesEncrypt(secret, Fit(Hash(hkSha512, keySalt + LE32(segment)), 16), part);
      out_.WriteBuffer(part[1], Length(part));
      Inc(at, n);
      Inc(segment);
    end;
    SetLength(encrypted, out_.Size);
    Move(out_.Memory^, encrypted[1], out_.Size);
  finally
    out_.Free;
  end;

  h := Stretch(hkSha512, passSalt, password, Spin);
  xml := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#13#10 +
    '<encryption xmlns="' + NsEnc + '" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    '<keyData ' + Params + ' saltValue="' + EncodeStringBase64(keySalt) + '"/>' +
    '<dataIntegrity encryptedHmacKey="' + Sealed(BlockHmacKey, hmacKey) +
    '" encryptedHmacValue="' + Sealed(BlockHmacValue, Hmac(hkSha512, hmacKey, encrypted)) + '"/>' +
    '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    '<p:encryptedKey spinCount="' + IntToStr(Spin) + '" ' + Params + ' saltValue="' + EncodeStringBase64(passSalt) +
    '" encryptedVerifierHashInput="' + Lock(BlockVerifierInput, verifier) +
    '" encryptedVerifierHashValue="' + Lock(BlockVerifierHash, Hash(hkSha512, verifier)) +
    '" encryptedKeyValue="' + Lock(BlockKeyValue, secret) + '"/></keyEncryptor></keyEncryptors></encryption>';
  info := #4#0#4#0 + LE32($40) + xml;

  { what says how the package is transformed; Excel looks for it }
  entry := LE32(1) + LE32(0) + Counted('EncryptedPackage') + Counted('StrongEncryptionDataSpace');
  map := LE32(8) + LE32(1) + LE32(Length(entry) + 4) + entry;
  transform := LE32(8) + LE32(1) + Counted('StrongEncryptionTransform');
  primary := Counted('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}');
  primary := LE32(8 + Length(primary)) + LE32(1) + primary + Counted('Microsoft.Container.EncryptionTransform') + Versions +
    LE32(0) + LE32(0) + LE32(0) + LE32(4);

  Result := WriteCompound(
    [#6'DataSpaces/Version', #6'DataSpaces/DataSpaceMap', #6'DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace',
     #6'DataSpaces/TransformInfo/StrongEncryptionTransform/'#6'Primary', 'EncryptionInfo', 'EncryptedPackage'],
    [Counted('Microsoft.Container.DataSpaces') + Versions, map, transform, primary, info, encrypted]);
end;

end.
