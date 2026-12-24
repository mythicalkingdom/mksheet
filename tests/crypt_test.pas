program crypt_test;
{ password-protected files: the hashes and the cipher against published answers, and packages there and back }
{$mode objfpc}{$H+}
uses SysUtils, Classes, uCrypto, uCompound, uOfficeCrypt, uWorkbook, uSheet, uFormula, uXlsx;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Hex(const s: RawByteString): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(s) do Result := Result + LowerCase(IntToHex(Byte(s[i]), 2));
end;

function Unhex(const s: string): RawByteString;
var
  i: Integer;
begin
  SetLength(Result, Length(s) div 2);
  for i := 1 to Length(Result) do Result[i] := AnsiChar(StrToInt('$' + Copy(s, i * 2 - 1, 2)));
end;

function Pattern(n: Integer): RawByteString;
var
  i: Integer;
begin
  SetLength(Result, n);
  for i := 1 to n do Result[i] := AnsiChar((i * 7 + i div 251) and $FF);
end;

procedure RoundTrip(n: Integer);
var
  plain, sealed: RawByteString;
begin
  plain := Pattern(n);
  sealed := EncryptPackage(plain, 'pässword');
  Check(IsEncryptedData(sealed), 'encrypted ' + IntToStr(n));
  Check(DecryptPackage(sealed, 'pässword') = plain, 'and back ' + IntToStr(n));
end;

var
  sealed, plain, block: RawByteString;
  cf: TCompound;
  wrong, needed: Boolean;
  b: TWorkbook;
  fn: string;
begin
  Check(Hex(Hash(hkSha1, 'abc')) = 'a9993e364706816aba3e25717850c26c9cd0d89d', 'SHA-1');
  Check(Hex(Hash(hkSha512, 'abc')) = 'ddaf35a193617abacc417349ae20413112e6fa4e89a97ea20a9eeee64b55d39a' +
    '2192992a274fc1a836ba3c23a3feebbd454d4423643ce80e2a9ac94fa54ca49f', 'SHA-512');
  Check(Hex(Hash(hkSha512, '')) = 'cf83e1357eefb8bdf1542850d66d8007d620e4050b5715dc83f4a921d36ce9ce' +
    '47d0d13c5d85f2b0ff8318d2877eec2f63b931bd47417a81a538327af927da3e', 'SHA-512 of nothing');
  Check(Hex(Hmac(hkSha1, 'key', 'The quick brown fox jumps over the lazy dog')) = 'de7c9b85b8b78aa6bc8a7a36f70a90701c9db4d9', 'HMAC');
  { FIPS 197, the examples of its appendix C }
  plain := Unhex('00112233445566778899aabbccddeeff');
  block := AesEncrypt(Unhex('000102030405060708090a0b0c0d0e0f'), '', plain);
  Check(Hex(block) = '69c4e0d86a7b0430d8cdb78070b4c55a', 'AES-128');
  Check(AesDecrypt(Unhex('000102030405060708090a0b0c0d0e0f'), '', block) = plain, 'and back');
  block := AesEncrypt(Unhex('000102030405060708090a0b0c0d0e0f1011121314151617'), '', plain);
  Check(Hex(block) = 'dda97ca4864cdfe06eaf70a0ec0d7191', 'AES-192');
  block := AesEncrypt(Unhex('000102030405060708090a0b0c0d0e0f101112131415161718191a1b1c1d1e1f'), '', plain);
  Check(Hex(block) = '8ea2b7ca516745bfeafc49904b496089', 'AES-256');
  Check(AesDecrypt(Unhex('000102030405060708090a0b0c0d0e0f101112131415161718191a1b1c1d1e1f'), '', block) = plain, 'and back 256');
  Check(AesDecrypt(Pattern(32), Pattern(16), AesEncrypt(Pattern(32), Pattern(16), Pattern(160))) = Pattern(160), 'chained blocks');
  Check(RandomBytes(32) <> RandomBytes(32), 'random');

  RoundTrip(1);
  RoundTrip(4000);      { small enough for the little streams }
  RoundTrip(4096);
  RoundTrip(100001);
  RoundTrip(9000000);   { more table sectors than the header lists }
  sealed := EncryptPackage('PK something', 'right');
  wrong := False;
  try DecryptPackage(sealed, 'Right'); except on EWrongPassword do wrong := True; end;
  Check(wrong, 'a wrong password is refused');
  needed := False;
  try DecryptPackage(sealed, ''); except on EPasswordNeeded do needed := True; end;
  Check(needed, 'and none asked for');
  cf := TCompound.Create(sealed);
  Check((cf.Find(0, 'EncryptionInfo') >= 0) and (cf.Find(cf.Find(0, #6'DataSpaces'), 'DataSpaceMap') >= 0), 'the streams are there');
  cf.Free;
  Check(not IsEncryptedData('PK'#3#4'not one'), 'a plain file is not one');
  { a workbook saved with a password and read again }
  FormulaDialect := fdOpen;
  fn := GetTempDir + 'mksheet-crypt-' + IntToStr(GetProcessID) + '.xlsx';
  b := TWorkbook.Create;
  b.Add('Secret');
  b[0].Put(1, 1, 'hidden away');
  b.FilePassword := 'pw 1';
  SaveXlsx(b, fn);
  b.Free;
  Check(IsEncryptedFile(fn), 'saved protected');
  b := TWorkbook.Create;
  b.Add('x');
  needed := False;
  try LoadXlsx(b, fn); except on EPasswordNeeded do needed := True; end;
  Check(needed, 'opening asks for the password');
  LoadXlsx(b, fn, nil, 'pw 1');
  Check((b[0].Find(1, 1) <> nil) and (Pos('hidden away', b[0].Find(1, 1).Raw) > 0) and (b.FilePassword = 'pw 1'), 'and reads it');
  b.FilePassword := '';
  SaveXlsx(b, fn);
  Check(not IsEncryptedFile(fn), 'the password taken off');
  b.Free;
  DeleteFile(fn);
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
