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

uses Math, uCompound;

procedure Bad;
begin
  raise EVbaProject.Create('The macro project cannot be read');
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

function ReadProject(const data: RawByteString): TVbaModules;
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

function ReadVbaProject(const data: RawByteString): TVbaModules;
begin
  try
    Result := ReadProject(data);
  except
    on ECompound do Bad;
  end;
end;

end.
