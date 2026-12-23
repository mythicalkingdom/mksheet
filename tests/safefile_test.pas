program safefile_test;
{ a save that fails leaves the old file }
{$mode objfpc}{$H+}
uses SysUtils, Classes, {$ifdef unix} BaseUnix, {$endif} uSheet, uWorkbook, uCalc, uFormula, uLimits, uXlsx, uOds, uSafeFile;

var
  total, bad: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Contents(const fn: string): string;
var
  s: TStringStream;
  f: TFileStream;
begin
  s := TStringStream.Create('');
  f := TFileStream.Create(fn, fmOpenRead);
  s.CopyFrom(f, 0);
  Result := s.DataString;
  f.Free;
  s.Free;
end;

procedure Saving(const name: string);
var
  b: TWorkbook;
  fn, old: string;
  failed: Boolean;
  {$ifdef unix} st: Stat; {$endif}

  procedure Save;
  begin
    if ExtractFileExt(fn) = '.ods' then SaveOds(b, fn) else SaveXlsx(b, fn);
  end;

begin
  fn := dir + name;
  b := TWorkbook.Create;
  b.Add('Sheet1').Put(1, 1, '1');
  Save;
  {$ifdef unix} FpChmod(fn, &600); {$endif}
  old := Contents(fn);
  b[0].Put(1, 1, '2');
  { something in the way of the file written beside it }
  CreateDir(TempBeside(SaveTarget(fn)));
  failed := False;
  try
    Save;
  except
    failed := True;
  end;
  Check(failed, name + ': the save says it failed');
  Check(Contents(fn) = old, name + ': the old file is untouched');
  RemoveDir(TempBeside(SaveTarget(fn)));
  Save;
  Check((Contents(fn) <> old) and not FileExists(TempBeside(SaveTarget(fn))), name + ': saved, nothing left beside it');
  {$ifdef unix}
  FpStat(fn, st);
  Check(st.st_mode and &777 = &600, name + ': the permissions stay');
  FpSymlink(PChar(fn), PChar(fn + '.lnk' + ExtractFileExt(fn)));
  old := fn;
  fn := fn + '.lnk' + ExtractFileExt(fn);
  b[0].Put(1, 1, '3');
  Save;
  Check(FpReadLink(fn) = old, name + ': a link stays a link');
  DeleteFile(fn);
  fn := old;
  {$endif}
  DeleteFile(fn);
  b.Free;
end;

begin
  FormulaDialect := fdOpen;
  total := 0;
  bad := 0;
  dir := GetTempDir + 'safefile' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  Saving('a.xlsx');
  Saving('a.ods');
  RemoveDir(dir);
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
