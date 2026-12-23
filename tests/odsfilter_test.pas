program odsfilter_test;
{ the choices of an AutoFilter are kept in .ods }
{$mode objfpc}{$H+}
uses SysUtils, Process, uSheet, uWorkbook, uStyles, uFilter, uFormula, uOds, uLimits;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

const
  Fruit: array[0..5] of string = ('apple', 'pear', 'apple', 'fig', 'plum', 'apple');
  Rules: array[0..9] of string = ('apple', #1'>20', #1'<=30', #1'<>fig', #1'=*p*', #1'=p*', #1'=*e', #1'<>', '20', '');
  Columns_: array[0..9] of Integer = (1, 2, 2, 1, 1, 1, 1, 1, 2, 1);
var
  book, back: TWorkbook;
  sh: TSheet;
  i, k: Integer;
  dir, out_: AnsiString;

  function Hidden(s: TSheet): string;
  var
    r: Integer;
  begin
    Result := '';
    for r := 2 to 7 do if s.Layout.RowHidden(r) then Result := Result + IntToStr(r);
  end;

  procedure Verify(const path: string; const want, hid, how: string; col: Integer);
  var
    b: TWorkbook;
    lay: TSheetLayout;
    got: string;
  begin
    b := TWorkbook.Create;
    b.Add('x');
    LoadOds(b, path);
    lay := b[0].Layout;
    got := '';
    if (Length(lay.AutoCols) = 1) and (lay.AutoCols[0] = col) then got := lay.AutoVals[0];
    Check(got = want, how + ' ' + Copy(want, 1 + Ord(Copy(want, 1, 1) = #1), 99) + ': got "' + got + '"');
    ApplyAutoFilter(b[0]);
    Check(Hidden(b[0]) = hid, how + ' hides the same rows: ' + Hidden(b[0]) + ' / ' + hid);
    b.Free;
  end;

begin
  FormulaDialect := fdOpen;
  MaxRow := HardMaxRow;
  MaxCol := HardMaxCol;
  total := 0;
  bad := 0;
  dir := GetTempDir + 'odsfilter' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  for k := 0 to High(Rules) do
  begin
    book := TWorkbook.Create;
    sh := book.Add('S');
    sh.Put(1, 1, '''fruit'); sh.Put(1, 2, '''qty');
    for i := 0 to 5 do
    begin
      sh.Put(i + 2, 1, '''' + Fruit[i]);
      sh.Put(i + 2, 2, IntToStr((i + 1) * 10));
    end;
    sh.Layout.AutoR1 := 1; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 7; sh.Layout.AutoC2 := 2;
    sh.Layout.SetAutoCrit(Columns_[k], Rules[k], True);
    ApplyAutoFilter(sh);
    SaveOds(book, dir + 'a.ods');
    Verify(dir + 'a.ods', Rules[k], Hidden(sh), 'saved', Columns_[k]);
    if FileExists('/usr/bin/soffice') then
    begin
      DeleteFile(dir + 'lo' + PathDelim + 'a.ods');
      Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'lo', dir + 'a.ods'], out_), 'LibreOffice reads it');
      Verify(dir + 'lo' + PathDelim + 'a.ods', Rules[k], Hidden(sh), 'through LibreOffice', Columns_[k]);
    end;
    book.Free;
  end;
  DeleteFile(dir + 'a.ods');
  DeleteFile(dir + 'lo' + PathDelim + 'a.ods');
  RemoveDir(dir + 'lo');
  RemoveDir(dir);
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
