program array_test;
{ array formulas }
{$mode objfpc}{$H+}
uses SysUtils, uSheet, uWorkbook, uCalc, uFormula, uLimits, uEditOps, uXlsx, uOds, Process;

var
  total, bad: Integer;
  b: TWorkbook;
  c: TCalc;
  s: TSheet;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

procedure Gives(const f: string; want: Double);
var
  x: TCell;
begin
  s.Put(20, 1, f);
  c.Recalc;
  x := s.Find(20, 1);
  Check((x.Formula <> nil) and (x.Val.Kind = vkNum) and (Abs(x.Val.Num - want) < 1e-9),
    f + ' gives ' + FloatToStr(x.Val.Num) + ', not ' + FloatToStr(want));
end;

  { saved, read again: the same formulas and values }
  procedure Again(const path, how: string);
  var
    w: TWorkbook;
    k: TCalc;
    t: TSheet;
    q: Integer;
    got: string;
  begin
    w := TWorkbook.Create;
    w.Add('x');
    if ExtractFileExt(path) = '.ods' then LoadOds(w, path) else LoadXlsx(w, path);
    k := TCalc.CreateBook(w);
    k.Recalc;
    t := w[0];
    got := '';
    for q := 0 to 2 do
      if t.Find(11 + q, 5) <> nil then got := got + ' ' + t.Find(11 + q, 5).Raw + '=' + FloatToStr(t.Find(11 + q, 5).Val.Num);
    Check((t.Find(11, 5) <> nil) and (Pos('=ARRAYFORMULA(', t.Find(11, 5).Raw) = 1) and (t.Find(11, 5).Val.Num = 70) and
      (t.Find(12, 5).Val.Num = 80) and (t.Find(13, 5).Val.Num = 150), how + ': the block:' + got);
    Check((t.Find(21, 1) <> nil) and (t.Find(21, 1).Val.Num = 40), how + ': the single one');
    k.Free;
    w.Free;
  end;

  procedure Files;
  var
    dir: string;
    o: AnsiString;
  begin
    dir := GetTempDir + 'arr' + IntToStr(GetProcessID) + PathDelim;
    if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1));
    ForceDirectories(dir);
    b.Activate;
    SaveXlsx(b, dir + 'a.xlsx');
    SaveOds(b, dir + 'a.ods');
    Again(dir + 'a.xlsx', '.xlsx');
    Again(dir + 'a.ods', '.ods');
    if FileExists('/usr/bin/soffice') then
    begin
      RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'lo', dir + 'a.xlsx'], o);
      Again(dir + 'lo' + PathDelim + 'a.ods', 'LibreOffice from .xlsx');
      RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', dir + 'lo', dir + 'a.ods'], o);
      Again(dir + 'lo' + PathDelim + 'a.xlsx', 'LibreOffice from .ods');
      if ParamCount = 0 then begin DeleteFile(dir + 'lo' + PathDelim + 'a.ods'); DeleteFile(dir + 'lo' + PathDelim + 'a.xlsx'); RemoveDir(dir + 'lo'); end;
    end;
    if ParamCount = 0 then begin DeleteFile(dir + 'a.xlsx'); DeleteFile(dir + 'a.ods'); RemoveDir(dir); end;
  end;

var
  i: Integer;
  g: TRange;
begin
  FormulaDialect := fdOpen; MaxRow := HardMaxRow; MaxCol := HardMaxCol;
  total := 0; bad := 0;
  b := TWorkbook.Create;
  s := b.Add('Sheet1');
  c := TCalc.CreateBook(b);
  { A: 3 4 5   B: 10 20 30   C: x y x }
  for i := 1 to 3 do
  begin
    s.Put(i, 1, IntToStr(i + 2));
    s.Put(i, 2, IntToStr(i * 10));
  end;
  s.Put(1, 3, '''x'); s.Put(2, 3, '''y'); s.Put(3, 3, '''x');
  Gives('=ARRAYFORMULA(SUM(A1:A3*A1:A3))', 50);
  Gives('=ARRAYFORMULA(SUM(A1:A3*B1:B3))', 260);
  Gives('=ARRAYFORMULA(SUM(IF(C1:C3="x";B1:B3;0)))', 40);
  Gives('=ARRAYFORMULA(MAX(IF(C1:C3="x";B1:B3)))', 30);
  Gives('=ARRAYFORMULA(AVERAGE(A1:A3*2))', 8);
  Gives('=ARRAYFORMULA(MATCH(1;(C1:C3="x")*(B1:B3>10);0))', 3);
  Gives('=ARRAYFORMULA(INDEX(B1:B3;MATCH(MAX(A1:A3*2);A1:A3*2;0)))', 30);
  Gives('=ARRAYFORMULA(SUM(A1:A3-AVERAGE(A1:A3)))', 0);
  Gives('=ARRAYFORMULA(SUM((A1:A3>3)*1))', 2);
  Gives('=SUM(A1:A3)', 12);
  { a block: each cell has its own element }
  for i := 0 to 2 do s.Put(10 + i, 5, Format('=ARRAYFORMULA(A1:A3*B1:B3;3;1;%d;0)', [i]));
  c.Recalc;
  Check((s.Find(10, 5).Val.Num = 30) and (s.Find(11, 5).Val.Num = 80) and (s.Find(12, 5).Val.Num = 150), 'a block of an array');
  { it follows the cells, and rows put in }
  s.Put(1, 1, '7');
  c.Recalc;
  Check(s.Find(10, 5).Val.Num = 70, 'recalculated');
  InsertRows(s, 1, 1);
  c.Recalc;
  Check((s.Find(11, 5).Raw = '=ARRAYFORMULA(A2:A4*B2:B4;3;1;0;0)') and (s.Find(11, 5).Val.Num = 70), 'moved: ' + s.Find(11, 5).Raw);
  s.Put(21, 1, '=ARRAYFORMULA(SUM(IF(C2:C4="x";B2:B4;0)))');
  c.Recalc;
  Files;
  c.Free; b.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
