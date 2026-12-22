program xlsxrules_test;
{ conditional formats and data validation through .xlsx, ours and LibreOffice's }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uSheet, uWorkbook, uStyles, uCondFmt, uValidate, uOds, uXlsx, uLimits, uFormula;
var
  fails, total: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

function CondText(const q: TCondRule): string;
begin
  Result := Format('%d,%d-%d,%d op%d [%s][%s] f%d b%d %d%d', [q.R1, q.C1, q.R2, q.C2, q.Op, q.V1, q.V2, q.FontColor, q.BackColor,
    Ord(q.Bold), Ord(q.Italic)]);
  if q.Op = coScale then Result := Format('%d,%d-%d,%d scale %d %d %d', [q.R1, q.C1, q.R2, q.C2, q.Low, q.Mid, q.High]);
  if q.Op = coBar then Result := Format('%d,%d-%d,%d bar %d', [q.R1, q.C1, q.R2, q.C2, q.Low]);
  if q.Op = coIcons then Result := Format('%d,%d-%d,%d icons %d', [q.R1, q.C1, q.R2, q.C2, q.IconSet]);
end;

function ValText(const q: TValRule): string;
begin
  Result := Format('%d,%d-%d,%d k%d op%d [%s][%s] %d s%d [%s][%s][%s][%s]', [q.R1, q.C1, q.R2, q.C2, q.Kind, q.Op, q.V1, q.V2,
    Ord(q.AllowBlank), q.Style, q.Title, q.Msg, q.InTitle, q.InMsg]);
end;

{ the rules of a sheet, sorted: the order between kinds does not matter }
function Rules(s: TSheet; vals: Boolean): string;
var
  l: TStringList;
  i: Integer;
begin
  l := TStringList.Create;
  if vals then
    for i := 0 to s.Layout.ValCount - 1 do l.Add(ValText(s.Layout.Val(i)))
  else
    for i := 0 to s.Layout.CondCount - 1 do l.Add(CondText(s.Layout.Cond(i)));
  l.Sort;
  Result := l.Text;
  l.Free;
end;

procedure Same(const a, b, what: string);
begin
  Check(a = b, what);
  if a <> b then WriteLn('expected:'#10, a, 'got:'#10, b);
end;

var
  b, b2: TWorkbook;
  s: TSheet;
  q: TCondRule;
  v: TValRule;
  dir, lo: string;
  i: Integer;
  wantC, wantV, out_: string;

procedure Cond(col, op: Integer; const v1: string; const v2: string = '');
begin
  q := NewCondRule(NormRange(1, col, 5, col), op, v1, v2);
  if op < coScale then begin q.BackColor := $FFC7CE; q.FontColor := $9C0006; end;
  s.Layout.AddCond(q);
end;

procedure Val(col, kind, op: Integer; const v1: string; const v2: string = '');
begin
  v := NewValRule(NormRange(1, col, 5, col), kind, op, v1, v2);
  s.Layout.AddVal(v);
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxrules' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  b := TWorkbook.Create;
  s := b.Add('Two words');
  for i := 1 to 5 do s.Put(i, 1, IntToStr(i * 10));
  Cond(1, 0, '30'); Cond(2, 1, 'a "b"'); Cond(3, 2, 'ar'); Cond(4, 3, 'a'); Cond(5, 4, '10'); Cond(6, 5, '10');
  Cond(7, 6, '10'); Cond(8, 7, '10'); Cond(9, 8, ''); Cond(10, 9, ''); Cond(11, 10, '1', '9'); Cond(12, 11, '1', '9');
  Cond(13, 12, 'z'); Cond(14, coFormula, '=$A1>SUM($A$1;$A$2)');
  Cond(15, coScale, ''); Cond(16, coBar, '');
  Cond(17, coIcons, '');
  Val(1, 0, 0, '1', '10'); Val(2, 1, 4, '2.5'); Val(3, 2, 0, 'red,green'); Val(4, 2, 0, 'A1:A5');
  Val(5, 3, 7, '8'); Val(6, 4, 0, '2026-01-01', '2026-12-31'); Val(7, 4, 6, '2026-03-01');
  v := NewValRule(NormRange(1, 8, 5, 8), 5, 0, '', ''); v.InTitle := 'Hint'; v.InMsg := 'Say <anything> & more'; s.Layout.AddVal(v);
  v := NewValRule(NormRange(1, 9, 5, 9), 0, 5, '100', ''); v.Style := 1; v.Title := 'Careful'; v.Msg := 'Under 100'; v.AllowBlank := False;
  v.InMsg := 'A small number'; s.Layout.AddVal(v);
  wantC := Rules(s, False);
  wantV := Rules(s, True);

  SaveXlsx(b, dir + 'rules.xlsx');
  b2 := TWorkbook.Create; b2.Add('x');
  LoadXlsx(b2, dir + 'rules.xlsx');
  Same(wantC, Rules(b2[0], False), 'conditional formats come back from our xlsx');
  Same(wantV, Rules(b2[0], True), 'validation comes back from our xlsx');

  { a copy of rules.xlsx that another program saved, when one is named (tools/excel-check.sh makes Excel's) }
  if ParamCount > 1 then
  begin
    b2.Free; b2 := TWorkbook.Create; b2.Add('x');
    LoadXlsx(b2, ParamStr(2));
    Same(wantC, Rules(b2[0], False), 'conditional formats from the other copy');
    Same(wantV, Rules(b2[0], True), 'validation from the other copy');
  end;

  { LibreOffice reads ours and writes its own }
  lo := dir + 'lo' + PathDelim;
  if FileExists('/usr/bin/soffice') then
  begin
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', lo, dir + 'rules.xlsx'], out_), 'LibreOffice opens it');
    b2.Free; b2 := TWorkbook.Create; b2.Add('x');
    LoadOds(b2, lo + 'rules.ods');
    Check(b2[0].Layout.CondCount = s.Layout.CondCount, 'LibreOffice saw every conditional format: ' + IntToStr(b2[0].Layout.CondCount));
    Check(b2[0].Layout.ValCount = s.Layout.ValCount, 'and every validation: ' + IntToStr(b2[0].Layout.ValCount));
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', lo, lo + 'rules.ods'], out_), 'and writes an xlsx');
    b2.Free; b2 := TWorkbook.Create; b2.Add('x');
    LoadXlsx(b2, lo + 'rules.xlsx');
    Same(wantC, Rules(b2[0], False), 'conditional formats from LibreOffice''s xlsx');
    Same(wantV, Rules(b2[0], True), 'validation from LibreOffice''s xlsx');
  end;
  b2.Free;
  b.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
