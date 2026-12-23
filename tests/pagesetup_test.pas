program pagesetup_test;
{ paper, margins, headers ... kept through .xlsx and .ods }
{$mode objfpc}{$H+}
uses SysUtils, Process, uSheet, uWorkbook, uCalc, uFormula, uLimits, uStyles, uPageSetup, uXlsx, uOds;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Said(const p: TPageSetup): string;
begin
  Result := Format('present %d paper %d land %d margins %.3f %.3f %.3f %.3f head %.3f %.3f scale %d fit %d %dx%d grid %d centre %d%d [%s] [%s]',
    [Ord(p.Present), p.Paper, Ord(p.Landscape), p.Left, p.Right, p.Top, p.Bottom, p.HeadAt, p.FootAt, p.Scale, Ord(p.Fit),
     p.FitWide, p.FitTall, Ord(p.Gridlines), Ord(p.CentreH), Ord(p.CentreV), p.Header, p.Footer]);
end;

var
  b: TWorkbook;
  s, t: TSheet;
  p, q, plain: TPageSetup;
  dir: string;
  o: AnsiString;

  procedure Again(const path, how: string; exact: Boolean);
  var
    w: TWorkbook;
  begin
    w := TWorkbook.Create;
    w.Add('x');
    if ExtractFileExt(path) = '.ods' then LoadOds(w, path) else LoadXlsx(w, path);
    q := w[0].Layout.Page;
    if exact then Check(SamePageSetup(p, q), how + ': ' + Said(q) + LineEnding + '   wanted ' + Said(p))
    else
      { another program's rounding of the sizes }
      Check(q.Present and q.Landscape and (q.Paper = p.Paper) and (Abs(q.Left - p.Left) < 0.02) and (Abs(q.Top - p.Top) < 0.05) and
        (Abs(q.HeadAt - p.HeadAt) < 0.02) and q.Fit and (q.FitWide = 1) and (q.FitTall = 0) and q.CentreH and q.Gridlines and
        (q.Header = p.Header) and (q.Footer = p.Footer), how + ': ' + Said(q) + LineEnding + '   wanted ' + Said(p));
    { the second sheet has none, and is hidden }
    Check((w.Count = 2) and (w[1].Layout.Visibility = svShown) = False, how + ': the hidden sheet');
    Check(w[0].Layout.Visibility = svShown, how + ': the shown sheet');
    w.Free;
  end;

begin
  FormulaDialect := fdOpen; MaxRow := HardMaxRow; MaxCol := HardMaxCol;
  total := 0; bad := 0;
  b := TWorkbook.Create;
  s := b.Add('Report');
  t := b.Add('Other');
  t.Layout.Visibility := svHidden;
  s.Put(1, 1, '1');
  t.Put(1, 1, '2');
  p := ExcelPageSetup;
  p.Paper := 1; p.Landscape := True; p.Left := 0.2; p.Right := 0.25; p.Top := 1.0; p.Bottom := 0.9; p.HeadAt := 0.4; p.FootAt := 0.35;
  p.Fit := True; p.FitWide := 1; p.FitTall := 0; p.CentreH := True; p.Gridlines := True;
  p.Header := '&LSales && costs&CQuarter&R&D';
  p.Footer := '&CPage &P of &N';
  s.Layout.Page := p;
  b.Activate;
  dir := GetTempDir + 'page' + IntToStr(GetProcessID) + PathDelim;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1));
  ForceDirectories(dir);
  SaveXlsx(b, dir + 'p.xlsx');
  SaveOds(b, dir + 'p.ods');
  Again(dir + 'p.xlsx', '.xlsx', True);
  Again(dir + 'p.ods', '.ods', True);
  if FileExists('/usr/bin/soffice') then
  begin
    RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', dir + 'lo', dir + 'p.xlsx'], o);
    Again(dir + 'lo' + PathDelim + 'p.ods', 'LibreOffice from .xlsx', False);
    RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', dir + 'lo', dir + 'p.ods'], o);
    Again(dir + 'lo' + PathDelim + 'p.xlsx', 'LibreOffice from .ods', False);
    if ParamCount = 0 then begin DeleteFile(dir + 'lo' + PathDelim + 'p.ods'); DeleteFile(dir + 'lo' + PathDelim + 'p.xlsx'); RemoveDir(dir + 'lo'); end;
  end;
  if ParamCount = 0 then begin DeleteFile(dir + 'p.xlsx'); DeleteFile(dir + 'p.ods'); RemoveDir(dir); end;
  b.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
