program xlsxcond_test;
{ date periods, standard deviations and own thresholds: what they colour, and kept through .ods and .xlsx }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uSheet, uWorkbook, uStyles, uCalc, uCondFmt, uOds, uXlsx, uChart, uLimits, uFormula, uFnOpen, uFnTime;
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

{ which of the rows 1..10 of column c are marked, as a string of 0 and 1; for scales and icons their own measure }
function Marks(s: TSheet; calc: TCalc; c: Integer): string;
var
  r: Integer;
  v: TCondVisual;
  cache: TCondCache;
begin
  cache := TCondCache.Create;
  Result := '';
  for r := 1 to 10 do
  begin
    v := CondVisualAt(s, r, c, cache, calc);
    if v.Icon >= 0 then Result := Result + IntToStr(v.Icon)
    else if v.Bar >= 0 then Result := Result + IntToStr(Round(v.Bar * 9))
    else if v.ScaleColor >= 0 then Result := Result + IntToHex(v.ScaleColor, 6) + ' '
    else Result := Result + IntToStr(Ord(CondRuleAt(s, r, c, calc, cache) >= 0));
  end;
  cache.Free;
end;

{ skip: columns the other program cannot hold (LibreOffice has no deviations and no "more than") }
procedure Behaves(b: TWorkbook; const what: string; const want: array of string);
var
  calc: TCalc;
  c: Integer;
begin
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  for c := 0 to High(want) do
    if (Pos('LibreOffice', what) = 0) or not (c + 1 in [2, 3, 5, 10]) then
    Check(Marks(b[0], calc, c + 1) = want[c], what + ' column ' + IntToStr(c + 1) + ': ' + Marks(b[0], calc, c + 1) + ' not ' + want[c]);
  calc.Free;
end;

var
  b: TWorkbook;
  s: TSheet;
  i, r: Integer;
  lo, out_: string;
  want: array[0..9] of string;
  calc: TCalc;
  q: TCondRule;

function HasHidden(sh: TSheet): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to sh.Layout.CondCount - 1 do Result := Result or sh.Layout.Cond(i).HideValue;
end;

procedure Reload(const name, what: string);
var
  w: TWorkbook;
  left: TStringList;
begin
  w := TWorkbook.Create; w.Add('x');
  left := TStringList.Create;
  if ExtractFileExt(name) = '.ods' then LoadOds(w, name) else LoadXlsx(w, name, left);
  Check(left.Count = 0, what + ': nothing left out ' + left.CommaText);
  Behaves(w, what, want);
  if Pos('LibreOffice', what) = 0 then
    Check(HasHidden(w[0]), what + ': the hidden numbers are remembered');
  left.Free;
  w.Free;
end;

procedure Add(col, op: Integer; const v1, v2, stops: string; mid: Integer = -1);
var
  q: TCondRule;
begin
  q := NewCondRule(NormRange(1, col, 10, col), op, v1, v2);
  q.BackColor := $FFC7CE;
  q.Stops := stops;
  if op = coScale then begin q.Low := $FFFFFF; q.High := $000000; q.Mid := mid; end;
  if op = coBar then q.Low := $638EC6;
  if op = coIcons then q.IconSet := 0;
  s.Layout.AddCond(q);
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxcond' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  b := TWorkbook.Create;
  s := b.Add('One');
  { column 1: yesterday, today, tomorrow and far off dates; columns 2.. : the numbers 1 to 10 }
  s.Put(1, 1, '=TODAY()-1'); s.Put(2, 1, '=TODAY()'); s.Put(3, 1, '=TODAY()+1'); s.Put(4, 1, '=TODAY()-400'); s.Put(5, 1, '=TODAY()+400');
  for i := 2 to 9 do for r := 1 to 10 do s.Put(r, i, IntToStr(r));
  s.Put(1, 11, '3'); s.Put(2, 11, '8');
  Add(1, coPeriod, 'yesterday', '', '');
  Add(2, coAbove, '1', '', '');                                  { more than one deviation (2.87) above 5.5 }
  Add(3, coBelow, '1', '', '');
  Add(4, coAbove, '', '=', '');
  Add(5, coIcons, '', '', 'percent 0|num 3|>num 8');
  Add(6, coIcons, '', '', 'percent 0|num $K$1|percentile 90');
  Add(7, coBar, '', '', 'num 0|num 20');
  Add(8, coScale, '', '', 'num 5|num 6');
  Add(9, coPeriod, 'thisMonth', '', '');
  want[0] := '1000000000';
  want[1] := '0000000011';
  want[2] := '1100000000';
  want[3] := '0000011111';
  want[4] := '0011111122';
  want[5] := '0011111112';
  want[6] := '0112233444';
  q := NewCondRule(NormRange(1, 10, 10, 10), coIcons, '', '');
  q.IconSet := 0; q.Reverse := True; q.HideValue := True;
  s.Layout.AddCond(q);
  for r := 1 to 10 do s.Put(r, 10, IntToStr(r));
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  want[7] := Marks(s, calc, 8);
  Check((Copy(want[7], 1, 7) = 'FFFFFF ') and (Pos('000000 0', want[7] + '0') > 0), 'the scale runs from 5 to 6: ' + want[7]);
  want[8] := '0000000000';
  want[9] := '2221111000';
  calc.Free;
  Behaves(b, 'as made', want);
  SaveOds(b, dir + 'c.ods');
  Reload(dir + 'c.ods', 'ods');
  SaveXlsx(b, dir + 'c.xlsx');
  Reload(dir + 'c.xlsx', 'xlsx');
  if ParamCount > 1 then Reload(ParamStr(2), 'the other program''s copy');
  if FileExists('/usr/bin/soffice') then
  begin
    lo := dir + 'lo' + PathDelim;
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', lo, dir + 'c.xlsx'], out_), 'LibreOffice opens the xlsx');
    Reload(lo + 'c.ods', 'as LibreOffice reads it');
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', lo, dir + 'c.ods'], out_), 'LibreOffice opens the ods');
    Reload(lo + 'c.xlsx', 'LibreOffice''s xlsx of our ods');
  end;
  b.Free;
  { a rule of an Excel file that cannot be shown is written back, and so is what the file said of one that can }
  b := TWorkbook.Create; b.Add('x');
  q := NewCondRule(NormRange(1, 1, 5, 1), coKept, '', '');
  q.XlXml := '<cfRule type="expression"><formula>LEN(CUBEMEMBER("a","b",A1))&gt;0</formula></cfRule>';
  b[0].Layout.AddCond(q);
  SaveXlsx(b, dir + 'k.xlsx');
  LoadXlsx(b, dir + 'k.xlsx');
  Check((b[0].Layout.CondCount = 1) and (b[0].Layout.Cond(0).Op = coKept) and (Pos('CUBEMEMBER', b[0].Layout.Cond(0).XlXml) > 0),
    'a rule that cannot be shown is kept');
  Check(not CondMeets(b[0], 1, 1, b[0].Layout.Cond(0)), 'and colours nothing');
  b.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
