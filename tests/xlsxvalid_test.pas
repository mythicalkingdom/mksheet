program xlsxvalid_test;
{ custom, time, cell-limit and other-sheet list validation: checked, and kept through .ods and .xlsx }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, uSheet, uWorkbook, uStyles, uCalc, uValidate, uOds, uXlsx, uChart, uLimits, uFormula, uFnOpen, uFnTime;
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

procedure Behaves(b: TWorkbook; const what: string);
var
  calc: TCalc;
  s: TSheet;
  list: TStringList;

  function May(r: Integer; const text: string): Boolean;
  var
    msg: string;
    i: Integer;
  begin
    i := s.Layout.ValAt(r, 1);
    Result := (i >= 0) and ValAllows(s, s.Layout.Val(i), text, msg, calc, r, 1);
  end;

  procedure Rule(r: Integer; const yes, no: string);
  var
    i: Integer;
    say: string;
  begin
    i := s.Layout.ValAt(r, 1);
    if i < 0 then say := 'no rule' else say := ValRuleText(s.Layout.Val(i));
    Check(May(r, yes) and not May(r, no), what + ' row ' + IntToStr(r) + ': ' + say);
  end;

begin
  s := b[0];
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Rule(1, '12', '9');              { custom: A1>B1, B1 = 10 }
  Rule(2, '25', '19');             { the same rule one row down: B2 = 20 }
  Rule(3, '12:30', '18:00');       { time between }
  Rule(4, '5', '11');              { a whole number up to cell B4 }
  Rule(5, 'pear', 'plum');         { list from the other sheet }
  Rule(6, 'fig', 'pear');          { list by name }
  Rule(7, '2026-06-02', '2026-05-30');  { date after cell B7 }
  if s.Find(1, 1) <> nil then Check(s.Find(1, 1).Raw = '', what + ': the cell is left as it was [' + s.Find(1, 1).Raw + ']') else Check(True, '');
  list := TStringList.Create;
  ValListItems(s, s.Layout.Val(s.Layout.ValAt(5, 1)), list, calc);
  Check(list.CommaText = 'apple,pear', what + ': the items ' + list.CommaText);
  list.Free;
  calc.Free;
end;

{ dates in formulas as Excel and LibreOffice work them out }
procedure Dates;
const
  F: array[0..5] of string = ('=DATE(2026;6;1)', '=DATE(126;6;1)', '=YEAR(DATE(2026;13;1))', '=DATE(2026;3;0)',
    '=DATE(2026;0;15)', '=YEAR(46174)');
  Want: array[0..5] of Integer = (46174, 46174, 2027, 46081, 46006, 2026);
var
  b: TWorkbook;
  s: TSheet;
  calc: TCalc;
  i: Integer;
begin
  b := TWorkbook.Create;
  s := b.Add('One');
  for i := 0 to High(F) do s.Put(i + 1, 1, F[i]);
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  for i := 0 to High(F) do
    Check(Round(s.Find(i + 1, 1).Val.Num) = Want[i], F[i] + ' gives ' + FloatToStr(s.Find(i + 1, 1).Val.Num));
  calc.Free;
  b.Free;
end;

procedure Reload(const name, what: string);
var
  b: TWorkbook;
  left: TStringList;
begin
  b := TWorkbook.Create; b.Add('x');
  left := TStringList.Create;
  if ExtractFileExt(name) = '.ods' then LoadOds(b, name) else LoadXlsx(b, name, left);
  Check(left.Count = 0, what + ': nothing left out ' + left.CommaText);
  Behaves(b, what);
  left.Free;
  b.Free;
end;

var
  b: TWorkbook;
  s, t: TSheet;
  lo, out_: string;

  procedure Add(r1, r2, kind, op: Integer; const v1, v2: string);
  begin
    s.Layout.AddVal(NewValRule(NormRange(r1, 1, r2, 1), kind, op, v1, v2));
  end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'xlsxvalid' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  Dates;
  b := TWorkbook.Create;
  s := b.Add('One');
  t := b.Add('Two words');
  t.Put(1, 1, '''apple'); t.Put(2, 1, '''pear'); t.Put(1, 2, '''fig'); t.Put(2, 2, '''date');
  t.SetName('fruit', NormRange(1, 2, 2, 2));
  s.Put(1, 2, '10'); s.Put(2, 2, '20'); s.Put(4, 2, '10'); s.Put(7, 2, '=DATE(2026,6,1)');
  Add(1, 2, 7, 0, '=A1>B1', '');
  Add(3, 3, 6, 0, '09:00', '17:00');
  Add(4, 4, 0, 7, '=B4', '');
  Add(5, 5, 2, 0, '=''Two words''.A1:A2', '');
  Add(6, 6, 2, 0, '=fruit', '');
  Add(7, 7, 4, 4, '=B7', '');
  Behaves(b, 'as made');
  SaveOds(b, dir + 'v.ods');
  Reload(dir + 'v.ods', 'ods');
  SaveXlsx(b, dir + 'v.xlsx');
  Reload(dir + 'v.xlsx', 'xlsx');
  if ParamCount > 1 then Reload(ParamStr(2), 'the other program''s copy');
  if FileExists('/usr/bin/soffice') then
  begin
    lo := dir + 'lo' + PathDelim;
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', lo, dir + 'v.xlsx'], out_), 'LibreOffice opens the xlsx');
    Reload(lo + 'v.ods', 'as LibreOffice reads it');
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', lo, dir + 'v.ods'], out_), 'LibreOffice opens the ods');
    Reload(lo + 'v.xlsx', 'LibreOffice''s xlsx of our ods');
  end;
  b.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
