program xlsxrules_test;
{ conditional formats and data validation through .xlsx, ours and LibreOffice's }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, Zipper, uSheet, uWorkbook, uStyles, uCondFmt, uValidate, uOds, uXlsx, uLimits, uFormula;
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

{ a workbook with things another program would put in }
procedure WriteOther(const fileName: string);
const
  Ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
var
  z: TZipper;
  held: TList;
  i: Integer;

  procedure Add(const name, text: string);
  var
    m: TStringStream;
  begin
    m := TStringStream.Create(text);
    held.Add(m);
    z.Entries.AddFileEntry(m, name);
  end;

begin
  z := TZipper.Create;
  held := TList.Create;
  Add('xl/workbook.xml', '<workbook xmlns="' + Ns + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="rate">A!$A$1</definedName></definedNames></workbook>');
  Add('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Target="worksheets/sheet1.xml" Type="x"/></Relationships>');
  Add('xl/worksheets/sheet1.xml', '<worksheet xmlns="' + Ns + '"><cols><col min="2" max="2" width="9" hidden="1"/></cols>' +
    '<sheetData><row r="2" hidden="1"/></sheetData><autoFilter ref="A1:B3"/>' +
    '<conditionalFormatting sqref="A1:A3">' +
    '<cfRule type="timePeriod" priority="1" timePeriod="today"/><cfRule type="aboveAverage" priority="2" stdDev="1"/>' +
    '<cfRule type="iconSet" priority="3"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="num" val="5"/><cfvo type="num" val="9"/></iconSet></cfRule><cfRule type="aKindUnknown" priority="4"/><cfRule type="containsErrors" priority="5"/><cfRule type="notContainsText" priority="6" text="a&quot;b"/>' +
    '</conditionalFormatting><dataValidations count="2">' +
    '<dataValidation type="custom" showErrorMessage="1" sqref="A1"><formula1>A1&gt;0</formula1></dataValidation>' +
    '<dataValidation type="list" showErrorMessage="1" sqref="B1"><formula1>Other!$A$1:$A$3</formula1></dataValidation>' +
    '</dataValidations></worksheet>');
  z.SaveToFile(fileName);
  z.Free;
  for i := 0 to held.Count - 1 do TObject(held[i]).Free;
  held.Free;
end;

var
  left: TStringList;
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
  if not IsVisualOp(op) then begin q.BackColor := $FFC7CE; q.FontColor := $9C0006; end;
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
  Cond(18, coTop, '3'); Cond(19, coBottom, '20', '%'); Cond(20, coAbove, ''); Cond(21, coBelow, ''); Cond(22, coDuplicate, ''); Cond(23, coUnique, '');
  Cond(24, coScale, 'percentile');
  for i := 1 to High(CondIconSets) do
  begin
    Cond(24 + i, coIcons, '');
    q := s.Layout.Cond(s.Layout.CondCount - 1); q.IconSet := i; s.Layout.SetCond(s.Layout.CondCount - 1, q);
  end;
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
  b.Free;
  { what this program does not keep is reported }
  WriteOther(dir + 'other.xlsx');
  b2.Free; b2 := TWorkbook.Create; b2.Add('x');
  left := TStringList.Create;
  LoadXlsx(b2, dir + 'other.xlsx', left);
  Check((b2[0].Layout.CondCount = 6) and (b2[0].Layout.ValCount = 2), 'the rules we have are taken: ' + IntToStr(b2[0].Layout.CondCount));
  left.Sort;
  Check(left.CommaText = '"conditional formats that are not shown (saved back to .xlsx)=1"',
    'the rest is reported: ' + left.CommaText);
  left.Free;
  b2.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
