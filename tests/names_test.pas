program names_test;
{ range names used from other sheets, and kept through .ods and .xlsx }
{$mode objfpc}{$H+}
uses SysUtils, Classes, Process, Zipper, uSheet, uWorkbook, uCalc, uCellFmt, uOds, uXlsx, uLimits, uFormula;
var
  fails, total: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

function Value(s: TSheet; r, c: Integer): Double;
var
  cell: TCell;
begin
  cell := s.Find(r, c);
  if (cell = nil) or not CellNumber(cell, Result) then Result := -999;
end;

procedure Values(b: TWorkbook; const what: string);
var
  calc: TCalc;
begin
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check((Value(b[1], 1, 1) = 10) and (Value(b[1], 2, 1) = 12) and (Value(b[1], 3, 1) = 5) and (Value(b[0], 1, 3) = 6),
    what + ': ' + Format('%g %g %g %g', [Value(b[1], 1, 1), Value(b[1], 2, 1), Value(b[1], 3, 1), Value(b[0], 1, 3)]));
  calc.Free;
end;

procedure Reload(const name: string; const what: string);
var
  b: TWorkbook;
  g: TRange;
begin
  b := TWorkbook.Create; b.Add('x');
  if ExtractFileExt(name) = '.xlsx' then LoadXlsx(b, name) else LoadOds(b, name);
  Check(b[0].FindName('rate', g) and b[0].FindName('amounts', g) and (g.R2 = 3) and b[0].FindName('local', g) and b[1].FindName('local', g),
    what + ': the names are where they were');
  Values(b, what + ': formulas');
  b.Free;
end;

{ constants and calculations of an Excel file, and rules said as formulas, go through mkcalc and back }
procedure Carried;
const
  Ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
var
  z: TZipper;
  held: TList;
  w: TWorkbook;
  left: TStringList;
  i: Integer;
  xml: string;

  procedure Add(const n, s: string);
  var
    m: TStringStream;
  begin
    m := TStringStream.Create(s);
    held.Add(m);
    z.Entries.AddFileEntry(m, n);
  end;

  { the workbook part of a saved file }
  function Saved(const file_: string): string;
  var
    out_: string;
  begin
    out_ := '';
    RunCommand('/usr/bin/unzip', ['-p', file_, 'xl/workbook.xml'], out_);
    Result := out_;
  end;

  procedure Load(const file_: string);
  begin
    w.Free; w := TWorkbook.Create; w.Add('x');
    left.Clear;
    LoadXlsx(w, file_, left);
  end;

begin
  z := TZipper.Create;
  held := TList.Create;
  Add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  Add('xl/workbook.xml', '<workbook xmlns="' + Ns + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="My Data" sheetId="2" r:id="rId2"/></sheets><definedNames>' +
    '<definedName name="tax">0.07</definedName><definedName name="total" comment="a &amp; b">SUM(Data!$A$1:$A$3)+SUM(''My Data''!$A$1)</definedName>' +
    '<definedName name="mine" localSheetId="1">"text"</definedName></definedNames></workbook>');
  Add('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Target="worksheets/sheet1.xml" Type="x"/><Relationship Id="rId2" Target="worksheets/sheet2.xml" Type="x"/></Relationships>');
  Add('xl/worksheets/sheet1.xml', '<worksheet xmlns="' + Ns + '"><sheetData/></worksheet>');
  Add('xl/worksheets/sheet2.xml', '<worksheet xmlns="' + Ns + '"><sheetData/></worksheet>');
  z.FileName := dir + 'k.xlsx';
  z.ZipAllFiles;
  z.Free;
  for i := 0 to held.Count - 1 do TStream(held[i]).Free;
  held.Free;
  w := nil;
  left := TStringList.Create;
  Load(dir + 'k.xlsx');
  Check((Length(w.KeptNames) = 3) and (left.Count = 0), 'three names are held, and usable so not reported: ' + IntToStr(Length(w.KeptNames)) + ' ' + left.CommaText);
  w.Rename(w[0], 'Renamed');
  SaveXlsx(w, dir + 'k2.xlsx');
  xml := Saved(dir + 'k2.xlsx');
  Check((Pos('name="tax">0.07<', xml) > 0) and (Pos('SUM(''Renamed''!$A$1:$A$3)+SUM(''My Data''!$A$1)', StringReplace(xml, '&apos;', '''', [rfReplaceAll])) > 0) and
    (Pos('name="mine" localSheetId="1"', xml) > 0) and (Pos('comment="a &amp; b"', xml) > 0), 'written back, with the new sheet name: ' + xml);
  Load(dir + 'k2.xlsx');
  Check(Length(w.KeptNames) = 3, 'and read again');
  w[0].SetName('tax', NormRange(1, 1, 1, 1));
  w.Delete(w[1]);
  SaveXlsx(w, dir + 'k3.xlsx');
  xml := Saved(dir + 'k3.xlsx');
  Check((Pos('0.07', xml) = 0) and (Pos('name="TAX"', xml) > 0) and (Pos('name="total"', xml) = 0) and (Pos('name="mine"', xml) = 0),
    'a name made here takes its place, and those of a deleted sheet go: ' + xml);
  left.Free;
  w.Free;
end;

procedure Run;
var
  b: TWorkbook;
  s, s2: TSheet;
  calc: TCalc;
  lo, out_: string;
begin
  b := TWorkbook.Create;
  s := b.Add('Two words');
  s2 := b.Add('Other');
  s.Put(1, 1, '5'); s.Put(1, 2, '3'); s.Put(2, 2, '4'); s.Put(3, 2, '5');
  s.SetName('rate', NormRange(1, 1, 1, 1));
  s.SetName('amounts', NormRange(1, 2, 3, 2));
  s.SetName('local', NormRange(1, 2, 1, 2));
  s2.SetName('local', NormRange(5, 1, 5, 1));
  s2.Put(5, 1, '6');
  s2.Put(1, 1, '=rate*2');
  s2.Put(2, 1, '=SUM(amounts)');
  s2.Put(3, 1, '=MIN(amounts)+2');
  s.Put(1, 3, '=Other.A5+0*local');
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check(Value(s2, 1, 1) = 10, 'a name of another sheet');
  s.Put(1, 1, '7'); calc.RecalcChanged;
  Check(Value(s2, 1, 1) = 14, 'and it follows a change of the named cell');
  s.Put(1, 1, '5'); s.Put(2, 2, '40'); calc.RecalcChanged;
  Check(Value(s2, 2, 1) = 48, 'a named range of another sheet follows too: ' + FloatToStr(Value(s2, 2, 1)));
  s.Put(2, 2, '4'); calc.RecalcChanged;
  calc.Free;
  Values(b, 'before saving');
  SaveOds(b, dir + 'n.ods');
  Reload(dir + 'n.ods', 'ods');
  SaveXlsx(b, dir + 'n.xlsx');
  Reload(dir + 'n.xlsx', 'xlsx');
  if ParamCount > 1 then Reload(ParamStr(2), 'the other program''s copy');
  if FileExists('/usr/bin/soffice') then
  begin
    lo := dir + 'lo' + PathDelim;
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', lo, dir + 'n.ods'], out_), 'LibreOffice converts the ods');
    Reload(lo + 'n.xlsx', 'LibreOffice''s xlsx of our ods');
  end;
  b.Free;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1))
  else dir := GetTempDir + 'names' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  Carried;
  Run;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
