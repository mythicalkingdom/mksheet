{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Sparklines: they move with rows and columns, and survive .xlsx and .ods. }
program spark_test;
{$mode objfpc}{$H+}

uses {$ifdef unix}cwstring,{$endif} SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin,
  uFuncLib, uXlsx, uOds, uEditOps, uLimits;

var
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  d: TSparkline;
  i: Integer;
  fn: string;

procedure Check(c: Boolean; const what: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', what); end;
end;

function Shown(sh: TSheet; r, c: Integer): string;
var
  k: Integer;
  p: TSparkline;
  m: TSparkMark;
begin
  k := sh.Layout.SparkAt(r, c);
  if k < 0 then exit('(none)');
  p := sh.Layout.Spark(k);
  Result := Format('%d %d,%d:%d,%d %x %x ', [Ord(p.Kind), p.Data.R1, p.Data.C1, p.Data.R2, p.Data.C2, p.Color, p.MarkColor]);
  for m in p.Marks do Result := Result + IntToStr(Ord(m));
end;

var
  one, two: string;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow;
  FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  s := b.Add('My Data');
  for i := 1 to 6 do begin s.Put(1, i, IntToStr(i - 3)); s.Put(2, i, IntToStr(i * i)); end;
  d := Default(TSparkline);
  d.Row := 1; d.Col := 8; d.Data := ChartRef(s.SheetId, 1, 1, 1, 6); d.Kind := spColumn;
  d.Color := $376092; d.MarkColor := $D00000; d.Marks := [smNegative];
  s.Layout.AddSpark(d);
  d.Row := 2; d.Data := ChartRef(s.SheetId, 2, 1, 2, 6); d.Kind := spLine; d.Marks := [smMarkers, smHigh];
  s.Layout.AddSpark(d);
  one := Shown(s, 1, 8);
  two := Shown(s, 2, 8);

  for fn in ['spark_t.xlsx', 'spark_t.ods'] do
  begin
    if ExtractFileExt(fn) = '.ods' then SaveOds(b, GetTempDir + fn) else SaveXlsx(b, GetTempDir + fn);
    b.Free;
    b := TWorkbook.Create;
    b.Add('x');
    if ExtractFileExt(fn) = '.ods' then LoadOds(b, GetTempDir + fn) else LoadXlsx(b, GetTempDir + fn);
    s := b[0];
    Check(s.Layout.SparkCount = 2, fn + ' count ' + IntToStr(s.Layout.SparkCount));
    Check(Shown(s, 1, 8) = one, fn + ' first ' + Shown(s, 1, 8));
    Check(Shown(s, 2, 8) = two, fn + ' second ' + Shown(s, 2, 8));
    DeleteFile(GetTempDir + fn);
  end;

  s.Layout.InsertLines(True, 1, 2);
  Check(s.Layout.SparkAt(3, 8) >= 0, 'moves down with its cell');
  s.Layout.DeleteLines(True, 3, 3);
  Check((s.Layout.SparkCount = 1) and (s.Layout.SparkAt(3, 8) >= 0), 'goes with its cell');
  Check(s.Layout.RemoveSparks(1, 1, 100, 100) = 1, 'removed');
  b.Free;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
