{ SPDX-License-Identifier: GPL-3.0-or-later }
{ The title of a chart's right-hand axis and the equation by a trend line are kept in .xlsx and .ods. }
program chartaxis_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uChart, uFnCore, uFnOpen, uFnTime, uFnFin,
  uFuncLib, uXlsx, uOds, uLimits;

var
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  d: TChartDef;
  i: Integer;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(Total);
  if not ok then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

procedure Back(const ext: string);
var
  d2: TWorkbook;
  got: TChartDef;
begin
  d2 := TWorkbook.Create;
  d2.Add('x');
  if ext = 'xlsx' then
  begin
    SaveXlsx(b, dir + 'c.xlsx');
    LoadXlsx(d2, dir + 'c.xlsx');
  end
  else
  begin
    SaveOds(b, dir + 'c.ods');
    LoadOds(d2, dir + 'c.ods');
  end;
  Check(d2[0].Layout.ChartCount = 1, ext + ': the chart is there');
  if d2[0].Layout.ChartCount = 1 then
  begin
    got := d2[0].Layout.Chart(0);
    Check(got.Y2Title = 'Percent', ext + ': right title "' + got.Y2Title + '"');
    Check(got.YTitle = 'Units', ext + ': left title "' + got.YTitle + '"');
    Check(got.XTitle = 'Month', ext + ': bottom title "' + got.XTitle + '"');
    Check(Length(got.Series) = 2, ext + ': two series');
    if Length(got.Series) = 2 then
    begin
      Check((got.Series[0].Trend = trLinear) and got.Series[0].Equation, ext + ': the equation');
      Check(got.Series[1].Secondary and not got.Series[1].Equation, ext + ': the other series');
    end;
  end;
  d2.Free;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1)) else dir := GetTempDir;
  b := TWorkbook.Create;
  s := b.Add('x');
  for i := 1 to 5 do
  begin
    s.Put(i, 1, IntToStr(i * 10));
    s.Put(i, 2, IntToStr(i * i));
  end;
  d := NewChart(ckColumn);
  d.Name := 'Chart 1';
  SetLength(d.Series, 2);
  for i := 0 to 1 do
  begin
    d.Series[i] := Default(TChartSeries);
    d.Series[i].Color := -1;
    d.Series[i].Values.SheetId := s.SheetId;
    d.Series[i].Values.R1 := 1; d.Series[i].Values.R2 := 5;
    d.Series[i].Values.C1 := i + 1; d.Series[i].Values.C2 := i + 1;
  end;
  d.Series[0].Trend := trLinear;
  d.Series[0].Equation := True;
  d.Series[1].Secondary := True;
  d.XTitle := 'Month';
  d.YTitle := 'Units';
  d.Y2Title := 'Percent';
  d.Row := 7;
  d.Col := 1;
  s.Layout.AddChart(d);
  Back('xlsx');
  Back('ods');
  Check(TrendEquation(trLinear, 3, -2) = 'y = -2x + 3', TrendEquation(trLinear, 3, -2));
  Check(TrendEquation(trLogarithmic, -1, 2) = 'y = 2 ln(x) - 1', TrendEquation(trLogarithmic, -1, 2));
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
