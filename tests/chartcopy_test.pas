program chartcopy_test;
{ a chart taken to another workbook brings its figures }
{$mode objfpc}{$H+}
uses SysUtils, uSheet, uStyles, uWorkbook, uCalc, uFormula, uChart;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

var
  a, b: TWorkbook;
  ca: TCalc;
  s, t: TSheet;
  d: TChartDef;
  data: TChartData;
  taken: TChartCopy;
begin
  FormulaDialect := fdOpen;
  a := TWorkbook.Create;
  a.Add('S');
  s := a[0];
  s.Put(1, 1, '''Month'); s.Put(1, 2, '''Sales'); s.Put(1, 3, '''Costs');
  s.Put(2, 1, '''Jan'); s.Put(2, 2, '10'); s.Put(2, 3, '4');
  s.Put(3, 1, '''Feb'); s.Put(3, 2, '=B2*2'); s.Put(3, 3, '7');
  ca := TCalc.CreateBook(a);
  ca.Recalc;
  d := NewChart(ckColumn);
  ChartFromBlock(s, NormRange(1, 1, 3, 3), False, True, True, d);
  taken := TakeChartData(a, s, d);
  ca.Free;
  a.Free;                                   { the workbook it came from is closed }

  b := TWorkbook.Create;
  b.Add('Other');
  t := b.Add('Chart Data');
  PutChartData(t, d, taken);
  data := ReadChartData(b, b[0], d);
  Check(Length(data.Series) = 2, 'two series');
  Check((data.Series[0].Name = 'Sales') and (data.Series[1].Name = 'Costs'), 'their names: ' + data.Series[0].Name);
  Check((Length(data.Series[0].V) = 2) and (data.Series[0].V[0] = 10) and (data.Series[0].V[1] = 20), 'the figures, a formula as its value');
  Check((data.Series[1].V[0] = 4) and (data.Series[1].V[1] = 7), 'the other figures');
  Check((Length(data.Cats) = 2) and (data.Cats[0] = 'Jan') and (data.Cats[1] = 'Feb'), 'the categories');
  b.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
