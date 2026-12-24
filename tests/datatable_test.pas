program datatable_test;
{ Data tables: worked out when inputs change, and kept in .xlsx. }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uXlsx, uLimits;
var
  b: TWorkbook; s: TSheet; calc: TCalc; d: TDataTable; left: TStringList; fails, checks: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(checks);
  if not ok then begin Inc(fails); WriteLn('FAIL: ', what); end;
end;

function N(sh: TSheet; r, c: Integer): string;
var x: TCell;
begin
  x := sh.Find(r, c);
  if x = nil then Result := '' else if x.Formula <> nil then Result := FloatToStr(x.Val.Num) else Result := x.Raw;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  fails := 0; checks := 0;
  b := TWorkbook.Create;
  s := b.Add('x');
  s.Put(1, 1, '2'); s.Put(2, 1, '5'); s.Put(3, 1, '=A1*10+A2');
  { two ways: along the top into A1, down the left into A2 }
  s.Put(5, 1, '=A3'); s.Put(5, 2, '1'); s.Put(5, 3, '3'); s.Put(6, 1, '100'); s.Put(7, 1, '200');
  d := Default(TDataTable); d.R1 := 6; d.C1 := 2; d.R2 := 7; d.C2 := 3; d.TwoD := True; d.In1R := 1; d.In1C := 1; d.In2R := 2; d.In2C := 1;
  s.Layout.AddData(d);
  { values down the left, two formulas along the top }
  s.Put(9, 2, '=A3'); s.Put(9, 3, '=A3*2'); s.Put(10, 1, '7'); s.Put(11, 1, '8');
  d := Default(TDataTable); d.R1 := 10; d.C1 := 2; d.R2 := 11; d.C2 := 3; d.In1R := 1; d.In1C := 1;
  s.Layout.AddData(d);
  { values along the top, formula down the left }
  s.Put(12, 2, '4'); s.Put(12, 3, '6'); s.Put(13, 1, '=A3+1');
  d := Default(TDataTable); d.R1 := 13; d.C1 := 2; d.R2 := 13; d.C2 := 3; d.ByRow := True; d.In1R := 2; d.In1C := 1;
  s.Layout.AddData(d);
  calc := TCalc.CreateBook(b); calc.Recalc;
  Check(N(s, 6, 2) + ' ' + N(s, 7, 3) = '110 230', 'two inputs: ' + N(s, 6, 2) + ' ' + N(s, 7, 3));
  Check(N(s, 10, 2) + ' ' + N(s, 11, 3) = '75 170', 'down the left: ' + N(s, 10, 2) + ' ' + N(s, 11, 3));
  Check(N(s, 13, 2) + ' ' + N(s, 13, 3) = '25 27', 'along the top: ' + N(s, 13, 2) + ' ' + N(s, 13, 3));
  Check(N(s, 1, 1) + ' ' + N(s, 2, 1) = '2 5', 'the inputs are as they were');
  s.Put(2, 1, '1'); calc.SheetChanged;
  Check(N(s, 10, 2) = '71', 'worked out again when another input changes: ' + N(s, 10, 2));
  SaveXlsx(b, GetTempDir + 'mks-data.xlsx');
  calc.Free; b.Free;
  b := TWorkbook.Create; b.Add('x'); left := TStringList.Create;
  LoadXlsx(b, GetTempDir + 'mks-data.xlsx', left);
  Check((Length(b[0].Layout.DataList) = 3) and (left.Count = 0), 'the tables come back from the file');
  b[0].Put(2, 1, '2');
  calc := TCalc.CreateBook(b); calc.Recalc;
  Check(N(b[0], 10, 2) = '72', 'and still work: ' + N(b[0], 10, 2));
  b[0].Layout.InsertLines(True, 1, 2);
  Check((Length(b[0].Layout.DataList) = 3) and (b[0].Layout.DataList[0].R1 = 8) and (b[0].Layout.DataList[0].In1R = 3), 'they move with inserted rows');
  DeleteFile(GetTempDir + 'mks-data.xlsx');
  WriteLn(checks - fails, '/', checks, ' checks passed');
  if fails > 0 then Halt(1);
end.
