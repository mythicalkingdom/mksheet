{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Arrays written in formulas, {1,2;3,4}: what they give and that both file kinds keep their shape. }
program arrayconst_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits,
  uXlsx, uOds;

var
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  c: TCalc;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(Total);
  if not ok then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

function Shown(sh: TSheet; r: Integer): string;
var
  cell: TCell;
begin
  cell := sh.Find(r, 5);
  if (cell = nil) or (cell.Formula = nil) then exit('not read');
  if cell.Val.Kind = vkStr then exit(cell.Val.Str);
  if cell.Val.Kind = vkNum then exit(FloatToStr(cell.Val.Num));
  Result := 'error';
end;

const
  F: array[1..15] of string = ('=SUM({1,2,3})', '=SUM(LARGE(A1:A3;{1,2}))', '=SUM(COUNTIF(B1:B3;{"a","b"}))',
    '=VLOOKUP(2;{1,"one";2,"two"};2;0)', '=INDEX({5,6,7};2)', '=MATCH("c";{"a","b","c"};0)', '=SUM(A1*{1,2})',
    '=OR(B1={"x","a"})', '=SUMPRODUCT({1,2,3};{4,5,6})', '={7,8}', '=LARGE({5,9,2};2)', '=ROWS({1,2;3,4;5,6})',
    '=SUM(-1.5;{-2,TRUE})', '=INDEX({1,2;3,4};2;1)', '=SUM(VLOOKUP("a";B1:C3;{2,2};0))');
  Want: array[1..15] of string = ('6', '50', '3', 'two', '6', '3', '30', '1', '32', '7', '5', '3', '-2.5', '3', '10');

var
  i, pass: Integer;
  d: TWorkbook;
  calc2: TCalc;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  DefaultFormatSettings.DecimalSeparator := '.';
  b := TWorkbook.Create;
  s := b.Add('x');
  c := TCalc.CreateBook(b);
  s.Put(1, 1, '10'); s.Put(2, 1, '30'); s.Put(3, 1, '20');
  s.Put(1, 2, '''a'); s.Put(2, 2, '''b'); s.Put(3, 2, '''a'); s.Put(1, 3, '5');
  for i := 1 to High(F) do s.Put(i, 5, F[i]);
  c.Recalc;
  for i := 1 to High(F) do Check(Shown(s, i) = Want[i], F[i] + ' gave ' + Shown(s, i) + ' not ' + Want[i]);

  SaveXlsx(b, 'arrayconst.xlsx');
  SaveOds(b, 'arrayconst.ods');
  for pass := 1 to 2 do
  begin
    d := TWorkbook.Create;
    d.Add('x');
    if pass = 1 then LoadXlsx(d, 'arrayconst.xlsx') else LoadOds(d, 'arrayconst.ods');
    calc2 := TCalc.CreateBook(d);
    calc2.Recalc;
    for i := 1 to High(F) do
      Check((Shown(d[0], i) = Want[i]) and (d[0].Find(i, 5).Raw = s.Find(i, 5).Raw),
        Format('pass %d, %s came back as %s giving %s', [pass, F[i], d[0].Find(i, 5).Raw, Shown(d[0], i)]));
    calc2.Free;
    d.Free;
  end;
  DeleteFile('arrayconst.xlsx');
  DeleteFile('arrayconst.ods');
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
