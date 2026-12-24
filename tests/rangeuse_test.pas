{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Many formulas that use the same ranges: the order they are calculated in, and what is kept of a range between them. }
program rangeuse_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits;

const
  N = 200;

var
  Fails, Total, i: Integer;
  b: TWorkbook;
  s, t: TSheet;
  calc: TCalc;

procedure Same(got, want: Double; const what: string);
begin
  Inc(Total);
  if Abs(got - want) > 1e-9 then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what, ': ', got:0:3, ' not ', want:0:3);
  end;
end;

function V(sh: TSheet; r, c: Integer): Double;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Val.Kind <> vkNum) then Result := -999 else Result := cell.Val.Num;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  s := b.Add('Data');
  t := b.Add('Ask');
  { column A a kind, B a number that is itself a formula, C a key; D1 is what the kinds are made from }
  s.Put(1, 4, '''x');
  for i := 1 to N do
  begin
    s.Put(i, 1, '=IF(MOD(ROW();2)=0;$D$1;"other")');
    s.Put(i, 2, '=' + IntToStr(i) + '*1');
    s.Put(i, 3, '''key' + IntToStr(i));
  end;
  t.Put(1, 1, '=COUNTIFS(Data.A:A;"x";Data.B:B;">0")');
  t.Put(2, 1, '=SUMIFS(Data.B:B;Data.A:A;"X")');
  t.Put(3, 1, '=COUNTIFS(Data.C:C;"KEY7")');
  t.Put(4, 1, '=INDEX(Data.B1:B200;MATCH("key150";Data.C1:C200;0))');
  t.Put(5, 1, '=MATCH(12;Data.B1:B200;0)');
  t.Put(6, 1, '=COUNTIFS(Data.B1:B200;12)');
  t.Put(7, 1, '=SUM(Data.B1:B200)');
  t.Put(8, 1, '=SUM(Data.B1:B200)+A7');
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Same(V(t, 1, 1), N div 2, 'counted');
  Same(V(t, 2, 1), N * (N + 2) / 4, 'summed, the text in any case');
  Same(V(t, 3, 1), 1, 'a text once');
  Same(V(t, 4, 1), 150, 'looked up');
  Same(V(t, 5, 1), 12, 'a number looked up');
  Same(V(t, 6, 1), 1, 'a number counted');
  Same(V(t, 8, 1), N * (N + 1), 'a formula after one that shares its range');
  { a change that reaches the ranges through other formulas: nothing kept from before may be used }
  s.Put(1, 4, '''y');
  calc.RecalcChanged;
  Same(V(t, 1, 1), 0, 'the kinds changed');
  Same(V(t, 2, 1), 0, 'and the sum');
  s.Put(150, 2, '=1000');
  s.Put(3, 3, '''key7');
  s.Put(12, 2, '=13');
  calc.RecalcChanged;
  Same(V(t, 3, 1), 2, 'a second key7');
  Same(V(t, 4, 1), 1000, 'the looked up value changed');
  Same(V(t, 5, 1), -999, 'the number is gone');
  Same(V(t, 6, 1), 0, 'and not counted');
  Same(V(t, 7, 1), N * (N + 1) / 2 + 850 + 1, 'the total follows');
  calc.Free;
  b.Free;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
