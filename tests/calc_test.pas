{ SPDX-License-Identifier: GPL-3.0-or-later }
{ The calculator by dependencies: what a change affects, the order, circles, names, undo, large chains. }
program calc_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uFuncLib;

var
  Fails, Total: Integer;

procedure Check(cond: Boolean; const what: string);
begin
  Inc(Total);
  if not cond then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

function Num(sh: TSheet; r, c: Integer): Double;
var
  cell: TCell;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Val.Kind <> vkNum) then exit(-999999);
  Result := cell.Val.Num;
end;

function ValOf(sh: TSheet; r, c: Integer): Double;      { a number cell or the value of a formula }
var
  cell: TCell;
  d: Double;
begin
  cell := sh.Find(r, c);
  if cell = nil then exit(-999999);
  if cell.Formula <> nil then exit(Num(sh, r, c));
  if IsNumberLiteral(cell.Raw, d) then exit(d);
  Result := -999999;
end;

var
  sh: TSheet;
  calc: TCalc;
  i, n: Integer;
  cell: TCell;

procedure Fresh;
begin
  if calc <> nil then calc.Free;
  if sh <> nil then sh.Free;
  sh := TSheet.Create;
  calc := TCalc.Create(sh);
  sh.RecalcManual := True;
end;

begin
  sh := nil;
  calc := nil;

  { a change reaches what depends on it, however far }
  Fresh;
  sh.Put(1, 1, '1');
  sh.Put(1, 2, '+A1*2');
  sh.Put(1, 3, '+B1+10');
  sh.Put(1, 4, '@SUM(A1..C1)');
  calc.Recalc;
  Check(Num(sh, 1, 4) = 1 + 2 + 12, 'first calculation');
  sh.Put(1, 1, '5');
  calc.RecalcChanged;
  Check(Num(sh, 1, 2) = 10, 'a dependent follows');
  Check(Num(sh, 1, 3) = 20, 'and the one after it');
  Check(Num(sh, 1, 4) = 5 + 10 + 20, 'and a range over all of them');

  { a cell that was empty gets a value; one that had a value is removed }
  sh.Put(1, 5, '+E2+1');
  calc.RecalcChanged;
  Check(Num(sh, 1, 5) = 1, 'an empty cell counts as zero');
  sh.Put(2, 5, '41');
  calc.RecalcChanged;
  Check(Num(sh, 1, 5) = 42, 'it is calculated again when the cell gets a value');
  sh.Remove(2, 5);
  calc.RecalcChanged;
  Check(Num(sh, 1, 5) = 1, 'and when it is removed');

  { only what is affected is calculated }
  sh.Put(3, 1, '7');
  sh.Put(3, 2, '+A3*2');
  calc.Recalc;
  sh.Find(3, 2).Val := NumValue(99);                   { a marker: a recalculation of this cell would remove it }
  sh.Put(1, 1, '6');
  calc.RecalcChanged;
  Check(Num(sh, 3, 2) = 99, 'a formula that nothing changed under is left alone');
  Check(Num(sh, 1, 2) = 12, 'while the one that depends on the change is calculated');
  calc.Recalc;
  Check(Num(sh, 3, 2) = 14, 'a full calculation does all');

  { a formula is replaced: its old references are forgotten }
  Fresh;
  sh.Put(1, 1, '1');
  sh.Put(1, 2, '2');
  sh.Put(1, 3, '+A1');
  calc.Recalc;
  sh.Put(1, 3, '+B1');
  calc.RecalcChanged;
  Check(Num(sh, 1, 3) = 2, 'the formula now reads B1');
  sh.Put(1, 1, '100');
  calc.RecalcChanged;
  Check(Num(sh, 1, 3) = 2, 'a change of A1 no longer matters');
  sh.Put(1, 2, '3');
  calc.RecalcChanged;
  Check(Num(sh, 1, 3) = 3, 'a change of B1 does');

  { range names }
  Fresh;
  for i := 1 to 3 do sh.Put(i, 1, IntToStr(i));
  sh.SetName('COL', NormRange(1, 1, 3, 1));
  sh.Put(1, 3, '@SUM(COL)');
  calc.Recalc;
  Check(Num(sh, 1, 3) = 6, 'a formula on a range name');
  sh.Put(2, 1, '10');
  calc.RecalcChanged;
  Check(Num(sh, 1, 3) = 14, 'follows a change inside the named range');
  sh.SetName('COL', NormRange(1, 1, 2, 1));
  calc.RecalcChanged;
  Check(Num(sh, 1, 3) = 11, 'and a change of the name');

  { the old order of circles: the value it had before is kept, iterations repeat }
  Fresh;
  sh.Put(1, 1, '+B1+1');
  sh.Put(1, 2, '+A1+1');
  sh.Put(1, 3, '+A1*2');
  calc.Recalc;
  Check(calc.Circular, 'a circle is noticed');
  sh.Iterations := 5;
  calc.Recalc;
  Check(Num(sh, 1, 1) > 5, 'iterations make the values grow');
  sh.Put(1, 1, '3');
  calc.RecalcChanged;
  Check(Num(sh, 1, 2) = 4, 'breaking the circle');
  Check(not calc.Circular, 'the flag goes');
  Check(Num(sh, 1, 3) = 6, 'and what depended on it');
  sh.Put(2, 1, '+A2+1');
  calc.RecalcChanged;
  Check(calc.Circular, 'a cell that refers to itself');

  { undo and redo go through the same change log }
  Fresh;
  sh.Put(1, 1, '2');
  sh.Put(1, 2, '+A1*3');
  calc.Recalc;
  sh.BeginChange;
  sh.Put(1, 1, '10');
  cell := nil;
  Check(sh.Journal <> nil, 'a change group');
  calc.RecalcChanged;
  Check(Num(sh, 1, 2) = 30, 'changed');
  sh.Revert(sh.Journal).Free;
  calc.RecalcChanged;
  Check(Num(sh, 1, 2) = 6, 'reverted');

  { clearing and reloading: everything is calculated again }
  sh.Clear;
  sh.Put(1, 1, '4');
  sh.Put(1, 2, '+A1+1');
  calc.RecalcChanged;
  Check(Num(sh, 1, 2) = 5, 'after Clear');

  { many cells: a column of running totals a million rows long would be too slow for a test: 200,000 }
  MaxRow := HardMaxRow;
  MaxCol := HardMaxCol;
  Fresh;
  n := 200000;
  sh.Put(1, 1, '1');
  for i := 2 to n do sh.Put(i, 1, '+A' + IntToStr(i - 1) + '+1');
  calc.Recalc;
  Check(Num(sh, n, 1) = n, 'a chain of 200000 cells');
  sh.Put(1, 1, '2');
  calc.RecalcChanged;
  Check(Num(sh, n, 1) = n + 1, 'and a change at its start reaches its end');
  { the address limits follow the size }
  Check(IsCellAddress('XFD1048576'), 'the last cell of a large sheet');
  Check(not IsCellAddress('XFE1'), 'one column too many');
  MaxRow := ClassicMaxRow;
  MaxCol := ClassicMaxCol;
  Check(not IsCellAddress('XFD1'), 'not in the classic size');
  Check(IsCellAddress('IV8192') and not IsCellAddress('IW1') and not IsCellAddress('A8193'), 'the classic limits');

  { volatile functions are calculated every time }
  Fresh;
  sh.Put(1, 1, '@RAND');
  sh.Put(1, 2, '+A1*0+1');
  calc.Recalc;
  sh.Find(1, 1).Val := NumValue(-5);
  sh.Put(5, 5, '1');
  calc.RecalcChanged;
  Check(Num(sh, 1, 1) <> -5, '@RAND is new on every calculation');

  calc.Free;
  sh.Free;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
