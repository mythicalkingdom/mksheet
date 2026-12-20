{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Timings of the engine at large sizes (make bench).  Not a test: it only measures and prints.
  usage: bench [cells]     (default 200000) }
program bench;
{$mode objfpc}{$H+}

uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uFuncLib;

var
  T0: QWord;
  N: Integer;

procedure Start;
begin
  T0 := GetTickCount64;
end;

procedure Done(const what: string);
begin
  WriteLn(Format('%-58s %8d ms   heap %6d MB', [what, GetTickCount64 - T0, GetFPCHeapStatus.CurrHeapUsed div 1048576]));
end;

var
  sh: TSheet;
  calc: TCalc;
  i, r, c, rows, cols: Integer;
  cell: TCell;
  d: Double;
begin
  N := 200000;
  if ParamCount >= 1 then N := StrToInt(ParamStr(1));
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  WriteLn('cells: ', N, '   sheet limits ', MaxCol, ' x ', MaxRow);
  cols := 20;
  rows := N div cols;

  sh := TSheet.Create;
  calc := TCalc.Create(sh);
  sh.RecalcManual := True;

  Start;
  for r := 1 to rows do
    for c := 1 to cols do sh.Put(r, c, IntToStr(r * c));
  Done('put numbers');

  Start;
  for r := 1 to rows do sh.Put(r, cols + 1, '+A' + IntToStr(r) + '*2+B' + IntToStr(r));
  Done('put formulas (' + IntToStr(rows) + ', typed)');

  Start;
  calc.Recalc;
  Done('recalculate all (independent formulas)');

  Start;
  sh.Put(1, 1, '5');
  calc.Recalc;
  Done('change one cell, recalculate everything');
  Start;
  sh.Put(1, 1, '6');
  calc.RecalcChanged;
  Done('change one cell, recalculate what depends on it');

  Start;
  sh.Put(rows + 1, 1, '@SUM(A1..A' + IntToStr(rows) + ')');
  calc.Recalc;
  Done('one @SUM over ' + IntToStr(rows) + ' cells + recalculate');

  Start;
  for i := 1 to 200 do
  begin
    sh.Put(1, 1, IntToStr(i));
    calc.RecalcChanged;
  end;
  Done('200 edits of A1 with an @SUM over the column, each recalculated');
  Start;
  for i := 1 to 20 do calc.Recalc;
  Done('20 full recalculations of all the formulas');

  { chains of dependent cells: how deep can the evaluation go }
  for i := 1 to 4 do
  begin
    case i of 1: r := 10000; 2: r := 50000; 3: r := 100000; else r := 400000; end;
    sh.Free;
    calc.Free;
    sh := TSheet.Create;
    calc := TCalc.Create(sh);
    sh.RecalcManual := True;
    sh.Put(1, 1, '1');
    for c := 2 to r do sh.Put(c, 1, '+A' + IntToStr(c - 1) + '+1');
    Start;
    calc.Recalc;
    cell := sh.Find(r, 1);
    if (cell <> nil) and (cell.Val.Kind = vkNum) then d := cell.Val.Num else d := -1;
    Done('chain of ' + IntToStr(r) + ' cells, last value ' + FloatToStr(d));
  end;

  { a chain: each cell depends on the one above }
  sh.Free;
  calc.Free;
  sh := TSheet.Create;
  calc := TCalc.Create(sh);
  sh.RecalcManual := True;
  Start;
  sh.Put(1, 1, '1');
  for r := 2 to rows div 4 do sh.Put(r, 1, '+A' + IntToStr(r - 1) + '+1');
  Done('put a chain of ' + IntToStr(rows div 4) + ' dependent formulas');
  Start;
  calc.Recalc;
  cell := sh.Find(rows div 4, 1);
  if (cell <> nil) and (cell.Val.Kind = vkNum) then d := cell.Val.Num else d := -1;
  Done('recalculate the chain (last value ' + FloatToStr(d) + ')');

  { far corners }
  sh.Free;
  calc.Free;
  sh := TSheet.Create;
  calc := TCalc.Create(sh);
  Start;
  sh.Put(HardMaxRow, HardMaxCol, '42');
  sh.Put(HardMaxRow, 1, '+XFD1048576+1');
  sh.Put(1, HardMaxCol, '7');
  calc.Recalc;
  Done('cells at the far corner (XFD1048576)');
  sh.Free;
  calc.Free;
end.
