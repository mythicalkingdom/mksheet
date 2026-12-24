{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Consolidating blocks from several sheets. }
program consolidate_test;
{$mode objfpc}{$H+}

uses SysUtils, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uConsolidate, uLimits;

var
  Fails, Total: Integer;
  b: TWorkbook;
  one, two: TSheet;
  areas: array[0..7] of TConsArea;
  n: Integer;
  g: TConsGrid;

procedure Check(c: Boolean; const what: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', what); end;
end;

procedure Put(s: TSheet; r, c: Integer; const v: string);
begin
  s.Put(r, c, v);
end;

function Line(i: Integer): string;
var
  j: Integer;
begin
  Result := '';
  if i > High(g) then exit('(none)');
  for j := 0 to High(g[i]) do Result := Result + g[i, j] + '|';
end;

var
  c: TCalc;
  cut: array of TConsArea;

function Run_(const refs: string; func: TConsFunc; top, left: Boolean): string;
var
  i: Integer;
begin
  Result := ParseAreas(b, one, refs, areas, n);
  if Result <> '' then exit;
  SetLength(cut, n);
  for i := 0 to n - 1 do cut[i] := areas[i];
  Result := Consolidate(cut, func, top, left, g);
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow;
  FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  one := b.Add('North');
  two := b.Add('South End');
  Put(one, 1, 2, '''Jan'); Put(one, 1, 3, '''Feb');
  Put(one, 2, 1, '''Apples'); Put(one, 2, 2, '10'); Put(one, 2, 3, '20');
  Put(one, 3, 1, '''Pears'); Put(one, 3, 2, '5');
  Put(two, 1, 2, '''Feb'); Put(two, 1, 3, '''Jan');
  Put(two, 2, 1, '''pears'); Put(two, 2, 2, '7'); Put(two, 2, 3, '1');
  Put(two, 3, 1, '''Figs'); Put(two, 3, 2, '3'); Put(two, 3, 3, '=1+1');
  c := TCalc.CreateBook(b);
  c.Recalc;

  Check(Run_('A1:C3; ''South End''!$A$1:$C$3', coSum, True, True) = '', 'runs');
  Check(Line(0) = '|''Jan|''Feb|', 'heads ' + Line(0));
  Check(Line(1) = '''Apples|10|20|', 'apples ' + Line(1));
  Check(Line(2) = '''Pears|6|7|', 'pears, matched without capitals ' + Line(2));
  Check(Line(3) = '''Figs|2|3|', 'figs, with a formula ' + Line(3));
  Check((Run_('B2:C3' + #10 + '''South End''!B2:C3', coMax, False, False) = '') and (Line(0) = '10|20|') and (Line(1) = '5|2|'),
    'by position ' + Line(0) + Line(1));
  Check((Run_('A1:C3;''South End''!A1:C3', coAverage, True, True) = '') and (Line(2) = '''Pears|3|7|'), 'average ' + Line(2));
  Check((Run_('A1:Z500', coCount, True, True) = '') and (Line(2) = '''Pears|1||'), 'a large block is cut to what is used ' + Line(2));
  Check(Run_('Nowhere!A1:B2', coSum, False, False) = 'There is no sheet called Nowhere.', 'no such sheet');
  Check(Run_('', coSum, False, False) <> '', 'nothing given');

  c.Free;
  b.Free;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
