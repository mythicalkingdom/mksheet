{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Which cells a formula reads and which read a cell. }
program trace_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uTrace, uLimits;

var
  Fails, Total: Integer;
  b: TWorkbook;
  one, two: TSheet;

function Text(const a: TTracedAreas): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to High(a) do
    Result := Result + Format('%d:%d,%d-%d,%d ', [b.IndexOf(a[i].Sheet) + 1, a[i].R1, a[i].C1, a[i].R2, a[i].C2]);
  Result := Trim(Result);
end;

procedure Same(const got, want, what: string);
begin
  Inc(Total);
  if got <> want then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what, ': "', got, '" not "', want, '"');
  end;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  one := b.Add('One');
  two := b.Add('Two');
  one.Put(1, 1, '1');
  one.Put(2, 1, '2');
  one.Put(1, 2, '=SUM(A1:A2)+A1');
  one.Put(1, 3, '=B1*2+A1');
  two.Put(1, 1, '=One.A2+1');
  Same(Text(TracePrecedents(b, one, 1, 2)), '1:1,1-2,1 1:1,1-1,1', 'what B1 reads');
  Same(Text(TracePrecedents(b, two, 1, 1)), '1:2,1-2,1', 'what another sheet reads');
  Same(Text(TracePrecedents(b, one, 1, 1)), '', 'a value reads nothing');
  Same(Text(TraceDependents(b, one, 1, 1)), '1:1,2-1,2 1:1,3-1,3', 'who reads A1');
  Same(Text(TraceDependents(b, one, 2, 1)), '1:1,2-1,2 2:1,1-1,1', 'who reads A2');
  Same(Text(TraceDependents(b, one, 5, 5)), '', 'nobody');
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
