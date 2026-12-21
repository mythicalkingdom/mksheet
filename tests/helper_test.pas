{ SPDX-License-Identifier: GPL-3.0-or-later }
program helper_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, fpjson, jsonparser, uLimits, uFormula, uFuncLib, uHelper;

var
  Fails, Total: Integer;
  s: THelperSession;
  dir: string;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

function Ask(const req: string): TJSONObject;
begin
  Result := GetJSON(s.Handle(req)) as TJSONObject;
end;

function Ok(const req: string; out ans: TJSONObject): Boolean;
begin
  ans := Ask(req);
  Result := ans.Get('ok', False);
  if not Result then WriteLn('  error: ', ans.Get('error', ''), ' for ', req);
end;

var
  a: TJSONObject;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  dir := GetTempDir + 'mksheet-helper' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(dir);
  s := THelperSession.Create;
  Check(Ok('{"id":1,"method":"set","params":{"cell":"A1","text":"5"}}', a) and (a.Get('id', 0) = 1), 'set a number');
  a.Free;
  Ok('{"method":"set","params":{"cell":"A2","text":"7"}}', a); a.Free;
  Check(Ok('{"method":"set","params":{"cell":"A3","text":"=A1*A2"}}', a), 'set a formula');
  Check(a.Objects['result'].Get('value', 0.0) = 35, 'the formula is calculated');
  a.Free;
  Ok('{"method":"set","params":{"cell":"A1","text":"6"}}', a); a.Free;
  Ok('{"method":"get","params":{"cell":"A3"}}', a);
  Check(a.Objects['result'].Get('value', 0.0) = 42, 'dependents follow');
  Check(a.Objects['result'].Get('text', '') = '=A1*A2', 'formula text');
  a.Free;
  Ok('{"method":"set","params":{"cell":"B1","text":"12%"}}', a);
  Check(a.Objects['result'].Get('shown', '') = '12%', 'percent shown');
  a.Free;
  Ok('{"method":"set","params":{"cell":"B2","text":"hello"}}', a);
  Check(a.Objects['result'].Get('value', '') = 'hello', 'text');
  a.Free;
  Ok('{"method":"set_range","params":{"cell":"D1","values":[[1,2,"x"],[3,null,true]]}}', a);
  Check(a.Objects['result'].Get('cells', 0) = 6, 'set_range');
  a.Free;
  Ok('{"method":"range","params":{"range":"D1:F2"}}', a);
  Check((a.Objects['result'].Arrays['values'].Arrays[0].Items[1].AsFloat = 2) and
        (a.Objects['result'].Arrays['values'].Arrays[0].Items[2].AsString = 'x') and
        (a.Objects['result'].Arrays['values'].Arrays[1].Items[1].JSONType = jtNull) and
        (a.Objects['result'].Arrays['values'].Arrays[1].Items[2].JSONType = jtBoolean), 'range values');
  a.Free;
  Ok('{"method":"add_sheet","params":{"name":"Data"}}', a); a.Free;
  Ok('{"method":"set","params":{"sheet":"Data","cell":"A1","text":"=Sheet1.A3+1"}}', a);
  Check(a.Objects['result'].Get('value', 0.0) = 43, 'across sheets');
  a.Free;
  Ok('{"method":"sheets"}', a);
  Check((a.Objects['result'].Arrays['sheets'].Count = 2) and (a.Objects['result'].Arrays['sheets'].Items[1].AsString = 'Data'), 'sheets');
  a.Free;
  Ok('{"method":"csv","params":{"range":"A1:B3","shown":true}}', a);
  Check(a.Objects['result'].Get('csv', '') = '6,12%'#10'7,hello'#10'42,'#10, 'csv: ' + a.Objects['result'].Get('csv', ''));
  a.Free;
  Check(Ok('{"method":"save","params":{"path":"' + dir + 'h.ods"}}', a), 'save ods'); a.Free;
  Check(Ok('{"method":"save","params":{"path":"' + dir + 'h.xlsx"}}', a), 'save xlsx'); a.Free;
  Ok('{"method":"new"}', a); a.Free;
  Ok('{"method":"get","params":{"cell":"A3"}}', a);
  Check(a.Objects['result'].Get('text', 'x') = '', 'new is empty');
  a.Free;
  Check(Ok('{"method":"open","params":{"path":"' + dir + 'h.ods"}}', a), 'open ods'); a.Free;
  Ok('{"method":"get","params":{"sheet":"Data","cell":"A1"}}', a);
  Check(a.Objects['result'].Get('value', 0.0) = 43, 'ods round trip');
  a.Free;
  Check(Ok('{"method":"open","params":{"path":"' + dir + 'h.xlsx"}}', a), 'open xlsx'); a.Free;
  Ok('{"method":"get","params":{"cell":"A3"}}', a);
  Check(a.Objects['result'].Get('value', 0.0) = 42, 'xlsx round trip');
  a.Free;
  a := Ask('{"id":"q","method":"get","params":{"cell":"ZZZZZZ0"}}');
  Check((not a.Get('ok', True)) and (a.Get('id', '') = 'q'), 'a bad address is an error with the id');
  a.Free;
  a := Ask('{"method":"nonsense"}');
  Check(not a.Get('ok', True), 'unknown method');
  a.Free;
  a := Ask('not json');
  Check(not a.Get('ok', True), 'not json');
  a.Free;
  a := Ask('{"method":"get","params":{"sheet":"None","cell":"A1"}}');
  Check(not a.Get('ok', True), 'no such sheet');
  a.Free;
  s.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
