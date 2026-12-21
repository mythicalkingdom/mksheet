{ SPDX-License-Identifier: GPL-3.0-or-later }
program funcinfo_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, uFormula, uFuncLib, uFuncInfo;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

var
  i, k: Integer;
  info: TFuncInfo;
  names, cats: TStringList;
  found: Boolean;
begin
  names := TStringList.Create;
  cats := TStringList.Create;
  FuncCategories(cats);
  { every function that has an OpenFormula name has an entry that fits it }
  for i := 0 to FuncCount - 1 do
    if FuncOFName(i) <> '' then
    begin
      found := FindFuncInfo(FuncOFName(i), info);
      Check(found, 'an entry for ' + FuncOFName(i));
      if found then
      begin
        FuncArgNames(info, names);
        if FuncMaxArgs(i) > 100 then
          Check(names.Count >= FuncMinArgs(i), FuncOFName(i) + ': names for the arguments it must have')
        else
          Check((names.Count >= FuncMinArgs(i)) and (names.Count = FuncMaxArgs(i)), FuncOFName(i) + ': one name for each of its ' + IntToStr(FuncMaxArgs(i)) + ' arguments, not ' + IntToStr(names.Count));
        Check(cats.IndexOf(info.Category) >= 0, FuncOFName(i) + ': a known category');
        Check(info.Text <> '', FuncOFName(i) + ': a description');
      end;
    end;
  { and no entry for something that does not exist }
  for k := 0 to FuncInfoCount - 1 do
  begin
    info := FuncInfoAt(k);
    found := False;
    for i := 0 to FuncCount - 1 do if FuncOFName(i) = info.Name then found := True;
    Check(found, 'the function of the entry ' + info.Name + ' exists');
  end;
  FindFuncInfo('vlookup', info);
  i := FindOFFunc('VLOOKUP');
  Check(FuncSyntax(info, FuncMinArgs(FindOFFunc('VLOOKUP')), FuncMaxArgs(FindOFFunc('VLOOKUP'))) = 'VLOOKUP(search; range; column; [sorted])', 'syntax with an optional argument: ' + FuncSyntax(info, 3, 4));
  FindFuncInfo('SUM', info);
  Check(FuncSyntax(info, 1, 255) = 'SUM(number1; [number2]; ...)', 'syntax of a list function: ' + FuncSyntax(info, 1, 255));
  FindFuncInfo('PI', info);
  Check(FuncSyntax(info, 0, 0) = 'PI()', 'no arguments');
  names.Free;
  cats.Free;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
