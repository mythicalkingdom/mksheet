{ SPDX-License-Identifier: GPL-3.0-or-later }
{ mksheet-helper: reads one JSON request per line on standard input, writes one answer per line
  on standard output (see src/uHelper.pas).  Usage: mksheet-helper [file]  (opens the file first). }
program mksheet_helper;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uFormula, uFuncLib, uHelper;
var
  s: THelperSession;
  line: string;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  s := THelperSession.Create;
  try
    if ParamCount >= 1 then
    begin
      line := s.Handle('{"method":"open","params":{"path":' + '"' + StringReplace(StringReplace(ParamStr(1), '\', '\\', [rfReplaceAll]), '"', '\"', [rfReplaceAll]) + '"}}');
      if Pos('"ok" : true', line) = 0 then begin WriteLn(StdErr, line); Halt(1); end;
    end;
    while not EOF do
    begin
      ReadLn(line);
      if Trim(line) = '' then continue;
      WriteLn(StringReplace(StringReplace(s.Handle(line), #10, ' ', [rfReplaceAll]), #13, '', [rfReplaceAll]));
      Flush(Output);
    end;
  finally
    s.Free;
  end;
end.
