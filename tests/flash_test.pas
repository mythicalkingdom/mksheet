{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Filling a column by example. }
program flash_test;
{$mode objfpc}{$H+}

uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, uFlash;

var
  Fails, Total: Integer;

{ lines are "source|source=example" or "source|source=" }
procedure Gives(const lines: array of string; const want, what: string);
var
  rows: array of TFlashRow;
  given: array of string;
  results: TFlashRow;
  i, p: Integer;
  got: string;
  list: TStringList;
begin
  SetLength(rows, Length(lines));
  SetLength(given, Length(lines));
  list := TStringList.Create;
  list.StrictDelimiter := True;
  list.Delimiter := '|';
  list.QuoteChar := #0;
  for i := 0 to High(lines) do
  begin
    p := Pos('=', lines[i]);
    list.DelimitedText := Copy(lines[i], 1, p - 1);
    SetLength(rows[i], list.Count);
    for p := 0 to list.Count - 1 do rows[i][p] := list[p];
    given[i] := Copy(lines[i], Pos('=', lines[i]) + 1, MaxInt);
  end;
  list.Free;
  got := '';
  if FlashFill(rows, given, results) then
    for i := 0 to High(results) do
      if results[i] <> '' then got := got + results[i] + ';';
  Inc(Total);
  if got <> want then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what, ': "', got, '" not "', want, '"');
  end;
end;

begin
  Gives(['John Smith=John', 'Mary Jones=', 'Al Green='], 'Mary;Al;', 'first name');
  Gives(['John Smith=Smith', 'Mary Ann Jones=', 'Al Green='], 'Jones;Green;', 'last name');
  Gives(['John|Smith=Smith, John', 'Mary|Jones='], 'Jones, Mary;', 'two columns joined');
  Gives(['John Smith=J. Smith', 'Mary Jones='], 'M. Jones;', 'an initial');
  Gives(['john smith=John Smith', 'MARY JONES=', 'al green='], 'Mary Jones;Al Green;', 'proper case');
  Gives(['John|Smith=jsmith@example.com', 'Mary|Jones='], 'mjones@example.com;', 'an address');
  Gives(['(555) 123-4567=555', '(212) 987-6543='], '212;', 'digits');
  Gives(['5551234567=555-123-4567', '2129876543='], '212-987-6543;', 'digits split');
  Gives(['AB-1234=1234', 'CD-99=', 'E-5='], '99;5;', 'the number of a code');
  Gives(['abc|=x', 'def|='], '', 'nothing to learn');
  Gives(['Ann Lee=AL', 'Bob Ray='], 'BR;', 'initials');
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
