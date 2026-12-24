{ SPDX-License-Identifier: GPL-3.0-or-later }
program numfmt_test;
{$mode objfpc}{$H+}
uses SysUtils, uNumFmt;
var
  Fails, Total: Integer;

procedure T(v: Double; const code, want: string);
var
  col, got: string;
begin
  Inc(Total);
  got := FormatByCode(v, code, col);
  if got <> want then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', FloatToStr(v), ' as ', code, ' -> [', got, '] wanted [', want, ']');
  end;
end;

begin
  T(1234.5, 'General', '1234.5');
  T(0.1, 'General', '0.1');
  T(1234.5678, '0.00', '1234.57');
  T(2.675, '0.00', '2.68');
  T(0.5, '0.00', '0.50');
  T(-1234.5, '#,##0.00', '-1,234.50');
  T(1234567, '#,##0', '1,234,567');
  T(0, '#,##0', '0');
  T(0.456, '0%', '46%');
  T(0.456, '0.0%', '45.6%');
  T(7, '000', '007');
  T(7.5, '0.#', '7.5');
  T(7, '0.#', '7.');
  T(7, '0.0#', '7.0');
  T(1234.5, '"Total: "0.0', 'Total: 1234.5');
  T(1234.5, '$#,##0.00', '$1,234.50');
  T(1234.5, '[$EUR-407] #,##0.00', 'EUR 1,234.50');
  T(12345.678, '0.00E+00', '1.23E+04');
  T(0.00012, '0.0E+00', '1.2E-04');
  T(1234567, '#,##0,', '1,235');
  T(1234567, '0.0,,"M"', '1.2M');
  T(-5, '0;(0)', '(5)');
  T(0, '0;(0);"zero"', 'zero');
  T(-5, '0.0;[Red]-0.0', '-5.0');
  T(36526, 'yyyy-mm-dd', '2000-01-01');
  T(36526, 'dd/mm/yy', '01/01/00');
  T(36526, 'd mmm yyyy', '1 Jan 2000');
  T(36526, 'dddd, mmmm d, yyyy', 'Saturday, January 1, 2000');
  T(36526.75, 'hh:mm:ss', '18:00:00');
  T(36526.75, 'h:mm AM/PM', '6:00 PM');
  T(36526.5, 'yyyy-mm-dd hh:mm', '2000-01-01 12:00');
  T(0.25, 'h:mm', '6:00');
  T(0.999999, 'hh:mm:ss', '00:00:00');
  T(5, '@', '5');
  { as Excel shows these }
  T(1234567.891, '# ?/?', '1234567 8/9');
  T(45678.7654321, '# ?/?', '45678 3/4');
  T(1234567.891, '# ??/??', '1234567 49/55');
  T(-1234.5, '# ??/??', '-1234  1/2 ');
  T(1.25, '?/8', '10/8');
  T(1234567.891, '00-000', '1234-568');
  T(-1234.5, '(000) 000-0000', '-(000) 000-1235');
  T(-1234.5, '##0.0E+0', '-1.2E+3');
  T(1234567.891, '##0.0E+0', '1.2E+6');
  T(-0.000012345, '#.##', '.');
  T(1.25, '[h]:mm', '30:00');
  T(1.25, '[m]:ss', '1800:00');
  T(45678.7654321, 'mm:ss.0', '22:13.3');
  T(45678.7654321, 'hh:mm:ss.000', '18:22:13.333');
  T(0.5, 'h:mm a/p', '12:00 p');
  T(0.5, 'h:mm A/P', '12:00 P');
  T(0, 'yyyy-mm-dd', '1900-01-00');
  T(1.25, 'dddd d mmm', 'Sunday 1 Jan');
  T(60, 'd mmm yyyy', '29 Feb 1900');
  T(11, '[<10]#" Wow"', '11');
  T(-7, '[<10]0" low";0" high"', '-7 low');
  T(100, '[<10]0" low";0" high"', '100 high');
  T(1.25, '[>=100]"big";[<0]"neg";0.0', '1.3');
  T(-1234.5, '[<0]0;0', '1235');
  T(-1234.5, '[<=0]0.0;0.0', '-1234.5');
  T(-50, '[>0]0;0', '50');
  Inc(Total);
  if FormatTextByCode('abc', '@" units"') <> 'abc units' then begin Inc(Fails); WriteLn('FAIL: text section'); end;
  Inc(Total);
  if not IsDateCode('yyyy-mm-dd') or IsDateCode('0.00') then begin Inc(Fails); WriteLn('FAIL: IsDateCode'); end;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
