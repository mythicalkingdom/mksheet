program json_test;
{ a range written as JSON }
{$mode objfpc}{$H+}
uses cwstring, SysUtils, fpjson, jsonparser, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin,
  uFuncLib, uLimits, uJsonExport;
var
  b: TWorkbook;
  s: TSheet;
  c: TCalc;
  Total, Fails, n: Integer;

procedure Check(const what, got, want: string);
begin
  Inc(Total);
  if got <> want then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what, ': got ', got, ' want ', want);
  end;
end;

procedure Fmt(r, col: Integer; const code: string);
var
  st: TCellStyle;
begin
  st := s.Layout.Styles.Get(0);
  st.NumFmt := code;
  s.Layout.SetStyleIndex(r, col, s.Layout.Styles.Intern(st));
end;

var
  j: string;
  d: TJSONData;
begin
  FormulaDialect := fdOpen; MaxCol := HardMaxCol; MaxRow := HardMaxRow;
  b := TWorkbook.Create;
  s := b.Add('S');
  s.Put(1, 1, 'Name'); s.Put(1, 2, 'Qty'); s.Put(1, 3, 'When'); s.Put(1, 4, 'Name');
  s.Put(2, 1, 'say "a\b"'); s.Put(2, 2, '=2*3'); s.Put(2, 3, '46381'); Fmt(2, 3, 'm/d/yyyy'); s.Put(2, 4, '=1>0');
  s.Put(4, 1, 'Ąč'); s.Put(4, 2, '=1/0'); s.Put(4, 3, '0.5625'); Fmt(4, 3, 'h:mm'); s.Put(4, 4, '0.1');
  c := TCalc.CreateBook(b); c.Recalc;
  Check('headings found', BoolToStr(HasHeadings(s, 1, 1, 4, 4), 'y', 'n'), 'y');
  Check('numbers are not headings', BoolToStr(HasHeadings(s, 2, 1, 4, 4), 'y', 'n'), 'n');
  j := RangeToJson(s, 1, 1, 4, 4, True, n);
  Check('with headings', j,
    '['#10'  {"Name": "say \"a\\b\"", "Qty": 6, "When": "2026-12-25", "Name_2": true},'#10 +
    '  {"Name": "Ąč", "Qty": null, "When": "13:30:00", "Name_2": 0.1}'#10']'#10);
  Check('empty rows are left out', IntToStr(n), '2');
  d := GetJSON(j);                              { fails loudly if it is not JSON }
  Check('it parses', IntToStr(d.Count), '2');
  d.Free;
  j := RangeToJson(s, 4, 3, 4, 5, False, n);
  Check('column letters', j, '['#10'  {"C": "13:30:00", "D": 0.1, "E": null}'#10']'#10);
  Check('nothing', RangeToJson(s, 10, 1, 12, 2, False, n), '[]'#10);
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
