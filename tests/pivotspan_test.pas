program pivotspan_test;
{ Pivot tables grouped by spans of days and ranges of numbers, and kept in .xlsx and .ods. }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uXlsx, uOds, uPivot, uDates, uLimits;
var
  st: TCellStyle;
  b: TWorkbook; s: TSheet; d: TPivotDef; g: TPivotGrid; err: string; left: TStringList; i, k, fails, checks: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(checks);
  if not ok then begin Inc(fails); WriteLn('FAIL: ', what); end;
end;

function Line(sh: TSheet; r, c: Integer): string;
var x: TCell;
begin
  x := sh.Find(r, c); if x = nil then Result := '' else Result := x.Raw;
  x := sh.Find(r, c + 1); if x <> nil then Result := Result + '=' + x.Raw;
end;

procedure Back(const what, ext: string);
var
  w: TWorkbook;
  j: Integer;
begin
  w := TWorkbook.Create;
  w.Add('x');
  if ext = 'xlsx' then LoadXlsx(w, GetTempDir + 'mks-span.xlsx', left) else LoadOds(w, GetTempDir + 'mks-span.ods');
  Check(Length(w[0].Layout.Pivots) = 2, what + ': both tables come back');
  for j := 0 to High(w[0].Layout.Pivots) do
  begin
    d := w[0].Layout.Pivots[j];
    Check((Length(d.RowFields) = 1) and ((d.RowFields[0] = PivotRanged('Qty', ppRange, 0, 100)) or
      (d.RowFields[0] = PivotRanged('When', ppDays, DateToSerial(2026, 1, 1), 7))), what + ': grouped as before: ' +
      StringReplace(d.RowFields[0], PivotGroupMark, '|', []));
  end;
  w.Free;
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  fails := 0; checks := 0;
  left := TStringList.Create;
  b := TWorkbook.Create;
  s := b.Add('x');
  s.Put(1, 1, '''When'); s.Put(1, 2, '''Qty'); s.Put(1, 3, '''Amount');
  for i := 0 to 9 do
  begin
    s.Put(i + 2, 1, IntToStr(DateToSerial(2026, 1, 1) + i * 3));
    st := s.Layout.StyleOf(i + 2, 1); st.NumFmt := 'yyyy-mm-dd'; s.Layout.SetStyle(i + 2, 1, st);
    s.Put(i + 2, 2, IntToStr(3 + i * 27));
    s.Put(i + 2, 3, IntToStr(100 + i));
  end;
  for k := 0 to 1 do
  begin
    d := Default(TPivotDef);
    d.SourceSheet := s.SheetId; d.SR1 := 1; d.SC1 := 1; d.SR2 := 11; d.SC2 := 3;
    d.R := 1; d.C := 5 + k * 4; d.Name := 'P' + IntToStr(k);
    SetLength(d.RowFields, 1);
    if k = 0 then d.RowFields[0] := PivotRanged('Qty', ppRange, 0, 100)
    else d.RowFields[0] := PivotRanged('When', ppDays, DateToSerial(2026, 1, 1), 7);
    SetLength(d.Values, 1); d.Values[0].Field := 'Amount'; d.Values[0].Func := Low(d.Values[0].Func);
    err := PivotCompute(b, d, g);
    if err = '' then err := PivotWrite(s, d, g);
    if err <> '' then WriteLn(err);
    SetLength(s.Layout.Pivots, k + 1); s.Layout.Pivots[k] := d;
  end;
  Check(Line(s, 2, 5) = '''0 to 100=406', 'numbers in ranges: ' + Line(s, 2, 5));
  Check(Line(s, 4, 5) = '''200 to 300=217', 'the last range: ' + Line(s, 4, 5));
  Check(Line(s, 2, 9) = '''1/1/2026 - 1/7/2026=303', 'days in weeks: ' + Line(s, 2, 9));
  SaveXlsx(b, GetTempDir + 'mks-span.xlsx');
  Back('xlsx', 'xlsx');
  SaveOds(b, GetTempDir + 'mks-span.ods');
  Back('ods', 'ods');
  DeleteFile(GetTempDir + 'mks-span.xlsx');
  DeleteFile(GetTempDir + 'mks-span.ods');
  WriteLn(checks - fails, '/', checks, ' checks passed');
  if fails > 0 then Halt(1);
end.
