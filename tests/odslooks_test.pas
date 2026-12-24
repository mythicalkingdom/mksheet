{ SPDX-License-Identifier: GPL-3.0-or-later }
{ ODS keeps how sheets are shown: protection, tab colour, groups, gridlines, zoom, page breaks and links. }
program odslooks_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits, uXlsx, uOds, uProtect;

var
  Fails, Total: Integer;

procedure Check(cond: Boolean; const what: string);
begin
  Inc(Total);
  if not cond then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

var
  b, d: TWorkbook;
  s: TSheet;
  k: TKeptItem;
  st: TCellStyle;
  fn: string;
  i: Integer;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  s := b.Add('One');
  b.Add('My Sheet');
  for i := 1 to 9 do s.Put(i, 1, IntToStr(i));
  s.Put(1, 2, '''web');
  s.Put(2, 2, '''there');
  s.Layout.TabColor := $FF8800;
  s.Layout.Protection := ' password="CBEB" sheet="1"';
  s.Layout.HideGrid := True;
  s.Layout.Zoom := 150;
  st := s.Layout.StyleOf(3, 1);
  st.Unlocked := True;
  s.Layout.SetStyle(3, 1, st);
  for i := 3 to 6 do s.Layout.SetGroupLevel(True, i, 1);
  s.Layout.SetGroupLevel(True, 4, 2);
  s.Layout.SetGroupLevel(True, 5, 2);
  s.Layout.SetRowHidden(4, True);
  s.Layout.SetRowHidden(5, True);
  s.Layout.SetGroupLevel(False, 4, 1);
  s.Layout.SetGroupLevel(False, 5, 1);
  SetLength(s.Layout.RowBreaks, 2);
  s.Layout.RowBreaks[0] := 8;
  s.Layout.RowBreaks[1] := 20;
  SetLength(s.Layout.ColBreaks, 1);
  s.Layout.ColBreaks[0] := 7;
  k := Default(TKeptItem);
  k.IsLink := True; k.R1 := 1; k.C1 := 2; k.R2 := 1; k.C2 := 2; k.Target := 'http://example.com/a?x=1&y=2';
  SetLength(s.Layout.Kept, 2);
  s.Layout.Kept[0] := k;
  k.Target := ''; k.R1 := 2; k.R2 := 2; k.Location := SheetsToNumbers(b, 'My Sheet!B3');
  s.Layout.Kept[1] := k;

  if ParamCount > 0 then fn := ParamStr(1) else fn := GetTempDir + 'odslooks.ods';
  SaveOds(b, fn);
  d := TWorkbook.Create;
  d.Add('x');
  LoadOds(d, fn);
  s := d[0];
  Check(d.Names[0] = 'One', 'sheet name: ' + d.Names[0]);
  Check(s.Layout.TabColor = $FF8800, 'tab colour');
  Check(s.Layout.Protection = ' password="CBEB" sheet="1"', 'protection: ' + s.Layout.Protection);
  Check(s.Layout.HideGrid and (s.Layout.Zoom = 150), 'gridlines and zoom');
  Check(s.Layout.StyleOf(3, 1).Unlocked and not s.Layout.StyleOf(2, 1).Unlocked, 'an unlocked cell');
  Check((s.Layout.GroupLevel(True, 2) = 0) and (s.Layout.GroupLevel(True, 3) = 1) and (s.Layout.GroupLevel(True, 4) = 2) and
    (s.Layout.GroupLevel(True, 6) = 1) and (s.Layout.GroupLevel(True, 7) = 0), 'row groups');
  Check(s.Layout.RowHidden(4) and not s.Layout.RowHidden(3), 'folded rows');
  Check((s.Layout.GroupLevel(False, 4) = 1) and (s.Layout.GroupLevel(False, 5) = 1) and (s.Layout.GroupLevel(False, 6) = 0), 'column groups');
  Check((Length(s.Layout.RowBreaks) = 2) and (s.Layout.RowBreaks[0] = 8) and (s.Layout.RowBreaks[1] = 20), 'row breaks');
  Check((Length(s.Layout.ColBreaks) = 1) and (s.Layout.ColBreaks[0] = 7), 'column breaks');
  Check(Length(s.Layout.Kept) = 2, 'links ' + IntToStr(Length(s.Layout.Kept)));
  if Length(s.Layout.Kept) = 2 then
  begin
    Check(s.Layout.Kept[0].Target = 'http://example.com/a?x=1&y=2', 'web link: ' + s.Layout.Kept[0].Target);
    Check(NumbersToSheets(d, s.Layout.Kept[1].Location) = '''My Sheet''!B3', 'link within: ' + NumbersToSheets(d, s.Layout.Kept[1].Location));
  end;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
