{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Styles, sizes and merges follow the edit operations. }
program layout_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uStyles, uEditOps;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

var
  sh: TSheet;
  st: TCellStyle;
  bold, red: Word;
  m: TMerge;
  rg: TRange;
begin
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  sh := TSheet.Create;
  st := DefaultCellStyle; st.Bold := True;
  sh.Layout.SetStyle(3, 2, st);
  bold := sh.Layout.StyleIndex(3, 2);
  st := DefaultCellStyle; st.FontColor := $FF0000;
  sh.Layout.SetStyle(5, 5, st);
  red := sh.Layout.StyleIndex(5, 5);
  sh.Put(3, 2, '1'); sh.Put(5, 5, '2');
  sh.Layout.SetRowHeight(4, 30);
  sh.Layout.SetColWidth(6, 99);
  sh.Layout.AddMerge(2, 2, 4, 3);
  sh.Layout.FreezeRows := 2;

  Check(InsertRows(sh, 4, 2) = '', 'insert rows');
  Check((sh.Layout.StyleIndex(3, 2) = bold) and (sh.Layout.StyleIndex(7, 5) = red) and (sh.Layout.StyleIndex(5, 5) = 0), 'styles move down');
  Check(sh.Layout.RowHeight(6) = 30, 'row height moves');
  Check(sh.Layout.MergeAt(6, 3, m) and (m.R1 = 2) and (m.R2 = 6), 'a merge grows when rows come in inside it');
  Check(sh.Layout.FreezeRows = 2, 'frozen rows before the insert stay');
  Check(InsertCols(sh, 1, 1) = '', 'insert col');
  Check((sh.Layout.StyleIndex(3, 3) = bold) and (sh.Layout.ColWidth(7) = 99) and sh.Layout.MergeAt(2, 4, m) and (m.C1 = 3), 'columns move styles, widths and merges');
  Check(DeleteRows(sh, 3, 3) = '', 'delete rows');
  Check((sh.Layout.StyleIndex(3, 3) = 0) and (sh.Layout.StyleIndex(6, 6) = red), 'a deleted row takes its styles, the others move up');
  Check(sh.Layout.MergeAt(2, 3, m) and (m.R2 = 5), 'a merge shrinks');
  Check(DeleteCols(sh, 3, 4) = '', 'delete cols');
  Check(not sh.Layout.MergeAt(2, 3, m) or (m.C1 <> m.C2) or (m.R1 <> m.R2), 'a merge that has one cell left is gone');
  Check(sh.Layout.StyleIndex(6, 4) = red, 'style after column delete');
  Check(sh.Layout.ColWidth(5) = 99, 'column width after delete');

  { copy and move }
  rg.R1 := 6; rg.C1 := 4; rg.R2 := 6; rg.C2 := 4;
  Check(MoveRange(sh, rg, 10, 10) = '', 'move');
  Check((sh.Layout.StyleIndex(10, 10) = red) and (sh.Layout.StyleIndex(6, 4) = 0), 'a move takes the style');
  rg.R1 := 10; rg.C1 := 10; rg.R2 := 10; rg.C2 := 10;
  Check(CopyRange(sh, rg, NormRange(12, 10, 14, 10)) = '', 'copy');
  Check((sh.Layout.StyleIndex(12, 10) = red) and (sh.Layout.StyleIndex(14, 10) = red) and (sh.Layout.StyleIndex(10, 10) = red), 'a copy fills the styles');
  Check(ReorderRows(sh, NormRange(10, 10, 12, 10), [2, 0, 1]) = '', 'sort');
  Check((sh.Layout.StyleIndex(10, 10) = red) and (sh.Layout.StyleIndex(11, 10) = red) and (sh.Layout.StyleIndex(12, 10) = 0), 'a sort moves the styles with the rows');
  FreeAndNil(sh);
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
