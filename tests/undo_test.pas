{ SPDX-License-Identifier: GPL-3.0-or-later }
program undo_test;
{$mode objfpc}{$H+}
uses SysUtils, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uEditOps, uUndo;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

function Raw(sh: TSheet; r, c: Integer): string;
begin
  if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
end;

function Val(sh: TSheet; r, c: Integer): Double;
begin
  if (sh.Find(r, c) <> nil) and (sh.Find(r, c).Formula <> nil) then Result := sh.Find(r, c).Val.Num else Result := -1;
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh, s2, back: TSheet;
  u: TUndoStack;
  st: TCellStyle;
  m: TMerge;
  g: TRange;
  i: Integer;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  s2 := book.Add('B');
  calc := TCalc.CreateBook(book);
  u := TUndoStack.Create(book);
  sh.Put(1, 1, '5');
  sh.Put(2, 1, '=A1*2');
  calc.Recalc;
  Check(not u.CanUndo, 'nothing to undo at first');

  { a cell edit }
  u.Remember('Edit cell', sh, NormRange(1, 1, 1, 1));
  sh.Put(1, 1, '7');
  calc.RecalcChanged;
  Check(Val(sh, 2, 1) = 14, 'the edit is calculated');
  Check(u.CanUndo and (u.UndoText = 'Edit cell'), 'there is something to undo');
  Check(u.Undo(back) and (back = sh), 'undo');
  calc.RecalcChanged;
  Check((Raw(sh, 1, 1) = '5') and (Val(sh, 2, 1) = 10), 'the old value is back and the formula follows');
  Check(u.CanRedo and u.Redo(back), 'redo');
  calc.RecalcChanged;
  Check((Raw(sh, 1, 1) = '7') and (Val(sh, 2, 1) = 14), 'redo gives the edit again');

  { a new cell, with a look }
  u.Remember('Format', sh, NormRange(3, 3, 3, 3));
  st := DefaultCellStyle; st.Bold := True;
  sh.Layout.SetStyle(3, 3, st);
  u.Undo(back);
  Check(sh.Layout.StyleIndex(3, 3) = 0, 'a look is undone');
  u.Redo(back);
  Check(sh.Layout.StyleOf(3, 3).Bold, 'and done again');

  { a block of cells: clear }
  for i := 1 to 50 do sh.Put(i + 10, 2, IntToStr(i));
  u.Remember('Clear', sh, NormRange(11, 2, 60, 2));
  for i := 1 to 50 do sh.Remove(i + 10, 2);
  Check(sh.Find(20, 2) = nil, 'cleared');
  u.Undo(back);
  Check((Raw(sh, 20, 2) = '10') and (Raw(sh, 60, 2) = '50'), 'a cleared block is back');

  { the redo list goes when something new is done }
  u.Undo(back);
  Check(u.CanRedo, 'redo is there');
  u.Remember('Edit', sh, NormRange(1, 1, 1, 1));
  Check(not u.CanRedo, 'a new change drops the redo list');

  { a big block takes the other way through the sheet }
  u.Clear;
  for i := 1 to 200 do sh.Put(i, 5, IntToStr(i));
  u.Remember('Big', sh, NormRange(1, 5, 200, 6));
  for i := 1 to 200 do sh.Put(i, 5, '0');
  u.Undo(back);
  Check((Raw(sh, 100, 5) = '100') and (Raw(sh, 200, 5) = '200'), 'a block of 400 cells');

  { rows come in: the whole sheet }
  u.Clear;
  sh.Layout.SetRowHeight(4, 30);
  sh.Layout.SetColWidth(2, 90);
  sh.Layout.AddMerge(30, 1, 31, 2);
  sh.Layout.FreezeRows := 1;
  sh.SetName('Prices', NormRange(1, 1, 3, 1));
  sh.Put(2, 1, '=A1*2');
  st := DefaultCellStyle; st.Bold := True;
  sh.Layout.SetStyle(3, 3, st);
  u.RememberAll('Insert rows', sh);
  Check(InsertRows(sh, 1, 2) = '', 'insert');
  calc.Recalc;
  Check((Raw(sh, 4, 1) = '=A3*2') and (sh.Layout.RowHeight(6) = 30), 'inserted: formulas and sizes moved');
  Check(u.Undo(back), 'undo the insert');
  calc.Recalc;
  Check((Raw(sh, 2, 1) = '=A1*2') and (sh.Layout.RowHeight(4) = 30) and (sh.Layout.ColWidth(2) = 90), 'rows back, with their sizes');
  Check(sh.Layout.MergeAt(31, 2, m) and (m.R1 = 30) and (sh.Layout.FreezeRows = 1), 'merges and frozen panes back');
  Check(sh.FindName('Prices', g) and (g.R2 = 3), 'names back');
  Check(sh.Layout.StyleOf(3, 3).Bold, 'looks back');
  u.Redo(back);
  calc.Recalc;
  Check(Raw(sh, 4, 1) = '=A3*2', 'redo of the insert');

  { another sheet, and a limit on what is kept }
  u.Clear;
  u.Remember('B', s2, NormRange(1, 1, 1, 1));
  s2.Put(1, 1, 'x');
  u.Undo(back);
  Check((back = s2) and (s2.Find(1, 1) = nil), 'the sheet of the change is found');
  { widths and heights }
  u.Clear;
  sh.Layout.SetColWidth(2, 80);
  u.RememberSizes('Width', sh);
  sh.Layout.SetColWidth(2, 120);
  sh.Layout.SetColWidth(3, 60);
  sh.Layout.SetRowHeight(4, 30);
  Check(u.Undo(back), 'undo of sizes');
  Check((sh.Layout.ColWidth(2) = 80) and not sh.Layout.ColWidthIsSet(3) and not sh.Layout.RowHeightIsSet(4), 'the sizes are back');
  Check(u.Redo(back) and (sh.Layout.ColWidth(2) = 120) and (sh.Layout.ColWidth(3) = 60) and (sh.Layout.RowHeight(4) = 30), 'and again');

  { one action in two places is undone and redone together }
  u.Clear;
  sh.Put(1, 1, 'src');
  s2.Put(1, 1, '');
  u.Remember('Move', s2, NormRange(1, 1, 1, 1));
  u.RememberAlso('Move', sh, NormRange(1, 1, 1, 1));
  s2.Put(1, 1, 'src');
  sh.Put(1, 1, '');
  Check(u.Undo(back), 'a two-part undo');
  Check((Raw(sh, 1, 1) = 'src') and (s2.Find(1, 1) = nil), 'both places are back');
  Check(not u.CanUndo, 'and it was one step');
  Check(u.Redo(back), 'redo');
  Check((Raw(s2, 1, 1) = 'src') and (sh.Find(1, 1) = nil), 'both places again');
  Check(u.Undo(back) and (Raw(sh, 1, 1) = 'src'), 'undo after redo works');
  u.Free;
  u := TUndoStack.Create(book, 3, 1000);
  for i := 1 to 10 do begin u.Remember('n' + IntToStr(i), sh, NormRange(1, 1, 1, 1)); end;
  i := 0;
  while u.Undo(back) do Inc(i);
  Check(i = 3, 'only the last three are kept: ' + IntToStr(i));
  u.Free;
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
