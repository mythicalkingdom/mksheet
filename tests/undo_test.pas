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
  cr: TCondRule;
  vr: TValRule;
  q: TQueryDef;
  before: TSheetSnap;
  keep: string;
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
  { what a sheet holds besides its cells comes back with an inserted row that is undone }
  u.Free;
  u := TUndoStack.Create(book);
  sh.Layout.SetNote(5, 1, 'a note');
  sh.Layout.SetRowHidden(9, True);
  sh.Layout.SetColHidden(7, True);
  cr := Default(TCondRule);
  cr.R1 := 3; cr.C1 := 1; cr.R2 := 4; cr.C2 := 1; cr.Op := 4; cr.V1 := '1'; cr.FontColor := -1; cr.BackColor := 255;
  sh.Layout.AddCond(cr);
  vr := Default(TValRule);
  vr.R1 := 3; vr.C1 := 2; vr.R2 := 4; vr.C2 := 2; vr.V1 := '1'; vr.V2 := '9';
  sh.Layout.AddVal(vr);
  q := Default(TQueryDef);
  q.Name := 'q1'; q.Sql := 'select 1'; q.R := 12; q.C := 3;
  sh.Layout.AddQuery(q);
  sh.Layout.AutoR1 := 2; sh.Layout.AutoC1 := 1; sh.Layout.AutoR2 := 8; sh.Layout.AutoC2 := 3;
  u.RememberAll('Insert rows', sh);
  InsertRows(sh, 1, 2);
  Check((sh.Layout.NoteAt(7, 1) = 'a note') and (sh.Layout.Query(0).R = 14), 'rows move what the sheet holds');
  Check(u.Undo(back), 'undo of an insert');
  Check(sh.Layout.NoteAt(5, 1) = 'a note', 'the note is back');
  Check(sh.Layout.RowHidden(9) and sh.Layout.ColHidden(7) and not sh.Layout.RowHidden(11), 'hidden rows and columns are back');
  Check((sh.Layout.CondCount = 1) and (sh.Layout.Cond(0).R1 = 3), 'the conditional format is back');
  Check((sh.Layout.ValCount = 1) and (sh.Layout.Val(0).R1 = 3), 'the validation rule is back');
  Check((sh.Layout.QueryCount = 1) and (sh.Layout.Query(0).R = 12), 'the query is back');
  Check((sh.Layout.AutoR1 = 2) and (sh.Layout.AutoR2 = 8), 'the AutoFilter is back');

  { a sheet's settings: taken before, kept when something changed }
  u.Clear;
  sh.Put(1, 1, '7');
  before := u.LayoutSnap(sh);
  Check(not before.ViewDiffers(sh), 'nothing differs yet');
  sh.Layout.SetRowHidden(20, True);
  sh.Layout.SetColHidden(9, True);
  Check(before.ViewDiffers(sh), 'hiding differs');
  sh.Layout.SetNote(2, 2, 'second');
  sh.Layout.DeleteCond(0);
  sh.Layout.DeleteVal(0);
  sh.SetName('total', NormRange(1, 1, 2, 1));
  sh.Layout.AutoR1 := 0;
  u.Keep('Settings', sh, before);
  Check(u.Undo(back) and (back = sh) and not u.SheetsChanged, 'undo of settings');
  Check(not sh.Layout.RowHidden(20) and not sh.Layout.ColHidden(9) and sh.Layout.RowHidden(9) and sh.Layout.ColHidden(7), 'hidden as before');
  Check((sh.Layout.NoteAt(2, 2) = '') and (sh.Layout.NoteAt(5, 1) = 'a note'), 'notes as before');
  Check((sh.Layout.CondCount = 1) and (sh.Layout.ValCount = 1) and (sh.Layout.AutoR1 = 2) and not sh.FindName('total', g), 'rules, filter and names as before');
  Check(Raw(sh, 1, 1) = '7', 'the cells are left alone');
  Check(u.Redo(back), 'redo of settings');
  Check(sh.Layout.RowHidden(20) and (sh.Layout.NoteAt(2, 2) = 'second') and (sh.Layout.CondCount = 0) and (sh.Layout.ValCount = 0) and
    sh.FindName('total', g) and (sh.Layout.AutoR1 = 0), 'and they are changed again');

  { sheets: delete, with formulas of another that name the deleted one }
  u.Clear;
  s2.Put(1, 1, '=A.A1+1');
  s2.Put(2, 1, '=2*3');
  calc.Free;
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  keep := Raw(s2, 1, 1);
  u.Remember('Edit cell', sh, NormRange(1, 1, 1, 1));
  sh.Put(1, 1, '9');
  u.DeleteSheet('Delete sheet', sh);
  Check((book.Count = 1) and (book[0] = s2) and (Raw(s2, 1, 1) <> keep), 'the sheet is gone and the formula is broken');
  Check(u.Undo(back) and (back = sh) and u.SheetsChanged, 'undo of a delete');
  Check((book.Count = 2) and (book[0] = sh) and (book.Names[0] = 'A') and (Raw(sh, 1, 1) = '9'), 'the sheet is back at its place');
  calc.Free;
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  Check((Raw(s2, 1, 1) = keep) and (Val(s2, 1, 1) = 10), 'and the formula works again');
  Check(u.Undo(back) and (Raw(sh, 1, 1) = '7'), 'earlier steps are still there');
  Check(u.Redo(back) and u.Redo(back) and (book.Count = 1) and u.SheetsChanged, 'redo deletes it again');
  Check(u.Undo(back) and (book.Count = 2), 'and it comes back again');

  { rename and add }
  u.Clear;
  Check(book.Rename(sh, 'Renamed'), 'rename');
  u.RenamedSheet('Rename sheet', sh, 'A');
  Check(u.Undo(back) and (book.Names[0] = 'A') and (Raw(s2, 1, 1) = keep), 'undo of a rename');
  Check(u.Redo(back) and (book.Names[0] = 'Renamed') and (Raw(s2, 1, 1) <> keep), 'redo of a rename');
  u.Undo(back);
  back := book.Add('C');
  u.AddedSheet('Insert sheet', back);
  back.Put(1, 1, '4');
  i := back.SheetId;
  Check(u.Undo(back) and (book.Count = 2) and (book.Find('C') = nil), 'undo of a new sheet');
  Check(u.Redo(back) and (book.Count = 3) and (book.Names[2] = 'C') and (back.SheetId = i) and (Raw(back, 1, 1) = '4'), 'redo brings it back');
  { a step that holds a deleted sheet frees it when the history is dropped }
  u.DeleteSheet('Delete sheet', back);
  u.Free;
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
