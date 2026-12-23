program linestyle_test;
{ the look of whole columns and rows: what their empty cells show, through edits, undo and .xlsx }
{$mode objfpc}{$H+}
uses cwstring, SysUtils, uSheet, uWorkbook, uStyles, uEditOps, uUndo, uXlsx, uLimits, uFormula;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

var
  book, back: TWorkbook;
  sh: TSheet;
  lay: TSheetLayout;
  s: TCellStyle;
  red, bold: Word;
  u: TUndoStack;
  dummy: TSheet;
  f: string;
  g: TRange;
begin
  FormulaDialect := fdOpen;
  book := TWorkbook.Create; sh := book.Add('S'); lay := sh.Layout;
  s := DefaultCellStyle; s.FontColor := $FF0000; red := book.Styles.Intern(s);
  s := DefaultCellStyle; s.Bold := True; bold := book.Styles.Intern(s);
  lay.SetLineStyle(False, 2, red);
  lay.SetLineStyle(True, 5, bold);
  Check((lay.StyleIndex(9, 2) = red) and (lay.StyleIndex(9, 1) = 0), 'a column gives its look');
  Check(lay.StyleIndex(5, 2) = bold, 'a row comes first');
  lay.SetStyleIndex(3, 2, 0);
  Check(lay.StyleIndex(3, 2) = 0, 'a plain cell in a styled column');
  lay.SetStyleIndex(4, 2, red);
  Check(not lay.HasOwnStyle(4, 2), 'the same look is not kept twice');
  sh.Put(2, 2, '1');

  f := GetTempDir + 'linestyle.xlsx';
  SaveXlsx(book, f);
  back := TWorkbook.Create; back.Add('x');
  LoadXlsx(back, f);
  with back[0].Layout do
  begin
    Check(Styles.Get(StyleIndex(9, 2)).FontColor = $FF0000, 'the column after .xlsx');
    Check(Styles.Get(StyleIndex(5, 7)).Bold, 'the row after .xlsx');
    Check(StyleIndex(3, 2) = 0, 'the plain cell after .xlsx');
    Check(Styles.Get(StyleIndex(2, 2)).FontColor = $FF0000, 'a filled cell after .xlsx');
    Check(not ColWidthIsSet(2), 'no width made up');
  end;
  back.Free;
  DeleteFile(f);

  u := TUndoStack.Create(book);
  u.RememberAll('delete', sh);
  DeleteCols(sh, 1, 1);
  Check((lay.StyleIndex(9, 1) = red) and (lay.StyleIndex(9, 2) = 0), 'the look moves with its column');
  u.Undo(dummy);
  Check((lay.StyleIndex(9, 2) = red) and (lay.StyleIndex(9, 1) = 0) and (lay.StyleIndex(3, 2) = 0), 'undo');
  g := NormRange(1, 2, MaxRow, 2);
  u.Remember('clear', sh, g);
  lay.ClearStyles(g.R1, g.C1, g.R2, g.C2);
  Check(lay.StyleIndex(9, 2) = 0, 'cleared');
  u.Undo(dummy);
  Check((lay.StyleIndex(9, 2) = red) and (lay.StyleIndex(3, 2) = 0), 'undo of the clear');
  lay.CopyStyles(9, 2, 9, 2, 9, 4, True);
  Check((lay.StyleIndex(9, 4) = red) and (lay.StyleIndex(9, 2) = 0), 'a moved cell takes its look along');
  u.Free;
  book.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
