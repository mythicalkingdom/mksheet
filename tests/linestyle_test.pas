program linestyle_test;
{ the look of whole columns and rows: what their empty cells show, through edits, undo and .xlsx }
{$mode objfpc}{$H+}
uses cwstring, SysUtils, uSheet, uWorkbook, uStyles, uEditOps, uUndo, uXlsx, uOds, uLimits, uFormula, process;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

{ farCol: how far along the styled row to look }
procedure ReadBack(const path, how: string; farCol: Integer = 3000);
var
  back: TWorkbook;
begin
  back := TWorkbook.Create; back.Add('x');
  if LowerCase(ExtractFileExt(path)) = '.ods' then LoadOds(back, path) else LoadXlsx(back, path);
  with back[0].Layout do
  begin
    Check(Styles.Get(StyleIndex(9, 2)).FontColor = $FF0000, 'the column ' + how);
    Check(Styles.Get(StyleIndex(900, 2)).FontColor = $FF0000, 'far down the column ' + how);
    Check(Styles.Get(StyleIndex(5, 7)).Bold and Styles.Get(StyleIndex(5, farCol)).Bold, 'the row ' + how);
    Check(Styles.Get(StyleIndex(3, 2)).FontColor < 0, 'the plain cell ' + how);
    Check(Styles.Get(StyleIndex(2, 2)).FontColor = $FF0000, 'a filled cell ' + how);
    Check(Styles.Get(StyleIndex(9, 3)).FontColor < 0, 'the next column ' + how);
  end;
  back.Free;
end;

var
  book: TWorkbook;
  sh: TSheet;
  lay: TSheetLayout;
  s: TCellStyle;
  red, bold: Word;
  u: TUndoStack;
  dummy: TSheet;
  f: string;
  out_: AnsiString;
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
  ReadBack(f, 'after .xlsx');
  DeleteFile(f);

  f := GetTempDir + 'linestyle.ods';
  SaveOds(book, f);
  ReadBack(f, 'after .ods');
  { and as LibreOffice reads and writes it, where it is here }
  if FileExists('/usr/bin/soffice') then
  begin
    ForceDirectories(GetTempDir + 'linestyle-lo');
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', GetTempDir + 'linestyle-lo', f], out_),
      'LibreOffice opens it');
    ReadBack(GetTempDir + 'linestyle-lo' + PathDelim + 'linestyle.xlsx', 'through LibreOffice to .xlsx', 200);   { it writes the row cell by cell, to its last column }
    Check(RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'ods', '--outdir', GetTempDir + 'linestyle-lo', f], out_),
      'LibreOffice saves it');
    ReadBack(GetTempDir + 'linestyle-lo' + PathDelim + 'linestyle.ods', 'saved again by LibreOffice');
  end;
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
