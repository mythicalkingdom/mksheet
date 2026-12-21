{ SPDX-License-Identifier: GPL-3.0-or-later }
program validate_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uValidate;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

var
  book: TWorkbook;
  calc: TCalc;
  sh: TSheet;
  q: TValRule;
  msg: string;
  items: TStringList;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);
  q := NewValRule(NormRange(1, 1, 5, 1), 0, 0, '1', '10');
  sh.Layout.AddVal(q);
  Check(sh.Layout.ValAt(3, 1) = 0, 'a cell in the range finds the rule');
  Check(sh.Layout.ValAt(3, 2) = -1, 'one outside does not');
  Check(ValAllows(sh, q, '5', msg), 'a whole number between');
  Check(not ValAllows(sh, q, '11', msg) and (msg <> ''), 'too large, with a made up message: ' + msg);
  Check(not ValAllows(sh, q, '2.5', msg), 'not whole');
  Check(not ValAllows(sh, q, 'abc', msg), 'not a number');
  Check(ValAllows(sh, q, '', msg), 'blank allowed');
  Check(ValAllows(sh, q, '=A1+99', msg), 'a formula is not judged');
  q.AllowBlank := False;
  Check(not ValAllows(sh, q, '', msg), 'blank refused when not allowed');
  q := NewValRule(NormRange(1, 2, 5, 2), 1, 4, '1.5', '');
  q.Msg := 'Too small';
  Check(ValAllows(sh, q, '1.6', msg) and not ValAllows(sh, q, '1.5', msg) and (msg = 'Too small'), 'decimal greater than, own message');
  q := NewValRule(NormRange(1, 3, 5, 3), 3, 7, '3', '');
  Check(ValAllows(sh, q, 'abc', msg) and not ValAllows(sh, q, 'abcd', msg), 'text length at most 3');
  q := NewValRule(NormRange(1, 4, 5, 4), 2, 0, 'red, Green,blue', '');
  Check(ValAllows(sh, q, 'GREEN', msg) and not ValAllows(sh, q, 'pink', msg), 'a list of words, any case');
  sh.Put(1, 6, '''yes'); sh.Put(2, 6, '''no'); sh.Put(4, 6, '7');
  q := NewValRule(NormRange(1, 5, 5, 5), 2, 0, 'F1:F5', '');
  items := TStringList.Create;
  ValListItems(sh, q, items);
  Check(items.CommaText = 'yes,no,7', 'a list from cells: ' + items.CommaText);
  Check(ValAllows(sh, q, '7', msg) and not ValAllows(sh, q, 'maybe', msg), 'checked against the cells');
  items.Free;
  { rules and notes follow rows }
  sh.Layout.AddVal(NewValRule(NormRange(4, 1, 6, 1), 0, 2, '3', ''));
  sh.Layout.SetNote(4, 2, 'hello');
  sh.Layout.SetNote(9, 3, 'later');
  sh.Layout.InsertLines(True, 2, 2);
  Check((sh.Layout.Val(1).R1 = 6) and (sh.Layout.NoteAt(6, 2) = 'hello') and (sh.Layout.NoteAt(11, 3) = 'later'), 'inserting rows moves rules and notes');
  sh.Layout.DeleteLines(True, 5, 6);
  Check((sh.Layout.NoteAt(6, 2) = '') and (sh.Layout.NoteAt(9, 3) = 'later'), 'deleting rows drops the notes in them and moves the others');
  sh.Layout.SetNote(9, 3, '');
  Check(sh.Layout.NoteCount = 0, 'an empty text removes the note');
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
