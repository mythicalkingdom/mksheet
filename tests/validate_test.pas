{ SPDX-License-Identifier: GPL-3.0-or-later }
program validate_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uValidate, uOds, uCsv, uEditOps;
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
  f: string;
  i: Integer;

procedure Reload;
begin
  calc.Free;
  book.Free;
  book := TWorkbook.Create;
  book.Add('x');
  LoadOds(book, f);
  sh := book[0];
  calc := TCalc.CreateBook(book);
end;

begin
  f := GetTempDir + 'mksheet_validate_test.ods';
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
  Check(EntryToRaw('2026-02-30', True, False, msg) = '''2026-02-30', 'a date there is none of is typed as text');

  { dates, and a message alone }
  q := NewValRule(NormRange(1, 7, 5, 7), 4, 0, '2026-01-01', '2026-12-31');
  Check(ValAllows(sh, q, '2026-06-15', msg) and ValAllows(sh, q, '2026-12-31 18:00', msg), 'a date between');
  Check(not ValAllows(sh, q, '2027-01-01', msg) and (Pos('2026-12-31', msg) > 0), 'a later one is refused: ' + msg);
  Check(not ValAllows(sh, q, '46000', msg) and not ValAllows(sh, q, '2026-02-30', msg) and not ValAllows(sh, q, 'June', msg), 'only real dates');
  q := NewValRule(NormRange(1, 8, 5, 8), 5, 0, '', '');
  Check(ValAllows(sh, q, 'anything', msg) and ValAllows(sh, q, '', msg), 'any value');

  { saved and read back }
  while sh.Layout.ValCount > 0 do sh.Layout.DeleteVal(0);
  q := NewValRule(NormRange(1, 1, 5, 1), 4, 4, '2026-03-01', '');
  q.InTitle := 'When'; q.InMsg := 'A date after March <1st> & on'#10'two lines';
  q.Title := 'No'; q.Msg := 'Too early';
  sh.Layout.AddVal(q);
  q := NewValRule(NormRange(1, 2, 5, 2), 5, 0, '', '');
  q.InMsg := 'Say anything';
  sh.Layout.AddVal(q);
  q := NewValRule(NormRange(1, 3, 5, 3), 4, 0, '2026-01-01', '2026-02-01');
  sh.Layout.AddVal(q);
  SaveOds(book, f);
  Reload;
  Check(sh.Layout.ValCount = 3, 'three rules back: ' + IntToStr(sh.Layout.ValCount));
  i := sh.Layout.ValAt(2, 1);
  Check((i >= 0) and (sh.Layout.Val(i).Kind = 4) and (sh.Layout.Val(i).Op = 4) and (sh.Layout.Val(i).V1 = '2026-03-01') and
    (sh.Layout.Val(i).InTitle = 'When') and (sh.Layout.Val(i).InMsg = 'A date after March <1st> & on'#10'two lines') and
    (sh.Layout.Val(i).Msg = 'Too early'), 'a date rule with both messages');
  i := sh.Layout.ValAt(2, 2);
  Check((i >= 0) and (sh.Layout.Val(i).Kind = 5) and (sh.Layout.Val(i).InMsg = 'Say anything'), 'a message alone');
  i := sh.Layout.ValAt(2, 3);
  Check((i >= 0) and (sh.Layout.Val(i).V2 = '2026-02-01'), 'between two dates');

  { more cells than are written one by one }
  while sh.Layout.ValCount > 0 do sh.Layout.DeleteVal(0);
  q := NewValRule(NormRange(1, 1, 100000, 1), 0, 4, '0', '');
  sh.Layout.AddVal(q);
  sh.Layout.AddVal(NewValRule(NormRange(1, 2, 3, 2), 2, 0, 'a,b', ''));
  SaveOds(book, f);
  Reload;
  Check((sh.Layout.ValCount = 2) and (sh.Layout.ValAt(100000, 1) >= 0) and (sh.Layout.ValAt(100001, 1) < 0) and
    (sh.Layout.ValAt(2, 2) >= 0), 'a large rule reaches all its cells');
  DeleteFile(f);

  { what a rule refers to moves with those cells }
  calc.Free;
  book.Free;
  book := TWorkbook.Create;
  sh := book.Add('One');
  calc := TCalc.CreateBook(book);
  sh.Put(5, 4, '''a');
  sh.Put(6, 4, '''b');
  sh.Layout.AddVal(NewValRule(NormRange(5, 2, 5, 2), 2, 0, 'D5:D6', ''));
  sh.Layout.AddVal(NewValRule(NormRange(7, 2, 7, 2), 1, 4, '=$D$5', ''));
  sh.Layout.AddVal(NewValRule(NormRange(8, 2, 8, 2), 2, 0, 'red,green', ''));
  sh.Layout.AddVal(NewValRule(NormRange(9, 2, 9, 2), 4, 4, '2026-03-01', ''));
  InsertRows(sh, 2, 1);
  Check((sh.Layout.Val(0).V1 = 'D6:D7') and (sh.Layout.Val(1).V1 = '=$D$6'), 'inserted row: ' + sh.Layout.Val(0).V1 + ' ' + sh.Layout.Val(1).V1);
  Check((sh.Layout.Val(2).V1 = 'red,green') and (sh.Layout.Val(3).V1 = '2026-03-01'), 'words and dates are left alone');
  DeleteRows(sh, 2, 2);
  Check(sh.Layout.Val(0).V1 = 'D5:D6', 'deleted row: ' + sh.Layout.Val(0).V1);
  MoveRange(sh, NormRange(5, 4, 6, 4), 5, 6);
  Check((sh.Layout.Val(0).V1 = 'F5:F6') and (sh.Layout.Val(1).V1 = '=$F$5'), 'moved cells: ' + sh.Layout.Val(0).V1);

  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
