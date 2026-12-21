{ SPDX-License-Identifier: GPL-3.0-or-later }
program find_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uStyles, uFind;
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

var
  book: TWorkbook;
  calc: TCalc;
  a, b: TSheet;
  o: TFindOptions;
  h: TFindHit;
  res: string;
  hits: TList;
  i, n: Integer;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  a := book.Add('A');
  b := book.Add('B');
  calc := TCalc.CreateBook(book);
  a.Put(1, 1, '''Apple pie');
  a.Put(1, 3, '''apple');
  a.Put(2, 2, '12');
  a.Put(3, 1, '=SUM(B2:B2)*2');
  a.Put(4, 4, '''Pineapple');
  b.Put(1, 1, '''an apple');
  calc.Recalc;

  o := DefaultFindOptions;
  o.Text := 'apple';
  Check(FindNext(book, a, 1, 1, False, o, h) and (h.R = 1) and (h.C = 1), 'the first cell counts when not after');
  Check(FindNext(book, a, 1, 1, True, o, h) and (h.R = 1) and (h.C = 3), 'the next one along the row (case ignored)');
  Check(FindNext(book, a, 1, 3, True, o, h) and (h.R = 4) and (h.C = 4), 'a part of a word matches');
  Check(FindNext(book, a, 4, 4, True, o, h) and (h.R = 1) and (h.C = 1), 'wraps round to the beginning');
  o.MatchCase := True;
  Check(FindNext(book, a, 1, 1, True, o, h) and (h.C = 3) and (h.R = 1), 'match case: apple but not Apple');
  Check(FindNext(book, a, 1, 3, True, o, h) and (h.R = 4), 'Pineapple has apple in it');
  o.WholeCell := True;
  Check(FindNext(book, a, 1, 1, True, o, h) and (h.R = 1) and (h.C = 3), 'whole cell');
  Check(FindNext(book, a, 1, 3, True, o, h) and (h.R = 1) and (h.C = 3), 'only one cell: it finds itself after wrapping');
  o.MatchCase := False;
  o.WholeCell := False;
  o.AllSheets := True;
  Check(FindNext(book, a, 4, 4, True, o, h) and (h.Sheet = b), 'goes on to the next sheet');
  Check(FindNext(book, b, 1, 1, True, o, h) and (h.Sheet = a) and (h.R = 1), 'and wraps to the first');
  o.AllSheets := False;

  Check(FindPrevious(book, a, 1, 3, o, h) and (h.R = 1) and (h.C = 1), 'previous');
  Check(FindPrevious(book, a, 1, 1, o, h) and (h.R = 4) and (h.C = 4), 'previous wraps to the end');

  { by columns }
  o.Text := 'p';
  o.ByColumns := True;
  Check(FindNext(book, a, 1, 1, True, o, h) and (h.C = 3), 'down the columns first: A1 then C1');
  o.ByColumns := False;

  { formulas and values }
  o.Text := 'SUM';
  Check(FindNext(book, a, 1, 1, False, o, h) and (h.R = 3), 'a formula is found in its text');
  o.Formulas := False;
  Check(not FindNext(book, a, 1, 1, False, o, h), 'but not when values are searched');
  o.Text := '24';
  Check(FindNext(book, a, 1, 1, False, o, h) and (h.R = 3), 'the result of a formula is found as a value');
  o.Formulas := True;
  Check(not FindNext(book, a, 1, 1, False, o, h), 'and not as a formula');

  { an area }
  o := DefaultFindOptions;
  o.Text := 'apple';
  o.UseArea := True;
  o.Area := NormRange(2, 1, 5, 5);
  hits := TList.Create;
  n := FindAll(book, a, o, hits);
  Check(n = 1, 'only inside the area: ' + IntToStr(n));
  for i := 0 to hits.Count - 1 do Dispose(PFindHit(hits[i]));
  hits.Free;

  { replacing in text }
  o := DefaultFindOptions;
  o.Text := 'apple';
  Check(ReplacedText('Apple apple APPLE', o, 'pear', res) and (res = 'pear pear pear'), 'all of them: ' + res);
  o.MatchCase := True;
  Check(ReplacedText('Apple apple', o, 'pear', res) and (res = 'Apple pear'), 'with case: ' + res);
  o.WholeCell := True;
  Check(not ReplacedText('apple pie', o, 'x', res), 'whole cell needs all of it');
  Check(ReplacedText('apple', o, 'x', res) and (res = 'x'), 'whole cell replaced');
  Check(not ReplacedText('abc', DefaultFindOptions, 'x', res), 'nothing to replace');
  o := DefaultFindOptions;
  o.Text := 'aa';
  Check(ReplacedText('aaaa', o, 'b', res) and (res = 'bb'), 'matches do not overlap: ' + res);

  { replacing in cells }
  o := DefaultFindOptions;
  o.Text := 'apple';
  Check(ReplaceAll(book, a, o, 'pear') = 3, 'three cells on the sheet');
  calc.Recalc;
  Check((Raw(a, 1, 1) = '''pear pie') and (Raw(a, 4, 4) = '''Pinepear'), 'text replaced, label mark kept: ' + Raw(a, 1, 1) + ' ' + Raw(a, 4, 4));
  Check(Raw(b, 1, 1) = '''an apple', 'the other sheet is left alone');
  o.AllSheets := True;
  o.Text := 'an apple';
  Check(ReplaceAll(book, a, o, 'a pear') = 1, 'all sheets');
  Check(Raw(b, 1, 1) = '''a pear', 'on the second sheet');

  { numbers and formulas }
  o := DefaultFindOptions;
  o.Text := '12';
  o.WholeCell := True;
  Check(ReplaceAll(book, a, o, '30') = 1, 'a number replaced');
  calc.Recalc;
  Check((Raw(a, 2, 2) = '30') and (a.Find(2, 2).Formula = nil), 'it is a number again');
  Check(a.Find(3, 1).Val.Num = 60, 'and the formula follows');
  o := DefaultFindOptions;
  o.Text := 'B2';
  Check(ReplaceAll(book, a, o, 'C5') = 1, 'a reference in a formula');
  Check(Raw(a, 3, 1) = '=SUM(C5:C5)*2', 'is changed as text: ' + Raw(a, 3, 1));
  o.Text := 'pear pie';
  Check(ReplaceAll(book, a, o, '') = 1, 'replacing with nothing');
  Check(Raw(a, 1, 1) = '', 'empties the cell');

  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
