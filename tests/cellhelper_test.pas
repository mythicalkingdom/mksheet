{ SPDX-License-Identifier: GPL-3.0-or-later }
program cellhelper_test;
{$mode objfpc}{$H+}
uses SysUtils, Classes, uLimits, uSheet, uFormula, uCalc, uWorkbook, uFuncLib, uCellHelper;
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
  info: THelperInfo;
  res: TCellReply;
  err, req, cmd: string;
begin
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  sh := book.Add('A');
  calc := TCalc.CreateBook(book);
  cmd := 'sh tests/data/fakecellhelper.sh';
  Check(DescribeHelper(cmd, info, err) and (info.Name = 'Fake Cells') and (Length(info.Actions) = 4), 'describe: ' + err);

  sh.Put(1, 1, '5'); sh.Put(1, 2, '''pear'); calc.Recalc;
  req := HelperRequest(sh, 'A', NormRange(1, 1, 1, 2), 'one');
  Check((Pos('"A1:B1"', req) > 0) and (Pos('[[5, "pear"]]', req) > 0) and (Pos('"mkcalc"', req) > 0), 'the request has the cells: ' + req);

  Check(RunCellHelper(info, req, 'one', nil, res) and (res.Height = 1) and (res.Width = 1), 'one value: ' + res.Error);
  Check((PutHelperReply(sh, 3, 1, res) = '') and (sh.Find(3, 1).Raw = '42'), 'is put into one cell');

  Check(RunCellHelper(info, req, 'block', nil, res) and (res.Height = 3) and (res.Width = 3), 'a block: ' + res.Error);
  Check(HelperOverwrites(sh, 1, 1, res) = 3, 'it would write over three cells: ' + IntToStr(HelperOverwrites(sh, 1, 1, res)));
  Check(res.Notice = 'from the fake', 'the notice');
  Check(PutHelperReply(sh, 5, 2, res) = '', 'put');
  calc.Recalc;
  Check((sh.Find(5, 2).Raw = '''Item') and (sh.Find(6, 3).Raw = '2.5') and (sh.Find(6, 4).Val.Num = 5), 'text, number and formula');
  Check((sh.Find(7, 2).Raw = '''007') and (sh.Find(7, 3).Formula <> nil) and (sh.Find(7, 3).Val.IsBool), 'a numeric text stays text; a truth value');
  Check((sh.Find(7, 4) = nil) or (sh.Find(7, 4).Raw = ''), 'a short row leaves the rest empty');

  Check(RunCellHelper(info, req, 'column', nil, res) and (res.Height = 3) and (res.Width = 1), 'a flat list is a column');
  Check(PutHelperReply(sh, MaxRow - 1, 1, res) <> '', 'a block that does not fit is refused');
  Check(RunCellHelper(info, req, 'paras', nil, res) and (res.Height = 2) and (res.Rows[0][0].Text = 'In the beginning') and
    (res.Rows[1][0].Text = 'second ä'), 'paragraphs of a writing helper become cells');
  Check((not RunCellHelper(info, req, 'fail', nil, res)) and (res.Error = 'module not found'), 'a failing helper: ' + res.Error);
  Check(RunCellHelper(info, req, 'cancel', nil, res) and res.Cancelled, 'cancel');
  Check(not ParseCellReply('{"ok":true,"value":[1]}', res), 'value must be plain');
  Check(not ParseCellReply('{"ok":true,"values":[]}', res), 'nothing returned');
  Check(not ParseCellReply('hello', res), 'not JSON');
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
