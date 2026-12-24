{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Text formatted in parts is kept through .xlsx while it is unchanged. }
program rich_test;
{$mode objfpc}{$H+}

uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uStyles, uFormula, uFnCore, uFnOpen, uFnTime, uFnFin,
  uFuncLib, uXlsx, uLimits;

var
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  list: TRichTextArray;
  fn: string;
  left: TStringList;

procedure Check(c: Boolean; const what: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', what); end;
end;

procedure Again;
begin
  SaveXlsx(b, fn);
  b.Free;
  b := TWorkbook.Create;
  b.Add('x');
  left.Clear;
  LoadXlsx(b, fn, left);
  s := b[0];
  list := s.Layout.RichList;
end;

const
  Runs = '<r><t xml:space="preserve">Very </t></r><r><rPr><b/><color rgb="FFFF0000"/></rPr><t xml:space="preserve">bold</t></r>';

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow;
  FormulaDialect := fdOpen;
  fn := GetTempDir + 'rich_t.xlsx';
  left := TStringList.Create;
  b := TWorkbook.Create;
  s := b.Add('x');
  s.Put(1, 1, '''Very bold');
  s.Put(2, 1, '''Very bold');
  s.Layout.AddRich(1, 1, 'Very bold', Runs);
  Again;
  Check(s.Find(1, 1).Raw = '''Very bold', 'the text ' + s.Find(1, 1).Raw);
  Check((Length(list) = 1) and (list[0].Row = 1) and (list[0].Xml = Runs), 'the parts come back, on one cell only');
  Check(Pos('shown plain; kept in .xlsx', left.Text) > 0, 'and it is said');
  s.Layout.InsertLines(True, 1, 3);
  Check(s.Layout.RichList[0].Row = 4, 'moves with its row');
  s.Layout.DeleteLines(True, 1, 3);
  s.Put(1, 1, '''Changed');
  Again;
  Check(Length(list) = 0, 'a changed text is plain');
  b.Free;
  left.Free;
  DeleteFile(fn);
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
