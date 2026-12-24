program namedformula_test;
{ Names of an Excel file that stand for formulas: constants, expressions and ranges that size themselves. }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uXlsx, uEditOps, uUndo, uLimits;
var
  b: TWorkbook; s: TSheet; calc: TCalc; left: TStringList; fails, checks: Integer; f: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(checks);
  if not ok then begin Inc(fails); WriteLn('FAIL: ', what); end;
end;

function N(r, c: Integer): string;
var x: TCell;
begin
  x := b[0].Find(r, c);
  if x = nil then exit('');
  if x.Val.Kind = vkNum then Result := FloatToStr(x.Val.Num)
  else if x.Val.Kind = vkStr then Result := x.Val.Str
  else Result := ErrText(x.Val);
end;

procedure Name_(const name, text: string);
begin
  SetLength(b.KeptNames, Length(b.KeptNames) + 1);
  b.KeptNames[High(b.KeptNames)] := Default(TKeptName);
  b.KeptNames[High(b.KeptNames)].Name := name;
  b.KeptNames[High(b.KeptNames)].Text := SheetsToNumbers(b, text);
end;

begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  fails := 0; checks := 0;
  f := GetTempDir + 'mks-names.xlsx';
  b := TWorkbook.Create; s := b.Add('Data');
  s.Put(1, 1, '10'); s.Put(2, 1, '20'); s.Put(3, 1, '30');
  s.Put(1, 3, '=100*TaxRate');
  s.Put(2, 3, '=SUM(Amounts)');
  s.Put(3, 3, '=Twice+1');
  s.Put(4, 3, '=Title');
  s.Put(5, 3, '=SUM(Amounts)*TaxRate+ROWS(Amounts)');
  s.Put(6, 3, '=Loose');
  Name_('TaxRate', '0.07');
  Name_('Amounts', 'OFFSET(Data!$A$1,0,0,COUNT(Data!$A:$A),1)');
  Name_('Twice', 'Data!$A$2*2');
  Name_('Title', '"Sales "&2026');
  Name_('Loose', 'Data!A1*1');
  SaveXlsx(b, f);
  b.Free;

  left := TStringList.Create;
  b := TWorkbook.Create; b.Add('x');
  LoadXlsx(b, f, left);
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check(N(1, 3) = '7', 'a constant: ' + N(1, 3));
  Check(N(2, 3) = '60', 'a range that sizes itself: ' + N(2, 3));
  Check(N(3, 3) = '41', 'an expression: ' + N(3, 3));
  Check(N(4, 3) = 'Sales 2026', 'text: ' + N(4, 3));
  Check(Abs(StrToFloatDef(N(5, 3), 0) - 7.2) < 1e-9, 'used twice in one formula: ' + N(5, 3));
  Check((N(6, 3) = '#NAME?') and (Pos('names that are not cells', left.Text) > 0), 'a relative one is left alone: ' + N(6, 3));
  b[0].Put(4, 1, '40'); calc.SheetChanged;
  Check(N(2, 3) = '100', 'the range grows: ' + N(2, 3));
  b[0].Put(2, 1, '25'); calc.SheetChanged;
  Check((N(3, 3) = '51') and (N(2, 3) = '105'), 'and what uses the names follows: ' + N(3, 3) + ' ' + N(2, 3));
  InsertRows(b[0], 1, 2);
  calc.Recalc;
  Check((N(5, 3) = '51') and (N(4, 3) = '105'), 'the names move with inserted rows: ' + N(5, 3) + ' ' + N(4, 3));
  b[0].Put(4, 1, '30'); calc.SheetChanged;
  Check(N(5, 3) = '61', 'and are followed where they now are: ' + N(5, 3));
  SaveXlsx(b, f);
  calc.Free; b.Free;
  b := TWorkbook.Create; b.Add('x');
  LoadXlsx(b, f, left);
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  Check(N(5, 3) = '61', 'saved where they moved to: ' + N(5, 3));
  DeleteFile(f);
  WriteLn(checks - fails, '/', checks, ' checks passed');
  if fails > 0 then Halt(1);
end.
