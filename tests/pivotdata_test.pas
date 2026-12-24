program pivotdata_test;
{ GETPIVOTDATA reads the totals of a pivot table }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uPivot, uLimits;
var
  book: TWorkbook;
  data, out_: TSheet;
  calc: TCalc;
  def: TPivotDef;
  grid: TPivotGrid;
  passed, total: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL: ', what);
end;

procedure Line(r: Integer; const a, b, c: string);
begin
  data.Put(r, 1, a); data.Put(r, 2, b); data.Put(r, 3, c);
end;

function Ask(r: Integer; const f: string): TValue;
begin
  out_.Put(r, 10, f);
  calc.Recalc;
  Result := out_.Find(r, 10).Val;
end;

var
  v: TValue;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  book := TWorkbook.Create;
  data := book.Add('Data');
  out_ := book.Add('Out');
  Line(1, '''Region', '''Kind', '''Amount');
  Line(2, '''North', '''a', '10');
  Line(3, '''South', '''a', '20');
  Line(4, '''North', '''b', '5');
  Line(5, '''North', '''a', '1');
  calc := TCalc.CreateBook(book);
  calc.Recalc;
  def := Default(TPivotDef);
  def.Name := 'p';
  def.SourceSheet := data.SheetId; def.SR1 := 1; def.SC1 := 1; def.SR2 := 5; def.SC2 := 3;
  def.R := 1; def.C := 1;
  SetLength(def.RowFields, 1); def.RowFields[0] := 'Region';
  SetLength(def.ColFields, 1); def.ColFields[0] := 'Kind';
  SetLength(def.Values, 1); def.Values[0].Field := 'Amount'; def.Values[0].Func := pfSum;
  Check(PivotCompute(book, def, grid) = '', 'computes');
  Check(PivotWrite(out_, def, grid) = '', 'writes');
  SetLength(out_.Layout.Pivots, 1);
  out_.Layout.Pivots[0] := def;
  v := Ask(1, '=GETPIVOTDATA("Amount";A1)');
  Check((v.Kind = vkNum) and (v.Num = 36), 'grand total');
  v := Ask(2, '=GETPIVOTDATA("Sum of Amount";$A$1;"Region";"north")');
  Check((v.Kind = vkNum) and (v.Num = 16), 'one item');
  v := Ask(3, '=GETPIVOTDATA("Amount";A1;"Region";"North";"Kind";"a")');
  Check((v.Kind = vkNum) and (v.Num = 11), 'two items');
  Check(Ask(4, '=GETPIVOTDATA("Amount";A1;"Region";"East")').Kind = vkErr, 'no such item');
  Check(Ask(5, '=GETPIVOTDATA("Cost";A1)').Kind = vkErr, 'no such data field');
  Check(Ask(6, '=GETPIVOTDATA("Amount";H1)').Kind = vkErr, 'not a pivot table');
  data.Put(2, 3, '100');
  calc.RecalcChanged;
  Check(out_.Find(1, 10).Val.Num = 126, 'follows the data');
  WriteLn(passed, '/', total, ' checks passed');
  calc.Free;
  book.Free;
  if passed <> total then Halt(1);
end.
