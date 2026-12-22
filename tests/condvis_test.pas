program condvis_test;
{ formula conditions, colour scales, data bars and icon sets, on screen and through .ods }
{$mode objfpc}{$H+}
uses SysUtils, uSheet, uWorkbook, uStyles, uCalc, uCondFmt, uEditOps, uOds, uLimits, uFormula;
var
  fails, total: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

var
  sh_: TSheet;

{ the rows of A1:A7 that meet the condition }
function Which(op: Integer; const v1, v2: string): string;
var
  q: TCondRule;
  r: Integer;
begin
  q := NewCondRule(NormRange(1, 1, 7, 1), op, v1, v2);
  Result := '';
  for r := 1 to 7 do
    if CondMeets(sh_, r, 1, q) then Result := Result + IntToStr(r);
end;

procedure Run(const name: string);
var
  b, b2: TWorkbook;
  s, s2: TSheet;
  calc: TCalc;
  q: TCondRule;
  cache: TCondCache;
  v: TCondVisual;
  i: Integer;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  s := b.Add('One');
  s2 := b.Add('Two words');
  for i := 1 to 5 do
  begin
    s2.Put(i, 1, IntToStr(i * 10));       { 10 .. 50 }
    s2.Put(i, 2, IntToStr(30));
  end;
  calc := TCalc.CreateBook(b);
  calc.Recalc;
  q := NewCondRule(NormRange(1, 1, 5, 2), coFormula, '=$A1>$B1', '');
  q.BackColor := $112233;
  s2.Layout.AddCond(q);
  Check(CondFormulaAt(q, 3, 2) = '=$A3>$B3', 'the formula moves with the cell: ' + CondFormulaAt(q, 3, 2));
  Check(CondRuleAt(s2, 1, 1, calc) = -1, 'false for the first row');
  Check((CondRuleAt(s2, 4, 1, calc) = 0) and (CondRuleAt(s2, 5, 2, calc) = 0), 'true for the rows where it holds, on the second sheet');
  q := NewCondRule(NormRange(1, 1, 5, 1), coScale, '', ''); q.Low := $000000; q.Mid := -1; q.High := $FF0000;
  s2.Layout.AddCond(q);
  q := NewCondRule(NormRange(1, 1, 5, 1), coBar, '', ''); q.Low := $0000FF;
  s2.Layout.AddCond(q);
  q := NewCondRule(NormRange(1, 1, 5, 1), coIcons, '', ''); q.IconSet := 1;
  s2.Layout.AddCond(q);
  cache := TCondCache.Create;
  v := CondVisualAt(s2, 1, 1, cache);
  Check((v.ScaleColor = 0) and (Abs(v.Bar - 0.2) < 0.001) and (v.Icon = 0) and (v.IconSet = 1), 'the lowest cell');
  v := CondVisualAt(s2, 3, 1, cache);
  Check((v.ScaleColor = $800000) and (v.Icon = 1), 'the middle cell');
  v := CondVisualAt(s2, 5, 1, cache);
  Check((v.ScaleColor = $FF0000) and (v.Bar = 1) and (v.Icon = 2), 'the highest cell');
  v := CondVisualAt(s2, 5, 2, cache);
  Check((v.ScaleColor = -1) and (v.Bar < 0) and (v.Icon < 0), 'nothing outside the range');
  cache.Free;

  SaveOds(b, name);
  b2 := TWorkbook.Create;
  b2.Add('x');
  LoadOds(b2, name);
  with b2[1].Layout do
  begin
    Check(CondCount = 4, 'four rules read back: ' + IntToStr(CondCount));
    if CondCount = 4 then
    begin
      Check((Cond(0).Op = coFormula) and (Cond(0).V1 = '=$A1>$B1') and (Cond(0).BackColor = $112233), 'formula rule: ' + Cond(0).V1);
      Check((Cond(1).Op = coScale) and (Cond(1).Low = 0) and (Cond(1).Mid = -1) and (Cond(1).High = $FF0000), 'colour scale');
      Check((Cond(2).Op = coBar) and (Cond(2).Low = $0000FF), 'data bar');
      Check((Cond(3).Op = coIcons) and (Cond(3).IconSet = 1), 'icon set');
    end;
  end;
  b2.Free;

  { the conditions that look at the whole range }
  s := b.Add('Three');
  sh_ := s;
  s.Put(1, 1, '5'); s.Put(2, 1, '7'); s.Put(3, 1, '7'); s.Put(4, 1, '''Ann'); s.Put(5, 1, '''ann'); s.Put(6, 1, '''Bo'); s.Put(7, 1, '30');
  calc.Recalc;
  cache := TCondCache.Create;
  Check(Which(coTop, '1', '') = '7', 'the highest: ' + Which(coTop, '1', ''));
  Check(Which(coTop, '2', '') = '237', 'ties come along: ' + Which(coTop, '2', ''));
  Check(Which(coBottom, '1', '') = '1', 'the lowest');
  Check(Which(coTop, '50', '%') = '237', 'the highest half of four numbers: ' + Which(coTop, '50', '%'));
  Check(Which(coAbove, '', '') = '7', 'above the average: ' + Which(coAbove, '', ''));
  Check(Which(coBelow, '', '') = '123', 'below it');
  Check(Which(coDuplicate, '', '') = '2345', 'duplicates, texts whatever their case: ' + Which(coDuplicate, '', ''));
  Check(Which(coUnique, '', '') = '167', 'there only once: ' + Which(coUnique, '', ''));
  q := NewCondRule(NormRange(1, 1, 7, 1), coIcons, '', ''); q.IconSet := 13;       { five arrows over 5 .. 30 }
  s.Layout.AddCond(q);
  Check((CondVisualAt(s, 1, 1, cache).Icon = 0) and (CondVisualAt(s, 7, 1, cache).Icon = 4) and (CondVisualAt(s, 2, 1, cache).Icon = 0),
    'five signs');
  cache.Free;

  InsertRows(s2, 1, 2);
  Check(s2.Layout.Cond(0).V1 = '=$A3>$B3', 'the formula follows inserted rows: ' + s2.Layout.Cond(0).V1);
  calc.Free;
  b.Free;
end;

begin
  if ParamCount > 0 then Run(ParamStr(1)) else Run(GetTempDir + 'condvis_test.ods');
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
