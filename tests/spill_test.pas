program spill_test;
{ formulas whose result takes as many cells as it needs }
{$mode objfpc}{$H+}
uses SysUtils, uSheet, uWorkbook, uCalc, uFormula, uLimits, uEditOps, uArray, uXlsx;

var
  total, bad: Integer;
  b, w: TWorkbook;
  c, k: TCalc;
  s: TSheet;
  dir: string;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Shown(sh: TSheet; r, col: Integer): string;
var
  x: TCell;
begin
  x := sh.Find(r, col);
  if (x = nil) or (x.Raw = '') then exit('-');
  if x.Formula = nil then exit(x.Raw);
  case x.Val.Kind of
    vkNum: Result := FloatToStr(x.Val.Num);
    vkStr: Result := x.Val.Str;
  else
    Result := ErrText(x.Val);
  end;
end;

{ the cells of a column from a row down }
function Down(sh: TSheet; r, col, n: Integer): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to n - 1 do Result := Result + Shown(sh, r + i, col) + ' ';
  Result := Trim(Result);
end;

procedure Is_(const got, want, what: string);
begin
  Check(got = want, what + ': ' + got + ', not ' + want);
end;

procedure Put(r, col: Integer; const raw: string);
begin
  s.Put(r, col, raw);
  c.RecalcChanged;
end;

var
  i: Integer;
begin
  FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  b.Add('S');
  s := b[0];
  c := TCalc.CreateBook(b);
  for i := 1 to 5 do s.Put(i, 1, IntToStr((i * 3) mod 7));        { 3 6 2 5 1 }
  c.Recalc;

  Put(1, 3, '=SPILLFORMULA(SORT(A1:A5))');
  Is_(Down(s, 1, 3, 6), '1 2 3 5 6 -', 'sorted');
  Put(1, 4, '=SUM(C1:C5)');
  Is_(Shown(s, 1, 4), '17', 'a formula reading the block');

  Put(1, 5, '=SPILLFORMULA(FILTER(A1:A5;A1:A5>2))');
  Is_(Down(s, 1, 5, 4), '3 6 5 -', 'filtered');
  Put(3, 1, '9');
  Is_(Down(s, 1, 5, 5), '3 6 9 5 -', 'the block grows');
  Is_(Down(s, 1, 3, 5), '1 3 5 6 9', 'and the sorted one follows');
  Put(1, 1, '0');
  Put(2, 1, '0');
  Is_(Down(s, 1, 5, 4), '9 5 - -', 'the block shrinks');

  Put(1, 7, '=SPILLFORMULA(SEQUENCE(3))');
  Put(2, 7, 'x');
  Is_(Down(s, 1, 7, 3), '#SPILL! x -', 'something in the way');
  Put(2, 7, '');
  Is_(Down(s, 1, 7, 3), '1 2 3', 'out of the way again');
  Put(1, 7, '');
  Is_(Down(s, 1, 7, 3), '- - -', 'the formula deleted takes its block along');

  Put(1, 9, '=SPILLFORMULA(SEQUENCE(2;2)*10)');
  Is_(Down(s, 1, 9, 2) + '/' + Down(s, 1, 10, 2), '10 30/20 40', 'worked on');

  { one cell of a block copied away is its value }
  CopyRange(s, NormRange(2, 3, 2, 3), NormRange(10, 3, 10, 3));
  c.RecalcChanged;
  Is_(Shown(s, 10, 3), Shown(s, 2, 3), 'a copied part');
  Check(s.Find(10, 3).Formula = nil, 'a copied part is no formula');

  { rows inserted inside a block: it is made again }
  InsertRows(s, 2, 1);
  c.Recalc;
  Is_(Down(s, 1, 9, 3), '10 30 -', 'after inserting a row');

  dir := GetTempDir + 'spill' + IntToStr(GetProcessID) + PathDelim;
  if ParamCount > 0 then dir := IncludeTrailingPathDelimiter(ParamStr(1));
  ForceDirectories(dir);
  SaveXlsx(b, dir + 's.xlsx');
  w := TWorkbook.Create;
  w.Add('x');
  LoadXlsx(w, dir + 's.xlsx');
  k := TCalc.CreateBook(w);
  k.Recalc;
  Check((w[0].Find(1, 3) <> nil) and (w[0].Find(1, 3).Formula <> nil) and w[0].Find(1, 3).Formula.IsSpill,
    'read back as a spilling formula');
  Is_(Down(w[0], 1, 3, 6), Down(s, 1, 3, 6), 'read back');
  k.Free;
  w.Free;
  if ParamCount = 0 then begin DeleteFile(dir + 's.xlsx'); RemoveDir(dir); end;

  c.Free;
  b.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
