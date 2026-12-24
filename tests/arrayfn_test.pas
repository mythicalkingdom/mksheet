{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Functions giving or taking blocks, entered as array formulas: the figures are what Excel itself gave. }
program arrayfn_test;
{$mode objfpc}{$H+}

uses SysUtils, Math, uSheet, uWorkbook, uCalc, uFormula, uStyles, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits;

var
  Fails, Total: Integer;
  b: TWorkbook;
  s: TSheet;
  c: TCalc;

{ the block of a formula, its cells given row by row; a number, or text }
procedure Gives(const f: string; rows, cols: Integer; const want: array of string);
var
  r, q: Integer;
  cell: TCell;
  d: Double;
  ok: Boolean;
  w: string;
begin
  Inc(Total);
  for r := 0 to rows - 1 do
    for q := 0 to cols - 1 do
      s.Put(1 + r, 12 + q, Format('=ARRAYFORMULA(%s;%d;%d;%d;%d)', [f, rows, cols, r, q]));
  c.Recalc;
  ok := True;
  for r := 0 to rows - 1 do
    for q := 0 to cols - 1 do
    begin
      cell := s.Find(1 + r, 12 + q);
      w := want[r * cols + q];
      if w = '#' then ok := ok and (cell.Val.Kind in [vkErr, vkNA])
      else if TryStrToFloat(w, d) then ok := ok and (cell.Val.Kind = vkNum) and (Abs(cell.Val.Num - d) <= 1e-7 * Max(1, Abs(d)))
      else ok := ok and (cell.Val.Str = w);
    end;
  if not ok then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', f);
  end;
  for r := 0 to rows - 1 do
    for q := 0 to cols - 1 do s.Put(1 + r, 12 + q, '');
end;

const
  A: array[1..10] of Integer = (3,4,5,8,9,1,2,4,5,6);
  BB: array[1..9] of Integer = (6,19,3,2,14,4,5,17,1);
var
  i: Integer;
begin
  MaxCol := HardMaxCol; MaxRow := HardMaxRow; FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  s := b.Add('x');
  c := TCalc.CreateBook(b);
  for i := 1 to 10 do s.Put(i, 1, IntToStr(A[i]));
  for i := 1 to 9 do s.Put(i, 2, IntToStr(BB[i]));
  s.Put(1,3,'58'); s.Put(1,4,'35'); s.Put(2,3,'11'); s.Put(2,4,'25'); s.Put(3,3,'10'); s.Put(3,4,'23');
  s.Put(1,5,'45.35'); s.Put(1,6,'47.65'); s.Put(2,5,'17.56'); s.Put(2,6,'18.44'); s.Put(3,5,'16.09'); s.Put(3,6,'16.91');
  s.Put(1,7,'0.2'); s.Put(2,7,'0.3'); s.Put(3,7,'0.1'); s.Put(4,7,'0.4');
  s.Put(1,8,'''text');
  for i := 1 to 9 do begin s.Put(i, 8, IntToStr((i * 7) mod 11)); s.Put(i, 9, IntToStr((i * i) mod 13)); end;
  s.Put(1,4,'2'); s.Put(2,4,'7'); s.Put(3,4,'1'); s.Put(1,5,'4'); s.Put(2,5,'1'); s.Put(3,5,'8'); s.Put(1,6,'9'); s.Put(2,6,'3'); s.Put(3,6,'2');
  s.Put(1,7,'2'); s.Put(2,7,'4'); s.Put(3,7,'7'); s.Put(1,10,'2'); s.Put(2,10,'11'); s.Put(3,10,'12');
  Gives('TRANSPOSE(A1:C2)', 3, 2, ['3', '4', '6', '19', '58', '11']);
  Gives('MMULT(A1:C2;A1:B3)', 2, 2, ['323', '306', '143', '418']);
  Gives('MINVERSE(D1:F3)', 3, 3, ['-5.4054054054054057E-2', '0.15724815724815724', '7.3710073710073721E-3', '-2.7027027027027032E-2', '-1.2285012285012286E-2', '0.14004914004914007', '0.13513513513513514', '-2.9484029484029482E-2', '-6.3882063882063897E-2']);
  Gives('MDETERM(D1:F3)', 1, 1, ['406.99999999999994']);
  Gives('MUNIT(3)', 3, 3, ['1', '0', '0', '0', '1', '0', '0', '0', '1']);
  Gives('FREQUENCY(A1:A10;G1:G3)', 4, 1, ['2', '3', '3', '2']);
  Gives('LINEST(B1:B9;A1:A9)', 1, 3, ['0.26844262295081972', '6.6659836065573774', '#']);
  Gives('LINEST(B1:B9;H1:I9;TRUE;TRUE)', 5, 3, ['7.0871322492715397E-2', '-1.810069868721998', '17.641977629476457', '0.36255134637028069', '0.49460177799301097', '4.6007965842876306', '0.72171629125307923', '4.1809496087513054', '#', '7.7803651658541266', '6', '#', '272.00685110338276', '104.88203778550614', '#']);
  Gives('LINEST(B1:B9;A1:A9;FALSE;TRUE)', 5, 2, ['1.4024896265560165', '0', '0.49002418975776313', '#', '0.50591408087079359', '7.607221127192787', '8.191515868534502', '8', '474.04149377593359', '462.95850622406641']);
  Gives('LOGEST(B1:B9;A1:A9)', 1, 2, ['0.99202565206485238', '5.4886980496597815']);
  Gives('TREND(B1:B9;A1:A9;J1:J3)', 3, 1, ['7.2028688524590168', '9.6188524590163951', '9.8872950819672134']);
  Gives('TREND(B1:B9;A1:A9)', 9, 1, ['7.4713114754098369', '7.7397540983606561', '8.0081967213114762', '8.8135245901639347', '9.0819672131147549', '6.9344262295081975', '7.2028688524590168', '7.7397540983606561', '8.0081967213114762']);
  Gives('TREND(B1:B9;H1:I9;H1:I3)', 3, 1, ['5.0423598709151864', '12.495253313281324', '0.17912084469091383']);
  Gives('GROWTH(B1:B9;A1:A9;J1:J3)', 3, 1, ['5.4015095012857586', '5.0259859011015884', '4.9859069408090573']);
  Gives('SORT(A1:A10)', 10, 1, ['1', '2', '3', '4', '4', '5', '5', '6', '8', '9']);
  Gives('SORT(A1:B9;2;-1)', 9, 2, ['4', '19', '4', '17', '9', '14', '3', '6', '2', '5', '1', '4', '5', '3', '8', '2', '5', '1']);
  Gives('SORTBY(A1:B9;A1:A9;1;B1:B9;-1)', 9, 2, ['1', '4', '2', '5', '3', '6', '4', '19', '4', '17', '5', '3', '5', '1', '8', '2', '9', '14']);
  Gives('UNIQUE(A1:A10)', 8, 1, ['3', '4', '5', '8', '9', '1', '2', '6']);
  Gives('UNIQUE(A1:A10;FALSE;TRUE)', 6, 1, ['3', '8', '9', '1', '2', '6']);
  Gives('FILTER(A1:B9;A1:A9>4)', 5, 2, ['5', '3', '8', '2', '9', '14', '5', '1', '#', '#']);
  Gives('FILTER(A1:A9;A1:A9>99;"none")', 1, 1, ['none']);
  Gives('SEQUENCE(3;2;5;2)', 3, 2, ['5', '7', '9', '11', '13', '15']);
  Gives('VSTACK(A1:B2;C1:C2)', 4, 2, ['3', '6', '4', '19', '58', '#', '11', '#']);
  Gives('HSTACK(A1:B2;C1:C2)', 2, 3, ['3', '6', '58', '4', '19', '11']);
  Gives('TAKE(A1:C9;2;-2)', 2, 2, ['6', '58', '19', '11']);
  Gives('DROP(A1:C3;1;1)', 2, 2, ['19', '11', '3', '10']);
  Gives('CHOOSECOLS(A1:C3;3;1)', 3, 2, ['58', '3', '11', '4', '10', '5']);
  Gives('CHOOSEROWS(A1:C3;-1;1)', 2, 3, ['5', '3', '10', '3', '6', '58']);
  Gives('TOCOL(A1:C2)', 6, 1, ['3', '6', '58', '4', '19', '11']);
  Gives('TOROW(A1:C2;0;TRUE)', 1, 6, ['3', '4', '6', '19', '58', '11']);
  Gives('SUM(FILTER(A1:A9;A1:A9>4))', 1, 1, ['27']);
  Gives('SUM(MMULT(A1:C2;A1:B3))', 1, 1, ['1190']);
  Gives('INDEX(SORT(A1:A10;1;-1);2)', 1, 1, ['8']);
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
