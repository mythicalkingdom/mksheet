{ SPDX-License-Identifier: GPL-3.0-or-later }
program pointing_test;
{$mode objfpc}{$H+}
uses SysUtils, uPointing;
var
  Fails, Total: Integer;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

var
  refs: TRefSpans;
  s, e, caret: Integer;
  t: string;
  none: TRefSpan;
begin
  FillChar(none, SizeOf(none), 0);
  refs := FindReferences('=SUM(A1:B2)+$C$3*Sheet2.D4-''My sheet''.E5:F6');
  Check(Length(refs) = 4, 'four references: ' + IntToStr(Length(refs)));
  Check((refs[0].Start = 6) and (refs[0].Stop = 11) and refs[0].IsRange and (refs[0].R2 = 2) and (refs[0].C2 = 2), 'a range');
  Check(refs[1].AbsC1 and refs[1].AbsR1 and (refs[1].R1 = 3) and (refs[1].C1 = 3), 'an absolute cell');
  Check((refs[2].Sheet = 'Sheet2.') and (refs[2].R1 = 4), 'a sheet prefix');
  Check((refs[3].Sheet = '''My sheet''.') and refs[3].IsRange and (refs[3].C2 = 6), 'a quoted sheet');
  refs := FindReferences('=LOG10(A1)+"B2 text"+TRUE()+x1y+A1B');
  Check((Length(refs) = 1) and (refs[0].R1 = 1), 'function names, strings and names are no references: ' + IntToStr(Length(refs)));
  refs := FindReferences('=XFD1048576+XFE1+A1048577');
  Check(Length(refs) = 1, 'the largest cell, and nothing beyond it');

  Check(CanPoint('=', 2), 'after =');
  Check(CanPoint('=SUM(', 6), 'after (');
  Check(CanPoint('=A1+', 5), 'after an operator');
  Check(CanPoint('=A1+ ', 6), 'after an operator and a space');
  Check(CanPoint('=SUM(A1,', 9), 'after a comma');
  Check(CanPoint('=A1', 4), 'at the end of a reference');
  Check(CanPoint('=A1', 3), 'inside a reference');
  Check(not CanPoint('=A1 ', 5), 'after a reference and a space');
  Check(not CanPoint('=5', 3), 'after a number');
  Check(not CanPoint('hello', 6), 'not a formula');
  Check(not CanPoint('="a+', 5), 'inside text');
  Check(not CanPoint('=SUM', 5), 'after a name');
  Check(CanPoint('=SUM(A1:', 9), 'after a colon');

  PointSpan('=A1+B2', 4, s, e);
  Check((s = 2) and (e = 4), 'the reference at the caret is replaced');
  PointSpan('=A1+', 5, s, e);
  Check((s = 5) and (e = 5), 'nothing at the caret: inserted');

  Check(ReferenceText(2, 3, 2, 3, none, False) = 'C2', 'one cell');
  Check(ReferenceText(5, 4, 2, 1, none, False) = 'A2:D5', 'a block, swapped');
  refs := FindReferences('=$A$1');
  Check(ReferenceText(3, 3, 3, 3, refs[0], True) = '$C$3', 'keeps the dollars of the one it replaces');
  Check(ReferenceText(3, 3, 4, 4, refs[0], True) = '$C$3:$D$4', 'and for a block');
  refs := FindReferences('=Data.A1');
  Check(ReferenceText(3, 3, 3, 3, refs[0], True) = 'Data.C3', 'and the sheet');
  Check(ReferenceText(1, 1, 1, 1, none, False, '''A b''.') = '''A b''.A1', 'a sheet given');

  t := '=A1+B2'; caret := 3;
  Check(CycleReference(t, caret) and (t = '=$A$1+B2') and (caret = 6), 'F4: absolute: ' + t);
  Check(CycleReference(t, caret) and (t = '=A$1+B2'), 'F4: row: ' + t);
  Check(CycleReference(t, caret) and (t = '=$A1+B2'), 'F4: column: ' + t);
  Check(CycleReference(t, caret) and (t = '=A1+B2'), 'F4: back to relative: ' + t);
  t := '=SUM(A1:B2)'; caret := 8;
  Check(CycleReference(t, caret) and (t = '=SUM($A$1:$B$2)'), 'F4 on a range: ' + t);
  t := '=1+2'; caret := 3;
  Check(not CycleReference(t, caret), 'F4 where there is no reference');
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
