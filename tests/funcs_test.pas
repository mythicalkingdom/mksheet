program funcs_test;
{ the functions of Excel and LibreOffice; the results here are those Excel and LibreOffice give }
{$mode objfpc}{$H+}
uses SysUtils, Classes, uSheet, uWorkbook, uCalc, uFormula, uFnCore, uFnOpen, uFnTime, uFnFin, uFuncLib, uLimits, uXlsx, uOds;

const
  Cases: array[0..101, 0..1] of string = (
    ('=IFS(A1>9,"x",A1>4,"mid",TRUE,"low")', 'mid'),
    ('=_xlfn.SWITCH(C2,"apple",1,"pear",2,9)', '2'),
    ('=_xlfn.SWITCH(C4,"apple",1,9)', '9'),
    ('=_xlfn.IFNA(MATCH("zz",C1:C5,0),"no")', 'no'),
    ('=_xlfn.TEXTJOIN("-",TRUE,C1:C5)', 'apple-pear-apple-fig-pear'),
    ('=_xlfn.CONCAT(C1:C2,A1)', 'applepear5'),
    ('=TEXT(B1,"yyyy-mm-dd")', '2024-01-01'),
    ('=TEXT(1234.567,"#,##0.00")', '1,234.57'),
    ('=TEXT(0.256,"0.0%")', '25.6%'),
    ('=VALUE("1,234.50")+1', '1235.5'),
    ('=VALUE("25%")', '0.25'),
    ('=CHAR(65)&CHAR(122)', 'Az'),
    ('=CODE("A")', '65'),
    ('=COUNTBLANK(A1:E5)', '5'),
    ('=_xlfn.MAXIFS(A1:A5,C1:C5,"apple")', '9'),
    ('=_xlfn.MINIFS(A1:A5,C1:C5,"pear")', '3'),
    ('=RANK(5,A1:A5)', '3'),
    ('=RANK(5,A1:A5,1)', '3'),
    ('=_xlfn.RANK.EQ(9,A1:A5)', '1'),
    ('=_xlfn.RANK.AVG(3,A1:A5)', '4'),
    ('=PERCENTILE(A1:A5,0.3)', '3.4'),
    ('=_xlfn.PERCENTILE.INC(A1:A5,0.9)', '8.2'),
    ('=QUARTILE(A1:A5,1)', '3'),
    ('=MODE(1,2,2,3,3,3)', '3'),
    ('=_xlfn.STDEV.S(A1:A5)', '3.16227766017'),
    ('=_xlfn.STDEV.P(A1:A5)', '2.82842712475'),
    ('=_xlfn.VAR.S(A1:A5)', '10'),
    ('=_xlfn.VAR.P(A1:A5)', '8'),
    ('=CEILING(4.3,2)', '6'),
    ('=CEILING(-4.3,-2)', '-6'),
    ('=FLOOR(4.3,2)', '4'),
    ('=FLOOR(-4.3,-2)', '-4'),
    ('=CEILING(2.5,0.1)', '2.5'),
    ('=_xlfn.CEILING.MATH(-4.3)', '-4'),
    ('=_xlfn.CEILING.MATH(-4.3,2,1)', '-6'),
    ('=_xlfn.FLOOR.MATH(-4.3)', '-5'),
    ('=_xlfn.FLOOR.MATH(6.7,2)', '6'),
    ('=MROUND(10,3)', '9'),
    ('=MROUND(1.25,0.5)', '1.5'),
    ('=EVEN(3)', '4'),
    ('=EVEN(-1)', '-2'),
    ('=ODD(2)', '3'),
    ('=ODD(0)', '1'),
    ('=QUOTIENT(-7,2)', '-3'),
    ('=GCD(24,36,60)', '12'),
    ('=LCM(4,6,10)', '60'),
    ('=SUMSQ(A1:A3)', '115'),
    ('=EDATE(B1,1)', '45323'),
    ('=EDATE(45322,1)', '45351'),
    ('=EOMONTH(B1,1)', '45351'),
    ('=EOMONTH(B1,-1)', '45291'),
    ('=_xlfn.DAYS(B2,B1)', '59'),
    ('=NETWORKDAYS(B1,B3)', '87'),
    ('=NETWORKDAYS(B3,B1)', '-87'),
    ('=NETWORKDAYS(B1,B3,B2)', '86'),
    ('=WORKDAY(B1,10)', '45306'),
    ('=WORKDAY(B1,-10)', '45278'),
    ('=WORKDAY(B1,45,B2:B3)', '45356'),
    ('=DATEDIF(B1,B5,"y")', '0'),
    ('=DATEDIF(B1,B5,"m")', '7'),
    ('=DATEDIF(B1,B5,"d")', '243'),
    ('=DATEDIF(B1,B5,"ym")', '7'),
    ('=DATEDIF(B1,B5,"md")', '30'),
    ('=DATEDIF(B1,B5,"yd")', '243'),
    ('=WEEKNUM(B2)', '9'),
    ('=WEEKNUM(B2,2)', '9'),
    ('=_xlfn.ISOWEEKNUM(B1)', '1'),
    ('=_xlfn.ISOWEEKNUM(44927)', '52'),
    ('=YEARFRAC(B1,B5)', '0.666666666667'),
    ('=YEARFRAC(B1,B5,1)', '0.66393442623'),
    ('=YEARFRAC(B1,46500,1)', '3.30732375086'),
    ('=YEARFRAC(B1,B5,2)', '0.675'),
    ('=YEARFRAC(B1,B5,3)', '0.665753424658'),
    ('=YEARFRAC(B1,B5,4)', '0.663888888889'),
    ('=PMT(0.05/12,360,200000)', '-1073.64324602'),
    ('=PMT(0.05/12,360,200000,0,1)', '-1069.1882948'),
    ('=PMT(0,10,1000)', '-100'),
    ('=PV(0.08,20,500)', '-4909.07370372'),
    ('=FV(0.06/12,10,-200,-500,1)', '2581.40337406'),
    ('=NPER(0.01,-100,1000)', '10.5886444594'),
    ('=RATE(48,-200,8000)', '0.0077014724882'),
    ('=IPMT(0.1/12,1,36,8000)', '-66.6666666667'),
    ('=IPMT(0.1/12,5,36,8000,0,1)', '-59.7065275849'),
    ('=PPMT(0.1/12,3,36,8000)', '-194.675307984'),
    ('=NPV(0.1,D2:D5)+D1', '166.245475036'),
    ('=IRR(D1:D5)', '0.174442808859'),
    ('=XNPV(0.09,D1:D5,B1:B5)', '419.260540298'),
    ('=XIRR(D1:D5,B1:B5)', '1.65125600575'),
    ('=SUM(OFFSET(A1,1,0,3,1))', '13'),
    ('=OFFSET(A1,2,0)', '9'),
    ('=SUM(OFFSET(A3,-2,0,3))', '17'),
    ('=OFFSET(A1,,2)', 'apple'),
    ('=SUM(INDIRECT("A2:A4"))', '13'),
    ('=INDIRECT("C"&3)', 'apple'),
    ('=INDIRECT("Sheet1!A"&2)*10', '30'),
    ('=ROWS(INDIRECT("A1:A5"))', '5'),
    ('=VLOOKUP("fig",OFFSET(C1,0,0,5,2),2,FALSE)', '500'),
    ('=ADDRESS(3,2)', '$B$3'),
    ('=ADDRESS(3,28,4)', 'AB3'),
    ('=ADDRESS(1,1,2,TRUE,"My sheet")', '''My sheet''!A$1'),
    ('=SUM(A1:A5,OFFSET(A1,0,0))', '30'),
    ('=MAX(OFFSET(A1,0,0,COUNT(A1:A5),1))', '9'));
  Data: array[0..4, 0..3] of string = (
    ('5', '45292', '''apple', '-1000'), ('3', '45351', '''pear', '300'), ('9', '45412', '''apple', '420'),
    ('1', '45473', '''fig', '500'), ('7', '45535', '''pear', '250'));

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

function Shown(x: TCell): string;
begin
  if x = nil then Result := '<none>'
  else if x.Formula = nil then Result := 'NOTREAD ' + x.Raw
  else if x.Val.Kind = vkNum then Result := FloatToStrF(x.Val.Num, ffGeneral, 12, 0)
  else if x.Val.Kind = vkStr then Result := x.Val.Str
  else if x.Val.Kind = vkNA then Result := '#N/A' else Result := '#ERR';
end;

procedure CheckAll(b: TWorkbook; const how: string);
var
  c: TCalc;
  i: Integer;
  got: string;
begin
  c := TCalc.CreateBook(b);
  c.Recalc;
  for i := 0 to High(Cases) do
  begin
    got := Shown(b[0].Find(i + 1, 7));
    Check(got = Cases[i, 1], how + Cases[i, 0] + ' gives ' + got + ', not ' + Cases[i, 1]);
  end;
  c.Free;
end;

var
  b, w: TWorkbook;
  s: TSheet;
  c: TCalc;
  i, k: Integer;
  path: string;
  ext: string;

  procedure Is_(row, col: Integer; const want: string);
  begin
    Check(Shown(s.Find(row, col)) = want, s.Find(row, col).Raw + ' gives ' + Shown(s.Find(row, col)) + ', not ' + want);
  end;

begin
  FormulaDialect := fdOpen; MaxRow := HardMaxRow; MaxCol := HardMaxCol;
  total := 0; bad := 0;
  b := TWorkbook.Create;
  s := b.Add('Sheet1');
  for i := 0 to 4 do
    for k := 0 to 3 do s.Put(i + 1, k + 1, Data[i, k]);
  for i := 0 to High(Cases) do s.Put(i + 1, 7, Cases[i, 0]);
  CheckAll(b, '');
  { written to both kinds of file and read again }
  for ext in ['.xlsx', '.ods'] do
  begin
    path := GetTempDir + 'funcs' + IntToStr(GetProcessID) + ext;
    b.Activate;
    if ext = '.ods' then SaveOds(b, path) else SaveXlsx(b, path);
    w := TWorkbook.Create;
    w.Add('x');
    if ext = '.ods' then LoadOds(w, path) else LoadXlsx(w, path);
    CheckAll(w, ext + ': ');
    w.Free;
    DeleteFile(path);
  end;
  b.Activate;
  c := TCalc.CreateBook(b);
  { a running total with OFFSET reaches the cell above without going round in a circle }
  s.Put(1, 10, '=A1');
  for i := 2 to 5 do s.Put(i, 10, '=OFFSET(J' + IntToStr(i) + ';-1;0)+A' + IntToStr(i));
  c.Recalc;
  Is_(5, 10, '25');
  { INDIRECT of a cell that is worked out after it, and changes followed }
  s.Put(1, 12, '=INDIRECT("L3")*2');
  s.Put(3, 12, '=M1+1');
  s.Put(1, 13, '10');
  c.Recalc;
  Is_(1, 12, '22');
  s.Put(1, 13, '20');
  c.RecalcChanged;
  Is_(1, 12, '42');
  { an array formula over a range INDIRECT names, with a cell there worked out on the way }
  s.Put(1, 15, '=ARRAYFORMULA(SUM(INDIRECT("P1:P2")*2))');
  s.Put(1, 16, '=A1+A2');
  s.Put(2, 16, '=SUM(A1:A2)');
  c.Recalc;
  Is_(1, 15, '32');
  { left out arguments are kept as written }
  s.Put(1, 17, '=SUM(OFFSET(A1;0;0;;1))');
  Check(s.Find(1, 17).Formula.Text = '=SUM(OFFSET(A1;0;0;;1))', 'written back: ' + s.Find(1, 17).Formula.Text);
  { what cannot be }
  s.Put(1, 18, '=OFFSET(A1;-1;0)');
  s.Put(2, 18, '=INDIRECT("nonsense(")');
  s.Put(3, 18, '=PMT(0.1;0;100)');
  s.Put(4, 18, '=IRR(A1:A5)');
  c.Recalc;
  for i := 1 to 4 do Is_(i, 18, '#ERR');
  c.Free;
  b.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
