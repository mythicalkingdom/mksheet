{ SPDX-License-Identifier: GPL-3.0-or-later }
{ Macros: the VBA language, and the Excel objects over a workbook. }
program vba_test;
{$mode objfpc}{$H+}

uses SysUtils, Classes, uLimits, uSheet, uStyles, uWorkbook, uCalc, uFormula, uFuncLib, uFnOpen,
  uVbaValue, uVbaRun, uVbaExcel, uVbaProj, uFilter, uXlsx;

var
  Fails, Total: Integer;
  k: Integer;
  book: TWorkbook;
  calc: TCalc;
  host: TExcelHost;
  run: TVbaRunner;
  sh: TSheet;

procedure Check(cond: Boolean; const what: string);
begin
  Inc(Total);
  if not cond then
  begin
    Inc(Fails);
    WriteLn('FAIL: ', what);
  end;
end;

procedure Same(const got, want, what: string);
begin
  Check(got = want, what + ': got "' + got + '", wanted "' + want + '"');
end;

procedure Fresh(const source: string);
begin
  run.Free;
  host.Free;
  calc.Free;
  book.Free;
  book := TWorkbook.Create;
  sh := book.Add('Data');
  calc := TCalc.CreateBook(book);
  host := TExcelHost.Create(book, calc, sh);
  run := TVbaRunner.Create(host);
  host.Pool := run.Pool;
  run.AddModule('Module1', source);
end;

{ the source, run as Sub Main; '' when it ran to its end }
function Go(const source: string; const extra: string = ''): string;
begin
  Fresh('Sub Main()' + #10 + source + #10 + 'End Sub' + #10 + extra);
  if run.Execute('Main') then Result := '' else Result := Format('line %d: %s', [run.ErrorLine, run.ErrorText]);
end;

procedure Ok(const source, what: string; const extra: string = '');
var
  e: string;
begin
  e := Go(source, extra);
  Check(e = '', what + ': ' + e);
end;

{ the value of a VBA expression, as text }
function Value(const expr: string; const before: string = ''; const extra: string = ''): string;
var
  e: string;
begin
  e := Go(before + #10 + 'Debug.Print ' + expr, extra);
  if e <> '' then exit(e);
  if host.Output.Count = 0 then exit('(nothing)');
  Result := host.Output[host.Output.Count - 1];
end;

procedure Expr(const e, want: string);
begin
  Same(Value(e), want, e);
end;

function Raw(r, c: Integer): string;
begin
  if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
end;

function Shown(r, c: Integer): string;
var
  cell: TCell;
begin
  calc.Recalc;
  cell := sh.Find(r, c);
  if cell = nil then exit('');
  if cell.Formula = nil then exit(cell.Raw);
  if cell.Val.Kind = vkStr then Result := cell.Val.Str else Result := FloatToStr(cell.Val.Num);
end;

procedure Language;
begin
  Expr('1 + 2 * 3', '7');
  Expr('(1 + 2) * 3', '9');
  Expr('7 / 2', '3.5');
  Expr('7 \ 2', '3');
  Expr('7 Mod 3', '1');
  Expr('2 ^ 10', '1024');
  Expr('-2 ^ 2', '-4');
  Expr('"a" & "b" & 1', 'ab1');
  Expr('"5" + 2', '7');
  Expr('1 = 1 And Not 2 = 3', 'True');
  Expr('"abc" Like "a*"', 'True');
  Expr('"a1" Like "?#"', 'True');
  Expr('Left("hello", 2) & Mid("hello", 3, 2) & Right("hello", 2)', 'helllo');
  Expr('InStr("banana", "na")', '3');
  Expr('InStrRev("banana", "na")', '5');
  Expr('UCase(Trim("  x "))', 'X');
  Expr('Replace("a-b-c", "-", "+")', 'a+b+c');
  Expr('Join(Split("a,b,c", ","), "|")', 'a|b|c');
  Expr('Len("h' + #$C3#$A9 + 'llo")', '5');
  Expr('Round(2.5) & Round(3.5) & Int(-1.5) & Fix(-1.5)', '24-2-1');
  Expr('Val("12.5 apples")', '12.5');
  Expr('CLng("42") + 1', '43');
  Expr('IIf(2 > 1, "yes", "no")', 'yes');
  Expr('Format(1234.5, "#,##0.00")', '1,234.50');
  Expr('Year(DateSerial(2026, 14, 1)) & "-" & Month(DateSerial(2026, 14, 1))', '2027-2');
  Expr('DateDiff("d", #1/1/2026#, #3/1/2026#)', '59');
  Expr('TypeName("x") & TypeName(2) & TypeName(2.5)', 'StringLongDouble');
  Expr('IsNumeric("1e3") & IsNumeric("x")', 'TrueFalse');
  Expr('vbYes + &H10', '22');

  Same(Value('s', 'Dim i As Long, s As Long' + #10 + 'For i = 1 To 10' + #10 + 's = s + i' + #10 + 'Next i'), '55', 'For');
  Same(Value('s', 'For i = 10 To 1 Step -3' + #10 + 's = s & i & " "' + #10 + 'Next'), '10 7 4 1 ', 'For with Step');
  Same(Value('n', 'n = 0' + #10 + 'Do While n < 5' + #10 + 'n = n + 1' + #10 + 'If n = 3 Then Exit Do' + #10 + 'Loop'), '3', 'Do and Exit Do');
  Same(Value('n', 'Do' + #10 + 'n = n + 1' + #10 + 'Loop Until n >= 4'), '4', 'Loop Until');
  Same(Value('n', 'While n < 3: n = n + 1: Wend'), '3', 'While, and colons');
  Same(Value('s', 'For Each w In Array("a", "b")' + #10 + 's = s & w' + #10 + 'Next w'), 'ab', 'For Each');
  Same(Value('s', 'For i = 1 To 6' + #10 + 'Select Case i' + #10 + 'Case 1, 2: s = s & "a"' + #10 + 'Case 3 To 4: s = s & "b"' + #10 +
    'Case Is > 5' + #10 + 's = s & "c"' + #10 + 'Case Else: s = s & "d"' + #10 + 'End Select' + #10 + 'Next'), 'aabbdc', 'Select Case');
  Same(Value('s', 'x = 5' + #10 + 'If x > 3 Then s = "big" Else s = "small"'), 'big', 'one-line If');
  Same(Value('s', 'x = 2' + #10 + 'If x > 3 Then' + #10 + 's = "a"' + #10 + 'ElseIf x > 1 Then' + #10 + 's = "b"' + #10 + 'Else' + #10 +
    's = "c"' + #10 + 'End If'), 'b', 'ElseIf');
  Same(Value('a(1) + a(3) & "/" & UBound(a)', 'Dim a(1 To 3) As Long' + #10 + 'a(1) = 4' + #10 + 'a(3) = 5'), '9/3', 'an array');
  Same(Value('a(0) & a(2)', 'Dim a()' + #10 + 'ReDim a(1)' + #10 + 'a(0) = "x"' + #10 + 'ReDim Preserve a(2)' + #10 + 'a(2) = "y"'), 'xy',
    'ReDim Preserve');
  Same(Value('g(1, 2)', 'Dim g(2, 3)' + #10 + 'g(1, 2) = 12'), '12', 'two dimensions');
  Same(Value('Twice(4) + Fact(5)', '', 'Function Twice(n)' + #10 + 'Twice = n * 2' + #10 + 'End Function' + #10 +
    'Function Fact(ByVal n As Long) As Double' + #10 + 'If n < 2 Then' + #10 + 'Fact = 1' + #10 + 'Else' + #10 +
    'Fact = n * Fact(n - 1)' + #10 + 'End If' + #10 + 'End Function'), '128', 'functions and recursion');
  Same(Value('a & b', 'a = 1: b = 1' + #10 + 'Bump a' + #10 + 'Bump (b)', 'Sub Bump(n)' + #10 + 'n = n + 1' + #10 + 'End Sub'), '21',
    'ByRef, and brackets that pass a value');
  Same(Value('F(b:="2", a:="1") & F("x")', '', 'Function F(a, Optional b = "z")' + #10 + 'F = a & b' + #10 + 'End Function'), '12xz',
    'named and optional arguments');
  Same(Value('c.Count & c(2) & c("k")', 'Dim c As New Collection' + #10 + 'c.Add "a", "k"' + #10 + 'c.Add "b"'), '2ba', 'Collection');
  Same(Value('d("x") + d.Count & d.Exists("y")', 'Set d = CreateObject("Scripting.Dictionary")' + #10 + 'd("x") = 4' + #10 +
    'd("x") = d("x") + 1'), '6False', 'Dictionary');
  Same(Value('s', 'On Error Resume Next' + #10 + 'x = 1 / 0' + #10 + 's = Err.Number & " " & Err.Description'), '11 Division by zero',
    'On Error Resume Next');
  Same(Value('s', 'On Error GoTo bad' + #10 + 'x = 1 / 0' + #10 + 's = s & "after"' + #10 + 'GoTo done' + #10 + 'bad:' + #10 +
    's = "caught "' + #10 + 'Resume Next' + #10 + 'done:'), 'caught after', 'On Error GoTo and Resume Next');
  Same(Value('s', 'On Error GoTo bad' + #10 + 'Err.Raise 513, , "mine"' + #10 + 'bad:' + #10 + 's = Err.Description'), 'mine', 'Err.Raise');
  Same(Go('x = 1' + #10 + 'y = x / 0'), 'line 3: Division by zero', 'an error names its line');
  Check(Pos('ran too long', Go('Do' + #10 + 'Loop')) > 0, 'endless loops end');
  Check(Pos('ran too long', Go('On Error Resume Next' + #10 + 'Do' + #10 + 'Loop')) > 0, 'and On Error does not stop that');
  Check(Pos('Permission denied', Go('Shell "rm -rf /"')) > 0, 'no Shell');
  Check(Pos('no access to files', Go('Open "/etc/passwd" For Input As #1')) > 0, 'no files');
  Check(Pos('cannot start other programs', Go('Set o = CreateObject("WScript.Shell")')) > 0, 'no other objects');
  Check(Pos('not defined', Go('x = NoSuchThing(1)')) > 0, 'an unknown name is an error');
  Check(Pos('stack', Go('Deep', 'Sub Deep()' + #10 + 'Deep' + #10 + 'End Sub')) > 0, 'endless recursion ends');
  { a part that cannot be read stops only the procedure it is in }
  Same(Go('x = 1', 'Sub Broken()' + #10 + 'x = = 2' + #10 + 'End Sub'), '', 'a broken Sub does not stop the others');
  Check(not run.Execute('Broken') and (Pos('cannot run', run.ErrorText) > 0), 'and says so when run');
  Ok('Attribute Main.VB_ProcData.VB_Invoke_Func = "x\n14"' + #10 + 'x = 1', 'the hidden Attribute lines of a macro are passed over');
  Fresh('Sub A()' + #10 + 'End Sub' + #10 + 'Private Sub B()' + #10 + 'End Sub' + #10 + 'Sub C(x)' + #10 + 'End Sub' + #10 +
    'Function D()' + #10 + 'End Function');
  Check((Length(run.Macros) = 1) and (run.Macros[0].Name = 'A'), 'only public Subs without arguments are macros');
end;

{ a filter rule must come back from an XLSX file as it was }
procedure RoundTrip(const rule: string);
var
  b2: TWorkbook;
  f: string;
  lay: TSheetLayout;
begin
  f := GetTempDir + 'vba_filter' + IntToStr(GetProcessID) + '.xlsx';
  SaveXlsx(book, f);
  b2 := TWorkbook.Create;
  b2.Add('x');
  try
    LoadXlsx(b2, f);
    lay := b2[0].Layout;
    Check((Length(lay.AutoVals) = 1) and (lay.AutoVals[0] = AutoRule + rule), 'the rule ' + rule + ' is saved and read');
  finally
    b2.Free;
    DeleteFile(f);
  end;
end;

procedure Cells_;
begin
  Ok('Range("A1") = 5' + #10 + 'Cells(2, 1).Value = 7' + #10 + 'Range("A3").Formula = "=SUM(A1:A2)"' + #10 +
    'Range("B1").Value = Range("A3").Value * 2' + #10 + 'Range("C1") = "text"' + #10 + '[D1] = True', 'writing cells');
  Same(Shown(3, 1), '12', 'a formula');
  Same(Raw(1, 2), '24', 'its value is read back at once');
  Same(Raw(1, 3), '''text', 'text');

  Ok('Range("A1:A5").Value = 2' + #10 + 'Range("B1:B5").Formula = "=A1*10"' + #10 + 'Range("C1").FormulaR1C1 = "=SUM(R1C1:R5C1)"' + #10 +
    'Range("D1:D3").FormulaR1C1 = "=RC[-2]+1"' + #10 + 'Range("E1") = Range("D2").Formula' + #10 +
    'Range("F1") = "r" & Range("D2").FormulaR1C1', 'formulas over a range');
  Same(Shown(5, 2), '20', 'references move along');
  Same(Shown(1, 3), '10', 'R1C1 absolute');
  Same(Shown(3, 4), '21', 'R1C1 relative');
  Same(Raw(1, 6), '''r=RC[-2]+1', 'reading R1C1');

  Ok('Range("A1").Select' + #10 + 'ActiveCell.FormulaR1C1 = "Jan"' + #10 + 'ActiveCell.Offset(1, 0).Range("A1").Select' + #10 +
    'Selection.Value = 1' + #10 + 'Range("A2:A3").Select' + #10 + 'Range("A2").Value = 1: Range("A3").Value = 2' + #10 +
    'Selection.AutoFill Destination:=Range("A2:A6"), Type:=xlFillDefault', 'Select, ActiveCell and AutoFill');
  Same(Raw(6, 1), '5', 'a series carries on');
  Ok('Range("A1") = 9' + #10 + 'Range("A1").AutoFill Destination:=Range("A1:A4")', 'filling from one number');
  Same(Raw(4, 1), '9', 'repeats it');

  Ok('For i = 1 To 5: Cells(i, 1) = i: Next' + #10 + 'Range("C1") = Cells(Rows.Count, 1).End(xlUp).Row' + #10 +
    'Range("C2") = Range("A1").End(xlDown).Address' + #10 + 'Range("C3") = Range("A1").CurrentRegion.Rows.Count' + #10 +
    'Range("C4") = WorksheetFunction.Sum(Range("A1:A5"))' + #10 + 'Range("C5") = Application.WorksheetFunction.Max(Range("A:A"), 99)' + #10 +
    'For Each c In Range("A1:A5")' + #10 + 't = t + c.Value' + #10 + 'Next' + #10 + 'Range("C6") = t' + #10 +
    'v = Range("A1:B2").Value' + #10 + 'Range("C7") = v(2, 1)' + #10 + 'Range("D1:D3").Value = v', 'finding the end, and worksheet functions');
  Same(Raw(1, 3), '5', 'End(xlUp)');
  Same(Raw(2, 3), '''$A$5', 'Address');
  Same(Raw(3, 3), '5', 'CurrentRegion');
  Same(Raw(4, 3), '15', 'WorksheetFunction');
  Same(Raw(5, 3), '99', 'of a whole column');
  Same(Raw(6, 3), '15', 'For Each over cells');
  Same(Raw(7, 3), '2', 'an array read from a range');
  Same(Raw(2, 4), '2', 'and written to one');

  Ok('For i = 1 To 5: Cells(i, 1) = i: Cells(i, 2) = i * 2: Next' + #10 + 'Rows("2:2").Select' + #10 +
    'Selection.Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove' + #10 + 'Range("A5").EntireRow.Delete' + #10 +
    'Columns("A:A").Insert' + #10 + 'Range("A1").EntireColumn.Delete Shift:=xlToLeft', 'inserting and deleting rows and columns');
  Same(Raw(2, 1) + '|' + Raw(3, 1) + '|' + Raw(5, 1), '|2|5', 'the rows moved');

  Ok('With Range("A1:B2")' + #10 + '.Value = 1234.5' + #10 + '.NumberFormat = "#,##0.00"' + #10 + '.Font.Bold = True' + #10 +
    '.Font.Color = RGB(255, 0, 0)' + #10 + '.Interior.Color = vbYellow' + #10 + '.HorizontalAlignment = xlCenter' + #10 +
    '.VerticalAlignment = xlBottom' + #10 + '.WrapText = False' + #10 + '.Orientation = 0' + #10 + '.AddIndent = False' + #10 +
    '.IndentLevel = 0' + #10 + '.ShrinkToFit = False' + #10 + '.ReadingOrder = xlContext' + #10 + '.MergeCells = False' + #10 +
    '.Borders(xlEdgeBottom).LineStyle = xlContinuous' + #10 + '.Borders(7).Weight = xlMedium' + #10 + 'End With' + #10 +
    'Range("A1") = Range("A1").Text' + #10 + 'Range("C1:D1").Merge' + #10 + 'Columns("A:A").ColumnWidth = 20' + #10 +
    'Columns("B:B").EntireColumn.AutoFit' + #10 + 'Rows(3).Hidden = True', 'formatting');
  with sh.Layout.StyleOf(2, 2) do
  begin
    Check(Bold and (FontColor = $FF0000) and (BackColor = $FFFF00) and (HAlign = haCenter) and (NumFmt = '#,##0.00'), 'the look is set');
    Check(Borders[3].Kind <> bkNone, 'the bottom edge');
  end;
  Check(sh.Layout.StyleOf(2, 1).Borders[0].Kind = bkMedium, 'the left edge');
  Check((sh.Layout.MergeCount = 1) and sh.Layout.RowHidden(3) and (sh.Layout.ColWidth(1) > 100), 'merge, hidden row, width');

  Ok('Range("A1") = "n": Range("B1") = "k"' + #10 + 'Range("A2") = 3: Range("B2") = "x"' + #10 + 'Range("A3") = 1: Range("B3") = "y"' + #10 +
    'Range("A4") = 2: Range("B4") = "x"' + #10 + 'Range("A1:B4").Sort Key1:=Range("A1"), Order1:=xlDescending, Header:=xlYes' + #10 +
    'Range("A1:B4").AutoFilter Field:=2, Criteria1:="x"', 'sort and filter');
  Same(Raw(2, 1) + Raw(3, 1) + Raw(4, 1), '321', 'sorted');
  Check(sh.Layout.AutoOn and sh.Layout.RowHidden(4) and not sh.Layout.RowHidden(2), 'filtered');

  Ok('Range("A1") = "n": Range("B1") = "k"' + #10 + 'For i = 2 To 6: Cells(i, 1) = i - 2: Cells(i, 2) = "item" & i: Next' + #10 +
    'Range("A1:B6").AutoFilter Field:=1, Criteria1:=">1"' + #10 + 'Range("A1:B6").Copy Range("D1")' + #10 +
    'Range("A1:B6").SpecialCells(xlCellTypeVisible).Copy Range("G1")' + #10 + 'Rows("2:6").Delete' + #10 +
    'ActiveSheet.ShowAllData' + #10 + 'Range("A1:B3").AutoFilter', 'filtering by a rule, then copying and deleting');
  Same(Raw(2, 4) + Raw(3, 4) + Raw(4, 4) + '/' + Raw(2, 7) + Raw(3, 7), '23/23', 'only the rows that show are copied');
  Same(Raw(2, 1) + Raw(3, 1) + Raw(4, 1), '01', 'and deleted');
  Ok('Range("A1") = "a": Range("B1") = "n"' + #10 + 'For i = 2 To 5: Cells(i, 1) = i: Cells(i, 2) = i - 2: Next' + #10 +
    'Range("A1:B1").Select' + #10 + 'Selection.AutoFilter' + #10 + 'ActiveSheet.Range("$A$1:$B$5").AutoFilter Field:=2, Criteria1:=">1"',
    'a filter turned on from the header row');
  Check(sh.Layout.RowHidden(2) and sh.Layout.RowHidden(3) and not sh.Layout.RowHidden(4), 'takes the whole list');
  Ok('Range("A1") = "n"' + #10 + 'Range("A2") = "north east": Range("A3") = "south"' + #10 +
    'Range("A1:A3").AutoFilter 1, "*east*"', 'a wildcard');
  Check(not sh.Layout.RowHidden(2) and sh.Layout.RowHidden(3), 'filtered by it');
  RoundTrip('*east*');
  Ok('Range("A1") = "n": Range("A2") = 5: Range("A3") = 1' + #10 + 'Range("A1:A3").AutoFilter 1, ">2"', 'a comparison');
  RoundTrip('>2');
  Ok('Range("A1") = "n": Range("A2") = 5: Range("B3") = 1' + #10 + 'Range("A1:B3").AutoFilter 1, "<>"', 'not blank');
  RoundTrip('<>');
  Check(Pos('another workbook', Go('Range("A1").Formula = "=VLOOKUP(A2,''C:\x\[b.xlsx]S''!A:B,2,0)"')) > 0, 'links to other files are refused');

  { cut or copy, then Insert: the cells themselves go in, and formulas follow moved ones }
  Ok('For i = 1 To 6: Cells(1, i) = i: Next' + #10 + 'Range("A2").Formula = "=D1*10"' + #10 + 'Columns("D:E").Select' + #10 +
    'Selection.Cut' + #10 + 'Columns("B:B").Select' + #10 + 'Selection.Insert Shift:=xlToRight', 'inserting cut columns');
  Same(Raw(1, 1) + Raw(1, 2) + Raw(1, 3) + Raw(1, 4) + Raw(1, 5) + Raw(1, 6), '145236', 'they move there');
  Same(Raw(2, 1), '=B1*10', 'and the formula follows');
  Ok('For i = 1 To 4: Cells(i, 1) = i: Next' + #10 + 'Rows(1).Cut' + #10 + 'Rows(4).Insert', 'cut rows downwards');
  Same(Raw(1, 1) + Raw(2, 1) + Raw(3, 1) + Raw(4, 1), '2314', 'land before the target');
  Ok('For i = 1 To 3: Cells(1, i) = i: Next' + #10 + 'Columns("C").Copy' + #10 + 'Columns("A").Insert', 'inserting copied columns');
  Same(Raw(1, 1) + Raw(1, 2) + Raw(1, 3) + Raw(1, 4), '3123', 'a copy goes in');
  Check(Pos('whole rows or columns', Go('Range("A1:B2").Copy' + #10 + 'Range("D1").Insert')) > 0, 'a block is refused, not left empty');
  Ok('Range("A1") = 7: Range("B1").Formula = "=A1*2"' + #10 + 'Range("A1").Cut Range("D5")', 'cut to a destination');
  Same(Raw(1, 2), '=D5*2', 'references follow');
  Ok('For i = 1 To 6: Cells(i, 1) = i: Next' + #10 + 'Rows(3).Hidden = True: Rows(6).Hidden = True' + #10 +
    'Range("C1") = Range("A1").End(xlDown).Row', 'End with hidden rows');
  Same(Raw(1, 3), '5', 'passes over them');

  { deleting what a formula reads leaves #REF!, and the formula still moves with its row }
  Ok('For i = 1 To 4: Cells(i, 1) = i: Cells(i, 2) = i: Cells(i, 3).FormulaR1C1 = "=RC[-2]+RC[-1]": Next' + #10 +
    'Columns("A").Delete' + #10 + 'Rows(2).Delete', 'deleting under a formula');
  Same(Raw(2, 2), '=#REF!+A2', 'lost and moved references');
  Ok('For i = 1 To 4: Cells(i, 1) = Mid("abab", i, 1): Cells(i, 2) = i: Next' + #10 +
    'Range("D1") = Application.WorksheetFunction.SumIfs(Range("B1:B4"), Range("A1:A4"), "a")' + #10 +
    'Range("D2") = WorksheetFunction.CountIfs(Range("A1:A4"), "b")' + #10 +
    'Range("D3") = WorksheetFunction.Subtotal(9, Range("B1:B4"))' + #10 +
    'Range("D4") = WorksheetFunction.XLookup("b", Range("A1:A4"), Range("B1:B4"))', 'the newer worksheet functions');
  Same(Raw(1, 4) + ' ' + Raw(2, 4) + ' ' + Raw(3, 4) + ' ' + Raw(4, 4), '4 2 10 2', 'their answers');

  Ok('Range("A1:A3") = 4: Range("C1").FormulaR1C1 = "=SUM(C[-2])": Range("D1") = Range("C1").Formula: Range("E1") = "r" & Range("C1").FormulaR1C1' + #10 +
    'Range("F1").Formula = "=SUM($A:$A)+SUM(2:3)": Range("G1") = "r" & Range("F1").FormulaR1C1', 'whole columns in macros');
  Same(Shown(1, 3) + ' ' + Raw(1, 4) + ' ' + Raw(1, 5), '12 =SUM(A:A) ''r=SUM(C[-2])', 'a whole column, both ways');
  Same(Raw(1, 7), '''r=SUM(C1)+SUM(R[1]:R[2])', 'fixed columns and relative rows');

  { comments }
  Ok('Range("H1").AddComment "first"' + #10 + 'Range("H1").Comment.Visible = False' + #10 + 'Range("H2").AddComment("x").Text Text:="second"' + #10 +
    'Range("I1") = Range("H1").Comment.Text' + #10 + 'Range("I2") = Range("H9").Comment Is Nothing', 'comments');
  Same(Raw(1, 9) + ' ' + Raw(2, 9) + ' ' + sh.Layout.NoteAt(2, 8), '''first =TRUE() second', 'their text');
  Ok('Range("H1:H3").ClearComments', 'clearing comments');
  Check(sh.Layout.NoteCount = 0, 'no comments left');

  { range names }
  Ok('Range("A1:A3") = 2' + #10 + 'ActiveWorkbook.Names.Add Name:="Nums", RefersTo:="=Data!$A$1:$A$3"' + #10 + 'Range("A2:A3").Name = "tail"' + #10 +
    'Range("J1").Formula = "=SUM(Nums)+SUM(tail)": Range("J6") = Range("J1").Value: Range("J2") = Range("Nums").Count: Range("J3") = "r" & ActiveWorkbook.Names("tail").RefersTo' + #10 +
    'Range("J4") = ActiveWorkbook.Names.Count: ActiveWorkbook.Names("tail").Delete: Range("J5") = ThisWorkbook.Names.Count', 'range names');
  Same(Raw(6, 10) + ' ' + Raw(2, 10) + ' ' + Raw(3, 10), '10 3 ''r=Data!$A$2:$A$3', 'what they stand for');
  Same(Raw(4, 10) + ' ' + Raw(5, 10), '2 1', 'counted');
  Check(Pos('name', Go('Range("A1").Name = "B2"')) > 0, 'a cell address is not a name');

  { page setup }
  Ok('With ActiveSheet.PageSetup' + #10 + '.PrintArea = "$A$1:$C$9"' + #10 + '.PrintTitleRows = "$1:$2"' + #10 + '.Orientation = xlLandscape' + #10 +
    '.LeftMargin = 36' + #10 + '.CenterFooter = "Page &P"' + #10 + '.Zoom = False' + #10 + '.FitToPagesTall = False' + #10 + 'End With' + #10 + 'Range("K1") = ActiveSheet.PageSetup.PrintArea & " " & ActiveSheet.PageSetup.PrintTitleRows' + #10 +
    'With ActiveSheet.PageSetup' + #10 + 'Range("K2") = .Orientation & " " & .LeftMargin & " " & .CenterFooter' + #10 + 'End With', 'page setup');
  Same(Raw(1, 11), '''$A$1:$C$9 $1:$2', 'kept and read back');
  Same(Raw(2, 11), '''2 36 Page &P', 'orientation, margin and footer');

  { conditional formats }
  Ok('Range("A1:A9").FormatConditions.Delete' + #10 + 'With Range("A1:A9").FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=5")' + #10 +
    '.Interior.Color = RGB(255, 0, 0)' + #10 + '.Font.Bold = True' + #10 + '.StopIfTrue = False' + #10 + 'End With' + #10 +
    'Range("A1:A9").FormatConditions.Add Type:=xlExpression, Formula1:="=$A1=1"' + #10 +
    'Range("A1:A9").FormatConditions(2).Font.Color = vbBlue' + #10 +
    'Range("A1:A9").FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=$B$1"' + #10 +
    'Range("K2") = Range("A1:A9").FormatConditions.Count', 'conditional formats');
  Check((sh.Layout.CondCount = 3) and (sh.Layout.Cond(0).Op = 4) and (sh.Layout.Cond(0).V1 = '5') and (sh.Layout.Cond(0).BackColor = $FF0000) and
    sh.Layout.Cond(0).Bold, 'a value rule');
  Check((sh.Layout.Cond(1).Op = 13) and (sh.Layout.Cond(1).FontColor = $0000FF), 'a formula rule');
  Same(sh.Layout.Cond(2).V1, '=A1=($B$1)', 'compared with a cell');
  Ok('Range("A1:A9").FormatConditions.Add Type:=xlCellValue, Operator:=xlLess, Formula1:="3"' + #10 +
    'Range("A4:A5").FormatConditions.Delete', 'part of the block');
  Check((sh.Layout.CondCount = 2) and (sh.Layout.Cond(0).R2 = 3) and (sh.Layout.Cond(1).R1 = 6), 'the rule splits round it: ' + IntToStr(sh.Layout.CondCount));
  Ok('Range("A1:A9").FormatConditions.Add Type:=xlBlanksCondition' + #10 + 'Cells.FormatConditions.Delete', 'all of them');
  Check(sh.Layout.CondCount = 0, 'none left');

  { validation, as recorded }
  Ok('With Range("B1:B5").Validation' + #10 + '.Delete' + #10 +
    '.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="yes,no"' + #10 +
    '.IgnoreBlank = True' + #10 + '.InCellDropdown = True' + #10 + '.ErrorTitle = "Sorry"' + #10 + '.ShowError = True' + #10 + 'End With', 'validation');
  Check((sh.Layout.ValCount = 1) and (sh.Layout.Val(0).Kind = 2) and (sh.Layout.Val(0).V1 = 'yes,no') and (sh.Layout.Val(0).Title = 'Sorry'), 'the list rule');
  Check(Pos('already', Go('Range("B1").Validation.Add Type:=xlValidateWholeNumber, Formula1:="1", Formula2:="9"' + #10 +
    'Range("B1").Validation.Add Type:=xlValidateDecimal, Formula1:="1", Formula2:="9"')) > 0, 'one rule a cell');
  Ok('Range("B1:B5").Validation.Add Type:=xlValidateWholeNumber, Formula1:="1", Formula2:="9"' + #10 + 'Range("B2:B3").Validation.Delete', 'validation goes');
  Check((sh.Layout.ValCount = 2) and (sh.Layout.Val(0).R2 = 1) and (sh.Layout.Val(1).R1 = 4), 'part of it');

  { sheets: copy, move, delete }
  Ok('Worksheets("Data").Range("A1") = "copied"' + #10 + 'Worksheets("Data").Copy After:=Worksheets(Worksheets.Count)' + #10 +
    'ActiveSheet.Name = "Spare"' + #10 + 'Range("A2") = Range("A1")' + #10 + 'Worksheets("Spare").Move Before:=Worksheets(1)' + #10 +
    'Worksheets("Data").Range("L1") = Worksheets(1).Name & Worksheets(1).Range("A2")' + #10 + 'Set s = Worksheets("Spare")' + #10 + 's.Delete' + #10 +
    'Worksheets("Data").Range("L2") = Worksheets(1).Name' + #10 + 'Worksheets("Data").Activate', 'copying, moving and deleting a sheet');
  Same(Raw(1, 12) + ' ' + Raw(2, 12), '''Sparecopied ''Data', 'where they went');
  Check(Pos('deleted', Go('Set s = Worksheets.Add' + #10 + 's.Delete' + #10 + 's.Range("A1") = 1')) > 0, 'a deleted sheet is refused');
  Check(Pos('another workbook', Go('Worksheets("Data").Copy')) > 0, 'no new workbooks');

  { Application }
  Ok('Application.Goto Range("C3")' + #10 + 'Range("M1") = ActiveCell.Address' + #10 + 'Application.Wait Now + TimeValue("0:00:01")' + #10 +
    'Range("M2") = Len(Application.UserName) > 0', 'Goto, Wait and UserName');
  Same(Raw(1, 13), '''$C$3', 'gone there');

  { a block of cells goes in and out }
  Ok('For i = 1 To 4: Cells(i, 1) = i: Cells(i, 2) = i * 10: Next' + #10 + 'Range("A2").Insert Shift:=xlDown' + #10 +
    'Range("A1").Delete Shift:=xlToLeft' + #10 + 'Range("B3:B4").Delete Shift:=xlUp', 'cells in and out');
  Same(Raw(1, 1) + ' ' + Raw(2, 1) + ' ' + Raw(3, 1) + ' ' + Raw(4, 1) + ' ' + Raw(5, 1), '10  2 3 4', 'the first column');
  Same(Raw(2, 2) + ' ' + Raw(3, 2) + ' ' + Raw(4, 2), '20  ', 'the second');
  Ok('For i = 1 To 3: Cells(i, 1) = i: Next' + #10 + 'Range("A1:A3").Insert' + #10 + 'Range("D1:E1") = 7: Range("D1:E1").Insert', 'without Shift');
  Same(Raw(1, 2) + ' ' + Raw(2, 2) + ' ' + Raw(2, 4) + Raw(2, 5), '1 2 77', 'tall goes sideways, wide goes down');

  { sorting takes the looks of the rows along, once }
  Ok('Range("A1") = 2: Range("A2") = 1: Range("A1").Font.Bold = True' + #10 + 'Range("A1:A2").Sort Key1:=Range("A1"), Header:=xlNo', 'sort with a bold row');
  Check(sh.Layout.StyleOf(2, 1).Bold and not sh.Layout.StyleOf(1, 1).Bold, 'the bold goes with its row');

  { duplicates }
  Ok('Range("A1") = "name": Range("B1") = "n"' + #10 + 'For i = 2 To 6: Cells(i, 1) = Mid("abABc", i - 1, 1): Cells(i, 2) = i: Next' + #10 +
    'Range("C3") = "beside"' + #10 + 'ActiveSheet.Range("$A$1:$B$6").RemoveDuplicates Columns:=1, Header:=xlYes', 'removing duplicates');
  Same(Raw(2, 1) + Raw(3, 1) + Raw(4, 1) + Raw(5, 1) + ' ' + Raw(2, 2) + Raw(3, 2) + Raw(4, 2) + ' ' + Raw(3, 3), '''a''b''c 236 ''beside', 'the first of each stays');
  Ok('For i = 1 To 4: Cells(i, 1) = Mid("xxyy", i, 1): Cells(i, 2) = Mid("1222", i, 1): Next' + #10 +
    'Range("A1:B4").RemoveDuplicates Columns:=Array(1, 2), Header:=xlNo', 'by two columns');
  Same(Raw(1, 2) + Raw(2, 2) + Raw(3, 2) + Raw(4, 2) + Raw(3, 1), '122''y', 'three differ');

  { text to columns, as recorded }
  Ok('Range("A1") = "a,12,""x,y"",007,3/4/2026": Range("A2") = "b,1.5,z,8,12/31/25"' + #10 +
    'Range("A1:A2").TextToColumns Destination:=Range("C1"), DataType:=xlDelimited, TextQualifier:=xlDoubleQuote, ' +
    'ConsecutiveDelimiter:=False, Tab:=False, Semicolon:=False, Comma:=True, Space:=False, Other:=False, ' +
    'FieldInfo:=Array(Array(1, 1), Array(4, 2), Array(5, 3)), TrailingMinusNumbers:=True', 'delimited');
  Same(Raw(1, 3) + ' ' + Raw(1, 4) + ' ' + Raw(1, 5) + ' ' + Raw(1, 6) + ' ' + Raw(2, 4), '''a 12 ''x,y ''007 1.5', 'the pieces');
  Check((sh.Find(1, 7) <> nil) and (sh.Find(2, 7) <> nil) and (sh.Layout.StyleOf(1, 7).NumFmt <> ''), 'dates are dates');
  Ok('Range("A1") = "AB  12- 9"' + #10 + 'Range("A1").TextToColumns DataType:=xlFixedWidth, FieldInfo:=Array(Array(0, 1), Array(4, 1), Array(8, 9)), ' +
    'TrailingMinusNumbers:=True', 'fixed width');
  Same(Raw(1, 1) + ' ' + Raw(1, 2) + ' ' + Raw(1, 3), '''AB -12 ', 'cut at the places, one left out');
  Ok('Range("A1") = "a  b c"' + #10 + 'Range("A1").TextToColumns DataType:=xlDelimited, Space:=True, ConsecutiveDelimiter:=True', 'spaces run together');
  Same(Raw(1, 1) + Raw(1, 2) + Raw(1, 3), '''a''b''c', 'three words');

  { the sort as Excel's recorder writes it }
  Ok('Range("A1") = "n": Range("B1") = "q": For i = 2 To 6: Cells(i, 1) = Mid("babab", i - 1, 1): Cells(i, 2) = i: Next' + #10 +
    'ActiveWorkbook.Worksheets(1).Sort.SortFields.Clear' + #10 +
    'ActiveWorkbook.Worksheets(1).Sort.SortFields.Add2 Key:=Range("A2:A6"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal' + #10 +
    'ActiveWorkbook.Worksheets(1).Sort.SortFields.Add Key:=Range("B2"), SortOn:=xlSortOnValues, Order:=xlDescending' + #10 +
    'With ActiveWorkbook.Worksheets(1).Sort' + #10 + '.SetRange Range("A1:B6")' + #10 + '.Header = xlYes' + #10 + '.MatchCase = False' + #10 +
    '.Orientation = xlTopToBottom' + #10 + '.SortMethod = xlPinYin' + #10 + '.Apply' + #10 + 'End With', 'Worksheet.Sort with two fields');
  Same(Raw(2, 2) + Raw(3, 2) + Raw(4, 2) + Raw(5, 2) + Raw(6, 2), '53642', 'sorted by both');
  Same(Raw(1, 1), '''n', 'the heading stays');
  Ok('Range("A1") = "n": For i = 2 To 5: Cells(i, 1) = 6 - i: Next' + #10 + 'Range("A1:A5").AutoFilter' + #10 +
    'With ActiveSheet.AutoFilter.Sort' + #10 + '.SortFields.Clear' + #10 + '.SortFields.Add Key:=Range("A1:A5"), Order:=xlAscending' + #10 +
    '.Header = xlYes' + #10 + '.Apply' + #10 + 'End With', 'the sort of an AutoFilter');
  Same(Raw(2, 1) + Raw(3, 1) + Raw(4, 1) + Raw(5, 1), '1234', 'sorted in the filter range');
  Ok('For i = 1 To 4: Cells(i, 1) = 5 - i: Next' + #10 + 'Rows(2).Hidden = True' + #10 +
    'Range("A1:A4").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlNo', 'sorting round a hidden row');
  Same(Raw(1, 1) + Raw(2, 1) + Raw(3, 1) + Raw(4, 1), '1324', 'the hidden row stays put');
  Check(Pos('colour', Go('ActiveSheet.Sort.SortFields.Add Key:=Range("A1"), SortOn:=xlSortOnCellColor')) > 0, 'sorting by colour is refused');

  Ok('Range("A1") = 1: Range("A2").Formula = "=A1+1"' + #10 + 'Range("A1:A2").Copy' + #10 + 'Range("C1").Select' + #10 +
    'ActiveSheet.Paste' + #10 + 'Range("A2").Copy Destination:=Range("B5")' + #10 + 'Range("A1:A2").Copy' + #10 +
    'Range("E1").PasteSpecial Paste:=xlPasteValues' + #10 + 'Application.CutCopyMode = False' + #10 + 'Range("A1:A2").Cut Range("G1")',
    'copy, paste and cut');
  Same(Raw(2, 3), '=C1+1', 'a pasted formula moves with it');
  Same(Raw(2, 5), '2', 'values only');
  Same(Raw(1, 1) + '/' + Raw(1, 7), '/1', 'cut takes it away');

  Ok('Set ws = Worksheets.Add(After:=Sheets(1))' + #10 + 'ws.Name = "Report"' + #10 + 'ws.Range("A1") = Sheets.Count' + #10 +
    'Sheets("Data").Select' + #10 + 'Range("A1") = Sheets("Report").Range("A1").Value' + #10 + 'Range("A2") = ActiveSheet.Name' + #10 +
    'With Worksheets("Report")' + #10 + '.Range("B1") = "here"' + #10 + 'End With' + #10 + 'Range("A3") = Range("''Report''!B1")' + #10 +
    'ActiveWindow.FreezePanes = False' + #10 + 'Range("B2").Select' + #10 + 'ActiveWindow.FreezePanes = True' + #10 +
    'ActiveWindow.Zoom = 90' + #10 + 'ActiveWindow.SmallScroll Down:=3' + #10 + 'Application.ScreenUpdating = False' + #10 +
    'Range("A4") = Application.Sum(Range("A1"), 1)', 'sheets and the window');
  Check((book.Count = 2) and (book.Names[1] = 'Report'), 'a sheet was added and named');
  Same(Raw(1, 1) + Raw(2, 1) + Raw(3, 1) + Raw(4, 1), '2''Data''here3', 'reading across sheets');
  Check((sh.Layout.FreezeRows = 1) and (sh.Layout.FreezeCols = 1), 'frozen panes');

  Check(Pos('not supported', Go('Range("A1").SparklineGroups.Add')) > 0, 'an unknown member says so');
  Check(Pos('cannot save', Go('ThisWorkbook.Save')) > 0, 'no saving');
end;

{$I vbafixture.inc}

procedure Project;
var
  mods: TVbaModules;
  bad: RawByteString;
  i: Integer;
begin
  mods := ReadVbaProject(Fixture);
  Check(Length(mods) = 1, 'one module');
  if Length(mods) = 1 then
  begin
    Check((mods[0].Name = 'Module1') and not mods[0].IsDocument, 'its name');
    Check(Pos('Sub Hello()', mods[0].Source) > 0, 'its source');
    Fresh(mods[0].Source);
    Check(run.Execute('Hello') and (Raw(1, 1) = '''hi'), 'and it runs: ' + run.ErrorText);
  end;
  { damaged files are refused, not followed }
  for i := 0 to 40 do
  begin
    bad := Fixture;
    bad[1 + (i * 97) mod Length(bad)] := #$FF;
    bad[1 + (i * 389) mod Length(bad)] := #$7F;
    try
      ReadVbaProject(bad);
    except
      on EVbaProject do ;
    end;
    try
      ReadVbaProject(Copy(bad, 1, i * 41));
    except
      on EVbaProject do ;
    end;
  end;
  Check(True, 'damaged projects do no harm');
end;

{ tables, charts, pivot tables, links, protection, tab colours and groups }
procedure TestObjects;
const
  Data = 'Range("A1:C1").Value = Array("Region", "Item", "Amount")'#10 +
    'Range("A2:C2").Value = Array("East", "Pen", 5)'#10 +
    'Range("A3:C3").Value = Array("West", "Pad", 7)'#10 +
    'Range("A4:C4").Value = Array("East", "Pad", 11)'#10;

  procedure Says(const source, want, what: string; const extra: string = '');
  var
    e: string;
  begin
    e := Go(source, extra);
    if e = '' then e := host.Output.CommaText;
    Same(e, want, what);
  end;

begin
  Says(Data + 'ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:C4"), , xlYes).Name = "Sales"'#10 +
    'Set lo = ActiveSheet.ListObjects("Sales")'#10 +
    'lo.ListRows.Add'#10 +
    'lo.ListRows(4).Range.Cells(1, 3).Value = 100'#10 +
    'Debug.Print lo.ListRows.Count & ";" & lo.ListColumns("Amount").DataBodyRange.Address & ";" & WorksheetFunction.Sum(Range("Sales[Amount]"))'#10 +
    'lo.Unlist'#10 +
    'Debug.Print ActiveSheet.ListObjects.Count', '4;$C$2:$C$5;123,0', 'a table made, grown and unmade');
  Says(Data + 'Set ch = ActiveSheet.ChartObjects.Add(Left:=200, Top:=30, Width:=300, Height:=200)'#10 +
    'ch.Chart.SetSourceData Source:=Range("B1:C4")'#10 +
    'ch.Chart.ChartType = xlColumnStacked'#10 +
    'ch.Chart.HasTitle = True'#10 +
    'ch.Chart.ChartTitle.Text = "Amounts"'#10 +
    'ch.Chart.Axes(xlValue).HasTitle = True'#10 +
    'ch.Chart.Axes(xlValue).AxisTitle.Text = "Money"'#10 +
    'Debug.Print ch.Chart.SeriesCollection.Count & ";" & ch.Chart.ChartType & ";" & ch.Left & ";" & ch.Width'#10 +
    'With ch.Chart.SeriesCollection.NewSeries'#10 +
    '.Name = "More"'#10 +
    '.Values = Range("C2:C4")'#10 +
    'End With'#10 +
    'Debug.Print ch.Chart.SeriesCollection(2).Values.Address'#10 +
    'ch.Delete'#10 +
    'Debug.Print ActiveSheet.ChartObjects.Count', '1;52;200;300,$C$2:$C$4,0', 'a chart built, changed and deleted');
  Says(Data + 'Set pc = ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="Data!R1C1:R4C3")'#10 +
    'Set pt = pc.CreatePivotTable(TableDestination:="Data!R1C6", TableName:="P1")'#10 +
    'With pt.PivotFields("Region")'#10 +
    '.Orientation = xlRowField'#10 +
    '.Position = 1'#10 +
    'End With'#10 +
    'pt.AddDataField pt.PivotFields("Amount"), "Total", xlSum'#10 +
    'Debug.Print Range("F2").Value & ";" & Range("G2").Value & ";" & pt.TableRange1.Address'#10 +
    'Range("C2").Value = 6'#10 +
    'ActiveWorkbook.RefreshAll'#10 +
    'Debug.Print Range("G2").Value & ";" & Range("G4").Value'#10 +
    'pt.PivotFields("Region").PivotItems("West").Visible = False'#10 +
    'Debug.Print Range("G3").Value', 'East;16;$F$1:$G$4,17;24,17', 'a pivot table built, refreshed and filtered');
  Says(Data + 'ActiveSheet.Protect "pw"'#10 +
    'Debug.Print ActiveSheet.ProtectContents'#10 +
    'ActiveSheet.Unprotect "pw"'#10 +
    'Debug.Print ActiveSheet.ProtectContents'#10 +
    'ActiveSheet.Tab.Color = RGB(0, 255, 0)'#10 +
    'Rows("2:3").Group'#10 +
    'ActiveSheet.Outline.ShowLevels RowLevels:=1'#10 +
    'Debug.Print Rows(2).Hidden & ";" & Rows(2).OutlineLevel & ";" & ActiveSheet.Tab.Color'#10 +
    'Rows("2:3").Ungroup'#10 +
    'ActiveSheet.Hyperlinks.Add Anchor:=Range("A10"), Address:="http://example.com", TextToDisplay:="ex"'#10 +
    'Debug.Print ActiveSheet.Hyperlinks.Count & ";" & Range("A10").Value',
    'True,False,True;2;65280,1;ex', 'protection, tab colour, groups and links');
  Says('Set d = CreateObject("Scripting.Dictionary")'#10 +
    'd.Add "a", 1'#10 +
    'd("b") = 2'#10 +
    'Debug.Print Join(d.Keys, "+") & d.Items()(1) & ";" & VarType("s") & ";" & VarType(1.5) & ";" & UBound(d.Keys)',
    'a+b2;8;5;1', 'dictionary keys and VarType');
  Says('Range("A1:A3").Value = Application.WorksheetFunction.Transpose(Array(1, 2, 3))'#10 +
    'Range("C1:E1").FormulaArray = "=TRANSPOSE(A1:A3)*2"'#10 +
    'Range("A1:A3").Copy'#10 +
    'Range("C3").PasteSpecial Paste:=xlPasteValues, Transpose:=True'#10 +
    'Debug.Print Range("E1").Value & ";" & Range("E3").Value', '6;3', 'array formula and transposed paste');
  Says('Dim a() As String'#10'a = Split("a,b,c", ",")'#10'ReDim Preserve a(3)'#10'Debug.Print Join(a, "|") & ";" & Join(Filter(Array("ab", "cd", "da"), "a"), "+")',
    'a|b|c|;ab+da', 'a typed array from Split, and Filter');
  Says('Debug.Print MonthName(3) & " " & MonthName(12, True) & " " & WeekdayName(1) & " " & Hex(255) & " " & Oct(8) & " " & StrConv("jOHN smith", vbProperCase)',
    '"March Dec Sunday FF 10 John Smith"', 'names of months and days, Hex, Oct, StrConv');
  Says('Debug.Print DatePart("q", DateSerial(2026, 8, 1)) & DatePart("y", DateSerial(2026, 2, 1))', '332', 'DatePart');
  Says('Set c = New Collection'#10'c.Add "a"'#10'c.Add "b", Before:=1'#10'c.Add "c", After:=1'#10'For Each x In c'#10's = s & x'#10'Next'#10'Debug.Print s',
    'bca', 'Collection.Add before and after');
  Says(Data + 'Debug.Print [SUM(C2:C4)] & ";" & Evaluate("=C2*2") & ";" & [A2].Value & ";" & Worksheets("Data").Evaluate("SUM(C:C)")',
    '23;10;East;23', 'Evaluate and the brackets');
  Says(Data + 'Set r = Range("A1:C4").Find("East")'#10'first = r.Address'#10'Do'#10's = s & r.Address(False, False)'#10'Set r = Range("A1:C4").FindNext(r)'#10'Loop While r.Address <> first'#10'Debug.Print s',
    'A2A4', 'Find and FindNext round a block');
  Says(Data + 'Range("A1:C4").BorderAround xlContinuous'#10'Range("B2").Locked = False'#10'Debug.Print Range("B2").Locked & ";" & Range("B3").Locked'#10 +
    'Range("C2:C4").FormatConditions.AddDatabar'#10'Range("C2:C4").FormatConditions.AddColorScale ColorScaleType:=3'#10'Debug.Print Range("C2:C4").FormatConditions.Count',
    'False;True,2', 'border round, locked, data bar and colour scale');
  Says(Data + 'Set t = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:C4"), , xlYes)'#10't.ShowTotals = True'#10'Debug.Print Range("C5").Value & ";" & Application.InchesToPoints(1) & ";" & Application.Version',
    '23;72;16.0', 'table totals and Application settings');
  Says('Debug.Print Switch(False, 1, True, 2) & IsError(CVErr(2042))'#10 + Data + 'Range("A1:C4").Copy'#10'Range("E1").PasteSpecial 12'#10 +
    'Range("E1").PasteSpecial 8'#10'Range("E1").Calculate'#10'Debug.Print Range("G4").Value', '2True,11', 'Switch, CVErr and more paste kinds');
  Says('Set re = CreateObject("VBScript.RegExp")'#10're.Pattern = "(\d+)-(\d+)"'#10're.Global = True'#10 +
    'Set m = re.Execute("10-20 and 30-40")'#10'Debug.Print re.Test("x 1-2") & ";" & m.Count & ";" & m(1).SubMatches(0) & ";" & m(0).FirstIndex'#10 +
    'For Each one In m'#10's = s & one.Value & "|"'#10'Next'#10'Debug.Print s & ";" & re.Replace("1-2, 3-4", "$2:$1")'#10're.Global = False'#10'Debug.Print re.Replace("a 1-2 3-4", "x")',
    'True;2;30;0,"10-20|30-40|;2:1, 4:3","a x 3-4"', 'regular expressions');
  Says('Application.Run "Main2", 5'#10'Debug.Print Application.Run("Twice", 4)', '5,8', 'Application.Run',
    'Sub Main2(x)'#10'Debug.Print x'#10'End Sub'#10'Function Twice(x)'#10'Twice = x * 2'#10'End Function');
end;

procedure TestTypesAndClasses;
const
  Counter =
    'Attribute VB_GlobalNameSpace = False'#10 +
    'Private total As Long'#10 +
    'Public Label As String'#10 +
    'Private Sub Class_Initialize()'#10 +
    '  total = 100'#10 +
    'End Sub'#10 +
    'Public Sub Add(ByVal n As Long)'#10 +
    '  total = total + n'#10 +
    'End Sub'#10 +
    'Public Property Get Value() As Long'#10 +
    '  Value = total'#10 +
    'End Property'#10 +
    'Public Property Let Value(ByVal v As Long)'#10 +
    '  total = v'#10 +
    'End Property'#10 +
    'Public Function Twice() As Long'#10 +
    '  Twice = Value * 2'#10 +
    'End Function'#10 +
    'Public Sub Reset()'#10 +
    '  Value = 0'#10 +
    '  Add 1'#10 +
    'End Sub'#10 +
    'Public Function Itself() As Counter'#10 +
    '  Set Itself = Me'#10 +
    'End Function'#10 +
    'Public Sub Grow(ByRef n As Long)'#10 +
    '  n = n + total'#10 +
    'End Sub';

  procedure With_(const main, want, what: string; const decls: string = '');
  var
    e: string;
  begin
    Fresh(decls + #10 + 'Sub Main()' + #10 + main + #10 + 'End Sub');
    run.AddModule('Counter', Counter);
    if run.Execute('Main') then e := host.Output.CommaText else e := Format('line %d: %s', [run.ErrorLine, run.ErrorText]);
    Same(e, want, what);
  end;

const
  Types =
    'Private Type Line_'#10 +
    '  Item As String'#10 +
    '  Qty As Long'#10 +
    '  Sizes(1 To 3) As Double'#10 +
    'End Type'#10 +
    'Type Order'#10 +
    '  First As Line_'#10 +
    '  Who As String'#10 +
    'End Type'#10 +
    'Public Enum Colour'#10 +
    '  Red = 2'#10 +
    '  Green'#10 +
    '  Blue = 10'#10 +
    '  Black'#10 +
    'End Enum';
begin
  With_('Dim a As Line_, b As Line_'#10 +
    'a.Item = "pen": a.Qty = 3: a.Sizes(2) = 1.5'#10 +
    'b = a'#10 +
    'b.Qty = 9: b.Sizes(2) = 7'#10 +
    'Debug.Print a.Item & a.Qty & "/" & a.Sizes(2) & " " & b.Item & b.Qty & "/" & b.Sizes(2)', '"pen3/1.5 pen9/7"',
    'a Type is copied when assigned', Types);
  With_('Dim o As Order, list(1 To 2) As Line_'#10 +
    'o.First.Qty = 4: o.Who = "ann"'#10 +
    'list(2).Qty = o.First.Qty + 1'#10 +
    'list(1) = list(2)'#10 +
    'list(1).Qty = 20'#10 +
    'With o.First'#10 +
    '  .Item = "pad"'#10 +
    'End With'#10 +
    'Debug.Print o.First.Item & o.First.Qty & ";" & list(1).Qty & ";" & list(2).Qty', 'pad4;20;5', 'Types inside Types and arrays', Types);
  With_('Dim a As Line_'#10'Change a'#10'Debug.Print a.Qty', '8', 'a Type is passed by reference',
    Types + #10'Sub Change(x As Line_)'#10'x.Qty = 8'#10'End Sub');
  With_('Debug.Print Red & Green & Blue & Colour.Black', '231011', 'an Enum', Types);
  With_('Dim c As New Counter'#10 +
    'c.Add 5'#10 +
    'c.Label = "tally"'#10 +
    'Debug.Print c.Label & ";" & c.Value & ";" & c.Twice & ";" & TypeName(c)', 'tally;105;210;Counter', 'a class');
  With_('Dim a As Counter, b As Counter'#10 +
    'Set a = New Counter'#10 +
    'Set b = New Counter'#10 +
    'a.Value = 7'#10 +
    'b.Reset'#10 +
    'Debug.Print a.Value & ";" & b.Value & ";" & a.Itself().Value & ";" & (a Is a.Itself) & ";" & (a Is b)',
    '7;1;7;True;False', 'objects are their own');
  With_('Dim c As New Counter, n As Long, all As New Collection'#10 +
    'n = 1'#10 +
    'c.Grow n'#10 +
    'all.Add c'#10 +
    'all(1).Add 1'#10 +
    'Debug.Print n & ";" & all(1).Value & ";" & c.Value', '101;101;101', 'by reference and in a collection');
  With_('Dim c As New Counter'#10'Debug.Print c.Nothing_', 'line 4: "nothing_" of Counter is not supported', 'no such member');
end;

begin
  FormulaDialect := fdOpen;
  Language;
  Cells_;
  Project;
  TestObjects;
  TestTypesAndClasses;
  run.Free;
  host.Free;
  calc.Free;
  book.Free;
  FormulaDialect := fdClassic;
  WriteLn(Total - Fails, '/', Total, ' checks passed');
  if Fails > 0 then Halt(1);
end.
