program control_test;
{ form controls: what they show and write, saved to an Excel file and read again, and following inserted rows }
{$mode objfpc}{$H+}
uses cwstring, SysUtils, Classes, uSheet, uWorkbook, uCalc, uFormula, uStyles, uXlsx, uFnCore, uFnOpen, uFuncLib,
  uControls, uEditOps;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

var
  b: TWorkbook;
  sh: TSheet;
  calc: TCalc;
  list: TFormButtonArray;
  items: TStringList;
  w: TControlWrite;
  fn: string;
  left: TStringList;
  i: Integer;

procedure Add(kind, r, c, r2, c2: Integer; const caption, link, source: string);
var
  x: TFormButton;
begin
  x := Default(TFormButton);
  x.Kind := kind; x.R1 := r; x.C1 := c; x.R2 := r2; x.C2 := c2; x.DX2 := 10; x.DY2 := 10;
  x.Caption := caption; x.Link := link; x.Source := source;
  x.Max := 50; x.Step := 5; x.Page := 10;
  sh.Layout.AddButton(x);
end;

begin
  FormulaDialect := fdOpen;
  b := TWorkbook.Create;
  b.Add('Form');
  b.Add('Lists');
  sh := b[0];
  b[1].Put(1, 1, '''Apple');
  b[1].Put(2, 1, '''Pear');
  b[1].Put(3, 1, '''Plum');
  Add(ctCheck, 1, 1, 2, 2, 'Tax', '$E$1', '');
  Add(ctGroup, 3, 1, 8, 4, 'Size', '', '');
  Add(ctOption, 4, 2, 5, 3, 'Small', '$E$2', '');
  Add(ctOption, 6, 2, 7, 3, 'Large', '', '');
  Add(ctOption, 10, 2, 11, 3, 'Outside', '$E$7', '');
  Add(ctDrop, 12, 1, 13, 2, '', '$E$3', 'Lists.$A$1:$A$3');
  Add(ctSpin, 14, 1, 16, 2, '', '$E$4', '');
  Add(ctScroll, 17, 1, 18, 5, '', 'Lists.$B$1', '');
  calc := TCalc.CreateBook(b);
  list := sh.Layout.ButtonList;
  items := TStringList.Create;
  ControlItems(sh, calc, list[5], items);
  Check(items.CommaText = 'Apple,Pear,Plum', 'the entries from another sheet: ' + items.CommaText);
  Check((ControlGroup(list, 2) = 1) and (ControlGroup(list, 4) = -1), 'the group box holds its option buttons');
  Check(ControlLink(list, 3) = '$E$2', 'a group shares the cell');
  SetControlValue(sh, calc, list, 0, 1, w);
  Check((w.Sheet = sh) and (w.R = 1) and (w.C = 5) and (w.Text = '=TRUE()'), 'a check box writes TRUE');
  sh.Put(1, 5, w.Text);
  calc.Recalc;
  Check(ControlValue(sh, calc, list, 0) = 1, 'and shows it');
  SetControlValue(sh, calc, list, 3, 1, w);
  Check((w.Text = '2') and (w.R = 2) and (list[3].Value = 1) and (list[2].Value = 0), 'the second of a group writes 2');
  sh.Put(2, 5, '1');
  Check((ControlValue(sh, calc, list, 2) = 1) and (ControlValue(sh, calc, list, 3) = 0), 'the cell says which is chosen');
  SetControlValue(sh, calc, list, 5, 9, w);
  Check(w.Text = '3', 'a list stays inside its entries: ' + w.Text);
  SetControlValue(sh, calc, list, 6, 99, w);
  Check((w.Text = '50') and (list[6].Value = 50), 'a spinner stops at its end');
  SetControlValue(sh, calc, list, 7, 7, w);
  Check(w.Sheet = b[1], 'a linked cell on another sheet');
  sh.Layout.SetButtonList(list);

  fn := GetTempDir + 'mksheet-control-' + IntToStr(GetProcessID) + '.xlsx';
  calc.Free;
  SaveXlsx(b, fn);
  b.Free;
  b := TWorkbook.Create;
  b.Add('x');
  left := TStringList.Create;
  LoadXlsx(b, fn, left);
  DeleteFile(fn);
  sh := b[0];
  list := sh.Layout.ButtonList;
  Check(Length(list) = 8, 'all read back: ' + IntToStr(Length(list)) + ' ' + left.CommaText);
  if Length(list) = 8 then
  begin
    for i := 0 to 7 do Check(list[i].Kind in [ctCheck, ctGroup, ctOption, ctDrop, ctSpin, ctScroll], 'its kind');
    Check((list[0].Caption = 'Tax') and (list[0].Link = '$E$1') and (list[0].Value = 1), 'the check box: ' + list[0].Link);
    Check(ControlLink(list, 3) = '$E$2', 'the group''s cell');
    Check((list[5].Source <> '') and (list[5].Value = 3), 'the drop-down: ' + list[5].Source);
    Check((list[6].Value = 50) and (list[6].Max = 50) and (list[6].Step = 5) and (list[6].Page = 10), 'the spinner');
  end;
  InsertRows(sh, 1, 2);
  list := sh.Layout.ButtonList;
  Check((list[0].R1 = 3) and (list[0].Link = '$E$3'), 'an inserted row moves a control and its cell: ' + list[0].Link);
  left.Free;
  items.Free;
  b.Free;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
