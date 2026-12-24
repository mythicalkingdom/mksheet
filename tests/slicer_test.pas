program slicer_test;
{ slicers on a table and on a pivot table: what they list and choose, into an Excel file and back }
{$mode objfpc}{$H+}
uses {$ifdef unix}cwstring,{$endif} SysUtils, Classes, uSheet, uWorkbook, uStyles, uTable, uPivot, uSlicer, uXlsx, uFormula, uFilter;
var
  book, back: TWorkbook;
  data, out_, ch: TSheet;
  d: TPivotDef;
  g: TPivotGrid;
  t: TTableDef;
  s: array[0..1] of TSlicer;
  list: TSlicerArray;
  items, pick, left: TStringList;
  file_: string;
  total, fails, i: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(fails); WriteLn('FAIL ', what); end;
end;

procedure Row(r: Integer; const region, item: string; qty: Integer);
begin
  data.Put(r, 1, '''' + region);
  data.Put(r, 2, '''' + item);
  data.Put(r, 3, IntToStr(qty));
end;

function Said(b: TWorkbook; const s: TSlicer): string;
var
  k: Integer;
begin
  Result := '';
  if not SlicerItems(b, s, items) then exit('gone');
  for k := 0 to items.Count - 1 do
  begin
    Result := Result + items[k];
    if items.Objects[k] = nil then Result := Result + '-';
    Result := Result + ' ';
  end;
  Result := Trim(Result);
end;

function Choose(b: TWorkbook; const s: TSlicer; const these: array of string): string;
var
  k: Integer;
begin
  pick.Clear;
  for k := 0 to High(these) do pick.Add(these[k]);
  Result := SlicerChoose(b, s, pick, ch);
end;

begin
  FormulaDialect := fdOpen;
  items := TStringList.Create;
  pick := TStringList.Create;
  left := TStringList.Create;
  book := TWorkbook.Create;
  data := book.Add('Data');
  out_ := book.Add('Out');
  data.Put(1, 1, '''Region'); data.Put(1, 2, '''Item'); data.Put(1, 3, '''Qty');
  Row(2, 'North', 'apple', 5); Row(3, 'South', 'apple', 2); Row(4, 'North', 'pear', 3); Row(5, 'East', 'fig', 4);
  t := Default(TTableDef);
  t.Name := 'Sales'; t.R1 := 1; t.C1 := 1; t.R2 := 5; t.C2 := 3; t.Header := True; t.Filter := True; t.RowStripes := True;
  SetLength(t.Columns, 3);
  t.Columns[0].Name := 'Region'; t.Columns[1].Name := 'Item'; t.Columns[2].Name := 'Qty';
  SetLength(data.Layout.Tables, 1);
  data.Layout.Tables[0] := t;
  d := Default(TPivotDef);
  d.Name := 'ByItem'; d.SourceSheet := data.SheetId; d.SR1 := 1; d.SC1 := 1; d.SR2 := 5; d.SC2 := 3; d.R := 1; d.C := 1;
  SetLength(d.RowFields, 1); d.RowFields[0] := 'Item';
  SetLength(d.Values, 1); d.Values[0].Field := 'Qty';
  Check((PivotCompute(book, d, g) = '') and (PivotWrite(out_, d, g) = ''), 'the pivot table');
  SetLength(out_.Layout.Pivots, 1);
  out_.Layout.Pivots[0] := d;

  s[0] := Default(TSlicer);
  s[0].Name := 'Region'; s[0].Caption := 'Region'; s[0].Cache := 'Slicer_Region'; s[0].Table := 'Sales'; s[0].Field := 'Region';
  s[0].R1 := 2; s[0].C1 := 5; s[0].R2 := 10; s[0].C2 := 7;
  s[1] := Default(TSlicer);
  s[1].Name := 'Region 1'; s[1].Caption := 'Where'; s[1].Cache := 'Slicer_Region1'; s[1].Pivot := 'ByItem';
  s[1].PivotSheet := out_.SheetId; s[1].Field := 'Region';
  s[1].R1 := 2; s[1].C1 := 5; s[1].R2 := 10; s[1].C2 := 7; s[1].DX1 := 12;
  SetLength(list, 1);
  list[0] := s[0]; data.Layout.SetSlicerList(list);
  list[0] := s[1]; out_.Layout.SetSlicerList(list);

  Check(Said(book, s[0]) = 'East North South', 'a table''s items: ' + Said(book, s[0]));
  Check(Said(book, s[1]) = 'East North South', 'a pivot field''s items: ' + Said(book, s[1]));
  Check(Choose(book, s[0], ['North', 'East']) = '', 'chosen in the table');
  Check((ch = data) and FilteredOut(data, 3) and not FilteredOut(data, 2), 'the other rows are hidden');
  Check(Said(book, s[0]) = 'East North South-', 'and said: ' + Said(book, s[0]));
  Check(SlicerFiltering(book, s[0]) and not SlicerFiltering(book, s[1]), 'one filters, one does not');
  Check(Choose(book, s[1], ['North', 'South']) = '', 'chosen in the pivot table');
  Check(Said(book, s[1]) = 'East- North South', 'and said: ' + Said(book, s[1]));
  Check((ch = out_) and (out_.Find(4, 2) <> nil) and (out_.Find(4, 2).Raw = '10'), 'the total leaves East out');
  Check((Length(out_.Layout.Pivots[0].Filters) = 1) and out_.Layout.Pivots[0].Filters[0].BySlicer and
    (PivotPageCount(out_.Layout.Pivots[0]) = 0), 'without making a filter line above the table');
  Check(Choose(book, s[1], []) <> '', 'something has to stay');

  file_ := GetTempDir + 'slicer_test' + IntToStr(GetProcessID) + '.xlsx';
  SaveXlsx(book, file_);
  back := TWorkbook.Create;
  back.Add('x');
  LoadXlsx(back, file_, left);
  Check((Pos('slicer', left.Text) = 0) and (Pos('shapes', left.Text) = 0) and (Pos('names', left.Text) = 0), 'nothing left out: ' + left.Text);
  list := back[0].Layout.SlicerList;
  Check((Length(list) = 1) and (list[0].Table = 'Sales') and (list[0].Caption = 'Region') and (list[0].R1 = 2) and (list[0].C2 = 7),
    'the table''s slicer comes back');
  if Length(list) = 1 then Check(Said(back, list[0]) = 'East North South-', 'with its choice');
  list := back[1].Layout.SlicerList;
  Check((Length(list) = 1) and (list[0].Pivot = 'ByItem') and (list[0].Caption = 'Where') and (list[0].DX1 = 12), 'and the pivot table''s');
  if Length(list) = 1 then
  begin
    Check(Said(back, list[0]) = 'East- North South', 'with its choice: ' + Said(back, list[0]));
    Check(Choose(back, list[0], ['East', 'North', 'South']) = '', 'all chosen again');
    Check((Length(back[1].Layout.Pivots[0].Filters) = 0) and (back[1].Find(5, 2).Raw = '14'), 'leaves no filter');
  end;
  back.Free;
  { rows put in above move a slicer }
  data.Layout.InsertLines(True, 1, 2);
  list := data.Layout.SlicerList;
  Check((list[0].R1 = 4) and (list[0].R2 = 12), 'a slicer moves with its cells');
  DeleteFile(file_);
  book.Free;
  items.Free;
  pick.Free;
  left.Free;
  WriteLn(total - fails, '/', total, ' checks passed');
  if fails > 0 then Halt(1);
end.
