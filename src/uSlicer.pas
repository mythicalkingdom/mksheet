unit uSlicer;
{$mode objfpc}{$H+}
{ Slicers: a panel of the items of a table's column or of a pivot table's field, choosing which are shown.
  What is chosen lives in the table's filter or in the pivot table; the slicer itself only says where it is. }

interface

uses Classes, SysUtils, uSheet, uWorkbook, uStyles;

{ the table of that name and the sheet it is on; -1 when there is none }
function SlicerTable(book: TWorkbook; const s: TSlicer; out sheet: TSheet): Integer;
{ the pivot table a slicer chooses in and its sheet; -1 when there is none }
function SlicerPivot(book: TWorkbook; const s: TSlicer; out sheet: TSheet): Integer;
{ the items of the slicer in the order shown; Objects[i] is 1 for one that is chosen.  False when what it filters is gone }
function SlicerItems(book: TWorkbook; const s: TSlicer; items: TStrings): Boolean;
{ whether something is left out }
function SlicerFiltering(book: TWorkbook; const s: TSlicer): Boolean;
{ shows the items chosen (every one of them: no filter).  changed is the sheet whose cells or rows changed.
  '' or why it cannot be done }
function SlicerChoose(book: TWorkbook; const s: TSlicer; chosen: TStrings; out changed: TSheet): string;

implementation

uses uFilter, uPivot;

function SlicerTable(book: TWorkbook; const s: TSlicer; out sheet: TSheet): Integer;
var
  i, k: Integer;
begin
  for i := 0 to book.Count - 1 do
    for k := 0 to High(book[i].Layout.Tables) do
      if SameText(book[i].Layout.Tables[k].Name, s.Table) then
      begin
        sheet := book[i];
        exit(k);
      end;
  sheet := nil;
  Result := -1;
end;

function SlicerPivot(book: TWorkbook; const s: TSlicer; out sheet: TSheet): Integer;
var
  k: Integer;
begin
  sheet := book.ById(s.PivotSheet);
  if sheet <> nil then
    for k := 0 to High(sheet.Layout.Pivots) do
      if SameText(sheet.Layout.Pivots[k].Name, s.Pivot) then exit(k);
  Result := -1;
end;

{ the area and column of a table slicer }
function TableColumn(book: TWorkbook; const s: TSlicer; out sh: TSheet; out a: TFilterArea; out col: Integer): Boolean;
var
  t, k: Integer;
begin
  Result := False;
  t := SlicerTable(book, s, sh);
  if t < 0 then exit;
  a := TableFilterArea(sh, t);
  for k := 0 to High(sh.Layout.Tables[t].Columns) do
    if SameText(sh.Layout.Tables[t].Columns[k].Name, s.Field) then
    begin
      col := a.C1 + k;
      exit(True);
    end;
end;

{ which items of field a pivot table leaves out: a list of them }
procedure HiddenOf(const def: TPivotDef; const field: string; list: TStringList);
var
  i: Integer;
begin
  list.Clear;
  list.CaseSensitive := False;
  for i := 0 to High(def.Filters) do
    if SameText(def.Filters[i].Field, field) and (def.Filters[i].Hidden <> PivotAllItems) then
    begin
      list.StrictDelimiter := True;
      list.Delimiter := #10;
      list.QuoteChar := #0;
      list.DelimitedText := def.Filters[i].Hidden;
      { one empty item is the blank cells }
      if def.Filters[i].Hidden = '' then list.Add('');
    end;
end;

function SlicerItems(book: TWorkbook; const s: TSlicer; items: TStrings): Boolean;
var
  sh, src: TSheet;
  a: TFilterArea;
  col, i, r, p: Integer;
  crit: string;
  chosen, hidden: TStringList;
  blank: Boolean;
begin
  items.Clear;
  Result := False;
  chosen := TStringList.Create;
  hidden := TStringList.Create;
  try
    chosen.CaseSensitive := False;
    if s.Table <> '' then
    begin
      if not TableColumn(book, s, sh, a, col) then exit;
      AreaValues(sh, a, col, items);
      blank := False;
      for r := a.Head + 1 to a.Last do
        if AutoText(sh, r, col) = '' then blank := True;
      if blank then items.Add('');
      { a rule of the filter's own is not a choice of items: all show as chosen }
      if AreaCriterion(sh, a, col, crit) and (Copy(crit, 1, 1) <> AutoRule) then ChoicesIn(crit, chosen) else chosen.Assign(items);
      for i := 0 to items.Count - 1 do items.Objects[i] := TObject(PtrInt(Ord(chosen.IndexOf(items[i]) >= 0)));
    end
    else
    begin
      p := SlicerPivot(book, s, sh);
      if p < 0 then exit;
      src := book.ById(sh.Layout.Pivots[p].SourceSheet);
      if src = nil then exit;
      PivotItems(src, sh.Layout.Pivots[p], s.Field, items);
      HiddenOf(sh.Layout.Pivots[p], s.Field, hidden);
      for i := 0 to items.Count - 1 do items.Objects[i] := TObject(PtrInt(Ord(hidden.IndexOf(items[i]) < 0)));
    end;
    Result := True;
  finally
    chosen.Free;
    hidden.Free;
  end;
end;

function SlicerFiltering(book: TWorkbook; const s: TSlicer): Boolean;
var
  items: TStringList;
  i: Integer;
begin
  Result := False;
  items := TStringList.Create;
  try
    if SlicerItems(book, s, items) then
      for i := 0 to items.Count - 1 do
        if items.Objects[i] = nil then exit(True);
  finally
    items.Free;
  end;
end;

function SlicerChoose(book: TWorkbook; const s: TSlicer; chosen: TStrings; out changed: TSheet): string;
var
  sh: TSheet;
  a: TFilterArea;
  col, i, k, n, p: Integer;
  items, pick: TStringList;
  def: TPivotDef;
  grid: TPivotGrid;
  hidden: string;
  left, any: Integer;
  onAxis: Boolean;
begin
  Result := '';
  changed := nil;
  items := TStringList.Create;
  pick := TStringList.Create;
  try
    if not SlicerItems(book, s, items) then exit('What this slicer filtered is gone.');
    pick.CaseSensitive := False;
    pick.Assign(chosen);
    hidden := '';
    left := 0;
    any := 0;
    for i := 0 to items.Count - 1 do
      if pick.IndexOf(items[i]) < 0 then
      begin
        if left > 0 then hidden := hidden + #10;
        hidden := hidden + items[i];
        Inc(left);
      end
      else Inc(any);
    if any = 0 then exit('At least one item has to stay.');
    if s.Table <> '' then
    begin
      if not TableColumn(book, s, sh, a, col) then exit('What this slicer filtered is gone.');
      pick.Clear;
      for i := 0 to items.Count - 1 do
        if chosen.IndexOf(items[i]) >= 0 then pick.Add(items[i]);
      if left = 0 then SetAreaCriterion(sh, a, col, '', False)
      else SetAreaCriterion(sh, a, col, ChoiceOf(pick), True);
      ApplyFilters(sh, a);
      changed := sh;
      exit;
    end;
    p := SlicerPivot(book, s, sh);
    def := sh.Layout.Pivots[p];
    { (copies: what Undo holds is not to change with them) }
    SetLength(def.Filters, Length(def.Filters));
    k := -1;
    for i := 0 to High(def.Filters) do
      if SameText(def.Filters[i].Field, s.Field) then k := i;
    if left = 0 then
    begin
      if k >= 0 then
        if def.Filters[k].BySlicer then
        begin
          for i := k to High(def.Filters) - 1 do def.Filters[i] := def.Filters[i + 1];
          SetLength(def.Filters, Length(def.Filters) - 1);
        end
        else def.Filters[k].Hidden := PivotAllItems;
    end
    else
    begin
      if k < 0 then
      begin
        k := Length(def.Filters);
        SetLength(def.Filters, k + 1);
        def.Filters[k] := Default(TPivotFilter);
        def.Filters[k].Field := s.Field;
        { a field that is nowhere in the table stays out of its Filters }
        onAxis := False;
        for n := 0 to High(def.RowFields) do onAxis := onAxis or SameText(def.RowFields[n], s.Field);
        for n := 0 to High(def.ColFields) do onAxis := onAxis or SameText(def.ColFields[n], s.Field);
        def.Filters[k].BySlicer := not onAxis;
      end;
      def.Filters[k].Hidden := hidden;
    end;
    Result := PivotCompute(book, def, grid);
    if Result <> '' then exit;
    if PivotOverwrites(sh, def, grid) > 0 then exit('The pivot table would grow over cells that are filled.');
    Result := PivotWrite(sh, def, grid);
    if Result <> '' then exit;
    sh.Layout.Pivots := Copy(sh.Layout.Pivots);
    sh.Layout.Pivots[p] := def;
    changed := sh;
  finally
    items.Free;
    pick.Free;
  end;
end;

end.
