{ Pivot tables of Excel files, read into our own and written back (included by uXlsx).  What is written holds no copy
  of the data: Excel builds the table again when it opens the file. }

const
  PivotNearZero = '1E-07';          { as the totals are judged in uPivot }
  PivotSubtotals: array[TPivotFunc] of string = ('sum', 'count', 'average', 'min', 'max');

{ ---- reading ---- }

type
  TTableRef = record
    Name: string;
    Sheet: Integer;
    Ref: string;
  end;
  TTableRefs = array of TTableRef;

{ "A1:C7" with or without $ }
function ParseArea(const s: string; out r1, c1, r2, c2: Integer): Boolean;
var
  p: Integer;
  t: string;
begin
  t := StringReplace(s, '$', '', [rfReplaceAll]);
  p := Pos(':', t);
  if p = 0 then Result := ParseRef(t, r1, c1) else Result := ParseRef(Copy(t, 1, p - 1), r1, c1);
  if not Result then exit;
  if p = 0 then begin r2 := r1; c2 := c1; end else Result := ParseRef(Copy(t, p + 1, MaxInt), r2, c2);
end;

{ an item of a cache as the text a cell with that value shows in a filter }
function CacheItemText(e: TDOMNode): string;
var
  kind, v: string;
  d: Double;
  y, m, day, h, n, s: Integer;
  fs: TFormatSettings;
begin
  kind := UTF8Encode(e.NodeName);
  v := Attr(e, 'v');
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  if kind = 'm' then exit('');
  if (kind = 'n') and TryStrToFloat(v, d, fs) then exit(NumToRaw(d));
  if (kind = 'd') and (Length(v) >= 10) then
  begin
    y := StrToIntDef(Copy(v, 1, 4), 0); m := StrToIntDef(Copy(v, 6, 2), 0); day := StrToIntDef(Copy(v, 9, 2), 0);
    h := StrToIntDef(Copy(v, 12, 2), 0); n := StrToIntDef(Copy(v, 15, 2), 0); s := StrToIntDef(Copy(v, 18, 2), 0);
    d := DateToSerial(y, m, day);
    if d > 0 then exit(NumToRaw(d + (h * 3600 + n * 60 + s) / 86400));
  end;
  if kind = 'b' then
    if (v = '1') or (v = 'true') then exit('TRUE') else exit('FALSE');
  Result := v;
end;

{ "does not equal 0", as set in Excel, or the narrow "not between" that is written here }
function IsZeroFilter(filters: TDOMNode): Boolean;
var
  list: TList;
  f: TDOMNode;
  kind: string;
begin
  list := NodeChildren(filters, 'filter');
  Result := list.Count = 1;
  if Result then
  begin
    f := TDOMNode(list[0]);
    kind := Attr(f, 'type');
    Result := (StrToIntDef(Attr(f, 'iMeasureFld'), 0) = 0) and
      (((kind = 'valueNotEqual') and (Attr(f, 'stringValue1') = '0')) or
       ((kind = 'valueNotBetween') and (Attr(f, 'stringValue1') = '-' + PivotNearZero) and (Attr(f, 'stringValue2') = PivotNearZero)));
  end;
  list.Free;
end;

{ whether a sort scope names the first of the values }
function ByFirstValue(scope: TDOMNode): Boolean;
var
  r: TDOMNode;
begin
  r := Child(Child(Child(scope, 'pivotArea'), 'references'), 'reference');
  Result := (r <> nil) and (Attr(r, 'field') = '4294967294') and (Child(r, 'x') <> nil) and (Attr(Child(r, 'x'), 'v') = '0');
end;

const
  PivotGroupBy: array[TPivotPart] of string = ('', 'years', 'quarters', 'months');

{ the part of a date a field of the cache is grouped by; ppNone when by something else, or not at all }
function CachePart(field: TDOMNode): TPivotPart;
var
  r: TDOMNode;
  by: string;
  p: TPivotPart;
begin
  Result := ppNone;
  r := Child(Child(field, 'fieldGroup'), 'rangePr');
  if r = nil then exit;
  by := Attr(r, 'groupBy');
  for p := ppYear to ppMonth do
    if by = PivotGroupBy[p] then Result := p;
end;

{ one pivot table; why it cannot be used, or '' with def filled and home its sheet }
function ReadPivot(book: TWorkbook; pt, cache: TXMLDocument; const tables: TTableRefs; out def: TPivotDef): string;
var
  home, holder: TSheet;
  root, e, src, pf, items, it: TDOMNode;
  fields, pfields, list, ilist: TList;
  names, shared: TStringList;
  ours: TStringArray;
  i, k, n, x, ncols, sheet, r1, c1, r2, c2: Integer;
  s, sname, ref, sub: string;
  g: TRange;
  func, fn: TPivotFunc;
  dataCount: Integer;

  procedure Hide(const field, item: string);
  var
    j, m: Integer;
  begin
    m := Length(def.Filters);
    for j := 0 to m - 1 do
      if SameText(def.Filters[j].Field, field) then
      begin
        def.Filters[j].Hidden := def.Filters[j].Hidden + #10 + item;
        exit;
      end;
    SetLength(def.Filters, m + 1);
    def.Filters[m].Field := field;
    def.Filters[m].Hidden := item;
  end;

  { the fields named under rowFields or colFields }
  function Axis(const node: string; var into: array of string; out count: Integer; values: Boolean): string;
  var
    a: TList;
    j, idx: Integer;
    f: TDOMNode;
  begin
    Result := '';
    count := 0;
    a := NodeChildren(Child(root, node), 'field');
    try
      for j := 0 to a.Count - 1 do
      begin
        idx := StrToIntDef(Attr(TDOMNode(a[j]), 'x'), -1);
        if idx = -2 then
        begin
          if (not values) and (dataCount > 1) then exit('several values as rows');
          Continue;
        end;
        if (idx < 0) or (idx > High(ours)) then exit('an unknown field');
        f := TDOMNode(fields[idx]);
        if (ours[idx] = '') or ((Child(f, 'fieldGroup') <> nil) and (CachePart(f) = ppNone)) then
          exit('grouped numbers, days or hand-made groups');
        if Attr(f, 'formula') <> '' then exit('a calculated field');
        into[count] := ours[idx];
        Inc(count);
      end;
    finally
      a.Free;
    end;
  end;

begin
  def := Default(TPivotDef);
  root := pt.DocumentElement;
  src := Child(cache.DocumentElement, 'cacheSource');
  if (src = nil) or (Attr(src, 'type') <> 'worksheet') then exit('data from outside the workbook');
  e := Child(src, 'worksheetSource');
  if (e = nil) or (Attr(e, 'r:id') <> '') then exit('data from another file');
  sname := Attr(e, 'sheet');
  ref := Attr(e, 'ref');
  sheet := -1;
  for i := 0 to book.Count - 1 do
    if SameText(book.Names[i], sname) then sheet := i;
  if ref = '' then
  begin
    { a table or a range name }
    s := Attr(e, 'name');
    for i := 0 to High(tables) do
      if SameText(tables[i].Name, s) then begin sheet := tables[i].Sheet; ref := tables[i].Ref; end;
  end;
  if ref <> '' then
  begin
    if (sheet < 0) or not ParseArea(ref, r1, c1, r2, c2) then exit('data that cannot be found');
  end
  else
  begin
    home := book[Max(0, sheet)];
    if not book.FindName(home, UTF8Encode(Attr(e, 'name')), holder, g) then exit('data that cannot be found');
    sheet := book.IndexOf(holder);
    r1 := g.R1; c1 := g.C1; r2 := g.R2; c2 := g.C2;
  end;
  if r2 <= r1 then exit('data that cannot be found');
  def.Name := Attr(root, 'name');
  def.SourceSheet := book[sheet].SheetId;
  def.SR1 := r1; def.SC1 := c1; def.SR2 := r2; def.SC2 := c2;
  e := Child(root, 'location');
  if (e = nil) or not ParseArea(Attr(e, 'ref'), r1, c1, r2, c2) then exit('no place on its sheet');
  def.R := r1; def.C := c1; def.Rows := r2 - r1 + 1; def.Cols := c2 - c1 + 1;
  { the one filter read is "leave out what totals zero" }
  if Child(root, 'filters') <> nil then
  begin
    if not IsZeroFilter(Child(root, 'filters')) then exit('label or value filters');
    def.HideZero := True;
  end;

  ours := PivotFieldNames(book[sheet], def.SR1, def.SC1, def.SR2, def.SC2);
  fields := NodeChildren(Child(cache.DocumentElement, 'cacheFields'), 'cacheField');
  pfields := NodeChildren(Child(root, 'pivotFields'), 'pivotField');
  list := NodeChildren(Child(root, 'dataFields'), 'dataField');
  shared := TStringList.Create;
  try
    { fields made by grouping come after those of the data }
    if (fields.Count < Length(ours)) or (pfields.Count < Length(ours)) then exit('data whose columns have changed');
    for i := 0 to High(ours) do
      if not SameText(Attr(TDOMNode(fields[i]), 'name'), Trim(AutoText(book[sheet], def.SR1, def.SC1 + i))) then
        if Attr(TDOMNode(fields[i]), 'name') <> ours[i] then
          if Pos(LowerCase(Trim(AutoText(book[sheet], def.SR1, def.SC1 + i))), LowerCase(Attr(TDOMNode(fields[i]), 'name'))) <> 1 then
            exit('data whose columns have changed');

    { a field grouped by date stands for one part of it; the further parts are fields of their own behind the data's }
    ncols := Length(ours);
    SetLength(ours, fields.Count);
    for i := 0 to fields.Count - 1 do
    begin
      e := TDOMNode(fields[i]);
      if i < ncols then
      begin
        if CachePart(e) <> ppNone then ours[i] := PivotGrouped(ours[i], CachePart(e));
      end
      else
      begin
        x := StrToIntDef(Attr(Child(e, 'fieldGroup'), 'base'), -1);
        if (x >= 0) and (x < ncols) and (CachePart(e) <> ppNone) then ours[i] := PivotGrouped(PivotBase(ours[x]), CachePart(e))
        else ours[i] := '';
      end;
    end;
    if pfields.Count > fields.Count then exit('data whose columns have changed');

    dataCount := list.Count;
    if dataCount = 0 then exit('no values');
    SetLength(def.Values, dataCount);
    for i := 0 to list.Count - 1 do
    begin
      e := TDOMNode(list[i]);
      x := StrToIntDef(Attr(e, 'fld'), -1);
      if (x < 0) or (x >= ncols) then exit('a calculated field');
      s := Attr(e, 'showDataAs');
      if (s <> '') and (s <> 'normal') then exit('values shown as percentages or differences');
      sub := Attr(e, 'subtotal');
      if sub = '' then sub := 'sum';
      func := pfSum;
      s := '';
      for fn := Low(TPivotFunc) to High(TPivotFunc) do
        if PivotSubtotals[fn] = sub then begin func := fn; s := sub; end;
      if s = '' then exit('a kind of total mkcalc does not have');
      def.Values[i].Field := PivotBase(ours[x]);
      def.Values[i].Func := func;
      def.Values[i].Title := Attr(e, 'name');
    end;

    SetLength(def.RowFields, pfields.Count);
    Result := Axis('rowFields', def.RowFields, n, False);
    SetLength(def.RowFields, n);
    if Result <> '' then exit;
    SetLength(def.ColFields, pfields.Count);
    Result := Axis('colFields', def.ColFields, n, True);
    SetLength(def.ColFields, n);
    if Result <> '' then exit;
    if (dataCount > 1) and (Attr(root, 'dataOnRows') = '1') then exit('several values as rows');

    { the items left out, and the filters' own choice }
    for i := 0 to pfields.Count - 1 do
    begin
      pf := TDOMNode(pfields[i]);
      if Attr(pf, 'axis') <> '' then
        if Child(pf, 'autoSortScope') <> nil then
        begin
          if (Attr(pf, 'axis') <> 'axisRow') or not ByFirstValue(Child(pf, 'autoSortScope')) then exit('sorting by another value or by columns');
          if Attr(pf, 'sortType') = 'descending' then def.Sort := psLargest else def.Sort := psSmallest;
        end
        else if Attr(pf, 'sortType') = 'descending' then exit('labels sorted Z to A');
      if Attr(pf, 'autoShow') = '1' then exit('a top or bottom filter');
      items := Child(pf, 'items');
      if (items = nil) or (Attr(pf, 'axis') = '') then Continue;
      if ours[i] = '' then Continue;
      shared.Clear;
      if PivotPart(ours[i]) <> ppNone then
      begin
        if Attr(pf, 'axis') = 'axisPage' then exit('a filter on grouped dates');
        { the groups: before the first date, each part, after the last }
        e := Child(Child(TDOMNode(fields[i]), 'fieldGroup'), 'groupItems');
        it := nil;
        if e <> nil then it := e.FirstChild;
        while it <> nil do
        begin
          if it.NodeType = ELEMENT_NODE then
            if PivotPart(ours[i]) = ppYear then shared.Add(Attr(it, 'v')) else shared.Add(IntToStr(shared.Count));
          it := it.NextSibling;
        end;
        if shared.Count > 1 then begin shared[0] := #0; shared[shared.Count - 1] := #0; end;
        e := nil;
      end
      else e := Child(TDOMNode(fields[i]), 'sharedItems');
      if e <> nil then
      begin
        it := e.FirstChild;
        while it <> nil do
        begin
          if it.NodeType = ELEMENT_NODE then shared.Add(CacheItemText(it));
          it := it.NextSibling;
        end;
      end;
      k := -1;
      s := '';
      ilist := NodeChildren(Child(root, 'pageFields'), 'pageField');
      for n := 0 to ilist.Count - 1 do
        if (StrToIntDef(Attr(TDOMNode(ilist[n]), 'fld'), -1) = i) and (Attr(TDOMNode(ilist[n]), 'item') <> '') then
          k := StrToIntDef(Attr(TDOMNode(ilist[n]), 'item'), -1);
      ilist.Free;
      ilist := NodeChildren(items, 'item');
      try
        for n := 0 to ilist.Count - 1 do
        begin
          e := TDOMNode(ilist[n]);
          if Attr(e, 't') <> '' then Continue;
          x := StrToIntDef(Attr(e, 'x'), -1);
          if (x < 0) or (x >= shared.Count) or (shared[x] = #0) then Continue;
          { a filter showing one item only leaves out all the others }
          if (Attr(e, 'h') = '1') or ((k >= 0) and (n <> k)) then Hide(ours[i], shared[x]);
        end;
      finally
        ilist.Free;
      end;
      { a field among the filters stays there, though nothing is left out }
      if Attr(pf, 'axis') = 'axisPage' then
      begin
        n := 0;
        while (n < Length(def.Filters)) and not SameText(def.Filters[n].Field, ours[i]) do Inc(n);
        if n = Length(def.Filters) then
        begin
          SetLength(def.Filters, n + 1);
          def.Filters[n].Field := ours[i];
          def.Filters[n].Hidden := PivotAllItems;
        end;
      end;
    end;
    Result := '';
  finally
    fields.Free;
    pfields.Free;
    list.Free;
    shared.Free;
  end;
end;

procedure ReadPivots(book: TWorkbook; sink: TZipSink; targets: TStrings; left: TStrings);
var
  i, j, k, n: Integer;
  rels, prels: TRelList;
  pt, cache, tdoc: TXMLDocument;
  tables: TTableRefs;
  def: TPivotDef;
  why, cpath: string;
begin
  tables := nil;
  for i := 0 to targets.Count - 1 do
  begin
    rels := PartRels(sink, targets[i]);
    for j := 0 to High(rels) do
      if (Pos('/table', rels[j].Kind) = Length(rels[j].Kind) - 5) and (sink.Get(rels[j].Target) <> nil) then
      begin
        tdoc := ParseXml(sink.Get(rels[j].Target));
        n := Length(tables);
        SetLength(tables, n + 1);
        tables[n].Name := Attr(tdoc.DocumentElement, 'displayName');
        tables[n].Sheet := i;
        tables[n].Ref := Attr(tdoc.DocumentElement, 'ref');
        tdoc.Free;
      end;
  end;
  for i := 0 to targets.Count - 1 do
  begin
    rels := PartRels(sink, targets[i]);
    for j := 0 to High(rels) do
    begin
      if (rels[j].Kind <> RelPivot) or (sink.Get(rels[j].Target) = nil) then Continue;
      prels := PartRels(sink, rels[j].Target);
      cpath := '';
      for k := 0 to High(prels) do
        if prels[k].Kind = RelPivotCache then cpath := prels[k].Target;
      pt := nil;
      cache := nil;
      try
        why := 'no data';
        if (cpath <> '') and (sink.Get(cpath) <> nil) then
        begin
          pt := ParseXml(sink.Get(rels[j].Target));
          cache := ParseXml(sink.Get(cpath));
          why := ReadPivot(book, pt, cache, tables, def);
        end;
        if why = '' then
        begin
          n := Length(book[i].Layout.Pivots);
          SetLength(book[i].Layout.Pivots, n + 1);
          book[i].Layout.Pivots[n] := def;
        end
        else LeftOut(left, 'pivot tables with ' + why + ' (their cells are kept)');
      finally
        pt.Free;
        cache.Free;
      end;
    end;
  end;
end;

{ ---- writing ---- }

{ whether Excel would take the table: it has to have its data, and every column a heading }
function PivotWritable(book: TWorkbook; const def: TPivotDef): Boolean;
var
  src: TSheet;
  c: Integer;
begin
  src := book.ById(def.SourceSheet);
  Result := (src <> nil) and (def.SR2 > def.SR1) and (Length(def.Values) > 0);
  if not Result then exit;
  for c := def.SC1 to def.SC2 do
    if Trim(AutoText(src, def.SR1, c)) = '' then exit(False);
end;

{ whether a field of the rows or columns groups the dates of a heading; the finest part it does so by }
function GroupedBy(const def: TPivotDef; const base: string; part: TPivotPart): Boolean;
var
  k: Integer;
begin
  Result := False;
  for k := 0 to High(def.RowFields) do
    if SameText(def.RowFields[k], PivotGrouped(base, part)) then exit(True);
  for k := 0 to High(def.ColFields) do
    if SameText(def.ColFields[k], PivotGrouped(base, part)) then exit(True);
end;

{ the cache (which fields there are, and the items of those the table is arranged by) and the table itself }
procedure PivotXml(book: TWorkbook; const def: TPivotDef; cacheId: Integer; out cacheXml, tableXml: string);
var
  src: TSheet;
  names: TStringArray;
  keys: array of string;          { the fields of the cache as ours are named: the data's, then further date parts }
  baseOf: array of Integer;       { the data column a field is of }
  firstDay, lastDay: array of Double;
  derived: string;
  part: TPivotPart;
  items: array of TStringList;
  axis, sattr, s, t, title: string;
  i, j, n, f, nv, pages, top, parent, y, m, d: Integer;
  x: Double;
  fs: TFormatSettings;
  used, titles: TStringList;
  isData, blank, num, text, whole: Boolean;
  o, hidden: TStringStream;
  hide: TStringArray;

  function FieldAt(const name: string): Integer;
  var
    k: Integer;
  begin
    for k := 0 to High(keys) do
      if SameText(keys[k], name) then exit(k);
    { a value or a filter names the heading, though the field is grouped }
    for k := 0 to High(names) do
      if SameText(names[k], name) then exit(k);
    Result := -1;
  end;

  function IsoDate(x: Double): string;
  var
    y, m, d: Integer;
  begin
    if not SerialToDate(Trunc(x), y, m, d) then begin y := 1900; m := 1; d := 1; end;
    Result := Format('%.4d-%.2d-%.2dT00:00:00', [y, m, d]);
  end;

  { the dates of a column as groups: before the first, each part, after the last }
  function GroupXml(column: Integer; part: TPivotPart; parent: Integer): string;
  var
    k, y1, y2, m, d, count: Integer;
    list: string;
  begin
    list := '<s v="&lt;' + IsoDate(firstDay[column]) + '"/>';
    count := 2;
    case part of
      ppMonth: for k := 1 to 12 do begin list := list + '<s v="' + PivotMonths[k] + '"/>'; Inc(count); end;
      ppQuarter: for k := 1 to 4 do begin list := list + '<s v="Qtr' + IntToStr(k) + '"/>'; Inc(count); end;
    else
      begin
        SerialToDate(Trunc(firstDay[column]), y1, m, d);
        SerialToDate(Trunc(lastDay[column]), y2, m, d);
        for k := y1 to y2 do begin list := list + '<s v="' + IntToStr(k) + '"/>'; Inc(count); end;
      end;
    end;
    list := list + '<s v="&gt;' + IsoDate(lastDay[column] + 1) + '"/>';
    Result := '<fieldGroup';
    if parent >= 0 then Result := Result + ' par="' + IntToStr(parent) + '"';
    Result := Result + ' base="' + IntToStr(column) + '"><rangePr groupBy="' + PivotGroupBy[part] + '" startDate="' + IsoDate(firstDay[column]) +
      '" endDate="' + IsoDate(lastDay[column] + 1) + '"/><groupItems count="' + IntToStr(count) + '">' + list + '</groupItems></fieldGroup>';
  end;

  { how many group items a grouped field has, the two ends included }
  function GroupCount(column: Integer; part: TPivotPart): Integer;
  var
    y1, y2, m, d: Integer;
  begin
    case part of
      ppMonth: Result := 14;
      ppQuarter: Result := 6;
    else
      begin
        SerialToDate(Trunc(firstDay[column]), y1, m, d);
        SerialToDate(Trunc(lastDay[column]), y2, m, d);
        Result := y2 - y1 + 3;
      end;
    end;
  end;

  function InList(const list: array of string; const name: string): Boolean;
  var
    k: Integer;
  begin
    for k := 0 to High(list) do
      if SameText(list[k], name) then exit(True);
    Result := False;
  end;

  function FilterOf(const name: string): Integer;
  var
    k: Integer;
  begin
    for k := 0 to High(def.Filters) do
      if SameText(def.Filters[k].Field, name) then exit(k);
    Result := -1;
  end;

  function Fields(const tag: string; const list: array of string; values: Boolean): string;
  var
    k, count: Integer;
  begin
    Result := '';
    count := 0;
    for k := 0 to High(list) do
      if FieldAt(list[k]) >= 0 then
      begin
        Result := Result + '<field x="' + IntToStr(FieldAt(list[k])) + '"/>';
        Inc(count);
      end;
    if values then begin Result := Result + '<field x="-2"/>'; Inc(count); end;
    if count > 0 then Result := '<' + tag + ' count="' + IntToStr(count) + '">' + Result + '</' + tag + '>';
  end;

begin
  src := book.ById(def.SourceSheet);
  names := PivotFieldNames(src, def.SR1, def.SC1, def.SR2, def.SC2);
  nv := Length(def.Values);
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  { a column grouped by date: its own field takes the finest part, each coarser one is a further field }
  SetLength(keys, Length(names));
  SetLength(baseOf, Length(names));
  SetLength(firstDay, Length(names));
  SetLength(lastDay, Length(names));
  for i := 0 to High(names) do
  begin
    keys[i] := names[i];
    baseOf[i] := i;
    for part := ppMonth downto ppYear do
      if GroupedBy(def, names[i], part) then
        if keys[i] = names[i] then keys[i] := PivotGrouped(names[i], part)
        else
        begin
          SetLength(keys, Length(keys) + 1);
          SetLength(baseOf, Length(keys));
          keys[High(keys)] := PivotGrouped(names[i], part);
          baseOf[High(keys)] := i;
        end;
    if keys[i] <> names[i] then
    begin
      firstDay[i] := MaxSerial;
      lastDay[i] := 1;
      for j := def.SR1 + 1 to def.SR2 do
        if (src.Find(j, def.SC1 + i) <> nil) and CellNumber(src.Find(j, def.SC1 + i), x) and (x >= 1) and (x <= MaxSerial) then
        begin
          firstDay[i] := Min(firstDay[i], x);
          lastDay[i] := Max(lastDay[i], x);
        end;
      if lastDay[i] < firstDay[i] then firstDay[i] := lastDay[i];
    end;
  end;
  SetLength(items, Length(names));
  o := TStringStream.Create('');
  titles := TStringList.Create;
  try
    o.WriteString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<pivotCacheDefinition xmlns="' + NsMain + '" xmlns:r="' + NsRel +
      '" saveData="0" refreshOnLoad="1" createdVersion="3" refreshedVersion="3" minRefreshableVersion="3">' +
      '<cacheSource type="worksheet"><worksheetSource ref="' + ColLetters(def.SC1) + IntToStr(def.SR1) + ':' + ColLetters(def.SC2) +
      IntToStr(def.SR2) + '" sheet="' + XmlEsc(book.Names[book.IndexOf(src)]) + '"/></cacheSource><cacheFields count="' + IntToStr(Length(keys)) + '">');
    for i := 0 to High(names) do
    begin
      if keys[i] <> names[i] then
      begin
        { dates that are grouped }
        parent := -1;
        for n := High(names) + 1 to High(keys) do
          if (baseOf[n] = i) and (parent < 0) then parent := n;
        { a column with empty cells says so, or Excel drops the grouping }
        blank := False;
        for j := def.SR1 + 1 to def.SR2 do
          if (src.Find(j, def.SC1 + i) = nil) or (src.Find(j, def.SC1 + i).Raw = '') then blank := True;
        if blank then sattr := 'containsNonDate="0" containsDate="1" containsString="0" containsBlank="1"'
        else sattr := 'containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0"';
        o.WriteString('<cacheField name="' + XmlEsc(names[i]) + '" numFmtId="14"><sharedItems ' + sattr + ' minDate="' + IsoDate(firstDay[i]) + '" maxDate="' + IsoDate(lastDay[i]) + '"/>' +
          GroupXml(i, PivotPart(keys[i]), parent) + '</cacheField>');
        Continue;
      end;
      o.WriteString('<cacheField name="' + XmlEsc(names[i]) + '" numFmtId="0">');
      if InList(def.RowFields, names[i]) or InList(def.ColFields, names[i]) or (FilterOf(names[i]) >= 0) then
      begin
        items[i] := TStringList.Create;
        PivotItems(src, def, names[i], items[i]);
        blank := False; num := False; text := False; whole := True;
        t := '';
        for j := 0 to items[i].Count - 1 do
        begin
          s := items[i][j];
          if s = '' then begin blank := True; t := t + '<m/>'; end
          else if TryStrToFloat(s, x, fs) then
          begin
            num := True;
            if Frac(x) <> 0 then whole := False;
            t := t + '<n v="' + XmlEsc(s) + '"/>';
          end
          else begin text := True; t := t + '<s v="' + XmlEsc(s) + '"/>'; end;
        end;
        sattr := '';
        if num and not text then
        begin
          if not blank then sattr := ' containsSemiMixedTypes="0"';
          sattr := sattr + ' containsString="0" containsNumber="1"';
          if whole then sattr := sattr + ' containsInteger="1"';
        end
        else if num then sattr := ' containsMixedTypes="1" containsNumber="1"';
        if blank then sattr := sattr + ' containsBlank="1"';
        o.WriteString('<sharedItems' + sattr + ' count="' + IntToStr(items[i].Count) + '">' + t + '</sharedItems>');
      end
      else o.WriteString('<sharedItems/>');
      o.WriteString('</cacheField>');
    end;
    for i := High(names) + 1 to High(keys) do
    begin
      if PivotPart(keys[i]) = ppYear then derived := 'Years' else derived := 'Quarters';
      for j := 0 to High(names) do
        if SameText(names[j], derived) then derived := derived + ' (' + names[baseOf[i]] + ')';
      n := 1;
      while titles.IndexOf(derived) >= 0 do begin Inc(n); derived := derived + ' ' + IntToStr(n); end;
      titles.Add(derived);
      o.WriteString('<cacheField name="' + XmlEsc(derived) + '" numFmtId="0" databaseField="0">' +
        GroupXml(baseOf[i], PivotPart(keys[i]), -1) + '</cacheField>');
    end;
    o.WriteString('</cacheFields></pivotCacheDefinition>');
    cacheXml := o.DataString;
    o.Size := 0;

    pages := 0;
    for i := 0 to High(def.Filters) do
      if (FieldAt(def.Filters[i].Field) >= 0) and not InList(def.RowFields, def.Filters[i].Field) and
         not InList(def.ColFields, def.Filters[i].Field) then Inc(pages);
    { Excel shows the filters above the table, and wants the rows for them }
    top := def.R;
    if (pages > 0) and (top < pages + 2) then top := pages + 2;
    s := '';
    if pages > 0 then s := ' rowPageCount="' + IntToStr(pages) + '" colPageCount="1"';
    o.WriteString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<pivotTableDefinition xmlns="' + NsMain + '" name="' +
      XmlEsc(def.Name) + '" cacheId="' + IntToStr(cacheId) + '" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" ' +
      'applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="3" ' +
      'minRefreshableVersion="3" createdVersion="3" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" ' +
      'outline="0" outlineData="0" multipleFieldFilters="0"><location ref="' + ColLetters(def.C) + IntToStr(top) + ':' +
      ColLetters(def.C + Max(1, def.Cols) - 1) + IntToStr(top + Max(2, def.Rows) - 1) + '" firstHeaderRow="1" firstDataRow="1" firstDataCol="' +
      IntToStr(Max(1, Length(def.RowFields))) + '"' + s + '/><pivotFields count="' + IntToStr(Length(keys)) + '">');
    for i := 0 to High(keys) do
    begin
      axis := '';
      if InList(def.RowFields, keys[i]) then axis := 'axisRow'
      else if InList(def.ColFields, keys[i]) then axis := 'axisCol'
      else if (i <= High(names)) and (keys[i] = names[i]) and (FilterOf(names[i]) >= 0) then axis := 'axisPage';
      isData := False;
      if i <= High(names) then
        for j := 0 to nv - 1 do isData := isData or SameText(def.Values[j].Field, names[i]);
      o.WriteString('<pivotField');
      if axis <> '' then o.WriteString(' axis="' + axis + '"');
      if isData then o.WriteString(' dataField="1"');
      o.WriteString(' compact="0" outline="0" showAll="0"');
      if (axis = 'axisRow') and (def.Sort = psSmallest) then o.WriteString(' sortType="ascending"');
      if (axis = 'axisRow') and (def.Sort = psLargest) then o.WriteString(' sortType="descending"');
      if axis = '' then begin o.WriteString('/>'); Continue; end;
      hide := nil;
      f := FilterOf(keys[i]);
      if (f >= 0) and (def.Filters[f].Hidden <> PivotAllItems) then
      begin
        hide := def.Filters[f].Hidden.Split([#10]);
        if Length(hide) = 0 then hide := [''];
      end;
      if (axis = 'axisPage') and (Length(hide) > 0) then o.WriteString(' multipleItemSelectionAllowed="1"');
      if PivotPart(keys[i]) <> ppNone then
      begin
        n := GroupCount(baseOf[i], PivotPart(keys[i]));
        o.WriteString('><items count="' + IntToStr(n + 1) + '">');
        SerialToDate(Trunc(firstDay[baseOf[i]]), y, m, d);
        for j := 0 to n - 1 do
        begin
          s := '';
          for f := 0 to High(hide) do
            if (j > 0) and (j < n - 1) and (((PivotPart(keys[i]) = ppYear) and (hide[f] = IntToStr(y + j - 1))) or
               ((PivotPart(keys[i]) <> ppYear) and (hide[f] = IntToStr(j)))) then s := ' h="1"';
          o.WriteString('<item' + s + ' x="' + IntToStr(j) + '"/>');
        end;
      end
      else
      begin
      o.WriteString('><items count="' + IntToStr(items[i].Count + 1) + '">');
      for j := 0 to items[i].Count - 1 do
      begin
        s := '';
        for n := 0 to High(hide) do
          if AnsiSameText(hide[n], items[i][j]) then s := ' h="1"';
        o.WriteString('<item' + s + ' x="' + IntToStr(j) + '"/>');
      end;
      end;
      o.WriteString('<item t="default"/></items>');
      if (axis = 'axisRow') and (def.Sort <> psLabel) then
        { the order is that of the first value }
        o.WriteString('<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" ' +
          'count="1" selected="0"><x v="0"/></reference></references></pivotArea></autoSortScope>');
      o.WriteString('</pivotField>');
    end;
    o.WriteString('</pivotFields>' + Fields('rowFields', def.RowFields, False) + Fields('colFields', def.ColFields, nv > 1));
    if pages > 0 then
    begin
      o.WriteString('<pageFields count="' + IntToStr(pages) + '">');
      for i := 0 to High(def.Filters) do
        if (FieldAt(def.Filters[i].Field) >= 0) and not InList(def.RowFields, def.Filters[i].Field) and
           not InList(def.ColFields, def.Filters[i].Field) then
          o.WriteString('<pageField fld="' + IntToStr(FieldAt(def.Filters[i].Field)) + '" hier="-1"/>');
      o.WriteString('</pageFields>');
    end;
    o.WriteString('<dataFields count="' + IntToStr(nv) + '">');
    for j := 0 to nv - 1 do
    begin
      { Excel wants the headings of the values to differ from each other and from the fields }
      title := PivotValueTitle(def.Values[j]);
      n := 1;
      s := title;
      while (titles.IndexOf(s) >= 0) or (FieldAt(s) >= 0) do
      begin
        Inc(n);
        s := title + ' ' + IntToStr(n);
      end;
      titles.Add(s);
      o.WriteString('<dataField name="' + XmlEsc(s) + '" fld="' + IntToStr(Max(0, FieldAt(def.Values[j].Field))) + '"');
      if def.Values[j].Func <> pfSum then o.WriteString(' subtotal="' + PivotSubtotals[def.Values[j].Func] + '"');
      o.WriteString(' baseField="0" baseItem="0"/>');
    end;
    o.WriteString('</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showLastColumn="1"/>');
    { lines that total zero: a filter on the values of the innermost row field }
    if def.HideZero and (Length(def.RowFields) > 0) and (FieldAt(def.RowFields[High(def.RowFields)]) >= 0) then
      { not "does not equal 0": Excel keeps what money leaves when it cancels out, such as -1E-10 }
      o.WriteString('<filters count="1"><filter fld="' + IntToStr(FieldAt(def.RowFields[High(def.RowFields)])) +
        '" type="valueNotBetween" evalOrder="-1" id="1" iMeasureFld="0" stringValue1="-' + PivotNearZero + '" stringValue2="' + PivotNearZero +
        '"><autoFilter ref="A1"><filterColumn colId="0"><customFilters><customFilter operator="lessThan" val="-' + PivotNearZero +
        '"/><customFilter operator="greaterThan" val="' + PivotNearZero + '"/></customFilters></filterColumn></autoFilter></filter></filters>');
    o.WriteString('</pivotTableDefinition>');
    tableXml := o.DataString;
  finally
    for i := 0 to High(items) do items[i].Free;
    titles.Free;
    o.Free;
  end;
end;
