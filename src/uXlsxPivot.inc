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

const
  { marks a table that leaves out zero lines though its one value filter is another }
  PivotZeroExt = '{6D6B6361-6C63-4E5A-8000-000000000001}';

  { the filter types of the format, label then value, in the order of TPivotOp ('' none) }
  LabelFilterTypes: array[TPivotOp] of string = ('captionEqual', 'captionNotEqual', 'captionGreaterThan',
    'captionGreaterThanOrEqual', 'captionLessThan', 'captionLessThanOrEqual', 'captionBetween', 'captionNotBetween',
    'captionBeginsWith', 'captionNotBeginsWith', 'captionEndsWith', 'captionNotEndsWith', 'captionContains',
    'captionNotContains', '', '');
  ValueFilterTypes: array[TPivotOp] of string = ('valueEqual', 'valueNotEqual', 'valueGreaterThan',
    'valueGreaterThanOrEqual', 'valueLessThan', 'valueLessThanOrEqual', 'valueBetween', 'valueNotBetween',
    '', '', '', '', '', '', 'count', 'count');

{ one filter of a table as a condition on the field named; False when it is of a kind mkcalc does not have }
function ReadCond(f: TDOMNode; const field: string; out cond: TPivotCond): Boolean;
var
  kind: string;
  op: TPivotOp;
  col, e: TDOMNode;
  list: TList;
begin
  cond := Default(TPivotCond);
  cond.Field := field;
  kind := Attr(f, 'type');
  Result := False;
  if kind = '' then exit;
  for op := Low(TPivotOp) to High(TPivotOp) do
    if (LabelFilterTypes[op] = kind) or (ValueFilterTypes[op] = kind) then
    begin
      Result := True;
      cond.Op := op;
      cond.ByValue := ValueFilterTypes[op] = kind;
      break;
    end;
  if not Result then exit;
  cond.Value := StrToIntDef(Attr(f, 'iMeasureFld'), 0);
  cond.A := Attr(f, 'stringValue1');
  cond.B := Attr(f, 'stringValue2');
  col := Child(Child(f, 'autoFilter'), 'filterColumn');
  if kind = 'count' then
  begin
    e := Child(col, 'top10');
    if (e = nil) or (Attr(e, 'percent') = '1') then exit(False);
    cond.A := Attr(e, 'val');
    if Attr(e, 'top') = '0' then cond.Op := poBottom else cond.Op := poTop;
  end
  else if cond.ByValue and (cond.A = '') and (Child(col, 'customFilters') <> nil) then
  begin
    { Excel keeps the figures of a value filter here only }
    list := NodeChildren(Child(col, 'customFilters'), 'customFilter');
    if list.Count > 0 then cond.A := Attr(TDOMNode(list[0]), 'val');
    if list.Count > 1 then cond.B := Attr(TDOMNode(list[1]), 'val');
    list.Free;
  end;
end;

{ "does not equal 0", as set in Excel, or the narrow "not between" that is written here }
function IsZeroCond(const cond: TPivotCond): Boolean;
begin
  Result := cond.ByValue and (cond.Value = 0) and
    (((cond.Op = poNotEquals) and (cond.A = '0')) or
     ((cond.Op = poNotBetween) and (cond.A = '-' + PivotNearZero) and (cond.B = PivotNearZero)));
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
  PivotGroupBy: array[TPivotPart] of string = ('', 'years', 'quarters', 'months', 'days', 'range');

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
  if by = '' then by := 'range';
  { spans of days and ranges of numbers stand alone: not one of several groupings of a field }
  if (by = 'range') or (by = 'days') then
  begin
    if (Attr(Child(field, 'fieldGroup'), 'par') <> '') or (Attr(field, 'databaseField') = '0') then exit;
    if by = 'days' then exit(ppDays) else exit(ppRange);
  end;
  for p := ppYear to ppMonth do
    if by = PivotGroupBy[p] then Result := p;
end;

{ the name of ours for a field of the cache that groups by spans of days or ranges of numbers }
function SpannedField(const name: string; field: TDOMNode): string;
var
  r: TDOMNode;
  start, y, m, d: Integer;
  from, wide: Double;
  s: string;
  fs: TFormatSettings;
begin
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  r := Child(Child(field, 'fieldGroup'), 'rangePr');
  wide := StrToFloatDef(Attr(r, 'groupInterval'), 1, fs);
  if CachePart(field) = ppDays then
  begin
    s := Attr(r, 'startDate');
    y := StrToIntDef(Copy(s, 1, 4), 1900); m := StrToIntDef(Copy(s, 6, 2), 1); d := StrToIntDef(Copy(s, 9, 2), 1);
    start := DateToSerial(y, m, d);
    if start = 0 then start := 1;
    Result := PivotRanged(name, ppDays, start, wide);
  end
  else
  begin
    from := StrToFloatDef(Attr(r, 'startNum'), 0, fs);
    Result := PivotRanged(name, ppRange, from, wide);
  end;
end;

{ the text of a part with an attribute of its first element <tag ...> given another value, or taken away when value = #0 }
function WithAttr(const xml, tag, attr, value: string): string;
var
  a, z, p, q: Integer;
begin
  Result := xml;
  a := Pos('<' + tag + ' ', Result);
  if a = 0 then exit;
  z := PosEx('>', Result, a);
  p := PosEx(' ' + attr + '="', Result, a);
  if (p = 0) or (p > z) then
  begin
    if value <> #0 then Insert(' ' + attr + '="' + value + '"', Result, a + Length(tag) + 1);
    exit;
  end;
  q := PosEx('"', Result, p + Length(attr) + 3);
  if value = #0 then Delete(Result, p, q - p + 1)
  else
  begin
    Delete(Result, p + Length(attr) + 3, q - p - Length(attr) - 3);
    Insert(value, Result, p + Length(attr) + 3);
  end;
end;

{ without the elements of one name, and what is in them }
function WithoutElements(const xml, tag: string): string;
var
  a, z: Integer;
begin
  Result := xml;
  repeat
    a := Pos('<' + tag + '>', Result);
    if a = 0 then a := Pos('<' + tag + ' ', Result);
    if a = 0 then exit;
    z := PosEx('>', Result, a);
    if Result[z - 1] <> '/' then
    begin
      z := PosEx('</' + tag + '>', Result, a);
      if z = 0 then exit;
      z := z + Length(tag) + 2;
    end;
    Delete(Result, a, z - a + 1);
  until False;
end;

{ without attributes that point at the styles of the file they came from, which are not the ones written here }
function WithoutFormats(const xml: string): string;
const
  Attrs: array[0..2] of string = ('dxfId', 'numFmtId', 'dataDxfId');
var
  p, q: Integer;
  name: string;
begin
  Result := WithoutElements(WithoutElements(WithoutElements(xml, 'formats'), 'conditionalFormats'), 'chartFormats');
  for name in Attrs do
  begin
    p := Pos(' ' + name + '="', Result);
    while p > 0 do
    begin
      q := PosEx('"', Result, p + Length(name) + 3);
      { Excel's own number formats are the same everywhere }
      if (name = 'numFmtId') and (StrToIntDef(Copy(Result, p + Length(name) + 3, q - p - Length(name) - 3), 999) < 164) then
        p := PosEx(' ' + name + '="', Result, q)
      else
      begin
        Delete(Result, p, q - p + 1);
        p := PosEx(' ' + name + '="', Result, p);
      end;
    end;
  end;
end;

function PartText(sink: TZipSink; const path: string): string;
var
  m: TStream;
begin
  Result := '';
  m := sink.Get(path);
  if (m = nil) or (m.Size = 0) then exit;
  SetLength(Result, m.Size);
  m.Position := 0;
  m.ReadBuffer(Result[1], Length(Result));
  m.Position := 0;
end;

{ holds a table that was not read, to be written back; only one made from cells of a sheet }
function KeepPivot(sh: TSheet; sink: TZipSink; const table, cache: string): Boolean;
var
  k: TKeptPivot;
  doc: TXMLDocument;
  loc, src: TDOMNode;
  ref: string;
  rects: TRects;
  rels: TRelList;
  i: Integer;
begin
  Result := False;
  if (cache = '') or (sink.Get(cache) = nil) then exit;
  k := Default(TKeptPivot);
  doc := ParseXml(sink.Get(table));
  try
    loc := Child(doc.DocumentElement, 'location');
    if loc = nil then exit;
    ref := Attr(loc, 'ref');
  finally
    doc.Free;
  end;
  doc := ParseXml(sink.Get(cache));
  try
    src := Child(doc.DocumentElement, 'cacheSource');
    if (src = nil) or (Attr(src, 'type') <> 'worksheet') then exit;
    src := Child(src, 'worksheetSource');
    if (src = nil) or (Attr(src, 'r:id') <> '') then exit;
  finally
    doc.Free;
  end;
  rects := ReadSqref(ref);
  if rects = nil then exit;
  k.R1 := rects[0].R1; k.C1 := rects[0].C1; k.R2 := rects[0].R2; k.C2 := rects[0].C2;
  k.Table := PartText(sink, table);
  k.Cache := PartText(sink, cache);
  rels := PartRels(sink, cache);
  for i := 0 to High(rels) do
    if Pos('/pivotCacheRecords', rels[i].Kind) > 0 then k.Records := PartText(sink, rels[i].Target);
  SetLength(sh.Layout.KeptPivots, Length(sh.Layout.KeptPivots) + 1);
  sh.Layout.KeptPivots[High(sh.Layout.KeptPivots)] := k;
  Result := True;
end;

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
procedure PivotXml(book: TWorkbook; const def: TPivotDef; cacheId: Integer; sliced: TStrings; extId: Integer; out cacheXml, tableXml: string);
var
  made: string;
  calcFrom: Integer;
  k: Integer;
  src: TSheet;
  names: TStringArray;
  keys: array of string;          { the fields of the cache as ours are named: the data's, then further date parts }
  baseOf: array of Integer;       { the data column a field is of }
  firstDay, lastDay: array of Double;
  word: string;
  derived: string;
  part: TPivotPart;
  items: array of TStringList;
  axis, sattr, s, t, title: string;
  i, j, n, f, nv, pages, top, parent, y, m, d: Integer;
  spanFrom, spanStep: Double;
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

  { where the spans of a column start (moved down to take in smaller values) and how many there are }
  procedure Spans(column: Integer; out start, step: Double; out count: Integer);
  begin
    PivotSpan(keys[column], start, step);
    if firstDay[column] < start then start := start - Ceil((start - firstDay[column]) / step - 1e-9) * step;
    count := Max(1, Floor((lastDay[column] - start) / step + 1e-9) + 1);
  end;

  { spans of days or ranges of numbers: before the first, each, after the last }
  function SpanXml(column: Integer; part: TPivotPart): string;
  var
    k, count: Integer;
    start, step, stop, x: Double;
    whole: Boolean;
    list, ends: string;
  begin
    Spans(column, start, step, count);
    stop := start + count * step;
    if part = ppDays then
    begin
      list := '<s v="&lt;' + IsoDate(start) + '"/>';
      for k := 0 to count - 1 do list := list + '<s v="' + IsoDate(start + k * step) + '"/>';
      list := list + '<s v="&gt;' + IsoDate(stop) + '"/>';
      ends := '<rangePr autoStart="0" autoEnd="0" groupBy="days" startDate="' + IsoDate(start) + '" endDate="' + IsoDate(stop) + '"';
    end
    else
    begin
      list := '<s v="&lt;' + uXlsx.Num(start) + '"/>';
      { Excel's own names, or it takes them for other groups and puts them out of order: with whole numbers a group
        stops one short of the next, except the last }
      whole := (Frac(start) = 0) and (Frac(step) = 0);
      for k := def.SR1 + 1 to def.SR2 do
        if (src.Find(k, def.SC1 + column) <> nil) and CellNumber(src.Find(k, def.SC1 + column), x) and (Frac(x) <> 0) then whole := False;
      for k := 0 to count - 1 do
      begin
        x := start + (k + 1) * step;
        if whole and (k < count - 1) then x := x - 1;
        list := list + '<s v="' + uXlsx.Num(start + k * step) + '-' + uXlsx.Num(x) + '"/>';
      end;
      list := list + '<s v="&gt;' + uXlsx.Num(stop) + '"/>';
      ends := '<rangePr autoStart="0" autoEnd="0" startNum="' + uXlsx.Num(start) + '" endNum="' + uXlsx.Num(stop) + '"';
    end;
    Result := '<fieldGroup base="' + IntToStr(column) + '">' + ends + ' groupInterval="' + uXlsx.Num(step) + '"/><groupItems count="' +
      IntToStr(count + 2) + '">' + list + '</groupItems></fieldGroup>';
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
    start, step: Double;
  begin
    if part in [ppDays, ppRange] then
    begin
      Spans(column, start, step, y1);
      exit(y1 + 2);
    end;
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

  { the filters on labels and values, and "leave out what totals zero" as a filter on the innermost row field }
  function FiltersXml: string;
  var
    k, fld, id: Integer;
    c: TPivotCond;
    zeroDone: Boolean;

    function Custom(const op, val: string): string;
    begin
      Result := '<customFilter';
      if op <> '' then Result := Result + ' operator="' + op + '"';
      Result := Result + ' val="' + XmlEsc(val) + '"/>';
    end;

    { * and ? stand for themselves }
    function Plain(const s: string): string;
    begin
      Result := StringReplace(StringReplace(StringReplace(s, '~', '~~', [rfReplaceAll]), '*', '~*', [rfReplaceAll]),
        '?', '~?', [rfReplaceAll]);
    end;

    procedure Add(const c: TPivotCond);
    var
      kind, a, b, body, strings: string;
      x: Double;
    begin
      a := c.A;
      b := c.B;
      if c.ByValue then
      begin
        kind := ValueFilterTypes[c.Op];
        if PivotNumber(c.A, x) then a := NumToRaw(x);
        if PivotNumber(c.B, x) then b := NumToRaw(x);
      end
      else kind := LabelFilterTypes[c.Op];
      if kind = '' then exit;
      strings := ' stringValue1="' + XmlEsc(a) + '"';
      if c.Op in [poBetween, poNotBetween] then strings := strings + ' stringValue2="' + XmlEsc(b) + '"';
      case c.Op of
        poEquals: if c.ByValue then body := Custom('', a) else body := Custom('', Plain(a));
        poNotEquals: if c.ByValue then body := Custom('notEqual', a) else body := Custom('notEqual', Plain(a));
        poGreater: body := Custom('greaterThan', a);
        poGreaterEq: body := Custom('greaterThanOrEqual', a);
        poLess: body := Custom('lessThan', a);
        poLessEq: body := Custom('lessThanOrEqual', a);
        poBetween: body := Custom('greaterThanOrEqual', a) + Custom('lessThanOrEqual', b);
        poNotBetween: body := Custom('lessThan', a) + Custom('greaterThan', b);
        poBegins: body := Custom('', Plain(a) + '*');
        poNotBegins: body := Custom('notEqual', Plain(a) + '*');
        poEnds: body := Custom('', '*' + Plain(a));
        poNotEnds: body := Custom('notEqual', '*' + Plain(a));
        poContains: body := Custom('', '*' + Plain(a) + '*');
        poNotContains: body := Custom('notEqual', '*' + Plain(a) + '*');
      end;
      if c.Op in [poTop, poBottom] then
      begin
        body := '<top10 val="' + XmlEsc(a) + '" filterVal="' + XmlEsc(a) + '"';
        if c.Op = poBottom then body := body + ' top="0"';
        body := body + '/>';
        strings := '';
      end
      else if c.Op = poBetween then body := '<customFilters and="1">' + body + '</customFilters>'
      else body := '<customFilters>' + body + '</customFilters>';
      Inc(id);
      Result := Result + '<filter fld="' + IntToStr(fld) + '" type="' + kind + '" evalOrder="-1" id="' + IntToStr(id) + '"';
      if c.ByValue then Result := Result + ' iMeasureFld="' + IntToStr(c.Value) + '"';
      Result := Result + strings + '><autoFilter ref="A1"><filterColumn colId="0">' + body + '</filterColumn></autoFilter></filter>';
    end;

  begin
    Result := '';
    id := 0;
    zeroDone := False;
    for k := 0 to High(def.Conds) do
    begin
      fld := FieldAt(def.Conds[k].Field);
      if (fld < 0) or not (InList(def.RowFields, def.Conds[k].Field) or InList(def.ColFields, def.Conds[k].Field)) then continue;
      if not def.Conds[k].ByValue and (PivotPart(def.Conds[k].Field) <> ppNone) then continue;
      Add(def.Conds[k]);
      { a field takes one filter on values: that one stands for "not zero" too }
      if def.Conds[k].ByValue and (Length(def.RowFields) > 0) and (def.Conds[k].Field = def.RowFields[High(def.RowFields)]) then
        zeroDone := True;
    end;
    if def.HideZero and not zeroDone and (Length(def.RowFields) > 0) then
    begin
      fld := FieldAt(def.RowFields[High(def.RowFields)]);
      if fld >= 0 then
      begin
        { not "does not equal 0": Excel keeps what money leaves when it cancels out, such as -1E-10 }
        c := Default(TPivotCond);
        c.ByValue := True;
        c.Op := poNotBetween;
        c.A := '-' + PivotNearZero;
        c.B := PivotNearZero;
        Inc(id);
        Result := Result + '<filter fld="' + IntToStr(fld) + '" type="valueNotBetween" evalOrder="-1" id="' + IntToStr(id) +
          '" iMeasureFld="0" stringValue1="' + c.A + '" stringValue2="' + c.B + '"><autoFilter ref="A1"><filterColumn colId="0">' +
          '<customFilters>' + Custom('lessThan', c.A) + Custom('greaterThan', c.B) + '</customFilters></filterColumn></autoFilter></filter>';
      end;
    end;
    if Result <> '' then Result := '<filters count="' + IntToStr(id) + '">' + Result + '</filters>';
  end;

  function ZeroDisplaced: Boolean;
  var
    k: Integer;
  begin
    Result := False;
    for k := 0 to High(def.Conds) do
      if def.Conds[k].ByValue and (Length(def.RowFields) > 0) and (def.Conds[k].Field = def.RowFields[High(def.RowFields)]) then exit(True);
  end;

  { whether a field has filters of both kinds, which the file has to say is allowed }
  function TwoKinds: Boolean;
  var
    j, k: Integer;
  begin
    Result := False;
    for j := 0 to High(def.Conds) do
      for k := 0 to High(def.Conds) do
        if (def.Conds[j].Field = def.Conds[k].Field) and (def.Conds[j].ByValue <> def.Conds[k].ByValue) then exit(True);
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
    for s in def.RowFields do
      if SameText(PivotBase(s), names[i]) and (PivotPart(s) in [ppDays, ppRange]) then keys[i] := s;
    for s in def.ColFields do
      if SameText(PivotBase(s), names[i]) and (PivotPart(s) in [ppDays, ppRange]) then keys[i] := s;
    if PivotPart(keys[i]) = ppRange then PivotBounds(src, def, names[i], firstDay[i], lastDay[i])
    else if keys[i] <> names[i] then
    begin
      firstDay[i] := ExcelMaxSerial;
      lastDay[i] := 1;
      for j := def.SR1 + 1 to def.SR2 do
        if (src.Find(j, def.SC1 + i) <> nil) and CellNumber(src.Find(j, def.SC1 + i), x) and (x >= 1) and (x <= LastSerial) then
        begin
          firstDay[i] := Min(firstDay[i], x);
          lastDay[i] := Max(lastDay[i], x);
        end;
      if lastDay[i] < firstDay[i] then firstDay[i] := lastDay[i];
    end;
  end;
  { Excel gives no slicer to a table that says it was made by the 2007 version }
  if sliced.Count > 0 then made := '6' else made := '3';
  { the calculated fields come last }
  calcFrom := Length(keys);
  SetLength(keys, calcFrom + Length(def.Calcs));
  for i := 0 to High(def.Calcs) do keys[calcFrom + i] := def.Calcs[i].Name;
  SetLength(items, Length(names));
  o := TStringStream.Create('');
  titles := TStringList.Create;
  try
    o.WriteString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<pivotCacheDefinition xmlns="' + NsMain + '" xmlns:r="' + NsRel +
      '" saveData="0" refreshOnLoad="1" createdVersion="' + made + '" refreshedVersion="' + made + '" minRefreshableVersion="3">' +
      '<cacheSource type="worksheet"><worksheetSource ref="' + ColLetters(def.SC1) + IntToStr(def.SR1) + ':' + ColLetters(def.SC2) +
      IntToStr(def.SR2) + '" sheet="' + XmlEsc(book.Names[book.IndexOf(src)]) + '"/></cacheSource><cacheFields count="' + IntToStr(Length(keys)) + '">');
    for i := 0 to High(names) do
    begin
      if PivotPart(keys[i]) = ppRange then
      begin
        o.WriteString('<cacheField name="' + XmlEsc(names[i]) + '" numFmtId="0"><sharedItems containsSemiMixedTypes="0" ' +
          'containsString="0" containsNumber="1" minValue="' + uXlsx.Num(firstDay[i]) + '" maxValue="' + uXlsx.Num(lastDay[i]) + '"/>' +
          SpanXml(i, ppRange) + '</cacheField>');
        Continue;
      end;
      if keys[i] <> names[i] then
      begin
        { dates that are grouped }
        parent := -1;
        for n := High(names) + 1 to calcFrom - 1 do
          if (baseOf[n] = i) and (parent < 0) then parent := n;
        { a column with empty cells says so, or Excel drops the grouping }
        blank := False;
        for j := def.SR1 + 1 to def.SR2 do
          if (src.Find(j, def.SC1 + i) = nil) or (src.Find(j, def.SC1 + i).Raw = '') then blank := True;
        if blank then sattr := 'containsNonDate="0" containsDate="1" containsString="0" containsBlank="1"'
        else sattr := 'containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0"';
        o.WriteString('<cacheField name="' + XmlEsc(names[i]) + '" numFmtId="14"><sharedItems ' + sattr + ' minDate="' + IsoDate(firstDay[i]) + '" maxDate="' + IsoDate(lastDay[i]) + '"/>' +
          IfThen(PivotPart(keys[i]) = ppDays, SpanXml(i, ppDays), GroupXml(i, PivotPart(keys[i]), parent)) + '</cacheField>');
        Continue;
      end;
      o.WriteString('<cacheField name="' + XmlEsc(names[i]) + '" numFmtId="0">');
      if InList(def.RowFields, names[i]) or InList(def.ColFields, names[i]) or (FilterOf(names[i]) >= 0) or (sliced.IndexOf(names[i]) >= 0) then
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
    for i := High(names) + 1 to calcFrom - 1 do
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
    for i := 0 to High(def.Calcs) do
      o.WriteString('<cacheField name="' + XmlEsc(def.Calcs[i].Name) + '" numFmtId="0" formula="' +
        XmlEsc(OpenToExcelFormula(def.Calcs[i].Formula)) + '" databaseField="0"/>');
    o.WriteString('</cacheFields>');
    { the number slicers know this cache by }
    if sliced.Count > 0 then
      o.WriteString('<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
        '<x14:pivotCacheDefinition pivotCacheId="' + IntToStr(extId) + '"/></ext></extLst>');
    o.WriteString('</pivotCacheDefinition>');
    cacheXml := o.DataString;
    o.Size := 0;

    pages := 0;
    for i := 0 to High(def.Filters) do
      if (FieldAt(def.Filters[i].Field) >= 0) and not def.Filters[i].BySlicer and not InList(def.RowFields, def.Filters[i].Field) and
         not InList(def.ColFields, def.Filters[i].Field) then Inc(pages);
    { Excel shows the filters above the table, and wants the rows for them }
    top := def.R;
    if (pages > 0) and (top < pages + 2) then top := pages + 2;
    s := '';
    if pages > 0 then s := ' rowPageCount="' + IntToStr(pages) + '" colPageCount="1"';
    o.WriteString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<pivotTableDefinition xmlns="' + NsMain + '" name="' +
      XmlEsc(def.Name) + '" cacheId="' + IntToStr(cacheId) + '" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" ' +
      'applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="' + made + '" ' +
      'minRefreshableVersion="3" createdVersion="' + made + '" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" ' +
      'outline="0" outlineData="0" multipleFieldFilters="' + IntToStr(Ord(TwoKinds)) + '"><location ref="' + ColLetters(def.C) + IntToStr(top) + ':' +
      ColLetters(def.C + Max(1, def.Cols) - 1) + IntToStr(top + Max(2, def.Rows) - 1) + '" firstHeaderRow="1" firstDataRow="1" firstDataCol="' +
      IntToStr(Max(1, Length(def.RowFields))) + '"' + s + '/><pivotFields count="' + IntToStr(Length(keys)) + '">');
    for i := 0 to High(keys) do
    begin
      axis := '';
      if InList(def.RowFields, keys[i]) then axis := 'axisRow'
      else if InList(def.ColFields, keys[i]) then axis := 'axisCol'
      else if (i <= High(names)) and (keys[i] = names[i]) and (FilterOf(names[i]) >= 0) then
      begin
        if not def.Filters[FilterOf(names[i])].BySlicer then axis := 'axisPage';
      end;
      isData := False;
      if (i <= High(names)) or (i >= calcFrom) then
        for j := 0 to nv - 1 do isData := isData or SameText(def.Values[j].Field, keys[i]) or ((i <= High(names)) and SameText(def.Values[j].Field, names[i]));
      o.WriteString('<pivotField');
      if i >= calcFrom then
      begin
        if isData then o.WriteString(' dataField="1"');
        o.WriteString(' compact="0" outline="0" showAll="0" dragToRow="0" dragToCol="0" dragToPage="0" defaultSubtotal="0"/>');
        Continue;
      end;
      if axis <> '' then o.WriteString(' axis="' + axis + '"');
      if isData then o.WriteString(' dataField="1"');
      o.WriteString(' compact="0" outline="0" showAll="0"');
      if (axis = 'axisRow') and (def.Sort = psSmallest) then o.WriteString(' sortType="ascending"');
      if (axis = 'axisRow') and (def.Sort = psLargest) then o.WriteString(' sortType="descending"');
      { a field a slicer chooses in lists its items though it is nowhere in the table }
      if (axis = '') and ((i > High(names)) or ((sliced.IndexOf(names[i]) < 0) and (FilterOf(names[i]) < 0))) then
      begin
        o.WriteString('/>');
        Continue;
      end;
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
          { the item as ours is named }
          word := '';
          if (j > 0) and (j < n - 1) then
            if PivotPart(keys[i]) = ppYear then word := IntToStr(y + j - 1)
            else if PivotPart(keys[i]) in [ppDays, ppRange] then
            begin
              Spans(baseOf[i], spanFrom, spanStep, f);
              word := uXlsx.Num(spanFrom + (j - 1) * spanStep);
            end
            else word := IntToStr(j);
          for f := 0 to High(hide) do
            if (word <> '') and (hide[f] = word) then s := ' h="1"';
          { Excel takes no filter on the labels of grouped dates: what it leaves out is unticked instead }
          for f := 0 to High(def.Conds) do
            if (def.Conds[f].Field = keys[i]) and not def.Conds[f].ByValue then
            begin
              if (j < n - 1) and not PivotGroupPasses(def.Conds[f], word) then s := ' h="1"';
            end;
          f := -1;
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
        if (FieldAt(def.Filters[i].Field) >= 0) and not def.Filters[i].BySlicer and not InList(def.RowFields, def.Filters[i].Field) and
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
      case def.Values[j].Show of
        shOfTotal: o.WriteString(' showDataAs="percentOfTotal" numFmtId="10"');
        shOfRow: o.WriteString(' showDataAs="percentOfRow" numFmtId="10"');
        shOfColumn: o.WriteString(' showDataAs="percentOfCol" numFmtId="10"');
        shRunning: o.WriteString(' showDataAs="runTotal"');
        shDifference: o.WriteString(' showDataAs="difference"');
      end;
      { the field a running total or a difference runs along; 1048828: the item before }
      k := 0;
      if (def.Values[j].Show in [shRunning, shDifference]) and (Length(def.RowFields) > 0) then
        k := Max(0, FieldAt(def.RowFields[High(def.RowFields)]));
      o.WriteString(' baseField="' + IntToStr(k) + '" baseItem="');
      if def.Values[j].Show = shDifference then o.WriteString('1048828"/>') else o.WriteString('0"/>');
    end;
    o.WriteString('</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showLastColumn="1"/>');
    o.WriteString(FiltersXml);
    { "not zero" is a filter on values too, and a field takes one: noted beside it when the field has another }
    if def.HideZero and ZeroDisplaced then o.WriteString('<extLst><ext uri="' + PivotZeroExt + '"/></extLst>');
    o.WriteString('</pivotTableDefinition>');
    tableXml := o.DataString;
  finally
    for i := 0 to High(items) do items[i].Free;
    titles.Free;
    o.Free;
  end;
end;

{ one pivot table; why it cannot be used, or '' with def filled and home its sheet }
function ReadPivot(book: TWorkbook; pt, cache: TXMLDocument; const tables: TTableRefs; out def: TPivotDef): string;
var
  bases: array of Integer;
  cond: TPivotCond;
  home, holder: TSheet;
  root, e, src, pf, items, it: TDOMNode;
  fields, pfields, list, ilist: TList;
  names, shared: TStringList;
  ours: TStringArray;
  i, k, n, x, ncols, sheet, r1, c1, r2, c2: Integer;
  spanFrom, spanStep: Double;
  s, sname, ref, sub: string;
  g: TRange;
  func, fn: TPivotFunc;
  dataCount: Integer;
  slicing: Boolean;       { the items left out are of a field that is not among the filters }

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
    def.Filters[m].BySlicer := slicing;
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
  if Child(cache.DocumentElement, 'calculatedItems') <> nil then exit('calculated items');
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
      if Attr(e, 'formula') <> '' then
      begin
        { a calculated field: a value only }
        ours[i] := Attr(e, 'name');
        SetLength(def.Calcs, Length(def.Calcs) + 1);
        def.Calcs[High(def.Calcs)].Name := ours[i];
        def.Calcs[High(def.Calcs)].Formula := ExcelToOpenFormula(Attr(e, 'formula'));
      end
      else if i < ncols then
      begin
        if CachePart(e) in [ppDays, ppRange] then ours[i] := SpannedField(ours[i], e)
        else if CachePart(e) <> ppNone then ours[i] := PivotGrouped(ours[i], CachePart(e));
      end
      else
      begin
        x := StrToIntDef(Attr(Child(e, 'fieldGroup'), 'base'), -1);
        if (x >= 0) and (x < ncols) and (CachePart(e) in [ppYear, ppQuarter, ppMonth]) then ours[i] := PivotGrouped(PivotBase(ours[x]), CachePart(e))
        else ours[i] := '';
      end;
    end;
    if pfields.Count > fields.Count then exit('data whose columns have changed');

    dataCount := list.Count;
    if dataCount = 0 then exit('no values');
    SetLength(def.Values, dataCount);
    bases := nil;
    for i := 0 to list.Count - 1 do
    begin
      e := TDOMNode(list[i]);
      x := StrToIntDef(Attr(e, 'fld'), -1);
      if (x < 0) or (x > High(ours)) or ((x >= ncols) and (PivotCalcIndex(def, ours[x]) < 0)) then exit('a value of an unknown field');
      s := Attr(e, 'showDataAs');
      if s = 'percentOfTotal' then def.Values[i].Show := shOfTotal
      else if s = 'percentOfRow' then def.Values[i].Show := shOfRow
      else if s = 'percentOfCol' then def.Values[i].Show := shOfColumn
      else if (s = 'runTotal') or ((s = 'difference') and (Attr(e, 'baseItem') = '1048828')) then
      begin
        if s = 'runTotal' then def.Values[i].Show := shRunning else def.Values[i].Show := shDifference;
        SetLength(bases, Length(bases) + 1);
        bases[High(bases)] := StrToIntDef(Attr(e, 'baseField'), -1);
      end
      else if (s <> '') and (s <> 'normal') then exit('values shown as differences from a chosen item, or ranks');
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
    { running totals and differences are worked down the innermost row field only }
    for n := 0 to High(bases) do
      if (Length(def.RowFields) = 0) or (bases[n] < 0) or (bases[n] > High(ours)) or
        (ours[bases[n]] <> def.RowFields[High(def.RowFields)]) then exit('running totals along another field');
    if (dataCount > 1) and (Attr(root, 'dataOnRows') = '1') then exit('several values as rows');

    { the filters on labels and on values; "not zero" on the innermost row field is a setting of the table }
    if Child(root, 'filters') <> nil then
    begin
      ilist := NodeChildren(Child(root, 'filters'), 'filter');
      try
        for n := 0 to ilist.Count - 1 do
        begin
          x := StrToIntDef(Attr(TDOMNode(ilist[n]), 'fld'), -1);
          if (x < 0) or (x > High(ours)) or (ours[x] = '') then exit('label or value filters on fields it does not group by');
          if not ReadCond(TDOMNode(ilist[n]), ours[x], cond) then exit('date, percent or sum filters');
          if (cond.Value < 0) or (cond.Value >= dataCount) then exit('a filter on an unknown value');
          if IsZeroCond(cond) and (Length(def.RowFields) > 0) and (cond.Field = def.RowFields[High(def.RowFields)]) then
            def.HideZero := True
          else
          begin
            SetLength(def.Conds, Length(def.Conds) + 1);
            def.Conds[High(def.Conds)] := cond;
          end;
        end;
      finally
        ilist.Free;
      end;
    end;

    e := Child(Child(root, 'extLst'), 'ext');
    while e <> nil do
    begin
      if (e.NodeType = ELEMENT_NODE) and (Attr(e, 'uri') = PivotZeroExt) then def.HideZero := True;
      e := e.NextSibling;
    end;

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
      if items = nil then Continue;
      if ours[i] = '' then Continue;
      { a field nowhere in the table: a slicer may leave items of it out }
      slicing := Attr(pf, 'axis') = '';
      if slicing and (PivotPart(ours[i]) <> ppNone) then Continue;
      shared.Clear;
      if PivotPart(ours[i]) <> ppNone then
      begin
        if Attr(pf, 'axis') = 'axisPage' then exit('a filter on grouped dates or numbers');
        { the groups: before the first date, each part, after the last }
        e := Child(Child(TDOMNode(fields[i]), 'fieldGroup'), 'groupItems');
        it := nil;
        if e <> nil then it := e.FirstChild;
        while it <> nil do
        begin
          if it.NodeType = ELEMENT_NODE then
            if PivotPart(ours[i]) = ppYear then shared.Add(Attr(it, 'v'))
            else if PivotPart(ours[i]) in [ppDays, ppRange] then
            begin
              PivotSpan(ours[i], spanFrom, spanStep);
              shared.Add(Num(spanFrom + (shared.Count - 1) * spanStep));
            end
            else shared.Add(IntToStr(shared.Count));
          it := it.NextSibling;
        end;
        { the first group holds the rows with no date }
        if shared.Count > 1 then begin shared[0] := ''; shared[shared.Count - 1] := #0; end;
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
        else if KeepPivot(book[i], sink, rels[j].Target, cpath) then
          LeftOut(left, 'pivot tables with ' + why + ' (not refreshed here; saved back to .xlsx)')
        else LeftOut(left, 'pivot tables with ' + why + ' (their cells are kept)');
      finally
        pt.Free;
        cache.Free;
      end;
    end;
  end;
end;

{ ---- writing ---- }

