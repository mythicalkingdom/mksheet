{ What a Range can do, and its members by name (included by uVbaRange.inc) }

procedure TRangeObj.SelectIt;
var
  s: TVbaSelection;
  i: Integer;
begin
  if Sheet <> Host.Active then VbaFail(1004, 'Select: the sheet of the range is not the active one');
  SetLength(s.Areas, Length(Areas));
  for i := 0 to High(Areas) do s.Areas[i] := Areas[i];
  s.ActR := Areas[0].R1;
  s.ActC := Areas[0].C1;
  Host.SetSelection(Sheet, s);
end;

{ Excel's "insert cut (or copied) cells".  Whole rows or columns of one sheet; anything else is refused rather than
  putting in empty cells where the macro expects its own. }
procedure TRangeObj.InsertClip;
var
  g, src, dst: TRange;
  cols, rows: Boolean;
  at, start, n, from, i, lastR, lastC: Integer;
  size: array of Double;
  lineLook: array of Word;
  msg: string;

  procedure Check(const m: string);
  begin
    if m <> '' then VbaFail(1004, m);
  end;

begin
  cols := False;
  rows := False;
  if (Length(Host.Clip) = 1) and (Length(Areas) = 1) and (Host.ClipSheet = Sheet) then
  begin
    g := Host.Clip[0];
    cols := (g.R1 = 1) and (g.R2 >= MaxRow) and (First.R1 = 1) and (First.R2 >= MaxRow);
    rows := (g.C1 = 1) and (g.C2 >= MaxCol) and (First.C1 = 1) and (First.C2 >= MaxCol);
  end;
  if not (cols or rows) then
    VbaFail(1004, 'Inserting cut or copied cells is supported for whole rows or columns of the same sheet only');
  if cols then begin at := First.C1; start := g.C1; n := g.C2 - g.C1 + 1; end
  else begin at := First.R1; start := g.R1; n := g.R2 - g.R1 + 1; end;
  { cut and put back where it already is }
  if Host.ClipCut and (at >= start) and (at <= start + n) then
  begin
    Host.ClipSheet := nil;
    exit;
  end;
  if not Host.ClipCut and (at > start) and (at < start + n) then VbaFail(1004, 'Cells cannot be inserted inside what is copied');
  if (rows and (n > 20000)) or (cols and (n > 2000)) then VbaFail(7, 'Too much to insert at once');
  { the sizes go along }
  SetLength(size, n);
  SetLength(lineLook, n);
  for i := 0 to n - 1 do lineLook[i] := Sheet.Layout.LineStyle(rows, start + i);
  for i := 0 to n - 1 do
    if cols then size[i] := Sheet.Layout.ColWidth(start + i) else size[i] := Sheet.Layout.RowHeight(start + i);
  if cols then msg := InsertCols(Sheet, at, n) else msg := InsertRows(Sheet, at, n);
  Check(msg);
  from := start;
  if from >= at then Inc(from, n);
  lastR := 1;
  lastC := 1;
  UsedEnd(Sheet, lastR, lastC);
  for i := 0 to n - 1 do
  begin
    if cols then Sheet.Layout.SetColWidth(at + i, size[i]) else Sheet.Layout.SetRowHeight(at + i, size[i]);
    Sheet.Layout.SetLineStyle(rows, at + i, lineLook[i]);
  end;
  if cols then
  begin
    src := NormRange(1, from, lastR, from + n - 1);
    dst := NormRange(1, at, lastR, at + n - 1);
  end
  else
  begin
    src := NormRange(from, 1, from + n - 1, lastC);
    dst := NormRange(at, 1, at + n - 1, lastC);
  end;
  if Host.ClipCut then
  begin
    { formulas that point at the moved cells follow them }
    Check(MoveRange(Sheet, src, dst.R1, dst.C1));
    if cols then msg := DeleteCols(Sheet, from, from + n - 1) else msg := DeleteRows(Sheet, from, from + n - 1);
    Check(msg);
    Host.ClipSheet := nil;
  end
  else
    TRangeObj.CreateAreas(Host, Sheet, [src], rsCells).CopyTo(TRangeObj.CreateAreas(Host, Sheet, [dst], rsCells), -4104);
  Sheet.MarkChanged;
  Host.Wrote;
end;

{ cut and paste: on one sheet the formulas that point at the cells follow them }
procedure TRangeObj.MoveHere(from: TSheet; const g: TRange);
var
  src: TRange;
  msg: string;
begin
  src := TRangeObj.CreateAreas(Host, from, [g], rsCells).Clipped(g, True);
  if from = Sheet then
  begin
    msg := MoveRange(Sheet, src, First.R1, First.C1);
    if msg <> '' then VbaFail(1004, msg);
    Sheet.MarkChanged;
    Host.Wrote;
  end
  else
  begin
    TRangeObj.CreateAreas(Host, from, [src], rsCells).CopyTo(Self, -4104);
    ClearCut(from, src, Self);
  end;
end;

{ whole rows or whole columns only: moving a block of cells about is not here yet }
procedure TRangeObj.InsertOrDelete(insert_: Boolean; const args: TVbaArgs);
var
  k, i, j, lastR, lastC: Integer;
  a, t: TRange;
  rows, cols, down: Boolean;
  shift: Integer;
  msg: string;
  order: TAreas;
begin
  if insert_ and (Host.ClipSheet <> nil) then
  begin
    InsertClip;
    exit;
  end;
  SetLength(order, Length(Areas));
  for i := 0 to High(Areas) do order[i] := Areas[i];
  { from the far end, so that the earlier areas stay where they are }
  for i := 0 to High(order) do
    for j := i + 1 to High(order) do
      if (order[j].R1 > order[i].R1) or (order[j].C1 > order[i].C1) then
      begin
        t := order[i];
        order[i] := order[j];
        order[j] := t;
      end;
  for k := 0 to High(order) do
  begin
    a := order[k];
    lastR := 1;
    lastC := 1;
    cols := (a.R1 = 1) and (a.R2 >= MaxRow);
    rows := (a.C1 = 1) and (a.C2 >= MaxCol);
    msg := '';
    if cols then
    begin
      if insert_ then msg := InsertCols(Sheet, a.C1, a.C2 - a.C1 + 1) else msg := DeleteCols(Sheet, a.C1, a.C2);
    end
    else if rows then
    begin
      if insert_ then msg := InsertRows(Sheet, a.R1, a.R2 - a.R1 + 1)
      else
      begin
        { in a filtered list only the rows that show are deleted, from the bottom in runs }
        UsedEnd(Sheet, lastR, lastC);
        j := Min(a.R2, Max(a.R1, Max(lastR, Sheet.Layout.AutoR2)));
        if Sheet.Layout.AutoOn and (Length(Sheet.Layout.AutoCols) > 0) and (a.R1 <= Sheet.Layout.AutoR2) then
          while (j >= a.R1) and (msg = '') do
          begin
            if FilteredOut(Sheet, j) then
            begin
              Dec(j);
              continue;
            end;
            i := j;
            while (i > a.R1) and not FilteredOut(Sheet, i - 1) do Dec(i);
            msg := DeleteRows(Sheet, i, j);
            j := i - 1;
          end
        else
          msg := DeleteRows(Sheet, a.R1, a.R2);
      end;
    end
    else
    begin
      { Shift:= says which way; without it a block taller than wide moves cells sideways }
      shift := 0;
      if Has(args, 0, 'shift') then shift := ToLong(Arg(args, 0, 'shift'));
      if (shift = -4121) or (shift = -4162) then down := True            { xlShiftDown, xlShiftUp }
      else if (shift = -4161) or (shift = -4159) then down := False      { xlShiftToRight, xlShiftToLeft }
      else down := a.R2 - a.R1 <= a.C2 - a.C1;
      if insert_ then msg := InsertCells(Sheet, a, down) else msg := DeleteCells(Sheet, a, down);
    end;
    if msg <> '' then VbaFail(1004, msg);
  end;
  Host.Wrote;
end;

{ Ctrl and an arrow key }
function TRangeObj.EndOf(dir: Integer): TRangeObj;
var
  r, c, dr, dc, lastR, lastC, y1, x1: Integer;

  function Full(y, x: Integer): Boolean;
  var
    cell: TCell;
  begin
    cell := Sheet.Find(y, x);
    Result := (cell <> nil) and (cell.Raw <> '');
  end;

  function Inside(y, x: Integer): Boolean;
  begin
    Result := (y >= 1) and (x >= 1) and (y <= MaxRow) and (x <= MaxCol);
  end;

  { the next cell that shows in the direction of travel; false at the edge }
  function Next_(var y, x: Integer): Boolean;
  var
    ny, nx: Integer;
  begin
    ny := y;
    nx := x;
    repeat
      Inc(ny, dr);
      Inc(nx, dc);
      if not Inside(ny, nx) then exit(False);
    until not (((dr <> 0) and Sheet.Layout.RowHidden(ny)) or ((dc <> 0) and Sheet.Layout.ColHidden(nx)));
    y := ny;
    x := nx;
    Result := True;
  end;

begin
  dr := 0;
  dc := 0;
  case dir of
    xlUp: dr := -1;
    xlDown: dr := 1;
    xlToLeft: dc := -1;
    xlToRight: dc := 1;
  else
    VbaFail(1004, 'End needs xlUp, xlDown, xlToLeft or xlToRight');
  end;
  r := First.R1;
  c := First.C1;
  lastR := 1;
  lastC := 1;
  UsedEnd(Sheet, lastR, lastC);
  y1 := r;
  x1 := c;
  if Next_(y1, x1) then
    if Full(r, c) and Full(y1, x1) then
    begin
      { to the end of the filled run }
      repeat
        r := y1;
        c := x1;
      until not Next_(y1, x1) or not Full(y1, x1);
    end
    else
    begin
      { over the gap to the next filled cell, else the edge of the sheet }
      repeat
        r := y1;
        c := x1;
        if Full(r, c) then break;
        if (dr > 0) and (r >= lastR) then begin r := MaxRow; break; end;
        if (dc > 0) and (c >= lastC) then begin c := MaxCol; break; end;
      until not Next_(y1, x1);
    end;
  Result := TRangeObj.CreateOne(Host, Sheet, r, c);
end;

{ the block of filled cells around the first cell }
function TRangeObj.CurrentRegion: TRangeObj;
var
  g: TRange;
  grew: Boolean;

  function Any(r1, c1, r2, c2: Integer): Boolean;
  var
    r, c: Integer;
    cell: TCell;
  begin
    for r := Max(1, r1) to Min(MaxRow, r2) do
      for c := Max(1, c1) to Min(MaxCol, c2) do
      begin
        cell := Sheet.Find(r, c);
        if (cell <> nil) and (cell.Raw <> '') then exit(True);
      end;
    Result := False;
  end;

begin
  g := NormRange(First.R1, First.C1, First.R1, First.C1);
  repeat
    grew := False;
    if (g.R1 > 1) and Any(g.R1 - 1, g.C1 - 1, g.R1 - 1, g.C2 + 1) then begin Dec(g.R1); grew := True; end;
    if (g.R2 < MaxRow) and Any(g.R2 + 1, g.C1 - 1, g.R2 + 1, g.C2 + 1) then begin Inc(g.R2); grew := True; end;
    if (g.C1 > 1) and Any(g.R1, g.C1 - 1, g.R2, g.C1 - 1) then begin Dec(g.C1); grew := True; end;
    if (g.C2 < MaxCol) and Any(g.R1, g.C2 + 1, g.R2, g.C2 + 1) then begin Inc(g.C2); grew := True; end;
    if Int64(g.R2 - g.R1) * (g.C2 - g.C1) > MaxCells * 5 then VbaFail(7, 'CurrentRegion is too large');
  until not grew;
  Result := TRangeObj.CreateBlock(Host, Sheet, g.R1, g.C1, g.R2, g.C2);
end;

{ what: xlPasteAll, xlPasteValues, xlPasteFormats or xlPasteFormulas }
procedure TRangeObj.CopyTo(dst: TRangeObj; what: Integer; transpose: Boolean);
type
  TOne = record
    Raw: string;
    Value: TVal;
    Style: Word;
  end;
var
  src, d: TRange;
  cells: array of TOne;
  h, w, th, tw, r, c, i, j, tr, tc: Integer;
  cell: TCell;
  rows: array of Integer;
  area: TRange;
  k: Integer;
  style: TCellStyle;
begin
  src := Clipped(First, True);
  d := dst.First;
  rows := nil;
  h := 0;
  for k := 0 to High(Areas) do
  begin
    area := Clipped(Areas[k], True);
    if (area.C1 <> src.C1) or (area.C2 <> src.C2) then VbaFail(1004, 'These parts cannot be copied together');
    for r := area.R1 to area.R2 do
    begin
      if FilteredOut(Sheet, r) then continue;
      if h >= MaxCells then VbaFail(7, 'Too many rows to copy at once');
      if h >= Length(rows) then SetLength(rows, h * 2 + 16);
      rows[h] := r;
      Inc(h);
    end;
  end;
  if h = 0 then exit;
  w := src.C2 - src.C1 + 1;
  if Int64(h) * w > MaxCells then VbaFail(7, 'Too many cells to copy at once');
  { a destination that is a whole number of the source's size is filled with copies }
  th := d.R2 - d.R1 + 1;
  tw := d.C2 - d.C1 + 1;
  if transpose then
  begin
    th := w;
    tw := h;
  end
  else
  begin
    if (th mod h <> 0) or (th > MaxRow - 1) then th := h;
    if (tw mod w <> 0) or (tw > MaxCol - 1) then tw := w;
  end;
  if (d.R1 + th - 1 > MaxRow) or (d.C1 + tw - 1 > MaxCol) then VbaFail(1004, 'The paste does not fit on the sheet');
  if Int64(th) * tw > MaxCells then VbaFail(7, 'Too many cells to paste at once');
  { read everything first: the two may overlap }
  SetLength(cells, h * w);
  for r := 0 to h - 1 do
    for c := 0 to w - 1 do
    begin
      cell := Sheet.Find(rows[r], src.C1 + c);
      i := r * w + c;
      if cell <> nil then cells[i].Raw := cell.Raw else cells[i].Raw := '';
      cells[i].Value := ValueAt(rows[r], src.C1 + c);
      cells[i].Style := Sheet.Layout.StyleIndex(rows[r], src.C1 + c);
    end;
  for r := 0 to th - 1 do
    for c := 0 to tw - 1 do
    begin
      if transpose then i := c * w + r else i := (r mod h) * w + (c mod w);
      if transpose and ((what = -4104) or (what = -4123)) and (Copy(cells[i].Raw, 1, 1) = '=') then
        VbaFail(1004, 'Transpose of formulas is not supported: paste their values');
      tr := d.R1 + r;
      tc := d.C1 + c;
      if what = 8 then
      begin
        if r = 0 then dst.Sheet.Layout.SetColWidth(tc, Sheet.Layout.ColWidth(src.C1 + c mod w));
        continue;
      end;
      if (what = -4104) or (what = -4123) or (what = 11) then
      begin
        if cells[i].Raw = '' then dst.Sheet.Remove(tr, tc)
        else if transpose then dst.Sheet.Put(tr, tc, cells[i].Raw)
        else dst.Sheet.Put(tr, tc, OffsetFormula(cells[i].Raw, tr - rows[r mod h], tc - (src.C1 + c mod w)));
      end
      else if (what = -4163) or (what = 12) then
      begin
        if cells[i].Value.K = vtEmpty then dst.Sheet.Remove(tr, tc)
        else if cells[i].Value.K = vtStr then dst.Sheet.Put(tr, tc, '''' + cells[i].Value.S)
        else dst.WriteAt(tr, tc, cells[i].Value);
      end;
      if (what = -4104) or (what = -4122) then dst.Sheet.Layout.SetStyleIndex(tr, tc, cells[i].Style);
      if (what = 11) or (what = 12) then
      begin
        style := dst.Sheet.Layout.StyleOf(tr, tc);
        style.NumFmt := Sheet.Layout.StyleOf(rows[r mod h], src.C1 + c mod w).NumFmt;
        dst.Sheet.Layout.SetStyle(tr, tc, style);
      end;
    end;
  dst.Sheet.MarkChanged;
  Host.Wrote;
end;

procedure TRangeObj.AutoFill_(dst: TRangeObj);
var
  s, d: TRange;
  toRight: Boolean;
  seeds, r, c: Integer;
  msg: string;
  cell: TCell;
  num: Double;

  { one plain number is repeated, as Excel does (dates and text with a number go on) }
  function Repeats(y, x: Integer; out raw: string): Boolean;
  var
    one: TCell;
    code: string;
  begin
    one := Sheet.Find(y, x);
    raw := '';
    if one <> nil then raw := one.Raw;
    code := Sheet.Layout.StyleOf(y, x).NumFmt;
    Result := IsNumberText(raw, num) and not ((code <> '') and IsDateCode(code));
  end;

var
  raw: string;
begin
  s := First;
  d := dst.First;
  if (dst.Sheet <> Sheet) or (d.R1 <> s.R1) or (d.C1 <> s.C1) or (d.R2 < s.R2) or (d.C2 < s.C2) or
    ((d.R2 > s.R2) and (d.C2 > s.C2)) then VbaFail(1004, 'AutoFill: the destination must start with the source and grow down or right');
  if (d.R2 = s.R2) and (d.C2 = s.C2) then exit;
  if Int64(d.R2 - d.R1 + 1) * (d.C2 - d.C1 + 1) > MaxCells then VbaFail(7, 'Too many cells to fill at once');
  toRight := d.C2 > s.C2;
  if toRight then seeds := s.C2 - s.C1 + 1 else seeds := s.R2 - s.R1 + 1;
  msg := FillSeriesFrom(Sheet, d, toRight, seeds);
  if msg <> '' then VbaFail(1004, msg);
  if seeds = 1 then
    if toRight then
    begin
      for r := d.R1 to d.R2 do
        if Repeats(r, s.C1, raw) then
          for c := s.C2 + 1 to d.C2 do Sheet.Put(r, c, raw);
    end
    else
      for c := d.C1 to d.C2 do
        if Repeats(s.R1, c, raw) then
          for r := s.R2 + 1 to d.R2 do Sheet.Put(r, c, raw);
  for r := d.R1 to d.R2 do
    for c := d.C1 to d.C2 do
      if (r > s.R2) or (c > s.C2) then
        Sheet.Layout.SetStyleIndex(r, c, Sheet.Layout.StyleIndex(s.R1 + (r - s.R1) mod (s.R2 - s.R1 + 1), s.C1 + (c - s.C1) mod (s.C2 - s.C1 + 1)));
  Host.Wrote;
end;

procedure TRangeObj.AutoFilter_(const args: TVbaArgs);
var
  lay: TSheetLayout;
  g: TRange;
  field: Integer;
  crit: string;

  procedure Off;
  begin
    if lay.AutoOn then
    begin
      ShowAllRows(Sheet, NormRange(lay.AutoR1, lay.AutoC1, lay.AutoR2, lay.AutoC2));
      lay.AutoR1 := 0;
      SetLength(lay.AutoCols, 0);
      SetLength(lay.AutoVals, 0);
    end;
  end;

begin
  lay := Sheet.Layout;
  if Single then g := CurrentRegion.First
  else
  begin
    g := Clipped(First, False);
    { as Excel does: from a header row alone the list reaches as far down as the block around it }
    if g.R1 = g.R2 then g.R2 := Max(g.R2, CurrentRegion.First.R2);
  end;
  if (Length(args) = 0) and lay.AutoOn then
  begin
    Off;
    Sheet.MarkChanged;
    exit;
  end;
  if not lay.AutoOn then
  begin
    lay.AutoR1 := g.R1;
    lay.AutoC1 := g.C1;
    lay.AutoR2 := g.R2;
    lay.AutoC2 := g.C2;
  end;
  if Has(args, 0, 'field') then
  begin
    field := ToLong(Arg(args, 0, 'field'));
    if (field < 1) or (lay.AutoC1 + field - 1 > lay.AutoC2) then VbaFail(1004, 'AutoFilter: no such field');
    if Has(args, 3, 'criteria2') or (Has(args, 2, 'operator') and (ToLong(Arg(args, 2, 'operator')) <> 1)) then
      VbaFail(1004, 'AutoFilter: only one value per column is supported so far');
    if Has(args, 1, 'criteria1') then
    begin
      crit := ToStr(Plain(Arg(args, 1, 'criteria1')));
      { "=x" means x; comparisons and * are kept as rules }
      if (Pos('?', crit) > 0) or (Pos('~', crit) > 0) or
        ((Pos('*', crit) > 0) and (Pos('*', Copy(crit, 2, Length(crit) - 2)) > 0)) then
        VbaFail(1004, 'AutoFilter: of the wildcards only * at the start or end is supported');
      if (crit <> '') and (crit[1] = '=') and (Pos('*', crit) = 0) and (Length(crit) > 1) then Delete(crit, 1, 1)
      else if (crit <> '') and ((crit[1] in ['<', '>', '=']) or (Pos('*', crit) > 0)) then crit := AutoRule + crit;
      lay.SetAutoCrit(lay.AutoC1 + field - 1, crit, True);
    end
    else
      lay.SetAutoCrit(lay.AutoC1 + field - 1, '', False);
    Host.Fresh;
    ApplyAutoFilter(Sheet);
  end;
  Sheet.MarkChanged;
end;

procedure TRangeObj.SortRows(const d: TRange; const keys: array of Integer; const down: array of Boolean);
var
  nKeys, i, j, n, shown: Integer;
  order, show, full: array of Integer;
  vals: array of array of TVal;

  function Rank(const v: TVal): Integer;
  begin
    case v.K of
      vtNum, vtDate: Result := 0;
      vtStr: Result := 1;
      vtBool: Result := 2;
      vtErr: Result := 3;
    else
      Result := 4;
    end;
  end;

  function Compare(a, b: Integer): Integer;
  var
    m, ra, rb: Integer;
  begin
    Result := 0;
    for m := 0 to nKeys - 1 do
    begin
      ra := Rank(vals[a][m]);
      rb := Rank(vals[b][m]);
      { empty cells go last either way }
      if (ra = 4) or (rb = 4) then Result := Sign(ra - rb)
      else
      begin
        if ra <> rb then Result := Sign(ra - rb)
        else if ra = 1 then Result := Sign(CompareText(vals[a][m].S, vals[b][m].S))
        else Result := Sign(vals[a][m].N - vals[b][m].N);
        if down[m] then Result := -Result;
      end;
      if Result <> 0 then exit;
    end;
    Result := Sign(a - b);
  end;

  procedure QuickSort(lo, hi: Integer);
  var
    x, y, p, q: Integer;
  begin
    x := lo;
    y := hi;
    p := order[(lo + hi) div 2];
    repeat
      while Compare(order[x], p) < 0 do Inc(x);
      while Compare(order[y], p) > 0 do Dec(y);
      if x <= y then
      begin
        q := order[x];
        order[x] := order[y];
        order[y] := q;
        Inc(x);
        Dec(y);
      end;
    until x > y;
    if lo < y then QuickSort(lo, y);
    if x < hi then QuickSort(x, hi);
  end;

begin
  nKeys := Length(keys);
  n := d.R2 - d.R1 + 1;
  if n < 2 then exit;
  if Int64(n) * (d.C2 - d.C1 + 1) > MaxCells then VbaFail(7, 'Too many cells to sort');
  SetLength(show, n);
  shown := 0;
  for i := 0 to n - 1 do
    if not Sheet.Layout.RowHidden(d.R1 + i) then begin show[shown] := i; Inc(shown); end;
  if shown < 2 then exit;
  SetLength(order, shown);
  SetLength(vals, n);
  for i := 0 to shown - 1 do
  begin
    order[i] := show[i];
    SetLength(vals[show[i]], nKeys);
    for j := 0 to nKeys - 1 do vals[show[i]][j] := ValueAt(d.R1 + show[i], keys[j]);
  end;
  QuickSort(0, shown - 1);
  SetLength(full, n);
  for i := 0 to n - 1 do full[i] := i;
  for i := 0 to shown - 1 do full[show[i]] := order[i];
  ReorderRows(Sheet, d, full);
  Host.Wrote;
end;

procedure TRangeObj.Sort_(const args: TVbaArgs);
const
  KeyNames: array[0..2] of string = ('key1', 'key2', 'key3');
  OrderNames: array[0..2] of string = ('order1', 'order2', 'order3');
  KeyAt: array[0..2] of Integer = (0, 2, 5);
  OrderAt: array[0..2] of Integer = (1, 4, 6);
var
  g, d: TRange;
  keys: array of Integer;
  down: array of Boolean;
  nKeys, i, k, header: Integer;
  key, o: TVal;
begin
  if Single then g := CurrentRegion.First else g := Clipped(First, False);
  header := 2;
  if Has(args, 7, 'header') then header := ToLong(Arg(args, 7, 'header'));
  SetLength(keys, 3);
  SetLength(down, 3);
  nKeys := 0;
  for i := 0 to 2 do
  begin
    key := Arg(args, KeyAt[i], KeyNames[i]);
    if key.K = vtMissing then continue;
    if (key.K = vtObj) and (key.O is TRangeObj) then k := TRangeObj(key.O).First.C1
    else k := TRangeObj(Host.RangeFromText(Sheet, ToStr(key))).First.C1;
    if (k < g.C1) or (k > g.C2) then VbaFail(1004, 'Sort: the key is outside the range');
    keys[nKeys] := k;
    o := Arg(args, OrderAt[i], OrderNames[i]);
    down[nKeys] := (o.K <> vtMissing) and (ToLong(o) = 2);
    Inc(nKeys);
  end;
  if nKeys = 0 then VbaFail(1004, 'Sort needs a key');
  SetLength(keys, nKeys);
  SetLength(down, nKeys);
  d := g;
  if header = 1 then Inc(d.R1);
  SortRows(d, keys, down);
end;

{ rows of the range that repeat an earlier one in the columns named go, the rest close up within the range }
procedure TRangeObj.RemoveDuplicates_(const args: TVbaArgs);
var
  g: TRange;
  x, one: TVal;
  cols: array of Integer;
  keep: array of Integer;
  seen: TStringList;
  i, k, n, r, p: Integer;
  sig: string;

  procedure Take(const v: TVal);
  var
    c: Integer;
  begin
    c := ToLong(v);
    if (c < 1) or (c > g.C2 - g.C1 + 1) then VbaFail(1004, 'RemoveDuplicates: the column is outside the range');
    SetLength(cols, Length(cols) + 1);
    cols[High(cols)] := g.C1 + c - 1;
  end;

begin
  if Length(Areas) <> 1 then VbaFail(1004, 'RemoveDuplicates works on one block');
  if Single then g := CurrentRegion.First else g := Clipped(First, False);
  cols := nil;
  x := Arg(args, 0, 'columns');
  if x.K = vtMissing then VbaFail(449, 'RemoveDuplicates needs the Columns');
  if x.K = vtArray then
    for one in x.A.Data do Take(one)
  else
    Take(x);
  if Has(args, 1, 'header') and (ToLong(Arg(args, 1, 'header')) = 1) then Inc(g.R1);
  n := g.R2 - g.R1 + 1;
  if n < 2 then exit;
  if Int64(n) * (g.C2 - g.C1 + 1) > MaxCells then VbaFail(7, 'Too many cells');
  SetLength(keep, n);
  p := 0;
  seen := TStringList.Create;
  try
    seen.Sorted := True;
    seen.CaseSensitive := True;
    for i := 0 to n - 1 do
    begin
      sig := '';
      for k := 0 to High(cols) do
      begin
        one := ValueAt(g.R1 + i, cols[k]);
        sig := sig + Chr(Ord(one.K) + 1) + UpperCase(ToStr(one)) + #0;
      end;
      if seen.Find(sig, r) then continue;
      seen.Add(sig);
      keep[p] := i;
      Inc(p);
    end;
  finally
    seen.Free;
  end;
  if p = n then exit;
  for i := p to n - 1 do keep[i] := -1;
  ReorderRows(Sheet, g, keep);
  Host.Wrote;
end;

{ one column of text is cut into pieces, at separators or at fixed places }
procedure TRangeObj.TextToColumns_(const args: TVbaArgs);
type
  TPiece = record R, C, Kind: Integer; Text: string; end;
var
  g: TRange;
  dst: TRangeObj;
  x, info, one: TVal;
  seps: set of Char;
  quote: Char;
  fixed, together: Boolean;
  starts, kinds: array of Integer;
  pieces: array of TPiece;
  decimal, thousands: string;
  trailing: Boolean;
  r, i, n, at, col, toR, toC: Integer;
  s: string;
  parts: TStringList;
  src: TVal;

  function Flag(index: Integer; const name: string): Boolean;
  begin
    Result := Has(args, index, name) and ToBool(Arg(args, index, name));
  end;

  procedure Cut(const line: string);
  var
    k, m: Integer;
    cur: string;
    quoted, was: Boolean;
  begin
    parts.Clear;
    if fixed then
    begin
      for k := 0 to High(starts) do
      begin
        if k < High(starts) then m := starts[k + 1] - starts[k] else m := Length(line);
        parts.Add(Trim(Copy(line, starts[k] + 1, m)));
      end;
      exit;
    end;
    cur := '';
    quoted := False;
    was := False;
    k := 1;
    while k <= Length(line) do
    begin
      if quoted then
      begin
        if line[k] <> quote then cur := cur + line[k]
        else if (k < Length(line)) and (line[k + 1] = quote) then begin cur := cur + quote; Inc(k); end
        else quoted := False;
      end
      else if (quote <> #0) and (line[k] = quote) and (cur = '') then
      begin
        quoted := True;
        was := True;
      end
      else if line[k] in seps then
      begin
        if not together or (cur <> '') or was or (parts.Count = 0) then parts.Add(cur);
        cur := '';
        was := False;
      end
      else
        cur := cur + line[k];
      Inc(k);
    end;
    parts.Add(cur);
  end;

  function KindOf(field: Integer): Integer;
  var
    k: Integer;
  begin
    Result := 1;
    if fixed then
    begin
      if field <= High(kinds) then Result := kinds[field];
    end
    else
      for k := 0 to High(starts) do
        if starts[k] = field + 1 then Result := kinds[k];
  end;

  { a date written in the order given; False when it is none }
  function DateOf(const text: string; kind: Integer; out d: Double): Boolean;
  var
    f: TStringList;
    y, mo, dy, a, b, c: Integer;
    day: TDateTime;
  begin
    Result := False;
    f := TStringList.Create;
    try
      f.Delimiter := '/';
      f.StrictDelimiter := True;
      f.DelimitedText := StringReplace(StringReplace(Trim(text), '-', '/', [rfReplaceAll]), '.', '/', [rfReplaceAll]);
      if f.Count <> 3 then exit;
      a := StrToIntDef(f[0], -1);
      b := StrToIntDef(f[1], -1);
      c := StrToIntDef(f[2], -1);
      if (a < 0) or (b < 0) or (c < 0) then exit;
      case kind of
        3: begin mo := a; dy := b; y := c; end;
        4: begin dy := a; mo := b; y := c; end;
        5: begin y := a; mo := b; dy := c; end;
        6: begin mo := a; y := b; dy := c; end;
        7: begin dy := a; y := b; mo := c; end;
      else
        begin y := a; dy := b; mo := c; end;
      end;
      if y < 30 then Inc(y, 2000) else if y < 100 then Inc(y, 1900);
      Result := (y >= 1900) and (y <= 9999) and TryEncodeDate(y, mo, dy, day);
      if Result then d := day;
    finally
      f.Free;
    end;
  end;

  { "1,234.50" and "12-" as the numbers they are }
  function NumberOf(text: string; out d: Double): Boolean;
  var
    k: Integer;
    neg: Boolean;
    fs: TFormatSettings;
  begin
    text := Trim(text);
    neg := trailing and (Length(text) > 1) and (text[Length(text)] = '-');
    if neg then SetLength(text, Length(text) - 1);
    Result := False;
    if (text = '') or not (text[1] in ['0'..'9', '-', '+', '.', ',']) then exit;
    if thousands <> '' then text := StringReplace(text, thousands, '', [rfReplaceAll]);
    if decimal <> '.' then text := StringReplace(text, decimal, '.', [rfReplaceAll]);
    for k := 1 to Length(text) do
      if not (text[k] in ['0'..'9', '-', '+', '.', 'e', 'E']) then exit;
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    Result := TryStrToFloat(text, d, fs);
    if Result and neg then d := -d;
  end;

  procedure Write_(const p: TPiece);
  var
    d: Double;
    v: TVal;
  begin
    if p.Text = '' then Sheet.Remove(p.R, p.C)
    else if p.Kind = 2 then Sheet.Put(p.R, p.C, '''' + p.Text)
    else if (p.Kind >= 3) and (p.Kind <= 8) and DateOf(p.Text, p.Kind, d) then
    begin
      v := VNum(d);
      v.K := vtDate;
      WriteAt(p.R, p.C, v);
    end
    else if NumberOf(p.Text, d) then WriteAt(p.R, p.C, VNum(d))
    else WriteAt(p.R, p.C, VStr(p.Text));
  end;

begin
  if Length(Areas) <> 1 then VbaFail(1004, 'TextToColumns works on one column');
  g := Clipped(First, False);
  if g.C1 <> g.C2 then VbaFail(1004, 'TextToColumns works on one column');
  dst := Self;
  if Has(args, 0, 'destination') then
  begin
    x := Arg(args, 0, 'destination');
    if (x.K <> vtObj) or not (x.O is TRangeObj) then VbaFail(1004, 'TextToColumns: Destination must be a range');
    dst := TRangeObj(x.O);
    if dst.Sheet <> Sheet then VbaFail(1004, 'TextToColumns: the destination must be on the same sheet');
  end;
  toR := dst.First.R1 + (g.R1 - First.R1);
  toC := dst.First.C1;
  fixed := Has(args, 1, 'datatype') and (ToLong(Arg(args, 1, 'datatype')) = 2);
  quote := '"';
  if Has(args, 2, 'textqualifier') then
    case ToLong(Arg(args, 2, 'textqualifier')) of
      2: quote := '''';
      -4142: quote := #0;
    end;
  together := Flag(3, 'consecutivedelimiter');
  seps := [];
  if Flag(4, 'tab') then Include(seps, #9);
  if Flag(5, 'semicolon') then Include(seps, ';');
  if Flag(6, 'comma') then Include(seps, ',');
  if Flag(7, 'space') then Include(seps, ' ');
  if Flag(8, 'other') and Has(args, 9, 'otherchar') then
  begin
    s := ToStr(Arg(args, 9, 'otherchar'));
    if s <> '' then Include(seps, s[1]);
  end;
  { FieldInfo:=Array(Array(column or starting place, kind), ...) }
  starts := nil;
  kinds := nil;
  info := Arg(args, 10, 'fieldinfo');
  if info.K = vtArray then
    for one in info.A.Data do
    begin
      if (one.K <> vtArray) or (Length(one.A.Data) < 2) then VbaFail(5, 'TextToColumns: FieldInfo is a list of pairs');
      SetLength(starts, Length(starts) + 1);
      SetLength(kinds, Length(starts));
      starts[High(starts)] := ToLong(one.A.Data[0]);
      kinds[High(kinds)] := ToLong(one.A.Data[1]);
    end;
  if fixed and (Length(starts) = 0) then VbaFail(449, 'TextToColumns: fixed width needs FieldInfo');
  decimal := '.';
  thousands := ',';
  if Has(args, 11, 'decimalseparator') then decimal := ToStr(Arg(args, 11, 'decimalseparator'));
  if Has(args, 12, 'thousandsseparator') then thousands := ToStr(Arg(args, 12, 'thousandsseparator'));
  trailing := Flag(13, 'trailingminusnumbers');

  { everything is read before anything is written: the pieces may land on the column itself }
  pieces := nil;
  n := 0;
  parts := TStringList.Create;
  try
    for r := g.R1 to g.R2 do
    begin
      src := ValueAt(r, g.C1);
      if src.K = vtEmpty then continue;
      Cut(ToStr(src));
      col := toC;
      for i := 0 to parts.Count - 1 do
      begin
        at := KindOf(i);
        if at = 9 then continue;
        if (col > MaxCol) or (toR + r - g.R1 > MaxRow) then VbaFail(1004, 'TextToColumns: the pieces would leave the sheet');
        if n >= Length(pieces) then SetLength(pieces, n * 2 + 16);
        pieces[n].R := toR + r - g.R1;
        pieces[n].C := col;
        pieces[n].Kind := at;
        pieces[n].Text := parts[i];
        Inc(n);
        Inc(col);
        if n > MaxCells then VbaFail(7, 'Too many cells');
      end;
    end;
  finally
    parts.Free;
  end;
  for i := 0 to n - 1 do Write_(pieces[i]);
  Sheet.MarkChanged;
  Host.Wrote;
end;

function TRangeObj.Find_(const args: TVbaArgs): TVal;
var
  what, text: string;
  whole, matchCase, formulas, found: Boolean;
  g: TRange;
  after, n, total, i, r, c, w: Integer;
  a: TVal;
begin
  Host.LastFind := Copy(args);
  what := ToStr(Plain(Arg(args, 0, 'what')));
  formulas := Has(args, 2, 'lookin') and (ToLong(Arg(args, 2, 'lookin')) = -4123);
  whole := Has(args, 3, 'lookat') and (ToLong(Arg(args, 3, 'lookat')) = 1);
  matchCase := Has(args, 6, 'matchcase') and ToBool(Arg(args, 6, 'matchcase'));
  g := Clipped(First, False);
  w := g.C2 - g.C1 + 1;
  if Int64(g.R2 - g.R1 + 1) * w > MaxCells * 5 then VbaFail(7, 'Find: too many cells');
  total := (g.R2 - g.R1 + 1) * w;
  { it starts after the first cell (or After) and comes round to it last }
  after := 0;
  a := Arg(args, 1, 'after');
  if (a.K = vtObj) and (a.O is TRangeObj) then
    after := Max(0, Min(total - 1, (TRangeObj(a.O).First.R1 - g.R1) * w + TRangeObj(a.O).First.C1 - g.C1));
  for n := 1 to total do
  begin
    i := (after + n) mod total;
    r := g.R1 + i div w;
    c := g.C1 + i mod w;
    if Sheet.Find(r, c) = nil then continue;
    if formulas then text := FormulaAt(r, c) else text := ToStr(ValueAt(r, c));
    if not matchCase then
    begin
      if whole then found := AnsiSameText(text, what) else found := Pos(AnsiUpperCase(what), AnsiUpperCase(text)) > 0;
    end
    else if whole then found := text = what
    else found := Pos(what, text) > 0;
    if found then exit(VObj(TRangeObj.CreateOne(Host, Sheet, r, c)));
  end;
  Result := VNothing;
end;

procedure TRangeObj.Replace_(const args: TVbaArgs);
var
  what, repl, f, t: string;
  whole: Boolean;
  flags: TReplaceFlags;
  g: TRange;
  k, r, c: Integer;
  cell: TCell;
begin
  what := ToStr(Plain(Arg(args, 0, 'what')));
  repl := ToStr(Plain(Arg(args, 1, 'replacement')));
  if what = '' then exit;
  whole := Has(args, 2, 'lookat') and (ToLong(Arg(args, 2, 'lookat')) = 1);
  flags := [rfReplaceAll, rfIgnoreCase];
  if Has(args, 4, 'matchcase') and ToBool(Arg(args, 4, 'matchcase')) then flags := [rfReplaceAll];
  for k := 0 to High(Areas) do
  begin
    g := Clipped(Areas[k], False);
    if Int64(g.R2 - g.R1 + 1) * (g.C2 - g.C1 + 1) > MaxCells * 5 then VbaFail(7, 'Replace: too many cells');
    for r := g.R1 to g.R2 do
      for c := g.C1 to g.C2 do
      begin
        cell := Sheet.Find(r, c);
        if cell = nil then continue;
        f := FormulaAt(r, c);
        if whole then
        begin
          if (rfIgnoreCase in flags) and AnsiSameText(f, what) or (f = what) then t := repl else continue;
        end
        else
          t := StringReplace(f, what, repl, flags);
        if t <> f then WriteFormulaAt(r, c, t);
      end;
  end;
end;

procedure TRangeObj.Merge_(across: Boolean);
var
  g: TRange;
  k, r: Integer;

  procedure One(r1, c1, r2, c2: Integer);
  var
    y, x: Integer;
  begin
    if (r1 = r2) and (c1 = c2) then exit;
    { only the first cell's content stays, as when Excel merges }
    for y := r1 to r2 do
      for x := c1 to c2 do
        if (y > r1) or (x > c1) then Sheet.Remove(y, x);
    Sheet.Layout.AddMerge(r1, c1, r2, c2);
  end;

begin
  for k := 0 to High(Areas) do
  begin
    g := Areas[k];
    if (g.R2 >= MaxRow) or (g.C2 >= MaxCol) then VbaFail(1004, 'Whole rows or columns cannot be merged here');
    if Int64(g.R2 - g.R1 + 1) * (g.C2 - g.C1 + 1) > MaxCells then VbaFail(7, 'Too many cells to merge');
    if across then
      for r := g.R1 to g.R2 do One(r, g.C1, r, g.C2)
    else
      One(g.R1, g.C1, g.R2, g.C2);
  end;
  Sheet.MarkChanged;
  Host.Wrote;
end;

procedure TRangeObj.UnMerge_;
var
  g: TRange;
  k, i: Integer;
  m: TMerge;
begin
  for k := 0 to High(Areas) do
  begin
    g := Areas[k];
    for i := Sheet.Layout.MergeCount - 1 downto 0 do
    begin
      m := Sheet.Layout.Merge(i);
      if (m.R1 <= g.R2) and (m.R2 >= g.R1) and (m.C1 <= g.C2) and (m.C2 >= g.C1) then Sheet.Layout.RemoveMergeAt(m.R1, m.C1);
    end;
  end;
  Sheet.MarkChanged;
end;

{ there is no screen to measure the text on: a width by the number of characters }
procedure TRangeObj.AutoFit_;
var
  g: TRange;
  k, r, c, longest, maxR, maxC: Integer;
  cell: TCell;
  text: string;
begin
  for k := 0 to High(Areas) do
  begin
    g := Areas[k];
    maxR := 1;
    maxC := 1;
    UsedEnd(Sheet, maxR, maxC);
    for c := g.C1 to Min(g.C2, maxC) do
    begin
      longest := 0;
      Host.Fresh;
      for r := 1 to maxR do
      begin
        cell := Sheet.Find(r, c);
        if cell = nil then continue;
        text := ValueText(cell, Sheet, 255);
        if Sheet.Layout.StyleOf(r, c).NumFmt <> '' then text := Host.FormatValue(ValueAt(r, c), Sheet.Layout.StyleOf(r, c).NumFmt);
        longest := Max(longest, Length(UTF8Decode(Trim(text))));
      end;
      if longest > 0 then Sheet.Layout.SetColWidth(c, Min(400, longest * 5.6 + 9));
    end;
  end;
  Sheet.MarkChanged;
end;

{ the rows of the first area that are not hidden, as runs }
function TRangeObj.VisibleCells: TVal;
var
  g: TRange;
  list: TAreas;
  r, n: Integer;
begin
  g := Clipped(First, True);
  if g.R2 - g.R1 > MaxCells then VbaFail(7, 'Too many rows');
  list := nil;
  n := 0;
  for r := g.R1 to g.R2 do
  begin
    if Sheet.Layout.RowHidden(r) then continue;
    if (n > 0) and (list[n - 1].R2 = r - 1) then list[n - 1].R2 := r
    else
    begin
      SetLength(list, n + 1);
      list[n] := g;
      list[n].R1 := r;
      list[n].R2 := r;
      Inc(n);
    end;
  end;
  if n = 0 then VbaFail(1004, 'No cells were found');
  Result := VObj(TRangeObj.CreateAreas(Host, Sheet, list, rsCells));
end;

function TRangeObj.NameOfRange: string;
var
  list: TStringList;
  i: Integer;
  g: TRange;
begin
  Result := '';
  list := TStringList.Create;
  try
    Sheet.NameList(list);
    for i := 0 to list.Count - 1 do
      if Sheet.FindName(list[i], g) and (g.R1 = First.R1) and (g.C1 = First.C1) and (g.R2 = First.R2) and (g.C2 = First.C2) then
        exit(list[i]);
  finally
    list.Free;
  end;
end;

function TRangeObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  more: TVbaArgs;
  a: TRange;
  r, c, i: Integer;
  o, q: TRangeObj;
  areas_: TAreas;
  x: TVal;
  s: string;
  MergeOut: TMerge;

  function Whole(rowsWhole: Boolean): TVal;
  var
    w: TRangeObj;
    k: Integer;
    list: TAreas;
  begin
    SetLength(list, Length(Areas));
    for k := 0 to High(Areas) do
    begin
      list[k] := Areas[k];
      if rowsWhole then begin list[k].C1 := 1; list[k].C2 := MaxCol; end
      else begin list[k].R1 := 1; list[k].R2 := MaxRow; end;
    end;
    w := TRangeObj.CreateAreas(Host, Sheet, list, rsCells);
    if rowsWhole then w.Shape := rsRows else w.Shape := rsCols;
    Result := VObj(w);
  end;

  { Rows(3), Columns("B:C") inside this range }
  function Sub_(shape_: TRangeShape): TVal;
  var
    w: TRangeObj;
    n1, n2: Integer;
    t: string;
    p: Integer;
    r1_, c1_: Integer;
    key: TVal;
  begin
    w := TRangeObj.CreateAreas(Host, Sheet, [First], shape_);
    if Length(args) = 0 then exit(VObj(w));
    key := Plain(Arg(args, 0));
    if key.K = vtStr then
    begin
      t := key.S;
      p := Pos(':', t);
      if p = 0 then t := t + ':' + t;
      p := Pos(':', t);
      if not ParseEnd(Copy(t, 1, p - 1), r1_, c1_) then VbaFail(1004, 'No such rows or columns: ' + key.S);
      if shape_ = rsRows then n1 := r1_ else n1 := c1_;
      if not ParseEnd(Copy(t, p + 1, MaxInt), r1_, c1_) then VbaFail(1004, 'No such rows or columns: ' + key.S);
      if shape_ = rsRows then n2 := r1_ else n2 := c1_;
    end
    else
    begin
      n1 := ToLong(key);
      n2 := n1;
    end;
    if (n1 < 1) or (n2 < n1) then VbaFail(1004, 'No such rows or columns');
    if shape_ = rsRows then
      w := TRangeObj.CreateBlock(Host, Sheet, First.R1 + n1 - 1, First.C1, First.R1 + n2 - 1, First.C2)
    else
      w := TRangeObj.CreateBlock(Host, Sheet, First.R1, First.C1 + n1 - 1, First.R2, First.C1 + n2 - 1);
    w.Shape := shape_;
    Result := VObj(w);
  end;

begin
  Host.CheckSheet(Sheet);
  Result := True;
  v := VEmpty;
  a := First;
  case name of
    '':
      if Length(args) = 0 then v := Values(False)
      else if Length(args) = 1 then v := VObj(Part(ToLong(Plain(args[0].V))))
      else v := VObj(Part(ToLong(Plain(args[0].V)), ColumnArg(args[1].V)));
    'value', 'value2':
      begin
        v := Values(False);
        if (name = 'value2') and (v.K = vtDate) then
        begin
          v.K := vtNum;
          v.N := v.N - DateShift;
        end;
      end;
    'formula', 'formulalocal', 'formula2': v := Values(True);
    'formular1c1':
      begin
        if not Single then VbaFail(445, 'Reading FormulaR1C1 of several cells is not supported');
        v := VStr(ToR1C1(FormulaAt(a.R1, a.C1), a.R1, a.C1));
      end;
    'text':
      begin
        x := ValueAt(a.R1, a.C1);
        s := Sheet.Layout.StyleOf(a.R1, a.C1).NumFmt;
        if (s <> '') and (x.K in [vtNum, vtDate]) then v := VStr(Host.FormatValue(x, s))
        else if x.K = vtErr then v := VStr('#N/A')
        else v := VStr(ToStr(x));
      end;
    'cells':
      if Length(args) = 0 then v := VObj(TRangeObj.CreateAreas(Host, Sheet, Areas, rsCells))
      else if Length(args) = 1 then
      begin
        q := TRangeObj.CreateAreas(Host, Sheet, Areas, rsCells);
        v := VObj(q.Part(ToLong(Plain(args[0].V))));
      end
      else v := VObj(Part(ToLong(Plain(args[0].V)), ColumnArg(args[1].V)));
    'item':
      if Length(args) = 1 then v := VObj(Part(ToLong(Plain(args[0].V))))
      else v := VObj(Part(ToLong(Plain(args[0].V)), ColumnArg(args[1].V)));
    'range':
      begin
        { relative to the top left cell }
        o := TRangeObj(Host.RangeFromText(Sheet, ToStr(Arg(args, 0))));
        v := VObj(TRangeObj.CreateBlock(Host, Sheet, a.R1 + o.First.R1 - 1, a.C1 + o.First.C1 - 1,
          a.R1 + o.First.R2 - 1, a.C1 + o.First.C2 - 1));
      end;
    'offset':
      begin
        r := 0;
        c := 0;
        if Has(args, 0, 'rowoffset') then r := ToLong(Plain(Arg(args, 0, 'rowoffset')));
        if Has(args, 1, 'columnoffset') then c := ToLong(Plain(Arg(args, 1, 'columnoffset')));
        SetLength(areas_, Length(Areas));
        for i := 0 to High(Areas) do
        begin
          areas_[i] := NormRange(Areas[i].R1 + r, Areas[i].C1 + c, Areas[i].R2 + r, Areas[i].C2 + c);
          if (Areas[i].R1 + r < 1) or (Areas[i].C1 + c < 1) or (areas_[i].R2 > MaxRow) or (areas_[i].C2 > MaxCol) then
            VbaFail(1004, 'Offset goes off the sheet');
        end;
        v := VObj(TRangeObj.CreateAreas(Host, Sheet, areas_, Shape));
      end;
    'resize':
      begin
        r := a.R2 - a.R1 + 1;
        c := a.C2 - a.C1 + 1;
        if Has(args, 0, 'rowsize') then r := ToLong(Plain(Arg(args, 0, 'rowsize')));
        if Has(args, 1, 'columnsize') then c := ToLong(Plain(Arg(args, 1, 'columnsize')));
        if (r < 1) or (c < 1) then VbaFail(1004, 'Resize needs at least one row and column');
        v := VObj(TRangeObj.CreateBlock(Host, Sheet, a.R1, a.C1, a.R1 + r - 1, a.C1 + c - 1));
      end;
    'row': v := VNum(a.R1);
    'column': v := VNum(a.C1);
    'rows': v := Sub_(rsRows);
    'columns': v := Sub_(rsCols);
    'count', 'countlarge':
      case Shape of
        rsRows: v := VNum(a.R2 - a.R1 + 1);
        rsCols: v := VNum(a.C2 - a.C1 + 1);
      else
        v := VNum(CellCount);
      end;
    'entirerow': v := Whole(True);
    'entirecolumn': v := Whole(False);
    'end': v := VObj(EndOf(ToLong(Arg(args, 0, 'direction'))));
    'currentregion': v := VObj(CurrentRegion);
    'addcomment':
      begin
        if Sheet.Layout.NoteAt(First.R1, First.C1) <> '' then VbaFail(1004, 'The cell already has a comment');
        s := '';
        if Has(args, 0, 'text') then s := ToStr(Arg(args, 0, 'text'));
        if s = '' then s := ' ';
        Sheet.Layout.SetNote(First.R1, First.C1, s);
        Sheet.MarkChanged;
        v := VObj(TCommentObj.CreateComment(Self));
      end;
    'comment':
      if Sheet.Layout.NoteAt(First.R1, First.C1) <> '' then v := VObj(TCommentObj.CreateComment(Self)) else v := VNothing;
    'clearcomments', 'clearnotes':
      begin
        for i := Sheet.Layout.NoteCount - 1 downto 0 do
          for r := 0 to High(Areas) do
            with Sheet.Layout.NoteItem(i) do
              if (R >= Areas[r].R1) and (R <= Areas[r].R2) and (C >= Areas[r].C1) and (C <= Areas[r].C2) then
              begin
                Sheet.Layout.SetNote(R, C, '');
                break;
              end;
        Sheet.MarkChanged;
      end;
    'formatconditions':
      begin
        v := VObj(TCondsObj.CreateConds(Self));
        if Length(args) > 0 then Result := v.O.Get('item', args, v);
      end;
    'validation': v := VObj(TValidationObj.CreateValidation(Self));
    'name':
      begin
        { the name that stands for exactly this range }
        s := NameOfRange;
        if s = '' then VbaFail(1004, 'The range has no name');
        v := VObj(TNameObj.CreateName(Host, s));
      end;
    'address':
      v := VStr(Address_(not Has(args, 0, 'rowabsolute') or ToBool(Arg(args, 0, 'rowabsolute')),
        not Has(args, 1, 'columnabsolute') or ToBool(Arg(args, 1, 'columnabsolute'))));
    'worksheet', 'parent': v := VObj(TSheetObj_(Host, Sheet));
    'hasformula': v := VBool((Sheet.Find(a.R1, a.C1) <> nil) and (Sheet.Find(a.R1, a.C1).Formula <> nil));
    'select', 'activate': SelectIt;
    'specialcells':
      begin
        if ToLong(Arg(args, 0, 'type')) <> 12 then VbaFail(1004, 'SpecialCells: only xlCellTypeVisible is supported');
        v := VisibleCells;
      end;
    'clearcontents':
      begin
        SetValues(VEmpty, False, False);
        Sheet.MarkChanged;
      end;
    'clearformats', 'clear':
      begin
        if name = 'clear' then SetValues(VEmpty, False, False);
        for i := 0 to High(Areas) do
        begin
          o := TRangeObj.CreateAreas(Host, Sheet, [Areas[i]], rsCells);
          a := o.Clipped(Areas[i], True);
          if Int64(a.R2 - a.R1 + 1) * (a.C2 - a.C1 + 1) > MaxCells then VbaFail(7, 'Too many cells to clear at once');
          for r := a.R1 to a.R2 do
            for c := a.C1 to a.C2 do Sheet.Layout.SetStyleIndex(r, c, 0);
        end;
        Sheet.MarkChanged;
      end;
    'delete': InsertOrDelete(False, args);
    'insert': InsertOrDelete(True, args);
    'copy', 'cut':
      if Has(args, 0, 'destination') then
      begin
        x := Arg(args, 0, 'destination');
        if not ((x.K = vtObj) and (x.O is TRangeObj)) then VbaFail(13, 'Destination must be a range');
        if name = 'cut' then TRangeObj(x.O).MoveHere(Sheet, First) else CopyTo(TRangeObj(x.O), -4104);
      end
      else
      begin
        Host.ClipSheet := Sheet;
        SetLength(Host.Clip, Length(Areas));
        for i := 0 to High(Areas) do Host.Clip[i] := Areas[i];
        Host.ClipCut := name = 'cut';
      end;
    'pastespecial':
      begin
        if Host.ClipSheet = nil then VbaFail(1004, 'PasteSpecial: nothing has been copied');
        i := -4104;
        if Has(args, 0, 'paste') then i := ToLong(Arg(args, 0, 'paste'));
        { 8 column widths, 11 and 12 formulas and values with their number formats }
        if (i <> -4104) and (i <> -4163) and (i <> -4122) and (i <> -4123) and (i <> 8) and (i <> 11) and (i <> 12) then
          VbaFail(1004, 'This kind of PasteSpecial is not supported');
        if Has(args, 1, 'operation') and (ToLong(Arg(args, 1, 'operation')) <> xlNone) then VbaFail(1004, 'PasteSpecial operations are not supported');
        o := TRangeObj.CreateAreas(Host, Host.ClipSheet, Host.Clip, rsCells);
        o.CopyTo(Self, i, Has(args, 3, 'transpose') and ToBool(Arg(args, 3, 'transpose')));
      end;
    'autofill':
      begin
        x := Arg(args, 0, 'destination');
        if not ((x.K = vtObj) and (x.O is TRangeObj)) then VbaFail(13, 'AutoFill needs a destination range');
        AutoFill_(TRangeObj(x.O));
      end;
    'autofilter': AutoFilter_(args);
    'sort': Sort_(args);
    'find': v := Find_(args);
    'calculate':
      begin
        Host.Wrote;
        Host.Fresh;
      end;
    'findnext':
      begin
        if Host.LastFind = nil then VbaFail(1004, 'FindNext: there was no Find before it');
        more := nil;
        for i := 0 to High(Host.LastFind) do
          if Host.LastFind[i].Name <> 'after' then
          begin
            SetLength(more, Length(more) + 1);
            more[High(more)] := Host.LastFind[i];
          end;
        if Has(args, 0, 'after') then
        begin
          if (Length(more) >= 2) and (more[1].Name = '') then more[1].V := Arg(args, 0, 'after')
          else
          begin
            SetLength(more, Length(more) + 1);
            more[High(more)].Name := 'after';
            more[High(more)].V := Arg(args, 0, 'after');
          end;
        end;
        v := Find_(more);
      end;
    'borderaround':
      begin
        { the style, the weight and a colour, round the outside only }
        for i := 7 to 10 do
        begin
          if Has(args, 0, 'linestyle') then Restyle('bordersline:' + IntToStr(i), Arg(args, 0, 'linestyle'))
          else Restyle('bordersline:' + IntToStr(i), VNum(1));
          if Has(args, 1, 'weight') then Restyle('bordersweight:' + IntToStr(i), Arg(args, 1, 'weight'));
          if Has(args, 3, 'color') then Restyle('borderscolor:' + IntToStr(i), Arg(args, 3, 'color'));
        end;
        v := VBool(True);
      end;
    'replace':
      begin
        Replace_(args);
        v := VBool(True);
      end;
    'merge': Merge_(Has(args, 0, 'across') and ToBool(Arg(args, 0, 'across')));
    'unmerge': UnMerge_;
    'autofit': AutoFit_;
    'removeduplicates': RemoveDuplicates_(args);
    'texttocolumns':
      begin
        TextToColumns_(args);
        v := VBool(True);
      end;
    'columnwidth':
      { Excel counts characters; ours are points }
      v := VNum(Round((Sheet.Layout.ColWidth(a.C1) / 0.75 - 5) / 7 * 100) / 100);
    'rowheight': v := VNum(Sheet.Layout.RowHeight(a.R1));
    'hidden':
      if (a.C1 = 1) and (a.C2 >= MaxCol) then v := VBool(Sheet.Layout.RowHidden(a.R1))
      else v := VBool(Sheet.Layout.ColHidden(a.C1));
    'font', 'interior': v := VObj(TLookObj.CreateLook(Self, name, 0));
    'borders':
      begin
        i := 0;
        if Length(args) > 0 then i := ToLong(args[0].V);
        v := VObj(TLookObj.CreateLook(Self, 'borders', i));
      end;
    'numberformat', 'horizontalalignment', 'verticalalignment', 'wraptext', 'indentlevel', 'locked', 'formulahidden': v := Look(name);
    'mergecells': v := VBool(Sheet.Layout.MergeAt(a.R1, a.C1, MergeOut));
    'mergearea':
      if Sheet.Layout.MergeAt(a.R1, a.C1, MergeOut) then
        v := VObj(TRangeObj.CreateBlock(Host, Sheet, MergeOut.R1, MergeOut.C1, MergeOut.R2, MergeOut.C2))
      else
        v := VObj(Self);
  else
    Result := RangeMore(Self, name, args, v);
  end;
end;

{ .FormulaArray = "=...": one formula over the whole block, as Ctrl+Shift+Enter enters it }
procedure TRangeObj.ArrayFormula_(const text: string);
var
  a: TRange;
  f: TFormula;
  pos: Integer;
  expr: string;
begin
  a := First;
  if Int64(a.R2 - a.R1 + 1) * (a.C2 - a.C1 + 1) > 100000 then VbaFail(7, 'Too many cells for one array formula');
  if Copy(text, 1, 1) <> '=' then
  begin
    SetValues(VStr(text), True, False);
    exit;
  end;
  { written with R1C1 references or the usual ones, and with Excel's commas }
  expr := ExcelToOpenFormula(Copy(FromR1C1(text, a.R1, a.C1), 2, MaxInt));
  if not CompileFormula('=ARRAYFORMULA(' + expr + ')', f, pos) then VbaFail(1004, 'The array formula is not one that can be read');
  f.Free;
  PutArray(Sheet, a.R1, a.C1, a.R2 - a.R1 + 1, a.C2 - a.C1 + 1, expr);
  Sheet.MarkChanged;
  Host.Wrote;
end;

function TRangeObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  o: TRangeObj;
  a: TRange;
  k, i: Integer;
  d: Double;
begin
  Host.CheckSheet(Sheet);
  if name = 'name' then
  begin
    if Length(Areas) <> 1 then VbaFail(1004, 'A name here stands for one block of cells');
    SetRangeName(Host, ToStr(v), Sheet, First);
    exit(True);
  end;
  Result := True;
  { Cells(1, 2) = x, Range("A1:B2")(2) = x: the cell picked by the arguments }
  if Length(args) > 0 then
  begin
    if (name = '') or (name = 'cells') or (name = 'item') then
    begin
      if Length(args) = 1 then o := Part(ToLong(Plain(args[0].V))) else o := Part(ToLong(Plain(args[0].V)), ColumnArg(args[1].V));
      o.SetValues(v, True, False);
      exit;
    end;
    exit(False);
  end;
  case name of
    '', 'value', 'value2', 'formula', 'formulalocal', 'formula2': SetValues(v, True, False);
    'formulaarray': ArrayFormula_(ToStr(v));
    'formular1c1': SetValues(v, True, True);
    'numberformat', 'horizontalalignment', 'verticalalignment', 'wraptext', 'indentlevel', 'locked', 'formulahidden':
      Restyle(name, v);
    'style':
      case LowerCase(ToStr(v)) of
        'currency': Restyle('numberformat', VStr('"$"#,##0.00'));
        'percent': Restyle('numberformat', VStr('0%'));
        'comma': Restyle('numberformat', VStr('#,##0.00'));
        'normal': Restyle('numberformat', VStr('General'));
      else
        Host.Note('the cell style ' + ToStr(v));
      end;
    'mergecells': if ToBool(v) then Merge_(False) else UnMerge_;
    { settings with no counterpart: accepted, and reported when they ask for something }
    'orientation': if (ToLong(v) <> 0) and (ToLong(v) <> xlHorizontal) then Host.Note('turned text (Orientation)');
    'addindent', 'shrinktofit': if ToBool(v) then Host.Note(name);
    'readingorder': if ToLong(v) <> xlContext then Host.Note('reading order');
    'columnwidth':
      begin
        d := ToNum(v);
        if (d < 0) or (d > 255) then VbaFail(1004, 'ColumnWidth is 0 to 255');
        for k := 0 to High(Areas) do
          for i := Areas[k].C1 to Min(Areas[k].C2, Areas[k].C1 + 2000) do
          begin
            Sheet.Layout.SetColHidden(i, d = 0);
            if d > 0 then Sheet.Layout.SetColWidth(i, (d * 7 + 5) * 0.75);
          end;
        Sheet.MarkChanged;
      end;
    'rowheight':
      begin
        d := ToNum(v);
        if (d < 0) or (d > 409) then VbaFail(1004, 'RowHeight is 0 to 409');
        for k := 0 to High(Areas) do
        begin
          a := Clipped(Areas[k], True);
          for i := a.R1 to Min(a.R2, a.R1 + 20000) do
          begin
            Sheet.Layout.SetRowHidden(i, d = 0);
            if d > 0 then Sheet.Layout.SetRowHeight(i, d);
          end;
        end;
        Sheet.MarkChanged;
      end;
    'hidden':
      begin
        for k := 0 to High(Areas) do
        begin
          a := Areas[k];
          if (a.C1 = 1) and (a.C2 >= MaxCol) then
          begin
            a := Clipped(a, False);
            if a.R2 - a.R1 > 100000 then VbaFail(7, 'Too many rows');
            for i := a.R1 to a.R2 do Sheet.Layout.SetRowHidden(i, ToBool(v));
          end
          else if (a.R1 = 1) and (a.R2 >= MaxRow) then
          begin
            if a.C2 - a.C1 > 2000 then VbaFail(7, 'Too many columns');
            for i := a.C1 to a.C2 do Sheet.Layout.SetColHidden(i, ToBool(v));
          end
          else
            VbaFail(1004, 'Hidden is set on whole rows or columns (EntireRow, EntireColumn)');
        end;
        Sheet.MarkChanged;
      end;
  else
    Result := False;
  end;
end;
