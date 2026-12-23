unit uCarry;
{$mode objfpc}{$H+}
{ What goes with copied or moved cells besides their contents and looks: merged areas, conditional formats,
  validation rules and notes. }

interface

uses uLimits, uSheet, uStyles, uFormula;

type
  TCarry = set of (cyMerges, cyConds, cyVals, cyNotes);

const
  CarryAll = [cyMerges, cyConds, cyVals, cyNotes];
  CarryLooks = [cyMerges, cyConds];         { Paste Special, formats }

{ anything of the kind in the block }
function HasCarried(sh: TSheet; const g: TRange): Boolean;
{ '' or why a paste of src's block g with its top left at (toR, toC) of dst cannot be done; before anything is changed }
function CarryRefusal(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer; transposed, move: Boolean): string;
{ after the cells: what is in g goes to (toR, toC), in the place of what was there.  move: it leaves g }
{ remap: how the wording of a rule that moves to another sheet is changed }
procedure CarryExtras(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer; transposed, move: Boolean; what: TCarry;
  remap: TRefMapper = nil);
{ a cut to another sheet of the workbook, all that goes with it: see MoveBetween }
function MoveToSheet(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer; book: TSheetDirectory): string;
{ takes all of it off the block: what was cut to another workbook }
procedure TakeCarried(sh: TSheet; const g: TRange);

implementation

uses SysUtils, Math, uEditOps, uTable;

type
  TConds = array of TCondRule;
  TVals = array of TValRule;
  TRects = array of TRange;

function Meet(const a, b: TRange; out m: TRange): Boolean;
begin
  m.R1 := Max(a.R1, b.R1); m.C1 := Max(a.C1, b.C1);
  m.R2 := Min(a.R2, b.R2); m.C2 := Min(a.C2, b.C2);
  Result := (m.R1 <= m.R2) and (m.C1 <= m.C2);
end;

function Within(const a, b: TRange): Boolean;
begin
  Result := (a.R1 >= b.R1) and (a.C1 >= b.C1) and (a.R2 <= b.R2) and (a.C2 <= b.C2);
end;

function Box(r1, c1, r2, c2: Integer): TRange;
begin
  Result.R1 := r1; Result.C1 := c1; Result.R2 := r2; Result.C2 := c2;
end;

{ what is left of a once b is cut out of it }
function Without(const a, b: TRange): TRects;

  procedure Add(r1, c1, r2, c2: Integer);
  begin
    if (r1 > r2) or (c1 > c2) then exit;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Box(r1, c1, r2, c2);
  end;

var
  m: TRange;
begin
  Result := nil;
  if not Meet(a, b, m) then
  begin
    Add(a.R1, a.C1, a.R2, a.C2);
    exit;
  end;
  Add(a.R1, a.C1, m.R1 - 1, a.C2);
  Add(m.R2 + 1, a.C1, a.R2, a.C2);
  Add(m.R1, a.C1, m.R2, m.C1 - 1);
  Add(m.R1, m.C2 + 1, m.R2, a.C2);
end;

{ where a rectangle inside g lands }
function Landing(const m, g: TRange; toR, toC: Integer; transposed: Boolean): TRange;
begin
  if transposed then
    Result := Box(toR + m.C1 - g.C1, toC + m.R1 - g.R1, toR + m.C2 - g.C1, toC + m.R2 - g.R1)
  else
    Result := Box(toR + m.R1 - g.R1, toC + m.C1 - g.C1, toR + m.R2 - g.R1, toC + m.C2 - g.C1);
end;

function Target(const g: TRange; toR, toC: Integer; transposed: Boolean): TRange;
begin
  Result := Landing(g, g, toR, toC, transposed);
end;

{ a rule's formula or list range, written for its first cell, as it reads dr rows and dc columns on }
function Shifted(const v: string; dr, dc: Integer; formula: Boolean): string;
begin
  Result := v;
  if (v = '') or ((dr = 0) and (dc = 0)) then exit;
  if v[1] = '=' then Result := OffsetFormula(v, dr, dc)
  else if formula then Result := Copy(OffsetFormula('=' + v, dr, dc), 2, MaxInt);
end;

{ a list given as cells: A1:A9 }
function IsArea(const v: string): Boolean;
var
  i: Integer;
begin
  i := Pos(':', v);
  Result := (i > 1) and (Pos(',', v) = 0) and (v[i - 1] in ['0'..'9']);
end;

{ the rule over another block, its formulas re-written from (fromR, fromC) }
function CondAt(const q: TCondRule; const at: TRange; dr, dc: Integer): TCondRule;
begin
  Result := q;
  Result.R1 := at.R1; Result.C1 := at.C1; Result.R2 := at.R2; Result.C2 := at.C2;
  Result.V1 := Shifted(q.V1, dr, dc, q.Op = 13);
  Result.V2 := Shifted(q.V2, dr, dc, False);
end;

function ValAt_(const q: TValRule; const at: TRange; dr, dc: Integer): TValRule;
begin
  Result := q;
  Result.R1 := at.R1; Result.C1 := at.C1; Result.R2 := at.R2; Result.C2 := at.C2;
  Result.V1 := Shifted(q.V1, dr, dc, (q.Kind = 7) or ((q.Kind = 2) and IsArea(q.V1)));
  Result.V2 := Shifted(q.V2, dr, dc, False);
end;

{ two blocks that make one: the same columns and touching rows, or the other way about }
function Join(const a, b: TRange; out both: TRange): Boolean;
begin
  Result := ((a.C1 = b.C1) and (a.C2 = b.C2) and (b.R1 <= a.R2 + 1) and (a.R1 <= b.R2 + 1))
    or ((a.R1 = b.R1) and (a.R2 = b.R2) and (b.C1 <= a.C2 + 1) and (a.C1 <= b.C2 + 1));
  if Result then both := Box(Min(a.R1, b.R1), Min(a.C1, b.C1), Max(a.R2, b.R2), Max(a.C2, b.C2));
end;

function SameCond(const a, b: TCondRule): Boolean;
begin
  Result := (a.Op = b.Op) and (a.V1 = b.V1) and (a.V2 = b.V2) and (a.FontColor = b.FontColor) and (a.BackColor = b.BackColor)
    and (a.Bold = b.Bold) and (a.Italic = b.Italic) and (a.Underline = b.Underline) and (a.Strike = b.Strike)
    and (a.Low = b.Low) and (a.Mid = b.Mid) and (a.High = b.High) and (a.IconSet = b.IconSet) and (a.Stops = b.Stops)
    and (a.Reverse = b.Reverse) and (a.HideValue = b.HideValue);
end;

function SameVal(const a, b: TValRule): Boolean;
begin
  Result := (a.Kind = b.Kind) and (a.Op = b.Op) and (a.V1 = b.V1) and (a.V2 = b.V2) and (a.AllowBlank = b.AllowBlank)
    and (a.Style = b.Style) and (a.Title = b.Title) and (a.Msg = b.Msg) and (a.InTitle = b.InTitle) and (a.InMsg = b.InMsg);
end;

procedure PutCond(var list: TConds; const q: TCondRule);
var
  i: Integer;
  both: TRange;
  a: TRange;
begin
  for i := 0 to High(list) do
  begin
    a := Box(list[i].R1, list[i].C1, list[i].R2, list[i].C2);
    if Join(a, Box(q.R1, q.C1, q.R2, q.C2), both) and
      SameCond(CondAt(list[i], both, both.R1 - a.R1, both.C1 - a.C1), CondAt(q, both, both.R1 - q.R1, both.C1 - q.C1)) then
    begin
      list[i] := CondAt(list[i], both, both.R1 - a.R1, both.C1 - a.C1);
      exit;
    end;
  end;
  SetLength(list, Length(list) + 1);
  list[High(list)] := q;
end;

procedure PutVal(var list: TVals; const q: TValRule);
var
  i: Integer;
  both: TRange;
  a: TRange;
begin
  for i := 0 to High(list) do
  begin
    a := Box(list[i].R1, list[i].C1, list[i].R2, list[i].C2);
    if Join(a, Box(q.R1, q.C1, q.R2, q.C2), both) and
      SameVal(ValAt_(list[i], both, both.R1 - a.R1, both.C1 - a.C1), ValAt_(q, both, both.R1 - q.R1, both.C1 - q.C1)) then
    begin
      list[i] := ValAt_(list[i], both, both.R1 - a.R1, both.C1 - a.C1);
      exit;
    end;
  end;
  SetLength(list, Length(list) + 1);
  list[High(list)] := q;
end;

{ takes a block out of every rule }
procedure CutConds(lay: TSheetLayout; const area: TRange);
var
  list: TConds;
  i, k: Integer;
  q: TCondRule;
  parts: TRects;
begin
  list := nil;
  for i := 0 to lay.CondCount - 1 do
  begin
    q := lay.Cond(i);
    parts := Without(Box(q.R1, q.C1, q.R2, q.C2), area);
    for k := 0 to High(parts) do
    begin
      SetLength(list, Length(list) + 1);
      list[High(list)] := CondAt(q, parts[k], parts[k].R1 - q.R1, parts[k].C1 - q.C1);
    end;
  end;
  lay.ClearConds;
  for i := 0 to High(list) do lay.AddCond(list[i]);
end;

procedure CutVals(lay: TSheetLayout; const area: TRange);
var
  list: TVals;
  i, k: Integer;
  q: TValRule;
  parts: TRects;
begin
  list := nil;
  for i := 0 to lay.ValCount - 1 do
  begin
    q := lay.Val(i);
    parts := Without(Box(q.R1, q.C1, q.R2, q.C2), area);
    for k := 0 to High(parts) do
    begin
      SetLength(list, Length(list) + 1);
      list[High(list)] := ValAt_(q, parts[k], parts[k].R1 - q.R1, parts[k].C1 - q.C1);
    end;
  end;
  while lay.ValCount > 0 do lay.DeleteVal(lay.ValCount - 1);
  for i := 0 to High(list) do lay.AddVal(list[i]);
end;

function HasCarried(sh: TSheet; const g: TRange): Boolean;
var
  lay: TSheetLayout;
  i: Integer;
  m: TRange;
begin
  lay := sh.Layout;
  Result := True;
  for i := 0 to lay.MergeCount - 1 do
    with lay.Merge(i) do
      if Meet(Box(R1, C1, R2, C2), g, m) then exit;
  for i := 0 to lay.CondCount - 1 do
    with lay.Cond(i) do
      if Meet(Box(R1, C1, R2, C2), g, m) then exit;
  for i := 0 to lay.ValCount - 1 do
    with lay.Val(i) do
      if Meet(Box(R1, C1, R2, C2), g, m) then exit;
  for i := 0 to lay.NoteCount - 1 do
    with lay.NoteItem(i) do
      if Meet(Box(R, C, R, C), g, m) then exit;
  Result := False;
end;

function CarryRefusal(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer; transposed, move: Boolean): string;
var
  i, k: Integer;
  into, a, b, m: TRange;
begin
  Result := '';
  into := Target(g, toR, toC, transposed);
  if move then
    for i := 0 to High(src.Layout.Tables) do
    begin
      with src.Layout.Tables[i] do a := Box(R1, C1, R2, C2);
      if not Within(a, g) then continue;
      a := Landing(a, g, toR, toC, False);
      for k := 0 to High(dst.Layout.Tables) do
      begin
        with dst.Layout.Tables[k] do b := Box(R1, C1, R2, C2);
        if (src = dst) and Within(b, g) then continue;
        if Meet(a, b, m) then exit('That would move a table over another table');
      end;
    end;
  { a merged area that comes must not lie across one that stays }
  for i := 0 to src.Layout.MergeCount - 1 do
  begin
    with src.Layout.Merge(i) do a := Box(R1, C1, R2, C2);
    if not Within(a, g) then continue;
    a := Landing(a, g, toR, toC, transposed);
    for k := 0 to dst.Layout.MergeCount - 1 do
    begin
      with dst.Layout.Merge(k) do b := Box(R1, C1, R2, C2);
      if Within(b, into) or (move and (src = dst) and Within(b, g)) then continue;
      if Meet(a, b, m) then exit('That would paste merged cells over part of another merged area');
    end;
  end;
end;

procedure CarryExtras(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer; transposed, move: Boolean; what: TCarry;
  remap: TRefMapper = nil);

  function Reword(const v: string; formula: Boolean): string;
  begin
    Result := v;
    if (remap = nil) or (v = '') then exit;
    if v[1] = '=' then Result := RemapText(v, remap)
    else if formula then Result := Copy(RemapText('=' + v, remap), 2, MaxInt);
  end;

var
  tables: array of TTableDef;
  d: TTableDef;
  k: Integer;
  into, m, at: TRange;
  i, dr, dc: Integer;
  merges: TRects;
  conds, keptC: TConds;
  vals, keptV: TVals;
  notes: array of TNote;
  qc: TCondRule;
  qv: TValRule;
  n: TNote;
begin
  into := Target(g, toR, toC, transposed);
  { everything is read first: the two blocks may lie over each other }
  merges := nil; conds := nil; vals := nil; notes := nil;
  if cyMerges in what then
    for i := 0 to src.Layout.MergeCount - 1 do
    begin
      with src.Layout.Merge(i) do m := Box(R1, C1, R2, C2);
      if not Within(m, g) then continue;
      SetLength(merges, Length(merges) + 1);
      merges[High(merges)] := m;
    end;
  { (a moved rule keeps its wording, which the move has already followed; a copied one is re-written) }
  if cyConds in what then
    for i := 0 to src.Layout.CondCount - 1 do
    begin
      qc := src.Layout.Cond(i);
      if not Meet(Box(qc.R1, qc.C1, qc.R2, qc.C2), g, m) then continue;
      at := Landing(m, g, toR, toC, transposed);
      if move then begin dr := m.R1 - qc.R1; dc := m.C1 - qc.C1; end
      else begin dr := at.R1 - qc.R1; dc := at.C1 - qc.C1; end;
      SetLength(conds, Length(conds) + 1);
      qc := CondAt(qc, at, dr, dc);
      qc.V1 := Reword(qc.V1, qc.Op = 13);
      qc.V2 := Reword(qc.V2, False);
      conds[High(conds)] := qc;
    end;
  if cyVals in what then
    for i := 0 to src.Layout.ValCount - 1 do
    begin
      qv := src.Layout.Val(i);
      if not Meet(Box(qv.R1, qv.C1, qv.R2, qv.C2), g, m) then continue;
      at := Landing(m, g, toR, toC, transposed);
      if move then begin dr := m.R1 - qv.R1; dc := m.C1 - qv.C1; end
      else begin dr := at.R1 - qv.R1; dc := at.C1 - qv.C1; end;
      SetLength(vals, Length(vals) + 1);
      qv := ValAt_(qv, at, dr, dc);
      qv.V1 := Reword(qv.V1, (qv.Kind = 7) or ((qv.Kind = 2) and IsArea(qv.V1)));
      qv.V2 := Reword(qv.V2, False);
      vals[High(vals)] := qv;
    end;
  if cyNotes in what then
    for i := 0 to src.Layout.NoteCount - 1 do
    begin
      n := src.Layout.NoteItem(i);
      if not Meet(Box(n.R, n.C, n.R, n.C), g, m) then continue;
      at := Landing(m, g, toR, toC, transposed);
      n.R := at.R1; n.C := at.C1;
      SetLength(notes, Length(notes) + 1);
      notes[High(notes)] := n;
    end;

  { a table that is moved whole goes too }
  tables := nil;
  if move then
    for i := High(src.Layout.Tables) downto 0 do
    begin
      d := src.Layout.Tables[i];
      if not Within(Box(d.R1, d.C1, d.R2, d.C2), g) then continue;
      at := Landing(Box(d.R1, d.C1, d.R2, d.C2), g, toR, toC, False);
      d.R1 := at.R1; d.C1 := at.C1; d.R2 := at.R2; d.C2 := at.C2;
      SetLength(tables, Length(tables) + 1);
      tables[High(tables)] := d;
      for k := i to High(src.Layout.Tables) - 1 do src.Layout.Tables[k] := src.Layout.Tables[k + 1];
      SetLength(src.Layout.Tables, Length(src.Layout.Tables) - 1);
      Inc(src.Layout.TablesVersion);
    end;
  for i := 0 to High(tables) do
  begin
    k := Length(dst.Layout.Tables);
    SetLength(dst.Layout.Tables, k + 1);
    dst.Layout.Tables[k] := tables[i];
    Inc(dst.Layout.TablesVersion);
  end;

  if move then
  begin
    for i := 0 to High(merges) do src.Layout.RemoveMergeAt(merges[i].R1, merges[i].C1);
    if cyConds in what then CutConds(src.Layout, g);
    if cyVals in what then CutVals(src.Layout, g);
    if cyNotes in what then
      for i := src.Layout.NoteCount - 1 downto 0 do
      begin
        n := src.Layout.NoteItem(i);
        if Meet(Box(n.R, n.C, n.R, n.C), g, m) then src.Layout.SetNote(n.R, n.C, '');
      end;
  end;

  if cyMerges in what then
  begin
    for i := dst.Layout.MergeCount - 1 downto 0 do
    begin
      with dst.Layout.Merge(i) do m := Box(R1, C1, R2, C2);
      if Within(m, into) then dst.Layout.RemoveMergeAt(m.R1, m.C1);
    end;
    for i := 0 to High(merges) do
    begin
      at := Landing(merges[i], g, toR, toC, transposed);
      dst.Layout.AddMerge(at.R1, at.C1, at.R2, at.C2);
    end;
  end;
  if cyConds in what then
  begin
    CutConds(dst.Layout, into);
    keptC := nil;
    for i := 0 to dst.Layout.CondCount - 1 do
    begin
      SetLength(keptC, Length(keptC) + 1);
      keptC[High(keptC)] := dst.Layout.Cond(i);
    end;
    for i := 0 to High(conds) do PutCond(keptC, conds[i]);
    dst.Layout.ClearConds;
    for i := 0 to High(keptC) do dst.Layout.AddCond(keptC[i]);
  end;
  if cyVals in what then
  begin
    CutVals(dst.Layout, into);
    keptV := nil;
    for i := 0 to dst.Layout.ValCount - 1 do
    begin
      SetLength(keptV, Length(keptV) + 1);
      keptV[High(keptV)] := dst.Layout.Val(i);
    end;
    for i := 0 to High(vals) do PutVal(keptV, vals[i]);
    while dst.Layout.ValCount > 0 do dst.Layout.DeleteVal(dst.Layout.ValCount - 1);
    for i := 0 to High(keptV) do dst.Layout.AddVal(keptV[i]);
  end;
  if cyNotes in what then
  begin
    for i := dst.Layout.NoteCount - 1 downto 0 do
    begin
      n := dst.Layout.NoteItem(i);
      if Meet(Box(n.R, n.C, n.R, n.C), into, m) then dst.Layout.SetNote(n.R, n.C, '');
    end;
    for i := 0 to High(notes) do dst.Layout.SetNote(notes[i].R, notes[i].C, notes[i].Text);
  end;
end;

function MoveToSheet(src: TSheet; const g: TRange; dst: TSheet; toR, toC: Integer; book: TSheetDirectory): string;
var
  m: TCutMapper;
  old: TSheetDirectory;
begin
  Result := CarryRefusal(src, g, dst, toR, toC, False, True);
  if Result <> '' then exit;
  Result := MoveBetween(src, g, dst, toR, toC);
  if Result <> '' then exit;
  old := SheetDirectory;
  SheetDirectory := book;
  m := TCutMapper.Create;
  try
    m.From := src.SheetId;
    m.There := dst.SheetId;
    m.Home := src.SheetId;
    m.NewHome := dst.SheetId;
    m.Block := g;
    m.DR := toR - g.R1;
    m.DC := toC - g.C1;
    CarryExtras(src, g, dst, toR, toC, False, True, CarryAll, m);
  finally
    m.Free;
    SheetDirectory := old;
  end;
end;

procedure TakeCarried(sh: TSheet; const g: TRange);
var
  lay: TSheetLayout;
  i: Integer;
  m, part: TRange;
  n: TNote;
begin
  lay := sh.Layout;
  for i := lay.MergeCount - 1 downto 0 do
  begin
    with lay.Merge(i) do m := Box(R1, C1, R2, C2);
    if Within(m, g) then lay.RemoveMergeAt(m.R1, m.C1);
  end;
  CutConds(lay, g);
  CutVals(lay, g);
  for i := lay.NoteCount - 1 downto 0 do
  begin
    n := lay.NoteItem(i);
    if Meet(Box(n.R, n.C, n.R, n.C), g, part) then lay.SetNote(n.R, n.C, '');
  end;
end;

end.
