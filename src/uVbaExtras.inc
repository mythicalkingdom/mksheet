{ Comments, range names, page setup, conditional formats, validation and the sheet commands of macros (included by
  uVbaExcel) }

const
  { a macro that makes and removes sheets without end is stopped before Undo has to hold them all }
  MaxSheetSteps = 100;

procedure TExcelHost.CountSheetStep;
begin
  Inc(FSheetSteps);
  if FSheetSteps > MaxSheetSteps then VbaFail(1004, 'Too many sheets added, moved or removed in one macro');
end;

procedure TExcelHost.SheetAdded(sh: TSheet);
begin
end;

procedure TExcelHost.RemoveSheet(sh: TSheet);
var
  owned: Boolean;
begin
  if not Book.Detach(sh, owned) then exit;
  { macros may still hold it: it goes when the run is over }
  if owned then
  begin
    SetLength(FGone, Length(FGone) + 1);
    FGone[High(FGone)] := sh;
  end;
end;

procedure TExcelHost.MoveSheet(from, to_: Integer);
begin
  Book.Move(from, to_);
end;

procedure TExcelHost.RenameSheet(sh: TSheet; const name: string);
begin
  if not Book.Rename(sh, name) then VbaFail(1004, 'That sheet name cannot be used: ' + name);
end;

procedure TExcelHost.CheckSheet(sh: TSheet);
begin
  if Book.IndexOf(sh) < 0 then VbaFail(424, 'That sheet has been deleted');
end;

function ShownBesides(h: TExcelHost; sh: TSheet): Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to h.Book.Count - 1 do
    if (h.Book[i] <> sh) and (h.Book[i].Layout.Visibility = svShown) then Inc(Result);
end;

procedure DeleteSheet_(h: TExcelHost; sh: TSheet);
var
  i: Integer;
begin
  if ShownBesides(h, sh) = 0 then VbaFail(1004, 'A workbook needs one sheet that is not hidden');
  h.CountSheetStep;
  i := h.Book.IndexOf(sh);
  if h.ClipSheet = sh then h.ClipSheet := nil;
  h.RemoveSheet(sh);
  if h.Active = sh then
  begin
    i := Min(i, h.Book.Count - 1);
    while (i > 0) and (h.Book[i].Layout.Visibility <> svShown) do Dec(i);
    while h.Book[i].Layout.Visibility <> svShown do Inc(i);
    h.Active := h.Book[i];
  end;
  h.Wrote;
end;

{ the place Before:= or After:= names, counted as the sheets are now }
function PlaceArg(h: TExcelHost; const args: TVbaArgs; const what: string): Integer;
var
  x: TVal;
begin
  x := Arg(args, 0, 'before');
  if (x.K = vtObj) and (x.O is TSheetObj) then exit(h.Book.IndexOf(TSheetObj(x.O).Sheet));
  x := Arg(args, 1, 'after');
  if (x.K = vtObj) and (x.O is TSheetObj) then exit(h.Book.IndexOf(TSheetObj(x.O).Sheet) + 1);
  Result := -1;
  VbaFail(1004, what + ' needs Before or After: a macro here cannot make another workbook');
end;

procedure MoveSheet_(h: TExcelHost; sh: TSheet; const args: TVbaArgs);
var
  from, at: Integer;
begin
  at := PlaceArg(h, args, 'Move');
  from := h.Book.IndexOf(sh);
  if at > from then Dec(at);
  if at <> from then
  begin
    h.CountSheetStep;
    h.MoveSheet(from, at);
  end;
  h.Active := sh;
end;

procedure CopySheet_(h: TExcelHost; sh: TSheet; const args: TVbaArgs);
var
  at, n: Integer;
  made: TSheet;
  snap: TSheetSnap;
  base, name: string;
begin
  at := PlaceArg(h, args, 'Copy');
  if h.Book.Count >= 250 then VbaFail(1004, 'Too many sheets');
  h.CountSheetStep;
  base := h.Book.Names[h.Book.IndexOf(sh)];
  n := 1;
  repeat
    Inc(n);
    name := Copy(base, 1, 26) + ' (' + IntToStr(n) + ')';
  until h.Book.Find(name) = nil;
  made := h.Book.Add(name);
  if made = nil then made := h.Book.Add('');
  if made = nil then VbaFail(1004, 'A sheet cannot be added');
  snap := TSheetSnap.TakeAll(sh);
  try
    snap.Restore(made);
  finally
    snap.Free;
  end;
  { a query or a helper's block stays with the sheet that runs it }
  made.Layout.SetQueryList(nil);
  made.Layout.SetRunList(nil);
  made.Layout.DefaultRowHeight := sh.Layout.DefaultRowHeight;
  made.Layout.DefaultColWidth := sh.Layout.DefaultColWidth;
  made.Layout.Visibility := svShown;
  h.Book.Move(h.Book.Count - 1, at);
  h.SheetAdded(made);
  h.Active := made;
  h.Wrote;
end;

{ ---------------------------------------------------------------- comments }

constructor TCommentObj.CreateComment(r: TRangeObj);
begin
  inherited Create(r.Host.Pool);
  Range := r;
end;

function TCommentObj.TypeName: string;
begin
  Result := 'Comment';
end;

function TCommentObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  r, c, start: Integer;
  old, add: string;
begin
  Result := True;
  v := VEmpty;
  r := Range.First.R1;
  c := Range.First.C1;
  Range.Host.CheckSheet(Range.Sheet);
  case name of
    'text', '':
      begin
        old := Range.Sheet.Layout.NoteAt(r, c);
        if Has(args, 0, 'text') then
        begin
          add := ToStr(Arg(args, 0, 'text'));
          if Has(args, 1, 'start') then
          begin
            start := Max(1, ToLong(Arg(args, 1, 'start')));
            if Has(args, 2, 'overwrite') and ToBool(Arg(args, 2, 'overwrite')) then add := Copy(old, 1, start - 1) + add
            else add := Copy(old, 1, start - 1) + add + Copy(old, start, MaxInt);
          end;
          Range.Sheet.Layout.SetNote(r, c, add);
          Range.Sheet.MarkChanged;
          old := add;
        end;
        v := VStr(old);
      end;
    'delete':
      begin
        Range.Sheet.Layout.SetNote(r, c, '');
        Range.Sheet.MarkChanged;
      end;
    'visible': v := VBool(False);
  else
    Result := False;
  end;
end;

function TCommentObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := name = 'visible';        { a comment shows when the pointer is on its cell }
end;

{ ---------------------------------------------------------------- range names }

function NameRange(h: TExcelHost; const name: string; out sh: TSheet; out g: TRange): Boolean;
var
  i: Integer;
begin
  for i := 0 to h.Book.Count - 1 do
    if h.Book[i].FindName(name, g) then
    begin
      sh := h.Book[i];
      exit(True);
    end;
  Result := False;
end;

{ a name is one for the whole workbook: it leaves any other sheet that had it }
procedure SetRangeName(h: TExcelHost; const name: string; sh: TSheet; const g: TRange);
var
  i, r, c: Integer;
  ok: Boolean;
  old: TRange;
begin
  ok := (name <> '') and (Length(name) <= 255) and (name[1] in ['A'..'Z', 'a'..'z', '_', '\']);
  for i := 2 to Length(name) do
    if not (name[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '\', #128..#255]) then ok := False;
  if ok and ParseEnd(UpperCase(name), r, c) and (r > 0) and (c > 0) then ok := False;      { a cell address }
  if not ok then VbaFail(1004, 'That is not a name for a range: ' + name);
  for i := 0 to h.Book.Count - 1 do
    if h.Book[i].FindName(name, old) and (h.Book[i] <> sh) then h.Book[i].DeleteName(name);
  sh.SetName(name, g);
  sh.MarkChanged;
  h.Wrote;
end;

function NameRef(h: TExcelHost; sh: TSheet; const g: TRange): string;
var
  o: TRangeObj;
  n: string;
begin
  o := TRangeObj.CreateAreas(h, sh, [g], rsCells);
  n := h.Book.Names[h.Book.IndexOf(sh)];
  if Pos(' ', n) + Pos('-', n) + Pos('''', n) > 0 then n := '''' + StringReplace(n, '''', '''''', [rfReplaceAll]) + '''';
  Result := '=' + n + '!' + o.Address_(True, True);
end;

{ RefersTo:= a range, or text such as "=Sheet1!$A$1:$B$4" }
procedure NameTarget(h: TExcelHost; const v: TVal; out sh: TSheet; out g: TRange);
var
  o: TRangeObj;
  s: string;
begin
  if (v.K = vtObj) and (v.O is TRangeObj) then o := TRangeObj(v.O)
  else
  begin
    s := Trim(ToStr(v));
    if Copy(s, 1, 1) = '=' then Delete(s, 1, 1);
    o := TRangeObj(h.RangeFromText(h.Active, s));
  end;
  if Length(o.Areas) <> 1 then VbaFail(1004, 'A name here stands for one block of cells');
  sh := o.Sheet;
  g := o.First;
end;

constructor TNamesObj.CreateNames(h: TExcelHost);
begin
  inherited Create(h.Pool);
  Host := h;
end;

function TNamesObj.TypeName: string;
begin
  Result := 'Names';
end;

function TNamesObj.Items(out list: TVals): Boolean;
var
  all: TStringList;
  i, j: Integer;
begin
  all := TStringList.Create;
  try
    for i := 0 to Host.Book.Count - 1 do
    begin
      Host.Book[i].NameList(all);
      for j := 0 to all.Count - 1 do
      begin
        SetLength(list, Length(list) + 1);
        list[High(list)] := VObj(TNameObj.CreateName(Host, all[j]));
      end;
    end;
  finally
    all.Free;
  end;
  Result := True;
end;

function TNamesObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  list: TVals;
  k, ref: TVal;
  s: string;
  sh: TSheet;
  g: TRange;
  i: Integer;
begin
  Result := True;
  v := VEmpty;
  case name of
    'count':
      begin
        list := nil;
        Items(list);
        v := VNum(Length(list));
      end;
    '', 'item':
      begin
        k := Arg(args, 0, 'index');
        if (k.K = vtStr) then
        begin
          if not NameRange(Host, k.S, sh, g) then VbaFail(1004, 'There is no name "' + k.S + '"');
          v := VObj(TNameObj.CreateName(Host, k.S));
        end
        else
        begin
          list := nil;
          Items(list);
          i := ToLong(k);
          if (i < 1) or (i > Length(list)) then VbaFail(9, 'There is no such name');
          v := list[i - 1];
        end;
      end;
    'add':
      begin
        s := ToStr(Arg(args, 0, 'name'));
        ref := Arg(args, 1, 'refersto');
        if ref.K = vtMissing then VbaFail(449, 'Names.Add needs RefersTo');
        NameTarget(Host, ref, sh, g);
        SetRangeName(Host, s, sh, g);
        v := VObj(TNameObj.CreateName(Host, s));
      end;
  else
    Result := False;
  end;
end;

constructor TNameObj.CreateName(h: TExcelHost; const name_: string);
begin
  inherited Create(h.Pool);
  Host := h;
  Name := name_;
end;

function TNameObj.TypeName: string;
begin
  Result := 'Name';
end;

function TNameObj.Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  sh: TSheet;
  g: TRange;
begin
  Result := True;
  v := VEmpty;
  if not NameRange(Host, Name, sh, g) then VbaFail(1004, 'There is no name "' + Name + '"');
  case name_ of
    'name': v := VStr(Name);
    'refersto', 'value', '': v := VStr(NameRef(Host, sh, g));
    'referstorange': v := VObj(TRangeObj.CreateAreas(Host, sh, [g], rsCells));
    'delete':
      begin
        sh.DeleteName(Name);
        sh.MarkChanged;
        Host.Wrote;
      end;
    'visible': v := VBool(True);
  else
    Result := False;
  end;
end;

function TNameObj.Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  sh, to_: TSheet;
  g, t: TRange;
begin
  Result := True;
  if not NameRange(Host, Name, sh, g) then VbaFail(1004, 'There is no name "' + Name + '"');
  case name_ of
    'refersto', 'value':
      begin
        NameTarget(Host, v, to_, t);
        SetRangeName(Host, Name, to_, t);
      end;
    'name':
      begin
        SetRangeName(Host, ToStr(v), sh, g);
        if not SameText(ToStr(v), Name) then sh.DeleteName(Name);
        Name := ToStr(v);
      end;
    'visible', 'comment':;
  else
    Result := False;
  end;
end;

{ ---------------------------------------------------------------- page setup }

constructor TPageSetupObj.CreateSetup(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TPageSetupObj.TypeName: string;
begin
  Result := 'PageSetup';
end;

{ the sheet's page setup, or what Excel starts from }
function TPageSetupObj.PageNow: TPageSetup;
begin
  Result := Sheet.Layout.Page;
  if not Result.Present then Result := ExcelPageSetup;
end;

{ 'leftheader' and the like: one part of the header or footer }
function TPageSetupObj.Part(const name: string): string;
var
  l, c, r: string;
begin
  if Pos('header', name) > 0 then HeaderParts(PageNow.Header, l, c, r) else HeaderParts(PageNow.Footer, l, c, r);
  if Pos('left', name) = 1 then Result := l else if Pos('right', name) = 1 then Result := r else Result := c;
end;

function TPageSetupObj.PutPage(const name: string; const v: TVal): Boolean;
var
  p: TPageSetup;
  l, c, r, text: string;
begin
  Result := True;
  p := PageNow;
  case name of
    'orientation': p.Landscape := ToNum(v) = 2;
    'papersize': p.Paper := Round(ToNum(v));
    { Zoom = False is what hands the scale to FitToPagesWide and FitToPagesTall }
    'zoom':
      if v.K = vtBool then p.Fit := ToNum(v) = 0
      else begin p.Fit := False; p.Scale := Round(ToNum(v)); end;
    'fittopageswide': if v.K = vtBool then p.FitWide := 0 else p.FitWide := Round(ToNum(v));
    'fittopagestall': if v.K = vtBool then p.FitTall := 0 else p.FitTall := Round(ToNum(v));
    'leftmargin': p.Left := ToNum(v) / 72;
    'rightmargin': p.Right := ToNum(v) / 72;
    'topmargin': p.Top := ToNum(v) / 72;
    'bottommargin': p.Bottom := ToNum(v) / 72;
    'headermargin': p.HeadAt := ToNum(v) / 72;
    'footermargin': p.FootAt := ToNum(v) / 72;
    'centerhorizontally': p.CentreH := ToNum(v) <> 0;
    'centervertically': p.CentreV := ToNum(v) <> 0;
    'printgridlines': p.Gridlines := ToNum(v) <> 0;
    'leftheader', 'centerheader', 'rightheader', 'leftfooter', 'centerfooter', 'rightfooter':
      begin
        text := ToStr(v);
        if Pos('header', name) > 0 then HeaderParts(p.Header, l, c, r) else HeaderParts(p.Footer, l, c, r);
        if Pos('left', name) = 1 then l := text else if Pos('right', name) = 1 then r := text else c := text;
        if Pos('header', name) > 0 then p.Header := JoinHeader(l, c, r) else p.Footer := JoinHeader(l, c, r);
      end;
  else
    exit(False);
  end;
  Sheet.Layout.Page := p;
  Sheet.MarkChanged;
end;

function TPageSetupObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  lay: TSheetLayout;
  i: Integer;
  s: string;
  o: TRangeObj;
begin
  Result := True;
  lay := Sheet.Layout;
  v := VStr('');
  case name of
    'printarea':
      begin
        s := '';
        for i := 0 to High(lay.PrintAreas) do
        begin
          o := TRangeObj.CreateAreas(Host, Sheet, [NormRange(lay.PrintAreas[i].R1, lay.PrintAreas[i].C1,
            lay.PrintAreas[i].R2, lay.PrintAreas[i].C2)], rsCells);
          if i > 0 then s := s + ',';
          s := s + o.Address_(True, True);
        end;
        v := VStr(s);
      end;
    'printtitlerows':
      if lay.TitleRow1 > 0 then v := VStr('$' + IntToStr(lay.TitleRow1) + ':$' + IntToStr(lay.TitleRow2));
    'printtitlecolumns':
      if lay.TitleCol1 > 0 then v := VStr('$' + ColName(lay.TitleCol1) + ':$' + ColName(lay.TitleCol2));
    'orientation': if lay.Page.Present and lay.Page.Landscape then v := VNum(2) else v := VNum(1);
    'zoom': if lay.Page.Present and lay.Page.Fit then v := VBool(False)
            else if lay.Page.Present then v := VNum(lay.Page.Scale) else v := VNum(100);
    'leftmargin': v := VNum(PageNow.Left * 72);
    'rightmargin': v := VNum(PageNow.Right * 72);
    'topmargin': v := VNum(PageNow.Top * 72);
    'bottommargin': v := VNum(PageNow.Bottom * 72);
    'headermargin': v := VNum(PageNow.HeadAt * 72);
    'footermargin': v := VNum(PageNow.FootAt * 72);
    'leftheader', 'centerheader', 'rightheader', 'leftfooter', 'centerfooter', 'rightfooter': v := VStr(Part(name));
  else
    Result := False;
  end;
end;

function TPageSetupObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  lay: TSheetLayout;
  i: Integer;
  s: string;
  o: TRangeObj;
  g: TRange;
  made: array of TMerge;
begin
  Result := True;
  lay := Sheet.Layout;
  if (name = 'printarea') or (name = 'printtitlerows') or (name = 'printtitlecolumns') then
  begin
    if v.K = vtBool then s := '' else s := Trim(ToStr(v));
    o := nil;
    if s <> '' then o := TRangeObj(Host.RangeFromText(Sheet, s));
    if (o <> nil) and (o.Sheet <> Sheet) then VbaFail(1004, 'The range is on another sheet');
    if name = 'printarea' then
    begin
      made := nil;
      if o <> nil then
      begin
        SetLength(made, Length(o.Areas));
        for i := 0 to High(o.Areas) do
        begin
          made[i].R1 := o.Areas[i].R1; made[i].C1 := o.Areas[i].C1;
          made[i].R2 := o.Areas[i].R2; made[i].C2 := o.Areas[i].C2;
        end;
      end;
      lay.PrintAreas := made;
    end
    else
    begin
      g := NormRange(0, 0, 0, 0);
      if o <> nil then g := o.First;
      if name = 'printtitlerows' then
      begin
        if o = nil then begin lay.TitleRow1 := 0; lay.TitleRow2 := 0; end
        else begin lay.TitleRow1 := g.R1; lay.TitleRow2 := g.R2; end;
      end
      else
        if o = nil then begin lay.TitleCol1 := 0; lay.TitleCol2 := 0; end
        else begin lay.TitleCol1 := g.C1; lay.TitleCol2 := g.C2; end;
    end;
    Sheet.MarkChanged;
  end
  else if not PutPage(name, v) then
    Host.Note('PageSetup.' + name);
end;

{ ---------------------------------------------------------------- rules over a range }

{ what is left of a when b is taken out: up to four blocks }
function Without(const a, b: TRange): TAreas;

  procedure Add(r1, c1, r2, c2: Integer);
  begin
    if (r1 > r2) or (c1 > c2) then exit;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := NormRange(r1, c1, r2, c2);
  end;

begin
  Result := nil;
  if (b.R1 > a.R2) or (b.R2 < a.R1) or (b.C1 > a.C2) or (b.C2 < a.C1) then
  begin
    Add(a.R1, a.C1, a.R2, a.C2);
    exit;
  end;
  Add(a.R1, a.C1, b.R1 - 1, a.C2);
  Add(b.R2 + 1, a.C1, a.R2, a.C2);
  Add(Max(a.R1, b.R1), a.C1, Min(a.R2, b.R2), b.C1 - 1);
  Add(Max(a.R1, b.R1), b.C2 + 1, Min(a.R2, b.R2), a.C2);
end;

procedure DeleteConds(sh: TSheet; const g: TRange);
var
  i, k: Integer;
  q: TCondRule;
  rest: TAreas;
  keep: array of TCondRule;
begin
  keep := nil;
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    rest := Without(NormRange(q.R1, q.C1, q.R2, q.C2), g);
    for k := 0 to High(rest) do
    begin
      SetLength(keep, Length(keep) + 1);
      keep[High(keep)] := q;
      with keep[High(keep)] do
      begin
        { a formula is written for the first cell of its block }
        if (q.Op = 13) and (q.V1 <> '') then V1 := CondFormulaAt(q, rest[k].R1, rest[k].C1);
        R1 := rest[k].R1; C1 := rest[k].C1; R2 := rest[k].R2; C2 := rest[k].C2;
      end;
    end;
  end;
  sh.Layout.ClearConds;
  for i := 0 to High(keep) do sh.Layout.AddCond(keep[i]);
  sh.MarkChanged;
end;

procedure DeleteVals(sh: TSheet; const g: TRange);
var
  i, k: Integer;
  q: TValRule;
  rest: TAreas;
  keep: array of TValRule;
begin
  keep := nil;
  for i := 0 to sh.Layout.ValCount - 1 do
  begin
    q := sh.Layout.Val(i);
    rest := Without(NormRange(q.R1, q.C1, q.R2, q.C2), g);
    for k := 0 to High(rest) do
    begin
      SetLength(keep, Length(keep) + 1);
      keep[High(keep)] := q;
      with keep[High(keep)] do
      begin
        if Copy(q.V1, 1, 1) = '=' then V1 := OffsetFormula(q.V1, rest[k].R1 - q.R1, rest[k].C1 - q.C1);
        if Copy(q.V2, 1, 1) = '=' then V2 := OffsetFormula(q.V2, rest[k].R1 - q.R1, rest[k].C1 - q.C1);
        R1 := rest[k].R1; C1 := rest[k].C1; R2 := rest[k].R2; C2 := rest[k].C2;
      end;
    end;
  end;
  while sh.Layout.ValCount > 0 do sh.Layout.DeleteVal(sh.Layout.ValCount - 1);
  for i := 0 to High(keep) do sh.Layout.AddVal(keep[i]);
  sh.MarkChanged;
end;

{ a limit as a rule keeps it: 100, text, or =formula }
function RuleText(const v: TVal): string;
var
  o: TRangeObj;
begin
  if v.K = vtMissing then exit('');
  if (v.K = vtObj) and (v.O is TRangeObj) then
  begin
    o := TRangeObj(v.O);
    exit('=' + o.Address_(True, True));
  end;
  Result := ToStr(v);
end;

constructor TCondsObj.CreateConds(r: TRangeObj);
begin
  inherited Create(r.Host.Pool);
  Range := r;
end;

function TCondsObj.TypeName: string;
begin
  Result := 'FormatConditions';
end;

function TCondsObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
const
  CellOps: array[1..8] of Integer = (10, 11, 0, 1, 4, 5, 6, 7);
  Signs: array[1..8] of string = ('', '', '=', '<>', '>', '<', '>=', '<=');
var
  q: TCondRule;
  a: TRange;
  kind, op, i, n: Integer;
  f1, f2, first: string;
  sh: TSheet;
  list: array of Integer;

  { "=""abc""" and "=100" are the values abc and 100; '' when it is a formula }
  function Plain_(const f: string; out value: string): Boolean;
  var
    s: string;
    d: Double;
    fs: TFormatSettings;
  begin
    s := f;
    value := s;
    if Copy(s, 1, 1) <> '=' then exit(True);
    Delete(s, 1, 1);
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    if (Length(s) >= 2) and (s[1] = '"') and (s[Length(s)] = '"') then value := StringReplace(Copy(s, 2, Length(s) - 2), '""', '"', [rfReplaceAll])
    else if TryStrToFloat(s, d, fs) then value := s
    else exit(False);
    Result := True;
  end;

begin
  Result := True;
  v := VEmpty;
  sh := Range.Sheet;
  Range.Host.CheckSheet(sh);
  a := Range.First;
  case name of
    'delete':
      for i := 0 to High(Range.Areas) do DeleteConds(sh, Range.Areas[i]);
    'count', '', 'item':
      begin
        list := nil;
        for i := 0 to sh.Layout.CondCount - 1 do
        begin
          q := sh.Layout.Cond(i);
          if (q.R1 <= a.R2) and (q.R2 >= a.R1) and (q.C1 <= a.C2) and (q.C2 >= a.C1) then
          begin
            SetLength(list, Length(list) + 1);
            list[High(list)] := i;
          end;
        end;
        if name = 'count' then v := VNum(Length(list))
        else
        begin
          n := ToLong(Arg(args, 0, 'index'));
          if (n < 1) or (n > Length(list)) then VbaFail(9, 'There is no such format condition');
          v := VObj(TCondObj.CreateCond(Range.Host, sh, list[n - 1]));
        end;
      end;
    'add':
      begin
        q := Default(TCondRule);
        q.FontColor := -1;
        q.BackColor := -1;
        q.Mid := -1;
        q.R1 := a.R1; q.C1 := a.C1; q.R2 := a.R2; q.C2 := a.C2;
        kind := ToLong(Arg(args, 0, 'type'));
        f1 := RuleText(Arg(args, 2, 'formula1'));
        f2 := RuleText(Arg(args, 3, 'formula2'));
        case kind of
          1:
            begin
              op := ToLong(Arg(args, 1, 'operator'));
              if (op < 1) or (op > 8) then VbaFail(1004, 'FormatConditions.Add: unknown operator');
              q.Op := CellOps[op];
              if Plain_(f1, q.V1) and ((op > 2) or Plain_(f2, q.V2)) then
              else
              begin
                { compared with a cell or a calculation: said as a formula about the first cell }
                first := ColName(a.C1) + IntToStr(a.R1);
                if Copy(f1, 1, 1) = '=' then Delete(f1, 1, 1);
                if Copy(f2, 1, 1) = '=' then Delete(f2, 1, 1);
                q.Op := 13;
                q.V2 := '';
                if op = 1 then q.V1 := '=AND(' + first + '>=(' + f1 + ');' + first + '<=(' + f2 + '))'
                else if op = 2 then q.V1 := '=OR(' + first + '<(' + f1 + ');' + first + '>(' + f2 + '))'
                else q.V1 := '=' + first + Signs[op] + '(' + f1 + ')';
              end;
            end;
          2:
            begin
              q.Op := 13;
              if Copy(f1, 1, 1) <> '=' then f1 := '=' + f1;
              q.V1 := f1;
            end;
          10: q.Op := 8;
          13: q.Op := 9;
        else
          VbaFail(1004, 'FormatConditions.Add: that kind of condition is not supported');
        end;
        sh.Layout.AddCond(q);
        sh.MarkChanged;
        v := VObj(TCondObj.CreateCond(Range.Host, sh, sh.Layout.CondCount - 1));
      end;
    'adddatabar', 'addcolorscale', 'addiconsetcondition':
      begin
        q := Default(TCondRule);
        q.FontColor := -1;
        q.BackColor := -1;
        q.Mid := -1;
        q.R1 := a.R1; q.C1 := a.C1; q.R2 := a.R2; q.C2 := a.C2;
        if name = 'adddatabar' then
        begin
          q.Op := coBar;
          q.Low := $638EC6;
        end
        else if name = 'addcolorscale' then
        begin
          q.Op := coScale;
          q.Low := $F8696B;
          q.High := $63BE7B;
          if ToLong(Arg(args, 0, 'colorscaletype')) = 3 then q.Mid := $FFEB84;
        end
        else q.Op := coIcons;
        sh.Layout.AddCond(q);
        sh.MarkChanged;
        v := VObj(TCondObj.CreateCond(Range.Host, sh, sh.Layout.CondCount - 1));
      end;
  else
    Result := False;
  end;
end;

constructor TCondObj.CreateCond(h: TExcelHost; sh: TSheet; index_: Integer);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Index := index_;
end;

function TCondObj.TypeName: string;
begin
  Result := 'FormatCondition';
end;

function TCondObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  Result := True;
  v := VEmpty;
  if Index >= Sheet.Layout.CondCount then VbaFail(1004, 'That format condition has been deleted');
  case name of
    'font', 'interior': v := VObj(TCondLookObj.CreatePart(Self, name));
    'delete':
      begin
        Sheet.Layout.DeleteCond(Index);
        Sheet.MarkChanged;
      end;
    'setfirstpriority':;
    'stopiftrue': v := VBool(False);
  else
    Result := False;
  end;
end;

function TCondObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := name = 'stopiftrue';
end;

constructor TCondLookObj.CreatePart(c: TCondObj; const part_: string);
begin
  inherited Create(c.Host.Pool);
  Cond := c;
  Part := part_;
end;

function TCondLookObj.TypeName: string;
begin
  Result := Part;
end;

function TCondLookObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  v := VEmpty;
  Result := False;
end;

function TCondLookObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  q: TCondRule;
  colour: Integer;
begin
  Result := True;
  if Cond.Index >= Cond.Sheet.Layout.CondCount then VbaFail(1004, 'That format condition has been deleted');
  q := Cond.Sheet.Layout.Cond(Cond.Index);
  case name of
    'color', 'colorindex':
      begin
        if name = 'color' then colour := SwapColor(ToLong(v)) else colour := PaletteColor(ToLong(v));
        if Part = 'font' then q.FontColor := colour else q.BackColor := colour;
      end;
    'bold': q.Bold := ToBool(v);
    'italic': q.Italic := ToBool(v);
    'underline': q.Underline := not (v.K in [vtBool, vtNum]) or ((ToLong(v) <> 0) and (ToLong(v) <> xlNone));
    'strikethrough': q.Strike := ToBool(v);
    'tintandshade', 'patterncolorindex', 'pattern', 'themecolor':
      begin
        if name = 'themecolor' then Cond.Host.Note('theme colours');
        exit;
      end;
  else
    exit(False);
  end;
  Cond.Sheet.Layout.SetCond(Cond.Index, q);
  Cond.Sheet.MarkChanged;
end;

constructor TValidationObj.CreateValidation(r: TRangeObj);
begin
  inherited Create(r.Host.Pool);
  Range := r;
end;

function TValidationObj.TypeName: string;
begin
  Result := 'Validation';
end;

function TValidationObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
const
  Kinds: array[0..7] of Integer = (5, 0, 1, 2, 4, 6, 3, 7);        { xlValidate... to ours }
var
  q: TValRule;
  a: TRange;
  i, t: Integer;
  sh: TSheet;
begin
  Result := True;
  v := VEmpty;
  sh := Range.Sheet;
  Range.Host.CheckSheet(sh);
  case name of
    'delete':
      for i := 0 to High(Range.Areas) do DeleteVals(sh, Range.Areas[i]);
    'add', 'modify':
      begin
        a := Range.First;
        i := sh.Layout.ValAt(a.R1, a.C1);
        if (name = 'add') and (i >= 0) then VbaFail(1004, 'The cell already has validation: use .Validation.Delete first');
        if (name = 'modify') and (i < 0) then VbaFail(1004, 'The cell has no validation');
        if name = 'modify' then q := sh.Layout.Val(i)
        else
        begin
          q := Default(TValRule);
          q.AllowBlank := True;
          q.R1 := a.R1; q.C1 := a.C1; q.R2 := a.R2; q.C2 := a.C2;
        end;
        if Has(args, 0, 'type') then
        begin
          t := ToLong(Arg(args, 0, 'type'));
          if (t < 0) or (t > 7) then VbaFail(1004, 'Validation: unknown type');
          q.Kind := Kinds[t];
        end
        else if name = 'add' then VbaFail(449, 'Validation.Add needs a type');
        if Has(args, 1, 'alertstyle') then q.Style := Max(0, Min(2, ToLong(Arg(args, 1, 'alertstyle')) - 1));
        if Has(args, 2, 'operator') then q.Op := Max(0, Min(7, ToLong(Arg(args, 2, 'operator')) - 1));
        if Has(args, 3, 'formula1') then q.V1 := RuleText(Arg(args, 3, 'formula1'));
        if Has(args, 4, 'formula2') then q.V2 := RuleText(Arg(args, 4, 'formula2'));
        if name = 'modify' then sh.Layout.SetVal(i, q) else sh.Layout.AddVal(q);
        sh.MarkChanged;
      end;
  else
    Result := False;
  end;
end;

function TValidationObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  i: Integer;
  q: TValRule;
  sh: TSheet;
begin
  Result := True;
  sh := Range.Sheet;
  Range.Host.CheckSheet(sh);
  i := sh.Layout.ValAt(Range.First.R1, Range.First.C1);
  if i < 0 then VbaFail(1004, 'The cell has no validation');
  q := sh.Layout.Val(i);
  case name of
    'ignoreblank': q.AllowBlank := ToBool(v);
    'errortitle': q.Title := ToStr(v);
    'errormessage': q.Msg := ToStr(v);
    'inputtitle': q.InTitle := ToStr(v);
    'inputmessage': q.InMsg := ToStr(v);
    'incelldropdown', 'showinput', 'showerror', 'imemode': exit;
  else
    exit(False);
  end;
  sh.Layout.SetVal(i, q);
  sh.MarkChanged;
end;
