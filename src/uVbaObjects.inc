{ Tables, charts, pivot tables, links, protection, tab colours and groups for macros (included by uVbaExcel) }

type
  TTabObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreateTab(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TOutlineObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreateOutline(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  { the links of a sheet, or of a range }
  TLinksObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    Within: TRange;
    constructor CreateLinks(h: TExcelHost; sh: TSheet; const g: TRange);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  { ListObjects of a sheet }
  TTablesObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreateTables(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

  TTableObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    Name: string;
    constructor CreateTable(h: TExcelHost; sh: TSheet; const name_: string);
    function Index: Integer;
    function Block(r1, c1, r2, c2: Integer): TVal;
    function TypeName: string; override;
    function Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  { one row or column of a table, or (At 0) all of them }
  TTablePartObj = class(TVbaObject)
    Table: TTableObj;
    Rows: Boolean;
    At: Integer;
    constructor CreatePart(t: TTableObj; rows_: Boolean; at_: Integer);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

  { ChartObjects and Shapes of a sheet (only charts are shapes here) }
  TChartsObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreateCharts(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

  TChartPart = (cpFrame, cpChart, cpTitle, cpLegend, cpAxis, cpAxisTitle, cpSeriesList, cpSeries);
  TChartObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    Name: string;                 { of the chart on the sheet }
    Part: TChartPart;
    Which: Integer;               { the axis (1 across, 2 up) or the series }
    constructor CreateChart(h: TExcelHost; sh: TSheet; const name_: string; part_: TChartPart; which_: Integer = 0);
    function Index: Integer;
    function Def: TChartDef;
    procedure Store(const d: TChartDef);
    function Sub_(part_: TChartPart; which_: Integer = 0): TVal;
    function TypeName: string; override;
    function Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
    function TakesObject(const name_: string): Boolean; override;
  end;

  TPivotCacheObj = class(TVbaObject)
    Host: TExcelHost;
    Source: TSheet;
    Area: TRange;
    constructor CreateCache(h: TExcelHost; sh: TSheet; const g: TRange);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  { PivotCaches of the workbook (Sheet nil) or PivotTables of a sheet }
  TPivotsObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreatePivots(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

  TPivotObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    Name: string;
    constructor CreatePivot(h: TExcelHost; sh: TSheet; const name_: string);
    function Index: Integer;
    function Def: TPivotDef;
    procedure Store(const d: TPivotDef; grow: Boolean = False);
    function FieldName(const v: TVal): string;
    function TypeName: string; override;
    function Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TPivotFieldObj = class(TVbaObject)
    Pivot: TPivotObj;
    Field: string;                { the heading in the data }
    AsValue: Integer;             { which value it was asked for as, -1: none }
    Item: string;                 { this object stands for one item of the field }
    IsItem: Boolean;
    constructor CreateField(p: TPivotObj; const field_: string; value_: Integer);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

{ ---------------------------------------------------------------- shared }

function RangeArg(const v: TVal; out o: TRangeObj): Boolean;
begin
  Result := (v.K = vtObj) and (v.O is TRangeObj);
  if Result then o := TRangeObj(v.O) else o := nil;
end;

{ 'Sheet1!R1C1:R10C3' as macro recorders write it, turned into the usual way }
function FromSheetR1C1(const s: string): string;
var
  p, i: Integer;
  front, rest: string;
  parts: TStringArray;

  function One(const x: string; out a: string): Boolean;
  var
    k, r, c: Integer;
  begin
    Result := False;
    if (Length(x) < 4) or (UpCase(x[1]) <> 'R') then exit;
    k := Pos('C', UpperCase(x));
    if k < 3 then exit;
    r := StrToIntDef(Copy(x, 2, k - 2), 0);
    c := StrToIntDef(Copy(x, k + 1, MaxInt), 0);
    if (r < 1) or (c < 1) then exit;
    a := ColLetter(c) + IntToStr(r);
    Result := True;
  end;

var
  a, b: string;
begin
  Result := s;
  p := LastDelimiter('!', s);
  front := Copy(s, 1, p);
  rest := Copy(s, p + 1, MaxInt);
  parts := rest.Split([':']);
  if (Length(parts) < 1) or (Length(parts) > 2) or not One(parts[0], a) then exit;
  if Length(parts) = 2 then
  begin
    if not One(parts[1], b) then exit;
    a := a + ':' + b;
  end;
  Result := front + a;
end;

{ a range, or the text of one (a table's name too) }
function SourceRange(h: TExcelHost; const v: TVal; const what: string): TRangeObj;
var
  sh: TSheet;
  k: Integer;
begin
  if RangeArg(v, Result) then exit;
  if v.K <> vtStr then VbaFail(1004, what + ': a range is needed');
  if h.Book.FindTable(v.S, sh, k) then
    with sh.Layout.Tables[k] do
      exit(TRangeObj.CreateBlock(h, sh, R1, C1, R2 - Ord(Totals), C2));
  Result := TRangeObj(h.RangeFromText(h.Active, FromSheetR1C1(v.S)));
end;

{ ---------------------------------------------------------------- tab, outline, protection }

constructor TTabObj.CreateTab(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TTabObj.TypeName: string;
begin
  Result := 'Tab';
end;

function TTabObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  Result := True;
  Host.CheckSheet(Sheet);
  case name of
    'color':
      if Sheet.Layout.TabColor < 0 then v := VBool(False) else v := VNum(SwapColor(Sheet.Layout.TabColor));
    'colorindex':
      if Sheet.Layout.TabColor < 0 then v := VNum(xlNone) else v := VNum(SwapColor(Sheet.Layout.TabColor));
  else
    Result := False;
  end;
end;

function TTabObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  i, colour: Integer;
begin
  Result := True;
  Host.CheckSheet(Sheet);
  case name of
    'color':
      if (v.K = vtBool) and (v.N = 0) then colour := -1 else colour := SwapColor(ToLong(v));
    'colorindex':
      begin
        i := ToLong(v);
        if (i = xlNone) or (i = xlAutomatic) then colour := -1 else colour := PaletteColor(i);
      end;
    'tintandshade', 'themecolor': exit;
  else
    exit(False);
  end;
  Sheet.Layout.TabColor := colour;
  Sheet.Layout.TabColorXml := '';
  Sheet.MarkChanged;
end;

constructor TOutlineObj.CreateOutline(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TOutlineObj.TypeName: string;
begin
  Result := 'Outline';
end;

function TOutlineObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;

  procedure Show(isRow: Boolean; depth: Integer);
  var
    lines: TIntArray;
    i: Integer;
    hide: Boolean;
  begin
    if depth < 1 then exit;
    lines := Sheet.Layout.Grouped(isRow);
    for i := 0 to High(lines) do
    begin
      hide := Sheet.Layout.GroupLevel(isRow, lines[i]) >= depth;
      if isRow then Sheet.Layout.SetRowHidden(lines[i], hide) else Sheet.Layout.SetColHidden(lines[i], hide);
    end;
  end;

begin
  Result := name = 'showlevels';
  v := VEmpty;
  if not Result then exit;
  Host.CheckSheet(Sheet);
  if Has(args, 0, 'rowlevels') then Show(True, ToLong(Arg(args, 0, 'rowlevels')));
  if Has(args, 1, 'columnlevels') then Show(False, ToLong(Arg(args, 1, 'columnlevels')));
  Sheet.MarkChanged;
end;

function TOutlineObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := True;
  case name of
    'summaryrow': Sheet.Layout.SummaryAbove := ToLong(v) = 0;
    'summarycolumn': Sheet.Layout.SummaryLeft := ToLong(v) = -4131;
    'automaticstyles': ;
  else
    Result := False;
  end;
end;

{ Group and Ungroup: whole rows or columns }
procedure GroupRange(r: TRangeObj; by: Integer);
var
  a: TRange;
  i, n, level: Integer;
  isRow: Boolean;
begin
  for n := 0 to High(r.Areas) do
  begin
    a := r.Areas[n];
    if (r.Shape = rsRows) or ((r.Shape = rsCells) and (a.C1 = 1) and (a.C2 >= MaxCol)) then isRow := True
    else if (r.Shape = rsCols) or ((a.R1 = 1) and (a.R2 >= MaxRow)) then isRow := False
    else
    begin
      VbaFail(1004, 'Group and Ungroup need whole rows or columns: use Rows or EntireRow');
      exit;
    end;
    if isRow and (a.R2 - a.R1 > MaxCells) or not isRow and (a.C2 - a.C1 > MaxCells) then VbaFail(7, 'Too many to group');
    if isRow then
      for i := a.R1 to a.R2 do
      begin
        level := r.Sheet.Layout.GroupLevel(True, i) + by;
        r.Sheet.Layout.SetGroupLevel(True, i, Max(0, Min(7, level)));
      end
    else
      for i := a.C1 to a.C2 do
      begin
        level := r.Sheet.Layout.GroupLevel(False, i) + by;
        r.Sheet.Layout.SetGroupLevel(False, i, Max(0, Min(7, level)));
      end;
  end;
  r.Sheet.MarkChanged;
end;

{ ---------------------------------------------------------------- links }

constructor TLinksObj.CreateLinks(h: TExcelHost; sh: TSheet; const g: TRange);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Within := g;
end;

function TLinksObj.TypeName: string;
begin
  Result := 'Hyperlinks';
end;

function TLinksObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  item: TKeptItem;
  o: TRangeObj;
  address, sub_, words: string;
  i, n: Integer;
  cell: TCell;
  st: TCellStyle;

  function Inside(const k: TKeptItem): Boolean;
  begin
    Result := k.IsLink and (k.R1 <= Within.R2) and (k.R2 >= Within.R1) and (k.C1 <= Within.C2) and (k.C2 >= Within.C1);
  end;

begin
  Result := True;
  v := VEmpty;
  Host.CheckSheet(Sheet);
  case name of
    'count':
      begin
        n := 0;
        for i := 0 to High(Sheet.Layout.Kept) do
          if Inside(Sheet.Layout.Kept[i]) then Inc(n);
        v := VNum(n);
      end;
    'delete':
      begin
        n := 0;
        for i := 0 to High(Sheet.Layout.Kept) do
          if not Inside(Sheet.Layout.Kept[i]) then
          begin
            Sheet.Layout.Kept[n] := Sheet.Layout.Kept[i];
            Inc(n);
          end;
        SetLength(Sheet.Layout.Kept, n);
        Sheet.MarkChanged;
      end;
    'add':
      begin
        if not RangeArg(Arg(args, 0, 'anchor'), o) then VbaFail(1004, 'Hyperlinks.Add needs a cell as its Anchor');
        address := '';
        sub_ := '';
        if Has(args, 1, 'address') then address := Trim(ToStr(Arg(args, 1, 'address')));
        if Has(args, 2, 'subaddress') then sub_ := Trim(ToStr(Arg(args, 2, 'subaddress')));
        if (address = '') and (sub_ = '') then VbaFail(1004, 'Hyperlinks.Add needs an Address or a SubAddress');
        item := Default(TKeptItem);
        item.IsLink := True;
        item.R1 := o.First.R1;
        item.C1 := o.First.C1;
        item.R2 := o.First.R2;
        item.C2 := o.First.C2;
        item.Target := address;
        if sub_ <> '' then item.Location := SheetsToNumbers(Host.Book, sub_);
        if Has(args, 3, 'screentip') then item.Tip := ToStr(Arg(args, 3, 'screentip'));
        { one link to a cell: the new one takes the place of an old one there }
        n := 0;
        for i := 0 to High(o.Sheet.Layout.Kept) do
          with o.Sheet.Layout.Kept[i] do
            if not (IsLink and (R1 = item.R1) and (C1 = item.C1)) then
            begin
              o.Sheet.Layout.Kept[n] := o.Sheet.Layout.Kept[i];
              Inc(n);
            end;
        SetLength(o.Sheet.Layout.Kept, n + 1);
        o.Sheet.Layout.Kept[n] := item;
        cell := o.Sheet.Find(item.R1, item.C1);
        words := '';
        if Has(args, 4, 'texttodisplay') then words := ToStr(Arg(args, 4, 'texttodisplay'))
        else if (cell = nil) or (cell.Raw = '') then
          if address <> '' then words := address else words := sub_;
        if words <> '' then o.WriteAt(item.R1, item.C1, VStr(words));
        st := o.Sheet.Layout.StyleOf(item.R1, item.C1);
        if st.FontColor < 0 then st.FontColor := $0563C1;
        st.Underline := True;
        o.Sheet.Layout.SetStyle(item.R1, item.C1, st);
        o.Sheet.MarkChanged;
      end;
  else
    Result := False;
  end;
end;

{ ---------------------------------------------------------------- tables }

constructor TTablesObj.CreateTables(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TTablesObj.TypeName: string;
begin
  Result := 'ListObjects';
end;

function TTablesObj.Items(out list: TVals): Boolean;
var
  i: Integer;
begin
  Host.CheckSheet(Sheet);
  SetLength(list, Length(Sheet.Layout.Tables));
  for i := 0 to High(list) do list[i] := VObj(TTableObj.CreateTable(Host, Sheet, Sheet.Layout.Tables[i].Name));
  Result := True;
end;

function TTablesObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  x: TVal;
  i, n, k: Integer;
  o: TRangeObj;
  g: TRange;
  header: Boolean;
  called, why: string;
  sh: TSheet;
begin
  Result := True;
  v := VEmpty;
  Host.CheckSheet(Sheet);
  case name of
    'count': v := VNum(Length(Sheet.Layout.Tables));
    '', 'item':
      begin
        x := Arg(args, 0, 'index');
        if x.K = vtStr then
        begin
          for i := 0 to High(Sheet.Layout.Tables) do
            if SameText(Sheet.Layout.Tables[i].Name, x.S) then
            begin
              v := VObj(TTableObj.CreateTable(Host, Sheet, Sheet.Layout.Tables[i].Name));
              exit;
            end;
          VbaFail(9, 'There is no table "' + x.S + '" on this sheet');
        end;
        i := ToLong(x) - 1;
        if (i < 0) or (i > High(Sheet.Layout.Tables)) then VbaFail(9, 'Subscript out of range');
        v := VObj(TTableObj.CreateTable(Host, Sheet, Sheet.Layout.Tables[i].Name));
      end;
    'add':
      begin
        if Has(args, 0, 'sourcetype') and (ToLong(Arg(args, 0, 'sourcetype')) <> 1) then
          VbaFail(1004, 'ListObjects.Add: only a range of cells can be made a table (xlSrcRange)');
        if Has(args, 1, 'source') then o := SourceRange(Host, Arg(args, 1, 'source'), 'ListObjects.Add')
        else o := TRangeObj.CreateAreas(Host, Sheet, Host.Selection(Sheet).Areas, rsCells);
        g := o.First;
        if (g.R1 = g.R2) and (g.C1 = g.C2) then g := o.CurrentRegion.First
        else g := o.Clipped(g, False);
        { xlYes 1, xlNo 2, xlGuess 0: text all along the first row counts as headings }
        n := 0;
        if Has(args, 3, 'xllistobjecthasheaders') then n := ToLong(Arg(args, 3, 'xllistobjecthasheaders'));
        header := n = 1;
        if n = 0 then
        begin
          header := g.R2 > g.R1;
          for i := g.C1 to g.C2 do
            if (o.Sheet.Find(g.R1, i) = nil) or (o.Sheet.Find(g.R1, i).Val.Kind <> vkStr) then header := False;
        end;
        k := 1;
        repeat
          called := 'Table' + IntToStr(k);
          Inc(k);
        until not Host.Book.FindTable(called, sh, i);
        why := CanMakeTable(o.Sheet, g, header);
        if why = '' then why := MakeTable(o.Sheet, g, header, called);
        if why <> '' then VbaFail(1004, why);
        Host.Book.SyncTables;
        o.Sheet.MarkChanged;
        Host.Wrote;
        v := VObj(TTableObj.CreateTable(Host, o.Sheet, called));
      end;
  else
    Result := False;
  end;
end;

constructor TTableObj.CreateTable(h: TExcelHost; sh: TSheet; const name_: string);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Name := name_;
end;

function TTableObj.TypeName: string;
begin
  Result := 'ListObject';
end;

function TTableObj.Index: Integer;
var
  i: Integer;
begin
  Host.CheckSheet(Sheet);
  for i := 0 to High(Sheet.Layout.Tables) do
    if SameText(Sheet.Layout.Tables[i].Name, Name) then exit(i);
  Result := -1;
  VbaFail(424, 'That table is no longer there');
end;

function TTableObj.Block(r1, c1, r2, c2: Integer): TVal;
begin
  if r2 < r1 then exit(VNothing);
  Result := VObj(TRangeObj.CreateBlock(Host, Sheet, r1, c1, r2, c2));
end;

function TTableObj.Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  d: TTableDef;
  i, k, r: Integer;
  x: TVal;
begin
  Result := True;
  v := VEmpty;
  k := Index;
  d := Sheet.Layout.Tables[k];
  case name_ of
    'name', 'displayname': v := VStr(d.Name);
    'range': v := Block(d.R1, d.C1, d.R2, d.C2);
    'databodyrange': v := Block(d.R1 + Ord(d.Header), d.C1, d.R2 - Ord(d.Totals), d.C2);
    'headerrowrange': if d.Header then v := Block(d.R1, d.C1, d.R1, d.C2) else v := VNothing;
    'totalsrowrange': if d.Totals then v := Block(d.R2, d.C1, d.R2, d.C2) else v := VNothing;
    'showtotals': v := VBool(d.Totals);
    'showheaders': v := VBool(d.Header);
    'showautofilter': v := VBool(d.Filter);
    'tablestyle': v := VStr(d.Style);
    'parent': v := VObj(TSheetObj_(Host, Sheet));
    'listrows', 'listcolumns':
      begin
        x := Arg(args, 0, 'index');
        if x.K = vtMissing then v := VObj(TTablePartObj.CreatePart(Self, name_ = 'listrows', 0))
        else
        begin
          r := 0;
          if (x.K = vtStr) and (name_ = 'listcolumns') then
          begin
            for i := 0 to High(d.Columns) do
              if SameText(d.Columns[i].Name, x.S) then r := i + 1;
            if r = 0 then VbaFail(9, 'The table has no column "' + x.S + '"');
          end
          else r := ToLong(x);
          if name_ = 'listrows' then i := d.R2 - Ord(d.Totals) - d.R1 - Ord(d.Header) + 1 else i := d.C2 - d.C1 + 1;
          if (r < 1) or (r > i) then VbaFail(9, 'Subscript out of range');
          v := VObj(TTablePartObj.CreatePart(Self, name_ = 'listrows', r));
        end;
      end;
    'unlist':
      begin
        Host.Book.ConvertTable(Sheet, k);
        Sheet.MarkChanged;
      end;
    'delete':
      begin
        for r := d.R1 to d.R2 do
          for i := d.C1 to d.C2 do
          begin
            Sheet.Put(r, i, '');
            Sheet.Layout.SetStyleIndex(r, i, 0);
          end;
        for i := k to High(Sheet.Layout.Tables) - 1 do Sheet.Layout.Tables[i] := Sheet.Layout.Tables[i + 1];
        SetLength(Sheet.Layout.Tables, Length(Sheet.Layout.Tables) - 1);
        Inc(Sheet.Layout.TablesVersion);
        Sheet.MarkChanged;
        Host.Wrote;
      end;
    'select': TRangeObj.CreateBlock(Host, Sheet, d.R1, d.C1, d.R2, d.C2).SelectIt;
  else
    Result := False;
  end;
end;

function TTableObj.Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  msg: string;
  k: Integer;
  why: string;
begin
  Result := True;
  k := Index;
  case name_ of
    'name', 'displayname':
      begin
        why := Host.Book.RenameTable(Sheet, k, ToStr(v));
        if why <> '' then VbaFail(1004, why);
        Name := ToStr(v);
      end;
    'tablestyle':
      begin
        Sheet.Layout.Tables[k].Style := ToStr(v);
        Inc(Sheet.Layout.TablesVersion);
      end;
    'showtotals':
      begin
        msg := SetTableTotals(Sheet, k, ToBool(v));
        if msg <> '' then VbaFail(1004, msg);
        Sheet.MarkChanged;
      end;
    'showtablestylerowstripes': Sheet.Layout.Tables[k].RowStripes := ToBool(v);
    'showtablestylecolumnstripes': Sheet.Layout.Tables[k].ColumnStripes := ToBool(v);
    'showtablestylefirstcolumn': Sheet.Layout.Tables[k].FirstColumn := ToBool(v);
    'showtablestylelastcolumn': Sheet.Layout.Tables[k].LastColumn := ToBool(v);
    'showautofilter', 'showautofilterdropdown':
      begin
        Sheet.Layout.Tables[k].Filter := ToBool(v);
        Inc(Sheet.Layout.TablesVersion);
      end;
  else
    Result := False;
  end;
  if Result then Sheet.MarkChanged;
end;

constructor TTablePartObj.CreatePart(t: TTableObj; rows_: Boolean; at_: Integer);
begin
  inherited Create(t.Host.Pool);
  Table := t;
  Rows := rows_;
  At := at_;
end;

function TTablePartObj.TypeName: string;
begin
  if Rows then Result := 'ListRow' else Result := 'ListColumn';
  if At = 0 then Result := Result + 's';
end;

function TTablePartObj.Items(out list: TVals): Boolean;
var
  d: TTableDef;
  i, n: Integer;
begin
  d := Table.Sheet.Layout.Tables[Table.Index];
  if Rows then n := d.R2 - Ord(d.Totals) - d.R1 - Ord(d.Header) + 1 else n := d.C2 - d.C1 + 1;
  if (At <> 0) or (n < 0) then n := 0;
  SetLength(list, n);
  for i := 0 to n - 1 do list[i] := VObj(TTablePartObj.CreatePart(Table, Rows, i + 1));
  Result := At = 0;
end;

function TTablePartObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  d: TTableDef;
  k, top, bottom, row, col, n, place: Integer;
  block: TRangeObj;
begin
  Result := True;
  v := VEmpty;
  k := Table.Index;
  d := Table.Sheet.Layout.Tables[k];
  top := d.R1 + Ord(d.Header);
  bottom := d.R2 - Ord(d.Totals);
  if At = 0 then
  begin
    case name of
      'count': if Rows then v := VNum(bottom - top + 1) else v := VNum(d.C2 - d.C1 + 1);
      '', 'item': Result := Table.Get(IfThen(Rows, 'listrows', 'listcolumns'), args, v);
      'add':
        begin
          if not Rows then VbaFail(1004, 'ListColumns.Add is not supported: insert a column inside the table');
          place := bottom + 1;
          if Has(args, 0, 'position') then place := top + ToLong(Arg(args, 0, 'position')) - 1;
          if (place < top) or (place > bottom + 1) then VbaFail(9, 'Subscript out of range');
          block := TRangeObj.CreateBlock(Table.Host, Table.Sheet, place, d.C1, place, d.C2);
          n := 0;
          for col := d.C1 to d.C2 do
            if (Table.Sheet.Find(place, col) <> nil) and (Table.Sheet.Find(place, col).Raw <> '') then Inc(n);
          if (place <= bottom) or d.Totals or (n > 0) then
          begin
            block.InsertOrDelete(True, nil);
            k := Table.Index;
          end;
          Table.Sheet.Layout.Tables[k].R2 := d.R2 + 1;
          Inc(Table.Sheet.Layout.TablesVersion);
          Table.Sheet.MarkChanged;
          Table.Host.Wrote;
          v := VObj(TTablePartObj.CreatePart(Table, True, place - top + 1));
        end;
    else
      Result := False;
    end;
    exit;
  end;
  if Rows then
  begin
    row := top + At - 1;
    case name of
      'range': v := Table.Block(row, d.C1, row, d.C2);
      'index': v := VNum(At);
      'delete':
        begin
          TRangeObj.CreateBlock(Table.Host, Table.Sheet, row, d.C1, row, d.C2).InsertOrDelete(False, nil);
          k := Table.Index;
          Table.Sheet.Layout.Tables[k].R2 := d.R2 - 1;
          Inc(Table.Sheet.Layout.TablesVersion);
          Table.Host.Wrote;
        end;
    else
      Result := False;
    end;
  end
  else
  begin
    col := d.C1 + At - 1;
    case name of
      'range': v := Table.Block(d.R1, col, d.R2, col);
      'databodyrange': v := Table.Block(top, col, bottom, col);
      'total': if d.Totals then v := Table.Block(d.R2, col, d.R2, col) else v := VNothing;
      'name': if At - 1 <= High(d.Columns) then v := VStr(d.Columns[At - 1].Name);
      'index': v := VNum(At);
    else
      Result := False;
    end;
  end;
end;

function TTablePartObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  d: TTableDef;
begin
  d := Table.Sheet.Layout.Tables[Table.Index];
  Result := (not Rows) and (At > 0) and (name = 'name') and d.Header;
  if not Result then exit;
  TRangeObj.CreateOne(Table.Host, Table.Sheet, d.R1, d.C1 + At - 1).WriteAt(d.R1, d.C1 + At - 1, v);
  Table.Host.Book.SyncTables;
  Table.Sheet.MarkChanged;
end;

{ ---------------------------------------------------------------- charts }

type
  TChartCode = record
    Code, Stacked: Integer;       { Stacked: 0 no, 1 stacked, 2 to 100 % }
    Kind: TChartKind;
    Depth: Boolean;
  end;

const
  ChartCodes: array[0..33] of TChartCode = (
    (Code: 51; Stacked: 0; Kind: ckColumn; Depth: False), (Code: 52; Stacked: 1; Kind: ckColumn; Depth: False),
    (Code: 53; Stacked: 2; Kind: ckColumn; Depth: False), (Code: 57; Stacked: 0; Kind: ckBar; Depth: False),
    (Code: 58; Stacked: 1; Kind: ckBar; Depth: False), (Code: 59; Stacked: 2; Kind: ckBar; Depth: False),
    (Code: 4; Stacked: 0; Kind: ckLine; Depth: False), (Code: 65; Stacked: 0; Kind: ckLine; Depth: False),
    (Code: 63; Stacked: 1; Kind: ckLine; Depth: False), (Code: 5; Stacked: 0; Kind: ckPie; Depth: False),
    (Code: 1; Stacked: 0; Kind: ckArea; Depth: False), (Code: 76; Stacked: 1; Kind: ckArea; Depth: False),
    (Code: 77; Stacked: 2; Kind: ckArea; Depth: False), (Code: -4169; Stacked: 0; Kind: ckScatter; Depth: False),
    (Code: 74; Stacked: 0; Kind: ckScatter; Depth: False), (Code: 75; Stacked: 0; Kind: ckScatter; Depth: False),
    (Code: 72; Stacked: 0; Kind: ckScatter; Depth: False), (Code: 73; Stacked: 0; Kind: ckScatter; Depth: False),
    (Code: -4120; Stacked: 0; Kind: ckDoughnut; Depth: False), (Code: -4151; Stacked: 0; Kind: ckRadar; Depth: False),
    (Code: 81; Stacked: 0; Kind: ckRadar; Depth: False), (Code: 15; Stacked: 0; Kind: ckBubble; Depth: False),
    (Code: 88; Stacked: 0; Kind: ckStock; Depth: False), (Code: 89; Stacked: 0; Kind: ckStock; Depth: False),
    (Code: -4100; Stacked: 0; Kind: ckColumn; Depth: True), (Code: 54; Stacked: 0; Kind: ckColumn; Depth: True),
    (Code: 55; Stacked: 1; Kind: ckColumn; Depth: True), (Code: 56; Stacked: 2; Kind: ckColumn; Depth: True),
    (Code: 60; Stacked: 0; Kind: ckBar; Depth: True), (Code: -4101; Stacked: 0; Kind: ckLine; Depth: True),
    (Code: -4102; Stacked: 0; Kind: ckPie; Depth: True), (Code: -4098; Stacked: 0; Kind: ckArea; Depth: True),
    (Code: 69; Stacked: 0; Kind: ckPie; Depth: False), (Code: 66; Stacked: 1; Kind: ckLine; Depth: False));

procedure SetChartType(var d: TChartDef; code: Integer);
var
  i: Integer;
begin
  for i := 0 to High(ChartCodes) do
    if ChartCodes[i].Code = code then
    begin
      d.Kind := ChartCodes[i].Kind;
      d.Stacked := ChartCodes[i].Stacked > 0;
      d.Percent := ChartCodes[i].Stacked = 2;
      d.Depth := ChartCodes[i].Depth;
      exit;
    end;
  VbaFail(1004, 'That kind of chart is not supported');
end;

function ChartTypeOf(const d: TChartDef): Integer;
var
  i, stacked: Integer;
begin
  stacked := Ord(d.Stacked) + Ord(d.Stacked and d.Percent);
  for i := 0 to High(ChartCodes) do
    if (ChartCodes[i].Kind = d.Kind) and (ChartCodes[i].Stacked = stacked) and (ChartCodes[i].Depth = d.Depth) then
      exit(ChartCodes[i].Code);
  Result := 51;
end;

{ points from the sheet's corner to the cell and the offset inside it, and back }
procedure PlaceAt(sh: TSheet; x, y: Double; var d: TChartDef);
var
  r, c: Integer;
  size: Double;
begin
  c := 1;
  x := Max(0, x);
  repeat
    if sh.Layout.ColHidden(c) then size := 0 else size := sh.Layout.ColWidth(c);
    if (x < size) or (c >= MaxCol) then break;
    x := x - size;
    Inc(c);
  until False;
  r := 1;
  y := Max(0, y);
  repeat
    if sh.Layout.RowHidden(r) then size := 0 else size := sh.Layout.RowHeight(r);
    if (y < size) or (r >= MaxRow) or (r > 100000) then break;
    y := y - size;
    Inc(r);
  until False;
  d.Col := c;
  d.DX := x;
  d.Row := r;
  d.DY := y;
end;

procedure PointsOf(sh: TSheet; const d: TChartDef; out x, y: Double);
var
  i: Integer;
begin
  x := d.DX;
  y := d.DY;
  for i := 1 to d.Col - 1 do
    if not sh.Layout.ColHidden(i) then x := x + sh.Layout.ColWidth(i);
  for i := 1 to Min(d.Row - 1, 100000) do
    if not sh.Layout.RowHidden(i) then y := y + sh.Layout.RowHeight(i);
end;

{ series from a block; inRows as PlotBy has it: -1 whatever suits the block }
procedure ChartData(h: TExcelHost; sh: TSheet; o: TRangeObj; plotBy: Integer; var d: TChartDef);
var
  g: TRange;
  inRows, firstRow, firstCol: Boolean;
begin
  g := o.First;
  if (g.R1 = g.R2) and (g.C1 = g.C2) then g := o.CurrentRegion.First
  else g := o.Clipped(g, False);
  h.Fresh;
  GuessChartBlock(o.Sheet, g, inRows, firstRow, firstCol);
  if plotBy = 1 then inRows := True else if plotBy = 2 then inRows := False;
  ChartFromBlock(o.Sheet, g, inRows, firstRow, firstCol, d);
end;

{ a new chart at a place, with the data selected if any is }
function NewMacroChart(h: TExcelHost; sh: TSheet; code: Integer; x, y, w, high_: Double): string;
var
  d: TChartDef;
  s: TVbaSelection;
  o: TRangeObj;
  g: TRange;
begin
  if sh.Layout.ChartCount >= 100 then VbaFail(1004, 'Too many charts');
  d := NewChart(ckColumn);
  SetChartType(d, code);
  if w > 0 then d.W := Min(w, 4000);
  if high_ > 0 then d.H := Min(high_, 4000);
  PlaceAt(sh, x, y, d);
  s := h.Selection(sh);
  if Length(s.Areas) > 0 then
  begin
    o := TRangeObj.CreateAreas(h, sh, s.Areas, rsCells);
    g := o.First;
    if (g.R1 = g.R2) and (g.C1 = g.C2) then g := o.CurrentRegion.First;
    if (g.R2 > g.R1) or (g.C2 > g.C1) then ChartData(h, sh, o, -1, d);
  end;
  d.Name := sh.Layout.NewChartName;
  sh.Layout.AddChart(d);
  sh.MarkChanged;
  Result := d.Name;
end;

constructor TChartsObj.CreateCharts(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TChartsObj.TypeName: string;
begin
  Result := 'ChartObjects';
end;

function TChartsObj.Items(out list: TVals): Boolean;
var
  i: Integer;
begin
  Host.CheckSheet(Sheet);
  SetLength(list, Sheet.Layout.ChartCount);
  for i := 0 to High(list) do list[i] := VObj(TChartObj.CreateChart(Host, Sheet, Sheet.Layout.Chart(i).Name, cpFrame));
  Result := True;
end;

function TChartsObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  x: TVal;
  i: Integer;

  function Figure(at: Integer; const arg_: string; otherwise_: Double): Double;
  begin
    if Has(args, at, arg_) then Result := ToNum(Arg(args, at, arg_)) else Result := otherwise_;
  end;

  function Made(const called: string): TVal;
  begin
    Result := VObj(TChartObj.CreateChart(Host, Sheet, called, cpFrame));
  end;

begin
  Result := True;
  v := VEmpty;
  Host.CheckSheet(Sheet);
  case name of
    'count': v := VNum(Sheet.Layout.ChartCount);
    '', 'item':
      begin
        x := Arg(args, 0, 'index');
        if x.K = vtStr then
        begin
          for i := 0 to Sheet.Layout.ChartCount - 1 do
            if SameText(Sheet.Layout.Chart(i).Name, x.S) then exit(True);
          { falls through to fail below }
          VbaFail(9, 'There is no chart "' + x.S + '" on this sheet');
        end;
        i := ToLong(x) - 1;
        if (i < 0) or (i >= Sheet.Layout.ChartCount) then VbaFail(9, 'Subscript out of range');
        v := Made(Sheet.Layout.Chart(i).Name);
      end;
    'add':
      v := Made(NewMacroChart(Host, Sheet, 51, Figure(0, 'left', 48), Figure(1, 'top', 15), Figure(2, 'width', 360), Figure(3, 'height', 216)));
    { Shapes.AddChart2(style, type, left, top, width, height) and AddChart(type, ...) }
    'addchart2':
      v := Made(NewMacroChart(Host, Sheet, Round(Figure(1, 'xlcharttype', 51)), Figure(2, 'left', 48), Figure(3, 'top', 15),
        Figure(4, 'width', 360), Figure(5, 'height', 216)));
    'addchart':
      v := Made(NewMacroChart(Host, Sheet, Round(Figure(0, 'xlcharttype', 51)), Figure(1, 'left', 48), Figure(2, 'top', 15),
        Figure(3, 'width', 360), Figure(4, 'height', 216)));
    'delete':
      begin
        while Sheet.Layout.ChartCount > 0 do Sheet.Layout.DeleteChart(0);
        Sheet.MarkChanged;
      end;
  else
    Result := False;
  end;
  { a name that was found }
  if ((name = '') or (name = 'item')) and (Arg(args, 0, 'index').K = vtStr) then
    for i := 0 to Sheet.Layout.ChartCount - 1 do
      if SameText(Sheet.Layout.Chart(i).Name, Arg(args, 0, 'index').S) then v := Made(Sheet.Layout.Chart(i).Name);
end;

constructor TChartObj.CreateChart(h: TExcelHost; sh: TSheet; const name_: string; part_: TChartPart; which_: Integer);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Name := name_;
  Part := part_;
  Which := which_;
end;

function TChartObj.TypeName: string;
const
  Names: array[TChartPart] of string = ('ChartObject', 'Chart', 'ChartTitle', 'Legend', 'Axis', 'AxisTitle',
    'SeriesCollection', 'Series');
begin
  Result := Names[Part];
end;

function TChartObj.Index: Integer;
var
  i: Integer;
begin
  Host.CheckSheet(Sheet);
  for i := 0 to Sheet.Layout.ChartCount - 1 do
    if SameText(Sheet.Layout.Chart(i).Name, Name) then exit(i);
  Result := -1;
  VbaFail(424, 'That chart has been deleted');
end;

function TChartObj.Def: TChartDef;
begin
  Result := Sheet.Layout.Chart(Index);
end;

procedure TChartObj.Store(const d: TChartDef);
begin
  Sheet.Layout.SetChart(Index, d);
  Sheet.MarkChanged;
end;

function TChartObj.Sub_(part_: TChartPart; which_: Integer): TVal;
begin
  Result := VObj(TChartObj.CreateChart(Host, Sheet, Name, part_, which_));
end;

function TChartObj.Items(out list: TVals): Boolean;
var
  i: Integer;
begin
  Result := Part = cpSeriesList;
  if not Result then
  begin
    list := nil;
    exit;
  end;
  SetLength(list, Length(Def.Series));
  for i := 0 to High(list) do list[i] := Sub_(cpSeries, i);
end;

{ the cells a series takes, as a range }
function RefRange(h: TExcelHost; const ref: TChartRef): TVal;
var
  sh: TSheet;
begin
  sh := h.Book.ById(ref.SheetId);
  if (ref.R1 = 0) or (sh = nil) then exit(VNothing);
  Result := VObj(TRangeObj.CreateBlock(h, sh, ref.R1, ref.C1, ref.R2, ref.C2));
end;

function TChartObj.Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  d: TChartDef;
  o: TRangeObj;
  i, plotBy: Integer;
  x, y: Double;
  s: string;
begin
  Result := True;
  v := VEmpty;
  d := Def;
  if name_ = 'parent' then
  begin
    if Part = cpChart then v := Sub_(cpFrame) else v := VObj(TSheetObj_(Host, Sheet));
    exit;
  end;
  if (name_ = 'select') or (name_ = 'activate') then
  begin
    Host.ActiveChartName := Name;
    Host.ActiveChartSheet := Sheet;
    exit;
  end;
  case Part of
    cpFrame, cpChart:
      begin
        if (Part = cpFrame) and (name_ = 'chart') then v := Sub_(cpChart)
        else if name_ = 'delete' then
        begin
          Sheet.Layout.DeleteChart(Index);
          Sheet.MarkChanged;
        end
        else if name_ = 'name' then v := VStr(d.Name)
        else if Part = cpFrame then
          case name_ of
            'left', 'top':
              begin
                PointsOf(Sheet, d, x, y);
                if name_ = 'left' then v := VNum(x) else v := VNum(y);
              end;
            'width': v := VNum(d.W);
            'height': v := VNum(d.H);
          else
            { Shapes.AddChart2(...).Chart and ChartObject.SetSourceData both read well }
            Result := TChartObj.CreateChart(Host, Sheet, Name, cpChart).Get(name_, args, v);
          end
        else
          case name_ of
            'charttype': v := VNum(ChartTypeOf(d));
            'setsourcedata':
              begin
                o := SourceRange(Host, Arg(args, 0, 'source'), 'SetSourceData');
                plotBy := -1;
                if Has(args, 1, 'plotby') then plotBy := ToLong(Arg(args, 1, 'plotby'));
                ChartData(Host, Sheet, o, plotBy, d);
                Store(d);
              end;
            'hastitle': v := VBool(d.Title <> '');
            'charttitle': v := Sub_(cpTitle);
            'haslegend': v := VBool(d.Legend <> lgNone);
            'legend': v := Sub_(cpLegend);
            'axes':
              if Has(args, 0, 'type') then v := Sub_(cpAxis, ToLong(Arg(args, 0, 'type')))
              else VbaFail(1004, 'Axes needs xlCategory or xlValue');
            'seriescollection', 'fullseriescollection':
              if Has(args, 0, 'index') then
              begin
                i := ToLong(Arg(args, 0, 'index')) - 1;
                if (i < 0) or (i > High(d.Series)) then VbaFail(9, 'Subscript out of range');
                v := Sub_(cpSeries, i);
              end
              else v := Sub_(cpSeriesList);
            'applydatalabels':
              begin
                d.Labels := True;
                Store(d);
              end;
            'refresh', 'applylayout', 'setelement', 'cleartomatchstyle': ;
          else
            Result := False;
          end;
      end;
    cpTitle, cpAxisTitle:
      begin
        if Part = cpTitle then s := d.Title else if Which = 1 then s := d.XTitle else s := d.YTitle;
        case name_ of
          'text', 'caption', '': v := VStr(s);
          'characters': v := VObj(Self);
          'delete':
            begin
              if Part = cpTitle then d.Title := '' else if Which = 1 then d.XTitle := '' else d.YTitle := '';
              Store(d);
            end;
        else
          Result := False;
        end;
      end;
    cpLegend:
      case name_ of
        'position':
          case d.Legend of
            lgBottom: v := VNum(-4107);
            lgTop: v := VNum(-4160);
          else
            v := VNum(-4152);
          end;
        'delete':
          begin
            d.Legend := lgNone;
            Store(d);
          end;
      else
        Result := False;
      end;
    cpAxis:
      begin
        if Which = 1 then s := d.XTitle else s := d.YTitle;
        case name_ of
          'hastitle': v := VBool(s <> '');
          'axistitle': v := Sub_(cpAxisTitle, Which);
        else
          Result := False;
        end;
      end;
    cpSeriesList:
      case name_ of
        'count': v := VNum(Length(d.Series));
        'newseries':
          begin
            if Length(d.Series) >= MaxChartSeries then VbaFail(1004, 'Too many series');
            i := Length(d.Series);
            SetLength(d.Series, i + 1);
            d.Series[i] := Default(TChartSeries);
            d.Series[i].NameRef := NoChartRef;
            d.Series[i].Values := NoChartRef;
            d.Series[i].XValues := NoChartRef;
            d.Series[i].Sizes := NoChartRef;
            d.Series[i].Color := -1;
            Store(d);
            v := Sub_(cpSeries, i);
          end;
        '', 'item':
          begin
            i := ToLong(Arg(args, 0, 'index')) - 1;
            if (i < 0) or (i > High(d.Series)) then VbaFail(9, 'Subscript out of range');
            v := Sub_(cpSeries, i);
          end;
      else
        Result := False;
      end;
    cpSeries:
      begin
        if (Which < 0) or (Which > High(d.Series)) then VbaFail(9, 'Subscript out of range');
        case name_ of
          'name': v := VStr(d.Series[Which].NameText);
          'values': v := RefRange(Host, d.Series[Which].Values);
          'xvalues':
            if d.Kind in [ckScatter, ckBubble] then v := RefRange(Host, d.Series[Which].XValues)
            else v := RefRange(Host, d.Categories);
          'delete':
            begin
              for i := Which to High(d.Series) - 1 do d.Series[i] := d.Series[i + 1];
              SetLength(d.Series, Length(d.Series) - 1);
              Store(d);
            end;
          'hasdatalabels': v := VBool(d.Labels);
          'applydatalabels':
            begin
              d.Labels := True;
              Store(d);
            end;
        else
          Result := False;
        end;
      end;
  end;
end;

function TChartObj.TakesObject(const name_: string): Boolean;
begin
  Result := (Part = cpSeries) and ((name_ = 'values') or (name_ = 'xvalues'));
end;

function TChartObj.Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  d: TChartDef;
  x, y: Double;
  o: TRangeObj;
  ref: TChartRef;

  procedure Title_(const s: string);
  begin
    if Part = cpTitle then d.Title := s else if Which = 1 then d.XTitle := s else d.YTitle := s;
  end;

begin
  Result := True;
  d := Def;
  case Part of
    cpFrame, cpChart:
      if name_ = 'name' then
      begin
        d.Name := ToStr(v);
        Store(d);
        Name := d.Name;
        exit;
      end
      else if (Part = cpFrame) and ((name_ = 'left') or (name_ = 'top')) then
      begin
        PointsOf(Sheet, d, x, y);
        if name_ = 'left' then x := ToNum(v) else y := ToNum(v);
        PlaceAt(Sheet, x, y, d);
      end
      else if (Part = cpFrame) and (name_ = 'width') then d.W := Max(20, Min(4000, ToNum(v)))
      else if (Part = cpFrame) and (name_ = 'height') then d.H := Max(20, Min(4000, ToNum(v)))
      else
        case name_ of
          'charttype': SetChartType(d, ToLong(v));
          'hastitle': if not ToBool(v) then d.Title := '' else if d.Title = '' then d.Title := 'Chart Title';
          'haslegend':
            if not ToBool(v) then d.Legend := lgNone else if d.Legend = lgNone then d.Legend := lgRight;
          'chartstyle', 'style', 'placement': exit;
        else
          exit(False);
        end;
    cpTitle, cpAxisTitle:
      if (name_ = 'text') or (name_ = 'caption') then Title_(ToStr(v)) else exit(False);
    cpLegend:
      if name_ = 'position' then
        case ToLong(v) of
          -4107: d.Legend := lgBottom;
          -4160: d.Legend := lgTop;
        else
          d.Legend := lgRight;
        end
      else exit(False);
    cpAxis:
      case name_ of
        'hastitle':
          if not ToBool(v) then
          begin
            if Which = 1 then d.XTitle := '' else d.YTitle := '';
          end
          else if (Which = 1) and (d.XTitle = '') then d.XTitle := 'Axis Title'
          else if (Which <> 1) and (d.YTitle = '') then d.YTitle := 'Axis Title';
        'hasmajorgridlines', 'hasminorgridlines', 'minimumscale', 'maximumscale': exit;
      else
        exit(False);
      end;
    cpSeries:
      begin
        if (Which < 0) or (Which > High(d.Series)) then VbaFail(9, 'Subscript out of range');
        case name_ of
          'name':
            begin
              d.Series[Which].NameRef := NoChartRef;
              d.Series[Which].NameText := ToStr(v);
              if (v.K = vtStr) and (Copy(v.S, 1, 1) = '=') then
              begin
                o := SourceRange(Host, VStr(Copy(v.S, 2, MaxInt)), 'Series.Name');
                d.Series[Which].NameRef := ChartRef(o.Sheet.SheetId, o.First.R1, o.First.C1, o.First.R1, o.First.C1);
              end;
            end;
          'values', 'xvalues':
            begin
              if (v.K = vtStr) and (Copy(v.S, 1, 1) = '=') then o := SourceRange(Host, VStr(Copy(v.S, 2, MaxInt)), 'Series')
              else if not RangeArg(v, o) then VbaFail(1004, 'A series here takes its figures from a range of cells');
              ref := ChartRef(o.Sheet.SheetId, o.First.R1, o.First.C1, o.First.R2, o.First.C2);
              if name_ = 'values' then d.Series[Which].Values := ref
              else if d.Kind in [ckScatter, ckBubble] then d.Series[Which].XValues := ref
              else d.Categories := ref;
            end;
          'axisgroup': d.Series[Which].Secondary := ToLong(v) = 2;
          'hasdatalabels': d.Labels := ToBool(v);
        else
          exit(False);
        end;
      end;
  else
    exit(False);
  end;
  Store(d);
end;

{ ---------------------------------------------------------------- pivot tables }

{ makes the table's cells agree with its definition; grow takes in rows added below the data }
procedure PivotApply(h: TExcelHost; sh: TSheet; at: Integer; d: TPivotDef; grow: Boolean);
var
  g: TPivotGrid;
  err: string;
  list: TPivotDefArray;
begin
  h.Fresh;
  if grow then PivotGrowSource(h.Book, d);
  { nothing to show until a field is in it }
  if Length(d.Values) > 0 then
  begin
    err := PivotCompute(h.Book, d, g);
    if err <> '' then VbaFail(1004, 'Pivot table: ' + err);
    if PivotOverwrites(sh, d, g) > 0 then VbaFail(1004, 'The pivot table would write over cells that hold something');
    err := PivotWrite(sh, d, g);
    if err <> '' then VbaFail(1004, 'Pivot table: ' + err);
    h.Wrote;
  end;
  SetLength(list, Length(sh.Layout.Pivots));
  if at < Length(list) then
  begin
    list := Copy(sh.Layout.Pivots);
    SetLength(list, Length(list));
    list[at] := d;
  end;
  sh.Layout.Pivots := list;
  sh.MarkChanged;
end;

procedure RefreshAllPivots(h: TExcelHost);
var
  i, k: Integer;
begin
  for i := 0 to h.Book.Count - 1 do
    for k := 0 to High(h.Book[i].Layout.Pivots) do PivotApply(h, h.Book[i], k, h.Book[i].Layout.Pivots[k], True);
end;

constructor TPivotCacheObj.CreateCache(h: TExcelHost; sh: TSheet; const g: TRange);
begin
  inherited Create(h.Pool);
  Host := h;
  Source := sh;
  Area := g;
end;

function TPivotCacheObj.TypeName: string;
begin
  Result := 'PivotCache';
end;

function TPivotCacheObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  o: TRangeObj;
  d: TPivotDef;
  list: TPivotDefArray;
  sh: TSheet;
  x: TVal;
  n, i, k: Integer;
  called: string;
  taken: Boolean;
begin
  Result := True;
  v := VEmpty;
  case name of
    'refresh': RefreshAllPivots(Host);
    'createpivottable':
      begin
        x := Arg(args, 0, 'tabledestination');
        if (x.K = vtStr) and (x.S = '') then VbaFail(1004, 'CreatePivotTable needs a TableDestination');
        o := SourceRange(Host, x, 'CreatePivotTable');
        sh := o.Sheet;
        called := '';
        if Has(args, 1, 'tablename') then called := ToStr(Arg(args, 1, 'tablename'));
        if called = '' then
        begin
          n := 1;
          repeat
            called := 'PivotTable' + IntToStr(n);
            Inc(n);
            taken := False;
            for i := 0 to Host.Book.Count - 1 do
              for k := 0 to High(Host.Book[i].Layout.Pivots) do
                if SameText(Host.Book[i].Layout.Pivots[k].Name, called) then taken := True;
          until not taken;
        end;
        for k := 0 to High(sh.Layout.Pivots) do
          if SameText(sh.Layout.Pivots[k].Name, called) then VbaFail(1004, 'A pivot table is already called ' + called);
        d := Default(TPivotDef);
        d.Name := called;
        d.SourceSheet := Source.SheetId;
        d.SR1 := Area.R1;
        d.SC1 := Area.C1;
        d.SR2 := Area.R2;
        d.SC2 := Area.C2;
        d.R := o.First.R1;
        d.C := o.First.C1;
        list := Copy(sh.Layout.Pivots);
        SetLength(list, Length(list) + 1);
        list[High(list)] := d;
        sh.Layout.Pivots := list;
        sh.MarkChanged;
        v := VObj(TPivotObj.CreatePivot(Host, sh, called));
      end;
  else
    Result := False;
  end;
end;

constructor TPivotsObj.CreatePivots(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TPivotsObj.TypeName: string;
begin
  if Sheet = nil then Result := 'PivotCaches' else Result := 'PivotTables';
end;

function TPivotsObj.Items(out list: TVals): Boolean;
var
  i: Integer;
begin
  Result := Sheet <> nil;
  list := nil;
  if not Result then exit;
  Host.CheckSheet(Sheet);
  SetLength(list, Length(Sheet.Layout.Pivots));
  for i := 0 to High(list) do list[i] := VObj(TPivotObj.CreatePivot(Host, Sheet, Sheet.Layout.Pivots[i].Name));
end;

function TPivotsObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  o: TRangeObj;
  x: TVal;
  i: Integer;
  g: TRange;
begin
  Result := True;
  v := VEmpty;
  if Sheet = nil then
  begin
    if (name <> 'create') and (name <> 'add') then exit(False);
    if Has(args, 0, 'sourcetype') and (ToLong(Arg(args, 0, 'sourcetype')) <> 1) then
      VbaFail(1004, 'A pivot table here takes its data from cells of this workbook (xlDatabase)');
    o := SourceRange(Host, Arg(args, 1, 'sourcedata'), 'PivotCaches.Create');
    g := o.First;
    if (g.R1 = g.R2) and (g.C1 = g.C2) then g := o.CurrentRegion.First
    else g := o.Clipped(g, False);
    v := VObj(TPivotCacheObj.CreateCache(Host, o.Sheet, g));
    exit;
  end;
  Host.CheckSheet(Sheet);
  case name of
    'count': v := VNum(Length(Sheet.Layout.Pivots));
    '', 'item':
      begin
        x := Arg(args, 0, 'index');
        if x.K = vtStr then
        begin
          for i := 0 to High(Sheet.Layout.Pivots) do
            if SameText(Sheet.Layout.Pivots[i].Name, x.S) then
            begin
              v := VObj(TPivotObj.CreatePivot(Host, Sheet, Sheet.Layout.Pivots[i].Name));
              exit;
            end;
          VbaFail(9, 'There is no pivot table "' + x.S + '" on this sheet');
        end;
        i := ToLong(x) - 1;
        if (i < 0) or (i > High(Sheet.Layout.Pivots)) then VbaFail(9, 'Subscript out of range');
        v := VObj(TPivotObj.CreatePivot(Host, Sheet, Sheet.Layout.Pivots[i].Name));
      end;
  else
    Result := False;
  end;
end;

constructor TPivotObj.CreatePivot(h: TExcelHost; sh: TSheet; const name_: string);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Name := name_;
end;

function TPivotObj.TypeName: string;
begin
  Result := 'PivotTable';
end;

function TPivotObj.Index: Integer;
var
  i: Integer;
begin
  Host.CheckSheet(Sheet);
  for i := 0 to High(Sheet.Layout.Pivots) do
    if SameText(Sheet.Layout.Pivots[i].Name, Name) then exit(i);
  Result := -1;
  VbaFail(424, 'That pivot table is no longer there');
end;

function TPivotObj.Def: TPivotDef;
begin
  Result := Sheet.Layout.Pivots[Index];
  { the arrays are shared with what Undo holds until they are copied }
  Result.RowFields := Copy(Result.RowFields);
  Result.ColFields := Copy(Result.ColFields);
  Result.Values := Copy(Result.Values);
  Result.Filters := Copy(Result.Filters);
  Result.Conds := Copy(Result.Conds);
end;

procedure TPivotObj.Store(const d: TPivotDef; grow: Boolean);
begin
  PivotApply(Host, Sheet, Index, d, grow);
end;

{ the heading of the data a name or number means }
function TPivotObj.FieldName(const v: TVal): string;
var
  d: TPivotDef;
  src: TSheet;
  names: TStringArray;
  i: Integer;
begin
  d := Def;
  src := Host.Book.ById(d.SourceSheet);
  if src = nil then VbaFail(1004, 'The data of the pivot table is gone');
  Host.Fresh;
  names := PivotFieldNames(src, d.SR1, d.SC1, d.SR2, d.SC2);
  if v.K <> vtStr then
  begin
    i := ToLong(v) - 1;
    if (i < 0) or (i > High(names)) then VbaFail(9, 'Subscript out of range');
    exit(names[i]);
  end;
  for i := 0 to High(names) do
    if SameText(names[i], v.S) then exit(names[i]);
  Result := '';
  VbaFail(1004, 'The data has no field "' + v.S + '"');
end;

function PivotFuncOf(code: Integer): TPivotFunc;
begin
  case code of
    -4157: Result := pfSum;
    -4112, -4113: Result := pfCount;
    -4106: Result := pfAverage;
    -4136: Result := pfMax;
    -4139: Result := pfMin;
  else
    Result := pfSum;
    VbaFail(1004, 'A pivot value here is a sum, count, average, maximum or minimum');
  end;
end;

function TPivotObj.Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  d: TPivotDef;
  x: TVal;
  i, n: Integer;
  field: string;
  o: TPivotFieldObj;
begin
  Result := True;
  v := VEmpty;
  d := Def;
  case name_ of
    'name': v := VStr(d.Name);
    'pivotfields', 'datafields', 'rowfields', 'columnfields':
      begin
        x := Arg(args, 0, 'index');
        if x.K = vtMissing then VbaFail(1004, 'Name the field: PivotFields("...")');
        if x.K = vtStr then
          for i := 0 to High(d.Values) do
            if SameText(PivotValueTitle(d.Values[i]), x.S) then
            begin
              v := VObj(TPivotFieldObj.CreateField(Self, d.Values[i].Field, i));
              exit;
            end;
        v := VObj(TPivotFieldObj.CreateField(Self, FieldName(x), -1));
      end;
    'adddatafield':
      begin
        x := Arg(args, 0, 'field');
        if not ((x.K = vtObj) and (x.O is TPivotFieldObj)) then VbaFail(13, 'AddDataField needs a PivotField');
        o := TPivotFieldObj(x.O);
        n := Length(d.Values);
        SetLength(d.Values, n + 1);
        d.Values[n] := Default(TPivotValue);
        d.Values[n].Field := o.Field;
        if Has(args, 2, 'function') then d.Values[n].Func := PivotFuncOf(ToLong(Arg(args, 2, 'function')))
        else d.Values[n].Func := pfSum;
        if Has(args, 1, 'caption') then d.Values[n].Title := ToStr(Arg(args, 1, 'caption'));
        Store(d);
        v := VObj(TPivotFieldObj.CreateField(Self, o.Field, n));
      end;
    'refreshtable', 'update':
      begin
        Store(d, True);
        v := VBool(True);
      end;
    'pivotcache': v := VObj(TPivotCacheObj.CreateCache(Host, Sheet, NormRange(1, 1, 1, 1)));
    'tablerange1', 'tablerange2':
      if d.Rows > 0 then v := VObj(TRangeObj.CreateBlock(Host, Sheet, d.R, d.C, d.R + d.Rows - 1, d.C + d.Cols - 1))
      else v := VNothing;
    'cleartable':
      begin
        PivotClear(Sheet, d);
        d.RowFields := nil;
        d.ColFields := nil;
        d.Values := nil;
        d.Filters := nil;
        d.Conds := nil;
        d.Rows := 0;
        d.Cols := 0;
        Store(d);
        Host.Wrote;
      end;
    'rowaxislayout', 'repeatalllabels', 'clearallfilters', 'showdrilldownindicators':
      if name_ = 'clearallfilters' then
      begin
        d.Filters := nil;
        d.Conds := nil;
        Store(d);
      end;
    'select':
      if d.Rows > 0 then TRangeObj.CreateBlock(Host, Sheet, d.R, d.C, d.R + d.Rows - 1, d.C + d.Cols - 1).SelectIt;
  else
    Result := False;
  end;
  field := '';
end;

function TPivotObj.Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  d: TPivotDef;
begin
  Result := True;
  d := Def;
  case name_ of
    'name':
      begin
        d.Name := ToStr(v);
        Store(d);
        Name := d.Name;
      end;
    { looks the table here does not have }
    'columngrand', 'rowgrand', 'compactlayoutrowheader', 'compactlayoutcolumnheader', 'displayfieldcaptions',
    'tablestyle2', 'showtablestylerowstripes', 'hasautoformat', 'preserveformatting', 'nullstring', 'manualupdate',
    'ingriddropzones', 'layoutrowdefault', 'grandtotalname': ;
  else
    Result := False;
  end;
end;

constructor TPivotFieldObj.CreateField(p: TPivotObj; const field_: string; value_: Integer);
begin
  inherited Create(p.Host.Pool);
  Pivot := p;
  Field := field_;
  AsValue := value_;
end;

function TPivotFieldObj.TypeName: string;
begin
  if IsItem then Result := 'PivotItem' else Result := 'PivotField';
end;

function FieldAt(const list: array of string; const field: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(list) do
    if SameText(PivotBase(list[i]), field) then exit(i);
  Result := -1;
end;

procedure DropField(var list: array of string; at: Integer);
var
  i: Integer;
begin
  for i := at to High(list) - 1 do list[i] := list[i + 1];
end;

function TPivotFieldObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  d: TPivotDef;
  o: TPivotFieldObj;
  list: TStringList;
  src: TSheet;
  x: TVal;
  i: Integer;
begin
  Result := True;
  v := VEmpty;
  d := Pivot.Def;
  if IsItem then
  begin
    if name = 'name' then v := VStr(Item) else Result := False;
    exit;
  end;
  case name of
    'name', 'caption', 'sourcename':
      if (AsValue >= 0) and (name <> 'sourcename') then v := VStr(PivotValueTitle(d.Values[AsValue]))
      else v := VStr(Field);
    'orientation':
      if FieldAt(d.RowFields, Field) >= 0 then v := VNum(1)
      else if FieldAt(d.ColFields, Field) >= 0 then v := VNum(2)
      else v := VNum(IfThen(AsValue >= 0, 4, 0));
    'pivotitems':
      begin
        x := Arg(args, 0, 'index');
        if x.K = vtMissing then VbaFail(1004, 'Name the item: PivotItems("...")');
        o := TPivotFieldObj.CreateField(Pivot, Field, -1);
        o.IsItem := True;
        if x.K = vtStr then o.Item := x.S
        else
        begin
          src := Pivot.Host.Book.ById(d.SourceSheet);
          list := TStringList.Create;
          try
            if src <> nil then PivotItems(src, d, Field, list);
            i := ToLong(x) - 1;
            if (i < 0) or (i >= list.Count) then VbaFail(9, 'Subscript out of range');
            o.Item := list[i];
          finally
            list.Free;
          end;
        end;
        v := VObj(o);
      end;
    'clearallfilters':
      begin
        for i := 0 to High(d.Filters) do
          if SameText(d.Filters[i].Field, Field) then d.Filters[i].Hidden := '';
        Pivot.Store(d);
      end;
    'autosort':
      begin
        { 1 ascending, 2 descending; the field named is the one sorted by }
        d.Sort := psLabel;
        if Has(args, 1, 'field') and (FieldAt(d.RowFields, ToStr(Arg(args, 1, 'field'))) < 0) then
          if ToLong(Arg(args, 0, 'order')) = 2 then d.Sort := psLargest else d.Sort := psSmallest;
        Pivot.Store(d);
      end;
  else
    Result := False;
  end;
end;

function TPivotFieldObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  d: TPivotDef;
  i, n, k, at, orient: Integer;
  left: TStringList;

  procedure TakeOut;
  var
    at_, j: Integer;
  begin
    at_ := FieldAt(d.RowFields, Field);
    if at_ >= 0 then
    begin
      DropField(d.RowFields, at_);
      SetLength(d.RowFields, Length(d.RowFields) - 1);
    end;
    at_ := FieldAt(d.ColFields, Field);
    if at_ >= 0 then
    begin
      DropField(d.ColFields, at_);
      SetLength(d.ColFields, Length(d.ColFields) - 1);
    end;
    if AsValue >= 0 then
    begin
      for j := AsValue to High(d.Values) - 1 do d.Values[j] := d.Values[j + 1];
      SetLength(d.Values, Length(d.Values) - 1);
      AsValue := -1;
    end;
  end;

  procedure MoveWithin(var list: array of string; from, to_: Integer);
  var
    s: string;
  begin
    to_ := Max(0, Min(High(list), to_));
    s := list[from];
    while from < to_ do begin list[from] := list[from + 1]; Inc(from); end;
    while from > to_ do begin list[from] := list[from - 1]; Dec(from); end;
    list[to_] := s;
  end;

begin
  Result := True;
  d := Pivot.Def;
  if IsItem then
  begin
    if name <> 'visible' then exit(False);
    k := -1;
    for i := 0 to High(d.Filters) do
      if SameText(d.Filters[i].Field, Field) then k := i;
    if k < 0 then
    begin
      k := Length(d.Filters);
      SetLength(d.Filters, k + 1);
      d.Filters[k].Field := Field;
      d.Filters[k].Hidden := PivotAllItems;
    end;
    left := TStringList.Create;
    try
      if d.Filters[k].Hidden <> PivotAllItems then left.Text := StringReplace(d.Filters[k].Hidden, #10, LineEnding, [rfReplaceAll]);
      { a lone empty item reads back as no line at all }
      if (d.Filters[k].Hidden = '') then left.Clear;
      at := left.IndexOf(Item);
      if ToBool(v) then
      begin
        if at >= 0 then left.Delete(at);
      end
      else if at < 0 then left.Add(Item);
      if left.Count = 0 then d.Filters[k].Hidden := PivotAllItems
      else
      begin
        d.Filters[k].Hidden := left[0];
        for i := 1 to left.Count - 1 do d.Filters[k].Hidden := d.Filters[k].Hidden + #10 + left[i];
      end;
    finally
      left.Free;
    end;
    Pivot.Store(d);
    exit;
  end;
  case name of
    'orientation':
      begin
        orient := ToLong(v);
        if (orient < 0) or (orient > 4) then VbaFail(1004, 'Orientation is not one a field can have');
        if orient <> 4 then TakeOut;
        case orient of
          1:
            begin
              n := Length(d.RowFields);
              SetLength(d.RowFields, n + 1);
              d.RowFields[n] := Field;
            end;
          2:
            begin
              n := Length(d.ColFields);
              SetLength(d.ColFields, n + 1);
              d.ColFields[n] := Field;
            end;
          { a page field only filters: it needs no place among the rows or columns }
          3: ;
          4:
            begin
              n := Length(d.Values);
              SetLength(d.Values, n + 1);
              d.Values[n] := Default(TPivotValue);
              d.Values[n].Field := Field;
              d.Values[n].Func := pfSum;
              AsValue := n;
            end;
        end;
      end;
    'position':
      begin
        n := ToLong(v) - 1;
        if FieldAt(d.RowFields, Field) >= 0 then MoveWithin(d.RowFields, FieldAt(d.RowFields, Field), n)
        else if FieldAt(d.ColFields, Field) >= 0 then MoveWithin(d.ColFields, FieldAt(d.ColFields, Field), n);
      end;
    'function':
      if AsValue >= 0 then d.Values[AsValue].Func := PivotFuncOf(ToLong(v)) else VbaFail(1004, 'Function is for a value of the table');
    'caption', 'name':
      if AsValue >= 0 then d.Values[AsValue].Title := ToStr(v) else VbaFail(1004, 'A field is known by the heading in its data');
    'currentpage':
      begin
        { show one item only }
        for i := 0 to High(d.Filters) do
          if SameText(d.Filters[i].Field, Field) then d.Filters[i].Hidden := '';
        if not SameText(ToStr(v), '(All)') then
        begin
          k := -1;
          for i := 0 to High(d.Filters) do
            if SameText(d.Filters[i].Field, Field) then k := i;
          if k < 0 then
          begin
            k := Length(d.Filters);
            SetLength(d.Filters, k + 1);
            d.Filters[k].Field := Field;
          end;
          left := TStringList.Create;
          try
            PivotItems(Pivot.Host.Book.ById(d.SourceSheet), d, Field, left);
            d.Filters[k].Hidden := '';
            n := 0;
            for i := 0 to left.Count - 1 do
              if not SameText(left[i], ToStr(v)) then
              begin
                if n > 0 then d.Filters[k].Hidden := d.Filters[k].Hidden + #10;
                d.Filters[k].Hidden := d.Filters[k].Hidden + left[i];
                Inc(n);
              end;
            if n = left.Count then VbaFail(1004, 'The field has no item "' + ToStr(v) + '"');
            if n = 0 then d.Filters[k].Hidden := PivotAllItems;
          finally
            left.Free;
          end;
        end;
      end;
    'subtotals', 'numberformat', 'layoutform', 'layoutblankline', 'repeatlabels', 'enablemultiplepageitems': exit;
  else
    exit(False);
  end;
  Pivot.Store(d);
end;

{ ---------------------------------------------------------------- what the other objects hand on }

function SheetMore(h: TExcelHost; sh: TSheet; const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  x: TVal;
  pw: string;
  o: TVbaObject;

  function Item(collection: TVbaObject): TVal;
  begin
    if Length(args) = 0 then exit(VObj(collection));
    collection.Get('', args, Result);
  end;

begin
  Result := True;
  v := VEmpty;
  case name of
    'tab': v := VObj(TTabObj.CreateTab(h, sh));
    'outline': v := VObj(TOutlineObj.CreateOutline(h, sh));
    'listobjects': v := Item(TTablesObj.CreateTables(h, sh));
    'chartobjects', 'shapes': v := Item(TChartsObj.CreateCharts(h, sh));
    'pivottables': v := Item(TPivotsObj.CreatePivots(h, sh));
    'hyperlinks': v := VObj(TLinksObj.CreateLinks(h, sh, NormRange(1, 1, MaxRow, MaxCol)));
    'protect':
      begin
        pw := '';
        if Has(args, 0, 'password') then pw := ToStr(Arg(args, 0, 'password'));
        if sh.Layout.Protection <> '' then
        begin
          if not CheckPassword(sh.Layout.Protection, pw) then VbaFail(1004, 'The sheet is already protected');
        end;
        sh.Layout.Protection := MakeProtection(pw);
        sh.MarkChanged;
      end;
    'unprotect':
      begin
        pw := '';
        if Has(args, 0, 'password') then pw := ToStr(Arg(args, 0, 'password'));
        if sh.Layout.Protection <> '' then
        begin
          if not CheckPassword(sh.Layout.Protection, pw) then VbaFail(1004, 'The password is not the one the sheet was protected with');
          sh.Layout.Protection := '';
          sh.MarkChanged;
        end;
      end;
    'protectcontents': v := VBool(sh.Layout.Protection <> '');
  else
    Result := False;
  end;
end;

function RangeMore(r: TRangeObj; const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  a: TRange;
  i, k: Integer;
  d: TPivotDef;
begin
  Result := True;
  v := VEmpty;
  a := r.First;
  case name of
    'group': GroupRange(r, 1);
    'ungroup': GroupRange(r, -1);
    'outlinelevel':
      if (r.Shape = rsCols) or ((a.R1 = 1) and (a.R2 >= MaxRow)) then v := VNum(r.Sheet.Layout.GroupLevel(False, a.C1) + 1)
      else v := VNum(r.Sheet.Layout.GroupLevel(True, a.R1) + 1);
    'hyperlinks': v := VObj(TLinksObj.CreateLinks(r.Host, r.Sheet, a));
    'listobject':
      begin
        k := r.Sheet.Layout.TableAt(a.R1, a.C1);
        if k < 0 then v := VNothing else v := VObj(TTableObj.CreateTable(r.Host, r.Sheet, r.Sheet.Layout.Tables[k].Name));
      end;
    'pivottable':
      begin
        v := VNothing;
        for i := 0 to High(r.Sheet.Layout.Pivots) do
        begin
          d := r.Sheet.Layout.Pivots[i];
          if (a.R1 >= d.R) and (a.R1 < d.R + Max(1, d.Rows)) and (a.C1 >= d.C) and (a.C1 < d.C + Max(1, d.Cols)) then
            v := VObj(TPivotObj.CreatePivot(r.Host, r.Sheet, d.Name));
        end;
      end;
  else
    Result := False;
  end;
end;

function BookMore(h: TExcelHost; const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  Result := True;
  v := VEmpty;
  case name of
    'pivotcaches': v := VObj(TPivotsObj.CreatePivots(h, nil));
    'refreshall': RefreshAllPivots(h);
    'activechart':
      if (h.ActiveChartName = '') or (h.Book.IndexOf(h.ActiveChartSheet) < 0) then v := VNothing
      else v := VObj(TChartObj.CreateChart(h, h.ActiveChartSheet, h.ActiveChartName, cpChart));
  else
    Result := False;
  end;
end;
