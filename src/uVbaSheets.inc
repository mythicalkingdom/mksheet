{ Worksheet, Sheets, Workbook, Application, the window and WorksheetFunction (included by uVbaExcel) }

type
  TSheetObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreateSheet(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  { the sort a macro sets out on Worksheet.Sort (or AutoFilter.Sort) and then applies }
  TSortObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    Auto: Boolean;                  { that of the AutoFilter: its range, with a heading }
    Keys: array of Integer;
    Down: array of Boolean;
    HasRange: Boolean;
    Range: TRange;
    Header: Integer;                { 1 yes, 2 no, 0 to be guessed }
    constructor CreateSort(h: TExcelHost; sh: TSheet; auto_: Boolean);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    procedure Apply;
  end;

  TSortFieldsObj = class(TVbaObject)
    Sort: TSortObj;
    constructor CreateFields(s: TSortObj);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  TAutoFilterObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    constructor CreateFilter(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  TSheetsObj = class(TVbaObject)
    Host: TExcelHost;
    constructor CreateSheets(h: TExcelHost);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

  TBookObj = class(TVbaObject)
    Host: TExcelHost;
    constructor CreateBook_(h: TExcelHost);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  TAppObj = class(TVbaObject)
    Host: TExcelHost;
    constructor CreateApp(h: TExcelHost);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TWindowObj = class(TVbaObject)
    Host: TExcelHost;
    constructor CreateWindow_(h: TExcelHost);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TFunctionsObj = class(TVbaObject)
    Host: TExcelHost;
    Raises: Boolean;
    constructor CreateFunctions(h: TExcelHost; raises_: Boolean);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

constructor TSortObj.CreateSort(h: TExcelHost; sh: TSheet; auto_: Boolean);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Auto := auto_;
  if auto_ then Header := 1 else Header := 2;
end;

function TSortObj.TypeName: string;
begin
  Result := 'Sort';
end;

function TSortObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  a: TVal;
begin
  Result := True;
  v := VEmpty;
  case name of
    'sortfields': v := VObj(TSortFieldsObj.CreateFields(Self));
    'setrange':
      begin
        a := Arg(args, 0, 'rng');
        if (a.K <> vtObj) or not (a.O is TRangeObj) or (TRangeObj(a.O).Sheet <> Sheet) then
          VbaFail(1004, 'SetRange needs a range on the sheet being sorted');
        Range := TRangeObj(a.O).First;
        HasRange := True;
      end;
    'apply': Apply;
    'header': v := VNum(Header);
  else
    Result := False;
  end;
end;

function TSortObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := True;
  case name of
    'header': Header := ToLong(v);
    'matchcase': if ToBool(v) then VbaFail(438, 'Sorting that tells capitals apart is not supported');
    'orientation': if ToLong(v) <> 1 then VbaFail(438, 'Sorting from left to right is not supported');
    'sortmethod':;                  { how Chinese text is ordered }
  else
    Result := False;
  end;
end;

procedure TSortObj.Apply;
var
  g: TRange;
  o: TRangeObj;
  lay: TSheetLayout;
  i: Integer;
  head: Boolean;
begin
  lay := Sheet.Layout;
  if Length(Keys) = 0 then VbaFail(1004, 'Sort needs a key');
  if Auto then
  begin
    if not lay.AutoOn then VbaFail(91, 'The sheet has no AutoFilter');
    g := NormRange(lay.AutoR1, lay.AutoC1, lay.AutoR2, lay.AutoC2);
  end
  else
  begin
    if not HasRange then VbaFail(1004, 'Sort needs a range: use SetRange');
    g := Range;
  end;
  o := TRangeObj.CreateAreas(Host, Sheet, [g], rsCells);
  if o.Single then g := o.CurrentRegion.First else g := o.Clipped(g, False);
  for i := 0 to High(Keys) do
    if (Keys[i] < g.C1) or (Keys[i] > g.C2) then VbaFail(1004, 'Sort: the key is outside the range');
  head := (Header = 1) or ((Header = 0) and GuessHeader(Sheet, g));
  if head then Inc(g.R1);
  o.SortRows(g, Keys, Down);
end;

constructor TSortFieldsObj.CreateFields(s: TSortObj);
begin
  inherited Create(s.Host.Pool);
  Sort := s;
end;

function TSortFieldsObj.TypeName: string;
begin
  Result := 'SortFields';
end;

function TSortFieldsObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  key, a: TVal;
  col, n: Integer;
begin
  Result := True;
  v := VEmpty;
  case name of
    'clear':
      begin
        SetLength(Sort.Keys, 0);
        SetLength(Sort.Down, 0);
      end;
    'add', 'add2':
      begin
        key := Arg(args, 0, 'key');
        if key.K = vtMissing then VbaFail(449, 'A sort field needs a key');
        if (key.K = vtObj) and (key.O is TRangeObj) then col := TRangeObj(key.O).First.C1
        else col := TRangeObj(Sort.Host.RangeFromText(Sort.Sheet, ToStr(key))).First.C1;
        if Has(args, 1, 'sorton') and (ToLong(Arg(args, 1, 'sorton')) <> 0) then
          VbaFail(438, 'Sorting by colour or icon is not supported');
        if Has(args, 3, 'customorder') then VbaFail(438, 'Sorting in a custom order is not supported');
        if Has(args, 4, 'dataoption') and (ToLong(Arg(args, 4, 'dataoption')) <> 0) then
          VbaFail(438, 'Sorting text as numbers is not supported');
        a := Arg(args, 2, 'order');
        n := Length(Sort.Keys);
        SetLength(Sort.Keys, n + 1);
        SetLength(Sort.Down, n + 1);
        Sort.Keys[n] := col;
        Sort.Down[n] := (a.K <> vtMissing) and (ToLong(a) = 2);
      end;
    'count': v := VNum(Length(Sort.Keys));
  else
    Result := False;
  end;
end;

constructor TAutoFilterObj.CreateFilter(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TAutoFilterObj.TypeName: string;
begin
  Result := 'AutoFilter';
end;

function TAutoFilterObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  lay: TSheetLayout;
begin
  Result := True;
  v := VEmpty;
  lay := Sheet.Layout;
  case name of
    'sort': v := VObj(Host.SortOf(Sheet, True));
    'range': v := VObj(TRangeObj.CreateAreas(Host, Sheet, [NormRange(lay.AutoR1, lay.AutoC1, lay.AutoR2, lay.AutoC2)], rsCells));
  else
    Result := False;
  end;
end;

function TSheetObj_(h: TExcelHost; sh: TSheet): TVbaObject;
begin
  Result := TSheetObj.CreateSheet(h, sh);
end;

constructor TSheetObj.CreateSheet(h: TExcelHost; sh: TSheet);
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
end;

function TSheetObj.TypeName: string;
begin
  Result := 'Worksheet';
end;

function TSheetObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  whole, o: TRangeObj;
  a, b: TVal;
  i, maxR, maxC: Integer;

  function Corner(const x: TVal): TRangeObj;
  begin
    if (x.K = vtObj) and (x.O is TRangeObj) then Result := TRangeObj(x.O)
    else Result := TRangeObj(Host.RangeFromText(Sheet, ToStr(x)));
  end;

begin
  Result := True;
  v := VEmpty;
  Host.CheckSheet(Sheet);
  case name of
    'delete':
      begin
        DeleteSheet_(Host, Sheet);
        v := VBool(True);
      end;
    'copy': CopySheet_(Host, Sheet, args);
    'move': MoveSheet_(Host, Sheet, args);
    'pagesetup': v := VObj(TPageSetupObj.CreateSetup(Host, Sheet));
    'names': v := VObj(TNamesObj.CreateNames(Host));
    'range':
      begin
        a := Arg(args, 0, 'cell1');
        if a.K = vtMissing then VbaFail(449, 'Range needs an address');
        if not Has(args, 1, 'cell2') then
        begin
          o := Corner(a);
          v := VObj(TRangeObj.CreateAreas(Host, o.Sheet, o.Areas, rsCells));
        end
        else
        begin
          { the block that holds both corners }
          b := Arg(args, 1, 'cell2');
          o := Corner(a);
          whole := Corner(b);
          v := VObj(TRangeObj.CreateBlock(Host, o.Sheet, Min(o.First.R1, whole.First.R1), Min(o.First.C1, whole.First.C1),
            Max(o.First.R2, whole.First.R2), Max(o.First.C2, whole.First.C2)));
        end;
      end;
    'cells', 'rows', 'columns':
      begin
        whole := TRangeObj.CreateBlock(Host, Sheet, 1, 1, MaxRow, MaxCol);
        if name = 'rows' then whole.Shape := rsRows else if name = 'columns' then whole.Shape := rsCols;
        if Length(args) = 0 then v := VObj(whole) else Result := whole.Get(name, args, v);
      end;
    'usedrange':
      begin
        maxR := 1;
        maxC := 1;
        UsedEnd(Sheet, maxR, maxC);
        v := VObj(TRangeObj.CreateBlock(Host, Sheet, 1, 1, maxR, maxC));
      end;
    'name': v := VStr(Host.Book.Names[Host.Book.IndexOf(Sheet)]);
    'codename': v := VStr(Sheet.Layout.CodeName);
    'index': v := VNum(Host.Book.IndexOf(Sheet) + 1);
    'visible':
      case Sheet.Layout.Visibility of
        svShown: v := VNum(-1);
        svHidden: v := VNum(0);
      else
        v := VNum(2);
      end;
    'activate', 'select':
      begin
        if Sheet.Layout.Visibility <> svShown then VbaFail(1004, 'A hidden sheet cannot be selected');
        Host.Active := Sheet;
      end;
    'calculate':
      begin
        Host.Wrote;
        Host.Fresh;
      end;
    'paste':
      begin
        if Host.ClipSheet = nil then VbaFail(1004, 'Paste: nothing has been copied');
        o := TRangeObj.CreateAreas(Host, Host.ClipSheet, Host.Clip, rsCells);
        a := Arg(args, 0, 'destination');
        if (a.K = vtObj) and (a.O is TRangeObj) then whole := TRangeObj(a.O)
        else whole := TRangeObj.CreateAreas(Host, Sheet, Host.Selection(Sheet).Areas, rsCells);
        if Host.ClipCut then
        begin
          whole.MoveHere(Host.ClipSheet, Host.Clip[0]);
          Host.ClipSheet := nil;
        end
        else
          o.CopyTo(whole, -4104);
      end;
    'autofiltermode': v := VBool(Sheet.Layout.AutoOn);
    'sort': v := VObj(Host.SortOf(Sheet, False));
    'autofilter':
      if Sheet.Layout.AutoOn then v := VObj(TAutoFilterObj.CreateFilter(Host, Sheet)) else v := VNothing;
    'showalldata':
      if Sheet.Layout.AutoOn then
      begin
        SetLength(Sheet.Layout.AutoCols, 0);
        SetLength(Sheet.Layout.AutoVals, 0);
        ShowAllRows(Sheet, NormRange(Sheet.Layout.AutoR1, Sheet.Layout.AutoC1, Sheet.Layout.AutoR2, Sheet.Layout.AutoC2));
        Sheet.MarkChanged;
      end;
    'evaluate': v := Host.Evaluated(Sheet, ToStr(Arg(args, 0)));
    'parent': v := VObj(TBookObj.CreateBook_(Host));
  else
    Result := SheetMore(Host, Sheet, name, args, v);
  end;
end;

function TSheetObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  i, shown, state: Integer;
begin
  Result := True;
  Host.CheckSheet(Sheet);
  case name of
    'name': Host.RenameSheet(Sheet, ToStr(v));
    'visible':
      begin
        state := svShown;
        if v.K = vtBool then
        begin
          if v.N = 0 then state := svHidden;
        end
        else if ToLong(v) = 0 then state := svHidden
        else if ToLong(v) = 2 then state := svVeryHidden;
        if state <> svShown then
        begin
          shown := 0;
          for i := 0 to Host.Book.Count - 1 do
            if (Host.Book[i] <> Sheet) and (Host.Book[i].Layout.Visibility = svShown) then Inc(shown);
          if shown = 0 then VbaFail(1004, 'A workbook needs one sheet that is not hidden');
        end;
        Sheet.Layout.Visibility := state;
        if (state <> svShown) and (Host.Active = Sheet) then
          for i := Host.Book.Count - 1 downto 0 do
            if Host.Book[i].Layout.Visibility = svShown then Host.Active := Host.Book[i];
        Sheet.MarkChanged;
      end;
    'autofiltermode':
      if not ToBool(v) and Sheet.Layout.AutoOn then
      begin
        ShowAllRows(Sheet, NormRange(Sheet.Layout.AutoR1, Sheet.Layout.AutoC1, Sheet.Layout.AutoR2, Sheet.Layout.AutoC2));
        Sheet.Layout.AutoR1 := 0;
        SetLength(Sheet.Layout.AutoCols, 0);
        SetLength(Sheet.Layout.AutoVals, 0);
        Sheet.MarkChanged;
      end;
  else
    Result := False;
  end;
end;

constructor TSheetsObj.CreateSheets(h: TExcelHost);
begin
  inherited Create(h.Pool);
  Host := h;
end;

function TSheetsObj.TypeName: string;
begin
  Result := 'Sheets';
end;

function TSheetsObj.Items(out list: TVals): Boolean;
var
  i: Integer;
begin
  SetLength(list, Host.Book.Count);
  for i := 0 to Host.Book.Count - 1 do list[i] := VObj(TSheetObj.CreateSheet(Host, Host.Book[i]));
  Result := True;
end;

function TSheetsObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  sh: TSheet;
  x: TVal;
  at: Integer;
begin
  Result := True;
  v := VEmpty;
  case name of
    'count': v := VNum(Host.Book.Count);
    '', 'item': v := VObj(TSheetObj.CreateSheet(Host, Host.SheetByName(Arg(args, 0))));
    'add':
      begin
        if Host.Book.Count >= 250 then VbaFail(1004, 'Too many sheets');
        { Before and After say where; else before the active sheet }
        at := Host.Book.IndexOf(Host.Active);
        x := Arg(args, 0, 'before');
        if (x.K = vtObj) and (x.O is TSheetObj) then at := Host.Book.IndexOf(TSheetObj(x.O).Sheet);
        x := Arg(args, 1, 'after');
        if (x.K = vtObj) and (x.O is TSheetObj) then at := Host.Book.IndexOf(TSheetObj(x.O).Sheet) + 1;
        sh := Host.Book.Add('');
        if sh = nil then VbaFail(1004, 'A sheet cannot be added');
        Host.CountSheetStep;
        sh.Layout.DefaultRowHeight := 15;
        sh.Layout.DefaultColWidth := 56;
        Host.Book.Move(Host.Book.Count - 1, at);
        Host.SheetAdded(sh);
        Host.Active := sh;
        Host.Wrote;
        v := VObj(TSheetObj.CreateSheet(Host, sh));
      end;
  else
    Result := False;
  end;
end;

constructor TBookObj.CreateBook_(h: TExcelHost);
begin
  inherited Create(h.Pool);
  Host := h;
end;

function TBookObj.TypeName: string;
begin
  Result := 'Workbook';
end;

function TBookObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  Result := True;
  v := VEmpty;
  case name of
    'sheets', 'worksheets': Result := Host.Global('worksheets', args, v);
    'activesheet': v := VObj(TSheetObj.CreateSheet(Host, Host.Active));
    'names':
      begin
        v := VObj(TNamesObj.CreateNames(Host));
        if Length(args) > 0 then Result := v.O.Get('item', args, v);
      end;
    'path': v := VStr(ExcludeTrailingPathDelimiter(ExtractFilePath(Host.FileName)));
    'name': v := VStr(ExtractFileName(Host.FileName));
    'fullname': v := VStr(Host.FileName);
    'save', 'saveas', 'close', 'savecopyas':
      VbaFail(70, 'Macros here cannot save or close files: save the workbook yourself when it has run');
  else
    Result := BookMore(Host, name, args, v);
  end;
end;

constructor TAppObj.CreateApp(h: TExcelHost);
begin
  inherited Create(h.Pool);
  Host := h;
end;

function TAppObj.TypeName: string;
begin
  Result := 'Application';
end;

function TAppObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  s: string;
  ok: Boolean;
  a: TVal;
  till: Double;
begin
  Result := True;
  v := VEmpty;
  case name of
    'worksheetfunction': v := VObj(TFunctionsObj.CreateFunctions(Host, True));
    'ontime', 'onkey':
      VbaFail(438, 'Macros here run only when you start them: Application.' + name + ' is not supported');
    'calculate', 'calculatefull':
      begin
        Host.Wrote;
        Host.Fresh;
      end;
    'screenupdating', 'displayalerts', 'enableevents': v := VBool(True);
    'calculation': v := VNum(-4105);
    'cutcopymode': v := VBool(Host.ClipSheet <> nil);
    'decimalseparator': v := VStr('.');
    'pathseparator': v := VStr('/');
    'username': v := VStr(GetEnvironmentVariable('USER'));
    'version': v := VStr('16.0');
    'name': v := VStr('Microsoft Excel');
    'operatingsystem': v := VStr({$ifdef windows}'Windows'{$else}'Linux'{$endif});
    'inchestopoints': v := VNum(ToNum(Arg(args, 0)) * 72);
    'centimeterstopoints': v := VNum(ToNum(Arg(args, 0)) * 72 / 2.54);
    'goto':
      begin
        a := Arg(args, 0, 'reference');
        if (a.K = vtObj) and (a.O is TRangeObj) then TRangeObj(a.O).SelectIt
        else TRangeObj(Host.RangeFromText(Host.Active, ToStr(a))).SelectIt;
      end;
    'wait':
      begin
        till := ToNum(Arg(args, 0, 'time'));
        if till - Now > 1 / 24 then VbaFail(1004, 'Wait: a macro here waits an hour at the most');
        while Now < till do
        begin
          if not Host.KeepRunning then raise EVbaStop.Create('The macro was stopped');
          Sleep(50);
        end;
        v := VBool(True);
      end;
    'inputbox':
      begin
        ok := Host.InputBox(ToStr(Arg(args, 0, 'prompt')), '', '', s);
        if ok then v := VStr(s) else v := VBool(False);
      end;
    'activesheet', 'activecell', 'selection', 'activewindow', 'activeworkbook', 'thisworkbook', 'range', 'cells', 'rows',
    'columns', 'worksheets', 'sheets', 'union', 'intersect':
      Result := Host.Global(name, args, v);
  else
    { Application.Sum(...), which gives an error value rather than stopping }
    v := Host.WorksheetFunction_(name, args, False);
  end;
end;

function TAppObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
begin
  Result := True;
  case name of
    'cutcopymode': if not ToBool(v) then Host.ClipSheet := nil;
    'screenupdating', 'displayalerts', 'enableevents', 'calculation', 'statusbar', 'cursor', 'displaystatusbar': ;
  else
    Result := False;
  end;
end;

constructor TWindowObj.CreateWindow_(h: TExcelHost);
begin
  inherited Create(h.Pool);
  Host := h;
end;

function TWindowObj.TypeName: string;
begin
  Result := 'Window';
end;

function TWindowObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  Result := True;
  v := VEmpty;
  case name of
    'smallscroll', 'largescroll', 'scrollintoview': ;
    'scrollrow', 'scrollcolumn': v := VNum(1);
    'zoom': v := VNum(100);
    'freezepanes': v := VBool((Host.Active.Layout.FreezeRows > 0) or (Host.Active.Layout.FreezeCols > 0));
  else
    Result := False;
  end;
end;

function TWindowObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  s: TVbaSelection;
begin
  Result := True;
  case name of
    'freezepanes':
      begin
        s := Host.Selection(Host.Active);
        Host.Active.Layout.FreezeRows := 0;
        Host.Active.Layout.FreezeCols := 0;
        if ToBool(v) then
        begin
          Host.Active.Layout.FreezeRows := s.ActR - 1;
          Host.Active.Layout.FreezeCols := s.ActC - 1;
        end;
        Host.Active.MarkChanged;
      end;
    { where the view is scrolled to is left to the user }
    'scrollrow', 'scrollcolumn', 'zoom', 'displaygridlines', 'view', 'tabratio': ;
  else
    Result := False;
  end;
end;

constructor TFunctionsObj.CreateFunctions(h: TExcelHost; raises_: Boolean);
begin
  inherited Create(h.Pool);
  Host := h;
  Raises := raises_;
end;

function TFunctionsObj.TypeName: string;
begin
  Result := 'WorksheetFunction';
end;

function TFunctionsObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  v := Host.WorksheetFunction_(name, args, Raises);
  Result := True;
end;
