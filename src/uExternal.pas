unit uExternal;
{ The cells that formulas read from another workbook that is open: their values are brought across, and only theirs, so
  that nothing else of the other file is held here or written with this one. }
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook, uFormula, uStyles;

{ does a formula of book read the file whose name is given? }
function ReadsFile(book: TWorkbook; const fileName: string): Boolean;

{ brings the values book reads from the file up to date from source (that file, open and calculated).
  True when something changed: book is then to be recalculated (its Version is raised for that) }
function RefreshExternals(book, source: TWorkbook; const fileName: string): Boolean;

type
  { cells copied from one workbook into another.  What a formula reads within the copied sheet moves with it; what it
    reads elsewhere in its workbook becomes a link back to that file, and a link to the destination's own file
    becomes a plain reference.  Where no link can be made (the source was never saved, or the destination already
    reads another file of that name) the cell gets the value instead }
  TAcrossCopy = record
    SrcBook, DstBook: TWorkbook;
    SrcSheet, DstSheet: TSheet;
    SrcFile, DstFile: string;          { '' = never saved }
    Cell: TRange;                      { the block of the source that is being copied }
    AsValues: Boolean;
    Cut: Boolean;                      { moved, not copied: formulas go on reading what they read }
    KeptAsValue: Integer;              { formulas that became values because no link could be made }
  end;

{ the cell (r, c) of the source to (toR, toC) of the destination; the looks are not touched.  Leaves the destination
  workbook the active one }
procedure CopyCellAcross(var a: TAcrossCopy; r, c, toR, toC: Integer);

type
  { a whole sheet copied into a workbook (the same one or another).  Fill in the books and files; the rest comes back }
  TSheetTransfer = record
    SrcBook, DstBook: TWorkbook;
    SrcFile, DstFile: string;          { '' = never saved }
    KeptAsValue: Integer;              { formulas that became values }
    ChartsLeft: Integer;               { charts left out: they draw from another sheet }
    PivotsPlain: Integer;              { pivot tables that are now ordinary cells }
    LinksDropped: Integer;             { Excel hyperlinks to places that did not come }
    RulesLeft: Integer;                { conditional formats and validations that read a sheet that did not come }
  end;

  { a formula to be given another text }
  TNewText = record
    SheetId, R, C: Integer;
    Raw: string;
  end;
  TNewTexts = array of TNewText;

{ a copy of src at position at of the destination (its count: the end), under its name or that with a number.
  Leaves the destination the active workbook }
function TransferSheet(var a: TSheetTransfer; src: TSheet; at: Integer): TSheet;

{ the formulas of book that read the sheet numbered fromId, written again to read newName ('Sheet' or '[file]Sheet');
  the sheet skip is left out.  Nothing is changed; book is left the active one }
function Retargeted(book: TWorkbook; fromId: Integer; const newName: string; skip: TSheet): TNewTexts;

implementation

uses uTable, uCellFmt, uLimits, uEditOps;


type
  TWanted = class(TRefCollector)
    Id: Integer;
    Areas: array of TRange;
    procedure AddCell(r, c: Integer); override;
    procedure AddRange(r1, c1, r2, c2: Integer); override;
    procedure AddName(const name: string); override;
    procedure AddVolatile; override;
    procedure AddCellOn(sheet, r, c: Integer); override;
    procedure AddRangeOn(sheet, r1, c1, r2, c2: Integer); override;
  end;

procedure TWanted.AddCell(r, c: Integer); begin end;
procedure TWanted.AddRange(r1, c1, r2, c2: Integer); begin end;
procedure TWanted.AddName(const name: string); begin end;
procedure TWanted.AddVolatile; begin end;

procedure TWanted.AddCellOn(sheet, r, c: Integer);
begin
  AddRangeOn(sheet, r, c, r, c);
end;

procedure TWanted.AddRangeOn(sheet, r1, c1, r2, c2: Integer);
begin
  if sheet <> Id then exit;
  SetLength(Areas, Length(Areas) + 1);
  Areas[High(Areas)] := NormRange(r1, c1, r2, c2);
end;

procedure CollectFormulas(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TList(data).Add(cell);
end;

procedure CollectAllCells(cell: TCell; data: Pointer);
begin
  TList(data).Add(cell);
end;

procedure CollectCell(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TFormula(cell.Formula).CollectRefs(TWanted(data));
end;

procedure Wanted(book: TWorkbook; w: TWanted);
var
  i: Integer;
begin
  w.Areas := nil;
  for i := 0 to book.Count - 1 do book[i].EachCell(@CollectCell, w);
end;

function ReadsFile(book: TWorkbook; const fileName: string): Boolean;
var
  i: Integer;
  w: TWanted;
begin
  Result := False;
  w := TWanted.Create;
  try
    for i := 0 to book.ExternalCount - 1 do
      if SameText(book.Externals[i].Book, ExtractFileName(fileName)) then
      begin
        w.Id := book.Externals[i].Id;
        Wanted(book, w);
        if Length(w.Areas) > 0 then exit(True);
      end;
  finally
    w.Free;
  end;
end;

{ the value of a cell of the source, typed into the copy }
procedure CopyValue(src, dst: TSheet; r, c: Integer);
var
  cell, made: TCell;
  d: Double;
  p: Char;
  t: string;
begin
  cell := src.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit;
  if CellNumber(cell, d) then dst.Put(r, c, NumToRaw(d)).Fmt := cell.Fmt
  else if TextOf(cell, p, t) then dst.Put(r, c, '''' + t)
  else if cell.Formula <> nil then
  begin
    { an error }
    made := dst.Put(r, c, '=' + ErrText(cell.Val));
    made.Val := cell.Val;
    made.Dirty := False;
  end
  else dst.Put(r, c, cell.Raw);
end;

type
  { the sheet names as the destination writes them }
  TAcrossNames = class(TSheetDirectory)
    Src, Dst: TWorkbook;
    SrcFile, DstFile: string;
    Failed: Boolean;                   { some sheet cannot be named from the destination }
    Same: Boolean;                     { copied within one workbook: other sheets keep their names }
    OwnId: Integer;                    { a whole sheet goes: references to it are to the new one, OwnName }
    OwnName: string;
    function IdOf(const name: string): Integer; override;
    function NameOf(id: Integer): string; override;
    function Linked(sheet: Integer): string;
  end;

  TAcrossMapper = class(TCopyMapper)
    Names: TAcrossNames;
    SrcSheet, DstSheet: TSheet;
    Block: TRange;
    Cut: Boolean;
    function NameText(const name: string): string; override;
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    function MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean; override;
    procedure Resheet(var id: Integer); override;
  private
    FRef: Integer;
    FGoes: Boolean;
  end;

function TAcrossNames.IdOf(const name: string): Integer;
begin
  Result := Src.IdOf(name);
end;

{ '[file]Sheet' for a sheet of the source; '' (and Failed) when no link can say it }
function TAcrossNames.Linked(sheet: Integer): string;
var
  i: Integer;
  e: TExternalSheet;
begin
  Result := '';
  i := 0;
  while (i < Src.Count) and (Src[i].SheetId <> sheet) do Inc(i);
  if i >= Src.Count then exit;
  if SrcFile = '' then Failed := True
  else
  begin
    for i := 0 to Dst.ExternalCount - 1 do
    begin
      e := Dst.Externals[i];
      if SameText(e.Book, ExtractFileName(SrcFile)) and (e.Path <> '') and not SameText(e.Path, ExpandFileName(SrcFile))
        and FileExists(e.Path) then Failed := True;
    end;
  end;
  i := 0;
  while Src[i].SheetId <> sheet do Inc(i);
  { still a name when it failed, so that the reference is not taken for a lost one }
  Result := '[' + ExtractFileName(SrcFile) + ']' + Src.Names[i];
end;

function TAcrossNames.NameOf(id: Integer): string;
var
  e: TExternalSheet;
begin
  if (OwnId <> 0) and (id = OwnId) then exit(OwnName);
  if Same then exit(Src.NameOf(id));
  e := Src.ExternalById(id);
  if e = nil then exit(Linked(id));
  if (DstFile <> '') and SameText(e.Book, ExtractFileName(DstFile)) and (Dst.Find(e.Sheet) <> nil) then Result := e.Sheet
  else Result := '[' + e.Book + ']' + e.Sheet;
end;

function TAcrossMapper.Applies(refSheet: Integer): Boolean;
begin
  FRef := refSheet;
  Result := Cut or inherited Applies(refSheet);
end;

function TAcrossMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
var
  r2, c2: Integer;
begin
  if not Cut then exit(inherited MapCell(r, c, absR, absC));
  r2 := r;
  c2 := c;
  Result := MapRange(r, c, r2, c2, absR, absC, absR, absC);
end;

{ what is cut along with the formula is followed; anything else is read where it stays }
function TAcrossMapper.MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean;
begin
  if not Cut then exit(inherited MapRange(r1, c1, r2, c2, absR1, absC1, absR2, absC2));
  FGoes := ((FRef = 0) or (FRef = SrcSheet.SheetId)) and (r1 >= Block.R1) and (c1 >= Block.C1) and (r2 <= Block.R2)
    and (c2 <= Block.C2);
  if FGoes then
  begin
    Inc(r1, DR); Inc(r2, DR);
    Inc(c1, DC); Inc(c2, DC);
  end;
  Result := True;
end;

procedure TAcrossMapper.Resheet(var id: Integer);
begin
  if not Cut then exit;
  if FGoes then id := 0
  else if id = 0 then id := SrcSheet.SheetId;
end;

{ a range name the destination sheet lacks: given to it when its cells are copied too, else spelled out as a link }
function TAcrossMapper.NameText(const name: string): string;
var
  g, have: TRange;
  s: string;
  ref: TTableRef;
  at_: TSheet;
  k: Integer;
begin
  Result := name;
  { a table the other workbook has not got: the cell keeps its value }
  if IsTableRef(name) then
  begin
    if ParseTableRef(name, ref) and ((ref.Table = '') or not Names.Dst.FindTable(ref.Table, at_, k)) then Names.Failed := True;
    exit;
  end;
  if DstSheet.FindName(name, have) or not SrcSheet.FindName(name, g) then exit;
  if (g.R1 >= Block.R1) and (g.R2 <= Block.R2) and (g.C1 >= Block.C1) and (g.C2 <= Block.C2) then
  begin
    DstSheet.SetName(name, NormRange(g.R1 + DR, g.C1 + DC, g.R2 + DR, g.C2 + DC));
    exit;
  end;
  s := Names.Linked(SrcSheet.SheetId);
  if s = '' then exit;
  s := '''' + StringReplace(s, '''', '''''', [rfReplaceAll]) + '''.';
  Result := s + '$' + ColName(g.C1) + '$' + IntToStr(g.R1);
  if (g.R1 <> g.R2) or (g.C1 <> g.C2) then Result := Result + ':$' + ColName(g.C2) + '$' + IntToStr(g.R2);
end;

procedure CopyCellAcross(var a: TAcrossCopy; r, c, toR, toC: Integer);
var
  cell, made: TCell;
  names: TAcrossNames;
  m: TAcrossMapper;
  f: TFormula;
  pos: Integer;
  raw, t: string;
  d: Double;
  p: Char;
  asValue: Boolean;
begin
  cell := a.SrcSheet.Find(r, c);
  a.DstBook.Activate;
  if cell = nil then
  begin
    a.DstSheet.Remove(toR, toC);
    exit;
  end;
  raw := cell.Raw;
  asValue := a.AsValues;
  if (cell.Formula <> nil) and not asValue then
  begin
    a.SrcBook.Activate;
    names := TAcrossNames.Create;
    m := TAcrossMapper.Create;
    f := nil;
    try
      names.Src := a.SrcBook;
      names.Dst := a.DstBook;
      names.SrcFile := a.SrcFile;
      names.DstFile := a.DstFile;
      m.Names := names;
      m.SrcSheet := a.SrcSheet;
      m.DstSheet := a.DstSheet;
      m.Block := a.Cell;
      m.Cut := a.Cut;
      m.DR := toR - r;
      m.DC := toC - c;
      if CompileFormula(raw, f, pos) then
      begin
        SheetDirectory := names;
        raw := f.MappedText(m);
        if names.Failed then
        begin
          asValue := True;
          Inc(a.KeptAsValue);
        end;
      end;
    finally
      f.Free;
      m.Free;
      names.Free;
      a.DstBook.Activate;
    end;
  end;
  if (cell.Formula <> nil) and asValue then
  begin
    if CellNumber(cell, d) then raw := NumToRaw(d)
    else if TextOf(cell, p, t) then raw := '''' + t
    else raw := '=' + ErrText(cell.Val);
  end;
  made := a.DstSheet.Put(toR, toC, raw);
  made.Fmt := cell.Fmt;
end;

function RefreshExternals(book, source: TWorkbook; const fileName: string): Boolean;
var
  i, k, r, c: Integer;
  e: TExternalSheet;
  w: TWanted;
  src, data: TSheet;
  g: TRange;
begin
  Result := False;
  w := TWanted.Create;
  try
    for i := 0 to book.ExternalCount - 1 do
    begin
      e := book.Externals[i];
      if not SameText(e.Book, ExtractFileName(fileName)) then continue;
      { a file of the same name in another folder is not the one that is linked }
      if (e.Path <> '') and not SameText(e.Path, ExpandFileName(fileName)) and FileExists(e.Path) then continue;
      w.Id := e.Id;
      Wanted(book, w);
      if Length(w.Areas) = 0 then continue;
      { the file may have been moved together with the one that reads it }
      if (e.Path = '') or not FileExists(e.Path) then e.Path := ExpandFileName(fileName);
      src := source.Find(e.Sheet);
      data := nil;
      if src <> nil then
      begin
        data := TSheet.Create;
        for k := 0 to High(w.Areas) do
        begin
          g := w.Areas[k];
          if g.R2 > src.HighRow then g.R2 := src.HighRow;
          if g.C2 > src.HighCol then g.C2 := src.HighCol;
          for r := g.R1 to g.R2 do
            for c := g.C1 to g.C2 do CopyValue(src, data, r, c);
        end;
      end;
      if e.SetData(data) then Result := True;
    end;
  finally
    w.Free;
  end;
  if Result then Inc(book.Version);
end;

{ raw, read in a.SrcBook, as the destination writes it; with no link possible, names.Failed }
function Translated(names: TAcrossNames; m: TRefMapper; const raw: string): string;
var
  f: TFormula;
  pos: Integer;
begin
  Result := raw;
  f := nil;
  SheetDirectory := nil;
  names.Src.Activate;
  try
    if CompileFormula(raw, f, pos) then
    begin
      SheetDirectory := names;
      Result := f.MappedText(m);
    end;
  finally
    f.Free;
    SheetDirectory := nil;
  end;
end;

function Retargeted(book: TWorkbook; fromId: Integer; const newName: string; skip: TSheet): TNewTexts;
var
  i, k, n: Integer;
  list: TList;
  w: TWanted;
  names: TAcrossNames;
  m: TAcrossMapper;
  cell: TCell;
  raw: string;
begin
  Result := nil;
  n := 0;
  list := TList.Create;
  w := TWanted.Create;
  names := TAcrossNames.Create;
  m := TAcrossMapper.Create;
  try
    w.Id := fromId;
    names.Src := book;
    names.Dst := book;
    names.Same := True;
    names.OwnId := fromId;
    names.OwnName := newName;
    m.Names := names;
    for i := 0 to book.Count - 1 do
    begin
      if book[i] = skip then continue;
      list.Clear;
      book[i].EachCell(@CollectFormulas, list);
      for k := 0 to list.Count - 1 do
      begin
        cell := TCell(list[k]);
        w.Areas := nil;
        book.Activate;
        TFormula(cell.Formula).CollectRefs(w);
        if Length(w.Areas) = 0 then continue;
        m.SrcSheet := book[i];
        m.DstSheet := book[i];
        raw := Translated(names, m, cell.Raw);
        SetLength(Result, n + 1);
        Result[n].SheetId := book[i].SheetId;
        Result[n].R := cell.Row;
        Result[n].C := cell.Col;
        Result[n].Raw := raw;
        Inc(n);
      end;
    end;
  finally
    m.Free;
    names.Free;
    w.Free;
    list.Free;
    book.Activate;
  end;
end;

function TransferSheet(var a: TSheetTransfer; src: TSheet; at: Integer): TSheet;
var
  names: TAcrossNames;
  m: TAcrossMapper;
  dst: TSheet;
  list: TList;
  keys: TStringList;
  i, k, n, was: Integer;
  cell, made: TCell;
  base, name, raw: string;
  g: TRange;
  d: Double;
  p: Char;
  t: string;
  same: Boolean;

  { a rule's formula as the destination reads it; False when it would have to read another workbook, which Excel does
    not allow a rule to do }
  function InRule(var s: string): Boolean;
  var
    had: Boolean;
    now_: string;
  begin
    Result := True;
    if (s = '') or (s[1] <> '=') then exit;
    had := Pos('[', s) > 0;
    names.Failed := False;
    now_ := Translated(names, m, s);
    Result := same or (not names.Failed and (had or (Pos('[', now_) = 0)));
    s := now_;
  end;

  function Came(const ref: TChartRef): Boolean;
  begin
    Result := (ref.R1 = 0) or same or (ref.SheetId = src.SheetId);
  end;

  procedure Point(var ref: TChartRef);
  begin
    if (ref.R1 > 0) and (ref.SheetId = src.SheetId) then ref.SheetId := dst.SheetId;
  end;

  function Whole(const chart: TChartDef): Boolean;
  var
    s: Integer;
  begin
    Result := Came(chart.Categories);
    for s := 0 to High(chart.Series) do
      with chart.Series[s] do
        Result := Result and Came(NameRef) and Came(Values) and Came(XValues) and Came(Sizes);
  end;

var
  chart: TChartDef;
  rule: TCondRule;
  val: TValRule;
  item: TKeptItem;
  pivot: TPivotDef;
  mark: string;
begin
  same := a.SrcBook = a.DstBook;
  a.KeptAsValue := 0; a.ChartsLeft := 0; a.PivotsPlain := 0; a.LinksDropped := 0; a.RulesLeft := 0;
  base := a.SrcBook.Names[a.SrcBook.IndexOf(src)];
  name := base;
  n := 2;
  while a.DstBook.Find(name) <> nil do
  begin
    t := ' (' + IntToStr(n) + ')';
    name := Copy(base, 1, 31 - Length(t)) + t;
    Inc(n);
  end;
  dst := a.DstBook.Add(name);
  Result := dst;
  if dst = nil then exit;
  if (at >= 0) and (at < a.DstBook.Count - 1) then a.DstBook.Move(a.DstBook.Count - 1, at);

  dst.GlobalWidth := src.GlobalWidth;
  dst.GlobalFmt := src.GlobalFmt;
  dst.GlobalLabelPrefix := src.GlobalLabelPrefix;
  dst.ZeroDisplay := src.ZeroDisplay;
  dst.TitleR1 := src.TitleR1; dst.TitleR2 := src.TitleR2; dst.TitleC1 := src.TitleC1; dst.TitleC2 := src.TitleC2;
  for i := 1 to HardMaxCol do
    if src.ColWidthIsSet(i) then dst.SetColWidth(i, src.ColWidthSetting(i));
  keys := TStringList.Create;
  try
    src.NameList(keys);
    for i := 0 to keys.Count - 1 do
      if src.FindName(keys[i], g) then dst.SetName(keys[i], g);
  finally
    keys.Free;
  end;

  names := TAcrossNames.Create;
  m := TAcrossMapper.Create;
  list := TList.Create;
  try
    names.Src := a.SrcBook;
    names.Dst := a.DstBook;
    names.SrcFile := a.SrcFile;
    names.DstFile := a.DstFile;
    names.Same := same;
    names.OwnId := src.SheetId;
    names.OwnName := name;
    m.Names := names;
    m.SrcSheet := src;
    m.DstSheet := dst;
    m.Block := NormRange(1, 1, MaxRow, MaxCol);

    src.EachCell(@CollectAllCells, list);
    for k := 0 to list.Count - 1 do
    begin
      cell := TCell(list[k]);
      raw := cell.Raw;
      if cell.Formula <> nil then
      begin
        names.Failed := False;
        raw := Translated(names, m, raw);
        if names.Failed then
        begin
          Inc(a.KeptAsValue);
          a.SrcBook.Activate;
          if CellNumber(cell, d) then raw := NumToRaw(d)
          else if TextOf(cell, p, t) then raw := '''' + t
          else raw := '=' + ErrText(cell.Val);
        end;
      end;
      a.DstBook.Activate;
      made := dst.Put(cell.Row, cell.Col, raw);
      made.Fmt := cell.Fmt;
    end;

    a.DstBook.Activate;
    dst.Layout.AssignFrom(src.Layout);
    for i := dst.Layout.CondCount - 1 downto 0 do
    begin
      rule := dst.Layout.Cond(i);
      { a condition by formula may be written without its = }
      if (rule.Op = 13) and (rule.V1 <> '') and (rule.V1[1] <> '=') then rule.V1 := '=' + rule.V1;
      if InRule(rule.V1) and InRule(rule.V2) then dst.Layout.SetCond(i, rule)
      else
      begin
        dst.Layout.DeleteCond(i);
        Inc(a.RulesLeft);
      end;
    end;
    for i := dst.Layout.ValCount - 1 downto 0 do
    begin
      val := dst.Layout.Val(i);
      if InRule(val.V1) and InRule(val.V2) then dst.Layout.SetVal(i, val)
      else
      begin
        dst.Layout.DeleteVal(i);
        Inc(a.RulesLeft);
      end;
    end;
    a.DstBook.Activate;

    for i := dst.Layout.ChartCount - 1 downto 0 do
    begin
      chart := CopyChart(dst.Layout.Chart(i));
      if not Whole(chart) then
      begin
        dst.Layout.DeleteChart(i);
        Inc(a.ChartsLeft);
        continue;
      end;
      Point(chart.Categories);
      for k := 0 to High(chart.Series) do
        with chart.Series[k] do
        begin
          Point(NameRef); Point(Values); Point(XValues); Point(Sizes);
        end;
      dst.Layout.SetChart(i, chart);
    end;

    n := 0;
    for i := 0 to High(dst.Layout.Pivots) do
    begin
      pivot := dst.Layout.Pivots[i];
      if pivot.SourceSheet = src.SheetId then pivot.SourceSheet := dst.SheetId
      else if not same then
      begin
        Inc(a.PivotsPlain);
        continue;
      end;
      dst.Layout.Pivots[n] := pivot;
      Inc(n);
    end;
    SetLength(dst.Layout.Pivots, n);

    { places in the workbook that Excel hyperlinks name, as sheet numbers between #1 marks }
    if not same then
    begin
      n := 0;
      mark := #1 + IntToStr(src.SheetId) + #1;
      for i := 0 to High(dst.Layout.Kept) do
      begin
        item := dst.Layout.Kept[i];
        if item.IsLink and (item.Location <> '') then
        begin
          item.Location := StringReplace(item.Location, mark, #2, [rfReplaceAll]);
          if Pos(#1, item.Location) > 0 then
          begin
            Inc(a.LinksDropped);
            item.Location := '';
            if item.Target = '' then continue;
          end;
          item.Location := StringReplace(item.Location, #2, #1 + IntToStr(dst.SheetId) + #1, [rfReplaceAll]);
        end;
        dst.Layout.Kept[n] := item;
        Inc(n);
      end;
      SetLength(dst.Layout.Kept, n);
    end
    else
      for i := 0 to High(dst.Layout.Kept) do
        dst.Layout.Kept[i].Location := StringReplace(dst.Layout.Kept[i].Location, #1 + IntToStr(src.SheetId) + #1,
          #1 + IntToStr(dst.SheetId) + #1, [rfReplaceAll]);
    Inc(a.DstBook.Version);
  finally
    list.Free;
    m.Free;
    names.Free;
    a.DstBook.Activate;
  end;
end;

end.
