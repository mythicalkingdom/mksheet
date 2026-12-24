{ The Excel objects a macro works with, over our workbook: Range, Worksheet, Workbook, Application and what hangs on
  them.  The names and behaviour follow Microsoft's published object model; only what is listed here exists. }
unit uVbaExcel;

{$mode objfpc}{$H+}

interface

uses SysUtils, Classes, Math, uLimits, uPageSetup, uSheet, uStyles, uWorkbook, uCalc, uFormula, uVbaValue, uVbaRun;

type
  TVbaSelection = record
    Areas: array of TRange;
    ActR, ActC: Integer;
  end;

  TExcelHost = class(TVbaHost)
  private
    FDirty: Boolean;
    FSel: array of record Id: Integer; Sel: TVbaSelection; end;
    FGone: array of TSheet;         { deleted by the macro, which may still hold them }
    FSheetSteps: Integer;
    FSorts: array of TVbaObject;    { each sheet's sort keeps its fields from one statement to the next }
  public
    Book: TWorkbook;
    Calc: TCalc;
    Pool: TVbaPool;                 { the runner's }
    Active: TSheet;
    ClipSheet: TSheet;              { what Copy or Cut holds }
    Clip: array of TRange;
    ClipCut: Boolean;
    Output: TStringList;            { Debug.Print }
    Ignored: TStringList;           { settings that were accepted and have no effect here }
    FileName: string;               { of the workbook; '' when it has not been saved }
    ActiveChartSheet: TSheet;       { the chart a macro selected, for ActiveChart }
    ActiveChartName: string;
    LastFind: TVbaArgs;             { what FindNext goes on looking for }
    constructor Create(book_: TWorkbook; calc_: TCalc; active_: TSheet);
    destructor Destroy; override;
    { the cells a macro changed are worked out again before the next read }
    procedure Wrote;
    procedure Fresh;
    function Selection(sh: TSheet): TVbaSelection;
    procedure SetSelection(sh: TSheet; const s: TVbaSelection);
    procedure Note(const what: string);
    { what Evaluate and [ ] give: the cells an address or name means, else the value of the formula }
    function Evaluated(sh: TSheet; const text: string): TVal;
    function RangeFromText(sh: TSheet; const s: string): TVbaObject;
    { a range and a sheet as the arguments of an event }
    function RangeArg(sh: TSheet; const g: TRange): TVal;
    function SheetArg(sh: TSheet): TVal;
    function SheetByName(const v: TVal): TSheet;
    function SortOf(sh: TSheet; auto_: Boolean): TVbaObject;
    procedure CheckSheet(sh: TSheet);
    procedure CountSheetStep;
    { what changes the list of sheets goes through these, so that a program can keep it for Undo }
    procedure SheetAdded(sh: TSheet); virtual;
    procedure RemoveSheet(sh: TSheet); virtual;
    procedure MoveSheet(from, to_: Integer); virtual;
    procedure RenameSheet(sh: TSheet; const name: string); virtual;
    function WorksheetFunction_(const name: string; const args: TVbaArgs; raise_: Boolean): TVal;
    function Transposed(const v: TVal): TVal;
    function Global(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function SetGlobal(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    procedure DebugPrint(const s: string); override;
    function FormatValue(const v: TVal; const code: string): string; override;
  end;

implementation

uses StrUtils, DateUtils, uNumFmt, uCellFmt, uEditOps, uFill, uFilter, uSort, uXlsx, uVbaLib, uUndo, uCondFmt,
  uTable, uChart, uPivot, uProtect, uArray, uDates;

{$I uVbaRange.inc}
{$I uVbaSheets.inc}
{$I uVbaExtras.inc}
{$I uVbaObjects.inc}

{ Union keeps every area; Intersect the cells that all have }
function Combine(h: TExcelHost; union_: Boolean; const args: TVbaArgs): TVal;
var
  i, k, n: Integer;
  o: TRangeObj;
  areas: TAreas;
  g: TRange;
  sh: TSheet;
begin
  areas := nil;
  sh := nil;
  for i := 0 to High(args) do
  begin
    if args[i].V.K = vtMissing then continue;
    if not ((args[i].V.K = vtObj) and (args[i].V.O is TRangeObj)) then VbaFail(13, 'Union and Intersect take ranges');
    o := TRangeObj(args[i].V.O);
    if (sh <> nil) and (o.Sheet <> sh) then VbaFail(1004, 'The ranges are on different sheets');
    sh := o.Sheet;
    if union_ or (i = 0) then
      for k := 0 to High(o.Areas) do
      begin
        SetLength(areas, Length(areas) + 1);
        areas[High(areas)] := o.Areas[k];
      end
    else
    begin
      n := 0;
      for k := 0 to High(areas) do
      begin
        g := o.First;
        g.R1 := Max(g.R1, areas[k].R1);
        g.C1 := Max(g.C1, areas[k].C1);
        g.R2 := Min(g.R2, areas[k].R2);
        g.C2 := Min(g.C2, areas[k].C2);
        if (g.R1 <= g.R2) and (g.C1 <= g.C2) then
        begin
          areas[n] := g;
          Inc(n);
        end;
      end;
      SetLength(areas, n);
    end;
  end;
  if (sh = nil) or (Length(areas) = 0) then exit(VNothing);
  Result := VObj(TRangeObj.CreateAreas(h, sh, areas, rsCells));
end;

constructor TExcelHost.Create(book_: TWorkbook; calc_: TCalc; active_: TSheet);
begin
  Book := book_;
  Calc := calc_;
  Active := active_;
  Output := TStringList.Create;
  Ignored := TStringList.Create;
  Ignored.Sorted := True;
  Ignored.Duplicates := dupIgnore;
  FDirty := True;
end;

function TExcelHost.SortOf(sh: TSheet; auto_: Boolean): TVbaObject;
var
  i: Integer;
begin
  for i := 0 to High(FSorts) do
    if (TSortObj(FSorts[i]).Sheet = sh) and (TSortObj(FSorts[i]).Auto = auto_) then exit(FSorts[i]);
  Result := TSortObj.CreateSort(Self, sh, auto_);
  SetLength(FSorts, Length(FSorts) + 1);
  FSorts[High(FSorts)] := Result;
end;

destructor TExcelHost.Destroy;
var
  k: Integer;
begin
  for k := 0 to High(FGone) do FGone[k].Free;
  Output.Free;
  Ignored.Free;
  inherited Destroy;
end;

procedure TExcelHost.Wrote;
begin
  FDirty := True;
end;

procedure TExcelHost.Fresh;
begin
  if not FDirty then exit;
  Calc.Recalc;
  FDirty := False;
end;

function TExcelHost.Selection(sh: TSheet): TVbaSelection;
var
  i: Integer;
begin
  for i := 0 to High(FSel) do
    if FSel[i].Id = sh.SheetId then exit(FSel[i].Sel);
  SetLength(Result.Areas, 1);
  Result.Areas[0] := NormRange(1, 1, 1, 1);
  Result.ActR := 1;
  Result.ActC := 1;
end;

procedure TExcelHost.SetSelection(sh: TSheet; const s: TVbaSelection);
var
  i: Integer;
begin
  for i := 0 to High(FSel) do
    if FSel[i].Id = sh.SheetId then
    begin
      FSel[i].Sel := s;
      exit;
    end;
  SetLength(FSel, Length(FSel) + 1);
  FSel[High(FSel)].Id := sh.SheetId;
  FSel[High(FSel)].Sel := s;
end;

procedure TExcelHost.Note(const what: string);
begin
  Ignored.Add(what);
end;

procedure TExcelHost.DebugPrint(const s: string);
begin
  if Output.Count < 2000 then Output.Add(s);
end;

function TExcelHost.FormatValue(const v: TVal; const code: string): string;
var
  color, c: string;
begin
  c := code;
  case LowerCase(code) of
    'general number': exit(ToStr(v));
    'currency': c := '"$"#,##0.00';
    'fixed': c := '0.00';
    'standard': c := '#,##0.00';
    'percent': c := '0.00%';
    'scientific': c := '0.00E+00';
    'short date', 'general date': c := 'm/d/yyyy';
    'long date': c := 'dddd, mmmm d, yyyy';
    'medium date': c := 'd-mmm-yy';
    'short time': c := 'hh:mm';
    'yes/no': if ToBool(v) then exit('Yes') else exit('No');
  end;
  if (v.K = vtStr) and not IsNumberText(v.S, PDouble(@v.N)^) then
  begin
    if not TryTextToDate(v.S, PDouble(@v.N)^) then exit(v.S);
  end;
  { a macro's dates count from 1900 whatever the workbook does }
  Inc(MacroDates);
  if v.K = vtStr then Result := FormatByCode(v.N, c, color) else Result := FormatByCode(ToNum(v), c, color);
  Dec(MacroDates);
end;

{ WorksheetFunction.X: the formula function of the same name, worked out by the engine }
{ rows for columns; a plain list becomes a column }
function TExcelHost.Transposed(const v: TVal): TVal;
var
  from: TVal;
  a, b: TVbaArray;
  r, c, h, w: Integer;
begin
  from := v;
  if (from.K = vtObj) and (from.O is TRangeObj) then from := TRangeObj(from.O).Values(False);
  if from.K <> vtArray then exit(from);
  a := from.A;
  if Length(a.Len) > 2 then VbaFail(13, 'Transpose takes a list or a table');
  h := a.Len[0];
  if Length(a.Len) = 2 then w := a.Len[1] else w := 1;
  b := TVbaArray.Create(Pool);
  SetLength(b.Lo, 2);
  SetLength(b.Len, 2);
  b.Lo[0] := 1;
  b.Lo[1] := 1;
  if Length(a.Len) = 1 then
  begin
    b.Len[0] := h;
    b.Len[1] := 1;
  end
  else
  begin
    b.Len[0] := w;
    b.Len[1] := h;
  end;
  SetLength(b.Data, Length(a.Data));
  if Length(a.Len) = 1 then
    for r := 0 to h - 1 do b.Data[r] := a.Data[r]
  else
    for r := 0 to h - 1 do
      for c := 0 to w - 1 do b.Data[c * h + r] := a.Data[r * w + c];
  Result := VArr(b);
end;

function TExcelHost.WorksheetFunction_(const name: string; const args: TVbaArgs; raise_: Boolean): TVal;
var
  text: string;
  i, errPos: Integer;
  f: TFormula;
  r: TValue;

  function One(const v: TVal): string;
  var
    o: TRangeObj;
    k: Integer;
    a: TRange;
  begin
    case v.K of
      vtMissing: Result := '';
      vtNum, vtDate: Result := NumText(v.N);
      vtBool: if v.N <> 0 then Result := 'TRUE()' else Result := 'FALSE()';
      vtStr: Result := '"' + StringReplace(v.S, '"', '""', [rfReplaceAll]) + '"';
      vtEmpty: Result := '0';
      vtObj:
        begin
          if not (v.O is TRangeObj) then VbaFail(13, 'Type mismatch in a worksheet function');
          o := TRangeObj(v.O);
          Result := '';
          for k := 0 to High(o.Areas) do
          begin
            a := o.Areas[k];
            if k > 0 then Result := Result + ';';
            Result := Result + '''' + StringReplace(Book.Names[Book.IndexOf(o.Sheet)], '''', '''''', [rfReplaceAll]) + '''.' +
              ColName(a.C1) + IntToStr(a.R1);
            if (a.R2 <> a.R1) or (a.C2 <> a.C1) then Result := Result + ':' + ColName(a.C2) + IntToStr(a.R2);
          end;
        end;
      vtArray:
        begin
          Result := '';
          if Length(v.A.Data) > 250 then VbaFail(13, 'The array is too long for a worksheet function here');
          for k := 0 to High(v.A.Data) do
          begin
            if k > 0 then Result := Result + ';';
            Result := Result + One(v.A.Data[k]);
          end;
        end;
    else
      VbaFail(13, 'Type mismatch in a worksheet function');
    end;
  end;

begin
  { the one that gives a whole block back }
  if (name = 'transpose') and (Length(args) = 1) then exit(Transposed(args[0].V));
  text := '';
  for i := 0 to High(args) do
  begin
    if i > 0 then text := text + ';';
    text := text + One(args[i].V);
  end;
  text := '=' + UpperCase(name) + '(' + text + ')';
  if (Length(text) > 8000) or not CompileFormula(text, f, errPos) then
    VbaFail(438, 'WorksheetFunction.' + name + ' is not supported');
  try
    Fresh;
    r := Calc.EvalFormulaOn(Active, f);
  finally
    f.Free;
  end;
  case r.Kind of
    uFormula.vkStr: Result := VStr(r.Str);
    uFormula.vkNum: if r.IsBool then Result := VBool(r.Num <> 0) else Result := VNum(r.Num);
  else
    if raise_ then VbaFail(1004, 'Unable to get the ' + name + ' property of the WorksheetFunction class');
    Result := VNum(2042);
    Result.K := vtErr;
  end;
end;

function TExcelHost.Evaluated(sh: TSheet; const text: string): TVal;
var
  f: TFormula;
  r: uFormula.TValue;
  errPos: Integer;
  s: string;
begin
  try
    exit(VObj(RangeFromText(sh, text)));
  except
    on EVbaError do ;
  end;
  s := Trim(text);
  if (s <> '') and (s[1] = '=') then Delete(s, 1, 1);
  if (Length(s) > 8000) or not CompileFormula('=' + ExcelToOpenFormula(s), f, errPos) then
  begin
    Result := VNum(2029);
    Result.K := vtErr;
    exit;
  end;
  try
    Fresh;
    r := Calc.EvalFormulaOn(sh, f);
  finally
    f.Free;
  end;
  case r.Kind of
    uFormula.vkStr: Result := VStr(r.Str);
    uFormula.vkNum: if r.IsBool then Result := VBool(r.Num <> 0) else Result := VNum(r.Num);
  else
    begin
      Result := VNum(2015);
      Result.K := vtErr;
    end;
  end;
end;

function TExcelHost.SheetByName(const v: TVal): TSheet;
var
  p: TVal;
  i: Integer;
begin
  p := Plain(v);
  if p.K = vtStr then
  begin
    Result := Book.Find(p.S);
    if Result = nil then VbaFail(9, 'Subscript out of range: there is no sheet "' + p.S + '"');
  end
  else
  begin
    i := ToLong(p);
    if (i < 1) or (i > Book.Count) then VbaFail(9, 'Subscript out of range: there is no sheet ' + IntToStr(i));
    Result := Book[i - 1];
  end;
end;

function TExcelHost.Global(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
var
  i: Integer;
  o: TVbaObject;
begin
  Result := True;
  v := VEmpty;
  case name of
    'application': v := VObj(TAppObj.CreateApp(Self));
    'thisworkbook', 'activeworkbook': v := VObj(TBookObj.CreateBook_(Self));
    'activesheet': v := VObj(TSheetObj.CreateSheet(Self, Active));
    'worksheets', 'sheets':
      begin
        v := VObj(TSheetsObj.CreateSheets(Self));
        if Length(args) > 0 then v := VObj(TSheetObj.CreateSheet(Self, SheetByName(args[0].V)));
      end;
    'activewindow': v := VObj(TWindowObj.CreateWindow_(Self));
    'worksheetfunction': v := VObj(TFunctionsObj.CreateFunctions(Self, True));
    'range', 'cells', 'rows', 'columns':
      begin
        o := TSheetObj.CreateSheet(Self, Active);
        o.Get(name, args, v);
      end;
    'activecell':
      v := VObj(TRangeObj.CreateOne(Self, Active, Selection(Active).ActR, Selection(Active).ActC));
    'selection':
      v := VObj(TRangeObj.CreateAreas(Self, Active, Selection(Active).Areas, rsCells));
    'union', 'intersect': v := Combine(Self, name = 'union', args);
    'activechart': Result := BookMore(Self, name, args, v);
    'workbooks': VbaFail(70, 'A macro here works on its own workbook only: it cannot open or make others');
    'evaluate': v := Evaluated(Active, ToStr(Arg(args, 0)));
  else
    begin
      { a sheet called by the name macros know it by: Sheet1.Range("A1") }
      for i := 0 to Book.Count - 1 do
        if SameText(Book[i].Layout.CodeName, name) then
        begin
          v := VObj(TSheetObj.CreateSheet(Self, Book[i]));
          exit;
        end;
      Result := ExcelConstant(name, v);
    end;
  end;
end;

function TExcelHost.SetGlobal(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  r: TVal;
begin
  Result := False;
  { Range("A1") = 5, Cells(2, 3) = "x", ActiveCell = 1, Selection = 0 }
  case name of
    'range', 'cells', 'activecell', 'selection', 'rows', 'columns':
      if Global(name, args, r) and (r.K = vtObj) then Result := r.O.Put('value', nil, v);
  end;
end;

function TExcelHost.RangeArg(sh: TSheet; const g: TRange): TVal;
begin
  Result := VObj(TRangeObj.CreateAreas(Self, sh, [g], rsCells));
end;

function TExcelHost.SheetArg(sh: TSheet): TVal;
begin
  Result := VObj(TSheetObj.CreateSheet(Self, sh));
end;

end.
