{ The Range object and the objects for the look of its cells (included by uVbaExcel) }

const
  MaxCells = 200000;              { the most one statement goes through }

  xlUp = -4162;
  xlDown = -4121;
  xlToLeft = -4159;
  xlToRight = -4161;
  xlCenter = -4108;
  xlLeft = -4131;
  xlRight = -4152;
  xlTop = -4160;
  xlBottom = -4107;
  xlJustify = -4130;
  xlGeneral = 1;
  xlNone = -4142;
  xlAutomatic = -4105;
  xlContext = -5002;
  xlHorizontal = -4128;

function ExcelConstant(const name: string; out v: TVal): Boolean;
type
  TC = record N: string; V: Integer; end;
const
  Names: array[0..184] of TC = (
    (N: 'xlcolumnclustered'; V: 51), (N: 'xlcolumnstacked'; V: 52), (N: 'xlcolumnstacked100'; V: 53), (N: 'xlbarclustered'; V: 57), (N: 'xlbarstacked'; V: 58), 
    (N: 'xlbarstacked100'; V: 59), (N: 'xlline'; V: 4), (N: 'xllinemarkers'; V: 65), (N: 'xllinestacked'; V: 63), (N: 'xllinemarkersstacked'; V: 66), 
    (N: 'xlpie'; V: 5), (N: 'xlpieexploded'; V: 69), (N: 'xlarea'; V: 1), (N: 'xlareastacked'; V: 76), (N: 'xlareastacked100'; V: 77), 
    (N: 'xlxyscatter'; V: -4169), (N: 'xlxyscatterlines'; V: 74), (N: 'xlxyscatterlinesnomarkers'; V: 75), (N: 'xlxyscattersmooth'; V: 72), (N: 'xlxyscattersmoothnomarkers'; V: 73), 
    (N: 'xldoughnut'; V: -4120), (N: 'xlradar'; V: -4151), (N: 'xlradarfilled'; V: 81), (N: 'xlbubble'; V: 15), (N: 'xlstockhlc'; V: 88), 
    (N: 'xlstockohlc'; V: 89), (N: 'xl3dcolumn'; V: -4100), (N: 'xl3dcolumnclustered'; V: 54), (N: 'xl3dcolumnstacked'; V: 55), (N: 'xl3dcolumnstacked100'; V: 56), 
    (N: 'xl3dbarclustered'; V: 60), (N: 'xl3dline'; V: -4101), (N: 'xl3dpie'; V: -4102), (N: 'xl3darea'; V: -4098), (N: 'xlcategory'; V: 1), 
    (N: 'xlprimary'; V: 1), (N: 'xlsecondary'; V: 2), (N: 'xllegendpositionbottom'; V: -4107), (N: 'xllegendpositionright'; V: -4152), (N: 'xllegendpositiontop'; V: -4160), 
    (N: 'xllegendpositionleft'; V: -4131), (N: 'xllocationasobject'; V: 2), (N: 'xldatabase'; V: 1), (N: 'xlrowfield'; V: 1), (N: 'xlcolumnfield'; V: 2), 
    (N: 'xlpagefield'; V: 3), (N: 'xldatafield'; V: 4), (N: 'xlhidden'; V: 0), (N: 'xlsum'; V: -4157), (N: 'xlcount'; V: -4112), 
    (N: 'xlcountnums'; V: -4113), (N: 'xlaverage'; V: -4106), (N: 'xlmax'; V: -4136), (N: 'xlmin'; V: -4139), (N: 'xlpivottableversion10'; V: 1), 
    (N: 'xlpivottableversion12'; V: 3), (N: 'xlpivottableversion14'; V: 4), (N: 'xlpivottableversion15'; V: 5), (N: 'xltabularrow'; V: 1), (N: 'xloutlinerow'; V: 2), 
    (N: 'xlcompactrow'; V: 0), (N: 'xlsrcrange'; V: 1), (N: 'xltotalscalculationsum'; V: 1), (N: 'xltotalscalculationaverage'; V: 2), (N: 'xltotalscalculationcount'; V: 3), 
    (N: 'xltotalscalculationmin'; V: 5), (N: 'xltotalscalculationmax'; V: 6), (N: 'xlsummaryabove'; V: 0), (N: 'xlsummarybelow'; V: 1), (N: 'xlsummaryonleft'; V: -4131), 
    (N: 'xlsummaryonright'; V: -4152), (N: 'xlrows'; V: 1), (N: 'xlcolumns'; V: 2), (N: 'xlvalue'; V: 2), 
    (N: 'xledgeleft'; V: 7), (N: 'xledgetop'; V: 8), (N: 'xledgebottom'; V: 9), (N: 'xledgeright'; V: 10), (N: 'xlinsidevertical'; V: 11),
    (N: 'xlinsidehorizontal'; V: 12), (N: 'xlfilldefault'; V: 0), (N: 'xlcelltypevisible'; V: 12), (N: 'xlshiftdown'; V: -4121), (N: 'xlshiftup'; V: -4162),
    (N: 'xlshifttoright'; V: -4161), (N: 'xlshifttoleft'; V: -4159), (N: 'xlup'; V: xlUp), (N: 'xldown'; V: xlDown), (N: 'xltoleft'; V: xlToLeft), (N: 'xltoright'; V: xlToRight),
    (N: 'xlcenter'; V: xlCenter), (N: 'xlleft'; V: xlLeft), (N: 'xlright'; V: xlRight), (N: 'xltop'; V: xlTop),
    (N: 'xlbottom'; V: xlBottom), (N: 'xljustify'; V: xlJustify), (N: 'xlgeneral'; V: xlGeneral), (N: 'xlnone'; V: xlNone),
    (N: 'xlautomatic'; V: xlAutomatic), (N: 'xlcontext'; V: xlContext), (N: 'xlhorizontal'; V: xlHorizontal),
    (N: 'xlformatfromleftorabove'; V: 0), (N: 'xlformatfromrightorbelow'; V: 1), (N: 'xland'; V: 1), (N: 'xlor'; V: 2),
    (N: 'xlfiltervalues'; V: 7), (N: 'xlwhole'; V: 1), (N: 'xlpart'; V: 2), (N: 'xlvalues'; V: -4163),
    (N: 'xlformulas'; V: -4123), (N: 'xlbyrows'; V: 1), (N: 'xlbycolumns'; V: 2), (N: 'xlnext'; V: 1),
    (N: 'xlprevious'; V: 2), (N: 'xlpasteall'; V: -4104), (N: 'xlpastevalues'; V: -4163), (N: 'xlpasteformats'; V: -4122), (N: 'xlpastecolumnwidths'; V: 8), (N: 'xlpasteformulasandnumberformats'; V: 11), (N: 'xlpastevaluesandnumberformats'; V: 12),
    (N: 'xlpasteformulas'; V: -4123), (N: 'xlascending'; V: 1), (N: 'xldescending'; V: 2), (N: 'xlyes'; V: 1),
    (N: 'xlno'; V: 2), (N: 'xlguess'; V: 0), (N: 'xlcontinuous'; V: 1), (N: 'xlthin'; V: 2), (N: 'xlmedium'; V: -4138),
    (N: 'xlthick'; V: 4), (N: 'xlhairline'; V: 1), (N: 'xlsolid'; V: 1), (N: 'xlcalculationautomatic'; V: -4105),
    (N: 'xlcalculationmanual'; V: -4135), (N: 'xlsheetvisible'; V: -1), (N: 'xlsheethidden'; V: 0),
    (N: 'xlsheetveryhidden'; V: 2), (N: 'xlsortonvalues'; V: 0), (N: 'xlsortnormal'; V: 0), (N: 'xltoptobottom'; V: 1),
    (N: 'xlpinyin'; V: 1), (N: 'xlsortcolumns'; V: 1), (N: 'xllefttoright'; V: 2), (N: 'xlsortrows'; V: 2), (N: 'xlstroke'; V: 2),
    (N: 'xlsorttextasnumbers'; V: 1), (N: 'xlsortoncellcolor'; V: 1),
    (N: 'xlvalidateinputonly'; V: 0), (N: 'xlvalidatewholenumber'; V: 1), (N: 'xlvalidatedecimal'; V: 2),
    (N: 'xlvalidatelist'; V: 3), (N: 'xlvalidatedate'; V: 4), (N: 'xlvalidatetime'; V: 5), (N: 'xlvalidatetextlength'; V: 6), (N: 'xlvalidatecustom'; V: 7),
    (N: 'xlvalidalertstop'; V: 1), (N: 'xlvalidalertwarning'; V: 2), (N: 'xlvalidalertinformation'; V: 3), (N: 'xlcellvalue'; V: 1),
    (N: 'xlexpression'; V: 2), (N: 'xlblankscondition'; V: 10), (N: 'xlnoblankscondition'; V: 13), (N: 'xlbetween'; V: 1), (N: 'xlnotbetween'; V: 2),
    (N: 'xlequal'; V: 3), (N: 'xlnotequal'; V: 4), (N: 'xlgreater'; V: 5), (N: 'xlless'; V: 6), (N: 'xlgreaterequal'; V: 7), (N: 'xllessequal'; V: 8),
    (N: 'xlportrait'; V: 1), (N: 'xllandscape'; V: 2),
    (N: 'xldelimited'; V: 1), (N: 'xlfixedwidth'; V: 2), (N: 'xldoublequote'; V: 1), (N: 'xlsinglequote'; V: 2),
    (N: 'xltextqualifierdoublequote'; V: 1), (N: 'xltextqualifiersinglequote'; V: 2), (N: 'xltextqualifiernone'; V: -4142),
    (N: 'xlgeneralformat'; V: 1), (N: 'xltextformat'; V: 2), (N: 'xlmdyformat'; V: 3), (N: 'xldmyformat'; V: 4), (N: 'xlymdformat'; V: 5),
    (N: 'xlskipcolumn'; V: 9));
var
  i: Integer;
begin
  for i := 0 to High(Names) do
    if Names[i].N = name then
    begin
      v := VNum(Names[i].V);
      exit(True);
    end;
  v := VEmpty;
  Result := False;
end;

type
  TRangeShape = (rsCells, rsRows, rsCols);
  TAreas = array of TRange;

  TRangeObj = class(TVbaObject)
  public
    Host: TExcelHost;
    Sheet: TSheet;
    Areas: TAreas;
    Shape: TRangeShape;           { what Count and For Each count }
    constructor CreateAreas(h: TExcelHost; sh: TSheet; const a: array of TRange; shape_: TRangeShape);
    constructor CreateOne(h: TExcelHost; sh: TSheet; r, c: Integer);
    constructor CreateBlock(h: TExcelHost; sh: TSheet; r1, c1, r2, c2: Integer);
    function First: TRange;
    function CellCount: Int64;
    function Single: Boolean;
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
    function Part(i: Integer; j: Integer = -1): TRangeObj;
    function Address_(rowAbs, colAbs: Boolean): string;
    function ValueAt(r, c: Integer): TVal;
    function FormulaAt(r, c: Integer): string;
    procedure WriteAt(r, c: Integer; const v: TVal);
    procedure WriteFormulaAt(r, c: Integer; f: string);
    { the area as far as there is anything to work on: whole rows and columns stop at the last used cell }
    function Clipped(const a: TRange; styling: Boolean): TRange;
    procedure SetValues(const v: TVal; asFormula, r1c1: Boolean);
    function Values(formulas: Boolean): TVal;
    procedure Restyle(const what: string; const v: TVal);
    function Look(const what: string): TVal;
    procedure SelectIt;
    procedure InsertOrDelete(insert_: Boolean; const args: TVbaArgs);
    { Insert while something is cut or copied: the cells go in at this place }
    procedure InsertClip;
    { what was cut goes to the top left of this range }
    procedure MoveHere(from: TSheet; const g: TRange);
    function EndOf(dir: Integer): TRangeObj;
    function CurrentRegion: TRangeObj;
    procedure CopyTo(dst: TRangeObj; what: Integer; transpose: Boolean = False);
    function VisibleCells: TVal;
    procedure AutoFill_(dst: TRangeObj);
    procedure AutoFilter_(const args: TVbaArgs);
    procedure Sort_(const args: TVbaArgs);
    function NameOfRange: string;
    procedure RemoveDuplicates_(const args: TVbaArgs);
    procedure TextToColumns_(const args: TVbaArgs);
    { the rows of d in the order of the key columns; rows that are hidden stay where they are }
    procedure SortRows(const d: TRange; const keys: array of Integer; const down: array of Boolean);
    function Find_(const args: TVbaArgs): TVal;
    procedure Replace_(const args: TVbaArgs);
    procedure Merge_(across: Boolean);
    procedure UnMerge_;
    procedure AutoFit_;
    procedure ArrayFormula_(const text: string);
  end;

  { Font, Interior and Borders of a range }
  TLookObj = class(TVbaObject)
    Range: TRangeObj;
    Part: string;                 { 'font', 'interior' or 'borders' }
    Edge: Integer;                { borders: the xlEdge asked for, 0 all }
    constructor CreateLook(r: TRangeObj; const part_: string; edge_: Integer);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

function RangeMore(r: TRangeObj; const name: string; const args: TVbaArgs; out v: TVal): Boolean; forward;

type
  TCommentObj = class(TVbaObject)
    Range: TRangeObj;
    constructor CreateComment(r: TRangeObj);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TNamesObj = class(TVbaObject)
    Host: TExcelHost;
    constructor CreateNames(h: TExcelHost);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Items(out list: TVals): Boolean; override;
  end;

  TNameObj = class(TVbaObject)
    Host: TExcelHost;
    Name: string;
    constructor CreateName(h: TExcelHost; const name_: string);
    function TypeName: string; override;
    function Get(const name_: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name_: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TPageSetupObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    function PageNow: TPageSetup;
    function Part(const name: string): string;
    function PutPage(const name: string; const v: TVal): Boolean;
    constructor CreateSetup(h: TExcelHost; sh: TSheet);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TCondsObj = class(TVbaObject)
    Range: TRangeObj;
    constructor CreateConds(r: TRangeObj);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
  end;

  TCondObj = class(TVbaObject)
    Host: TExcelHost;
    Sheet: TSheet;
    Index: Integer;
    constructor CreateCond(h: TExcelHost; sh: TSheet; index_: Integer);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  { Font and Interior of a format condition }
  TCondLookObj = class(TVbaObject)
    Cond: TCondObj;
    Part: string;
    constructor CreatePart(c: TCondObj; const part_: string);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

  TValidationObj = class(TVbaObject)
    Range: TRangeObj;
    constructor CreateValidation(r: TRangeObj);
    function TypeName: string; override;
    function Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean; override;
    function Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean; override;
  end;

procedure SetRangeName(h: TExcelHost; const name: string; sh: TSheet; const g: TRange); forward;
function NameRange(h: TExcelHost; const name: string; out sh: TSheet; out g: TRange): Boolean; forward;
procedure DeleteConds(sh: TSheet; const g: TRange); forward;
procedure DeleteSheet_(h: TExcelHost; sh: TSheet); forward;
procedure MoveSheet_(h: TExcelHost; sh: TSheet; const args: TVbaArgs); forward;
procedure CopySheet_(h: TExcelHost; sh: TSheet; const args: TVbaArgs); forward;
function TSheetObj_(h: TExcelHost; sh: TSheet): TVbaObject; forward;
{ the members uVbaObjects adds }
function SheetMore(h: TExcelHost; sh: TSheet; const name: string; const args: TVbaArgs; out v: TVal): Boolean; forward;
function BookMore(h: TExcelHost; const name: string; const args: TVbaArgs; out v: TVal): Boolean; forward;
procedure UsedEnd(sh: TSheet; var r, c: Integer); forward;
function ColumnArg(const v: TVal): Integer; forward;
procedure ClearCut(sh: TSheet; const g: TRange; dst: TRangeObj); forward;
function FromR1C1(const f: string; row, col: Integer): string; forward;
function ToR1C1(const f: string; row, col: Integer): string; forward;

{ ---- addresses ---- }

{ $A$1, A, or 1: column and row, 0 for the one left out }
function ParseEnd(const s: string; out r, c: Integer): Boolean;
var
  i: Integer;
  x: string;
begin
  x := UpperCase(StringReplace(Trim(s), '$', '', [rfReplaceAll]));
  r := 0;
  c := 0;
  i := 1;
  while (i <= Length(x)) and (x[i] in ['A'..'Z']) and (c <= HardMaxCol) do
  begin
    c := c * 26 + Ord(x[i]) - 64;
    Inc(i);
  end;
  if i <= Length(x) then
  begin
    if not (x[i] in ['0'..'9']) then exit(False);
    r := StrToIntDef(Copy(x, i, MaxInt), 0);
    if r < 1 then exit(False);
  end;
  Result := ((r > 0) or (c > 0)) and (r <= MaxRow) and (c <= MaxCol);
end;

function ParseArea(const s: string; out a: TRange): Boolean;
var
  p, r1, c1, r2, c2: Integer;
begin
  Result := False;
  p := Pos(':', s);
  if p = 0 then
  begin
    if not ParseEnd(s, r1, c1) or (r1 = 0) or (c1 = 0) then exit;
    r2 := r1;
    c2 := c1;
  end
  else
  begin
    if not ParseEnd(Copy(s, 1, p - 1), r1, c1) or not ParseEnd(Copy(s, p + 1, MaxInt), r2, c2) then exit;
    if (r1 = 0) and (r2 = 0) then begin r1 := 1; r2 := MaxRow; end
    else if (c1 = 0) and (c2 = 0) then begin c1 := 1; c2 := MaxCol; end
    else if (r1 = 0) or (r2 = 0) or (c1 = 0) or (c2 = 0) then exit;
  end;
  a := NormRange(r1, c1, r2, c2);
  Result := True;
end;

function TExcelHost.RangeFromText(sh: TSheet; const s: string): TVbaObject;
var
  parts: TStringArray;
  i, p: Integer;
  t, name: string;
  areas: TAreas;
  a: TRange;
  on_, named: TSheet;
  shape: TRangeShape;
begin
  t := Trim(s);
  on_ := sh;
  p := LastDelimiter('!', t);
  if p > 0 then
  begin
    name := Copy(t, 1, p - 1);
    if (Length(name) >= 2) and (name[1] = '''') then name := StringReplace(Copy(name, 2, Length(name) - 2), '''''', '''', [rfReplaceAll]);
    on_ := SheetByName(VStr(name));
    t := Copy(t, p + 1, MaxInt);
  end;
  if Length(t) > 1000 then VbaFail(1004, 'Range: the address is too long');
  parts := t.Split([',']);
  areas := nil;
  shape := rsCells;
  { Table1[Amount] }
  if (Pos('[', s) > 0) and Book.ResolveTable(sh, 1, 1, Trim(s), named, a) then
    exit(TRangeObj.CreateAreas(Self, named, [a], rsCells));
  for i := 0 to High(parts) do
  begin
    if not ParseArea(Trim(parts[i]), a) then
    begin
      if not Book.FindName(on_, Trim(parts[i]), named, a) then VbaFail(1004, 'There is no range "' + parts[i] + '"');
      on_ := named;
    end;
    SetLength(areas, Length(areas) + 1);
    areas[High(areas)] := a;
  end;
  if Length(areas) = 0 then VbaFail(1004, 'Range: an empty address');
  Result := TRangeObj.CreateAreas(Self, on_, areas, shape);
end;

constructor TRangeObj.CreateAreas(h: TExcelHost; sh: TSheet; const a: array of TRange; shape_: TRangeShape);
var
  i: Integer;
begin
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  Shape := shape_;
  SetLength(Areas, Length(a));
  for i := 0 to High(a) do Areas[i] := a[i];
end;

constructor TRangeObj.CreateBlock(h: TExcelHost; sh: TSheet; r1, c1, r2, c2: Integer);
begin
  if (r1 < 1) or (c1 < 1) or (r2 > MaxRow) or (c2 > MaxCol) or (r2 < r1) or (c2 < c1) then
    VbaFail(1004, 'The range is off the sheet');
  inherited Create(h.Pool);
  Host := h;
  Sheet := sh;
  SetLength(Areas, 1);
  Areas[0] := NormRange(r1, c1, r2, c2);
end;

constructor TRangeObj.CreateOne(h: TExcelHost; sh: TSheet; r, c: Integer);
begin
  CreateBlock(h, sh, r, c, r, c);
end;

function TRangeObj.First: TRange;
begin
  Result := Areas[0];
end;

function TRangeObj.CellCount: Int64;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to High(Areas) do
    Inc(Result, Int64(Areas[i].R2 - Areas[i].R1 + 1) * (Areas[i].C2 - Areas[i].C1 + 1));
end;

function TRangeObj.Single: Boolean;
begin
  Result := (Length(Areas) = 1) and (Areas[0].R1 = Areas[0].R2) and (Areas[0].C1 = Areas[0].C2);
end;

function TRangeObj.TypeName: string;
begin
  Result := 'Range';
end;

{ Cells(i) goes along the rows; Cells(row, column) is from the top left, and may reach outside the range }
function TRangeObj.Part(i: Integer; j: Integer): TRangeObj;
var
  a: TRange;
  w: Integer;
begin
  a := First;
  w := a.C2 - a.C1 + 1;
  if j >= 0 then exit(TRangeObj.CreateOne(Host, Sheet, a.R1 + i - 1, a.C1 + j - 1));
  case Shape of
    rsRows:
      begin
        Result := TRangeObj.CreateBlock(Host, Sheet, a.R1 + i - 1, a.C1, a.R1 + i - 1, a.C2);
        Result.Shape := rsRows;
      end;
    rsCols:
      begin
        Result := TRangeObj.CreateBlock(Host, Sheet, a.R1, a.C1 + i - 1, a.R2, a.C1 + i - 1);
        Result.Shape := rsCols;
      end;
  else
    if i < 1 then VbaFail(1004, 'The range is off the sheet');
    Result := TRangeObj.CreateOne(Host, Sheet, a.R1 + (i - 1) div w, a.C1 + (i - 1) mod w);
  end;
end;

function TRangeObj.Items(out list: TVals): Boolean;
var
  i, n, k, r, c: Integer;
  a: TRange;
begin
  Result := True;
  if Shape <> rsCells then
  begin
    a := First;
    if Shape = rsRows then n := a.R2 - a.R1 + 1 else n := a.C2 - a.C1 + 1;
    if n > MaxCells then VbaFail(7, 'Too many to go through');
    SetLength(list, n);
    for i := 0 to n - 1 do list[i] := VObj(Part(i + 1));
    exit;
  end;
  if CellCount > MaxCells then VbaFail(7, 'For Each: too many cells (name a smaller range)');
  SetLength(list, CellCount);
  n := 0;
  for k := 0 to High(Areas) do
    for r := Areas[k].R1 to Areas[k].R2 do
      for c := Areas[k].C1 to Areas[k].C2 do
      begin
        list[n] := VObj(TRangeObj.CreateOne(Host, Sheet, r, c));
        Inc(n);
      end;
end;

function TRangeObj.Address_(rowAbs, colAbs: Boolean): string;
var
  i: Integer;
  a: TRange;

  function Col(c: Integer): string;
  begin
    if colAbs then Result := '$' + ColName(c) else Result := ColName(c);
  end;

  function Row(r: Integer): string;
  begin
    if rowAbs then Result := '$' + IntToStr(r) else Result := IntToStr(r);
  end;

begin
  Result := '';
  for i := 0 to High(Areas) do
  begin
    a := Areas[i];
    if i > 0 then Result := Result + ',';
    if (a.R1 = 1) and (a.R2 >= MaxRow) then Result := Result + Col(a.C1) + ':' + Col(a.C2)
    else if (a.C1 = 1) and (a.C2 >= MaxCol) then Result := Result + Row(a.R1) + ':' + Row(a.R2)
    else
    begin
      Result := Result + Col(a.C1) + Row(a.R1);
      if (a.R1 <> a.R2) or (a.C1 <> a.C2) then Result := Result + ':' + Col(a.C2) + Row(a.R2);
    end;
  end;
end;

{ ---- values ---- }

function TRangeObj.ValueAt(r, c: Integer): TVal;
var
  cell: TCell;
  t: TValue;
  d: Double;
  text: string;
  prefix: Char;
  code: string;
begin
  cell := Sheet.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit(VEmpty);
  if cell.Formula <> nil then
  begin
    Host.Fresh;
    t := cell.Val;
  end
  else
  begin
    if IsLabel(cell) then
    begin
      TextOf(cell, prefix, text);
      exit(VStr(text));
    end;
    t := CellValueOf(cell);
  end;
  case t.Kind of
    uFormula.vkStr: Result := VStr(t.Str);
    uFormula.vkNum:
      if t.IsBool then Result := VBool(t.Num <> 0)
      else
      begin
        code := Sheet.Layout.StyleOf(r, c).NumFmt;
        if (code <> '') and IsDateCode(code) then Result := VDateV(t.Num + DateShift) else Result := VNum(t.Num);
      end;
  else
    begin
      Result := VNum(2042);
      Result.K := vtErr;
    end;
  end;
end;

function TRangeObj.FormulaAt(r, c: Integer): string;
var
  cell: TCell;
  v: TVal;
begin
  cell := Sheet.Find(r, c);
  if (cell = nil) or (cell.Raw = '') then exit('');
  if cell.Formula <> nil then exit('=' + OpenToExcelFormula(Copy(cell.Raw, 2, MaxInt)));
  v := ValueAt(r, c);
  if v.K in [vtNum, vtDate] then Result := NumText(v.N) else Result := ToStr(v);
end;

procedure TRangeObj.WriteFormulaAt(r, c: Integer; f: string);
var
  cell: TCell;
begin
  if (Length(f) > 0) and (f[1] = '=') then
  begin
    cell := Sheet.Put(r, c, '=' + ExcelToOpenFormula(Copy(f, 2, MaxInt)));
    if cell.Formula = nil then
    begin
      Sheet.Remove(r, c);
      if (Pos('[', f) > 0) and (Pos('.xls', LowerCase(f)) > 0) then
        VbaFail(1004, 'A formula that reads another workbook is not supported');
      VbaFail(1004, 'The formula is not understood: ' + Copy(f, 1, 80));
    end;
    Host.Wrote;
  end
  else
    WriteAt(r, c, VStr(f));
end;

procedure TRangeObj.WriteAt(r, c: Integer; const v: TVal);
var
  d: Double;
  s: TCellStyle;
  p: TVal;

  procedure NeedFormat(const code: string);
  begin
    s := Sheet.Layout.StyleOf(r, c);
    if s.NumFmt = '' then
    begin
      s.NumFmt := code;
      Sheet.Layout.SetStyle(r, c, s);
    end;
  end;

begin
  p := Plain(v);
  case p.K of
    vtEmpty, vtNull, vtMissing: Sheet.Remove(r, c);
    vtNum: Sheet.Put(r, c, NumText(p.N));
    vtBool: if p.N <> 0 then Sheet.Put(r, c, '=TRUE()') else Sheet.Put(r, c, '=FALSE()');
    vtDate:
      begin
        { a macro's date is in the count from 1900 }
        Sheet.Put(r, c, NumText(p.N - DateShift));
        if Frac(p.N) = 0 then NeedFormat('yyyy-mm-dd') else NeedFormat('yyyy-mm-dd hh:mm');
      end;
    vtErr: Sheet.Put(r, c, '=#N/A');
    vtStr:
      { text is taken as typing would take it: a number, a formula, else text }
      if p.S = '' then Sheet.Remove(r, c)
      else if p.S[1] = '=' then begin WriteFormulaAt(r, c, p.S); exit; end
      else if (p.S[1] in ['0'..'9', '-', '.']) and IsNumberText(p.S, d) then Sheet.Put(r, c, NumText(d))
      else if p.S[1] = '''' then Sheet.Put(r, c, p.S)
      else if (p.S[1] in ['0'..'9']) and TryTextToDate(p.S, d) then
      begin
        Sheet.Put(r, c, NumText(d));
        NeedFormat('yyyy-mm-dd');
      end
      else Sheet.Put(r, c, '''' + p.S);
  else
    VbaFail(13, 'Type mismatch: this cannot be put in a cell');
  end;
  Host.Wrote;
end;

function TRangeObj.Clipped(const a: TRange; styling: Boolean): TRange;
var
  maxR, maxC: Integer;

  procedure Visit(r, c: Integer);
  begin
    if r > maxR then maxR := r;
    if c > maxC then maxC := c;
  end;

var
  k: Int64;
begin
  Result := a;
  if (a.R2 < MaxRow) and (a.C2 < MaxCol) then exit;
  maxR := 1;
  maxC := 1;
  UsedEnd(Sheet, maxR, maxC);
  if styling then
    for k in Sheet.Layout.StyledKeys do Visit(k shr 16, k and $FFFF);
  if a.R2 >= MaxRow then Result.R2 := Max(a.R1, Min(a.R2, maxR));
  if a.C2 >= MaxCol then Result.C2 := Max(a.C1, Min(a.C2, maxC));
end;

{ a value, an array of rows and columns, or a formula whose references move along from cell to cell }
procedure TRangeObj.SetValues(const v: TVal; asFormula, r1c1: Boolean);
var
  k, r, c, i, j: Integer;
  a: TRange;
  p: TVal;
  f: string;
  total: Int64;
begin
  if (v.K = vtObj) and (v.O is TRangeObj) then p := TRangeObj(v.O).Values(False) else p := Plain(v);
  total := 0;
  for k := 0 to High(Areas) do
  begin
    a := Areas[k];
    if (p.K = vtEmpty) or ((p.K = vtStr) and (p.S = '')) then a := Clipped(a, False);
    Inc(total, Int64(a.R2 - a.R1 + 1) * (a.C2 - a.C1 + 1));
    if total > MaxCells then VbaFail(7, 'Too many cells to set at once');
    for r := a.R1 to a.R2 do
      for c := a.C1 to a.C2 do
        if p.K = vtArray then
        begin
          i := r - a.R1;
          j := c - a.C1;
          if Length(p.A.Len) = 1 then
          begin
            { a list fills along a row }
            if j < p.A.Len[0] then WriteAt(r, c, p.A.Data[j]) else WriteAt(r, c, VStr('#N/A'));
          end
          else if (Length(p.A.Len) = 2) and (i < p.A.Len[0]) and (j < p.A.Len[1]) then
            WriteAt(r, c, p.A.Data[i * p.A.Len[1] + j])
          else
            WriteAt(r, c, VStr('#N/A'));
        end
        else if asFormula and (p.K = vtStr) and (p.S <> '') and (p.S[1] = '=') then
        begin
          f := p.S;
          if r1c1 then f := FromR1C1(f, r, c)
          else if (r <> a.R1) or (c <> a.C1) then
            f := '=' + OpenToExcelFormula(Copy(OffsetFormula('=' + ExcelToOpenFormula(Copy(f, 2, MaxInt)), r - a.R1, c - a.C1), 2, MaxInt));
          WriteFormulaAt(r, c, f);
        end
        else
          WriteAt(r, c, p);
  end;
end;

function TRangeObj.Values(formulas: Boolean): TVal;
var
  a: TRange;
  arr: TVbaArray;
  r, c, n: Integer;
begin
  a := First;
  if (a.R1 = a.R2) and (a.C1 = a.C2) then
  begin
    if formulas then exit(VStr(FormulaAt(a.R1, a.C1)));
    exit(ValueAt(a.R1, a.C1));
  end;
  a := Clipped(a, False);
  if Int64(a.R2 - a.R1 + 1) * (a.C2 - a.C1 + 1) > MaxCells then VbaFail(7, 'Too many cells to read at once');
  arr := TVbaArray.Create(Host.Pool);
  SetLength(arr.Lo, 2);
  SetLength(arr.Len, 2);
  arr.Lo[0] := 1;
  arr.Lo[1] := 1;
  arr.Len[0] := a.R2 - a.R1 + 1;
  arr.Len[1] := a.C2 - a.C1 + 1;
  SetLength(arr.Data, arr.Len[0] * arr.Len[1]);
  n := 0;
  for r := a.R1 to a.R2 do
    for c := a.C1 to a.C2 do
    begin
      if formulas then arr.Data[n] := VStr(FormulaAt(r, c)) else arr.Data[n] := ValueAt(r, c);
      Inc(n);
    end;
  Result := VArr(arr);
end;

{ ---- the look ---- }

{ VBA colours are blue, green, red from the high byte down; ours are red first }
function SwapColor(c: Int64): Integer;
begin
  Result := Integer(((c and $FF) shl 16) or (c and $FF00) or ((c shr 16) and $FF));
end;

function PaletteColor(i: Integer): Integer;
const
  P: array[1..16] of Integer = ($000000, $FFFFFF, $FF0000, $00FF00, $0000FF, $FFFF00, $FF00FF, $00FFFF,
    $800000, $008000, $000080, $808000, $800080, $008080, $C0C0C0, $808080);
begin
  if (i = xlNone) or (i = xlAutomatic) then exit(-1);
  if (i < 1) or (i > 16) then VbaFail(9, 'ColorIndex: only the first 16 colours are known here');
  Result := P[i];
end;

procedure SetEdgeOf(var s: TCellStyle; j: Integer; const what: string; n: Int64);
begin
  case what of
    'bordersline':
      if n = xlNone then s.Borders[j].Kind := bkNone
      else if s.Borders[j].Kind = bkNone then
      begin
        s.Borders[j].Kind := bkThin;
        s.Borders[j].Color := -1;
      end;
    'bordersweight':
      if n = -4138 then s.Borders[j].Kind := bkMedium
      else if n = 4 then s.Borders[j].Kind := bkThick
      else if n = 1 then s.Borders[j].Kind := bkHair
      else s.Borders[j].Kind := bkThin;
    'borderscolor': s.Borders[j].Color := SwapColor(n);
  end;
end;

procedure TRangeObj.Restyle(const what: string; const v: TVal);
var
  k, r, c, i, edge: Integer;
  a: TRange;
  s: TCellStyle;
  n: Int64;
  total: Int64;
  p: TVal;

begin
  Host.CheckSheet(Sheet);
  p := Plain(v);
  if p.K in [vtStr] then n := 0 else n := ToLong(p);
  edge := 0;
  total := 0;
  for k := 0 to High(Areas) do
  begin
    a := Clipped(Areas[k], True);
    Inc(total, Int64(a.R2 - a.R1 + 1) * (a.C2 - a.C1 + 1));
    if total > MaxCells then VbaFail(7, 'Too many cells to format at once');
    for r := a.R1 to a.R2 do
      for c := a.C1 to a.C2 do
      begin
        s := Sheet.Layout.StyleOf(r, c);
        case what of
          'bold': s.Bold := ToBool(p);
          'italic': s.Italic := ToBool(p);
          'underline': s.Underline := not (p.K in [vtBool, vtNum]) or ((n <> 0) and (n <> xlNone));
          'strikethrough': s.Strike := ToBool(p);
          'size': s.FontSize := Max(1, Min(400, ToNum(p)));
          'name': s.FontName := ToStr(p);
          'fontcolor': s.FontColor := SwapColor(n);
          'fontcolorindex': s.FontColor := PaletteColor(n);
          'backcolor': s.BackColor := SwapColor(n);
          'backcolorindex': s.BackColor := PaletteColor(n);
          'pattern': if n = xlNone then s.BackColor := -1;
          'horizontalalignment':
            if n = xlCenter then s.HAlign := haCenter
            else if n = xlLeft then s.HAlign := haLeft
            else if n = xlRight then s.HAlign := haRight
            else if n = xlJustify then s.HAlign := haJustify
            else s.HAlign := haGeneral;
          'verticalalignment':
            if n = xlTop then s.VAlign := vaTop
            else if n = xlCenter then s.VAlign := vaMiddle
            else s.VAlign := vaBottom;
          'wraptext': s.Wrap := ToBool(p);
          'locked': s.Unlocked := not ToBool(p);
          'formulahidden': s.HideFormula := ToBool(p);
          'indentlevel': s.Indent := Max(0, Min(15, n));
          'numberformat':
            if SameText(ToStr(p), 'General') then s.NumFmt := '' else s.NumFmt := ToStr(p);
        else
          if Copy(what, 1, 7) = 'borders' then
          begin
            { 7 left, 8 top, 9 bottom, 10 right of the block; 11, 12 inside; none: all round every cell }
            i := StrToIntDef(Copy(what, Pos(':', what) + 1, 3), 0);
            if Pos(':', what) > 0 then
            begin
              case i of
                7: if c = a.C1 then SetEdgeOf(s, 0, Copy(what, 1, Pos(':', what) - 1), n);
                10: if c = a.C2 then SetEdgeOf(s, 1, Copy(what, 1, Pos(':', what) - 1), n);
                8: if r = a.R1 then SetEdgeOf(s, 2, Copy(what, 1, Pos(':', what) - 1), n);
                9: if r = a.R2 then SetEdgeOf(s, 3, Copy(what, 1, Pos(':', what) - 1), n);
                11:
                  begin
                    if c > a.C1 then SetEdgeOf(s, 0, Copy(what, 1, Pos(':', what) - 1), n);
                    if c < a.C2 then SetEdgeOf(s, 1, Copy(what, 1, Pos(':', what) - 1), n);
                  end;
                12:
                  begin
                    if r > a.R1 then SetEdgeOf(s, 2, Copy(what, 1, Pos(':', what) - 1), n);
                    if r < a.R2 then SetEdgeOf(s, 3, Copy(what, 1, Pos(':', what) - 1), n);
                  end;
              else
                Host.Note('diagonal borders');
              end;
            end
            else
              for i := 0 to 3 do SetEdgeOf(s, i, what, n);
          end;
        end;
        Sheet.Layout.SetStyle(r, c, s);
      end;
  end;
  Sheet.MarkChanged;
end;

function TRangeObj.Look(const what: string): TVal;
var
  s: TCellStyle;
begin
  s := Sheet.Layout.StyleOf(First.R1, First.C1);
  case what of
    'bold': Result := VBool(s.Bold);
    'italic': Result := VBool(s.Italic);
    'underline': Result := VBool(s.Underline);
    'strikethrough': Result := VBool(s.Strike);
    'size': if s.FontSize = 0 then Result := VNum(11) else Result := VNum(s.FontSize);
    'name': Result := VStr(s.FontName);
    'fontcolor': if s.FontColor < 0 then Result := VNum(0) else Result := VNum(SwapColor(s.FontColor));
    'backcolor': if s.BackColor < 0 then Result := VNum(16777215) else Result := VNum(SwapColor(s.BackColor));
    'backcolorindex': if s.BackColor < 0 then Result := VNum(xlNone) else Result := VNum(0);
    'wraptext': Result := VBool(s.Wrap);
    'locked': Result := VBool(not s.Unlocked);
    'formulahidden': Result := VBool(s.HideFormula);
    'indentlevel': Result := VNum(s.Indent);
    'numberformat': if s.NumFmt = '' then Result := VStr('General') else Result := VStr(s.NumFmt);
    'horizontalalignment':
      case s.HAlign of
        haLeft: Result := VNum(xlLeft);
        haCenter: Result := VNum(xlCenter);
        haRight: Result := VNum(xlRight);
        haJustify: Result := VNum(xlJustify);
      else
        Result := VNum(xlGeneral);
      end;
    'verticalalignment':
      case s.VAlign of
        vaTop: Result := VNum(xlTop);
        vaMiddle: Result := VNum(xlCenter);
      else
        Result := VNum(xlBottom);
      end;
  else
    Result := VEmpty;
  end;
end;

constructor TLookObj.CreateLook(r: TRangeObj; const part_: string; edge_: Integer);
begin
  inherited Create(r.Host.Pool);
  Range := r;
  Part := part_;
  Edge := edge_;
end;

function TLookObj.TypeName: string;
begin
  Result := Part;
end;

function TLookObj.Get(const name: string; const args: TVbaArgs; out v: TVal): Boolean;
begin
  Result := True;
  if (Part = 'font') and ((name = 'bold') or (name = 'italic') or (name = 'underline') or (name = 'size') or (name = 'name') or
    (name = 'strikethrough')) then v := Range.Look(name)
  else if (Part = 'font') and (name = 'color') then v := Range.Look('fontcolor')
  else if (Part = 'interior') and (name = 'color') then v := Range.Look('backcolor')
  else if (Part = 'interior') and (name = 'colorindex') then v := Range.Look('backcolorindex')
  else Result := False;
end;

function TLookObj.Put(const name: string; const args: TVbaArgs; const v: TVal): Boolean;
var
  what: string;
begin
  Result := True;
  what := '';
  if Part = 'font' then
    case name of
      'bold', 'italic', 'underline', 'strikethrough', 'size', 'name': what := name;
      'color': what := 'fontcolor';
      'colorindex': what := 'fontcolorindex';
      'fontstyle':
        begin
          Range.Restyle('bold', VBool(Pos('bold', LowerCase(ToStr(v))) > 0));
          what := 'italic';
          Range.Restyle(what, VBool(Pos('italic', LowerCase(ToStr(v))) > 0));
          exit;
        end;
      'superscript', 'subscript', 'outlinefont', 'shadow', 'themecolor', 'tintandshade', 'themefont':
        begin
          Range.Host.Note('Font.' + name);
          exit;
        end;
    end
  else if Part = 'interior' then
    case name of
      'color': what := 'backcolor';
      'colorindex': what := 'backcolorindex';
      'pattern': what := 'pattern';
      'patterncolorindex', 'patterncolor', 'themecolor', 'tintandshade', 'patterntintandshade':
        begin
          if (name = 'themecolor') then Range.Host.Note('theme colours');
          exit;
        end;
    end
  else
    case name of
      'linestyle': what := 'bordersline';
      'weight': what := 'bordersweight';
      'color': what := 'borderscolor';
      'colorindex', 'tintandshade', 'themecolor': exit;
    end;
  if what = '' then exit(False);
  if (Part = 'borders') and (Edge <> 0) then what := what + ':' + IntToStr(Edge);
  Range.Restyle(what, v);
end;

{ the last row and column that hold anything }
type
  PUsedEnd = ^TPoint;

procedure NoteEnd(cell: TCell; data: Pointer);
var
  p: PUsedEnd;
begin
  p := PUsedEnd(data);
  if cell.Raw = '' then exit;
  if cell.Row > p^.Y then p^.Y := cell.Row;
  if cell.Col > p^.X then p^.X := cell.Col;
end;

procedure UsedEnd(sh: TSheet; var r, c: Integer);
var
  p: TPoint;
begin
  p.X := c;
  p.Y := r;
  sh.EachCell(@NoteEnd, @p);
  r := p.Y;
  c := p.X;
end;

{ Cells(1, "B") as well as Cells(1, 2) }
function ColumnArg(const v: TVal): Integer;
var
  p: TVal;
  r, c: Integer;
begin
  p := Plain(v);
  if (p.K = vtStr) and ParseEnd(p.S, r, c) and (r = 0) then exit(c);
  Result := ToLong(p);
  if Result < 1 then VbaFail(1004, 'The column is off the sheet');
end;

{ what was cut goes from where it was, except where the paste now is }
procedure ClearCut(sh: TSheet; const g: TRange; dst: TRangeObj);
var
  r, c: Integer;
  d: TRange;
begin
  d := dst.First;
  d.R2 := Max(d.R2, d.R1 + g.R2 - g.R1);
  d.C2 := Max(d.C2, d.C1 + g.C2 - g.C1);
  for r := g.R1 to Min(g.R2, g.R1 + 100000) do
    for c := g.C1 to Min(g.C2, g.C1 + 2000) do
    begin
      if (dst.Sheet = sh) and (r >= d.R1) and (r <= d.R2) and (c >= d.C1) and (c <= d.C2) then continue;
      sh.Remove(r, c);
      if sh.Layout.StyleIndex(r, c) <> 0 then sh.Layout.SetStyleIndex(r, c, 0);
    end;
end;

{ FormulaR1C1: R2C3 is a fixed cell, R[-1]C one row up in this column }
function FromR1C1(const f: string; row, col: Integer): string;
var
  i, j, n: Integer;
  inText, hasR, hasC, relR, relC: Boolean;
  r, c: Integer;

  { after R or C: nothing (this one), 5 (that one) or [-2] (from here) }
  function Number(var at: Integer; base: Integer; out value: Integer; out rel: Boolean): Boolean;
  var
    s: string;
    k: Integer;
  begin
    Result := True;
    rel := True;
    value := base;
    s := '';
    if (at <= n) and (f[at] = '[') then
    begin
      k := at + 1;
      while (k <= n) and (f[k] in ['0'..'9', '-']) do begin s := s + f[k]; Inc(k); end;
      if (k > n) or (f[k] <> ']') or (s = '') then exit(False);
      value := base + StrToIntDef(s, 0);
      at := k + 1;
    end
    else
    begin
      while (at <= n) and (f[at] in ['0'..'9']) do begin s := s + f[at]; Inc(at); end;
      if s <> '' then
      begin
        value := StrToIntDef(s, 0);
        rel := False;
      end;
    end;
  end;

  function Cell_(isRow: Boolean): string;
  begin
    if isRow then
    begin
      if (r < 1) or (r > MaxRow) then exit('#REF!');
      if relR then Result := IntToStr(r) else Result := '$' + IntToStr(r);
    end
    else
    begin
      if (c < 1) or (c > MaxCol) then exit('#REF!');
      if relC then Result := ColName(c) else Result := '$' + ColName(c);
    end;
  end;

begin
  n := Length(f);
  Result := '';
  i := 1;
  inText := False;
  while i <= n do
  begin
    if f[i] = '"' then inText := not inText;
    if not inText and (UpCase(f[i]) in ['R', 'C']) and ((i = 1) or not (f[i - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', ''''])) then
    begin
      j := i;
      hasR := UpCase(f[j]) = 'R';
      relR := True;
      relC := True;
      if hasR then
      begin
        Inc(j);
        if not Number(j, row, r, relR) then hasR := False;
      end;
      hasC := (j <= n) and (UpCase(f[j]) = 'C');
      if hasC then
      begin
        Inc(j);
        if not Number(j, col, c, relC) then hasC := False;
      end;
      if (hasR or hasC) and ((j > n) or not (f[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '(', '.', '!'])) then
      begin
        if hasR and hasC then
        begin
          if (r < 1) or (r > MaxRow) or (c < 1) or (c > MaxCol) then Result := Result + '#REF!'
          else Result := Result + Cell_(False) + Cell_(True);
        end
        else
          { a whole row or column: C3 alone is $C:$C, but not as one end of C1:C2 }
          if ((j <= n) and (f[j] = ':')) or ((i > 1) and (f[i - 1] = ':')) then Result := Result + Cell_(hasR)
          else Result := Result + Cell_(hasR) + ':' + Cell_(hasR);
        i := j;
        continue;
      end;
    end;
    Result := Result + f[i];
    Inc(i);
  end;
end;

{ the other way, for the plain cell references of a formula, and whole columns and rows }
function ToR1C1(const f: string; row, col: Integer): string;
var
  i, j, n, r, c: Integer;
  inText, absR, absC: Boolean;
  letters, digits, both: string;

  { one side of A:C or 2:5 at j: a column or a row in R1C1 form }
  function Side(out isCol: Boolean; out text: string): Boolean;
  var
    fixed: Boolean;
    k, at: Integer;
  begin
    text := '';
    fixed := (j <= n) and (f[j] = '$');
    if fixed then Inc(j);
    isCol := (j <= n) and (f[j] in ['A'..'Z']);
    at := 0;
    k := j;
    while (j <= n) and (j - k < 7) and ((isCol and (f[j] in ['A'..'Z'])) or (not isCol and (f[j] in ['0'..'9']))) do
    begin
      if isCol then at := at * 26 + Ord(f[j]) - 64 else at := at * 10 + Ord(f[j]) - 48;
      Inc(j);
    end;
    Result := (j > k) and (at >= 1) and ((isCol and (at <= MaxCol)) or (not isCol and (at <= MaxRow)));
    if not Result then exit;
    if isCol then text := 'C' else text := 'R';
    if fixed then text := text + IntToStr(at)
    else
    begin
      if isCol then Dec(at, col) else Dec(at, row);
      if at <> 0 then text := text + '[' + IntToStr(at) + ']';
    end;
  end;

  function Lines: Boolean;
  var
    cols1, cols2: Boolean;
    a, b: string;
  begin
    j := i;
    if not Side(cols1, a) or (j > n) or (f[j] <> ':') then exit(False);
    Inc(j);
    if not Side(cols2, b) or (cols1 <> cols2) then exit(False);
    if (j <= n) and (f[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '(', '!']) then exit(False);
    if a = b then both := a else both := a + ':' + b;
    Result := True;
  end;

begin
  n := Length(f);
  if (n = 0) or (f[1] <> '=') then exit(f);
  Result := '';
  i := 1;
  inText := False;
  while i <= n do
  begin
    if f[i] = '"' then inText := not inText;
    if not inText and (f[i] in ['A'..'Z', '0'..'9', '$']) and ((i = 1) or not (f[i - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '$'])) then
    begin
      if Lines then
      begin
        Result := Result + both;
        i := j;
        continue;
      end;
      j := i;
      absC := f[j] = '$';
      if absC then Inc(j);
      letters := '';
      while (j <= n) and (f[j] in ['A'..'Z']) do begin letters := letters + f[j]; Inc(j); end;
      absR := (j <= n) and (f[j] = '$');
      if absR then Inc(j);
      digits := '';
      while (j <= n) and (f[j] in ['0'..'9']) do begin digits := digits + f[j]; Inc(j); end;
      if (Length(letters) in [1..3]) and (digits <> '') and ((j > n) or not (f[j] in ['A'..'Z', 'a'..'z', '_', '(', '!'])) then
      begin
        ParseEnd(letters + digits, r, c);
        if absR then Result := Result + 'R' + IntToStr(r)
        else if r = row then Result := Result + 'R' else Result := Result + 'R[' + IntToStr(r - row) + ']';
        if absC then Result := Result + 'C' + IntToStr(c)
        else if c = col then Result := Result + 'C' else Result := Result + 'C[' + IntToStr(c - col) + ']';
        i := j;
        continue;
      end;
    end;
    Result := Result + f[i];
    Inc(i);
  end;
end;

{$I uVbaRangeOps.inc}
