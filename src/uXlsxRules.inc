{ Conditional formats and data validation in .xlsx (included by uXlsx). }

function RefText(r, c: Integer): string;
begin
  Result := ColLetters(c) + IntToStr(r);
end;

function RangeRef(r1, c1, r2, c2: Integer): string;
begin
  Result := RefText(r1, c1);
  if (r2 <> r1) or (c2 <> c1) then Result := Result + ':' + RefText(r2, c2);
end;

function IsNum(const s: string; out d: Double): Boolean;
var
  fs: TFormatSettings;
begin
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  Result := TryStrToFloat(Trim(s), d, fs);
end;

function Quoted(const s: string): string;
begin
  Result := '"' + StringReplace(s, '"', '""', [rfReplaceAll]) + '"';
end;

{ all a rule says, to tell whether it has been changed since it was read }
function CondSig(const q: TCondRule): string;
begin
  Result := Format('%d|%s|%s|%d|%d|%d%d%d%d|%d|%d|%d|%d|%s|%d%d|%d,%d', [q.Op, q.V1, q.V2, q.FontColor, q.BackColor,
    Ord(q.Bold), Ord(q.Italic), Ord(q.Underline), Ord(q.Strike), q.Low, q.Mid, q.High, q.IconSet, q.Stops, Ord(q.Reverse),
    Ord(q.HideValue), q.R1, q.C1]);
end;

{ a value of a rule as Excel writes it in a formula: a number, else a text }
function Operand(const v: string): string;
var
  d: Double;
begin
  if IsNum(v, d) then Result := Trim(v) else Result := Quoted(v);
end;

{ ---- writing ---- }

function DxfXml(const q: TCondRule): string;
var
  font: string;
begin
  font := '';
  if q.Bold then font := font + '<b/>';
  if q.Italic then font := font + '<i/>';
  if q.Strike then font := font + '<strike/>';
  if q.Underline then font := font + '<u/>';
  if q.FontColor >= 0 then font := font + '<color rgb="' + ArgbColor(q.FontColor) + '"/>';
  Result := '<dxf>';
  if font <> '' then Result := Result + '<font>' + font + '</font>';
  if q.BackColor >= 0 then Result := Result + '<fill><patternFill patternType="solid"><bgColor rgb="' + ArgbColor(q.BackColor) + '"/></patternFill></fill>';
  Result := Result + '</dxf>';
end;

{ the formula Excel writes beside a time period (it goes by the period, not by this) }
function PeriodFormula(const period, cell: string): string;
var
  d: string;
begin
  d := 'FLOOR(' + cell + ',1)';
  case period of
    'today': Result := d + '=TODAY()';
    'yesterday': Result := d + '=TODAY()-1';
    'tomorrow': Result := d + '=TODAY()+1';
    'last7Days': Result := 'AND(TODAY()-' + d + '<=6,' + d + '<=TODAY())';
    'thisWeek': Result := 'AND(TODAY()-ROUNDDOWN(' + cell + ',0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(' + cell + ',0)-TODAY()<=7-WEEKDAY(TODAY()))';
    'lastWeek': Result := 'AND(TODAY()-ROUNDDOWN(' + cell + ',0)>=WEEKDAY(TODAY()),TODAY()-ROUNDDOWN(' + cell + ',0)<WEEKDAY(TODAY())+7)';
    'nextWeek': Result := 'AND(ROUNDDOWN(' + cell + ',0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(' + cell + ',0)-TODAY()<(15-WEEKDAY(TODAY())))';
    'thisMonth': Result := 'AND(MONTH(' + cell + ')=MONTH(TODAY()),YEAR(' + cell + ')=YEAR(TODAY()))';
    'lastMonth': Result := 'AND(MONTH(' + cell + ')=MONTH(EDATE(TODAY(),-1)),YEAR(' + cell + ')=YEAR(EDATE(TODAY(),-1)))';
  else
    Result := 'AND(MONTH(' + cell + ')=MONTH(EDATE(TODAY(),1)),YEAR(' + cell + ')=YEAR(EDATE(TODAY(),1)))';
  end;
end;

{ one rule; '' when it cannot be written }
function CfRuleXml(const q: TCondRule; priority: Integer; dxfs: TStringList): string;
const
  Cmp: array[0..11] of string = ('equal', 'notEqual', '', '', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual',
    '', '', 'between', 'notBetween');
var
  head, first, f, t, a: string;
  k: Integer;

  function Formula(const x: string): string;
  begin
    Result := '<formula>' + XmlEsc(x) + '</formula>';
  end;

  function Color(c: Integer): string;
  begin
    Result := '<color rgb="' + ArgbColor(c) + '"/>';
  end;

  function Hide: string;
  begin
    if q.HideValue then Result := ' showValue="0"' else Result := '';
  end;

  { point k of the rule's own thresholds, or the usual one given }
  function Cfvo(k: Integer; const usual: string): string;
  var
    s, value: string;
    p: Integer;
    orEqual: Boolean;
    parts: TStringArray;
  begin
    Result := usual;
    parts := q.Stops.Split(['|']);
    if (q.Stops = '') or (k > High(parts)) then exit;
    s := parts[k];
    orEqual := Copy(s, 1, 1) <> '>';
    if not orEqual then Delete(s, 1, 1);
    p := Pos(' ', s);
    value := '';
    if p > 0 then begin value := Trim(Copy(s, p + 1, MaxInt)); SetLength(s, p - 1); end;
    if Copy(value, 1, 1) = '=' then Delete(value, 1, 1);
    Result := '<cfvo type="' + s + '"';
    if value <> '' then Result := Result + ' val="' + XmlEsc(value) + '"';
    if not orEqual then Result := Result + ' gte="0"';
    Result := Result + '/>';
  end;

begin
  Result := '';
  first := RefText(q.R1, q.C1);
  if IsVisualOp(q.Op) then
  begin
    head := '<cfRule priority="' + IntToStr(priority) + '" type="';
    case q.Op of
      coScale:
        begin
          Result := head + 'colorScale"><colorScale>' + Cfvo(0, '<cfvo type="min"/>');
          if q.Mid >= 0 then
            if q.V1 = 'percentile' then Result := Result + Cfvo(1, '<cfvo type="percentile" val="50"/>')
            else Result := Result + Cfvo(1, '<cfvo type="percent" val="50"/>');
          Result := Result + Cfvo(1 + Ord(q.Mid >= 0), '<cfvo type="max"/>') + Color(q.Low);
          if q.Mid >= 0 then Result := Result + Color(q.Mid);
          Result := Result + Color(q.High) + '</colorScale></cfRule>';
        end;
      coBar:
        Result := head + 'dataBar"><dataBar' + Hide + '>' + Cfvo(0, '<cfvo type="min"/>') + Cfvo(1, '<cfvo type="max"/>') + Color(q.Low) + '</dataBar></cfRule>';
    else
    begin
      a := Hide;
      if q.Reverse then a := a + ' reverse="1"';
      Result := head + 'iconSet"><iconSet iconSet="' + CondIconSets[q.IconSet] + '"' + a + '>';
      for k := 0 to IconCount(q.IconSet) - 1 do
        Result := Result + Cfvo(k, '<cfvo type="percent" val="' + IntToStr(IconPercent(IconCount(q.IconSet), k)) + '"/>');
      Result := Result + '</iconSet></cfRule>';
    end;
    end;
    exit;
  end;
  head := '<cfRule dxfId="' + IntToStr(Intern(dxfs, DxfXml(q))) + '" priority="' + IntToStr(priority) + '" stopIfTrue="1" type="';
  t := XmlEsc(q.V1);
  case q.Op of
    0, 1, 4..7: Result := head + 'cellIs" operator="' + Cmp[q.Op] + '">' + Formula(Operand(q.V1)) + '</cfRule>';
    10, 11: Result := head + 'cellIs" operator="' + Cmp[q.Op] + '">' + Formula(Operand(q.V1)) + Formula(Operand(q.V2)) + '</cfRule>';
    2: Result := head + 'containsText" operator="containsText" text="' + t + '">' +
         Formula('NOT(ISERROR(SEARCH(' + Quoted(q.V1) + ',' + first + ')))') + '</cfRule>';
    3: Result := head + 'beginsWith" operator="beginsWith" text="' + t + '">' +
         Formula('LEFT(' + first + ',LEN(' + Quoted(q.V1) + '))=' + Quoted(q.V1)) + '</cfRule>';
    12: Result := head + 'endsWith" operator="endsWith" text="' + t + '">' +
         Formula('RIGHT(' + first + ',LEN(' + Quoted(q.V1) + '))=' + Quoted(q.V1)) + '</cfRule>';
    8: Result := head + 'containsBlanks">' + Formula('LEN(TRIM(' + first + '))=0') + '</cfRule>';
    9: Result := head + 'notContainsBlanks">' + Formula('LEN(TRIM(' + first + '))>0') + '</cfRule>';
    coTop, coBottom:
      begin
        a := ' rank="' + IntToStr(StrToIntDef(Trim(q.V1), 10)) + '"';
        if q.V2 = '%' then a := a + ' percent="1"';
        if q.Op = coBottom then a := a + ' bottom="1"';
        Result := head + 'top10"' + a + '/>';
      end;
    coAbove, coBelow:
      begin
        a := '';
        if q.Op = coBelow then a := ' aboveAverage="0"';
        if q.V2 = '=' then a := a + ' equalAverage="1"';
        if StrToIntDef(Trim(q.V1), 0) <> 0 then a := a + ' stdDev="' + IntToStr(StrToIntDef(Trim(q.V1), 0)) + '"';
        Result := head + 'aboveAverage"' + a + '/>';
      end;
    coPeriod:
      Result := head + 'timePeriod" timePeriod="' + q.V1 + '">' + Formula(PeriodFormula(q.V1, first)) + '</cfRule>';
    coDuplicate: Result := head + 'duplicateValues"/>';
    coUnique: Result := head + 'uniqueValues"/>';
    coFormula:
      begin
        f := Trim(q.V1);
        if Copy(f, 1, 1) = '=' then Delete(f, 1, 1);
        if f <> '' then Result := head + 'expression">' + Formula(OpenToExcelFormula(f)) + '</cfRule>';
      end;
  end;
end;

{ Excel takes the priority as the precedence: bars and icons first (they go with any look), then the looks in their
  order, then the colour scales, which give way to a fill }
{ whether what the file said of the rule still holds }
function AsRead(const q: TCondRule): Boolean;
begin
  Result := (q.Op = coKept) or (q.XlSig = CondSig(q));
end;

function CondXml(sh: TSheet; dxfs: TStringList): string;
var
  pass, i, priority: Integer;
  q: TCondRule;
  x: string;
begin
  Result := '';
  priority := 0;
  for pass := 0 to 2 do
    for i := 0 to sh.Layout.CondCount - 1 do
    begin
      q := sh.Layout.Cond(i);
      case q.Op of
        coBar, coIcons: if pass <> 0 then Continue;
        coScale: if pass <> 2 then Continue;
      else
        if pass <> 1 then Continue;
      end;
      if (q.XlXml <> '') and AsRead(q) then
      begin
        x := ' priority="' + IntToStr(priority + 1) + '"';
        if q.XlDxf <> '' then x := x + ' dxfId="' + IntToStr(Intern(dxfs, q.XlDxf)) + '"';
        x := Copy(q.XlXml, 1, Length('<cfRule')) + x + Copy(q.XlXml, Length('<cfRule') + 1, MaxInt);
      end
      else if q.Op = coKept then x := ''
      else x := CfRuleXml(q, priority + 1, dxfs);
      if x = '' then Continue;
      Inc(priority);
      Result := Result + '<conditionalFormatting sqref="' + RangeRef(q.R1, q.C1, q.R2, q.C2) + '">' + x + '</conditionalFormatting>';
    end;
end;

{ the newer entries of the rules, as an extension of the sheet }
function CondExtXml(sh: TSheet): string;
var
  i, at, to_: Integer;
  q: TCondRule;
  x, blocks, done: string;
begin
  blocks := '';
  done := '';
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    { one that completes a rule goes only with that rule as it was }
    if (q.XlExt = '') or ((q.XlXml <> '') and not AsRead(q)) then continue;
    x := q.XlExt;
    at := Pos('<xm:sqref>', x);
    to_ := Pos('</xm:sqref>', x);
    if (at = 0) or (to_ < at) then continue;
    x := Copy(x, 1, at + Length('<xm:sqref>') - 1) + RangeRef(q.R1, q.C1, q.R2, q.C2) + Copy(x, to_, MaxInt);
    if Pos(#1 + x + #1, done) > 0 then continue;
    done := done + #1 + x + #1;
    blocks := blocks + x;
  end;
  Result := '';
  if blocks <> '' then
    Result := '<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
      '<x14:conditionalFormattings xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' + blocks + '</x14:conditionalFormattings></ext>';
end;

const
  ValTypes: array[0..7] of string = ('whole', 'decimal', 'list', 'textLength', 'date', '', 'time', 'custom');
  ValOps: array[0..7] of string = ('between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan',
    'greaterThanOrEqual', 'lessThanOrEqual');
  ValStyles: array[0..2] of string = ('stop', 'warning', 'information');

{ the longest text Excel accepts, by characters; it refuses the file otherwise }
function Cut(const s: string; n: Integer): string;
var
  u: UnicodeString;
begin
  u := UTF8Decode(s);
  if Length(u) > n then SetLength(u, n);
  Result := UTF8Encode(u);
end;

{ one of our formulas ('=...') as Excel writes it }
function ExcelText(const v: string): string;
var
  f: TFormula;
  pos: Integer;
begin
  Result := '';
  if not CompileFormula(Trim(v), f, pos) then exit;
  Result := f.Text;
  if Copy(Result, 1, 1) = '=' then Delete(Result, 1, 1);
  Result := OpenToExcelFormula(Result);
  f.Free;
end;

function ValFormula(const q: TValRule; const v: string): string;
var
  day: Double;
  y, m, d: Word;
  n: Integer;
begin
  if Copy(Trim(v), 1, 1) = '=' then exit(ExcelText(v));
  if (q.Kind = 4) and ValDate(v, day) then
  begin
    DecodeDate(day + DateShift, y, m, d);
    Result := Format('DATE(%d,%d,%d)', [y, m, d]);
  end
  else if (q.Kind = 6) and ValTime(v, day) then
  begin
    n := Round(day * 86400);
    Result := Format('TIME(%d,%d,%d)', [n div 3600, n div 60 mod 60, n mod 60]);
  end
  else Result := Trim(v);
end;

function ListFormula(const v: string): string;
var
  p, r1, c1, r2, c2: Integer;
  s, items: string;
begin
  s := StringReplace(Trim(v), '$', '', [rfReplaceAll]);
  if Copy(s, 1, 1) = '=' then
  begin
    { cells of another sheet, or a name }
    Delete(s, 1, 1);
    p := LastDelimiter('!.', s);
    if p = 0 then exit(s);
    items := Copy(s, 1, p - 1);
    Delete(s, 1, p);
    if (items <> '') and (items[1] <> '''') then items := '''' + items + '''';
    p := Pos(':', s);
    if (p > 0) and ParseRef(Copy(s, 1, p - 1), r1, c1) and ParseRef(Copy(s, p + 1, MaxInt), r2, c2) then
      exit(items + '!$' + ColLetters(c1) + '$' + IntToStr(r1) + ':$' + ColLetters(c2) + '$' + IntToStr(r2));
    if ParseRef(s, r1, c1) then exit(items + '!$' + ColLetters(c1) + '$' + IntToStr(r1));
    exit(items + '!' + s);
  end;
  p := Pos(':', s);
  if (p > 0) and ParseRef(Copy(s, 1, p - 1), r1, c1) and ParseRef(Copy(s, p + 1, MaxInt), r2, c2) then
    exit('$' + ColLetters(c1) + '$' + IntToStr(r1) + ':$' + ColLetters(c2) + '$' + IntToStr(r2));
  items := v;
  { Excel holds 255 characters; whole items are left off the end }
  while (Length(UTF8Decode(items)) > 255) and (Pos(',', items) > 0) do SetLength(items, LastDelimiter(',', items) - 1);
  Result := Quoted(Cut(items, 255));
end;

function ValidationsXml(sh: TSheet): string;
var
  i, n: Integer;
  q: TValRule;
  a, f: string;
begin
  Result := '';
  n := 0;
  for i := 0 to sh.Layout.ValCount - 1 do
  begin
    q := sh.Layout.Val(i);
    if (q.Kind < 0) or (q.Kind > 7) then Continue;
    a := '';
    if ValTypes[q.Kind] <> '' then a := ' type="' + ValTypes[q.Kind] + '"';
    if not (q.Kind in [2, 5, 7]) and (q.Op >= 0) and (q.Op <= 7) then a := a + ' operator="' + ValOps[q.Op] + '"';
    if q.AllowBlank then a := a + ' allowBlank="1"';
    if (q.InTitle <> '') or (q.InMsg <> '') then
      a := a + ' showInputMessage="1" promptTitle="' + XmlEsc(Cut(q.InTitle, 32)) + '" prompt="' + XmlEsc(Cut(q.InMsg, 255)) + '"';
    if q.Kind <> 5 then
    begin
      a := a + ' showErrorMessage="1"';
      if (q.Style >= 1) and (q.Style <= 2) then a := a + ' errorStyle="' + ValStyles[q.Style] + '"';
      if q.Title <> '' then a := a + ' errorTitle="' + XmlEsc(Cut(q.Title, 32)) + '"';
      if q.Msg <> '' then a := a + ' error="' + XmlEsc(Cut(q.Msg, 225)) + '"';
    end;
    f := '';
    if q.Kind = 2 then f := '<formula1>' + XmlEsc(ListFormula(q.V1)) + '</formula1>'
    else if q.Kind <> 5 then
    begin
      f := '<formula1>' + XmlEsc(ValFormula(q, q.V1)) + '</formula1>';
      if (q.Kind <> 7) and (q.Op in [0, 1]) then f := f + '<formula2>' + XmlEsc(ValFormula(q, q.V2)) + '</formula2>';
    end;
    Result := Result + '<dataValidation' + a + ' sqref="' + RangeRef(q.R1, q.C1, q.R2, q.C2) + '">' + f + '</dataValidation>';
    Inc(n);
  end;
  if n > 0 then Result := '<dataValidations count="' + IntToStr(n) + '">' + Result + '</dataValidations>';
end;

{ ---- reading ---- }

type
  TRects = array of TRange;

{ "A1:B5 D1" }
function ReadSqref(const s: string): TRects;
var
  part, a, b: string;
  p, r1, c1, r2, c2: Integer;
begin
  Result := nil;
  for part in StringReplace(s, '$', '', [rfReplaceAll]).Split([' ']) do
  begin
    p := Pos(':', part);
    if p = 0 then begin a := part; b := part; end else begin a := Copy(part, 1, p - 1); b := Copy(part, p + 1, MaxInt); end;
    if ParseRef(a, r1, c1) and ParseRef(b, r2, c2) and (r1 <= MaxRow) and (c1 <= MaxCol) then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := NormRange(r1, c1, Min(r2, MaxRow), Min(c2, MaxCol));
    end;
  end;
end;

{ the text of a formula that is one quoted text or one number; False when it is anything else }
function Literal(const f: string; out v: string): Boolean;
var
  d: Double;
  i: Integer;
  s: string;
begin
  s := Trim(f);
  if IsNum(s, d) then begin v := s; exit(True); end;
  if (Length(s) < 2) or (s[1] <> '"') or (s[Length(s)] <> '"') then exit(False);
  s := Copy(s, 2, Length(s) - 2);
  i := 1;
  while i <= Length(s) do
  begin
    if s[i] = '"' then
    begin
      if (i = Length(s)) or (s[i + 1] <> '"') then exit(False);    { "a"&"b" }
      Inc(i);
    end;
    Inc(i);
  end;
  v := StringReplace(s, '""', '"', [rfReplaceAll]);
  Result := True;
end;

function NodeChildren(n: TDOMNode; const name: string): TList;
var
  c: TDOMNode;
begin
  Result := TList.Create;
  if n = nil then exit;
  c := n.FirstChild;
  while c <> nil do
  begin
    if (c.NodeType = ELEMENT_NODE) and (UTF8Encode(c.NodeName) = name) then Result.Add(c);
    c := c.NextSibling;
  end;
end;

{ the looks the rules refer to (styles.xml) }
function ReadDxfs(doc: TXMLDocument): TCondList;
var
  list: TList;
  i: Integer;
  font, fill: TDOMNode;
  q: TCondRule;

  function Flag(const tag: string): Boolean;
  var
    e: TDOMNode;
  begin
    e := Child(font, tag);
    Result := (e <> nil) and (Attr(e, 'val') <> '0') and (Attr(e, 'val') <> 'none');
  end;

begin
  Result := nil;
  if doc = nil then exit;
  list := NodeChildren(Child(doc.DocumentElement, 'dxfs'), 'dxf');
  try
    SetLength(Result, list.Count);
    for i := 0 to list.Count - 1 do
    begin
      q := NewCondRule(NormRange(1, 1, 1, 1), 0, '', '');
      font := Child(TDOMNode(list[i]), 'font');
      if font <> nil then
      begin
        q.Bold := Flag('b'); q.Italic := Flag('i'); q.Strike := Flag('strike'); q.Underline := Flag('u');
        q.FontColor := RgbOf(Child(font, 'color'));
      end;
      fill := Child(Child(TDOMNode(list[i]), 'fill'), 'patternFill');
      if fill <> nil then
      begin
        q.BackColor := RgbOf(Child(fill, 'bgColor'));
        if q.BackColor < 0 then q.BackColor := RgbOf(Child(fill, 'fgColor'));
      end;
      q.XlDxf := ElementXml(TDOMNode(list[i]));
      Result[i] := q;
    end;
  finally
    list.Free;
  end;
end;

{ one cfRule into q (its range is set, the first cell of the first range is the base); False: a kind we do not have }
{ simplified: the rule is taken, but not all of its settings }
function ReadCfRule(n: TDOMNode; const dxfs: TCondList; var q: TCondRule; out simplified: Boolean): Boolean;
const
  Ops: array[0..7] of record name: string; op: Integer end = ((name: 'equal'; op: 0), (name: 'notEqual'; op: 1),
    (name: 'greaterThan'; op: 4), (name: 'lessThan'; op: 5), (name: 'greaterThanOrEqual'; op: 6),
    (name: 'lessThanOrEqual'; op: 7), (name: 'between'; op: 10), (name: 'notBetween'; op: 11));
  Signs: array[4..7] of string = ('>', '<', '>=', '<=');
var
  typ, f1, f2, v1, v2, first, sign: string;
  forms, colors, stops: TList;
  i, op, dx: Integer;
  e: TDOMNode;

  function Expression(const f: string): Boolean;
  var
    fo: TFormula;
    pos: Integer;
  begin
    Result := CompileFormula('=' + ExcelToOpenFormula(f), fo, pos);
    if not Result then exit;
    q.Op := coFormula;
    q.V1 := fo.Text;
    if Copy(q.V1, 1, 1) <> '=' then q.V1 := '=' + q.V1;
    fo.Free;
  end;

  function On_(e_: TDOMNode; const name: string): Boolean;
  begin
    Result := (Attr(e_, name) = '1') or (Attr(e_, name) = 'true');
  end;

  { all the points as a rule keeps them }
  function AllPoints: string;
  var
    p: TDOMNode;
    i: Integer;
    s: string;
  begin
    Result := '';
    for i := 0 to stops.Count - 1 do
    begin
      p := TDOMNode(stops[i]);
      s := Attr(p, 'type');
      if (s <> 'min') and (s <> 'max') then s := s + ' ' + Attr(p, 'val');
      if (Attr(p, 'gte') = '0') then s := '>' + s;
      if i > 0 then Result := Result + '|';
      Result := Result + s;
    end;
  end;

  { the points of a scale, bar or sign set: kind k of them, the value when it matters }
  function Point(k: Integer; const kind1, kind2: string; value: Integer): Boolean;
  var
    p: TDOMNode;
  begin
    p := TDOMNode(stops[k]);
    Result := ((Attr(p, 'type') = kind1) or (Attr(p, 'type') = kind2)) and ((value < 0) or (Attr(p, 'val') = IntToStr(value))) and
      (Attr(p, 'gte') <> '0');
  end;

  function Color(k, otherwise_: Integer): Integer;
  begin
    Result := -1;
    if k < colors.Count then Result := RgbOf(TDOMNode(colors[k]));
    if Result < 0 then Result := otherwise_;
  end;

begin
  Result := False;
  simplified := False;
  typ := Attr(n, 'type');
  dx := StrToIntDef(Attr(n, 'dxfId'), -1);
  if (dx >= 0) and (dx <= High(dxfs)) then
  begin
    q.FontColor := dxfs[dx].FontColor; q.BackColor := dxfs[dx].BackColor;
    q.Bold := dxfs[dx].Bold; q.Italic := dxfs[dx].Italic; q.Underline := dxfs[dx].Underline; q.Strike := dxfs[dx].Strike;
    q.XlDxf := dxfs[dx].XlDxf;
  end;
  forms := NodeChildren(n, 'formula');
  try
    f1 := ''; f2 := '';
    if forms.Count > 0 then f1 := AllText(TDOMNode(forms[0]));
    if forms.Count > 1 then f2 := AllText(TDOMNode(forms[1]));
  finally
    forms.Free;
  end;
  first := RefText(q.R1, q.C1);
  if typ = 'cellIs' then
  begin
    op := -1;
    for i := 0 to High(Ops) do
      if Attr(n, 'operator') = Ops[i].name then op := Ops[i].op;
    if (op < 0) or (f1 = '') then exit;
    if Literal(f1, v1) and ((op < 10) or Literal(f2, v2)) then
    begin
      q.Op := op;
      q.V1 := v1;
      if op >= 10 then q.V2 := v2;
      exit(True);
    end;
    { LibreOffice writes a text with quotes in it without doubling them, which is no formula }
    if (op < 10) and (Length(f1) >= 2) and (f1[1] = '"') and (f1[Length(f1)] = '"') and not Expression(f1) then
    begin
      q.Op := op;
      q.V1 := Copy(f1, 2, Length(f1) - 2);
      exit(True);
    end;
    q.V1 := '';
    { against cells or a calculation: the same thing as a formula }
    case op of
      0: sign := '=';
      1: sign := '<>';
      4..7: sign := Signs[op];
    else
      sign := '';
    end;
    if sign <> '' then exit(Expression(first + sign + '(' + f1 + ')'));
    sign := 'AND(' + first + '>=(' + f1 + '),' + first + '<=(' + f2 + '))';
    if op = 11 then sign := 'NOT(' + sign + ')';
    exit(Expression(sign));
  end;
  if (typ = 'containsText') or (typ = 'beginsWith') or (typ = 'endsWith') then
  begin
    if typ = 'containsText' then q.Op := 2 else if typ = 'beginsWith' then q.Op := 3 else q.Op := 12;
    q.V1 := Attr(n, 'text');
    exit(q.V1 <> '');
  end;
  { kinds that a formula says just as well }
  if typ = 'containsErrors' then exit(Expression('ISERROR(' + first + ')'));
  if typ = 'notContainsErrors' then exit(Expression('NOT(ISERROR(' + first + '))'));
  if typ = 'notContainsText' then
    exit((Attr(n, 'text') <> '') and Expression('ISERROR(SEARCH("' + StringReplace(Attr(n, 'text'), '"', '""', [rfReplaceAll]) + '",' + first + '))'));
  if typ = 'containsBlanks' then begin q.Op := 8; exit(True); end;
  if typ = 'notContainsBlanks' then begin q.Op := 9; exit(True); end;
  if typ = 'expression' then
  begin
    { "is empty" and "is not empty" as LibreOffice writes them }
    if SameText(f1, 'LEN(TRIM(' + first + '))=0') then begin q.Op := 8; exit(True); end;
    if SameText(f1, 'LEN(TRIM(' + first + '))>0') then begin q.Op := 9; exit(True); end;
    exit((f1 <> '') and Expression(f1));
  end;
  if typ = 'top10' then
  begin
    if On_(n, 'bottom') then q.Op := coBottom else q.Op := coTop;
    q.V1 := IntToStr(StrToIntDef(Attr(n, 'rank'), 10));
    if On_(n, 'percent') then q.V2 := '%';
    exit(True);
  end;
  if typ = 'aboveAverage' then
  begin
    if On_(n, 'equalAverage') then q.V2 := '=';
    if StrToIntDef(Attr(n, 'stdDev'), 0) <> 0 then q.V1 := Attr(n, 'stdDev');
    if (Attr(n, 'aboveAverage') = '0') or (Attr(n, 'aboveAverage') = 'false') then q.Op := coBelow else q.Op := coAbove;
    exit(True);
  end;
  if typ = 'timePeriod' then
  begin
    q.Op := coPeriod;
    for i := 0 to High(CondPeriods) do
      if Attr(n, 'timePeriod') = CondPeriods[i] then q.V1 := CondPeriods[i];
    exit(q.V1 <> '');
  end;
  if typ = 'duplicateValues' then begin q.Op := coDuplicate; exit(True); end;
  if typ = 'uniqueValues' then begin q.Op := coUnique; exit(True); end;
  if typ = 'colorScale' then
  begin
    e := Child(n, 'colorScale');
    colors := NodeChildren(e, 'color');
    stops := NodeChildren(e, 'cfvo');
    try
      if colors.Count < 2 then exit;
      q.Op := coScale;
      q.Low := Color(0, $F8696B);
      q.High := Color(colors.Count - 1, $63BE7B);
      if colors.Count > 2 then q.Mid := Color(1, $FFEB84) else q.Mid := -1;
      if stops.Count = colors.Count then
      begin
        if not (Point(0, 'min', 'min', -1) and Point(stops.Count - 1, 'max', 'max', -1) and
          ((stops.Count = 2) or Point(1, 'percent', 'percentile', 50))) then q.Stops := AllPoints
        else if (stops.Count = 3) and Point(1, 'percentile', 'percentile', 50) then q.V1 := 'percentile';
      end;
      exit(True);
    finally
      colors.Free;
      stops.Free;
    end;
  end;
  if typ = 'dataBar' then
  begin
    e := Child(n, 'dataBar');
    colors := NodeChildren(e, 'color');
    stops := NodeChildren(e, 'cfvo');
    try
      q.Op := coBar;
      q.Low := Color(0, $638EC6);
      if (stops.Count = 2) and not (Point(0, 'min', 'min', -1) and Point(1, 'max', 'max', -1)) then q.Stops := AllPoints;
      q.HideValue := Attr(e, 'showValue') = '0';
      exit(True);
    finally
      colors.Free;
      stops.Free;
    end;
  end;
  if typ = 'iconSet' then
  begin
    e := Child(n, 'iconSet');
    if e = nil then exit;
    q.Op := coIcons;
    q.IconSet := -1;
    if Attr(e, 'iconSet') = '' then q.IconSet := 1          { what Excel takes when none is named }
    else
      for i := 0 to High(CondIconSets) do
        if Attr(e, 'iconSet') = CondIconSets[i] then q.IconSet := i;
    if q.IconSet < 0 then exit;
    stops := NodeChildren(e, 'cfvo');
    try
      if stops.Count <> IconCount(q.IconSet) then exit;
      for i := 1 to stops.Count - 1 do
        if not Point(i, 'percent', 'percent', IconPercent(stops.Count, i)) then q.Stops := AllPoints;
      q.Reverse := On_(e, 'reverse');
      q.HideValue := Attr(e, 'showValue') = '0';
      exit(True);
    finally
      stops.Free;
    end;
  end;
end;

type
  TFound = record
    Priority: Integer;
    Rule: TCondRule;
  end;
  TFounds = array of TFound;

{ one more of something the file holds and this program does not keep }
procedure LeftOut(list: TStrings; const what: string; n: Integer = 1);
begin
  if (list <> nil) and (n > 0) then list.Values[what] := IntToStr(StrToIntDef(list.Values[what], 0) + n);
end;

{ a rule of the file without its priority and the number of its format, which are given anew }
function BareRule(n: TDOMNode): string;

  procedure Drop(const attr: string);
  var
    at, to_: Integer;
  begin
    at := Pos(' ' + attr + '="', Result);
    if (at = 0) or (at > Pos('>', Result)) then exit;
    to_ := at + Length(attr) + 3;
    while (to_ <= Length(Result)) and (Result[to_] <> '"') do Inc(to_);
    Delete(Result, at, to_ - at + 1);
  end;

begin
  Result := Trim(ElementXml(n));
  Drop('priority');
  Drop('dxfId');
end;

{ the newer entries: each belongs to a rule read already (a data bar's settings), or is a rule of its own }
procedure ReadCondExt(doc: TXMLDocument; var found: TFounds; var n: Integer);
var
  exts, blocks, rules: TList;
  i, j, k, m: Integer;
  block, ref: TDOMNode;
  id, xml: string;
  rects: TRects;
  paired: Boolean;
begin
  exts := NodeChildren(Child(doc.DocumentElement, 'extLst'), 'ext');
  try
    for i := 0 to exts.Count - 1 do
    begin
      blocks := NodeChildren(Child(TDOMNode(exts[i]), 'x14:conditionalFormattings'), 'x14:conditionalFormatting');
      try
        for j := 0 to blocks.Count - 1 do
        begin
          block := TDOMNode(blocks[j]);
          ref := Child(block, 'xm:sqref');
          if ref = nil then continue;
          rects := ReadSqref(AllText(ref));
          if rects = nil then continue;
          xml := Trim(ElementXml(block));
          paired := False;
          rules := NodeChildren(block, 'x14:cfRule');
          try
            for k := 0 to rules.Count - 1 do
            begin
              id := Attr(TDOMNode(rules[k]), 'id');
              if id <> '' then
                for m := 0 to n - 1 do
                  if Pos('>' + id + '<', found[m].Rule.XlXml) > 0 then
                  begin
                    found[m].Rule.XlExt := xml;
                    paired := True;
                  end;
            end;
          finally
            rules.Free;
          end;
          if not paired then
          begin
            SetLength(found, n + 1);
            found[n].Priority := MaxInt;
            found[n].Rule := NewCondRule(rects[0], coKept, '', '');
            found[n].Rule.XlExt := xml;
            Inc(n);
          end;
        end;
      finally
        blocks.Free;
      end;
    end;
  finally
    exts.Free;
  end;
end;

procedure ReadSheetConds(sh: TSheet; doc: TXMLDocument; const dxfs: TCondList; left: TStrings);
var
  blocks, rules: TList;
  found: TFounds;
  rects: TRects;
  i, j, k, n, pri: Integer;
  q, one: TCondRule;
  t: TFound;
  simplified: Boolean;
  xl: string;
begin
  found := nil;
  n := 0;
  blocks := NodeChildren(doc.DocumentElement, 'conditionalFormatting');
  try
    for i := 0 to blocks.Count - 1 do
    begin
      rects := ReadSqref(Attr(TDOMNode(blocks[i]), 'sqref'));
      if rects = nil then Continue;
      rules := NodeChildren(TDOMNode(blocks[i]), 'cfRule');
      try
        for j := 0 to rules.Count - 1 do
        begin
          q := NewCondRule(rects[0], 0, '', '');
          if not ReadCfRule(TDOMNode(rules[j]), dxfs, q, simplified) then
          begin
            xl := q.XlDxf;
            q := NewCondRule(rects[0], coKept, '', '');
            q.XlDxf := xl;
            LeftOut(left, 'conditional formats that are not shown (saved back to .xlsx)');
          end
          else if simplified then
            LeftOut(left, 'settings of colour scales, data bars or icons (not shown; saved back to .xlsx)');
          q.XlXml := BareRule(TDOMNode(rules[j]));
          pri := StrToIntDef(Attr(TDOMNode(rules[j]), 'priority'), MaxInt);
          for k := 0 to High(rects) do
          begin
            one := q;
            one.R1 := rects[k].R1; one.C1 := rects[k].C1; one.R2 := rects[k].R2; one.C2 := rects[k].C2;
            { a formula is written for the first cell of the first range }
            if (one.Op = coFormula) and (k > 0) then one.V1 := OffsetFormula(q.V1, one.R1 - q.R1, one.C1 - q.C1);
            { (a formula of the file's rule is for the first range only) }
            if (k > 0) and (one.Op <> coKept) and (Pos('<formula>', one.XlXml) > 0) then one.XlXml := '';
            one.XlSig := CondSig(one);
            SetLength(found, n + 1);
            found[n].Priority := pri;
            found[n].Rule := one;
            Inc(n);
          end;
        end;
      finally
        rules.Free;
      end;
    end;
  finally
    blocks.Free;
  end;
  { by priority, keeping the order of equals }
  for i := 1 to n - 1 do
  begin
    t := found[i];
    j := i - 1;
    while (j >= 0) and (found[j].Priority > t.Priority) do
    begin
      found[j + 1] := found[j];
      Dec(j);
    end;
    found[j + 1] := t;
  end;
  ReadCondExt(doc, found, n);
  for i := 0 to n - 1 do sh.Layout.AddCond(found[i].Rule);
end;

{ a bound of a validation: a number, or a date as DATE(y,m,d) or a day number; False: cells or a calculation }
function ReadBound(kind: Integer; const f: string; out v: string): Boolean;
var
  s: string;
  d: Double;
  parts: TStringArray;
  day: TDateTime;
  n: Integer;
  { cells or a calculation }
  function Worked: Boolean;
  var
    fo: TFormula;
    at_: Integer;
  begin
    Result := (s <> '') and CompileFormula('=' + ExcelToOpenFormula(s), fo, at_);
    if not Result then exit;
    v := fo.Text;
    if Copy(v, 1, 1) <> '=' then v := '=' + v;
    fo.Free;
  end;

begin
  Result := False;
  s := Trim(f);
  if kind = 7 then exit(Worked);
  if kind = 6 then
  begin
    n := -1;
    if IsNum(s, d) and (d >= 0) and (d < 1) then n := Round(d * 86400)
    else if (UpperCase(Copy(s, 1, 5)) = 'TIME(') and (Copy(s, Length(s), 1) = ')') then
    begin
      parts := Copy(s, 6, Length(s) - 6).Split([',']);
      if Length(parts) = 3 then
        n := StrToIntDef(Trim(parts[0]), 0) * 3600 + StrToIntDef(Trim(parts[1]), 0) * 60 + StrToIntDef(Trim(parts[2]), 0);
    end;
    if n < 0 then exit(Worked);
    v := Format('%.2d:%.2d', [n div 3600, n div 60 mod 60]);
    if n mod 60 <> 0 then v := v + Format(':%.2d', [n mod 60]);
    exit(True);
  end;
  if kind = 4 then
  begin
    if (UpperCase(Copy(s, 1, 5)) = 'DATE(') and (Copy(s, Length(s), 1) = ')') then
    begin
      parts := Copy(s, 6, Length(s) - 6).Split([',']);
      if (Length(parts) <> 3) or not TryEncodeDate(StrToIntDef(Trim(parts[0]), 0), StrToIntDef(Trim(parts[1]), 0),
        StrToIntDef(Trim(parts[2]), 0), day) then exit(Worked);
    end
    else
    begin
      if not IsNum(s, d) or (d < 1) or (d > 2958465) then exit(Worked);
      day := Int(d) + DateShift;
    end;
    v := FormatDateTime('yyyy-mm-dd', day);
    exit(True);
  end;
  if not IsNum(s, d) then exit(Worked);
  v := s;
  Result := True;
end;

function ParseNameTarget(const s: string; out sheet: string; out g: TRange): Boolean; forward;

procedure ReadSheetValidations(sh: TSheet; doc: TXMLDocument; left: TStrings);
var
  list, exts, more: TList;
  node, e: TDOMNode;
  rects: TRects;
  i, k, p, r1, c1, r2, c2: Integer;
  q: TValRule;
  s, f1, f2, sheet: string;
  g: TRange;
  ok: Boolean;
begin
  list := NodeChildren(Child(doc.DocumentElement, 'dataValidations'), 'dataValidation');
  { Excel puts the rules that look at another sheet apart, in an extension }
  exts := NodeChildren(Child(doc.DocumentElement, 'extLst'), 'ext');
  try
    for i := 0 to exts.Count - 1 do
    begin
      more := NodeChildren(Child(TDOMNode(exts[i]), 'x14:dataValidations'), 'x14:dataValidation');
      list.AddList(more);
      more.Free;
    end;
  finally
    exts.Free;
  end;
  try
    for i := 0 to list.Count - 1 do
    begin
      node := TDOMNode(list[i]);
      q := NewValRule(NormRange(1, 1, 1, 1), 5, 0, '', '');
      s := Attr(node, 'type');
      if (s <> '') and (s <> 'none') then
      begin
        q.Kind := -1;
        for k := 0 to High(ValTypes) do
          if (ValTypes[k] <> '') and (s = ValTypes[k]) then q.Kind := k;
        if q.Kind < 0 then
        begin
          LeftOut(left, 'validation rules');
          Continue;
        end;
      end;
      s := Attr(node, 'operator');
      for k := 0 to 7 do
        if s = ValOps[k] then q.Op := k;
      q.AllowBlank := (Attr(node, 'allowBlank') = '1') or (Attr(node, 'allowBlank') = 'true');
      for k := 1 to 2 do
        if Attr(node, 'errorStyle') = ValStyles[k] then q.Style := k;
      q.Title := Attr(node, 'errorTitle');
      q.Msg := Attr(node, 'error');
      if (Attr(node, 'showInputMessage') = '1') or (Attr(node, 'showInputMessage') = 'true') then
      begin
        q.InTitle := Attr(node, 'promptTitle');
        q.InMsg := Attr(node, 'prompt');
      end;
      { without this Excel takes any entry: only the message is of use }
      if (q.Kind <> 5) and (Attr(node, 'showErrorMessage') <> '1') and (Attr(node, 'showErrorMessage') <> 'true') then
        q.Kind := 5;
      f1 := ''; f2 := '';
      e := Child(node, 'formula1');
      if e = nil then e := Child(Child(node, 'x14:formula1'), 'xm:f');
      if e <> nil then f1 := Trim(AllText(e));
      e := Child(node, 'formula2');
      if e = nil then e := Child(Child(node, 'x14:formula2'), 'xm:f');
      if e <> nil then f2 := Trim(AllText(e));
      ok := True;
      if q.Kind = 2 then
      begin
        q.Op := 0;
        if (Length(f1) >= 2) and (f1[1] = '"') then q.V1 := StringReplace(Copy(f1, 2, Length(f1) - 2), '""', '"', [rfReplaceAll])
        else
        begin
          s := StringReplace(f1, '$', '', [rfReplaceAll]);
          p := Pos(':', s);
          ok := (p > 0) and ParseRef(Copy(s, 1, p - 1), r1, c1) and ParseRef(Copy(s, p + 1, MaxInt), r2, c2);
          q.V1 := s;
          if not ok then
          begin
            { cells of another sheet, or a name }
            if ParseNameTarget(f1, sheet, g) then
            begin
              if (Pos(' ', sheet) > 0) or (Pos('.', sheet) > 0) then sheet := '''' + sheet + '''';
              q.V1 := '=' + sheet + '.' + ColLetters(g.C1) + IntToStr(g.R1) + ':' + ColLetters(g.C2) + IntToStr(g.R2);
              ok := True;
            end
            else if IsValidName(f1) then
            begin
              q.V1 := '=' + f1;
              ok := True;
            end;
          end;
        end;
      end
      else if q.Kind = 7 then
      begin
        q.Op := 0;
        ok := ReadBound(q.Kind, f1, q.V1);
      end
      else if q.Kind <> 5 then
      begin
        ok := ReadBound(q.Kind, f1, q.V1);
        if ok and (q.Op in [0, 1]) then ok := ReadBound(q.Kind, f2, q.V2);
      end
      else
      begin
        q.Op := 0;
        ok := (q.InTitle <> '') or (q.InMsg <> '');
      end;
      if not ok then
      begin
        { a rule that neither limits nor says anything is no loss }
        if q.Kind <> 5 then LeftOut(left, 'validation rules');
        Continue;
      end;
      s := Attr(node, 'sqref');
      e := Child(node, 'xm:sqref');
      if e <> nil then s := AllText(e);
      rects := ReadSqref(s);
      for k := 0 to High(rects) do
      begin
        q.R1 := rects[k].R1; q.C1 := rects[k].C1; q.R2 := rects[k].R2; q.C2 := rects[k].C2;
        sh.Layout.AddVal(q);
      end;
    end;
  finally
    list.Free;
  end;
end;

{ ---- named ranges ---- }

{ Excel refuses R and C, and our one letter macro names mean nothing to it }
function ExcelTakesName(const name: string): Boolean;
begin
  Result := not SameText(name, 'R') and not SameText(name, 'C') and (Copy(name, 1, 1) <> '\');
end;

{ the text of a name with each "Sheet!" of the book as a number, which a rename does not upset; and back ('' when a
  sheet it speaks of is gone) }
function SheetsToNumbers(book: TWorkbook; const s: string): string;
var
  i, p, from: Integer;
  what, rest: string;
  quoted: Boolean;
begin
  Result := s;
  for i := 0 to book.Count - 1 do
    for quoted := False to True do
    begin
      if quoted then what := '''' + StringReplace(book.Names[i], '''', '''''', [rfReplaceAll]) + '''!'
      else what := book.Names[i] + '!';
      from := 1;
      repeat
        p := PosEx(LowerCase(what), LowerCase(Result), from);
        if p = 0 then break;
        { "Data!" is not to be found in "MyData!" }
        if quoted or (p = 1) or not (Result[p - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '''']) then
        begin
          rest := Copy(Result, p + Length(what), MaxInt);
          Result := Copy(Result, 1, p - 1) + #1 + IntToStr(book[i].SheetId) + #1 + rest;
        end;
        from := p + 1;
      until False;
    end;
end;

function NumbersToSheets(book: TWorkbook; const s: string): string;
var
  i: Integer;
begin
  Result := s;
  for i := 0 to book.Count - 1 do
    Result := StringReplace(Result, #1 + IntToStr(book[i].SheetId) + #1,
      '''' + StringReplace(book.Names[i], '''', '''''', [rfReplaceAll]) + '''!', [rfReplaceAll]);
  if Pos(#1, Result) > 0 then Result := '';
end;

{ a name only one sheet has is the workbook's; one several sheets have stays each sheet's own }
{ 'Sheet 1'! as Excel writes it in front of a range }
function SheetPrefix(book: TWorkbook; i: Integer): string;
begin
  Result := '''' + StringReplace(book.Names[i], '''', '''''', [rfReplaceAll]) + '''!';
end;

function PrintAreaText(book: TWorkbook; i: Integer): string;
var
  k: Integer;
  m: TMerge;
  s: string;
begin
  Result := '';
  for k := 0 to High(book[i].Layout.PrintAreas) do
  begin
    m := book[i].Layout.PrintAreas[k];
    if (m.R1 = 1) and (m.R2 >= MaxRow) then s := '$' + ColLetters(m.C1) + ':$' + ColLetters(m.C2)
    else if (m.C1 = 1) and (m.C2 >= MaxCol) then s := '$' + IntToStr(m.R1) + ':$' + IntToStr(m.R2)
    else s := '$' + ColLetters(m.C1) + '$' + IntToStr(m.R1) + ':$' + ColLetters(m.C2) + '$' + IntToStr(m.R2);
    if Result <> '' then Result := Result + ',';
    Result := Result + SheetPrefix(book, i) + s;
  end;
end;

{ columns first, as Excel writes them }
function PrintTitlesText(book: TWorkbook; i: Integer): string;
var
  lay: TSheetLayout;
begin
  Result := '';
  lay := book[i].Layout;
  if lay.TitleCol1 > 0 then Result := SheetPrefix(book, i) + '$' + ColLetters(lay.TitleCol1) + ':$' + ColLetters(lay.TitleCol2);
  if lay.TitleRow1 > 0 then
  begin
    if Result <> '' then Result := Result + ',';
    Result := Result + SheetPrefix(book, i) + '$' + IntToStr(lay.TitleRow1) + ':$' + IntToStr(lay.TitleRow2);
  end;
end;

function DefinedNamesXml(book: TWorkbook): string;
var
  list: TStringList;
  i, j, k: Integer;
  g, other: TRange;
  s: string;
  attr_: string;
begin
  Result := '';
  list := TStringList.Create;
  try
    for i := 0 to book.Count - 1 do
    begin
      book[i].NameList(list);
      for k := 0 to list.Count - 1 do
      begin
        if not ExcelTakesName(list[k]) or not book[i].FindName(list[k], g) then Continue;
        attr_ := '';
        for j := 0 to book.Count - 1 do
          if (j <> i) and book[j].FindName(list[k], other) then attr_ := ' localSheetId="' + IntToStr(i) + '"';
        Result := Result + '<definedName name="' + XmlEsc(list[k]) + '"' + attr_ + '>' +
          XmlEsc('''' + StringReplace(book.Names[i], '''', '''''', [rfReplaceAll]) + '''!$' + ColLetters(g.C1) + '$' + IntToStr(g.R1) +
          ':$' + ColLetters(g.C2) + '$' + IntToStr(g.R2)) + '</definedName>';
      end;
    end;
  finally
    list.Free;
  end;
  { print areas and repeated rows and columns }
  for i := 0 to book.Count - 1 do
  begin
    s := PrintAreaText(book, i);
    if s <> '' then Result := Result + '<definedName name="_xlnm.Print_Area" localSheetId="' + IntToStr(i) + '">' + XmlEsc(s) + '</definedName>';
    s := PrintTitlesText(book, i);
    if s <> '' then Result := Result + '<definedName name="_xlnm.Print_Titles" localSheetId="' + IntToStr(i) + '">' + XmlEsc(s) + '</definedName>';
  end;
  { the names held from the file, unless the name is one of cells now }
  for i := 0 to High(book.KeptNames) do
  begin
    attr_ := '';
    if book.KeptNames[i].Sheet <> 0 then
    begin
      for j := 0 to book.Count - 1 do
        if book[j].SheetId = book.KeptNames[i].Sheet then attr_ := ' localSheetId="' + IntToStr(j) + '"';
      if attr_ = '' then Continue;            { its sheet is gone }
    end;
    for j := 0 to book.Count - 1 do
      if book[j].FindName(book.KeptNames[i].Name, g) and ((book.KeptNames[i].Sheet = 0) or (book[j].SheetId = book.KeptNames[i].Sheet)) then break;
    if (book.Count > 0) and (j < book.Count) and book[j].FindName(book.KeptNames[i].Name, g) then Continue;
    if book.KeptNames[i].Moved then s := OpenToExcelFormula(Copy(book.KeptNames[i].F.Text, 2, MaxInt))
    else s := NumbersToSheets(book, book.KeptNames[i].Text);
    if s = '' then Continue;
    { one the sheet now has of its own takes the place of what was held }
    for j := 0 to book.Count - 1 do
      if book[j].SheetId = book.KeptNames[i].Sheet then
        if (SameText(book.KeptNames[i].Name, '_xlnm.Print_Area') and (PrintAreaText(book, j) <> '')) or
           (SameText(book.KeptNames[i].Name, '_xlnm.Print_Titles') and (PrintTitlesText(book, j) <> '')) then s := '';
    if s = '' then Continue;
    if book.KeptNames[i].Hidden then attr_ := attr_ + ' hidden="1"';
    if book.KeptNames[i].Comment <> '' then attr_ := attr_ + ' comment="' + XmlEsc(book.KeptNames[i].Comment) + '"';
    Result := Result + '<definedName name="' + XmlEsc(book.KeptNames[i].Name) + '"' + attr_ + '>' + XmlEsc(s) + '</definedName>';
  end;
  if Result <> '' then Result := '<definedNames>' + Result + '</definedNames>';
end;

{ "Sheet1!$A$1:$B$2", "'My sheet'!$A$1", "Data!$A:$C": False for anything else (a constant, a calculation, several areas) }
function ParseNameTarget(const s: string; out sheet: string; out g: TRange): Boolean;
var
  p, q: Integer;
  cells, a, b: string;
  r1, c1, r2, c2: Integer;

  { a cell, or a whole column or row, which runs to the edge }
  function Part(const x: string; isEnd: Boolean; out r, c: Integer): Boolean;
  var
    i: Integer;
  begin
    if ParseRef(x, r, c) then exit(True);
    r := 0; c := 0;
    if x = '' then exit(False);
    if x[1] in ['0'..'9'] then
    begin
      r := StrToIntDef(x, 0);
      if isEnd then c := MaxCol else c := 1;
      exit(r > 0);
    end;
    for i := 1 to Length(x) do
    begin
      if not (UpCase(x[i]) in ['A'..'Z']) then exit(False);
      c := c * 26 + Ord(UpCase(x[i])) - 64;
    end;
    if isEnd then r := MaxRow else r := 1;
    Result := True;
  end;

begin
  Result := False;
  p := LastDelimiter('!', s);
  if p < 2 then exit;
  sheet := Trim(Copy(s, 1, p - 1));
  if (Length(sheet) >= 2) and (sheet[1] = '''') and (sheet[Length(sheet)] = '''') then
    sheet := StringReplace(Copy(sheet, 2, Length(sheet) - 2), '''''', '''', [rfReplaceAll]);
  cells := StringReplace(Trim(Copy(s, p + 1, MaxInt)), '$', '', [rfReplaceAll]);
  q := Pos(':', cells);
  if q = 0 then
  begin
    if not ParseRef(cells, r1, c1) then exit;
    r2 := r1; c2 := c1;
  end
  else
  begin
    a := Copy(cells, 1, q - 1);
    b := Copy(cells, q + 1, MaxInt);
    if not (Part(a, False, r1, c1) and Part(b, True, r2, c2)) then exit;
  end;
  if (r1 > MaxRow) or (c1 > MaxCol) then exit;
  g := NormRange(r1, c1, Min(r2, MaxRow), Min(c2, MaxCol));
  Result := True;
end;

{ one part of a print range, without its sheet: $A$1:$C$5, $A$1, $A:$C (whole columns) or $1:$5 (whole rows) }
function ParsePrintPart(const s: string; out m: TMerge; out wholeCols, wholeRows: Boolean): Boolean;
var
  p: Integer;
  a, b: string;

  function One(x: string; out r, c: Integer): Boolean;
  var
    i: Integer;
  begin
    x := UpperCase(StringReplace(x, '$', '', [rfReplaceAll]));
    r := 0; c := 0; i := 1;
    while (i <= Length(x)) and (x[i] in ['A'..'Z']) and (c <= HardMaxCol) do
    begin
      c := c * 26 + Ord(x[i]) - Ord('A') + 1;
      Inc(i);
    end;
    if i <= Length(x) then
    begin
      r := StrToIntDef(Copy(x, i, MaxInt), -1);
      if r < 1 then exit(False);
    end;
    Result := ((r > 0) or (c > 0)) and (c <= MaxCol);
  end;

begin
  Result := False;
  wholeCols := False;
  wholeRows := False;
  p := Pos(':', s);
  if p = 0 then begin a := s; b := s; end
  else begin a := Copy(s, 1, p - 1); b := Copy(s, p + 1, MaxInt); end;
  if not One(a, m.R1, m.C1) or not One(b, m.R2, m.C2) then exit;
  if (m.R1 = 0) and (m.R2 = 0) then begin wholeCols := True; m.R1 := 1; m.R2 := MaxRow; end
  else if (m.C1 = 0) and (m.C2 = 0) then begin wholeRows := True; m.C1 := 1; m.C2 := MaxCol; end
  else if (m.R1 = 0) or (m.R2 = 0) or (m.C1 = 0) or (m.C2 = 0) then exit;
  Result := (m.R1 <= m.R2) and (m.C1 <= m.C2) and (m.R2 <= MaxRow);
end;

{ _xlnm.Print_Area and _xlnm.Print_Titles of sheet at; False when it is more than this program holds }
function TakePrintName(book: TWorkbook; at: Integer; const name, text: string): Boolean;
var
  parts: TStringList;
  i, k, p: Integer;
  quoted, titles, wholeCols, wholeRows: Boolean;
  s, sheet: string;
  m: TMerge;
  areas: array of TMerge;
  r1, r2, c1, c2: Integer;
begin
  Result := False;
  titles := SameText(name, '_xlnm.Print_Titles');
  parts := TStringList.Create;
  try
    { the parts are divided by commas outside a quoted sheet name }
    quoted := False;
    k := 1;
    for i := 1 to Length(text) do
      if text[i] = '''' then quoted := not quoted
      else if (text[i] = ',') and not quoted then
      begin
        parts.Add(Copy(text, k, i - k));
        k := i + 1;
      end;
    parts.Add(Copy(text, k, MaxInt));
    areas := nil;
    r1 := 0; r2 := 0; c1 := 0; c2 := 0;
    for i := 0 to parts.Count - 1 do
    begin
      s := Trim(parts[i]);
      p := LastDelimiter('!', s);
      if p = 0 then exit;
      sheet := Copy(s, 1, p - 1);
      if (Length(sheet) >= 2) and (sheet[1] = '''') then
        sheet := StringReplace(Copy(sheet, 2, Length(sheet) - 2), '''''', '''', [rfReplaceAll]);
      if not SameText(sheet, book.Names[at]) then exit;
      if not ParsePrintPart(Copy(s, p + 1, MaxInt), m, wholeCols, wholeRows) then exit;
      if not titles then
      begin
        SetLength(areas, Length(areas) + 1);
        areas[High(areas)] := m;
      end
      else if wholeRows and (r1 = 0) then begin r1 := m.R1; r2 := m.R2; end
      else if wholeCols and (c1 = 0) then begin c1 := m.C1; c2 := m.C2; end
      else exit;
    end;
    if titles then
    begin
      book[at].Layout.TitleRow1 := r1; book[at].Layout.TitleRow2 := r2;
      book[at].Layout.TitleCol1 := c1; book[at].Layout.TitleCol2 := c2;
    end
    else
      book[at].Layout.PrintAreas := areas;
    Result := True;
  finally
    parts.Free;
  end;
end;

type
  { only looks: whether any reference would read differently from another cell }
  TRelativeProbe = class(TRefMapper)
  public
    Relative: Boolean;
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
    function MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean; override;
  end;

function TRelativeProbe.Applies(refSheet: Integer): Boolean;
begin
  Result := True;
end;

function TRelativeProbe.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  if not (absR and absC) then Relative := True;
  Result := True;
end;

function TRelativeProbe.MapRange(var r1, c1, r2, c2: Integer; absR1, absC1, absR2, absC2: Boolean): Boolean;
begin
  { a whole column or row has no other end to fix }
  if (r1 = 1) and (r2 >= MaxRow) then begin if not (absC1 and absC2) then Relative := True; end
  else if (c1 = 1) and (c2 >= MaxCol) then begin if not (absR1 and absR2) then Relative := True; end
  else if not (absR1 and absC1 and absR2 and absC2) then Relative := True;
  Result := True;
end;

{ the formula of a defined name, when it can be worked out here: one that reads cells relative to the cell using it
  cannot (nil) }
function NameAsFormula(const text: string): TFormula;
var
  f: TFormula;
  at: Integer;
  probe: TRelativeProbe;
begin
  Result := nil;
  if (text = '') or not CompileFormula('=' + ExcelToOpenFormula(text), f, at) then exit;
  probe := TRelativeProbe.Create;
  try
    f.MappedText(probe);
    if probe.Relative then f.Free else Result := f;
  finally
    probe.Free;
  end;
end;

procedure ReadNames(book: TWorkbook; wdoc: TXMLDocument; left: TStrings);
var
  list: TList;
  pass, i, local, at: Integer;
  node: TDOMNode;
  name, sheet: string;
  g: TRange;
  ok: Boolean;
  k: TKeptName;
begin
  k := Default(TKeptName);
  book.ClearKeptNames;
  list := NodeChildren(Child(wdoc.DocumentElement, 'definedNames'), 'definedName');
  try
    { the workbook's first, so that a sheet's own of the same name takes its place }
    for pass := 0 to 1 do
      for i := 0 to list.Count - 1 do
      begin
        node := TDOMNode(list[i]);
        local := StrToIntDef(Attr(node, 'localSheetId'), -1);
        if (local >= 0) <> (pass = 1) then Continue;
        name := Attr(node, 'name');
        if SameText(name, '_xlnm.Print_Area') or SameText(name, '_xlnm.Print_Titles') then
        begin
          if (local < 0) or (local >= book.Count) then Continue;
          if TakePrintName(book, local, name, AllText(node)) then Continue;
          { a formula, or a sheet that is gone: held as it is }
          k.Name := name;
          k.Text := SheetsToNumbers(book, AllText(node));
          k.Comment := '';
          k.Hidden := False;
          k.Sheet := book[local].SheetId;
          SetLength(book.KeptNames, Length(book.KeptNames) + 1);
          book.KeptNames[High(book.KeptNames)] := k;
          Continue;
        end;
        if SameText(Copy(name, 1, 6), '_xlnm.') then Continue;       { the filter and its criteria }
        at := -1;
        ok := IsValidName(name) and ParseNameTarget(AllText(node), sheet, g);
        if ok then
          for at := book.Count - 1 downto -1 do
            if (at < 0) or SameText(book.Names[at], sheet) then break;
        { a sheet's own name for cells of another sheet has no place here }
        if ok and (at >= 0) and ((local < 0) or (local = at)) then book[at].SetName(name, g)
        else
        begin
          { held for saving back; one of a sheet the file does not have is nothing to keep }
          if local >= book.Count then Continue;
          k.Name := name;
          k.Text := SheetsToNumbers(book, AllText(node));
          k.Comment := Attr(node, 'comment');
          k.Hidden := (Attr(node, 'hidden') = '1') or (Attr(node, 'hidden') = 'true');
          if local >= 0 then k.Sheet := book[local].SheetId else k.Sheet := 0;
          if not k.Hidden and IsValidName(name) then k.F := NameAsFormula(AllText(node));
          SetLength(book.KeptNames, Length(book.KeptNames) + 1);
          book.KeptNames[High(book.KeptNames)] := k;
          k.F := nil;
          if not k.Hidden and (book.KeptNames[High(book.KeptNames)].F = nil) then LeftOut(left, 'names that are not cells (saved back to .xlsx, not usable here)');
        end;
      end;
  finally
    list.Free;
  end;
end;

{ ---- AutoFilter ---- }

{ the comparisons of a filter rule, as written in front of it and as XLSX names them }
const
  RuleSigns: array[0..5] of string = ('<>', '>=', '<=', '>', '<', '=');
  RuleNames: array[0..5] of string = ('notEqual', 'greaterThanOrEqual', 'lessThanOrEqual', 'greaterThan', 'lessThan', 'equal');

function RuleXml(rule: string): string;
var
  i: Integer;
  name: string;
begin
  name := '';
  for i := 0 to High(RuleSigns) do
    if Copy(rule, 1, Length(RuleSigns[i])) = RuleSigns[i] then
    begin
      name := ' operator="' + RuleNames[i] + '"';
      Delete(rule, 1, Length(RuleSigns[i]));
      break;
    end;
  if rule = '' then
  begin
    { Excel writes "not blank" as not equal to a space }
    if name = ' operator="notEqual"' then rule := ' '
    else exit('<filters blank="1"/>');
  end;
  Result := '<customFilters><customFilter' + name + ' val="' + XmlEsc(rule) + '"/></customFilters>';
end;

{ one column of a filter: what it was set to }
function FilterColumnXml(colId: Integer; const value: string): string;
var
  list: TStringList;
  i: Integer;
  blank, items: string;
begin
  Result := '<filterColumn colId="' + IntToStr(colId) + '">';
  if Copy(value, 1, 1) = AutoRule then Result := Result + RuleXml(Copy(value, 2, MaxInt))
  else
  begin
    list := TStringList.Create;
    try
      ChoicesIn(value, list);
      blank := '';
      items := '';
      for i := 0 to list.Count - 1 do
        if list[i] = '' then blank := ' blank="1"'
        else items := items + '<filter val="' + XmlEsc(list[i]) + '"/>';
    finally
      list.Free;
    end;
    if items = '' then Result := Result + '<filters' + blank + '/>'
    else Result := Result + '<filters' + blank + '>' + items + '</filters>';
  end;
  Result := Result + '</filterColumn>';
end;

{ and read: False when it is something there is no holding here (dates by group, two comparisons) }
function ReadFilterColumn(node: TDOMNode; out value: string): Boolean;
var
  f: TDOMNode;
  values, rules, dates: TList;
  op, v: string;
  k: Integer;
  blank: Boolean;
  chosen: TStringList;
begin
  value := '';
  f := Child(node, 'filters');
  values := NodeChildren(f, 'filter');
  rules := NodeChildren(Child(node, 'customFilters'), 'customFilter');
  try
    blank := (f <> nil) and ((Attr(f, 'blank') = '1') or (Attr(f, 'blank') = 'true'));
    dates := NodeChildren(f, 'dateGroupItem');
    Result := (f <> nil) and (dates.Count = 0) and (values.Count + Ord(blank) >= 1);
    dates.Free;
    if Result then
    begin
      chosen := TStringList.Create;
      for k := 0 to values.Count - 1 do chosen.Add(Attr(TDOMNode(values[k]), 'val'));
      if blank then chosen.Add('');
      value := ChoiceOf(chosen);
      chosen.Free;
    end
    else if rules.Count = 1 then
    begin
      { one comparison or wildcard }
      op := Attr(TDOMNode(rules[0]), 'operator');
      v := Attr(TDOMNode(rules[0]), 'val');
      if (op = 'notEqual') and (v = ' ') then v := '';
      for k := 0 to High(RuleNames) do
        if (op = RuleNames[k]) and (op <> 'equal') then v := RuleSigns[k] + v;
      value := AutoRule + v;
      Result := True;
    end;
  finally
    values.Free;
    rules.Free;
  end;
end;

function AutoFilterXml(sh: TSheet): string;
var
  lay: TSheetLayout;
  c, k: Integer;
begin
  Result := '';
  lay := sh.Layout;
  if not lay.AutoOn then exit;
  Result := '<autoFilter ref="' + RangeRef(lay.AutoR1, lay.AutoC1, lay.AutoR2, lay.AutoC2) + '"';
  c := 0;
  for k := 0 to High(lay.AutoCols) do Inc(c);
  if c = 0 then exit(Result + '/>');
  Result := Result + '>';
  { in the order of the columns }
  for c := lay.AutoC1 to lay.AutoC2 do
  begin
    k := lay.AutoCrit(c);
    if k < 0 then Continue;
    Result := Result + FilterColumnXml(c - lay.AutoC1, lay.AutoVals[k]);
  end;
  Result := Result + '</autoFilter>';
end;

procedure ReadAutoFilter(sh: TSheet; doc: TXMLDocument; left: TStrings);
var
  af: TDOMNode;
  cols: TList;
  rects: TRects;
  i, col: Integer;
  value: string;
begin
  af := Child(doc.DocumentElement, 'autoFilter');
  if af = nil then exit;
  rects := ReadSqref(Attr(af, 'ref'));
  if rects = nil then exit;
  sh.Layout.AutoR1 := rects[0].R1; sh.Layout.AutoC1 := rects[0].C1;
  sh.Layout.AutoR2 := rects[0].R2; sh.Layout.AutoC2 := rects[0].C2;
  cols := NodeChildren(af, 'filterColumn');
  try
    for i := 0 to cols.Count - 1 do
    begin
      col := rects[0].C1 + StrToIntDef(Attr(TDOMNode(cols[i]), 'colId'), -1);
      { the rows the file hides stay hidden even when the choice cannot be held }
      if (col >= rects[0].C1) and (col <= rects[0].C2) and ReadFilterColumn(TDOMNode(cols[i]), value) then
        sh.Layout.SetAutoCrit(col, value, True)
      else if TDOMNode(cols[i]).FirstChild <> nil then LeftOut(left, 'filter choices');
    end;
  finally
    cols.Free;
  end;
end;
