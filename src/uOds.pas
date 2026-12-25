{ mksheet - the spreadsheet layer of the MK programs (no GUI, no terminal).
  Copyright (C) 2026 The mksheet authors

  This program is free software: you can redistribute it and/or modify
  it under the terms of the GNU General Public License as published by
  the Free Software Foundation, either version 3 of the License, or
  (at your option) any later version.

  This program is distributed in the hope that it will be useful,
  but WITHOUT ANY WARRANTY; without even the implied warranty of
  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
  GNU General Public License for more details.

  You should have received a copy of the GNU General Public License
  along with this program.  If not, see <https://www.gnu.org/licenses/>. }

{ OpenDocument spreadsheets (.ods): the cells, formulas and values of every sheet of a workbook.
  Needs FormulaDialect = fdOpen. }
unit uOds;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook;

{ the workbook should be calculated before it is saved (the file holds the values too) }
procedure SaveOds(book: TWorkbook; const fileName: string);
{ replaces what the workbook holds; raises Exception when the file is no spreadsheet }
procedure LoadOds(book: TWorkbook; const fileName: string);

implementation

uses uPageSetup, uArray, uSafeFile, uFilter, DOM, XMLRead, Zipper, zstream, Math, Generics.Collections, uLimits, uFormula, uDates, uStyles, uNumFmt, uCondFmt, uValidate, uChart, fpjson, jsonparser, uCsv, uPivot, uXlsx, base64, uProtect, StrUtils;

const
  Mime = 'application/vnd.oasis.opendocument.spreadsheet';

function XmlEsc(const s: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(s) do
    case s[i] of
      '&': Result := Result + '&amp;';
      '<': Result := Result + '&lt;';
      '>': Result := Result + '&gt;';
      '"': Result := Result + '&quot;';
      #10: Result := Result + '&#10;';
      #9: Result := Result + '&#9;';
    else
      Result := Result + s[i];
    end;
end;

{ text as the content of a paragraph: a run of spaces after the first one, tabs and line breaks are elements }
function TextPara(const s: string): string;
var
  i, n: Integer;
begin
  Result := '';
  i := 1;
  while i <= Length(s) do
  begin
    case s[i] of
      #10: Result := Result + '<text:line-break/>';
      #9: Result := Result + '<text:tab/>';
      ' ':
        begin
          if (i > 1) and (s[i - 1] <> ' ') then
            Result := Result + ' '
          else
          begin
            n := 1;
            while (i + n <= Length(s)) and (s[i + n] = ' ') do Inc(n);
            Result := Result + '<text:s text:c="' + IntToStr(n) + '"/>';
            Inc(i, n - 1);
          end;
        end;
      '&': Result := Result + '&amp;';
      '<': Result := Result + '&lt;';
      '>': Result := Result + '&gt;';
    else
      Result := Result + s[i];
    end;
    Inc(i);
  end;
end;

procedure PutString(m: TStream; const s: string);
begin
  if s <> '' then m.WriteBuffer(s[1], Length(s));
end;

{ ------------------------------------------------------------------ writing }

type
  TCellList = class
    Items: TList;
    constructor Create;
    destructor Destroy; override;
  end;

constructor TCellList.Create;
begin
  Items := TList.Create;
end;

destructor TCellList.Destroy;
begin
  Items.Free;
  inherited Destroy;
end;

procedure CollectAll(cell: TCell; data: Pointer);
begin
  TList(data).Add(cell);
end;

function ByRowCol(a, b: Pointer): Integer;
begin
  Result := TCell(a).Row - TCell(b).Row;
  if Result = 0 then Result := TCell(a).Col - TCell(b).Col;
end;

var
  SavedBook: TWorkbook;        { the one being written }

{ an .ods file has no tables: a formula that names one is written with the cells it means }
function PlainFormula(sh: TSheet; cell: TCell): string;
var
  text: string;
  f: TFormula;
  at_: Integer;
begin
  Result := cell.Formula.FileText;
  if (sh = nil) or (SavedBook = nil) or (Pos('[', cell.Formula.Text) = 0) then exit;
  text := SavedBook.TableFormula(sh, cell, True);
  if (text <> cell.Formula.Text) and CompileFormula(text, f, at_) then
  begin
    Result := f.FileText;
    f.Free;
  end;
end;

{ sh: the sheet of the cell, for array formulas (nil where only values matter) }
function CellXml(cell: TCell; sh: TSheet = nil): string;
var
  d: Double;
  v: TValue;
  attr, body: string;
  arr: TArrayPlace;
begin
  attr := '';
  body := '';
  if cell.Formula <> nil then
  begin
    if (sh <> nil) and ArrayOf(cell, arr) then
    begin
      if not ArrayWhole(sh, cell.Row, cell.Col, arr) then
        { a block that is no longer whole: each cell takes its own element }
        attr := ' table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1" table:formula="of:=' +
          XmlEsc('INDEX((' + arr.FileText + ');' + IntToStr(arr.Row + 1) + ';' + IntToStr(arr.Col + 1) + ')') + '"'
      else if (arr.Row = 0) and (arr.Col = 0) then
        attr := ' table:number-matrix-columns-spanned="' + IntToStr(arr.Cols) + '" table:number-matrix-rows-spanned="' +
          IntToStr(arr.Rows) + '" table:formula="of:=' + XmlEsc(arr.FileText) + '"';
      { the other cells of a block hold their values only }
    end
    else
      attr := ' table:formula="of:' + XmlEsc(PlainFormula(sh, cell)) + '"';
    v := cell.Val;
    case v.Kind of
      vkNum:
        if v.IsBool then
          attr := attr + ' office:value-type="boolean" office:boolean-value="' + LowerCase(BoolToStr(v.Num <> 0, 'true', 'false')) + '"'
        else
          attr := attr + ' office:value-type="float" office:value="' + NumToRaw(v.Num) + '"';
      vkStr:
        begin
          attr := attr + ' office:value-type="string" office:string-value="' + XmlEsc(v.Str) + '"';
          body := '<text:p>' + TextPara(v.Str) + '</text:p>';
        end;
    else
      attr := attr + ' office:value-type="string" office:string-value="" calcext:value-type="error"';
      body := '<text:p>' + ErrText(v) + '</text:p>';
    end;
  end
  else if IsNumberLiteral(cell.Raw, d) then
    attr := ' office:value-type="float" office:value="' + NumToRaw(d) + '"'
  else
  begin
    if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then body := Copy(cell.Raw, 2, MaxInt) else body := cell.Raw;
    attr := ' office:value-type="string" office:string-value="' + XmlEsc(body) + '"';
    body := '<text:p>' + TextPara(body) + '</text:p>';
  end;
  if body = '' then Result := '<table:table-cell' + attr + '/>'
  else Result := '<table:table-cell' + attr + '>' + body + '</table:table-cell>';
end;

type
  TStyleNames = class
  public
    Cell: TStringList;            { style number -> name }
    Numbers: TStringList;         { format code -> name }
    Cols: TStringList;            { width text -> name }
    Rows: TStringList;            { height text -> name }
    constructor Create;
    destructor Destroy; override;
  end;

constructor TStyleNames.Create;
begin
  Cell := TStringList.Create;
  Numbers := TStringList.Create;
  Cols := TStringList.Create;
  Rows := TStringList.Create;
  Cell.CaseSensitive := True;
  Numbers.CaseSensitive := True;
end;

destructor TStyleNames.Destroy;
begin
  Cell.Free;
  Numbers.Free;
  Cols.Free;
  Rows.Free;
  inherited Destroy;
end;

function Pt(d: Double): string;
begin
  Result := FormatFloat('0.###', d, DefaultFormatSettings) + 'pt';
end;

function BorderXml(const attr: string; const b: TBorder): string;
var
  w, k, c: string;
begin
  if b.Kind = bkNone then exit('');
  w := '0.74pt'; k := 'solid';
  case b.Kind of
    bkHair: w := '0.26pt';
    bkMedium: w := '1.5pt';
    bkThick: w := '2.25pt';
    bkDashed: k := 'dashed';
    bkDotted: k := 'dotted';
    bkDouble: begin w := '1.1pt'; k := 'double'; end;
  end;
  c := ColorToText(b.Color);
  if c = '' then c := '#000000';
  Result := ' ' + attr + '="' + w + ' ' + k + ' ' + c + '"';
end;

function CellStyleXml(const name, dataName: string; const s: TCellStyle): string;
var
  cp, pp, tp: string;
begin
  cp := '';
  if s.BackColor >= 0 then cp := cp + ' fo:background-color="' + ColorToText(s.BackColor) + '"';
  case s.VAlign of
    vaMiddle: cp := cp + ' style:vertical-align="middle"';
    vaTop: cp := cp + ' style:vertical-align="top"';
  end;
  if s.Wrap then cp := cp + ' fo:wrap-option="wrap"';
  { what protecting the sheet does to the cell (without either it is locked, which is the usual) }
  if s.Unlocked and s.HideFormula then cp := cp + ' style:cell-protect="formula-hidden"'
  else if s.Unlocked then cp := cp + ' style:cell-protect="none"'
  else if s.HideFormula then cp := cp + ' style:cell-protect="protected formula-hidden"';
  cp := cp + BorderXml('fo:border-left', s.Borders[0]) + BorderXml('fo:border-right', s.Borders[1]) +
    BorderXml('fo:border-top', s.Borders[2]) + BorderXml('fo:border-bottom', s.Borders[3]);
  pp := '';
  case s.HAlign of
    haLeft: pp := ' fo:text-align="start"';
    haCenter: pp := ' fo:text-align="center"';
    haRight: pp := ' fo:text-align="end"';
    haJustify: pp := ' fo:text-align="justify"';
  end;
  if s.Indent > 0 then pp := pp + ' fo:margin-left="' + Pt(s.Indent * 7.2) + '"';
  tp := '';
  if s.FontName <> '' then tp := tp + ' fo:font-family="' + XmlEsc(s.FontName) + '"';
  if s.FontSize > 0 then tp := tp + ' fo:font-size="' + Pt(s.FontSize) + '"';
  if s.Bold then tp := tp + ' fo:font-weight="bold"';
  if s.Italic then tp := tp + ' fo:font-style="italic"';
  if s.Underline then tp := tp + ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"';
  if s.Strike then tp := tp + ' style:text-line-through-style="solid"';
  if s.FontColor >= 0 then tp := tp + ' fo:color="' + ColorToText(s.FontColor) + '"';
  Result := '<style:style style:name="' + name + '" style:family="table-cell"';
  if dataName <> '' then Result := Result + ' style:data-style-name="' + dataName + '"';
  Result := Result + '>';
  if cp <> '' then Result := Result + '<style:table-cell-properties' + cp + '/>';
  if pp <> '' then Result := Result + '<style:paragraph-properties' + pp + '/>';
  if tp <> '' then Result := Result + '<style:text-properties' + tp + '/>';
  Result := Result + '</style:style>'#10;
end;

{ every style, number format, width and height that a sheet uses, with a name }
procedure CollectStyles(book: TWorkbook; names: TStyleNames);

  procedure AddCell(idx: Word);
  var
    code: string;
  begin
    if names.Cell.IndexOf(IntToStr(idx)) >= 0 then exit;
    names.Cell.AddObject(IntToStr(idx), TObject(PtrInt(0)));
    code := book.Styles.Get(idx).NumFmt;
    if (code <> '') and (names.Numbers.IndexOf(code) < 0) and (CodeToOdfXml('x', code) <> '') then
      names.Numbers.Add(code);
  end;

var
  i, k: Integer;
  keys: TInt64Array;
  cols, rows: TIntArray;
  idx: Word;
  key: string;
  lay: TSheetLayout;
begin
  for i := 0 to book.Count - 1 do
  begin
    lay := book[i].Layout;
    keys := lay.StyledKeys;
    for k := 0 to High(keys) do
    begin
      idx := lay.StyleIndex(Integer(keys[k] shr 16), Integer(keys[k] and $FFFF));
      AddCell(idx);
    end;
    cols := lay.StyledLines(False);
    for k := 0 to High(cols) do AddCell(lay.LineStyle(False, cols[k]));
    rows := lay.StyledLines(True);
    for k := 0 to High(rows) do AddCell(lay.LineStyle(True, rows[k]));
    if Length(cols) + Length(rows) > 0 then AddCell(0);
    cols := lay.ColsSet;
    for k := 0 to High(cols) do
    begin
      key := Pt(lay.ColWidth(cols[k]));
      if names.Cols.IndexOf(key) < 0 then names.Cols.Add(key);
    end;
    rows := lay.RowsSet;
    for k := 0 to High(rows) do
    begin
      key := Pt(lay.RowHeight(rows[k]));
      if names.Rows.IndexOf(key) < 0 then names.Rows.Add(key);
    end;
  end;
end;

function OdsSheetRef(const sheet: string): string; forward;
function OdsAddr(const sheet: string; r, c: Integer): string; forward;
function ParseOdsRange(book: TWorkbook; host: TSheet; const s: string): TChartRef; forward;
function Attr(n: TDOMNode; const name: string): string; forward;
function SparkOdsXml(book: TWorkbook; sh: TSheet): string; forward;

{ ---- conditional formats (as LibreOffice writes them: a style for the look and a condition text) ---- }

function CondStyleName(const q: TCondRule): string;
begin
  Result := 'cf' + IntToHex(q.FontColor and $FFFFFF, 6) + IntToHex(q.BackColor and $FFFFFF, 6) +
    IntToStr(Ord(q.FontColor >= 0)) + IntToStr(Ord(q.BackColor >= 0)) +
    IntToStr(Ord(q.Bold)) + IntToStr(Ord(q.Italic)) + IntToStr(Ord(q.Underline)) + IntToStr(Ord(q.Strike));
end;

function CondStyleXml(const q: TCondRule): string;
var
  cp, tp: string;
begin
  cp := '';
  tp := '';
  if q.BackColor >= 0 then cp := ' fo:background-color="' + ColorToText(q.BackColor) + '"';
  if q.FontColor >= 0 then tp := tp + ' fo:color="' + ColorToText(q.FontColor) + '"';
  if q.Bold then tp := tp + ' fo:font-weight="bold"';
  if q.Italic then tp := tp + ' fo:font-style="italic"';
  if q.Underline then tp := tp + ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"';
  if q.Strike then tp := tp + ' style:text-line-through-style="solid"';
  Result := '<style:style style:name="' + CondStyleName(q) + '" style:family="table-cell">';
  if cp <> '' then Result := Result + '<style:table-cell-properties' + cp + '/>';
  if tp <> '' then Result := Result + '<style:text-properties' + tp + '/>';
  Result := Result + '</style:style>'#10;
end;

function CondValueText(const v: string): string;
var
  d: Double;
  fs: TFormatSettings;
begin
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  if TryStrToFloat(Trim(v), d, fs) then Result := Trim(v)
  else Result := '"' + StringReplace(v, '"', '""', [rfReplaceAll]) + '"';
end;

{ the formula of a rule in OpenFormula form, without its '=' ; '' when it does not compile }
function CondFormulaToOds(const v: string): string;
var
  f: TFormula;
  pos: Integer;
  s: string;
begin
  Result := '';
  s := Trim(v);
  if s = '' then exit;
  if s[1] <> '=' then s := '=' + s;
  if not CompileFormula(s, f, pos) then exit;
  Result := f.FileText;
  if Copy(Result, 1, 1) = '=' then Delete(Result, 1, 1);
  f.Free;
end;

{ the rules that look at the numbers of a range: colour scale, data bar, icon set }
function OdsFlags(const q: TCondRule): string;
begin
  Result := '';
  if q.HideValue then Result := ' calcext:show-value="false"';
  if q.Reverse then Result := Result + ' calcext:reverse="true"';
end;

function CondVisualXml(const q: TCondRule): string;

  function Stop(const tag, kind: string; value, color: Integer): string;
  begin
    Result := '<calcext:' + tag + ' calcext:value="' + IntToStr(value) + '" calcext:type="' + kind + '"';
    if color >= 0 then Result := Result + ' calcext:color="' + ColorToText(color) + '"';
    Result := Result + '/>';
  end;

  { a rule's own point k }
  function Own(const tag: string; k, color: Integer): string;
  var
    s, value, more: string;
    p: Integer;
    d: Double;
    fs: TFormatSettings;
  begin
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    s := q.Stops.Split(['|'])[k];
    more := '';
    { LibreOffice has no "more than"; we keep it for ourselves }
    if Copy(s, 1, 1) = '>' then begin Delete(s, 1, 1); more := ' calcext:gte="false"'; end;
    p := Pos(' ', s);
    value := '0';
    if p > 0 then begin value := Trim(Copy(s, p + 1, MaxInt)); SetLength(s, p - 1); end;
    if s = 'min' then s := 'minimum' else if s = 'max' then s := 'maximum' else if s = 'num' then s := 'number';
    { a value from a cell is a formula to LibreOffice }
    if (s = 'number') and not TryStrToFloat(value, d, fs) then s := 'formula';
    Result := '<calcext:' + tag + ' calcext:value="' + XmlEsc(value) + '" calcext:type="' + s + '"' + more;
    if color >= 0 then Result := Result + ' calcext:color="' + ColorToText(color) + '"';
    Result := Result + '/>';
  end;

var
  k: Integer;
begin
  if q.Stops <> '' then
  begin
    k := Length(q.Stops.Split(['|']));
    if (q.Op = coScale) and (k = 2 + Ord(q.Mid >= 0)) then
    begin
      Result := '<calcext:color-scale>' + Own('color-scale-entry', 0, q.Low);
      if k = 3 then Result := Result + Own('color-scale-entry', 1, q.Mid);
      exit(Result + Own('color-scale-entry', k - 1, q.High) + '</calcext:color-scale>');
    end;
    if (q.Op = coBar) and (k = 2) then
      exit('<calcext:data-bar' + OdsFlags(q) + ' calcext:positive-color="' + ColorToText(q.Low) + '" calcext:negative-color="#ff0000" calcext:axis-color="#000000">' +
        Own('formatting-entry', 0, -1) + Own('formatting-entry', 1, -1) + '</calcext:data-bar>');
    if (q.Op = coIcons) and (k = IconCount(q.IconSet)) then
    begin
      Result := '<calcext:icon-set calcext:icon-set-type="' + CondIconSets[q.IconSet] + '"' + OdsFlags(q) + '>';
      for k := 0 to IconCount(q.IconSet) - 1 do Result := Result + Own('formatting-entry', k, -1);
      exit(Result + '</calcext:icon-set>');
    end;
  end;
  case q.Op of
    coScale:
      begin
        Result := '<calcext:color-scale>' + Stop('color-scale-entry', 'minimum', 0, q.Low);
        if q.Mid >= 0 then
          if q.V1 = 'percentile' then Result := Result + Stop('color-scale-entry', 'percentile', 50, q.Mid)
          else Result := Result + Stop('color-scale-entry', 'percent', 50, q.Mid);
        Result := Result + Stop('color-scale-entry', 'maximum', 0, q.High) + '</calcext:color-scale>';
      end;
    coBar:
      Result := '<calcext:data-bar' + OdsFlags(q) + ' calcext:positive-color="' + ColorToText(q.Low) + '" calcext:negative-color="#ff0000" calcext:axis-color="#000000">' +
        Stop('formatting-entry', 'auto-minimum', 0, -1) + Stop('formatting-entry', 'auto-maximum', 0, -1) + '</calcext:data-bar>';
  else
  begin
    Result := '<calcext:icon-set calcext:icon-set-type="' + CondIconSets[q.IconSet] + '"' + OdsFlags(q) + '>';
    for k := 0 to IconCount(q.IconSet) - 1 do Result := Result + Stop('formatting-entry', 'percent', IconPercent(IconCount(q.IconSet), k), -1);
    Result := Result + '</calcext:icon-set>';
  end;
  end;
end;

function CondConditionText(const q: TCondRule; const base: string): string;

  function Esc(const v: string): string;
  begin
    Result := StringReplace(v, '"', '""', [rfReplaceAll]);
  end;

var
  rng: string;
begin
  case q.Op of
    0: Result := '=' + CondValueText(q.V1);
    1: Result := '!=' + CondValueText(q.V1);
    4: Result := '>' + CondValueText(q.V1);
    5: Result := '<' + CondValueText(q.V1);
    6: Result := '>=' + CondValueText(q.V1);
    7: Result := '<=' + CondValueText(q.V1);
    10: Result := 'between(' + CondValueText(q.V1) + ',' + CondValueText(q.V2) + ')';
    11: Result := 'not-between(' + CondValueText(q.V1) + ',' + CondValueText(q.V2) + ')';
    8: Result := 'formula-is(ISBLANK([.' + base + ']))';
    9: Result := 'formula-is(NOT(ISBLANK([.' + base + '])))';
    2: Result := 'contains-text("' + Esc(q.V1) + '")';
    3: Result := 'begins-with("' + Esc(q.V1) + '")';
    12: Result := 'ends-with("' + Esc(q.V1) + '")';
    17: if q.V2 = '%' then Result := 'top-percent(' + Trim(q.V1) + ')' else Result := 'top-elements(' + Trim(q.V1) + ')';
    18: if q.V2 = '%' then Result := 'bottom-percent(' + Trim(q.V1) + ')' else Result := 'bottom-elements(' + Trim(q.V1) + ')';
    19, 20:
      begin
        if StrToIntDef(Trim(q.V1), 0) <> 0 then
        begin
          { no word for deviations: the same said as a formula }
          rng := '[.$' + ColName(q.C1) + '$' + IntToStr(q.R1) + ':.$' + ColName(q.C2) + '$' + IntToStr(q.R2) + ']';
          Result := 'formula-is([.' + base + ']';
          if q.Op = 19 then Result := Result + '>' else Result := Result + '<';
          if q.V2 = '=' then Result := Result + '=';
          Result := Result + 'AVERAGE(' + rng + ')';
          if q.Op = 19 then Result := Result + '+' else Result := Result + '-';
          Result := Result + IntToStr(StrToIntDef(Trim(q.V1), 0)) + '*STDEVP(' + rng + '))';
        end
        else
        begin
          if q.Op = 19 then Result := 'above-' else Result := 'below-';
          if q.V2 = '=' then Result := Result + 'equal-';
          Result := Result + 'average';
        end;
      end;
    21: Result := 'duplicate';
    22: Result := 'unique';
    13: if CondFormulaToOds(q.V1) <> '' then Result := 'formula-is(' + CondFormulaToOds(q.V1) + ')' else Result := '';
  else
    Result := '';
  end;
end;

function OdsPlainSheet(const sheet: string): string;
begin
  if (sheet <> '') and (Pos(' ', sheet) = 0) and (Pos('''', sheet) = 0) and (Pos('.', sheet) = 0) then Result := sheet
  else Result := '''' + StringReplace(sheet, '''', '''''', [rfReplaceAll]) + '''';
end;

{ "last7Days" as LibreOffice writes it, "last-7-days" }
function OdsPeriod(const period: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(period) do
  begin
    if period[i] in ['A'..'Z', '7'] then Result := Result + '-';
    Result := Result + LowerCase(period[i]);
    if period[i] = '7' then Result := Result + '-';
  end;
  Result := StringReplace(Result, '--', '-', [rfReplaceAll]);
end;

function CondFormatsXml(sh: TSheet; const sheet: string): string;
var
  i: Integer;
  q: TCondRule;
  cond, sn: string;
begin
  Result := '';
  sn := OdsPlainSheet(sheet);
  for i := 0 to sh.Layout.CondCount - 1 do
  begin
    q := sh.Layout.Cond(i);
    if q.Op = coKept then Continue;
    if IsVisualOp(q.Op) then
    begin
      Result := Result + '<calcext:conditional-format calcext:target-range-address="' + XmlEsc(sn) + '.' + ColName(q.C1) + IntToStr(q.R1) +
        ':' + XmlEsc(sn) + '.' + ColName(q.C2) + IntToStr(q.R2) + '">' + CondVisualXml(q) + '</calcext:conditional-format>';
      Continue;
    end;
    if q.Op = coPeriod then
    begin
      Result := Result + '<calcext:conditional-format calcext:target-range-address="' + XmlEsc(sn) + '.' + ColName(q.C1) + IntToStr(q.R1) +
        ':' + XmlEsc(sn) + '.' + ColName(q.C2) + IntToStr(q.R2) + '"><calcext:date-is calcext:style="' + CondStyleName(q) +
        '" calcext:date="' + OdsPeriod(q.V1) + '"/></calcext:conditional-format>';
      Continue;
    end;
    cond := CondConditionText(q, ColName(q.C1) + IntToStr(q.R1));
    if cond = '' then Continue;
    Result := Result + '<calcext:conditional-format calcext:target-range-address="' + XmlEsc(sn) + '.' + ColName(q.C1) + IntToStr(q.R1) +
      ':' + XmlEsc(sn) + '.' + ColName(q.C2) + IntToStr(q.R2) + '"><calcext:condition calcext:apply-style-name="' + CondStyleName(q) +
      '" calcext:value="' + XmlEsc(cond) + '" calcext:base-cell-address="' + XmlEsc(sn) + '.' + ColName(q.C1) + IntToStr(q.R1) + '"/></calcext:conditional-format>';
  end;
  if Result <> '' then Result := '<calcext:conditional-formats>' + Result + '</calcext:conditional-formats>'#10;
end;

{ the named styles of the conditional formats, for styles.xml }
function CondStylesXml(book: TWorkbook): string;
var
  seenCf: TStringList;
  i, n: Integer;
begin
  Result := '';
  seenCf := TStringList.Create;
  try
    for i := 0 to book.Count - 1 do
      for n := 0 to book[i].Layout.CondCount - 1 do
        if seenCf.IndexOf(CondStyleName(book[i].Layout.Cond(n))) < 0 then
        begin
          seenCf.Add(CondStyleName(book[i].Layout.Cond(n)));
          Result := Result + CondStyleXml(book[i].Layout.Cond(n));
        end;
  finally
    seenCf.Free;
  end;
end;

{ what of a query the standard's database range has no place for, as JSON in an attribute of our own }
function QueryJson(const q: TQueryDef): string;
var
  o, p: TJSONObject;
  a: TJSONArray;
  i: Integer;
begin
  o := TJSONObject.Create;
  try
    o.Add('name', q.Name);
    o.Add('kind', q.Kind);
    o.Add('database', q.Database);       { the name only, to set a connection up from }
    o.Add('rows', q.Rows);
    o.Add('columns', q.Cols);
    o.Add('incomplete', q.Incomplete);
    o.Add('used', q.Used);
    o.Add('names', q.ColNames);
    if q.Built <> '' then
    begin
      o.Add('builder', q.Built);
      o.Add('builderSql', q.BuiltSql);
    end;
    a := TJSONArray.Create;
    for i := 0 to High(q.Params) do
    begin
      p := TJSONObject.Create;
      p.Add('name', q.Params[i].Name);
      p.Add('source', q.Params[i].Source);
      p.Add('emptyNull', q.Params[i].EmptyNull);
      a.Add(p);
    end;
    o.Add('parameters', a);
    Result := o.AsJSON;
  finally
    o.Free;
  end;
end;

procedure ReadQueryJson(const s: string; var q: TQueryDef);
var
  d, a, p: TJSONData;
  o: TJSONObject;
  i: Integer;
begin
  d := nil;
  try
    try
      d := GetJSON(s);
    except
      exit;
    end;
    if not (d is TJSONObject) then exit;
    o := TJSONObject(d);
    q.Name := o.Get('name', q.Name);
    q.Kind := o.Get('kind', '');
    q.Database := o.Get('database', '');
    q.Rows := Max(0, Min(o.Get('rows', 0), MaxRow - q.R + 1));
    q.Cols := Max(0, Min(o.Get('columns', 0), MaxCol - q.C + 1));
    q.Incomplete := o.Get('incomplete', False);
    q.Used := o.Get('used', '');
    q.ColNames := o.Get('names', '');
    q.Built := o.Get('builder', '');
    q.BuiltSql := o.Get('builderSql', '');
    a := o.Find('parameters');
    if a is TJSONArray then
      for i := 0 to TJSONArray(a).Count - 1 do
      begin
        p := TJSONArray(a)[i];
        if not (p is TJSONObject) then continue;
        SetLength(q.Params, Length(q.Params) + 1);
        with q.Params[High(q.Params)] do
        begin
          Name := TJSONObject(p).Get('name', '');
          Source := TJSONObject(p).Get('source', '');
          EmptyNull := TJSONObject(p).Get('emptyNull', False);
        end;
      end;
  finally
    d.Free;
  end;
end;

const
  ValCellLimit = 20000;            { a rule over more cells than this does not reach them all in the standard's form }

{ all rules of a sheet as they are, when one of them is too large for the cells }
function ValidationsJson(sh: TSheet): string;
var
  a: TJSONArray;
  o: TJSONObject;
  q: TValRule;
  i: Integer;
  large: Boolean;
begin
  Result := '';
  large := False;
  for i := 0 to sh.Layout.ValCount - 1 do
  begin
    q := sh.Layout.Val(i);
    if Int64(q.R2 - q.R1 + 1) * (q.C2 - q.C1 + 1) > ValCellLimit then large := True;
  end;
  if not large then exit;
  a := TJSONArray.Create;
  try
    for i := 0 to sh.Layout.ValCount - 1 do
    begin
      q := sh.Layout.Val(i);
      o := TJSONObject.Create;
      a.Add(o);
      o.Add('area', TJSONArray.Create([q.R1, q.C1, q.R2, q.C2]));
      o.Add('kind', q.Kind);
      o.Add('op', q.Op);
      o.Add('v1', q.V1);
      o.Add('v2', q.V2);
      o.Add('blank', q.AllowBlank);
      o.Add('style', q.Style);
      o.Add('title', q.Title);
      o.Add('message', q.Msg);
      o.Add('inTitle', q.InTitle);
      o.Add('inMessage', q.InMsg);
    end;
    Result := a.AsJSON;
  finally
    a.Free;
  end;
end;

{ takes the place of the rules read from the cells }
procedure ReadValidationsJson(sh: TSheet; const s: string);
var
  d, x: TJSONData;
  o: TJSONObject;
  q: TValRule;
  i, k: Integer;
  list: array of TValRule;
  n: array[0..3] of Integer;
begin
  if s = '' then exit;
  list := nil;
  d := nil;
  try
    try
      d := GetJSON(s);
      if not (d is TJSONArray) then exit;
      for i := 0 to TJSONArray(d).Count - 1 do
      begin
        if not (TJSONArray(d)[i] is TJSONObject) then exit;
        o := TJSONObject(TJSONArray(d)[i]);
        x := o.Find('area');
        if not (x is TJSONArray) or (TJSONArray(x).Count <> 4) then exit;
        for k := 0 to 3 do n[k] := TJSONArray(x).Integers[k];
        q := Default(TValRule);
        q.R1 := n[0]; q.C1 := n[1]; q.R2 := n[2]; q.C2 := n[3];
        q.Kind := o.Get('kind', -1);
        q.Op := o.Get('op', 0);
        q.Style := o.Get('style', 0);
        if (q.R1 < 1) or (q.C1 < 1) or (q.R2 < q.R1) or (q.C2 < q.C1) or (q.R2 > MaxRow) or (q.C2 > MaxCol) or
           (q.Kind < 0) or (q.Kind > 5) or (q.Op < 0) or (q.Op > 7) or (q.Style < 0) or (q.Style > 2) then exit;
        q.V1 := o.Get('v1', '');
        q.V2 := o.Get('v2', '');
        q.AllowBlank := o.Get('blank', True);
        q.Title := o.Get('title', '');
        q.Msg := o.Get('message', '');
        q.InTitle := o.Get('inTitle', '');
        q.InMsg := o.Get('inMessage', '');
        SetLength(list, Length(list) + 1);
        list[High(list)] := q;
      end;
    except
      exit;                        { damaged: what the cells said stays }
    end;
  finally
    d.Free;
  end;
  if Length(list) = 0 then exit;
  while sh.Layout.ValCount > 0 do sh.Layout.DeleteVal(0);
  for i := 0 to High(list) do sh.Layout.AddVal(list[i]);
end;

{ the blocks helper programs filled, in an attribute of our own on the table }
function HelperRunsJson(sh: TSheet): string;
var
  a: TJSONArray;
  o: TJSONObject;
  i: Integer;
begin
  Result := '';
  if sh.Layout.RunCount = 0 then exit;
  a := TJSONArray.Create;
  try
    for i := 0 to sh.Layout.RunCount - 1 do
      with sh.Layout.HelperRun(i) do
      begin
        o := TJSONObject.Create;
        a.Add(o);
        o.Add('helper', Helper);
        o.Add('action', Action);
        o.Add('label', Caption);
        o.Add('block', TJSONArray.Create([R, C, Rows, Cols]));
        o.Add('input', TJSONArray.Create([InR, InC, InRows, InCols]));
        if Sent <> '' then o.Add('sent', Sent);
      end;
    Result := a.AsJSON;
  finally
    a.Free;
  end;
end;

procedure ReadHelperRuns(sh: TSheet; const s: string);
var
  d: TJSONData;
  o: TJSONObject;
  run: THelperRun;
  i: Integer;

  { row, column, rows, columns; False when they are not on the sheet }
  function Area(const name: string; out r_, c_, rows_, cols_: Integer): Boolean;
  var
    x: TJSONData;
    a: TJSONArray;
    k: Integer;
  begin
    r_ := 0; c_ := 0; rows_ := 0; cols_ := 0;
    x := o.Find(name);
    if not (x is TJSONArray) or (TJSONArray(x).Count <> 4) then exit(False);
    a := TJSONArray(x);
    for k := 0 to 3 do
      if a[k].JSONType <> jtNumber then exit(False);
    r_ := a.Integers[0]; c_ := a.Integers[1]; rows_ := a.Integers[2]; cols_ := a.Integers[3];
    Result := (r_ >= 1) and (c_ >= 1) and (rows_ >= 1) and (cols_ >= 1) and (r_ <= MaxRow) and (c_ <= MaxCol) and
      (rows_ <= MaxRow - r_ + 1) and (cols_ <= MaxCol - c_ + 1);
  end;

begin
  if s = '' then exit;
  d := nil;
  try
    try
      d := GetJSON(s);
      if d is TJSONArray then
        for i := 0 to TJSONArray(d).Count - 1 do
        begin
          if not (TJSONArray(d)[i] is TJSONObject) then continue;
          o := TJSONObject(TJSONArray(d)[i]);
          run := Default(THelperRun);
          run.Helper := o.Get('helper', '');
          run.Action := o.Get('action', '');
          run.Caption := o.Get('label', '');
          run.Sent := o.Get('sent', '');
          if (run.Helper = '') or (run.Action = '') then continue;
          if not Area('block', run.R, run.C, run.Rows, run.Cols) then continue;
          if not Area('input', run.InR, run.InC, run.InRows, run.InCols) then continue;
          sh.Layout.AddRun(run);
        end;
    except
      { a damaged list is left out }
    end;
  finally
    d.Free;
  end;
end;

const
  OdsCondOps: array[TPivotOp] of string = ('equals', 'not-equals', 'greater', 'greater-equal', 'less', 'less-equal',
    'between', 'not-between', 'begins', 'not-begins', 'ends', 'not-ends', 'contains', 'not-contains', 'top', 'bottom');

const
  OdsPivotFuncs: array[TPivotFunc] of string = ('sum', 'count', 'average', 'min', 'max');

{ pivot tables, as ODF's data pilot tables }
function PivotTablesXml(book: TWorkbook): string;
var
  i, k, j, m, n: Integer;
  d: TPivotDef;
  src: TSheet;
  names: TStringArray;
  sn, on: string;
  cond: string;
  hide: TStringArray;

  function Addr(const sheet: string; r, c: Integer): string;
  begin
    Result := sheet + '.' + ColName(c) + IntToStr(r);
  end;

  function Choices(const d: TPivotDef): string;
  var
    k: Integer;
    n: string;
  begin
    Result := '';
    { filters on labels and values: other programs have no use for these }
    for k := 0 to High(d.Conds) do
    begin
      n := ' mk:cond' + IntToStr(k + 1);
      Result := Result + n + '="' + OdsCondOps[d.Conds[k].Op] + '"' + n + '-field="' + XmlEsc(PivotBase(d.Conds[k].Field)) + '"' +
        n + '-part="' + IntToStr(Ord(PivotPart(d.Conds[k].Field))) + '"' + n + '-a="' + XmlEsc(d.Conds[k].A) + '"' +
        n + '-b="' + XmlEsc(d.Conds[k].B) + '"';
      if d.Conds[k].ByValue then Result := Result + n + '-value="' + IntToStr(d.Conds[k].Value) + '"';
      if PivotPart(d.Conds[k].Field) in [ppDays, ppRange] then
        Result := Result + n + '-span="' + XmlEsc(Copy(d.Conds[k].Field, Pos(PivotGroupMark, d.Conds[k].Field) + 1, MaxInt)) + '"';
    end;
    if d.HideZero then Result := ' mk:hide-zero="true"';
    if d.Sort = psSmallest then Result := Result + ' mk:sort="ascending"'
    else if d.Sort = psLargest then Result := Result + ' mk:sort="descending"';
  end;

  { a grouped field says so, with what it leaves out (other programs see the field alone) }
  function GroupAttr(const d: TPivotDef; const field: string): string;
  const
    Words: array[TPivotPart] of string = ('', 'year', 'quarter', 'month', 'span', 'span');
  var
    k: Integer;
  begin
    Result := '';
    if PivotPart(field) = ppNone then exit;
    Result := ' mk:group="' + Words[PivotPart(field)] + '"';
    if PivotPart(field) in [ppDays, ppRange] then
      Result := Result + ' mk:span="' + XmlEsc(Copy(field, Pos(PivotGroupMark, field) + 1, MaxInt)) + '"';
    for k := 0 to High(d.Filters) do
      if d.Filters[k].Field = field then
        Result := Result + ' mk:hidden="' + XmlEsc(StringReplace(d.Filters[k].Hidden, #10, ' ', [rfReplaceAll])) + '"';
  end;

  function TitleAttr(const title: string): string;
  begin
    if title = '' then Result := '' else Result := ' mk:title="' + XmlEsc(title) + '"';
  end;

  function Field(const name, orientation, extra: string; const inner: string = ''): string;
  begin
    Result := '<table:data-pilot-field table:source-field-name="' + XmlEsc(name) + '" table:orientation="' + orientation +
      '" table:used-hierarchy="0"' + extra;
    if inner = '' then Result := Result + '/>' else Result := Result + '>' + inner + '</table:data-pilot-field>';
  end;

  { a value shown as a share of a total }
  function ShownAs(show: TPivotShow): string;
  begin
    case show of
      shOfTotal: Result := 'total-percentage';
      shOfRow: Result := 'row-percentage';
      shOfColumn: Result := 'column-percentage';
    else
      exit('');
    end;
    Result := '<table:data-pilot-field-reference table:field-name="" table:member-type="named" table:member-name="" table:type="' +
      Result + '"/>';
  end;

begin
  Result := '';
  n := 0;
  for i := 0 to book.Count - 1 do
    for k := 0 to High(book[i].Layout.Pivots) do
    begin
      d := book[i].Layout.Pivots[k];
      { ODF has no calculated fields: such a table is left as its cells }
      if PivotUsesCalcs(d) then Continue;
      src := book.ById(d.SourceSheet);
      if src = nil then Continue;
      Inc(n);
      on := OdsPlainSheet(book.Names[i]);
      sn := OdsPlainSheet(book.Names[book.IndexOf(src)]);
      names := PivotFieldNames(src, d.SR1, d.SC1, d.SR2, d.SC2);
      Result := Result + '<table:data-pilot-table table:name="' + XmlEsc(d.Name) + '" table:target-range-address="' +
        XmlEsc(Addr(on, d.R, d.C) + ':' + Addr(on, d.R + Max(1, d.Rows) - 1, d.C + Max(1, d.Cols) - 1)) +
        '"' + Choices(d) + '><table:source-cell-range table:cell-range-address="' + XmlEsc(Addr(sn, d.SR1, d.SC1) + ':' + Addr(sn, d.SR2, d.SC2)) + '">';
      { the items left out }
      cond := '';
      for j := 0 to High(d.Filters) do
        for m := 0 to High(names) do
          if SameText(names[m], d.Filters[j].Field) and (d.Filters[j].Hidden <> PivotAllItems) then
          begin
            hide := d.Filters[j].Hidden.Split([#10]);
            if Length(hide) = 0 then hide := [''];
            for on in hide do
              if on = '' then cond := cond + '<table:filter-condition table:field-number="' + IntToStr(m) + '" table:value="" table:operator="!empty"/>'
              else cond := cond + '<table:filter-condition table:field-number="' + IntToStr(m) + '" table:value="' + XmlEsc(on) + '" table:operator="!="/>';
          end;
      if cond <> '' then Result := Result + '<table:filter><table:filter-and>' + cond + '</table:filter-and></table:filter>';
      Result := Result + '</table:source-cell-range>';
      for j := 0 to High(d.RowFields) do Result := Result + Field(PivotBase(d.RowFields[j]), 'row', GroupAttr(d, d.RowFields[j]));
      for j := 0 to High(d.ColFields) do Result := Result + Field(PivotBase(d.ColFields[j]), 'column', GroupAttr(d, d.ColFields[j]));
      for j := 0 to High(d.Values) do
        Result := Result + Field(d.Values[j].Field, 'data', ' table:function="' + OdsPivotFuncs[d.Values[j].Func] + '"' + TitleAttr(d.Values[j].Title),
          ShownAs(d.Values[j].Show));
      if Length(d.Values) > 1 then Result := Result + Field('', 'column', ' table:is-data-layout-field="true"');
      Result := Result + '</table:data-pilot-table>';
    end;
  if Result <> '' then Result := '<table:data-pilot-tables>' + Result + '</table:data-pilot-tables>';
end;

{ what an AutoFilter shows of each filtered column, as filter conditions }
function AutoFilterXml(sh: TSheet): string;
const
  Signs: array[0..5] of string = ('<>', '>=', '<=', '>', '<', '=');
  Words: array[0..5] of string = ('!=', '>=', '<=', '>', '<', '=');
var
  lay: TSheetLayout;
  k, i, n: Integer;
  v, op, number: string;
  starts, ends: Boolean;
  d: Double;
  chosen: TStringList;
begin
  Result := '';
  lay := sh.Layout;
  n := 0;
  for k := 0 to High(lay.AutoCols) do
  begin
    v := lay.AutoVals[k];
    op := '=';
    if Copy(v, 1, 1) = AutoRule then
    begin
      Delete(v, 1, 1);
      for i := 0 to High(Signs) do
        if Copy(v, 1, Length(Signs[i])) = Signs[i] then
        begin
          op := Words[i];
          Delete(v, 1, Length(Signs[i]));
          break;
        end;
      starts := (v <> '') and (v[1] = '*');
      ends := (v <> '') and (v[Length(v)] = '*');
      if (starts or ends) and ((op = '=') or (op = '!=')) then
      begin
        v := StringReplace(v, '*', '', [rfReplaceAll]);
        if starts and ends then begin if op = '=' then op := 'contains' else op := 'does-not-contain'; end
        else if ends then begin if op = '=' then op := 'begins-with' else op := 'does-not-begin-with'; end
        else if op = '=' then op := 'ends-with' else op := 'does-not-end-with';
      end;
    end;
    number := '';
    if Copy(v, 1, 1) = AutoAny then
    begin
      { several values: one condition listing them }
      chosen := TStringList.Create;
      ChoicesIn(v, chosen);
      Result := Result + '<table:filter-condition table:field-number="' + IntToStr(lay.AutoCols[k] - lay.AutoC1) +
        '" table:value="' + XmlEsc(chosen[0]) + '" table:operator="=">';
      for i := 0 to chosen.Count - 1 do Result := Result + '<table:filter-set-item table:value="' + XmlEsc(chosen[i]) + '"/>';
      Result := Result + '</table:filter-condition>';
      chosen.Free;
      Inc(n);
      continue;
    end;
    if v = '' then
    begin
      { not '!empty': LibreOffice writes that back as its opposite }
      if op = '=' then op := 'empty';
    end
    else if IsNumberLiteral(v, d) then number := ' table:data-type="number"';
    Result := Result + '<table:filter-condition table:field-number="' + IntToStr(lay.AutoCols[k] - lay.AutoC1) +
      '" table:value="' + XmlEsc(v) + '" table:operator="' + XmlEsc(op) + '"' + number + '/>';
    Inc(n);
  end;
  if n > 1 then Result := '<table:filter-and>' + Result + '</table:filter-and>';
  if n > 0 then Result := '<table:filter>' + Result + '</table:filter>';
end;

{ AutoFilter ranges (the buttons, the choices; what is hidden is saved with the rows) and database queries }
function DatabaseRangesXml(book: TWorkbook): string;
var
  i, k, n: Integer;
  g: TRange;
  q: TQueryDef;
  sn: string;
begin
  Result := '';
  n := 0;
  for i := 0 to book.Count - 1 do
    for k := 0 to book[i].Layout.QueryCount - 1 do
    begin
      q := book[i].Layout.Query(k);
      g := NormRange(q.R, q.C, q.R + Max(1, q.Rows) - 1, q.C + Max(1, q.Cols) - 1);
      sn := OdsPlainSheet(book.Names[i]);
      Inc(n);
      Result := Result + '<table:database-range table:name="mkquery_' + IntToStr(n) +
        '" table:target-range-address="' + XmlEsc(sn) + '.' + ColName(g.C1) + IntToStr(g.R1) + ':' + XmlEsc(sn) + '.' + ColName(g.C2) + IntToStr(g.R2) +
        '" mk:query="' + XmlEsc(QueryJson(q)) + '"><table:database-source-sql table:database-name="' + XmlEsc(q.Conn) +
        '" table:sql-statement="' + XmlEsc(StringReplace(q.Sql, #13, '', [rfReplaceAll])) + '"/></table:database-range>';
    end;
  for i := 0 to book.Count - 1 do
    if book[i].Layout.AutoOn then
    begin
      g := NormRange(book[i].Layout.AutoR1, book[i].Layout.AutoC1, book[i].Layout.AutoR2, book[i].Layout.AutoC2);
      sn := OdsPlainSheet(book.Names[i]);
      Inc(n);
      Result := Result + '<table:database-range table:name="__Anonymous_Sheet_DB__' + IntToStr(i) +
        '" table:target-range-address="' + XmlEsc(sn) + '.' + ColName(g.C1) + IntToStr(g.R1) + ':' + XmlEsc(sn) + '.' + ColName(g.C2) + IntToStr(g.R2) +
        '" table:display-filter-buttons="true" table:contains-header="true">' + AutoFilterXml(book[i]) + '</table:database-range>';
    end;
  if n > 0 then Result := '<table:database-ranges>' + Result + '</table:database-ranges>'#10;
end;

{ ---- page setup: a page layout and a master page for each sheet that has its own ---- }

function Inch(d: Double): string;
begin
  Result := FormatFloat('0.####', d, DefaultFormatSettings) + 'in';
end;

{ Excel's paper numbers and their upright sizes in mm }
procedure PaperSize(paper: Integer; out w, h: Double);
begin
  case paper of
    1: begin w := 215.9; h := 279.4; end;
    5: begin w := 215.9; h := 355.6; end;
    8: begin w := 297; h := 420; end;
  else
    begin w := 210; h := 297; end;
  end;
end;

{ one part of a header or footer: & codes become the fields of ODF, the ones about fonts are left out }
function RegionXml(const s: string): string;
var
  i, j: Integer;
  text: string;

  procedure Flush;
  begin
    if text <> '' then Result := Result + XmlEsc(text);
    text := '';
  end;

  procedure Field(const element: string);
  begin
    Flush;
    Result := Result + element;
  end;

begin
  Result := '';
  text := '';
  i := 1;
  while i <= Length(s) do
  begin
    if s[i] = #10 then begin Flush; Result := Result + '</text:p><text:p>'; end
    else if s[i] = #13 then
    else if (s[i] = '&') and (i < Length(s)) then
    begin
      Inc(i);
      case UpCase(s[i]) of
        '&': text := text + '&';
        'P': Field('<text:page-number>1</text:page-number>');
        'N': Field('<text:page-count>1</text:page-count>');
        'D': Field('<text:date/>');
        'T': Field('<text:time/>');
        'A': Field('<text:sheet-name>???</text:sheet-name>');
        'F': Field('<text:file-name text:display="name-and-extension">???</text:file-name>');
        '"': begin j := i + 1; while (j <= Length(s)) and (s[j] <> '"') do Inc(j); i := j; end;
        'K': Inc(i, 6);
        '0'..'9': while (i < Length(s)) and (s[i + 1] in ['0'..'9']) do Inc(i);
      end;
    end
    else text := text + s[i];
    Inc(i);
  end;
  Flush;
  Result := '<text:p>' + Result + '</text:p>';
end;

function BandXml(const element, s: string): string;
var
  l, c, r: string;
begin
  if s = '' then exit('<style:' + element + ' style:display="false"/>');
  HeaderParts(s, l, c, r);
  Result := '<style:' + element + '>';
  if (l = '') and (r = '') then Result := Result + RegionXml(c)
  else
  begin
    if l <> '' then Result := Result + '<style:region-left>' + RegionXml(l) + '</style:region-left>';
    if c <> '' then Result := Result + '<style:region-center>' + RegionXml(c) + '</style:region-center>';
    if r <> '' then Result := Result + '<style:region-right>' + RegionXml(r) + '</style:region-right>';
  end;
  Result := Result + '</style:' + element + '>';
end;

function PageLayoutXml(const name: string; const p: TPageSetup): string;
var
  w, h, t, top, bottom: Double;
  s, centre: string;

  { the space of a header or footer: what is between it and the cells }
  function Band(const element: string; present: Boolean; space: Double; const gap: string): string;
  begin
    if not present then exit('<style:' + element + '/>');
    { as LibreOffice means it: the height includes the gap, which is what one line of text does not fill }
    Result := '<style:' + element + '><style:header-footer-properties fo:min-height="' + Inch(Max(0, space)) +
      '" fo:margin-left="0in" fo:margin-right="0in" ' + gap + '="' + Inch(Max(0, space - 0.153)) + '"/></style:' + element + '>';
  end;

begin
  PaperSize(p.Paper, w, h);
  if p.Landscape then begin t := w; w := h; h := t; end;
  { ODF measures a margin to the header, and the header's own height on top of it }
  if p.Header <> '' then top := p.HeadAt else top := p.Top;
  if p.Footer <> '' then bottom := p.FootAt else bottom := p.Bottom;
  s := '<style:page-layout style:name="' + name + '"><style:page-layout-properties fo:page-width="' +
    FormatFloat('0.##', w, DefaultFormatSettings) + 'mm" fo:page-height="' + FormatFloat('0.##', h, DefaultFormatSettings) + 'mm"';
  if p.Landscape then s := s + ' style:print-orientation="landscape"' else s := s + ' style:print-orientation="portrait"';
  s := s + ' fo:margin-top="' + Inch(top) + '" fo:margin-bottom="' + Inch(bottom) + '" fo:margin-left="' + Inch(p.Left) +
    '" fo:margin-right="' + Inch(p.Right) + '"';
  if p.Gridlines then s := s + ' style:print="grid objects charts drawings zero-values"'
  else s := s + ' style:print="objects charts drawings zero-values"';
  centre := '';
  if p.CentreH and p.CentreV then centre := 'both' else if p.CentreH then centre := 'horizontal' else if p.CentreV then centre := 'vertical';
  if centre <> '' then s := s + ' style:table-centering="' + centre + '"';
  if p.Fit then s := s + ' style:scale-to-X="' + IntToStr(p.FitWide) + '" style:scale-to-Y="' + IntToStr(p.FitTall) + '"'
  else s := s + ' style:scale-to="' + IntToStr(p.Scale) + '%"';
  Result := s + '/>' + Band('header-style', p.Header <> '', p.Top - p.HeadAt, 'fo:margin-bottom') +
    Band('footer-style', p.Footer <> '', p.Bottom - p.FootAt, 'fo:margin-top') + '</style:page-layout>';
end;

function PageStylesXml(book: TWorkbook): string;
var
  i: Integer;
  layouts, masters: string;
begin
  layouts := '';
  masters := '';
  for i := 0 to book.Count - 1 do
    with book[i].Layout do
      if Page.Present then
      begin
        layouts := layouts + PageLayoutXml('pm' + IntToStr(i + 1), Page);
        masters := masters + '<style:master-page style:name="mp' + IntToStr(i + 1) + '" style:page-layout-name="pm' + IntToStr(i + 1) +
          '">' + BandXml('header', Page.Header) + BandXml('footer', Page.Footer) + '</style:master-page>';
      end;
  Result := '';
  if masters <> '' then
    Result := '<office:automatic-styles>' + layouts + '</office:automatic-styles><office:master-styles>' + masters + '</office:master-styles>';
end;

{ the name of a sheet's own table style, '' when the usual will do }
function TableStyle(book: TWorkbook; i: Integer): string;
begin
  if book[i].Layout.Page.Present then Result := 'taP' + IntToStr(i + 1)
  else if book[i].Layout.TabColor >= 0 then Result := 'ta' + IntToStr(i + 1)
  else Result := '';
end;

function Listed(const a: TIntArray; v: Integer): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(a) do if a[i] = v then exit(True);
  Result := False;
end;

{ takes the open groups from depth to the level of row (column) i }
function GroupTags(lay: TSheetLayout; isRow: Boolean; i: Integer; var depth: Integer): string;
var
  level, k, last: Integer;
  tag, shut: string;
  folded: Boolean;
begin
  Result := '';
  if i < 1 then level := 0 else level := lay.GroupLevel(isRow, i);
  if isRow then tag := 'table:table-row-group' else tag := 'table:table-column-group';
  while depth > level do begin Result := Result + '</' + tag + '>'; Dec(depth); end;
  while depth < level do
  begin
    Inc(depth);
    { folded when every line of it is hidden }
    folded := True;
    last := i;
    while folded and (lay.GroupLevel(isRow, last) >= depth) do
    begin
      if isRow then folded := lay.RowHidden(last) else folded := lay.ColHidden(last);
      Inc(last);
    end;
    shut := '';
    if folded then shut := ' table:display="false"';
    Result := Result + '<' + tag + shut + '>';
  end;
end;

{ the address of the link on a cell as a document says it ('#Sheet.A1' a place within), '' none }
function LinkHref(book: TWorkbook; lay: TSheetLayout; r, c: Integer): string;
var
  i, p: Integer;
  place: string;
begin
  Result := '';
  for i := 0 to High(lay.Kept) do
    with lay.Kept[i] do
      if IsLink and (r >= R1) and (r <= R2) and (c >= C1) and (c <= C2) then
      begin
        Result := Target;
        if Location <> '' then
        begin
          place := NumbersToSheets(book, Location);
          p := LastDelimiter('!', place);
          if p > 0 then place[p] := '.';
          if place <> '' then Result := Result + '#' + place;
        end;
        exit;
      end;
end;

function AutomaticStylesXml(book: TWorkbook; names: TStyleNames): string;
var
  i, n: Integer;
  st: TCellStyle;
  dn: string;
begin
  Result := '<office:automatic-styles>'#10;
  for i := 0 to names.Numbers.Count - 1 do
    Result := Result + CodeToOdfXml('N' + IntToStr(i + 1), names.Numbers[i]) + #10;
  for i := 0 to names.Cols.Count - 1 do
    Result := Result + '<style:style style:name="co' + IntToStr(i + 1) + '" style:family="table-column"><style:table-column-properties style:column-width="' +
      names.Cols[i] + '"/></style:style>'#10;
  for i := 0 to names.Rows.Count - 1 do
    Result := Result + '<style:style style:name="ro' + IntToStr(i + 1) + '" style:family="table-row"><style:table-row-properties style:row-height="' +
      names.Rows[i] + '" style:use-optimal-row-height="false"/></style:style>'#10;
  for i := 0 to names.Cell.Count - 1 do
  begin
    n := StrToInt(names.Cell[i]);
    st := book.Styles.Get(n);
    dn := '';
    if st.NumFmt <> '' then
    begin
      n := names.Numbers.IndexOf(st.NumFmt);
      if n >= 0 then dn := 'N' + IntToStr(n + 1);
    end;
    Result := Result + CellStyleXml('ce' + names.Cell[i], dn, st);
  end;
  { a hidden sheet }
  Result := Result + '<style:style style:name="taHidden" style:family="table"><style:table-properties table:display="false"/></style:style>'#10;
  for i := 0 to book.Count - 1 do
  begin
    { a sheet with a page or a tab colour of its own }
    if TableStyle(book, i) <> '' then
    begin
      Result := Result + '<style:style style:name="' + TableStyle(book, i) + '" style:family="table"';
      if book[i].Layout.Page.Present then Result := Result + ' style:master-page-name="mp' + IntToStr(i + 1) + '"';
      Result := Result + '><style:table-properties table:display="' +
        LowerCase(BoolToStr(book[i].Layout.Visibility = svShown, 'true', 'false')) + '"';
      if book[i].Layout.TabColor >= 0 then Result := Result + ' tableooo:tab-color="' + ColorToText(book[i].Layout.TabColor) + '"';
      Result := Result + '/></style:style>'#10;
    end;
    { rows and columns that start a printed page }
    with book[i].Layout do
    begin
      for n := 0 to High(RowBreaks) do
      begin
        dn := '';
        if RowHeightIsSet(RowBreaks[n]) then dn := ' style:row-height="' + Pt(RowHeight(RowBreaks[n])) + '" style:use-optimal-row-height="false"';
        Result := Result + Format('<style:style style:name="rb%d_%d" style:family="table-row"><style:table-row-properties fo:break-before="page"%s/></style:style>'#10,
          [i + 1, RowBreaks[n], dn]);
      end;
      for n := 0 to High(ColBreaks) do
      begin
        dn := '';
        if ColWidthIsSet(ColBreaks[n]) then dn := ' style:column-width="' + Pt(ColWidth(ColBreaks[n])) + '"';
        Result := Result + Format('<style:style style:name="cb%d_%d" style:family="table-column"><style:table-column-properties fo:break-before="page"%s/></style:style>'#10,
          [i + 1, ColBreaks[n], dn]);
      end;
    end;
  end;
  Result := Result + '</office:automatic-styles>'#10;
end;

type
  TItem = record
    R, C: Integer;
    Cell: TCell;
    Covered: Boolean;
    SpanR, SpanC: Integer;
    Style: Word;
  end;
  TItems = array of TItem;

procedure SortItems(var a: TItems);
  procedure Quick(lo, hi: Integer);
  var
    i, j: Integer;
    p: Int64;
    t: TItem;
  begin
    i := lo; j := hi;
    p := (Int64(a[(lo + hi) div 2].R) shl 16) or a[(lo + hi) div 2].C;
    repeat
      while (Int64(a[i].R) shl 16) or a[i].C < p do Inc(i);
      while (Int64(a[j].R) shl 16) or a[j].C > p do Dec(j);
      if i <= j then
      begin
        t := a[i]; a[i] := a[j]; a[j] := t;
        Inc(i); Dec(j);
      end;
    until i > j;
    if lo < j then Quick(lo, j);
    if i < hi then Quick(i, hi);
  end;
begin
  if Length(a) > 1 then Quick(0, High(a));
end;

function OdsSheetRef(const sheet: string): string;
begin
  Result := '$''' + StringReplace(sheet, '''', '''''', [rfReplaceAll]) + '''';
end;

function OdsAddr(const sheet: string; r, c: Integer): string;
begin
  Result := OdsSheetRef(sheet) + '.$' + ColName(c) + '$' + IntToStr(r);
end;

{ whether another sheet of the book has the name too: then each keeps its own, else the whole book has it
  (as formulas here read it, and as LibreOffice needs it to be for another sheet to see it) }
function NameShared(book: TWorkbook; sh: TSheet; const name: string): Boolean;
var
  i: Integer;
  g: TRange;
begin
  Result := False;
  for i := 0 to book.Count - 1 do
    if (book[i] <> sh) and book[i].FindName(name, g) then exit(True);
end;

{ the named ranges of a sheet: the shared ones, or the others }
function NamesXml(book: TWorkbook; sh: TSheet; const sheet: string; shared: Boolean): string;
var
  list: TStringList;
  i: Integer;
  g: TRange;
begin
  Result := '';
  list := TStringList.Create;
  try
    sh.NameList(list);
    for i := 0 to list.Count - 1 do
      if sh.FindName(list[i], g) and (NameShared(book, sh, list[i]) = shared) then
        Result := Result + '<table:named-range table:name="' + XmlEsc(list[i]) + '" table:base-cell-address="' + OdsAddr(sheet, g.R1, g.C1) +
          '" table:cell-range-address="' + OdsAddr(sheet, g.R1, g.C1) + ':.$' + ColName(g.C2) + '$' + IntToStr(g.R2) + '"/>';
  finally
    list.Free;
  end;
end;

function Wrapped(const names: string): string;
begin
  if names = '' then Result := '' else Result := '<table:named-expressions>' + names + '</table:named-expressions>'#10;
end;

{ the names of the workbook as a whole }
function BookNamesXml(book: TWorkbook): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to book.Count - 1 do Result := Result + NamesXml(book, book[i], book.Names[i], False);
  { those that stand for a constant or a calculation }
  for i := 0 to High(book.KeptNames) do
    if (book.KeptNames[i].F <> nil) and (book.KeptNames[i].Sheet = 0) then
      Result := Result + '<table:named-expression table:name="' + XmlEsc(book.KeptNames[i].Name) + '" table:base-cell-address="' +
        OdsAddr(book.Names[0], 1, 1) + '" table:expression="' + XmlEsc('of:' + book.KeptNames[i].F.FileText) + '"/>';
  Result := Wrapped(Result);
end;

function SettingsXml(book: TWorkbook): string;
var
  i, k: Integer;
  w: Double;
  lay: TSheetLayout;
  s, items, active: string;

  function Item(const name, typ, value: string): string;
  begin
    Result := '<config:config-item config:name="' + name + '" config:type="' + typ + '">' + value + '</config:config-item>';
  end;

begin
  Result := '';
  s := '';
  for i := 0 to book.Count - 1 do
  begin
    lay := book[i].Layout;
    items := '';
    if lay.HideGrid then items := items + Item('ShowGrid', 'boolean', 'false');
    if lay.HideZeros then items := items + Item('ShowZeroValues', 'boolean', 'false');
    if lay.Zoom > 0 then items := items + Item('ZoomType', 'short', '0') + Item('ZoomValue', 'int', IntToStr(lay.Zoom));
    if lay.FreezeCols > 0 then
      items := items + Item('HorizontalSplitMode', 'short', '2') + Item('HorizontalSplitPosition', 'int', IntToStr(lay.FreezeCols)) +
        Item('PositionRight', 'int', IntToStr(lay.FreezeCols));
    if lay.FreezeRows > 0 then
      items := items + Item('VerticalSplitMode', 'short', '2') + Item('VerticalSplitPosition', 'int', IntToStr(lay.FreezeRows)) +
        Item('PositionBottom', 'int', IntToStr(lay.FreezeRows));
    if (lay.FreezeRows > 0) or (lay.FreezeCols > 0) then items := items + Item('ActiveSplitRange', 'short', '2')
    else
    begin
      { a split, whose places are in pixels }
      if lay.SplitCols > 0 then
      begin
        w := 0;
        for k := 1 to lay.SplitCols do w := w + lay.ColWidth(k);
        items := items + Item('HorizontalSplitMode', 'short', '1') + Item('HorizontalSplitPosition', 'int', IntToStr(Round(w / 0.75))) +
          Item('PositionRight', 'int', IntToStr(lay.SplitCols));
      end;
      if lay.SplitRows > 0 then
      begin
        w := 0;
        for k := 1 to lay.SplitRows do w := w + lay.RowHeight(k);
        items := items + Item('VerticalSplitMode', 'short', '1') + Item('VerticalSplitPosition', 'int', IntToStr(Round(w / 0.75))) +
          Item('PositionBottom', 'int', IntToStr(lay.SplitRows));
      end;
      if (lay.SplitCols > 0) or (lay.SplitRows > 0) then items := items + Item('ActiveSplitRange', 'short', '2');
    end;
    if items = '' then continue;
    s := s + '<config:config-item-map-entry config:name="' + XmlEsc(book.Names[i]) + '">' + items + '</config:config-item-map-entry>';
  end;
  active := '';
  for i := 0 to book.Count - 1 do
    if (i > 0) and book[i].Layout.ActiveTab then active := Item('ActiveTable', 'string', XmlEsc(book.Names[i]));
  if (s = '') and (active = '') then exit;
  Result := '<?xml version="1.0" encoding="UTF-8"?>'#10 +
    '<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.2">' +
    '<office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views">' +
    '<config:config-item-map-entry>' + Item('ViewId', 'string', 'view1') + '<config:config-item-map-named config:name="Tables">' + s +
    '</config:config-item-map-named>' + active + '</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>'#10;
end;

{ the condition text of a validation rule, as LibreOffice writes it }
function ValCondText(const q: TValRule): string;
var
  items: TStringList;
  i: Integer;
  pre, body, a, v1, v2: string;

  function DateArg(const s: string): string;
  var
    day: Double;
    y, m, d: Integer;
  begin
    if ValDate(s, day) and SerialToDate(Trunc(day), y, m, d) then
      Result := 'DATE(' + IntToStr(y) + ';' + IntToStr(m) + ';' + IntToStr(d) + ')'
    else Result := s;
  end;

  function Qt(const s: string): string;
  begin
    Result := '"' + StringReplace(s, '"', '""', [rfReplaceAll]) + '"';
  end;

  function TimeArg(const s: string): string;
  var
    frac: Double;
    n: Integer;
  begin
    if not ValTime(s, frac) then exit(s);
    n := Round(frac * 86400);
    Result := 'TIME(' + IntToStr(n div 3600) + ';' + IntToStr(n div 60 mod 60) + ';' + IntToStr(n mod 60) + ')';
  end;

begin
  if q.Kind = 5 then exit('');
  v1 := q.V1;
  v2 := q.V2;
  if q.Kind = 7 then exit('of:is-true-formula(' + CondFormulaToOds(q.V1) + ')');
  if q.Kind = 4 then begin v1 := DateArg(v1); v2 := DateArg(v2); end;
  if q.Kind = 6 then begin v1 := TimeArg(v1); v2 := TimeArg(v2); end;
  { limits taken from cells or worked out }
  if Copy(v1, 1, 1) = '=' then if q.Kind <> 2 then v1 := CondFormulaToOds(v1);
  if Copy(v2, 1, 1) = '=' then v2 := CondFormulaToOds(v2);
  if (q.Kind = 2) and (Copy(q.V1, 1, 1) = '=') then
  begin
    a := StringReplace(Copy(q.V1, 2, MaxInt), '$', '', [rfReplaceAll]);
    i := LastDelimiter('!.', a);
    { a name stands as it is }
    if (i = 0) and (Pos(':', a) = 0) then exit('of:cell-content-is-in-list(' + a + ')');
    body := '';
    if i > 0 then begin body := Copy(a, 1, i - 1); Delete(a, 1, i); end;
    if body <> '' then body := '$' + body;
    i := Pos(':', a);
    if i = 0 then exit('of:cell-content-is-in-list([' + body + '.' + a + '])');
    exit('of:cell-content-is-in-list([' + body + '.' + Copy(a, 1, i - 1) + ':.' + Copy(a, i + 1, MaxInt) + '])');
  end;
  if q.Kind = 2 then
  begin
    if (Pos(',', q.V1) = 0) and (Length(q.V1) > 0) and (q.V1[1] in ['A'..'Z', 'a'..'z']) and (Pos(':', q.V1) > 0) then
    begin
      a := StringReplace(q.V1, '$', '', [rfReplaceAll]);
      i := Pos(':', a);
      exit('of:cell-content-is-in-list([.' + Copy(a, 1, i - 1) + ':.' + Copy(a, i + 1, MaxInt) + '])');
    end;
    items := TStringList.Create;
    try
      items.Delimiter := ',';
      items.StrictDelimiter := True;
      items.DelimitedText := q.V1;
      body := '';
      for i := 0 to items.Count - 1 do
      begin
        if i > 0 then body := body + ';';
        body := body + Qt(Trim(items[i]));
      end;
    finally
      items.Free;
    end;
    exit('of:cell-content-is-in-list(' + body + ')');
  end;
  case q.Kind of
    0: pre := 'of:cell-content-is-whole-number() and ';
    1: pre := 'of:cell-content-is-decimal-number() and ';
    4: pre := 'of:cell-content-is-date() and ';
    6: pre := 'of:cell-content-is-time() and ';
  else
    pre := 'of:';
  end;
  a := 'cell-content';
  if q.Kind = 3 then a := 'cell-content-text-length';
  case q.Op of
    0: body := a + '-is-between(' + v1 + ',' + v2 + ')';
    1: body := a + '-is-not-between(' + v1 + ',' + v2 + ')';
    2: body := a + '()=' + v1;
    3: body := a + '()!=' + v1;
    4: body := a + '()>' + v1;
    5: body := a + '()<' + v1;
    6: body := a + '()>=' + v1;
  else
    body := a + '()<=' + v1;
  end;
  Result := pre + body;
end;

function ValidationsXml(book: TWorkbook): string;
var
  i, j: Integer;
  q: TValRule;
  mt, sn: string;
  lines: TStringList;

  function Paragraphs(const text: string): string;
  var
    n: Integer;
  begin
    Result := '';
    lines := TStringList.Create;
    try
      lines.Text := text;
      for n := 0 to lines.Count - 1 do Result := Result + '<text:p>' + XmlEsc(lines[n]) + '</text:p>';
    finally
      lines.Free;
    end;
  end;

begin
  Result := '';
  for i := 0 to book.Count - 1 do
    for j := 0 to book[i].Layout.ValCount - 1 do
    begin
      q := book[i].Layout.Val(j);
      sn := OdsPlainSheet(book.Names[i]);
      case q.Style of
        1: mt := 'warning';
        2: mt := 'information';
      else
        mt := 'stop';
      end;
      Result := Result + '<table:content-validation table:name="val_' + IntToStr(i) + '_' + IntToStr(j) + '"';
      if q.Kind <> 5 then Result := Result + ' table:condition="' + XmlEsc(ValCondText(q)) + '"';
      Result := Result + ' table:allow-empty-cell="' + LowerCase(BoolToStr(q.AllowBlank, True)) + '"';
      if q.Kind = 2 then Result := Result + ' table:display-list="unsorted"';
      Result := Result + ' table:base-cell-address="' + XmlEsc(sn) + '.' + ColName(q.C1) + IntToStr(q.R1) + '">';
      if (q.InTitle <> '') or (q.InMsg <> '') then
        Result := Result + '<table:help-message table:title="' + XmlEsc(q.InTitle) + '" table:display="true">' +
          Paragraphs(q.InMsg) + '</table:help-message>';
      if q.Kind <> 5 then
        Result := Result + '<table:error-message table:message-type="' + mt + '" table:title="' + XmlEsc(q.Title) +
          '" table:display="true">' + Paragraphs(q.Msg) + '</table:error-message>';
      Result := Result + '</table:content-validation>';
    end;
  if Result <> '' then Result := '<table:content-validations>' + Result + '</table:content-validations>'#10;
end;

{ the note of a cell as the child of its table:table-cell }
function NoteXml(const text: string): string;
var
  lines: TStringList;
  k: Integer;
begin
  Result := '';
  lines := TStringList.Create;
  try
    lines.Text := text;
    for k := 0 to lines.Count - 1 do Result := Result + '<text:p>' + XmlEsc(lines[k]) + '</text:p>';
  finally
    lines.Free;
  end;
  Result := '<office:annotation>' + Result + '</office:annotation>';
end;

{$I uOdsChart.inc}
{$I uOdsSpark.inc}

{ objects gets the content of each chart's object, in the order of their numbers }
{ table:print-ranges: the areas, divided by spaces }
function OdsPrintRanges(const name: string; lay: TSheetLayout): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to High(lay.PrintAreas) do
  begin
    if Result <> '' then Result := Result + ' ';
    Result := Result + OdsAddr(name, lay.PrintAreas[i].R1, lay.PrintAreas[i].C1) + ':' +
      OdsAddr(name, lay.PrintAreas[i].R2, lay.PrintAreas[i].C2);
  end;
end;

{ what is known of the cells of other files (only those that are read), as LibreOffice keeps it: tables that are not
  sheets.  They are what the formulas show while the other file is not open }
procedure CacheTables(book: TWorkbook; m: TStream);
var
  i, k, row, col: Integer;
  e: TExternalSheet;
  cells: TList;
  cell: TCell;
  url, name, x: string;
begin
  cells := TList.Create;
  try
    for i := 0 to book.ExternalCount - 1 do
    begin
      e := book.Externals[i];
      if e.Data = nil then continue;
      url := book.FileSheet(e.Id);                     { 'file:///...'#$Sheet }
      url := Copy(url, 2, Pos('''#', url) - 2);
      name := '''' + url + '''#' + e.Sheet;
      x := '<table:table table:name="' + XmlEsc(name) + '" table:print="false"><table:table-source xlink:type="simple" xlink:href="' +
        XmlEsc(url) + '" table:table-name="' + XmlEsc(e.Sheet) + '" table:mode="copy-results-only"/><table:table-column table:number-columns-repeated="' +
        IntToStr(Max(1, e.Data.HighCol)) + '"/>';
      cells.Clear;
      e.Data.EachCell(@CollectAll, cells);
      cells.Sort(@ByRowCol);
      row := 0;
      col := 0;
      for k := 0 to cells.Count - 1 do
      begin
        cell := TCell(cells[k]);
        if cell.Raw = '' then continue;
        if cell.Row <> row then
        begin
          if row > 0 then x := x + '</table:table-row>';
          if cell.Row - row > 1 then x := x + '<table:table-row table:number-rows-repeated="' + IntToStr(cell.Row - row - 1) + '"><table:table-cell/></table:table-row>';
          x := x + '<table:table-row>';
          row := cell.Row;
          col := 0;
        end;
        if cell.Col - col > 1 then x := x + '<table:table-cell table:number-columns-repeated="' + IntToStr(cell.Col - col - 1) + '"/>';
        x := x + CellXml(cell);
        col := cell.Col;
      end;
      if row > 0 then x := x + '</table:table-row>' else x := x + '<table:table-row><table:table-cell/></table:table-row>';
      PutString(m, x + '</table:table>'#10);
    end;
  finally
    cells.Free;
  end;
end;

procedure WriteSheet(m: TStream; book: TWorkbook; sh: TSheet; const name: string; names: TStyleNames; sheetNo: Integer; objects: TStringList);
var
  depth, bookNo: Integer;
  cells: TList;
  items: TItems;
  n, i, j, r, c, lastRow, lastCol, maxc, k, run, gap, mi: Integer;
  vis: string;
  cell: TCell;
  row, st, attrs: string;
  lay: TSheetLayout;
  keys: TInt64Array;
  rows: TIntArray;
  mg: TMerge;
  seen: specialize TDictionary<Int64, Byte>;      { the cells that have an item }
  vi, nj, cnt: Integer;
  vq: TValRule;
  extra: string;
  frames: TStringList;                { 'row col' = the frames of the charts anchored there }
  cd: TChartDef;

  { style 0: none of their own, so a column's shows through }
  procedure EmptyCells(cnt: Integer; style: Word);
  var
    a: string;
  begin
    if cnt < 1 then exit;
    a := '';
    if style <> 0 then a := ' table:style-name="ce' + IntToStr(style) + '"';
    if cnt > 1 then a := a + ' table:number-columns-repeated="' + IntToStr(cnt) + '"';
    row := row + '<table:table-cell' + a + '/>';
  end;

  { rows with nothing in them; where columns have styles they name the cells that far, else LibreOffice drops them }
  function EmptyRows(count: Integer): string;
  var
    across: string;
  begin
    across := '';
    if (Length(lay.StyledLines(False)) > 0) and (maxc > 1) then across := ' table:number-columns-repeated="' + IntToStr(maxc) + '"';
    Result := '<table:table-row table:number-rows-repeated="' + IntToStr(count) + '"><table:table-cell' + across + '/></table:table-row>'#10;
  end;

  { a column's width and the style of its cells, as the attributes of its element }
  function ColAttrs(cc: Integer): string;
  begin
    Result := '';
    if Listed(lay.ColBreaks, cc) then Result := Format(' table:style-name="cb%d_%d"', [bookNo + 1, cc])
    else if lay.ColWidthIsSet(cc) then Result := ' table:style-name="co' + IntToStr(names.Cols.IndexOf(Pt(lay.ColWidth(cc))) + 1) + '"';
    if lay.ColHidden(cc) then Result := Result + ' table:visibility="collapse"';
    if lay.LineStyle(False, cc) <> 0 then
      Result := Result + ' table:default-cell-style-name="ce' + IntToStr(lay.LineStyle(False, cc)) + '"';
  end;

  procedure AddItem(rr, cc: Integer; cl: TCell; covered: Boolean; sr, sc: Integer);
  begin
    if n = Length(items) then SetLength(items, n * 2 + 16);
    items[n].R := rr; items[n].C := cc; items[n].Cell := cl; items[n].Covered := covered;
    items[n].SpanR := sr; items[n].SpanC := sc;
    items[n].Style := lay.StyleIndex(rr, cc);
    Inc(n);
  end;

begin
  lay := sh.Layout;
  seen := nil;
  cells := TList.Create;
  frames := TStringList.Create;
  try
    sh.EachCell(@CollectAll, cells);
    { sized at once: keys taken from one hash table in its own order crowd together in a second one that is still
      growing, and every look-up then walks a long way }
    keys := lay.StyledKeys;
    seen := specialize TDictionary<Int64, Byte>.Create((cells.Count + Length(keys)) * 2 + 64);
    n := 0;
    for i := 0 to cells.Count - 1 do
    begin
      cell := TCell(cells[i]);
      AddItem(cell.Row, cell.Col, cell, False, 1, 1);
      seen.AddOrSetValue((Int64(cell.Row) shl 16) or cell.Col, 0);
    end;
    keys := lay.StyledKeys;
    for i := 0 to High(keys) do
      if not seen.ContainsKey(keys[i]) then
      begin
        AddItem(Integer(keys[i] shr 16), Integer(keys[i] and $FFFF), nil, False, 1, 1);
        seen.AddOrSetValue(keys[i], 0);
      end;
    { cells that only carry a validation rule or a note (a rule over a large range is cut at 20000 cells) }
    for vi := 0 to lay.ValCount - 1 do
    begin
      vq := lay.Val(vi);
      cnt := 0;
      for r := vq.R1 to vq.R2 do
      begin
        for c := vq.C1 to vq.C2 do
        begin
          if not seen.ContainsKey((Int64(r) shl 16) or c) then
          begin
            AddItem(r, c, nil, False, 1, 1);
            seen.AddOrSetValue((Int64(r) shl 16) or c, 0);
          end;
          Inc(cnt);
        end;
        if cnt >= ValCellLimit then break;
      end;
    end;
    for nj := 0 to lay.NoteCount - 1 do
      if not seen.ContainsKey((Int64(lay.NoteItem(nj).R) shl 16) or lay.NoteItem(nj).C) then
      begin
        AddItem(lay.NoteItem(nj).R, lay.NoteItem(nj).C, nil, False, 1, 1);
        seen.AddOrSetValue((Int64(lay.NoteItem(nj).R) shl 16) or lay.NoteItem(nj).C, 0);
      end;
    for nj := 0 to lay.ChartCount - 1 do
    begin
      cd := lay.Chart(nj);
      extra := IntToStr(cd.Row) + ' ' + IntToStr(cd.Col);
      objects.Add(ChartContentXml(book, sh, cd));
      frames.Values[extra] := frames.Values[extra] + ChartFrameXml(book, cd, 'Object ' + IntToStr(objects.Count), nj);
      if not seen.ContainsKey((Int64(cd.Row) shl 16) or cd.Col) then
      begin
        AddItem(cd.Row, cd.Col, nil, False, 1, 1);
        seen.AddOrSetValue((Int64(cd.Row) shl 16) or cd.Col, 0);
      end;
    end;
    { merged cells: the first cell spans, the others are covered }
    for mi := 0 to lay.MergeCount - 1 do
    begin
      mg := lay.Merge(mi);
      for r := mg.R1 to mg.R2 do
        for c := mg.C1 to mg.C2 do
        begin
          k := -1;
          for j := 0 to n - 1 do
            if (items[j].R = r) and (items[j].C = c) then begin k := j; break; end;
          if k < 0 then begin AddItem(r, c, nil, False, 1, 1); k := n - 1; end;
          if (r = mg.R1) and (c = mg.C1) then
          begin
            items[k].SpanR := mg.R2 - mg.R1 + 1;
            items[k].SpanC := mg.C2 - mg.C1 + 1;
          end
          else
            items[k].Covered := True;
        end;
    end;
    { a row that has only a height }
    rows := lay.RowsSet;
    for i := 0 to High(rows) do
      if not seen.ContainsKey(Int64(rows[i]) shl 16) then
      begin
        { a row marker: a column-0 item }
        AddItem(rows[i], 0, nil, False, 1, 1);
        seen.AddOrSetValue(Int64(rows[i]) shl 16, 0);
      end;
    rows := lay.StyledLines(True);
    for i := 0 to High(rows) do
      if not seen.ContainsKey(Int64(rows[i]) shl 16) then
      begin
        AddItem(rows[i], 0, nil, False, 1, 1);
        seen.AddOrSetValue(Int64(rows[i]) shl 16, 0);
      end;
    rows := lay.HiddenRows;
    for i := 0 to High(rows) do
      if not seen.ContainsKey(Int64(rows[i]) shl 16) then
      begin
        AddItem(rows[i], 0, nil, False, 1, 1);
        seen.AddOrSetValue(Int64(rows[i]) shl 16, 0);
      end;
    { rows in a group, and rows that start a page, are each said }
    rows := lay.Grouped(True);
    for i := 0 to High(rows) do
      if not seen.ContainsKey(Int64(rows[i]) shl 16) then
      begin
        AddItem(rows[i], 0, nil, False, 1, 1);
        seen.AddOrSetValue(Int64(rows[i]) shl 16, 0);
      end;
    for i := 0 to High(lay.RowBreaks) do
      if not seen.ContainsKey(Int64(lay.RowBreaks[i]) shl 16) then
      begin
        AddItem(lay.RowBreaks[i], 0, nil, False, 1, 1);
        seen.AddOrSetValue(Int64(lay.RowBreaks[i]) shl 16, 0);
      end;
    SetLength(items, n);
    SortItems(items);
    maxc := 1;
    for i := 0 to n - 1 do if items[i].C > maxc then maxc := items[i].C;
    rows := lay.ColsSet;
    if (Length(rows) > 0) and (rows[High(rows)] > maxc) then maxc := rows[High(rows)];
    if lay.LastHiddenCol > maxc then maxc := lay.LastHiddenCol;
    rows := lay.Grouped(False);
    if (Length(rows) > 0) and (rows[High(rows)] > maxc) then maxc := rows[High(rows)];
    for i := 0 to High(lay.ColBreaks) do if lay.ColBreaks[i] > maxc then maxc := lay.ColBreaks[i];
    extra := HelperRunsJson(sh);
    if extra <> '' then extra := ' mk:helpers="' + XmlEsc(extra) + '"';
    if ValidationsJson(sh) <> '' then extra := extra + ' mk:validations="' + XmlEsc(ValidationsJson(sh)) + '"';
    bookNo := 0;
    for k := 0 to book.Count - 1 do
      if book[k] = sh then bookNo := k;
    if TableStyle(book, bookNo) <> '' then extra := extra + ' table:style-name="' + TableStyle(book, bookNo) + '"'
    else if lay.Visibility <> svShown then extra := extra + ' table:style-name="taHidden"';
    if lay.Protection <> '' then
    begin
      extra := extra + ' table:protected="true" mk:protection="' + XmlEsc(lay.Protection) + '"';
      { Excel's old short password can be said in a way other programs check }
      k := Pos('password="', lay.Protection);
      if k > 0 then
      begin
        k := StrToIntDef('$' + Copy(lay.Protection, k + 10, 4), 0);
        extra := extra + ' table:protection-key="' + EncodeStringBase64(Chr(k shr 8) + Chr(k and $FF)) +
          '" table:protection-key-digest-algorithm="http://docs.oasis-open.org/office/ns/table/legacy-hash-excel"';
      end;
    end;
    if lay.Visibility = svVeryHidden then extra := extra + ' mk:very-hidden="true"';
    if OdsPrintRanges(name, lay) <> '' then extra := extra + ' table:print-ranges="' + XmlEsc(OdsPrintRanges(name, lay)) + '"';
    if lay.TitleRow1 + lay.TitleCol1 > 0 then
      extra := extra + Format(' mk:print-titles="%d %d %d %d"', [lay.TitleRow1, lay.TitleRow2, lay.TitleCol1, lay.TitleCol2]);
    PutString(m, '<table:table table:name="' + XmlEsc(name) + '"' + extra + '>'#10);
    rows := lay.StyledLines(False);
    for i := 0 to High(rows) do if rows[i] > maxc then maxc := rows[i];
    { columns: runs of columns that are alike }
    c := 1;
    depth := 0;
    while c <= maxc do
    begin
      vis := ColAttrs(c);
      run := 1;
      while (c + run <= maxc) and (ColAttrs(c + run) = vis) and (lay.GroupLevel(False, c + run) = lay.GroupLevel(False, c)) do Inc(run);
      PutString(m, GroupTags(lay, False, c, depth));
      PutString(m, '<table:table-column' + vis + ' table:number-columns-repeated="' + IntToStr(run) + '"/>'#10);
      Inc(c, run);
    end;
    PutString(m, GroupTags(lay, False, 0, depth));
    lastRow := 0;
    i := 0;
    while i < n do
    begin
      r := items[i].R;
      if r > lastRow + 1 then
      begin
        PutString(m, GroupTags(lay, True, 0, depth));
        PutString(m, EmptyRows(r - lastRow - 1));
      end;
      PutString(m, GroupTags(lay, True, r, depth));
      row := '';
      lastCol := 0;
      while (i < n) and (items[i].R = r) do
      begin
        c := items[i].C;
        if c > 0 then
        begin
          EmptyCells(c - lastCol - 1, lay.LineStyle(True, r));
          extra := frames.Values[IntToStr(items[i].R) + ' ' + IntToStr(c)];
          if items[i].Covered then
          begin
            if extra = '' then st := '<table:covered-table-cell/>'
            else st := '<table:covered-table-cell>' + extra + '</table:covered-table-cell>';
          end
          else
          begin
            if items[i].Cell <> nil then st := CellXml(items[i].Cell, sh) else st := '<table:table-cell/>';
            attrs := LinkHref(book, lay, items[i].R, c);
            if (attrs <> '') and (Pos('<text:p>', st) > 0) then
            begin
              { others read the words, and the link with them, only when the value is not said again beside them }
              k := Pos(' office:string-value="', st);
              if (k > 0) and (k < Pos('<text:p>', st)) and (items[i].Cell.Formula = nil) then
                Delete(st, k, PosEx('"', st, k + Length(' office:string-value="')) - k + 1);
              st := StringReplace(st, '<text:p>', '<text:p><text:a xlink:type="simple" xlink:href="' + XmlEsc(attrs) + '">', []);
              st := StringReplace(st, '</text:p>', '</text:a></text:p>', []);
            end
            { a number with a link has no words written otherwise }
            else if (attrs <> '') and (items[i].Cell <> nil) and (Copy(st, Length(st) - 1, 2) = '/>') then
              st := Copy(st, 1, Length(st) - 2) + '><text:p><text:a xlink:type="simple" xlink:href="' + XmlEsc(attrs) + '">' +
                XmlEsc(items[i].Cell.Raw) + '</text:a></text:p></table:table-cell>';
            attrs := '';
            { a plain cell says so where its row or column would otherwise give it a look }
            if (items[i].Style <> 0) or (lay.DefaultStyleIndex(r, c) <> 0) then
              attrs := attrs + ' table:style-name="ce' + IntToStr(items[i].Style) + '"';
            vi := lay.ValAt(items[i].R, c);
            if vi >= 0 then attrs := attrs + ' table:content-validation-name="val_' + IntToStr(sheetNo) + '_' + IntToStr(vi) + '"';
            if items[i].SpanC > 1 then attrs := attrs + ' table:number-columns-spanned="' + IntToStr(items[i].SpanC) + '"';
            if items[i].SpanR > 1 then attrs := attrs + ' table:number-rows-spanned="' + IntToStr(items[i].SpanR) + '"';
            if attrs <> '' then
            begin
              if st = '<table:table-cell/>' then st := '<table:table-cell' + attrs + '/>'
              else Insert(attrs, st, Length('<table:table-cell') + 1);
            end;
            extra := lay.NoteAt(items[i].R, c);
            if extra <> '' then
            begin
              extra := NoteXml(extra);
              vi := Pos('>', st);
              if st[vi - 1] = '/' then st := Copy(st, 1, vi - 2) + '>' + extra + '</table:table-cell>'
              else Insert(extra, st, vi + 1);
            end;
            extra := frames.Values[IntToStr(items[i].R) + ' ' + IntToStr(c)];
            if extra <> '' then
            begin
              if Copy(st, Length(st) - 1, 2) = '/>' then st := Copy(st, 1, Length(st) - 2) + '>' + extra + '</table:table-cell>'
              else Insert(extra, st, Length(st) - Length('</table:table-cell>') + 1);
            end;
          end;
          row := row + st;
          lastCol := c;
        end;
        Inc(i);
      end;
      vis := '';
      if lay.RowHidden(r) then vis := ' table:visibility="collapse"';
      if lay.LineStyle(True, r) <> 0 then
      begin
        { the cells carry the style to the end of the row, as other programs expect; the row names it for us }
        EmptyCells(MaxCol - lastCol, lay.LineStyle(True, r));
        vis := vis + ' table:default-cell-style-name="ce' + IntToStr(lay.LineStyle(True, r)) + '"';
      end;
      if Listed(lay.RowBreaks, r) then
        PutString(m, Format('<table:table-row table:style-name="rb%d_%d"', [bookNo + 1, r]) + vis + '>' + row + '</table:table-row>'#10)
      else if lay.RowHeightIsSet(r) then
        PutString(m, '<table:table-row table:style-name="ro' + IntToStr(names.Rows.IndexOf(Pt(lay.RowHeight(r))) + 1) + '"' + vis + '>' + row + '</table:table-row>'#10)
      else
        PutString(m, '<table:table-row' + vis + '>' + row + '</table:table-row>'#10);
      lastRow := r;
    end;
    PutString(m, GroupTags(lay, True, 0, depth));
    { a column's style reaches only the cells that are listed, so list them to the foot of the sheet }
    if (Length(lay.StyledLines(False)) > 0) and (lastRow < MaxRow) then PutString(m, EmptyRows(MaxRow - lastRow));
    PutString(m, CondFormatsXml(sh, name));
    PutString(m, SparkOdsXml(book, sh));
    PutString(m, Wrapped(NamesXml(book, sh, name, True)));
    PutString(m, '</table:table>'#10);
  finally
    seen.Free;
    cells.Free;
    frames.Free;
  end;
end;

procedure WriteOdsFile(book: TWorkbook; const fileName: string);
var
  path, temp: string;
  mc, mm, mmime, ms: TMemoryStream;
  z: TZipper;
  i: Integer;
  names: TStyleNames;
  sett: string;
  mset: TMemoryStream;
  objects: TStringList;          { the content of each chart }
  streams: TList;
  ms2: TMemoryStream;
begin
  SavedBook := book;
  book.BaseFile := ExpandFileName(fileName);
  mset := TMemoryStream.Create;
  sett := '';
  mc := TMemoryStream.Create;
  mm := TMemoryStream.Create;
  mmime := TMemoryStream.Create;
  ms := TMemoryStream.Create;
  z := TZipper.Create;
  names := TStyleNames.Create;
  objects := TStringList.Create;
  streams := TList.Create;
  try
    CollectStyles(book, names);
    PutString(mmime, Mime);
    PutString(mc,
      '<?xml version="1.0" encoding="UTF-8"?>'#10 +
      '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"' +
      ' xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"' +
      ' xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"' +
      ' xmlns:mk="urn:mythicalkingdom:mksheet:1.0"' +
      ' xmlns:tableooo="http://openoffice.org/2009/table"' +
      ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"' +
      ' xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"' +
      ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"' +
      ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"' +
      ' xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"' +
      ' xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"' +
      ' xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"' +
      ' xmlns:xlink="http://www.w3.org/1999/xlink"' +
      ' office:version="1.2">'#10);
    PutString(mc, AutomaticStylesXml(book, names));
    PutString(mc, '<office:body><office:spreadsheet>'#10);
    if book.Date1904 then
      PutString(mc, '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>'#10);
    PutString(mc, ValidationsXml(book));
    for i := 0 to book.Count - 1 do WriteSheet(mc, book, book[i], book.Names[i], names, i, objects);
    CacheTables(book, mc);
    PutString(mc, BookNamesXml(book));
    PutString(mc, DatabaseRangesXml(book));
    PutString(mc, PivotTablesXml(book));
    PutString(mc, '</office:spreadsheet></office:body></office:document-content>'#10);
    PutString(ms,
      '<?xml version="1.0" encoding="UTF-8"?>'#10 +
      '<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
      'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2">' +
      '<office:styles>' + CondStylesXml(book) + '</office:styles>' + PageStylesXml(book) + '</office:document-styles>'#10);
    if SettingsXml(book) <> '' then
    begin
      PutString(mset, SettingsXml(book));
      sett := ' <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>'#10;
    end;
    for i := 1 to objects.Count do
      sett := sett + ' <manifest:file-entry manifest:full-path="Object ' + IntToStr(i) + '/" manifest:media-type="application/vnd.oasis.opendocument.chart"/>'#10 +
        ' <manifest:file-entry manifest:full-path="Object ' + IntToStr(i) + '/content.xml" manifest:media-type="text/xml"/>'#10;
    PutString(mm,
      '<?xml version="1.0" encoding="UTF-8"?>'#10 +
      '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'#10 +
      ' <manifest:file-entry manifest:full-path="/" manifest:media-type="' + Mime + '"/>'#10 +
      ' <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'#10 +
      ' <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'#10 +
      sett + '</manifest:manifest>'#10);
    mmime.Position := 0;
    mm.Position := 0;
    mc.Position := 0;
    ms.Position := 0;
    z.Entries.AddFileEntry(mmime, 'mimetype').CompressionLevel := clnone;
    z.Entries.AddFileEntry(mm, 'META-INF/manifest.xml');
    z.Entries.AddFileEntry(mc, 'content.xml');
    z.Entries.AddFileEntry(ms, 'styles.xml');
    if mset.Size > 0 then
    begin
      mset.Position := 0;
      z.Entries.AddFileEntry(mset, 'settings.xml');
    end;
    for i := 0 to objects.Count - 1 do
    begin
      ms2 := TMemoryStream.Create;
      streams.Add(ms2);
      PutString(ms2, objects[i]);
      ms2.Position := 0;
      z.Entries.AddFileEntry(ms2, 'Object ' + IntToStr(i + 1) + '/content.xml');
    end;
    { the old file stays until the new one is complete }
    path := SaveTarget(fileName);
    temp := TempBeside(path);
    try
      z.SaveToFile(temp);
      PutInPlace(temp, path);
    except
      DeleteFile(temp);
      raise;
    end;
  finally
    names.Free;
    z.Free;
    for i := 0 to streams.Count - 1 do TObject(streams[i]).Free;
    streams.Free;
    objects.Free;
    mc.Free;
    mm.Free;
    mmime.Free;
    ms.Free;
    mset.Free;
  end;
end;

{ the dates of the workbook being written are counted its way, whichever one is in front }
procedure SaveOds(book: TWorkbook; const fileName: string);
var
  old: TSheetDirectory;
begin
  old := SheetDirectory;
  SheetDirectory := book;
  try
    WriteOdsFile(book, fileName);
  finally
    SheetDirectory := old;
  end;
end;

{ ------------------------------------------------------------------ reading }

type
  TZipSink = class
    Names: TStringList;
    constructor Create;
    destructor Destroy; override;
    procedure OnCreate(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
    procedure OnDone(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
    function Get(const Name: string): TMemoryStream;
  end;

constructor TZipSink.Create;
begin
  Names := TStringList.Create;
  Names.CaseSensitive := True;
end;

destructor TZipSink.Destroy;
var
  i: Integer;
begin
  for i := 0 to Names.Count - 1 do Names.Objects[i].Free;
  Names.Free;
  inherited Destroy;
end;

procedure TZipSink.OnCreate(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
begin
  AStream := TMemoryStream.Create;
end;

procedure TZipSink.OnDone(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
begin
  AStream.Position := 0;
  Names.AddObject(AItem.ArchiveFileName, AStream);
end;

function TZipSink.Get(const Name: string): TMemoryStream;
var
  i: Integer;
begin
  i := Names.IndexOf(Name);
  if i < 0 then Result := nil else
  begin
    Result := TMemoryStream(Names.Objects[i]);
    Result.Position := 0;
  end;
end;

{ parse with whitespace kept: a lone space in a number format is text }
function ParseXml(ms: TMemoryStream): TXMLDocument;
var
  parser: TDOMParser;
  src: TXMLInputSource;
begin
  parser := TDOMParser.Create;
  try
    parser.Options.PreserveWhitespace := True;
    src := TXMLInputSource.Create(ms);
    try
      parser.Parse(src, Result);
    finally
      src.Free;
    end;
  finally
    parser.Free;
  end;
end;

function Attr(n: TDOMNode; const name: string): string;
var
  a: TDOMNode;
begin
  Result := '';
  if n.Attributes = nil then exit;
  a := n.Attributes.GetNamedItem(DOMString(name));
  if a <> nil then Result := UTF8Encode(a.NodeValue);
end;

function HasAttr(n: TDOMNode; const name: string): Boolean;
begin
  Result := (n.Attributes <> nil) and (n.Attributes.GetNamedItem(DOMString(name)) <> nil);
end;

procedure TextOf(n: TDOMNode; var s: string);
var
  c: TDOMNode;
  nm: string;
  k: Integer;
begin
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = TEXT_NODE then s := s + UTF8Encode(c.NodeValue)
    else if c.NodeType = ELEMENT_NODE then
    begin
      nm := UTF8Encode(c.NodeName);
      if nm = 'text:s' then
      begin
        k := StrToIntDef(Attr(c, 'text:c'), 1);
        s := s + StringOfChar(' ', k);
      end
      else if nm = 'text:tab' then s := s + #9
      else if nm = 'text:line-break' then s := s + #10
      else TextOf(c, s);
    end;
    c := c.NextSibling;
  end;
end;

{ the text of the paragraphs of a cell }
function CellText(cell: TDOMNode): string;
var
  c: TDOMNode;
  p: string;
  first: Boolean;
begin
  Result := '';
  first := True;
  c := cell.FirstChild;
  while c <> nil do
  begin
    if (c.NodeType = ELEMENT_NODE) and ((UTF8Encode(c.NodeName) = 'text:p') or (UTF8Encode(c.NodeName) = 'text:h')) then
    begin
      p := '';
      TextOf(c, p);
      if not first then Result := Result + #10;
      Result := Result + p;
      first := False;
    end;
    c := c.NextSibling;
  end;
end;

{ 2020-05-17 or 2020-05-17T13:30:00 -> a serial number }
function DateToNumber(const s: string): Double;
var
  y, m, d, hh, mi: Integer;
  ss: Double;
  t: string;
  p: Integer;
begin
  Result := 0;
  y := StrToIntDef(Copy(s, 1, 4), 0);
  m := StrToIntDef(Copy(s, 6, 2), 0);
  d := StrToIntDef(Copy(s, 9, 2), 0);
  Result := DateToSerial(y, m, d);
  p := Pos('T', s);
  if p > 0 then
  begin
    t := Copy(s, p + 1, MaxInt);
    hh := StrToIntDef(Copy(t, 1, 2), 0);
    mi := StrToIntDef(Copy(t, 4, 2), 0);
    ss := StrToFloatDef(Copy(t, 7, 12), 0, DefaultFormatSettings);
    Result := Result + (hh * 3600 + mi * 60 + ss) / 86400;
  end;
end;

{ PT13H30M05S -> a fraction of a day }
function TimeToNumber(const s: string): Double;
var
  i: Integer;
  num: string;
  total: Double;
begin
  total := 0;
  num := '';
  for i := 3 to Length(s) do
    case s[i] of
      '0'..'9', '.': num := num + s[i];
      'H': begin total := total + StrToFloatDef(num, 0, DefaultFormatSettings) * 3600; num := ''; end;
      'M': begin total := total + StrToFloatDef(num, 0, DefaultFormatSettings) * 60; num := ''; end;
      'S': begin total := total + StrToFloatDef(num, 0, DefaultFormatSettings); num := ''; end;
    end;
  Result := total / 86400;
end;

function IfThenStr(c: Boolean; const a, b: string): string;
begin
  if c then Result := a else Result := b;
end;

{ ------------------------------------------------------------------ styles of the file }

type
  TReadCtx = class
  public
    Nodes: TStringList;           { family|name -> style element }
    Cache: TStringList;           { cell style name -> number in the style table (as object) }
    Book: TWorkbook;
    constructor Create;
    destructor Destroy; override;
  end;

var
  Ctx: TReadCtx = nil;

constructor TReadCtx.Create;
begin
  Nodes := TStringList.Create;
  Nodes.CaseSensitive := True;
  Cache := TStringList.Create;
  Cache.CaseSensitive := True;
end;

destructor TReadCtx.Destroy;
begin
  Nodes.Free;
  Cache.Free;
  inherited Destroy;
end;

procedure RegisterStyles(parent: TDOMNode);
var
  n: TDOMNode;
  nm, fam: string;
begin
  if parent = nil then exit;
  n := parent.FirstChild;
  while n <> nil do
  begin
    if n.NodeType = ELEMENT_NODE then
    begin
      nm := UTF8Encode(n.NodeName);
      if nm = 'style:style' then
      begin
        fam := Attr(n, 'style:family');
        if Ctx.Nodes.IndexOf(fam + '|' + Attr(n, 'style:name')) < 0 then
          Ctx.Nodes.AddObject(fam + '|' + Attr(n, 'style:name'), n);
      end
      else if Copy(nm, 1, 7) = 'number:' then
        if Ctx.Nodes.IndexOf('number|' + Attr(n, 'style:name')) < 0 then
          Ctx.Nodes.AddObject('number|' + Attr(n, 'style:name'), n);
    end;
    n := n.NextSibling;
  end;
end;

function FindStyle(const fam, name: string): TDOMNode;
var
  i: Integer;
begin
  Result := nil;
  i := Ctx.Nodes.IndexOf(fam + '|' + name);
  if i >= 0 then Result := TDOMNode(Ctx.Nodes.Objects[i]);
end;

{ 2.5cm, 12pt, 0.1in, 3mm -> points }
function LengthToPt(const s: string): Double;
var
  i: Integer;
  num, u: string;
begin
  i := 1;
  while (i <= Length(s)) and (s[i] in ['0'..'9', '.', '-']) do Inc(i);
  num := Copy(s, 1, i - 1);
  u := LowerCase(Trim(Copy(s, i, MaxInt)));
  Result := StrToFloatDef(num, 0, DefaultFormatSettings);
  if u = 'cm' then Result := Result * 28.3464567
  else if u = 'mm' then Result := Result * 2.83464567
  else if u = 'in' then Result := Result * 72
  else if u = 'pc' then Result := Result * 12;
end;

{ the format code of a number style }
function OdfNumberCode(n: TDOMNode): string;
var
  c: TDOMNode;
  nm, t: string;
  dp, mi, me, k: Integer;
  isPct: Boolean;
begin
  Result := '';
  isPct := UTF8Encode(n.NodeName) = 'number:percentage-style';
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then
    begin
      nm := UTF8Encode(c.NodeName);
      if nm = 'number:text' then
      begin
        t := '';
        TextOf(c, t);
        if (t = '%') and isPct then Result := Result + '%'
        else if t <> '' then
        begin
          t := StringReplace(t, '"', '', [rfReplaceAll]);
          k := 1;
          while (k <= Length(t)) and not (UpCase(t[k]) in ['A'..'Z', '0'..'9', '#', '?', '@', '\', '_', '*', '[', ']', ';']) and (Ord(t[k]) < 128) do Inc(k);
          if k > Length(t) then Result := Result + t else Result := Result + '"' + t + '"';
        end;
      end
      else if nm = 'number:currency-symbol' then
      begin
        t := '';
        TextOf(c, t);
        Result := Result + '"' + t + '"';
      end
      else if (nm = 'number:number') or (nm = 'number:scientific-number') then
      begin
        dp := StrToIntDef(Attr(c, 'number:decimal-places'), 0);
        k := StrToIntDef(Attr(c, 'number:min-decimal-places'), dp);
        mi := StrToIntDef(Attr(c, 'number:min-integer-digits'), 1);
        if (Attr(c, 'number:grouping') = 'true') then
        begin
          t := '#,##';
          if mi < 1 then mi := 1;
          t := t + StringOfChar('0', mi);
        end
        else if mi < 1 then t := '#'
        else t := StringOfChar('0', mi);
        if dp > 0 then t := t + '.' + StringOfChar('0', Min(k, dp)) + StringOfChar('#', Max(dp - k, 0));
        if nm = 'number:scientific-number' then
        begin
          me := StrToIntDef(Attr(c, 'number:min-exponent-digits'), 2);
          t := t + 'E+' + StringOfChar('0', Max(me, 1));
        end;
        Result := Result + t;
      end
      else if nm = 'number:year' then
        Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'yyyy', 'yy')
      else if nm = 'number:month' then
      begin
        if Attr(c, 'number:textual') = 'true' then
          Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'mmmm', 'mmm')
        else
          Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'mm', 'm');
      end
      else if nm = 'number:day' then
        Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'dd', 'd')
      else if nm = 'number:day-of-week' then
        Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'dddd', 'ddd')
      else if nm = 'number:hours' then
        Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'hh', 'h')
      else if nm = 'number:minutes' then
        Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'mm', 'm')
      else if nm = 'number:seconds' then
        Result := Result + IfThenStr(Attr(c, 'number:style') = 'long', 'ss', 's')
      else if nm = 'number:am-pm' then
        Result := Result + 'AM/PM';
    end;
    c := c.NextSibling;
  end;
end;

function BorderFrom(const v: string): TBorder;
var
  parts: TStringList;
  w: Double;
  i: Integer;
begin
  Result.Kind := bkNone;
  Result.Color := -1;
  if (v = '') or (v = 'none') or (v = 'hidden') then exit;
  parts := TStringList.Create;
  try
    parts.Delimiter := ' ';
    parts.StrictDelimiter := True;
    parts.DelimitedText := v;
    w := 0.74;
    Result.Kind := bkThin;
    for i := 0 to parts.Count - 1 do
      if parts[i] = '' then continue
      else if parts[i][1] = '#' then Result.Color := TextToColor(parts[i])
      else if parts[i][1] in ['0'..'9', '.'] then w := LengthToPt(parts[i])
      else if parts[i] = 'double' then Result.Kind := bkDouble
      else if parts[i] = 'dashed' then Result.Kind := bkDashed
      else if parts[i] = 'dotted' then Result.Kind := bkDotted;
    if Result.Kind = bkThin then
    begin
      if w < 0.5 then Result.Kind := bkHair
      else if w > 1.9 then Result.Kind := bkThick
      else if w > 1.1 then Result.Kind := bkMedium;
    end;
    if Result.Color = 0 then Result.Color := -1;
  finally
    parts.Free;
  end;
end;

{ the properties of a style element and of the styles it is based on }
procedure ApplyCellStyle(node: TDOMNode; var st: TCellStyle; depth: Integer);
var
  parent, p: TDOMNode;
  nm, v, dn: string;
  c: TDOMNode;
begin
  if (node = nil) or (depth > 12) then exit;
  v := Attr(node, 'style:parent-style-name');
  if v <> '' then ApplyCellStyle(FindStyle('table-cell', v), st, depth + 1);
  dn := Attr(node, 'style:data-style-name');
  if dn <> '' then
  begin
    p := FindStyle('number', dn);
    if p <> nil then st.NumFmt := OdfNumberCode(p);
  end;
  parent := node;
  c := parent.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then
    begin
      nm := UTF8Encode(c.NodeName);
      if nm = 'style:table-cell-properties' then
      begin
        v := Attr(c, 'fo:background-color');
        if v = 'transparent' then st.BackColor := -1 else if v <> '' then st.BackColor := TextToColor(v);
        v := Attr(c, 'style:vertical-align');
        if v = 'top' then st.VAlign := vaTop else if v = 'middle' then st.VAlign := vaMiddle else if v = 'bottom' then st.VAlign := vaBottom;
        v := Attr(c, 'style:cell-protect');
        if v <> '' then
        begin
          st.Unlocked := (v = 'none') or (v = 'formula-hidden');
          st.HideFormula := Pos('formula-hidden', v) > 0;
          if v = 'hidden-and-protected' then st.HideFormula := True;
        end;
        v := Attr(c, 'fo:wrap-option');
        if v <> '' then st.Wrap := v = 'wrap';
        v := Attr(c, 'fo:border');
        if v <> '' then
        begin
          st.Borders[0] := BorderFrom(v); st.Borders[1] := st.Borders[0];
          st.Borders[2] := st.Borders[0]; st.Borders[3] := st.Borders[0];
        end;
        if HasAttr(c, 'fo:border-left') then st.Borders[0] := BorderFrom(Attr(c, 'fo:border-left'));
        if HasAttr(c, 'fo:border-right') then st.Borders[1] := BorderFrom(Attr(c, 'fo:border-right'));
        if HasAttr(c, 'fo:border-top') then st.Borders[2] := BorderFrom(Attr(c, 'fo:border-top'));
        if HasAttr(c, 'fo:border-bottom') then st.Borders[3] := BorderFrom(Attr(c, 'fo:border-bottom'));
      end
      else if nm = 'style:paragraph-properties' then
      begin
        v := Attr(c, 'fo:text-align');
        if (v = 'start') or (v = 'left') then st.HAlign := haLeft
        else if v = 'center' then st.HAlign := haCenter
        else if (v = 'end') or (v = 'right') then st.HAlign := haRight
        else if v = 'justify' then st.HAlign := haJustify;
        v := Attr(c, 'fo:margin-left');
        if v <> '' then st.Indent := Round(LengthToPt(v) / 7.2);
      end
      else if nm = 'style:text-properties' then
      begin
        v := Attr(c, 'fo:font-family');
        if v = '' then v := Attr(c, 'style:font-name');
        if v <> '' then st.FontName := StringReplace(v, '''', '', [rfReplaceAll]);
        v := Attr(c, 'fo:font-size');
        if v <> '' then st.FontSize := LengthToPt(v);
        v := Attr(c, 'fo:font-weight');
        if v <> '' then st.Bold := (v = 'bold') or (StrToIntDef(v, 400) >= 600);
        v := Attr(c, 'fo:font-style');
        if v <> '' then st.Italic := (v = 'italic') or (v = 'oblique');
        v := Attr(c, 'style:text-underline-style');
        if v <> '' then st.Underline := v <> 'none';
        v := Attr(c, 'style:text-line-through-style');
        if v <> '' then st.Strike := v <> 'none';
        v := Attr(c, 'fo:color');
        if v <> '' then st.FontColor := TextToColor(v);
      end;
    end;
    c := c.NextSibling;
  end;
end;

{ the number of the cell style of that name in the workbook's style table (0: the default) }
function StyleNumber(const name: string): Word;
var
  i: Integer;
  st: TCellStyle;
begin
  Result := 0;
  if name = '' then exit;
  i := Ctx.Cache.IndexOf(name);
  if i >= 0 then exit(Word(PtrInt(Ctx.Cache.Objects[i])));
  st := DefaultCellStyle;
  ApplyCellStyle(FindStyle('table-cell', name), st, 0);
  Result := Ctx.Book.Styles.Intern(st);
  Ctx.Cache.AddObject(name, TObject(PtrInt(Result)));
end;

{ an array written out in a file, {1;2|3;4}, as we write it: {1,2;3,4} }
function OurArrays(const f: string): string;
var
  i: Integer;
  quoted, inside: Boolean;
begin
  Result := f;
  if Pos('{', f) = 0 then exit;
  quoted := False;
  inside := False;
  for i := 1 to Length(Result) do
    if Result[i] = '"' then quoted := not quoted
    else if not quoted then
      case Result[i] of
        '{': inside := True;
        '}': inside := False;
        ';': if inside then Result[i] := ',';
        '|': if inside then Result[i] := ';';
      end;
end;

{ the raw text a cell is stored as ('' for an empty cell) }
function CellRaw(cn: TDOMNode): string;
var
  vt, f, txt, v: string;
begin
  Result := '';
  vt := Attr(cn, 'office:value-type');
  f := Attr(cn, 'table:formula');
  if (Copy(f, 1, 4) = 'of:=') then exit(OurArrays(Copy(f, 4, MaxInt)));
  if (vt = 'float') or (vt = 'percentage') or (vt = 'currency') then
  begin
    v := Attr(cn, 'office:value');
    if v = '' then v := '0';
    Result := v;
  end
  else if vt = 'boolean' then
  begin
    if Attr(cn, 'office:boolean-value') = 'true' then Result := '=TRUE()' else Result := '=FALSE()';
  end
  else if vt = 'date' then Result := NumToRaw(DateToNumber(Attr(cn, 'office:date-value')))
  else if vt = 'time' then Result := NumToRaw(TimeToNumber(Attr(cn, 'office:time-value')))
  else if vt = 'string' then
  begin
    if HasAttr(cn, 'office:string-value') then txt := Attr(cn, 'office:string-value') else txt := CellText(cn);
    Result := '''' + txt;
  end
  else if (f = '') and (CellText(cn) <> '') then Result := '''' + CellText(cn);
end;

type
  TValDef = record
    Name: string;
    Rule: TValRule;
  end;

var
  GValDefs: array of TValDef;
  GValCells: TStringList;          { name + #9 + row + #9 + column of each cell that has a rule }

{ the condition of a validation back into a rule; False for kinds we do not have (dates, formulas) }
function ParseValCond(const s0: string; var q: TValRule): Boolean;
var
  s, rest, body, a: string;
  p, k: Integer;
  parts: TStringList;

  function Unq(const v: string): string;
  begin
    Result := Trim(v);
    if (Length(Result) >= 2) and (Result[1] = '"') and (Result[Length(Result)] = '"') then
      Result := StringReplace(Copy(Result, 2, Length(Result) - 2), '""', '"', [rfReplaceAll]);
  end;

  { DATE(2026;12;31) or a day number, as 2026-12-31 }
  function IsoDay(var v: string): Boolean;
  var
    a_: TStringArray;
    y, m, d, serial: Integer;
    z: string;
  begin
    z := UpperCase(StringReplace(v, ' ', '', [rfReplaceAll]));
    serial := 0;
    if (Copy(z, 1, 5) = 'DATE(') and (z[Length(z)] = ')') then
    begin
      a_ := Copy(z, 6, Length(z) - 6).Split([';', ',']);
      if (Length(a_) = 3) and TryStrToInt(a_[0], y) and TryStrToInt(a_[1], m) and TryStrToInt(a_[2], d) then
        serial := DateToSerial(y, m, d);
    end
    else serial := StrToIntDef(z, 0);
    Result := (serial > 0) and SerialToDate(serial, y, m, d);
    if Result then v := Format('%.4d-%.2d-%.2d', [y, m, d]);
  end;

  { "a,b" at the comma or semicolon that is not inside brackets or quotes }
  function Halves(const z: string; out x, y: string): Boolean;
  var
    i, depth: Integer;
    quoted: Boolean;
  begin
    depth := 0;
    quoted := False;
    for i := 1 to Length(z) do
      if z[i] = '"' then quoted := not quoted
      else if not quoted then
        case z[i] of
          '(', '[': Inc(depth);
          ')', ']': Dec(depth);
          ',', ';':
            if depth = 0 then
            begin
              x := Trim(Copy(z, 1, i - 1));
              y := Trim(Copy(z, i + 1, MaxInt));
              exit(True);
            end;
        end;
    Result := False;
  end;

  { a formula of the file in our form, with its '='; '' when it does not compile }
  function Ours(const v: string): string;
  var
    fo: TFormula;
    at_: Integer;
  begin
    Result := '';
    if not CompileFormula('=' + v, fo, at_) then exit;
    Result := fo.Text;
    if Copy(Result, 1, 1) <> '=' then Result := '=' + Result;
    fo.Free;
  end;

  { a limit: a number or quoted text as it stands, TIME(h;m;s) as hh:mm, else a formula }
  function Bound(const v: string): string;
  var
    z: string;
    a_: TStringArray;
    d: Double;
    fs: TFormatSettings;
    n: Integer;
  begin
    z := Trim(v);
    if (q.Kind = 4) and (UpperCase(Copy(z, 1, 5)) = 'DATE(') then exit(z);      { IsoDay reads it }
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    n := -1;
    if q.Kind = 6 then
    begin
      if TryStrToFloat(z, d, fs) and (d >= 0) and (d < 1) then n := Round(d * 86400)
      else if (UpperCase(Copy(z, 1, 5)) = 'TIME(') and (z[Length(z)] = ')') then
      begin
        a_ := Copy(z, 6, Length(z) - 6).Split([';', ',']);
        if Length(a_) = 3 then n := StrToIntDef(Trim(a_[0]), 0) * 3600 + StrToIntDef(Trim(a_[1]), 0) * 60 + StrToIntDef(Trim(a_[2]), 0);
      end;
      if n >= 0 then
      begin
        Result := Format('%.2d:%.2d', [n div 3600, n div 60 mod 60]);
        if n mod 60 <> 0 then Result := Result + Format(':%.2d', [n mod 60]);
        exit;
      end;
    end;
    if TryStrToFloat(z, d, fs) or ((Length(z) >= 2) and (z[1] = '"')) then exit(Unq(z));
    Result := Ours(z);
  end;

  function Compare(const c: string; const pre: string): Boolean;
  var
    z, x_, y_: string;
  begin
    Result := False;
    if Copy(c, 1, Length(pre) + 11) = pre + '-is-between' then
    begin
      z := Copy(c, Length(pre) + 13, Length(c) - Length(pre) - 13);
      if not Halves(z, x_, y_) then exit;
      q.Op := 0; q.V1 := Bound(x_); q.V2 := Bound(y_);
      exit((q.V1 <> '') and (q.V2 <> ''));
    end;
    if Copy(c, 1, Length(pre) + 15) = pre + '-is-not-between' then
    begin
      z := Copy(c, Length(pre) + 17, Length(c) - Length(pre) - 17);
      if not Halves(z, x_, y_) then exit;
      q.Op := 1; q.V1 := Bound(x_); q.V2 := Bound(y_);
      exit((q.V1 <> '') and (q.V2 <> ''));
    end;
    if Copy(c, 1, Length(pre) + 2) <> pre + '()' then exit;
    z := Copy(c, Length(pre) + 3, MaxInt);
    if Copy(z, 1, 2) = '>=' then begin q.Op := 6; k := 2; end
    else if Copy(z, 1, 2) = '<=' then begin q.Op := 7; k := 2; end
    else if (Copy(z, 1, 2) = '!=') or (Copy(z, 1, 2) = '<>') then begin q.Op := 3; k := 2; end
    else if Copy(z, 1, 1) = '>' then begin q.Op := 4; k := 1; end
    else if Copy(z, 1, 1) = '<' then begin q.Op := 5; k := 1; end
    else if Copy(z, 1, 1) = '=' then begin q.Op := 2; k := 1; end
    else exit;
    q.V1 := Bound(Copy(z, k + 1, MaxInt));
    q.V2 := '';
    Result := q.V1 <> '';
  end;

begin
  Result := False;
  s := Trim(s0);
  if Copy(s, 1, 3) = 'of:' then Delete(s, 1, 3);
  if Copy(s, 1, 16) = 'is-true-formula(' then
  begin
    q.Kind := 7; q.Op := 0; q.V2 := '';
    q.V1 := Ours(Copy(s, 17, Length(s) - 17));
    exit(q.V1 <> '');
  end;
  if Copy(s, 1, 24) = 'cell-content-is-in-list(' then
  begin
    body := Copy(s, 25, Length(s) - 25);
    q.Kind := 2; q.Op := 0; q.V2 := '';
    if Copy(body, 1, 1) = '[' then
    begin
      a := StringReplace(Copy(body, 2, Length(body) - 2), '$', '', [rfReplaceAll]);
      p := Pos(':', a);
      { the sheet is said once: the second half starts with a dot }
      if p > 0 then a := Copy(a, 1, p) + Copy(a, LastDelimiter('.', a) + 1, MaxInt);
      if Copy(a, 1, 1) = '.' then q.V1 := Copy(a, 2, MaxInt) else q.V1 := '=' + a;
      exit(True);
    end;
    if (body <> '') and (body[1] <> '"') and (Pos(';', body) = 0) and IsValidName(body) then
    begin
      q.V1 := '=' + body;
      exit(True);
    end;
    parts := TStringList.Create;
    try
      parts.Delimiter := ';';
      parts.StrictDelimiter := True;
      parts.QuoteChar := #0;
      parts.DelimitedText := body;
      q.V1 := '';
      for p := 0 to parts.Count - 1 do
      begin
        if p > 0 then q.V1 := q.V1 + ',';
        q.V1 := q.V1 + Unq(parts[p]);
      end;
    finally
      parts.Free;
    end;
    exit(True);
  end;
  if Copy(s, 1, 27) = 'cell-content-is-date() and ' then
  begin
    q.Kind := 4;
    if not Compare(Copy(s, 28, MaxInt), 'cell-content') then exit;
    Result := (Copy(q.V1, 1, 1) = '=') or IsoDay(q.V1);
    if Result and (q.Op in [0, 1]) then Result := (Copy(q.V2, 1, 1) = '=') or IsoDay(q.V2);
    exit;
  end;
  if Copy(s, 1, 27) = 'cell-content-is-time() and ' then
  begin
    q.Kind := 6;
    exit(Compare(Copy(s, 28, MaxInt), 'cell-content'));
  end;
  if Copy(s, 1, 35) = 'cell-content-is-whole-number() and ' then begin q.Kind := 0; rest := Copy(s, 36, MaxInt); end
  else if Copy(s, 1, 37) = 'cell-content-is-decimal-number() and ' then begin q.Kind := 1; rest := Copy(s, 38, MaxInt); end
  else if Copy(s, 1, 22) = 'cell-content-text-leng' then begin q.Kind := 3; rest := s; end
  else exit;
  if q.Kind = 3 then Result := Compare(rest, 'cell-content-text-length')
  else Result := Compare(rest, 'cell-content');
end;

{ the validations of the workbook, before the sheets }
procedure ReadValidationDefs(ss: TDOMNode);
var
  list, d, e, pp: TDOMNode;
  q: TValRule;
  txt, mt: string;
begin
  SetLength(GValDefs, 0);
  list := ss.FindNode('table:content-validations');
  if list = nil then exit;
  d := list.FirstChild;
  while d <> nil do
  begin
    if (d.NodeType = ELEMENT_NODE) and (UTF8Encode(d.NodeName) = 'table:content-validation') then
    begin
      q := Default(TValRule);
      q.AllowBlank := Attr(d, 'table:allow-empty-cell') <> 'false';
      if (Attr(d, 'table:condition') = '') and (d.FindNode('table:help-message') <> nil) then q.Kind := 5;
      if (q.Kind = 5) or ParseValCond(Attr(d, 'table:condition'), q) then
      begin
        e := d.FirstChild;
        while e <> nil do
        begin
          if (e.NodeType = ELEMENT_NODE) and (UTF8Encode(e.NodeName) = 'table:help-message') and
             (Attr(e, 'table:display') <> 'false') then
          begin
            q.InTitle := Attr(e, 'table:title');
            q.InMsg := '';
            pp := e.FirstChild;
            while pp <> nil do
            begin
              if (pp.NodeType = ELEMENT_NODE) and (UTF8Encode(pp.NodeName) = 'text:p') then
              begin
                if q.InMsg <> '' then q.InMsg := q.InMsg + #10;
                q.InMsg := q.InMsg + UTF8Encode(pp.TextContent);
              end;
              pp := pp.NextSibling;
            end;
          end;
          if (e.NodeType = ELEMENT_NODE) and (UTF8Encode(e.NodeName) = 'table:error-message') then
          begin
            mt := Attr(e, 'table:message-type');
            if mt = 'warning' then q.Style := 1 else if mt = 'information' then q.Style := 2 else q.Style := 0;
            q.Title := Attr(e, 'table:title');
            txt := '';
            pp := e.FirstChild;
            while pp <> nil do
            begin
              if (pp.NodeType = ELEMENT_NODE) and (UTF8Encode(pp.NodeName) = 'text:p') then
              begin
                if txt <> '' then txt := txt + #10;
                txt := txt + UTF8Encode(pp.TextContent);
              end;
              pp := pp.NextSibling;
            end;
            q.Msg := txt;
          end;
          e := e.NextSibling;
        end;
        SetLength(GValDefs, Length(GValDefs) + 1);
        GValDefs[High(GValDefs)].Name := Attr(d, 'table:name');
        GValDefs[High(GValDefs)].Rule := q;
      end;
    end;
    d := d.NextSibling;
  end;
end;

{ the cells of GValCells grouped into rectangles, one rule for each }
procedure FlushValidations(sh: TSheet);
type
  TRun = record R, C1, C2: Integer; end;
var
  d, i, j, k, p1, p2, r, c: Integer;
  runs: array of TRun;
  parts: TStringList;
  q: TValRule;
  used: array of Boolean;
begin
  parts := TStringList.Create;
  try
    parts.Delimiter := #9;
    parts.StrictDelimiter := True;
    for d := 0 to High(GValDefs) do
    begin
      runs := nil;
      { the cells with this name, in the order they were read (row by row, left to right) }
      for i := 0 to GValCells.Count - 1 do
      begin
        parts.DelimitedText := GValCells[i];
        if parts[0] <> GValDefs[d].Name then continue;
        r := StrToInt(parts[1]); c := StrToInt(parts[2]);
        k := Length(runs);
        if (k > 0) and (runs[k - 1].R = r) and (runs[k - 1].C2 = c - 1) then runs[k - 1].C2 := c
        else
        begin
          SetLength(runs, k + 1);
          runs[k].R := r; runs[k].C1 := c; runs[k].C2 := c;
        end;
      end;
      SetLength(used, Length(runs));
      for i := 0 to High(used) do used[i] := False;
      for i := 0 to High(runs) do
      begin
        if used[i] then continue;
        used[i] := True;
        p1 := runs[i].R;
        p2 := runs[i].R;
        { the rows right under with the same columns join it }
        for j := i + 1 to High(runs) do
          if (not used[j]) and (runs[j].R = p2 + 1) and (runs[j].C1 = runs[i].C1) and (runs[j].C2 = runs[i].C2) then
          begin
            used[j] := True;
            p2 := runs[j].R;
          end;
        q := GValDefs[d].Rule;
        q.R1 := p1; q.R2 := p2; q.C1 := runs[i].C1; q.C2 := runs[i].C2;
        sh.Layout.AddVal(q);
      end;
    end;
  finally
    parts.Free;
  end;
  GValCells.Clear;
end;

var
  { the style a column of the sheet being read gives its cells that name none (LibreOffice puts date formats there) }
  GColStyle: array of string;

var
  GArrays: array of record Sheet: TSheet; AtRow, AtCol, Rows, Cols: Integer; Text: string; end;

procedure PutArrays;
var
  i: Integer;
  cell: TCell;
begin
  for i := 0 to High(GArrays) do
    with GArrays[i] do
    begin
      cell := Sheet.Find(AtRow, AtCol);
      if (cell = nil) or (cell.Formula = nil) or (Rows < 1) or (Cols < 1) or (Int64(Rows) * Cols > 100000) or
         (AtRow + Rows - 1 > MaxRow) or (AtCol + Cols - 1 > MaxCol) then continue;
      { the text as this program writes it }
      PutArray(Sheet, AtRow, AtCol, Rows, Cols, Copy(cell.Formula.Text, 2, MaxInt));
    end;
  GArrays := nil;
end;

{ a text:a in the cell's words is its link }
procedure ReadLink(sh: TSheet; cell: TDOMNode; r, c: Integer);
var
  pn, a: TDOMNode;
  href, place: string;
  item: TKeptItem;
  p, n: Integer;
begin
  pn := cell.FirstChild;
  while pn <> nil do
  begin
    if (pn.NodeType = ELEMENT_NODE) and (UTF8Encode(pn.NodeName) = 'text:p') then
    begin
      a := pn.FirstChild;
      while a <> nil do
      begin
        if (a.NodeType = ELEMENT_NODE) and (UTF8Encode(a.NodeName) = 'text:a') then
        begin
          href := Attr(a, 'xlink:href');
          if href = '' then exit;
          item := Default(TKeptItem);
          item.IsLink := True;
          item.R1 := r; item.C1 := c; item.R2 := r; item.C2 := c;
          if href[1] = '#' then
          begin
            place := Copy(href, 2, MaxInt);
            p := LastDelimiter('.', place);
            if p > 0 then place[p] := '!';
            if (place <> '') and (place[1] = '$') then Delete(place, 1, 1);
            item.Location := SheetsToNumbers(Ctx.Book, place);
          end
          else item.Target := href;
          n := Length(sh.Layout.Kept);
          SetLength(sh.Layout.Kept, n + 1);
          sh.Layout.Kept[n] := item;
          exit;
        end;
        a := a.NextSibling;
      end;
    end;
    pn := pn.NextSibling;
  end;
end;

{ the page breaks and, for a line in groups, how deep }
function StyleBreaks(const family, name: string): Boolean;
var
  st, ch: TDOMNode;
begin
  Result := False;
  st := FindStyle(family, name);
  if st = nil then exit;
  ch := st.FirstChild;
  while ch <> nil do
  begin
    if (ch.NodeType = ELEMENT_NODE) and (Attr(ch, 'fo:break-before') = 'page') then exit(True);
    ch := ch.NextSibling;
  end;
end;

procedure AddBreak(var a: TIntArray; at: Integer);
begin
  SetLength(a, Length(a) + 1);
  a[High(a)] := at;
end;

procedure ReadCells(sh: TSheet; rowNode: TDOMNode; r: Integer; first: Boolean);
var
  cn, an, pn: TDOMNode;
  col, crep, j, sc, sr: Integer;
  raw, nm, sn: string;
  idx: Word;
  filled: Boolean;
  before: array of Word;
begin
  col := 0;
  cn := rowNode.FirstChild;
  while cn <> nil do
  begin
    nm := '';
    if cn.NodeType = ELEMENT_NODE then nm := UTF8Encode(cn.NodeName);
    if (nm = 'table:table-cell') or (nm = 'table:covered-table-cell') then
    begin
      crep := StrToIntDef(Attr(cn, 'table:number-columns-repeated'), 1);
      raw := '';
      if nm = 'table:table-cell' then raw := CellRaw(cn);
      if (Attr(cn, 'table:number-matrix-columns-spanned') <> '') and (Copy(raw, 1, 1) = '=') and (col < MaxCol) and (r <= MaxRow) then
      begin
        { an array formula: its block is put in when the table has been read }
        SetLength(GArrays, Length(GArrays) + 1);
        with GArrays[High(GArrays)] do
        begin
          Sheet := sh; AtRow := r; AtCol := col + 1; Text := Copy(raw, 2, MaxInt);
          Rows := StrToIntDef(Attr(cn, 'table:number-matrix-rows-spanned'), 1);
          Cols := StrToIntDef(Attr(cn, 'table:number-matrix-columns-spanned'), 1);
        end;
      end;
      if (nm = 'table:table-cell') and (col < MaxCol) and (r <= MaxRow) then ReadLink(sh, cn, r, col + 1);
      filled := raw <> '';
      if raw <> '' then
      begin
        if crep > 1000 then crep := 1;                 { a long run of the same cell: the first only }
        for j := 0 to crep - 1 do
          if (col + 1 + j <= MaxCol) and (r <= MaxRow) then sh.Put(r, col + 1 + j, raw);
      end;
      sn := Attr(cn, 'table:content-validation-name');
      if sn <> '' then
        for j := 0 to Min(crep, 256) - 1 do
          if (col + 1 + j <= MaxCol) and (r <= MaxRow) then GValCells.Add(sn + #9 + IntToStr(r) + #9 + IntToStr(col + 1 + j));
      if nm = 'table:table-cell' then
      begin
        an := cn.FirstChild;
        while an <> nil do
        begin
          if (an.NodeType = ELEMENT_NODE) and (UTF8Encode(an.NodeName) = 'office:annotation') then
          begin
            raw := '';
            pn := an.FirstChild;
            while pn <> nil do
            begin
              if (pn.NodeType = ELEMENT_NODE) and (UTF8Encode(pn.NodeName) = 'text:p') then
              begin
                if raw <> '' then raw := raw + #10;
                raw := raw + UTF8Encode(pn.TextContent);
              end;
              pn := pn.NextSibling;
            end;
            if (raw <> '') and (col + 1 <= MaxCol) and (r <= MaxRow) then sh.Layout.SetNote(r, col + 1, raw);
          end;
          an := an.NextSibling;
        end;
      end;
      sn := Attr(cn, 'table:style-name');
      { only for cells that hold something, not the whole column }
      if (sn = '') and filled and (col < Length(GColStyle)) then sn := GColStyle[col];
      if sn <> '' then
      begin
        idx := StyleNumber(sn);
        { one style on the empty cells to the end of the row is the row's own }
        if not filled and (crep >= 64) and (col + crep >= MaxCol) and (idx <> 0) and (r <= MaxRow) then
        begin
          { the cells before it keep the look they had }
          SetLength(before, col);
          for j := 0 to col - 1 do before[j] := sh.Layout.StyleIndex(r, j + 1);
          sh.Layout.SetLineStyle(True, r, idx);
          for j := 0 to col - 1 do sh.Layout.SetStyleIndex(r, j + 1, before[j]);
        end
        else
          for j := 0 to Min(crep, 256) - 1 do
            if (col + 1 + j <= MaxCol) and (r <= MaxRow) then sh.Layout.SetStyleIndex(r, col + 1 + j, idx);
      end;
      if first and (nm = 'table:table-cell') then
      begin
        sc := StrToIntDef(Attr(cn, 'table:number-columns-spanned'), 1);
        sr := StrToIntDef(Attr(cn, 'table:number-rows-spanned'), 1);
        if (sc > 1) or (sr > 1) then sh.Layout.AddMerge(r, col + 1, r + sr - 1, col + sc);
      end;
      Inc(col, crep);
    end;
    cn := cn.NextSibling;
  end;
end;

function RowHasStyle(rowNode: TDOMNode): Boolean;
var
  cn: TDOMNode;
begin
  Result := False;
  cn := rowNode.FirstChild;
  while cn <> nil do
  begin
    if (cn.NodeType = ELEMENT_NODE) and (UTF8Encode(cn.NodeName) = 'table:table-cell') and
       (HasAttr(cn, 'table:style-name') or HasAttr(cn, 'table:number-columns-spanned') or HasAttr(cn, 'table:number-rows-spanned') or
        HasAttr(cn, 'table:content-validation-name') or (cn.FindNode('office:annotation') <> nil)) then exit(True);
    cn := cn.NextSibling;
  end;
end;

function RowHasContent(rowNode: TDOMNode): Boolean;
var
  cn: TDOMNode;
begin
  Result := False;
  cn := rowNode.FirstChild;
  while cn <> nil do
  begin
    if (cn.NodeType = ELEMENT_NODE) and (UTF8Encode(cn.NodeName) = 'table:table-cell') and (CellRaw(cn) <> '') then exit(True);
    cn := cn.NextSibling;
  end;
end;

procedure ReadColumns(sh: TSheet; parent: TDOMNode; var col: Integer; depth: Integer = 0);
var
  n, st, ch: TDOMNode;
  nm, sn: string;
  rep, i: Integer;
  w: Double;
begin
  n := parent.FirstChild;
  while n <> nil do
  begin
    nm := '';
    if n.NodeType = ELEMENT_NODE then nm := UTF8Encode(n.NodeName);
    if nm = 'table:table-column' then
    begin
      rep := StrToIntDef(Attr(n, 'table:number-columns-repeated'), 1);
      if (Attr(n, 'table:visibility') = 'collapse') or (Attr(n, 'table:visibility') = 'filter') then
        for i := 0 to Min(rep, 1024) - 1 do
          if col + 1 + i <= MaxCol then sh.Layout.SetColHidden(col + 1 + i, True);
      if depth > 0 then
        for i := 0 to Min(rep, 1024) - 1 do
          if col + 1 + i <= MaxCol then sh.Layout.SetGroupLevel(False, col + 1 + i, depth);
      sn := Attr(n, 'table:style-name');
      if (sn <> '') and (col > 0) and (col < MaxCol) and StyleBreaks('table-column', sn) then AddBreak(sh.Layout.ColBreaks, col + 1);
      if sn <> '' then
      begin
        st := FindStyle('table-column', sn);
        if st <> nil then
        begin
          ch := st.FirstChild;
          while ch <> nil do
          begin
            if (ch.NodeType = ELEMENT_NODE) and (UTF8Encode(ch.NodeName) = 'style:table-column-properties') then
            begin
              w := LengthToPt(Attr(ch, 'style:column-width'));
              if (w > 0) and (rep <= 1024) then
                for i := 0 to rep - 1 do
                  if col + 1 + i <= MaxCol then sh.Layout.SetColWidth(col + 1 + i, w);
            end;
            ch := ch.NextSibling;
          end;
        end;
      end;
      sn := Attr(n, 'table:default-cell-style-name');
      if (sn <> '') and (sn <> 'Default') and (col < MaxCol) then
      begin
        if Length(GColStyle) < Min(col + rep, MaxCol) then SetLength(GColStyle, Min(col + rep, MaxCol));
        for i := col to Min(col + rep, MaxCol) - 1 do GColStyle[i] := sn;
        if StyleNumber(sn) <> 0 then
          for i := col to Min(col + rep, MaxCol) - 1 do sh.Layout.SetLineStyle(False, i + 1, StyleNumber(sn));
      end;
      Inc(col, rep);
    end
    else if nm = 'table:table-column-group' then ReadColumns(sh, n, col, depth + 1)
    else if (nm = 'table:table-header-columns') or (nm = 'table:table-columns') then
      ReadColumns(sh, n, col, depth);
    n := n.NextSibling;
  end;
end;

procedure ReadRows(sh: TSheet; parent: TDOMNode; var row: Integer; depth: Integer = 0);
var
  n, st, ch: TDOMNode;
  nm, sn: string;
  rrep, i: Integer;
begin
  n := parent.FirstChild;
  while n <> nil do
  begin
    nm := '';
    if n.NodeType = ELEMENT_NODE then nm := UTF8Encode(n.NodeName);
    if nm = 'table:table-row' then
    begin
      rrep := StrToIntDef(Attr(n, 'table:number-rows-repeated'), 1);
      sn := Attr(n, 'table:default-cell-style-name');
      if (sn <> '') and (sn <> 'Default') and (rrep <= 1000) and (StyleNumber(sn) <> 0) then
        for i := 0 to rrep - 1 do
          if row + 1 + i <= MaxRow then sh.Layout.SetLineStyle(True, row + 1 + i, StyleNumber(sn));
      if RowHasContent(n) or RowHasStyle(n) then
        for i := 0 to Min(rrep, 1000) - 1 do ReadCells(sh, n, row + 1 + i, i = 0);
      if ((Attr(n, 'table:visibility') = 'collapse') or (Attr(n, 'table:visibility') = 'filter')) and (rrep <= 1000) then
        for i := 0 to rrep - 1 do sh.Layout.SetRowHidden(row + 1 + i, True);
      if (depth > 0) and (rrep <= 100000) then
        for i := 0 to rrep - 1 do
          if row + 1 + i <= MaxRow then sh.Layout.SetGroupLevel(True, row + 1 + i, depth);
      sn := Attr(n, 'table:style-name');
      if (sn <> '') and (row > 0) and (row < MaxRow) and StyleBreaks('table-row', sn) then AddBreak(sh.Layout.RowBreaks, row + 1);
      if sn <> '' then
      begin
        st := FindStyle('table-row', sn);
        if st <> nil then
        begin
          ch := st.FirstChild;
          while ch <> nil do
          begin
            if (ch.NodeType = ELEMENT_NODE) and (UTF8Encode(ch.NodeName) = 'style:table-row-properties') and (rrep <= 1000) then
              for i := 0 to rrep - 1 do sh.Layout.SetRowHeight(row + 1 + i, LengthToPt(Attr(ch, 'style:row-height')));
            ch := ch.NextSibling;
          end;
        end;
      end;
      Inc(row, rrep);
    end
    else if nm = 'table:table-row-group' then ReadRows(sh, n, row, depth + 1)
    else if (nm = 'table:table-header-rows') or (nm = 'table:table-rows') then
      ReadRows(sh, n, row, depth);
    n := n.NextSibling;
  end;
end;

{ $Sheet.$A$1 or $'My sheet'.A1 or .A1: the sheet name ('' none) and the cell }
function ParseOdsAddr(const s: string; out sheet: string; out r, c: Integer): Boolean;
var
  t: string;
  i, p: Integer;
begin
  Result := False;
  sheet := '';
  t := s;
  if (t <> '') and (t[1] = '$') then Delete(t, 1, 1);
  if (t <> '') and (t[1] = '''') then
  begin
    i := 2;
    while i <= Length(t) do
    begin
      if t[i] = '''' then
      begin
        if (i < Length(t)) and (t[i + 1] = '''') then begin sheet := sheet + ''''; Inc(i, 2); continue; end
        else break;
      end;
      sheet := sheet + t[i];
      Inc(i);
    end;
    t := Copy(t, i + 2, MaxInt);
  end
  else
  begin
    p := Pos('.', t);
    if p > 0 then begin sheet := Copy(t, 1, p - 1); t := Copy(t, p + 1, MaxInt); end;
  end;
  t := StringReplace(t, '$', '', [rfReplaceAll]);
  i := 1;
  c := 0;
  while (i <= Length(t)) and (UpCase(t[i]) in ['A'..'Z']) do begin c := c * 26 + Ord(UpCase(t[i])) - 64; Inc(i); end;
  r := StrToIntDef(Copy(t, i, 12), 0);
  Result := (c > 0) and (r > 0) and (c <= MaxCol) and (r <= MaxRow);
end;

procedure NoteLambdaNames(list: TDOMNode);
var
  n: TDOMNode;
begin
  n := list.FirstChild;
  while n <> nil do
  begin
    if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'table:named-expression') and
       (Pos('LAMBDA(', UpperCase(Copy(Attr(n, 'table:expression'), 1, 40))) > 0) then
      NoteLambdaName(Attr(n, 'table:name'));
    n := n.NextSibling;
  end;
end;

procedure ReadNames(book: TWorkbook; owner: TSheet; list: TDOMNode);
var
  n: TDOMNode;
  addr, a, b, sa, sb, expr: string;
  p, r1, c1, r2, c2: Integer;
  sh: TSheet;
begin
  if list = nil then exit;
  n := list.FirstChild;
  while n <> nil do
  begin
    if (owner = nil) and (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'table:named-expression') then
    begin
      expr := Attr(n, 'table:expression');
      if Copy(expr, 1, 3) = 'of:' then Delete(expr, 1, 3);
      if Copy(expr, 1, 1) <> '=' then expr := '=' + expr;
      if book.Count > 0 then book.SetNamedFormula(Attr(n, 'table:name'), OurArrays(expr), book[0]);
    end;
    if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'table:named-range') then
    begin
      addr := Attr(n, 'table:cell-range-address');
      p := Pos(':', addr);
      if p = 0 then begin a := addr; b := addr; end else begin a := Copy(addr, 1, p - 1); b := Copy(addr, p + 1, MaxInt); end;
      if ParseOdsAddr(a, sa, r1, c1) and ParseOdsAddr(b, sb, r2, c2) then
      begin
        sh := owner;
        if sa <> '' then sh := book.Find(sa);
        if sh <> nil then sh.SetName(Attr(n, 'table:name'), NormRange(r1, c1, r2, c2));
      end;
    end;
    n := n.NextSibling;
  end;
end;

{ one condition text of a conditional format back into a rule (the kinds we know; what LibreOffice writes) }
function ParseCondText(const s0: string; var q: TCondRule): Boolean;
var
  s, a: string;
  k, p: Integer;
  f: TFormula;

  function Unq(const v: string): string;
  begin
    Result := Trim(v);
    if (Length(Result) >= 2) and (Result[1] = '"') and (Result[Length(Result)] = '"') then
      Result := StringReplace(Copy(Result, 2, Length(Result) - 2), '""', '"', [rfReplaceAll]);
  end;

  function Pair(const body: string; op: Integer): Boolean;
  begin
    p := Pos(',', body);
    if p = 0 then p := Pos(';', body);
    if p = 0 then exit(False);
    q.V1 := Unq(Copy(body, 1, p - 1));
    q.V2 := Unq(Copy(body, p + 1, MaxInt));
    q.Op := op;
    Result := True;
  end;

  function Inner(const prefix: string): string;
  begin
    Result := Copy(s, Length(prefix) + 1, Length(s) - Length(prefix) - 1);
  end;

begin
  Result := False;
  s := Trim(s0);
  if s = '' then exit;
  if s = 'above-average' then begin q.Op := 19; exit(True); end;
  if s = 'below-average' then begin q.Op := 20; exit(True); end;
  if s = 'above-equal-average' then begin q.Op := 19; q.V2 := '='; exit(True); end;
  if s = 'below-equal-average' then begin q.Op := 20; q.V2 := '='; exit(True); end;
  if s = 'duplicate' then begin q.Op := 21; exit(True); end;
  if s = 'unique' then begin q.Op := 22; exit(True); end;
  if Copy(s, 1, 13) = 'top-elements(' then begin q.Op := 17; q.V1 := Unq(Inner('top-elements(')); exit(True); end;
  if Copy(s, 1, 16) = 'bottom-elements(' then begin q.Op := 18; q.V1 := Unq(Inner('bottom-elements(')); exit(True); end;
  if Copy(s, 1, 12) = 'top-percent(' then begin q.Op := 17; q.V2 := '%'; q.V1 := Unq(Inner('top-percent(')); exit(True); end;
  if Copy(s, 1, 15) = 'bottom-percent(' then begin q.Op := 18; q.V2 := '%'; q.V1 := Unq(Inner('bottom-percent(')); exit(True); end;
  if Copy(s, 1, 8) = 'between(' then exit(Pair(Inner('between('), 10));
  if Copy(s, 1, 12) = 'not-between(' then exit(Pair(Inner('not-between('), 11));
  if Copy(s, 1, 14) = 'contains-text(' then begin q.Op := 2; q.V1 := Unq(Inner('contains-text(')); exit(True); end;
  if Copy(s, 1, 12) = 'begins-with(' then begin q.Op := 3; q.V1 := Unq(Inner('begins-with(')); exit(True); end;
  if Copy(s, 1, 10) = 'ends-with(' then begin q.Op := 12; q.V1 := Unq(Inner('ends-with(')); exit(True); end;
  if Copy(s, 1, 11) = 'formula-is(' then
  begin
    a := UpperCase(Inner('formula-is('));
    { our own "is empty": one cell and nothing else }
    if (Copy(a, 1, 10) = 'ISBLANK([.') and (Pos('])', a) = Length(a) - 1) then begin q.Op := 8; exit(True); end;
    if (Copy(a, 1, 14) = 'NOT(ISBLANK([.') and (Pos(']))', a) = Length(a) - 2) then begin q.Op := 9; exit(True); end;
    if (Copy(a, 1, 9) = 'LEN(TRIM(') and (Copy(a, Length(a) - 1, 2) = '=0') then begin q.Op := 8; exit(True); end;
    if (Copy(a, 1, 9) = 'LEN(TRIM(') and (Copy(a, Length(a) - 1, 2) = '>0') then begin q.Op := 9; exit(True); end;
    { any other formula, in the form cells are saved in }
    if CompileFormula('=' + Inner('formula-is('), f, p) then
    begin
      q.Op := 13;
      q.V1 := f.Text;
      if Copy(q.V1, 1, 1) <> '=' then q.V1 := '=' + q.V1;
      f.Free;
      exit(True);
    end;
    exit;
  end;
  k := 0;
  if Copy(s, 1, 2) = '>=' then begin q.Op := 6; k := 2; end
  else if Copy(s, 1, 2) = '<=' then begin q.Op := 7; k := 2; end
  else if (Copy(s, 1, 2) = '!=') or (Copy(s, 1, 2) = '<>') then begin q.Op := 1; k := 2; end
  else if s[1] = '>' then begin q.Op := 4; k := 1; end
  else if s[1] = '<' then begin q.Op := 5; k := 1; end
  else if s[1] = '=' then begin q.Op := 0; k := 1; end;
  if k = 0 then exit;
  q.V1 := Unq(Copy(s, k + 1, MaxInt));
  Result := True;
end;

{ the AutoFilter ranges of the workbook }
procedure ReadPivotTables(book: TWorkbook; ss: TDOMNode);
var
  member: TDOMNode;
  cond: TPivotCond;
  op: TPivotOp;
  list, t, src, f, filt: TDOMNode;
  d: TPivotDef;
  home, i, r2, c2, n: Integer;
  names: TStringArray;
  data: TSheet;
  s, fn, hidden: string;
  func: TPivotFunc;
  conds: TStringList;

  function Range(const addr: string; out sheet: Integer; out r1, c1, r2, c2: Integer): Boolean;
  var
    p, i: Integer;
    sa, sb: string;
  begin
    Result := False;
    sheet := -1;
    p := Pos(':', addr);
    if (p = 0) or not ParseOdsAddr(Copy(addr, 1, p - 1), sa, r1, c1) or not ParseOdsAddr(Copy(addr, p + 1, MaxInt), sb, r2, c2) then exit;
    for i := 0 to book.Count - 1 do
      if SameText(book.Names[i], sa) then sheet := i;
    Result := sheet >= 0;
  end;

  procedure Hide(const field, item: string);
  var
    i, n: Integer;
  begin
    n := Length(d.Filters);
    for i := 0 to n - 1 do
      if SameText(d.Filters[i].Field, field) then
      begin
        d.Filters[i].Hidden := d.Filters[i].Hidden + #10 + item;
        exit;
      end;
    SetLength(d.Filters, n + 1);
    d.Filters[n].Field := field;
    d.Filters[n].Hidden := item;
  end;

  { every filter condition below a node }
  procedure Conditions(n: TDOMNode);
  var
    c: TDOMNode;
    k: Integer;
    op: string;
  begin
    c := n.FirstChild;
    while c <> nil do
    begin
      if c.NodeName = 'table:filter-condition' then
      begin
        k := StrToIntDef(Attr(c, 'table:field-number'), -1);
        op := Attr(c, 'table:operator');
        if (k >= 0) and (k <= High(names)) then
          if op = '!=' then Hide(names[k], Attr(c, 'table:value'))
          else if op = '!empty' then Hide(names[k], '');
      end
      else if c.NodeType = ELEMENT_NODE then Conditions(c);
      c := c.NextSibling;
    end;
  end;

  { LibreOffice keeps the items left out with the field }
  procedure Members(n: TDOMNode; const field: string);
  var
    c: TDOMNode;
  begin
    c := n.FirstChild;
    while c <> nil do
    begin
      if (c.NodeName = 'table:data-pilot-member') and (Attr(c, 'table:display') = 'false') then Hide(field, Attr(c, 'table:name'))
      else if c.NodeType = ELEMENT_NODE then Members(c, field);
      c := c.NextSibling;
    end;
  end;

begin
  list := ss.FindNode('table:data-pilot-tables');
  if list = nil then exit;
  t := list.FirstChild;
  while t <> nil do
  begin
    src := nil;
    if t.NodeName = 'table:data-pilot-table' then src := t.FindNode('table:source-cell-range');
    if src <> nil then
    begin
      d := Default(TPivotDef);
      d.Name := Attr(t, 'table:name');
      d.HideZero := Attr(t, 'mk:hide-zero') = 'true';
      n := 1;
      while Attr(t, 'mk:cond' + IntToStr(n)) <> '' do
      begin
        s := 'mk:cond' + IntToStr(n);
        cond := Default(TPivotCond);
        for op := Low(TPivotOp) to High(TPivotOp) do
          if OdsCondOps[op] = Attr(t, s) then cond.Op := op;
        cond.Field := PivotGrouped(Attr(t, s + '-field'), TPivotPart(EnsureRange(StrToIntDef(Attr(t, s + '-part'), 0), 0, Ord(High(TPivotPart)))));
        if Attr(t, s + '-span') <> '' then cond.Field := Attr(t, s + '-field') + PivotGroupMark + Attr(t, s + '-span');
        cond.A := Attr(t, s + '-a');
        cond.B := Attr(t, s + '-b');
        cond.ByValue := Attr(t, s + '-value') <> '';
        cond.Value := StrToIntDef(Attr(t, s + '-value'), 0);
        Insert(cond, d.Conds, Length(d.Conds));
        Inc(n);
      end;
      if Attr(t, 'mk:sort') = 'ascending' then d.Sort := psSmallest
      else if Attr(t, 'mk:sort') = 'descending' then d.Sort := psLargest;
      if Range(Attr(src, 'table:cell-range-address'), i, d.SR1, d.SC1, d.SR2, d.SC2) then
      begin
        data := book[i];
        d.SourceSheet := data.SheetId;
        if Range(Attr(t, 'table:target-range-address'), home, d.R, d.C, r2, c2) then
        begin
          if (r2 > d.R) or (c2 > d.C) then
          begin
            d.Rows := r2 - d.R + 1;
            d.Cols := c2 - d.C + 1;
          end;
          names := PivotFieldNames(data, d.SR1, d.SC1, d.SR2, d.SC2);
          filt := src.FindNode('table:filter');
          if filt <> nil then Conditions(filt);
          f := t.FirstChild;
          while f <> nil do
          begin
            if (f.NodeName = 'table:data-pilot-field') and (Attr(f, 'table:is-data-layout-field') <> 'true') then
            begin
              fn := Attr(f, 'table:source-field-name');
              s := Attr(f, 'table:orientation');
              if Attr(f, 'mk:group') = 'year' then fn := PivotGrouped(fn, ppYear)
              else if Attr(f, 'mk:group') = 'quarter' then fn := PivotGrouped(fn, ppQuarter)
              else if Attr(f, 'mk:group') = 'month' then fn := PivotGrouped(fn, ppMonth)
              else if Attr(f, 'mk:group') = 'span' then fn := fn + PivotGroupMark + Attr(f, 'mk:span');
              if Attr(f, 'mk:hidden') <> '' then
                for hidden in Attr(f, 'mk:hidden').Split([' ']) do Hide(fn, hidden);
              if s = 'row' then Insert(fn, d.RowFields, Length(d.RowFields))
              else if s = 'column' then Insert(fn, d.ColFields, Length(d.ColFields))
              else if s = 'data' then
              begin
                n := Length(d.Values);
                SetLength(d.Values, n + 1);
                d.Values[n].Field := fn;
                d.Values[n].Func := pfSum;
                d.Values[n].Title := Attr(f, 'mk:title');
                for func := Low(TPivotFunc) to High(TPivotFunc) do
                  if Attr(f, 'table:function') = OdsPivotFuncs[func] then d.Values[n].Func := func;
                d.Values[n].Show := shPlain;
                member := f.FirstChild;
                while member <> nil do
                begin
                  if member.NodeName = 'table:data-pilot-field-reference' then
                    if Attr(member, 'table:type') = 'total-percentage' then d.Values[n].Show := shOfTotal
                    else if Attr(member, 'table:type') = 'row-percentage' then d.Values[n].Show := shOfRow
                    else if Attr(member, 'table:type') = 'column-percentage' then d.Values[n].Show := shOfColumn;
                  member := member.NextSibling;
                end;
              end;
              Members(f, fn);
            end;
            f := f.NextSibling;
          end;
          n := Length(book[home].Layout.Pivots);
          SetLength(book[home].Layout.Pivots, n + 1);
          book[home].Layout.Pivots[n] := d;
        end;
      end;
    end;
    t := t.NextSibling;
  end;
end;

{ what a table says of itself: hidden, what is printed, what is repeated on each page }
procedure ReadTableSettings(sh: TSheet; table: TDOMNode);
var
  s, part, sheet: string;
  i, from, r, c, at: Integer;
  quoted: Boolean;
  style, props: TDOMNode;
  m: TMerge;
  words: TStringList;
begin
  i := Ctx.Nodes.IndexOf('table|' + Attr(table, 'table:style-name'));
  if i >= 0 then
  begin
    style := TDOMNode(Ctx.Nodes.Objects[i]);
    props := style.FindNode('style:table-properties');
    if (props <> nil) and (Attr(props, 'table:display') = 'false') then
      if Attr(table, 'mk:very-hidden') = 'true' then sh.Layout.Visibility := svVeryHidden
      else sh.Layout.Visibility := svHidden;
  end;
  s := Attr(table, 'table:print-ranges');
  quoted := False;
  from := 1;
  for i := 1 to Length(s) + 1 do
  begin
    if (i <= Length(s)) and (s[i] = '''') then quoted := not quoted;
    if (i <= Length(s)) and ((s[i] <> ' ') or quoted) then continue;
    part := Copy(s, from, i - from);
    from := i + 1;
    { the colon between the two ends is the last one }
    at := LastDelimiter(':', part);
    if (at = 0) or not ParseOdsAddr(Copy(part, 1, at - 1), sheet, r, c) then continue;
    m.R1 := r; m.C1 := c;
    if not ParseOdsAddr(Copy(part, at + 1, MaxInt), sheet, r, c) then continue;
    m.R2 := r; m.C2 := c;
    SetLength(sh.Layout.PrintAreas, Length(sh.Layout.PrintAreas) + 1);
    sh.Layout.PrintAreas[High(sh.Layout.PrintAreas)] := m;
  end;
  words := TStringList.Create;
  try
    words.Delimiter := ' ';
    words.DelimitedText := Attr(table, 'mk:print-titles');
    if words.Count = 4 then
    begin
      sh.Layout.TitleRow1 := StrToIntDef(words[0], 0);
      sh.Layout.TitleRow2 := StrToIntDef(words[1], 0);
      sh.Layout.TitleCol1 := StrToIntDef(words[2], 0);
      sh.Layout.TitleCol2 := StrToIntDef(words[3], 0);
    end;
  finally
    words.Free;
  end;
end;

{ the AutoFilter's conditions back into the choices of its columns; one that says "either of these" is passed over }
procedure Choices_(lay: TSheetLayout; n: TDOMNode);
var
  c, item: TDOMNode;
  col: Integer;
  op, v, rule: string;
  items: Integer;
  chosen: TStringList;
begin
  { "either of these" with one thing in it is only that thing (LibreOffice writes it so) }
  if n.NodeName = 'table:filter-or' then
  begin
    items := 0;
    c := n.FirstChild;
    while c <> nil do
    begin
      if c.NodeType = ELEMENT_NODE then Inc(items);
      c := c.NextSibling;
    end;
    if items > 1 then exit;
  end;
  if n.NodeName = 'table:filter-condition' then
  begin
    col := lay.AutoC1 + StrToIntDef(Attr(n, 'table:field-number'), -1);
    if (col < lay.AutoC1) or (col > lay.AutoC2) then exit;
    op := Attr(n, 'table:operator');
    v := Attr(n, 'table:value');
    { LibreOffice lists chosen values as items }
    chosen := TStringList.Create;
    try
      item := n.FirstChild;
      while item <> nil do
      begin
        if item.NodeName = 'table:filter-set-item' then chosen.Add(Attr(item, 'table:value'));
        item := item.NextSibling;
      end;
      if chosen.Count = 1 then v := chosen[0]
      else if chosen.Count > 1 then
      begin
        if op = '=' then lay.SetAutoCrit(col, ChoiceOf(chosen), True);
        exit;
      end;
    finally
      chosen.Free;
    end;
    { a chosen blank is '' }
    if (op = 'empty') or ((op = '=') and (v = '')) then
    begin
      lay.SetAutoCrit(col, '', True);
      exit;
    end;
    if op = '=' then
    begin
      lay.SetAutoCrit(col, v, True);
      exit;
    end;
    if op = '!empty' then rule := '<>'
    else if op = '!=' then rule := '<>' + v
    else if (op = '>') or (op = '<') or (op = '>=') or (op = '<=') then rule := op + v
    else if op = 'contains' then rule := '=*' + v + '*'
    else if op = 'does-not-contain' then rule := '<>*' + v + '*'
    else if op = 'begins-with' then rule := '=' + v + '*'
    else if op = 'does-not-begin-with' then rule := '<>' + v + '*'
    else if op = 'ends-with' then rule := '=*' + v
    else if op = 'does-not-end-with' then rule := '<>*' + v
    else exit;
    lay.SetAutoCrit(col, AutoRule + rule, True);
    exit;
  end;
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then Choices_(lay, c);
    c := c.NextSibling;
  end;
end;

procedure ReadDatabaseRanges(book: TWorkbook; ss: TDOMNode);
var
  list, d: TDOMNode;
  addr, a, b, sa, sb: string;
  p, r1, c1, r2, c2, i: Integer;
  src: TDOMNode;
  q: TQueryDef;
begin
  list := ss.FindNode('table:database-ranges');
  if list = nil then exit;
  d := list.FirstChild;
  while d <> nil do
  begin
    if (d.NodeType = ELEMENT_NODE) and (Attr(d, 'table:display-filter-buttons') = 'true') then
    begin
      addr := Attr(d, 'table:target-range-address');
      p := Pos(':', addr);
      if p > 0 then
      begin
        a := Copy(addr, 1, p - 1); b := Copy(addr, p + 1, MaxInt);
        if ParseOdsAddr(a, sa, r1, c1) and ParseOdsAddr(b, sb, r2, c2) then
          for i := 0 to book.Count - 1 do
            if SameText(book.Names[i], sa) then
            begin
              with book[i].Layout do begin AutoR1 := Min(r1, r2); AutoC1 := Min(c1, c2); AutoR2 := Max(r1, r2); AutoC2 := Max(c1, c2); end;
              if d.FindNode('table:filter') <> nil then Choices_(book[i].Layout, d.FindNode('table:filter'));
            end;
      end;
    end;
    if (d.NodeType = ELEMENT_NODE) and (d.FindNode('table:database-source-sql') <> nil) then
    begin
      src := d.FindNode('table:database-source-sql');
      addr := Attr(d, 'table:target-range-address');
      p := Pos(':', addr);
      if p = 0 then a := addr else a := Copy(addr, 1, p - 1);
      if ParseOdsAddr(a, sa, r1, c1) then
        for i := 0 to book.Count - 1 do
          if SameText(book.Names[i], sa) then
          begin
            q := Default(TQueryDef);
            q.Name := Attr(d, 'table:name');
            q.R := r1;
            q.C := c1;
            q.Conn := Attr(src, 'table:database-name');
            q.Sql := Attr(src, 'table:sql-statement');
            { another program may have saved the file and dropped our own attribute: the range still says
              which cells are the query's }
            if (p > 0) and ParseOdsAddr(Copy(addr, p + 1, MaxInt), sb, r2, c2) and ((r2 > r1) or (c2 > c1)) then
            begin
              q.Rows := Max(0, r2 - r1 + 1);
              q.Cols := Max(0, c2 - c1 + 1);
            end;
            ReadQueryJson(Attr(d, 'mk:query'), q);
            book[i].Layout.AddQuery(q);
          end;
    end;
    d := d.NextSibling;
  end;
end;

{ a colour scale, data bar or icon set element; False when it is something else }
function ReadCondVisual(c: TDOMNode; var q: TCondRule): Boolean;
var
  e: TDOMNode;
  name, typ: string;
  i, n: Integer;
  colors: array[0..2] of Integer;

  { the points of the scale, bar or set as a rule keeps them, '' when they are the usual ones }
  function Points(isScale, isBar: Boolean): string;
  var
    p: TDOMNode;
    s, value, one: string;
    k, count: Integer;
    usual: Boolean;
  begin
    Result := '';
    count := 0;
    p := c.FirstChild;
    while p <> nil do
    begin
      if p.NodeType = ELEMENT_NODE then Inc(count);
      p := p.NextSibling;
    end;
    usual := True;
    k := 0;
    p := c.FirstChild;
    while p <> nil do
    begin
      if p.NodeType = ELEMENT_NODE then
      begin
        s := Attr(p, 'calcext:type');
        value := Attr(p, 'calcext:value');
        if (s = 'minimum') or (s = 'auto-minimum') then one := 'min'
        else if (s = 'maximum') or (s = 'auto-maximum') then one := 'max'
        else if s = 'number' then one := 'num ' + value
        else one := s + ' ' + value;
        if Attr(p, 'calcext:gte') = 'false' then one := '>' + one;
        if isScale then
          usual := usual and (((k = 0) and (one = 'min')) or ((k = count - 1) and (one = 'max')) or
            ((count = 3) and (k = 1) and ((one = 'percent 50') or (one = 'percentile 50'))))
        else if isBar then
          usual := usual and (((k = 0) and (one = 'min')) or ((k = 1) and (one = 'max')))
        else
          usual := usual and ((k = 0) or ((s = 'percent') and (count > 0) and (value = IntToStr(IconPercent(count, k)))));
        if k > 0 then Result := Result + '|';
        Result := Result + one;
        Inc(k);
      end;
      p := p.NextSibling;
    end;
    if usual then Result := '';
  end;

  function Color(const v: string): Integer;
  begin
    if (Length(v) = 7) and (v[1] = '#') then Result := StrToIntDef('$' + Copy(v, 2, 6), -1) else Result := -1;
  end;

begin
  name := UTF8Encode(c.NodeName);
  Result := True;
  q.HideValue := Attr(c, 'calcext:show-value') = 'false';
  q.Reverse := Attr(c, 'calcext:reverse') = 'true';
  if name = 'calcext:color-scale' then
  begin
    n := 0;
    e := c.FirstChild;
    while e <> nil do
    begin
      if (e.NodeType = ELEMENT_NODE) and (n <= 2) then
      begin
        if (n = 1) and (Attr(e, 'calcext:type') = 'percentile') then q.V1 := 'percentile';
        colors[n] := Color(Attr(e, 'calcext:color'));
        if colors[n] >= 0 then Inc(n);
      end;
      e := e.NextSibling;
    end;
    if n < 2 then exit(False);
    q.Stops := Points(True, False);
    q.Op := coScale;
    q.Low := colors[0];
    q.High := colors[n - 1];
    if n = 3 then q.Mid := colors[1] else q.Mid := -1;
  end
  else if name = 'calcext:data-bar' then
  begin
    q.Op := coBar;
    q.Stops := Points(False, True);
    i := Color(Attr(c, 'calcext:positive-color'));
    if i >= 0 then q.Low := i else q.Low := $638EC6;
  end
  else if name = 'calcext:icon-set' then
  begin
    q.Op := coIcons;
    typ := Attr(c, 'calcext:icon-set-type');
    q.Stops := Points(False, False);
    q.IconSet := 0;                       { a set we do not have is shown as arrows }
    for i := 0 to High(CondIconSets) do
      if typ = CondIconSets[i] then q.IconSet := i;
  end
  else
    Result := False;
end;

{ the conditional formats of a sheet }
procedure ReadConds(sh: TSheet; tableNode: TDOMNode);
var
  list, f, c: TDOMNode;
  addr, a, b, sa, sb, nm: string;
  p, r1, c1, r2, c2: Integer;
  quoted: Boolean;
  q: TCondRule;
  st: TCellStyle;
  si: Word;
begin
  list := tableNode.FindNode('calcext:conditional-formats');
  if list = nil then exit;
  f := list.FirstChild;
  while f <> nil do
  begin
    if (f.NodeType = ELEMENT_NODE) and (UTF8Encode(f.NodeName) = 'calcext:conditional-format') then
    begin
      addr := Trim(Attr(f, 'calcext:target-range-address'));
      { several ranges are separated by spaces: the first one; a quoted sheet name may hold spaces itself }
      quoted := False;
      for p := 1 to Length(addr) do
        if addr[p] = '''' then quoted := not quoted
        else if (addr[p] = ' ') and not quoted then
        begin
          SetLength(addr, p - 1);
          break;
        end;
      p := Pos(':', addr);
      if p = 0 then begin a := addr; b := addr; end else begin a := Copy(addr, 1, p - 1); b := Copy(addr, p + 1, MaxInt); end;
      if ParseOdsAddr(a, sa, r1, c1) and ParseOdsAddr(b, sb, r2, c2) then
      begin
        c := f.FirstChild;
        while c <> nil do
        begin
          q := NewCondRule(NormRange(r1, c1, r2, c2), 0, '', '');
          if (c.NodeType = ELEMENT_NODE) and ReadCondVisual(c, q) then sh.Layout.AddCond(q);
          if (c.NodeType = ELEMENT_NODE) and (UTF8Encode(c.NodeName) = 'calcext:date-is') then
          begin
            q := NewCondRule(NormRange(r1, c1, r2, c2), coPeriod, '', '');
            for p := 0 to High(CondPeriods) do
              if Attr(c, 'calcext:date') = OdsPeriod(CondPeriods[p]) then q.V1 := CondPeriods[p];
            nm := Attr(c, 'calcext:style');
            if (q.V1 <> '') and (nm <> '') then
            begin
              st := Ctx.Book.Styles.Get(StyleNumber(nm));
              q.FontColor := st.FontColor;
              q.BackColor := st.BackColor;
              q.Bold := st.Bold; q.Italic := st.Italic; q.Underline := st.Underline; q.Strike := st.Strike;
              sh.Layout.AddCond(q);
            end;
          end;
          if (c.NodeType = ELEMENT_NODE) and (UTF8Encode(c.NodeName) = 'calcext:condition') then
          begin
            q := NewCondRule(NormRange(r1, c1, r2, c2), 0, '', '');
            nm := Attr(c, 'calcext:apply-style-name');
            if ParseCondText(Attr(c, 'calcext:value'), q) and (nm <> '') then
            begin
              si := StyleNumber(nm);
              st := Ctx.Book.Styles.Get(si);
              q.FontColor := st.FontColor;
              q.BackColor := st.BackColor;
              q.Bold := st.Bold; q.Italic := st.Italic; q.Underline := st.Underline; q.Strike := st.Strike;
              sh.Layout.AddCond(q);
            end;
          end;
          c := c.NextSibling;
        end;
      end;
    end;
    f := f.NextSibling;
  end;
end;

{ the columns (rows) that come nearest to so many pixels }
function PixelCount(sh: TSheet; isRow: Boolean; pixels: Integer): Integer;
var
  at, size: Double;
begin
  Result := 0;
  at := 0;
  while Result < 500 do
  begin
    { (the engine's own sizes stand for those the window shows: 15 and 56 points) }
    if isRow then size := sh.Layout.RowHeight(Result + 1) else size := sh.Layout.ColWidth(Result + 1);
    if isRow and (Abs(size - 12.8) < 0.01) then size := 15;
    if not isRow and (Abs(size - 48) < 0.01) then size := 56;
    size := size / 0.75;
    if at + size / 2 >= pixels then break;
    at := at + size;
    Inc(Result);
  end;
end;

procedure ReadFreezeIn(book: TWorkbook; x: TDOMNode);
var
  k, e, it: TDOMNode;
  sh: TSheet;
  hm, vm, hp, vp: Integer;
  nm, v: string;
begin
  k := x.FirstChild;
  while k <> nil do
  begin
    if k.NodeType = ELEMENT_NODE then
    begin
      if (UTF8Encode(k.NodeName) = 'config:config-item-map-named') and (Attr(k, 'config:name') = 'Tables') then
      begin
        e := k.FirstChild;
        while e <> nil do
        begin
          if (e.NodeType = ELEMENT_NODE) and (UTF8Encode(e.NodeName) = 'config:config-item-map-entry') then
          begin
            sh := book.Find(Attr(e, 'config:name'));
            hm := 0; vm := 0; hp := 0; vp := 0;
            if sh <> nil then
            begin
              it := e.FirstChild;
              while it <> nil do
              begin
                if (it.NodeType = ELEMENT_NODE) and (UTF8Encode(it.NodeName) = 'config:config-item') then
                begin
                  nm := Attr(it, 'config:name');
                  v := UTF8Encode(it.TextContent);
                  if (nm = 'ShowGrid') and (v = 'false') then sh.Layout.HideGrid := True
                  else if (nm = 'ShowZeroValues') and (v = 'false') then sh.Layout.HideZeros := True
                  else if (nm = 'ZoomValue') and (v <> '100') then sh.Layout.Zoom := StrToIntDef(v, 0);
                end;
                it := it.NextSibling;
              end;
            end;
            it := e.FirstChild;
            while it <> nil do
            begin
              if (it.NodeType = ELEMENT_NODE) and (UTF8Encode(it.NodeName) = 'config:config-item') then
              begin
                nm := Attr(it, 'config:name');
                v := UTF8Encode(it.TextContent);
                if nm = 'HorizontalSplitMode' then hm := StrToIntDef(v, 0)
                else if nm = 'VerticalSplitMode' then vm := StrToIntDef(v, 0)
                else if nm = 'HorizontalSplitPosition' then hp := StrToIntDef(v, 0)
                else if nm = 'VerticalSplitPosition' then vp := StrToIntDef(v, 0);
              end;
              it := it.NextSibling;
            end;
            if sh <> nil then
            begin
              if hm = 2 then sh.Layout.FreezeCols := hp;
              if vm = 2 then sh.Layout.FreezeRows := vp;
              if hm = 1 then sh.Layout.SplitCols := PixelCount(sh, False, hp);
              if vm = 1 then sh.Layout.SplitRows := PixelCount(sh, True, vp);
            end;
          end;
          e := e.NextSibling;
        end;
      end
      else if (UTF8Encode(k.NodeName) = 'config:config-item') and (Attr(k, 'config:name') = 'ActiveTable') then
      begin
        sh := book.Find(UTF8Encode(k.TextContent));
        if (sh <> nil) and (book.IndexOf(sh) > 0) then sh.Layout.ActiveTab := True;
      end
      else
        ReadFreezeIn(book, k);
    end;
    k := k.NextSibling;
  end;
end;

{$I uOdsChartRead.inc}

{ the cells of another file as they were last seen }
procedure ReadCache(book: TWorkbook; table: TDOMNode);
var
  source: TDOMNode;
  e: TExternalSheet;
  row: Integer;
  path: string;
begin
  source := table.FindNode('table:table-source');
  path := Attr(source, 'xlink:href');
  if Copy(path, 1, 7) = 'file://' then Delete(path, 1, 7);
  path := StringReplace(path, '%20', ' ', [rfReplaceAll]);
  path := StringReplace(path, '%23', '#', [rfReplaceAll]);
  path := StringReplace(path, '%27', '''', [rfReplaceAll]);
  path := StringReplace(path, '%25', '%', [rfReplaceAll]);
  e := book.ExternalFor(path, Attr(source, 'table:table-name'));
  if e.Data <> nil then exit;
  e.Data := TSheet.Create;
  e.Data.SheetId := e.Id;
  row := 0;
  GValCells.Clear;
  GColStyle := nil;
  ReadRows(e.Data, table, row);
end;

{ ---- reading the page of each sheet ---- }

function ElementNamed(n: TDOMNode; const name: string): TDOMNode;
begin
  Result := nil;
  if n <> nil then Result := n.FindNode(UTF8Decode(name));
end;

{ the text of a region, its fields as & codes }
function RegionText(n: TDOMNode): string;
var
  c: TDOMNode;
  nm: string;
  first: Boolean;

  procedure Walk(node: TDOMNode);
  var
    k: TDOMNode;
  begin
    k := node.FirstChild;
    while k <> nil do
    begin
      nm := UTF8Encode(k.NodeName);
      if k.NodeType = TEXT_NODE then Result := Result + StringReplace(UTF8Encode(k.TextContent), '&', '&&', [rfReplaceAll])
      else if nm = 'text:page-number' then Result := Result + '&P'
      else if nm = 'text:page-count' then Result := Result + '&N'
      else if nm = 'text:date' then Result := Result + '&D'
      else if nm = 'text:time' then Result := Result + '&T'
      else if nm = 'text:sheet-name' then Result := Result + '&A'
      else if (nm = 'text:file-name') or (nm = 'text:title') then Result := Result + '&F'
      else if nm = 'text:s' then Result := Result + StringOfChar(' ', StrToIntDef(Attr(k, 'text:c'), 1))
      else Walk(k);
      k := k.NextSibling;
    end;
  end;

begin
  Result := '';
  if n = nil then exit;
  first := True;
  c := n.FirstChild;
  while c <> nil do
  begin
    if (c.NodeType = ELEMENT_NODE) and (UTF8Encode(c.NodeName) = 'text:p') then
    begin
      if not first then Result := Result + #10;
      first := False;
      Walk(c);
    end;
    c := c.NextSibling;
  end;
end;

function BandText(n: TDOMNode): string;
var
  l, c, r: string;
begin
  Result := '';
  if (n = nil) or (Attr(n, 'style:display') = 'false') then exit;
  l := RegionText(ElementNamed(n, 'style:region-left'));
  c := RegionText(ElementNamed(n, 'style:region-center'));
  r := RegionText(ElementNamed(n, 'style:region-right'));
  if (l = '') and (c = '') and (r = '') then c := RegionText(n);
  Result := JoinHeader(l, c, r);
end;

function ByName(parent: TDOMNode; const element, name: string): TDOMNode;
begin
  if parent = nil then exit(nil);
  Result := parent.FirstChild;
  while Result <> nil do
  begin
    if (Result.NodeType = ELEMENT_NODE) and (UTF8Encode(Result.NodeName) = element) and (Attr(Result, 'style:name') = name) then exit;
    Result := Result.NextSibling;
  end;
end;

{ master: the name the sheet's table style gives; styles: the root of styles.xml }
procedure ReadPageOf(sh: TSheet; styles: TDOMNode; const master: string);
var
  mp, pl, props, band: TDOMNode;
  p: TPageSetup;
  s, pr: string;
  w, h: Double;

  function Inches(n: TDOMNode; const name: string; def: Double): Double;
  begin
    if (n = nil) or (Attr(n, name) = '') then exit(def);
    Result := LengthToPt(Attr(n, name)) / 72;
  end;

  { the height a header or footer takes, with its spacing }
  function Space(const element: string): Double;
  var
    hp: TDOMNode;
  begin
    hp := ElementNamed(ElementNamed(pl, element), 'style:header-footer-properties');
    Result := Inches(hp, 'svg:height', Inches(hp, 'fo:min-height', 0.3));
  end;

begin
  if (styles = nil) or (master = '') then exit;
  mp := ByName(ElementNamed(styles, 'office:master-styles'), 'style:master-page', master);
  if mp = nil then exit;
  pl := ByName(ElementNamed(styles, 'office:automatic-styles'), 'style:page-layout', Attr(mp, 'style:page-layout-name'));
  if pl = nil then exit;
  props := ElementNamed(pl, 'style:page-layout-properties');
  if props = nil then exit;
  p := ExcelPageSetup;
  w := Inches(props, 'fo:page-width', 8.27) * 25.4;
  h := Inches(props, 'fo:page-height', 11.69) * 25.4;
  p.Landscape := (Attr(props, 'style:print-orientation') = 'landscape') or (w > h);
  if p.Landscape and (w > h) then begin p.Scale := Round(w); w := h; h := p.Scale; p.Scale := 100; end;
  if (Abs(w - 215.9) < 2) and (Abs(h - 279.4) < 2) then p.Paper := 1
  else if (Abs(w - 215.9) < 2) and (Abs(h - 355.6) < 2) then p.Paper := 5
  else if (Abs(w - 297) < 2) and (Abs(h - 420) < 2) then p.Paper := 8
  else if (Abs(w - 210) < 2) and (Abs(h - 297) < 2) then p.Paper := 9;
  s := Attr(props, 'fo:margin');
  if s <> '' then begin p.Left := LengthToPt(s) / 72; p.Right := p.Left; p.Top := p.Left; p.Bottom := p.Left; end;
  p.Left := Inches(props, 'fo:margin-left', p.Left);
  p.Right := Inches(props, 'fo:margin-right', p.Right);
  p.Top := Inches(props, 'fo:margin-top', p.Top);
  p.Bottom := Inches(props, 'fo:margin-bottom', p.Bottom);
  p.Header := BandText(ElementNamed(mp, 'style:header'));
  p.Footer := BandText(ElementNamed(mp, 'style:footer'));
  if p.Header <> '' then begin p.HeadAt := p.Top; p.Top := p.Top + Space('style:header-style'); end;
  if p.Footer <> '' then begin p.FootAt := p.Bottom; p.Bottom := p.Bottom + Space('style:footer-style'); end;
  pr := Attr(props, 'style:print');
  p.Gridlines := Pos('grid', pr) > 0;
  s := Attr(props, 'style:table-centering');
  p.CentreH := (s = 'horizontal') or (s = 'both');
  p.CentreV := (s = 'vertical') or (s = 'both');
  band := nil;
  if (Attr(props, 'style:scale-to-X') <> '') or (Attr(props, 'style:scale-to-Y') <> '') then
  begin
    p.Fit := True;
    p.FitWide := StrToIntDef(Attr(props, 'style:scale-to-X'), 0);
    p.FitTall := StrToIntDef(Attr(props, 'style:scale-to-Y'), 0);
  end
  else if Attr(props, 'style:scale-to-pages') <> '' then
  begin
    p.Fit := True;
    p.FitWide := 1;
    p.FitTall := StrToIntDef(Attr(props, 'style:scale-to-pages'), 1);
  end
  else
    p.Scale := StrToIntDef(StringReplace(Attr(props, 'style:scale-to'), '%', '', []), 100);
  sh.Layout.Page := p;
end;

{ protection and the tab colour }
procedure ReadSheetLooks(sh: TSheet; table: TDOMNode);
var
  j: Integer;
  ch: TDOMNode;
  v, key: string;
begin
  if Attr(table, 'table:protected') = 'true' then
  begin
    sh.Layout.Protection := Attr(table, 'mk:protection');
    if sh.Layout.Protection = '' then
    begin
      sh.Layout.Protection := MakeProtection('');
      key := Attr(table, 'table:protection-key');
      if (key <> '') and (Pos('legacy-hash-excel', Attr(table, 'table:protection-key-digest-algorithm')) > 0) then
      begin
        key := DecodeStringBase64(key);
        if Length(key) = 2 then sh.Layout.Protection := ' password="' + IntToHex(Ord(key[1]) * 256 + Ord(key[2]), 4) + '"' + sh.Layout.Protection;
      end;
    end;
  end;
  j := Ctx.Nodes.IndexOf('table|' + Attr(table, 'table:style-name'));
  if j < 0 then exit;
  ch := TDOMNode(Ctx.Nodes.Objects[j]).FirstChild;
  while ch <> nil do
  begin
    if ch.NodeType = ELEMENT_NODE then
    begin
      v := Attr(ch, 'tableooo:tab-color');
      if v = '' then v := Attr(ch, 'table:tab-color');
      if v <> '' then sh.Layout.TabColor := TextToColor(v);
    end;
    ch := ch.NextSibling;
  end;
end;

procedure LoadOds(book: TWorkbook; const fileName: string);
var
  j: Integer;
  sink: TZipSink;
  uz: TUnZipper;
  doc: TXMLDocument;
  ss, n: TDOMNode;
  tables, caches: TList;
  names: TStringList;
  i, row, col: Integer;
  name: string;
  sh: TSheet;
  sdoc, setdoc: TXMLDocument;
begin
  setdoc := nil;
  if FormulaDialect <> fdOpen then raise Exception.Create('OpenDocument needs the OpenFormula dialect');
  sink := TZipSink.Create;
  uz := TUnZipper.Create;
  tables := TList.Create;
  caches := TList.Create;
  names := TStringList.Create;
  doc := nil;
  sdoc := nil;
  Ctx := TReadCtx.Create;
  Ctx.Book := book;
  try
    uz.FileName := fileName;
    uz.OnCreateStream := @sink.OnCreate;
    uz.OnDoneStream := @sink.OnDone;
    uz.UnZipAllFiles;
    if sink.Get('content.xml') = nil then raise Exception.Create('Not an OpenDocument file (no content.xml)');
    doc := ParseXml(sink.Get('content.xml'));
    RegisterStyles(doc.DocumentElement.FindNode('office:automatic-styles'));
    if sink.Get('styles.xml') <> nil then
    begin
      sdoc := ParseXml(sink.Get('styles.xml'));
      RegisterStyles(sdoc.DocumentElement.FindNode('office:styles'));
      RegisterStyles(sdoc.DocumentElement.FindNode('office:automatic-styles'));
    end;
    ss := doc.DocumentElement.FindNode('office:body');
    if ss <> nil then ss := ss.FindNode('office:spreadsheet');
    if ss = nil then raise Exception.Create('Not an OpenDocument spreadsheet');
    { dates counted from 1904: said before any date is read, as they are read into numbers }
    book.Date1904 := False;
    n := ss.FindNode('table:calculation-settings');
    if n <> nil then n := n.FindNode('table:null-date');
    if n <> nil then book.Date1904 := Copy(Attr(n, 'table:date-value'), 1, 4) = '1904';
    book.Activate;
    if GValCells = nil then GValCells := TStringList.Create;
    ReadValidationDefs(ss);
    n := ss.FirstChild;
    while n <> nil do
    begin
      if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'table:table') then
      begin
        { the values of another file's cells are a table of their own, which is not a sheet }
        if (n.FindNode('table:table-source') <> nil) and (Attr(n.FindNode('table:table-source'), 'table:mode') = 'copy-results-only') then
          caches.Add(n)
        else
        begin
          tables.Add(n);
          names.Add(Attr(n, 'table:name'));
        end;
      end;
      n := n.NextSibling;
    end;
    if tables.Count = 0 then raise Exception.Create('The file has no sheet');
    { an empty workbook of the sheets of the file first (formulas may name any sheet), then the cells }
    book.BaseFile := ExpandFileName(fileName);
    while book.Count > 1 do book.Delete(book[book.Count - 1]);
    book[0].Clear;
    book[0].Layout.Clear;
    book.Styles.Clear;
    book.AnyName := True;
    for i := 0 to tables.Count - 1 do
    begin
      name := names[i];
      if i = 0 then
      begin
        if not book.Rename(book[0], name) then book.Rename(book[0], 'Sheet1');
        continue;
      end;
      sh := book.Add(name);
      if sh = nil then sh := book.Add('');
    end;
    book.AnyName := False;
    { names defined by a LAMBDA are called like functions: the cells' formulas have to know them }
    n := ss.FindNode('table:named-expressions');
    if n <> nil then NoteLambdaNames(n);
    for i := 0 to tables.Count - 1 do
    begin
      row := 0;
      col := 0;
      book[i].Layout.Clear;
      GValCells.Clear;
      GColStyle := nil;
      ReadColumns(book[i], TDOMNode(tables[i]), col);
      GArrays := nil;
      ReadRows(book[i], TDOMNode(tables[i]), row);
      PutArrays;
      FlushValidations(book[i]);
      ReadTableSettings(book[i], TDOMNode(tables[i]));
      ReadSheetLooks(book[i], TDOMNode(tables[i]));
      j := Ctx.Nodes.IndexOf('table|' + Attr(TDOMNode(tables[i]), 'table:style-name'));
      if (j >= 0) and (sdoc <> nil) then
        ReadPageOf(book[i], sdoc.DocumentElement, Attr(TDOMNode(Ctx.Nodes.Objects[j]), 'style:master-page-name'));
    end;
    for i := 0 to tables.Count - 1 do
      ReadNames(book, book[i], TDOMNode(tables[i]).FindNode('table:named-expressions'));
    for i := 0 to tables.Count - 1 do begin
        ReadConds(book[i], TDOMNode(tables[i]));
        ReadOdsSparks(book, book[i], TDOMNode(tables[i]));
        ReadHelperRuns(book[i], Attr(TDOMNode(tables[i]), 'mk:helpers'));
        ReadValidationsJson(book[i], Attr(TDOMNode(tables[i]), 'mk:validations'));
      end;
    for i := 0 to caches.Count - 1 do ReadCache(book, TDOMNode(caches[i]));
    ReadDatabaseRanges(book, ss);
    ReadPivotTables(book, ss);
    for i := 0 to tables.Count - 1 do ReadCharts(book, book[i], TDOMNode(tables[i]), sink);
    ReadNames(book, nil, ss.FindNode('table:named-expressions'));
    if sink.Get('settings.xml') <> nil then
    begin
      setdoc := ParseXml(sink.Get('settings.xml'));
      ReadFreezeIn(book, setdoc.DocumentElement);
    end;
  finally
    setdoc.Free;
    FreeAndNil(Ctx);
    sdoc.Free;
    doc.Free;
    names.Free;
    tables.Free;
    caches.Free;
    uz.Free;
    sink.Free;
  end;
end;

end.
