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

{ Excel workbooks (.xlsx): sheets, values, formulas, number formats, fonts, colours, borders,
  alignment, column widths, row heights, merged cells and frozen panes, read and written.
  Needs FormulaDialect = fdOpen (the formulas are translated to and from Excel's spelling). }
unit uXlsx;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook;

procedure SaveXlsx(book: TWorkbook; const fileName: string);
{ leftOut, when given, gets what the file holds and this program does not keep, one "what=how many" line each.  A
  password-protected file raises uOfficeCrypt's EPasswordNeeded when no password is given, EWrongPassword when it is
  not the one }
procedure LoadXlsx(book: TWorkbook; const fileName: string; leftOut: TStrings = nil; const password: string = '');

{ OpenFormula text (without the =) to Excel's: ; becomes , and Sheet.A1 becomes Sheet!A1 }
function OpenToExcelFormula(const f: string): string;
function ExcelToOpenFormula(const f: string): string;
{ a place named with "Sheet!" in it, with the sheet as a number (which a rename does not upset), and back: '' when the
  sheet is gone.  Links within the workbook are held this way }
function SheetsToNumbers(book: TWorkbook; const s: string): string;
function NumbersToSheets(book: TWorkbook; const s: string): string;

implementation

uses uSlicer, uPictures, uTable, uPageSetup, uArray, uSafeFile, DOM, XMLRead, XMLWrite, Zipper, zstream, Math, uLimits, uFormula, uStyles, uNumFmt, uDates, uChart, uCondFmt, uValidate, uEditOps, StrUtils, contnrs, uPivot, uFilter, uCellFmt, uExternal, uOfficeCrypt, uControls, md5;

type
  TRelList = array of TKeptRel;

const
  NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  NsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  RelComments = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
  RelVml = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
  RelTable = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
  TableType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
  RelPivot = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable';
  RelPivotCache = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition';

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
      #13: Result := Result + '&#13;';
      #9: Result := Result + '&#9;';
    else
      Result := Result + s[i];
    end;
end;

procedure PutString(m: TStream; const s: string);
begin
  if s <> '' then m.WriteBuffer(s[1], Length(s));
end;

function Num(d: Double): string;
begin
  Result := NumToRaw(d);
end;

function PtStr(d: Double): string;
begin
  Result := FormatFloat('0.###', d, DefaultFormatSettings);
end;

{ ---- page setup: printOptions, pageMargins, pageSetup, headerFooter ---- }

function PageXml(const p: TPageSetup): string;
var
  opts: string;

  function Flag(b: Boolean; const attr: string): string;
  begin
    if b then Result := ' ' + attr + '="1"' else Result := '';
  end;

begin
  Result := '';
  if not p.Present then exit;
  opts := Flag(p.CentreH, 'horizontalCentered') + Flag(p.CentreV, 'verticalCentered') + Flag(p.Gridlines, 'gridLines') + Flag(p.Headings, 'headings');
  if opts <> '' then Result := '<printOptions' + opts + '/>';
  Result := Result + '<pageMargins left="' + Num(p.Left) + '" right="' + Num(p.Right) + '" top="' + Num(p.Top) +
    '" bottom="' + Num(p.Bottom) + '" header="' + Num(p.HeadAt) + '" footer="' + Num(p.FootAt) + '"/>';
  Result := Result + '<pageSetup';
  if p.Paper > 0 then Result := Result + ' paperSize="' + IntToStr(p.Paper) + '"';
  if p.Scale <> 100 then Result := Result + ' scale="' + IntToStr(p.Scale) + '"';
  if p.FitWide <> 1 then Result := Result + ' fitToWidth="' + IntToStr(p.FitWide) + '"';
  if p.FitTall <> 1 then Result := Result + ' fitToHeight="' + IntToStr(p.FitTall) + '"';
  if p.Landscape then Result := Result + ' orientation="landscape"' else Result := Result + ' orientation="portrait"';
  Result := Result + p.MoreAttrs + '/>';
  if (p.Header <> '') or (p.Footer <> '') or (p.MoreHeaders <> '') then
  begin
    Result := Result + '<headerFooter' + p.HeaderAttrs + '>';
    if p.Header <> '' then Result := Result + '<oddHeader>' + XmlEsc(p.Header) + '</oddHeader>';
    if p.Footer <> '' then Result := Result + '<oddFooter>' + XmlEsc(p.Footer) + '</oddFooter>';
    Result := Result + p.MoreHeaders + '</headerFooter>';
  end;
end;

{ ------------------------------------------------------------------ formula spelling }

function IdentChar(c: Char): Boolean;
begin
  Result := c in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.'];
end;

const
  { what lies between the corner of an Excel window and its first cell, in twentieths of a point }
  SplitHeadW = 390;
  SplitHeadH = 300;
  NewerFunctions = ' FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT ANCHORARRAY LAMBDA ISOMITTED MAP REDUCE SCAN BYROW BYCOL MAKEARRAY LET TEXTSPLIT EXPAND WRAPROWS WRAPCOLS VALUETOTEXT ARRAYTOTEXT ENCODEURL MODE.MULT CEILING.PRECISE FLOOR.PRECISE ISO.CEILING SHEET SHEETS XMATCH TEXTBEFORE TEXTAFTER UNICODE UNICHAR COVARIANCE.P COVARIANCE.S FORECAST.LINEAR XLOOKUP IFS SWITCH IFNA MAXIFS MINIFS TEXTJOIN CONCAT DAYS ISOWEEKNUM STDEV.S STDEV.P VAR.S VAR.P ' +
    'PERCENTILE.INC QUARTILE.INC RANK.EQ RANK.AVG CEILING.MATH FLOOR.MATH AGGREGATE PERCENTILE.EXC QUARTILE.EXC MODE.SNGL ' +
    'NETWORKDAYS.INTL WORKDAY.INTL NORM.DIST NORM.S.DIST NORM.INV NORM.S.INV CONFIDENCE.NORM PHI GAUSS SKEW.P BASE DECIMAL ARABIC ' +
    'BITAND BITOR BITXOR BITLSHIFT BITRSHIFT NUMBERVALUE ' +
    'SORTBY UNIQUE SEQUENCE VSTACK HSTACK TAKE DROP CHOOSECOLS CHOOSEROWS TOCOL TOROW MUNIT ' +
    'BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT ' +
    'CHISQ.TEST COMBINA CONFIDENCE.T COT COTH CSC CSCH ERF.PRECISE ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV ' +
    'F.INV.RT F.TEST FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST ISFORMULA LOGNORM.DIST ' +
    'LOGNORM.INV NEGBINOM.DIST PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PDURATION POISSON.DIST RRI SEC SECH ' +
    'IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST WEIBULL.DIST Z.TEST ACOT ACOTH ';

{ Between the two spellings the separators and the sheet marks change; strings and quoted sheet names are left alone. }
function Translate(const f: string; toExcel: Boolean): string;
var
  i, j, n, depth: Integer;
  c: Char;
  name: string;
begin
  Result := '';
  n := Length(f);
  i := 1;
  while i <= n do
  begin
    c := f[i];
    if c = '"' then
    begin
      j := i + 1;
      while j <= n do
      begin
        if f[j] = '"' then
          if (j < n) and (f[j + 1] = '"') then Inc(j) else break;
        Inc(j);
      end;
      Result := Result + Copy(f, i, j - i + 1);
      i := j + 1;
      continue;
    end;
    if c = '''' then
    begin
      j := i + 1;
      while j <= n do
      begin
        if f[j] = '''' then
          if (j < n) and (f[j + 1] = '''') then Inc(j) else break;
        Inc(j);
      end;
      Result := Result + Copy(f, i, j - i + 1);
      i := j + 1;
      { the mark after a quoted sheet name }
      if (i <= n) and ((f[i] = '.') or (f[i] = '!')) and (n > i) and (f[i + 1] <> '.') then
      begin
        if toExcel then Result := Result + '!' else Result := Result + '.';
        Inc(i);
      end;
      continue;
    end;
    { Table1[[#This Row],[Amount]]: column names are left alone, the separators between the parts change }
    if (c = '[') and (i > 1) and (f[i - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '\', #128..#255]) then
    begin
      j := BracketEnd(f, i);
      if j > 0 then
      begin
        depth := 0;
        while i < j do
        begin
          c := f[i];
          if c = '''' then begin Result := Result + Copy(f, i, 2); Inc(i, 2); continue; end;
          if c = '[' then Inc(depth) else if c = ']' then Dec(depth);
          if (depth = 1) and toExcel and (c = ';') then c := ',';
          if (depth = 1) and (not toExcel) and (c = ',') then c := ';';
          Result := Result + c;
          Inc(i);
        end;
        continue;
      end;
    end;
    { an array written out keeps its , and ; (they are the same in both) }
    if c = '{' then
    begin
      j := i + 1;
      while (j <= n) and (f[j] <> '}') do
      begin
        if f[j] = '"' then
        begin
          Inc(j);
          while (j <= n) and (f[j] <> '"') do Inc(j);
        end;
        Inc(j);
      end;
      Result := Result + Copy(f, i, j - i + 1);
      i := j + 1;
      continue;
    end;
    { an error written in a formula is left as it is: its ! names no sheet }
    if c = '#' then
    begin
      for name in ErrorNames do
        if SameText(Copy(f, i, Length(name)), name) then break;
      if SameText(Copy(f, i, Length(name)), name) then
      begin
        Result := Result + name;
        Inc(i, Length(name));
        continue;
      end;
    end;
    if toExcel and (c = ';') then begin Result := Result + ','; Inc(i); continue; end;
    if (not toExcel) and (c = ',') then begin Result := Result + ';'; Inc(i); continue; end;
    if c in ['A'..'Z', 'a'..'z', '_', '$'] then
    begin
      { a function, whose name may have a dot; one Excel added later is marked in the file }
      j := i;
      while (j <= n) and (f[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']) do Inc(j);
      if (j <= n) and (f[j] = '(') and (j > i) and (FindOFFunc(UpperCase(Copy(f, i, j - i))) >= 0) then
      begin
        name := Copy(f, i, j - i);
        if toExcel and (Pos(' ' + UpperCase(name) + ' ', NewerFunctions) > 0) then name := '_xlfn.' + name;
        if toExcel and ((UpperCase(name) = 'SORT') or (UpperCase(name) = 'FILTER')) then name := '_xlfn._xlws.' + name;
        Result := Result + name;
        i := j;
        continue;
      end;
      { a word: a sheet name when a . (or !) follows and no second dot }
      j := i;
      if f[j] = '$' then Inc(j);
      while (j <= n) and (f[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) do Inc(j);
      name := Copy(f, i, j - i);
      if (j < n) and (f[j + 1] <> '.') and (((f[j] = '.') and toExcel) or ((f[j] = '!') and not toExcel)) then
      begin
        if toExcel then Result := Result + name + '!' else Result := Result + name + '.';
        i := j + 1;
        continue;
      end;
      Result := Result + name;
      i := j;
      continue;
    end;
    Result := Result + c;
    Inc(i);
  end;
end;

{ puts the mark Excel wants on the names a LET defines, everywhere they are used }
function MarkLetNames(const f: string): string;
var
  names: string;
  i, j, k, depth, arg, start: Integer;
  w: string;
  lambda: Boolean;

  function WordAt(p: Integer; out w_: string): Integer;
  begin
    Result := p;
    while (Result <= Length(f)) and (f[Result] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']) do Inc(Result);
    w_ := Copy(f, p, Result - p);
  end;

  function PastString(p: Integer): Integer;
  var
    q: Char;
  begin
    q := f[p];
    Result := p + 1;
    while (Result <= Length(f)) and (f[Result] <> q) do Inc(Result);
    Inc(Result);
  end;

begin
  names := ' ';
  i := 1;
  while i <= Length(f) do
    if f[i] in ['"', ''''] then i := PastString(i)
    else if f[i] in ['A'..'Z', 'a'..'z', '_'] then
    begin
      j := WordAt(i, w);
      lambda := SameText(w, 'LAMBDA') or SameText(w, '_xlfn.LAMBDA');
      if (lambda or SameText(w, 'LET') or SameText(w, '_xlfn.LET')) and (j <= Length(f)) and (f[j] = '(') then
      begin
        { LET: the 1st, 3rd, 5th ... arguments are names, but not the last; LAMBDA: all but the last }
        depth := 0;
        arg := 0;
        start := j + 1;
        k := j;
        while k <= Length(f) do
        begin
          if f[k] in ['"', ''''] then begin k := PastString(k); continue; end;
          if f[k] in ['(', '{', '['] then Inc(depth)
          else if f[k] in [')', '}', ']'] then Dec(depth);
          if (depth = 1) and (f[k] in [';', ',']) then
          begin
            if lambda or not Odd(arg) then names := names + LowerCase(Trim(Copy(f, start, k - start))) + ' ';
            Inc(arg);
            start := k + 1;
          end;
          if depth = 0 then break;
          Inc(k);
        end;
      end;
      i := j;
    end
    else Inc(i);
  if names = ' ' then exit(f);
  Result := '';
  i := 1;
  while i <= Length(f) do
    if f[i] in ['"', ''''] then
    begin
      j := PastString(i);
      Result := Result + Copy(f, i, j - i);
      i := j;
    end
    else if f[i] in ['A'..'Z', 'a'..'z', '_'] then
    begin
      j := WordAt(i, w);
      { (a parameter that is called is marked too, unless a function has its name) }
      if (Pos(' ' + LowerCase(w) + ' ', names) > 0) and not ((j <= Length(f)) and (f[j] = '!')) and
         not ((j <= Length(f)) and (f[j] = '(') and (FindOFFunc(UpperCase(w)) >= 0)) then
        Result := Result + '_xlpm.';
      Result := Result + w;
      i := j;
    end
    else
    begin
      Result := Result + f[i];
      Inc(i);
    end;
end;

{ A1# is ANCHORARRAY(A1) in a file: f is already in the file's way of writing (Sheet!A1) }
function MarkSpillRefs(const f: string): string;
var
  i, start, n: Integer;
  quoted: Char;
begin
  Result := f;
  quoted := #0;
  i := 1;
  while i <= Length(Result) do
  begin
    if quoted <> #0 then
    begin
      if Result[i] = quoted then quoted := #0;
    end
    else if Result[i] in ['"', ''''] then quoted := Result[i]
    else if (Result[i] = '#') and (i > 1) and (Result[i - 1] in ['0'..'9']) then
    begin
      start := i - 1;
      while (start > 1) and (Result[start - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '$']) do Dec(start);
      if (start > 2) and (Result[start - 1] = '!') then
      begin
        Dec(start, 2);
        if Result[start] = '''' then
        begin
          Dec(start);
          while (start > 1) and (Result[start] <> '''') do Dec(start);
          while (start > 2) and (Result[start - 1] = '''') do
          begin
            Dec(start);
            while (start > 1) and (Result[start - 1] <> '''') do Dec(start);
            Dec(start);
          end;
        end
        else
          while (start > 1) and (Result[start - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', #128..#255]) do Dec(start);
      end;
      n := i - start;
      Result := Copy(Result, 1, start - 1) + '_xlfn.ANCHORARRAY(' + Copy(Result, start, n) + ')' + Copy(Result, i + 1, MaxInt);
      i := start + n + Length('_xlfn.ANCHORARRAY()') - 1;
    end;
    Inc(i);
  end;
end;

function OpenToExcelFormula(const f: string): string;
begin
  Result := Translate(f, True);
  if (Pos('LET(', UpperCase(f)) > 0) or (Pos('LAMBDA(', UpperCase(f)) > 0) then Result := MarkLetNames(Result);
  if Pos('#', Result) > 0 then Result := MarkSpillRefs(Result);
end;

function IsErrorName(const s: string): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to High(ErrorNames) do if s = ErrorNames[i] then exit(True);
end;

{ ---- other workbooks: an Excel formula names them by number, [1]Sheet1!A1 }

var
  LinkFiles: array of string;      { the files of the links of the workbook being read, [1] first }
  LinkRanges: TStringList;         { "2!name" (lower case) = the cells that name stands for in the second link's file }
  LinkMarks: array of record Named, Numbered: string; end;     { while one is written }

{ the parts of a name's cells that have no $ count from the cell that uses the name, as if it were written in A1 }
function MoveRelative(const ref: string; down, along: Integer): string;
var
  i, j, k, col, row: Integer;
  fixedCol, fixedRow: Boolean;
begin
  k := Length(ref);
  while (k > 0) and (ref[k] <> '!') do Dec(k);
  Result := Copy(ref, 1, k);
  i := k + 1;
  while i <= Length(ref) do
  begin
    j := i;
    fixedCol := ref[j] = '$';
    if fixedCol then Inc(j);
    col := 0;
    while (j <= Length(ref)) and (ref[j] in ['A'..'Z']) do begin col := col * 26 + Ord(ref[j]) - 64; Inc(j); end;
    fixedRow := (j <= Length(ref)) and (ref[j] = '$');
    if fixedRow then Inc(j);
    row := 0;
    while (j <= Length(ref)) and (ref[j] in ['0'..'9']) do begin row := row * 10 + Ord(ref[j]) - 48; Inc(j); end;
    if (col = 0) or (row = 0) then
    begin
      Result := Result + ref[i];
      Inc(i);
      continue;
    end;
    if fixedCol then Result := Result + '$' else Inc(col, along);
    Result := Result + ColName(col);
    if fixedRow then Result := Result + '$' else Inc(row, down);
    Result := Result + IntToStr(row);
    i := j;
  end;
end;

{ [1]Sheet!A1 and '[1]A sheet'!A1 with the file's name for its number }
function NameLinks(const f: string; row, col: Integer): string;
var
  i, j, k, n, num: Integer;
  quoted: Boolean;
  sheet: string;
begin
  if (Length(LinkFiles) = 0) or (Pos('[', f) = 0) then exit(f);
  Result := '';
  n := Length(f);
  i := 1;
  while i <= n do
  begin
    if f[i] = '"' then
    begin
      j := i + 1;
      while (j <= n) and (f[j] <> '"') do Inc(j);
      Result := Result + Copy(f, i, j - i + 1);
      i := j + 1;
      continue;
    end;
    quoted := (f[i] = '''') and (i < n) and (f[i + 1] = '[');
    if quoted or (f[i] = '[') then
    begin
      j := i + Ord(quoted) + 1;
      num := 0;
      while (j <= n) and (f[j] in ['0'..'9']) do begin num := num * 10 + Ord(f[j]) - 48; Inc(j); end;
      if (j <= n) and (f[j] = ']') and (num >= 1) and (num <= Length(LinkFiles)) then
      begin
        { the sheet: to the ! (quotes inside a quoted name are doubled and stay so) }
        k := j + 1;
        while (k <= n) and (f[k] <> '!') do Inc(k);
        sheet := Copy(f, j + 1, k - j - 1);
        if quoted and (sheet <> '') and (sheet[Length(sheet)] = '''') then SetLength(sheet, Length(sheet) - 1);
        { [2]!Name: a name of the other workbook, which stands for cells there }
        if (k <= n) and (sheet = '') and not quoted and (LinkRanges <> nil) then
        begin
          j := k + 1;
          while (j <= n) and ((f[j] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '\']) or (f[j] >= #128)) do Inc(j);
          sheet := LinkRanges.Values[IntToStr(num) + '!' + LowerCase(Copy(f, k + 1, j - k - 1))];
          if sheet <> '' then
          begin
            Result := Result + MoveRelative(sheet, row - 1, col - 1);
            i := j;
            continue;
          end;
        end
        else if (k <= n) and (sheet <> '') then
        begin
          if not quoted then sheet := StringReplace(sheet, '''', '''''', [rfReplaceAll]);
          Result := Result + '''[' + StringReplace(LinkFiles[num - 1], '''', '''''', [rfReplaceAll]) + ']' + sheet + '''!';
          i := k + 1;
          continue;
        end;
      end;
    end;
    Result := Result + f[i];
    Inc(i);
  end;
end;

{ and back again, as a formula is written }
function NumberLinks(const f: string): string;
var
  i: Integer;
begin
  Result := f;
  if Pos('[', f) = 0 then exit;
  for i := 0 to High(LinkMarks) do
    Result := StringReplace(Result, LinkMarks[i].Named, LinkMarks[i].Numbered, [rfReplaceAll, rfIgnoreCase]);
end;

{ the file as a link part names it: a neighbour by its name alone }
function LinkTarget(const path, fileName, savedAs: string): string;
begin
  if (path = '') or SameText(ExtractFilePath(path), ExtractFilePath(ExpandFileName(savedAs))) then Result := fileName
  else Result := 'file://' + path;
  Result := StringReplace(Result, '%', '%25', [rfReplaceAll]);
  Result := StringReplace(Result, ' ', '%20', [rfReplaceAll]);
  Result := StringReplace(Result, '#', '%23', [rfReplaceAll]);
end;

function LinkPath(target: string): string;
var
  i: Integer;
begin
  if Copy(target, 1, 8) = 'file:///' then Delete(target, 1, 7);
  Result := '';
  i := 1;
  while i <= Length(target) do
    if (target[i] = '%') and (i + 2 <= Length(target)) and (StrToIntDef('$' + Copy(target, i + 1, 2), -1) >= 0) then
    begin
      Result := Result + Chr(StrToInt('$' + Copy(target, i + 1, 2)));
      Inc(i, 3);
    end
    else
    begin
      Result := Result + target[i];
      Inc(i);
    end;
  Result := StringReplace(Result, '\', '/', [rfReplaceAll]);
end;

function ExcelToOpenFormula(const f: string): string;
begin
  { the names of LET are marked in a file }
  Result := Translate(StringReplace(f, '_xlpm.', '', [rfReplaceAll]), False);
end;

{ ------------------------------------------------------------------ cell addresses }

function ColLetters(c: Integer): string;
begin
  Result := '';
  while c > 0 do
  begin
    Result := Chr(65 + (c - 1) mod 26) + Result;
    c := (c - 1) div 26;
  end;
end;

function ParseRef(const s: string; out r, c: Integer): Boolean;
var
  i: Integer;
begin
  r := 0; c := 0;
  i := 1;
  while (i <= Length(s)) and (UpCase(s[i]) in ['A'..'Z']) do
  begin
    c := c * 26 + Ord(UpCase(s[i])) - 64;
    Inc(i);
  end;
  r := StrToIntDef(Copy(s, i, 9), 0);
  Result := (c > 0) and (r > 0);
end;

{ ------------------------------------------------------------------ writing }

type
  TBook = class
    Fonts, Fills, Borders: TStringList;
  end;

function ArgbColor(c: Integer): string;
begin
  Result := 'FF' + UpperCase(IntToHex(c and $FFFFFF, 6));
end;

function FontXml(const s: TCellStyle): string;
var
  more: string;
  a, b: Integer;
begin
  more := s.XlFont;
  { a double or accounting underline stands for the plain one while the cell is underlined at all }
  a := Pos('<u ', more);
  if (a > 0) and not s.Underline then
  begin
    b := Pos('/>', Copy(more, a, MaxInt));
    Delete(more, a, b + 1);
  end;
  Result := '<font>';
  if s.Bold then Result := Result + '<b/>';
  if s.Italic then Result := Result + '<i/>';
  if s.Strike then Result := Result + '<strike/>';
  if s.Underline and (Pos('<u ', more) = 0) then Result := Result + '<u/>';
  if s.FontSize > 0 then Result := Result + '<sz val="' + PtStr(s.FontSize) + '"/>' else Result := Result + '<sz val="11"/>';
  if s.FontColor >= 0 then Result := Result + '<color rgb="' + ArgbColor(s.FontColor) + '"/>';
  if s.FontName <> '' then Result := Result + '<name val="' + XmlEsc(s.FontName) + '"/>' else Result := Result + '<name val="Calibri"/>';
  Result := Result + more + '</font>';
end;

function BorderSideXml(const tag: string; const b: TBorder): string;
var
  st: string;
begin
  if b.Kind = bkNone then exit('<' + tag + '/>');
  case b.Kind of
    bkHair: st := 'hair';
    bkThin: st := 'thin';
    bkMedium: st := 'medium';
    bkThick: st := 'thick';
    bkDashed: st := 'dashed';
    bkDotted: st := 'dotted';
    bkDouble: st := 'double';
  end;
  Result := '<' + tag + ' style="' + st + '">';
  if b.Color >= 0 then Result := Result + '<color rgb="' + ArgbColor(b.Color) + '"/>' else Result := Result + '<color auto="1"/>';
  Result := Result + '</' + tag + '>';
end;

function BorderXml(const s: TCellStyle): string;
var
  attrs, diag: string;
  p: Integer;
begin
  attrs := '';
  diag := '<diagonal/>';
  p := Pos('<', s.XlDiag);
  if p > 0 then
  begin
    attrs := Copy(s.XlDiag, 1, p - 1);
    diag := Copy(s.XlDiag, p, MaxInt);
  end;
  Result := '<border' + attrs + '>' + BorderSideXml('left', s.Borders[0]) + BorderSideXml('right', s.Borders[1]) +
    BorderSideXml('top', s.Borders[2]) + BorderSideXml('bottom', s.Borders[3]) + diag + '</border>';
end;

type
  { the shared texts in the order met, found again by hash: looking through the list takes minutes for a large book }
  TTextTable = class(TStringList)
  public
    Places: TFPDataHashTable;          { text -> its number + 1 }
    constructor Create;
    destructor Destroy; override;
  end;

constructor TTextTable.Create;
begin
  inherited Create;
  Places := TFPDataHashTable.Create;
end;

destructor TTextTable.Destroy;
begin
  Places.Free;
  inherited Destroy;
end;

function Intern(l: TStringList; const x: string): Integer;
begin
  if l is TTextTable then
  begin
    Result := Integer(PtrUInt(TTextTable(l).Places.Items[x])) - 1;
    if Result >= 0 then exit;
    Result := l.Add(x);
    TTextTable(l).Places.Add(x, Pointer(PtrUInt(Result + 1)));
    exit;
  end;
  Result := l.IndexOf(x);
  if Result < 0 then Result := l.Add(x);
end;

function BuiltinFormatId(const code: string): Integer;
begin
  Result := -1;
  if (code = '') or SameText(code, 'General') then Result := 0
  else if code = '0' then Result := 1
  else if code = '0.00' then Result := 2
  else if code = '#,##0' then Result := 3
  else if code = '#,##0.00' then Result := 4
  else if code = '0%' then Result := 9
  else if code = '0.00%' then Result := 10
  else if code = '0.00E+00' then Result := 11
  else if code = '@' then Result := 49;
end;

function StylesXml(styles: TStyleTable; dxfs: TStringList): string;
var
  fonts, fills, borders, codes: TStringList;
  i, id, fi, fl, bi: Integer;
  s: TCellStyle;
  pr, xfs, al, fillx, more: string;
begin
  fonts := TStringList.Create;
  fills := TStringList.Create;
  borders := TStringList.Create;
  codes := TStringList.Create;
  try
    fonts.Add(FontXml(DefaultCellStyle));
    fills.Add('<fill><patternFill patternType="none"/></fill>');
    fills.Add('<fill><patternFill patternType="gray125"/></fill>');
    borders.Add(BorderXml(DefaultCellStyle));
    xfs := '';
    for i := 0 to styles.Count - 1 do
    begin
      s := styles.Get(i);
      fi := Intern(fonts, FontXml(s));
      if s.BackColor >= 0 then
        fl := Intern(fills, '<fill><patternFill patternType="solid"><fgColor rgb="' + ArgbColor(s.BackColor) + '"/><bgColor indexed="64"/></patternFill></fill>')
      else if s.XlFill <> '' then
        fl := Intern(fills, '<fill>' + s.XlFill + '</fill>')
      else
        fl := 0;
      bi := Intern(borders, BorderXml(s));
      id := BuiltinFormatId(s.NumFmt);
      if id < 0 then
      begin
        id := codes.IndexOf(s.NumFmt);
        if id < 0 then id := codes.Add(s.NumFmt);
        id := 164 + id;
      end;
      al := '';
      case s.HAlign of
        haLeft: al := al + ' horizontal="left"';
        haCenter: al := al + ' horizontal="center"';
        haRight: al := al + ' horizontal="right"';
        haJustify: al := al + ' horizontal="justify"';
      end;
      case s.VAlign of
        vaMiddle: al := al + ' vertical="center"';
        vaTop: al := al + ' vertical="top"';
      end;
      if s.Wrap then al := al + ' wrapText="1"';
      if s.Indent > 0 then al := al + ' indent="' + IntToStr(s.Indent) + '"';
      { the carried attributes; an alignment of the file's own gives way to one chosen here }
      for more in s.XlAlign.Split([#10]) do
        if (more <> '') and not ((s.HAlign <> haGeneral) and (Pos('horizontal=', more) = 1)) and
           not ((s.VAlign <> vaBottom) and (Pos('vertical=', more) = 1)) then al := al + ' ' + more;
      xfs := xfs + '<xf numFmtId="' + IntToStr(id) + '" fontId="' + IntToStr(fi) + '" fillId="' + IntToStr(fl) + '" borderId="' + IntToStr(bi) +
        '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"';
      if al <> '' then al := '<alignment' + al + '/>';
      pr := '';
      if s.Unlocked then pr := pr + ' locked="0"';
      if s.HideFormula then pr := pr + ' hidden="1"';
      if pr <> '' then al := al + '<protection' + pr + '/>';
      if Pos('<alignment', al) > 0 then xfs := xfs + ' applyAlignment="1"';
      if pr <> '' then xfs := xfs + ' applyProtection="1"';
      if al <> '' then xfs := xfs + '>' + al + '</xf>' else xfs := xfs + '/>';
    end;
    Result := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<styleSheet xmlns="' + NsMain + '">';
    if codes.Count > 0 then
    begin
      Result := Result + '<numFmts count="' + IntToStr(codes.Count) + '">';
      for i := 0 to codes.Count - 1 do
        Result := Result + '<numFmt numFmtId="' + IntToStr(164 + i) + '" formatCode="' + XmlEsc(codes[i]) + '"/>';
      Result := Result + '</numFmts>';
    end;
    Result := Result + '<fonts count="' + IntToStr(fonts.Count) + '">';
    for i := 0 to fonts.Count - 1 do Result := Result + fonts[i];
    Result := Result + '</fonts><fills count="' + IntToStr(fills.Count) + '">';
    for i := 0 to fills.Count - 1 do Result := Result + fills[i];
    Result := Result + '</fills><borders count="' + IntToStr(borders.Count) + '">';
    for i := 0 to borders.Count - 1 do Result := Result + borders[i];
    Result := Result + '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + IntToStr(styles.Count) + '">' + xfs + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>';
    if dxfs.Count > 0 then
    begin
      Result := Result + '<dxfs count="' + IntToStr(dxfs.Count) + '">';
      for i := 0 to dxfs.Count - 1 do Result := Result + dxfs[i];
      Result := Result + '</dxfs>';
    end;
    Result := Result + '</styleSheet>'#10;
    fillx := '';
  finally
    codes.Free;
    borders.Free;
    fills.Free;
    fonts.Free;
  end;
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

type
  TCondList = array of TCondRule;

function CondXml(sh: TSheet; dxfs: TStringList): string; forward;
function CondExtXml(sh: TSheet): string; forward;
function RangeRef(r1, c1, r2, c2: Integer): string; forward;
function WithAttr(const xml, tag, attr, value: string): string; forward;
function WithoutFormats(const xml: string): string; forward;
function ValidationsXml(sh: TSheet): string; forward;
function DefinedNamesXml(book: TWorkbook): string; forward;
function AutoFilterXml(sh: TSheet): string; forward;
function CommentsXml(sh: TSheet): string; forward;
function LinksXml(book: TWorkbook; sh: TSheet; var rels: string): string; forward;
function TableXml(book: TWorkbook; sh: TSheet; const d: TTableDef; id: Integer): string; forward;
function SparkXml(book: TWorkbook; sh: TSheet): string; forward;
procedure ReadSparks(book: TWorkbook; sh: TSheet; doc: TXMLDocument); forward;
function TablePartsXml(lay: TSheetLayout): string; forward;
function FilterColumnXml(colId: Integer; const value: string): string; forward;
function ReadFilterColumn(node: TDOMNode; out value: string): Boolean; forward;
function HasPictures(sh: TSheet): Boolean; forward;
function PicturesXml(sh: TSheet; next: Integer; var rels: string; var files: TRelList; var mediaCount: Integer;
  exts, seen: TStringList): string; forward;
function MediaType(const ext: string): string; forward;
function PivotWritable(book: TWorkbook; const def: TPivotDef): Boolean; forward;
type
  TSlicerOut = record
    { for each sheet: the parts of its relations, of its list of extensions and of its drawing }
    Rels, Ext, Anchors: array of string;
    Parts: array of record Name, Text: string; end;
    Types, BookRels, BookExt, Names: string;
  end;

procedure SlicerFields(book: TWorkbook; sheet: TSheet; const pivot: string; fields: TStrings); forward;
function SlicerParts(book: TWorkbook; pivotIds: TStrings): TSlicerOut; forward;
function HasSlicers(book: TWorkbook; sh: TSheet): Boolean; forward;
procedure PivotXml(book: TWorkbook; const def: TPivotDef; cacheId: Integer; sliced: TStrings; extId: Integer; out cacheXml, tableXml: string); forward;
function NotesVml(sh: TSheet; drawing: Integer): string; forward;
function SharedMedia(const data: RawByteString; const ext: string; var files: TRelList; var mediaCount: Integer;
  exts, seen: TStringList): string; forward;
function ControlCount(sh: TSheet): Integer; forward;
function HasOldDrawing(sh: TSheet): Boolean; forward;
function OldDrawingNumber(book: TWorkbook; i: Integer): Integer; forward;
function ControlsXml(sh: TSheet; block: Integer): string; forward;
procedure WriteControls(sh: TSheet; block: Integer; var parts, mediaCount: Integer; exts, seen: TStringList;
  var files: TRelList; var srels, vrels, vml, anchors, types: string); forward;

function ScenariosXml(lay: TSheetLayout): string;
var
  s: TScenario;
  c: TScenarioCell;
  cells: string;
begin
  Result := '';
  for s in lay.ScenarioList do
  begin
    cells := '';
    for c in s.Cells do
      cells := cells + '<inputCells r="' + ColLetters(c.C) + IntToStr(c.R) + '" val="' + XmlEsc(c.Value) + '"/>';
    if cells = '' then continue;                { one whose cells were all deleted }
    Result := Result + '<scenario name="' + XmlEsc(s.Name) + '" count="' + IntToStr(Length(s.Cells)) + '"';
    if s.Comment <> '' then Result := Result + ' comment="' + XmlEsc(s.Comment) + '"';
    Result := Result + '>' + cells + '</scenario>';
  end;
  if Result <> '' then Result := '<scenarios current="0" show="0">' + Result + '</scenarios>';
end;

{ a break is written as the last line of the page before it }
function BreaksXml(const tag: string; const list: TIntArray; far: Integer): string;
var
  i: Integer;
begin
  if Length(list) = 0 then exit('');
  Result := '<' + tag + ' count="' + IntToStr(Length(list)) + '" manualBreakCount="' + IntToStr(Length(list)) + '">';
  for i := 0 to High(list) do
    Result := Result + '<brk id="' + IntToStr(list[i] - 1) + '" max="' + IntToStr(far) + '" man="1"/>';
  Result := Result + '</' + tag + '>';
end;

{ the height of a row (width of a column) in points as Excel shows it: where nothing says, its own sizes and not the
  stand-ins the engine or the window start with }
function ExcelSize(sh: TSheet; isRow: Boolean; i: Integer): Double;
begin
  if isRow then
  begin
    Result := sh.Layout.RowHeight(i);
    if not sh.Layout.RowHeightIsSet(i) and (Abs(Result - 12.8) < 0.01) then Result := 15;
  end
  else
  begin
    Result := sh.Layout.ColWidth(i);
    if not sh.Layout.ColWidthIsSet(i) and (Abs(Result - 56) < 0.01) then Result := 48;
  end;
end;

function SheetXml(book: TWorkbook; sh: TSheet; strings, dxfs: TStringList; const sel: string): string;
var
  linkRels, newer, condExt, controls: string;
  cells, extra: TList;
  lay: TSheetLayout;
  i, k, r, lastRow, c, mi: Integer;
  cell: TCell;
  m: TMerge;
  cols, rowsSet: TIntArray;
  lastCol: Integer;
  colsX, props: string;
  keys: TInt64Array;
  body, rowX, cx, ref, t, v, f, sattr: string;
  seen: TStringList;
  richAt: TStringList;            { cell reference -> its place in rich }
  rich: TRichTextArray;
  d, w: Double;
  val: TValue;
  idx: Word;
  rowsOfCells: TStringList;
  rowsOut: TStringStream;        { the rows: one string grown row by row takes minutes for a large sheet }

  { the line that sums a group whose lines are all hidden }
  function Folded(isRow: Boolean; i: Integer): Boolean;
  var
    j: Integer;
    above: Boolean;
  begin
    if isRow then above := lay.SummaryAbove else above := lay.SummaryLeft;
    if above then j := i + 1 else j := i - 1;
    if (j < 1) or (lay.GroupLevel(isRow, j) <= lay.GroupLevel(isRow, i)) then exit(False);
    if isRow then Result := lay.RowHidden(j) else Result := lay.ColHidden(j);
  end;

  function RowAttr(rr: Integer): string;
  begin
    Result := '';
    if lay.RowHeightIsSet(rr) then Result := ' ht="' + PtStr(lay.RowHeight(rr)) + '" customHeight="1"';
    if lay.RowHidden(rr) then Result := Result + ' hidden="1"';
    if lay.GroupLevel(True, rr) > 0 then Result := Result + ' outlineLevel="' + IntToStr(lay.GroupLevel(True, rr)) + '"';
    if Folded(True, rr) then Result := Result + ' collapsed="1"';
    if lay.LineStyle(True, rr) <> 0 then Result := Result + ' s="' + IntToStr(lay.LineStyle(True, rr)) + '" customFormat="1"';
  end;

  function ColAttr(cc: Integer): string;
  begin
    Result := '';
    if not (lay.ColWidthIsSet(cc) or lay.ColHidden(cc) or (lay.LineStyle(False, cc) <> 0) or (lay.GroupLevel(False, cc) > 0) or
      Folded(False, cc)) then exit;
    Result := ' width="' + PtStr((lay.ColWidth(cc) / 0.75 - 5) / 7) + '"';
    if lay.ColWidthIsSet(cc) then Result := Result + ' customWidth="1"';
    if lay.ColHidden(cc) then Result := Result + ' hidden="1"';
    if lay.LineStyle(False, cc) <> 0 then Result := Result + ' style="' + IntToStr(lay.LineStyle(False, cc)) + '"';
    if lay.GroupLevel(False, cc) > 0 then Result := Result + ' outlineLevel="' + IntToStr(lay.GroupLevel(False, cc)) + '"';
    if Folded(False, cc) then Result := Result + ' collapsed="1"';
  end;

  function CellXml(cl: TCell; rr, cc: Integer): string;
  var
    dtab: TDataTable;
    num_: Double;
    arr: TArrayPlace;
    typed: Double;
  begin
    ref := ColLetters(cc) + IntToStr(rr);
    sattr := '';
    idx := lay.StyleIndex(rr, cc);
    if idx <> 0 then sattr := ' s="' + IntToStr(idx) + '"';
    if cl = nil then exit('<c r="' + ref + '"' + sattr + '/>');
    { a number typed into the totals row of a table: Excel stops unless it is there as a formula }
    k := lay.TableAt(rr, cc);
    if (k >= 0) and lay.Tables[k].Totals and (rr = lay.Tables[k].R2) and (cl.Formula = nil) and IsNumberLiteral(cl.Raw, typed) then
      exit('<c r="' + ref + '"' + sattr + '><f>' + Num(typed) + '</f><v>' + Num(typed) + '</v></c>');
    { the first answer of a data table says what the table is }
    for dtab in sh.Layout.DataList do
      if (dtab.R1 = rr) and (dtab.C1 = cc) and (cl.Formula = nil) then
      begin
        f := '<f t="dataTable" ref="' + ref + ':' + ColLetters(dtab.C2) + IntToStr(dtab.R2) + '" dt2D="' + IntToStr(Ord(dtab.TwoD)) +
          '" dtr="' + IntToStr(Ord(dtab.TwoD or dtab.ByRow)) + '" r1="' + ColLetters(dtab.In1C) + IntToStr(dtab.In1R) + '"';
        if dtab.TwoD then f := f + ' r2="' + ColLetters(dtab.In2C) + IntToStr(dtab.In2R) + '"';
        f := f + '/>';
        if IsNumberLiteral(cl.Raw, num_) then exit('<c r="' + ref + '"' + sattr + '>' + f + '<v>' + Num(num_) + '</v></c>');
        v := cl.Raw;
        if (v <> '') and (v[1] in LabelPrefixes) then Delete(v, 1, 1);
        exit('<c r="' + ref + '"' + sattr + ' t="str">' + f + '<v>' + XmlEsc(v) + '</v></c>');
      end;
    { (and is written back as it was) }
    if (cl.Formula <> nil) and (Copy(cl.Raw, 1, 1) = '=') and IsErrorName(Copy(cl.Raw, 2, MaxInt)) then
      exit('<c r="' + ref + '"' + sattr + ' t="e"><v>' + Copy(cl.Raw, 2, MaxInt) + '</v></c>');
    if cl.Formula <> nil then
    begin
      f := NumberLinks(OpenToExcelFormula(Copy(book.TableFormula(sh, cl, False), 2, MaxInt)));
      val := cl.Val;
      case val.Kind of
        vkNum:
          if val.IsBool then begin t := ' t="b"'; v := '<v>' + IntToStr(Ord(val.Num <> 0)) + '</v>'; end
          else begin t := ''; v := '<v>' + Num(val.Num) + '</v>'; end;
        vkStr: begin t := ' t="str"'; v := '<v>' + XmlEsc(val.Str) + '</v>'; end;
      else
        begin
          t := ' t="e"';
          v := '<v>' + ErrText(val) + '</v>';
          if val.Kind = vkNA then v := '<v>#N/A</v>';
        end;
      end;
      if ArrayOf(cl, arr) then
      begin
        if not ArrayWhole(sh, rr, cc, arr) then
          { a block that is no longer whole: each cell takes its own element }
          exit('<c r="' + ref + '"' + sattr + t + '><f t="array" ref="' + ref + '">' + XmlEsc(NumberLinks(OpenToExcelFormula(
            'INDEX((' + arr.Text + ');' + IntToStr(arr.Row + 1) + ';' + IntToStr(arr.Col + 1) + ')'))) + '</f>' + v + '</c>');
        if (arr.Row > 0) or (arr.Col > 0) then exit('<c r="' + ref + '"' + sattr + t + '>' + v + '</c>');
        f := ref;
        if (arr.Rows > 1) or (arr.Cols > 1) then f := ref + ':' + ColLetters(cc + arr.Cols - 1) + IntToStr(rr + arr.Rows - 1);
        if arr.Spill then
        begin
          { a dynamic array, so that Excel lets it change size too; there is no cached form of #SPILL! }
          if (val.Kind = vkErr) and (val.ErrCode = ecSpill) then v := '<v>#VALUE!</v>';
          sattr := sattr + ' cm="1"';
        end;
        exit('<c r="' + ref + '"' + sattr + t + '><f t="array" ref="' + f + '">' + XmlEsc(NumberLinks(OpenToExcelFormula(arr.Text))) +
          '</f>' + v + '</c>');
      end;
      exit('<c r="' + ref + '"' + sattr + t + '><f>' + XmlEsc(f) + '</f>' + v + '</c>');
    end;
    if IsNumberLiteral(cl.Raw, d) then exit('<c r="' + ref + '"' + sattr + '><v>' + Num(d) + '</v></c>');
    if (cl.Raw <> '') and (cl.Raw[1] in LabelPrefixes) then v := Copy(cl.Raw, 2, MaxInt) else v := cl.Raw;
    { a text the file had in parts goes back with them while it is unchanged (the #1 marks runs among the texts) }
    if richAt <> nil then
    begin
      k := richAt.IndexOf(ref);
      if (k >= 0) and (rich[PtrInt(richAt.Objects[k])].Plain = v) then v := #1 + rich[PtrInt(richAt.Objects[k])].Xml;
    end;
    Result := '<c r="' + ref + '"' + sattr + ' t="s"><v>' + IntToStr(Intern(strings, v)) + '</v></c>';
  end;

begin
  lay := sh.Layout;
  richAt := nil;
  rich := lay.RichList;
  if rich <> nil then
  begin
    richAt := TStringList.Create;
    richAt.Sorted := True;
    richAt.Duplicates := dupIgnore;
    for k := 0 to High(rich) do
      richAt.AddObject(ColLetters(rich[k].Col) + IntToStr(rich[k].Row), TObject(PtrInt(k)));
  end;
  cells := TList.Create;
  seen := TStringList.Create;
  rowsOut := TStringStream.Create('');
  extra := TList.Create;
  rowsOfCells := TStringList.Create;
  try
    sh.EachCell(@CollectAll, cells);
    cells.Sort(@ByRowCol);
    { rows as text: row number -> cells xml }
    body := '';
    lastRow := 0;
    keys := lay.StyledKeys;
    { cells with content or style, row by row: gather all keys }
    for i := 0 to cells.Count - 1 do
      seen.Add(IntToHex((Int64(TCell(cells[i]).Row) shl 16) or TCell(cells[i]).Col, 12));
    for i := 0 to High(keys) do
      seen.Add(IntToHex(keys[i], 12));
    for mi := 0 to lay.MergeCount - 1 do
    begin
      m := lay.Merge(mi);
      seen.Add(IntToHex((Int64(m.R1) shl 16) or m.C1, 12));
    end;
    rowsSet := lay.RowsSet;
    for i := 0 to High(rowsSet) do seen.Add(IntToHex(Int64(rowsSet[i]) shl 16 or 1, 12));
    rowsSet := lay.StyledLines(True);
    for i := 0 to High(rowsSet) do seen.Add(IntToHex(Int64(rowsSet[i]) shl 16 or 1, 12));
    rowsSet := lay.HiddenRows;
    for i := 0 to High(rowsSet) do seen.Add(IntToHex(Int64(rowsSet[i]) shl 16 or 1, 12));
    rowsSet := lay.Grouped(True);
    for i := 0 to High(rowsSet) do
    begin
      seen.Add(IntToHex(Int64(rowsSet[i]) shl 16 or 1, 12));
      { and the lines that sum them }
      if Folded(True, rowsSet[i] + 1) then seen.Add(IntToHex(Int64(rowsSet[i] + 1) shl 16 or 1, 12));
      if (rowsSet[i] > 1) and Folded(True, rowsSet[i] - 1) then seen.Add(IntToHex(Int64(rowsSet[i] - 1) shl 16 or 1, 12));
    end;
    seen.Sort;                     { once, at the end: keeping it sorted while adding takes minutes too }
    lastRow := -1;
    rowX := '';
    for i := 0 to seen.Count - 1 do
    begin
      if (i > 0) and (seen[i] = seen[i - 1]) then continue;
      r := Integer(StrToInt64('$' + seen[i]) shr 16);
      c := Integer(StrToInt64('$' + seen[i]) and $FFFF);
      if r <> lastRow then
      begin
        if lastRow >= 0 then
        begin
          rowsOut.WriteString('<row r="' + IntToStr(lastRow) + '"' + RowAttr(lastRow) + '>' + rowX + '</row>');
        end;
        lastRow := r;
        rowX := '';
      end;
      if (c = 1) and (sh.Find(r, 1) = nil) and not lay.HasOwnStyle(r, 1) then continue;     { a row marker }
      rowX := rowX + CellXml(sh.Find(r, c), r, c);
    end;
    if lastRow >= 0 then
    begin
      rowsOut.WriteString('<row r="' + IntToStr(lastRow) + '"' + RowAttr(lastRow) + '>' + rowX + '</row>');
    end;
    body := rowsOut.DataString;
    Result := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<worksheet xmlns="' + NsMain + '" xmlns:r="' + NsRel + '"';
    controls := '';
    if ControlCount(sh) > 0 then
    begin
      controls := ControlsXml(sh, OldDrawingNumber(book, book.IndexOf(sh)));
      Result := Result + ' xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"' +
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
    end;
    Result := Result + '>';
    props := '';
    if lay.TabColor >= 0 then props := props + '<tabColor rgb="' + ArgbColor(lay.TabColor) + '"/>';
    if lay.SummaryAbove or lay.SummaryLeft then
    begin
      props := props + '<outlinePr';
      if lay.SummaryAbove then props := props + ' summaryBelow="0"';
      if lay.SummaryLeft then props := props + ' summaryRight="0"';
      props := props + '/>';
    end;
    if lay.Page.Present and lay.Page.Fit then props := props + '<pageSetUpPr fitToPage="1"/>';
    if (props <> '') or (lay.CodeName <> '') then
    begin
      Result := Result + '<sheetPr';
      if lay.CodeName <> '' then Result := Result + ' codeName="' + XmlEsc(lay.CodeName) + '"';
      if props <> '' then Result := Result + '>' + props + '</sheetPr>' else Result := Result + '/>';
    end;
    props := '';
    if lay.HideGrid then props := props + ' showGridLines="0"';
    if lay.HideZeros then props := props + ' showZeros="0"';
    if lay.HideHeadings then props := props + ' showRowColHeaders="0"';
    if lay.Zoom > 0 then props := props + ' zoomScale="' + IntToStr(lay.Zoom) + '" zoomScaleNormal="' + IntToStr(lay.Zoom) + '"';
    Result := Result + '<sheetViews><sheetView' + props + ' workbookViewId="0"' + sel + '>';
    if (lay.FreezeRows > 0) or (lay.FreezeCols > 0) then
    begin
      Result := Result + '<pane';
      if lay.FreezeCols > 0 then Result := Result + ' xSplit="' + IntToStr(lay.FreezeCols) + '"';
      if lay.FreezeRows > 0 then Result := Result + ' ySplit="' + IntToStr(lay.FreezeRows) + '"';
      Result := Result + ' topLeftCell="' + ColLetters(lay.FreezeCols + 1) + IntToStr(lay.FreezeRows + 1) + '" state="frozen"/>';
    end
    else if (lay.SplitRows > 0) or (lay.SplitCols > 0) then
    begin
      { Excel says where the dividers are in twentieths of a point from the corner of the window, the headings included }
      Result := Result + '<pane';
      if lay.SplitCols > 0 then
      begin
        w := 0;
        for k := 1 to lay.SplitCols do w := w + ExcelSize(sh, False, k);
        Result := Result + ' xSplit="' + IntToStr(Round(w * 20) + SplitHeadW) + '"';
      end;
      if lay.SplitRows > 0 then
      begin
        w := 0;
        for k := 1 to lay.SplitRows do w := w + ExcelSize(sh, True, k);
        Result := Result + ' ySplit="' + IntToStr(Round(w * 20) + SplitHeadH) + '"';
      end;
      Result := Result + ' topLeftCell="' + ColLetters(lay.SplitCols + 1) + IntToStr(lay.SplitRows + 1) + '"/>';
    end;
    Result := Result + '</sheetView></sheetViews><sheetFormatPr';
    { (48 and 12.8 are the engine's own, 56 and 15 what mkcalc shows when a file says nothing) }
    if (Abs(lay.DefaultColWidth - 48) > 0.01) and (Abs(lay.DefaultColWidth - 56) > 0.01) then
      Result := Result + ' defaultColWidth="' + PtStr((lay.DefaultColWidth / 0.75 - 5) / 7) + '"';
    if (Abs(lay.DefaultRowHeight - 12.8) > 0.01) and (Abs(lay.DefaultRowHeight - 15) > 0.01) then
      Result := Result + ' defaultRowHeight="' + PtStr(lay.DefaultRowHeight) + '" customHeight="1"'
    else Result := Result + ' defaultRowHeight="15"';
    k := 0;
    rowsSet := lay.Grouped(True);
    for i := 0 to High(rowsSet) do k := Max(k, lay.GroupLevel(True, rowsSet[i]));
    if k > 0 then Result := Result + ' outlineLevelRow="' + IntToStr(k) + '"';
    k := 0;
    rowsSet := lay.Grouped(False);
    for i := 0 to High(rowsSet) do k := Max(k, lay.GroupLevel(False, rowsSet[i]));
    if k > 0 then Result := Result + ' outlineLevelCol="' + IntToStr(k) + '"';
    Result := Result + '/>';
    cols := lay.ColsSet;
    lastCol := lay.LastHiddenCol;
    for i := 0 to High(cols) do lastCol := Max(lastCol, cols[i]);
    cols := lay.StyledLines(False);
    for i := 0 to High(cols) do lastCol := Max(lastCol, cols[i]);
    cols := lay.Grouped(False);
    for i := 0 to High(cols) do lastCol := Max(lastCol, Min(MaxCol, cols[i] + 1));
    colsX := '';
    i := 1;
    while i <= lastCol do
    begin
      { neighbouring columns that are alike share an element: a styled sheet can reach the last column }
      v := ColAttr(i);
      c := i;
      while (c < lastCol) and (ColAttr(c + 1) = v) do Inc(c);
      if v <> '' then colsX := colsX + '<col min="' + IntToStr(i) + '" max="' + IntToStr(c) + '"' + v + '/>';
      i := c + 1;
    end;
    if colsX <> '' then Result := Result + '<cols>' + colsX + '</cols>';
    Result := Result + '<sheetData>' + body + '</sheetData>';
    if lay.Protection <> '' then Result := Result + '<sheetProtection' + lay.Protection + '/>';
    Result := Result + lay.RangesXml + ScenariosXml(lay) + AutoFilterXml(sh);
    if lay.MergeCount > 0 then
    begin
      Result := Result + '<mergeCells count="' + IntToStr(lay.MergeCount) + '">';
      for mi := 0 to lay.MergeCount - 1 do
      begin
        m := lay.Merge(mi);
        Result := Result + '<mergeCell ref="' + ColLetters(m.C1) + IntToStr(m.R1) + ':' + ColLetters(m.C2) + IntToStr(m.R2) + '"/>';
      end;
      Result := Result + '</mergeCells>';
    end;
    linkRels := '';
    Result := Result + CondXml(sh, dxfs) + ValidationsXml(sh) + LinksXml(book, sh, linkRels) + PageXml(lay.Page) +
      BreaksXml('rowBreaks', lay.RowBreaks, 16383) + BreaksXml('colBreaks', lay.ColBreaks, 1048575) + lay.IgnoredXml;
    if (lay.ChartCount > 0) or HasPictures(sh) or (ControlCount(sh) > 0) or HasSlicers(book, sh) then
      Result := Result + '<drawing r:id="rId1"/>';
    if HasOldDrawing(sh) then Result := Result + '<legacyDrawing r:id="rId3"/>';
    Result := Result + controls;
    { sparklines and newer conditional formats share the list of extensions }
    newer := SparkXml(book, sh);
    condExt := CondExtXml(sh);
    if condExt <> '' then
      if Pos('</extLst>', newer) > 0 then Insert(condExt, newer, Pos('</extLst>', newer))
      else newer := '<extLst>' + condExt + '</extLst>';
    Result := Result + TablePartsXml(lay) + newer + '</worksheet>'#10;
    k := 0;
    if k = 1 then;
  finally
    richAt.Free;
    rowsOfCells.Free;
    extra.Free;
    seen.Free;
    rowsOut.Free;
    cells.Free;
  end;
end;

{$I uXlsxChart.inc}

function PlainSheetName(const s: string): Boolean;
var
  i: Integer;
begin
  Result := (s <> '') and not (s[1] in ['0'..'9']);
  for i := 1 to Length(s) do
    if not (s[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) then Result := False;
end;

{ one externalLink part: the sheets of the file that are read, and what is known of their cells }
function ExternalXml(book: TWorkbook; const fileName: string): string;
var
  i, k, n, row: Integer;
  e: TExternalSheet;
  names, data, t, v: string;
  list: TList;
  cell: TCell;
  p: Char;
  s: string;
  d: Double;
begin
  names := '';
  data := '';
  n := 0;
  list := TList.Create;
  try
    for i := 0 to book.ExternalCount - 1 do
    begin
      e := book.Externals[i];
      if not SameText(e.Book, fileName) then continue;
      names := names + '<sheetName val="' + XmlEsc(e.Sheet) + '"/>';
      data := data + '<sheetData sheetId="' + IntToStr(n) + '">';
      Inc(n);
      list.Clear;
      if e.Data <> nil then e.Data.EachCell(@CollectAll, list);
      list.Sort(@ByRowCol);
      row := 0;
      for k := 0 to list.Count - 1 do
      begin
        cell := TCell(list[k]);
        if cell.Raw = '' then continue;
        t := '';
        if CellNumber(cell, d) then v := Num(d)
        else if TextOf(cell, p, s) then begin t := ' t="str"'; v := XmlEsc(s); end
        else begin t := ' t="e"'; v := XmlEsc(ErrText(cell.Val)); end;
        if cell.Row <> row then
        begin
          if row <> 0 then data := data + '</row>';
          row := cell.Row;
          data := data + '<row r="' + IntToStr(row) + '">';
        end;
        data := data + '<cell r="' + ColLetters(cell.Col) + IntToStr(cell.Row) + '"' + t + '><v>' + v + '</v></cell>';
      end;
      if row <> 0 then data := data + '</row>';
      data := data + '</sheetData>';
    end;
  finally
    list.Free;
  end;
  Result := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<externalLink xmlns="' + NsMain + '"><externalBook xmlns:r="' +
    NsRel + '" r:id="rId1"><sheetNames>' + names + '</sheetNames><sheetDataSet>' + data + '</sheetDataSet></externalBook></externalLink>';
end;

const
  { says which array formulas (cm="1") may change size }
  DynamicArrayMeta = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10 +
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
    '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

procedure NoteSpill(cell: TCell; data: Pointer);
begin
  if (cell.Formula <> nil) and cell.Formula.IsSpill then PBoolean(data)^ := True;
end;

function HasSpills(book: TWorkbook): Boolean;
var
  i: Integer;
begin
  Result := False;
  if SpillSeen then
    for i := 0 to book.Count - 1 do book[i].EachCell(@NoteSpill, @Result);
end;

{ the workbook made in memory and written encrypted: what it holds is never on disk in the clear }
procedure SaveProtected(z: TZipper; const fileName, password: string);
var
  m: TMemoryStream;
  f: TFileStream;
  plain, sealed: RawByteString;
begin
  m := TMemoryStream.Create;
  try
    z.SaveToStream(m);
    SetLength(plain, m.Size);
    m.Position := 0;
    m.ReadBuffer(plain[1], m.Size);
  finally
    m.Free;
  end;
  sealed := EncryptPackage(plain, password);
  f := TFileStream.Create(fileName, fmCreate);
  try
    f.WriteBuffer(sealed[1], Length(sealed));
  finally
    f.Free;
  end;
end;

procedure WriteXlsxFile(book: TWorkbook; const fileName: string);
var
  slicers: TSlicerOut;
  sliced, pivotIds: TStringList;
  names: string;
  props: string;
  path, temp: string;
  links: Integer;
  linkRefs, sn: string;
  e: TExternalSheet;
  known: Boolean;
  state: string;
  z: TZipper;
  streams: TList;
  sst: TStringStream;
  strings, dxfs: TStringList;
  i, k, drawings, charts, notes, mediaCount: Integer;
  ct, wb, rels, ss, drels, dxml, pictures: string;
  exts, seenMedia: TStringList;
  files: TRelList;
  vml, vrels, anchors: string;
  controlParts: Integer = 0;
  withMacros: Boolean;
  pivots: Integer;
  pcaches, cx, tx: string;
  prels: array of string;
  tables: Integer;

  procedure AddText(const name, text: string);
  var
    m: TMemoryStream;
  begin
    m := TMemoryStream.Create;
    PutString(m, text);
    m.Position := 0;
    streams.Add(m);
    z.Entries.AddFileEntry(m, name);
  end;

  { a .xlsm is a workbook that may have macros; Excel refuses one that does not say so, and macros in a .xlsx }
  function AsMacroFile: Boolean;
  begin
    Result := SameText(ExtractFileExt(fileName), '.xlsm');
  end;

  function MainType: string;
  begin
    if AsMacroFile then Result := 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
    else Result := 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
  end;

  function WorkbookPr: string;
  begin
    Result := book.XlBookPr;
    if book.Date1904 then Result := ' date1904="1"' + Result;
    if AsMacroFile and (book.CodeName <> '') then Result := Result + ' codeName="' + XmlEsc(book.CodeName) + '"';
    if Result <> '' then Result := '<workbookPr' + Result + '/>';
    if book.XlSharing <> '' then Result := '<fileSharing' + book.XlSharing + '/>' + Result;
    if book.XlProtection <> '' then Result := Result + '<workbookProtection' + book.XlProtection + '/>';
  end;

  function CalcPr: string;
  begin
    if book.XlCalc = '' then Result := '' else Result := '<calcPr' + book.XlCalc + '/>';
  end;

  function MacroRel: string;
  begin
    if AsMacroFile and (book.Macros <> '') then
      Result := '<Relationship Id="rId' + IntToStr(book.Count + 3) + '" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
    else Result := '';
  end;

begin
  { Excel wants the columns of a table called what their header cells say }
  book.SyncTables;
  z := TZipper.Create;
  streams := TList.Create;
  strings := TTextTable.Create;
  dxfs := TStringList.Create;
  exts := TStringList.Create;
  seenMedia := TStringList.Create;
  mediaCount := 0;
  withMacros := AsMacroFile and (book.Macros <> '');
  try
    ct := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="' + MainType + '"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>';
    wb := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<workbook xmlns="' + NsMain + '" xmlns:r="' + NsRel + '">' + WorkbookPr;
    { Excel opens at the first sheet: the one marked, or the first shown one when that is hidden }
    k := 0;
    while (k < book.Count - 1) and (book[k].Layout.Visibility <> svShown) do Inc(k);
    for i := 0 to book.Count - 1 do
      if book[i].Layout.ActiveTab and (book[i].Layout.Visibility = svShown) then k := i;
    if k > 0 then wb := wb + '<bookViews><workbookView activeTab="' + IntToStr(k) + '"/></bookViews>';
    wb := wb + '<sheets>';
    rels := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
    for i := 0 to book.Count - 1 do
    begin
      ct := ct + '<Override PartName="/xl/worksheets/sheet' + IntToStr(i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      state := '';
      if book[i].Layout.Visibility = svHidden then state := ' state="hidden"'
      else if book[i].Layout.Visibility = svVeryHidden then state := ' state="veryHidden"';
      wb := wb + '<sheet name="' + XmlEsc(book.Names[i]) + '" sheetId="' + IntToStr(i + 1) + '"' + state + ' r:id="rId' + IntToStr(i + 1) + '"/>';
      rels := rels + '<Relationship Id="rId' + IntToStr(i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + IntToStr(i + 1) + '.xml"/>';
    end;
    rels := rels + '<Relationship Id="rId' + IntToStr(book.Count + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId' + IntToStr(book.Count + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' + MacroRel;
    if HasSpills(book) then
      rels := rels + '<Relationship Id="rId' + IntToStr(book.Count + 40) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>';
    rels := rels + '</Relationships>';
    { the pivot tables, each with a cache of its own }
    pivots := 0;
    pcaches := '';
    sliced := TStringList.Create;
    pivotIds := TStringList.Create;
    SetLength(prels, book.Count);
    for i := 0 to book.Count - 1 do
    begin
      prels[i] := '';
      for k := 0 to High(book[i].Layout.Pivots) do
      begin
        if not PivotWritable(book, book[i].Layout.Pivots[k]) then continue;
        Inc(pivots);
        SlicerFields(book, book[i], book[i].Layout.Pivots[k].Name, sliced);
        if sliced.Count > 0 then pivotIds.Values[IntToStr(i) + '|' + book[i].Layout.Pivots[k].Name] := IntToStr(100000 + pivots);
        PivotXml(book, book[i].Layout.Pivots[k], pivots, sliced, 100000 + pivots, cx, tx);
        AddText('xl/pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml', cx);
        AddText('xl/pivotTables/pivotTable' + IntToStr(pivots) + '.xml', tx);
        AddText('xl/pivotTables/_rels/pivotTable' + IntToStr(pivots) + '.xml.rels', RelsHead +
          '<Relationship Id="rId1" Type="' + RelPivotCache + '" Target="../pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml"/></Relationships>');
        ct := ct + '<Override PartName="/xl/pivotTables/pivotTable' + IntToStr(pivots) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
          '<Override PartName="/xl/pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>';
        pcaches := pcaches + '<pivotCache cacheId="' + IntToStr(pivots) + '" r:id="rIdPc' + IntToStr(pivots) + '"/>';
        rels := StringReplace(rels, '</Relationships>', '<Relationship Id="rIdPc' + IntToStr(pivots) + '" Type="' + RelPivotCache +
          '" Target="pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml"/></Relationships>', []);
        prels[i] := prels[i] + '<Relationship Id="rIdPv' + IntToStr(pivots) + '" Type="' + RelPivot + '" Target="../pivotTables/pivotTable' +
          IntToStr(pivots) + '.xml"/>';
      end;
      for k := 0 to High(book[i].Layout.KeptPivots) do
        with book[i].Layout.KeptPivots[k] do
        begin
          Inc(pivots);
          tx := WithAttr(WithAttr(WithoutFormats(Table), 'pivotTableDefinition', 'cacheId', IntToStr(pivots)),
            'location', 'ref', RangeRef(R1, C1, R2, C2));
          cx := WithoutFormats(Cache);
          if Records <> '' then
          begin
            cx := WithAttr(cx, 'pivotCacheDefinition', 'r:id', 'rId1');
            AddText('xl/pivotCache/pivotCacheRecords' + IntToStr(pivots) + '.xml', Records);
            AddText('xl/pivotCache/_rels/pivotCacheDefinition' + IntToStr(pivots) + '.xml.rels', RelsHead +
              '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords' +
              IntToStr(pivots) + '.xml"/></Relationships>');
            ct := ct + '<Override PartName="/xl/pivotCache/pivotCacheRecords' + IntToStr(pivots) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>';
          end
          else cx := WithAttr(WithAttr(cx, 'pivotCacheDefinition', 'r:id', #0), 'pivotCacheDefinition', 'saveData', '0');
          AddText('xl/pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml', cx);
          AddText('xl/pivotTables/pivotTable' + IntToStr(pivots) + '.xml', tx);
          AddText('xl/pivotTables/_rels/pivotTable' + IntToStr(pivots) + '.xml.rels', RelsHead +
            '<Relationship Id="rId1" Type="' + RelPivotCache + '" Target="../pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml"/></Relationships>');
          ct := ct + '<Override PartName="/xl/pivotTables/pivotTable' + IntToStr(pivots) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
            '<Override PartName="/xl/pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>';
          pcaches := pcaches + '<pivotCache cacheId="' + IntToStr(pivots) + '" r:id="rIdPc' + IntToStr(pivots) + '"/>';
          rels := StringReplace(rels, '</Relationships>', '<Relationship Id="rIdPc' + IntToStr(pivots) + '" Type="' + RelPivotCache +
            '" Target="pivotCache/pivotCacheDefinition' + IntToStr(pivots) + '.xml"/></Relationships>', []);
          prels[i] := prels[i] + '<Relationship Id="rIdPv' + IntToStr(pivots) + '" Type="' + RelPivot + '" Target="../pivotTables/pivotTable' +
            IntToStr(pivots) + '.xml"/>';
        end;
    end;
    sliced.Free;
    if pcaches <> '' then pcaches := '<pivotCaches>' + pcaches + '</pivotCaches>';
    { the slicers, whose parts name the pivot caches written above and the tables numbered below }
    slicers := SlicerParts(book, pivotIds);
    pivotIds.Free;
    for i := 0 to High(slicers.Parts) do AddText(slicers.Parts[i].Name, slicers.Parts[i].Text);
    ct := ct + slicers.Types;
    if slicers.BookRels <> '' then rels := StringReplace(rels, '</Relationships>', slicers.BookRels + '</Relationships>', []);
    for i := 0 to book.Count - 1 do prels[i] := prels[i] + slicers.Rels[i];
    { the tables, numbered through the workbook }
    tables := 0;
    for i := 0 to book.Count - 1 do
      for k := 0 to High(book[i].Layout.Tables) do
      begin
        Inc(tables);
        AddText('xl/tables/table' + IntToStr(tables) + '.xml', TableXml(book, book[i], book[i].Layout.Tables[k], tables));
        ct := ct + '<Override PartName="/xl/tables/table' + IntToStr(tables) + '.xml" ContentType="' + TableType + '"/>';
        prels[i] := prels[i] + '<Relationship Id="rIdT' + IntToStr(k + 1) + '" Type="' + RelTable + '" Target="../tables/table' +
          IntToStr(tables) + '.xml"/>';
      end;
    { the other workbooks that are read: a part for each file, with the cells of it that are known }
    linkRefs := '';
    LinkMarks := nil;
    links := 0;
    for i := 0 to book.ExternalCount - 1 do
    begin
      e := book.Externals[i];
      { once for each file, at its first sheet; not for one that was only named }
      k := 0;
      while (k < i) and not SameText(book.Externals[k].Book, e.Book) do Inc(k);
      if k < i then continue;
      known := False;
      for k := i to book.ExternalCount - 1 do
        if SameText(book.Externals[k].Book, e.Book) then
          known := known or (book.Externals[k].Data <> nil) or ReadsFile(book, e.Book);
      if not known then continue;
      Inc(links);
      AddText('xl/externalLinks/externalLink' + IntToStr(links) + '.xml', ExternalXml(book, e.Book));
      AddText('xl/externalLinks/_rels/externalLink' + IntToStr(links) + '.xml.rels', RelsHead +
        '<Relationship Id="rId1" Type="' + NsRel + '/externalLinkPath" Target="' + XmlEsc(LinkTarget(e.Path, e.Book, fileName)) +
        '" TargetMode="External"/></Relationships>');
      ct := ct + '<Override PartName="/xl/externalLinks/externalLink' + IntToStr(links) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>';
      rels := StringReplace(rels, '</Relationships>', '<Relationship Id="rIdX' + IntToStr(links) + '" Type="' + NsRel +
        '/externalLink" Target="externalLinks/externalLink' + IntToStr(links) + '.xml"/></Relationships>', []);
      linkRefs := linkRefs + '<externalReference r:id="rIdX' + IntToStr(links) + '"/>';
      for k := i to book.ExternalCount - 1 do
        if SameText(book.Externals[k].Book, e.Book) then
        begin
          SetLength(LinkMarks, Length(LinkMarks) + 1);
          with LinkMarks[High(LinkMarks)] do
          begin
            sn := StringReplace(book.Externals[k].Sheet, '''', '''''', [rfReplaceAll]);
            Named := '''[' + StringReplace(e.Book, '''', '''''', [rfReplaceAll]) + ']' + sn + '''!';
            if PlainSheetName(book.Externals[k].Sheet) then Numbered := '[' + IntToStr(links) + ']' + sn + '!'
            else Numbered := '''[' + IntToStr(links) + ']' + sn + '''!';
          end;
        end;
    end;
    if linkRefs <> '' then linkRefs := '<externalReferences>' + linkRefs + '</externalReferences>';
    names := DefinedNamesXml(book);
    if slicers.Names <> '' then
      if names = '' then names := '<definedNames>' + slicers.Names + '</definedNames>'
      else Insert(slicers.Names, names, Pos('</definedNames>', names));
    wb := wb + '</sheets>' + linkRefs + names + CalcPr + pcaches + slicers.BookExt + '</workbook>';
    { a drawing for each sheet with charts, and a part for each chart; a sheet with notes has a comments part and the old
      kind of drawing that Excel wants to show them }
    drawings := 0;
    charts := 0;
    notes := 0;
    for i := 0 to book.Count - 1 do
    begin
      drels := '';
      { the addresses of the sheet's links }
      LinksXml(book, book[i], drels);
      drels := drels + prels[i];
      { the ActiveX controls, with shapes in both drawings }
      files := nil;
      vml := '';
      vrels := '';
      anchors := '';
      if ControlCount(book[i]) > 0 then
        WriteControls(book[i], OldDrawingNumber(book, i), controlParts, mediaCount, exts, seenMedia, files, drels, vrels, vml,
          anchors, ct);
      if (book[i].Layout.ChartCount > 0) or HasPictures(book[i]) or (ControlCount(book[i]) > 0) or (slicers.Anchors[i] <> '') then drels := drels + RelXml(1, RelDrawing, '../drawings/drawing' + IntToStr(drawings + 1) + '.xml');
      { notes and buttons share the old kind of drawing }
      if HasOldDrawing(book[i]) then
      begin
        Inc(notes);
        if book[i].Layout.NoteCount > 0 then
        begin
          ct := ct + '<Override PartName="/xl/comments' + IntToStr(notes) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>';
          AddText('xl/comments' + IntToStr(notes) + '.xml', CommentsXml(book[i]));
          drels := drels + RelXml(2, RelComments, '../comments' + IntToStr(notes) + '.xml');
        end;
        dxml := NotesVml(book[i], notes);
        if vml <> '' then
        begin
          if Pos('#_x0000_t75', vml) > 0 then
            vml := '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" ' +
              'filled="f" stroked="f"/>' + vml;
          Insert(vml, dxml, Pos('</xml>', dxml));
          AddText('xl/drawings/_rels/vmlDrawing' + IntToStr(notes) + '.vml.rels', RelsHead + vrels + '</Relationships>');
        end;
        AddText('xl/drawings/vmlDrawing' + IntToStr(notes) + '.vml', dxml);
        drels := drels + RelXml(3, RelVml, '../drawings/vmlDrawing' + IntToStr(notes) + '.vml');
      end;
      if drels <> '' then AddText('xl/worksheets/_rels/sheet' + IntToStr(i + 1) + '.xml.rels', RelsHead + drels + '</Relationships>');
      if (book[i].Layout.ChartCount = 0) and not HasPictures(book[i]) and (ControlCount(book[i]) = 0) and (slicers.Anchors[i] = '') then
      begin
        for k := 0 to High(files) do AddText(files[k].Target, files[k].Data);
        continue;
      end;
      Inc(drawings);
      ct := ct + '<Override PartName="/xl/drawings/drawing' + IntToStr(drawings) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>';
      drels := RelsHead;
      pictures := PicturesXml(book[i], book[i].Layout.ChartCount + 1, drels, files, mediaCount, exts, seenMedia);
      for k := 0 to High(files) do AddText(files[k].Target, files[k].Data);
      dxml := DrawingXml(book[i]);
      Insert(pictures + slicers.Anchors[i] + anchors, dxml, Pos('</xdr:wsDr>', dxml));
      AddText('xl/drawings/drawing' + IntToStr(drawings) + '.xml', dxml);
      for k := 0 to book[i].Layout.ChartCount - 1 do
      begin
        Inc(charts);
        ct := ct + '<Override PartName="/xl/charts/chart' + IntToStr(charts) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>';
        drels := drels + RelXml(k + 1, RelChart, '../charts/chart' + IntToStr(charts) + '.xml');
        AddText('xl/charts/chart' + IntToStr(charts) + '.xml', ChartXml(book, book[i].Layout.Chart(k)));
      end;
      AddText('xl/drawings/_rels/drawing' + IntToStr(drawings) + '.xml.rels', drels + '</Relationships>');
    end;
    for i := 0 to exts.Count - 1 do ct := ct + '<Default Extension="' + exts[i] + '" ContentType="' + MediaType(exts[i]) + '"/>';
    if withMacros then
    begin
      ct := ct + '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>';
      AddText('xl/vbaProject.bin', book.Macros);
    end;
    if HasSpills(book) then
    begin
      ct := ct + '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>';
      AddText('xl/metadata.xml', DynamicArrayMeta);
    end;
    if notes > 0 then ct := ct + '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>';
    props := '';
    if book.XlCoreProps <> '' then
    begin
      ct := ct + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>';
      props := '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>';
      AddText('docProps/core.xml', book.XlCoreProps);
    end;
    if book.XlCustomProps <> '' then
    begin
      ct := ct + '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>';
      props := props + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>';
      AddText('docProps/custom.xml', book.XlCustomProps);
    end;
    ct := ct + '</Types>';
    AddText('[Content_Types].xml', ct);
    AddText('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10 +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' + props + '</Relationships>');
    AddText('xl/workbook.xml', wb);
    AddText('xl/_rels/workbook.xml.rels', rels);
    { the sheets first: they collect the strings and the looks of the conditional formats }
    for i := 0 to book.Count - 1 do
      begin
        cx := SheetXml(book, book[i], strings, dxfs, '');
        { the sheet's lists of slicers go with its other extensions }
        if slicers.Ext[i] <> '' then
          if Pos('</extLst></worksheet>', cx) > 0 then Insert(slicers.Ext[i], cx, Pos('</extLst></worksheet>', cx))
          else Insert('<extLst>' + slicers.Ext[i] + '</extLst>', cx, Pos('</worksheet>', cx));
        AddText('xl/worksheets/sheet' + IntToStr(i + 1) + '.xml', cx);
      end;
    AddText('xl/styles.xml', StylesXml(book.Styles, dxfs));
    sst := TStringStream.Create('');
    try
      sst.WriteString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<sst xmlns="' + NsMain + '" count="' +
        IntToStr(strings.Count) + '" uniqueCount="' + IntToStr(strings.Count) + '">');
      for i := 0 to strings.Count - 1 do
        if (strings[i] <> '') and (strings[i][1] = #1) then sst.WriteString('<si>' + Copy(strings[i], 2, MaxInt) + '</si>')
        else sst.WriteString('<si><t xml:space="preserve">' + XmlEsc(strings[i]) + '</t></si>');
      sst.WriteString('</sst>'#10);
      ss := sst.DataString;
    finally
      sst.Free;
    end;
    AddText('xl/sharedStrings.xml', ss);
    { the old file stays until the new one is complete }
    path := SaveTarget(fileName);
    temp := TempBeside(path);
    try
      if book.FilePassword = '' then z.SaveToFile(temp)
      else SaveProtected(z, temp, book.FilePassword);
      PutInPlace(temp, path);
    except
      DeleteFile(temp);
      raise;
    end;
  finally
    for i := 0 to streams.Count - 1 do TObject(streams[i]).Free;
    streams.Free;
    strings.Free;
    dxfs.Free;
    exts.Free;
    seenMedia.Free;
    z.Free;
  end;
end;

{ the dates of the workbook being written are counted its way, whichever one is in front }
procedure SaveXlsx(book: TWorkbook; const fileName: string);
var
  old: TSheetDirectory;
begin
  old := SheetDirectory;
  SheetDirectory := book;
  try
    WriteXlsxFile(book, fileName);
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
  if (n = nil) or (n.Attributes = nil) then exit;
  a := n.Attributes.GetNamedItem(DOMString(name));
  if a <> nil then Result := UTF8Encode(a.NodeValue);
end;

function Child(n: TDOMNode; const name: string): TDOMNode;
var
  c: TDOMNode;
begin
  Result := nil;
  if n = nil then exit;
  c := n.FirstChild;
  while c <> nil do
  begin
    if (c.NodeType = ELEMENT_NODE) and (UTF8Encode(c.NodeName) = name) then exit(c);
    c := c.NextSibling;
  end;
end;

function AllText(n: TDOMNode): string;
var
  c: TDOMNode;
begin
  Result := '';
  c := n.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = TEXT_NODE then Result := Result + UTF8Encode(c.NodeValue)
    else if c.NodeType = ELEMENT_NODE then
    begin
      if UTF8Encode(c.NodeName) <> 'rPh' then Result := Result + AllText(c);
    end;
    c := c.NextSibling;
  end;
end;

{ a string item: <t> or runs <r><t> }
var
  RichStrings: TStringList;       { the parts of the shared texts that have them, by their number }

{ the parts of a text, written again as they were }
function RunXml(run: TDOMNode): string;
var
  pr, c: TDOMNode;
  i: Integer;
begin
  Result := '<r>';
  pr := Child(run, 'rPr');
  if pr <> nil then
  begin
    Result := Result + '<rPr>';
    c := pr.FirstChild;
    while c <> nil do
    begin
      if c.NodeType = ELEMENT_NODE then
      begin
        Result := Result + '<' + UTF8Encode(c.NodeName);
        for i := 0 to Integer(c.Attributes.Length) - 1 do
          Result := Result + ' ' + UTF8Encode(c.Attributes[i].NodeName) + '="' + XmlEsc(UTF8Encode(c.Attributes[i].NodeValue)) + '"';
        Result := Result + '/>';
      end;
      c := c.NextSibling;
    end;
    Result := Result + '</rPr>';
  end;
  c := Child(run, 't');
  if c <> nil then Result := Result + '<t xml:space="preserve">' + XmlEsc(AllText(c)) + '</t>';
  Result := Result + '</r>';
end;

function SiText(si: TDOMNode; rich: PString = nil): string;
var
  c: TDOMNode;
  runs, looks: Integer;
  parts: string;
begin
  Result := '';
  parts := '';
  if rich <> nil then rich^ := '';
  runs := 0;
  looks := 0;
  c := si.FirstChild;
  while c <> nil do
  begin
    if c.NodeType = ELEMENT_NODE then
    begin
      if UTF8Encode(c.NodeName) = 't' then Result := Result + AllText(c)
      else if UTF8Encode(c.NodeName) = 'r' then
      begin
        Result := Result + AllText(c);
        Inc(runs);
        if Child(c, 'rPr') <> nil then Inc(looks);
        if rich <> nil then parts := parts + RunXml(c);
      end;
    end;
    c := c.NextSibling;
  end;
  if (runs > 1) and (looks > 0) and (rich <> nil) then rich^ := parts;
end;

function BuiltinCode(id: Integer): string;
begin
  case id of
    0: Result := '';
    1: Result := '0';
    2: Result := '0.00';
    3: Result := '#,##0';
    4: Result := '#,##0.00';
    5: Result := '"$"#,##0_);\("$"#,##0\)';
    6: Result := '"$"#,##0_);[Red]\("$"#,##0\)';
    7: Result := '"$"#,##0.00_);\("$"#,##0.00\)';
    8: Result := '"$"#,##0.00_);[Red]\("$"#,##0.00\)';
    9: Result := '0%';
    10: Result := '0.00%';
    11: Result := '0.00E+00';
    14: Result := 'mm/dd/yyyy';
    15: Result := 'd-mmm-yy';
    16: Result := 'd-mmm';
    17: Result := 'mmm-yy';
    18: Result := 'h:mm AM/PM';
    19: Result := 'h:mm:ss AM/PM';
    20: Result := 'h:mm';
    21: Result := 'h:mm:ss';
    22: Result := 'm/d/yyyy h:mm';
    37: Result := '#,##0;(#,##0)';
    38: Result := '#,##0;[Red](#,##0)';
    39: Result := '#,##0.00;(#,##0.00)';
    40: Result := '#,##0.00;[Red](#,##0.00)';
    { the accounting styles: the comma and currency buttons of Excel }
    41: Result := '_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)';
    42: Result := '_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)';
    43: Result := '_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)';
    44: Result := '_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)';
    45: Result := 'mm:ss';
    46: Result := 'h:mm:ss';
    47: Result := 'mm:ss.0';
    48: Result := '##0.0E+0';
    49: Result := '@';
  else
    Result := '';
  end;
end;

{ the colours of the file being read that are given by number: the theme's and the old palette's }
const
  { the Office theme, for a file without one: light 1, dark 1, light 2, dark 2, six accents, the two links }
  OfficeTheme: array[0..11] of Integer = ($FFFFFF, $000000, $EEECE1, $1F497D, $4F81BD, $C0504D, $9BBB59, $8064A2, $4BACC6, $F79646,
    $0000FF, $800080);
  OldPalette: array[0..63] of Integer = ($000000, $FFFFFF, $FF0000, $00FF00, $0000FF, $FFFF00, $FF00FF, $00FFFF,
    $000000, $FFFFFF, $FF0000, $00FF00, $0000FF, $FFFF00, $FF00FF, $00FFFF, $800000, $008000, $000080, $808000, $800080, $008080,
    $C0C0C0, $808080, $9999FF, $993366, $FFFFCC, $CCFFFF, $660066, $FF8080, $0066CC, $CCCCFF, $000080, $FF00FF, $FFFF00,
    $00FFFF, $800080, $800000, $008080, $0000FF, $00CCFF, $CCFFFF, $CCFFCC, $FFFF99, $99CCFF, $FF99CC, $CC99FF, $FFCC99,
    $3366FF, $33CCCC, $99CC00, $FFCC00, $FF9900, $FF6600, $666699, $969696, $003366, $339966, $003300, $333300, $993300,
    $993366, $333399, $333333);

var
  ThemeColors: array[0..11] of Integer;
  Palette: array[0..63] of Integer;

procedure ResetColors;
var
  i: Integer;
begin
  for i := 0 to High(OfficeTheme) do ThemeColors[i] := OfficeTheme[i];
  for i := 0 to High(OldPalette) do Palette[i] := OldPalette[i];
end;

{ a tint lightens (above 0) or darkens (below 0) a colour by changing its lightness }
function Tinted(rgb: Integer; tint: Double): Integer;
var
  r, g, b, hi, lo, h, s, l, p, q: Double;

  function Channel(x: Double): Integer;
  var
    v: Double;
  begin
    if x < 0 then x := x + 1;
    if x > 1 then x := x - 1;
    if x < 1 / 6 then v := p + (q - p) * 6 * x
    else if x < 1 / 2 then v := q
    else if x < 2 / 3 then v := p + (q - p) * (2 / 3 - x) * 6
    else v := p;
    Result := EnsureRange(Round(v * 255), 0, 255);
  end;

begin
  r := ((rgb shr 16) and $FF) / 255;
  g := ((rgb shr 8) and $FF) / 255;
  b := (rgb and $FF) / 255;
  hi := Max(r, Max(g, b));
  lo := Min(r, Min(g, b));
  l := (hi + lo) / 2;
  h := 0; s := 0;
  if hi > lo then
  begin
    if l > 0.5 then s := (hi - lo) / (2 - hi - lo) else s := (hi - lo) / (hi + lo);
    if hi = r then h := (g - b) / (hi - lo)
    else if hi = g then h := (b - r) / (hi - lo) + 2
    else h := (r - g) / (hi - lo) + 4;
    h := h / 6;
    if h < 0 then h := h + 1;
  end;
  if tint < 0 then l := l * (1 + tint) else l := l * (1 - tint) + tint;
  if l < 0.5 then q := l * (1 + s) else q := l + s - l * s;
  p := 2 * l - q;
  Result := (Channel(h + 1 / 3) shl 16) or (Channel(h) shl 8) or Channel(h - 1 / 3);
end;

{ font: the text colour every file names (the theme's dark 1) stays "automatic" }
function RgbOf(n: TDOMNode; font: Boolean = False): Integer;
var
  v: string;
  i: Integer;
  tint: Double;
begin
  Result := -1;
  if n = nil then exit;
  v := Attr(n, 'rgb');
  if Length(v) = 8 then Result := StrToIntDef('$' + Copy(v, 3, 6), -1)
  else if Length(v) = 6 then Result := StrToIntDef('$' + v, -1)
  else if Attr(n, 'theme') <> '' then
  begin
    i := StrToIntDef(Attr(n, 'theme'), -1);
    tint := StrToFloatDef(Attr(n, 'tint'), 0, DefaultFormatSettings);
    if (i < 0) or (i > High(ThemeColors)) or (font and (i = 1) and (tint = 0)) then exit;
    Result := ThemeColors[i];
    if tint <> 0 then Result := Tinted(Result, tint);
  end
  else if Attr(n, 'indexed') <> '' then
  begin
    i := StrToIntDef(Attr(n, 'indexed'), -1);
    if (i < 0) or (i > High(Palette)) or (font and (i = 8)) then exit;
    Result := Palette[i];
  end;
end;

{ xl/theme/theme1.xml: the colour scheme lists dark 1, light 1, dark 2, light 2 ..., the numbers in a style count
  light 1, dark 1, light 2, dark 2 ... }
procedure ReadTheme(doc: TXMLDocument);
const
  Names: array[0..11] of string = ('lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
    'hlink', 'folHlink');
var
  list: TDOMNodeList;
  n: TDOMNode;
  i, v: Integer;
  s: string;
begin
  if doc = nil then exit;
  for i := 0 to High(Names) do
  begin
    list := doc.DocumentElement.GetElementsByTagName(UnicodeString('a:' + Names[i]));
    try
      if list.Count = 0 then continue;
      n := list.Item[0].FirstChild;
      while (n <> nil) and (n.NodeType <> ELEMENT_NODE) do n := n.NextSibling;
      if n = nil then continue;
      s := Attr(n, 'val');
      if UTF8Encode(n.NodeName) = 'a:sysClr' then s := Attr(n, 'lastClr');
      v := StrToIntDef('$' + s, -1);
      if v >= 0 then ThemeColors[i] := v;
    finally
      list.Free;
    end;
  end;
end;

function BorderOf(side: TDOMNode): TBorder;
var
  st: string;
begin
  Result.Kind := bkNone;
  Result.Color := -1;
  if side = nil then exit;
  st := Attr(side, 'style');
  if st = '' then exit;
  if st = 'hair' then Result.Kind := bkHair
  else if (st = 'medium') or (st = 'mediumDashed') or (st = 'mediumDashDot') then Result.Kind := bkMedium
  else if st = 'thick' then Result.Kind := bkThick
  else if (st = 'dashed') or (st = 'dashDot') or (st = 'dashDotDot') then Result.Kind := bkDashed
  else if st = 'dotted' then Result.Kind := bkDotted
  else if st = 'double' then Result.Kind := bkDouble
  else Result.Kind := bkThin;
  Result.Color := RgbOf(Child(side, 'color'));
end;

{ the cell formats (cellXfs) as styles of the workbook's table; xf number -> style number }
function ElementXml(n: TDOMNode): string; forward;

function ReadStyles(doc: TXMLDocument; table: TStyleTable): TIntArray;
const
  FontMore: array[0..4] of string = ('outline', 'shadow', 'condense', 'u', 'vertAlign');
var
  tag: string;
  root, n, x, f, a: TDOMNode;
  codes: TStringList;
  fonts, fills, borders: TList;
  i, id: Integer;
  st: TCellStyle;
  code, v: string;
begin
  SetLength(Result, 0);
  if doc = nil then exit;
  root := doc.DocumentElement;
  codes := TStringList.Create;
  fonts := TList.Create;
  fills := TList.Create;
  borders := TList.Create;
  try
    n := Child(root, 'numFmts');
    if n <> nil then
    begin
      x := n.FirstChild;
      while x <> nil do
      begin
        if (x.NodeType = ELEMENT_NODE) and (UTF8Encode(x.NodeName) = 'numFmt') then
          codes.Values[Attr(x, 'numFmtId')] := Attr(x, 'formatCode');
        x := x.NextSibling;
      end;
    end;
    n := Child(root, 'fonts');
    if n <> nil then begin x := n.FirstChild; while x <> nil do begin if x.NodeType = ELEMENT_NODE then fonts.Add(x); x := x.NextSibling; end; end;
    n := Child(root, 'fills');
    if n <> nil then begin x := n.FirstChild; while x <> nil do begin if x.NodeType = ELEMENT_NODE then fills.Add(x); x := x.NextSibling; end; end;
    n := Child(root, 'borders');
    if n <> nil then begin x := n.FirstChild; while x <> nil do begin if x.NodeType = ELEMENT_NODE then borders.Add(x); x := x.NextSibling; end; end;
    n := Child(root, 'cellXfs');
    if n = nil then exit;
    x := n.FirstChild;
    while x <> nil do
    begin
      if (x.NodeType = ELEMENT_NODE) and (UTF8Encode(x.NodeName) = 'xf') then
      begin
        st := DefaultCellStyle;
        id := StrToIntDef(Attr(x, 'numFmtId'), 0);
        if id >= 164 then code := codes.Values[IntToStr(id)] else code := BuiltinCode(id);
        if SameText(code, 'General') then code := '';
        st.NumFmt := code;
        i := StrToIntDef(Attr(x, 'fontId'), 0);
        if (i >= 0) and (i < fonts.Count) then
        begin
          f := TDOMNode(fonts[i]);
          if Child(f, 'b') <> nil then st.Bold := Attr(Child(f, 'b'), 'val') <> '0';
          if Child(f, 'i') <> nil then st.Italic := Attr(Child(f, 'i'), 'val') <> '0';
          if Child(f, 'strike') <> nil then st.Strike := True;
          if Child(f, 'u') <> nil then st.Underline := Attr(Child(f, 'u'), 'val') <> 'none';
          if Child(f, 'sz') <> nil then st.FontSize := StrToFloatDef(Attr(Child(f, 'sz'), 'val'), 0, DefaultFormatSettings);
          if Child(f, 'name') <> nil then st.FontName := Attr(Child(f, 'name'), 'val');
          st.FontColor := RgbOf(Child(f, 'color'), True);
          for tag in FontMore do
          begin
            a := Child(f, tag);
            if (a = nil) or ((tag = 'u') and ((Attr(a, 'val') = '') or (Attr(a, 'val') = 'single') or (Attr(a, 'val') = 'none'))) then continue;
            st.XlFont := st.XlFont + ElementXml(a);
          end;
          { the default font of the file is the default look }
          if i = 0 then begin st.FontName := ''; st.FontSize := 0; end;
        end;
        i := StrToIntDef(Attr(x, 'fillId'), 0);
        if (i >= 2) and (i < fills.Count) then
        begin
          f := Child(TDOMNode(fills[i]), 'patternFill');
          if (f <> nil) and (Attr(f, 'patternType') = 'solid') then st.BackColor := RgbOf(Child(f, 'fgColor'))
          else if (f <> nil) and (Attr(f, 'patternType') <> '') and (Attr(f, 'patternType') <> 'none') then st.XlFill := ElementXml(f)
          else if Child(TDOMNode(fills[i]), 'gradientFill') <> nil then st.XlFill := ElementXml(Child(TDOMNode(fills[i]), 'gradientFill'));
        end;
        i := StrToIntDef(Attr(x, 'borderId'), 0);
        if (i >= 0) and (i < borders.Count) then
        begin
          f := TDOMNode(borders[i]);
          st.Borders[0] := BorderOf(Child(f, 'left'));
          st.Borders[1] := BorderOf(Child(f, 'right'));
          st.Borders[2] := BorderOf(Child(f, 'top'));
          st.Borders[3] := BorderOf(Child(f, 'bottom'));
          if (Attr(f, 'diagonalUp') = '1') or (Attr(f, 'diagonalDown') = '1') then
          begin
            if Attr(f, 'diagonalUp') = '1' then st.XlDiag := ' diagonalUp="1"';
            if Attr(f, 'diagonalDown') = '1' then st.XlDiag := st.XlDiag + ' diagonalDown="1"';
            if Child(f, 'diagonal') <> nil then st.XlDiag := st.XlDiag + ElementXml(Child(f, 'diagonal'));
          end;
        end;
        a := Child(x, 'alignment');
        if a <> nil then
        begin
          v := Attr(a, 'horizontal');
          if v = 'left' then st.HAlign := haLeft else if v = 'center' then st.HAlign := haCenter
          else if v = 'right' then st.HAlign := haRight else if v = 'justify' then st.HAlign := haJustify;
          v := Attr(a, 'vertical');
          if v = 'center' then st.VAlign := vaMiddle else if v = 'top' then st.VAlign := vaTop;
          st.Wrap := Attr(a, 'wrapText') = '1';
          st.Indent := StrToIntDef(Attr(a, 'indent'), 0);
          v := Attr(a, 'horizontal');
          if (v = 'centerContinuous') or (v = 'distributed') or (v = 'fill') then st.XlAlign := 'horizontal="' + v + '"'#10;
          v := Attr(a, 'vertical');
          if (v = 'justify') or (v = 'distributed') then st.XlAlign := st.XlAlign + 'vertical="' + v + '"'#10;
          if StrToIntDef(Attr(a, 'textRotation'), 0) <> 0 then
            st.XlAlign := st.XlAlign + 'textRotation="' + IntToStr(StrToIntDef(Attr(a, 'textRotation'), 0)) + '"'#10;
          if (Attr(a, 'shrinkToFit') = '1') or (Attr(a, 'shrinkToFit') = 'true') then st.XlAlign := st.XlAlign + 'shrinkToFit="1"'#10;
        end;
        a := Child(x, 'protection');
        if a <> nil then
        begin
          st.Unlocked := (Attr(a, 'locked') = '0') or (Attr(a, 'locked') = 'false');
          st.HideFormula := (Attr(a, 'hidden') = '1') or (Attr(a, 'hidden') = 'true');
        end;
        SetLength(Result, Length(Result) + 1);
        Result[High(Result)] := table.Intern(st);
      end;
      x := x.NextSibling;
    end;
  finally
    borders.Free;
    fills.Free;
    fonts.Free;
    codes.Free;
  end;
end;

type
  TShiftMapper = class(TRefMapper)
  public
    DR, DC: Integer;
    function Applies(refSheet: Integer): Boolean; override;
    function MapCell(var r, c: Integer; absR, absC: Boolean): Boolean; override;
  end;

function TShiftMapper.Applies(refSheet: Integer): Boolean;
begin
  Result := True;
end;

function TShiftMapper.MapCell(var r, c: Integer; absR, absC: Boolean): Boolean;
begin
  if not absR then Inc(r, DR);
  if not absC then Inc(c, DC);
  Result := (r >= 1) and (r <= MaxRow) and (c >= 1) and (c <= MaxCol);
end;

type
  TSharedTexts = record
    Row, Col: Integer;
    Text: string;
  end;

{ the attributes of n that are not named in known, as they would be written; those of other namespaces are left }
function OtherAttrs(n: TDOMNode; const known: string): string;
var
  i: Integer;
  name: string;
begin
  Result := '';
  if (n = nil) or (n.Attributes = nil) then exit;
  for i := 0 to Integer(n.Attributes.Length) - 1 do
  begin
    name := UTF8Encode(n.Attributes[i].NodeName);
    if (Pos(':', name) > 0) or (Pos(' ' + name + ' ', known) > 0) then continue;
    Result := Result + ' ' + name + '="' + XmlEsc(UTF8Encode(n.Attributes[i].NodeValue)) + '"';
  end;
end;

procedure ReadPage(lay: TSheetLayout; doc: TXMLDocument);
var
  opts, marg, setup, hf, n, pr: TDOMNode;
  p: TPageSetup;

  function Inches(const name: string; def: Double): Double;
  begin
    Result := StrToFloatDef(Attr(marg, name), def, DefaultFormatSettings);
  end;

  function Set_(node: TDOMNode; const name: string): Boolean;
  begin
    Result := (node <> nil) and ((Attr(node, name) = '1') or (Attr(node, name) = 'true'));
  end;

begin
  opts := Child(doc.DocumentElement, 'printOptions');
  marg := Child(doc.DocumentElement, 'pageMargins');
  setup := Child(doc.DocumentElement, 'pageSetup');
  hf := Child(doc.DocumentElement, 'headerFooter');
  pr := Child(doc.DocumentElement, 'sheetPr');
  if pr <> nil then pr := Child(pr, 'pageSetUpPr');
  if (opts = nil) and (marg = nil) and (setup = nil) and (hf = nil) then exit;
  p := ExcelPageSetup;
  p.CentreH := Set_(opts, 'horizontalCentered');
  p.CentreV := Set_(opts, 'verticalCentered');
  p.Gridlines := Set_(opts, 'gridLines');
  p.Headings := Set_(opts, 'headings');
  if marg <> nil then
  begin
    p.Left := Inches('left', p.Left);
    p.Right := Inches('right', p.Right);
    p.Top := Inches('top', p.Top);
    p.Bottom := Inches('bottom', p.Bottom);
    p.HeadAt := Inches('header', p.HeadAt);
    p.FootAt := Inches('footer', p.FootAt);
  end;
  p.Fit := Set_(pr, 'fitToPage');
  if setup <> nil then
  begin
    p.Paper := StrToIntDef(Attr(setup, 'paperSize'), 0);
    p.Scale := StrToIntDef(Attr(setup, 'scale'), 100);
    p.FitWide := StrToIntDef(Attr(setup, 'fitToWidth'), 1);
    p.FitTall := StrToIntDef(Attr(setup, 'fitToHeight'), 1);
    p.Landscape := Attr(setup, 'orientation') = 'landscape';
    p.MoreAttrs := OtherAttrs(setup, ' paperSize scale fitToWidth fitToHeight orientation ');
  end;
  if hf <> nil then
  begin
    p.HeaderAttrs := OtherAttrs(hf, ' ');
    n := hf.FirstChild;
    while n <> nil do
    begin
      if n.NodeType = ELEMENT_NODE then
        case UTF8Encode(n.NodeName) of
          'oddHeader': p.Header := UTF8Encode(n.TextContent);
          'oddFooter': p.Footer := UTF8Encode(n.TextContent);
          'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter':
            p.MoreHeaders := p.MoreHeaders + '<' + UTF8Encode(n.NodeName) + '>' + XmlEsc(UTF8Encode(n.TextContent)) + '</' +
              UTF8Encode(n.NodeName) + '>';
        end;
      n := n.NextSibling;
    end;
  end;
  lay.Page := p;
end;

function ElementXml(n: TDOMNode): string;
var
  o: TStringStream;
begin
  o := TStringStream.Create('');
  try
    WriteXML(n, o);
    Result := o.DataString;
  finally
    o.Free;
  end;
end;

procedure ReadScenarios(sh: TSheet; root: TDOMNode);
var
  n, one, cell: TDOMNode;
  list: TScenarioArray;
  s: TScenario;
  at: TScenarioCell;
begin
  n := Child(root, 'scenarios');
  if n = nil then exit;
  list := nil;
  one := n.FirstChild;
  while one <> nil do
  begin
    if (one.NodeType = ELEMENT_NODE) and (UTF8Encode(one.NodeName) = 'scenario') then
    begin
      s := Default(TScenario);
      s.Name := Attr(one, 'name');
      s.Comment := Attr(one, 'comment');
      cell := one.FirstChild;
      while cell <> nil do
      begin
        if (cell.NodeType = ELEMENT_NODE) and ParseRef(Attr(cell, 'r'), at.R, at.C) then
        begin
          at.Value := Attr(cell, 'val');
          Insert(at, s.Cells, Length(s.Cells));
        end;
        cell := cell.NextSibling;
      end;
      if s.Cells <> nil then Insert(s, list, Length(list));
    end;
    one := one.NextSibling;
  end;
  sh.Layout.SetScenarioList(list);
end;

{ the columns (rows) that come nearest to twips twentieths of a point }
function SplitCount(sh: TSheet; isRow: Boolean; twips: Double): Integer;
var
  at, size: Double;
begin
  Result := 0;
  at := 0;
  while Result < 500 do
  begin
    size := ExcelSize(sh, isRow, Result + 1) * 20;
    if at + size / 2 >= twips then break;
    at := at + size;
    Inc(Result);
  end;
end;

procedure ReadSheet(sh: TSheet; doc: TXMLDocument; strings: TStringList; const xf: TIntArray; var unread: Integer; goRound: Boolean);
var
  was: string;
  worth: Double;
  dots: TFormatSettings;
  dt: TDataTable;
  root, sd, row, cell, f, v, n, pane: TDOMNode;
  ref, t, ftext, vtext, fType, si, raw, cached: string;
  r, c, i, k, mn, mx, rr, cc: Integer;
  shared: array of TSharedTexts;
  arrays: array of record Row, Col: Integer; Text, Ref: string; Spill: Boolean; end;
  idx: Integer;
  w: Double;
  mp: TShiftMapper;
  fo: TFormula;
  ppos: Integer;
  st: Integer;
  dval: Double;
begin
  root := doc.DocumentElement;
  SetLength(shared, 0);
  SetLength(arrays, 0);
  n := Child(root, 'sheetPr');
  if n <> nil then
  begin
    sh.Layout.TabColor := RgbOf(Child(n, 'tabColor'));
    n := Child(n, 'outlinePr');
    if n <> nil then
    begin
      sh.Layout.SummaryAbove := (Attr(n, 'summaryBelow') = '0') or (Attr(n, 'summaryBelow') = 'false');
      sh.Layout.SummaryLeft := (Attr(n, 'summaryRight') = '0') or (Attr(n, 'summaryRight') = 'false');
    end;
  end;
  n := Child(root, 'sheetFormatPr');
  if n <> nil then
  begin
    w := StrToFloatDef(Attr(n, 'defaultColWidth'), 0, DefaultFormatSettings);
    if w > 0 then sh.Layout.DefaultColWidth := (w * 7 + 5) * 0.75;
    w := StrToFloatDef(Attr(n, 'defaultRowHeight'), 0, DefaultFormatSettings);
    if (w > 0) and ((Attr(n, 'customHeight') = '1') or (Attr(n, 'customHeight') = 'true')) then sh.Layout.DefaultRowHeight := w;
  end;
  n := Child(Child(root, 'sheetViews'), 'sheetView');
  if n <> nil then
  begin
    sh.Layout.HideGrid := (Attr(n, 'showGridLines') = '0') or (Attr(n, 'showGridLines') = 'false');
    sh.Layout.HideZeros := (Attr(n, 'showZeros') = '0') or (Attr(n, 'showZeros') = 'false');
    sh.Layout.HideHeadings := (Attr(n, 'showRowColHeaders') = '0') or (Attr(n, 'showRowColHeaders') = 'false');
    st := StrToIntDef(Attr(n, 'zoomScale'), 0);
    if (st >= 10) and (st <= 400) and (st <> 100) then sh.Layout.Zoom := st;
  end;
  for k := 0 to 1 do
  begin
    if k = 0 then n := Child(root, 'rowBreaks') else n := Child(root, 'colBreaks');
    if n = nil then continue;
    cell := n.FirstChild;
    while cell <> nil do
    begin
      if (cell.NodeType = ELEMENT_NODE) and (UTF8Encode(cell.NodeName) = 'brk') and (Attr(cell, 'man') <> '') then
      begin
        st := StrToIntDef(Attr(cell, 'id'), 0);
        if st > 0 then sh.Layout.SetBreak(k = 0, st + 1, True);
      end;
      cell := cell.NextSibling;
    end;
  end;
  ReadScenarios(sh, root);
  n := Child(root, 'protectedRanges');
  if n <> nil then sh.Layout.RangesXml := ElementXml(n);
  n := Child(root, 'ignoredErrors');
  if n <> nil then sh.Layout.IgnoredXml := ElementXml(n);
  n := Child(root, 'sheetProtection');
  if (n <> nil) and ((Attr(n, 'sheet') = '1') or (Attr(n, 'sheet') = 'true')) then sh.Layout.Protection := OtherAttrs(n, ' ');
  n := Child(root, 'cols');
  if n <> nil then
  begin
    cell := n.FirstChild;
    while cell <> nil do
    begin
      if (cell.NodeType = ELEMENT_NODE) and (UTF8Encode(cell.NodeName) = 'col') then
      begin
        mn := StrToIntDef(Attr(cell, 'min'), 0);
        mx := StrToIntDef(Attr(cell, 'max'), 0);
        w := StrToFloatDef(Attr(cell, 'width'), 0, DefaultFormatSettings);
        { a width the file gives for a hidden column only keeps its place }
        if (w > 0) and (mn > 0) and (mx - mn < 1100) and ((Attr(cell, 'style') = '') or (Attr(cell, 'customWidth') = '1') or (Attr(cell, 'customWidth') = 'true')) and
          ((Attr(cell, 'hidden') <> '1') or (Attr(cell, 'customWidth') = '1')) then
          for k := mn to Min(mx, MaxCol) do sh.Layout.SetColWidth(k, (w * 7 + 5) * 0.75);
        st := StrToIntDef(Attr(cell, 'style'), 0);
        if (st > 0) and (st < Length(xf)) and (mn > 0) then
          for k := mn to Min(mx, MaxCol) do sh.Layout.SetLineStyle(False, k, xf[st]);
        if ((Attr(cell, 'hidden') = '1') or (Attr(cell, 'hidden') = 'true')) and (mn > 0) then
          for k := mn to Min(Min(mx, MaxCol), mn + 1100) do sh.Layout.SetColHidden(k, True);
        st := StrToIntDef(Attr(cell, 'outlineLevel'), 0);
        if (st > 0) and (mn > 0) then
          for k := mn to Min(Min(mx, MaxCol), mn + 1100) do sh.Layout.SetGroupLevel(False, k, st);
      end;
      cell := cell.NextSibling;
    end;
  end;
  n := Child(root, 'sheetViews');
  if n <> nil then
  begin
    n := Child(n, 'sheetView');
    pane := Child(n, 'pane');
    if (pane <> nil) and (Attr(pane, 'state') = 'frozen') then
    begin
      sh.Layout.FreezeCols := StrToIntDef(Attr(pane, 'xSplit'), 0);
      sh.Layout.FreezeRows := StrToIntDef(Attr(pane, 'ySplit'), 0);
    end;
  end;
  sd := Child(root, 'sheetData');
  if sd <> nil then
  begin
    row := sd.FirstChild;
    while row <> nil do
    begin
      if (row.NodeType = ELEMENT_NODE) and (UTF8Encode(row.NodeName) = 'row') then
      begin
        r := StrToIntDef(Attr(row, 'r'), 0);
        if (Attr(row, 'ht') <> '') and (r > 0) and (Attr(row, 'customHeight') <> '0') then
          sh.Layout.SetRowHeight(r, StrToFloatDef(Attr(row, 'ht'), 0, DefaultFormatSettings));
        if ((Attr(row, 'hidden') = '1') or (Attr(row, 'hidden') = 'true')) and (r > 0) and (r <= MaxRow) then sh.Layout.SetRowHidden(r, True);
        st := StrToIntDef(Attr(row, 'outlineLevel'), 0);
        if (st > 0) and (r > 0) and (r <= MaxRow) then sh.Layout.SetGroupLevel(True, r, st);
        st := StrToIntDef(Attr(row, 's'), 0);
        if ((Attr(row, 'customFormat') = '1') or (Attr(row, 'customFormat') = 'true')) and (st > 0) and (st < Length(xf)) and
          (r > 0) and (r <= MaxRow) then sh.Layout.SetLineStyle(True, r, xf[st]);
        cell := row.FirstChild;
        while cell <> nil do
        begin
          if (cell.NodeType = ELEMENT_NODE) and (UTF8Encode(cell.NodeName) = 'c') then
          begin
            ref := Attr(cell, 'r');
            if ParseRef(ref, rr, cc) and (rr <= MaxRow) and (cc <= MaxCol) then
            begin
              t := Attr(cell, 't');
              f := Child(cell, 'f');
              v := Child(cell, 'v');
              vtext := '';
              if v <> nil then vtext := AllText(v);
              raw := '';
              cached := '';
              if t = 's' then
              begin
                idx := StrToIntDef(vtext, -1);
                if (idx >= 0) and (idx < strings.Count) then
                begin
                  cached := '''' + strings[idx];
                  if RichStrings.Values[vtext] <> '' then sh.Layout.AddRich(rr, cc, strings[idx], RichStrings.Values[vtext]);
                end;
              end
              else if t = 'inlineStr' then
              begin
                if Child(cell, 'is') <> nil then cached := '''' + SiText(Child(cell, 'is'));
              end
              else if t = 'str' then cached := '''' + vtext
              else if t = 'b' then
              begin
                if vtext = '1' then cached := '=TRUE()' else cached := '=FALSE()';
              end
              else if t = 'e' then cached := '''' + vtext
              else if vtext <> '' then cached := vtext;
              if f <> nil then
              begin
                ftext := NameLinks(AllText(f), rr, cc);
                fType := Attr(f, 't');
                si := Attr(f, 'si');
                if fType = 'dataTable' then
                begin
                  dt := Default(TDataTable);
                  dt.TwoD := (Attr(f, 'dt2D') = '1') or (Attr(f, 'dt2D') = 'true');
                  dt.ByRow := (not dt.TwoD) and ((Attr(f, 'dtr') = '1') or (Attr(f, 'dtr') = 'true'));
                  k := Pos(':', Attr(f, 'ref') + ':');
                  if ParseRef(Copy(Attr(f, 'ref') + ':', 1, k - 1), dt.R1, dt.C1) then
                  begin
                    dt.R2 := dt.R1; dt.C2 := dt.C1;
                    if Pos(':', Attr(f, 'ref')) > 0 then ParseRef(Copy(Attr(f, 'ref'), k + 1, MaxInt), dt.R2, dt.C2);
                    { one with a deleted input cell stays as its values }
                    if ParseRef(Attr(f, 'r1'), dt.In1R, dt.In1C) and ((not dt.TwoD) or ParseRef(Attr(f, 'r2'), dt.In2R, dt.In2C)) then
                      sh.Layout.AddData(dt);
                  end;
                end;
                if fType = 'shared' then
                begin
                  if ftext <> '' then
                  begin
                    k := StrToIntDef(si, 0);
                    if k >= Length(shared) then SetLength(shared, k + 1);
                    shared[k].Row := rr; shared[k].Col := cc; shared[k].Text := ftext;
                  end
                  else
                  begin
                    k := StrToIntDef(si, -1);
                    if (k >= 0) and (k < Length(shared)) and (shared[k].Text <> '') then
                    begin
                      ftext := '';
                      if CompileFormula('=' + ExcelToOpenFormula(shared[k].Text), fo, ppos) then
                      begin
                        mp := TShiftMapper.Create;
                        try
                          mp.DR := rr - shared[k].Row;
                          mp.DC := cc - shared[k].Col;
                          mp.Sheet := -1;
                          ftext := Copy(fo.MappedText(mp), 2, MaxInt);
                          ftext := OpenToExcelFormula(ftext);
                        finally
                          mp.Free;
                        end;
                        fo.Free;
                      end;
                    end;
                  end;
                end;
                if ftext <> '' then raw := '=' + ExcelToOpenFormula(ftext);
                if (fType = 'array') and (ftext <> '') then
                begin
                  { the block it fills is put in once all its cells have been read }
                  SetLength(arrays, Length(arrays) + 1);
                  with arrays[High(arrays)] do
                  begin
                    Row := rr; Col := cc; Text := Copy(raw, 2, MaxInt);
                    Ref := Attr(f, 'ref');
                    Spill := Attr(cell, 'cm') <> '';   { a dynamic array: it takes the size of its result }
                  end;
                  if Attr(cell, 'cm') <> '' then raw := '=SPILLFORMULA(' + Copy(raw, 2, MaxInt) + ')'
                  else raw := '=ARRAYFORMULA(' + Copy(raw, 2, MaxInt) + ')';
                end;
              end;
              if raw <> '' then
              begin
                sh.Put(rr, cc, raw);
                if sh.Find(rr, cc).Formula = nil then
                begin
                  { not a formula we can read: keep what the file says it is worth }
                  Inc(unread);
                  if cached <> '' then sh.Put(rr, cc, cached);
                end
                { where circles are allowed, they go on from what the file says they were worth: there can be more
                  than one set of values that satisfies them }
                else if goRound and (Child(cell, 'v') <> nil) then
                begin
                  was := UTF8Encode(Child(cell, 'v').TextContent);
                  dots := DefaultFormatSettings;
                  dots.DecimalSeparator := '.';
                  with sh.Find(rr, cc) do
                    if Attr(cell, 't') = 'str' then
                    begin
                      Val := Default(TValue); Val.Kind := vkStr; Val.Str := was;
                    end
                    else if ((Attr(cell, 't') = '') or (Attr(cell, 't') = 'n') or (Attr(cell, 't') = 'b')) and
                      TryStrToFloat(was, worth, dots) then
                    begin
                      Val := Default(TValue); Val.Kind := vkNum; Val.Num := worth; Val.IsBool := Attr(cell, 't') = 'b';
                    end;
                end;
              end
              { an error typed into a cell is that error, not the word }
              else if (Attr(cell, 't') = 'e') and IsErrorName(vtext) then
                sh.Put(rr, cc, '=' + vtext)
              else if cached <> '' then
                sh.Put(rr, cc, cached);
              st := StrToIntDef(Attr(cell, 's'), 0);
              if (st >= 0) and (st < Length(xf)) then sh.Layout.SetStyleIndex(rr, cc, xf[st])
              else sh.Layout.SetStyleIndex(rr, cc, 0);      { plain, whatever its row or column says }
            end;
          end;
          cell := cell.NextSibling;
        end;
      end;
      row := row.NextSibling;
    end;
  end;
  for k := 0 to High(arrays) do
    with arrays[k] do
    begin
      i := Pos(':', Ref);
      if (i = 0) or not ParseRef(Copy(Ref, i + 1, MaxInt), r, c) then continue;
      { only when the formula could be read, and no monstrous block }
      if (sh.Find(Row, Col) = nil) or (sh.Find(Row, Col).Formula = nil) or (r > MaxRow) or (c > MaxCol) or
         (Int64(r - Row + 1) * (c - Col + 1) > 100000) or ((r = Row) and (c = Col)) then continue;
      PutArray(sh, Row, Col, r - Row + 1, c - Col + 1, Text, Spill);
    end;
  n := Child(root, 'mergeCells');
  if n <> nil then
  begin
    cell := n.FirstChild;
    while cell <> nil do
    begin
      if (cell.NodeType = ELEMENT_NODE) and (UTF8Encode(cell.NodeName) = 'mergeCell') then
      begin
        ref := Attr(cell, 'ref');
        i := Pos(':', ref);
        if (i > 0) and ParseRef(Copy(ref, 1, i - 1), r, c) and ParseRef(Copy(ref, i + 1, MaxInt), rr, cc) then
          sh.Layout.AddMerge(r, c, rr, cc);
      end;
      cell := cell.NextSibling;
    end;
  end;
  dval := 0;
  if dval = 1 then;
  { a split view: here, where the widths and heights are known, its places become counts of columns and rows }
  n := Child(root, 'sheetViews');
  if n <> nil then n := Child(n, 'sheetView');
  if n <> nil then n := Child(n, 'pane');
  if (n <> nil) and (Attr(n, 'state') <> 'frozen') and (Attr(n, 'state') <> 'frozenSplit') then
  begin
    sh.Layout.SplitCols := SplitCount(sh, False, StrToFloatDef(Attr(n, 'xSplit'), 0, DefaultFormatSettings) - SplitHeadW);
    sh.Layout.SplitRows := SplitCount(sh, True, StrToFloatDef(Attr(n, 'ySplit'), 0, DefaultFormatSettings) - SplitHeadH);
  end;
end;

{$I uXlsxRules.inc}

{$I uXlsxNotes.inc}

{$I uXlsxChartRead.inc}

{$I uXlsxKept.inc}
{$I uXlsxActiveX.inc}
{$I uXlsxTables.inc}
{$I uXlsxSpark.inc}
{$I uXlsxPivot.inc}
{$I uXlsxSlicer.inc}

{ what else the file holds that is not read }
const
  Unkept: array[0..5] of record Part, What: string end = (
    (Part: 'xl/timelines/'; What: 'timelines'),
    (Part: 'xl/threadedComments/'; What: 'comment threads (their text is kept as notes)'),
    (Part: 'xl/embeddings/'; What: 'objects put in from other programs'), (Part: 'xl/model/'; What: 'a data model'),
    (Part: 'xl/chartsheets/'; What: 'sheets that are a chart'), (Part: 'xl/dialogsheets/'; What: 'dialog sheets'));

function IsButtonProp(stream: TStream): Boolean;
const
  Kinds: array[0..8] of string = ('Button', 'CheckBox', 'Radio', 'Drop', 'List', 'Spin', 'Scroll', 'GBox', 'Label');
var
  text, kind: string;
begin
  Result := False;
  if (stream = nil) or (stream.Size = 0) or (stream.Size > 100000) then exit;
  SetLength(text, stream.Size);
  stream.Position := 0;
  stream.ReadBuffer(text[1], Length(text));
  stream.Position := 0;
  Result := False;
  { (not an inline list: the compiler would cut every name to the length of the first) }
  for kind in Kinds do
    if Pos('objectType="' + kind + '"', text) > 0 then Result := True;
end;

procedure ReadLeftOut(wdoc: TXMLDocument; sink: TZipSink; doc: TXMLDocument; left: TStrings; media: TStringList = nil;
  taken: TStringList = nil);
var
  n: TDOMNode;
  k, j: Integer;
begin
  if doc <> nil then
  begin
    n := doc.DocumentElement;
    exit;
  end;
  { the workbook as a whole }
  for k := 0 to sink.Names.Count - 1 do
  begin
    { pictures other than those taken along: in page headers, backgrounds and the like }
    if (Pos('xl/media/', sink.Names[k]) = 1) and (media.IndexOf(sink.Names[k]) < 0) then LeftOut(left, 'other pictures');
    if sink.Names[k] = 'xl/vbaProject.bin' then LeftOut(left, 'macros (run one with Helpers, Run Macro; they are kept when saved as .xlsm)');
    { buttons are read and kept; other controls are not }
    if (Pos('xl/ctrlProps/', sink.Names[k]) = 1) and not IsButtonProp(sink.Get(sink.Names[k])) then
      LeftOut(left, 'controls of a kind that will be LOST if the workbook is saved');
    { ActiveX controls that could not be taken along }
    if (Pos('xl/activeX/', sink.Names[k]) = 1) and (Pos('_rels/', sink.Names[k]) = 0) and
       SameText(ExtractFileExt(sink.Names[k]), '.xml') and ((taken = nil) or (taken.IndexOf(sink.Names[k]) < 0)) then
      LeftOut(left, 'ActiveX controls that will be LOST if the workbook is saved');
    { kinds of things that are not read and not written again: better said than lost without a word }
    for j := 0 to High(Unkept) do
      if (Pos(Unkept[j].Part, sink.Names[k]) = 1) and (Pos('_rels/', sink.Names[k]) = 0) then LeftOut(left, Unkept[j].What);
  end;
end;

{ the links of the workbook being read: their files, and the cells kept with them }
procedure NoteLambdaNames(wdoc: TXMLDocument);
var
  list, x: TDOMNode;
begin
  list := Child(wdoc.DocumentElement, 'definedNames');
  if list = nil then exit;
  x := list.FirstChild;
  while x <> nil do
  begin
    if (x.NodeType = ELEMENT_NODE) and (Pos('LAMBDA(', UpperCase(Copy(AllText(x), 1, 40))) > 0) then
      NoteLambdaName(Attr(x, 'name'));
    x := x.NextSibling;
  end;
end;

procedure ReadExternals(book: TWorkbook; wdoc: TXMLDocument; sink: TZipSink; rels: TStringList; const fileName: string);
var
  refs, n, eb, sd, rw, cl, x: TDOMNode;
  doc, rdoc: TXMLDocument;
  target, part, path, name, base, t, v, ref: string;
  sheets: TStringList;
  e: TExternalSheet;
  idx, r, c, k: Integer;
  made: TCell;
begin
  LinkFiles := nil;
  FreeAndNil(LinkRanges);
  LinkRanges := TStringList.Create;
  refs := Child(wdoc.DocumentElement, 'externalReferences');
  if refs = nil then exit;
  sheets := TStringList.Create;
  n := refs.FirstChild;
  while n <> nil do
  begin
    if n.NodeType = ELEMENT_NODE then
    begin
      { every link keeps its place, as formulas and names count them }
      SetLength(LinkFiles, Length(LinkFiles) + 1);
      LinkFiles[High(LinkFiles)] := 'link' + IntToStr(Length(LinkFiles));
      target := rels.Values[Attr(n, 'r:id')];
      if (target <> '') and (target[1] = '/') then target := Copy(target, 2, MaxInt) else target := 'xl/' + target;
      part := target;
      path := '';
      base := ExtractFileName(part);
      t := Copy(part, 1, Length(part) - Length(base)) + '_rels/' + base + '.rels';
      if (sink.Get(part) <> nil) and (sink.Get(t) <> nil) then
      begin
        rdoc := ParseXml(sink.Get(t));
        { newer Excel lists other addresses of the file beside the one the book is read from }
        ref := '';
        doc := ParseXml(sink.Get(part));
        if Child(doc.DocumentElement, 'externalBook') <> nil then ref := Attr(Child(doc.DocumentElement, 'externalBook'), 'r:id');
        doc.Free;
        x := rdoc.DocumentElement.FirstChild;
        while x <> nil do
        begin
          if (x.NodeType = ELEMENT_NODE) and (Attr(x, 'Id') = ref) then path := LinkPath(Attr(x, 'Target'));
          x := x.NextSibling;
        end;
        rdoc.Free;
      end;
      if path <> '' then
      begin
        name := ExtractFileName(path);
        if (path[1] <> '/') and (Pos(':', path) = 0) then path := ExpandFileName(ExtractFilePath(fileName) + path);
        LinkFiles[High(LinkFiles)] := name;
        doc := ParseXml(sink.Get(part));
        eb := Child(doc.DocumentElement, 'externalBook');
        sheets.Clear;
        if (eb <> nil) and (Child(eb, 'sheetNames') <> nil) then
        begin
          x := Child(eb, 'sheetNames').FirstChild;
          while x <> nil do
          begin
            if x.NodeType = ELEMENT_NODE then sheets.Add(Attr(x, 'val'));
            x := x.NextSibling;
          end;
        end;
        if (eb <> nil) and (Child(eb, 'definedNames') <> nil) then
        begin
          x := Child(eb, 'definedNames').FirstChild;
          while x <> nil do
          begin
            { only names that are plainly cells of one of its sheets }
            if (x.NodeType = ELEMENT_NODE) and (Attr(x, 'sheetId') = '') then
            begin
              ref := Attr(x, 'refersTo');
              if Copy(ref, 1, 1) = '=' then Delete(ref, 1, 1);
              k := Length(ref);
              while (k > 0) and (ref[k] <> '!') do Dec(k);
              if (k > 1) and (Pos('#', ref) = 0) and (Pos('(', Copy(ref, k, MaxInt)) = 0) and (Pos(',', Copy(ref, k, MaxInt)) = 0) then
              begin
                v := Copy(ref, 1, k - 1);
                if (Length(v) >= 2) and (v[1] = '''') and (v[Length(v)] = '''') then v := Copy(v, 2, Length(v) - 2)
                else v := StringReplace(v, '''', '''''', [rfReplaceAll]);
                LinkRanges.Add(IntToStr(Length(LinkFiles)) + '!' + LowerCase(Attr(x, 'name')) + '=''[' +
                  StringReplace(name, '''', '''''', [rfReplaceAll]) + ']' + v + '''!' + Copy(ref, k + 1, MaxInt));
              end;
            end;
            x := x.NextSibling;
          end;
        end;
        sd := nil;
        if (eb <> nil) and (Child(eb, 'sheetDataSet') <> nil) then sd := Child(eb, 'sheetDataSet').FirstChild;
        while sd <> nil do
        begin
          if sd.NodeType = ELEMENT_NODE then
          begin
            idx := StrToIntDef(Attr(sd, 'sheetId'), -1);
            if (idx >= 0) and (idx < sheets.Count) then
            begin
              e := book.ExternalFor(path, sheets[idx]);
              if e.Data = nil then
              begin
                e.Data := TSheet.Create;
                e.Data.SheetId := e.Id;
              end;
              rw := sd.FirstChild;
              while rw <> nil do
              begin
                cl := rw.FirstChild;
                while cl <> nil do
                begin
                  if (cl.NodeType = ELEMENT_NODE) and ParseRef(Attr(cl, 'r'), r, c) and (Child(cl, 'v') <> nil) then
                  begin
                    v := AllText(Child(cl, 'v'));
                    t := Attr(cl, 't');
                    if t = 'str' then e.Data.Put(r, c, '''' + v)
                    else if t = 'e' then
                    begin
                      made := e.Data.Put(r, c, '=' + v);
                      made.Val := ErrValueOf(ecRef);
                      made.Dirty := False;
                    end
                    else e.Data.Put(r, c, v);
                  end;
                  cl := cl.NextSibling;
                end;
                rw := rw.NextSibling;
              end;
            end;
          end;
          sd := sd.NextSibling;
        end;
        doc.Free;
      end;
    end;
    n := n.NextSibling;
  end;
  sheets.Free;
end;

{ gives the zip reader the workbook taken out of a protected file, which is never written to disk }
type
  TFromMemory = class
    Data: RawByteString;
    procedure Open(Sender: TObject; var AStream: TStream);
  end;

procedure TFromMemory.Open(Sender: TObject; var AStream: TStream);
var
  m: TMemoryStream;
begin
  m := TMemoryStream.Create;
  m.WriteBuffer(Data[1], Length(Data));
  m.Position := 0;
  AStream := m;
end;

{ the file as it lies on disk }
function FileBytes(const fileName: string): RawByteString;
var
  f: TFileStream;
begin
  f := TFileStream.Create(fileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Result, f.Size);
    if f.Size > 0 then f.ReadBuffer(Result[1], f.Size);
  finally
    f.Free;
  end;
end;

procedure LoadXlsx(book: TWorkbook; const fileName: string; leftOut: TStrings; const password: string);
var
  memory: TFromMemory;
  date1904: Boolean;
  k_: Integer;
  runs_: string;
  srels: TRelList;
  media, taken: TStringList;
  sink: TZipSink;
  uz: TUnZipper;
  wdoc, rdoc, sdoc, ssdoc, shdoc: TXMLDocument;
  n, s: TDOMNode;
  rels: TStringList;
  names, targets: TStringList;
  strings: TStringList;
  xf: TIntArray;
  dxfs: TCondList;
  i: Integer;
  target, rid: string;
  sh: TSheet;
  unread: Integer = 0;
  states: string = '';
  { the attributes of an element of the workbook, as they are to be written again }
  function Carried(const element: string; const without: array of string): string;
  var
    n: TDOMNode;
    k, j: Integer;
    name: string;
    skip: Boolean;
  begin
    Result := '';
    n := Child(wdoc.DocumentElement, element);
    if (n = nil) or (n.Attributes = nil) then exit;
    for k := 0 to n.Attributes.Length - 1 do
    begin
      name := UTF8Encode(n.Attributes[k].NodeName);
      skip := Pos(':', name) > 0;
      for j := 0 to High(without) do skip := skip or (name = without[j]);
      if not skip then Result := Result + ' ' + name + '="' + XmlEsc(UTF8Encode(n.Attributes[k].NodeValue)) + '"';
    end;
  end;

begin
  media := TStringList.Create;
  taken := TStringList.Create;
  if FormulaDialect <> fdOpen then raise Exception.Create('Excel files need the OpenFormula dialect');
  sink := TZipSink.Create;
  uz := TUnZipper.Create;
  rels := TStringList.Create;
  names := TStringList.Create;
  targets := TStringList.Create;
  strings := TStringList.Create;
  strings.CaseSensitive := True;
  memory := nil;
  wdoc := nil; rdoc := nil; sdoc := nil; ssdoc := nil;
  try
    uz.FileName := fileName;
    uz.OnCreateStream := @sink.OnCreate;
    uz.OnDoneStream := @sink.OnDone;
    book.FilePassword := '';
    if IsEncryptedFile(fileName) then
    begin
      memory := TFromMemory.Create;
      memory.Data := DecryptPackage(FileBytes(fileName), password);
      book.FilePassword := password;
      uz.OnOpenInputStream := @memory.Open;
    end;
    uz.UnZipAllFiles;
    if sink.Get('xl/workbook.xml') = nil then raise Exception.Create('Not an Excel workbook (no xl/workbook.xml)');
    wdoc := ParseXml(sink.Get('xl/workbook.xml'));
    if sink.Get('xl/_rels/workbook.xml.rels') <> nil then
    begin
      rdoc := ParseXml(sink.Get('xl/_rels/workbook.xml.rels'));
      n := rdoc.DocumentElement.FirstChild;
      while n <> nil do
      begin
        if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'Relationship') then
          rels.Values[Attr(n, 'Id')] := Attr(n, 'Target');
        n := n.NextSibling;
      end;
    end;
    RichStrings.Clear;
    if sink.Get('xl/sharedStrings.xml') <> nil then
    begin
      ssdoc := ParseXml(sink.Get('xl/sharedStrings.xml'));
      n := ssdoc.DocumentElement.FirstChild;
      while n <> nil do
      begin
        if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'si') then
        begin
          k_ := strings.Add(SiText(n, @runs_));
          if runs_ <> '' then RichStrings.Values[IntToStr(k_)] := runs_;
        end;
        n := n.NextSibling;
      end;
    end;
    s := Child(wdoc.DocumentElement, 'sheets');
    if s <> nil then
    begin
      n := s.FirstChild;
      while n <> nil do
      begin
        if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'sheet') then
        begin
          names.Add(Attr(n, 'name'));
          if Attr(n, 'state') = 'hidden' then states := states + '1'
          else if Attr(n, 'state') = 'veryHidden' then states := states + '2'
          else states := states + '0';
          rid := Attr(n, 'r:id');
          target := rels.Values[rid];
          if (target <> '') and (target[1] = '/') then target := Copy(target, 2, MaxInt) else target := 'xl/' + target;
          targets.Add(target);
        end;
        n := n.NextSibling;
      end;
    end;
    if names.Count = 0 then raise Exception.Create('The workbook has no sheet');
    book.BaseFile := ExpandFileName(fileName);
    ReadExternals(book, wdoc, sink, rels, ExpandFileName(fileName));
    book.Macros := '';
    if sink.Get('xl/vbaProject.bin') <> nil then
      SetString(book.Macros, PAnsiChar(sink.Get('xl/vbaProject.bin').Memory), sink.Get('xl/vbaProject.bin').Size);
    book.CodeName := '';
    if Child(wdoc.DocumentElement, 'workbookPr') <> nil then book.CodeName := Attr(Child(wdoc.DocumentElement, 'workbookPr'), 'codeName');
    book.XlSharing := Carried('fileSharing', []);
    book.XlBookPr := Carried('workbookPr', ['codeName', 'date1904']);
    book.XlProtection := Carried('workbookProtection', []);
    { (without calcId Excel works everything out afresh, as it should for a file saved here) }
    book.XlCalc := Carried('calcPr', ['calcId']);
    book.XlCoreProps := '';
    book.XlCustomProps := '';
    if sink.Get('docProps/core.xml') <> nil then
      SetString(book.XlCoreProps, PAnsiChar(sink.Get('docProps/core.xml').Memory), sink.Get('docProps/core.xml').Size);
    if sink.Get('docProps/custom.xml') <> nil then
      SetString(book.XlCustomProps, PAnsiChar(sink.Get('docProps/custom.xml').Memory), sink.Get('docProps/custom.xml').Size);
    date1904 := False;
    s := Child(wdoc.DocumentElement, 'workbookPr');
    if s <> nil then date1904 := (Attr(s, 'date1904') = '1') or (Attr(s, 'date1904') = 'true');
    { the numbers are kept as they are; what reads them as dates counts from there }
    book.Date1904 := date1904;
    book.Activate;
    while book.Count > 1 do book.Delete(book[book.Count - 1]);
    book[0].Clear;
    book[0].Layout.Clear;
    book.Styles.Clear;
    book.AnyName := True;
    for i := 0 to names.Count - 1 do
    begin
      if i = 0 then
      begin
        if not book.Rename(book[0], names[0]) then book.Rename(book[0], 'Sheet1');
      end
      else
      begin
        sh := book.Add(names[i]);
        if sh = nil then book.Add('');
      end;
    end;
    book.AnyName := False;
    SetLength(xf, 0);
  dxfs := nil;
    ResetColors;
    if sink.Get('xl/theme/theme1.xml') <> nil then
    begin
      sdoc := ParseXml(sink.Get('xl/theme/theme1.xml'));
      try
        ReadTheme(sdoc);
      finally
        FreeAndNil(sdoc);
      end;
    end;
    if sink.Get('xl/styles.xml') <> nil then
    begin
      sdoc := ParseXml(sink.Get('xl/styles.xml'));
      xf := ReadStyles(sdoc, book.Styles);
      dxfs := ReadDxfs(sdoc);
    end;
    { names defined by a LAMBDA are called like functions: the cells' formulas have to know them }
    NoteLambdaNames(wdoc);
    for i := 0 to names.Count - 1 do
    begin
      if sink.Get(targets[i]) = nil then continue;
      shdoc := ParseXml(sink.Get(targets[i]));
      try
        book[i].Layout.Clear;
        ReadSheet(book[i], shdoc, strings, xf, unread,
          (Pos(' iterate="1"', book.XlCalc) > 0) or (Pos(' iterate="true"', book.XlCalc) > 0));
        if Child(shdoc.DocumentElement, 'sheetPr') <> nil then
          book[i].Layout.CodeName := Attr(Child(shdoc.DocumentElement, 'sheetPr'), 'codeName');
        ReadSheetConds(book[i], shdoc, dxfs, leftOut);
        ReadSheetValidations(book[i], shdoc, leftOut);
        ReadLeftOut(wdoc, sink, shdoc, leftOut);
        ReadPage(book[i].Layout, shdoc);
        ReadAutoFilter(book[i], shdoc, leftOut);
        srels := PartRels(sink, targets[i]);
        ReadLinks(book, book[i], shdoc, srels, leftOut);
        ReadTables(book[i], sink, srels, leftOut);
        ReadSparks(book, book[i], shdoc);
        ReadPictures(book[i], sink, targets[i], shdoc, srels, media, leftOut);
        ReadComments(book[i], sink, targets[i]);
        ReadButtons(book[i], sink, targets[i]);
        ReadControls(book[i], sink, targets[i], shdoc, srels, taken, media, leftOut);
      finally
        shdoc.Free;
      end;
    end;
    ReadLeftOut(wdoc, sink, nil, leftOut, media, taken);


    if (unread > 0) and (leftOut <> nil) then
      leftOut.Add('formulas that cannot be read (their last results are kept as plain values)=' + IntToStr(unread));
    { after the sheets, as reading one clears its layout }
    for i := 0 to book.Count - 1 do
      if i < Length(states) then book[i].Layout.Visibility := Ord(states[i + 1]) - Ord('0');
    s := Child(Child(wdoc.DocumentElement, 'bookViews'), 'workbookView');
    if s <> nil then
    begin
      i := StrToIntDef(Attr(s, 'activeTab'), 0);
      if (i >= 0) and (i < book.Count) then book[i].Layout.ActiveTab := True;
    end;
    DropSlicerNames(sink, wdoc);
    ReadNames(book, wdoc, leftOut);
    ReadPivots(book, sink, targets, leftOut);
    ReadSlicers(book, sink, wdoc, targets, leftOut);
    for i := 0 to names.Count - 1 do ReadSheetCharts(book, book[i], sink, targets[i]);
  finally
    media.Free;
    taken.Free;
    sdoc.Free;
    ssdoc.Free;
    rdoc.Free;
    wdoc.Free;
    strings.Free;
    targets.Free;
    names.Free;
    rels.Free;
    uz.Free;
    memory.Free;
    sink.Free;
  end;
  LinkFiles := nil;
  FreeAndNil(LinkRanges);
end;

initialization
  RichStrings := TStringList.Create;
finalization
  RichStrings.Free;
end.

