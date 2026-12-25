unit uJsonExport;
{$mode objfpc}{$H+}
{ A range of a sheet as JSON: an array with an object for each row.  Values, not formulas: numbers and TRUE/FALSE as such,
  a cell formatted as a date or time as "2026-12-25" or "13:30:00", an empty cell or an error as null.  The properties are
  named from a row of column headings, or else by the columns' letters. }

interface

uses uSheet;

{ the block that holds all the sheet's filled cells; False when there are none }
function FilledRange(sh: TSheet; out r1, c1, r2, c2: Integer): Boolean;

{ whether the first row of the range reads like column headings: text where anything, with rows below it }
function HasHeadings(sh: TSheet; r1, c1, r2, c2: Integer): Boolean;

{ the rows r1..r2 of columns c1..c2 (from 1).  Rows with nothing in them, and rows a filter hides, are left out.
  count is the number of objects written }
function RangeToJson(sh: TSheet; r1, c1, r2, c2: Integer; headings: Boolean; out count: Integer): string;

implementation

uses Classes, SysUtils, uLimits, uFormula, uStyles, uNumFmt, uDates, uFilter, uCsv;

type
  TKind = (jkNull, jkText, jkNumber, jkBool);

function ValueOf(sh: TSheet; r, c: Integer; out num: Double; out text: string): TKind;
var
  cell: TCell;
  v: TValue;
begin
  num := 0;
  text := '';
  cell := sh.Find(r, c);
  if cell = nil then exit(jkNull);
  if cell.Formula <> nil then
  begin
    v := cell.Val;
    case v.Kind of
      vkStr: begin text := v.Str; exit(jkText); end;
      vkNum:
        begin
          num := v.Num;
          if v.IsBool then exit(jkBool);
          exit(jkNumber);
        end;
    else
      exit(jkNull);
    end;
  end;
  if cell.Raw = '' then exit(jkNull);
  if IsNumberLiteral(cell.Raw, num) then exit(jkNumber);
  text := CellText(sh, r, c, False);
  Result := jkText;
end;

function Quoted(const s: string): string;
var
  i: Integer;
begin
  Result := '"';
  for i := 1 to Length(s) do
    case s[i] of
      '"': Result := Result + '\"';
      '\': Result := Result + '\\';
      #8: Result := Result + '\b';
      #9: Result := Result + '\t';
      #10: Result := Result + '\n';
      #12: Result := Result + '\f';
      #13: Result := Result + '\r';
      #0..#7, #11, #14..#31: Result := Result + '\u' + LowerCase(IntToHex(Ord(s[i]), 4));
    else
      Result := Result + s[i];
    end;
  Result := Result + '"';
end;

function Number(d: Double): string;
var
  f: TFormatSettings;
begin
  f := DefaultFormatSettings;
  f.DecimalSeparator := '.';
  Result := FloatToStrF(d, ffGeneral, 15, 0, f);
end;

{ the date or time a number formatted as one stands for; '' when it is not one }
function DateText(sh: TSheet; r, c: Integer; d: Double): string;
var
  code, day_: string;
  days, secs, y, m, dd: Integer;
begin
  Result := '';
  code := sh.Layout.Styles.Get(sh.Layout.StyleIndex(r, c)).NumFmt;
  { (a length of time, [h]:mm, stays a number) }
  if (code = '') or (d < 0) or (d >= 2958466) or not IsDateCode(code) or (Pos('[h', LowerCase(code)) > 0) or
     (Pos('[m', LowerCase(code)) > 0) or (Pos('[s', LowerCase(code)) > 0) then exit;
  days := Trunc(d);
  secs := Round((d - days) * 86400);
  if secs >= 86400 then
  begin
    Inc(days);
    secs := 0;
  end;
  day_ := '';
  if days > 0 then
  begin
    if not SerialToDate(days, y, m, dd) then exit;
    day_ := Format('%.4d-%.2d-%.2d', [y, m, dd]);
  end;
  if (secs = 0) and (day_ <> '') then exit(day_);
  Result := Format('%.2d:%.2d:%.2d', [secs div 3600, secs div 60 mod 60, secs mod 60]);
  if day_ <> '' then Result := day_ + 'T' + Result;
end;

type
  TBlockOf = record R1, C1, R2, C2: Integer; end;
  PBlockOf = ^TBlockOf;

procedure Widen(cell: TCell; data: Pointer);
begin
  if cell.Raw = '' then exit;
  with PBlockOf(data)^ do
  begin
    if (R1 = 0) or (cell.Row < R1) then R1 := cell.Row;
    if (C1 = 0) or (cell.Col < C1) then C1 := cell.Col;
    if cell.Row > R2 then R2 := cell.Row;
    if cell.Col > C2 then C2 := cell.Col;
  end;
end;

function FilledRange(sh: TSheet; out r1, c1, r2, c2: Integer): Boolean;
var
  b: TBlockOf;
begin
  b := Default(TBlockOf);
  sh.EachCell(@Widen, @b);
  r1 := b.R1; c1 := b.C1; r2 := b.R2; c2 := b.C2;
  Result := b.R1 > 0;
end;

function HasHeadings(sh: TSheet; r1, c1, r2, c2: Integer): Boolean;
var
  c, texts: Integer;
  num: Double;
  text: string;
begin
  if r2 <= r1 then exit(False);
  texts := 0;
  for c := c1 to c2 do
    case ValueOf(sh, r1, c, num, text) of
      jkText: if text <> '' then Inc(texts);
      jkNumber:
        { a date may head a column (the months across a sheet); a plain number says there are no headings }
        if DateText(sh, r1, c, num) = '' then exit(False) else Inc(texts);
      jkBool: exit(False);
    end;
  Result := texts > 0;
end;

function RangeToJson(sh: TSheet; r1, c1, r2, c2: Integer; headings: Boolean; out count: Integer): string;
var
  names: array of string;
  used: TStringList;
  r, c, k, first: Integer;
  num: Double;
  text, name, value, line: string;
  any: Boolean;
  out_: TStringStream;
begin
  count := 0;
  SetLength(names, c2 - c1 + 1);
  used := TStringList.Create;
  out_ := TStringStream.Create('');
  try
    used.CaseSensitive := True;
    for c := c1 to c2 do
    begin
      name := '';
      if headings then
        case ValueOf(sh, r1, c, num, text) of
          jkText: name := Trim(text);
          jkNumber:
            begin
              name := DateText(sh, r1, c, num);
              if name = '' then name := Number(num);
            end;
          jkBool: if num <> 0 then name := 'TRUE' else name := 'FALSE';
        end;
      if name = '' then name := ColName(c);
      { an object can have a property only once }
      text := name;
      k := 1;
      while used.IndexOf(text) >= 0 do
      begin
        Inc(k);
        text := name + '_' + IntToStr(k);
      end;
      used.Add(text);
      names[c - c1] := Quoted(text);
    end;
    out_.WriteString('[');
    first := r1;
    if headings then Inc(first);
    for r := first to r2 do
    begin
      if FilteredOut(sh, r) then continue;
      line := '';
      any := False;
      for c := c1 to c2 do
      begin
        case ValueOf(sh, r, c, num, text) of
          jkText:
            begin
              value := Quoted(text);
              any := True;
            end;
          jkNumber:
            begin
              value := DateText(sh, r, c, num);
              if value = '' then value := Number(num) else value := Quoted(value);
              any := True;
            end;
          jkBool:
            begin
              if num <> 0 then value := 'true' else value := 'false';
              any := True;
            end;
        else
          value := 'null';
        end;
        if c > c1 then line := line + ', ';
        line := line + names[c - c1] + ': ' + value;
      end;
      if not any then continue;
      if count > 0 then out_.WriteString(',');
      out_.WriteString(#10'  {' + line + '}');
      Inc(count);
    end;
    if count > 0 then out_.WriteString(#10);
    out_.WriteString(']'#10);
    Result := out_.DataString;
  finally
    out_.Free;
    used.Free;
  end;
end;

end.
