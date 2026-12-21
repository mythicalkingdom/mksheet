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

{ The helper interface: another program (a script, an assistant, a test) drives a workbook
  with JSON requests, one per line:

    {"id":1,"method":"set","params":{"sheet":"Sheet1","cell":"A1","text":"=SUM(B1:B3)"}}
    {"id":1,"ok":true,"result":{"cells":1}}

  Methods: new, open, save, sheets, add_sheet, get, set, range, set_range, recalc, csv.
  An error answers {"id":..,"ok":false,"error":"..."}.  Needs FormulaDialect = fdOpen. }
unit uHelper;
{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uWorkbook, uCalc;

type
  THelperSession = class
  private
    FBook: TWorkbook;
    FCalc: TCalc;
    procedure Reset;
  public
    constructor Create;
    destructor Destroy; override;
    { one request line in, one answer line out }
    function Handle(const request: string): string;
    property Book: TWorkbook read FBook;
  end;

implementation

uses fpjson, jsonparser, uLimits, uFormula, uStyles, uCsv, uOds, uXlsx;

constructor THelperSession.Create;
begin
  inherited Create;
  Reset;
end;

destructor THelperSession.Destroy;
begin
  FCalc.Free;
  FBook.Free;
  inherited Destroy;
end;

procedure THelperSession.Reset;
begin
  FCalc.Free;
  FCalc := nil;
  FBook.Free;
  FBook := TWorkbook.Create;
  FBook.Add('Sheet1');
  FCalc := TCalc.CreateBook(FBook);
end;

function ColNumber(const s: string; var i: Integer): Integer;
begin
  Result := 0;
  while (i <= Length(s)) and (UpCase(s[i]) in ['A'..'Z']) do
  begin
    Result := Result * 26 + Ord(UpCase(s[i])) - 64;
    Inc(i);
  end;
end;

function ParseCell(const s: string; out r, c: Integer): Boolean;
var
  i: Integer;
  t: string;
begin
  t := StringReplace(Trim(s), '$', '', [rfReplaceAll]);
  i := 1;
  c := ColNumber(t, i);
  r := StrToIntDef(Copy(t, i, 12), 0);
  Result := (c >= 1) and (c <= MaxCol) and (r >= 1) and (r <= MaxRow);
end;

function ParseRange(const s: string; out r1, c1, r2, c2: Integer): Boolean;
var
  p: Integer;
begin
  p := Pos(':', s);
  if p = 0 then
  begin
    Result := ParseCell(s, r1, c1);
    r2 := r1;
    c2 := c1;
    exit;
  end;
  Result := ParseCell(Copy(s, 1, p - 1), r1, c1) and ParseCell(Copy(s, p + 1, MaxInt), r2, c2);
  if Result then
  begin
    if r2 < r1 then begin p := r1; r1 := r2; r2 := p; end;
    if c2 < c1 then begin p := c1; c1 := c2; c2 := p; end;
  end;
end;

function CellName(r, c: Integer): string;
begin
  Result := ColName(c) + IntToStr(r);
end;

function NumberJson(d: Double): TJSONData;
begin
  if (Frac(d) = 0) and (Abs(d) < 1e15) then Result := TJSONInt64Number.Create(Trunc(d))
  else Result := TJSONFloatNumber.Create(d);
end;

function ValueJson(sh: TSheet; r, c: Integer): TJSONData;
var
  cell: TCell;
  v: TValue;
  d: Double;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or ((cell.Formula = nil) and (cell.Raw = '')) then exit(TJSONNull.Create);
  if cell.Formula <> nil then
  begin
    v := cell.Val;
    if v.Kind = vkNum then
    begin
      if v.IsBool then Result := TJSONBoolean.Create(v.Num <> 0) else Result := NumberJson(v.Num);
    end
    else if v.Kind = vkStr then Result := TJSONString.Create(v.Str)
    else Result := TJSONString.Create(ErrText(v));
    exit;
  end;
  if IsNumberLiteral(cell.Raw, d) then begin Result := NumberJson(d); exit; end;
  Result := TJSONString.Create(CellText(sh, r, c, False));
end;

function SheetOf(book: TWorkbook; p: TJSONObject): TSheet;
var
  n: string;
begin
  n := p.Get('sheet', '');
  if n = '' then Result := book[0] else Result := book.Find(n);
  if Result = nil then raise Exception.Create('no such sheet: ' + n);
end;

function Describe(sh: TSheet; r, c: Integer): TJSONObject;
var
  cell: TCell;
begin
  Result := TJSONObject.Create;
  Result.Add('cell', CellName(r, c));
  Result.Add('value', ValueJson(sh, r, c));
  Result.Add('shown', CellText(sh, r, c, True));
  cell := sh.Find(r, c);
  if cell = nil then Result.Add('text', '')
  else if cell.Formula <> nil then Result.Add('text', cell.Raw)
  else Result.Add('text', CellText(sh, r, c, False));
end;

procedure SetEntry(sh: TSheet; r, c: Integer; const text: string);
var
  fmt, raw: string;
  st: TCellStyle;
begin
  if text = '' then begin sh.Put(r, c, ''); exit; end;
  raw := EntryToRaw(text, True, True, fmt);
  sh.Put(r, c, raw);
  if fmt <> '' then
  begin
    st := sh.Layout.StyleOf(r, c);
    st.NumFmt := fmt;
    sh.Layout.SetStyle(r, c, st);
  end;
end;

function Extension(const f: string): string;
begin
  Result := LowerCase(ExtractFileExt(f));
end;

function Sep(const f: string): Char;
begin
  if Extension(f) = '.tsv' then Result := #9 else Result := ',';
end;

function THelperSession.Handle(const request: string): string;
var
  req, p, res, ans: TJSONObject;
  data: TJSONData;
  method, f, rng: string;
  sh: TSheet;
  r, c, r1, c1, r2, c2, n, i, j: Integer;
  rows, row, names: TJSONArray;
  txt: TStringList;
  idv: TJSONData;
begin
  ans := TJSONObject.Create;
  req := nil;
  try
    try
      data := GetJSON(request);
      if not (data is TJSONObject) then
      begin
        data.Free;
        raise Exception.Create('the request must be a JSON object');
      end;
      req := TJSONObject(data);
      idv := req.Find('id');
      if idv <> nil then ans.Add('id', idv.Clone);
      method := req.Get('method', '');
      p := req.Find('params', jtObject) as TJSONObject;
      if p = nil then p := TJSONObject.Create;
      res := TJSONObject.Create;
      try
        if method = 'new' then
        begin
          Reset;
          res.Add('sheets', 1);
        end
        else if method = 'open' then
        begin
          f := p.Get('path', '');
          if not FileExists(f) then raise Exception.Create('no such file: ' + f);
          Reset;
          if Extension(f) = '.ods' then LoadOds(FBook, f)
          else if Extension(f) = '.xlsx' then LoadXlsx(FBook, f)
          else if (Extension(f) = '.csv') or (Extension(f) = '.tsv') or (Extension(f) = '.txt') then
          begin
            txt := TStringList.Create;
            try
              txt.LoadFromFile(f);
              LoadCsvText(FBook[0], txt.Text, DefaultCsvOptions);
            finally
              txt.Free;
            end;
          end
          else raise Exception.Create('unknown file type: ' + f);
          FCalc.Recalc;
          res.Add('sheets', FBook.Count);
        end
        else if method = 'save' then
        begin
          f := p.Get('path', '');
          FCalc.Recalc;
          if Extension(f) = '.ods' then SaveOds(FBook, f)
          else if Extension(f) = '.xlsx' then SaveXlsx(FBook, f)
          else if (Extension(f) = '.csv') or (Extension(f) = '.tsv') then
          begin
            txt := TStringList.Create;
            try
              txt.Text := SheetToCsv(SheetOf(FBook, p), Sep(f), p.Get('shown', False));
              txt.SaveToFile(f);
            finally
              txt.Free;
            end;
          end
          else raise Exception.Create('unknown file type: ' + f);
          res.Add('path', f);
        end
        else if method = 'sheets' then
        begin
          names := TJSONArray.Create;
          for i := 0 to FBook.Count - 1 do names.Add(FBook.Names[i]);
          res.Add('sheets', names);
        end
        else if method = 'add_sheet' then
        begin
          if FBook.Add(p.Get('name', '')) = nil then raise Exception.Create('the sheet name is taken or not usable');
          res.Add('sheets', FBook.Count);
        end
        else if method = 'get' then
        begin
          sh := SheetOf(FBook, p);
          if not ParseCell(p.Get('cell', ''), r, c) then raise Exception.Create('bad cell address');
          FCalc.RecalcChanged;
          res.Free;
          res := Describe(sh, r, c);
        end
        else if method = 'set' then
        begin
          sh := SheetOf(FBook, p);
          if not ParseCell(p.Get('cell', ''), r, c) then raise Exception.Create('bad cell address');
          SetEntry(sh, r, c, p.Get('text', ''));
          FCalc.RecalcChanged;
          res.Free;
          res := Describe(sh, r, c);
        end
        else if method = 'range' then
        begin
          sh := SheetOf(FBook, p);
          rng := p.Get('range', '');
          if not ParseRange(rng, r1, c1, r2, c2) then raise Exception.Create('bad range');
          if Int64(r2 - r1 + 1) * (c2 - c1 + 1) > 1000000 then raise Exception.Create('the range is too large');
          FCalc.RecalcChanged;
          rows := TJSONArray.Create;
          for i := r1 to r2 do
          begin
            row := TJSONArray.Create;
            for j := c1 to c2 do row.Add(ValueJson(sh, i, j));
            rows.Add(row);
          end;
          res.Add('values', rows);
        end
        else if method = 'set_range' then
        begin
          sh := SheetOf(FBook, p);
          if not ParseCell(p.Get('cell', ''), r, c) then raise Exception.Create('bad cell address');
          rows := p.Find('values', jtArray) as TJSONArray;
          if rows = nil then raise Exception.Create('values must be an array of rows');
          n := 0;
          for i := 0 to rows.Count - 1 do
          begin
            if rows[i].JSONType <> jtArray then raise Exception.Create('values must be an array of rows');
            row := TJSONArray(rows[i]);
            for j := 0 to row.Count - 1 do
              if (r + i <= MaxRow) and (c + j <= MaxCol) then
              begin
                if row[j].JSONType = jtNull then SetEntry(sh, r + i, c + j, '')
                else if row[j].JSONType = jtNumber then SetEntry(sh, r + i, c + j, row[j].AsString)
                else if row[j].JSONType = jtBoolean then SetEntry(sh, r + i, c + j, UpperCase(row[j].AsString))
                else SetEntry(sh, r + i, c + j, row[j].AsString);
                Inc(n);
              end;
          end;
          FCalc.RecalcChanged;
          res.Add('cells', n);
        end
        else if method = 'recalc' then
        begin
          FCalc.Recalc;
        end
        else if method = 'csv' then
        begin
          sh := SheetOf(FBook, p);
          FCalc.RecalcChanged;
          if p.Find('range') <> nil then
          begin
            if not ParseRange(p.Get('range', ''), r1, c1, r2, c2) then raise Exception.Create('bad range');
            res.Add('csv', RangeToCsv(sh, r1, c1, r2, c2, ',', p.Get('shown', False)));
          end
          else
            res.Add('csv', SheetToCsv(sh, ',', p.Get('shown', False)));
        end
        else
          raise Exception.Create('unknown method: ' + method);
        ans.Add('ok', True);
        ans.Add('result', res);
        res := nil;
      finally
        res.Free;
        if req.Find('params') = nil then p.Free;
      end;
    except
      on e: Exception do
      begin
        ans.Clear;
        if (req <> nil) and (req.Find('id') <> nil) then ans.Add('id', req.Find('id').Clone);
        ans.Add('ok', False);
        ans.Add('error', e.Message);
      end;
    end;
    Result := ans.AsJSON;
  finally
    req.Free;
    ans.Free;
  end;
end;

end.
