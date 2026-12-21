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

uses DOM, XMLRead, Zipper, zstream, Math, uLimits, uFormula, uDates;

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

function CellXml(cell: TCell): string;
var
  d: Double;
  v: TValue;
  attr, body: string;
begin
  attr := '';
  body := '';
  if cell.Formula <> nil then
  begin
    attr := ' table:formula="of:' + XmlEsc(cell.Formula.FileText) + '"';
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

procedure WriteSheet(m: TStream; sh: TSheet; const name: string);
var
  cells: TList;
  i, r, c, lastRow, lastCol, maxc: Integer;
  cell: TCell;
  row: string;

  procedure EmptyCells(n: Integer);
  begin
    if n = 1 then row := row + '<table:table-cell/>'
    else if n > 1 then row := row + '<table:table-cell table:number-columns-repeated="' + IntToStr(n) + '"/>';
  end;

begin
  cells := TList.Create;
  try
    sh.EachCell(@CollectAll, cells);
    cells.Sort(@ByRowCol);
    maxc := 1;
    for i := 0 to cells.Count - 1 do
      if TCell(cells[i]).Col > maxc then maxc := TCell(cells[i]).Col;
    PutString(m, '<table:table table:name="' + XmlEsc(name) + '">'#10);
    PutString(m, '<table:table-column table:number-columns-repeated="' + IntToStr(maxc) + '"/>'#10);
    lastRow := 0;
    i := 0;
    while i < cells.Count do
    begin
      r := TCell(cells[i]).Row;
      if r > lastRow + 1 then
        PutString(m, '<table:table-row table:number-rows-repeated="' + IntToStr(r - lastRow - 1) + '"><table:table-cell/></table:table-row>'#10);
      row := '';
      lastCol := 0;
      while (i < cells.Count) and (TCell(cells[i]).Row = r) do
      begin
        cell := TCell(cells[i]);
        c := cell.Col;
        EmptyCells(c - lastCol - 1);
        row := row + CellXml(cell);
        lastCol := c;
        Inc(i);
      end;
      PutString(m, '<table:table-row>' + row + '</table:table-row>'#10);
      lastRow := r;
    end;
    PutString(m, '</table:table>'#10);
  finally
    cells.Free;
  end;
end;

procedure SaveOds(book: TWorkbook; const fileName: string);
var
  mc, mm, mmime, ms: TMemoryStream;
  z: TZipper;
  i: Integer;
begin
  mc := TMemoryStream.Create;
  mm := TMemoryStream.Create;
  mmime := TMemoryStream.Create;
  ms := TMemoryStream.Create;
  z := TZipper.Create;
  try
    PutString(mmime, Mime);
    PutString(mc,
      '<?xml version="1.0" encoding="UTF-8"?>'#10 +
      '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"' +
      ' xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"' +
      ' xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"' +
      ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"' +
      ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"' +
      ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"' +
      ' xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"' +
      ' office:version="1.2">'#10 +
      '<office:body><office:spreadsheet>'#10);
    for i := 0 to book.Count - 1 do WriteSheet(mc, book[i], book.Names[i]);
    PutString(mc, '</office:spreadsheet></office:body></office:document-content>'#10);
    PutString(ms,
      '<?xml version="1.0" encoding="UTF-8"?>'#10 +
      '<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.2">' +
      '<office:styles/></office:document-styles>'#10);
    PutString(mm,
      '<?xml version="1.0" encoding="UTF-8"?>'#10 +
      '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'#10 +
      ' <manifest:file-entry manifest:full-path="/" manifest:media-type="' + Mime + '"/>'#10 +
      ' <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'#10 +
      ' <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'#10 +
      '</manifest:manifest>'#10);
    mmime.Position := 0;
    mm.Position := 0;
    mc.Position := 0;
    ms.Position := 0;
    z.Entries.AddFileEntry(mmime, 'mimetype').CompressionLevel := clnone;
    z.Entries.AddFileEntry(mm, 'META-INF/manifest.xml');
    z.Entries.AddFileEntry(mc, 'content.xml');
    z.Entries.AddFileEntry(ms, 'styles.xml');
    if FileExists(fileName) then DeleteFile(fileName);
    z.SaveToFile(fileName);
  finally
    z.Free;
    mc.Free;
    mm.Free;
    mmime.Free;
    ms.Free;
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

{ the raw text a cell is stored as ('' for an empty cell) }
function CellRaw(cn: TDOMNode): string;
var
  vt, f, txt, v: string;
begin
  Result := '';
  vt := Attr(cn, 'office:value-type');
  f := Attr(cn, 'table:formula');
  if (Copy(f, 1, 4) = 'of:=') then exit(Copy(f, 4, MaxInt));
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

procedure ReadCells(sh: TSheet; rowNode: TDOMNode; r: Integer);
var
  cn: TDOMNode;
  col, crep, j: Integer;
  raw, nm: string;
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
      if raw <> '' then
      begin
        if crep > 1000 then crep := 1;                 { a long run of the same cell: the first only }
        for j := 0 to crep - 1 do
          if (col + 1 + j <= MaxCol) and (r <= MaxRow) then sh.Put(r, col + 1 + j, raw);
      end;
      Inc(col, crep);
    end;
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

procedure ReadRows(sh: TSheet; parent: TDOMNode; var row: Integer);
var
  n: TDOMNode;
  nm: string;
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
      if RowHasContent(n) then
        for i := 0 to Min(rrep, 1000) - 1 do ReadCells(sh, n, row + 1 + i);
      Inc(row, rrep);
    end
    else if (nm = 'table:table-header-rows') or (nm = 'table:table-row-group') or (nm = 'table:table-rows') then
      ReadRows(sh, n, row);
    n := n.NextSibling;
  end;
end;

procedure LoadOds(book: TWorkbook; const fileName: string);
var
  sink: TZipSink;
  uz: TUnZipper;
  doc: TXMLDocument;
  ss, n: TDOMNode;
  tables: TList;
  names: TStringList;
  i, row: Integer;
  name: string;
  sh: TSheet;
begin
  if FormulaDialect <> fdOpen then raise Exception.Create('OpenDocument needs the OpenFormula dialect');
  sink := TZipSink.Create;
  uz := TUnZipper.Create;
  tables := TList.Create;
  names := TStringList.Create;
  doc := nil;
  try
    uz.FileName := fileName;
    uz.OnCreateStream := @sink.OnCreate;
    uz.OnDoneStream := @sink.OnDone;
    uz.UnZipAllFiles;
    if sink.Get('content.xml') = nil then raise Exception.Create('Not an OpenDocument file (no content.xml)');
    ReadXMLFile(doc, sink.Get('content.xml'));
    ss := doc.DocumentElement.FindNode('office:body');
    if ss <> nil then ss := ss.FindNode('office:spreadsheet');
    if ss = nil then raise Exception.Create('Not an OpenDocument spreadsheet');
    n := ss.FirstChild;
    while n <> nil do
    begin
      if (n.NodeType = ELEMENT_NODE) and (UTF8Encode(n.NodeName) = 'table:table') then
      begin
        tables.Add(n);
        names.Add(Attr(n, 'table:name'));
      end;
      n := n.NextSibling;
    end;
    if tables.Count = 0 then raise Exception.Create('The file has no sheet');
    { an empty workbook of the sheets of the file first (formulas may name any sheet), then the cells }
    while book.Count > 1 do book.Delete(book[book.Count - 1]);
    book[0].Clear;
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
    for i := 0 to tables.Count - 1 do
    begin
      row := 0;
      ReadRows(book[i], TDOMNode(tables[i]), row);
    end;
  finally
    doc.Free;
    names.Free;
    tables.Free;
    uz.Free;
    sink.Free;
  end;
end;

end.
