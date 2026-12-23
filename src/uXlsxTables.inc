{ Excel tables: the parts xl/tables/tableN.xml (included by uXlsx) }

{ a column name may hold line ends, which a file writes as _x000A_ }
function TableNameIn(const s: string): string;
begin
  Result := StringReplace(s, '_x000d_', #13, [rfReplaceAll, rfIgnoreCase]);
  Result := StringReplace(Result, '_x000a_', #10, [rfReplaceAll, rfIgnoreCase]);
  Result := StringReplace(Result, '_x0009_', #9, [rfReplaceAll, rfIgnoreCase]);
end;

function TableNameOut(const s: string): string;
begin
  Result := StringReplace(XmlEsc(s), '&#13;', '_x000d_', [rfReplaceAll]);
  Result := StringReplace(Result, #13, '_x000d_', [rfReplaceAll]);
  Result := StringReplace(Result, #10, '_x000a_', [rfReplaceAll]);
  Result := StringReplace(Result, #9, '_x0009_', [rfReplaceAll]);
end;

{ what the column's cell in the totals row is: Excel refuses a file that does not say the same in both places }
function TotalsAttrs(book: TWorkbook; sh: TSheet; const d: TTableDef; col: Integer; out inner: string): string;
const
  Codes: array[0..7] of Integer = (101, 102, 103, 104, 105, 107, 109, 110);
  Names: array[0..7] of string = ('average', 'countNums', 'count', 'max', 'min', 'stdDev', 'sum', 'var');
var
  cell: TCell;
  p: Char;
  text, f, want: string;
  i: Integer;
  value: Double;
begin
  Result := '';
  inner := '';
  cell := sh.Find(d.R2, d.C1 + col);
  if cell = nil then exit;
  if cell.Formula <> nil then
  begin
    f := OpenToExcelFormula(Copy(book.TableFormula(sh, cell, False), 2, MaxInt));
    for i := 0 to 7 do
    begin
      want := 'SUBTOTAL(' + IntToStr(Codes[i]) + ',' + d.Name + '[' + d.Columns[col].Name + '])';
      if SameText(f, want) then exit(' totalsRowFunction="' + Names[i] + '"');
    end;
    inner := '<totalsRowFormula>' + XmlEsc(f) + '</totalsRowFormula>';
    Result := ' totalsRowFunction="custom"';
  end
  else if TextOf(cell, p, text) then
  begin
    if text <> '' then Result := ' totalsRowLabel="' + TableNameOut(text) + '"';
  end
  else if IsNumberLiteral(cell.Raw, value) then
  begin
    { a number typed there counts as a formula of its own }
    inner := '<totalsRowFormula>' + Num(value) + '</totalsRowFormula>';
    Result := ' totalsRowFunction="custom"';
  end;
end;

function TableXml(book: TWorkbook; sh: TSheet; const d: TTableDef; id: Integer): string;
var
  i: Integer;
  cols, c, ref, extra, inner: string;

  function Area(last: Integer): string;
  begin
    Result := ColLetters(d.C1) + IntToStr(d.R1) + ':' + ColLetters(d.C2) + IntToStr(last);
  end;

begin
  Result := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10'<table xmlns="' + NsMain + '" id="' + IntToStr(id) +
    '" name="' + XmlEsc(d.Name) + '" displayName="' + XmlEsc(d.Name) + '" ref="' + Area(d.R2) + '"';
  if not d.Header then Result := Result + ' headerRowCount="0"';
  if d.Totals then Result := Result + ' totalsRowCount="1"' else Result := Result + ' totalsRowShown="0"';
  Result := Result + '>';
  if d.Filter and d.Header then
  begin
    ref := '<autoFilter ref="' + Area(d.R2 - Ord(d.Totals)) + '"';
    c := '';
    for i := 0 to High(d.Columns) do
      if d.Columns[i].Filtered then c := c + FilterColumnXml(i, d.Columns[i].Criterion)
      else if d.Columns[i].FilterRaw <> '' then
        c := c + '<filterColumn colId="' + IntToStr(i) + '">' + d.Columns[i].FilterRaw + '</filterColumn>';
    if c = '' then Result := Result + ref + '/>'
    else Result := Result + ref + '>' + c + '</autoFilter>';
  end;
  cols := '';
  for i := 0 to High(d.Columns) do
  begin
    cols := cols + '<tableColumn id="' + IntToStr(i + 1) + '" name="' + TableNameOut(d.Columns[i].Name) + '"';
    extra := '';
    inner := '';
    if d.Totals then extra := TotalsAttrs(book, sh, d, i, inner);
    cols := cols + extra;
    c := '';
    if d.Columns[i].Calculated <> '' then c := c + '<calculatedColumnFormula>' + XmlEsc(d.Columns[i].Calculated) + '</calculatedColumnFormula>';
    c := c + inner;
    if c = '' then cols := cols + '/>' else cols := cols + '>' + c + '</tableColumn>';
  end;
  Result := Result + '<tableColumns count="' + IntToStr(Length(d.Columns)) + '">' + cols + '</tableColumns>';
  if d.Style <> '' then
    Result := Result + '<tableStyleInfo name="' + XmlEsc(d.Style) + '" showFirstColumn="' + IntToStr(Ord(d.FirstColumn)) +
      '" showLastColumn="' + IntToStr(Ord(d.LastColumn)) + '" showRowStripes="' + IntToStr(Ord(d.RowStripes)) +
      '" showColumnStripes="' + IntToStr(Ord(d.ColumnStripes)) + '"/>';
  Result := Result + '</table>'#10;
end;

{ the list of them at the end of a sheet's XML }
function TablePartsXml(lay: TSheetLayout): string;
var
  i: Integer;
begin
  Result := '';
  if Length(lay.Tables) = 0 then exit;
  Result := '<tableParts count="' + IntToStr(Length(lay.Tables)) + '">';
  for i := 0 to High(lay.Tables) do Result := Result + '<tablePart r:id="rIdT' + IntToStr(i + 1) + '"/>';
  Result := Result + '</tableParts>';
end;

procedure ReadTables(sheet: TSheet; sink: TZipSink; const rels: TRelList; left: TStrings);
var
  i, k: Integer;
  doc: TXMLDocument;
  root, list, col, n, x: TDOMNode;
  d: TTableDef;
  ref: string;
  p: Integer;
  out_: TStringStream;

  function Flag(node: TDOMNode; const name: string): Boolean;
  begin
    Result := (Attr(node, name) = '1') or (Attr(node, name) = 'true');
  end;

  function Text(node: TDOMNode; const name: string): string;
  var
    t: TDOMNode;
  begin
    t := Child(node, name);
    if t = nil then Result := '' else Result := AllText(t);
  end;

begin
  for i := 0 to High(rels) do
  begin
    if (rels[i].Kind <> RelTable) or (sink.Get(rels[i].Target) = nil) then continue;
    doc := ParseXml(sink.Get(rels[i].Target));
    try
      root := doc.DocumentElement;
      d := Default(TTableDef);
      d.Name := Attr(root, 'displayName');
      if d.Name = '' then d.Name := Attr(root, 'name');
      ref := Attr(root, 'ref');
      p := Pos(':', ref);
      if p = 0 then p := Length(ref) + 1;
      if not ParseRef(Copy(ref, 1, p - 1), d.R1, d.C1) or not ParseRef(Copy(ref, p + 1, MaxInt), d.R2, d.C2) or (d.Name = '') then continue;
      d.Header := Attr(root, 'headerRowCount') <> '0';
      d.Totals := StrToIntDef(Attr(root, 'totalsRowCount'), 0) > 0;
      if (Attr(root, 'tableType') <> '') and (Attr(root, 'tableType') <> 'worksheet') then
        LeftOut(left, 'the data connections of tables');
      n := Child(root, 'autoFilter');
      d.Filter := n <> nil;
      list := Child(root, 'tableColumns');
      if list <> nil then
      begin
        col := list.FirstChild;
        while col <> nil do
        begin
          if (col.NodeType = ELEMENT_NODE) and (LocalName(col) = 'tableColumn') then
          begin
            k := Length(d.Columns);
            SetLength(d.Columns, k + 1);
            d.Columns[k].Name := TableNameIn(Attr(col, 'name'));
            d.Columns[k].TotalsFunc := Attr(col, 'totalsRowFunction');
            d.Columns[k].TotalsLabel := TableNameIn(Attr(col, 'totalsRowLabel'));
            d.Columns[k].Calculated := Text(col, 'calculatedColumnFormula');
            d.Columns[k].TotalsFormula := Text(col, 'totalsRowFormula');
          end;
          col := col.NextSibling;
        end;
      end;
      SetLength(d.Columns, d.C2 - d.C1 + 1);
      { what the filter buttons are set to }
      list := Child(root, 'autoFilter');
      x := nil;
      if list <> nil then x := list.FirstChild;
      while x <> nil do
      begin
        if (x.NodeType = ELEMENT_NODE) and (LocalName(x) = 'filterColumn') then
        begin
          k := StrToIntDef(Attr(x, 'colId'), -1);
          if (k >= 0) and (k <= High(d.Columns)) then
          begin
            d.Columns[k].Filtered := ReadFilterColumn(x, d.Columns[k].Criterion);
            if not d.Columns[k].Filtered then
            begin
              out_ := TStringStream.Create('');
              col := x.FirstChild;
              while col <> nil do
              begin
                if col.NodeType = ELEMENT_NODE then WriteXML(col, out_);
                col := col.NextSibling;
              end;
              d.Columns[k].FilterRaw := out_.DataString;
              out_.Free;
            end;
          end;
        end;
        x := x.NextSibling;
      end;
      n := Child(root, 'tableStyleInfo');
      if n <> nil then
      begin
        d.Style := Attr(n, 'name');
        d.FirstColumn := Flag(n, 'showFirstColumn');
        d.LastColumn := Flag(n, 'showLastColumn');
        d.RowStripes := Flag(n, 'showRowStripes');
        d.ColumnStripes := Flag(n, 'showColumnStripes');
      end;
      SetLength(sheet.Layout.Tables, Length(sheet.Layout.Tables) + 1);
      sheet.Layout.Tables[High(sheet.Layout.Tables)] := d;
      Inc(sheet.Layout.TablesVersion);
    finally
      doc.Free;
    end;
  end;
end;
