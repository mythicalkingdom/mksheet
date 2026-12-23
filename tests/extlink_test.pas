program extlink_test;
{ formulas that read another workbook }
{$mode objfpc}{$H+}
uses SysUtils, Process, uOds, uXlsx, uSheet, uWorkbook, uCalc, uFormula, uLimits, uExternal;

var
  total, bad: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if not ok then begin Inc(bad); WriteLn('FAIL: ', what); end;
end;

var
  src, dst: TWorkbook;
  sc, dc: TCalc;
  s, d: TSheet;

  { saved and read again: the formulas and their values are there without the other file }
  procedure Again(const path, how: string);
  var
    b: TWorkbook;
    c: TCalc;
    x: TCell;
    i: Integer;
    got: string;
  begin
    b := TWorkbook.Create;
    b.Add('x');
    if ExtractFileExt(path) = '.ods' then LoadOds(b, path) else LoadXlsx(b, path);
    c := TCalc.CreateBook(b);
    c.Recalc;
    got := '';
    for i := 1 to 3 do
    begin
      x := b[0].Find(1, i);
      if (x = nil) or (x.Formula = nil) then got := got + ' -'
      else if x.Val.Kind = vkNum then got := got + ' ' + FloatToStr(x.Val.Num)
      else got := got + ' e';
    end;
    Check(got = ' 101 300 200', how + ':' + got);
    Check((b.ExternalCount >= 1) and (b.Externals[0].Book = 'Prices.xlsx') and (b.Externals[0].Sheet = 'Sheet 1'),
      how + ': the link names the file and sheet');
    c.Free;
    b.Free;
  end;

  procedure Files;
  var
    dir: string;
    o: AnsiString;
  begin
    dir := GetTempDir + 'extlink' + IntToStr(GetProcessID) + PathDelim;
    ForceDirectories(dir);
    dst.Activate;
    SaveXlsx(dst, dir + 'a.xlsx');
    SaveOds(dst, dir + 'a.ods');
    Again(dir + 'a.xlsx', '.xlsx');
    Again(dir + 'a.ods', '.ods');
    if FileExists('/usr/bin/soffice') then
    begin
      { what LibreOffice makes of our .xlsx, and hands back }
      RunCommand('/usr/bin/soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', dir + 'lo', dir + 'a.xlsx'], o);
      Again(dir + 'lo' + PathDelim + 'a.xlsx', 'through LibreOffice .xlsx');
      DeleteFile(dir + 'lo' + PathDelim + 'a.xlsx');
      RemoveDir(dir + 'lo');
    end;
    DeleteFile(dir + 'a.xlsx');
    if ParamStr(1) = '' then DeleteFile(dir + 'a.ods') else WriteLn(dir);
    if ParamStr(1) = '' then RemoveDir(dir);
  end;

  function N(c: Integer): Double;
  var
    x: TCell;
  begin
    x := d.Find(1, c);
    if (x = nil) or (x.Val.Kind <> vkNum) then Exit(-999999);
    Result := x.Val.Num;
  end;

  procedure Sync;
  begin
    src.Activate; sc.Recalc;
    dst.Activate;
    RefreshExternals(dst, src, '/tmp/x/Prices.xlsx');
    dc.Recalc;
  end;

  { cells copied from one workbook to another }
  procedure Copying;
  var
    a: TAcrossCopy;
    from, into: TWorkbook;
    f, t: TSheet;
    fc, tc: TCalc;
    g: TRange;

    function Got(const raw: string): string;
    var
      x: TCell;
    begin
      from.Activate;
      f.Put(5, 5, raw);
      fc.Recalc;
      CopyCellAcross(a, 5, 5, 6, 6);
      x := t.Find(6, 6);
      if x = nil then Result := '' else Result := x.Raw;
    end;

    procedure Want(const raw, want: string);
    var
      have: string;
    begin
      have := Got(raw);
      Check(have = want, raw + ' copied gives ' + have + ', not ' + want);
    end;

  begin
    from := TWorkbook.Create; f := from.Add('Sheet1'); from.Add('Rates'); from[1].Put(1, 1, '7');
    fc := TCalc.CreateBook(from);
    into := TWorkbook.Create; t := into.Add('Totals');
    tc := TCalc.CreateBook(into);
    from.Activate;
    f.SetName('rate', NormRange(1, 1, 1, 1));
    f.SetName('near', NormRange(5, 1, 5, 1));
    a.SrcBook := from; a.SrcSheet := f; a.DstBook := into; a.DstSheet := t;
    a.SrcFile := '/tmp/x/From.xlsx'; a.DstFile := '/tmp/x/Into.xlsx';
    a.Cell := NormRange(5, 1, 5, 5); a.AsValues := False; a.Cut := False; a.KeptAsValue := 0;
    Want('=A1+$A$1', '=B2+$A$1');
    Want('=Rates.A1', '=''[From.xlsx]Rates''.B2');
    Want('=SUM(Rates.$A$1:$A$2)', '=SUM(''[From.xlsx]Rates''.$A$1:$A$2)');
    Want('=''[Into.xlsx]Totals''.A1', '=Totals.B2');
    Want('=''[Third.xlsx]S''.A1', '=''[Third.xlsx]S''.B2');
    Want('=rate*2', '=''[From.xlsx]Sheet1''.$A$1*2');
    Want('=near*2', '=NEAR*2');
    Check(t.FindName('near', g) and (g.R1 = 6) and (g.C1 = 2), 'a name copied with its cells');
    Check(a.KeptAsValue = 0, 'all linked');
    { a sheet name stays in front of a $ when formulas are written again }
    from.Activate;
    f.Put(8, 1, '=Rates.$A$1+Rates.$A1');
    from.Rename(from[1], 'Prices');
    Check(f.Find(8, 1).Raw = '=Prices.$A$1+Prices.$A1', 'renamed, with $: ' + f.Find(8, 1).Raw);
    from.Rename(from[1], 'Rates');
    a.SrcFile := '';
    Want('=A1+1', '=B2+1');
    Want('=Rates.A1*2', '14');
    Check(a.KeptAsValue = 1, 'a source never saved cannot be linked to');
    tc.Free; fc.Free; into.Free; from.Free;
  end;

begin
  FormulaDialect := fdOpen;
  MaxRow := HardMaxRow;
  MaxCol := HardMaxCol;
  total := 0;
  bad := 0;
  src := TWorkbook.Create;
  s := src.Add('Sheet 1');
  s.Put(1, 1, '''widget'); s.Put(1, 2, '10'); s.Put(2, 1, '''gadget'); s.Put(2, 2, '=B1*2'); s.Put(3, 2, '''secret');
  s.Put(9, 9, '12345');
  sc := TCalc.CreateBook(src);
  dst := TWorkbook.Create;
  d := dst.Add('Main');
  dc := TCalc.CreateBook(dst);
  d.Put(1, 1, '=''[Prices.xlsx]Sheet 1''.B1+1');
  d.Put(1, 2, '=SUM(''[Prices.xlsx]Sheet 1''.B1:B2)');
  d.Put(1, 3, '=VLOOKUP("gadget";''[Prices.xlsx]Sheet 1''.A1:B2;2;0)');
  dc.Recalc;
  Check(dst.ExternalCount = 1, 'one outside sheet');
  Check(d.Find(1, 1).Val.Kind <> vkNum, 'an error before anything is known of it');
  Check(d.Find(1, 1).Raw = '=''[Prices.xlsx]Sheet 1''.B1+1', 'the formula reads back as typed: ' + d.Find(1, 1).Raw);
  Sync;
  Check((N(1) = 11) and (N(2) = 30) and (N(3) = 20), Format('values come across: %g %g %g', [N(1), N(2), N(3)]));
  Check(dst.Externals[0].Data.Find(9, 9) = nil, 'cells that are not read stay behind');
  Check(dst.Externals[0].Data.Find(3, 2) = nil, 'and those next to them');
  Check(ReadsFile(dst, 'Prices.xlsx') and not ReadsFile(dst, 'other.xlsx'), 'which files are read');
  src.Activate;
  s.Put(1, 2, '100');
  Sync;
  Check((N(1) = 101) and (N(2) = 300), 'a change in the source is followed');
  Check(dst.Find('[Prices.xlsx]Sheet 1') = nil, 'it is not a sheet of this workbook');
  Files;
  dst.Activate;
  d.Put(1, 4, '=''file:///tmp/a%20b/Other.ods''#$Data.C3');
  Check((dst.ExternalCount = 2) and (dst.Externals[1].Book = 'Other.ods') and (dst.Externals[1].Path = '/tmp/a b/Other.ods'),
    'the .ods spelling is read');
  Check(d.Find(1, 4).Formula.FileText = '=[''file:///tmp/a%20b/Other.ods''#$Data.C3]', 'and written: ' + d.Find(1, 4).Formula.FileText);
  dc.Free; sc.Free; dst.Free; src.Free;
  Copying;
  WriteLn(total - bad, '/', total, ' checks passed');
  if bad > 0 then Halt(1);
end.
