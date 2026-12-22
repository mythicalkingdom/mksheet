program query_test;
{$mode objfpc}{$H+}
uses Classes, SysUtils, Process, uSheet, uWorkbook, uStyles, uCellHelper, uQuery, uQuerySqlite, uOds, uUndo, uFormula;

var
  passed, total: Integer;

procedure Check(ok: Boolean; const what: string);
begin
  Inc(total);
  if ok then Inc(passed) else WriteLn('FAIL ', what);
end;

var
  native, err, dbf, outp: string;
  names: TStringList;
  book: TWorkbook;
  sh: TSheet;
  q: TQueryDef;
  v: TQueryValues;
  res: TQueryResult;

procedure Param(i: Integer; const n, src: string; nul: Boolean);
begin
  q.Params[i].Name := n;
  q.Params[i].Source := src;
  q.Params[i].EmptyNull := nul;
end;

function Run(const sql: string; limit: Integer = DefaultRowLimit): TQueryResult;
var
  nat, e: string;
begin
  Result := Default(TQueryResult);
  if not PrepareSql(sql, sdSqlite, nat, names, e) then begin Result.Error := e; exit; end;
  if not ParamValues(book, book.Names[0], q, names, v, e) then begin Result.Error := e; exit; end;
  Result := RunSqlite(dbf, nat, v, limit, nil);
end;

function Raw(r, c: Integer): string;
begin
  if sh.Find(r, c) = nil then Result := '' else Result := sh.Find(r, c).Raw;
end;

procedure SavedAndMoved;
var
  b, b2: TWorkbook;
  s: TSheet;
  d, e: TQueryDef;
  u: TUndoStack;
  f: string;
  g: TRange;
  back: TSheet;
begin
  b := TWorkbook.Create;
  if b.Count = 0 then b.Add('Sheet1');
  s := b[0];
  d := Default(TQueryDef);
  d.Name := 'sales';
  d.Conn := 'shop';
  d.Kind := 'sqlite';
  d.Database := 'shopdb';
  d.Sql := 'select a, "b" -- note <here> & there'#10'from t where a = :x';
  d.R := 5;
  d.C := 2;
  d.Rows := 4;
  d.Cols := 3;
  d.Used := 't1:a;';
  SetLength(d.Params, 1);
  d.Params[0].Name := 'x';
  d.Params[0].Source := '$B$1';
  d.Params[0].EmptyNull := True;
  s.Layout.AddQuery(d);
  s.Put(5, 2, '''a');

  f := GetTempDir + 'mksheet_query_test.ods';
  SaveOds(b, f);
  b2 := TWorkbook.Create;
  b2.Add('x');
  LoadOds(b2, f);
  Check(b2[0].Layout.QueryCount = 1, 'query saved');
  if b2[0].Layout.QueryCount = 1 then
  begin
    e := b2[0].Layout.Query(0);
    Check((e.Name = d.Name) and (e.Conn = d.Conn) and (e.Kind = d.Kind) and (e.Database = d.Database) and (e.Sql = d.Sql), 'text back: ' + e.Sql);
    Check((e.R = 5) and (e.C = 2) and (e.Rows = 4) and (e.Cols = 3) and (e.Used = d.Used), 'block back');
    Check((Length(e.Params) = 1) and (e.Params[0].Source = '$B$1') and e.Params[0].EmptyNull, 'parameter back');
    Check(not b2[0].Layout.AutoOn, 'not taken for an AutoFilter');
  end;
  b2.Free;
  DeleteFile(f);

  s.Layout.InsertLines(True, 1, 2);
  e := s.Layout.Query(0);
  Check((e.R = 7) and (e.Rows = 4) and (e.Params[0].Source = '$B$3'), 'rows above: ' + e.Params[0].Source);
  s.Layout.InsertLines(True, 8, 1);
  Check(s.Layout.Query(0).Rows = 5, 'a row inside makes the block larger');
  s.Layout.DeleteLines(True, 8, 9);
  Check(s.Layout.Query(0).Rows = 3, 'rows deleted inside');
  s.Layout.InsertLines(False, 1, 1);
  Check((s.Layout.Query(0).C = 3) and (s.Layout.Query(0).Params[0].Source = '$C$3'), 'column before');
  s.Layout.DeleteLines(True, 3, 3);
  Check(s.Layout.Query(0).Params[0].Source = '#REF!', 'its cell deleted');
  Check(s.Layout.QueryAt(6, 3) = 0, 'cell in the block');
  Check(s.Layout.QueryAt(5, 3) = -1, 'cell above it');

  u := TUndoStack.Create(b);
  g.R1 := 1; g.C1 := 1; g.R2 := 20; g.C2 := 10;
  u.Remember('refresh', s, g);
  e := s.Layout.Query(0);
  e.Rows := 9;
  s.Layout.SetQuery(0, e);
  u.Undo(back);
  Check(s.Layout.Query(0).Rows = 3, 'undo brings the block size back');
  u.Redo(back);
  Check(s.Layout.Query(0).Rows = 9, 'redo');
  u.Free;
  s.Layout.DeleteLines(True, s.Layout.Query(0).R, s.Layout.Query(0).R);
  Check(s.Layout.QueryCount = 0, 'first row deleted removes the query');
  b.Free;
end;

begin
  FormulaDialect := fdOpen;
  names := TStringList.Create;

  Check(PrepareSql('select * from t where a = :x and b = :y or c = :x;', sdPostgres, native, names, err), 'prepare');
  Check(native = 'select * from t where a = $1 and b = $2 or c = $1', 'numbered: ' + native);
  Check(PrepareSql('select '':no'', "a:b", x::date, -- :no'#10' /* :no /* ; */ */ $t$ ; :no $t$, E''a\'' :no'', :yes', sdPostgres, native, names, err), 'quotes ' + err);
  Check((names.Count = 1) and (names[0] = 'yes') and (Pos('x::date', native) > 0), 'only real parameters');
  Check(not PrepareSql('select 1; drop table t', sdPostgres, native, names, err), 'two statements');
  Check(not PrepareSql('commit; delete from t', sdSqlite, native, names, err), 'two statements sqlite');
  Check(PrepareSql('select 1; -- done', sdSqlite, native, names, err), 'comment after ;');
  Check(not PrepareSql('  -- nothing', sdSqlite, native, names, err), 'empty');
  Check(not PrepareSql('select $1', sdPostgres, native, names, err), 'native parameter refused');
  Check(not PrepareSql('select ''open', sdSqlite, native, names, err), 'open quote');

  dbf := GetTempDir + 'mksheet_query_test.db';
  DeleteFile(dbf);
  if not RunCommand('sqlite3', [dbf, 'create table o(id integer, region text, amount real, note text);' +
    'insert into o values(1,''north'',10.5,''=1+1''),(2,''south'',20,null),(3,''north'',1234567890123456,''x'');'], outp) then
  begin
    WriteLn('sqlite3 not found: database tests skipped');
  end
  else
  begin
    book := TWorkbook.Create;
    if book.Count = 0 then book.Add('Sheet1');
    sh := book[0];
    q := Default(TQueryDef);
    q.R := 3;
    q.C := 2;
    SetLength(q.Params, 1);
    Param(0, 'region', 'B1', False);
    res := Run('select id, note from o where region = :region order by id');
    Check(not res.Ok and (Pos('empty', res.Error) > 0), 'empty cell stops: ' + res.Error);
    Param(0, 'region', 'B1', True);
    res := Run('select id from o where :region is null or region = :region');
    Check(res.Ok and (Length(res.Rows) = 3), 'empty as NULL: ' + res.Error);
    Param(0, 'region', 'NULL', False);
    res := Run('select id from o where :region is null');
    Check(res.Ok and (Length(res.Rows) = 3), 'NULL as source: ' + res.Error);
    sh.Put(1, 2, '''north');
    Param(0, 'region', 'B1', False);
    res := Run('select id, amount, note from o where region = :region order by id');
    Check(res.Ok and (Length(res.Rows) = 2) and (Length(res.Columns) = 3), 'filter by cell: ' + res.Error);
    Check(QueryOverwrites(sh, q, res) = 0, 'nothing in the way');
    Check(PutQueryResult(sh, q, res) = '', 'put');
    Check((q.Rows = 3) and (q.Cols = 3) and (Raw(3, 2) = '''id'), 'header and extent');
    Check((Raw(4, 3) = '10.5') and (Raw(4, 4) = '''=1+1') and (sh.Find(4, 4).Formula = nil), 'a formula from the data stays text');
    { a smaller result clears what the larger one left, and only its own cells count as free }
    sh.Put(4, 6, '1');
    Check(QueryOverwrites(sh, q, res) = 0, 'own block and cells beside it');
    res := Run('select id, amount, note, region from o where id = 2');
    Check(QueryOverwrites(sh, q, res) = 0, 'one column wider, free');
    sh.Put(3, 5, '9');
    Check(QueryOverwrites(sh, q, res) = 1, 'counts a filled cell outside the block');
    res := Run('select ''a rather long piece of text'' as t, id from o where id = 2');
    Check((PutQueryResult(sh, q, res) = '') and (sh.Layout.ColWidth(2) > 150), 'a column widens to its text');
    sh.Layout.SetColWidth(2, 20);
    PutQueryResult(sh, q, res);
    Check(sh.Layout.ColWidth(2) = 20, 'a width that was set stays for text');
    res := Run('select 123456789012 as n');
    PutQueryResult(sh, q, res);
    Check(sh.Layout.ColWidth(2) > 70, 'but a number is not cut off');
    res := Run('select id from o where id = 2');
    Check(PutQueryResult(sh, q, res) = '', 'put smaller');
    Check((q.Rows = 2) and (Raw(5, 2) = '') and (Raw(4, 3) = '') and (Raw(4, 6) = '1'), 'old cells cleared');
    res := Run('select amount from o where id = 3');
    Check(res.Ok, 'large number');
    res := Run('select id from o', 2);
    Check(res.Ok and res.Truncated and (Length(res.Rows) = 2), 'row limit');
    res := Run('select id from o', 3);
    Check(res.Ok and not res.Truncated, 'exactly the limit');
    res := Run('delete from o');
    Check(not res.Ok and (Pos('SELECT', res.Error) > 0), 'delete refused: ' + res.Error);
    res := Run('attach ''/tmp/x.db'' as x');
    Check(not res.Ok, 'attach refused');
    res := Run('pragma journal_mode = wal');
    Check(not res.Ok, 'pragma refused');
    res := Run('with recursive n(i) as (select 1 union all select i + 1 from n where i < 5) select sum(i) from n');
    Check(res.Ok and (res.Rows[0][0].Num = 15), 'recursive query: ' + res.Error);
    res := Run('select id from o');
    Check(res.Ok and (Length(res.Rows) = 3), 'nothing was deleted');
    book.Free;
    DeleteFile(dbf);
  end;
  SavedAndMoved;
  names.Free;
  WriteLn(passed, '/', total, ' checks passed');
  if passed <> total then Halt(1);
end.
