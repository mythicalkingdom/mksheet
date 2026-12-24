{ included by uFnOpen: functions that give or take whole blocks - TRANSPOSE, the matrix functions, fitted lines, and
  FILTER, SORT, UNIQUE, SEQUENCE and their kin.  A block of cells shows the whole result when the formula is entered as
  an array formula (Ctrl+Shift+Enter); a single cell shows the first of it. }

type
  TBlock = record
    Rows, Cols: Integer;
    V: array of TValue;
  end;

const
  BlockLimit = 2000000;

procedure SizeBlock(var b: TBlock; rows, cols: Integer);
begin
  b.Rows := rows;
  b.Cols := cols;
  b.V := nil;
  SetLength(b.V, rows * cols);
end;

function At_(const b: TBlock; r, c: Integer): TValue;
begin
  Result := b.V[r * b.Cols + c];
end;

{ an argument as a block: a range, a number, or an expression over ranges worked out element by element }
function ArgBlock(node: TNode; s: TCellSource; out b: TBlock): Boolean;
var
  t: TTable;
  wasArray, wasBad: Boolean;
  oldRow, oldCol, oldRows, oldCols, r, c: Integer;
  v: TValue;
begin
  if ReadTable(node, s, t) then
  begin
    b.Rows := t.Rows; b.Cols := t.Cols; b.V := t.V;
    exit((b.Rows > 0) and (b.Cols > 0));
  end;
  wasArray := s.ArrayMode; wasBad := s.ArrBad;
  oldRow := s.ArrRow; oldCol := s.ArrCol; oldRows := s.ArrRows; oldCols := s.ArrCols;
  try
    s.ArrayMode := True;
    s.ArrBad := False;
    s.ArrRow := 0; s.ArrCol := 0; s.ArrRows := 0; s.ArrCols := 0;
    v := node.Eval(s);
    if s.ArrBad or (Int64(Max(1, s.ArrRows)) * Max(1, s.ArrCols) > BlockLimit) then exit(False);
    SizeBlock(b, Max(1, s.ArrRows), Max(1, s.ArrCols));
    for r := 0 to b.Rows - 1 do
      for c := 0 to b.Cols - 1 do
      begin
        s.ArrRow := r; s.ArrCol := c;
        b.V[r * b.Cols + c] := node.Eval(s);
      end;
    Result := True;
  finally
    s.ArrayMode := wasArray; s.ArrBad := wasBad;
    s.ArrRow := oldRow; s.ArrCol := oldCol; s.ArrRows := oldRows; s.ArrCols := oldCols;
  end;
end;

{ the result: the element the block of cells is asking for, or the first }
function GiveBlock(s: TCellSource; const b: TBlock): TValue;
begin
  if (b.Rows < 1) or (b.Cols < 1) then exit(ErrValue);
  if s.Capture then
  begin
    s.Captured.Rows := b.Rows;
    s.Captured.Cols := b.Cols;
    s.Captured.V := b.V;
    s.CapturedOk := True;
  end;
  if (s.WantDepth > 0) and (s.Depth = s.WantDepth) then
  begin
    s.Got.Rows := b.Rows;
    s.Got.Cols := b.Cols;
    s.Got.V := b.V;
    s.GotOk := True;
  end;
  if not s.ArrayMode then
    Result := b.V[0]
  else
  begin
    s.ArrRows := b.Rows;
    s.ArrCols := b.Cols;
    { one row or one column goes with every row or column asked for }
    if (b.Rows = 1) and (b.Cols = 1) then Result := b.V[0]
    else if (s.ArrRow >= b.Rows) or (s.ArrCol >= b.Cols) then exit(NAValue)
    else Result := At_(b, s.ArrRow, s.ArrCol);
  end;
  if Result.IsEmpty then Result := NumValue(0);
end;

function NumberBlock(const b: TBlock): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(b.V) do
    if (b.V[i].Kind <> vkNum) or b.V[i].IsEmpty then exit(False);
  Result := True;
end;

function OptNum(const a: TNodeArray; s: TCellSource; i: Integer; dflt: Double; out d: Double; out bad: TValue): Boolean;
begin
  d := dflt;
  Result := True;
  if (i <= High(a)) and not IsOmitted(a[i]) then Result := ArgNumber(a[i], s, d, bad);
end;

function FnTranspose(const a: TNodeArray; s: TCellSource): TValue;
var x, y: TBlock; r, c: Integer;
begin
  if not ArgBlock(a[0], s, x) then exit(ErrValue);
  SizeBlock(y, x.Cols, x.Rows);
  for r := 0 to x.Rows - 1 do
    for c := 0 to x.Cols - 1 do y.V[c * y.Cols + r] := At_(x, r, c);
  Result := GiveBlock(s, y);
end;

function FnMMult(const a: TNodeArray; s: TCellSource): TValue;
var x, y, z: TBlock; r, c, k: Integer; sum: Double;
begin
  if not ArgBlock(a[0], s, x) or not ArgBlock(a[1], s, y) then exit(ErrValue);
  if (x.Cols <> y.Rows) or not NumberBlock(x) or not NumberBlock(y) or (Int64(x.Rows) * y.Cols > BlockLimit) then exit(ErrValue);
  SizeBlock(z, x.Rows, y.Cols);
  for r := 0 to z.Rows - 1 do
    for c := 0 to z.Cols - 1 do
    begin
      sum := 0;
      for k := 0 to x.Cols - 1 do sum := sum + At_(x, r, k).Num * At_(y, k, c).Num;
      z.V[r * z.Cols + c] := NumValue(sum);
    end;
  Result := GiveBlock(s, z);
end;

type
  TMatrix = array of array of Double;

{ Gauss-Jordan with the largest pivot: turns m into its inverse and gives the determinant; False when singular }
function Invert(var m: TMatrix; out det: Double): Boolean;
var
  n, i, j, k, p: Integer;
  inv: TMatrix;
  f, biggest, scale: Double;
  swap: array of Double;
begin
  n := Length(m);
  SetLength(inv, n, n);
  scale := 0;
  for i := 0 to n - 1 do
  begin
    inv[i][i] := 1;
    for j := 0 to n - 1 do if Abs(m[i][j]) > scale then scale := Abs(m[i][j]);
  end;
  det := 1;
  for k := 0 to n - 1 do
  begin
    p := k;
    biggest := Abs(m[k][k]);
    for i := k + 1 to n - 1 do
      if Abs(m[i][k]) > biggest then begin biggest := Abs(m[i][k]); p := i; end;
    if biggest <= scale * 1e-13 then begin det := 0; exit(False); end;
    if p <> k then
    begin
      swap := m[p]; m[p] := m[k]; m[k] := swap;
      swap := inv[p]; inv[p] := inv[k]; inv[k] := swap;
      det := -det;
    end;
    f := m[k][k];
    det := det * f;
    for j := 0 to n - 1 do begin m[k][j] := m[k][j] / f; inv[k][j] := inv[k][j] / f; end;
    for i := 0 to n - 1 do
    begin
      if i = k then continue;
      f := m[i][k];
      if f = 0 then continue;
      for j := 0 to n - 1 do begin m[i][j] := m[i][j] - f * m[k][j]; inv[i][j] := inv[i][j] - f * inv[k][j]; end;
    end;
  end;
  m := inv;
  Result := True;
end;

function SquareMatrix(node: TNode; s: TCellSource; out m: TMatrix): Boolean;
var x: TBlock; r, c: Integer;
begin
  Result := ArgBlock(node, s, x) and (x.Rows = x.Cols) and (x.Rows <= 500) and NumberBlock(x);
  if not Result then exit;
  SetLength(m, x.Rows, x.Cols);
  for r := 0 to x.Rows - 1 do
    for c := 0 to x.Cols - 1 do m[r][c] := At_(x, r, c).Num;
end;

function FnMInverse(const a: TNodeArray; s: TCellSource): TValue;
var m: TMatrix; det: Double; z: TBlock; r, c: Integer;
begin
  if not SquareMatrix(a[0], s, m) then exit(ErrValue);
  if not Invert(m, det) then exit(ErrValueOf(ecNum));
  SizeBlock(z, Length(m), Length(m));
  for r := 0 to z.Rows - 1 do
    for c := 0 to z.Cols - 1 do z.V[r * z.Cols + c] := NumValue(m[r][c]);
  Result := GiveBlock(s, z);
end;

function FnMDeterm(const a: TNodeArray; s: TCellSource): TValue;
var m: TMatrix; det: Double;
begin
  if not SquareMatrix(a[0], s, m) then exit(ErrValue);
  Invert(m, det);
  Result := NumValue(det);
end;

function FnMUnit(const a: TNodeArray; s: TCellSource): TValue;
var d: Double; bad: TValue; z: TBlock; r, c, n: Integer;
begin
  if not ArgNumber(a[0], s, d, bad) then exit(bad);
  n := Trunc(d);
  if (n < 1) or (n > 1000) then exit(ErrValue);
  SizeBlock(z, n, n);
  for r := 0 to n - 1 do
    for c := 0 to n - 1 do z.V[r * n + c] := NumValue(Ord(r = c));
  Result := GiveBlock(s, z);
end;

function FnFrequency(const a: TNodeArray; s: TCellSource): TValue;
var
  data, bins: TBlock;
  limit: array of Double;
  count: array of Integer;
  i, j, n, best: Integer;
  z: TBlock;
begin
  if not ArgBlock(a[0], s, data) or not ArgBlock(a[1], s, bins) then exit(ErrValue);
  SetLength(limit, Length(bins.V));
  n := 0;
  for i := 0 to High(bins.V) do
    if (bins.V[i].Kind = vkNum) and not bins.V[i].IsEmpty then begin limit[n] := bins.V[i].Num; Inc(n); end;
  SetLength(count, n + 1);
  for i := 0 to High(data.V) do
  begin
    if (data.V[i].Kind <> vkNum) or data.V[i].IsEmpty then continue;
    { the smallest bin that holds it; past them all, the last count }
    best := n;
    for j := 0 to n - 1 do
      if (data.V[i].Num <= limit[j]) and ((best = n) or (limit[j] < limit[best])) then best := j;
    Inc(count[best]);
  end;
  SizeBlock(z, n + 1, 1);
  for i := 0 to n do z.V[i] := NumValue(count[i]);
  Result := GiveBlock(s, z);
end;

{ -------------------------------------------------------------- fitted lines and curves }

type
  TFit = record
    Vars: Integer;                 { columns of x }
    Konst: Boolean;                { a constant term is fitted }
    Coef: array of Double;         { per x column, then the constant }
    Errors: array of Double;
    R2, SEy, F, DF, SSReg, SSResid: Double;
    XByColumn: Boolean;            { each x variable is a column of the block, else a row }
    N: Integer;
    X: TMatrix;                    { N by Vars }
  end;

{ y and x as given; 0 done, else the error to give }
function Fit(const a: TNodeArray; s: TCellSource; logs, konst: Boolean; out ft: TFit; out bad: TValue): Boolean;
var
  y, x: TBlock;
  ys: array of Double;
  m: TMatrix;
  xty, mean: array of Double;
  i, j, k, n, p: Integer;
  det, v, e, ssTot, ym: Double;
begin
  Result := False;
  bad := ErrValue;
  if not ArgBlock(a[0], s, y) or not NumberBlock(y) then exit;
  n := Length(y.V);
  SetLength(ys, n);
  for i := 0 to n - 1 do
  begin
    ys[i] := y.V[i].Num;
    if logs then
    begin
      if ys[i] <= 0 then begin bad := ErrValueOf(ecNum); exit; end;
      ys[i] := Ln(ys[i]);
    end;
  end;
  ft.XByColumn := True;
  if (Length(a) > 1) and not IsOmitted(a[1]) then
  begin
    if not ArgBlock(a[1], s, x) or not NumberBlock(x) then exit;
    if Length(x.V) = n then ft.Vars := 1
    else if (y.Cols = 1) and (x.Rows = n) then ft.Vars := x.Cols
    else if (y.Rows = 1) and (x.Cols = n) then begin ft.Vars := x.Rows; ft.XByColumn := False; end
    else begin bad := ErrValueOf(ecRef); exit; end;
  end
  else
  begin
    { 1, 2, 3 ... }
    ft.Vars := 1;
    SizeBlock(x, y.Rows, y.Cols);
    for i := 0 to n - 1 do x.V[i] := NumValue(i + 1);
  end;
  if (ft.Vars > 64) or (n > 200000) then exit;
  SetLength(ft.X, n, ft.Vars);
  for i := 0 to n - 1 do
    for j := 0 to ft.Vars - 1 do
      if ft.Vars = 1 then ft.X[i][j] := x.V[i].Num
      else if ft.XByColumn then ft.X[i][j] := At_(x, i, j).Num
      else ft.X[i][j] := At_(x, j, i).Num;
  ft.N := n;
  ft.Konst := konst;
  p := ft.Vars;
  { about the means when there is a constant, which keeps the figures }
  SetLength(mean, p);
  ym := 0;
  if konst then
  begin
    for i := 0 to n - 1 do
    begin
      ym := ym + ys[i] / n;
      for j := 0 to p - 1 do mean[j] := mean[j] + ft.X[i][j] / n;
    end;
  end;
  SetLength(m, p, p);
  SetLength(xty, p);
  for i := 0 to n - 1 do
    for j := 0 to p - 1 do
    begin
      xty[j] := xty[j] + (ft.X[i][j] - mean[j]) * (ys[i] - ym);
      for k := 0 to p - 1 do m[j][k] := m[j][k] + (ft.X[i][j] - mean[j]) * (ft.X[i][k] - mean[k]);
    end;
  if (n < p + Ord(konst)) or not Invert(m, det) then begin bad := ErrValueOf(ecNum); exit; end;
  SetLength(ft.Coef, p + 1);
  SetLength(ft.Errors, p + 1);
  for j := 0 to p - 1 do
  begin
    v := 0;
    for k := 0 to p - 1 do v := v + m[j][k] * xty[k];
    ft.Coef[j] := v;
  end;
  if konst then
  begin
    v := ym;
    for j := 0 to p - 1 do v := v - ft.Coef[j] * mean[j];
    ft.Coef[p] := v;
  end;
  ft.SSResid := 0;
  ssTot := 0;
  for i := 0 to n - 1 do
  begin
    e := ys[i] - ft.Coef[p];
    for j := 0 to p - 1 do e := e - ft.Coef[j] * ft.X[i][j];
    ft.SSResid := ft.SSResid + e * e;
    ssTot := ssTot + Sqr(ys[i] - ym);
  end;
  ft.SSReg := ssTot - ft.SSResid;
  ft.DF := n - p - Ord(konst);
  if ssTot > 0 then ft.R2 := ft.SSReg / ssTot else ft.R2 := 1;
  if ft.DF > 0 then ft.SEy := Sqrt(ft.SSResid / ft.DF) else ft.SEy := 0;
  if (ft.SSResid > 0) and (ft.DF > 0) then ft.F := (ft.SSReg / p) / (ft.SSResid / ft.DF) else ft.F := 0;
  for j := 0 to p - 1 do ft.Errors[j] := ft.SEy * Sqrt(Max(0, m[j][j]));
  if konst then
  begin
    v := 1 / n;
    for j := 0 to p - 1 do
      for k := 0 to p - 1 do v := v + mean[j] * m[j][k] * mean[k];
    ft.Errors[p] := ft.SEy * Sqrt(Max(0, v));
  end;
  Result := True;
end;

{ LINEST(y; x; constant; statistics): the coefficients, last x first, then the constant }
function LineStats(const a: TNodeArray; s: TCellSource; logs: Boolean): TValue;
var
  ft: TFit;
  bad: TValue;
  konst, stats: Double;
  z: TBlock;
  i, j, p, rows: Integer;

  procedure Put_(r, c: Integer; const v: TValue);
  begin
    z.V[r * z.Cols + c] := v;
  end;

begin
  if not OptNum(a, s, 2, 1, konst, bad) then exit(bad);
  if not OptNum(a, s, 3, 0, stats, bad) then exit(bad);
  if not Fit(a, s, logs, konst <> 0, ft, bad) then exit(bad);
  p := ft.Vars;
  if stats <> 0 then rows := 5 else rows := 1;
  SizeBlock(z, rows, p + 1);
  for i := 0 to High(z.V) do z.V[i] := NAValue;
  for j := 0 to p do
  begin
    if j < p then i := p - 1 - j else i := p;
    if logs then Put_(0, j, NumValue(Exp(ft.Coef[i]))) else Put_(0, j, NumValue(ft.Coef[i]));
    if stats <> 0 then
      if (j < p) or ft.Konst then Put_(1, j, NumValue(ft.Errors[i]));
  end;
  if stats <> 0 then
  begin
    Put_(2, 0, NumValue(ft.R2));
    Put_(2, 1, NumValue(ft.SEy));
    Put_(3, 0, NumValue(ft.F));
    Put_(3, 1, NumValue(ft.DF));
    Put_(4, 0, NumValue(ft.SSReg));
    Put_(4, 1, NumValue(ft.SSResid));
  end;
  Result := GiveBlock(s, z);
end;

function FnLinEst(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := LineStats(a, s, False);
end;

function FnLogEst(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := LineStats(a, s, True);
end;

{ TREND(y; x; new x; constant) }
function Along(const a: TNodeArray; s: TCellSource; logs: Boolean): TValue;
var
  ft: TFit;
  bad: TValue;
  konst, v: Double;
  nx, z: TBlock;
  i, j, n: Integer;
begin
  if not OptNum(a, s, 3, 1, konst, bad) then exit(bad);
  if not Fit(a, s, logs, konst <> 0, ft, bad) then exit(bad);
  if (Length(a) > 2) and not IsOmitted(a[2]) then
  begin
    if not ArgBlock(a[2], s, nx) or not NumberBlock(nx) then exit(ErrValue);
    if ft.Vars = 1 then SizeBlock(z, nx.Rows, nx.Cols)
    else if ft.XByColumn then
    begin
      if nx.Cols <> ft.Vars then exit(ErrValueOf(ecRef));
      SizeBlock(z, nx.Rows, 1);
    end
    else
    begin
      if nx.Rows <> ft.Vars then exit(ErrValueOf(ecRef));
      SizeBlock(z, 1, nx.Cols);
    end;
  end
  else
  begin
    { at the x the line was fitted to, laid out as y is }
    if not ArgBlock(a[0], s, z) then exit(ErrValue);
    nx.V := nil;
  end;
  n := Length(z.V);
  for i := 0 to n - 1 do
  begin
    v := ft.Coef[ft.Vars];
    for j := 0 to ft.Vars - 1 do
      if nx.V = nil then v := v + ft.Coef[j] * ft.X[i][j]
      else if ft.Vars = 1 then v := v + ft.Coef[0] * nx.V[i].Num
      else if ft.XByColumn then v := v + ft.Coef[j] * At_(nx, i, j).Num
      else v := v + ft.Coef[j] * At_(nx, j, i).Num;
    if logs then v := Exp(v);
    z.V[i] := NumValue(v);
  end;
  Result := GiveBlock(s, z);
end;

function FnTrend(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Along(a, s, False);
end;

function FnGrowth(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Along(a, s, True);
end;

{ -------------------------------------------------------------- choosing, sorting and reshaping blocks }

{ numbers, then text, then truth values, then errors; blanks last }
function RankOf(const v: TValue): Integer;
begin
  if v.IsEmpty then exit(4);
  if v.Kind in [vkErr, vkNA] then exit(3);
  if v.IsBool then exit(2);
  if v.Kind = vkNum then exit(0);
  Result := 1;
end;

function CompareValues(const a, b: TValue): Integer;
begin
  Result := RankOf(a) - RankOf(b);
  if Result <> 0 then exit;
  if a.IsEmpty then exit(0);
  if a.Kind = vkNum then
  begin
    if a.Num < b.Num then Result := -1 else if a.Num > b.Num then Result := 1 else Result := 0;
  end
  else if a.Kind = vkStr then Result := AnsiCompareText(a.Str, b.Str);
end;

procedure Flip(var b: TBlock);
var z: TBlock; r, c: Integer;
begin
  SizeBlock(z, b.Cols, b.Rows);
  for r := 0 to b.Rows - 1 do
    for c := 0 to b.Cols - 1 do z.V[c * z.Cols + r] := At_(b, r, c);
  b := z;
end;

{ the rows of b in the order given }
function TakeRows(const b: TBlock; const order: array of Integer; n: Integer): TBlock;
var r, c: Integer;
begin
  SizeBlock(Result, n, b.Cols);
  for r := 0 to n - 1 do
    for c := 0 to b.Cols - 1 do Result.V[r * b.Cols + c] := At_(b, order[r], c);
end;

{ order sorted by the key columns, rows that compare alike keeping their places }
procedure MergeSortRows(var order: array of Integer; const keys: array of TBlock; const col, sense: array of Integer);
var
  temp: array of Integer;

  function Before(x, y: Integer): Boolean;
  var k, d: Integer;
  begin
    for k := 0 to High(keys) do
    begin
      { blanks stay last either way }
      d := CompareValues(At_(keys[k], x, col[k]), At_(keys[k], y, col[k]));
      if (RankOf(At_(keys[k], x, col[k])) <> 4) and (RankOf(At_(keys[k], y, col[k])) <> 4) then d := d * sense[k];
      if d <> 0 then exit(d < 0);
    end;
    Result := False;
  end;

  procedure Sort(lo, hi: Integer);
  var mid, i, j, k: Integer;
  begin
    if hi - lo < 1 then exit;
    mid := (lo + hi) div 2;
    Sort(lo, mid);
    Sort(mid + 1, hi);
    for i := lo to mid do temp[i] := order[i];
    i := lo; j := mid + 1; k := lo;
    while (i <= mid) and (j <= hi) do
    begin
      if Before(order[j], temp[i]) then begin order[k] := order[j]; Inc(j); end
      else begin order[k] := temp[i]; Inc(i); end;
      Inc(k);
    end;
    while i <= mid do begin order[k] := temp[i]; Inc(i); Inc(k); end;
  end;

begin
  SetLength(temp, Length(order));
  Sort(0, High(order));
end;

{ SORT(block; which column; 1 up or -1 down; across) }
function FnSortF(const a: TNodeArray; s: TCellSource): TValue;
var
  b: TBlock;
  which, sense, across: Double;
  bad: TValue;
  order: array of Integer;
  i: Integer;
begin
  if not ArgBlock(a[0], s, b) then exit(ErrValue);
  if not OptNum(a, s, 1, 1, which, bad) then exit(bad);
  if not OptNum(a, s, 2, 1, sense, bad) then exit(bad);
  if not OptNum(a, s, 3, 0, across, bad) then exit(bad);
  if across <> 0 then Flip(b);
  if (which < 1) or (which >= b.Cols + 1) or ((sense <> 1) and (sense <> -1)) then exit(ErrValue);
  SetLength(order, b.Rows);
  for i := 0 to High(order) do order[i] := i;
  MergeSortRows(order, [b], [Trunc(which) - 1], [Trunc(sense)]);
  b := TakeRows(b, order, b.Rows);
  if across <> 0 then Flip(b);
  Result := GiveBlock(s, b);
end;

{ SORTBY(block; by; order; by; order ...) }
function FnSortBy(const a: TNodeArray; s: TCellSource): TValue;
var
  b: TBlock;
  keys: array of TBlock;
  col, sense: array of Integer;
  order: array of Integer;
  i, n: Integer;
  d: Double;
  bad: TValue;
  across: Boolean;
begin
  if not ArgBlock(a[0], s, b) then exit(ErrValue);
  n := Length(a) div 2;
  SetLength(keys, n);
  SetLength(col, n);
  SetLength(sense, n);
  across := False;
  for i := 0 to n - 1 do
  begin
    if not ArgBlock(a[1 + i * 2], s, keys[i]) then exit(ErrValue);
    if i = 0 then across := (keys[0].Rows = 1) and (keys[0].Cols = b.Cols) and (b.Cols > 1);
    if across then Flip(keys[i]);
    if not OptNum(a, s, 2 + i * 2, 1, d, bad) then exit(bad);
    if (d <> 1) and (d <> -1) then exit(ErrValue);
    sense[i] := Trunc(d);
  end;
  if across then Flip(b);
  for i := 0 to n - 1 do
    if (keys[i].Cols <> 1) or (keys[i].Rows <> b.Rows) then exit(ErrValue);
  SetLength(order, b.Rows);
  for i := 0 to High(order) do order[i] := i;
  MergeSortRows(order, keys, col, sense);
  b := TakeRows(b, order, b.Rows);
  if across then Flip(b);
  Result := GiveBlock(s, b);
end;

{ UNIQUE(block; across; only those found once) }
function FnUnique(const a: TNodeArray; s: TCellSource): TValue;
var
  b: TBlock;
  across, once: Double;
  bad: TValue;
  seen: TStringList;
  keep: array of Integer;
  times: array of Integer;
  i, c, n, at: Integer;
  key: string;
  v: TValue;
begin
  if not ArgBlock(a[0], s, b) then exit(ErrValue);
  if not OptNum(a, s, 1, 0, across, bad) then exit(bad);
  if not OptNum(a, s, 2, 0, once, bad) then exit(bad);
  if across <> 0 then Flip(b);
  seen := TStringList.Create;
  try
    seen.Sorted := True;
    seen.CaseSensitive := True;
    SetLength(keep, b.Rows);
    SetLength(times, b.Rows);
    n := 0;
    for i := 0 to b.Rows - 1 do
    begin
      key := '';
      for c := 0 to b.Cols - 1 do
      begin
        v := At_(b, i, c);
        if v.Kind = vkNum then key := key + IntToStr(RankOf(v)) + FloatToStr(v.Num) + #1
        else key := key + IntToStr(RankOf(v)) + AnsiLowerCase(v.Str) + #1;
      end;
      at := seen.IndexOf(key);
      if at >= 0 then Inc(times[PtrInt(seen.Objects[at])])
      else
      begin
        seen.AddObject(key, TObject(PtrInt(n)));
        keep[n] := i;
        times[n] := 1;
        Inc(n);
      end;
    end;
    if once <> 0 then
    begin
      at := 0;
      for i := 0 to n - 1 do
        if times[i] = 1 then begin keep[at] := keep[i]; Inc(at); end;
      n := at;
    end;
  finally
    seen.Free;
  end;
  if n = 0 then exit(ErrValue);
  b := TakeRows(b, keep, n);
  if across <> 0 then Flip(b);
  Result := GiveBlock(s, b);
end;

{ FILTER(block; which; what to give when none) }
function FnFilter(const a: TNodeArray; s: TCellSource): TValue;
var
  b, want: TBlock;
  keep: array of Integer;
  i, n: Integer;
  across: Boolean;
begin
  if not ArgBlock(a[0], s, b) or not ArgBlock(a[1], s, want) then exit(ErrValue);
  if (want.Cols = 1) and (want.Rows = b.Rows) then across := False
  else if (want.Rows = 1) and (want.Cols = b.Cols) then across := True
  else exit(ErrValue);
  if across then Flip(b);
  SetLength(keep, b.Rows);
  n := 0;
  for i := 0 to b.Rows - 1 do
  begin
    if want.V[i].Kind in [vkErr, vkNA] then exit(want.V[i]);
    if (want.V[i].Kind = vkStr) and not want.V[i].IsEmpty then exit(ErrValue);
    if (want.V[i].Kind = vkNum) and (want.V[i].Num <> 0) then begin keep[n] := i; Inc(n); end;
  end;
  if n = 0 then
  begin
    if (Length(a) > 2) and not IsOmitted(a[2]) then exit(a[2].Eval(s));
    exit(ErrValue);
  end;
  b := TakeRows(b, keep, n);
  if across then Flip(b);
  Result := GiveBlock(s, b);
end;

function FnSequence(const a: TNodeArray; s: TCellSource): TValue;
var rows, cols, first, step: Double; bad: TValue; z: TBlock; i: Integer;
begin
  if not OptNum(a, s, 0, 1, rows, bad) then exit(bad);
  if not OptNum(a, s, 1, 1, cols, bad) then exit(bad);
  if not OptNum(a, s, 2, 1, first, bad) then exit(bad);
  if not OptNum(a, s, 3, 1, step, bad) then exit(bad);
  if (rows < 1) or (cols < 1) or (Int(rows) * Int(cols) > BlockLimit) then exit(ErrValue);
  SizeBlock(z, Trunc(rows), Trunc(cols));
  for i := 0 to High(z.V) do z.V[i] := NumValue(first + step * i);
  Result := GiveBlock(s, z);
end;

{ VSTACK and HSTACK: blocks put under, or beside, each other; short ones filled with #N/A }
function Stack(const a: TNodeArray; s: TCellSource; beside: Boolean): TValue;
var
  parts: array of TBlock;
  z: TBlock;
  i, r, c, rows, cols, at: Integer;
begin
  SetLength(parts, Length(a));
  rows := 0; cols := 0;
  for i := 0 to High(a) do
  begin
    if not ArgBlock(a[i], s, parts[i]) then exit(ErrValue);
    if beside then Flip(parts[i]);
    rows := rows + parts[i].Rows;
    cols := Max(cols, parts[i].Cols);
  end;
  if Int64(rows) * cols > BlockLimit then exit(ErrValue);
  SizeBlock(z, rows, cols);
  at := 0;
  for i := 0 to High(parts) do
    for r := 0 to parts[i].Rows - 1 do
    begin
      for c := 0 to cols - 1 do
        if c < parts[i].Cols then z.V[at * cols + c] := At_(parts[i], r, c)
        else z.V[at * cols + c] := NAValue;
      Inc(at);
    end;
  if beside then Flip(z);
  Result := GiveBlock(s, z);
end;

function FnVStack(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Stack(a, s, False);
end;

function FnHStack(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Stack(a, s, True);
end;

{ TAKE and DROP: so many rows and columns from the start, or (less than 0) from the end }
function TakeDrop(const a: TNodeArray; s: TCellSource; drop: Boolean): TValue;
var
  b: TBlock;
  d: Double;
  bad: TValue;
  way, i, n, count, first: Integer;
  keep: array of Integer;
begin
  if not ArgBlock(a[0], s, b) then exit(ErrValue);
  for way := 0 to 1 do
  begin
    if (way + 1 <= High(a)) and not IsOmitted(a[way + 1]) then
    begin
      if not ArgNumber(a[way + 1], s, d, bad) then exit(bad);
      n := Trunc(Max(-BlockLimit, Min(BlockLimit, d)));
      if drop then
      begin
        count := b.Rows - Abs(n);
        if n >= 0 then first := n else first := 0;
      end
      else
      begin
        count := Min(Abs(n), b.Rows);
        if n >= 0 then first := 0 else first := b.Rows - count;
      end;
      if count < 1 then exit(ErrValue);
      SetLength(keep, count);
      for i := 0 to count - 1 do keep[i] := first + i;
      b := TakeRows(b, keep, count);
    end;
    Flip(b);
  end;
  Result := GiveBlock(s, b);
end;

function FnTake(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := TakeDrop(a, s, False);
end;

function FnDrop(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := TakeDrop(a, s, True);
end;

function Choose_(const a: TNodeArray; s: TCellSource; cols: Boolean): TValue;
var
  b, pick: TBlock;
  keep: array of Integer;
  i, j, n, at: Integer;
begin
  if not ArgBlock(a[0], s, b) then exit(ErrValue);
  if cols then Flip(b);
  keep := nil;
  n := 0;
  for i := 1 to High(a) do
  begin
    if not ArgBlock(a[i], s, pick) then exit(ErrValue);
    for j := 0 to High(pick.V) do
    begin
      if pick.V[j].Kind <> vkNum then exit(ErrValue);
      at := Trunc(pick.V[j].Num);
      if at < 0 then at := b.Rows + at + 1;
      if (at < 1) or (at > b.Rows) or (n >= 100000) then exit(ErrValue);
      SetLength(keep, n + 1);
      keep[n] := at - 1;
      Inc(n);
    end;
  end;
  b := TakeRows(b, keep, n);
  if cols then Flip(b);
  Result := GiveBlock(s, b);
end;

function FnChooseCols(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Choose_(a, s, True);
end;

function FnChooseRows(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := Choose_(a, s, False);
end;

{ TOCOL and TOROW (block; 1 leave out blanks, 2 errors, 3 both; down the columns first) }
function OneLine(const a: TNodeArray; s: TCellSource; row: Boolean): TValue;
var
  b, z: TBlock;
  skip, down: Double;
  bad, v: TValue;
  i, n, what: Integer;
begin
  if not ArgBlock(a[0], s, b) then exit(ErrValue);
  if not OptNum(a, s, 1, 0, skip, bad) then exit(bad);
  if not OptNum(a, s, 2, 0, down, bad) then exit(bad);
  if down <> 0 then Flip(b);
  what := Trunc(skip);
  SizeBlock(z, Length(b.V), 1);
  n := 0;
  for i := 0 to High(b.V) do
  begin
    v := b.V[i];
    if ((what and 1) <> 0) and v.IsEmpty then continue;
    if ((what and 2) <> 0) and (v.Kind in [vkErr, vkNA]) then continue;
    z.V[n] := v;
    Inc(n);
  end;
  if n = 0 then exit(ErrValue);
  z.Rows := n;
  SetLength(z.V, n);
  if row then Flip(z);
  Result := GiveBlock(s, z);
end;

function FnToCol(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := OneLine(a, s, False);
end;

function FnToRow(const a: TNodeArray; s: TCellSource): TValue;
begin
  Result := OneLine(a, s, True);
end;

procedure RegisterMatrixFunctions;
begin
  RegisterOFFunc('TRANSPOSE', 1, 1, @FnTranspose);
  RegisterOFFunc('MMULT', 2, 2, @FnMMult);
  RegisterOFFunc('MINVERSE', 1, 1, @FnMInverse);
  RegisterOFFunc('MDETERM', 1, 1, @FnMDeterm);
  RegisterOFFunc('MUNIT', 1, 1, @FnMUnit);
  RegisterOFFunc('FREQUENCY', 2, 2, @FnFrequency);
  RegisterOFFunc('LINEST', 1, 4, @FnLinEst);
  RegisterOFFunc('LOGEST', 1, 4, @FnLogEst);
  RegisterOFFunc('TREND', 1, 4, @FnTrend);
  RegisterOFFunc('GROWTH', 1, 4, @FnGrowth);
  RegisterOFFunc('SORT', 1, 4, @FnSortF);
  RegisterOFFunc('SORTBY', 2, 255, @FnSortBy);
  RegisterOFFunc('UNIQUE', 1, 3, @FnUnique);
  RegisterOFFunc('FILTER', 2, 3, @FnFilter);
  RegisterOFFunc('SEQUENCE', 1, 4, @FnSequence);
  RegisterOFFunc('VSTACK', 1, 255, @FnVStack);
  RegisterOFFunc('HSTACK', 1, 255, @FnHStack);
  RegisterOFFunc('TAKE', 2, 3, @FnTake);
  RegisterOFFunc('DROP', 2, 3, @FnDrop);
  RegisterOFFunc('CHOOSECOLS', 2, 255, @FnChooseCols);
  RegisterOFFunc('CHOOSEROWS', 2, 255, @FnChooseRows);
  RegisterOFFunc('TOCOL', 1, 3, @FnToCol);
  RegisterOFFunc('TOROW', 1, 3, @FnToRow);
end;
