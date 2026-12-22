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

{ Helper programs in the spreadsheet (no GUI): a small separate program that returns a value, or a block of values that
  fills several cells.  A helper is a command line: "<command> describe" prints what it offers; "<command> run <action>"
  reads a JSON request on standard input and prints a JSON answer.  The protocol is the one of mkwrite and mkpresent
  (version 1), with "value" and "values" added for spreadsheets; see mkcalc's docs/HELPERS.md.
  (uHelper is the other direction: a program that drives a workbook.) }
unit uCellHelper;
{$mode objfpc}{$H+}

interface

uses
  Classes, SysUtils, uSheet;

const
  HelperProtocol = 1;
  MaxSentCells = 10000;          { a larger selection is described, but its values are not sent }

type
  THelperAction = record
    Id, Caption, Menu: string;
    CanEdit: Boolean;
    Key: string;                  { a key the helper suggests; the user's own assignment wins }
  end;

  THelperInfo = record
    Command: string;
    Name: string;
    Actions: array of THelperAction;
  end;

  THelperKind = (hvEmpty, hvNumber, hvText, hvBool, hvFormula);
  THelperValue = record
    Kind: THelperKind;
    Num: Double;                  { a number; for a truth value 0 or 1 }
    Text: string;                 { a text or a formula }
  end;
  THelperRow = array of THelperValue;

  TCellReply = record
    Ok, Cancelled: Boolean;
    Error, Notice: string;
    Rows: array of THelperRow;    { one value is one row of one }
    Height, Width: Integer;       { the block: rows may be shorter than Width }
  end;

  TWaitProc = procedure of object;

{ The helpers file: lines "command = <command line>" and "key = <combo> : <helper name>/<action id>" }
procedure ReadHelperConfig(const FileName: string; Commands, Keys: TStrings);
procedure WriteHelperConfig(const FileName: string; Commands, Keys: TStrings);
function DescribeHelper(const Command: string; out Info: THelperInfo; out Err: string): Boolean;

{ the request for an action, with the cells of the selection g }
function HelperRequest(sh: TSheet; const sheetName: string; const g: TRange; const ActionId: string): string;
{ an answer of a helper; False (with Reply.Error) when it is not one that can be used }
function ParseCellReply(const Text: RawByteString; out Reply: TCellReply): Boolean;
function RunCellHelper(const Info: THelperInfo; const Request, ActionId: string; Wait: TWaitProc; out Reply: TCellReply): Boolean;

{ how many cells that hold something the block would write over, with its top left corner at (r, c) }
function HelperOverwrites(sh: TSheet; r, c: Integer; const Reply: TCellReply): Integer;
{ puts the block at (r, c); '' or why it could not (it does not fit on the sheet) }
function PutHelperReply(sh: TSheet; r, c: Integer; const Reply: TCellReply): string;

implementation

uses
  Process, fpjson, jsonparser, uLimits, uFormula, uCsv;

procedure ReadHelperConfig(const FileName: string; Commands, Keys: TStrings);
var
  sl: TStringList;
  i, k: Integer;
  ln, v: string;
begin
  Commands.Clear;
  Keys.Clear;
  if not FileExists(FileName) then Exit;
  sl := TStringList.Create;
  try
    sl.LoadFromFile(FileName);
    for i := 0 to sl.Count - 1 do
    begin
      ln := Trim(sl[i]);
      if (ln = '') or (ln[1] = '#') then Continue;
      k := Pos('=', ln);
      if (k > 0) and (LowerCase(Trim(Copy(ln, 1, k - 1))) = 'key') then
      begin
        v := Trim(Copy(ln, k + 1, MaxInt));
        k := Pos(' : ', v);
        if k > 0 then Keys.Add(Trim(Copy(v, 1, k - 1)) + '|' + Trim(Copy(v, k + 3, MaxInt)));
      end
      else if (k > 0) and (LowerCase(Trim(Copy(ln, 1, k - 1))) = 'command') then Commands.Add(Trim(Copy(ln, k + 1, MaxInt)))
      else Commands.Add(ln);
    end;
  finally
    sl.Free;
  end;
end;

procedure WriteHelperConfig(const FileName: string; Commands, Keys: TStrings);
var
  sl: TStringList;
  i, k: Integer;
begin
  sl := TStringList.Create;
  try
    sl.Add('# Helper programs for mkcalc (see docs/HELPERS.md). One command per line; key assigns a key to a helper action.');
    for i := 0 to Commands.Count - 1 do sl.Add('command = ' + Commands[i]);
    for i := 0 to Keys.Count - 1 do
    begin
      k := Pos('|', Keys[i]);
      if k > 0 then sl.Add('key = ' + Copy(Keys[i], 1, k - 1) + ' : ' + Copy(Keys[i], k + 1, MaxInt));
    end;
    ForceDirectories(ExtractFilePath(FileName));
    sl.SaveToFile(FileName);
  finally
    sl.Free;
  end;
end;

{ runs the command with extra arguments, input on stdin; the output of stdout; False when it could not run or failed }
function Exec(const Command: string; const Args: array of string; const Input: RawByteString; Wait: TWaitProc;
  TimeoutMs: Integer; out Output: RawByteString; out Err: string): Boolean;
var
  p: TProcess;
  parts: TStringList;
  i, n: Integer;
  buf: array[0..4095] of Byte;
  waited: QWord;
  errText: RawByteString;

  procedure Drain;
  begin
    while p.Output.NumBytesAvailable > 0 do
    begin
      n := p.Output.Read(buf, SizeOf(buf));
      if n <= 0 then Break;
      SetLength(Output, Length(Output) + n);
      Move(buf, Output[Length(Output) - n + 1], n);
    end;
    while p.Stderr.NumBytesAvailable > 0 do
    begin
      n := p.Stderr.Read(buf, SizeOf(buf));
      if n <= 0 then Break;
      SetLength(errText, Length(errText) + n);
      Move(buf, errText[Length(errText) - n + 1], n);
    end;
  end;

begin
  Result := False;
  Output := '';
  errText := '';
  Err := '';
  p := TProcess.Create(nil);
  parts := TStringList.Create;
  try
    CommandToList(Command, parts);
    if parts.Count = 0 then begin Err := 'empty command'; Exit; end;
    p.Executable := parts[0];
    for i := 1 to parts.Count - 1 do p.Parameters.Add(parts[i]);
    for i := 0 to High(Args) do p.Parameters.Add(Args[i]);
    p.Options := [poUsePipes, poNoConsole];
    try
      p.Execute;
    except
      on E: Exception do begin Err := 'cannot start ' + parts[0] + ': ' + E.Message; Exit; end;
    end;
    if Input <> '' then p.Input.Write(Input[1], Length(Input));
    p.CloseInput;
    waited := 0;
    while p.Running do
    begin
      Drain;
      if Assigned(Wait) then Wait;
      Sleep(20);
      Inc(waited, 20);
      if (TimeoutMs > 0) and (waited > QWord(TimeoutMs)) then
      begin
        p.Terminate(1);
        Err := 'the helper did not answer in time';
        Exit;
      end;
    end;
    Drain;
    if p.ExitStatus <> 0 then
    begin
      errText := Trim(errText);
      if errText = '' then Err := 'the helper failed (exit code ' + IntToStr(p.ExitStatus) + ')'
      else Err := Copy(errText, 1, Pos(#10, errText + #10) - 1);
      Exit;
    end;
    Result := True;
  finally
    parts.Free;
    p.Free;
  end;
end;

function ParseObject(const Text: RawByteString; out Obj: TJSONObject; out Err: string): Boolean;
var
  d: TJSONData;
  ms: TMemoryStream;
begin
  Obj := nil;
  Result := False;
  ms := TMemoryStream.Create;
  try
    if Length(Text) > 0 then ms.WriteBuffer(Text[1], Length(Text));
    ms.Position := 0;
    d := GetJSON(ms, False);
  except
    on E: Exception do begin ms.Free; Err := 'the helper answered with something that is not JSON'; Exit; end;
  end;
  ms.Free;
  if not (d is TJSONObject) then begin d.Free; Err := 'the helper did not answer with a JSON object'; Exit; end;
  Obj := TJSONObject(d);
  Result := True;
end;

function DescribeHelper(const Command: string; out Info: THelperInfo; out Err: string): Boolean;
var
  outp: RawByteString;
  o: TJSONObject;
  arr: TJSONArray;
  a: TJSONObject;
  i: Integer;
begin
  Result := False;
  Info := Default(THelperInfo);
  Info.Command := Command;
  if not Exec(Command, ['describe'], '', nil, 10000, outp, Err) then Exit;
  if not ParseObject(outp, o, Err) then Exit;
  try
    if o.Get('protocol', 0) <> HelperProtocol then begin Err := 'the helper speaks another protocol version'; Exit; end;
    Info.Name := o.Get('name', '');
    if Info.Name = '' then begin Err := 'the helper has no name'; Exit; end;
    arr := o.Find('actions', jtArray) as TJSONArray;
    if arr <> nil then
      for i := 0 to arr.Count - 1 do
        if arr[i] is TJSONObject then
        begin
          a := TJSONObject(arr[i]);
          if (a.Get('id', '') = '') or (a.Get('label', '') = '') then Continue;
          SetLength(Info.Actions, Length(Info.Actions) + 1);
          with Info.Actions[High(Info.Actions)] do
          begin
            Id := a.Get('id', '');
            Caption := a.Get('label', '');
            Menu := a.Get('menu', 'Insert');
            CanEdit := a.Get('edit', False);
            Key := a.Get('key', '');
          end;
        end;
    Result := True;
  finally
    o.Free;
  end;
end;


function JStr(o: TJSONObject; const Name: string): UTF8String;
var
  x: TJSONData;
begin
  x := o.Find(Name);
  if (x <> nil) and (x.JSONType = jtString) then Result := x.AsString else Result := '';
end;

function CellJson(sh: TSheet; r, c: Integer): TJSONData;
var
  cell: TCell;
  d: Double;
begin
  cell := sh.Find(r, c);
  if (cell = nil) or ((cell.Formula = nil) and (cell.Raw = '')) then exit(TJSONNull.Create);
  if cell.Formula <> nil then
  begin
    if cell.Val.Kind = vkNum then
    begin
      if cell.Val.IsBool then exit(TJSONBoolean.Create(cell.Val.Num <> 0));
      exit(TJSONFloatNumber.Create(cell.Val.Num));
    end;
    if cell.Val.Kind = vkStr then exit(TJSONString.Create(cell.Val.Str));
    exit(TJSONString.Create(ErrText(cell.Val)));
  end;
  if IsNumberLiteral(cell.Raw, d) then
  begin
    if (Frac(d) = 0) and (Abs(d) < 1e15) then exit(TJSONInt64Number.Create(Trunc(d)));
    exit(TJSONFloatNumber.Create(d));
  end;
  Result := TJSONString.Create(CellText(sh, r, c, False));
end;

function HelperRequest(sh: TSheet; const sheetName: string; const g: TRange; const ActionId: string): string;
var
  req, cells: TJSONObject;
  values, row: TJSONArray;
  r, c: Integer;
  text: string;
begin
  req := TJSONObject.Create;
  try
    req.Add('protocol', HelperProtocol);
    req.Add('program', 'mkcalc');
    req.Add('action', ActionId);
    req.Add('mode', 'new');
    cells := TJSONObject.Create;
    cells.Add('sheet', sheetName);
    if (g.R1 = g.R2) and (g.C1 = g.C2) then cells.Add('range', ColName(g.C1) + IntToStr(g.R1))
    else cells.Add('range', ColName(g.C1) + IntToStr(g.R1) + ':' + ColName(g.C2) + IntToStr(g.R2));
    cells.Add('rows', g.R2 - g.R1 + 1);
    cells.Add('columns', g.C2 - g.C1 + 1);
    text := '';
    if Int64(g.R2 - g.R1 + 1) * (g.C2 - g.C1 + 1) <= MaxSentCells then
    begin
      values := TJSONArray.Create;
      for r := g.R1 to g.R2 do
      begin
        row := TJSONArray.Create;
        if r > g.R1 then text := text + #10;
        for c := g.C1 to g.C2 do
        begin
          row.Add(CellJson(sh, r, c));
          if c > g.C1 then text := text + #9;
          text := text + CellText(sh, r, c, True);
        end;
        values.Add(row);
      end;
      cells.Add('values', values);
    end;
    { as in mkwrite: the plain text of the selection }
    req.Add('selection', Trim(text));
    req.Add('cells', cells);
    req.Add('paragraphStyles', TJSONArray.Create);
    req.Add('characterStyles', TJSONArray.Create);
    Result := req.AsJSON;
  finally
    req.Free;
  end;
end;

{ one plain value of an answer; False for an array or an object }
function Scalar(x: TJSONData; out v: THelperValue): Boolean;
var
  s: UTF8String;
begin
  v := Default(THelperValue);
  Result := True;
  case x.JSONType of
    jtNull: v.Kind := hvEmpty;
    jtNumber: begin v.Kind := hvNumber; v.Num := x.AsFloat; end;
    jtBoolean: begin v.Kind := hvBool; v.Num := Ord(x.AsBoolean); end;
    jtString:
      begin
        s := x.AsString;
        v.Text := s;
        if s = '' then v.Kind := hvEmpty
        else if (Length(s) > 1) and (s[1] = '=') then v.Kind := hvFormula
        else v.Kind := hvText;
      end;
  else
    Result := False;
  end;
end;

procedure AddRow(var Reply: TCellReply; const row: THelperRow);
var
  n: Integer;
begin
  n := Length(Reply.Rows);
  SetLength(Reply.Rows, n + 1);
  Reply.Rows[n] := row;
  Reply.Height := n + 1;
  if Length(row) > Reply.Width then Reply.Width := Length(row);
end;

{ "values": a list of rows; a plain value in the list is a row of its own (so a flat list is a column) }
function ReadValues(arr: TJSONArray; var Reply: TCellReply): Boolean;
var
  i, j: Integer;
  row: THelperRow;
  total: Int64;
begin
  Result := False;
  total := 0;
  for i := 0 to arr.Count - 1 do
  begin
    row := nil;
    if arr[i] is TJSONArray then
    begin
      SetLength(row, TJSONArray(arr[i]).Count);
      for j := 0 to High(row) do
        if not Scalar(TJSONArray(arr[i])[j], row[j]) then exit;
    end
    else
    begin
      SetLength(row, 1);
      if not Scalar(arr[i], row[0]) then exit;
    end;
    AddRow(Reply, row);
    Inc(total, Length(row));
    if total > 1000000 then exit;
  end;
  Result := True;
end;

{ an answer made for mkwrite: each paragraph is a cell, one under the other }
procedure ReadParagraphs(arr: TJSONArray; var Reply: TCellReply);
var
  i, j: Integer;
  runs: TJSONArray;
  s: UTF8String;
  row: THelperRow;
begin
  for i := 0 to arr.Count - 1 do
  begin
    if not (arr[i] is TJSONObject) then continue;
    s := '';
    runs := TJSONObject(arr[i]).Find('runs', jtArray) as TJSONArray;
    if runs <> nil then
      for j := 0 to runs.Count - 1 do
        if runs[j] is TJSONObject then s := s + JStr(TJSONObject(runs[j]), 'text');
    if s = '' then s := JStr(TJSONObject(arr[i]), 'text');
    row := nil;
    SetLength(row, 1);
    row[0] := Default(THelperValue);
    row[0].Kind := hvText;
    row[0].Text := s;
    AddRow(Reply, row);
  end;
end;

function ParseCellReply(const Text: RawByteString; out Reply: TCellReply): Boolean;
var
  o: TJSONObject;
  row: THelperRow;
  err: string;
begin
  Result := False;
  Reply := Default(TCellReply);
  if not ParseObject(Text, o, err) then begin Reply.Error := err; exit; end;
  try
    if o.Get('cancelled', False) then begin Reply.Cancelled := True; Reply.Ok := True; exit(True); end;
    if not o.Get('ok', False) then
    begin
      Reply.Error := JStr(o, 'error');
      if Reply.Error = '' then Reply.Error := 'the helper reported a failure';
      exit;
    end;
    Reply.Notice := JStr(o, 'notice');
    if o.Find('values') <> nil then
    begin
      if (not (o.Find('values') is TJSONArray)) or not ReadValues(TJSONArray(o.Find('values')), Reply) then
      begin
        Reply.Error := 'the helper''s "values" must be a list of rows of plain values (at most a million)';
        exit;
      end;
    end
    else if o.Find('value') <> nil then
    begin
      SetLength(row, 1);
      if not Scalar(o.Find('value'), row[0]) then begin Reply.Error := 'the helper''s "value" must be a plain value'; exit; end;
      AddRow(Reply, row);
    end
    else if o.Find('paragraphs') is TJSONArray then ReadParagraphs(TJSONArray(o.Find('paragraphs')), Reply);
    if (Reply.Height = 0) or (Reply.Width = 0) then begin Reply.Error := 'the helper returned nothing'; exit; end;
    Reply.Ok := True;
    Result := True;
  finally
    o.Free;
  end;
end;

function RunCellHelper(const Info: THelperInfo; const Request, ActionId: string; Wait: TWaitProc; out Reply: TCellReply): Boolean;
var
  outp: RawByteString;
  err: string;
begin
  Reply := Default(TCellReply);
  if not Exec(Info.Command, ['run', ActionId], RawByteString(Request), Wait, 600000, outp, err) then
  begin
    Reply.Error := err;
    exit(False);
  end;
  Result := ParseCellReply(outp, Reply);
end;

function HelperOverwrites(sh: TSheet; r, c: Integer; const Reply: TCellReply): Integer;
var
  i, j: Integer;
  cell: TCell;
begin
  Result := 0;
  for i := 0 to Reply.Height - 1 do
    for j := 0 to Reply.Width - 1 do
    begin
      cell := sh.Find(r + i, c + j);
      if (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) then Inc(Result);
    end;
end;

function PutHelperReply(sh: TSheet; r, c: Integer; const Reply: TCellReply): string;
var
  i, j: Integer;
  v: THelperValue;
  raw, fmt: string;
begin
  Result := '';
  if (r + Reply.Height - 1 > MaxRow) or (c + Reply.Width - 1 > MaxCol) then
    exit('The result (' + IntToStr(Reply.Height) + ' rows by ' + IntToStr(Reply.Width) + ' columns) does not fit on the sheet here.');
  for i := 0 to Reply.Height - 1 do
    for j := 0 to Reply.Width - 1 do
    begin
      { a short row leaves the rest of the block empty }
      v := Default(THelperValue);
      if j < Length(Reply.Rows[i]) then v := Reply.Rows[i][j];
      case v.Kind of
        hvEmpty: raw := '';
        hvNumber: raw := NumToRaw(v.Num);
        hvBool: if v.Num <> 0 then raw := '=TRUE()' else raw := '=FALSE()';
        hvFormula: raw := EntryToRaw(v.Text, False, True, fmt);
      else
        raw := '''' + v.Text;          { a text stays a text, even when it looks like a number }
      end;
      sh.Put(r + i, c + j, raw);
    end;
end;

end.
