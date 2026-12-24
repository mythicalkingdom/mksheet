{ Form controls on a sheet (check boxes, option buttons, lists, spinners, scroll bars): what they show and what using
  one writes.  The linked cell, when there is one, is what the control shows. }
unit uControls;

{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, uSheet, uStyles, uCalc;

type
  { a cell a control writes when it is used, and what is typed into it }
  TControlWrite = record
    Sheet: TSheet;                { nil: nothing to write }
    R, C: Integer;
    Text: string;
  end;

{ the group box an option button stands in, its number in the list; -1: none }
function ControlGroup(const list: TFormButtonArray; i: Integer): Integer;
{ the linked cell as the file has it: for an option button, the one of its group }
function ControlLink(const list: TFormButtonArray; i: Integer): string;
{ a check box: 0 off, 1 on, 2 neither.  An option button: 1 when chosen.  A list: the entry chosen, from 1, 0 none.
  A spinner or scroll bar: its number }
function ControlValue(sh: TSheet; calc: TCalc; const list: TFormButtonArray; i: Integer): Integer;
{ the entries of a drop-down or list box }
procedure ControlItems(sh: TSheet; calc: TCalc; const b: TFormButton; items: TStrings);
{ gives control i the value: the list is changed (option buttons of the group go off), and write says what the
  linked cell gets }
procedure SetControlValue(sh: TSheet; calc: TCalc; var list: TFormButtonArray; i, value: Integer; out write: TControlWrite);

implementation

uses Math, uValidate, uCondFmt, uCellFmt, uFilter;

function Inside(const b, box: TFormButton): Boolean;
begin
  Result := ((b.R1 > box.R1) or ((b.R1 = box.R1) and (b.DY1 >= box.DY1))) and
    ((b.R1 < box.R2) or ((b.R1 = box.R2) and (b.DY1 < box.DY2))) and
    ((b.C1 > box.C1) or ((b.C1 = box.C1) and (b.DX1 >= box.DX1))) and
    ((b.C1 < box.C2) or ((b.C1 = box.C2) and (b.DX1 < box.DX2)));
end;

function ControlGroup(const list: TFormButtonArray; i: Integer): Integer;
var
  k: Integer;
begin
  Result := -1;
  for k := 0 to High(list) do
    if (list[k].Kind = ctGroup) and Inside(list[i], list[k]) then Result := k;
end;

function ControlLink(const list: TFormButtonArray; i: Integer): string;
var
  k, group: Integer;
begin
  Result := list[i].Link;
  if list[i].Kind <> ctOption then exit;
  group := ControlGroup(list, i);
  for k := 0 to High(list) do
    if (list[k].Kind = ctOption) and (list[k].Link <> '') and (ControlGroup(list, k) = group) then exit(list[k].Link);
end;

{ the place of an option button among those of its group, from 1 }
function OptionNumber(const list: TFormButtonArray; i: Integer): Integer;
var
  k, group: Integer;
begin
  Result := 0;
  group := ControlGroup(list, i);
  for k := 0 to i do
    if (list[k].Kind = ctOption) and (ControlGroup(list, k) = group) then Inc(Result);
end;

function LinkedCell(sh: TSheet; calc: TCalc; const link: string; out at: TSheet; out r, c: Integer): Boolean;
var
  g: TRange;
begin
  Result := (link <> '') and ValRef(sh, link, calc, at, g);
  if not Result and (link <> '') and (calc <> nil) then Result := calc.Book.FindName(sh, link, at, g);
  if not Result then exit;
  r := g.R1;
  c := g.C1;
end;

function ControlValue(sh: TSheet; calc: TCalc; const list: TFormButtonArray; i: Integer): Integer;
var
  at: TSheet;
  r, c: Integer;
  cell: TCell;
  d: Double;
  s: string;
begin
  Result := list[i].Value;
  if not LinkedCell(sh, calc, ControlLink(list, i), at, r, c) then exit;
  cell := at.Find(r, c);
  if list[i].Kind = ctCheck then
  begin
    s := AutoText(at, r, c);
    if SameText(s, 'TRUE') then exit(1);
    if Copy(s, 1, 1) = '#' then exit(2);
    Exit(Ord((cell <> nil) and CellNumber(cell, d) and (d <> 0)));
  end;
  if (cell = nil) or not CellNumber(cell, d) or (Abs(d) > 1E9) then d := 0;
  if list[i].Kind = ctOption then exit(Ord(Round(d) = OptionNumber(list, i)));
  Result := Round(d);
end;

procedure ControlItems(sh: TSheet; calc: TCalc; const b: TFormButton; items: TStrings);
var
  rule: TValRule;
  at: TSheet;
  g: TRange;
  found: Boolean;
  r, c: Integer;
begin
  items.Clear;
  if b.Source = '' then exit;
  found := ValRef(sh, b.Source, calc, at, g);
  if not found and (calc <> nil) then found := calc.Book.FindName(sh, b.Source, at, g);
  if not found then exit;
  { every cell has its place in the list, an empty one too }
  for r := g.R1 to g.R2 do
    for c := g.C1 to g.C2 do
    begin
      items.Add(AutoText(at, r, c));
      if items.Count >= 10000 then exit;
    end;
end;

procedure SetControlValue(sh: TSheet; calc: TCalc; var list: TFormButtonArray; i, value: Integer; out write: TControlWrite);
var
  k, group: Integer;
  items: TStringList;
begin
  write := Default(TControlWrite);
  if list[i].Kind in [ctSpin, ctScroll] then value := Max(list[i].Min, Min(list[i].Max, value));
  if list[i].Kind in [ctDrop, ctList] then
  begin
    items := TStringList.Create;
    try
      ControlItems(sh, calc, list[i], items);
      value := Max(0, Min(items.Count, value));
    finally
      items.Free;
    end;
  end;
  list := Copy(list);
  if list[i].Kind = ctOption then
  begin
    group := ControlGroup(list, i);
    for k := 0 to High(list) do
      if (list[k].Kind = ctOption) and (ControlGroup(list, k) = group) then list[k].Value := Ord(k = i);
  end
  else list[i].Value := value;
  if not LinkedCell(sh, calc, ControlLink(list, i), write.Sheet, write.R, write.C) then
  begin
    write.Sheet := nil;
    exit;
  end;
  case list[i].Kind of
    { a truth value, as a cell holds one }
    ctCheck: if value = 1 then write.Text := '=TRUE()' else write.Text := '=FALSE()';
    ctOption: write.Text := IntToStr(OptionNumber(list, i));
    ctDrop, ctList, ctSpin, ctScroll: write.Text := IntToStr(value);
  else
    write.Sheet := nil;
  end;
end;

end.
