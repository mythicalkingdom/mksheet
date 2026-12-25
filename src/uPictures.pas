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

{ The pictures of a sheet.  They are among what is held for .xlsx files (TSheetLayout.Kept): here is what shows one,
  moves it and makes a new one.  Lengths are in points; a file counts in EMU, 12700 to a point. }
unit uPictures;
{$mode objfpc}{$H+}

interface

uses uStyles;

const
  EmuPerPoint = 12700;

function IsPicture(const k: TKeptItem): Boolean;
function PictureCount(lay: TSheetLayout): Integer;
{ where the n-th picture (from 0) is among the kept items; -1 when there are fewer }
function PictureIndex(lay: TSheetLayout; n: Integer): Integer;
{ the bytes of the picture's file, as it is in the workbook }
function PictureData(const k: TKeptItem): RawByteString;
{ its top left corner, DX, DY points inside cell (Row, Col), and its size }
procedure PicturePlace(lay: TSheetLayout; const k: TKeptItem; out row, col: Integer; out dx, dy, w, h: Double);
{ moved or sized: from then on it keeps its size whatever the rows and columns do }
procedure SetPicturePlace(var k: TKeptItem; row, col: Integer; dx, dy, w, h: Double);
{ a picture of the file data (ext 'png' or 'jpg'), number n on its sheet }
function NewPicture(const data: RawByteString; const ext: string; n, row, col: Integer; w, h: Double): TKeptItem;

implementation

uses SysUtils, StrUtils;

function ImageRel(const k: TKeptItem): Integer;
var
  i: Integer;
begin
  for i := 0 to High(k.Rels) do
    if (not k.Rels[i].External) and (Pos('/image', k.Rels[i].Kind) > 0) and (k.Rels[i].Data <> '') then exit(i);
  Result := -1;
end;

function IsPicture(const k: TKeptItem): Boolean;
begin
  Result := (not k.IsLink) and not k.Control and (ImageRel(k) >= 0) and (Pos(':pic', k.Xml) > 0);
end;

function PictureCount(lay: TSheetLayout): Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 0 to High(lay.Kept) do
    if IsPicture(lay.Kept[i]) then Inc(Result);
end;

function PictureIndex(lay: TSheetLayout; n: Integer): Integer;
var
  i: Integer;
begin
  for i := 0 to High(lay.Kept) do
    if IsPicture(lay.Kept[i]) then
    begin
      if n = 0 then exit(i);
      Dec(n);
    end;
  Result := -1;
end;

function PictureData(const k: TKeptItem): RawByteString;
var
  i: Integer;
begin
  i := ImageRel(k);
  if i < 0 then Result := '' else Result := k.Rels[i].Data;
end;

procedure PicturePlace(lay: TSheetLayout; const k: TKeptItem; out row, col: Integer; out dx, dy, w, h: Double);
var
  i: Integer;
begin
  row := k.R1;
  col := k.C1;
  dx := k.DX1 / EmuPerPoint;
  dy := k.DY1 / EmuPerPoint;
  if k.OneCell then
  begin
    w := k.DX2 / EmuPerPoint;
    h := k.DY2 / EmuPerPoint;
  end
  else
  begin
    w := k.DX2 / EmuPerPoint - dx;
    for i := k.C1 to k.C2 - 1 do w := w + lay.ColWidth(i);
    h := k.DY2 / EmuPerPoint - dy;
    for i := k.R1 to k.R2 - 1 do h := h + lay.RowHeight(i);
  end;
  if w < 4 then w := 4;
  if h < 4 then h := 4;
end;

procedure SetPicturePlace(var k: TKeptItem; row, col: Integer; dx, dy, w, h: Double);
begin
  k.OneCell := True;
  k.EditAs := '';
  k.R1 := row; k.R2 := row;
  k.C1 := col; k.C2 := col;
  k.DX1 := Round(dx * EmuPerPoint);
  k.DY1 := Round(dy * EmuPerPoint);
  k.DX2 := Round(w * EmuPerPoint);
  k.DY2 := Round(h * EmuPerPoint);
end;

function NewPicture(const data: RawByteString; const ext: string; n, row, col: Integer; w, h: Double): TKeptItem;
const
  NsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
begin
  Result := Default(TKeptItem);
  SetPicturePlace(Result, row, col, 0, 0, w, h);
  SetLength(Result.Rels, 1);
  Result.Rels[0].Id := 'rId1';
  Result.Rels[0].Kind := NsR + '/image';
  Result.Rels[0].Target := 'xl/media/image1.' + ext;
  Result.Rels[0].Data := data;
  Result.Xml := '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + IntToStr(n + 1) + '" name="Picture ' + IntToStr(n) + '"/>' +
    '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill>' +
    '<a:blip xmlns:r="' + NsR + '" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
    '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + IntToStr(Result.DX2) + '" cy="' + IntToStr(Result.DY2) + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>';
end;

end.
