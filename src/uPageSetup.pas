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

{ How a sheet is set up for printing, held as Excel says it: margins in inches, headers and footers with its codes
  (&L &C &R parts, &P page, &N pages, &D date, &T time, &F file, &A sheet). }
unit uPageSetup;
{$mode objfpc}{$H+}

interface

type
  TPageSetup = record
    Present: Boolean;                 { False: the sheet has no setup of its own }
    Paper: Integer;                   { Excel's number: 1 Letter, 5 Legal, 8 A3, 9 A4; 0 not said }
    Landscape: Boolean;
    Left, Right, Top, Bottom: Double; { to the cells }
    HeadAt, FootAt: Double;           { from the edge to the header and footer }
    Scale: Integer;                   { percent; used when not Fit }
    Fit: Boolean;                     { as many pages as this, whatever the scale; 0 as many as it takes }
    FitWide, FitTall: Integer;
    Gridlines, CentreH, CentreV: Boolean;
    Headings: Boolean;                { the row and column headings are printed; only kept }
    Header, Footer: string;
    { what an Excel file said besides, written back as it was }
    MoreAttrs, HeaderAttrs, MoreHeaders: string;
  end;

{ what Excel starts from }
function ExcelPageSetup: TPageSetup;
{ a header or footer in its left, middle and right parts; text before any of &L &C &R is the middle's }
procedure HeaderParts(const s: string; out l, c, r: string);
function JoinHeader(const l, c, r: string): string;
function SamePageSetup(const a, b: TPageSetup): Boolean;

implementation

function ExcelPageSetup: TPageSetup;
begin
  Result := Default(TPageSetup);
  Result.Present := True;
  Result.Left := 0.7; Result.Right := 0.7;
  Result.Top := 0.75; Result.Bottom := 0.75;
  Result.HeadAt := 0.3; Result.FootAt := 0.3;
  Result.Scale := 100;
  Result.FitWide := 1; Result.FitTall := 1;
end;

procedure HeaderParts(const s: string; out l, c, r: string);
var
  i, at: Integer;

  procedure Add(const t: string);
  begin
    case at of
      0: l := l + t;
      1: c := c + t;
    else r := r + t;
    end;
  end;

begin
  l := ''; c := ''; r := '';
  at := 1;
  i := 1;
  while i <= Length(s) do
  begin
    if (s[i] = '&') and (i < Length(s)) then
    begin
      case UpCase(s[i + 1]) of
        'L': at := 0;
        'C': at := 1;
        'R': at := 2;
      else
        Add(Copy(s, i, 2));        { && among them }
      end;
      Inc(i, 2);
      continue;
    end;
    Add(s[i]);
    Inc(i);
  end;
end;

function JoinHeader(const l, c, r: string): string;
begin
  Result := '';
  if l <> '' then Result := Result + '&L' + l;
  if c <> '' then Result := Result + '&C' + c;
  if r <> '' then Result := Result + '&R' + r;
end;

function SamePageSetup(const a, b: TPageSetup): Boolean;
begin
  Result := (a.Present = b.Present) and (a.Paper = b.Paper) and (a.Landscape = b.Landscape) and
    (Abs(a.Left - b.Left) < 1E-4) and (Abs(a.Right - b.Right) < 1E-4) and (Abs(a.Top - b.Top) < 1E-4) and
    (Abs(a.Bottom - b.Bottom) < 1E-4) and (Abs(a.HeadAt - b.HeadAt) < 1E-4) and (Abs(a.FootAt - b.FootAt) < 1E-4) and
    (a.Scale = b.Scale) and (a.Fit = b.Fit) and (a.FitWide = b.FitWide) and (a.FitTall = b.FitTall) and
    (a.Gridlines = b.Gridlines) and (a.Headings = b.Headings) and (a.CentreH = b.CentreH) and (a.CentreV = b.CentreV) and (a.Header = b.Header) and
    (a.Footer = b.Footer) and (a.MoreAttrs = b.MoreAttrs) and (a.HeaderAttrs = b.HeaderAttrs) and (a.MoreHeaders = b.MoreHeaders);
end;

end.
