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

{ Writing over a file without losing it: the new contents are written to another file beside it, and only when that is
  complete does it take the old one's place.  A full disk, a lost network folder or a crash leaves the old file.

    path := SaveTarget(name);  temp := TempBeside(path);
    try  write temp;  PutInPlace(temp, path);
    except  DeleteFile(temp);  raise;  end; }
unit uSafeFile;
{$mode objfpc}{$H+}

interface

{ the file a save to fileName has to replace: what a link points to, not the link }
function SaveTarget(const fileName: string): string;
function TempBeside(const path: string): string;
{ raises when it cannot be done; the old file is then as it was }
procedure PutInPlace(const temp, path: string);

implementation

uses {$ifdef unix} BaseUnix, Unix, {$else} Windows, {$endif} Classes, SysUtils;

function SaveTarget(const fileName: string): string;
{$ifdef unix}
var
  i: Integer;
  link: string;
{$endif}
begin
  Result := ExpandFileName(fileName);
  {$ifdef unix}
  for i := 1 to 16 do
  begin
    link := FpReadLink(Result);
    if link = '' then break;
    if link[1] = '/' then Result := link
    else Result := ExpandFileName(ExtractFilePath(Result) + link);
  end;
  {$endif}
end;

function TempBeside(const path: string): string;
begin
  Result := ExtractFilePath(path) + '.' + ExtractFileName(path) + '.saving' + IntToStr(GetProcessID);
end;

procedure PutInPlace(const temp, path: string);
{$ifdef unix}
var
  st: Stat;
  h: cint;
begin
  if FpStat(path, st) = 0 then
  begin
    { a file that may not be written is not to be swapped for another either }
    if FpAccess(path, W_OK) <> 0 then
    begin
      DeleteFile(temp);
      raise EInOutError.Create('The file is read-only');
    end;
    { the permissions of the file that goes }
    FpChmod(temp, st.st_mode and &7777);
  end;
  { on the disk before it takes the old one's place }
  h := FpOpen(temp, O_RDONLY);
  if h >= 0 then
  begin
    fpfsync(h);
    FpClose(h);
  end;
  if FpRename(temp, path) <> 0 then
    raise EInOutError.Create('The file could not be replaced: ' + SysErrorMessage(fpgeterrno));
end;
{$else}
begin
  { the wide call: a name with letters outside the system's code page is still found }
  if not MoveFileExW(PWideChar(UnicodeString(temp)), PWideChar(UnicodeString(path)),
    MOVEFILE_REPLACE_EXISTING or MOVEFILE_WRITE_THROUGH) then
    raise EInOutError.Create('The file could not be replaced: ' + SysErrorMessage(GetLastError));
end;
{$endif}

end.
