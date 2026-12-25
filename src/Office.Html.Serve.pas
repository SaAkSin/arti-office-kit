{ What a page in the preview may read: the copy of the document that is shown, and the files next to
  the document. After apps/html/src/main/preview-protocol.ts, asset-mime.ts and serveHtmlAsset in
  html-main.ts.

  A page can come from anywhere, so its scripts must not be able to read the files of the user:
  only files in the folder of an open document are given, and only those that pages are made of.
  These functions are called by the threads of the browser. }
unit Office.Html.Serve;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Cef;

type
  TAssetSlot = (asImage, asStyle, asOther);

{ Shows Html under html-preview://view-Id/Name }
procedure ShowText(Id: Integer; const Name, Html: string);
{ The document of a view. Its folder is open to the page. Empty: no folder. }
procedure ShowFolderOf(Id: Integer; const DocumentFile: string);
procedure ForgetView(Id: Integer);
function NewView: Integer;
function ViewUrl(Id: Integer; const Name: string): string;

{ The folder as the address that relative names of files start from }
function AssetBaseHref(const Folder: string): string;
{ Without links, or '' when they lead nowhere }
function RealPath(const FileName: string): string;
{ With the characters for %20 and the like }
function DecodePath(const Text: string): string;
function ServePreview(const Url, Accept: string): TCefAnswer;

{ The type of a file from its first bytes. Empty when they say nothing. }
function SniffAsset(const Head: TBytes): string;
function SlotFromAccept(const Accept: string): TAssetSlot;
{ The type for a file whose name has no known ending. Empty: the page does not get it. }
function ExtensionlessMime(const FileName: string; const Head: TBytes;
  const Accept: string): string;

implementation

uses
  Classes, SyncObjs, {$ifdef UNIX}BaseUnix, {$endif}Office.Cef.Schemes;

const
  SniffBytes = 64;
  { No json, txt or html: a script must not read its neighbours. }
  Known: array[0..20, 0..1] of string = (
    ('.png', 'image/png'), ('.jpg', 'image/jpeg'), ('.jpeg', 'image/jpeg'), ('.gif', 'image/gif'),
    ('.webp', 'image/webp'), ('.svg', 'image/svg+xml'), ('.bmp', 'image/bmp'),
    ('.avif', 'image/avif'), ('.ico', 'image/x-icon'), ('.css', 'text/css; charset=utf-8'),
    ('.js', 'text/javascript; charset=utf-8'), ('.mjs', 'text/javascript; charset=utf-8'),
    ('.woff', 'font/woff'), ('.woff2', 'font/woff2'), ('.ttf', 'font/ttf'), ('.otf', 'font/otf'),
    ('.mp4', 'video/mp4'), ('.webm', 'video/webm'), ('.mp3', 'audio/mpeg'), ('.ogg', 'audio/ogg'),
    ('.wav', 'audio/wav'));

type
  TShown = class
    Id: Integer;
    Folder: string;
    Names, Texts: array of string;
  end;

var
  Lock: TCriticalSection;
  Views: TList;
  LastId: Integer = 0;

function Find(Id: Integer; CanAdd: Boolean): TShown;
var
  I: Integer;
begin
  for I := 0 to Views.Count - 1 do
    if TShown(Views[I]).Id = Id then
      Exit(TShown(Views[I]));
  Result := nil;
  if not CanAdd then
    Exit;
  Result := TShown.Create;
  Result.Id := Id;
  Views.Add(Result);
end;

function NewView: Integer;
begin
  Lock.Enter;
  try
    Inc(LastId);
    Result := LastId;
    Find(Result, True);
  finally
    Lock.Leave;
  end;
end;

procedure ShowText(Id: Integer; const Name, Html: string);
var
  View: TShown;
  I: Integer;
begin
  Lock.Enter;
  try
    View := Find(Id, True);
    I := 0;
    while (I < Length(View.Names)) and (View.Names[I] <> Name) do
      Inc(I);
    if I = Length(View.Names) then
    begin
      SetLength(View.Names, I + 1);
      SetLength(View.Texts, I + 1);
      View.Names[I] := Name;
    end;
    View.Texts[I] := Html;
  finally
    Lock.Leave;
  end;
end;

function RealPath(const FileName: string): string;
{$ifdef UNIX}
var
  Links, I: Integer;
  Part, Target: string;
  Info: Stat;
{$endif}
begin
  Result := ExpandFileName(FileName);
  {$ifdef UNIX}
  { Follows the links on the way, so that none leads out of the folder }
  Links := 0;
  I := 2;
  while I <= Length(Result) + 1 do
  begin
    if (I <= Length(Result)) and (Result[I] <> '/') then
    begin
      Inc(I);
      Continue;
    end;
    Part := Copy(Result, 1, I - 1);
    if (fpLStat(Part, Info) = 0) and fpS_ISLNK(Info.st_mode) then
    begin
      Inc(Links);
      Target := fpReadLink(Part);
      if (Links > 40) or (Target = '') then
        Exit('');
      if Target[1] <> '/' then
        Target := ExtractFilePath(Part) + Target;
      Result := ExpandFileName(Target + Copy(Result, I, MaxInt));
      I := 2;
      Continue;
    end;
    Inc(I);
  end;
  {$endif}
end;

procedure ShowFolderOf(Id: Integer; const DocumentFile: string);
var
  Folder: string;
begin
  Folder := '';
  if DocumentFile <> '' then
    Folder := IncludeTrailingPathDelimiter(RealPath(ExtractFilePath(ExpandFileName(DocumentFile))));
  Lock.Enter;
  try
    Find(Id, True).Folder := Folder;
  finally
    Lock.Leave;
  end;
end;

procedure ForgetView(Id: Integer);
var
  View: TShown;
begin
  { Forms can go after this unit has ended. }
  if Lock = nil then
    Exit;
  Lock.Enter;
  try
    View := Find(Id, False);
    Views.Remove(View);
    View.Free;
  finally
    Lock.Leave;
  end;
end;

function ViewUrl(Id: Integer; const Name: string): string;
begin
  Result := Format('%s://view-%d/%s', [PreviewScheme, Id, Name]);
end;

{ As encodeURIComponent does it }
function EncodePart(const Text: string): string;
const
  Plain = ['A'..'Z', 'a'..'z', '0'..'9', '-', '_', '.', '!', '~', '*', '''', '(', ')', ':', '/'];
var
  Ch: Char;
begin
  Result := '';
  for Ch in Text do
    if Ch in Plain then
      Result := Result + Ch
    else
      Result := Result + '%' + IntToHex(Ord(Ch), 2);
end;

function DecodePath(const Text: string): string;
var
  I, Code: Integer;
begin
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    if (Text[I] = '%') and (I + 2 <= Length(Text)) and TryStrToInt('$' + Copy(Text, I + 1, 2), Code)
    then
    begin
      Result := Result + Chr(Code);
      Inc(I, 3);
    end
    else
    begin
      Result := Result + Text[I];
      Inc(I);
    end;
  end;
end;

function AssetBaseHref(const Folder: string): string;
var
  Path: string;
begin
  Path := StringReplace(Folder, '\', '/', [rfReplaceAll]);
  while (Path <> '') and (Path[Length(Path)] = '/') do
    SetLength(Path, Length(Path) - 1);
  if Copy(Path, 1, 1) <> '/' then
    Path := '/' + Path;
  Result := AssetScheme + '://local' + EncodePart(Path) + '/';
end;

function StartsWith(const Head: TBytes; const Bytes: array of Byte; Offset: Integer = 0): Boolean;
var
  I: Integer;
begin
  Result := Length(Head) >= Offset + Length(Bytes);
  if Result then
    for I := 0 to High(Bytes) do
      if Head[Offset + I] <> Bytes[I] then
        Exit(False);
end;

function Letters(const Head: TBytes; Start, Count: Integer): string;
begin
  Result := '';
  if Length(Head) >= Start + Count then
    SetString(Result, PChar(@Head[Start]), Count);
end;

function SniffAsset(const Head: TBytes): string;
var
  Form: string;
  Tables: Integer;
begin
  if StartsWith(Head, [$FF, $D8, $FF]) then
    Exit('image/jpeg');
  if StartsWith(Head, [$89, $50, $4E, $47, $0D, $0A, $1A, $0A]) then
    Exit('image/png');
  Form := Letters(Head, 0, 6);
  if (Form = 'GIF87a') or (Form = 'GIF89a') then
    Exit('image/gif');
  if (Length(Head) >= 12) and (Letters(Head, 0, 4) = 'RIFF') then
  begin
    Form := Letters(Head, 8, 4);
    if Form = 'WEBP' then
      Exit('image/webp');
    if Form = 'WAVE' then
      Exit('audio/wav');
    Exit('');
  end;
  if StartsWith(Head, [$42, $4D]) and StartsWith(Head, [0, 0, 0, 0], 6) then
    Exit('image/bmp');
  if StartsWith(Head, [0, 0, 1, 0]) and not StartsWith(Head, [0, 1, 0, 0]) then
    Exit('image/x-icon');
  if (Length(Head) >= 12) and (Letters(Head, 4, 4) = 'ftyp') then
  begin
    Form := Letters(Head, 8, 4);
    if (Form = 'avif') or (Form = 'avis') then
      Exit('image/avif');
    Exit('video/mp4');
  end;
  if StartsWith(Head, [$1A, $45, $DF, $A3]) then
    Exit('video/webm');
  Form := Letters(Head, 0, 4);
  if Form = 'OggS' then
    Exit('audio/ogg');
  if Letters(Head, 0, 3) = 'ID3' then
    Exit('audio/mpeg');
  if (Length(Head) >= 2) and (Head[0] = $FF) and (Head[1] and $E6 = $E2) then
    Exit('audio/mpeg');
  if Form = 'wOFF' then
    Exit('font/woff');
  if Form = 'wOF2' then
    Exit('font/woff2');
  if Form = 'OTTO' then
    Exit('font/otf');
  Result := '';
  if (Form = 'true') or StartsWith(Head, [0, 1, 0, 0]) then
  begin
    Tables := 0;
    if Length(Head) >= 6 then
      Tables := Head[4] shl 8 or Head[5];
    if (Tables > 0) and (Tables <= 64) then
      Result := 'font/ttf';
  end;
end;

function SlotFromAccept(const Accept: string): TAssetSlot;
var
  First: string;
begin
  First := LowerCase(Trim(Accept));
  if Copy(First, 1, 6) = 'image/' then
    Result := asImage
  else if Copy(First, 1, 8) = 'text/css' then
    Result := asStyle
  else
    Result := asOther;
end;

function LooksLikeSvg(const Head: TBytes): Boolean;
var
  Text: string;
begin
  Text := Letters(Head, 0, Length(Head));
  if Copy(Text, 1, 3) = #$EF#$BB#$BF then
    Delete(Text, 1, 3);
  Text := LowerCase(TrimLeft(Text));
  Result := (Copy(Text, 1, 5) = '<?xml') or
    (Copy(Text, 1, 4) = '<svg') and (Length(Text) > 4) and (Text[5] in [#9, #10, #13, ' ', '>']);
end;

function ExtensionlessMime(const FileName: string; const Head: TBytes;
  const Accept: string): string;
var
  Name: string;
  Slot: TAssetSlot;
begin
  Slot := SlotFromAccept(Accept);
  Result := SniffAsset(Head);
  if Result <> '' then
  begin
    if (Copy(Result, 1, 6) = 'image/') <> (Slot = asImage) then
      Result := '';
    if Slot = asStyle then
      Result := '';
    Exit;
  end;
  Name := ExtractFileName(FileName);
  if (Pos('.', Name) > 0) then
    Exit;
  case Slot of
    asImage: if LooksLikeSvg(Head) then Result := 'image/svg+xml';
    asStyle: Result := 'text/css; charset=utf-8';
    asOther: Result := 'text/javascript; charset=utf-8';
  end;
end;

function ReadAll(const FileName: string; Most: Int64): TBytes;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  try
    if Most > Stream.Size then
      Most := Stream.Size;
    SetLength(Result, Most);
    if Most > 0 then
      Stream.ReadBuffer(Result[0], Most);
  finally
    Stream.Free;
  end;
end;

function InOpenFolder(const FileName: string): Boolean;
var
  I: Integer;
  Folder: string;
begin
  Result := False;
  Lock.Enter;
  try
    for I := 0 to Views.Count - 1 do
    begin
      Folder := TShown(Views[I]).Folder;
      if (Folder <> '') and (Copy(FileName, 1, Length(Folder)) = Folder) then
        Exit(True);
    end;
  finally
    Lock.Leave;
  end;
end;

procedure ServeAsset(const Path, Accept: string; var Answer: TCefAnswer);
var
  FileName, Ending: string;
  I: Integer;
begin
  FileName := RealPath(DecodePath(Path));
  if (FileName = '') or not FileExists(FileName) or DirectoryExists(FileName) then
    Exit;
  if not InOpenFolder(FileName) then
  begin
    Answer.Status := 403;
    Exit;
  end;
  Ending := LowerCase(ExtractFileExt(FileName));
  Answer.MimeType := '';
  for I := 0 to High(Known) do
    if Known[I, 0] = Ending then
      Answer.MimeType := Known[I, 1];
  if Answer.MimeType = '' then
    Answer.MimeType := ExtensionlessMime(FileName, ReadAll(FileName, SniffBytes), Accept);
  if Answer.MimeType = '' then
    Exit;
  Answer.Data := ReadAll(FileName, MaxInt);
  Answer.Status := 200;
end;

procedure ServeText(const Host, Path: string; var Answer: TCefAnswer);
var
  View: TShown;
  I, Id: Integer;
begin
  if (Copy(Host, 1, 5) <> 'view-') or not TryStrToInt(Copy(Host, 6, MaxInt), Id) then
    Exit;
  Lock.Enter;
  try
    View := Find(Id, False);
    if View = nil then
      Exit;
    for I := 0 to High(View.Names) do
      if '/' + View.Names[I] = Path then
      begin
        SetLength(Answer.Data, Length(View.Texts[I]));
        if Answer.Data <> nil then
          Move(View.Texts[I][1], Answer.Data[0], Length(Answer.Data));
        Answer.MimeType := 'text/html; charset=utf-8';
        Answer.Status := 200;
      end;
  finally
    Lock.Leave;
  end;
end;

function ServePreview(const Url, Accept: string): TCefAnswer;
var
  I: Integer;
  Scheme, Host, Path: string;
begin
  Result.Status := 404;
  Result.MimeType := 'text/plain';
  Result.Data := nil;
  I := Pos('://', Url);
  if I = 0 then
    Exit;
  Scheme := LowerCase(Copy(Url, 1, I - 1));
  Path := Copy(Url, I + 3, MaxInt);
  I := Pos('/', Path);
  if I = 0 then
    Exit;
  Host := LowerCase(Copy(Path, 1, I - 1));
  Delete(Path, 1, I - 1);
  I := Pos('#', Path);
  if I > 0 then
    SetLength(Path, I - 1);
  I := Pos('?', Path);
  if I > 0 then
    SetLength(Path, I - 1);
  if Scheme = PreviewScheme then
    ServeText(Host, Path, Result)
  else if Scheme = AssetScheme then
    ServeAsset(Path, Accept, Result);
end;

procedure FreeAll;
var
  I: Integer;
begin
  for I := 0 to Views.Count - 1 do
    TShown(Views[I]).Free;
  FreeAndNil(Views);
  FreeAndNil(Lock);
end;

initialization
  Lock := TCriticalSection.Create;
  Views := TList.Create;
  CefServe := ServePreview;

finalization
  { Its threads ask for documents until then. }
  CefStop;
  CefServe := nil;
  FreeAll;

end.
