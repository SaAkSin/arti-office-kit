{ Pictures and HTML on the clipboard. The VCL has only its text. }
unit Office.Pasteboard;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}
{ Without a screen, the clipboard of the user stays as it is. }
{$if defined(DARWIN) and not defined(VCL_HEADLESS)}{$define MACBOARD}{$endif}

interface

uses
  SysUtils;

function HasClipboardPicture: Boolean;
{ A PNG, or nothing }
function ClipboardPicture: TBytes;
{ What browsers and word processors copy, or nothing }
function ClipboardHtml: string;
{ HTML for programs that understand it, and plain text for the others }
procedure SetClipboardHtml(const Html, Plain: string);

implementation

uses
  {$ifdef MACBOARD}CocoaAll{$else}Vcl.Clipbrd{$endif};

{$ifdef MACBOARD}

function BytesIn(Data: NSData): TBytes;
begin
  Result := nil;
  if (Data = nil) or (Data.length = 0) then
    Exit;
  SetLength(Result, Data.length);
  Move(Data.bytes^, Result[0], Length(Result));
end;

function HasClipboardPicture: Boolean;
var
  Board: NSPasteboard;
begin
  Board := NSPasteboard.generalPasteboard;
  Result := (Board.dataForType(NSSTR('public.png')) <> nil) or
    (Board.dataForType(NSSTR('public.tiff')) <> nil);
end;

function ClipboardPicture: TBytes;
var
  Board: NSPasteboard;
  Image: NSBitmapImageRep;
  Data: NSData;
begin
  Board := NSPasteboard.generalPasteboard;
  Result := BytesIn(Board.dataForType(NSSTR('public.png')));
  if Result <> nil then
    Exit;
  Data := Board.dataForType(NSSTR('public.tiff'));
  if Data = nil then
    Exit;
  Image := NSBitmapImageRep(NSBitmapImageRep.imageRepWithData(Data));
  if Image <> nil then
    Result := BytesIn(Image.representationUsingType_properties(NSPNGFileType, nil));
end;
function ClipboardHtml: string;
var
  Text: NSString;
begin
  Result := '';
  Text := NSPasteboard.generalPasteboard.stringForType(NSSTR('public.html'));
  if Text <> nil then
    Result := Text.UTF8String;
end;

procedure SetClipboardHtml(const Html, Plain: string);
var
  Board: NSPasteboard;
begin
  Board := NSPasteboard.generalPasteboard;
  Board.clearContents;
  Board.setString_forType(NSString.stringWithUTF8String(PChar(Html)), NSSTR('public.html'));
  Board.setString_forType(NSString.stringWithUTF8String(PChar(Plain)),
    NSSTR('public.utf8-plain-text'));
end;
{$else}
function ClipboardHtml: string;
begin
  Result := '';
end;

procedure SetClipboardHtml(const Html, Plain: string);
begin
  Clipboard.AsText := Plain;
end;

function HasClipboardPicture: Boolean;
begin
  Result := False;
end;

function ClipboardPicture: TBytes;
begin
  Result := nil;
end;
{$endif}

end.
