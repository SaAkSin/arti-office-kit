{ The dialog that asks for a folder, which the VCL does not have, and the folder window of the
  system with a file in it }
unit Office.FolderDialog;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}

interface

{ '' when the user cancels }
function AskFolder(const Title, Button: string): string;
{ Shows a file in the window of its folder, or the inside of a folder }
procedure ShowInFolder(const Path: string);

var
  { The answer without a screen, and what was shown there }
  FolderAnswer, FolderShown: string;

implementation

uses
{$if defined(DARWIN) and not defined(VCL_HEADLESS)}
  CocoaAll,
{$endif}
  SysUtils;

{$if defined(DARWIN) and not defined(VCL_HEADLESS)}
function AskFolder(const Title, Button: string): string;
var
  Panel: NSOpenPanel;
begin
  Result := '';
  Panel := NSOpenPanel.openPanel;
  Panel.setCanChooseDirectories(True);
  Panel.setCanChooseFiles(False);
  Panel.setCanCreateDirectories(True);
  Panel.setMessage(NSString.stringWithUTF8String(PAnsiChar(Title)));
  if Button <> '' then
    Panel.setPrompt(NSString.stringWithUTF8String(PAnsiChar(Button)));
  if (Panel.runModal = NSFileHandlingPanelOKButton) and (Panel.URLs.count > 0) then
    Result := string(NSURL(Panel.URLs.objectAtIndex(0)).path.UTF8String);
end;

procedure ShowInFolder(const Path: string);
begin
  if DirectoryExists(Path) then
    SysUtils.ExecuteProcess('/usr/bin/open', [Path])
  else
    SysUtils.ExecuteProcess('/usr/bin/open', ['-R', Path]);
end;
{$else}
function AskFolder(const Title, Button: string): string;
begin
  Result := FolderAnswer;
end;

procedure ShowInFolder(const Path: string);
begin
  FolderShown := Path;
end;
{$endif}

end.
