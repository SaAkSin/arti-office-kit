{ The helper of the preview of HTML. Chromium runs the pages in programs of their own, which are
  copies of this one: ArtiOffice Helper, with (GPU), (Renderer) and so on. After
  helper/CefHelper.dpr of saaksin/arti-cef, which does not know the addresses of the preview. }
program ArtiOfficeHelper;

{$mode delphi}{$H+}

uses
  {$ifdef DARWIN}SysUtils, uCEFArti,{$endif} uCEFApplicationCore, Office.Cef.Schemes;

begin
  {$ifdef DARWIN}
  { The sandbox comes first. No page runs without it. }
  if not CefEnterSandbox then
    Halt(2);
  {$endif}
  GlobalCEFApp := TCefApplicationCore.Create;
  { Chromium starts many of these, and starts them again. The user must not see a window for each. }
  GlobalCEFApp.ShowMessageDlg := False;
  GlobalCEFApp.OnRegCustomSchemes := RegisterCefSchemes;
  {$ifdef DARWIN}
  { From Name.app/Contents/Frameworks/Name Helper.app/Contents/MacOS/Name Helper }
  GlobalCEFApp.FrameworkDirPath := UTF8Decode(ExpandFileName(ExtractFilePath(ParamStr(0)) +
    '../../../Chromium Embedded Framework.framework'));
  {$endif}
  GlobalCEFApp.StartSubProcess;
  DestroyGlobalCEFApp;
  {$ifdef DARWIN}
  CefLeaveSandbox;
  {$endif}
end.
