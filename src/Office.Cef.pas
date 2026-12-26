{ Pages of the web inside a window, drawn by the Chromium Embedded Framework (CEF) with the package
  CEF4Delphi for Arti Studio (saaksin/arti-cef). This unit starts and ends the engine, answers its
  requests for documents, and makes sure that nothing of the program runs inside a turn of it.

  The framework is a part of the bundle of the program. Without it no page can be made, and
  CefProblem says why. scripts/cef.sh puts it there. }
unit Office.Cef;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}

interface

uses
  SysUtils, Classes, Vcl.Controls, uCEFChromium;

type
  TCefAnswer = record
    Status: Integer;
    MimeType: string;
    Data: TBytes;
  end;

  { What a page of one of the schemes in Office.Cef.Schemes gets. Called by a thread of CEF, not by
    the main one. }
  TCefServe = function(const Url, Accept: string): TCefAnswer;

  TCefPage = class;
  TCefTextEvent = procedure(Page: TCefPage; const Text: string) of object;
  TCefPrintEvent = procedure(Page: TCefPage; const FileName: string; Done: Boolean) of object;

  { What the menu for editing does with the text of a page }
  TCefEdit = (ceUndo, ceRedo, ceCut, ceCopy, cePaste, ceSelectAll);

  { Inches }
  TCefPaper = record
    Width, Height, Top, Right, Bottom, Left: Double;
    { What the document says with @page goes first }
    UsesOwnSize: Boolean;
    { HTML with the classes pageNumber and totalPages. Empty for none. }
    Footer: string;
  end;

  { One browser }
  TCefPage = class
  private
    { Lives on after the page until the browser has closed }
    FWeb: TChromium;
    FUrl, FPrinting: string;
    FLoaded, FTyping: Boolean;
    FOnConsole, FOnLink: TCefTextEvent;
    FOnLoad, FOnTyping: TNotifyEvent;
    FOnPrint: TCefPrintEvent;
    procedure CloseBrowser;
    procedure SetTyping(Value: Boolean);
  public
    { The page fills Parent, which has to be on the screen. Nil: the page is not shown, which is
      enough to print it. }
    constructor Create(Parent: TWinControl; const Url: string);
    destructor Destroy; override;
    procedure RunScript(const Code: string);
    procedure Focus(Value: Boolean);
    procedure Edit(Command: TCefEdit);
    { Parent has a new size. The Mac needs no help with this. }
    procedure Resize(Width, Height: Integer);
    procedure PrintToPdf(const FileName: string; const Paper: TCefPaper);
    property Url: string read FUrl;
    property Loaded: Boolean read FLoaded;
    { The last key went into text of the page. Whoever knows that this has ended says so. }
    property IsTyping: Boolean read FTyping write SetTyping;
    property OnTyping: TNotifyEvent read FOnTyping write FOnTyping;
    { Everything that the page writes to its console }
    property OnConsole: TCefTextEvent read FOnConsole write FOnConsole;
    { The user wants to go somewhere else. The page stays. }
    property OnLink: TCefTextEvent read FOnLink write FOnLink;
    property OnLoad: TNotifyEvent read FOnLoad write FOnLoad;
    property OnPrint: TCefPrintEvent read FOnPrint write FOnPrint;
  end;

var
  CefServe: TCefServe = nil;

{ Whether there is an engine for pages. Starts it. }
function CefReady: Boolean;
{ Why there is none }
function CefProblem: string;
{ Gives the engine its turn while something is waited for }
procedure CefWork;
{ The engine is having its turn, and another one would do nothing. }
function CefIsWorking: Boolean;
{ Closes the pages and ends the engine. It asks for no more documents after this. }
procedure CefStop;

implementation

uses
  {$ifdef DARWIN}CocoaAll,{$endif} Vcl.Forms, Vcl.ExtCtrls, uCEFTypes, uCEFInterfaces, uCEFConstants,
  uCEFMiscFunctions, uCEFApplication, uCEFWorkScheduler, uCEFResourceHandler, uCEFArti,
  uCEFArtiVcl, Office.Cef.Schemes;

type
  TEngine = class(TCefApplication)
  public
    property IsWorking: Boolean read FDoingWork;
  end;

  { A resource on its way to a page }
  TServed = class(TCefResourceHandlerOwn)
  private
    FAnswer: TCefAnswer;
    FPlace: Int64;
  protected
    function open(const request: ICefRequest; var handle_request: Boolean;
      const callback: ICefCallback): Boolean; override;
    procedure GetResponseHeaders(const response: ICefResponse; out responseLength: Int64;
      out redirectUrl: ustring); override;
    function skip(bytes_to_skip: Int64; var bytes_skipped: Int64;
      const callback: ICefResourceSkipCallback): Boolean; override;
    function read(const data_out: Pointer; bytes_to_read: Integer; var bytes_read: Integer;
      const callback: ICefResourceReadCallback): Boolean; override;
  public
    constructor Create(const browser: ICefBrowser; const frame: ICefFrame;
      const schemeName: ustring; const request: ICefRequest); override;
  end;

  TWeb = class(TChromium)
  private
    { Nil when nobody needs the browser any more }
    FPage: TCefPage;
    procedure LoadEnded(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
      Status: Integer);
    procedure ConsoleSays(Sender: TObject; const Browser: ICefBrowser; Level: TCefLogSeverity;
      const Text, Source: ustring; Line: Integer; out Result: Boolean);
    procedure BeforeKey(Sender: TObject; const Browser: ICefBrowser; const Event: PCefKeyEvent;
      SystemEvent: TCefEventHandle; out IsShortcut: Boolean; out Result: Boolean);
    procedure UnusedKey(Sender: TObject; const Browser: ICefBrowser; const Event: PCefKeyEvent;
      SystemEvent: TCefEventHandle; out Result: Boolean);
    procedure BeforeGoing(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
      const Request: ICefRequest; Gesture, IsRedirect: Boolean; out Result: Boolean);
    procedure BeforeWindow(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
      PopupId: Integer; const Url, FrameName: ustring; Disposition: TCefWindowOpenDisposition;
      Gesture: Boolean; const Features: TCefPopupFeatures; var Info: TCefWindowInfo;
      var Client: ICefClient; var Settings: TCefBrowserSettings; var Extra: ICefDictionaryValue;
      var NoScript: Boolean; var Result: Boolean);
    procedure RunMenu(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
      const Params: ICefContextMenuParams; const Model: ICefMenuModel;
      const Callback: ICefRunContextMenuCallback; var Result: Boolean);
    procedure MayDownload(Sender: TObject; const Browser: ICefBrowser;
      const Url, Method: ustring; var Result: Boolean);
    procedure Printed(Sender: TObject; Done: Boolean);
    procedure Opened(Sender: TObject; const Browser: ICefBrowser);
    procedure Closing(Sender: TObject; const Browser: ICefBrowser;
      var Action: TCefCloseBrowserAction);
    procedure Closed(Sender: TObject; const Browser: ICefBrowser);
  public
    procedure AfterConstruction; override;
  end;

  TMailKind = (mkText, mkLink, mkKey, mkView, mkClose, mkWeb);

  { Something for after the turn of the engine }
  TMail = class
    Kind: TMailKind;
    { Who has said Text, or gone to the address in it }
    Page: TCefPage;
    Text: string;
    { A browser that has to close, or that has closed }
    Web: TWeb;
    {$ifdef DARWIN}
    { A key for the menu of the program, or the view of a browser that is about to close }
    Thing: NSObject;
    {$endif}
    destructor Destroy; override;
  end;

  TPostman = class
    Called: Boolean;
    { Until the turn is over }
    Wait: TTimer;
    constructor Create;
    destructor Destroy; override;
    procedure Come(Data: PtrInt);
    procedure ComeAgain(Sender: TObject);
  end;

var
  Engine: TEngine;
  Tried: Boolean;
  Problem, CacheFolder: string;
  Mails: TList;
  Postman: TPostman;
  { Those that a page needs, and those that are closing }
  Pages: TList;
  Living: Integer = 0;
  { Holds the pages that are not shown }
  HiddenForm: TForm;

{ Handlers may open a dialog, which runs an event loop until the user closes it. Inside a turn of
  the engine no page would work that long, so they are called after it. }

destructor TMail.Destroy;
begin
  {$ifdef DARWIN}
  if Thing <> nil then
    Thing.release;
  {$endif}
  inherited;
end;

function KeepMail(Kind: TMailKind; Page: TCefPage = nil; const Text: string = ''): TMail;
begin
  Result := TMail.Create;
  Result.Kind := Kind;
  Result.Page := Page;
  Result.Text := Text;
  Mails.Add(Result);
  if (Postman = nil) or Postman.Called then
    Exit;
  Postman.Called := True;
  Application.QueueAsyncCall(Postman.Come, 0);
end;

procedure HandOut;
var
  Mail: TMail;
begin
  while (Mails <> nil) and (Mails.Count > 0) do
  begin
    Mail := TMail(Mails[0]);
    Mails.Delete(0);
    try
      case Mail.Kind of
        mkText:
          if Assigned(Mail.Page.FOnConsole) then
            Mail.Page.FOnConsole(Mail.Page, Mail.Text);
        mkLink:
          if Assigned(Mail.Page.FOnLink) then
            Mail.Page.FOnLink(Mail.Page, Mail.Text);
        {$ifdef DARWIN}
        mkKey: NSApplication(NSApp).mainMenu.performKeyEquivalent(NSEvent(Mail.Thing));
        mkView: NSView(Mail.Thing).removeFromSuperview;
        {$endif}
        mkClose: Mail.Web.CloseBrowser(True);
        mkWeb: Mail.Web.Free;
      end;
    except
      { One message must not keep the others from arriving. }
    end;
    Mail.Free;
  end;
end;

constructor TPostman.Create;
begin
  inherited;
  Wait := TTimer.Create(nil);
  Wait.Enabled := False;
  Wait.Interval := 20;
  Wait.OnTimer := ComeAgain;
end;

destructor TPostman.Destroy;
begin
  Wait.Free;
  inherited;
end;

procedure TPostman.Come(Data: PtrInt);
begin
  { Something in the page, such as the list of a combo box, can run the event loop inside a turn. }
  Wait.Enabled := CefIsWorking;
  if Wait.Enabled then
    Exit;
  { From here on it has to be called again: a handler may run an event loop of its own. }
  Called := False;
  HandOut;
end;

procedure TPostman.ComeAgain(Sender: TObject);
begin
  Come(0);
end;

procedure CefWork;
begin
  if (Engine = nil) or Engine.IsWorking then
    Exit;
  Engine.DoMessageLoopWork;
  HandOut;
end;

function CefIsWorking: Boolean;
begin
  Result := (Engine <> nil) and Engine.IsWorking;
end;

procedure WorkIsWaiting(const Delay: Int64);
begin
  { Any thread }
  if GlobalCEFWorkScheduler <> nil then
    GlobalCEFWorkScheduler.ScheduleMessagePumpWork(Delay);
end;

{ The engine gets its turn when it asks for it, and in between while there are pages. }
procedure CountLiving(Change: Integer);
begin
  Inc(Living, Change);
  if GlobalCEFWorkScheduler = nil then
    Exit;
  if Living > 0 then
    GlobalCEFWorkScheduler.DefaultInterval := CEF_TIMER_MAXDELAY
  else
    GlobalCEFWorkScheduler.DefaultInterval := 1000;
end;

{ TServed }

constructor TServed.Create(const browser: ICefBrowser; const frame: ICefFrame;
  const schemeName: ustring; const request: ICefRequest);
begin
  { A thread of CEF }
  inherited;
  FAnswer.Status := 404;
  FAnswer.MimeType := 'text/plain';
  try
    if Assigned(CefServe) then
      FAnswer := CefServe(UTF8Encode(request.GetUrl),
        UTF8Encode(request.GetHeaderByName('Accept')));
  except
    FAnswer.Status := 500;
  end;
end;

function TServed.open(const request: ICefRequest; var handle_request: Boolean;
  const callback: ICefCallback): Boolean;
begin
  handle_request := True;
  Result := True;
end;

procedure TServed.GetResponseHeaders(const response: ICefResponse; out responseLength: Int64;
  out redirectUrl: ustring);
var
  Mime: string;
  I: Integer;
begin
  redirectUrl := '';
  Mime := FAnswer.MimeType;
  I := Pos(';', Mime);
  if I > 0 then
  begin
    response.SetCharset('utf-8');
    SetLength(Mime, I - 1);
  end;
  response.SetStatus(FAnswer.Status);
  response.SetMimeType(UTF8Decode(Mime));
  response.SetHeaderByName('Cache-Control', 'no-store', True);
  responseLength := Length(FAnswer.Data);
end;

function TServed.skip(bytes_to_skip: Int64; var bytes_skipped: Int64;
  const callback: ICefResourceSkipCallback): Boolean;
begin
  Result := bytes_to_skip <= Length(FAnswer.Data) - FPlace;
  if Result then
  begin
    Inc(FPlace, bytes_to_skip);
    bytes_skipped := bytes_to_skip;
  end
  else
    { ERR_FAILED }
    bytes_skipped := -2;
end;

function TServed.read(const data_out: Pointer; bytes_to_read: Integer; var bytes_read: Integer;
  const callback: ICefResourceReadCallback): Boolean;
begin
  bytes_read := bytes_to_read;
  if bytes_read > Length(FAnswer.Data) - FPlace then
    bytes_read := Length(FAnswer.Data) - FPlace;
  Result := bytes_read > 0;
  if Result then
  begin
    Move(FAnswer.Data[FPlace], data_out^, bytes_read);
    Inc(FPlace, bytes_read);
  end;
end;

{ TWeb }

procedure TWeb.AfterConstruction;
begin
  { Makes Options }
  inherited;
  { Without the shortcuts of Chrome, one of which closes the page }
  RuntimeStyle := CEF_RUNTIME_STYLE_ALLOY;
  Options.JavascriptCloseWindows := STATE_DISABLED;
  OnLoadEnd := LoadEnded;
  OnConsoleMessage := ConsoleSays;
  OnPreKeyEvent := BeforeKey;
  OnKeyEvent := UnusedKey;
  OnBeforeBrowse := BeforeGoing;
  OnBeforePopup := BeforeWindow;
  OnRunContextMenu := RunMenu;
  OnCanDownload := MayDownload;
  OnPdfPrintFinished := Printed;
  OnAfterCreated := Opened;
  OnClose := Closing;
  OnBeforeClose := Closed;
end;

procedure TWeb.LoadEnded(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
  Status: Integer);
begin
  if (FPage = nil) or not Frame.IsMain then
    Exit;
  FPage.FLoaded := True;
  try
    if Assigned(FPage.FOnLoad) then
      FPage.FOnLoad(FPage);
  except
    { No exception may travel through the frames of CEF. }
  end;
end;

procedure TWeb.ConsoleSays(Sender: TObject; const Browser: ICefBrowser; Level: TCefLogSeverity;
  const Text, Source: ustring; Line: Integer; out Result: Boolean);
begin
  Result := True;
  if (FPage <> nil) and Assigned(FPage.FOnConsole) then
    KeepMail(mkText, FPage, UTF8Encode(Text));
end;

{ Every key goes past here first. }
procedure TWeb.BeforeKey(Sender: TObject; const Browser: ICefBrowser; const Event: PCefKeyEvent;
  SystemEvent: TCefEventHandle; out IsShortcut: Boolean; out Result: Boolean);
begin
  IsShortcut := False;
  Result := False;
  try
    if FPage <> nil then
      FPage.IsTyping := Event.focus_on_editable_field <> 0;
  except
  end;
end;

{ A key that the page has no use for. On the Mac the usual ones for editing come from the menu
  of a program, and a page on its own does not know them. The others are for that menu. Chromium
  would call it at once, inside the turn. }
procedure TWeb.UnusedKey(Sender: TObject; const Browser: ICefBrowser; const Event: PCefKeyEvent;
  SystemEvent: TCefEventHandle; out Result: Boolean);
{$ifdef DARWIN}
const
  FirstF = 112;
  LastF = 123;
begin
  Result := False;
  if (FPage = nil) or (Event.kind <> CEF_KEY_EVENT_RAWKEYDOWN) then
    Exit;
  if Event.modifiers and EVENTFLAG_COMMAND_DOWN <> 0 then
  begin
    Result := True;
    case Event.windows_key_code of
      Ord('A'): FPage.Edit(ceSelectAll);
      Ord('C'): FPage.Edit(ceCopy);
      Ord('V'): FPage.Edit(cePaste);
      Ord('X'): FPage.Edit(ceCut);
      Ord('Z'):
        if Event.modifiers and EVENTFLAG_SHIFT_DOWN <> 0 then
          FPage.Edit(ceRedo)
        else
          FPage.Edit(ceUndo);
    else
      Result := False;
    end;
    if Result then
      Exit;
  end
  else if (Event.windows_key_code < FirstF) or (Event.windows_key_code > LastF) then
    Exit;
  if SystemEvent = 0 then
    Exit;
  KeepMail(mkKey, FPage).Thing := NSObject(SystemEvent).retain;
  Result := True;
end;
{$else}
begin
  Result := False;
end;
{$endif}

procedure TWeb.BeforeGoing(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
  const Request: ICefRequest; Gesture, IsRedirect: Boolean; out Result: Boolean);
var
  Url, Own: string;
begin
  Result := False;
  { The page and its first frame belong to the program. Deeper ones are what a document embeds. }
  if (FPage = nil) or not (Frame.IsMain or (Frame.Parent <> nil) and Frame.Parent.IsMain) then
    Exit;
  Url := UTF8Encode(Request.GetUrl);
  Own := Copy(FPage.FUrl, 1, LastDelimiter('/', FPage.FUrl));
  if Copy(Url, 1, Length(Own)) = Own then
    Exit;
  Result := True;
  if Gesture and Assigned(FPage.FOnLink) then
    KeepMail(mkLink, FPage, Url);
end;

procedure TWeb.BeforeWindow(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
  PopupId: Integer; const Url, FrameName: ustring; Disposition: TCefWindowOpenDisposition;
  Gesture: Boolean; const Features: TCefPopupFeatures; var Info: TCefWindowInfo;
  var Client: ICefClient; var Settings: TCefBrowserSettings; var Extra: ICefDictionaryValue;
  var NoScript: Boolean; var Result: Boolean);
begin
  Result := True;
  if (FPage <> nil) and Gesture and Assigned(FPage.FOnLink) then
    KeepMail(mkLink, FPage, UTF8Encode(Url));
end;

procedure TWeb.RunMenu(Sender: TObject; const Browser: ICefBrowser; const Frame: ICefFrame;
  const Params: ICefContextMenuParams; const Model: ICefMenuModel;
  const Callback: ICefRunContextMenuCallback; var Result: Boolean);
begin
  { No menu of Chromium }
  Callback.Cancel;
  Result := True;
end;

procedure TWeb.MayDownload(Sender: TObject; const Browser: ICefBrowser;
  const Url, Method: ustring; var Result: Boolean);
begin
  Result := False;
end;

procedure TWeb.Printed(Sender: TObject; Done: Boolean);
begin
  try
    if (FPage <> nil) and Assigned(FPage.FOnPrint) then
      FPage.FOnPrint(FPage, FPage.FPrinting, Done);
  except
  end;
end;

{ A browser whose page could not wait for it. It would stay, and the engine cannot end while there
  is one. }
procedure TWeb.Opened(Sender: TObject; const Browser: ICefBrowser);
begin
  if (FPage = nil) and (Mails <> nil) then
    KeepMail(mkClose).Web := Self;
end;

procedure TWeb.Closing(Sender: TObject; const Browser: ICefBrowser;
  var Action: TCefCloseBrowserAction);
begin
  {$ifdef DARWIN}
  { Else CEF would close the window that the page is in. The browser ends with its view, which must
    not go while CEF is at work on it. }
  Action := cbaDelay;
  if Browser.Host.WindowHandle <> 0 then
    KeepMail(mkView).Thing := NSObject(Browser.Host.WindowHandle).retain;
  {$endif}
end;

procedure TWeb.Closed(Sender: TObject; const Browser: ICefBrowser);
begin
  CountLiving(-1);
  if FPage <> nil then
    { Its control has gone before it. }
    FPage.FWeb := nil;
  { After CefStop it is too late for anything. }
  if Mails <> nil then
    KeepMail(mkWeb).Web := Self;
end;

{ The start }

{ Where the framework has to be }
function FrameworkFile: string;
begin
  {$ifdef DARWIN}
  Result := NSBundle.mainBundle.bundlePath.UTF8String +
    '/Contents/Frameworks/Chromium Embedded Framework.framework/Chromium Embedded Framework';
  {$else}
  Result := ExtractFilePath(ExpandFileName(ParamStr(0))) + 'libcef.so';
  {$endif}
end;

procedure ContextIsReady;
begin
  CefRegisterSchemeHandlerFactory(PreviewScheme, '', TServed);
  CefRegisterSchemeHandlerFactory(AssetScheme, '', TServed);
end;

procedure StartEngine;
const
  { Nothing goes to Google. The properties have the rest. }
  Switches: array[0..4] of string = ('--disable-sync', '--disable-domain-reliability',
    '--no-pings', '--disable-default-apps', '--disable-client-side-phishing-detection');
var
  I: Integer;
  Until_: QWord;
begin
  if not FileExists(FrameworkFile) then
  begin
    Problem := '이 앱에는 미리 보기 엔진(CEF)이 들어 있지 않습니다.';
    Exit;
  end;
  {$ifdef DARWIN}
  AddCrDelegate;
  {$endif}
  Postman := TPostman.Create;
  GlobalCEFWorkScheduler := TCEFWorkScheduler.Create(nil);
  Engine := TEngine.Create;
  Engine.ShowMessageDlg := False;
  Engine.ExternalMessagePump := True;
  Engine.MultiThreadedMessageLoop := False;
  Engine.CommandLineArgsDisabled := True;
  Engine.DisableSignalHandlers := True;
  Engine.EnableGPU := True;
  { Nothing of the pages is kept. A folder of its own also lets two programs run at once. }
  CacheFolder := IncludeTrailingPathDelimiter(GetTempDir(False)) +
    Format('arti-office-preview-%d', [GetProcessID]);
  Engine.RootCache := UTF8Decode(CacheFolder);
  Engine.Locale := 'ko';
  Engine.AcceptLanguageList := 'ko-KR,ko,en-US,en';
  Engine.DisableBackgroundNetworking := True;
  Engine.DisableComponentUpdate := True;
  Engine.NoFirstRun := True;
  { The clock of Google, its search page, and whether it offers its AI: Chromium asks for these
    without any page. }
  Engine.DisableFeatures := 'NetworkTimeServiceQuerying,PreconnectToSearch,DSEPreconnect2,' +
    'AimEnabled,AimServerEligibilityEnabled,AimServerRequestOnStartupEnabled';
  for I := 0 to High(Switches) do
    Engine.AddCustomCommandLine(Switches[I]);
  Engine.OnRegCustomSchemes := RegisterCefSchemes;
  Engine.OnContextInitialized := ContextIsReady;
  Engine.OnScheduleMessagePumpWork := WorkIsWaiting;
  {$ifdef DARWIN}
  { The helpers run in the sandbox of Chromium, and nothing asks for the keychain. }
  Engine.NoSandbox := False;
  Engine.UseMockKeyChain := True;
  {$else}
  Engine.FrameworkDirPath := UTF8Decode(ExtractFileDir(FrameworkFile));
  Engine.ResourcesDirPath := Engine.FrameworkDirPath;
  Engine.LocalesDirPath := Engine.FrameworkDirPath + '/locales';
  Engine.BrowserSubprocessPath := Engine.FrameworkDirPath + '/CefHelper';
  {$endif}
  if not Engine.StartMainProcess then
  begin
    Problem := Trim('미리 보기 엔진을 시작하지 못했습니다. ' + UTF8Encode(Engine.LastErrorMessage));
    Exit;
  end;
  Until_ := GetTickCount64 + 10000;
  while not Engine.GlobalContextInitialized and (GetTickCount64 < Until_) do
  begin
    CefWork;
    Sleep(2);
  end;
  if not Engine.GlobalContextInitialized then
    Problem := '미리 보기 엔진이 제때 시작되지 않았습니다.';
  CountLiving(0);
end;

function CefReady: Boolean;
begin
  if not Tried then
  begin
    Tried := True;
    StartEngine;
  end;
  Result := (Engine <> nil) and (Engine.Status = asInitialized) and
    Engine.GlobalContextInitialized;
end;

function CefProblem: string;
begin
  Result := Problem;
end;

{ TCefPage }

constructor TCefPage.Create(Parent: TWinControl; const Url: string);
var
  Web: TWeb;
begin
  inherited Create;
  FUrl := Url;
  if not CefReady then
    Exit;
  if Parent = nil then
  begin
    if HiddenForm = nil then
    begin
      HiddenForm := TForm.CreateNew(nil);
      HiddenForm.SetBounds(0, 0, 1024, 768);
    end;
    Parent := HiddenForm;
  end;
  Web := TWeb.Create(nil);
  Web.FPage := Self;
  Web.DefaultUrl := UTF8Decode(Url);
  { The engine calls back before this returns. }
  FWeb := Web;
  if not Web.CreateBrowser(Parent) then
  begin
    FWeb := nil;
    Web.Free;
    Exit;
  end;
  CountLiving(1);
  Pages.Add(Self);
  Resize(Parent.ClientWidth, Parent.ClientHeight);
end;

destructor TCefPage.Destroy;
begin
  CloseBrowser;
  inherited;
end;

procedure TCefPage.CloseBrowser;
const
  Patience = 1000;
var
  I: Integer;
  Until_: QWord;
begin
  if Pages <> nil then
    Pages.Remove(Self);
  if Mails <> nil then
    for I := Mails.Count - 1 downto 0 do
      if TMail(Mails[I]).Page = Self then
      begin
        TMail(Mails[I]).Free;
        Mails.Delete(I);
      end;
  if FWeb = nil then
    Exit;
  TWeb(FWeb).FPage := nil;
  { The engine makes a browser some turns after it was asked to. Until then there is nothing to
    close, and the control that the browser will be in has to stay. Inside a turn there is no
    waiting, and TWeb.Opened closes it. }
  Until_ := GetTickCount64 + Patience;
  while not FWeb.Initialized and not CefIsWorking and (GetTickCount64 < Until_) do
  begin
    Engine.DoMessageLoopWork;
    if not FWeb.Initialized then
      Sleep(1);
  end;
  FWeb.CloseBrowser(True);
  FWeb := nil;
end;

procedure TCefPage.SetTyping(Value: Boolean);
begin
  if Value = FTyping then
    Exit;
  FTyping := Value;
  if Assigned(FOnTyping) then
    FOnTyping(Self);
end;

procedure TCefPage.RunScript(const Code: string);
begin
  if FWeb <> nil then
    FWeb.ExecuteJavaScript(UTF8Decode(Code), '');
end;

procedure TCefPage.Focus(Value: Boolean);
begin
  if FWeb <> nil then
    FWeb.SetFocus(Value);
end;

procedure TCefPage.Edit(Command: TCefEdit);
begin
  if FWeb = nil then
    Exit;
  case Command of
    ceUndo: FWeb.ClipboardUndo;
    ceRedo: FWeb.ClipboardRedo;
    ceCut: FWeb.ClipboardCut;
    ceCopy: FWeb.ClipboardCopy;
    cePaste: FWeb.ClipboardPaste;
    ceSelectAll: FWeb.SelectAll;
  end;
end;

procedure TCefPage.Resize(Width, Height: Integer);
begin
  {$ifdef LINUX}
  if FWeb <> nil then
    FWeb.UpdateBrowserSize(0, 0, LogicalToDevice(Width, CefScreenScale),
      LogicalToDevice(Height, CefScreenScale));
  {$endif}
end;

procedure TCefPage.PrintToPdf(const FileName: string; const Paper: TCefPaper);
begin
  if FWeb = nil then
  begin
    if Assigned(FOnPrint) then
      FOnPrint(Self, FileName, False);
    Exit;
  end;
  FPrinting := FileName;
  with FWeb.PDFPrintOptions do
  begin
    PrintBackground := True;
    PaperWidthInch := Paper.Width;
    PaperHeightInch := Paper.Height;
    PreferCSSPageSize := Paper.UsesOwnSize;
    MarginType := PDF_PRINT_MARGIN_CUSTOM;
    MarginTopInch := Paper.Top;
    MarginRightInch := Paper.Right;
    MarginBottomInch := Paper.Bottom;
    MarginLeftInch := Paper.Left;
    DisplayHeaderFooter := Paper.Footer <> '';
    if DisplayHeaderFooter then
      HeaderTemplate := '<span></span>';
    FooterTemplate := UTF8Decode(Paper.Footer);
  end;
  FWeb.PrintToPDF(UTF8Decode(FileName));
end;

{ The end }

procedure RemoveFolder(const Path: string);
var
  Found: TSearchRec;
begin
  if FindFirst(Path + '/*', faAnyFile or faSymLink, Found) = 0 then
    repeat
      if (Found.Name = '.') or (Found.Name = '..') then
        Continue;
      if (Found.Attr and faDirectory <> 0) and (Found.Attr and faSymLink = 0) then
        RemoveFolder(Path + '/' + Found.Name)
      else
        DeleteFile(Path + '/' + Found.Name);
    until FindNext(Found) <> 0;
  FindClose(Found);
  RemoveDir(Path);
end;

procedure CloseAll;
{$ifdef DARWIN}
var
  Pool: NSAutoreleasePool;
{$endif}
begin
  {$ifdef DARWIN}
  Pool := NSAutoreleasePool.alloc.init;
  {$endif}
  { The pages belong to controls, which the VCL frees after this unit has ended. }
  while Pages.Count > 0 do
    TCefPage(Pages[Pages.Count - 1]).CloseBrowser;
  {$ifdef DARWIN}
  Pool.release;
  {$endif}
end;

{ A turn of the engine after the event loop of the program has ended }
procedure WorkAlone;
{$ifdef DARWIN}
var
  Pool: NSAutoreleasePool;
begin
  { A browser on the Mac ends when its view is freed. The pool that the event loop would empty has
    the last hold on it. }
  Pool := NSAutoreleasePool.alloc.init;
  { Chromium leaves some of the work to the run loop. }
  NSRunLoop.currentRunLoop.runMode_beforeDate(NSDefaultRunLoopMode,
    NSDate.dateWithTimeIntervalSinceNow(0.01));
  CefWork;
  Pool.release;
end;
{$else}
begin
  { The X server tells through the event loop that the window of a browser has gone. }
  Application.ProcessMessages;
  Sleep(2);
  CefWork;
end;
{$endif}

procedure CefStop;
var
  Until_: QWord;
begin
  if Engine = nil then
    Exit;
  CloseAll;
  Until_ := GetTickCount64 + 3000;
  while (Living > 0) and (GetTickCount64 < Until_) do
    WorkAlone;
  HandOut;
  Application.RemoveAsyncCalls(Postman);
  FreeAndNil(HiddenForm);
  GlobalCEFWorkScheduler.StopScheduler;
  Engine := nil;
  if Living <= 0 then
    DestroyGlobalCEFApp;
  DestroyGlobalCEFWorkScheduler;
  FreeAndNil(Postman);
  { The helpers may still be writing. }
  Until_ := GetTickCount64 + 1000;
  RemoveFolder(CacheFolder);
  while DirectoryExists(CacheFolder) and (GetTickCount64 < Until_) do
  begin
    Sleep(50);
    RemoveFolder(CacheFolder);
  end;
end;

initialization
  Pages := TList.Create;
  Mails := TList.Create;

finalization
  CefStop;
  FreeAndNil(Mails);
  FreeAndNil(Pages);

end.
