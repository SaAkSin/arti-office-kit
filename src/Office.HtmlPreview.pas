{ The preview of an HTML document: the page as a browser draws it, in a frame of its own. After
  apps/html/src/renderer/preview/PreviewFrame.tsx. The document is untrusted, so it runs in a
  frame without an origin, and talks to the program only through the messages of the inspector. }
unit Office.HtmlPreview;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Vcl.Graphics, Vcl.Controls, Vcl.ExtCtrls, Office.Cef, Office.Json;

type
  { How the page lies on the stage. Lengths in CSS pixels. }
  TPreviewStage = record
    { 0 is as wide as the stage }
    Width, Height: Double;
    Scale: Double;
    { The paper view: the margins at the sides of the sheets, and the color of the stage }
    IsPaper: Boolean;
    LeftMargin, RightMargin, SheetHeight, Gap: Double;
    Sheet: string;
    Pages: Integer;
  end;

  TPreviewMessage = procedure(Sender: TObject; Message_: TJson) of object;
  TPreviewLink = procedure(Sender: TObject; const Url: string) of object;
  TPdfDone = procedure(Sender: TObject; const FileName: string; Done: Boolean) of object;

  THtmlPreview = class(TCustomControl)
  private
    FView: Integer;
    FPage: TCefPage;
    FKey, FFile: string;
    FCount: Integer;
    FHasText, FHoldsSlide: Boolean;
    { What waits until there is a page }
    FStage: TPreviewStage;
    FOnMessage: TPreviewMessage;
    FOnLink: TPreviewLink;
    FOnTyping: TNotifyEvent;
    FSent: TStringList;
    FReceiving, FTries: Integer;
    FOpenTimer: TTimer;
    procedure OpenTick(Sender: TObject);
    procedure PageTyping(Sender: TObject);
    procedure NeedPage;
    procedure PageConsole(Page: TCefPage; const Text: string);
    procedure PageLink(Page: TCefPage; const Url: string);
    procedure PageLoaded(Sender: TObject);
    procedure SetFileName(const Value: string);
    procedure SendStage;
    procedure LoadFrame;
  protected
    procedure Paint; override;
    procedure Resize; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Shows a copy of the document that has the inspector in it. HoldsSlide: the old one stays on
      top until the new one has gone to its slide. }
    procedure ShowPage(const Html: string; HoldsSlide: Boolean = False);
    { The page shows this text already. It gets it with the next load. }
    procedure KeepPage(const Html: string);
    procedure Stage(const Value: TPreviewStage);
    { Takes the message and frees it }
    procedure Send(Message_: TJson);
    { What the inspector says. Also for tests. }
    procedure Receive(const Text: string);
    procedure FocusPage;
    { Text of the page is being typed into, and the page has not given it yet. }
    function IsTyping: Boolean;
    { Gives the page a turn while its answer is waited for. False when it cannot have one now:
      there is no page, or it is the page that is calling. }
    function Step: Boolean;
    procedure EditTyped(Command: TCefEdit);
    { Whether the page can be seen at all here }
    function IsLive: Boolean;
    { The document, whose folder the page may read from }
    property FileName: string read FFile write SetFileName;
    { What was sent while there is no browser, for tests }
    property Sent: TStringList read FSent;
    property OnMessage: TPreviewMessage read FOnMessage write FOnMessage;
    { IsTyping has changed. }
    property OnTyping: TNotifyEvent read FOnTyping write FOnTyping;
    property OnLink: TPreviewLink read FOnLink write FOnLink;
  end;

  { Makes a PDF of a document, with a browser that nobody sees }
  TPdfMaker = class(TComponent)
  private
    FView: Integer;
    FPage: TCefPage;
    FTarget: string;
    FPaper: TCefPaper;
    FTimer: TTimer;
    FDeadline: QWord;
    FStep: Integer;
    FKey: string;
    FOnDone: TPdfDone;
    procedure Tick(Sender: TObject);
    procedure PageConsole(Page: TCefPage; const Text: string);
    procedure PagePrinted(Page: TCefPage; const FileName: string; Done: Boolean);
    procedure Finish(Done: Boolean);
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { False when there is no browser. Else OnDone comes later. }
    function Start(const Html, DocumentFile, Target: string; const Paper: TCefPaper): Boolean;
    { Waits for the end }
    function Run(const Html, DocumentFile, Target: string; const Paper: TCefPaper): Boolean;
    function IsBusy: Boolean;
    property OnDone: TPdfDone read FOnDone write FOnDone;
  end;

{ The whole width of the stage }
function PlainStage(Scale: Double): TPreviewStage;

implementation

uses
  Math, uCEFArtiVcl, Office.Numbers, Office.Html.Serve;

const
  { How long a document may take until it is printed as it is }
  PrintWait = 20000;

function PlainStage(Scale: Double): TPreviewStage;
begin
  FillChar(Result, SizeOf(Result), 0);
  Result.Scale := Scale;
  Result.Sheet := '#ffffff';
  Result.Pages := 1;
end;

function NewKey: string;
var
  Id: TGUID;
begin
  CreateGUID(Id);
  Result := GUIDToString(Id);
end;

{ The page around the document. Its script passes messages on. The key tells them from what a
  document writes to the console: a frame without an origin cannot read this page. }
function HostHtml(const Key: string): string;
begin
  Result := '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'html,body{margin:0;height:100%;overflow:hidden;background:var(--stage,#f4f4f5)}' +
    '#stage{height:100%;overflow:auto;display:flex}' +
    '#host{position:relative;flex:none;margin:0 auto;background:#fff}' +
    '#host.paper{background:transparent}' +
    '#host.paper::before,#host.paper::after{content:"";position:absolute;top:0;bottom:0;' +
    'pointer-events:none;background:repeating-linear-gradient(to bottom,var(--sheet) 0,' +
    'var(--sheet) var(--sh),transparent var(--sh),transparent calc(var(--sh) + var(--gap))) ' +
    '0 calc(var(--gap) - var(--scroll,0px)) / 100% ' +
    'calc(var(--pages) * (var(--sh) + var(--gap)) - var(--gap)) no-repeat}' +
    '#host.paper::before{right:100%;width:var(--ml)}' +
    '#host.paper::after{left:100%;width:var(--mr)}' +
    'iframe{position:absolute;inset:0;width:100%;height:100%;border:none}' +
    'iframe.held{z-index:1;pointer-events:none}' +
    '</style></head><body><div id="stage"><div id="host"></div></div><script>(()=>{' +
    'const key=' + QuoteJson(Key) + ',log=console.log.bind(console);' +
    'const host=document.getElementById("host");let live=null,held=null,timer=0;' +
    'const drop=()=>{if(held){held.remove();held=null}clearTimeout(timer)};' +
    'const frame=(url)=>{const f=document.createElement("iframe");' +
    'f.setAttribute("sandbox","allow-scripts allow-forms allow-popups allow-modals");' +
    'f.referrerPolicy="no-referrer";f.src=url;host.appendChild(f);return f};' +
    'let had=false;' +
    'addEventListener("message",(e)=>{if(!live||e.source!==live.contentWindow)return;' +
    'const d=e.data;if(typeof d!=="object"||d===null||typeof d.type!=="string")return;' +
    'if(d.type==="gx:landed")drop();' +
    'if(d.type==="gx:scroll")host.style.setProperty("--scroll",Number(d.y)+"px");' +
    'if(d.type==="gx:ready"&&had){had=false;live.focus();live.contentWindow.focus()}' +
    'log(key+JSON.stringify(d))});' +
    'globalThis.gx={load(url,hold){had=document.activeElement===live&&live!==null;' +
    'if(hold&&live){if(held){live.src=url;return}held=live;held.className="held";' +
    'held.inert=true;live=frame(url);timer=setTimeout(drop,1500)}' +
    'else{drop();if(live)live.src=url;else live=frame(url)}},' +
    'send(m){if(live)live.contentWindow.postMessage(m,"*")},' +
    'focus(){if(live){live.focus();live.contentWindow.focus()}},' +
    'stage(s){const c=host.style;host.className=s.paper?"paper":"";c.zoom=s.scale;' +
    'c.width=s.width?s.width+"px":100/s.scale+"%";c.height=s.height?s.height+"px":' +
    '100/s.scale+"%";c.marginTop=c.marginBottom=s.height?"auto":"0";' +
    'for(const k of ["ml","mr","sh","gap"])c.setProperty("--"+k,s[k]+"px");' +
    'c.setProperty("--sheet",s.sheet);c.setProperty("--pages",s.pages);' +
    'document.documentElement.style.setProperty("--stage",s.color)}};' +
    'log(key+JSON.stringify({type:"host:ready"}))})()</script></body></html>';
end;

{ THtmlPreview }

constructor THtmlPreview.Create(AOwner: TComponent);
begin
  inherited;
  FSent := TStringList.Create;
  FKey := NewKey;
  FView := NewView;
  ShowText(FView, 'host', HostHtml(FKey));
  FStage := PlainStage(1);
  FOpenTimer := TTimer.Create(Self);
  FOpenTimer.Enabled := False;
  FOpenTimer.Interval := 1;
  FOpenTimer.OnTimer := OpenTick;
  Color := $F5F4F4;
end;

destructor THtmlPreview.Destroy;
begin
  FPage.Free;
  ForgetView(FView);
  FSent.Free;
  inherited;
end;

{ The engine starts and a browser opens from the event loop, never in the middle of drawing or of
  arranging the window. }
procedure THtmlPreview.OpenTick(Sender: TObject);
begin
  FOpenTimer.Enabled := False;
  FOpenTimer.Interval := 1;
  NeedPage;
  if FPage <> nil then
    FTries := 0
  else if CefProblem <> '' then
    Invalidate
  else if FTries < 100 then
  begin
    { A window that is not on the screen yet has no view to give. }
    Inc(FTries);
    FOpenTimer.Interval := 100;
    FOpenTimer.Enabled := True;
  end;
end;

procedure THtmlPreview.PageTyping(Sender: TObject);
begin
  if Assigned(FOnTyping) then
    FOnTyping(Self);
end;

function THtmlPreview.Step: Boolean;
begin
  Result := IsLive and (FReceiving = 0) and not CefIsWorking;
  if Result then
  begin
    CefWork;
    Sleep(2);
  end;
end;

function THtmlPreview.IsTyping: Boolean;
begin
  Result := IsLive and FPage.IsTyping;
end;

procedure THtmlPreview.EditTyped(Command: TCefEdit);
begin
  if IsLive then
    FPage.Edit(Command);
end;

function THtmlPreview.IsLive: Boolean;
begin
  Result := (FPage <> nil) and FPage.Loaded;
end;

procedure THtmlPreview.NeedPage;
begin
  if (FPage <> nil) or not FHasText or not HandleAllocated or (Width < 2) or (Height < 2) or
    not CefReady or (Handle = 0) then
    Exit;
  FPage := TCefPage.Create(Self, ViewUrl(FView, 'host'));
  FPage.OnConsole := PageConsole;
  FPage.OnLink := PageLink;
  FPage.OnLoad := PageLoaded;
  FPage.OnTyping := PageTyping;
end;

procedure THtmlPreview.PageLoaded(Sender: TObject);
begin
  SendStage;
  LoadFrame;
end;

procedure THtmlPreview.LoadFrame;
begin
  if not IsLive or not FHasText then
    Exit;
  FPage.RunScript(Format('gx.load(%s,%s)', [QuoteJson(Format('%s?v=%d',
    [ViewUrl(FView, 'page'), FCount])), LowerCase(BoolToStr(FHoldsSlide, True))]));
end;

procedure THtmlPreview.ShowPage(const Html: string; HoldsSlide: Boolean);
begin
  Inc(FCount);
  FHasText := True;
  FHoldsSlide := HoldsSlide;
  ShowText(FView, 'page', Html);
  if FPage = nil then
    FOpenTimer.Enabled := True
  else
    LoadFrame;
end;

procedure THtmlPreview.KeepPage(const Html: string);
begin
  ShowText(FView, 'page', Html);
end;

procedure THtmlPreview.SetFileName(const Value: string);
begin
  FFile := Value;
  ShowFolderOf(FView, Value);
end;

procedure THtmlPreview.Stage(const Value: TPreviewStage);
begin
  FStage := Value;
  SendStage;
end;

procedure THtmlPreview.SendStage;
var
  Value: TJson;
begin
  if not IsLive then
    Exit;
  Value := TJson.CreateObject;
  try
    Value.Put('width', FStage.Width);
    Value.Put('height', FStage.Height);
    Value.Put('scale', Max(FStage.Scale, 0.05));
    Value.Put('paper', FStage.IsPaper);
    Value.Put('ml', FStage.LeftMargin);
    Value.Put('mr', FStage.RightMargin);
    Value.Put('sh', FStage.SheetHeight);
    Value.Put('gap', FStage.Gap);
    Value.Put('sheet', FStage.Sheet);
    Value.Put('pages', FStage.Pages * 1.0);
    if FStage.IsPaper or (FStage.Width > 0) then
      Value.Put('color', '#e4e4e7')
    else
      Value.Put('color', '#ffffff');
    FPage.RunScript('gx.stage(' + Value.ToText + ')');
  finally
    Value.Free;
  end;
end;

procedure THtmlPreview.Send(Message_: TJson);
begin
  try
    if IsLive then
      FPage.RunScript('gx.send(' + Message_.ToText + ')')
    else if not CefReady then
      FSent.Add(Message_.ToText);
  finally
    Message_.Free;
  end;
end;

procedure THtmlPreview.PageConsole(Page: TCefPage; const Text: string);
begin
  if Copy(Text, 1, Length(FKey)) = FKey then
    Receive(Copy(Text, Length(FKey) + 1, MaxInt));
end;

procedure THtmlPreview.Receive(const Text: string);
var
  Value: TJson;
begin
  try
    Value := TJson.Parse(Text);
  except
    on EJsonError do Exit;
  end;
  Inc(FReceiving);
  try
    { The page has given what was typed, or is a new one. }
    if (FPage <> nil) and ((Pos('EditCommit"', Text) > 0) or (Pos('EditCancel"', Text) > 0) or
      (Pos('"gx:ready"', Text) > 0)) then
      FPage.IsTyping := False;
    if Assigned(FOnMessage) and IsRecord(Value) then
      FOnMessage(Self, Value);
  finally
    Dec(FReceiving);
    Value.Free;
  end;
end;

procedure THtmlPreview.PageLink(Page: TCefPage; const Url: string);
begin
  if Assigned(FOnLink) then
    FOnLink(Self, Url);
end;

procedure THtmlPreview.FocusPage;
begin
  if not IsLive then
    Exit;
  FPage.Focus(True);
  FPage.RunScript('gx.focus()');
end;

procedure THtmlPreview.Resize;
begin
  inherited;
  if FPage <> nil then
    FPage.Resize(ClientWidth, ClientHeight)
  else if FHasText then
    FOpenTimer.Enabled := True;
end;

procedure THtmlPreview.Paint;
var
  Text: string;
begin
  Text := CefProblem;
  if (FPage = nil) and FHasText and (Text = '') then
    FOpenTimer.Enabled := True;
  Canvas.Brush.Color := Color;
  Canvas.FillRect(ClientRect);
  if (FPage <> nil) or not FHasText then
    Exit;
  Canvas.Font := Font;
  Canvas.Font.Color := $7A7171;
  Canvas.TextOut((ClientWidth - Canvas.TextWidth(Text)) div 2,
    (ClientHeight - Canvas.TextHeight(Text)) div 2, Text);
end;

{ TPdfMaker }

constructor TPdfMaker.Create(AOwner: TComponent);
begin
  inherited;
  FView := NewView;
  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 50;
  FTimer.OnTimer := Tick;
end;

destructor TPdfMaker.Destroy;
begin
  FPage.Free;
  ForgetView(FView);
  inherited;
end;

function TPdfMaker.IsBusy: Boolean;
begin
  Result := FStep > 0;
end;

function TPdfMaker.Start(const Html, DocumentFile, Target: string;
  const Paper: TCefPaper): Boolean;
begin
  Result := False;
  if IsBusy or not CefReady then
    Exit;
  FreeAndNil(FPage);
  FKey := NewKey;
  FTarget := Target;
  FPaper := Paper;
  ShowText(FView, 'page', Html);
  ShowFolderOf(FView, DocumentFile);
  FPage := TCefPage.Create(nil, ViewUrl(FView, 'page'));
  FPage.OnConsole := PageConsole;
  FPage.OnPrint := PagePrinted;
  FStep := 1;
  FDeadline := GetTickCount64 + PrintWait;
  FTimer.Enabled := True;
  Result := True;
end;

procedure TPdfMaker.Tick(Sender: TObject);
begin
  if (FStep = 1) and FPage.Loaded then
  begin
    { Fonts and pictures first }
    FStep := 2;
    FPage.RunScript('(async()=>{try{await document.fonts.ready;await Promise.all(' +
      '[...document.images].map((i)=>i.complete?0:new Promise((r)=>{i.onload=i.onerror=r})))}' +
      'catch{}console.log(' + QuoteJson(FKey) + ')})()');
  end;
  if (FStep in [1, 2]) and (GetTickCount64 > FDeadline) or (FStep = 3) then
  begin
    FStep := 4;
    FDeadline := GetTickCount64 + 3 * PrintWait;
    FPage.PrintToPdf(FTarget, FPaper);
  end;
  if (FStep = 4) and (GetTickCount64 > FDeadline) then
    Finish(False);
end;

procedure TPdfMaker.PageConsole(Page: TCefPage; const Text: string);
begin
  if (FStep = 2) and (Text = FKey) then
    FStep := 3;
end;

procedure TPdfMaker.PagePrinted(Page: TCefPage; const FileName: string; Done: Boolean);
begin
  if FStep = 4 then
    Finish(Done);
end;

procedure TPdfMaker.Finish(Done: Boolean);
begin
  FTimer.Enabled := False;
  if Done then
    FStep := 0
  else
    FStep := -1;
  if Assigned(FOnDone) then
    FOnDone(Self, FTarget, Done);
end;

function TPdfMaker.Run(const Html, DocumentFile, Target: string; const Paper: TCefPaper): Boolean;
begin
  Result := Start(Html, DocumentFile, Target, Paper);
  if not Result then
    Exit;
  FTimer.Enabled := False;
  while IsBusy do
  begin
    CefWork;
    Tick(nil);
    Sleep(2);
  end;
  Result := FStep = 0;
  FreeAndNil(FPage);
  FStep := 0;
end;

end.
