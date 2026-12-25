{ The editor for HTML documents: the page as a browser shows it, its source next to it, the
  slides or the sheets of paper at the left, and the notes of a slide below. Every change is a
  change of the source, which also keeps the steps that can be undone. From App.tsx,
  PageRail.tsx, SlideRail.tsx, SlideNotes.tsx, Breadcrumb.tsx and BlankTemplatesOverlay.tsx of
  apps/html. What belongs to the AI is not here. }
unit Office.HtmlView;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Types, Vcl.Graphics, Vcl.Controls, Vcl.ExtCtrls, Vcl.StdCtrls,
  Vcl.CodeEditor, Vcl.CodeHighlighter, Vcl.VectorGraphics, Office.Json, Office.Ui, Office.Cef,
  Office.HtmlPreview, Office.Html.Map, Office.Html.Edit, Office.Html.Page;

const
  MinHtmlZoom = 50;
  MaxHtmlZoom = 200;

type
  THtmlMode = (vmPreview, vmSplit, vmSource);
  THtmlDevice = (hdDesktop, hdTablet, hdPhone, hdPaper);
  { What a script of the page has done to the element that is selected }
  TElementState = (esPlain, esChanged, esMade);
  { What is selected after a change }
  THtmlFollow = (foKeep, foSame, foNothing, foNew);

  { Text that is selected inside an element, counted as the page counts it }
  TTextPick = record
    Sid, Index, First, Last: Integer;
  end;

  THtmlView = class;
  { X and Y in the list of slides }
  THtmlMenuEvent = procedure(Sender: TObject; Index, X, Y: Integer) of object;
  THtmlTextEvent = procedure(Sender: TObject; const Text: string) of object;

  { The slides, or the sheets of the paper view }
  THtmlRail = class(TOfficeSurface)
  private
    FView: THtmlView;
    procedure DrawItem(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure ItemClick(Sender: TObject);
    procedure ItemMenu(Sender: TObject);
    procedure AddClick(Sender: TObject);
  protected
    procedure Arrange; override;
  end;

  { The notes of the slide that is shown }
  THtmlNotes = class(TOfficeSurface)
  private
    FView: THtmlView;
    FMemo: TMemo;
    { The slide that the text is of, and the element of it }
    FSlide, FSid: Integer;
    procedure FoldClick(Sender: TObject);
    procedure MemoExit(Sender: TObject);
  protected
    procedure Arrange; override;
  public
    property Memo: TMemo read FMemo;
  end;

  { From the page down to the element that is selected }
  THtmlPath = class(TOfficeSurface)
  private
    FView: THtmlView;
    procedure PartClick(Sender: TObject);
  protected
    procedure Arrange; override;
  end;

  { What there is to begin with, in the place of an empty page }
  THtmlStart = class(TOfficeSurface)
  private
    FView: THtmlView;
    procedure CloseClick(Sender: TObject);
    procedure DrawCard(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure TemplateClick(Sender: TObject);
  protected
    procedure Arrange; override;
  end;

  THtmlView = class(TCustomControl)
  private
    FSource: TCodeEditor;
    FSplitter: TSplitter;
    FStage: TCustomControl;
    FPreview: THtmlPreview;
    FRail: THtmlRail;
    FNotes: THtmlNotes;
    FPath: THtmlPath;
    FStart: THtmlStart;
    FPushTimer, FStyleTimer: TTimer;
    { The source with plain line ends. Its version counts the changes. }
    FText: string;
    FVersion: Integer;
    FMap: THtmlMap;
    FFileName: string;
    { The file as it was read, and the text that it gave }
    FRaw: TBytes;
    FRawText: string;
    FIsUpdating, FIsStepping, FIsFlushing, FIsRevealing, FIsLoading: Boolean;
    { The versions that the copy in the preview may speak for }
    FHasPushed: Boolean;
    FPushedVersions: array of Integer;
    FMode: THtmlMode;
    FDevice: THtmlDevice;
    FZoom, FWheel: Integer;
    { The selection }
    FSelected: Integer;
    FExtras: TSids;
    FState: TElementState;
    FComputed: TJson;
    FTextRun: string;
    FHasTextRun, FCanEditText: Boolean;
    FTextIndex: Integer;
    FTextPick: TTextPick;
    { The element that is to be typed into once the page is there }
    FTypeInto, FInserted: Integer;
    { Styles that the preview shows and the source does not have yet }
    FPending: THtmlSettings;
    { Slides }
    FSlides: TSids;
    FSlide: Integer;
    FSlideVersion: Integer;
    FFrameWidth, FFrameHeight: Double;
    FDeckWidth, FDeckHeight: Double;
    { The slide that the preview is on its way to, or -1 }
    FLanding: Integer;
    FLandingEnd: QWord;
    { Paper }
    FSetup: TPageSetup;
    FPages, FPage: Integer;
    FSheetColor: string;
    FScroll: Double;
    FHasScroll: Boolean;
    FNotesFolded, FStartClosed: Boolean;
    FOnChange, FOnSelect, FOnZoom, FOnFlush: TNotifyEvent;
    FOnSlideMenu: THtmlMenuEvent;
    FOnProblem, FOnCommand, FOnLink: THtmlTextEvent;
    function GetMap: THtmlMap;
    function GetElement: THtmlElement;
    function GetModified: Boolean;
    procedure SetMode(Value: THtmlMode);
    procedure SetDevice(Value: THtmlDevice);
    procedure SetZoom(Value: Integer);
    procedure SourceChange(Sender: TObject);
    procedure SourceCaret(Sender: TObject);
    procedure SourceIsNew(const Before: string);
    procedure PushTick(Sender: TObject);
    procedure StyleTick(Sender: TObject);
    procedure PreviewMessage(Sender: TObject; Message_: TJson);
    procedure PreviewLink(Sender: TObject; const Url: string);
    procedure SelectMessage(Element: TJson; IsDynamic: Boolean);
    procedure SlidesMessage(Value: TJson; Version: Integer);
    procedure KeyMessage(const Command: string);
    procedure ReadyMessage;
    procedure SetSelection(Sid: Integer; State: TElementState);
    procedure DropDetails;
    procedure TakeDetails(Value: TJson);
    procedure DropOffSlide(Index: Integer);
    procedure Reveal(First: Integer);
    procedure PutCaret(First: Integer);
    procedure SendSid(const Kind: string; Sid: Integer);
    procedure SendExtras;
    procedure SendNumber(const Kind, Name: string; Value: Double);
    procedure SendPaper;
    procedure SendMode;
    procedure PreviewTyping(Sender: TObject);
    procedure EndTyping;
    procedure SettleSlides;
    procedure AwaitSlide(Index: Integer);
    function IsLanding: Boolean;
    procedure Place;
    procedure ShowNote;
    procedure Tell(Event: TNotifyEvent);
    procedure Problem(const Text: string);
    function SlideTitle(Index: Integer): string;
    function ShownSlideSid: Integer;
    procedure StageResize(Sender: TObject);
    procedure StepHistory(IsRedo: Boolean);
    function UpdateSource(const Value: string): Boolean;
    function PlaceOf(Line, Column: Integer): Integer;
    procedure SplitterMoved(Sender: TObject);
  protected
    procedure Paint; override;
    procedure Resize; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure NewPage;
    procedure LoadFromFile(const AFileName: string);
    procedure SaveToFile(const AFileName: string);
    { Puts what is still in fields or only in the preview into the source }
    procedure Flush;
    { Text is being typed on the page, which the document does not have yet. }
    function IsTyping: Boolean;
    { Shows the source as it is now. For tests and before something reads the page. }
    procedure PushNow;
    procedure Reload;
    procedure FocusView;
    procedure Undo;
    procedure Redo;
    function CanUndo: Boolean;
    function CanRedo: Boolean;

    { Changes }

    function Run(const Ops: THtmlOps; Follow: THtmlFollow = foSame;
      IsShown: Boolean = False): Boolean;
    procedure ReplacePage(const Html: string);
    procedure ReplaceRange(First, Last: Integer; const Value: string);
    { The styles show at once and go into the source a moment later. }
    procedure SetStyles(const Settings: THtmlSettings);
    procedure SetStyleValue(const Name, Value: string);
    procedure SetAttribute(const Name, Value: string);
    procedure SetElementText(const Value: string);
    procedure RevertStyles;
    { Bold and the like for the text that is selected, or for all of the element }
    procedure WrapText(const Tag: string);
    procedure InsertNew(Kind: THtmlInsert; const Image: string = ''; Rows: Integer = 3;
      Columns: Integer = 3);
    procedure RemoveSelected;
    procedure DuplicateSelected;
    procedure MoveSelected(IsDown: Boolean);
    function CanMove(IsDown: Boolean): Boolean;
    procedure EditText;
    procedure CopySelected;
    procedure CutSelected;
    procedure Paste(PlainOnly: Boolean = False);
    procedure ApplyTweaks(const Tweaks: THtmlTweaks);

    { Selection }

    procedure Select(Sid: Integer; Reveals: Boolean = False);
    function SelectedSids: TSids;
    { A value of the element as the browser shows it }
    function StyleOf(const Name: string): string;
    { What a picture is: src, alt, naturalWidth or naturalHeight }
    function PictureOf(const Name: string): string;
    { What the source says about it }
    function AttributeOf(const Name: string): string;

    { Slides }

    function SlideCount: Integer;
    function PageCount: Integer;
    procedure ShowSlide(Index: Integer);
    procedure ShowPaper(Index: Integer);
    procedure AddSlide(Index: Integer);
    procedure DuplicateSlide(Index: Integer);
    procedure RemoveSlide(Index: Integer);
    procedure MoveSlide(Index, NewIndex: Integer);
    function CanEditSlide(Index: Integer): Boolean;
    procedure CommitNote;

    { Selects the next match in the source and what it belongs to in the page }
    function Find(const What: string; MatchCase, Backward: Boolean): Boolean;
    { Puts something in the place of what is selected in the source }
    procedure ReplaceSelection(const By: string);
    function ReplaceAll(const What, By: string; MatchCase: Boolean): Integer;
    { The document as a file of PDF. False when there is no browser, or it failed. }
    function MakePdf(const FileName: string): Boolean;
    function IsEmpty: Boolean;
    { The page with nothing of the editor in it but its script, for a presentation }
    function PageForShow: string;

    property Text: string read FText;
    property FileName: string read FFileName;
    property Map: THtmlMap read GetMap;
    { The element that is selected first, or nil }
    property Element: THtmlElement read GetElement;
    property Selected: Integer read FSelected;
    property Extras: TSids read FExtras;
    property State: TElementState read FState;
    property TextRun: string read FTextRun;
    property HasTextRun: Boolean read FHasTextRun;
    property CanEditText: Boolean read FCanEditText;
    property TextPick: TTextPick read FTextPick;
    property Computed: TJson read FComputed;
    property Pending: THtmlSettings read FPending;
    property Modified: Boolean read GetModified;
    property Slide: Integer read FSlide;
    property PaperPage: Integer read FPage;
    property Source: TCodeEditor read FSource;
    property Preview: THtmlPreview read FPreview;
    property Rail: THtmlRail read FRail;
    property Notes: THtmlNotes read FNotes;
    property Path: THtmlPath read FPath;
    property Start: THtmlStart read FStart;
    property Mode: THtmlMode read FMode write SetMode;
    property Device: THtmlDevice read FDevice write SetDevice;
    { In percent }
    property Zoom: Integer read FZoom write SetZoom;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
    { Something needs the source: fields that are being typed into are to give their text. }
    property OnFlush: TNotifyEvent read FOnFlush write FOnFlush;
    property OnSlideMenu: THtmlMenuEvent read FOnSlideMenu write FOnSlideMenu;
    { A short text for the user, such as why something was not changed }
    property OnProblem: THtmlTextEvent read FOnProblem write FOnProblem;
    { Keys in the page that the window has to do with: find, replace, present }
    property OnCommand: THtmlTextEvent read FOnCommand write FOnCommand;
    property OnLink: THtmlTextEvent read FOnLink write FOnLink;
  end;

implementation

uses
  Math, StrUtils, Vcl.Clipbrd, Office.Pasteboard, Office.Html.Slides, Office.Html.Clip,
  Office.Html.Templates, Office.Html.Inspector, Office.Html.Serve, Office.Html.Assets,
  Office.FieldUndo;

const
  PaperGap = 24;
  { The size for slides that fill the window, whatever that is }
  UsualDeckWidth = 1920;
  UsualDeckHeight = 1080;
  RailWidth = 176;
  NotesHeight = 124;
  FoldedHeight = 30;
  MaxExtras = 200;
  EditFailed = '이 부분을 바꾸지 못했습니다.';
  MadeByScript = '페이지의 스크립트가 만든 부분이라 여기서 고칠 수 없습니다.';
  NoBody = '페이지에 <body>가 없어 넣을 수 없습니다.';

var
  { What was copied last here, and the plain text that the clipboard got with it }
  OwnClip, OwnPlain: string;

function NoPick: TTextPick;
begin
  FillChar(Result, SizeOf(Result), 0);
end;

function PlainEnds(const Value: string): string;
begin
  if Pos(#13, Value) = 0 then
    Exit(Value);
  Result := StringReplace(StringReplace(Value, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
end;

function PixelText(Value: Double): string;
begin
  Str(Value:0:4, Result);
  while Result[Length(Result)] = '0' do
    SetLength(Result, Length(Result) - 1);
  if Result[Length(Result)] = '.' then
    SetLength(Result, Length(Result) - 1);
end;

{ With one space for any white space }
function Collapsed(const Value: string): string;
var
  I: Integer;
  Waits: Boolean;
begin
  Result := '';
  Waits := False;
  I := 1;
  while I <= Length(Value) do
  begin
    if (Value[I] in [' ', #9, #10, #12, #13]) or (Copy(Value, I, 2) = #$C2#$A0) then
    begin
      Waits := Result <> '';
      if Value[I] = #$C2 then
        Inc(I);
    end
    else
    begin
      if Waits then
        Result := Result + ' ';
      Waits := False;
      Result := Result + Value[I];
    end;
    Inc(I);
  end;
end;

{ What one can read in the source of an element }
function ReadableText(const Source: string; Element: THtmlElement): string;
var
  I, Close: Integer;
  Inner: string;
begin
  Inner := SpanText(Source, Element.Inner);
  Result := '';
  I := 1;
  while I <= Length(Inner) do
  begin
    if Inner[I] = '<' then
    begin
      Close := Pos('>', Inner, I);
      if Close > 0 then
      begin
        I := Close + 1;
        Continue;
      end;
    end;
    Result := Result + Inner[I];
    Inc(I);
  end;
  Result := StringReplace(Result, '&nbsp;', ' ', [rfReplaceAll]);
  Result := StringReplace(Result, '&amp;', '&', [rfReplaceAll]);
  Result := StringReplace(Result, '&lt;', '<', [rfReplaceAll]);
  Result := StringReplace(Result, '&gt;', '>', [rfReplaceAll]);
  Result := Collapsed(Result);
end;

function SortedClasses(const Value: string): string;
var
  Names: TStringList;
begin
  Names := TStringList.Create;
  try
    Names.CaseSensitive := True;
    Names.StrictDelimiter := True;
    Names.QuoteChar := #0;
    Names.Delimiter := ' ';
    Names.DelimitedText := Collapsed(Value);
    Names.Sort;
    Result := Names.DelimitedText;
  finally
    Names.Free;
  end;
end;

function HasSid(const Sids: TSids; Sid: Integer): Boolean;
var
  Each: Integer;
begin
  for Each in Sids do
    if Each = Sid then
      Exit(True);
  Result := False;
end;

procedure AddSid(var Sids: TSids; Sid: Integer);
begin
  SetLength(Sids, Length(Sids) + 1);
  Sids[High(Sids)] := Sid;
end;

function OneOp(const Op: THtmlOp): THtmlOps;
begin
  Result := nil;
  AddOp(Result, Op);
end;

function NumberIn(Value: TJson; const Name: string; Default: Double = 0): Double;
begin
  Value := Member(Value, Name);
  if IsNumber(Value) then
    Result := Value.AsNumber
  else
    Result := Default;
end;

{ A count or an index from the page, which is not to be trusted. -1 when it is none. }
function WholeIn(Value: TJson; const Name: string; Most: Integer): Integer;
var
  Number: Double;
begin
  Number := NumberIn(Value, Name, -1);
  if (Number >= 0) and (Number <= Most) and (Frac(Number) = 0) then
    Result := Trunc(Number)
  else
    Result := -1;
end;

function TrueIn(Value: TJson; const Name: string): Boolean;
begin
  Value := Member(Value, Name);
  Result := (Value <> nil) and (Value.Kind = jkBoolean) and Value.AsBoolean;
end;

{ Colors come from the page and go into its frame: nothing else passes. }
function IsPlainColor(const Value: string): Boolean;
var
  Ch: Char;
begin
  Result := (Value <> '') and (Length(Value) < 40) and ((Value[1] = '#') or
    (Copy(Value, 1, 4) = 'rgb(') or (Copy(Value, 1, 5) = 'rgba('));
  for Ch in Value do
    if not (Ch in ['#', 'a'..'z', 'A'..'Z', '0'..'9', '(', ')', ',', '.', '/', '%', ' ']) then
      Result := False;
end;

function Order(const Kind: string): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('type', Kind);
end;

{ THtmlRail }

procedure THtmlRail.Arrange;
var
  I, Count, Current: Integer;
  Y: Double;
  Part: TUiPart;
begin
  ClearParts;
  FixedHeight := 36;
  Count := FView.SlideCount;
  Current := FView.Slide;
  if Count > 0 then
  begin
    Part := AddText(12, 9, Width - 60, Format('슬라이드 %d', [Count]), 12, UiMuted, True);
    Part.Fixed := True;
    Part := AddPart(upTool, Width - 40, 5, 26, 26);
    Part.Icon := 'Plus';
    Part.Hint := '새 슬라이드';
    Part.Enabled := FView.CanEditSlide(Current);
    Part.OnClick := AddClick;
    Part.Fixed := True;
  end
  else
  begin
    Count := FView.PageCount;
    Current := FView.PaperPage;
    Part := AddText(12, 9, Width - 24, Format('인쇄 용지 %d쪽', [Count]), 12, UiMuted, True);
    Part.Fixed := True;
  end;
  Y := FixedHeight + 2;
  for I := 0 to Count - 1 do
  begin
    Part := AddPart(upCustom, 8, Y, Width - 22, 46);
    Part.Tag := I;
    Part.Checked := I = Current;
    if FView.SlideCount > 0 then
    begin
      Part.Caption := FView.SlideTitle(I);
      Part.Hint := Format('%d번 슬라이드로 이동', [I + 1]);
      Part.OnMenu := ItemMenu;
    end
    else
    begin
      Part.Caption := Format('%d쪽', [I + 1]);
      Part.Hint := Format('%d쪽으로 이동', [I + 1]);
    end;
    Part.OnClick := ItemClick;
    Part.OnDraw := DrawItem;
    Y := Y + 50;
  end;
  ContentHeight := Y + 6;
end;

procedure THtmlRail.DrawItem(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if Part.Checked then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 7, UiAccentSoft, UiAccent, 1.5)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 7, UiHover, UiBorderStrong)
  else
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 7, UiSurface, UiBorder);
  DrawLabel(ACanvas, Part.X + 9, Part.Y + 23, IntToStr(Part.Tag + 1), 11, UiMuted, True);
  DrawLabel(ACanvas, Part.X + 30, Part.Y + 23, Fit(Part.Caption, Part.Width - 38, 12), 12, UiText);
end;

procedure THtmlRail.ItemClick(Sender: TObject);
begin
  if FView.SlideCount > 0 then
    FView.ShowSlide(TUiPart(Sender).Tag)
  else
    FView.ShowPaper(TUiPart(Sender).Tag);
end;

procedure THtmlRail.ItemMenu(Sender: TObject);
var
  Part: TUiPart;
begin
  Part := TUiPart(Sender);
  if Assigned(FView.FOnSlideMenu) then
    FView.FOnSlideMenu(FView, Part.Tag, Round(Part.X + Part.Width / 3), Round(Part.Y +
      Part.Height / 2 - Scroll));
end;

procedure THtmlRail.AddClick(Sender: TObject);
begin
  FView.AddSlide(FView.Slide);
end;

{ THtmlNotes }

procedure THtmlNotes.Arrange;
var
  Part: TUiPart;
begin
  ClearParts;
  AddText(14, 8, Width - 80, Format('발표자 노트   슬라이드 %d', [FView.Slide + 1]), 12, UiMuted,
    True);
  Part := AddPart(upTool, Width - 38, 3, 24, 24);
  if FView.FNotesFolded then
  begin
    Part.Icon := 'ChevronUp';
    Part.Hint := '노트 보기';
  end
  else
  begin
    Part.Icon := 'ChevronDown';
    Part.Hint := '노트 숨기기';
  end;
  Part.OnClick := FoldClick;
  FMemo.Visible := not FView.FNotesFolded and (FSid > 0);
  FMemo.SetBounds(12, FoldedHeight, Max(10, Width - 24), Max(10, Height - FoldedHeight - 8));
  if not FView.FNotesFolded and (FSid = 0) then
    AddText(14, FoldedHeight + 6, Width - 28,
      '스크립트가 만든 슬라이드라서 노트를 편집할 수 없습니다.', 12, UiSecondary);
end;

procedure THtmlNotes.FoldClick(Sender: TObject);
begin
  FView.CommitNote;
  FView.FNotesFolded := not FView.FNotesFolded;
  FView.Place;
end;

procedure THtmlNotes.MemoExit(Sender: TObject);
begin
  FView.CommitNote;
end;

{ THtmlPath }

function NameOfElement(const Source: string; Element: THtmlElement): string;
var
  Id: UnicodeString;
  Classes_: string;
  Names: TStringArray;
  I: Integer;
begin
  Result := Element.Tag;
  Id := UTF8Decode(ElementAttr(Source, Element, 'id'));
  if Length(Id) > 48 then
    Id := Copy(Id, 1, 48) + UTF8Decode('…');
  if Id <> '' then
    Result := Result + '#' + UTF8Encode(Id);
  Classes_ := Collapsed(ElementAttr(Source, Element, 'class'));
  if Classes_ = '' then
    Exit;
  Names := Classes_.Split([' ']);
  for I := 0 to Min(1, High(Names)) do
    Result := Result + '.' + Names[I];
end;

procedure THtmlPath.Arrange;
var
  Chain: THtmlElements;
  I: Integer;
  X, Wide: Double;
  Part: TUiPart;
  Names: array of string;
  First: Integer;
begin
  ClearParts;
  if FView.Element = nil then
  begin
    if FView.State = esMade then
      AddText(12, 6, Width - 24, MadeByScript, 12, UiSecondary)
    else
      AddText(12, 6, Width - 24, '미리보기에서 요소를 클릭해 선택하고, 더블클릭해 글을 고칩니다. ' +
        'Shift를 누르고 클릭하면 여러 개를 고릅니다.', 12, UiSecondary);
    Exit;
  end;
  Chain := FView.Map.Ancestors(FView.Selected);
  SetLength(Chain, Length(Chain) + 1);
  Chain[High(Chain)] := FView.Element;
  SetLength(Names, Length(Chain));
  First := 0;
  while (First < High(Chain)) and IsStructural(Chain[First].Tag) do
    Inc(First);
  Wide := 0;
  for I := High(Chain) downto First do
  begin
    Names[I] := Fit(NameOfElement(FView.Text, Chain[I]), 220, 12);
    Wide := Wide + WidthOf(Names[I], 12) + 26;
    { The outer ones go first when there is no room. }
    if (Wide > Width - 150) and (I < High(Chain)) then
    begin
      First := I + 1;
      Break;
    end;
  end;
  X := 8;
  for I := First to High(Chain) do
  begin
    if I > First then
    begin
      AddText(X, 6, 10, '›', 12, UiTertiary);
      X := X + 11;
    end;
    Wide := WidthOf(Names[I], 12, I = High(Chain)) + 14;
    Part := AddPart(upTool, X, 2, Wide, 22, Names[I]);
    Part.Size := 12;
    Part.Tag := Chain[I].Sid;
    Part.Hint := Chain[I].Path;
    Part.Checked := I = High(Chain);
    Part.OnClick := PartClick;
    X := X + Wide + 1;
  end;
  if FView.State = esChanged then
  begin
    Part := AddText(X + 10, 6, Width - X - 20, '스크립트가 바꾼 요소', 12, UiSecondary);
    Part.Hint := '페이지의 스크립트가 이 요소를 바꾸었습니다. 여기서 고친 것을 스크립트가 덮어쓸 수 있습니다.';
  end
  else if Length(FView.Extras) > 0 then
    AddText(X + 10, 6, Width - X - 20, Format('%d개 선택', [Length(FView.SelectedSids)]), 12,
      UiSecondary);
end;

procedure THtmlPath.PartClick(Sender: TObject);
begin
  FView.Select(TUiPart(Sender).Tag, True);
end;

{ THtmlStart }

procedure THtmlStart.Arrange;
var
  I, Columns: Integer;
  X, Y, Left, Wide: Double;
  Part: TUiPart;
begin
  ClearParts;
  Columns := EnsureRange(Trunc((Width - 60) / 230), 1, 3);
  Wide := Min(270, (Width - 60 - (Columns - 1) * 14) / Columns);
  Left := Max(20, (Width - Columns * Wide - (Columns - 1) * 14) / 2);
  Y := Max(24, Height / 2 - 190);
  AddText(Left, Y, Width - Left - 60, '서식에서 시작', 18, UiText, True);
  AddText(Left, Y + 30, Width - 2 * Left, 'A4 한 쪽짜리 실무 서식입니다. 바로 고치고 인쇄할 수 있습니다.',
    13, UiSecondary);
  Y := Y + 64;
  for I := 0 to TemplateCount do
  begin
    X := Left + (I mod Columns) * (Wide + 14);
    Part := AddPart(upCustom, X, Y + (I div Columns) * 104, Wide, 92);
    Part.Tag := I;
    Part.OnDraw := DrawCard;
    if I < TemplateCount then
    begin
      Part.Caption := TemplateNames[I];
      Part.Data := TemplateHints[I];
      Part.OnClick := TemplateClick;
    end
    else
    begin
      Part.Caption := '빈 페이지';
      Part.Data := '아무것도 없는 페이지에서 시작합니다.';
      Part.OnClick := CloseClick;
    end;
  end;
  ContentHeight := Y + (TemplateCount div Columns + 1) * 104 + 10;
end;

procedure THtmlStart.DrawCard(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Rest, Line: string;
  Cut, Row: Integer;
begin
  if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 10, UiSurface, UiAccent, 1.5)
  else
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 10, UiSurface, UiBorder);
  DrawLabel(ACanvas, Part.X + 14, Part.Y + 22, Fit(Part.Caption, Part.Width - 28, 14, True), 14,
    UiText, True);
  Rest := Part.Data;
  for Row := 0 to 1 do
  begin
    Line := Rest;
    if Row = 0 then
      while WidthOf(Line, 12) > Part.Width - 28 do
      begin
        Cut := Length(Line);
        while (Cut > 1) and (Line[Cut] <> ' ') do
          Dec(Cut);
        if Cut <= 1 then
          Break;
        Line := Copy(Line, 1, Cut - 1);
      end;
    DrawLabel(ACanvas, Part.X + 14, Part.Y + 46 + Row * 18, Fit(Line, Part.Width - 28, 12), 12,
      UiSecondary);
    Rest := Trim(Copy(Rest, Length(Line) + 1, MaxInt));
    if Rest = '' then
      Exit;
  end;
end;

procedure THtmlStart.TemplateClick(Sender: TObject);
begin
  FView.ReplacePage(TemplatePage(TUiPart(Sender).Tag));
end;

procedure THtmlStart.CloseClick(Sender: TObject);
begin
  FView.FStartClosed := True;
  FView.Place;
  FView.FocusView;
end;

{ THtmlView }

type
  TStage = class(TCustomControl)
  protected
    procedure Paint; override;
    procedure Resize; override;
  public
    OnSize: TNotifyEvent;
  end;

procedure TStage.Paint;
begin
  Canvas.Brush.Color := UiCanvas;
  Canvas.FillRect(ClientRect);
end;

procedure TStage.Resize;
begin
  inherited;
  if Assigned(OnSize) then
    OnSize(Self);
end;

constructor THtmlView.Create(AOwner: TComponent);
begin
  inherited;
  FZoom := 100;
  FMode := vmPreview;
  FLanding := -1;
  FSheetColor := '#ffffff';
  Color := UiCanvas;
  Width := 800;
  Height := 600;

  FPath := THtmlPath.Create(Self);
  FPath.FView := Self;
  FPath.Background := UiSurface;
  FPath.Align := alBottom;
  FPath.Height := 26;
  FPath.Parent := Self;
  FRail := THtmlRail.Create(Self);
  FRail.FView := Self;
  FRail.Background := UiSubtle;
  FRail.Align := alLeft;
  FRail.Width := RailWidth;
  FRail.Visible := False;
  FRail.Parent := Self;
  FSource := TCodeEditor.Create(Self);
  FSource.Language := laHtml;
  FSource.RightMargin := 0;
  FSource.Align := alRight;
  FSource.Width := 380;
  FSource.Visible := False;
  FSource.Parent := Self;
  FSplitter := TSplitter.Create(Self);
  FSplitter.Align := alRight;
  FSplitter.Width := 5;
  FSplitter.MinSize := 160;
  FSplitter.Color := UiBorderStrong;
  FSplitter.Visible := False;
  FSplitter.OnMoved := SplitterMoved;
  FSplitter.Parent := Self;
  FStage := TStage.Create(Self);
  FStage.Align := alClient;
  FStage.Parent := Self;
  TStage(FStage).OnSize := StageResize;

  FNotes := THtmlNotes.Create(Self);
  FNotes.FView := Self;
  FNotes.FMemo := TMemo.Create(Self);
  FNotes.Background := UiSurface;
  FNotes.Align := alBottom;
  FNotes.Height := NotesHeight;
  FNotes.Visible := False;
  FNotes.FMemo.ParentFont := False;
  FNotes.FMemo.Font.Height := -13;
  FNotes.FMemo.ScrollBars := ssVertical;
  FNotes.FMemo.OnExit := FNotes.MemoExit;
  FNotes.FMemo.Visible := False;
  FNotes.FMemo.Parent := FNotes;
  FNotes.Parent := FStage;
  FStart := THtmlStart.Create(Self);
  FStart.FView := Self;
  FStart.Background := UiCanvas;
  FStart.Align := alClient;
  FStart.Visible := False;
  FStart.Parent := FStage;
  FPreview := THtmlPreview.Create(Self);
  FPreview.Align := alClient;
  FPreview.Parent := FStage;
  FPreview.OnMessage := PreviewMessage;
  FPreview.OnTyping := PreviewTyping;
  FPreview.OnLink := PreviewLink;

  FPushTimer := TTimer.Create(Self);
  FPushTimer.Enabled := False;
  FPushTimer.Interval := 150;
  FPushTimer.OnTimer := PushTick;
  FStyleTimer := TTimer.Create(Self);
  FStyleTimer.Enabled := False;
  FStyleTimer.Interval := 600;
  FStyleTimer.OnTimer := StyleTick;
  FSource.OnChange := SourceChange;
  FSource.OnCaretMove := SourceCaret;
end;

destructor THtmlView.Destroy;
begin
  { All of it is there, or the last of it is not. }
  if FStyleTimer <> nil then
  begin
    FSource.OnChange := nil;
    FSource.OnCaretMove := nil;
    FPreview.OnMessage := nil;
    FPreview.OnTyping := nil;
    TStage(FStage).OnSize := nil;
    FNotes.FMemo.OnExit := nil;
  end;
  FMap.Free;
  FComputed.Free;
  inherited;
end;

procedure THtmlView.Tell(Event: TNotifyEvent);
begin
  if Assigned(Event) then
    Event(Self);
end;

procedure THtmlView.Problem(const Text: string);
begin
  if Assigned(FOnProblem) then
    FOnProblem(Self, Text);
end;

procedure THtmlView.Paint;
begin
  Canvas.Brush.Color := UiCanvas;
  Canvas.FillRect(ClientRect);
end;

procedure THtmlView.Resize;
begin
  inherited;
  if (FMode = vmSplit) and (FSource <> nil) and (Width > 400) and
    (FSource.Width > Width - 200) then
    FSource.Width := Width div 2;
end;

procedure THtmlView.SplitterMoved(Sender: TObject);
begin
  StageResize(Sender);
end;

{ Document }

procedure THtmlView.NewPage;
begin
  FIsLoading := True;
  try
    FSource.Text := EmptyPage;
    FSource.Modified := False;
    FText := PlainEnds(FSource.Text);
  finally
    FIsLoading := False;
  end;
  FRaw := nil;
  FRawText := '';
  Inc(FVersion);
  FHasPushed := False;
  FPushTimer.Enabled := True;
  Place;
end;

procedure THtmlView.LoadFromFile(const AFileName: string);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(AFileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(FRaw, Stream.Size);
    if FRaw <> nil then
      Stream.ReadBuffer(FRaw[0], Length(FRaw));
  finally
    Stream.Free;
  end;
  SetSelection(0, esPlain);
  FIsLoading := True;
  try
    FSource.LoadFromFile(AFileName);
    FSource.Language := laHtml;
    FSource.Modified := False;
    FText := PlainEnds(FSource.Text);
  finally
    FIsLoading := False;
  end;
  FRawText := FText;
  FFileName := AFileName;
  FPreview.FileName := AFileName;
  Inc(FVersion);
  FPending := nil;
  FSlides := nil;
  FSlide := 0;
  FHasScroll := False;
  FHasPushed := False;
  FStartClosed := False;
  FPushTimer.Enabled := True;
  Place;
  Tell(FOnChange);
end;

procedure THtmlView.SaveToFile(const AFileName: string);
var
  Stream: TFileStream;
  Moved: string;
begin
  Flush;
  if (FFileName <> '') and not SameFileName(FFileName, AFileName) then
  begin
    Moved := TakePictures(FFileName, AFileName, FText);
    if Moved <> FText then
      UpdateSource(Moved);
  end;
  if (FRaw <> nil) and (FText = FRawText) then
  begin
    { As it was, down to the ends of the lines }
    Stream := TFileStream.Create(AFileName + '.~tmp', fmCreate);
    try
      Stream.WriteBuffer(FRaw[0], Length(FRaw));
    finally
      Stream.Free;
    end;
    if not RenameFile(AFileName + '.~tmp', AFileName) then
    begin
      SysUtils.DeleteFile(AFileName + '.~tmp');
      raise EFCreateError.CreateFmt('Cannot write %s', [AFileName]);
    end;
    FSource.Modified := False;
  end
  else
  begin
    FIsLoading := True;
    try
      FSource.SaveToFile(AFileName);
      FSource.Language := laHtml;
    finally
      FIsLoading := False;
    end;
    FRaw := nil;
  end;
  if not SameFileName(FFileName, AFileName) then
  begin
    FFileName := AFileName;
    FPreview.FileName := AFileName;
    { Names of pictures lead somewhere else now. }
    Reload;
  end;
  try
    NotePictures(AFileName, FText);
  except
    { The document is saved. The list of the pictures only helps to tidy up. }
    on E: Exception do Problem(E.Message);
  end;
  Tell(FOnChange);
end;

function THtmlView.GetModified: Boolean;
begin
  Result := FSource.Modified or (FPending <> nil) or IsTyping or
    FNotes.Memo.Visible and FNotes.Memo.Modified;
end;

function THtmlView.GetMap: THtmlMap;
var
  Old: THtmlMap;
begin
  if (FMap = nil) or (FMap.Version <> FVersion) then
  begin
    Old := FMap;
    FMap := THtmlMap.Create(FText, FVersion, Old);
    Old.Free;
  end;
  Result := FMap;
end;

function THtmlView.IsEmpty: Boolean;
begin
  Result := IsPageEmpty(FText);
end;

{ Every change of the source ends here. }
procedure THtmlView.SourceIsNew(const Before: string);
var
  Slide, At: Integer;
begin
  Inc(FVersion);
  FTextPick := NoPick;
  if not FIsFlushing and (FPending <> nil) then
  begin
    { They were meant for the page as it was, and it is loaded anew. }
    FPending := nil;
    FStyleTimer.Enabled := False;
  end;
  if (FSelected > 0) and (Map.Find(FSelected) = nil) then
    SetSelection(0, esPlain);
  FPushTimer.Enabled := False;
  FPushTimer.Enabled := True;
  if FDevice = hdPaper then
    FSetup := ReadPageSetup(FText);
  if FIsStepping and (SlideCount > 0) then
  begin
    At := ChangedAt(Before, FText);
    if At >= 0 then
    begin
      Slide := SlideAtPlace(Map, FSlides, At);
      if (Slide >= 0) and (Slide <> FSlide) then
        ShowSlide(Slide);
    end;
  end;
  Place;
  Tell(FOnChange);
end;

procedure THtmlView.SourceChange(Sender: TObject);
var
  Before: string;
begin
  if FIsUpdating or FIsLoading then
    Exit;
  Before := FText;
  FText := PlainEnds(FSource.Text);
  if FText <> Before then
    SourceIsNew(Before)
  else
    Tell(FOnChange);
end;

function THtmlView.UpdateSource(const Value: string): Boolean;
var
  Before: string;
begin
  Before := FText;
  FIsUpdating := True;
  try
    { It compares with its own ends of lines. }
    if PlainEnds(FSource.Text) <> Value then
      FSource.UpdateText(Value);
  finally
    FIsUpdating := False;
  end;
  FText := PlainEnds(FSource.Text);
  Result := FText <> Before;
  if Result then
    SourceIsNew(Before);
end;

procedure THtmlView.StepHistory(IsRedo: Boolean);
var
  Before: string;
begin
  Flush;
  Before := FText;
  FIsUpdating := True;
  try
    if IsRedo then
      FSource.Redo
    else
      FSource.Undo;
  finally
    FIsUpdating := False;
  end;
  FText := PlainEnds(FSource.Text);
  FIsStepping := True;
  try
    if FText <> Before then
      SourceIsNew(Before);
  finally
    FIsStepping := False;
  end;
end;

procedure THtmlView.Undo;
begin
  { What is typed on the page has steps of its own until the page gives it. }
  if FPreview.IsTyping and not FSource.Focused then
  begin
    FPreview.EditTyped(ceUndo);
    Exit;
  end;
  StepHistory(False);
end;

procedure THtmlView.Redo;
begin
  if FPreview.IsTyping and not FSource.Focused then
  begin
    FPreview.EditTyped(ceRedo);
    Exit;
  end;
  StepHistory(True);
end;

function THtmlView.CanUndo: Boolean;
begin
  Result := FSource.CanUndo or FPreview.IsTyping or (FPending <> nil);
end;

function THtmlView.CanRedo: Boolean;
begin
  Result := FSource.CanRedo or FPreview.IsTyping;
end;

procedure THtmlView.ReplacePage(const Html: string);
begin
  Flush;
  Select(0);
  FHasScroll := False;
  FSlide := 0;
  UpdateSource(Html);
end;

procedure THtmlView.ReplaceRange(First, Last: Integer; const Value: string);
begin
  UpdateSource(Copy(FText, 1, First) + Value + Copy(FText, Last + 1, MaxInt));
end;

procedure THtmlView.ApplyTweaks(const Tweaks: THtmlTweaks);
var
  Patch: THtmlPatch;
begin
  Flush;
  Patch := TweaksPatch(FText, Tweaks);
  ReplaceRange(Patch.First, Patch.Last, Patch.Text);
end;

{ Preview }

procedure THtmlView.PushTick(Sender: TObject);
begin
  FPushTimer.Enabled := False;
  if (FMode <> vmSource) and not FStart.Visible then
    PushNow;
end;

{ IsShown: the page shows it already, because the change was made there. Then it stays, and with
  it its scroll place. }
procedure PushPage(View: THtmlView; IsShown: Boolean);
var
  Html, Base: string;
begin
  with View do
  begin
    FPushTimer.Enabled := False;
    { The same text again after a change and its undoing may have other numbers. }
    if FHasPushed and (FPushedVersions[High(FPushedVersions)] = FVersion) then
      Exit;
    Base := '';
    if FFileName <> '' then
      Base := AssetBaseHref(ExtractFilePath(ExpandFileName(FFileName)));
    Html := PreviewDocument(InstrumentPage(FText, Map, InspectorScript(FVersion)), Base);
    if IsShown and FHasPushed then
    begin
      SetLength(FPushedVersions, Length(FPushedVersions) + 1);
      FPushedVersions[High(FPushedVersions)] := FVersion;
      FSlideVersion := FVersion;
      FPreview.KeepPage(Html);
    end
    else
    begin
      SetLength(FPushedVersions, 1);
      FPushedVersions[0] := FVersion;
      if FSlide > 0 then
        AwaitSlide(FSlide);
      FPreview.ShowPage(Html, FSlide > 0);
    end;
    FHasPushed := True;
  end;
end;

procedure THtmlView.PushNow;
begin
  PushPage(Self, False);
end;

procedure THtmlView.Reload;
begin
  FHasPushed := False;
  if (FMode <> vmSource) and not FStart.Visible then
    PushNow;
end;

function THtmlView.PageForShow: string;
var
  Base: string;
begin
  Flush;
  Base := '';
  if FFileName <> '' then
    Base := AssetBaseHref(ExtractFilePath(ExpandFileName(FFileName)));
  Result := PreviewDocument(InstrumentPage(FText, Map, InspectorScript(FVersion)), Base);
end;

procedure THtmlView.SendSid(const Kind: string; Sid: Integer);
var
  Value: TJson;
begin
  Value := Order(Kind);
  if Sid > 0 then
    Value.Put('sid', Sid * 1.0)
  else
    Value.Put('sid', TJson.CreateNull);
  FPreview.Send(Value);
end;

procedure THtmlView.SendNumber(const Kind, Name: string; Value: Double);
var
  Message_: TJson;
begin
  Message_ := Order(Kind);
  Message_.Put(Name, Value);
  FPreview.Send(Message_);
end;

procedure THtmlView.SendExtras;
var
  Value, List: TJson;
  Each: Integer;
begin
  Value := Order('gx:selectExtra');
  List := TJson.CreateArray;
  for Each in FExtras do
    List.Add(TJson.CreateNumber(Each));
  Value.Put('sids', List);
  FPreview.Send(Value);
end;

procedure THtmlView.SendMode;
var
  Value: TJson;
begin
  Value := Order('gx:setMode');
  Value.Put('mode', 'inspect');
  FPreview.Send(Value);
end;

procedure THtmlView.SendPaper;
var
  Value, Paper: TJson;
begin
  Value := Order('gx:setPaged');
  if FDevice = hdPaper then
  begin
    Paper := TJson.CreateObject;
    Paper.Put('width', FSetup.Width);
    Paper.Put('height', FSetup.Height);
    Paper.Put('marginTop', FSetup.MarginTop);
    Paper.Put('marginBottom', FSetup.MarginBottom);
    Paper.Put('gap', PaperGap * 1.0);
    Paper.Put('desk', '#e4e4e7');
    Paper.Put('ink', '#71717a');
    Value.Put('paper', Paper);
  end
  else
    Value.Put('paper', TJson.CreateNull);
  FPreview.Send(Value);
end;

procedure THtmlView.ReadyMessage;
var
  Value: TJson;
begin
  Value := Order('gx:theme');
  Value.Put('dark', False);
  FPreview.Send(Value);
  SendMode;
  Place;
  FPage := 0;
  if FDevice = hdPaper then
    SendPaper;
  if FHasScroll then
    SendNumber('gx:scrollTo', 'y', FScroll);
  if FSlide > 0 then
  begin
    AwaitSlide(FSlide);
    SendNumber('gx:goToSlide', 'index', FSlide);
  end;
  if FSelected > 0 then
  begin
    SendSid('gx:select', FSelected);
    if FExtras <> nil then
      SendExtras;
    if FTypeInto = FSelected then
      SendSid('gx:beginTextEdit', FSelected);
  end;
  FTypeInto := 0;
end;

procedure THtmlView.PreviewLink(Sender: TObject; const Url: string);
begin
  if Assigned(FOnLink) then
    FOnLink(Self, Url);
end;

procedure THtmlView.PreviewMessage(Sender: TObject; Message_: TJson);
var
  Kind, Position: string;
  Version, Sid, I: Integer;
  Styles, List: TJson;
  Settings: THtmlSettings;
  Fresh: TSids;
  Op: THtmlOp;
  Period: Double;
  IsKnown: Boolean;
begin
  Kind := TextOf(Message_.Find('type'));
  Version := WholeIn(Message_, 'version', MaxInt);
  IsKnown := False;
  for I := 0 to High(FPushedVersions) do
    if FPushedVersions[I] = Version then
      IsKnown := True;
  { The page before a reload counts its elements in another way. }
  if not IsKnown then
    Exit;
  Sid := WholeIn(Message_, 'sid', MaxInt);
  if Kind = 'gx:ready' then
    ReadyMessage
  else if Kind = 'gx:select' then
    SelectMessage(Message_.Find('element'), TrueIn(Message_, 'dynamic'))
  else if Kind = 'gx:rect' then
  begin
    if (Sid > 0) and (Sid = FSelected) then
      TakeDetails(Message_);
  end
  else if Kind = 'gx:textSelect' then
  begin
    FTextPick.Sid := Max(Sid, 0);
    FTextPick.Index := WholeIn(Message_, 'textNodeIndex', MaxInt);
    FTextPick.First := WholeIn(Message_, 'start', MaxInt);
    FTextPick.Last := WholeIn(Message_, 'end', MaxInt);
    if (FTextPick.Index < 0) or (FTextPick.First < 0) or (FTextPick.Last <= FTextPick.First) then
      FTextPick := NoPick;
  end
  else if Kind = 'gx:textEditCommit' then
    Run(OneOp(OpText(Sid, WholeIn(Message_, 'textNodeIndex', MaxInt),
      TextOf(Message_.Find('newText')))), foSame, True)
  else if Kind = 'gx:htmlEditCommit' then
    Run(OneOp(OpInner(Sid, TextOf(Message_.Find('html')))))
  else if Kind = 'gx:scroll' then
  begin
    if not IsNumber(Message_.Find('y')) then
      Exit;
    FScroll := NumberIn(Message_, 'y');
    FHasScroll := True;
    if FDevice = hdPaper then
    begin
      Period := SheetPeriod(FSetup, PaperGap);
      I := PageAtScroll(FScroll, FPreview.ClientHeight / (FZoom / 100), Period, FPages);
      if I <> FPage then
      begin
        FPage := I;
        FRail.Renew;
        Tell(FOnSelect);
      end;
    end;
  end
  else if Kind = 'gx:multiSelect' then
  begin
    Fresh := nil;
    List := Message_.Find('sids');
    if IsList(List) then
      for I := 0 to Min(List.Count, MaxExtras) - 1 do
        if IsNumber(List[I]) and (Frac(List[I].AsNumber) = 0) and
          (Abs(List[I].AsNumber) < MaxInt) then
        begin
          Sid := Trunc(List[I].AsNumber);
          if (Map.Find(Sid) <> nil) and not IsStructural(Map.Find(Sid).Tag) and
            not HasSid(Fresh, Sid) then
            AddSid(Fresh, Sid);
        end;
    { What waits was made for the selection as it was. }
    Flush;
    FExtras := Fresh;
    FPath.Renew;
    Tell(FOnSelect);
  end
  else if Kind = 'gx:paged' then
  begin
    I := WholeIn(Message_, 'pages', 100000);
    if (I < 1) or not IsPlainColor(TextOf(Message_.Find('sheet'))) then
      Exit;
    FPages := I;
    FSheetColor := TextOf(Message_.Find('sheet'));
    Place;
    Tell(FOnSelect);
  end
  else if Kind = 'gx:slides' then
    SlidesMessage(Message_, Version)
  else if Kind = 'gx:landed' then
  begin
    I := WholeIn(Message_, 'index', 500);
    if (I < 0) or not IsLanding or (FLanding <> I) then
      Exit;
    FLanding := -1;
    I := Min(I, Max(SlideCount - 1, 0));
    if I = FSlide then
      Exit;
    Flush;
    FSlide := I;
    DropOffSlide(I);
    Place;
    Tell(FOnSelect);
  end
  else if Kind = 'gx:zoom' then
  begin
    { Several small turns of a wheel, or one of a mouse }
    I := Round(EnsureRange(NumberIn(Message_, 'delta'), -200, 200));
    if NumberIn(Message_, 'deltaMode') > 0 then
      I := I * 40;
    if (I > 0) <> (FWheel > 0) then
      FWheel := 0;
    Inc(FWheel, I);
    if Abs(FWheel) >= 24 then
    begin
      Zoom := FZoom - 10 * Sign(FWheel);
      FWheel := 0;
    end;
  end
  else if Kind = 'gx:keyCommand' then
    KeyMessage(TextOf(Message_.Find('command')))
  else if Kind = 'gx:navigateBlocked' then
    PreviewLink(Self, TextOf(Message_.Find('href')))
  else if Kind = 'gx:resize' then
  begin
    Styles := Message_.Find('styles');
    if (Sid <= 0) or (Sid <> FSelected) or not IsRecord(Styles) then
      Exit;
    Settings := nil;
    for I := 0 to Min(Styles.Count, 40) - 1 do
      if IsText(Styles[I]) then
        AddSetting(Settings, Styles.Keys[I], Styles[I].AsString)
      else if Styles[I].Kind = jkNull then
        AddNoSetting(Settings, Styles.Keys[I]);
    SetStyles(Settings);
  end
  else if Kind = 'gx:moveTo' then
  begin
    if (Sid <= 0) or (Sid <> FSelected) then
      Exit;
    Position := TextOf(Message_.Find('position'));
    I := AnsiIndexStr(Position, ['before', 'after', 'prepend', 'append']);
    if I < 0 then
      Exit;
    Op := OpMove(Sid, THtmlPosition(I), WholeIn(Message_, 'ref_sid', MaxInt));
    Run(OneOp(Op));
  end;
end;

procedure THtmlView.SelectMessage(Element: TJson; IsDynamic: Boolean);
var
  Found: THtmlElement;
  Sid: Integer;
  Here, There: string;
  State: TElementState;
  Same: Boolean;
begin
  Sid := WholeIn(Element, 'sid', MaxInt);
  if not IsRecord(Element) then
  begin
    SetSelection(0, esPlain);
    Exit;
  end;
  if IsDynamic or (Sid <= 0) then
  begin
    SetSelection(0, esMade);
    Problem(MadeByScript);
    Exit;
  end;
  Found := Map.Find(Sid);
  if Found = nil then
  begin
    SetSelection(0, esPlain);
    Exit;
  end;
  Here := ReadableText(FText, Found);
  There := TextOf(Element.Find('text'));
  { The page gives only the beginning of a long text. }
  if Length(UTF8Decode(Here)) > 400 then
  begin
    There := UTF8Encode(Copy(UTF8Decode(There), 1, 380));
    Same := Copy(Here, 1, Length(There)) = There;
  end
  else
    Same := Here = There;
  State := esPlain;
  if not Same or (Round(NumberIn(Element, 'childElementCount')) <> Length(Map.Children(Sid))) or
    (SortedClasses(ElementAttr(FText, Found, 'class')) <>
    SortedClasses(TextOf(Element.Find('className')))) then
    State := esChanged;
  SetSelection(Sid, State);
  Reveal(Found.Range.First);
  TakeDetails(Element);
end;

procedure THtmlView.SlidesMessage(Value: TJson; Version: Integer);
var
  Count, Current, I, Sid: Integer;
  List, Size: TJson;
  Fresh: TSids;
  Wide, High_: Integer;
  IsOther: Boolean;
begin
  Count := WholeIn(Value, 'count', 500);
  Current := WholeIn(Value, 'current', 500);
  Wide := WholeIn(Value, 'width', 20000);
  High_ := WholeIn(Value, 'height', 20000);
  if (Count < 0) or (Current < 0) or (Wide < 1) or (High_ < 1) then
    Exit;
  Current := Min(Current, Max(Count - 1, 0));
  { On the way to a slide the page may still tell of the one before. }
  if IsLanding and (Current <> FLanding) then
    Exit;
  Fresh := nil;
  if Count >= 2 then
  begin
    SetLength(Fresh, Count);
    List := Value.Find('sids');
    if IsList(List) and (List.Count = Count) then
      for I := 0 to Count - 1 do
        if IsNumber(List[I]) and (List[I].AsNumber > 0) and (List[I].AsNumber < MaxInt) then
        begin
          Sid := Trunc(List[I].AsNumber);
          if Map.Find(Sid) <> nil then
            Fresh[I] := Sid;
        end;
  end;
  IsOther := Current <> FSlide;
  if IsOther and (Fresh <> nil) then
    Flush;
  FSlides := Fresh;
  FSlide := Current;
  { A page that took a change itself still gives its first number. }
  FSlideVersion := FPushedVersions[High(FPushedVersions)];
  FFrameWidth := Wide;
  FFrameHeight := High_;
  Size := Value.Find('canvas');
  if (Fresh = nil) or (FDevice <> hdDesktop) or (Size = nil) or (Size.Kind = jkNull) then
  begin
    FDeckWidth := 0;
    FDeckHeight := 0;
  end
  else if TextOf(Size) = 'viewport' then
  begin
    if FDeckWidth = 0 then
    begin
      FDeckWidth := UsualDeckWidth;
      FDeckHeight := UsualDeckHeight;
    end;
  end
  else if (WholeIn(Size, 'width', 8000) >= 100) and (WholeIn(Size, 'height', 8000) >= 100) then
  begin
    FDeckWidth := WholeIn(Size, 'width', 8000);
    FDeckHeight := WholeIn(Size, 'height', 8000);
  end;
  if IsOther and (Fresh <> nil) then
    DropOffSlide(Current);
  Place;
  Tell(FOnSelect);
end;

procedure THtmlView.KeyMessage(const Command: string);
var
  Children, Around: THtmlElements;
  I: Integer;
  Found: THtmlElement;
begin
  if Command = 'undo' then
    Undo
  else if Command = 'redo' then
    Redo
  else if Command = 'zoomIn' then
    Zoom := FZoom + 10
  else if Command = 'zoomOut' then
    Zoom := FZoom - 10
  else if Command = 'zoomReset' then
    Zoom := 100
  else if Command = 'slidePrev' then
    ShowSlide(FSlide - 1)
  else if Command = 'slideNext' then
    ShowSlide(FSlide + 1)
  else if Command = 'slideFirst' then
    ShowSlide(0)
  else if Command = 'slideLast' then
    ShowSlide(SlideCount - 1)
  else if Command = 'copy' then
    CopySelected
  else if Command = 'cut' then
    CutSelected
  else if Command = 'paste' then
    Paste
  else if Command = 'duplicate' then
    DuplicateSelected
  else if (Command = 'present') or (Command = 'presentHere') or (Command = 'find') or
    (Command = 'replace') then
  begin
    if Assigned(FOnCommand) then
      FOnCommand(Self, Command);
  end
  else if Element = nil then
    Exit
  else if Command = 'moveUp' then
    MoveSelected(False)
  else if Command = 'moveDown' then
    MoveSelected(True)
  else if Command = 'delete' then
    RemoveSelected
  else if Command = 'escape' then
    Select(0)
  else if Command = 'bold' then
    WrapText('strong')
  else if Command = 'italic' then
    WrapText('em')
  else if Command = 'parent' then
  begin
    Found := Map.Find(Element.ParentSid);
    if (Found <> nil) and (Found.Tag <> 'body') and (Found.Tag <> 'html') then
      Select(Found.Sid, True);
  end
  else if Command = 'child' then
  begin
    Children := Map.Children(FSelected);
    if Children <> nil then
      Select(Children[0].Sid, True);
  end
  else if (Command = 'next') or (Command = 'prev') then
  begin
    if Element.ParentSid = 0 then
      Exit;
    Around := Map.Children(Element.ParentSid);
    for I := 0 to High(Around) do
      if Around[I].Sid = FSelected then
      begin
        if (Command = 'next') and (I < High(Around)) then
          Select(Around[I + 1].Sid, True)
        else if (Command = 'prev') and (I > 0) then
          Select(Around[I - 1].Sid, True);
        Break;
      end;
  end;
end;

{ Layout }

procedure THtmlView.StageResize(Sender: TObject);
begin
  if FPreview <> nil then
    Place;
end;

{ Shows what belongs to the state, and lays the page out on its stage }
procedure THtmlView.Place;
var
  Value: TPreviewStage;
  Starts, Rails: Boolean;
begin
  if (csDestroying in ComponentState) or (FPreview = nil) then
    Exit;
  Starts := not FStartClosed and (FMode <> vmSource) and IsEmpty;
  if Starts <> FStart.Visible then
  begin
    FPreview.Visible := not Starts;
    FStart.Visible := Starts;
    if not Starts then
      FPushTimer.Enabled := True;
  end;
  Rails := ((SlideCount > 0) or (FDevice = hdPaper) and (FPages > 0)) and (FMode <> vmSource) and
    not Starts;
  if FRail.Visible <> Rails then
    FRail.Visible := Rails;
  FNotes.Visible := (SlideCount > 0) and (FMode <> vmSource) and not Starts;
  if FNotesFolded then
    FNotes.Height := FoldedHeight
  else
    FNotes.Height := NotesHeight;
  if FNotes.Visible then
    ShowNote;
  if Rails then
    FRail.Renew;
  FPath.Renew;
  if FStart.Visible then
    Exit;
  Value := PlainStage(FZoom / 100);
  case FDevice of
    hdTablet: Value.Width := 768;
    hdPhone: Value.Width := 390;
    hdPaper:
      begin
        Value.IsPaper := True;
        Value.Width := FSetup.Width;
        Value.LeftMargin := FSetup.MarginLeft;
        Value.RightMargin := FSetup.MarginRight;
        Value.SheetHeight := FSetup.MarginTop + FSetup.Height + FSetup.MarginBottom;
        Value.Gap := PaperGap;
        Value.Sheet := FSheetColor;
        Value.Pages := Max(1, FPages);
      end;
  else
    if FDeckWidth > 0 then
    begin
      Value.Width := FDeckWidth;
      Value.Height := FDeckHeight;
      Value.Scale := DeckScale(FPreview.ClientWidth, FPreview.ClientHeight, FDeckWidth,
        FDeckHeight, FZoom);
    end;
  end;
  FPreview.Stage(Value);
  { Frames and handles keep their size on the screen. }
  SendNumber('gx:chromeScale', 'scale', Value.Scale);
end;

procedure THtmlView.SetMode(Value: THtmlMode);
begin
  if Value = FMode then
    Exit;
  Flush;
  FMode := Value;
  FSplitter.Visible := False;
  FSource.Visible := False;
  FStage.Visible := Value <> vmSource;
  if Value = vmSource then
  begin
    FStage.Align := alNone;
    FSource.Align := alClient;
    FSource.Visible := True;
  end
  else
  begin
    FSource.Align := alRight;
    if Value = vmSplit then
    begin
      FSource.Width := Max(200, Width div 2);
      FSource.Visible := True;
      FSplitter.Visible := True;
      { Left of the source }
      FSplitter.Left := FSource.Left - FSplitter.Width;
    end;
    FStage.Align := alClient;
  end;
  Place;
  if Value <> vmSource then
    PushTick(nil);
  if (Value <> vmPreview) and (Element <> nil) then
    Reveal(Element.Range.First);
  Tell(FOnSelect);
end;

procedure THtmlView.SetDevice(Value: THtmlDevice);
begin
  if Value = FDevice then
    Exit;
  FDevice := Value;
  FPages := 0;
  FPage := 0;
  if Value = hdPaper then
    FSetup := ReadPageSetup(FText);
  if Value <> hdDesktop then
  begin
    FDeckWidth := 0;
    FDeckHeight := 0;
  end;
  SendPaper;
  Place;
  { The page tells the size of its slides when it is loaded. }
  if (Value = hdDesktop) and (SlideCount > 0) then
    Reload;
  Tell(FOnSelect);
end;

procedure THtmlView.SetZoom(Value: Integer);
begin
  Value := EnsureRange(Value, MinHtmlZoom, MaxHtmlZoom);
  if Value = FZoom then
    Exit;
  FZoom := Value;
  Place;
  Tell(FOnZoom);
end;

procedure THtmlView.FocusView;
begin
  if (FMode <> vmPreview) and FSource.CanFocus then
    FSource.SetFocus
  else if FPreview.Visible then
  begin
    if FPreview.CanFocus then
      FPreview.SetFocus;
    FPreview.FocusPage;
  end;
end;

{ Selection }

function THtmlView.GetElement: THtmlElement;
begin
  Result := nil;
  if FSelected > 0 then
    Result := Map.Find(FSelected);
end;

procedure THtmlView.DropDetails;
begin
  FreeAndNil(FComputed);
  FTextRun := '';
  FHasTextRun := False;
  FTextIndex := -1;
  FCanEditText := False;
end;

procedure THtmlView.TakeDetails(Value: TJson);
var
  Computed_, Run_: TJson;
  IsNew: Boolean;
begin
  IsNew := False;
  Computed_ := Value.Find('computed');
  if IsRecord(Computed_) and not ((FComputed <> nil) and SameJson(Computed_, FComputed)) then
  begin
    FComputed.Free;
    FComputed := Computed_.Clone;
    IsNew := True;
  end;
  Run_ := Value.Find('textRun');
  if Run_ <> nil then
  begin
    IsNew := IsNew or (FHasTextRun <> IsText(Run_)) or (FTextRun <> TextOf(Run_)) or
      (FCanEditText <> TrueIn(Value, 'inlineEditable'));
    FHasTextRun := IsText(Run_);
    FTextRun := TextOf(Run_);
    FTextIndex := WholeIn(Value, 'textRunIndex', MaxInt);
    FCanEditText := TrueIn(Value, 'inlineEditable');
  end;
  if IsNew then
    Tell(FOnSelect);
end;

procedure THtmlView.SetSelection(Sid: Integer; State: TElementState);
begin
  if (Sid <> FSelected) or (FExtras <> nil) then
    Flush;
  FExtras := nil;
  FSelected := Sid;
  FState := State;
  FTextPick := NoPick;
  DropDetails;
  FPath.Renew;
  Tell(FOnSelect);
end;

procedure THtmlView.Select(Sid: Integer; Reveals: Boolean);
var
  Found: THtmlElement;
begin
  Flush;
  Found := Map.Find(Sid);
  if Found = nil then
    Sid := 0;
  SetSelection(Sid, esPlain);
  SendSid('gx:select', Sid);
  if Reveals and (Found <> nil) then
    Reveal(Found.Range.First);
end;

function THtmlView.SelectedSids: TSids;
var
  Each: Integer;
begin
  Result := nil;
  if Element = nil then
    Exit;
  AddSid(Result, FSelected);
  for Each in FExtras do
    if (Each <> FSelected) and (Map.Find(Each) <> nil) then
      AddSid(Result, Each);
end;

{ Shows a place in the source, unless the user is there }
procedure THtmlView.Reveal(First: Integer);
begin
  if not FSource.Focused then
    PutCaret(First);
end;

procedure THtmlView.PutCaret(First: Integer);
var
  I, Line, Start: Integer;
begin
  Line := 0;
  Start := 1;
  for I := 1 to Min(First, Length(FText)) do
    if FText[I] = #10 then
    begin
      Inc(Line);
      Start := I + 1;
    end;
  FIsRevealing := True;
  try
    FSource.GotoPosition(Line + 1, Length(UTF8Decode(Copy(FText, Start, First - Start + 1))) + 1);
  finally
    FIsRevealing := False;
  end;
end;

{ Bytes before a place of the source editor }
function THtmlView.PlaceOf(Line, Column: Integer): Integer;
var
  Start, Finish: Integer;
begin
  Start := 1;
  while Line > 0 do
  begin
    Finish := Pos(#10, FText, Start);
    if Finish = 0 then
      Break;
    Start := Finish + 1;
    Dec(Line);
  end;
  Finish := Pos(#10, FText, Start);
  if Finish = 0 then
    Finish := Length(FText) + 1;
  Result := Start - 1 +
    Length(UTF8Encode(Copy(UTF8Decode(Copy(FText, Start, Finish - Start)), 1, Column)));
end;

procedure THtmlView.SourceCaret(Sender: TObject);
var
  At, Sid: Integer;
  Found: THtmlElement;
begin
  if FIsRevealing or FIsUpdating or FIsLoading or not FSource.Focused then
    Exit;
  { While typing, the caret moves before the change is told. }
  if PlainEnds(FSource.Text) <> FText then
    Exit;
  At := PlaceOf(FSource.Caret.Line, FSource.Caret.Col);
  Found := Map.Covering(At, Min(At + 1, Length(FText)));
  Sid := 0;
  if (Found <> nil) and not IsStructural(Found.Tag) then
    Sid := Found.Sid;
  if Sid <> FSelected then
    Select(Sid)
  else
    Tell(FOnSelect);
end;

function THtmlView.StyleOf(const Name: string): string;
var
  I: Integer;
begin
  Result := TextOf(Member(FComputed, Name));
  { What was set a moment ago. The names of the page have no hyphens. }
  for I := 0 to High(FPending) do
    if SameText(StringReplace(FPending[I].Name, '-', '', [rfReplaceAll]), Name) then
      if FPending[I].HasValue then
      begin
        Result := FPending[I].Value;
        if (Length(Result) > 2) and (Result[1] in ['0'..'9', '.', '-']) and
          (Copy(Result, Length(Result) - 1, 2) = 'px') then
          SetLength(Result, Length(Result) - 2);
      end
      else if (Name = 'transform') or (Name = 'marginLeft') or (Name = 'marginRight') then
        Result := '';
end;

function THtmlView.PictureOf(const Name: string): string;
var
  Value: TJson;
begin
  Value := Member(Member(FComputed, 'image'), Name);
  if IsNumber(Value) then
    Result := IntToStr(Round(Value.AsNumber))
  else
    Result := TextOf(Value);
end;

function THtmlView.AttributeOf(const Name: string): string;
begin
  Result := '';
  if Element <> nil then
    Result := ElementAttr(FText, Element, Name);
end;

{ Changes }

function THtmlView.IsTyping: Boolean;
begin
  Result := FPreview.IsTyping;
end;

procedure THtmlView.PreviewTyping(Sender: TObject);
begin
  Tell(FOnChange);
end;

{ The page gives the text that is being typed. The answer comes as a message. }
procedure THtmlView.EndTyping;
var
  Deadline: QWord;
begin
  if not IsTyping then
    Exit;
  SendMode;
  Deadline := GetTickCount64 + 1000;
  while IsTyping and (GetTickCount64 < Deadline) and FPreview.Step do
    ;
end;

{ After a change the page counts its slides again, and an order for one of them waits for that. }
procedure THtmlView.SettleSlides;
var
  Deadline: QWord;
begin
  Flush;
  if FSlides = nil then
    Exit;
  Deadline := GetTickCount64 + 2000;
  if FSlideVersion <> FVersion then
    PushNow;
  while (FSlideVersion <> FVersion) and (GetTickCount64 < Deadline) and FPreview.Step do
    ;
end;

procedure THtmlView.Flush;
var
  Ops: THtmlOps;
  Sid: Integer;
  Settings: THtmlSettings;
begin
  if FIsFlushing then
    Exit;
  FIsFlushing := True;
  try
    EndTyping;
    Tell(FOnFlush);
    FStyleTimer.Enabled := False;
    if FPending <> nil then
    begin
      Settings := FPending;
      FPending := nil;
      Ops := nil;
      for Sid in SelectedSids do
        AddOp(Ops, OpStyle(Sid, Settings));
      if Ops <> nil then
        Run(Ops, foSame, True);
    end;
    CommitNote;
  finally
    FIsFlushing := False;
  end;
end;

procedure THtmlView.StyleTick(Sender: TObject);
begin
  Flush;
end;

function THtmlView.Run(const Ops: THtmlOps; Follow: THtmlFollow; IsShown: Boolean): Boolean;
var
  Patches: THtmlPatches;
  Found: THtmlElement;
  I, First, Last, Shift, Before: Integer;
  Moves: Boolean;
  Wrong: THtmlProblem;

  procedure SelectFound(IsNew: Boolean);
  var
    Sid: Integer;
  begin
    Sid := 0;
    if Last >= First then
    begin
      Found := Map.Covering(First, Last);
      if (Found <> nil) and not IsStructural(Found.Tag) then
        Sid := Found.Sid;
    end;
    if IsNew then
      FInserted := Sid;
    Select(Sid, True);
  end;

begin
  Result := False;
  if Ops = nil then
    Exit;
  { Before, so that what waits still finds its element }
  Flush;
  Before := FSelected;
  Wrong := CompileOps(FText, Map, Ops, Patches);
  if Wrong = hbNoChange then
    Exit;
  if Wrong <> hbNone then
  begin
    Problem(EditFailed);
    Exit;
  end;
  Patches := SortPatches(Patches);
  { The largest new part, where it lies afterwards }
  First := 0;
  Last := -1;
  Shift := 0;
  for I := 0 to High(Patches) do
  begin
    if Length(Patches[I].Text) > Last - First then
    begin
      First := Patches[I].First + Shift;
      Last := First + Length(Patches[I].Text);
    end;
    Inc(Shift, Length(Patches[I].Text) - (Patches[I].Last - Patches[I].First));
  end;
  UpdateSource(ApplyPatches(FText, Patches));
  Result := True;
  if IsShown then
    PushPage(Self, True);
  { A part that moved brings the space around it along. }
  while (First < Last) and (FText[First + 1] in [' ', #9, #10]) do
    Inc(First);
  while (Last > First) and (FText[Last] in [' ', #9, #10]) do
    Dec(Last);
  Moves := False;
  for I := 0 to High(Ops) do
    if Ops[I].Kind in [hoMove, hoSetTag, hoReplaceElement] then
      Moves := True;
  case Follow of
    foNothing: Select(0);
    foNew: SelectFound(True);
    foSame:
      if (Before > 0) and (Moves or (Map.Find(Before) = nil)) then
        SelectFound(False);
  end;
end;

procedure THtmlView.SetStyles(const Settings: THtmlSettings);
var
  Sid, I, J: Integer;
  Value, Styles: TJson;
begin
  if (Element = nil) or (Settings = nil) then
    Exit;
  for Sid in SelectedSids do
  begin
    Value := Order('gx:previewStyle');
    Value.Put('sid', Sid * 1.0);
    Styles := TJson.CreateObject;
    for I := 0 to High(Settings) do
      if Settings[I].HasValue then
        Styles.Put(Settings[I].Name, Settings[I].Value)
      else
        Styles.Put(Settings[I].Name, TJson.CreateNull);
    Value.Put('styles', Styles);
    FPreview.Send(Value);
  end;
  for I := 0 to High(Settings) do
  begin
    J := 0;
    while (J < Length(FPending)) and (FPending[J].Name <> Settings[I].Name) do
      Inc(J);
    if J = Length(FPending) then
      SetLength(FPending, J + 1);
    FPending[J] := Settings[I];
  end;
  FStyleTimer.Enabled := False;
  FStyleTimer.Enabled := True;
  Tell(FOnSelect);
end;

procedure THtmlView.SetStyleValue(const Name, Value: string);
var
  Settings: THtmlSettings;
begin
  Settings := nil;
  if Value = '' then
    AddNoSetting(Settings, Name)
  else
    AddSetting(Settings, Name, Value);
  SetStyles(Settings);
end;

procedure THtmlView.RevertStyles;
begin
  FStyleTimer.Enabled := False;
  if FPending = nil then
    Exit;
  FPending := nil;
  Reload;
  Tell(FOnSelect);
end;

procedure THtmlView.SetAttribute(const Name, Value: string);
begin
  if Element <> nil then
    Run(OneOp(OpAttr(FSelected, Name, Value)));
end;

procedure THtmlView.SetElementText(const Value: string);
begin
  if (Element <> nil) and FHasTextRun and (FTextIndex >= 0) then
    Run(OneOp(OpText(FSelected, FTextIndex, Value)));
end;

procedure THtmlView.WrapText(const Tag: string);
var
  Pick: TTextPick;
  IsOn: Boolean;
begin
  Pick := FTextPick;
  if Pick.Sid > 0 then
  begin
    Run(OneOp(OpWrap(Pick.Sid, Pick.Index, Pick.First, Pick.Last, Tag)));
    FTextPick := NoPick;
    Exit;
  end;
  if (Element = nil) or (Element.Tag = 'img') then
    Exit;
  if Tag = 'strong' then
  begin
    IsOn := StrToIntDef(StyleOf('fontWeight'), 400) >= 600;
    SetStyleValue('font-weight', IfThen(IsOn, '400', '700'));
  end
  else
  begin
    IsOn := StyleOf('fontStyle') = 'italic';
    SetStyleValue('font-style', IfThen(IsOn, 'normal', 'italic'));
  end;
end;

function THtmlView.ShownSlideSid: Integer;
begin
  Result := 0;
  if FSlide <= High(FSlides) then
    Result := FSlides[FSlide];
end;

procedure THtmlView.InsertNew(Kind: THtmlInsert; const Image: string; Rows, Columns: Integer);
var
  Op: THtmlOp;
  Tall: Double;
  Heading, Body: Integer;
begin
  Flush;
  Heading := 0;
  Body := 0;
  { Text on a slide goes by the size of the slide. }
  if (SlideCount > 0) and (FDevice <> hdPaper) then
  begin
    Tall := FFrameHeight;
    if FDeckHeight > 0 then
      Tall := FDeckHeight;
    Heading := Round(0.055 * Tall);
    Body := Round(0.03 * Tall);
  end;
  FStartClosed := True;
  if not InsertOp(Map, FSelected, InsertHtml(Kind, Image, Rows, Columns, Heading, Body),
    ShownSlideSid, Op) then
  begin
    Problem(NoBody);
    Exit;
  end;
  FInserted := 0;
  if Run(OneOp(Op), foNew) and (Kind in [niHeading, niParagraph, niList, niButton]) then
    FTypeInto := FInserted;
end;

procedure THtmlView.RemoveSelected;
var
  Ops: THtmlOps;
  Sid: Integer;
begin
  Ops := nil;
  for Sid in SelectedSids do
    { What is in another one goes with it. }
    AddOp(Ops, OpRemoveElement(Sid));
  Run(Ops, foNothing);
end;

procedure THtmlView.DuplicateSelected;
var
  Ops: THtmlOps;
  Each, Other, I, Start: Integer;
  Picked, Fresh: TSids;
  Ranges: array of THtmlSpan;
begin
  Flush;
  Picked := SelectedSids;
  if Picked = nil then
    Exit;
  Ops := nil;
  SetLength(Ranges, Length(Picked));
  for Each := 0 to High(Picked) do
  begin
    Ranges[Each] := Map.Find(Picked[Each]).Range;
    AddOp(Ops, OpInsertHtml(Picked[Each], hpAfter, #10 + SpanText(FText, Ranges[Each])));
  end;
  if not Run(Ops) or (Length(Picked) = 1) then
    Exit;
  { The copies push the others back: finds them where they are now. }
  Fresh := nil;
  for Each := 0 to High(Picked) do
  begin
    Start := Ranges[Each].First;
    for Other := 0 to High(Picked) do
      if Ranges[Other].Last <= Ranges[Each].First then
        Inc(Start, Ranges[Other].Last - Ranges[Other].First + 1);
    for I := 0 to Map.Count - 1 do
      if Map[I].StartTag.First = Start then
      begin
        AddSid(Fresh, Map[I].Sid);
        Break;
      end;
  end;
  if Fresh = nil then
    Exit;
  Select(Fresh[0]);
  FExtras := Copy(Fresh, 1, MaxInt);
  SendExtras;
  FPath.Renew;
  Tell(FOnSelect);
end;

function THtmlView.CanMove(IsDown: Boolean): Boolean;
var
  Op: THtmlOp;
begin
  Result := (Element <> nil) and (FExtras = nil) and MoveOp(Map, FSelected, IsDown, Op);
end;

procedure THtmlView.MoveSelected(IsDown: Boolean);
var
  Op: THtmlOp;
begin
  Flush;
  if (Element <> nil) and (FExtras = nil) and MoveOp(Map, FSelected, IsDown, Op) then
    Run(OneOp(Op));
end;

procedure THtmlView.EditText;
begin
  Flush;
  if FCanEditText then
  begin
    FPreview.FocusPage;
    SendSid('gx:beginTextEdit', FSelected);
  end;
end;

procedure THtmlView.CopySelected;
var
  Html, Plain: string;
begin
  Flush;
  if not CopyElements(FText, Map, SelectedSids, Html, Plain) then
    Exit;
  OwnClip := Html;
  OwnPlain := Plain;
  SetClipboardHtml(Html, Plain);
end;

procedure THtmlView.CutSelected;
begin
  if Element = nil then
    Exit;
  CopySelected;
  RemoveSelected;
end;

procedure THtmlView.Paste(PlainOnly: Boolean);
var
  Html, Plain, Fresh: string;
  Op: THtmlOp;
  Data: TBytes;
begin
  Flush;
  Plain := PlainEnds(Clipboard.AsText);
  Html := ClipboardHtml;
  if PlainOnly then
    Fresh := TextToParagraphs(Plain)
  else if (OwnClip <> '') and (Plain = PlainEnds(OwnPlain)) and ((Html = '') or (Html = OwnClip))
  then
    Fresh := OwnHtml(FText, OwnClip)
  else
    Fresh := ForeignHtml(PlainEnds(Html), Plain);
  if (Fresh = '') and not PlainOnly and HasClipboardPicture then
  begin
    if FFileName = '' then
    begin
      Problem('그림을 넣으려면 먼저 파일을 저장하세요.');
      Exit;
    end;
    Data := ClipboardPicture;
    if Data <> nil then
      InsertNew(niImage, AddPicture(FFileName, 'image.png', Data));
    Exit;
  end;
  if Fresh = '' then
    Exit;
  FStartClosed := True;
  if PasteOp(Map, FSelected, Fresh, ShownSlideSid, Op) then
    Run(OneOp(Op), foNew)
  else
    Problem(NoBody);
end;

{ Slides }

function THtmlView.SlideCount: Integer;
begin
  Result := Length(FSlides);
end;

function THtmlView.PageCount: Integer;
begin
  Result := 0;
  if FDevice = hdPaper then
    Result := FPages;
end;

function THtmlView.SlideTitle(Index: Integer): string;
var
  Slide_, Each: THtmlElement;
  I: Integer;
begin
  Result := '';
  Slide_ := Map.Find(FSlides[Index]);
  if Slide_ = nil then
    Exit(Format('슬라이드 %d', [Index + 1]));
  for I := 0 to Map.Count - 1 do
  begin
    Each := Map[I];
    if (Each.Range.First > Slide_.Range.First) and (Each.Range.Last <= Slide_.Range.Last) and
      (Length(Each.Tag) = 2) and (Each.Tag[1] = 'h') and (Each.Tag[2] in ['1'..'6']) then
    begin
      Result := ReadableText(FText, Each);
      if Result <> '' then
        Break;
    end;
  end;
  if Result = '' then
    Result := ReadableText(FText, Slide_);
  if Length(Result) > 120 then
    Result := UTF8Encode(Copy(UTF8Decode(Result), 1, 40));
  if Result = '' then
    Result := Format('슬라이드 %d', [Index + 1]);
end;

function THtmlView.IsLanding: Boolean;
begin
  if (FLanding >= 0) and (GetTickCount64 > FLandingEnd) then
    FLanding := -1;
  Result := FLanding >= 0;
end;

procedure THtmlView.AwaitSlide(Index: Integer);
begin
  FLanding := Index;
  { As long as the page before stays in sight }
  FLandingEnd := GetTickCount64 + 1500;
end;

{ Nothing stays selected on a slide that is not shown. }
procedure THtmlView.DropOffSlide(Index: Integer);
var
  Kept: TSids;
  Each: Integer;

  function IsHidden(Sid: Integer): Boolean;
  var
    At: Integer;
  begin
    At := SlideOfElement(Map, FSlides, Sid);
    Result := (At >= 0) and (At <> Index);
  end;

begin
  if (SlideCount = 0) or (FSelected = 0) then
    Exit;
  if IsHidden(FSelected) then
  begin
    Select(0);
    Exit;
  end;
  Kept := nil;
  for Each in FExtras do
    if not IsHidden(Each) then
      AddSid(Kept, Each);
  if Length(Kept) <> Length(FExtras) then
  begin
    FExtras := Kept;
    SendExtras;
  end;
end;

procedure THtmlView.ShowSlide(Index: Integer);
begin
  if SlideCount < 2 then
    Exit;
  Index := EnsureRange(Index, 0, SlideCount - 1);
  if not FIsStepping then
    Flush;
  DropOffSlide(Index);
  FSlide := Index;
  AwaitSlide(Index);
  SendNumber('gx:goToSlide', 'index', Index);
  FRail.Renew;
  ShowNote;
  Tell(FOnSelect);
end;

procedure THtmlView.ShowPaper(Index: Integer);
begin
  if FDevice = hdPaper then
    SendNumber('gx:scrollTo', 'y', Index * SheetPeriod(FSetup, PaperGap));
end;

function THtmlView.CanEditSlide(Index: Integer): Boolean;
begin
  { After a change, not before the page has counted its slides again }
  Result := (Index >= 0) and (Index < SlideCount) and (FSlideVersion = FVersion) and
    (Map.Find(FSlides[Index]) <> nil);
end;

procedure RunSlides(View: THtmlView; const Ops: THtmlOps; Change, Next: Integer);
var
  Count: Integer;
begin
  with View do
  begin
    if Ops = nil then
    begin
      Problem(EditFailed);
      Exit;
    end;
    Count := Max(1, SlideCount + Change);
    if not Run(Ops, foNothing) then
      Exit;
    FSlide := EnsureRange(Next, 0, Count - 1);
    { The page counts its slides again. Until then the list has none that could be wrong. }
    if FSlide > 0 then
      AwaitSlide(FSlide)
    else
      FLanding := -1;
    PushNow;
    Tell(FOnSelect);
  end;
end;

procedure THtmlView.AddSlide(Index: Integer);
var
  Tall: Double;
begin
  SettleSlides;
  if not CanEditSlide(Index) then
    Exit;
  Tall := FFrameHeight;
  if FDeckHeight > 0 then
    Tall := FDeckHeight;
  RunSlides(Self, AddSlideOps(FText, Map, FSlides, Index, '슬라이드 제목', '내용을 입력하세요.',
    Round(Tall * 0.055), Round(Tall * 0.03)), 1, Index + 1);
end;

procedure THtmlView.DuplicateSlide(Index: Integer);
begin
  SettleSlides;
  if CanEditSlide(Index) then
    RunSlides(Self, DuplicateSlideOps(FText, Map, FSlides, Index), 1, Index + 1);
end;

procedure THtmlView.RemoveSlide(Index: Integer);
begin
  SettleSlides;
  if CanEditSlide(Index) and (SlideCount > 1) then
    RunSlides(Self, RemoveSlideOps(FText, Map, FSlides, Index), -1, Min(Index, SlideCount - 2));
end;

procedure THtmlView.MoveSlide(Index, NewIndex: Integer);
begin
  SettleSlides;
  if CanEditSlide(Index) and CanEditSlide(NewIndex) and (Index <> NewIndex) then
    RunSlides(Self, MoveSlideOps(Map, FSlides, Index, NewIndex), 0, NewIndex);
end;

{ Shows the note of the slide, unless one is being typed }
procedure THtmlView.ShowNote;
var
  Sid: Integer;
  Note: string;
begin
  Sid := ShownSlideSid;
  if Map.Find(Sid) = nil then
    Sid := 0;
  if (FNotes.FSid = Sid) and (FNotes.FSlide = FSlide) and FNotes.Memo.Modified then
    Exit;
  FNotes.FSid := Sid;
  FNotes.FSlide := FSlide;
  if Sid > 0 then
  begin
    Note := ReadSlideNote(FText, Map, Sid).Text;
    if PlainEnds(FNotes.Memo.Text) <> Note then
      SetFieldText(FNotes.Memo, Note);
  end;
  FNotes.Memo.Modified := False;
  FNotes.Renew;
end;

procedure THtmlView.CommitNote;
var
  Ops: THtmlOps;
begin
  if not FNotes.Memo.Modified or (FNotes.FSid = 0) then
    Exit;
  FNotes.Memo.Modified := False;
  if Map.Find(FNotes.FSid) = nil then
    Exit;
  Ops := SlideNoteOps(FText, Map, FSlides, FNotes.FSid, PlainEnds(FNotes.Memo.Text));
  if Ops <> nil then
    Run(Ops, foKeep);
end;

{ Searching }

function THtmlView.Find(const What: string; MatchCase, Backward: Boolean): Boolean;
var
  Options: TSearchOptions;
  First, Last, Slide_: Integer;
  Found: THtmlElement;
begin
  Flush;
  Options := [];
  if MatchCase then
    Include(Options, Vcl.CodeEditor.soMatchCase);
  if Backward then
    Include(Options, soBackward);
  FIsRevealing := True;
  try
    Result := FSource.Find(What, Options);
  finally
    FIsRevealing := False;
  end;
  if not Result then
    Exit;
  First := PlaceOf(FSource.SelStart.Line, FSource.SelStart.Col);
  Last := PlaceOf(FSource.SelEnd.Line, FSource.SelEnd.Col);
  Slide_ := SlideAtPlace(Map, FSlides, First);
  if (Slide_ >= 0) and (Slide_ <> FSlide) then
    ShowSlide(Slide_);
  Found := Map.Covering(First, Max(First + 1, Last));
  if (Found <> nil) and not IsStructural(Found.Tag) then
    Select(Found.Sid);
end;

procedure THtmlView.ReplaceSelection(const By: string);
var
  First: Integer;
begin
  Flush;
  First := PlaceOf(FSource.SelStart.Line, FSource.SelStart.Col);
  ReplaceRange(First, PlaceOf(FSource.SelEnd.Line, FSource.SelEnd.Col), By);
  { The search goes on behind it. }
  PutCaret(First + Length(By));
end;

function THtmlView.ReplaceAll(const What, By: string; MatchCase: Boolean): Integer;
var
  Options: TSearchOptions;
  Before: string;
begin
  Flush;
  Options := [];
  if MatchCase then
    Include(Options, Vcl.CodeEditor.soMatchCase);
  Before := FText;
  FIsUpdating := True;
  try
    Result := FSource.ReplaceAll(What, By, Options);
  finally
    FIsUpdating := False;
  end;
  FText := PlainEnds(FSource.Text);
  if FText <> Before then
    SourceIsNew(Before);
end;

function THtmlView.MakePdf(const FileName: string): Boolean;
var
  Maker: TPdfMaker;
  Paper: TCefPaper;
  Base: string;
begin
  Flush;
  FillChar(Paper, SizeOf(Paper), 0);
  Paper.Width := 210 / 25.4;
  Paper.Height := 297 / 25.4;
  Paper.Top := 0.6;
  Paper.Right := 0.6;
  Paper.Bottom := 0.6;
  Paper.Left := 0.6;
  Paper.UsesOwnSize := DeclaresPaper(FText);
  Base := '';
  if FFileName <> '' then
    Base := AssetBaseHref(ExtractFilePath(ExpandFileName(FFileName)));
  Maker := TPdfMaker.Create(nil);
  try
    Result := Maker.Run(PreviewDocument(FText, Base), FFileName, FileName, Paper);
  finally
    Maker.Free;
  end;
end;

end.
