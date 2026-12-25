{ Shows a book, one chapter at a time, and lets the text be edited where it stands. It can also
  show it in pages, as a reader for books does. The book itself is in Office.Epub.Book. }
unit Office.EpubView;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Types, Vcl.Backend, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.ExtCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Epub.Chapter, Office.Epub.Book, Office.Epub.Layout,
  Office.Slide.Text, Office.Slide.Canvas;

type
  TEpubLinkEvent = procedure(Sender: TObject; const Link: string) of object;
  TEpubMessageEvent = procedure(Sender: TObject; const Text: string) of object;

  { What the pages are as large as }
  TEpubDevice = (edFit, edReader, edPhone, edTablet);

  TEpubView = class(TCustomControl)
  private
    FAnchor, FCaret: TEpubPlace;
    FBlink: TTimer;
    FBlinkOn: Boolean;
    FBook: TEpubBook;
    FChapter: Integer;
    FClicks: Integer;
    FDevice: TEpubDevice;
    FFlow: TEpubFlow;
    { What the lines were made of }
    FFlowVersion, FFlowChapter: Integer;
    FFlowWidth, FFlowHeight: Double;
    FHasWantedX: Boolean;
    FWantedX: Double;
    FIsPreview: Boolean;
    FIsSelecting: Boolean;
    FLastClick: QWord;
    FLastPoint: TPoint;
    FLayout: TEpubLayout;
    FMetrics: TSlideMetrics;
    FOnChange, FOnZoom, FOnPage: TNotifyEvent;
    FOnLink: TEpubLinkEvent;
    FOnRefuse: TEpubMessageEvent;
    FPage: Integer;
    FPages: TArray<Double>;
    FPlacing: Boolean;
    FPrefs: TEpubPrefs;
    { For the page that is printed }
    FPrints: array of record
      Chapter: Integer;
      Top, Bottom: Double;
    end;
    FPrintFlow: TEpubFlow;
    FPrintChapter: Integer;
    FPrintWidth, FPrintHeight: Double;
    FReadOnly: Boolean;
    FScale: Double;
    FScroll: Integer;
    FScrollBar: TScrollBar;
    FWheel: Integer;
    procedure Adopt(ABook: TEpubBook);
    procedure BlinkTimer(Sender: TObject);
    procedure BookChanged(Sender: TObject);
    procedure Changed;
    function CanEdit: Boolean;
    function HasFont(const Name: string): Boolean;
    function Lines: TEpubFlow;
    procedure Forget;
    function PaperWidth: Double;
    function PaperLeft: Double;
    function RoomWidth: Integer;
    function DeviceSize: TPoint;
    function PageScale: Double;
    function PageRect: TRect;
    procedure ShowBar;
    function TypingWidth: Double;
    procedure ScrollBarChanged(Sender: TObject);
    procedure SetChapter(Value: Integer);
    procedure SetDevice(Value: TEpubDevice);
    procedure SetPage(Value: Integer);
    procedure SetPrefs(const Value: TEpubPrefs);
    procedure SetPreview(Value: Boolean);
    procedure SetScale(Value: Double);
    procedure SetScroll(Value: Integer);
    function Plain(Block: Integer): string;
    function BlockCount: Integer;
    function FirstOffset(Block: Integer): Integer;
    function LastOffset(Block: Integer): Integer;
    function NextPlace(const Place: TEpubPlace; Forward_, ByWord: Boolean): TEpubPlace;
    procedure MoveLines(Count: Integer; Selecting: Boolean);
    procedure ToLineEnd(Finish, Selecting: Boolean);
    procedure Refuse(const Text: string);
    procedure RemoveSelection;
    procedure DrawSelection(Canvas: TSlideCanvas; Top, Bottom: Double);
    procedure DrawPreview(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
  protected
    procedure DoEnter; override;
    procedure DoExit; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    procedure TextComposition(const S: string); override;
    procedure TextInput(const S: string); override;
    function TextInputRect(out R: TRect): Boolean; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure NewDocument;
    { Raises EEpubRefused }
    procedure LoadFromBytes(const Data: TBytes);
    procedure LoadFromFile(const FileName: string);
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);
    { Editing. What cannot be done is told to OnRefuse. }
    procedure Select(const Anchor, Caret: TEpubPlace);
    procedure SelectAll;
    function HasSelection: Boolean;
    procedure Selection(out First, Last: TEpubPlace);
    function SelectedText: string;
    procedure InsertText(const Text: string);
    procedure DeleteSelection;
    procedure DeleteText(Forward_, ByWord: Boolean);
    procedure SplitParagraph;
    procedure InsertLineBreak;
    procedure ToggleMark(IsBold: Boolean);
    procedure Undo;
    procedure Redo;
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    function PlaceAt(X, Y: Integer; out Place: TEpubPlace): Boolean;
    function CaretRect(const Place: TEpubPlace): TRect;
    procedure ShowCaret;
    { To a chapter, and to a place in it that has this name }
    procedure GoToTarget(Chapter: Integer; const Fragment: string);
    { Where a link of this chapter leads. False for those outside. }
    function FollowLink(const Link: string): Boolean;
    procedure ShowHit(const Hit: TEpubHit);
    { What is at the top now, to come back to it another day }
    function FrontPlace: TEpubPlace;
    procedure GoToPlace(const Place: TEpubPlace);
    { In pages: to the next or the one before, over the ends of chapters }
    procedure TurnPage(Step: Integer);
    function PageCount: Integer;
    procedure Zoom(Factor: Double);
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
    { Lays out the whole book for paper of this size in pixels, and says how many pages it is }
    function PreparePrint(Width, Height: Double): Integer;
    procedure PrintPage(ATarget: TCanvas; Page: Integer; X, Y, Size: Double);
    procedure EndPrint;
    property Book: TEpubBook read FBook;
    property Caret: TEpubPlace read FCaret;
    property Chapter: Integer read FChapter write SetChapter;
    property Device: TEpubDevice read FDevice write SetDevice;
    property Page: Integer read FPage write SetPage;
    property Prefs: TEpubPrefs read FPrefs write SetPrefs;
    property IsPreview: Boolean read FIsPreview write SetPreview;
    property Scale: Double read FScale write SetScale;
    property ScrollY: Integer read FScroll write SetScroll;
  published
    property Align;
    property Anchors;
    property Enabled;
    property PopupMenu;
    property ReadOnly: Boolean read FReadOnly write FReadOnly default False;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The book, what is selected in it or the chapter has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { A link that leads out of the book }
    property OnLink: TEpubLinkEvent read FOnLink write FOnLink;
    property OnPage: TNotifyEvent read FOnPage write FOnPage;
    property OnRefuse: TEpubMessageEvent read FOnRefuse write FOnRefuse;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Forms, Vcl.Clipbrd, Office.Ui, Office.Epub.Xml, Office.Slide.Picture,
  Office.Slide.Shapes, Office.Word.Fonts, Office.Word.Paint, Office.Markdown.Inline;

const
  SelectionColor = $FFC5C9F2;
  PageGap = 24;
  { The column of text is no wider than this, since long lines are hard to read. }
  MaxPaper = 780;
  { Around the text of a page in the preview and on paper }
  PageSide = 40;
  PrintSide = 75;
  Spaces = [#9, #10, #13, ' '];

{ Signs that XML does not have, and tabs }
function EscapeControls(const Text: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Text) do
    if Text[I] = #9 then
      Result := Result + ' '
    else if Text[I] >= ' ' then
      Result := Result + Text[I];
end;

{ TEpubView }

constructor TEpubView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FMetrics := TScreenMetrics.Create;
  FPrefs := DefaultPrefs;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  Cursor := crIBeam;
  FScrollBar := TScrollBar.Create(Self);
  FScrollBar.Kind := sbVertical;
  FScrollBar.Visible := False;
  FScrollBar.SmallChange := 40;
  FScrollBar.Cursor := crArrow;
  FScrollBar.OnChange := ScrollBarChanged;
  InsertInternal(FScrollBar);
  FBlink := TTimer.Create(Self);
  FBlink.Interval := 530;
  FBlink.Enabled := False;
  FBlink.OnTimer := BlinkTimer;
  SetBounds(0, 0, 640, 480);
  NewDocument;
end;

destructor TEpubView.Destroy;
begin
  if FBook <> nil then
    FBook.OnChange := nil;
  inherited Destroy;
  FPrintFlow.Free;
  FFlow.Free;
  FLayout.Free;
  FBook.Free;
  FMetrics.Free;
end;

function TEpubView.HasFont(const Name: string): Boolean;
begin
  Result := (ScreenFonts = nil) or (ScreenFonts.IndexOf(Name) >= 0);
end;

procedure TEpubView.Adopt(ABook: TEpubBook);
begin
  if FBook <> nil then
    FBook.OnChange := nil;
  EndPrint;
  FreeAndNil(FFlow);
  FreeAndNil(FLayout);
  FBook.Free;
  FBook := ABook;
  FLayout := TEpubLayout.Create(FBook, FMetrics);
  FLayout.OnHasFont := HasFont;
  FChapter := 0;
  FScroll := 0;
  FPage := 0;
  FCaret := EpubPlace(0, 0, 0);
  FAnchor := FCaret;
  FBook.Caret := FCaret;
  if BlockCount > 0 then
    FCaret.Offset := FirstOffset(0);
  FAnchor := FCaret;
  FBook.OnChange := BookChanged;
  Changed;
end;

procedure TEpubView.NewDocument;
begin
  Adopt(TEpubBook.Create(BlankEpub('제목 없음', '1장', Now)));
end;

procedure TEpubView.LoadFromBytes(const Data: TBytes);
begin
  Adopt(TEpubBook.Create(Data));
end;

procedure TEpubView.LoadFromFile(const FileName: string);
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    LoadFromBytes(Copy(Stream.Bytes, 0, Stream.Size));
  finally
    Stream.Free;
  end;
end;

procedure TEpubView.SaveToFile(const FileName: string);
var
  Stream: TFileStream;
  Data: TBytes;
  Fresh: string;
begin
  Data := FBook.Save(LocalTimeToUniversal(Now));
  Fresh := FileName + '.new';
  try
    Stream := TFileStream.Create(Fresh, fmCreate);
    try
      Stream.WriteBuffer(Data[0], Length(Data));
    finally
      Stream.Free;
    end;
    if not RenameFile(Fresh, FileName) then
      raise EInOutError.CreateFmt('%s: %s', [FileName, SysErrorMessage(GetLastOSError)]);
  except
    SysUtils.DeleteFile(Fresh);
    raise;
  end;
  FBook.Saved;
end;

{ Lines }

function TEpubView.DeviceSize: TPoint;
begin
  case FDevice of
    edReader: Result := Point(600, 800);
    edPhone: Result := Point(390, 780);
    edTablet: Result := Point(768, 1024);
  else
    Result := Point(EnsureRange(ClientWidth - 2 * PageGap, 260, 860), Max(300, ClientHeight -
      2 * PageGap - 20));
  end;
end;

function TEpubView.RoomWidth: Integer;
begin
  Result := ClientWidth;
  if (FScrollBar <> nil) and FScrollBar.Visible then
    Dec(Result, FScrollBar.Width);
  Result := Max(60, Result);
end;

{ In pixels at the size 1 }
function TEpubView.PaperWidth: Double;
begin
  { The bar is counted always, so that lines do not change when it comes. }
  Result := EnsureRange((ClientWidth - 20 - 2 * PageGap) / FScale, 240, MaxPaper);
end;

function TEpubView.PaperLeft: Double;
begin
  Result := Max(PageGap / 2, (RoomWidth - PaperWidth * FScale) / 2);
end;

procedure TEpubView.Forget;
begin
  FreeAndNil(FFlow);
end;

function TEpubView.Lines: TEpubFlow;
var
  Look: TEpubPrefs;
  Wide, Tall: Double;
begin
  if FIsPreview then
  begin
    Wide := DeviceSize.X - 2 * PageSide;
    Tall := DeviceSize.Y - 2 * PageSide;
  end
  else
  begin
    Wide := PaperWidth;
    Tall := 0;
  end;
  if (FFlow <> nil) and ((FFlowChapter <> FChapter) or (FFlowVersion <>
    FBook.VersionOf(FChapter)) or (Abs(FFlowWidth - Wide) > 0.01) or (FFlowHeight <> Tall)) then
    Forget;
  if FFlow = nil then
  begin
    Look := FPrefs;
    if not FIsPreview then
    begin
      { The size of the preview does not change the page that is edited. }
      Look := DefaultPrefs;
      Look.LineHeight := FPrefs.LineHeight;
      Look.Side := 32;
      Look.Above := 24;
    end
    else
      { Letters that are being put together are not shown there. }
      FLayout.TypingText := '';
    FFlow := FLayout.Place(FChapter, Wide, Look, Tall);
    FFlowChapter := FChapter;
    FFlowVersion := FBook.VersionOf(FChapter);
    FFlowWidth := Wide;
    FFlowHeight := Tall;
    FPages := nil;
    if FIsPreview then
    begin
      FPages := FFlow.Pages(Tall);
      FPage := EnsureRange(FPage, 0, High(FPages) - 1);
    end;
    ShowBar;
  end;
  Result := FFlow;
end;

procedure TEpubView.ShowBar;
var
  Bar, Content: Integer;
begin
  if FPlacing or (FScrollBar = nil) or (FFlow = nil) then Exit;
  FPlacing := True;
  try
    Bar := Backend.ScrollBarSize;
    Content := 0;
    if not FIsPreview then
      Content := Ceil(FFlow.Height * FScale) + 2 * PageGap;
    FScroll := EnsureRange(FScroll, 0, Max(0, Content - ClientHeight));
    FScrollBar.Visible := Content > ClientHeight;
    FScrollBar.PageSize := 0;
    FScrollBar.Max := Max(0, Content - 1);
    FScrollBar.PageSize := Max(1, ClientHeight);
    FScrollBar.LargeChange := Max(1, ClientHeight - 60);
    FScrollBar.Position := FScroll;
    FScrollBar.SetBounds(ClientWidth - Bar, 0, Bar, ClientHeight);
  finally
    FPlacing := False;
  end;
end;

procedure TEpubView.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then Exit;
  FScroll := FScrollBar.Position;
  Invalidate;
end;

procedure TEpubView.SetScroll(Value: Integer);
begin
  if FIsPreview then Exit;
  Value := EnsureRange(Value, 0, Max(0, Ceil(Lines.Height * FScale) + 2 * PageGap -
    ClientHeight));
  if Value = FScroll then Exit;
  FScroll := Value;
  FPlacing := True;
  FScrollBar.Position := Value;
  FPlacing := False;
  Invalidate;
end;

procedure TEpubView.SetScale(Value: Double);
var
  Middle: Double;
begin
  Value := EnsureRange(Value, 0.5, 3);
  if Abs(Value - FScale) < 0.001 then Exit;
  Middle := FScroll / Max(1, Lines.Height * FScale);
  FScale := Value;
  FScroll := Round(Middle * Lines.Height * FScale);
  ShowBar;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TEpubView.Zoom(Factor: Double);
begin
  Scale := FScale * Factor;
end;

procedure TEpubView.SetPrefs(const Value: TEpubPrefs);
var
  Block, Offset, I, Line: Integer;
begin
  if (Value.FontScale = FPrefs.FontScale) and (Value.LineHeight = FPrefs.LineHeight) and
    (Value.Theme = FPrefs.Theme) and (Value.Family = FPrefs.Family) then Exit;
  { The text at the top of the page stays on the page. }
  Block := -1;
  Offset := 0;
  if FIsPreview then
    for I := Lines.LineCount - 1 downto 0 do
      if (FFlow.Lines[I].Block >= 0) and (FFlow.Lines[I].Top >= FPages[FPage] - 1) then
      begin
        Block := FFlow.Lines[I].Block;
        Offset := FFlow.Lines[I].First;
      end;
  FPrefs := Value;
  FPrefs.Side := 0;
  FPrefs.Above := 0;
  Forget;
  if FIsPreview and (Block >= 0) then
  begin
    Line := Lines.LineOf(Block, Offset);
    if Line >= 0 then
      for I := 0 to High(FPages) - 1 do
        if FPages[I] <= FFlow.Lines[Line].Top + 0.5 then
          FPage := I;
  end;
  Invalidate;
  if Assigned(FOnPage) then
    FOnPage(Self);
end;

procedure TEpubView.SetDevice(Value: TEpubDevice);
begin
  if Value = FDevice then Exit;
  FDevice := Value;
  Forget;
  Invalidate;
  if Assigned(FOnPage) then
    FOnPage(Self);
end;

procedure TEpubView.SetPreview(Value: Boolean);
var
  I, Line: Integer;
begin
  if Value = FIsPreview then Exit;
  FIsPreview := Value;
  Forget;
  FPage := 0;
  Cursor := crIBeam;
  if Value then
    Cursor := crArrow;
  { The page with the caret }
  Line := Lines.LineOf(FCaret.Block, FCaret.Offset);
  if Value and (Line >= 0) then
    for I := 0 to High(FPages) - 1 do
      if FPages[I] <= FFlow.Lines[Line].Top + 0.5 then
        FPage := I;
  if not Value then
    ShowCaret;
  Changed;
end;

procedure TEpubView.SetChapter(Value: Integer);
begin
  Value := EnsureRange(Value, 0, FBook.ChapterCount - 1);
  if Value = FChapter then Exit;
  FLayout.TypingText := '';
  FChapter := Value;
  FScroll := 0;
  FPage := 0;
  FCaret := EpubPlace(Value, 0, 0);
  if BlockCount > 0 then
    FCaret.Offset := FirstOffset(0);
  FAnchor := FCaret;
  FBook.Caret := FCaret;
  FHasWantedX := False;
  Lines;
  Changed;
end;

function TEpubView.FrontPlace: TEpubPlace;
var
  I: Integer;
  Top: Double;
begin
  Result := EpubPlace(FChapter, 0, 0);
  Lines;
  Top := (FScroll - PageGap) / FScale;
  if FIsPreview and (FPage >= 0) and (FPage <= High(FPages)) then
    Top := FPages[FPage];
  for I := 0 to FFlow.LineCount - 1 do
    if (FFlow.Lines[I].Block >= 0) and (FFlow.Lines[I].Top >= Top - 1) then
      Exit(EpubPlace(FChapter, FFlow.Lines[I].Block, FFlow.Lines[I].First));
end;

procedure TEpubView.GoToPlace(const Place: TEpubPlace);
var
  I, Line: Integer;
begin
  if (Place.Chapter < 0) or (Place.Chapter >= FBook.ChapterCount) then Exit;
  Chapter := Place.Chapter;
  Line := Lines.LineOf(Place.Block, Place.Offset);
  if Line < 0 then Exit;
  if FIsPreview then
  begin
    for I := 0 to High(FPages) - 1 do
      if FPages[I] <= FFlow.Lines[Line].Top + 0.5 then
        Page := I;
    Exit;
  end;
  Select(Place, Place);
  { The first lines are shown with what is above them. }
  if Place.Block > 0 then
    ScrollY := Round(FFlow.Lines[Line].Top * FScale) + PageGap
  else
    ScrollY := 0;
end;

procedure TEpubView.SetPage(Value: Integer);
begin
  if not FIsPreview then Exit;
  Lines;
  Value := EnsureRange(Value, 0, High(FPages) - 1);
  if Value = FPage then Exit;
  FPage := Value;
  Invalidate;
  if Assigned(FOnPage) then
    FOnPage(Self);
end;

function TEpubView.PageCount: Integer;
begin
  Lines;
  Result := Max(1, High(FPages));
end;

procedure TEpubView.TurnPage(Step: Integer);
begin
  if not FIsPreview then Exit;
  if (FPage + Step >= 0) and (FPage + Step < PageCount) then
    Page := FPage + Step
  else if (Step > 0) and (FChapter < FBook.ChapterCount - 1) then
    Chapter := FChapter + 1
  else if (Step < 0) and (FChapter > 0) then
  begin
    Chapter := FChapter - 1;
    Page := MaxInt;
  end;
end;

procedure TEpubView.GoToTarget(Chapter: Integer; const Fragment: string);
var
  Y: Double;
  I: Integer;
begin
  if Chapter < 0 then Exit;
  Self.Chapter := Chapter;
  ScrollY := 0;
  Page := 0;
  if Fragment = '' then Exit;
  Y := Lines.AnchorY(Fragment);
  if Y < 0 then Exit;
  if FIsPreview then
  begin
    for I := 0 to High(FPages) - 1 do
      if FPages[I] <= Y + 8 then
        Page := I;
  end
  else
  begin
    ScrollY := Round(Y * FScale);
    for I := 0 to Lines.LineCount - 1 do
      if (FFlow.Lines[I].Block >= 0) and (FFlow.Lines[I].Top + FFlow.Lines[I].Height > Y) then
      begin
        Select(EpubPlace(FChapter, FFlow.Lines[I].Block, FFlow.Lines[I].First),
          EpubPlace(FChapter, FFlow.Lines[I].Block, FFlow.Lines[I].First));
        Break;
      end;
  end;
end;

function TEpubView.FollowLink(const Link: string): Boolean;
var
  Path, Fragment: string;
  Index: Integer;
begin
  Result := ResolveHref(FBook.Chapters[FChapter].Path, Link, Path, Fragment);
  if Result then
  begin
    Index := FBook.IndexOfChapter(Path);
    if Index >= 0 then
      GoToTarget(Index, Fragment);
    Exit;
  end;
  if ((Pos('http://', LowerCase(Link)) = 1) or (Pos('https://', LowerCase(Link)) = 1) or
    (Pos('mailto:', LowerCase(Link)) = 1)) and Assigned(FOnLink) then
    FOnLink(Self, Link);
end;

procedure TEpubView.ShowHit(const Hit: TEpubHit);
var
  I, Line: Integer;
begin
  Chapter := Hit.Chapter;
  if Hit.Block < 0 then Exit;
  Select(EpubPlace(Hit.Chapter, Hit.Block, Hit.Offset), EpubPlace(Hit.Chapter, Hit.Block,
    Hit.Offset + Hit.Length));
  if FIsPreview then
  begin
    Line := Lines.LineOf(Hit.Block, Hit.Offset);
    if Line >= 0 then
      for I := 0 to High(FPages) - 1 do
        if FPages[I] <= FFlow.Lines[Line].Top + 0.5 then
          Page := I;
  end
  else
    ShowCaret;
end;

{ Places. A run of spaces in the file is one space on the page. }

function TEpubView.BlockCount: Integer;
begin
  Result := Length(FBook.Tree(FChapter).Blocks);
end;

function TEpubView.Plain(Block: Integer): string;
begin
  Result := '';
  if (Block >= 0) and (Block < BlockCount) then
    Result := FBook.Tree(FChapter).PlainText(Block, True);
end;

function TEpubView.FirstOffset(Block: Integer): Integer;
var
  S: string;
begin
  S := Plain(Block);
  Result := 0;
  { A break is counted as a line feed too, but is no space. }
  while (Result < Length(S)) and (S[Result + 1] in [#9, #13, ' ']) or (Result < Length(S)) and
    (S[Result + 1] = #10) and (FBook.Tree(FChapter).Blocks[Block].Node.Text <> '') and
    (Copy(FBook.Tree(FChapter).PlainText(Block), Result + 1, 1) = #10) do
    Inc(Result);
  if Result = Length(S) then
    Result := 0;
end;

function TEpubView.LastOffset(Block: Integer): Integer;
var
  S: string;
begin
  S := Plain(Block);
  Result := Length(S);
  while (Result > 0) and (S[Result] in [#9, #10, #13]) do
    Dec(Result);
  if Result = 0 then
    Result := Length(S);
end;

function TEpubView.NextPlace(const Place: TEpubPlace; Forward_, ByWord: Boolean): TEpubPlace;
var
  S: string;
  P: Integer;

  function IsWord(At: Integer): Boolean;
  var
    Size: Integer;
  begin
    Result := IsWordCode(CodeAt(S, At, Size));
  end;

  function LetterBefore(At: Integer): Integer;
  begin
    Result := 0;
    while Result + Max(1, ClusterLength(S, Result + 1)) < At do
      Inc(Result, Max(1, ClusterLength(S, Result + 1)));
  end;

begin
  Result := Place;
  S := Plain(Place.Block);
  P := Min(Place.Offset, Length(S));
  if Forward_ then
  begin
    if P >= LastOffset(Place.Block) then
    begin
      if Place.Block < BlockCount - 1 then
      begin
        Inc(Result.Block);
        Result.Offset := FirstOffset(Result.Block);
      end;
      Exit;
    end;
    if S[P + 1] in Spaces then
      while (P < Length(S)) and (S[P + 1] in Spaces) do
        Inc(P)
    else if not ByWord then
      Inc(P, Max(1, ClusterLength(S, P + 1)))
    else if not IsWord(P + 1) then
      Inc(P, Max(1, ClusterLength(S, P + 1)));
    if ByWord then
      while (P < Length(S)) and IsWord(P + 1) do
        Inc(P, Max(1, ClusterLength(S, P + 1)));
  end
  else
  begin
    if P <= FirstOffset(Place.Block) then
    begin
      if Place.Block > 0 then
      begin
        Dec(Result.Block);
        Result.Offset := LastOffset(Result.Block);
      end;
      Exit;
    end;
    if S[P] in Spaces then
      while (P > 0) and (S[P] in Spaces) do
        Dec(P)
    else if not ByWord then
      P := LetterBefore(P)
    else if not IsWord(LetterBefore(P) + 1) then
      P := LetterBefore(P);
    if ByWord then
      while (P > 0) and IsWord(LetterBefore(P) + 1) do
        P := LetterBefore(P);
  end;
  Result.Offset := P;
end;

{ Selection }

function ComparePlaces(const A, B: TEpubPlace): Integer;
begin
  Result := A.Block - B.Block;
  if Result = 0 then
    Result := A.Offset - B.Offset;
end;

procedure TEpubView.Select(const Anchor, Caret: TEpubPlace);

  function Within(const Place: TEpubPlace): TEpubPlace;
  begin
    Result := Place;
    Result.Chapter := FChapter;
    Result.Block := EnsureRange(Result.Block, 0, Max(0, BlockCount - 1));
    Result.Offset := EnsureRange(Result.Offset, 0, Length(Plain(Result.Block)));
  end;

begin
  FAnchor := Within(Anchor);
  FCaret := Within(Caret);
  FBook.Caret := FCaret;
  Changed;
end;

procedure TEpubView.SelectAll;
begin
  if BlockCount > 0 then
    Select(EpubPlace(FChapter, 0, 0), EpubPlace(FChapter, BlockCount - 1, MaxInt));
end;

function TEpubView.HasSelection: Boolean;
begin
  Result := ComparePlaces(FAnchor, FCaret) <> 0;
end;

procedure TEpubView.Selection(out First, Last: TEpubPlace);
begin
  First := FAnchor;
  Last := FCaret;
  if ComparePlaces(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
end;

function TEpubView.SelectedText: string;
var
  First, Last: TEpubPlace;
  I, From, Till: Integer;
  S, WithBreaks, Letters: string;
  K, P: Integer;
begin
  Result := '';
  if not HasSelection then Exit;
  Selection(First, Last);
  for I := First.Block to Last.Block do
  begin
    WithBreaks := Plain(I);
    Letters := FBook.Tree(FChapter).PlainText(I);
    From := 0;
    Till := Length(WithBreaks);
    if I = First.Block then
      From := First.Offset;
    if I = Last.Block then
      Till := Last.Offset;
    { Breaks stay, and the ends of lines in the file are spaces. }
    S := '';
    P := 1;
    for K := 1 to Till do
    begin
      if WithBreaks[K] = #1 then Continue;
      if (WithBreaks[K] = #10) and (Copy(Letters, P, 1) <> #10) then
      begin
        if K > From then
          S := S + #10;
        Continue;
      end;
      if K > From then
        if not (WithBreaks[K] in Spaces) then
          S := S + WithBreaks[K]
        else if (S <> '') and not (S[Length(S)] in Spaces) or (S = '') and (I = First.Block) and
          (From > 0) then
          S := S + ' ';
      Inc(P);
    end;
    if I > First.Block then
      Result := Result + #10;
    Result := Result + S;
  end;
end;

{ Editing }

function TEpubView.CanEdit: Boolean;
begin
  Result := not FReadOnly and not FIsPreview and (FBook.WhyLocked(FChapter) = '') and
    (BlockCount > 0);
end;

procedure TEpubView.Refuse(const Text: string);
begin
  if Assigned(FOnRefuse) then
    FOnRefuse(Self, Text);
end;

procedure TEpubView.RemoveSelection;
var
  First, Last: TEpubPlace;
  I: Integer;

  procedure Take(Block, From, Till: Integer);
  begin
    if Till > From then
      FBook.Change(FChapter, FBook.Tree(FChapter).Erase(Block, From, Till));
  end;

begin
  if not HasSelection then Exit;
  Selection(First, Last);
  if First.Block = Last.Block then
    Take(First.Block, First.Offset, Last.Offset)
  else
  begin
    Take(Last.Block, 0, Last.Offset);
    for I := Last.Block - 1 downto First.Block + 1 do
      if FBook.Tree(FChapter).Blocks[I].IsFlowing then
        try
          FBook.Change(FChapter, FBook.Tree(FChapter).Delete(I));
          Dec(Last.Block);
        except
          on EEpubEdit do Take(I, 0, Length(Plain(I)));
        end
      else
        Take(I, 0, Length(Plain(I)));
    Take(First.Block, First.Offset, Length(Plain(First.Block)));
    if (Last.Block = First.Block + 1) and (FBook.Tree(FChapter).Neighbour(First.Block, 1) =
      Last.Block) then
      FBook.Change(FChapter, FBook.Tree(FChapter).MergeNext(First.Block));
  end;
  FCaret := First;
  FAnchor := First;
  FBook.Caret := First;
end;

procedure TEpubView.DeleteSelection;
begin
  if not CanEdit or not HasSelection then Exit;
  FBook.BeginStep('지우기');
  try
    RemoveSelection;
    FBook.EndStep;
  except
    on E: EEpubEdit do
    begin
      FBook.DropStep;
      Refuse('여기는 지울 수 없습니다.');
    end;
  end;
  ShowCaret;
end;

procedure TEpubView.InsertText(const Text: string);
var
  Parts: TStringArray;
  I: Integer;
  S, Before: string;
  Tree: TEpubChapter;
begin
  if (Text = '') or not CanEdit then Exit;
  FBook.BeginStep('입력', not HasSelection and (Pos(#10, Text) = 0));
  try
    RemoveSelection;
    Parts := StringReplace(StringReplace(Text, #13#10, #10, [rfReplaceAll]), #13, #10,
      [rfReplaceAll]).Split([#10]);
    for I := 0 to High(Parts) do
    begin
      Tree := FBook.Tree(FChapter);
      if I > 0 then
      begin
        if Tree.Blocks[FCaret.Block].IsFlowing then
        begin
          FBook.Change(FChapter, Tree.Split(FCaret.Block, FCaret.Offset, True));
          Inc(FCaret.Block);
          FCaret.Offset := 0;
        end
        else
        begin
          FBook.Change(FChapter, Tree.LineBreak(FCaret.Block, FCaret.Offset, True));
          Inc(FCaret.Offset);
        end;
        Tree := FBook.Tree(FChapter);
      end;
      S := EscapeControls(Parts[I]);
      if S = '' then Continue;
      if S = ' ' then
      begin
        { A second space would not be seen. }
        Before := Copy(Plain(FCaret.Block), FCaret.Offset, 1);
        if (Before = '') or (Before[1] in Spaces) then
          S := UTF8Encode(WideString(WideChar($A0)));
      end;
      FBook.Change(FChapter, Tree.TypeText(FCaret.Block, FCaret.Offset, S));
      Inc(FCaret.Offset, Length(S));
    end;
    FAnchor := FCaret;
    FBook.Caret := FCaret;
    FBook.EndStep;
  except
    on E: EEpubEdit do
    begin
      FBook.DropStep;
      FCaret := FBook.Caret;
      FAnchor := FCaret;
      Refuse('여기에는 쓸 수 없습니다.');
    end;
  end;
  ShowCaret;
end;

procedure TEpubView.DeleteText(Forward_, ByWord: Boolean);
var
  Place: TEpubPlace;
  Tree: TEpubChapter;
  Other: Integer;
begin
  if not CanEdit then Exit;
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  Place := NextPlace(FCaret, Forward_, ByWord);
  if ComparePlaces(Place, FCaret) = 0 then Exit;
  Tree := FBook.Tree(FChapter);
  FBook.BeginStep('지우기', Place.Block = FCaret.Block);
  try
    if Place.Block = FCaret.Block then
    begin
      FBook.Change(FChapter, Tree.Erase(FCaret.Block, Min(Place.Offset, FCaret.Offset),
        Max(Place.Offset, FCaret.Offset)));
      if not Forward_ then
        FCaret := Place;
    end
    else if Forward_ then
      FBook.Change(FChapter, Tree.MergeNext(FCaret.Block))
    else
    begin
      Other := Tree.Neighbour(FCaret.Block, -1);
      if Other >= 0 then
        Place := EpubPlace(FChapter, Other, Length(Plain(Other)));
      FBook.Change(FChapter, Tree.MergePrevious(FCaret.Block));
      FCaret := Place;
    end;
    FAnchor := FCaret;
    FBook.Caret := FCaret;
    FBook.EndStep;
  except
    on E: EEpubEdit do
    begin
      FBook.DropStep;
      Refuse('이 두 문단은 합칠 수 없습니다.');
    end;
  end;
  ShowCaret;
end;

procedure TEpubView.SplitParagraph;
begin
  if CanEdit then
    InsertText(#10);
end;

procedure TEpubView.InsertLineBreak;
begin
  if not CanEdit then Exit;
  FBook.BeginStep('줄 바꿈');
  try
    RemoveSelection;
    FBook.Change(FChapter, FBook.Tree(FChapter).LineBreak(FCaret.Block, FCaret.Offset, True));
    Inc(FCaret.Offset);
    FAnchor := FCaret;
    FBook.Caret := FCaret;
    FBook.EndStep;
  except
    on E: EEpubEdit do
    begin
      FBook.DropStep;
      Refuse('여기서는 줄을 바꿀 수 없습니다.');
    end;
  end;
  ShowCaret;
end;

procedure TEpubView.ToggleMark(IsBold: Boolean);
var
  First, Last: TEpubPlace;
  I, From, Till: Integer;

  { Marks count letters only. }
  function Letters(Block, Offset: Integer): Integer;
  var
    S, Only: string;
    K: Integer;
  begin
    S := Plain(Block);
    Only := FBook.Tree(FChapter).PlainText(Block);
    Result := 0;
    for K := 1 to Min(Offset, Length(S)) do
      if (S[K] <> #1) and ((S[K] <> #10) or (Copy(Only, Result + 1, 1) = #10)) then
        Inc(Result);
  end;

begin
  if not CanEdit then Exit;
  if not HasSelection then
  begin
    Refuse('굵게나 기울임을 넣을 글을 먼저 고르세요.');
    Exit;
  end;
  Selection(First, Last);
  FBook.BeginStep('서식');
  try
    for I := First.Block to Last.Block do
    begin
      From := 0;
      Till := Length(Plain(I));
      if I = First.Block then
        From := First.Offset;
      if I = Last.Block then
        Till := Last.Offset;
      From := Letters(I, From);
      Till := Letters(I, Till);
      if Till > From then
        FBook.Change(FChapter, FBook.Tree(FChapter).ToggleMark(I, IsBold, From, Till));
    end;
    FBook.EndStep;
  except
    on E: EEpubEdit do
    begin
      FBook.DropStep;
      Refuse('여기에는 서식을 넣을 수 없습니다.');
    end;
  end;
end;

procedure TEpubView.Undo;
begin
  if not FBook.CanUndo then Exit;
  FBook.Undo;
end;

procedure TEpubView.Redo;
begin
  if not FBook.CanRedo then Exit;
  FBook.Redo;
end;

procedure TEpubView.BookChanged(Sender: TObject);
begin
  { Undoing can lead to another chapter. }
  if (FBook.Caret.Chapter <> FCaret.Chapter) or (ComparePlaces(FBook.Caret, FCaret) <> 0) then
  begin
    FCaret := FBook.Caret;
    FAnchor := FCaret;
    if FCaret.Chapter <> FChapter then
    begin
      FChapter := FCaret.Chapter;
      FScroll := 0;
      FPage := 0;
    end;
    ShowCaret;
  end;
  { The selection may be longer than what is left. }
  if FAnchor.Block >= BlockCount then
    FAnchor := FCaret;
  Changed;
end;

procedure TEpubView.Changed;
begin
  FBlinkOn := True;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TEpubView.CopyToClipboard;
begin
  if HasSelection then
    Clipboard.AsText := SelectedText;
end;

procedure TEpubView.CutToClipboard;
begin
  if not HasSelection or not CanEdit then Exit;
  CopyToClipboard;
  DeleteSelection;
end;

procedure TEpubView.PasteFromClipboard;
begin
  if CanEdit then
    InsertText(TrimRight(Clipboard.AsText));
end;

{ The caret }

{ How wide the letters are that are being put together }
function TEpubView.TypingWidth: Double;
var
  I, K: Integer;
begin
  Result := 0;
  for I := 0 to FFlow.LineCount - 1 do
    if FFlow.Lines[I].Block = FLayout.TypingBlock then
      for K := 0 to High(FFlow.Lines[I].Runs) do
        if (FFlow.Lines[I].Runs[K].Size = 0) and (FFlow.Lines[I].Runs[K].First =
          FLayout.TypingOffset) and not FFlow.Lines[I].Runs[K].IsSign then
          Result := Result + FFlow.Lines[I].Runs[K].Width;
end;

function TEpubView.CaretRect(const Place: TEpubPlace): TRect;
var
  Line: Integer;
  X, Y, High: Double;
  Flow: TEpubFlow;
begin
  Result := Rect(0, 0, 0, 0);
  if FIsPreview then Exit;
  Flow := Lines;
  Line := Flow.LineOf(Place.Block, Place.Offset);
  if Line < 0 then Exit;
  X := Flow.XOf(Line, Place.Offset, FMetrics);
  if FLayout.TypingText <> '' then
    X := X + TypingWidth;
  { As high as the letters beside it }
  High := Flow.Lines[Line].Height;
  Y := Flow.Lines[Line].Top;
  if (Flow.Lines[Line].Runs <> nil) and (Flow.Lines[Line].Runs[0].Kind = rkText) and
    (Flow.Lines[Line].Runs[0].Ascent > 0) then
  begin
    Y := Flow.Lines[Line].Runs[0].Baseline - Flow.Lines[Line].Runs[0].Ascent;
    High := Flow.Lines[Line].Runs[0].Ascent + Flow.Lines[Line].Runs[0].Descent;
  end;
  Result := Bounds(Round(PaperLeft + X * FScale), Round(PageGap + Y * FScale) - FScroll, 2,
    Max(8, Round(High * FScale)));
end;

procedure TEpubView.ShowCaret;
var
  R: TRect;
begin
  if FIsPreview then Exit;
  R := CaretRect(FCaret);
  if (R.Bottom <= R.Top) or (ClientHeight <= 0) then Exit;
  if R.Top < 24 then
    ScrollY := FScroll + R.Top - 24
  else if R.Bottom > ClientHeight - 32 then
    ScrollY := FScroll + R.Bottom - ClientHeight + 32;
end;

function TEpubView.PlaceAt(X, Y: Integer; out Place: TEpubPlace): Boolean;
begin
  Place := FCaret;
  Place.Chapter := FChapter;
  Result := not FIsPreview and Lines.PlaceAt((X - PaperLeft) / FScale, (Y + FScroll - PageGap) /
    FScale, FMetrics, Place.Block, Place.Offset);
end;

procedure TEpubView.MoveLines(Count: Integer; Selecting: Boolean);
var
  Flow: TEpubFlow;
  Line, Next, Step, I: Integer;
  Place: TEpubPlace;
  Best: Double;
begin
  Flow := Lines;
  Line := Flow.LineOf(FCaret.Block, FCaret.Offset);
  if Line < 0 then Exit;
  if not FHasWantedX then
    FWantedX := Flow.XOf(Line, FCaret.Offset, FMetrics);
  Step := Sign(Count);
  Place := FCaret;
  Next := Line;
  while Count <> 0 do
  begin
    I := Next + Step;
    { Lines of other cells in the same row are beside it. }
    while (I >= 0) and (I < Flow.LineCount) and ((Flow.Lines[I].Block < 0) or
      ((Step > 0) and (Flow.Lines[I].Top < Flow.Lines[Next].Top + Flow.Lines[Next].Height / 2)) or
      ((Step < 0) and (Flow.Lines[I].Top > Flow.Lines[Next].Top - 1))) do
      Inc(I, Step);
    if (I < 0) or (I >= Flow.LineCount) then
    begin
      if Next = Line then
        if Step > 0 then
          Place.Offset := Flow.Lines[Next].Till
        else
          Place.Offset := Flow.Lines[Next].First;
      Break;
    end;
    { Among the lines at that height, the one that is nearest }
    Best := 1E30;
    Next := I;
    while (I >= 0) and (I < Flow.LineCount) and (Abs(Flow.Lines[I].Top - Flow.Lines[Next].Top) <
      Flow.Lines[Next].Height / 2) do
    begin
      if (Flow.Lines[I].Block >= 0) and (Max(0, Max(Flow.Lines[I].X - FWantedX, FWantedX -
        Flow.Lines[I].X - Flow.Lines[I].Room)) < Best) then
      begin
        Best := Max(0, Max(Flow.Lines[I].X - FWantedX, FWantedX - Flow.Lines[I].X -
          Flow.Lines[I].Room));
        Line := I;
      end;
      Inc(I, Step);
    end;
    Next := Line;
    Line := -1;
    Place.Block := Flow.Lines[Next].Block;
    Place.Offset := EnsureRange(Flow.OffsetAt(Next, FWantedX, FMetrics), Flow.Lines[Next].First,
      Flow.Lines[Next].Till);
    { The end of a line that goes on is the beginning of the next one. }
    if (Place.Offset = Flow.Lines[Next].Till) and (Next < Flow.LineCount - 1) and
      (Flow.Lines[Next + 1].Block = Place.Block) and (Flow.Lines[Next + 1].First =
      Place.Offset) and (Place.Offset > Flow.Lines[Next].First) then
      Place := NextPlace(Place, False, False);
    Dec(Count, Step);
  end;
  if Selecting then
    Select(FAnchor, Place)
  else
    Select(Place, Place);
  FHasWantedX := True;
end;

procedure TEpubView.ToLineEnd(Finish, Selecting: Boolean);
var
  Line: Integer;
  Place: TEpubPlace;
begin
  Line := Lines.LineOf(FCaret.Block, FCaret.Offset);
  if Line < 0 then Exit;
  Place := FCaret;
  if not Finish then
    Place.Offset := Max(FFlow.Lines[Line].First, FirstOffset(Place.Block) *
      Ord(FFlow.Lines[Line].First = 0))
  else
  begin
    Place.Offset := Min(FFlow.Lines[Line].Till, LastOffset(Place.Block));
    if (Line < FFlow.LineCount - 1) and (FFlow.Lines[Line + 1].Block = Place.Block) and
      (FFlow.Lines[Line + 1].First = Place.Offset) and (Place.Offset > FFlow.Lines[Line].First) then
      Place := NextPlace(Place, False, False);
  end;
  if Selecting then
    Select(FAnchor, Place)
  else
    Select(Place, Place);
end;

{ Keys and mouse }

procedure TEpubView.BlinkTimer(Sender: TObject);
begin
  FBlinkOn := not FBlinkOn;
  if not FIsPreview then
    Invalidate;
end;

procedure TEpubView.DoEnter;
begin
  inherited DoEnter;
  FBlinkOn := True;
  FBlink.Enabled := True;
  Invalidate;
end;

procedure TEpubView.DoExit;
begin
  FBlink.Enabled := False;
  FBlinkOn := False;
  Invalidate;
  inherited DoExit;
end;

procedure TEpubView.Resize;
begin
  inherited Resize;
  if FBook = nil then Exit;
  Lines;
  ShowBar;
  Invalidate;
end;

function TEpubView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  Result := True;
  if FIsPreview then
  begin
    { A page for every notch }
    Inc(FWheel, WheelDelta);
    if Abs(FWheel) >= 120 then
    begin
      TurnPage(-Sign(FWheel));
      FWheel := 0;
    end;
  end
  else if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200))
  else
    ScrollY := FScroll - WheelDelta div 2;
end;

function TEpubView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Key = vkReturn) and not FIsPreview;
end;

function TEpubView.TextInputRect(out R: TRect): Boolean;
begin
  R := CaretRect(FCaret);
  Result := CanEdit;
end;

procedure TEpubView.TextInput(const S: string);
begin
  if FLayout.TypingText <> '' then
  begin
    FLayout.TypingText := '';
    Forget;
  end;
  if FIsPreview then
  begin
    if S = ' ' then
      TurnPage(1);
    Exit;
  end;
  FHasWantedX := False;
  if not CanEdit then
  begin
    if FBook.WhyLocked(FChapter) <> '' then
      Refuse(FBook.WhyLocked(FChapter));
    Exit;
  end;
  InsertText(S);
end;

{ Hangul that is still being put together stands at the caret, but is not in the book. }
procedure TEpubView.TextComposition(const S: string);
begin
  if not CanEdit then Exit;
  if (S <> '') and HasSelection then
    DeleteSelection;
  FLayout.TypingText := S;
  FLayout.TypingBlock := FCaret.Block;
  FLayout.TypingOffset := FCaret.Offset;
  Forget;
  FBlinkOn := True;
  ShowCaret;
  Invalidate;
end;

procedure TEpubView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Selecting, Command, ByWord, IsUsed, KeepsX: Boolean;
  First, Last: TEpubPlace;

  procedure Go(const Place: TEpubPlace);
  begin
    if Selecting then
      Select(FAnchor, Place)
    else
      Select(Place, Place);
  end;

  procedure ToEnd(Finish: Boolean);
  begin
    if BlockCount = 0 then
      ScrollY := MaxInt div 2 * Ord(Finish)
    else if Finish then
      Go(EpubPlace(FChapter, BlockCount - 1, LastOffset(BlockCount - 1)))
    else
      Go(EpubPlace(FChapter, 0, FirstOffset(0)));
  end;

begin
  inherited KeyDown(Key, Shift);
  if Key = 0 then Exit;
  Selecting := ssShift in Shift;
  Command := Shift * [ssCtrl, ssMeta] <> [];
  ByWord := (ssAlt in Shift) {$ifndef DARWIN} or Command {$endif};
  IsUsed := True;
  KeepsX := False;
  if FIsPreview then
  begin
    case Key of
      vkLeft, vkUp, vkPrior: TurnPage(-1);
      vkRight, vkDown, vkNext: TurnPage(1);
      vkHome: Page := 0;
      vkEnd: Page := MaxInt;
    else
      Exit;
    end;
    Key := 0;
    Exit;
  end;
  case Key of
    vkLeft, vkRight:
      if ByWord then
        Go(NextPlace(FCaret, Key = vkRight, True))
      else if Command then
        ToLineEnd(Key = vkRight, Selecting)
      else if not Selecting and HasSelection then
      begin
        Selection(First, Last);
        if Key = vkLeft then
          Go(First)
        else
          Go(Last);
      end
      else
        Go(NextPlace(FCaret, Key = vkRight, False));
    vkUp, vkDown:
      if Command then
        ToEnd(Key = vkDown)
      else
      begin
        if BlockCount = 0 then
          ScrollY := FScroll + 60 * (Ord(Key = vkDown) * 2 - 1)
        else
          MoveLines(Ord(Key = vkDown) * 2 - 1, Selecting);
        KeepsX := True;
      end;
    vkPrior, vkNext:
      begin
        if BlockCount = 0 then
          ScrollY := FScroll + (ClientHeight - 60) * (Ord(Key = vkNext) * 2 - 1)
        else
          MoveLines((Ord(Key = vkNext) * 2 - 1) * Max(1, Trunc(ClientHeight / FScale / 22) - 2),
            Selecting);
        KeepsX := True;
      end;
    vkHome, vkEnd:
      if Command then
        ToEnd(Key = vkEnd)
      else
        ToLineEnd(Key = vkEnd, Selecting);
  else
    IsUsed := False;
  end;
  if not IsUsed and CanEdit then
  begin
    IsUsed := True;
    case Key of
      vkBack: DeleteText(False, ByWord);
      vkDelete: DeleteText(True, ByWord);
      vkReturn:
        if Selecting then
          InsertLineBreak
        else
          SplitParagraph;
    else
      IsUsed := False;
    end;
  end;
  if not IsUsed and Command and not (ssAlt in Shift) then
  begin
    IsUsed := True;
    case Key of
      Ord('A'): SelectAll;
      Ord('C'): CopyToClipboard;
      Ord('X'): CutToClipboard;
      Ord('V'): PasteFromClipboard;
      Ord('Z'):
        if Selecting then
          Redo
        else
          Undo;
      Ord('Y'): Redo;
      Ord('B'): ToggleMark(True);
      Ord('I'): ToggleMark(False);
    else
      IsUsed := False;
    end;
  end;
  if not KeepsX then
    FHasWantedX := False;
  if not IsUsed then Exit;
  if Key <> Ord('A') then
    ShowCaret;
  Key := 0;
end;

procedure TEpubView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
const
  ClickTime = 450;
var
  Place, First, Last: TEpubPlace;
  Moment: QWord;
  Run: TEpubRun;
  R: TRect;
begin
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  if X >= RoomWidth then Exit;
  if FIsPreview then
  begin
    if Button <> mbLeft then Exit;
    R := PageRect;
    if Lines.RunAt((X - R.Left) / PageScale - PageSide, (Y - R.Top) / PageScale - PageSide +
      FPages[FPage], Run) and (Run.Link <> '') then
      FollowLink(Run.Link)
    else if X < (R.Left + R.Right) div 2 then
      TurnPage(-1)
    else
      TurnPage(1);
    Exit;
  end;
  FHasWantedX := False;
  if not PlaceAt(X, Y, Place) then Exit;
  if Button <> mbLeft then
  begin
    { The menu is for what is selected, when it was opened there. }
    Selection(First, Last);
    if HasSelection and (ComparePlaces(Place, First) >= 0) and (ComparePlaces(Place,
      Last) <= 0) then Exit;
    Select(Place, Place);
    Exit;
  end;
  if (Shift * [ssCtrl, ssMeta] <> []) and Lines.RunAt((X - PaperLeft) / FScale, (Y + FScroll -
    PageGap) / FScale, Run) and (Run.Link <> '') then
  begin
    FollowLink(Run.Link);
    Exit;
  end;
  Moment := GetTickCount64;
  if (Moment - FLastClick < ClickTime) and (Abs(X - FLastPoint.X) < 4) and
    (Abs(Y - FLastPoint.Y) < 4) then
    FClicks := FClicks mod 3 + 1
  else
    FClicks := 1;
  FLastClick := Moment;
  FLastPoint := Point(X, Y);
  case FClicks of
    2:
      begin
        First := NextPlace(Place, False, True);
        if First.Block <> Place.Block then
          First := Place;
        Last := NextPlace(First, True, True);
        if (Last.Block <> Place.Block) or (Last.Offset < Place.Offset) then
        begin
          First := Place;
          Last := NextPlace(Place, True, True);
        end;
        if Last.Block <> Place.Block then
          Last := Place;
        Select(First, Last);
      end;
    3: Select(EpubPlace(FChapter, Place.Block, 0), EpubPlace(FChapter, Place.Block, MaxInt));
  else
    if ssShift in Shift then
      Select(FAnchor, Place)
    else
      Select(Place, Place);
    FIsSelecting := True;
  end;
end;

procedure TEpubView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Place: TEpubPlace;
  Run: TEpubRun;
begin
  inherited MouseMove(Shift, X, Y);
  if FIsSelecting and (ssLeft in Shift) then
  begin
    if Y < 0 then
      ScrollY := FScroll + Y
    else if Y > ClientHeight then
      ScrollY := FScroll + Y - ClientHeight;
    if PlaceAt(X, Y, Place) and (ComparePlaces(Place, FCaret) <> 0) then
      Select(FAnchor, Place);
    Exit;
  end;
  if FIsPreview then Exit;
  Cursor := crIBeam;
  if (Shift * [ssCtrl, ssMeta] <> []) and Lines.RunAt((X - PaperLeft) / FScale, (Y + FScroll -
    PageGap) / FScale, Run) and (Run.Link <> '') then
    Cursor := crHandPoint;
end;

procedure TEpubView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  FIsSelecting := False;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ Drawing }

procedure TEpubView.DrawSelection(Canvas: TSlideCanvas; Top, Bottom: Double);
var
  First, Last: TEpubPlace;
  I: Integer;
  X1, X2: Double;
  Path: TSlidePath;
begin
  if not HasSelection then Exit;
  Selection(First, Last);
  for I := 0 to FFlow.LineCount - 1 do
  begin
    if (FFlow.Lines[I].Top > Bottom) or (FFlow.Lines[I].Top + FFlow.Lines[I].Height < Top) or
      (FFlow.Lines[I].Block < First.Block) or (FFlow.Lines[I].Block > Last.Block) or
      ((FFlow.Lines[I].Block = First.Block) and (FFlow.Lines[I].Till < First.Offset)) or
      ((FFlow.Lines[I].Block = Last.Block) and (FFlow.Lines[I].First >= Last.Offset) and
      (Last.Offset > 0)) then Continue;
    X1 := FFlow.Lines[I].X;
    if (FFlow.Lines[I].Block = First.Block) and (First.Offset > FFlow.Lines[I].First) then
      X1 := FFlow.XOf(I, First.Offset, FMetrics);
    X2 := FFlow.XOf(I, FFlow.Lines[I].Till, FMetrics);
    if (FFlow.Lines[I].Block = Last.Block) and (Last.Offset < FFlow.Lines[I].Till) then
      X2 := FFlow.XOf(I, Last.Offset, FMetrics)
    else if (FFlow.Lines[I].Block < Last.Block) then
      { The end of the paragraph is selected too. }
      X2 := X2 + 5;
    if X2 <= X1 then Continue;
    Path.Clear;
    Path.Rect(X1, FFlow.Lines[I].Top, X2 - X1, FFlow.Lines[I].Height);
    Canvas.FillPath(Path, SolidInk(SelectionColor));
  end;
end;

function TEpubView.PageScale: Double;
begin
  Result := Min(1, Min((ClientHeight - 2 * PageGap - 20) / DeviceSize.Y, (ClientWidth - 2 *
    PageGap) / DeviceSize.X));
  Result := Max(0.2, Result);
end;

function TEpubView.PageRect: TRect;
var
  Size: TPoint;
begin
  Size := DeviceSize;
  Result := Bounds(Round((ClientWidth - Size.X * PageScale) / 2), PageGap, Round(Size.X *
    PageScale), Round(Size.Y * PageScale));
end;

procedure TEpubView.DrawPreview(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth,
  AHeight: Double);
var
  R: TRect;
  Canvas: TSlideCanvas;
  Paper: LongWord;
  Path: TSlidePath;
begin
  Lines;
  R := PageRect;
  Paper := PaperColor(FPrefs.Theme);
  DrawBox(ACanvas, R.Left - 1, R.Top - 1, R.Width + 2, R.Height + 3, 6, TColor($D2D2D2));
  DrawBox(ACanvas, R.Left, R.Top, R.Width, R.Height, 6, TColor(Paper and $FF shl 16 or
    Paper and $FF00 or Paper shr 16 and $FF));
  Canvas := NewSlideCanvas(ATarget, ACanvas);
  try
    Canvas.Save;
    Canvas.Move(R.Left, R.Top);
    Canvas.Stretch(PageScale, PageScale);
    Path.Clear;
    { A line that is higher than the page goes a little into its margin. }
    Path.Rect(0, PageSide - 4, DeviceSize.X, Min(FPages[FPage + 1] - FPages[FPage],
      FFlowHeight) + 8);
    Canvas.Clip(Path);
    Canvas.Move(PageSide, PageSide - FPages[FPage]);
    FFlow.Draw(Canvas, FPrefs, FPages[FPage] + 0.5, FPages[FPage + 1] - 1.5);
    Canvas.Restore;
  finally
    Canvas.Free;
  end;
  DrawLabel(ACanvas, R.Left, R.Bottom + 16, Format('%d장 · %d / %d쪽', [FChapter + 1,
    FPage + 1, PageCount]), 12, UiSecondary);
end;

procedure TEpubView.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
var
  Canvas: TSlideCanvas;
  Flow: TEpubFlow;
  Left, Top, Bottom: Double;
  Look: TEpubPrefs;
begin
  ACanvas.Scale := 1;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  DrawBox(ACanvas, 0, 0, AWidth, AHeight, 0, UiCanvas);
  if FIsPreview then
  begin
    DrawPreview(ACanvas, ATarget, AWidth, AHeight);
    Exit;
  end;
  Flow := Lines;
  Left := PaperLeft;
  Bottom := PageGap + Max(Flow.Height * FScale, AHeight - 2 * PageGap);
  DrawBox(ACanvas, Left - 1, PageGap - 1 - FScroll, PaperWidth * FScale + 2, Bottom - PageGap + 3,
    1, TColor($D2D2D2));
  DrawBox(ACanvas, Left, PageGap - FScroll, PaperWidth * FScale, Bottom - PageGap, 0, UiSurface);
  Canvas := NewSlideCanvas(ATarget, ACanvas);
  try
    Canvas.Save;
    Canvas.Move(Left, PageGap - FScroll);
    Canvas.Stretch(FScale, FScale);
    Top := (FScroll - PageGap) / FScale;
    DrawSelection(Canvas, Top, Top + AHeight / FScale);
    Look := DefaultPrefs;
    Flow.Draw(Canvas, Look, Top, Top + AHeight / FScale);
    Canvas.Restore;
  finally
    Canvas.Free;
  end;
end;

procedure TEpubView.Paint;
var
  Drawing: TVectorCanvas;
  R: TRect;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing, Canvas, ClientWidth, ClientHeight);
    if Focused and FBlinkOn and not HasSelection and CanEdit then
    begin
      R := CaretRect(FCaret);
      if R.Bottom > R.Top then
        DrawBox(Drawing, R.Left, R.Top, Max(1, 1.5 * FScale), R.Bottom - R.Top, 0, UiText);
    end;
  finally
    Drawing.Free;
  end;
end;

{ Paper }

function TEpubView.PreparePrint(Width, Height: Double): Integer;
var
  I, K: Integer;
  Flow: TEpubFlow;
  Tops: TArray<Double>;
begin
  EndPrint;
  FPrintWidth := Width - 2 * PrintSide;
  FPrintHeight := Height - 2 * PrintSide;
  FLayout.TypingText := '';
  for I := 0 to FBook.ChapterCount - 1 do
  begin
    Flow := FLayout.Place(I, FPrintWidth, DefaultPrefs, FPrintHeight);
    try
      Tops := Flow.Pages(FPrintHeight);
      for K := 0 to High(Tops) - 1 do
      begin
        SetLength(FPrints, Length(FPrints) + 1);
        FPrints[High(FPrints)].Chapter := I;
        FPrints[High(FPrints)].Top := Tops[K];
        FPrints[High(FPrints)].Bottom := Tops[K + 1];
      end;
    finally
      Flow.Free;
    end;
  end;
  Result := Length(FPrints);
end;

procedure TEpubView.PrintPage(ATarget: TCanvas; Page: Integer; X, Y, Size: Double);
var
  Drawing: TVectorCanvas;
  Canvas: TSlideCanvas;
begin
  if (Page < 0) or (Page > High(FPrints)) then Exit;
  if (FPrintFlow = nil) or (FPrintChapter <> FPrints[Page].Chapter) then
  begin
    FreeAndNil(FPrintFlow);
    FPrintChapter := FPrints[Page].Chapter;
    FPrintFlow := FLayout.Place(FPrintChapter, FPrintWidth, DefaultPrefs, FPrintHeight);
  end;
  Drawing := TVectorCanvas.Create(ATarget);
  Canvas := nil;
  try
    Canvas := NewSlideCanvas(ATarget, Drawing);
    Canvas.Save;
    Canvas.Move(X, Y);
    Canvas.Stretch(Size, Size);
    Canvas.Move(PrintSide, PrintSide - FPrints[Page].Top);
    FPrintFlow.Draw(Canvas, DefaultPrefs, FPrints[Page].Top + 0.5, FPrints[Page].Bottom - 1.5);
    Canvas.Restore;
  finally
    Canvas.Free;
    Drawing.Free;
  end;
end;

procedure TEpubView.EndPrint;
begin
  FreeAndNil(FPrintFlow);
  FPrints := nil;
end;

end.
