{ Shows a Word document as pages and lets the user edit it. }
unit Office.WordView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Backend, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.ExtCtrls,
  Vcl.Menus, Vcl.VectorGraphics, Office.Word.Types, Office.Word.Content, Office.Word.Document,
  Office.Word.Tables, Office.Word.Lines, Office.Word.Pages, Office.Word.Paint, Office.Odt.Reader;

type
  TWordLinkEvent = procedure(Sender: TObject; const Link: string) of object;

  TWordAction = (waNone, waSelect, waColumn, waRow, waPicture);

  TWordView = class(TCustomControl)
  private
    FAction: TWordAction;
    FBlink: TTimer;
    FBlinkOn: Boolean;
    FClicks: Integer;
    { What was copied here, with its look, and the text that the clipboard has for it }
    FClip, FClipText: string;
    FDocument: TWordDocument;
    { The OpenDocument text that the document was made from, or nil }
    FBridge: TOdtBridge;
    { Where a line of a table, or the corner of a picture, is pulled to: on the page }
    FDragX, FDragY: Double;
    FDragPage: Integer;
    FDragTable: TWordTable;
    FDragIndex: Integer;
    FDragStart: Double;
    { The corners and sides from the top left one, clockwise }
    FHandle: Integer;
    FHorzBar, FVertBar: TScrollBar;
    FLastClick: QWord;
    FLastPoint: TPoint;
    { The page with the caret, which a header is on many of }
    FPage: Integer;
    FPages: TWordPages;
    { What is painted on, while it is painted }
    FClips: TGraphicsContext;
    FPainter: TWordPainter;
    FPicture: TWordArea;
    FPlacing: Boolean;
    FReadOnly: Boolean;
    FScale: Double;
    FScrollX, FScrollY: Integer;
    FTops: array of Double;
    FContentWidth, FContentHeight: Double;
    FHasWantedX: Boolean;
    FWantedX: Double;
    FOnChange, FOnZoom: TNotifyEvent;
    FOnLink: TWordLinkEvent;
    { Takes the document over. The one before goes, and the file it came from. }
    procedure Adopt(ADocument: TWordDocument);
    procedure LoadOdt(const Data: TBytes);
    function OdtBytes(Losses: TStrings): TBytes;
    procedure BlinkTimer(Sender: TObject);
    procedure ScrollBarChanged(Sender: TObject);
    procedure DocumentChanged(Sender: TObject);
    function NewBar(Kind: TScrollBarKind): TScrollBar;
    procedure PlacePages;
    procedure ShowBars;
    procedure SetScale(Value: Double);
    procedure SetScrollY(Value: Integer);
    procedure SetScrollX(Value: Integer);
    function GetShowsChanges: Boolean;
    procedure SetShowsChanges(Value: Boolean);
    function GetCurrentPage: Integer;
    function PixelsPerPoint: Double;
    function PageLeft(Page: Integer): Double;
    function RoomWidth: Integer;
    function RoomHeight: Integer;
    { The page at a point, and the point on it }
    function PageAt(X, Y: Integer; out PageX, PageY: Double): Integer;
    function ItemsOf(Page: Integer): TWordItemList;
    { The line of a table that can be pulled there }
    function EdgeAt(Page: Integer; X, Y: Double; out Item: TWordItem; out IsColumn: Boolean;
      out Index: Integer): Boolean;
    function DrawingItemAt(Page: Integer; X, Y: Double; out Item: TWordItem): Boolean;
    { The picture that is selected, on the page }
    function FindPicture(out Page: Integer; out Area: TWordArea): Boolean;
    function HandleAt(X, Y: Integer): Integer;
    procedure MoveCaret(const Place: TWordPlace; Selecting: Boolean);
    procedure MoveLines(Down: Boolean; Count: Integer; Selecting: Boolean);
    procedure EnterStory(Page: Integer; X, Y: Double);
    procedure FinishDrag;
    procedure PressTab(Back: Boolean);
    procedure DrawHandles(Canvas: TVectorCanvas);
    procedure DrawHeadLabels(Canvas: TVectorCanvas; Page: Integer);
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
    procedure LoadFromBytes(const Data: TBytes);
    { An OpenDocument text when the name ends with .odt }
    procedure LoadFromFile(const FileName: string);
    { Writes to a file next to it first, so that the old one stays when this fails }
    { An OpenDocument text when the name ends with .odt. What was in such a file and was not touched
      stays as it was there. }
    procedure SaveToFile(const FileName: string);
    { What an OpenDocument text would not have of this document: see WriteOdt }
    procedure ListLosses(Losses: TStrings);
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    { As text, without the look that it had }
    procedure PastePlain;
    { Puts a picture into the text, no wider than the room for it }
    procedure InsertPictureFile(const FileName: string);
    function PlaceAt(X, Y: Integer): TWordPlace;
    { Where the caret would stand, on the control }
    function CaretRect(const Place: TWordPlace): TRect;
    procedure ShowCaret;
    { The place in the text at the top }
    procedure ScrollTo(const Place: TWordPlace);
    { Goes to the header or the footer of the page with the caret, and back to the text }
    procedure EditHeader(IsHeader: Boolean);
    procedure CloseHeader;
    function InHeader: Boolean;
    procedure Draw(ACanvas: TVectorCanvas; AWidth, AHeight: Double);
    { A page for the printer. A point is one unit. }
    procedure DrawPage(ACanvas: TVectorCanvas; Page: Integer);
    procedure Zoom(Factor: Double);
    { As large as the width of the control allows }
    procedure ZoomToWidth;
    function PageCount: Integer;
    { Of the page with the caret, from 0 }
    property CurrentPage: Integer read GetCurrentPage;
    property Document: TWordDocument read FDocument;
    property Pages: TWordPages read FPages;
    { 1 is the size on paper. }
    property Scale: Double read FScale write SetScale;
    property ScrollX: Integer read FScrollX write SetScrollX;
    property ScrollY: Integer read FScrollY write SetScrollY;
    { Shows what was deleted, and marks what is new }
    property ShowsChanges: Boolean read GetShowsChanges write SetShowsChanges;
  published
    property Align;
    property Anchors;
    property Enabled;
    property PopupMenu;
    property ReadOnly: Boolean read FReadOnly write FReadOnly default False;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The document, or what is selected in it, has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { A link was clicked with Command }
    property OnLink: TWordLinkEvent read FOnLink write FOnLink;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

implementation

uses
  DateUtils, Math, System.UITypes, Vcl.Forms, Vcl.Clipbrd, Office.Ui, Office.Odt.Writer;

const
  { In pixels, whatever the scale is }
  PageGap = 16;
  PageMargin = 24;
  SelectionColor = TColor($F2C9C5);
  QuietSelection = TColor($E6E2E0);
  MaxPictureFile = 20 * 1024 * 1024;
  HandleSize = 8;

{ TWordView }

constructor TWordView.Create(AOwner: TComponent);
begin
  FScale := 1;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  Cursor := crIBeam;
  FHorzBar := NewBar(sbHorizontal);
  FVertBar := NewBar(sbVertical);
  FBlink := TTimer.Create(Self);
  FBlink.Interval := 530;
  FBlink.Enabled := False;
  FBlink.OnTimer := BlinkTimer;
  SetBounds(0, 0, 640, 480);
  NewDocument;
end;

destructor TWordView.Destroy;
begin
  if FDocument <> nil then
    FDocument.OnChange := nil;
  inherited Destroy;
  FPainter.Free;
  FPages.Free;
  FDocument.Free;
  FBridge.Free;
end;

function TWordView.NewBar(Kind: TScrollBarKind): TScrollBar;
begin
  Result := TScrollBar.Create(Self);
  Result.Kind := Kind;
  Result.Visible := False;
  Result.SmallChange := 40;
  Result.Cursor := crArrow;
  Result.OnChange := ScrollBarChanged;
  InsertInternal(Result);
end;

{ Files }

procedure TWordView.Adopt(ADocument: TWordDocument);
var
  Shows: Boolean;
begin
  Shows := (FPages = nil) or FPages.Liner.ShowsChanges;
  FPainter.Free;
  FPages.Free;
  if FDocument <> nil then
    FDocument.OnChange := nil;
  FDocument.Free;
  FreeAndNil(FBridge);
  FDocument := ADocument;
  FPages := TWordPages.Create(FDocument);
  FPages.Liner.ShowsChanges := Shows;
  FPainter := TWordPainter.Create(FPages);
  FPainter.ShowsGridlines := True;
  FAction := waNone;
  FTops := nil;
  FPage := 0;
  FScrollX := 0;
  FScrollY := 0;
  FHasWantedX := False;
  FDocument.OnChange := DocumentChanged;
  DocumentChanged(Self);
end;

procedure TWordView.NewDocument;
begin
  Adopt(TWordDocument.CreateNew);
end;

procedure TWordView.LoadFromBytes(const Data: TBytes);
begin
  Adopt(TWordDocument.Create(Data));
end;

function IsOdtName(const FileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(FileName), '.odt');
end;

procedure TWordView.LoadOdt(const Data: TBytes);
var
  Bridge: TOdtBridge;
begin
  Bridge := ReadOdt(Data, LocalTimeToUniversal(Now));
  try
    Adopt(TWordDocument.Create(Bridge.Bytes));
  except
    Bridge.Free;
    raise;
  end;
  FBridge := Bridge;
end;

function TWordView.OdtBytes(Losses: TStrings): TBytes;
begin
  Result := WriteOdt(FDocument, FBridge, LocalTimeToUniversal(Now), Losses);
end;

procedure TWordView.ListLosses(Losses: TStrings);
begin
  OdtBytes(Losses);
end;

procedure TWordView.LoadFromFile(const FileName: string);
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    if IsOdtName(FileName) then
      LoadOdt(Copy(Stream.Bytes, 0, Stream.Size))
    else
      LoadFromBytes(Copy(Stream.Bytes, 0, Stream.Size));
  finally
    Stream.Free;
  end;
end;

procedure TWordView.SaveToFile(const FileName: string);
var
  Stream: TFileStream;
  Data: TBytes;
  Fresh: string;
  Losses: TStringList;
begin
  if IsOdtName(FileName) then
  begin
    Losses := TStringList.Create;
    try
      Data := OdtBytes(Losses);
    finally
      Losses.Free;
    end;
  end
  else
    Data := FDocument.Save;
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
  FDocument.MarkSaved;
end;

{ Places }

{ Pixels for a point }
function TWordView.PixelsPerPoint: Double;
begin
  Result := FScale * 96 / 72;
end;

function TWordView.RoomWidth: Integer;
begin
  Result := ClientWidth;
  if (FVertBar <> nil) and FVertBar.Visible then
    Dec(Result, FVertBar.Width);
  Result := Max(60, Result);
end;

function TWordView.RoomHeight: Integer;
begin
  Result := ClientHeight;
  if (FHorzBar <> nil) and FHorzBar.Visible then
    Dec(Result, FHorzBar.Height);
  Result := Max(40, Result);
end;

function TWordView.PageLeft(Page: Integer): Double;
begin
  Result := (Max(RoomWidth, FContentWidth) - FPages[Page].Width * PixelsPerPoint) / 2 - FScrollX;
end;

procedure TWordView.PlacePages;
var
  I: Integer;
  Y: Double;
begin
  if FPlacing or (FPages = nil) or (csDestroying in ComponentState) then Exit;
  if FPages.Update then
    FTops := nil;
  if (FTops <> nil) and (Length(FTops) = FPages.Count) then Exit;
  SetLength(FTops, FPages.Count);
  Y := PageMargin;
  FContentWidth := 0;
  for I := 0 to FPages.Count - 1 do
  begin
    FTops[I] := Y;
    Y := Y + FPages[I].Height * PixelsPerPoint + PageGap;
    FContentWidth := Max(FContentWidth, FPages[I].Width * PixelsPerPoint);
  end;
  FContentWidth := FContentWidth + 2 * PageMargin;
  FContentHeight := Y - PageGap + PageMargin;
  FPage := EnsureRange(FPage, 0, FPages.Count - 1);
  ShowBars;
end;

procedure TWordView.ShowBars;
var
  Bar: Integer;
  NeedsVert, NeedsHorz: Boolean;

  procedure SetBar(Control: TScrollBar; Needs: Boolean; Content, Page: Integer;
    var Position: Integer);
  begin
    Position := EnsureRange(Position, 0, Max(0, Content - Page));
    Control.Visible := Needs;
    Control.PageSize := 0;
    Control.Max := Max(0, Content - 1);
    Control.PageSize := Max(1, Page);
    Control.LargeChange := Max(1, Page - 60);
    Control.Position := Position;
  end;

begin
  if FPlacing or (FVertBar = nil) then Exit;
  FPlacing := True;
  try
    Bar := Backend.ScrollBarSize;
    NeedsHorz := FContentWidth > ClientWidth;
    NeedsVert := FContentHeight > ClientHeight - Bar * Ord(NeedsHorz);
    NeedsHorz := FContentWidth > ClientWidth - Bar * Ord(NeedsVert);
    SetBar(FVertBar, NeedsVert, Ceil(FContentHeight), ClientHeight - Bar * Ord(NeedsHorz),
      FScrollY);
    SetBar(FHorzBar, NeedsHorz, Ceil(FContentWidth), ClientWidth - Bar * Ord(NeedsVert),
      FScrollX);
    FVertBar.SetBounds(ClientWidth - Bar, 0, Bar, RoomHeight);
    FHorzBar.SetBounds(0, ClientHeight - Bar, RoomWidth, Bar);
  finally
    FPlacing := False;
  end;
end;

procedure TWordView.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then Exit;
  FScrollX := FHorzBar.Position;
  FScrollY := FVertBar.Position;
  Invalidate;
end;

procedure TWordView.SetScrollY(Value: Integer);
begin
  PlacePages;
  Value := EnsureRange(Value, 0, Max(0, Ceil(FContentHeight) - RoomHeight));
  if Value = FScrollY then Exit;
  FScrollY := Value;
  FPlacing := True;
  FVertBar.Position := Value;
  FPlacing := False;
  Invalidate;
end;

procedure TWordView.SetScrollX(Value: Integer);
begin
  PlacePages;
  Value := EnsureRange(Value, 0, Max(0, Ceil(FContentWidth) - RoomWidth));
  if Value = FScrollX then Exit;
  FScrollX := Value;
  FPlacing := True;
  FHorzBar.Position := Value;
  FPlacing := False;
  Invalidate;
end;

procedure TWordView.SetScale(Value: Double);
var
  Middle: Double;
begin
  Value := EnsureRange(Value, 0.25, 5);
  if Abs(Value - FScale) < 0.001 then Exit;
  PlacePages;
  Middle := (FScrollY + RoomHeight / 2) / FScale;
  FScale := Value;
  FTops := nil;
  PlacePages;
  ScrollY := Round(Middle * FScale - RoomHeight / 2);
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TWordView.Zoom(Factor: Double);
begin
  Scale := FScale * Factor;
end;

procedure TWordView.ZoomToWidth;
begin
  PlacePages;
  Scale := (RoomWidth - 2 * PageMargin) / (FPages[CurrentPage].Width * 96 / 72);
end;

function TWordView.GetShowsChanges: Boolean;
begin
  Result := FPages.Liner.ShowsChanges;
end;

procedure TWordView.SetShowsChanges(Value: Boolean);
begin
  if Value = ShowsChanges then Exit;
  FPages.Liner.ShowsChanges := Value;
  FPages.Invalidate;
  Invalidate;
end;

function TWordView.PageCount: Integer;
begin
  PlacePages;
  Result := FPages.Count;
end;

function TWordView.GetCurrentPage: Integer;
var
  Box: TWordCaretBox;
begin
  PlacePages;
  if FPages.CaretBox(FDocument.Story, FDocument.Caret, FPage, Box) then
    FPage := Box.Page;
  Result := FPage;
end;

function TWordView.ItemsOf(Page: Integer): TWordItemList;
begin
  if InHeader then
    Result := FPages.HeadItems(Page)
  else
    Result := FPages[Page].Items;
end;

function TWordView.PageAt(X, Y: Integer; out PageX, PageY: Double): Integer;
begin
  PlacePages;
  Result := 0;
  while (Result < High(FTops)) and (Y + FScrollY >= FTops[Result + 1] - PageGap / 2) do
    Inc(Result);
  PageX := (X - PageLeft(Result)) / PixelsPerPoint;
  PageY := (Y + FScrollY - FTops[Result]) / PixelsPerPoint;
end;

function TWordView.PlaceAt(X, Y: Integer): TWordPlace;
var
  PageX, PageY: Double;
  Page: Integer;
begin
  Page := PageAt(X, Y, PageX, PageY);
  if InHeader and (FPages.HeadPart(FPages[Page], FDocument.Story.Kind = wtHeader) <>
    FDocument.Story.PartName) then
    Exit(FDocument.Caret);
  Result := FPages.PlaceAt(Page, PageX, PageY, FDocument.Story);
end;

function TWordView.CaretRect(const Place: TWordPlace): TRect;
var
  Box: TWordCaretBox;
  X: Double;
begin
  PlacePages;
  Result := Rect(0, 0, 0, 0);
  if not FPages.CaretBox(FDocument.Story, Place, FPage, Box) then Exit;
  FPage := Box.Page;
  X := Box.X;
  if FPainter.Typing.Text <> '' then
    X := X + FPages.Liner.WidthOf(FPages.Liner.PenOf(FDocument.CaretLook, True),
      FPainter.Typing.Text);
  Result := Bounds(Round(PageLeft(Box.Page) + X * PixelsPerPoint), Round(FTops[Box.Page] +
    Box.Y * PixelsPerPoint) - FScrollY, 2, Max(4, Round(Box.Height * PixelsPerPoint)));
end;

procedure TWordView.ShowCaret;
var
  R: TRect;
begin
  R := CaretRect(FDocument.Caret);
  if (R.Bottom <= R.Top) or (ClientHeight <= 0) then Exit;
  if R.Top < 24 then
    ScrollY := FScrollY + R.Top - 24
  else if R.Bottom > RoomHeight - 32 then
    ScrollY := FScrollY + R.Bottom - RoomHeight + 32;
  if FHorzBar.Visible then
    if R.Left < 16 then
      ScrollX := FScrollX + R.Left - 40
    else if R.Left > RoomWidth - 16 then
      ScrollX := FScrollX + R.Left - RoomWidth + 40;
end;

procedure TWordView.ScrollTo(const Place: TWordPlace);
var
  R: TRect;
begin
  R := CaretRect(Place);
  if R.Bottom > R.Top then
    ScrollY := FScrollY + R.Top - 40;
end;

{ Headers }

function TWordView.InHeader: Boolean;
begin
  Result := FDocument.Story.Kind in [wtHeader, wtFooter];
end;

procedure TWordView.EditHeader(IsHeader: Boolean);
var
  Page: TWordPage;
begin
  if FReadOnly then Exit;
  PlacePages;
  Page := FPages[CurrentPage];
  if Page.IsBlank then Exit;
  FDocument.Enter(FDocument.OpenHeader(Page.Section, IsHeader, FPages.HeaderKind(Page)));
  ShowCaret;
end;

procedure TWordView.CloseHeader;
var
  Page: Integer;
begin
  if not InHeader then Exit;
  Page := FPage;
  FDocument.Enter(FDocument.Body);
  PlacePages;
  { The caret stays on the page. }
  if (Page < FPages.Count) and (FPages[Page].LastPara >= FPages[Page].FirstPara) then
    MoveCaret(FPages.PlaceAt(Page, 0, FPages[Page].BodyTop, FDocument.Body), False);
end;

{ The part of the page that was clicked gets the caret. A header needs two clicks. }
procedure TWordView.EnterStory(Page: Integer; X, Y: Double);
var
  Story: TWordStory;
  Shown: TWordPage;
  IsHead: Boolean;
begin
  Shown := FPages[Page];
  FPage := Page;
  IsHead := (Y < Shown.BodyTop) or (Y > Shown.BodyBottom);
  Story := FPages.StoryAt(Page, X, Y);
  if IsHead and not (Story.Kind in [wtFootnote, wtEndnote]) then
  begin
    if ((FClicks = 2) or InHeader) and not FReadOnly and not Shown.IsBlank then
    begin
      if (FClicks = 2) or (Story.Kind in [wtHeader, wtFooter]) then
        FDocument.Enter(FDocument.OpenHeader(Shown.Section, Y < Shown.BodyTop,
          FPages.HeaderKind(Shown)));
      PlacePages;
      Exit;
    end;
    Story := FDocument.Body;
  end;
  if InHeader and (FClicks < 2) then Exit;
  FDocument.Enter(Story);
end;

{ Tables and pictures }

function TWordView.EdgeAt(Page: Integer; X, Y: Double; out Item: TWordItem;
  out IsColumn: Boolean; out Index: Integer): Boolean;
var
  List: TWordItemList;
  I: Integer;
  Near: Double;
begin
  Result := False;
  List := ItemsOf(Page);
  Near := 3 / PixelsPerPoint;
  for I := 0 to List.Count - 1 do
  begin
    if List[I].Kind <> wiCell then Continue;
    Item := List[I];
    if Item.Story <> FDocument.Story then Continue;
    if (Y >= Item.Y - Near) and (Y <= Item.Y + Item.Height + Near) then
      if Abs(X - Item.X - Item.Width) <= Near then
      begin
        IsColumn := True;
        Index := Item.Cell.Col + Item.Cell.Span - 1;
        Exit(True);
      end;
    if (X > Item.X + Near) and (X < Item.X + Item.Width - Near) and
      (Abs(Y - Item.Y - Item.Height) <= Near) then
    begin
      IsColumn := False;
      Index := Item.Cell.Row + Max(1, Item.Cell.RowSpan) - 1;
      Exit(True);
    end;
  end;
end;

function TWordView.DrawingItemAt(Page: Integer; X, Y: Double; out Item: TWordItem): Boolean;
var
  List: TWordItemList;
  I: Integer;
begin
  Result := False;
  List := ItemsOf(Page);
  { The one on top }
  for I := List.Count - 1 downto 0 do
    if (List[I].Kind = wiDrawing) and (List[I].Story = FDocument.Story) and
      (X >= List[I].X) and (X <= List[I].X + List[I].Width) and (Y >= List[I].Y) and
      (Y <= List[I].Y + List[I].Height) then
    begin
      Item := List[I];
      Exit(True);
    end;
end;

function TWordView.FindPicture(out Page: Integer; out Area: TWordArea): Boolean;
var
  First, Behind: TWordPlace;
  List: TWordItemList;
  I: Integer;
begin
  Result := False;
  if not FDocument.HasSelection then Exit;
  First := FDocument.SelectionStart;
  Behind := FDocument.SelectionEnd;
  if (First.Para <> Behind.Para) or (Behind.Offset - First.Offset <> Length(ObjectSign)) or
    (FDocument.DrawingAt(First) = nil) then Exit;
  Page := CurrentPage;
  List := ItemsOf(Page);
  for I := 0 to List.Count - 1 do
    if (List[I].Kind = wiDrawing) and (List[I].Story = FDocument.Story) and
      (List[I].Para = First.Para) and (List[I].Drawing.Start = First.Offset) then
    begin
      Area.X := List[I].X;
      Area.Y := List[I].Y;
      Area.Width := List[I].Width;
      Area.Height := List[I].Height;
      Exit(True);
    end;
end;

const
  { Where the handles are, as a part of the width and of the height }
  HandlePlaces: array[0..7, 0..1] of Double = ((0, 0), (0.5, 0), (1, 0), (1, 0.5), (1, 1),
    (0.5, 1), (0, 1), (0, 0.5));

function TWordView.HandleAt(X, Y: Integer): Integer;
var
  Page, I: Integer;
  Area: TWordArea;
begin
  Result := -1;
  if FReadOnly or not FindPicture(Page, Area) then Exit;
  for I := 0 to 7 do
    if (Abs(X - PageLeft(Page) - (Area.X + Area.Width * HandlePlaces[I, 0]) * PixelsPerPoint) <=
      HandleSize) and (Abs(Y + FScrollY - FTops[Page] - (Area.Y + Area.Height *
      HandlePlaces[I, 1]) * PixelsPerPoint) <= HandleSize) then
      Exit(I);
end;

procedure TWordView.FinishDrag;
var
  Action: TWordAction;
begin
  Action := FAction;
  FAction := waNone;
  case Action of
    waColumn:
      if Abs(FDragX - FDragStart) >= 0.5 then
        MoveColumnEdge(FDocument, FDragTable, FDragIndex, Round((FDragX - FDragStart) * 20));
    waRow:
      if Abs(FDragY - FDragStart) >= 0.5 then
        SetRowHeight(FDocument, FDragTable, FDragIndex, Round(FDragY * 20));
    waPicture:
      if (Abs(FPicture.Width) > 1) and (Abs(FPicture.Height) > 1) then
        FDocument.ResizeDrawing(FDocument.SelectionStart, FPicture.Width, FPicture.Height);
  end;
  Invalidate;
end;

{ What happens }

procedure TWordView.DocumentChanged(Sender: TObject);
begin
  FBlinkOn := True;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TWordView.BlinkTimer(Sender: TObject);
begin
  FBlinkOn := not FBlinkOn;
  Invalidate;
end;

procedure TWordView.DoEnter;
begin
  inherited DoEnter;
  FBlinkOn := True;
  FBlink.Enabled := True;
  Invalidate;
end;

procedure TWordView.DoExit;
begin
  FBlink.Enabled := False;
  FBlinkOn := False;
  Invalidate;
  inherited DoExit;
end;

procedure TWordView.Resize;
begin
  inherited Resize;
  FTops := nil;
  Invalidate;
end;

function TWordView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200))
  else if ssShift in Shift then
    ScrollX := FScrollX - WheelDelta div 2
  else
    ScrollY := FScrollY - WheelDelta div 2;
  Result := True;
end;

function TWordView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Key = vkReturn) or (Key = vkTab);
end;

function TWordView.TextInputRect(out R: TRect): Boolean;
begin
  R := CaretRect(FDocument.Caret);
  Result := not FReadOnly;
end;

procedure TWordView.TextInput(const S: string);
begin
  if FReadOnly then Exit;
  FPainter.Typing := Default(TWordTyping);
  FHasWantedX := False;
  FDocument.InsertText(S);
  ShowCaret;
end;

{ Hangul that is still being put together stands at the caret, but is not in the document. }
procedure TWordView.TextComposition(const S: string);
begin
  if FReadOnly then Exit;
  if (S <> '') and FDocument.HasSelection then
    FDocument.DeleteSelection;
  FPainter.Typing.Text := S;
  FPainter.Typing.Story := FDocument.Story;
  FPainter.Typing.Place := FDocument.Caret;
  FBlinkOn := True;
  ShowCaret;
  Invalidate;
end;

procedure TWordView.CopyToClipboard;
begin
  if not FDocument.HasSelection then Exit;
  FClip := FDocument.CopyBlocks;
  FClipText := FDocument.SelectedText;
  { A picture alone has no text. Something must be there to know it again. }
  if FClipText = '' then
    FClipText := ' ';
  Clipboard.AsText := FClipText;
end;

procedure TWordView.CutToClipboard;
begin
  if not FDocument.HasSelection or FReadOnly then Exit;
  CopyToClipboard;
  FDocument.DeleteSelection;
  ShowCaret;
end;

procedure TWordView.PasteFromClipboard;
begin
  if FReadOnly then Exit;
  if (FClip <> '') and (Clipboard.AsText = FClipText) then
    FDocument.PasteBlocks(FClip)
  else
    FDocument.InsertText(AdjustLineBreaks(Clipboard.AsText, tlbsLF));
  ShowCaret;
end;

procedure TWordView.PastePlain;
begin
  if FReadOnly then Exit;
  FDocument.InsertText(AdjustLineBreaks(Clipboard.AsText, tlbsLF));
  ShowCaret;
end;

procedure TWordView.InsertPictureFile(const FileName: string);
var
  Stream: TBytesStream;
  Data: TBytes;
  Picture: TPicture;
  Width, Height, Room: Double;
  Page: TWordPage;
  Kind: string;
begin
  if FReadOnly then Exit;
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    if Stream.Size > MaxPictureFile then
      raise EWordFile.Create('그림 파일이 너무 큽니다');
    Data := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Stream.Free;
  end;
  Kind := GraphicExtension(Data);
  Picture := LoadGraphic(Data);
  if Picture = nil then
    raise EWordFile.Create('PNG, JPEG, BMP 그림만 넣을 수 있습니다');
  try
    Width := Picture.Width * 72 / 96;
    Height := Picture.Height * 72 / 96;
  finally
    Picture.Free;
  end;
  Page := FPages[CurrentPage];
  Room := Page.Right - Page.Left;
  if Width > Room then
  begin
    Height := Height * Room / Width;
    Width := Room;
  end;
  Room := Page.BodyBottom - Page.BodyTop - 20;
  if Height > Room then
  begin
    Width := Width * Room / Height;
    Height := Room;
  end;
  FDocument.InsertPicture(Data, Kind, Width, Height);
  ShowCaret;
end;

procedure TWordView.MoveCaret(const Place: TWordPlace; Selecting: Boolean);
begin
  if Selecting then
    FDocument.Select(FDocument.Anchor, Place)
  else
    FDocument.Select(Place, Place);
end;

procedure TWordView.MoveLines(Down: Boolean; Count: Integer; Selecting: Boolean);
var
  Box: TWordCaretBox;
  Place, Target: TWordPlace;
  I: Integer;
begin
  PlacePages;
  if not FPages.CaretBox(FDocument.Story, FDocument.Caret, FPage, Box) then Exit;
  if not FHasWantedX then
    FWantedX := Box.X;
  Place := FDocument.Caret;
  for I := 1 to Count do
  begin
    if not FPages.MoveLine(Place, Down, FWantedX, FPage, Target) then
    begin
      { There is no other line: to the start or the end. }
      if I = 1 then
        if Down then
          Target := FDocument.Place(Place.Para, MaxInt)
        else
          Target := WordPlace(0, 0)
      else
        Target := Place;
      Place := Target;
      Break;
    end;
    Place := Target;
  end;
  MoveCaret(Place, Selecting);
  FHasWantedX := True;
end;

procedure TWordView.PressTab(Back: Boolean);
var
  Cell: TWordCell;
begin
  Cell := FDocument.Story.CellOf(FDocument.Caret.Para);
  if Cell <> nil then
  begin
    if SelectNextCell(FDocument, not Back) or Back then Exit;
    InsertTableRow(FDocument, True);
    { From below the last cell to the first one of the new row }
    Cell := FDocument.Story.CellOf(FDocument.Caret.Para);
    if (Cell <> nil) and (Length(Cell.Table.Rows[Cell.Row].Cells) > 0) then
      MoveCaret(WordPlace(Cell.Table.Rows[Cell.Row].Cells[0].FirstPara, 0), False);
    Exit;
  end;
  if (FDocument.ListKind <> wlNone) and (Back or (FDocument.SelectionStart.Offset = 0)) then
    FDocument.ChangeLevel(1 - 2 * Ord(Back))
  else if not Back then
    FDocument.InsertText(#9);
end;

procedure TWordView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Selecting, Command, ByWord, IsUsed, KeepsX: Boolean;
  Lines: Integer;

  procedure ToEnd(Finish: Boolean);
  begin
    if Finish then
      MoveCaret(FDocument.Place(FDocument.Story.Count - 1, MaxInt), Selecting)
    else
      MoveCaret(WordPlace(0, 0), Selecting);
  end;

begin
  inherited KeyDown(Key, Shift);
  if Key = 0 then Exit;
  PlacePages;
  Selecting := ssShift in Shift;
  Command := Shift * [ssCtrl, ssMeta] <> [];
  { Mac: Option goes over words, and Command to the ends. Elsewhere Ctrl goes over words. }
  ByWord := (ssAlt in Shift) {$ifndef DARWIN} or Command {$endif};
  IsUsed := True;
  KeepsX := False;
  case Key of
    vkLeft, vkRight:
      if ByWord then
        MoveCaret(FDocument.NextWord(FDocument.Caret, Key = vkRight), Selecting)
      else if Command then
      begin
        if Key = vkLeft then
          MoveCaret(FPages.LineStart(FDocument.Caret), Selecting)
        else
          MoveCaret(FPages.LineEnd(FDocument.Caret), Selecting);
      end
      else if FDocument.HasSelection and not Selecting then
      begin
        if Key = vkLeft then
          MoveCaret(FDocument.SelectionStart, False)
        else
          MoveCaret(FDocument.SelectionEnd, False);
      end
      else
        MoveCaret(FDocument.NextPlace(FDocument.Caret, Key = vkRight), Selecting);
    vkUp, vkDown:
      if Command then
        ToEnd(Key = vkDown)
      else
      begin
        MoveLines(Key = vkDown, 1, Selecting);
        KeepsX := True;
      end;
    vkPrior, vkNext:
      begin
        Lines := Max(1, Trunc(RoomHeight / PixelsPerPoint / 18) - 2);
        MoveLines(Key = vkNext, Lines, Selecting);
        KeepsX := True;
      end;
    vkHome, vkEnd:
      if Command then
        ToEnd(Key = vkEnd)
      else if Key = vkHome then
        MoveCaret(FPages.LineStart(FDocument.Caret), Selecting)
      else
        MoveCaret(FPages.LineEnd(FDocument.Caret), Selecting);
    vkEscape:
      if FAction <> waNone then
      begin
        FAction := waNone;
        Invalidate;
      end
      else if InHeader then
        CloseHeader
      else if FDocument.HasSelection then
        MoveCaret(FDocument.Caret, False)
      else
        IsUsed := False;
  else
    IsUsed := False;
  end;
  if not IsUsed and not FReadOnly then
  begin
    IsUsed := True;
    case Key of
      vkBack:
        if (FDocument.Caret.Offset = 0) and not FDocument.HasSelection and
          (FDocument.ListKind <> wlNone) then
          { The first one takes the sign of the list away. }
          FDocument.SetList(wlNone)
        else
          FDocument.DeleteBack(ByWord);
      vkDelete: FDocument.DeleteForward(ByWord);
      vkReturn:
        if Command then
          FDocument.InsertBreak('page')
        else if Selecting then
          FDocument.InsertBreak('line')
        else if (FDocument.ListKind <> wlNone) and not FDocument.HasSelection and
          (FDocument.ParaText(FDocument.Caret.Para) = '') then
          { An empty line ends the list. }
          FDocument.SetList(wlNone)
        else
          FDocument.SplitParagraph;
      vkTab:
        if Command then
          IsUsed := False
        else
          PressTab(Selecting);
    else
      IsUsed := False;
    end;
  end;
  if not IsUsed and Command and not (ssAlt in Shift) then
  begin
    { The menu of a program may have these too, and then goes first. }
    IsUsed := True;
    case Key of
      Ord('A'): FDocument.SelectAll;
      Ord('C'): CopyToClipboard;
    else
      IsUsed := False;
    end;
    if not IsUsed and not FReadOnly then
    begin
      IsUsed := True;
      case Key of
        Ord('X'): CutToClipboard;
        Ord('V'):
          if Selecting then
            PastePlain
          else
            PasteFromClipboard;
        Ord('Z'):
          if Selecting then
            FDocument.Redo
          else
            FDocument.Undo;
        Ord('Y'): FDocument.Redo;
        Ord('B'): FDocument.ToggleText(wrBold);
        Ord('I'): FDocument.ToggleText(wrItalic);
        Ord('U'):
          if FDocument.CaretLook.Look.Underline <> '' then
            FDocument.FormatText([SetProp('w:u', ['w:val', 'none'])])
          else
            FDocument.FormatText([SetProp('w:u', ['w:val', 'single'])]);
      else
        IsUsed := False;
      end;
    end;
  end;
  if not KeepsX then
    FHasWantedX := False;
  if not IsUsed then Exit;
  Key := 0;
  ShowCaret;
end;

procedure TWordView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
const
  ClickTime = 450;
var
  Place, First, Last: TWordPlace;
  Now: QWord;
  PageX, PageY: Double;
  Page, Index, I: Integer;
  Item: TWordItem;
  IsColumn: Boolean;
  Link: string;
  List: TWordItemList;
begin
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  if (X >= RoomWidth) or (Y >= RoomHeight) then Exit;
  FHasWantedX := False;
  FBlinkOn := True;
  Page := PageAt(X, Y, PageX, PageY);
  if Button <> mbLeft then
  begin
    { The menu is for what is selected, when it was opened there. }
    Place := PlaceAt(X, Y);
    First := FDocument.SelectionStart;
    Last := FDocument.SelectionEnd;
    if (ComparePlaces(Place, First) < 0) or (ComparePlaces(Place, Last) > 0) then
      MoveCaret(Place, False);
    Exit;
  end;
  FHandle := HandleAt(X, Y);
  if FHandle >= 0 then
  begin
    FindPicture(FDragPage, FPicture);
    FDragX := FPicture.Width;
    FDragY := FPicture.Height;
    FAction := waPicture;
    Exit;
  end;
  if not FReadOnly and EdgeAt(Page, PageX, PageY, Item, IsColumn, Index) and
    CanChangeCells(Item.Cell.Table) then
  begin
    FDragPage := Page;
    FDragTable := Item.Cell.Table;
    FDragIndex := Index;
    FLastPoint := Point(X, Y);
    if IsColumn then
    begin
      FAction := waColumn;
      FDragStart := Item.X + Item.Width;
      FDragX := FDragStart;
    end
    else
    begin
      { The height of the last of its rows }
      FAction := waRow;
      FDragStart := Item.Height;
      List := ItemsOf(Page);
      for I := 0 to List.Count - 1 do
        if (List[I].Kind = wiCell) and (List[I].Cell.Table = FDragTable) and
          (List[I].Cell.Row = Index) and (List[I].Cell.RowSpan = 1) then
          FDragStart := List[I].Height;
      FDragY := FDragStart;
    end;
    Exit;
  end;
  Now := GetTickCount64;
  if (Now - FLastClick < ClickTime) and (Abs(X - FLastPoint.X) < 5) and
    (Abs(Y - FLastPoint.Y) < 5) then
    Inc(FClicks)
  else
    FClicks := 1;
  FLastClick := Now;
  FLastPoint := Point(X, Y);
  if not (ssShift in Shift) then
    EnterStory(Page, PageX, PageY);
  if DrawingItemAt(Page, PageX, PageY, Item) then
  begin
    FDocument.Select(WordPlace(Item.Para, Item.Drawing.Start), WordPlace(Item.Para,
      Item.Drawing.Start + Length(ObjectSign)));
    Exit;
  end;
  Place := PlaceAt(X, Y);
  if Shift * [ssMeta, ssCtrl] <> [] then
  begin
    Link := FDocument.LinkAt(Place);
    if Link <> '' then
    begin
      if Link[1] = '#' then
      begin
        if FDocument.BookmarkPlace(Copy(Link, 2, MaxInt), First) then
        begin
          FDocument.Enter(FDocument.Body);
          MoveCaret(First, False);
          ScrollTo(First);
        end;
      end
      else if Assigned(FOnLink) then
        FOnLink(Self, Link);
      Exit;
    end;
  end;
  case FClicks of
    1:
      begin
        MoveCaret(Place, ssShift in Shift);
        FAction := waSelect;
      end;
    2: FDocument.SelectWordAt(Place);
  else
    FDocument.Select(WordPlace(Place.Para, 0), FDocument.Place(Place.Para, MaxInt));
  end;
end;

procedure TWordView.MouseMove(Shift: TShiftState; X, Y: Integer);
const
  HandleCursors: array[0..7] of TCursor = (crSizeNWSE, crSizeNS, crSizeNESW, crSizeWE,
    crSizeNWSE, crSizeNS, crSizeNESW, crSizeWE);
var
  PageX, PageY, Factor: Double;
  Page, Index: Integer;
  Item: TWordItem;
  IsColumn: Boolean;
  Wanted: TCursor;
begin
  inherited MouseMove(Shift, X, Y);
  if (FAction <> waNone) and not (ssLeft in Shift) then
  begin
    FAction := waNone;
    Invalidate;
  end;
  case FAction of
    waSelect:
      begin
        if Y < 0 then
          ScrollY := FScrollY + Y div 2
        else if Y > RoomHeight then
          ScrollY := FScrollY + (Y - RoomHeight) div 2;
        MoveCaret(PlaceAt(X, EnsureRange(Y, 0, RoomHeight)), True);
        Exit;
      end;
    waColumn:
      begin
        FDragX := (X - PageLeft(FDragPage)) / PixelsPerPoint;
        Invalidate;
        Exit;
      end;
    waRow:
      begin
        FDragY := Max(1, FDragStart + (Y - FLastPoint.Y) / PixelsPerPoint);
        Invalidate;
        Exit;
      end;
    waPicture:
      begin
        PageX := (X - PageLeft(FDragPage)) / PixelsPerPoint - FPicture.X;
        PageY := (Y + FScrollY - FTops[FDragPage]) / PixelsPerPoint - FPicture.Y;
        { From the left or the top it grows as far as it is pulled away. }
        if HandlePlaces[FHandle, 0] = 0 then
          PageX := FDragX - PageX;
        if HandlePlaces[FHandle, 1] = 0 then
          PageY := FDragY - PageY;
        if Odd(FHandle) then
        begin
          if HandlePlaces[FHandle, 0] = 0.5 then
            FPicture.Height := Max(6, PageY)
          else
            FPicture.Width := Max(6, PageX);
        end
        else
        begin
          Factor := Max(0.05, Max(PageX / FDragX, PageY / FDragY));
          FPicture.Width := FDragX * Factor;
          FPicture.Height := FDragY * Factor;
        end;
        Invalidate;
        Exit;
      end;
  end;
  FLastPoint := Point(X, Y);
  if (FTops = nil) or (X >= RoomWidth) or (Y >= RoomHeight) then Exit;
  Page := PageAt(X, Y, PageX, PageY);
  Wanted := crIBeam;
  Index := HandleAt(X, Y);
  if Index >= 0 then
    Wanted := HandleCursors[Index]
  else if (PageX < 0) or (PageY < 0) or (PageX > FPages[Page].Width) or
    (PageY > FPages[Page].Height) then
    Wanted := crArrow
  else if not FReadOnly and EdgeAt(Page, PageX, PageY, Item, IsColumn, Index) then
  begin
    Wanted := crHSplit;
    if not IsColumn then
      Wanted := crVSplit;
  end
  else if DrawingItemAt(Page, PageX, PageY, Item) then
    Wanted := crArrow
  else if (Shift * [ssMeta, ssCtrl] <> []) and (FDocument.LinkAt(PlaceAt(X, Y)) <> '') then
    Wanted := crHandPoint;
  Cursor := Wanted;
end;

procedure TWordView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  if Button = mbLeft then
    FinishDrag;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ Drawing }

procedure TWordView.DrawHandles(Canvas: TVectorCanvas);
var
  Page, I: Integer;
  Area: TWordArea;
  Left, Top: Double;
begin
  if not FindPicture(Page, Area) then Exit;
  if FAction = waPicture then
  begin
    Area := FPicture;
    { The other side stays. }
    if HandlePlaces[FHandle, 0] = 0 then
      Area.X := Area.X + FDragX - Area.Width;
    if HandlePlaces[FHandle, 1] = 0 then
      Area.Y := Area.Y + FDragY - Area.Height;
  end;
  Left := PageLeft(Page) + Area.X * PixelsPerPoint;
  Top := FTops[Page] - FScrollY + Area.Y * PixelsPerPoint;
  DrawBox(Canvas, Left, Top, Area.Width * PixelsPerPoint, Area.Height * PixelsPerPoint, 0, clNone, UiAccent);
  if FReadOnly then Exit;
  for I := 0 to 7 do
    DrawBox(Canvas, Left + Area.Width * PixelsPerPoint * HandlePlaces[I, 0] - HandleSize / 2,
      Top + Area.Height * PixelsPerPoint * HandlePlaces[I, 1] - HandleSize / 2, HandleSize, HandleSize,
      2, UiSurface, UiAccent);
end;

{ Says which header is open }
procedure TWordView.DrawHeadLabels(Canvas: TVectorCanvas; Page: Integer);
const
  Names: array[TWordHeaderKind] of string = ('', '첫 쪽 ', '짝수 쪽 ');
var
  Shown: TWordPage;
  Left, Top, Bottom, Wide: Double;

  procedure Mark(Y: Double; const Name: string);
  var
    Path: TVectorPath;
    Text: string;
    Shift: Double;
  begin
    Path := TVectorPath.Create;
    try
      Path.MoveTo(Left, Y);
      Path.LineTo(Left + Wide, Y);
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := UiBorderStrong;
      Canvas.StrokeWidth := 1;
      Canvas.SetDash([4, 3]);
      Canvas.DrawPath(Path);
      Canvas.SetDash([]);
    finally
      Path.Free;
    end;
    Text := Names[FPages.HeaderKind(Shown)] + Name;
    Shift := 0;
    if Name <> '머리글' then
      Shift := -20;
    DrawBox(Canvas, Left + 8, Y + Shift, 16 + Length(UTF8Decode(Text)) * 11, 20, 4,
      UiAccentSoft);
    DrawLabel(Canvas, Left + 16, Y + Shift + 10, Text, 11, UiAccentDark);
  end;

begin
  Shown := FPages[Page];
  if Shown.IsBlank then Exit;
  Left := PageLeft(Page);
  Wide := Shown.Width * PixelsPerPoint;
  Top := FTops[Page] - FScrollY + Shown.BodyTop * PixelsPerPoint;
  Bottom := FTops[Page] - FScrollY + Shown.BodyBottom * PixelsPerPoint;
  Mark(Top - 2, '머리글');
  Mark(Bottom + 2, '바닥글');
end;

procedure TWordView.Draw(ACanvas: TVectorCanvas; AWidth, AHeight: Double);
var
  I: Integer;
  Left, Top, Wide, Tall: Double;
begin
  PlacePages;
  ACanvas.Scale := 1;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  DrawBox(ACanvas, 0, 0, AWidth, AHeight, 0, UiCanvas);
  FPainter.SelectionColor := SelectionColor;
  if not Focused then
    FPainter.SelectionColor := QuietSelection;
  for I := 0 to FPages.Count - 1 do
  begin
    Left := PageLeft(I);
    Top := FTops[I] - FScrollY;
    Wide := FPages[I].Width * PixelsPerPoint;
    Tall := FPages[I].Height * PixelsPerPoint;
    if (Top > AHeight) or (Top + Tall < 0) then Continue;
    { A shadow around it }
    ACanvas.Scale := 1;
    ACanvas.OffsetX := 0;
    ACanvas.OffsetY := 0;
    DrawBox(ACanvas, Left - 1, Top - 1, Wide + 2, Tall + 3, 1, TColor($D2D2D2));
    DrawBox(ACanvas, Left, Top, Wide, Tall, 0, clWhite);
    ACanvas.Scale := PixelsPerPoint;
    ACanvas.OffsetX := Left;
    ACanvas.OffsetY := Top;
    if FClips <> nil then
    begin
      { A picture can go beyond the edge of the paper. }
      FClips.SaveState;
      FClips.ClipRect(Rect(Floor(Left), Floor(Top), Ceil(Left + Wide), Ceil(Top + Tall)));
    end;
    try
      FPainter.DrawPage(ACanvas, I, not InHeader, InHeader);
    finally
      if FClips <> nil then
        FClips.RestoreState;
    end;
    ACanvas.Scale := 1;
    ACanvas.OffsetX := 0;
    ACanvas.OffsetY := 0;
    if InHeader then
      DrawHeadLabels(ACanvas, I);
    if (FAction = waColumn) and (FDragPage = I) then
      DrawBox(ACanvas, Left + FDragX * PixelsPerPoint, Max(0, Top), 1, Min(AHeight, Tall), 0, UiAccent);
    if (FAction = waRow) and (FDragPage = I) then
      DrawBox(ACanvas, Left, FLastPoint.Y + (FDragY - FDragStart) * PixelsPerPoint, Wide, 1, 0,
        UiAccent);
  end;
  DrawHandles(ACanvas);
end;

procedure TWordView.DrawPage(ACanvas: TVectorCanvas; Page: Integer);
begin
  PlacePages;
  FPainter.SelectionColor := clNone;
  FPainter.ShowsGridlines := False;
  try
    FPainter.DrawPage(ACanvas, Page);
  finally
    FPainter.ShowsGridlines := True;
  end;
end;

procedure TWordView.Paint;
var
  Drawing: TVectorCanvas;
  R: TRect;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  FClips := Canvas.Context;
  try
    Draw(Drawing, ClientWidth, ClientHeight);
    if Focused and FBlinkOn and not FDocument.HasSelection then
    begin
      R := CaretRect(FDocument.Caret);
      if R.Bottom > R.Top then
        DrawBox(Drawing, R.Left, R.Top, Max(1, 1.5 * FScale), R.Bottom - R.Top, 0, UiText);
    end;
  finally
    FClips := nil;
    Drawing.Free;
  end;
end;

end.
