{ Shows a slide of a presentation and lets the user edit it, and shows all slides in a row next to
  it. }
unit Office.SlideView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Contnrs, Vcl.Backend, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.Menus, Vcl.VectorGraphics, Office.Slide.Shapes, Office.Slide.Theme,
  Office.Slide.Reader, Office.Slide.Text, Office.Slide.Scene, Office.Slide.Document,
  Office.Slide.Canvas, Office.Slide.Paint, Office.Slide.Picture, Office.Slide.Caret;

type
  TSlideLinkEvent = procedure(Sender: TObject; const Link: string) of object;

  TSlideAction = (saNone, saWait, saMove, saResize, saRotate, saAdjust, saLineEnd, saBand, saText,
    saInsert, saColumn, saRow);

  { An item as it was before the mouse began to pull it }
  TPulledItem = record
    Item: TSlideItem;
    X, Y, Width, Height, Rotation: Double;
    FlipH, FlipV: Boolean;
    Adjusts: TSlideAdjusts;
    ColumnWidths, RowHeights: TDoubles;
  end;

  TSlideView = class(TCustomControl)
  private
    FAction: TSlideAction;
    FBlink: TTimer;
    FBlinkOn: Boolean;
    FClicks: Integer;
    FDocument: TSlideDocument;
    FDrawer: TSlideDrawer;
    FMetrics, FOwnMetrics: TSlideMetrics;
    FFits: Boolean;
    { Lines that show what an item is level with. Upright ones, and level ones }
    FGuideX, FGuideY: Double;
    FHandle: Integer;
    FHasWantedX: Boolean;
    FHorzBar, FVertBar: TScrollBar;
    { What the next pull of the mouse makes: the name of a shape, or text }
    FInsertKind: string;
    FLastClick: QWord;
    FLastPoint: TPoint;
    FPlacing: Boolean;
    FPulled: array of TPulledItem;
    { The page that they are on }
    FPulledMark: Integer;
    { Where the mouse went down and where it is, on the slide }
    FStartX, FStartY, FNowX, FNowY: Double;
    FReadOnly: Boolean;
    FScale: Double;
    FScene: TScene;
    FSceneKey: string;
    FScrollX, FScrollY: Integer;
    FTyping: string;
    FWantedX, FWantedY: Double;
    FOnChange, FOnZoom, FOnInserted: TNotifyEvent;
    FOnLink: TSlideLinkEvent;
    procedure Adopt(ADocument: TSlideDocument);
    procedure BlinkTimer(Sender: TObject);
    procedure DocumentChanged(Sender: TObject);
    procedure ScrollBarChanged(Sender: TObject);
    function NewBar(Kind: TScrollBarKind): TScrollBar;
    procedure SetInsertKind(const Value: string);
    procedure SetMetrics(Value: TSlideMetrics);
    procedure SetScale(Value: Double);
    procedure SetScrollX(Value: Integer);
    procedure SetScrollY(Value: Integer);
    function RoomWidth: Integer;
    function RoomHeight: Integer;
    function SlideWidth: Double;
    function SlideHeight: Double;
    procedure Place;
    { The text that is shown: with what is being typed, and hints in empty places }
    procedure ShownBody(Item: TSlideItem; Row, Cell: Integer; var Body: TSlideBody);
    procedure DropScene;
    function Origin(Vertical: Boolean): Double;
    procedure ToSlide(X, Y: Integer; out SlideX, SlideY: Double);
    procedure ToView(var X, Y: Double);
    { The text of a place, and what leads from the text to the view and back }
    function LayoutOf(const APlace: TTextPlace; out Node: TSceneNode; out Layout: TTextLayout;
      out CellX, CellY: Double): Boolean;
    procedure TextToSlide(Node: TSceneNode; CellX, CellY: Double; var X, Y: Double);
    procedure SlideToText(Node: TSceneNode; CellX, CellY: Double; var X, Y: Double);
    function Mirrors(Node: TSceneNode; Vertical: Boolean): Boolean;
    function IsHit(Node: TSceneNode; X, Y: Double): Boolean;
    function NodeAt(X, Y: Double): TSceneNode;
    { The item in a group that is selected already }
    function InnerAt(Node: TSceneNode; X, Y: Double): TSceneNode;
    function SelectedNode: TSceneNode;
    { The points of the handles on the slide, x and y in turn. The last one turns the item. }
    function HandlesOf(Node: TSceneNode): TDoubles;
    function AdjustsOf(Node: TSceneNode): TDoubles;
    function HandleAt(X, Y: Integer; out Action: TSlideAction): Integer;
    function TableEdgeAt(X, Y: Double; out Node: TSceneNode; out Index: Integer;
      out IsColumn: Boolean): Boolean;
    function CellAt(Node: TSceneNode; X, Y: Double; out Row, Cell: Integer): Boolean;
    { From the slide to the space that the frame of the item is in }
    procedure ToFrame(Node: TSceneNode; var X, Y: Double);
    procedure KeepItems;
    procedure PutBack;
    procedure Pull(Shift: TShiftState);
    procedure PullMove(Shift: TShiftState);
    procedure PullSize(Shift: TShiftState);
    procedure PullTurn(Shift: TShiftState);
    procedure PullLine(Shift: TShiftState);
    procedure PullEdge;
    procedure FinishPull(Shift: TShiftState);
    procedure FinishInsert;
    { Finds an edge or a middle near this one. Returns how far it is. }
    function Snap(const Values: array of Double; Vertical: Boolean; out Line: Double): Double;
    procedure SelectWord(const APlace: TTextPlace);
    procedure MoveCaret(const APlace: TTextPlace; Selecting: Boolean);
    procedure MoveLines(Down, Selecting: Boolean);
    procedure MoveToEdge(ToEnd, Selecting: Boolean);
    procedure PressTab(Back: Boolean);
    procedure SelectNext(Back: Boolean);
    procedure TextKey(var Key: Word; Shift: TShiftState);
    procedure ItemKey(var Key: Word; Shift: TShiftState);
    procedure CommandKey(var Key: Word; Shift: TShiftState);
    procedure DrawPolygon(Canvas: TVectorCanvas; const Points: array of Double; Fill, Line: TColor;
      Width: Double = 1; Closed: Boolean = True);
    procedure DrawFrame(Canvas: TVectorCanvas; Node: TSceneNode; Color: TColor);
    procedure DrawChrome(Canvas: TVectorCanvas);
    procedure DrawSelection(Canvas: TSlideCanvas);
    procedure DrawCaret(Canvas: TVectorCanvas);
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
    procedure LoadFromFile(const FileName: string);
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    { In the middle of the slide, no larger than most of it }
    procedure InsertPictureFile(const FileName: string);
    procedure InsertTable(Rows, Cols: Integer);
    { Puts the caret at the end of the text of the item that is selected }
    function EditText: Boolean;
    { The place in a text at a point of the control }
    function PlaceAt(X, Y: Integer; out APlace: TTextPlace): Boolean;
    function CaretRect(const APlace: TTextPlace): TRect;
    { The four corners of an item on the control. False when it is not shown. }
    function ItemRect(const Path: TNodePath; out R: TRect): Boolean;
    { Where the middle of a handle is: 0 to 7 from the upper left corner on clockwise, and 8 for
      the one that turns }
    function HandlePoint(Index: Integer): TPoint;
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
    { As the view shows it now. Belongs to the view }
    function Scene: TScene;
    procedure Zoom(Factor: Double);
    { As large as the control allows, also when that changes }
    procedure ZoomToFit;
    procedure GoToSlide(Index: Integer);
    property Document: TSlideDocument read FDocument;
    property Drawer: TSlideDrawer read FDrawer;
    { For tests. The view measures with the fonts of the system otherwise. }
    property Metrics: TSlideMetrics read FMetrics write SetMetrics;
    property Fits: Boolean read FFits;
    property InsertKind: string read FInsertKind write SetInsertKind;
    { 1 is 96 pixels for an inch. }
    property Scale: Double read FScale write SetScale;
    property ScrollX: Integer read FScrollX write SetScrollX;
    property ScrollY: Integer read FScrollY write SetScrollY;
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
    { InsertKind is empty again. }
    property OnInserted: TNotifyEvent read FOnInserted write FOnInserted;
    property OnKeyDown;
    { A link was clicked with Command }
    property OnLink: TSlideLinkEvent read FOnLink write FOnLink;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

  { All slides as small pictures below each other }
  TSlideStrip = class(TCustomControl)
  private
    FBar: TScrollBar;
    { The pictures by the names of the slides }
    FPictures: TStringList;
    { The slide that the mouse pulls, and between which it would go }
    FFrom, FDrop: Integer;
    FPulling: Boolean;
    FScrollY: Integer;
    FStart: Integer;
    FShown: Integer;
    FTimer: TTimer;
    FView: TSlideView;
    procedure ScrollBarChanged(Sender: TObject);
    procedure TimerDone(Sender: TObject);
    procedure SetScrollY(Value: Integer);
    procedure Place;
    function PictureOf(Index: Integer): TBitmap;
  protected
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Something about the slides is different now. }
    procedure SlidesChanged;
    { Forgets the pictures, for another document }
    procedure Clear;
    function RectOf(Index: Integer): TRect;
    { The slide at a height, or -1 }
    function SlideAt(Y: Integer): Integer;
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
    property ScrollY: Integer read FScrollY write SetScrollY;
    property View: TSlideView read FView write FView;
  published
    property Align;
    property PopupMenu;
    property Visible;
  end;

{ What stands in an empty place of a slide }
function HolderHint(const Holder: string): string;

implementation

uses
  Math, System.UITypes, Vcl.Clipbrd, Office.Ui, Office.Slide.Nodes, Office.Slide.Adjust;

const
  { In pixels, whatever the scale is }
  SlideMargin = 28;
  HandleSize = 8;
  TurnDistance = 26;
  SnapDistance = 6;
  SelectColor = UiAccent;
  AdjustColor = TColor($00C0FF);
  TextSelection = $4D4338CA;
  HintColor = $FF8A8A8A;
  { How far an arrow key moves an item }
  NudgeStep = 9.6;
  DefaultShapeSize = 144;
  ClickTime = 450;
  MaxPictureFile = 20 * 1024 * 1024;
  { Of the row of slides }
  StripMargin = 10;
  StripGap = 12;
  { Room for the number of a slide }
  StripNumbers = 20;
  HandleParts: array[0..7, 0..1] of Double = ((0, 0), (0.5, 0), (1, 0), (1, 0.5), (1, 1),
    (0.5, 1), (0, 1), (0, 0.5));

var
  { What was copied from a presentation, and the text that the clipboard has for it. One for all
    documents, so that items can go from one to another. }
  ClipItems, ClipText: string;

function HolderHint(const Holder: string): string;
begin
  if (Holder = 'title') or (Holder = 'ctrTitle') then
    Result := '제목을 추가하려면 클릭'
  else if Holder = 'subTitle' then
    Result := '부제목을 추가하려면 클릭'
  else if (Holder = '') or (Holder = 'dt') or (Holder = 'ftr') or (Holder = 'sldNum') or
    (Holder = 'hdr') then
    Result := ''
  else
    Result := '텍스트를 추가하려면 클릭';
end;

{ Also lines with arrows, which a file has no presets for }
function IsLineKind(const Kind: string): Boolean;
begin
  Result := IsConnectorPreset(Kind) or (Pos('lineArrow', Kind) = 1);
end;

{ TSlideView }

constructor TSlideView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FFits := True;
  FGuideX := Unset;
  FGuideY := Unset;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FOwnMetrics := TScreenMetrics.Create;
  FMetrics := FOwnMetrics;
  FHorzBar := NewBar(sbHorizontal);
  FVertBar := NewBar(sbVertical);
  FBlink := TTimer.Create(Self);
  FBlink.Interval := 530;
  FBlink.Enabled := False;
  FBlink.OnTimer := BlinkTimer;
  SetBounds(0, 0, 800, 600);
  NewDocument;
end;

destructor TSlideView.Destroy;
begin
  if FDocument <> nil then
    FDocument.OnChange := nil;
  inherited Destroy;
  FScene.Free;
  FDrawer.Free;
  FDocument.Free;
  FOwnMetrics.Free;
end;

function TSlideView.NewBar(Kind: TScrollBarKind): TScrollBar;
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

procedure TSlideView.Adopt(ADocument: TSlideDocument);
begin
  DropScene;
  FreeAndNil(FDrawer);
  if FDocument <> nil then
    FDocument.OnChange := nil;
  FDocument.Free;
  FDocument := ADocument;
  FDocument.Metrics := FMetrics;
  FDrawer := TSlideDrawer.Create(FDocument, FMetrics);
  FAction := saNone;
  FPulled := nil;
  FInsertKind := '';
  FTyping := '';
  FScrollX := 0;
  FScrollY := 0;
  FFits := True;
  FDocument.OnChange := DocumentChanged;
  DocumentChanged(Self);
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TSlideView.SetMetrics(Value: TSlideMetrics);
begin
  if Value = nil then
    Value := FOwnMetrics;
  FMetrics := Value;
  FDocument.Metrics := Value;
  DropScene;
  FDrawer.Free;
  FDrawer := TSlideDrawer.Create(FDocument, Value);
  Invalidate;
end;

procedure TSlideView.NewDocument;
begin
  Adopt(TSlideDocument.CreateNew);
end;

procedure TSlideView.LoadFromBytes(const Data: TBytes);
begin
  Adopt(TSlideDocument.Create(Data));
end;

procedure TSlideView.LoadFromFile(const FileName: string);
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

procedure TSlideView.SaveToFile(const FileName: string);
var
  Stream: TFileStream;
  Data: TBytes;
  Fresh: string;
begin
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

function TSlideView.SlideWidth: Double;
begin
  Result := Max(1, EmuToPixels(FDocument.Width));
end;

function TSlideView.SlideHeight: Double;
begin
  Result := Max(1, EmuToPixels(FDocument.Height));
end;

function TSlideView.RoomWidth: Integer;
begin
  Result := ClientWidth;
  if (FVertBar <> nil) and FVertBar.Visible then
    Dec(Result, FVertBar.Width);
  Result := Max(60, Result);
end;

function TSlideView.RoomHeight: Integer;
begin
  Result := ClientHeight;
  if (FHorzBar <> nil) and FHorzBar.Visible then
    Dec(Result, FHorzBar.Height);
  Result := Max(40, Result);
end;

procedure TSlideView.Place;
var
  Bar: Integer;
  Wide, Tall: Double;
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
  if FPlacing or (FVertBar = nil) or (FDocument = nil) or
    (csDestroying in ComponentState) then Exit;
  FPlacing := True;
  try
    if FFits then
      FScale := EnsureRange(Min((ClientWidth - 2 * SlideMargin) / SlideWidth,
        (ClientHeight - 2 * SlideMargin) / SlideHeight), 0.1, 4);
    Bar := Backend.ScrollBarSize;
    Wide := SlideWidth * FScale + 2 * SlideMargin;
    Tall := SlideHeight * FScale + 2 * SlideMargin;
    { Half a pixel can be left over from fitting. }
    NeedsHorz := not FFits and (Wide > ClientWidth + 0.5);
    NeedsVert := not FFits and (Tall > ClientHeight - Bar * Ord(NeedsHorz) + 0.5);
    NeedsHorz := not FFits and (Wide > ClientWidth - Bar * Ord(NeedsVert) + 0.5);
    SetBar(FVertBar, NeedsVert, Ceil(Tall), ClientHeight - Bar * Ord(NeedsHorz), FScrollY);
    SetBar(FHorzBar, NeedsHorz, Ceil(Wide), ClientWidth - Bar * Ord(NeedsVert), FScrollX);
    FVertBar.SetBounds(ClientWidth - Bar, 0, Bar, RoomHeight);
    FHorzBar.SetBounds(0, ClientHeight - Bar, RoomWidth, Bar);
  finally
    FPlacing := False;
  end;
end;

procedure TSlideView.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then Exit;
  FScrollX := FHorzBar.Position;
  FScrollY := FVertBar.Position;
  Invalidate;
end;

procedure TSlideView.SetScrollX(Value: Integer);
begin
  FScrollX := Value;
  Place;
  Invalidate;
end;

procedure TSlideView.SetScrollY(Value: Integer);
begin
  FScrollY := Value;
  Place;
  Invalidate;
end;

procedure TSlideView.SetScale(Value: Double);
var
  MiddleX, MiddleY: Double;
begin
  Value := EnsureRange(Value, 0.1, 4);
  Place;
  if not FFits and (Abs(Value - FScale) < 0.0005) then Exit;
  MiddleX := (RoomWidth / 2 - Origin(False)) / FScale;
  MiddleY := (RoomHeight / 2 - Origin(True)) / FScale;
  FFits := False;
  FScale := Value;
  FScrollX := Round(MiddleX * FScale + SlideMargin - RoomWidth / 2);
  FScrollY := Round(MiddleY * FScale + SlideMargin - RoomHeight / 2);
  Place;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TSlideView.Zoom(Factor: Double);
begin
  Place;
  Scale := FScale * Factor;
end;

procedure TSlideView.ZoomToFit;
begin
  FFits := True;
  FScrollX := 0;
  FScrollY := 0;
  Place;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

{ Where the left or the upper edge of the slide is }
function TSlideView.Origin(Vertical: Boolean): Double;
begin
  if Vertical then
    Result := Max((RoomHeight - SlideHeight * FScale) / 2, SlideMargin) - FScrollY
  else
    Result := Max((RoomWidth - SlideWidth * FScale) / 2, SlideMargin) - FScrollX;
end;

procedure TSlideView.ToSlide(X, Y: Integer; out SlideX, SlideY: Double);
begin
  SlideX := (X - Origin(False)) / FScale;
  SlideY := (Y - Origin(True)) / FScale;
end;

procedure TSlideView.ToView(var X, Y: Double);
begin
  X := Origin(False) + X * FScale;
  Y := Origin(True) + Y * FScale;
end;

procedure TSlideView.GoToSlide(Index: Integer);
begin
  if FDocument.SlideCount = 0 then Exit;
  FDocument.Current := EnsureRange(Index, 0, FDocument.SlideCount - 1);
end;

{ The scene }

procedure TSlideView.DropScene;
begin
  FreeAndNil(FScene);
  FSceneKey := '';
end;

function TSlideView.Scene: TScene;
var
  Key: string;
  I: Integer;
begin
  Key := '';
  if FDocument.HasCaret then
  begin
    { Hints are not shown where the caret is. }
    for I := 0 to High(FDocument.Caret.Item) do
      Key := Key + '/' + IntToStr(FDocument.Caret.Item[I]);
    if FTyping <> '' then
      Key := Key + Format('|%d|%d|%d|%d|%s', [FDocument.Caret.Row, FDocument.Caret.Cell,
        FDocument.Caret.Para, FDocument.Caret.Offset, FTyping]);
  end;
  Key := Format('%d|%d|', [FDocument.Version, FDocument.Current]) + Key;
  if (FScene = nil) or (Key <> FSceneKey) then
  begin
    { What is pulled belongs to a page that is gone when the document has changed. }
    FreeAndNil(FScene);
    if FDocument.SlideCount > 0 then
      FScene := FDrawer.SceneOf(FDocument.Current, ShownBody);
    FSceneKey := Key;
  end;
  Result := FScene;
end;

procedure TSlideView.ShownBody(Item: TSlideItem; Row, Cell: Integer; var Body: TSlideBody);
var
  Hint: string;
  Typed: TSlideRun;
  R, Before: Integer;
  HasCaretHere: Boolean;
begin
  HasCaretHere := FDocument.HasCaret and SamePath(FDocument.Caret.Item, Item.Path) and
    (FDocument.Caret.Row = Row) and (FDocument.Caret.Cell = Cell);
  if HasCaretHere then
  begin
    if (FTyping = '') or (FDocument.Caret.Para > High(Body.Paragraphs)) then Exit;
    Body.Paragraphs := Copy(Body.Paragraphs);
    with Body.Paragraphs[FDocument.Caret.Para] do
    begin
      Runs := Copy(Runs);
      Before := FDocument.Caret.Offset;
      for R := 0 to High(Runs) do
      begin
        if Runs[R].IsMark then
        begin
          if Length(Runs) > 1 then Continue;
          Runs[R].IsMark := False;
          Runs[R].Text := FTyping;
          Exit;
        end;
        if (Before <= Length(Runs[R].Text)) and (Runs[R].Text <> #10) and
          (Runs[R].Field = '') then
        begin
          Insert(FTyping, Runs[R].Text, Before + 1);
          Exit;
        end;
        Dec(Before, Length(Runs[R].Text));
        if Before < 0 then Break;
      end;
      if Runs = nil then Exit;
      Typed := Runs[High(Runs)];
      Typed.Text := FTyping;
      Typed.Field := '';
      Typed.IsMark := False;
      Typed.IsRaw := False;
      R := Length(Runs);
      if FDocument.Caret.Offset = 0 then
        R := 0;
      Insert(Typed, Runs, R);
    end;
    Exit;
  end;
  if (Row >= 0) or (Item.Holder = '') or (Item.Kind <> ikShape) or Body.HasLetters or
    (Body.Paragraphs = nil) or (Body.Paragraphs[0].Runs = nil) then Exit;
  { An empty paragraph after another one is something that the user has made. }
  if Length(Body.Paragraphs) > 1 then Exit;
  Hint := HolderHint(Item.Holder);
  if Hint = '' then Exit;
  Body.Paragraphs := Copy(Body.Paragraphs);
  Body.Paragraphs[0].Runs := Copy(Body.Paragraphs[0].Runs, 0, 1);
  with Body.Paragraphs[0].Runs[0] do
  begin
    Text := Hint;
    Field := '';
    IsMark := False;
    Color := HintColor;
    Gradient := Default(TSlideFill);
  end;
end;

function TSlideView.Mirrors(Node: TSceneNode; Vertical: Boolean): Boolean;
begin
  Result := False;
  while Node <> nil do
  begin
    if Vertical then
      Result := Result <> Node.Box.FlipV
    else
      Result := Result <> Node.Box.FlipH;
    Node := Node.Parent;
  end;
end;

procedure TSlideView.TextToSlide(Node: TSceneNode; CellX, CellY: Double; var X, Y: Double);
begin
  X := X + CellX;
  Y := Y + CellY;
  { Letters are never mirrored. A table does not turn them back. }
  if Node.Item.Kind = ikShape then
  begin
    if Mirrors(Node, False) then
      X := Node.Box.W - X;
    if Mirrors(Node, True) then
      Y := Node.Box.H - Y;
  end;
  Node.ToSlide(X, Y);
end;

procedure TSlideView.SlideToText(Node: TSceneNode; CellX, CellY: Double; var X, Y: Double);
begin
  Node.FromSlide(X, Y);
  if Node.Item.Kind = ikShape then
  begin
    if Mirrors(Node, False) then
      X := Node.Box.W - X;
    if Mirrors(Node, True) then
      Y := Node.Box.H - Y;
  end;
  X := X - CellX;
  Y := Y - CellY;
end;

function TSlideView.LayoutOf(const APlace: TTextPlace; out Node: TSceneNode;
  out Layout: TTextLayout; out CellX, CellY: Double): Boolean;
var
  I: Integer;
begin
  Result := False;
  Node := nil;
  Layout := Default(TTextLayout);
  CellX := 0;
  CellY := 0;
  if Scene = nil then Exit;
  Node := Scene.Find(APlace.Item);
  if Node = nil then Exit;
  if APlace.Row < 0 then
  begin
    Layout := Node.Text;
    Exit(Node.HasText);
  end;
  for I := 0 to High(Node.Cells) do
    if (Node.Cells[I].Row = APlace.Row) and (Node.Cells[I].Index = APlace.Cell) then
    begin
      Layout := Node.Cells[I].Text;
      CellX := Node.Cells[I].X;
      CellY := Node.Cells[I].Y;
      Exit(True);
    end;
end;

function TSlideView.CaretRect(const APlace: TTextPlace): TRect;
var
  Node: TSceneNode;
  Layout: TTextLayout;
  CellX, CellY: Double;
  Bar: TCaretBar;
begin
  Result := Rect(0, 0, 0, 0);
  Place;
  if not LayoutOf(APlace, Node, Layout, CellX, CellY) then Exit;
  if not CaretBarAt(Layout, FMetrics, APlace.Para, APlace.Offset, Bar) then Exit;
  TextToSlide(Node, CellX, CellY, Bar.X1, Bar.Y1);
  TextToSlide(Node, CellX, CellY, Bar.X2, Bar.Y2);
  ToView(Bar.X1, Bar.Y1);
  ToView(Bar.X2, Bar.Y2);
  Result := Rect(Round(Min(Bar.X1, Bar.X2)), Round(Min(Bar.Y1, Bar.Y2)),
    Round(Max(Bar.X1, Bar.X2)) + 1, Round(Max(Bar.Y1, Bar.Y2)) + 1);
end;

function TSlideView.CellAt(Node: TSceneNode; X, Y: Double; out Row, Cell: Integer): Boolean;
var
  I: Integer;
  Far, Best: Double;
begin
  Row := -1;
  Cell := -1;
  Node.FromSlide(X, Y);
  Best := 1E300;
  { The nearest one, so that a selection can go on outside of the table }
  for I := 0 to High(Node.Cells) do
  begin
    Far := Max(0, Max(Node.Cells[I].X - X, X - Node.Cells[I].X - Node.Cells[I].W)) +
      Max(0, Max(Node.Cells[I].Y - Y, Y - Node.Cells[I].Y - Node.Cells[I].H));
    if Far >= Best then Continue;
    Best := Far;
    Row := Node.Cells[I].Row;
    Cell := Node.Cells[I].Index;
  end;
  Result := Row >= 0;
end;

function TSlideView.PlaceAt(X, Y: Integer; out APlace: TTextPlace): Boolean;
var
  SlideX, SlideY, CellX, CellY: Double;
  Node: TSceneNode;
  Layout: TTextLayout;
begin
  Place;
  ToSlide(X, Y, SlideX, SlideY);
  Result := False;
  if FDocument.HasCaret then
    APlace := FDocument.Caret
  else
  begin
    Node := SelectedNode;
    if Node = nil then
      Node := NodeAt(SlideX, SlideY);
    if Node = nil then Exit;
    APlace := TextPlace(Node.Item.Path, 0, 0);
  end;
  Node := Scene.Find(APlace.Item);
  if Node = nil then Exit;
  if Node.Item.Kind = ikTable then
    if not CellAt(Node, SlideX, SlideY, APlace.Row, APlace.Cell) then Exit;
  if not LayoutOf(APlace, Node, Layout, CellX, CellY) then Exit;
  SlideToText(Node, CellX, CellY, SlideX, SlideY);
  Result := PlaceNear(Layout, FMetrics, SlideX, SlideY, APlace.Para, APlace.Offset);
  { A hint is not in the document. }
  if Result and (APlace.Row < 0) and not Node.Item.Body.HasLetters and
    (Length(Node.Item.Body.Paragraphs) <= 1) then
    APlace.Offset := 0;
end;

function TSlideView.IsHit(Node: TSceneNode; X, Y: Double): Boolean;
var
  Near, InX, InY: Double;
  I: Integer;

  function NearLine(X1, Y1, X2, Y2: Double): Boolean;
  var
    Long, Part: Double;
  begin
    Long := Sqr(X2 - X1) + Sqr(Y2 - Y1);
    Part := 0;
    if Long > 0 then
      Part := EnsureRange(((InX - X1) * (X2 - X1) + (InY - Y1) * (Y2 - Y1)) / Long, 0, 1);
    Result := Sqr(InX - X1 - Part * (X2 - X1)) + Sqr(InY - Y1 - Part * (Y2 - Y1)) <= Near * Near;
  end;

begin
  Near := 5 / FScale;
  if Node.Item.Kind = ikGroup then
  begin
    for I := 0 to Node.Count - 1 do
      if IsHit(Node[I], X, Y) then
        Exit(True);
    Exit(False);
  end;
  InX := X;
  InY := Y;
  Node.FromSlide(InX, InY);
  if Node.IsLine then
  begin
    Near := Near + EmuToPixels(Node.Stroke.Width) / 2;
    for I := 0 to Length(Node.Line) div 2 - 2 do
      if NearLine(Node.Line[2 * I], Node.Line[2 * I + 1], Node.Line[2 * I + 2],
        Node.Line[2 * I + 3]) then
        Exit(True);
    Exit(False);
  end;
  Result := (InX >= -Near) and (InY >= -Near) and (InX <= Node.Box.W + Near) and
    (InY <= Node.Box.H + Near);
  if not Result or (Node.Item.Kind <> ikShape) or Node.Fill.IsDrawn or
    (Node.Item.Holder <> '') or Node.Item.Body.HasLetters or Node.Item.IsTextBox then Exit;
  { What is empty is only taken at its edge. }
  Result := (InX <= Near) or (InY <= Near) or (InX >= Node.Box.W - Near) or
    (InY >= Node.Box.H - Near);
end;

function TSlideView.NodeAt(X, Y: Double): TSceneNode;
var
  I: Integer;
begin
  Result := nil;
  if Scene = nil then Exit;
  for I := Scene.Count - 1 downto 0 do
    if not Scene[I].IsDecoration and IsHit(Scene[I], X, Y) then
      Exit(Scene[I]);
end;

function TSlideView.InnerAt(Node: TSceneNode; X, Y: Double): TSceneNode;
var
  I: Integer;
begin
  Result := nil;
  for I := Node.Count - 1 downto 0 do
    if IsHit(Node[I], X, Y) then
      Exit(Node[I]);
end;

function TSlideView.SelectedNode: TSceneNode;
begin
  Result := nil;
  if (Length(FDocument.Selected) = 1) and (Scene <> nil) then
    Result := Scene.Find(FDocument.Selected[0]);
end;

function TSlideView.HandlesOf(Node: TSceneNode): TDoubles;
var
  I: Integer;
  X, Y, TopX, TopY, Long: Double;
  Box: TSceneBox;
begin
  Result := nil;
  { A line has its two ends. }
  if Node.IsLine and (Node.Item.Rotation = 0) then
  begin
    SetLength(Result, 4);
    for I := 0 to 1 do
    begin
      X := Node.Line[I * (Length(Node.Line) - 2)];
      Y := Node.Line[I * (Length(Node.Line) - 2) + 1];
      Node.ToSlide(X, Y);
      Result[2 * I] := X;
      Result[2 * I + 1] := Y;
    end;
    Exit;
  end;
  SetLength(Result, 18);
  { The handles keep their sides when the item is mirrored. }
  Box := Node.Box;
  Box.FlipH := False;
  Box.FlipV := False;
  for I := 0 to 7 do
  begin
    X := HandleParts[I, 0] * Box.W;
    Y := HandleParts[I, 1] * Box.H;
    Box.ToOuter(X, Y);
    if Node.Parent <> nil then
      Node.Parent.ToSlide(X, Y);
    Result[2 * I] := X;
    Result[2 * I + 1] := Y;
  end;
  { Away from the middle, by the same length on the screen }
  TopX := Result[2] - (Result[2] + Result[10]) / 2;
  TopY := Result[3] - (Result[3] + Result[11]) / 2;
  Long := Sqrt(TopX * TopX + TopY * TopY);
  if Long < 0.01 then
  begin
    TopX := 0;
    TopY := -1;
    Long := 1;
  end;
  Result[16] := Result[2] + TopX / Long * TurnDistance / FScale;
  Result[17] := Result[3] + TopY / Long * TurnDistance / FScale;
end;

function TSlideView.AdjustsOf(Node: TSceneNode): TDoubles;
var
  I: Integer;
begin
  Result := nil;
  if (Node.Item.Kind <> ikShape) or Node.IsLine or Node.Item.HasCustom or
    (Node.Parent <> nil) then Exit;
  Result := AdjustHandles(Node.Item.Preset, Node.Box.W, Node.Box.H, Node.Item.Adjusts);
  for I := 0 to Length(Result) div 2 - 1 do
    Node.ToSlide(Result[2 * I], Result[2 * I + 1]);
end;

function TSlideView.HandlePoint(Index: Integer): TPoint;
var
  Handles: TDoubles;
  X, Y: Double;
begin
  Result := Point(-1, -1);
  Place;
  if SelectedNode = nil then Exit;
  Handles := HandlesOf(SelectedNode);
  if 2 * Index + 1 > High(Handles) then Exit;
  X := Handles[2 * Index];
  Y := Handles[2 * Index + 1];
  ToView(X, Y);
  Result := Point(Round(X), Round(Y));
end;

function TSlideView.ItemRect(const Path: TNodePath; out R: TRect): Boolean;
var
  Node: TSceneNode;
  I: Integer;
  X, Y: Double;
begin
  R := Rect(0, 0, 0, 0);
  Place;
  Node := nil;
  if Scene <> nil then
    Node := Scene.Find(Path);
  Result := Node <> nil;
  if not Result then Exit;
  for I := 0 to 3 do
  begin
    X := Node.Box.W * Ord(Odd(I));
    Y := Node.Box.H * (I div 2);
    Node.ToSlide(X, Y);
    ToView(X, Y);
    if I = 0 then
      R := Rect(Round(X), Round(Y), Round(X), Round(Y));
    R := Rect(Min(R.Left, Round(X)), Min(R.Top, Round(Y)), Max(R.Right, Round(X)),
      Max(R.Bottom, Round(Y)));
  end;
end;

function TSlideView.HandleAt(X, Y: Integer; out Action: TSlideAction): Integer;
var
  Node: TSceneNode;

  function Search(const Points: TDoubles): Integer;
  var
    I: Integer;
    PX, PY: Double;
  begin
    for I := Length(Points) div 2 - 1 downto 0 do
    begin
      PX := Points[2 * I];
      PY := Points[2 * I + 1];
      ToView(PX, PY);
      if (Abs(PX - X) <= HandleSize / 2 + 2) and (Abs(PY - Y) <= HandleSize / 2 + 2) then
        Exit(I);
    end;
    Result := -1;
  end;

begin
  Result := -1;
  Action := saNone;
  if FReadOnly then Exit;
  Node := SelectedNode;
  if Node = nil then Exit;
  Result := Search(AdjustsOf(Node));
  Action := saAdjust;
  if Result >= 0 then Exit;
  Result := Search(HandlesOf(Node));
  if Result < 0 then
    Action := saNone
  else if Node.IsLine and (Node.Item.Rotation = 0) then
    Action := saLineEnd
  else if Result = 8 then
    Action := saRotate
  else
    Action := saResize;
  { A table is never turned. }
  if (Action = saRotate) and (Node.Item.Kind in [ikTable, ikChart, ikFrame]) then
  begin
    Result := -1;
    Action := saNone;
  end;
end;

function TSlideView.TableEdgeAt(X, Y: Double; out Node: TSceneNode; out Index: Integer;
  out IsColumn: Boolean): Boolean;
var
  I: Integer;
  Near: Double;
begin
  Result := False;
  Index := -1;
  IsColumn := False;
  Node := SelectedNode;
  if (Node = nil) or (Node.Item.Kind <> ikTable) or FReadOnly then Exit;
  Node.FromSlide(X, Y);
  Near := 3 / FScale;
  if (X < -Near) or (Y < -Near) or (X > Node.Box.W + Near) or (Y > Node.Box.H + Near) then Exit;
  if Node.Item.RightToLeft then
    X := Node.Box.W - X;
  { The outer edges are for the whole table. }
  for I := 1 to High(Node.GridX) - 1 do
    if Abs(X - Node.GridX[I]) <= Near then
    begin
      Index := I - 1;
      IsColumn := True;
      Exit(True);
    end;
  for I := 1 to High(Node.GridY) - 1 do
    if Abs(Y - Node.GridY[I]) <= Near then
    begin
      Index := I - 1;
      Exit(True);
    end;
end;

{ Pulling with the mouse. The items in the page get other numbers for a while, so that the scene
  shows them as they would be, and only the end of it is a change of the document. }

procedure TSlideView.KeepItems;
var
  I: Integer;
  Page: TSlidePage;
  Item: TSlideItem;
begin
  FPulled := nil;
  Page := FDocument[FDocument.Current];
  FPulledMark := Page.Mark;
  for I := 0 to High(FDocument.Selected) do
  begin
    Item := Page.Find(FDocument.Selected[I]);
    if Item = nil then Continue;
    SetLength(FPulled, Length(FPulled) + 1);
    FPulled[High(FPulled)].Item := Item;
    FPulled[High(FPulled)].X := Item.X;
    FPulled[High(FPulled)].Y := Item.Y;
    FPulled[High(FPulled)].Width := Item.Width;
    FPulled[High(FPulled)].Height := Item.Height;
    FPulled[High(FPulled)].Rotation := Item.Rotation;
    FPulled[High(FPulled)].FlipH := Item.FlipH;
    FPulled[High(FPulled)].FlipV := Item.FlipV;
    FPulled[High(FPulled)].Adjusts := Item.Adjusts;
    FPulled[High(FPulled)].ColumnWidths := Item.ColumnWidths;
    FPulled[High(FPulled)].RowHeights := Item.RowHeights;
  end;
end;

procedure TSlideView.PutBack;
var
  I: Integer;
begin
  for I := 0 to High(FPulled) do
    with FPulled[I] do
    begin
      Item.X := X;
      Item.Y := Y;
      Item.Width := Width;
      Item.Height := Height;
      Item.Rotation := Rotation;
      Item.FlipH := FlipH;
      Item.FlipV := FlipV;
      Item.Adjusts := Adjusts;
      Item.ColumnWidths := ColumnWidths;
      Item.RowHeights := RowHeights;
    end;
  DropScene;
end;

procedure TSlideView.ToFrame(Node: TSceneNode; var X, Y: Double);
var
  Group: TSceneNode;
begin
  Group := Node.Parent;
  if Group = nil then Exit;
  Group.FromSlide(X, Y);
  X := X / Group.ScaleX + EmuToPixels(Group.Item.ChildX);
  Y := Y / Group.ScaleY + EmuToPixels(Group.Item.ChildY);
end;

function TSlideView.Snap(const Values: array of Double; Vertical: Boolean;
  out Line: Double): Double;
var
  Lines: TDoubles;
  I, K: Integer;
  Best: Double;

  procedure Add(Value: Double);
  begin
    Insert(Value, Lines, Length(Lines));
  end;

  procedure AddNode(Node: TSceneNode);
  var
    X1, Y1, X2, Y2: Double;
  begin
    if Node.Box.Rotation <> 0 then Exit;
    X1 := 0;
    Y1 := 0;
    X2 := Node.Box.W;
    Y2 := Node.Box.H;
    Node.ToSlide(X1, Y1);
    Node.ToSlide(X2, Y2);
    if Vertical then
    begin
      X1 := Y1;
      X2 := Y2;
    end;
    Add(X1);
    Add((X1 + X2) / 2);
    Add(X2);
  end;

begin
  Line := Unset;
  Result := 0;
  Lines := nil;
  if Vertical then
  begin
    Add(0);
    Add(SlideHeight / 2);
    Add(SlideHeight);
  end
  else
  begin
    Add(0);
    Add(SlideWidth / 2);
    Add(SlideWidth);
  end;
  for I := 0 to Scene.Count - 1 do
    if not Scene[I].IsDecoration and not FDocument.IsSelected(Scene[I].Item.Path) then
      AddNode(Scene[I]);
  Best := SnapDistance / FScale;
  for I := 0 to High(Values) do
    for K := 0 to High(Lines) do
      if Abs(Lines[K] - Values[I]) < Best then
      begin
        Best := Abs(Lines[K] - Values[I]);
        Result := Lines[K] - Values[I];
        Line := Lines[K];
      end;
end;

procedure TSlideView.PullMove(Shift: TShiftState);
var
  DX, DY, Left, Top, Right, Bottom, X, Y, ScaleX, ScaleY: Double;
  I, K: Integer;
  Node, Group: TSceneNode;
  IsFirst: Boolean;
begin
  DX := FNowX - FStartX;
  DY := FNowY - FStartY;
  { Shift keeps it level or upright. }
  if ssShift in Shift then
    if Abs(DX) > Abs(DY) then
      DY := 0
    else
      DX := 0;
  if Shift * [ssCtrl, ssMeta] = [] then
  begin
    { The box around all of them, where they were }
    IsFirst := True;
    Left := 0;
    Top := 0;
    Right := 0;
    Bottom := 0;
    for I := 0 to High(FPulled) do
    begin
      Node := Scene.Find(FPulled[I].Item.Path);
      if Node = nil then Continue;
      for K := 0 to 3 do
      begin
        X := Node.Box.W * Ord(Odd(K));
        Y := Node.Box.H * (K div 2);
        Node.ToSlide(X, Y);
        if IsFirst or (X < Left) then Left := X;
        if IsFirst or (X > Right) then Right := X;
        if IsFirst or (Y < Top) then Top := Y;
        if IsFirst or (Y > Bottom) then Bottom := Y;
        IsFirst := False;
      end;
    end;
    if not (ssShift in Shift) or (DX <> 0) then
      DX := DX + Snap([Left + DX, (Left + Right) / 2 + DX, Right + DX], False, FGuideX);
    if not (ssShift in Shift) or (DY <> 0) then
      DY := DY + Snap([Top + DY, (Top + Bottom) / 2 + DY, Bottom + DY], True, FGuideY);
  end;
  for I := 0 to High(FPulled) do
  begin
    Node := Scene.Find(FPulled[I].Item.Path);
    if Node = nil then Continue;
    ScaleX := 1;
    ScaleY := 1;
    Group := Node.Parent;
    while Group <> nil do
    begin
      ScaleX := ScaleX * Group.ScaleX;
      ScaleY := ScaleY * Group.ScaleY;
      Group := Group.Parent;
    end;
    { The scene stays until the last one has its place. }
    FPulled[I].Item.X := FPulled[I].X + DX / ScaleX * EmuPerPixel;
    FPulled[I].Item.Y := FPulled[I].Y + DY / ScaleY * EmuPerPixel;
  end;
  FWantedX := DX;
  FWantedY := DY;
end;

procedure TSlideView.PullSize(Shift: TShiftState);
var
  Old: TPulledItem;
  Node: TSceneNode;
  X, Y, SignX, SignY, S, C, MiddleX, MiddleY, FixedX, FixedY, W, H, OldW, OldH, U, V,
    Part: Double;
  Keeps, FromMiddle: Boolean;
  I: Integer;

  procedure Turned(AX, AY: Double; out BX, BY: Double);
  begin
    BX := AX * C - AY * S;
    BY := AX * S + AY * C;
  end;

begin
  Old := FPulled[0];
  Node := Scene.Find(Old.Item.Path);
  if Node = nil then Exit;
  X := FNowX;
  Y := FNowY;
  SignX := HandleParts[FHandle, 0] * 2 - 1;
  SignY := HandleParts[FHandle, 1] * 2 - 1;
  if (Old.Rotation = 0) and (Node.Parent = nil) and (Shift * [ssCtrl, ssMeta] = []) then
  begin
    if SignX <> 0 then
      X := X + Snap([X], False, FGuideX);
    if SignY <> 0 then
      Y := Y + Snap([Y], True, FGuideY);
  end;
  ToFrame(Node, X, Y);
  OldW := EmuToPixels(Old.Width);
  OldH := EmuToPixels(Old.Height);
  MiddleX := EmuToPixels(Old.X) + OldW / 2;
  MiddleY := EmuToPixels(Old.Y) + OldH / 2;
  SinCos(Old.Rotation * Pi / 180, S, C);
  FromMiddle := ssAlt in Shift;
  { The point that stays where it is }
  Turned(-SignX * OldW / 2, -SignY * OldH / 2, FixedX, FixedY);
  FixedX := FixedX + MiddleX;
  FixedY := FixedY + MiddleY;
  if FromMiddle then
  begin
    FixedX := MiddleX;
    FixedY := MiddleY;
  end;
  { Where the mouse is, along the sides of the box }
  U := (X - FixedX) * C + (Y - FixedY) * S;
  V := -(X - FixedX) * S + (Y - FixedY) * C;
  if FromMiddle then
  begin
    U := U * 2;
    V := V * 2;
  end;
  W := OldW;
  H := OldH;
  if SignX <> 0 then
    W := Max(1, U * SignX);
  if SignY <> 0 then
    H := Max(1, V * SignY);
  Keeps := (Old.Item.Kind = ikPicture) <> (ssShift in Shift);
  if Keeps and (SignX <> 0) and (SignY <> 0) and (OldW > 0) and (OldH > 0) then
  begin
    Part := Max(W / OldW, H / OldH);
    W := OldW * Part;
    H := OldH * Part;
  end;
  if not FromMiddle then
  begin
    Turned(SignX * W / 2, SignY * H / 2, U, V);
    MiddleX := FixedX + U;
    MiddleY := FixedY + V;
  end;
  with Old.Item do
  begin
    X := (MiddleX - W / 2) * EmuPerPixel;
    Y := (MiddleY - H / 2) * EmuPerPixel;
    Width := W * EmuPerPixel;
    Height := H * EmuPerPixel;
    if Kind = ikTable then
    begin
      ColumnWidths := Copy(Old.ColumnWidths);
      for I := 0 to High(ColumnWidths) do
        ColumnWidths[I] := ColumnWidths[I] * W / Max(OldW, 1);
      RowHeights := Copy(Old.RowHeights);
      for I := 0 to High(RowHeights) do
        RowHeights[I] := RowHeights[I] * H / Max(OldH, 1);
    end;
  end;
end;

procedure TSlideView.PullTurn(Shift: TShiftState);
var
  Old: TPulledItem;
  Node: TSceneNode;
  X, Y, Angle, Near: Double;
begin
  Old := FPulled[0];
  Node := Scene.Find(Old.Item.Path);
  if Node = nil then Exit;
  X := FNowX;
  Y := FNowY;
  ToFrame(Node, X, Y);
  X := X - EmuToPixels(Old.X + Old.Width / 2);
  Y := Y - EmuToPixels(Old.Y + Old.Height / 2);
  Angle := ArcTan2(X, -Y) * 180 / Pi;
  if ssShift in Shift then
    Angle := Round(Angle / 15) * 15
  else
  begin
    Near := Round(Angle / 45) * 45;
    if Abs(Angle - Near) < 4 then
      Angle := Near;
  end;
  Old.Item.Rotation := Angle - 360 * Floor(Angle / 360);
end;

procedure TSlideView.PullLine(Shift: TShiftState);
var
  Old: TPulledItem;
  Node: TSceneNode;
  X1, Y1, X2, Y2, Far: Double;
begin
  Old := FPulled[0];
  Node := Scene.Find(Old.Item.Path);
  if Node = nil then Exit;
  X1 := EmuToPixels(Old.X);
  Y1 := EmuToPixels(Old.Y);
  X2 := X1 + EmuToPixels(Old.Width);
  Y2 := Y1 + EmuToPixels(Old.Height);
  { From the start of the line to its end }
  if Old.FlipH then
  begin
    Far := X1;
    X1 := X2;
    X2 := Far;
  end;
  if Old.FlipV then
  begin
    Far := Y1;
    Y1 := Y2;
    Y2 := Far;
  end;
  if FHandle = 0 then
  begin
    X1 := FNowX;
    Y1 := FNowY;
    ToFrame(Node, X1, Y1);
    if ssShift in Shift then
      if Abs(X1 - X2) > Abs(Y1 - Y2) then
        Y1 := Y2
      else
        X1 := X2;
  end
  else
  begin
    X2 := FNowX;
    Y2 := FNowY;
    ToFrame(Node, X2, Y2);
    if ssShift in Shift then
      if Abs(X1 - X2) > Abs(Y1 - Y2) then
        Y2 := Y1
      else
        X2 := X1;
  end;
  with Old.Item do
  begin
    FlipH := X1 > X2;
    FlipV := Y1 > Y2;
    X := Min(X1, X2) * EmuPerPixel;
    Y := Min(Y1, Y2) * EmuPerPixel;
    Width := Abs(X2 - X1) * EmuPerPixel;
    Height := Abs(Y2 - Y1) * EmuPerPixel;
  end;
end;

{ A line between two columns or two rows }
procedure TSlideView.PullEdge;
var
  Node: TSceneNode;
  X, Y: Double;
  Sizes: TDoubles;
begin
  Node := Scene.Find(FPulled[0].Item.Path);
  if Node = nil then Exit;
  X := FNowX;
  Y := FNowY;
  Node.FromSlide(X, Y);
  if Node.Item.RightToLeft then
    X := Node.Box.W - X;
  if FAction = saColumn then
  begin
    Sizes := Copy(FPulled[0].ColumnWidths);
    Sizes[FHandle] := Max(8, X - Node.GridX[FHandle]) * EmuPerPixel;
    FPulled[0].Item.ColumnWidths := Sizes;
  end
  else
  begin
    Sizes := Copy(FPulled[0].RowHeights);
    Sizes[FHandle] := Max(8, Y - Node.GridY[FHandle]) * EmuPerPixel;
    FPulled[0].Item.RowHeights := Sizes;
  end;
end;

procedure TSlideView.Pull(Shift: TShiftState);
var
  Node: TSceneNode;
  X, Y: Double;
begin
  PutBack;
  FGuideX := Unset;
  FGuideY := Unset;
  if FPulled = nil then Exit;
  case FAction of
    saMove: PullMove(Shift);
    saResize: PullSize(Shift);
    saRotate: PullTurn(Shift);
    saLineEnd: PullLine(Shift);
    saColumn, saRow: PullEdge;
    saAdjust:
      begin
        Node := Scene.Find(FPulled[0].Item.Path);
        if Node <> nil then
        begin
          X := FNowX;
          Y := FNowY;
          Node.FromSlide(X, Y);
          PullHandle(Node.Item.Preset, FHandle, Node.Box.W, Node.Box.H, X, Y,
            FPulled[0].Item.Adjusts);
        end;
      end;
  end;
  { It is made again with the numbers of now. }
  DropScene;
  Invalidate;
end;

procedure TSlideView.FinishPull(Shift: TShiftState);
var
  New, Old: TPulledItem;
  Path: TNodePath;
  Names: TStringArray;
  Name: string;
  Action: TSlideAction;
  Node: TSceneNode;
  X, Y: Double;
begin
  Action := FAction;
  FAction := saNone;
  FGuideX := Unset;
  FGuideY := Unset;
  if FPulled = nil then Exit;
  New.Item := FPulled[0].Item;
  New.X := New.Item.X;
  New.Y := New.Item.Y;
  New.Width := New.Item.Width;
  New.Height := New.Item.Height;
  New.Rotation := New.Item.Rotation;
  New.FlipH := New.Item.FlipH;
  New.FlipV := New.Item.FlipV;
  New.Adjusts := New.Item.Adjusts;
  New.ColumnWidths := New.Item.ColumnWidths;
  New.RowHeights := New.Item.RowHeights;
  Path := Copy(New.Item.Path);
  Old := FPulled[0];
  PutBack;
  FPulled := nil;
  case Action of
    saMove:
      if ssAlt in Shift then
        FDocument.DuplicateSelected(FWantedX * EmuPerPixel, FWantedY * EmuPerPixel)
      else if (FWantedX <> 0) or (FWantedY <> 0) then
        FDocument.MoveSelected(FWantedX * EmuPerPixel, FWantedY * EmuPerPixel);
    saResize, saRotate, saLineEnd:
      FDocument.SetFrame(Path, New.X, New.Y, New.Width, New.Height, New.Rotation, New.FlipH,
        New.FlipV);
    saColumn: FDocument.SetColumnWidth(Path, FHandle, New.ColumnWidths[FHandle]);
    saRow: FDocument.SetRowHeight(Path, FHandle, New.RowHeights[FHandle]);
    saAdjust:
      begin
        { Once more, for the names of what has changed }
        Node := Scene.Find(Path);
        X := FNowX;
        Y := FNowY;
        Node.FromSlide(X, Y);
        New.Adjusts := Copy(Old.Adjusts);
        Names := PullHandle(Node.Item.Preset, FHandle, Node.Box.W, Node.Box.H, X, Y, New.Adjusts);
        FDocument.BeginEdit;
        try
          for Name in Names do
            FDocument.SetAdjustOf(Path, Name, AdjustOf(New.Adjusts, Name, 0));
        finally
          FDocument.EndEdit;
        end;
      end;
  end;
  Invalidate;
end;

{ Something new }

procedure TSlideView.SetInsertKind(const Value: string);
begin
  if Value = FInsertKind then Exit;
  FInsertKind := Value;
  if Value = '' then
    Cursor := crArrow
  else
    Cursor := crCross;
  if (Value = '') and Assigned(FOnInserted) then
    FOnInserted(Self);
end;

procedure TSlideView.FinishInsert;
var
  X, Y, W, H, Unit_: Double;
  Kind: string;
  IsClick, IsLine: Boolean;
begin
  Kind := FInsertKind;
  FAction := saNone;
  InsertKind := '';
  if Kind = '' then Exit;
  Unit_ := EmuPerPixel;
  IsLine := IsLineKind(Kind);
  IsClick := (Abs(FNowX - FStartX) * FScale < 5) and (Abs(FNowY - FStartY) * FScale < 5);
  X := Min(FStartX, FNowX);
  Y := Min(FStartY, FNowY);
  W := Abs(FNowX - FStartX);
  H := Abs(FNowY - FStartY);
  if IsClick then
  begin
    W := DefaultShapeSize;
    H := DefaultShapeSize * 0.75;
    if IsLine then
      H := 0;
  end;
  if Kind = 'text' then
  begin
    if IsClick then
      W := Min(320, Max(80, SlideWidth - X));
    { The height comes from the letters. }
    FDocument.AddTextBox(X * Unit_, Y * Unit_, Max(W, 24) * Unit_, 38 * Unit_);
    Exit;
  end;
  if not IsLine then
  begin
    W := Max(W, 4);
    H := Max(H, 4);
  end;
  FDocument.AddShape(Kind, X * Unit_, Y * Unit_, W * Unit_, H * Unit_, not IsClick and IsLine and
    (FNowX < FStartX), not IsClick and IsLine and (FNowY < FStartY));
end;

procedure TSlideView.InsertTable(Rows, Cols: Integer);
var
  W, H: Double;
begin
  if FReadOnly then Exit;
  W := SlideWidth * 0.8;
  H := Rows * 40;
  FDocument.AddTable(Rows, Cols, (SlideWidth - W) / 2 * EmuPerPixel, Max(0, (SlideHeight - H) /
    2) * EmuPerPixel, W * EmuPerPixel, H * EmuPerPixel);
end;

procedure TSlideView.InsertPictureFile(const FileName: string);
var
  Stream: TBytesStream;
  Data: TBytes;
  Wide, Tall: Integer;
  W, H, Part, Density: Double;
  Kind: string;
begin
  if FReadOnly then Exit;
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    if Stream.Size > MaxPictureFile then
      raise Exception.Create('그림 파일이 너무 큽니다');
    Data := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Stream.Free;
  end;
  if not PictureSize(Data, Wide, Tall, Density) or (Wide <= 0) or (Tall <= 0) then
    raise Exception.Create('PNG, JPEG, GIF, BMP 그림만 넣을 수 있습니다');
  { By what is in the file, whatever its name says }
  case Data[0] of
    $89: Kind := 'png';
    $FF: Kind := 'jpg';
    Ord('G'): Kind := 'gif';
  else
    Kind := 'bmp';
  end;
  if Density <= 0 then
    Density := 96;
  W := Wide * 96 / Density;
  H := Tall * 96 / Density;
  Part := Min(1, Min(SlideWidth * 0.8 / W, SlideHeight * 0.8 / H));
  W := W * Part;
  H := H * Part;
  FDocument.AddPicture(Kind, Data, (SlideWidth - W) / 2 * EmuPerPixel, (SlideHeight - H) / 2 *
    EmuPerPixel, W * EmuPerPixel, H * EmuPerPixel);
end;

{ Text }

function TSlideView.EditText: Boolean;
var
  Item: TSlideItem;
begin
  Result := False;
  if FReadOnly then Exit;
  Item := FDocument.SelectedItem;
  if Item = nil then Exit;
  if (Item.Kind = ikTable) and (Item.Rows <> nil) then
    FDocument.SetCaret(TextPlace(Item.Path, MaxInt, MaxInt, 0, 0))
  else if (Item.Kind = ikShape) and not Item.IsConnector and
    not IsConnectorPreset(Item.Preset) then
    FDocument.SetCaret(TextPlace(Item.Path, MaxInt, MaxInt))
  else
    Exit;
  Result := FDocument.HasCaret;
end;

procedure TSlideView.MoveCaret(const APlace: TTextPlace; Selecting: Boolean);
begin
  FDocument.SetCaret(APlace, Selecting);
end;

procedure TSlideView.SelectWord(const APlace: TTextPlace);
var
  Body: TSlideBody;
  Text: string;
  First, Last: TTextPlace;

  function IsLetter(At: Integer): Boolean;
  begin
    Result := (At >= 1) and (At <= Length(Text)) and
      (Text[At] in ['a'..'z', 'A'..'Z', '0'..'9', '_', #$80..#$FF]);
  end;

begin
  if not FDocument.BodyAt(APlace, Body) or (APlace.Para > High(Body.Paragraphs)) then Exit;
  Text := TextOfParagraph(Body.Paragraphs[APlace.Para]);
  First := APlace;
  Last := APlace;
  while IsLetter(First.Offset) do
    Dec(First.Offset);
  while IsLetter(Last.Offset + 1) do
    Inc(Last.Offset);
  if First.Offset = Last.Offset then
    Last := FDocument.MoveCaret(First, True, False);
  FDocument.SetCaret(First);
  FDocument.SetCaret(Last, True);
end;

procedure TSlideView.MoveLines(Down, Selecting: Boolean);
var
  Node: TSceneNode;
  Layout: TTextLayout;
  CellX, CellY: Double;
  Bar: TCaretBar;
  New: TTextPlace;
  Line, Next: Integer;
begin
  New := FDocument.Caret;
  if not LayoutOf(New, Node, Layout, CellX, CellY) then Exit;
  if not CaretBarAt(Layout, FMetrics, New.Para, New.Offset, Bar) then Exit;
  if not FHasWantedX then
  begin
    FWantedX := Bar.X1;
    FWantedY := Bar.Y1;
    FHasWantedX := True;
  end;
  Line := LineWith(Layout, New.Para, New.Offset);
  Next := Line + 2 * Ord(Down) - 1;
  if (Next < 0) or (Next > High(Layout.Lines)) then
  begin
    { There is no other line: to the start or the end of the text. }
    if Down then
      New := TextPlace(New.Item, MaxInt, MaxInt, New.Row, New.Cell)
    else
      New := TextPlace(New.Item, 0, 0, New.Row, New.Cell);
  end
  else
    PlaceInLine(Layout, FMetrics, Next, FWantedX, FWantedY, New.Para, New.Offset);
  MoveCaret(New, Selecting);
end;

{ To the start or the end of the line }
procedure TSlideView.MoveToEdge(ToEnd, Selecting: Boolean);
var
  Node: TSceneNode;
  Layout: TTextLayout;
  CellX, CellY: Double;
  New: TTextPlace;
  Line: Integer;
begin
  New := FDocument.Caret;
  if not LayoutOf(New, Node, Layout, CellX, CellY) then Exit;
  Line := LineWith(Layout, New.Para, New.Offset);
  if Line < 0 then Exit;
  if not ToEnd then
    New.Offset := Layout.Lines[Line].Start
  else if (Line < High(Layout.Lines)) and (Layout.Lines[Line + 1].Para = New.Para) then
  begin
    New.Offset := Layout.Lines[Line + 1].Start;
    New := FDocument.MoveCaret(New, False, False);
  end
  else
    New.Offset := MaxInt;
  MoveCaret(New, Selecting);
end;

procedure TSlideView.PressTab(Back: Boolean);
var
  Change: TParaChange;
begin
  if FDocument.Caret.Row >= 0 then
  begin
    FDocument.NextCell(not Back);
    Exit;
  end;
  if Back or (FDocument.Caret.Offset = 0) or FDocument.HasTextSelection then
  begin
    Change := NoParaChange;
    Change.LevelStep := 1 - 2 * Ord(Back);
    FDocument.FormatParagraphs(Change);
  end
  else
    FDocument.TypeText(#9);
end;

procedure TSlideView.CopyToClipboard;
begin
  if FDocument.HasCaret then
  begin
    if FDocument.HasTextSelection then
      Clipboard.AsText := FDocument.SelectedText;
    Exit;
  end;
  if FDocument.Selected = nil then Exit;
  ClipItems := FDocument.CopySelected;
  ClipText := FDocument.SelectedText;
  { A picture alone has no text. Something must be there to know it again. }
  if ClipText = '' then
    ClipText := ' ';
  Clipboard.AsText := ClipText;
end;

procedure TSlideView.CutToClipboard;
begin
  if FReadOnly then Exit;
  if FDocument.HasCaret and not FDocument.HasTextSelection then Exit;
  CopyToClipboard;
  if FDocument.HasCaret then
    FDocument.Erase(True, False)
  else
    FDocument.DeleteSelected;
end;

procedure TSlideView.PasteFromClipboard;
var
  Text: string;
begin
  if FReadOnly then Exit;
  Text := Clipboard.AsText;
  if not FDocument.HasCaret and (ClipItems <> '') and (Text = ClipText) then
  begin
    FDocument.PasteItems(ClipItems);
    Exit;
  end;
  Text := AdjustLineBreaks(Text, tlbsLF);
  if Trim(Text) = '' then Exit;
  if not FDocument.HasCaret then
    FDocument.AddTextBox(SlideWidth * 0.2 * EmuPerPixel, SlideHeight * 0.4 * EmuPerPixel,
      SlideWidth * 0.6 * EmuPerPixel, 38 * EmuPerPixel);
  FDocument.TypeText(Text, ekOther);
end;

procedure TSlideView.TextInput(const S: string);
begin
  if FReadOnly or (S = '') then Exit;
  FTyping := '';
  FHasWantedX := False;
  if not FDocument.HasCaret and not EditText then Exit;
  FDocument.TypeText(S);
end;

{ Hangul that is still being put together stands at the caret, but is not in the document. }
procedure TSlideView.TextComposition(const S: string);
begin
  if FReadOnly then Exit;
  if S <> '' then
  begin
    if not FDocument.HasCaret and not EditText then Exit;
    if FDocument.HasTextSelection then
      FDocument.Erase(True, False);
  end;
  FTyping := S;
  FBlinkOn := True;
  Invalidate;
end;

function TSlideView.TextInputRect(out R: TRect): Boolean;
var
  Item: TSlideItem;
  Where: TTextPlace;
begin
  R := Rect(0, 0, 1, 20);
  Result := False;
  if FReadOnly then Exit;
  if FDocument.HasCaret then
  begin
    Where := FDocument.Caret;
    R := CaretRect(Where);
    Exit(True);
  end;
  { Typing begins the text of the shape that is selected. }
  Item := FDocument.SelectedItem;
  Result := (Item <> nil) and (Item.Kind = ikShape) and not Item.IsConnector;
  if Result then
    ItemRect(Item.Path, R);
end;

{ Events }

procedure TSlideView.DocumentChanged(Sender: TObject);
var
  I: Integer;
begin
  { A command of a menu can come while the mouse pulls something. The items are gone with their
    page when it was read again. }
  if FPulled <> nil then
  begin
    for I := 0 to FDocument.SlideCount - 1 do
      if FDocument[I].Mark = FPulledMark then
        PutBack;
    FPulled := nil;
    FAction := saNone;
    FGuideX := Unset;
    FGuideY := Unset;
  end;
  FBlinkOn := True;
  if not FDocument.HasCaret then
    FTyping := '';
  Place;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TSlideView.BlinkTimer(Sender: TObject);
begin
  if not FDocument.HasCaret then Exit;
  FBlinkOn := not FBlinkOn;
  Invalidate;
end;

procedure TSlideView.DoEnter;
begin
  inherited DoEnter;
  FBlinkOn := True;
  FBlink.Enabled := True;
  Invalidate;
end;

procedure TSlideView.DoExit;
begin
  FBlink.Enabled := False;
  FBlinkOn := False;
  Invalidate;
  inherited DoExit;
end;

procedure TSlideView.Resize;
begin
  inherited Resize;
  Place;
  Invalidate;
  if FFits and Assigned(FOnZoom) then
    FOnZoom(Self);
end;

function TSlideView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  Result := True;
  if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200))
  else if ssShift in Shift then
    ScrollX := FScrollX - WheelDelta div 2
  else
    ScrollY := FScrollY - WheelDelta div 2;
end;

function TSlideView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Key = vkReturn) or (Key = vkTab) or (Key = vkEscape);
end;

{ The next item on the slide }
procedure TSlideView.SelectNext(Back: Boolean);
var
  Items: TSlideItems;
  I, At, Count: Integer;
begin
  Items := FDocument[FDocument.Current].Items;
  Count := Items.Count;
  if Count = 0 then Exit;
  At := -1;
  if FDocument.Selected <> nil then
    for I := 0 to Count - 1 do
      if SamePath(Items[I].Path, FDocument.Selected[High(FDocument.Selected)]) then
        At := I;
  if (At < 0) and Back then
    At := 0;
  for I := 1 to Count do
  begin
    At := (At + Count + 1 - 2 * Ord(Back)) mod Count;
    if Items[At].Kind = ikHidden then Continue;
    FDocument.Select(Items[At].Path);
    Exit;
  end;
end;

procedure TSlideView.TextKey(var Key: Word; Shift: TShiftState);
var
  Selecting, Command, ByWord, KeepsX: Boolean;
  First, Last, Old: TTextPlace;
  Change: TParaChange;
  Run: TSlideRun;
  Para: TSlideParagraph;
  Anchor: string;
begin
  Selecting := ssShift in Shift;
  Command := Shift * [ssCtrl, ssMeta] <> [];
  ByWord := (ssAlt in Shift) {$ifndef DARWIN} or Command {$endif};
  KeepsX := False;
  Old := FDocument.Caret;
  case Key of
    vkLeft, vkRight:
      if ByWord then
        MoveCaret(FDocument.MoveCaret(Old, Key = vkRight, True), Selecting)
      else if Command then
        MoveToEdge(Key = vkRight, Selecting)
      else if FDocument.HasTextSelection and not Selecting then
      begin
        FDocument.OrderedSelection(First, Last);
        if Key = vkLeft then
          MoveCaret(First, False)
        else
          MoveCaret(Last, False);
      end
      else
        MoveCaret(FDocument.MoveCaret(Old, Key = vkRight, False), Selecting);
    vkUp, vkDown:
      if Command then
      begin
        if Key = vkUp then
          MoveCaret(TextPlace(Old.Item, 0, 0, Old.Row, Old.Cell), Selecting)
        else
          MoveCaret(TextPlace(Old.Item, MaxInt, MaxInt, Old.Row, Old.Cell), Selecting);
      end
      else
      begin
        MoveLines(Key = vkDown, Selecting);
        KeepsX := True;
      end;
    vkHome, vkEnd: MoveToEdge(Key = vkEnd, Selecting);
    vkEscape: FDocument.LeaveText;
    vkBack, vkDelete, vkReturn, vkTab:
      begin
        if FReadOnly then Exit;
        case Key of
          vkBack:
            { The first one takes the sign of the list away. }
            if (Old.Offset = 0) and not FDocument.HasTextSelection and
              FDocument.LookOf(Run, Para, Anchor) and (Para.Look.Bullet.Kind > bkNone) and
              (Old.Row < 0) then
            begin
              Change := NoParaChange;
              Change.Bullet := bkNone;
              FDocument.FormatParagraphs(Change);
            end
            else
              FDocument.Erase(False, ByWord);
          vkDelete: FDocument.Erase(True, ByWord);
          vkReturn:
            if Selecting then
              FDocument.TypeText(#11)
            else
              FDocument.TypeText(#10);
          vkTab:
            if Command then
              Exit
            else
              PressTab(Selecting);
        end;
      end;
  else
    Exit;
  end;
  Key := 0;
  if not KeepsX then
    FHasWantedX := False;
end;

procedure TSlideView.ItemKey(var Key: Word; Shift: TShiftState);
var
  Step, DX, DY: Double;
  Command: Boolean;
begin
  Command := Shift * [ssCtrl, ssMeta] <> [];
  case Key of
    vkLeft, vkRight, vkUp, vkDown:
      if (FDocument.Selected = nil) or FReadOnly then
      begin
        { Nothing is selected: to another slide }
        if Key in [vkLeft, vkUp] then
          GoToSlide(FDocument.Current - 1)
        else
          GoToSlide(FDocument.Current + 1);
      end
      else
      begin
        Step := NudgeStep;
        if Command then
          Step := 1 / FScale;
        DX := 0;
        DY := 0;
        case Key of
          vkLeft: DX := -Step;
          vkRight: DX := Step;
          vkUp: DY := -Step;
          vkDown: DY := Step;
        end;
        FDocument.MoveSelected(DX * EmuPerPixel, DY * EmuPerPixel, ekNudge);
      end;
    vkPrior: GoToSlide(FDocument.Current - 1);
    vkNext: GoToSlide(FDocument.Current + 1);
    vkHome: GoToSlide(0);
    vkEnd: GoToSlide(MaxInt);
    vkBack, vkDelete:
      if not FReadOnly and (FDocument.Selected <> nil) then
        FDocument.DeleteSelected;
    vkReturn, vkF2:
      if not EditText then Exit;
    vkTab:
      if Command then
        Exit
      else
        SelectNext(ssShift in Shift);
    vkEscape:
      if FInsertKind <> '' then
        InsertKind := ''
      else if FDocument.Selected <> nil then
        FDocument.ClearSelection
      else
        Exit;
  else
    Exit;
  end;
  Key := 0;
end;

{ The menu of a program may have these too, and then goes first. }
procedure TSlideView.CommandKey(var Key: Word; Shift: TShiftState);
begin
  if (Shift * [ssCtrl, ssMeta] = []) or (ssAlt in Shift) then Exit;
  case Key of
    Ord('A'): FDocument.SelectAll;
    Ord('C'): CopyToClipboard;
  else
    if FReadOnly then Exit;
    case Key of
      Ord('X'): CutToClipboard;
      Ord('V'): PasteFromClipboard;
      Ord('D'): FDocument.DuplicateSelected(20 * EmuPerPixel, 20 * EmuPerPixel);
      Ord('G'):
        if ssShift in Shift then
          FDocument.Ungroup
        else
          FDocument.Group;
      Ord('Z'):
        if ssShift in Shift then
          FDocument.Redo
        else
          FDocument.Undo;
      Ord('Y'): FDocument.Redo;
    else
      Exit;
    end;
  end;
  Key := 0;
end;

procedure TSlideView.KeyDown(var Key: Word; Shift: TShiftState);
begin
  inherited KeyDown(Key, Shift);
  if (Key = 0) or (FDocument.SlideCount = 0) then Exit;
  if (Key = vkEscape) and not (FAction in [saNone, saText]) then
  begin
    { Everything goes back to where it was. }
    PutBack;
    FPulled := nil;
    FAction := saNone;
    FGuideX := Unset;
    FGuideY := Unset;
    InsertKind := '';
    Key := 0;
    Invalidate;
    Exit;
  end;
  { Nothing else while the mouse pulls something }
  if FPulled <> nil then Exit;
  if FDocument.HasCaret then
    TextKey(Key, Shift)
  else
    ItemKey(Key, Shift);
  if Key <> 0 then
    CommandKey(Key, Shift);
end;

procedure TSlideView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Time: QWord;
  Node, Inner: TSceneNode;
  Where: TTextPlace;
  Action: TSlideAction;
  Index: Integer;
  IsColumn, WasSelected, Adds: Boolean;
  Body: TSlideBody;
  Link: string;

  { The link of the letters there }
  function LinkAt: string;
  var
    I, Before: Integer;
  begin
    Result := '';
    if not PlaceAt(X, Y, Where) or not FDocument.BodyAt(Where, Body) or
      (Where.Para > High(Body.Paragraphs)) then Exit;
    Before := 0;
    for I := 0 to High(Body.Paragraphs[Where.Para].Runs) do
      with Body.Paragraphs[Where.Para].Runs[I] do
      begin
        if (Where.Offset >= Before) and (Where.Offset < Before + Length(Text)) then
          Exit(Link);
        Inc(Before, Length(Text));
      end;
  end;

begin
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  if (X >= RoomWidth) or (Y >= RoomHeight) or (FDocument.SlideCount = 0) then Exit;
  Place;
  FHasWantedX := False;
  FBlinkOn := True;
  FTyping := '';
  ToSlide(X, Y, FStartX, FStartY);
  FNowX := FStartX;
  FNowY := FStartY;
  if (FInsertKind <> '') and (Button = mbLeft) then
  begin
    FAction := saInsert;
    Exit;
  end;
  if Button = mbLeft then
  begin
    FHandle := HandleAt(X, Y, Action);
    if FHandle >= 0 then
    begin
      FAction := Action;
      KeepItems;
      Exit;
    end;
    if TableEdgeAt(FStartX, FStartY, Node, Index, IsColumn) then
    begin
      FHandle := Index;
      FAction := saRow;
      if IsColumn then
        FAction := saColumn;
      KeepItems;
      Exit;
    end;
  end;
  Time := GetTickCount64;
  if (Time - FLastClick < ClickTime) and (Abs(X - FLastPoint.X) < 5) and
    (Abs(Y - FLastPoint.Y) < 5) then
    Inc(FClicks)
  else
    FClicks := 1;
  FLastClick := Time;
  FLastPoint := Point(X, Y);
  Adds := Shift * [ssShift, ssCtrl, ssMeta] <> [];
  { Into the text that has the caret }
  if FDocument.HasCaret then
  begin
    Node := Scene.Find(FDocument.Caret.Item);
    if (Node <> nil) and IsHit(Node, FStartX, FStartY) and PlaceAt(X, Y, Where) then
    begin
      if Button <> mbLeft then
      begin
        { The menu is for what is selected. }
        if not FDocument.HasTextSelection then
          FDocument.SetCaret(Where);
        Exit;
      end;
      if (Shift * [ssCtrl, ssMeta] <> []) and Assigned(FOnLink) then
      begin
        Link := LinkAt;
        if Link <> '' then
        begin
          FOnLink(Self, Link);
          Exit;
        end;
      end;
      case FClicks of
        1:
          begin
            FDocument.SetCaret(Where, ssShift in Shift);
            FAction := saText;
          end;
        2: SelectWord(Where);
      else
        FDocument.SetCaret(TextPlace(Where.Item, Where.Para, 0, Where.Row, Where.Cell));
        FDocument.SetCaret(TextPlace(Where.Item, Where.Para, MaxInt, Where.Row, Where.Cell), True);
      end;
      Exit;
    end;
  end;
  Node := NodeAt(FStartX, FStartY);
  if Node = nil then
  begin
    if not Adds then
      FDocument.ClearSelection;
    if FDocument.HasCaret then
      FDocument.LeaveText;
    if Button = mbLeft then
      FAction := saBand;
    Exit;
  end;
  { Inside of a group that is selected, or that has something selected }
  if (Node.Item.Kind = ikGroup) and not Adds and (FDocument.Selected <> nil) and
    (Length(FDocument.Selected[0]) >= Length(Node.Item.Path)) and
    SamePath(Copy(FDocument.Selected[0], 0, Length(Node.Item.Path)), Node.Item.Path) and
    ((FClicks > 1) or (Length(FDocument.Selected[0]) > Length(Node.Item.Path))) then
  begin
    Inner := InnerAt(Node, FStartX, FStartY);
    while Inner <> nil do
    begin
      Node := Inner;
      Inner := nil;
      if Node.Item.Kind = ikGroup then
        Inner := InnerAt(Node, FStartX, FStartY);
    end;
  end;
  WasSelected := FDocument.IsSelected(Node.Item.Path);
  if Button <> mbLeft then
  begin
    if not WasSelected then
      FDocument.Select(Node.Item.Path);
    Exit;
  end;
  if Adds then
  begin
    FDocument.Select(Node.Item.Path, True);
    if not FDocument.IsSelected(Node.Item.Path) then Exit;
  end
  else if not WasSelected or FDocument.HasCaret then
    FDocument.Select(Node.Item.Path);
  if FReadOnly then Exit;
  Node := Scene.Find(FDocument.Selected[High(FDocument.Selected)]);
  if Node = nil then Exit;
  { Two clicks go into the text, and one is enough for a place that waits for it and for a table
    that is selected already. }
  if not Adds and ((FClicks > 1) or (Node.Item.Holder <> '') and not Node.Item.Body.HasLetters and
    (HolderHint(Node.Item.Holder) <> '') or WasSelected and (Node.Item.Kind = ikTable)) and
    (Node.Item.Kind in [ikShape, ikTable]) and not Node.IsLine then
  begin
    FDocument.SetCaret(TextPlace(Node.Item.Path, 0, 0, Ord(Node.Item.Kind = ikTable) - 1,
      Ord(Node.Item.Kind = ikTable) - 1));
    if PlaceAt(X, Y, Where) then
      FDocument.SetCaret(Where);
    if FDocument.HasCaret then
    begin
      if (FClicks > 1) and Node.Item.Body.HasLetters then
        FDocument.SetCaret(Where)
      else
        FAction := saText;
      Exit;
    end;
  end;
  FAction := saWait;
end;

procedure TSlideView.MouseMove(Shift: TShiftState; X, Y: Integer);
const
  HandleCursors: array[0..3] of TCursor = (crSizeNWSE, crSizeNS, crSizeNESW, crSizeWE);
var
  Where: TTextPlace;
  Wanted: TCursor;
  Action: TSlideAction;
  Index: Integer;
  Node: TSceneNode;
  IsColumn: Boolean;
  SlideX, SlideY: Double;
begin
  inherited MouseMove(Shift, X, Y);
  if FDocument.SlideCount = 0 then Exit;
  Place;
  if (FAction <> saNone) and not (ssLeft in Shift) then
  begin
    PutBack;
    FPulled := nil;
    FAction := saNone;
    Invalidate;
  end;
  ToSlide(X, Y, SlideX, SlideY);
  if FAction <> saNone then
  begin
    FNowX := SlideX;
    FNowY := SlideY;
    case FAction of
      saText:
        if PlaceAt(X, Y, Where) then
          FDocument.SetCaret(Where, True);
      saBand, saInsert: Invalidate;
      saWait:
        if (Abs(X - FLastPoint.X) > 3) or (Abs(Y - FLastPoint.Y) > 3) then
        begin
          FAction := saMove;
          KeepItems;
          Pull(Shift);
        end;
    else
      Pull(Shift);
    end;
    Exit;
  end;
  if FInsertKind <> '' then
  begin
    Cursor := crCross;
    Exit;
  end;
  Wanted := crArrow;
  if (X < RoomWidth) and (Y < RoomHeight) then
  begin
    Index := HandleAt(X, Y, Action);
    if Index >= 0 then
    begin
      case Action of
        saResize:
          { A handle of an item that is turned points to another side. }
          Wanted := HandleCursors[(Index + Round(SelectedNode.Box.Rotation / 45)) and 3];
        saRotate: Wanted := crHandPoint;
      else
        Wanted := crCross;
      end;
    end
    else if TableEdgeAt(SlideX, SlideY, Node, Index, IsColumn) then
    begin
      Wanted := crVSplit;
      if IsColumn then
        Wanted := crHSplit;
    end
    else
    begin
      Node := NodeAt(SlideX, SlideY);
      if (Node <> nil) and (FDocument.HasCaret and SamePath(Node.Item.Path,
        FDocument.Caret.Item) or (Node.Item.Holder <> '') and not Node.Item.Body.HasLetters and
        (HolderHint(Node.Item.Holder) <> '')) then
        Wanted := crIBeam
      else if Node <> nil then
        Wanted := crSizeAll;
    end;
  end;
  Cursor := Wanted;
end;

procedure TSlideView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  I, K: Integer;
  PX, PY: Double;
  IsInside: Boolean;
begin
  if Button = mbLeft then
  begin
    ToSlide(X, Y, FNowX, FNowY);
    case FAction of
      saInsert: FinishInsert;
      saBand:
        begin
          FAction := saNone;
          { All that is completely inside }
          for I := 0 to Scene.Count - 1 do
          begin
            if Scene[I].IsDecoration or FDocument.IsSelected(Scene[I].Item.Path) then Continue;
            IsInside := True;
            for K := 0 to 3 do
            begin
              PX := Scene[I].Box.W * Ord(Odd(K));
              PY := Scene[I].Box.H * (K div 2);
              Scene[I].ToSlide(PX, PY);
              IsInside := IsInside and (PX >= Min(FStartX, FNowX)) and
                (PX <= Max(FStartX, FNowX)) and (PY >= Min(FStartY, FNowY)) and
                (PY <= Max(FStartY, FNowY));
            end;
            if IsInside then
              FDocument.Select(Scene[I].Item.Path, True);
          end;
          Invalidate;
        end;
      saNone, saWait, saText: FAction := saNone;
    else
      FinishPull(Shift);
    end;
  end;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ Drawing }

procedure TSlideView.DrawPolygon(Canvas: TVectorCanvas; const Points: array of Double; Fill,
  Line: TColor; Width: Double; Closed: Boolean);
var
  Path: TVectorPath;
  I: Integer;
  X, Y: Double;
begin
  Path := TVectorPath.Create;
  try
    for I := 0 to Length(Points) div 2 - 1 do
    begin
      X := Points[2 * I];
      Y := Points[2 * I + 1];
      ToView(X, Y);
      if I = 0 then
        Path.MoveTo(X, Y)
      else
        Path.LineTo(X, Y);
    end;
    if Closed then
      Path.Close;
    Canvas.FillColor := Fill;
    Canvas.StrokeColor := Line;
    Canvas.StrokeWidth := Width;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TSlideView.DrawFrame(Canvas: TVectorCanvas; Node: TSceneNode; Color: TColor);
var
  Points: array[0..7] of Double;
  I: Integer;
begin
  for I := 0 to 3 do
  begin
    Points[2 * I] := Node.Box.W * Ord(I in [1, 2]);
    Points[2 * I + 1] := Node.Box.H * Ord(I >= 2);
    Node.ToSlide(Points[2 * I], Points[2 * I + 1]);
  end;
  DrawPolygon(Canvas, Points, clNone, Color);
end;

{ What is selected in the text }
procedure TSlideView.DrawSelection(Canvas: TSlideCanvas);
var
  First, Last: TTextPlace;
  Node: TSceneNode;
  Layout: TTextLayout;
  CellX, CellY: Double;
  Quads: TTextQuads;
  I, K, Row1, Cell1, Row2, Cell2, Col1, Col2: Integer;
  Path: TSlidePath;

  procedure Fill(const Points: array of Double);
  begin
    Path.Clear;
    Path.M(Points[0], Points[1]);
    Path.L(Points[2], Points[3]);
    Path.L(Points[4], Points[5]);
    Path.L(Points[6], Points[7]);
    Path.Z;
    Canvas.FillPath(Path, SolidInk(TextSelection));
  end;

  procedure FillCell(const Cell: TSceneCell);
  var
    Points: array[0..7] of Double;
    N: Integer;
  begin
    for N := 0 to 3 do
    begin
      Points[2 * N] := Cell.X + Cell.W * Ord(N in [1, 2]);
      Points[2 * N + 1] := Cell.Y + Cell.H * Ord(N >= 2);
      Node.ToSlide(Points[2 * N], Points[2 * N + 1]);
    end;
    Fill(Points);
  end;

begin
  if not FDocument.HasTextSelection then Exit;
  FDocument.OrderedSelection(First, Last);
  if not InSameText(First, Last) then
  begin
    { Whole cells }
    if not FDocument.SelectedCells(Row1, Cell1, Row2, Cell2) then Exit;
    Node := Scene.Find(First.Item);
    if Node = nil then Exit;
    Col1 := MaxInt;
    Col2 := -1;
    for I := 0 to High(Node.Cells) do
      if (Node.Cells[I].Row = Row1) and (Node.Cells[I].Index = Cell1) or
        (Node.Cells[I].Row = Row2) and (Node.Cells[I].Index = Cell2) then
      begin
        Col1 := Min(Col1, Node.Cells[I].Col);
        Col2 := Max(Col2, Node.Cells[I].Col + Node.Cells[I].ColSpan - 1);
      end;
    for I := 0 to High(Node.Cells) do
      if (Node.Cells[I].Row >= Row1) and (Node.Cells[I].Row <= Row2) and
        (Node.Cells[I].Col >= Col1) and (Node.Cells[I].Col <= Col2) then
        FillCell(Node.Cells[I]);
    Exit;
  end;
  if not LayoutOf(First, Node, Layout, CellX, CellY) then Exit;
  Quads := QuadsBetween(Layout, FMetrics, First.Para, First.Offset, Last.Para, Last.Offset);
  for I := 0 to High(Quads) do
  begin
    for K := 0 to 3 do
      TextToSlide(Node, CellX, CellY, Quads[I][2 * K], Quads[I][2 * K + 1]);
    Fill(Quads[I]);
  end;
end;

procedure TSlideView.DrawCaret(Canvas: TVectorCanvas);
var
  Where: TTextPlace;
  Node: TSceneNode;
  Layout: TTextLayout;
  CellX, CellY: Double;
  Bar: TCaretBar;
begin
  Where := FDocument.Caret;
  Inc(Where.Offset, Length(FTyping));
  if not LayoutOf(Where, Node, Layout, CellX, CellY) then Exit;
  if not CaretBarAt(Layout, FMetrics, Where.Para, Where.Offset, Bar) then Exit;
  TextToSlide(Node, CellX, CellY, Bar.X1, Bar.Y1);
  TextToSlide(Node, CellX, CellY, Bar.X2, Bar.Y2);
  DrawPolygon(Canvas, [Bar.X1, Bar.Y1, Bar.X2, Bar.Y2], clNone, SelectColor, Max(1, 1.5 * FScale),
    False);
end;

procedure TSlideView.DrawChrome(Canvas: TVectorCanvas);
var
  I, K: Integer;
  Node: TSceneNode;
  Points: TDoubles;

  procedure Dot(PX, PY: Double; Color: TColor);
  begin
    ToView(PX, PY);
    DrawBox(Canvas, PX - HandleSize / 2, PY - HandleSize / 2, HandleSize, HandleSize,
      HandleSize / 2, Color, SelectColor);
  end;

  procedure Square(PX, PY: Double);
  begin
    ToView(PX, PY);
    DrawBox(Canvas, PX - HandleSize / 2, PY - HandleSize / 2, HandleSize, HandleSize, 0, clWhite,
      SelectColor);
  end;

begin
  { Places that wait for something have a frame. }
  for I := 0 to Scene.Count - 1 do
    if not Scene[I].IsDecoration and (Scene[I].Item.Holder <> '') and
      (Scene[I].Item.Kind = ikShape) and not Scene[I].Item.Body.HasLetters and
      not FDocument.IsSelected(Scene[I].Item.Path) and
      (HolderHint(Scene[I].Item.Holder) <> '') then
    begin
      Canvas.SetDash([3, 3]);
      DrawFrame(Canvas, Scene[I], TColor($A0A0A0));
      Canvas.SetDash([]);
    end;
  for I := 0 to High(FDocument.Selected) do
  begin
    Node := Scene.Find(FDocument.Selected[I]);
    if Node = nil then Continue;
    if not Node.IsLine then
    begin
      if FDocument.HasCaret then
        Canvas.SetDash([4, 3]);
      DrawFrame(Canvas, Node, SelectColor);
      Canvas.SetDash([]);
    end;
    if (Length(FDocument.Selected) > 1) and not Node.IsLine then Continue;
    Points := HandlesOf(Node);
    if FReadOnly then Continue;
    if Length(Points) = 4 then
    begin
      Dot(Points[0], Points[1], clWhite);
      Dot(Points[2], Points[3], clWhite);
      Continue;
    end;
    if not (Node.Item.Kind in [ikTable, ikChart, ikFrame]) then
    begin
      DrawPolygon(Canvas, [Points[2], Points[3], Points[16], Points[17]], clNone, SelectColor, 1,
        False);
      Dot(Points[16], Points[17], clWhite);
    end;
    for K := 0 to 7 do
      Square(Points[2 * K], Points[2 * K + 1]);
    Points := AdjustsOf(Node);
    for K := 0 to Length(Points) div 2 - 1 do
      Dot(Points[2 * K], Points[2 * K + 1], AdjustColor);
  end;
  if FGuideX <> Unset then
    DrawPolygon(Canvas, [FGuideX, 0, FGuideX, SlideHeight], clNone, SelectColor, 1, False);
  if FGuideY <> Unset then
    DrawPolygon(Canvas, [0, FGuideY, SlideWidth, FGuideY], clNone, SelectColor, 1, False);
  if FAction in [saBand, saInsert] then
  begin
    if (FAction = saInsert) and IsLineKind(FInsertKind) then
      DrawPolygon(Canvas, [FStartX, FStartY, FNowX, FNowY], clNone, SelectColor, 1, False)
    else
    begin
      Canvas.SetDash([4, 3]);
      DrawPolygon(Canvas, [FStartX, FStartY, FNowX, FStartY, FNowX, FNowY, FStartX, FNowY],
        clNone, SelectColor);
      Canvas.SetDash([]);
    end;
  end;
end;

procedure TSlideView.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
var
  Slide: TSlideCanvas;
  X, Y: Double;
  Room: TSlidePath;
begin
  Place;
  ACanvas.Scale := 1;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  DrawBox(ACanvas, 0, 0, AWidth, AHeight, 0, UiCanvas);
  if Scene = nil then
  begin
    DrawLabel(ACanvas, AWidth / 2 - 90, AHeight / 2, '슬라이드가 없습니다', 14, UiSecondary);
    Exit;
  end;
  X := Origin(False);
  Y := Origin(True);
  { A shadow around it }
  DrawBox(ACanvas, X - 1, Y - 1, SlideWidth * FScale + 2, SlideHeight * FScale + 3, 1,
    TColor($CDCDCD));
  Slide := NewSlideCanvas(ATarget, ACanvas);
  try
    Slide.Save;
    Room.Clear;
    Room.Rect(0, 0, RoomWidth, RoomHeight);
    Slide.Clip(Room);
    Slide.Move(X, Y);
    Slide.Stretch(FScale, FScale);
    FDrawer.DrawScene(Slide, Scene, FDocument.Current);
    DrawSelection(Slide);
    Slide.Restore;
  finally
    Slide.Free;
  end;
  DrawChrome(ACanvas);
  if Focused and FBlinkOn and FDocument.HasCaret and not FDocument.HasTextSelection then
    DrawCaret(ACanvas);
end;

procedure TSlideView.Paint;
var
  Drawing: TVectorCanvas;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing, Canvas, ClientWidth, ClientHeight);
  finally
    Drawing.Free;
  end;
end;

{ TSlideStrip }

type
  TStripPicture = class
    Bitmap: TBitmap;
    Mark: Integer;
    destructor Destroy; override;
  end;

destructor TStripPicture.Destroy;
begin
  Bitmap.Free;
  inherited Destroy;
end;

constructor TSlideStrip.Create(AOwner: TComponent);
begin
  FFrom := -1;
  FDrop := -1;
  FShown := -1;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents];
  FPictures := TStringList.Create;
  FPictures.OwnsObjects := True;
  FBar := TScrollBar.Create(Self);
  FBar.Kind := sbVertical;
  FBar.Visible := False;
  FBar.SmallChange := 40;
  FBar.OnChange := ScrollBarChanged;
  InsertInternal(FBar);
  { The picture of a slide follows a little later, so that typing does not wait for it. }
  FTimer := TTimer.Create(Self);
  FTimer.Interval := 250;
  FTimer.Enabled := False;
  FTimer.OnTimer := TimerDone;
  SetBounds(0, 0, 180, 400);
end;

destructor TSlideStrip.Destroy;
begin
  inherited Destroy;
  FPictures.Free;
end;

procedure TSlideStrip.Clear;
begin
  FPictures.Clear;
  FScrollY := 0;
  FShown := -1;
  Place;
  Invalidate;
end;

procedure TSlideStrip.TimerDone(Sender: TObject);
begin
  FTimer.Enabled := False;
  Invalidate;
end;

procedure TSlideStrip.SlidesChanged;
var
  R: TRect;
begin
  if FView = nil then Exit;
  FTimer.Enabled := False;
  FTimer.Enabled := True;
  Place;
  if FView.Document.Current <> FShown then
  begin
    FShown := FView.Document.Current;
    R := RectOf(FShown);
    if R.Top < 0 then
      ScrollY := FScrollY + R.Top - StripMargin
    else if R.Bottom > ClientHeight then
      ScrollY := FScrollY + R.Bottom - ClientHeight + StripMargin;
  end;
  Invalidate;
end;

function TSlideStrip.RectOf(Index: Integer): TRect;
var
  Wide, Tall: Integer;
begin
  Wide := Max(20, ClientWidth - Backend.ScrollBarSize - 2 * StripMargin - StripNumbers);
  Tall := Wide * 9 div 16;
  if FView <> nil then
    Tall := Max(8, Round(Wide * FView.SlideHeight / FView.SlideWidth));
  Result := Bounds(StripMargin + StripNumbers, StripMargin + Index * (Tall + StripGap) - FScrollY,
    Wide, Tall);
end;

function TSlideStrip.SlideAt(Y: Integer): Integer;
var
  R: TRect;
begin
  Result := -1;
  if FView = nil then Exit;
  R := RectOf(0);
  Result := Floor((Y - R.Top) / (R.Bottom - R.Top + StripGap));
  if (Result < 0) or (Result >= FView.Document.SlideCount) then
    Result := -1;
end;

procedure TSlideStrip.Place;
var
  Content, Bar: Integer;
  R: TRect;
begin
  if (FView = nil) or (FBar = nil) or (csDestroying in ComponentState) then Exit;
  R := RectOf(0);
  Content := 2 * StripMargin + FView.Document.SlideCount * (R.Bottom - R.Top + StripGap);
  Bar := Backend.ScrollBarSize;
  FScrollY := EnsureRange(FScrollY, 0, Max(0, Content - ClientHeight));
  FBar.OnChange := nil;
  FBar.Visible := Content > ClientHeight;
  FBar.PageSize := 0;
  FBar.Max := Max(0, Content - 1);
  FBar.PageSize := Max(1, ClientHeight);
  FBar.LargeChange := Max(1, ClientHeight - 60);
  FBar.Position := FScrollY;
  FBar.SetBounds(ClientWidth - Bar, 0, Bar, ClientHeight);
  FBar.OnChange := ScrollBarChanged;
end;

procedure TSlideStrip.ScrollBarChanged(Sender: TObject);
begin
  FScrollY := FBar.Position;
  Invalidate;
end;

procedure TSlideStrip.SetScrollY(Value: Integer);
begin
  FScrollY := Value;
  Place;
  Invalidate;
end;

procedure TSlideStrip.Resize;
begin
  inherited Resize;
  Place;
  Invalidate;
end;

function TSlideStrip.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  ScrollY := FScrollY - WheelDelta div 2;
  Result := True;
end;

function TSlideStrip.PictureOf(Index: Integer): TBitmap;
var
  Page: TSlidePage;
  Found, Wide, Tall: Integer;
  Entry: TStripPicture;
  R: TRect;
begin
  Page := FView.Document[Index];
  R := RectOf(Index);
  { Screens with a high density show more points. }
  Wide := (R.Right - R.Left) * 2;
  Tall := (R.Bottom - R.Top) * 2;
  Found := FPictures.IndexOf(Page.PartName);
  if Found >= 0 then
  begin
    Entry := TStripPicture(FPictures.Objects[Found]);
    if (Entry.Bitmap.Width = Wide) and (Entry.Bitmap.Height = Tall) and
      ((Entry.Mark = Page.Mark) or FTimer.Enabled) then
      Exit(Entry.Bitmap);
    FPictures.Delete(Found);
  end;
  Entry := TStripPicture.Create;
  FPictures.AddObject(Page.PartName, Entry);
  Entry.Mark := Page.Mark;
  Entry.Bitmap := TBitmap.Create;
  Entry.Bitmap.SetSize(Wide, Tall);
  FView.Drawer.DrawTo(Entry.Bitmap.Canvas, Index, 0, 0, Wide);
  Result := Entry.Bitmap;
end;

procedure TSlideStrip.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
var
  I: Integer;
  R: TRect;
  Ink: TColor;
  IsCurrent: Boolean;
  Text: string;
begin
  DrawBox(ACanvas, 0, 0, ClientWidth, ClientHeight, 0, UiSubtle);
  DrawBox(ACanvas, ClientWidth - 1, 0, 1, ClientHeight, 0, UiBorder);
  if FView = nil then Exit;
  for I := 0 to FView.Document.SlideCount - 1 do
  begin
    R := RectOf(I);
    if (R.Bottom < 0) or (R.Top > ClientHeight) then Continue;
    IsCurrent := I = FView.Document.Current;
    if ATarget <> nil then
      ATarget.StretchDraw(R, PictureOf(I));
    if IsCurrent then
      DrawBox(ACanvas, R.Left - 3, R.Top - 3, R.Right - R.Left + 6, R.Bottom - R.Top + 6, 4,
        clNone, SelectColor, 2)
    else
      DrawBox(ACanvas, R.Left - 1, R.Top - 1, R.Right - R.Left + 2, R.Bottom - R.Top + 2, 2,
        clNone, UiBorderStrong);
    { The number stands beside its slide, not on it. }
    Text := IntToStr(I + 1);
    Ink := UiSecondary;
    if IsCurrent then
      Ink := UiAccentDark;
    DrawLabel(ACanvas, R.Left - 8 - ACanvas.TextWidth(Text), R.Top + 8, Text, 11, Ink, IsCurrent);
    if FView.Document[I].IsHidden then
    begin
      { It is left out when the slides are shown. }
      DrawLines(ACanvas, Format('M%d %dL%d %d', [R.Left, R.Top, R.Right, R.Bottom]),
        UiTertiary, 1);
      DrawBox(ACanvas, R.Left + 4, R.Bottom - 20, 32, 16, 4, UiSecondary);
      DrawLabel(ACanvas, R.Left + 9, R.Bottom - 12, '숨김', 11, clWhite);
    end;
  end;
  if FPulling and (FDrop >= 0) then
  begin
    R := RectOf(FDrop);
    DrawBox(ACanvas, R.Left - 2, R.Top - StripGap / 2 - 2, R.Right - R.Left + 4, 3, 1.5,
      SelectColor);
  end;
end;

procedure TSlideStrip.Paint;
var
  Drawing: TVectorCanvas;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing, Canvas);
  finally
    Drawing.Free;
  end;
end;

procedure TSlideStrip.KeyDown(var Key: Word; Shift: TShiftState);
begin
  inherited KeyDown(Key, Shift);
  if FView = nil then Exit;
  case Key of
    vkUp, vkLeft, vkPrior: FView.GoToSlide(FView.Document.Current - 1);
    vkDown, vkRight, vkNext: FView.GoToSlide(FView.Document.Current + 1);
    vkHome: FView.GoToSlide(0);
    vkEnd: FView.GoToSlide(MaxInt);
    vkBack, vkDelete:
      if not FView.ReadOnly then
        FView.Document.DeleteSlide;
  else
    Exit;
  end;
  Key := 0;
end;

procedure TSlideStrip.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  { The keys are for the slides now. }
  TabStop := True;
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  FFrom := SlideAt(Y);
  if FFrom < 0 then Exit;
  FStart := Y;
  FPulling := False;
  FView.GoToSlide(FFrom);
  if Button <> mbLeft then
    FFrom := -1;
end;

procedure TSlideStrip.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  R: TRect;
begin
  inherited MouseMove(Shift, X, Y);
  if (FFrom < 0) or FView.ReadOnly then Exit;
  if not (ssLeft in Shift) then
  begin
    FFrom := -1;
    FPulling := False;
    Invalidate;
    Exit;
  end;
  if Abs(Y - FStart) > 5 then
    FPulling := True;
  if not FPulling then Exit;
  if Y < 0 then
    ScrollY := FScrollY + Y div 2
  else if Y > ClientHeight then
    ScrollY := FScrollY + (Y - ClientHeight) div 2;
  R := RectOf(0);
  FDrop := EnsureRange(Round((Y - R.Top) / (R.Bottom - R.Top + StripGap)), 0,
    FView.Document.SlideCount);
  Invalidate;
end;

procedure TSlideStrip.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  From, Target: Integer;
begin
  From := FFrom;
  Target := FDrop;
  FFrom := -1;
  FDrop := -1;
  if FPulling and (From >= 0) and (Target >= 0) then
  begin
    FPulling := False;
    { Its own place no longer counts. }
    if Target > From then
      Dec(Target);
    if Target <> From then
      FView.Document.MoveSlide(From, Target);
  end;
  FPulling := False;
  Invalidate;
  inherited MouseUp(Button, Shift, X, Y);
end;

end.
