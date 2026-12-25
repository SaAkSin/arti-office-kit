{ Shows a HWP or HWPX document as pages and lets the user edit it. }
unit Office.HwpView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Backend, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.ExtCtrls,
  Vcl.Menus, Vcl.VectorGraphics, Office.Hwp.Types, Office.Hwp.Document, Office.Hwp.Layout,
  Office.Hwp.Paint, Office.Hwp.Edit, Office.Hwp.Places, Office.Slide.Text, Office.Slide.Canvas;

type
  THwpLinkEvent = procedure(Sender: TObject; const Link: string) of object;
  THwpObjectEvent = procedure(Sender: TObject; Control: THwpObject) of object;

  THwpAction = (waNone, waSelect, waColumn, waRow, waSize, waMove);

  THwpView = class(TCustomControl)
  private
    FAction: THwpAction;
    FBlink: TTimer;
    FBlinkOn: Boolean;
    FClicks: Integer;
    FDocument: THwpDocument;
    FEditor: THwpEditor;
    FLayout: THwpLayout;
    FMetrics: TSlideMetrics;
    FPainter: THwpPainter;
    FPlaces: THwpPlaces;
    { The change of the text that is on the pages }
    FShown: Int64;
    { Where something is pulled to, on the page }
    FDragX, FDragY, FDragStart: Integer;
    FDragPage: Integer;
    FDragTable: THwpTable;
    FDragIndex: Integer;
    { The corners and sides from the top left one, clockwise }
    FHandle: Integer;
    { The rectangle of the picture while it is pulled }
    FArea: THwpSpot;
    FHorzBar, FVertBar: TScrollBar;
    FLastClick: QWord;
    FLastPoint: TPoint;
    { The page with the caret. A header is on many of them. }
    FPage: Integer;
    FPlacing: Boolean;
    FReadOnly: Boolean;
    FScale: Double;
    FScrollX, FScrollY: Integer;
    FTops: array of Double;
    FContentWidth, FContentHeight: Double;
    FHasWantedX: Boolean;
    FWantedX: Integer;
    { What is selected while a page is drawn }
    FMarksText: Boolean;
    FMarkFirst, FMarkLast: THwpPlace;
    FMarksCells: THwpCellRange;
    FMarkFrom, FMarkTill: Integer;
    FMarkColor: LongWord;
    FOnChange, FOnZoom: TNotifyEvent;
    FOnLink: THwpLinkEvent;
    FOnOpenObject: THwpObjectEvent;
    procedure Adopt(ADocument: THwpDocument);
    procedure BlinkTimer(Sender: TObject);
    procedure ScrollBarChanged(Sender: TObject);
    procedure DocumentChanged(Sender: TObject);
    function NewBar(Kind: TScrollBarKind): TScrollBar;
    procedure PlacePages;
    procedure ShowBars;
    procedure SetScale(Value: Double);
    procedure SetScrollY(Value: Integer);
    procedure SetScrollX(Value: Integer);
    procedure SetReadOnly(Value: Boolean);
    function GetCurrentPage: Integer;
    function PixelsPerUnit: Double;
    function PageLeft(Page: Integer): Double;
    function RoomWidth: Integer;
    function RoomHeight: Integer;
    function Story: THwpControl;
    { The page at a point, and the point on it }
    function PageAt(X, Y: Integer; out PageX, PageY: Integer): Integer;
    function FindSelected(out Page: Integer; out Spot: THwpSpot): Boolean;
    function CanSize(Control: THwpObject): Boolean;
    function HandleAt(X, Y: Integer): Integer;
    procedure MoveCaret(const Place: THwpPlace; Selecting: Boolean);
    procedure MoveLines(Down: Boolean; Count: Integer; Selecting: Boolean);
    procedure FinishDrag;
    procedure PressTab(Back: Boolean);
    procedure PressEscape(out IsUsed: Boolean);
    procedure PrepareMarks;
    procedure MarkLine(Canvas: TSlideCanvas; Line: THwpLineBox; X, Y: Integer);
    procedure MarkCell(Canvas: TSlideCanvas; Cell: THwpCell; X, Y, Width, Height: Integer);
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
    { Either form. The bytes tell which one it is. }
    procedure LoadFromBytes(const Data: TBytes);
    procedure LoadFromFile(const FileName: string);
    { HWPX when the name ends with .hwpx. Writes to a file next to it first, so that the old one
      stays when this fails. }
    procedure SaveToFile(const FileName: string);
    { What a file with this name would not have of the document }
    procedure ListLosses(const FileName: string; Losses: TStrings);
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    { As text, without the look that it had }
    procedure PastePlain;
    { Puts a picture into the text, no larger than the room for it }
    procedure InsertPictureFile(const FileName: string);
    { A new formula at the caret, or another script for the one that is given }
    procedure SetEquation(Equation: THwpEquation; const Script: string);
    function PlaceAt(X, Y: Integer): THwpPlace;
    { Where the caret would stand, on the control }
    function CaretRect(const Place: THwpPlace): TRect;
    procedure ShowCaret;
    { The place in the text at the top }
    procedure ScrollTo(const Place: THwpPlace);
    { Goes to the header or the footer of the page with the caret, and back to the text }
    procedure EditHeader(IsHeader: Boolean);
    procedure CloseHeader;
    function InHeader: Boolean;
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
    { A page for the printer, with its corner at X and Y. Size is what a pixel of the screen
      becomes. }
    procedure DrawPage(ATarget: TCanvas; Page: Integer; X, Y, Size: Double);
    procedure Zoom(Factor: Double);
    { As large as the width of the control allows }
    procedure ZoomToWidth;
    function PageCount: Integer;
    { In pixels at the size of paper }
    function PageSize(Page: Integer): TPoint;
    { Of the page with the caret, from 0 }
    property CurrentPage: Integer read GetCurrentPage;
    property Document: THwpDocument read FDocument;
    property Editor: THwpEditor read FEditor;
    property Layout: THwpLayout read FLayout;
    property Places: THwpPlaces read FPlaces;
    { 1 is the size on paper. }
    property Scale: Double read FScale write SetScale;
    property ScrollX: Integer read FScrollX write SetScrollX;
    property ScrollY: Integer read FScrollY write SetScrollY;
  published
    property Align;
    property Anchors;
    property Enabled;
    property PopupMenu;
    property ReadOnly: Boolean read FReadOnly write SetReadOnly default False;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The document, or what is selected in it, has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { A link was clicked with Command }
    property OnLink: THwpLinkEvent read FOnLink write FOnLink;
    { A formula was clicked twice }
    property OnOpenObject: THwpObjectEvent read FOnOpenObject write FOnOpenObject;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

{ Reads either form }
function ReadHwpBytes(const Data: TBytes): THwpDocument;

{ As HWPX when the name ends so, and as HWP otherwise. The file is only replaced when all went
  well. }
procedure SaveHwpFile(Document: THwpDocument; const FileName: string);

implementation

uses
  Math, System.UITypes, Vcl.Forms, Vcl.Clipbrd, Office.Ui, Office.Hwp.Binary, Office.Hwp.Xml,
  Office.Hwp.Blank, Office.Hwp.Equation, Office.Slide.Picture, Office.Slide.Shapes,
  Office.Word.Paint;

const
  { In pixels, whatever the scale is }
  PageGap = 16;
  PageMargin = 24;
  SelectionColor = $FFC5C9F2;
  QuietSelection = $FFE0E2E6;
  MaxPictureFile = 20 * 1024 * 1024;
  HandleSize = 8;
  { Where the handles are, as a part of the width and of the height }
  HandlePlaces: array[0..7, 0..1] of Double = ((0, 0), (0.5, 0), (1, 0), (1, 0.5), (1, 1),
    (0.5, 1), (0, 1), (0, 0.5));

var
  { What was copied from any document, and the text that the clipboard has for it }
  HwpClip: THwpClip;
  HwpClipText: string;

function ReadHwpBytes(const Data: TBytes): THwpDocument;
const
  OldSign = 'HWP Document File V3';
var
  Start: RawByteString;
begin
  SetLength(Start, Min(Length(Data), Length(OldSign)));
  if Start <> '' then
    Move(Data[0], Start[1], Length(Start));
  if Start = OldSign then
    raise EHwpFile.Create('한글 3.0 문서는 열 수 없습니다. 한글에서 다시 저장한 뒤 열어 주세요.');
  if Copy(Start, 1, 2) = 'PK' then
    Result := ReadHwpx(Data)
  else
    Result := ReadHwp(Data);
end;

{ THwpView }

constructor THwpView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FMetrics := TScreenMetrics.Create;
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

destructor THwpView.Destroy;
begin
  if FEditor <> nil then
    FEditor.OnChange := nil;
  inherited Destroy;
  FPainter.Free;
  FPlaces.Free;
  FLayout.Free;
  FEditor.Free;
  FDocument.Free;
  FMetrics.Free;
end;

function THwpView.NewBar(Kind: TScrollBarKind): TScrollBar;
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

{ Takes the document over. The one before goes. }
procedure THwpView.Adopt(ADocument: THwpDocument);
begin
  if FEditor <> nil then
    FEditor.OnChange := nil;
  FreeAndNil(FPainter);
  FreeAndNil(FPlaces);
  FreeAndNil(FLayout);
  FreeAndNil(FEditor);
  FDocument.Free;
  FDocument := ADocument;
  FEditor := THwpEditor.Create(FDocument);
  FLayout := THwpLayout.Create(FDocument);
  FPlaces := THwpPlaces.Create(FEditor, FLayout);
  FPainter := THwpPainter.Create(FLayout, FMetrics);
  FPainter.ShowsGridlines := True;
  FPainter.OnLine := MarkLine;
  FPainter.OnCell := MarkCell;
  FShown := -1;
  FAction := waNone;
  FTops := nil;
  FPage := 0;
  FScrollX := 0;
  FScrollY := 0;
  FHasWantedX := False;
  FEditor.OnChange := DocumentChanged;
  DocumentChanged(Self);
end;

procedure THwpView.NewDocument;
begin
  Adopt(ReadHwp(BlankHwp));
end;

procedure THwpView.LoadFromBytes(const Data: TBytes);
begin
  Adopt(ReadHwpBytes(Data));
  { Those who gave it out do not want it changed, and it cannot be written again. }
  ReadOnly := FDocument.IsDistributed;
end;

procedure THwpView.LoadFromFile(const FileName: string);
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

function IsXmlName(const FileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(FileName), '.hwpx');
end;

procedure SaveHwpFile(Document: THwpDocument; const FileName: string);
var
  Stream: TFileStream;
  Data: TBytes;
  Fresh: string;
begin
  if IsXmlName(FileName) then
    Data := WriteHwpx(Document)
  else
    Data := WriteHwp(Document);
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
end;

procedure THwpView.SaveToFile(const FileName: string);
begin
  PlacePages;
  FPlaces.KeepTabs;
  SaveHwpFile(FDocument, FileName);
  FEditor.MarkSaved;
end;

procedure THwpView.ListLosses(const FileName: string; Losses: TStrings);
begin
  PlacePages;
  FPlaces.KeepTabs;
  if IsXmlName(FileName) then
    WriteHwpx(FDocument)
  else
    WriteHwp(FDocument);
  Losses.AddStrings(FDocument.Losses);
end;

{ Places }

{ Pixels for a unit of the file }
function THwpView.PixelsPerUnit: Double;
begin
  Result := FScale / HwpPixel;
end;

function THwpView.RoomWidth: Integer;
begin
  Result := ClientWidth;
  if (FVertBar <> nil) and FVertBar.Visible then
    Dec(Result, FVertBar.Width);
  Result := Max(60, Result);
end;

function THwpView.RoomHeight: Integer;
begin
  Result := ClientHeight;
  if (FHorzBar <> nil) and FHorzBar.Visible then
    Dec(Result, FHorzBar.Height);
  Result := Max(40, Result);
end;

function THwpView.PageLeft(Page: Integer): Double;
begin
  Result := (Max(RoomWidth, FContentWidth) - FLayout.Pages[Page].Width * PixelsPerUnit) / 2 -
    FScrollX;
end;

procedure THwpView.PlacePages;
var
  I: Integer;
  Y: Double;
begin
  if FPlacing or (FLayout = nil) or (csDestroying in ComponentState) then Exit;
  if FShown <> FEditor.Version then
  begin
    FLayout.Update;
    FPlaces.Clear;
    FShown := FEditor.Version;
    FTops := nil;
  end;
  if FTops <> nil then Exit;
  SetLength(FTops, FLayout.PageCount);
  Y := PageMargin;
  FContentWidth := 0;
  for I := 0 to FLayout.PageCount - 1 do
  begin
    FTops[I] := Y;
    Y := Y + FLayout.Pages[I].Height * PixelsPerUnit + PageGap;
    FContentWidth := Max(FContentWidth, FLayout.Pages[I].Width * PixelsPerUnit);
  end;
  FContentWidth := FContentWidth + 2 * PageMargin;
  FContentHeight := Y - PageGap + PageMargin;
  FPage := EnsureRange(FPage, 0, FLayout.PageCount - 1);
  ShowBars;
end;

procedure THwpView.ShowBars;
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

procedure THwpView.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then Exit;
  FScrollX := FHorzBar.Position;
  FScrollY := FVertBar.Position;
  Invalidate;
end;

procedure THwpView.SetScrollY(Value: Integer);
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

procedure THwpView.SetScrollX(Value: Integer);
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

procedure THwpView.SetScale(Value: Double);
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

procedure THwpView.SetReadOnly(Value: Boolean);
begin
  FReadOnly := Value;
  Invalidate;
end;

procedure THwpView.Zoom(Factor: Double);
begin
  Scale := FScale * Factor;
end;

procedure THwpView.ZoomToWidth;
begin
  PlacePages;
  Scale := (RoomWidth - 2 * PageMargin) / (FLayout.Pages[CurrentPage].Width / HwpPixel);
end;

function THwpView.PageCount: Integer;
begin
  PlacePages;
  Result := FLayout.PageCount;
end;

function THwpView.PageSize(Page: Integer): TPoint;
begin
  PlacePages;
  Result := Point(Round(FLayout.Pages[Page].Width / HwpPixel), Round(FLayout.Pages[Page].Height /
    HwpPixel));
end;

function THwpView.GetCurrentPage: Integer;
var
  Spot: THwpSpot;
begin
  PlacePages;
  FPlaces.FindLine(FEditor.Caret, FPage, Spot);
  Result := FPage;
end;

{ The header, the footer or the note with the caret }
function THwpView.Story: THwpControl;
begin
  Result := HwpStoryOf(FEditor.Caret.Para);
end;

function THwpView.PageAt(X, Y: Integer; out PageX, PageY: Integer): Integer;
begin
  PlacePages;
  Result := 0;
  while (Result < High(FTops)) and (Y + FScrollY >= FTops[Result + 1] - PageGap / 2) do
    Inc(Result);
  PageX := Round((X - PageLeft(Result)) / PixelsPerUnit);
  PageY := Round((Y + FScrollY - FTops[Result]) / PixelsPerUnit);
end;

function THwpView.PlaceAt(X, Y: Integer): THwpPlace;
var
  Page, PageX, PageY: Integer;
begin
  Page := PageAt(X, Y, PageX, PageY);
  if not FPlaces.PlaceAt(Page, PageX, PageY, Story, Result) then
    Result := FEditor.Caret;
end;

function THwpView.CaretRect(const Place: THwpPlace): TRect;
var
  Box: THwpCaretBox;
  X: Integer;
begin
  PlacePages;
  Result := Rect(0, 0, 0, 0);
  if not FPlaces.CaretBox(Place, FPage, Box) then Exit;
  FPage := Box.Page;
  X := Box.X;
  if (FPainter.Typing.Text <> '') and (Box.Width = 0) then
    Inc(X, FPainter.WidthOf(FPainter.Typing.Text, FDocument.Look(FPainter.Typing.Look)));
  Result := Bounds(Round(PageLeft(Box.Page) + X * PixelsPerUnit), Round(FTops[Box.Page] +
    Box.Y * PixelsPerUnit) - FScrollY, Max(2, Round(Box.Width * PixelsPerUnit)),
    Max(2, Round(Box.Height * PixelsPerUnit)));
end;

procedure THwpView.ShowCaret;
var
  R: TRect;
begin
  R := CaretRect(FEditor.Caret);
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

procedure THwpView.ScrollTo(const Place: THwpPlace);
var
  R: TRect;
begin
  R := CaretRect(Place);
  if R.Bottom > R.Top then
    ScrollY := FScrollY + R.Top - 40;
end;

{ Headers }

function THwpView.InHeader: Boolean;
var
  Control: THwpControl;
begin
  Control := Story;
  Result := (Control is THwpText) and not THwpText(Control).IsNote;
end;

procedure THwpView.EditHeader(IsHeader: Boolean);
var
  Page: THwpPage;
begin
  if FReadOnly then Exit;
  Page := FLayout.Pages[CurrentPage];
  if IsHeader then
    FEditor.OpenHeader(Page.Section, True, Page.Header)
  else
    FEditor.OpenHeader(Page.Section, False, Page.Footer);
  ShowCaret;
end;

procedure THwpView.CloseHeader;
var
  Page: Integer;
  Place: THwpPlace;
begin
  if Story = nil then Exit;
  Page := CurrentPage;
  { The caret stays on the page. }
  if not FPlaces.PlaceAt(Page, FLayout.Pages[Page].BodyX, FLayout.Pages[Page].BodyY, nil,
    Place) then
    Place := HwpPlace(FDocument.Sections[FLayout.Pages[Page].Section].List[0], 0);
  FEditor.Select(Place, Place);
end;

{ Pictures and tables }

function THwpView.FindSelected(out Page: Integer; out Spot: THwpSpot): Boolean;
begin
  PlacePages;
  Page := FPage;
  Result := (FEditor.SelectedObject <> nil) and FPlaces.FindObject(FEditor.SelectedObject, Page,
    Spot) and not Spot.IsTurned;
end;

function THwpView.CanSize(Control: THwpObject): Boolean;
begin
  Result := not FReadOnly and (Control is THwpShape);
end;

function THwpView.HandleAt(X, Y: Integer): Integer;
var
  Page, I: Integer;
  Spot: THwpSpot;
begin
  Result := -1;
  if not CanSize(FEditor.SelectedObject) or not FindSelected(Page, Spot) then Exit;
  for I := 0 to 7 do
    if (Abs(X - PageLeft(Page) - (Spot.X + Spot.Width * HandlePlaces[I, 0]) * PixelsPerUnit) <=
      HandleSize) and (Abs(Y + FScrollY - FTops[Page] - (Spot.Y + Spot.Height *
      HandlePlaces[I, 1]) * PixelsPerUnit) <= HandleSize) then
      Exit(I);
end;

procedure THwpView.FinishDrag;
var
  Action: THwpAction;
begin
  Action := FAction;
  FAction := waNone;
  case Action of
    waColumn: FEditor.MoveColumnEdge(FDragTable, FDragIndex, FDragX - FDragStart);
    waRow: FEditor.MoveRowEdge(FDragTable, FDragIndex, FDragY - FDragStart);
    waSize: FEditor.ResizeObject(FArea.Control, FArea.Width, FArea.Height);
    waMove:
      { Hands shake a little. }
      if (Abs(FArea.X - FDragX) > 200) or (Abs(FArea.Y - FDragY) > 200) then
        FEditor.MoveObject(FArea.Control, FArea.X - FDragX, FArea.Y - FDragY);
  end;
  Invalidate;
end;

{ What happens }

procedure THwpView.DocumentChanged(Sender: TObject);
begin
  FBlinkOn := True;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure THwpView.BlinkTimer(Sender: TObject);
begin
  FBlinkOn := not FBlinkOn;
  Invalidate;
end;

procedure THwpView.DoEnter;
begin
  inherited DoEnter;
  FBlinkOn := True;
  FBlink.Enabled := True;
  Invalidate;
end;

procedure THwpView.DoExit;
begin
  FBlink.Enabled := False;
  FBlinkOn := False;
  Invalidate;
  inherited DoExit;
end;

procedure THwpView.Resize;
begin
  inherited Resize;
  FTops := nil;
  Invalidate;
end;

function THwpView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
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

function THwpView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Key = vkReturn) or (Key = vkTab);
end;

function THwpView.TextInputRect(out R: TRect): Boolean;
begin
  R := CaretRect(FEditor.Caret);
  Result := not FReadOnly;
end;

procedure THwpView.TextInput(const S: string);
begin
  if FReadOnly then Exit;
  FPainter.Typing := Default(THwpTyping);
  FHasWantedX := False;
  FEditor.InsertText(S);
  ShowCaret;
end;

{ Hangul that is still being put together stands at the caret, but is not in the document. }
procedure THwpView.TextComposition(const S: string);
begin
  if FReadOnly then Exit;
  if (S <> '') and FEditor.HasSelection then
    FEditor.DeleteSelection;
  FPainter.Typing.Text := S;
  FPainter.Typing.Para := FEditor.Caret.Para;
  FPainter.Typing.Index := FEditor.Caret.Index;
  FPainter.Typing.Look := FDocument.AddLook(FEditor.CaretLook);
  FBlinkOn := True;
  ShowCaret;
  Invalidate;
end;

procedure THwpView.CopyToClipboard;
begin
  if not FEditor.HasSelection then Exit;
  FreeAndNil(HwpClip);
  HwpClip := FEditor.CopySelection;
  HwpClipText := FEditor.SelectedText;
  { A picture alone has no text. Something must be there to know it again. }
  if HwpClipText = '' then
    HwpClipText := ' ';
  Clipboard.AsText := HwpClipText;
end;

procedure THwpView.CutToClipboard;
begin
  if not FEditor.HasSelection or FReadOnly then Exit;
  CopyToClipboard;
  FEditor.DeleteSelection;
  ShowCaret;
end;

procedure THwpView.PasteFromClipboard;
begin
  if FReadOnly then Exit;
  if (HwpClip <> nil) and (Clipboard.AsText = HwpClipText) then
    FEditor.Paste(HwpClip)
  else
    FEditor.InsertText(Clipboard.AsText);
  ShowCaret;
end;

procedure THwpView.PastePlain;
begin
  if FReadOnly then Exit;
  FEditor.InsertText(Clipboard.AsText);
  ShowCaret;
end;

procedure THwpView.InsertPictureFile(const FileName: string);
var
  Stream: TBytesStream;
  Data: TBytes;
  Picture: TPicture;
  Width, Height, Room: Integer;
  Kind: string;
begin
  if FReadOnly then Exit;
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    if Stream.Size > MaxPictureFile then
      raise EHwpFile.Create('그림 파일이 너무 큽니다');
    Data := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Stream.Free;
  end;
  Kind := GraphicExtension(Data);
  Picture := LoadGraphic(Data);
  if Picture = nil then
    raise EHwpFile.Create('PNG, JPEG, BMP 그림만 넣을 수 있습니다');
  try
    Width := Picture.Width * HwpPixel;
    Height := Picture.Height * HwpPixel;
  finally
    Picture.Free;
  end;
  Room := FLayout.Pages[CurrentPage].BodyHeight - 2000;
  FEditor.InsertPicture(Data, Kind, Width, Height, Room);
  ShowCaret;
end;

procedure THwpView.SetEquation(Equation: THwpEquation; const Script: string);
var
  Formula: THwpFormula;
  Size, Width, Height, Baseline: Integer;
begin
  if FReadOnly or (Trim(Script) = '') then Exit;
  Size := FEditor.CaretLook.Height;
  if Equation <> nil then
    Size := Equation.FontSize;
  Formula := THwpFormula.Create(Script, FMetrics);
  try
    Width := Max(100, Ceil(Formula.Picture.Width * Size / 100));
    Height := Max(100, Ceil((Formula.Picture.Above + Formula.Picture.Below) * Size / 100));
    Baseline := EnsureRange(Round(Formula.Picture.Above * Size / Height), 1, 100);
  finally
    Formula.Free;
  end;
  if Equation <> nil then
    FEditor.ChangeEquation(Equation, Script, Width, Height, Baseline)
  else
    FEditor.InsertEquation(Script, Width, Height, Baseline);
  ShowCaret;
end;

procedure THwpView.MoveCaret(const Place: THwpPlace; Selecting: Boolean);
begin
  if Selecting then
    FEditor.Select(FEditor.Anchor, Place)
  else
    FEditor.Select(Place, Place);
end;

procedure THwpView.MoveLines(Down: Boolean; Count: Integer; Selecting: Boolean);
var
  Box: THwpCaretBox;
  Place: THwpPlace;
  I: Integer;
begin
  PlacePages;
  if not FPlaces.CaretBox(FEditor.Caret, FPage, Box) then Exit;
  FPage := Box.Page;
  if not FHasWantedX then
    FWantedX := Box.X;
  Place := FEditor.Caret;
  for I := 1 to Count do
    if not FPlaces.MoveLine(Place, Down, FWantedX, FPage) then
    begin
      { There is no other line: to the start or the end. }
      if I = 1 then
        if Down then
          Place := FPlaces.LineEnd(Place, FPage)
        else
          Place := FPlaces.LineStart(Place, FPage);
      Break;
    end;
  MoveCaret(Place, Selecting);
  FHasWantedX := True;
end;

procedure THwpView.PressTab(Back: Boolean);
var
  First, Last: THwpPlace;
begin
  if FEditor.GoToCell(not Back) then Exit;
  FEditor.Selection(First, Last);
  if (FEditor.CaretParaLook.Head <> hhNone) and (Back or (First.Index =
    FEditor.StartOf(First.Para))) then
    FEditor.ChangeLevel(1 - 2 * Ord(Back))
  else if not Back then
    FEditor.InsertText(#9);
end;

procedure THwpView.PressEscape(out IsUsed: Boolean);
var
  Place: THwpPlace;
  Range: THwpCellRange;
begin
  IsUsed := True;
  if FAction <> waNone then
  begin
    FAction := waNone;
    Invalidate;
    Exit;
  end;
  if FEditor.SelectedObject <> nil then
  begin
    Place := FEditor.Caret;
    Inc(Place.Index, 8);
    MoveCaret(Place, False);
    Exit;
  end;
  if FEditor.HasSelection then
  begin
    MoveCaret(FEditor.Caret, False);
    Exit;
  end;
  { From the text of a cell to the table around it }
  Range := FEditor.SelectedCells;
  if Range.IsGiven then
    FEditor.SelectObject(Range.Table)
  else if FEditor.Caret.Para.List.Owner is THwpShape then
    FEditor.SelectObject(THwpShape(FEditor.Caret.Para.List.Owner))
  else if Story <> nil then
    CloseHeader
  else
    IsUsed := False;
end;

procedure THwpView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Selecting, Command, ByWord, IsUsed, KeepsX: Boolean;
  Lines: Integer;
  First, Last: THwpPlace;

  procedure ToEnd(Finish: Boolean);
  var
    Section: THwpSection;
    List: THwpList;
  begin
    if Story <> nil then
      List := THwpText(Story).ListAt(0)
    else
    begin
      Section := FDocument.Sections[High(FDocument.Sections) * Ord(Finish)];
      List := Section.List;
    end;
    if Finish then
      MoveCaret(HwpPlace(List[List.Count - 1], MaxInt), Selecting)
    else
      MoveCaret(HwpPlace(List[0], 0), Selecting);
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
        MoveCaret(FEditor.NextWord(FEditor.Caret, Key = vkRight), Selecting)
      else if Command then
      begin
        if Key = vkLeft then
          MoveCaret(FPlaces.LineStart(FEditor.Caret, FPage), Selecting)
        else
          MoveCaret(FPlaces.LineEnd(FEditor.Caret, FPage), Selecting);
      end
      else if not Selecting and FEditor.Selection(First, Last) then
      begin
        if Key = vkLeft then
          MoveCaret(First, False)
        else
          MoveCaret(Last, False);
      end
      else
        MoveCaret(FEditor.NextPlace(FEditor.Caret, Key = vkRight), Selecting);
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
        Lines := Max(1, Trunc(RoomHeight / FScale / 22) - 2);
        MoveLines(Key = vkNext, Lines, Selecting);
        KeepsX := True;
      end;
    vkHome, vkEnd:
      if Command then
        ToEnd(Key = vkEnd)
      else if Key = vkHome then
        MoveCaret(FPlaces.LineStart(FEditor.Caret, FPage), Selecting)
      else
        MoveCaret(FPlaces.LineEnd(FEditor.Caret, FPage), Selecting);
    vkEscape: PressEscape(IsUsed);
  else
    IsUsed := False;
  end;
  if not IsUsed and not FReadOnly then
  begin
    IsUsed := True;
    case Key of
      vkBack: FEditor.DeleteBack(ByWord);
      vkDelete: FEditor.DeleteForward(ByWord);
      vkReturn:
        if Command then
          FEditor.InsertBreak('page')
        else if Selecting then
          FEditor.InsertBreak('line')
        else if FEditor.SelectedObject is THwpEquation then
        begin
          if Assigned(FOnOpenObject) then
            FOnOpenObject(Self, FEditor.SelectedObject);
        end
        else
          FEditor.SplitParagraph;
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
      Ord('A'): FEditor.SelectAll;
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
            FEditor.Redo
          else
            FEditor.Undo;
        Ord('Y'): FEditor.Redo;
        Ord('B'): FEditor.FormatText(hlBold, Ord(not FEditor.CaretLook.Bold));
        Ord('I'): FEditor.FormatText(hlItalic, Ord(not FEditor.CaretLook.Italic));
        Ord('U'): FEditor.FormatText(hlUnderline, Ord(FEditor.CaretLook.Underline = 0));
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

procedure THwpView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
const
  ClickTime = 450;
var
  Place, First, Last: THwpPlace;
  Now: QWord;
  Page, PageX, PageY, Index, I: Integer;
  Spot: THwpSpot;
  IsColumn, IsHead: Boolean;
  Link: string;
  Spots: THwpSpots;
  Shown: THwpPage;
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
    if FEditor.CellsSelected then Exit;
    if FPlaces.ObjectAt(Page, PageX, PageY, Story, Spot) then
    begin
      FPage := Page;
      FEditor.SelectObject(Spot.Control);
      Exit;
    end;
    Place := PlaceAt(X, Y);
    if FEditor.Selection(First, Last) and (Place.Para.List = First.Para.List) and
      (FEditor.Compare(Place, First) >= 0) and (FEditor.Compare(Place, Last) <= 0) then Exit;
    MoveCaret(Place, False);
    Exit;
  end;
  FHandle := HandleAt(X, Y);
  if (FHandle >= 0) and FindSelected(FDragPage, FArea) then
  begin
    FDragX := FArea.Width;
    FDragY := FArea.Height;
    FAction := waSize;
    Exit;
  end;
  if not FReadOnly and FPlaces.EdgeAt(Page, PageX, PageY, Round(3 / PixelsPerUnit), Story, Spot,
    IsColumn, Index) then
  begin
    FDragPage := Page;
    FDragTable := THwpTable(Spot.Control);
    FDragIndex := Index;
    if IsColumn then
    begin
      FAction := waColumn;
      FDragStart := Spot.X + Spot.Width;
      FDragX := FDragStart;
    end
    else
    begin
      FAction := waRow;
      FDragStart := Spot.Y + Spot.Height;
      FDragY := FDragStart;
      { No row is lower than nothing. }
      FArea := Spot;
      Spots := FPlaces.Spots[Page];
      for I := 0 to High(Spots) do
        if (Spots[I].Kind = hsCell) and (Spots[I].Control = FDragTable) and
          (Spots[I].Cell.Row = Index) then
          FArea := Spots[I];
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
  begin
    { The part of the page that was clicked gets the caret. A header needs two clicks. }
    Shown := FLayout.Pages[Page];
    FPage := Page;
    IsHead := (PageY < Shown.BodyY) or (PageY > Shown.BodyY + Shown.BodyHeight);
    if IsHead and not FReadOnly and ((FClicks = 2) or InHeader) and
      (FPlaces.NoteAt(Page, PageX, PageY) = nil) and
      not FPlaces.ObjectAt(Page, PageX, PageY, Story, Spot) then
    begin
      if (FClicks = 2) or (PageY < Shown.BodyY) and (Shown.Header <> nil) or
        (PageY > Shown.BodyY) and (Shown.Footer <> nil) then
        if PageY < Shown.BodyY then
          FEditor.OpenHeader(Shown.Section, True, Shown.Header)
        else
          FEditor.OpenHeader(Shown.Section, False, Shown.Footer);
      PlacePages;
      FClicks := 1;
    end
    else if not InHeader or (FClicks >= 2) and not IsHead then
    begin
      if InHeader then
        FClicks := 1;
      { The caret goes to the note or the text, and then to the place in it. }
      if FPlaces.PlaceAt(Page, PageX, PageY, FPlaces.NoteAt(Page, PageX, PageY), Place) and
        (HwpStoryOf(Place.Para) <> Story) then
        MoveCaret(Place, False);
    end;
  end;
  if FPlaces.ObjectAt(Page, PageX, PageY, Story, Spot) then
  begin
    if (FEditor.SelectedObject = Spot.Control) and (FClicks = 2) then
    begin
      if Assigned(FOnOpenObject) and not FReadOnly then
        FOnOpenObject(Self, Spot.Control);
      Exit;
    end;
    FEditor.SelectObject(Spot.Control);
    if not FReadOnly and not Spot.Control.IsLetter and not Spot.IsTurned then
    begin
      FAction := waMove;
      FArea := Spot;
      FDragPage := Page;
      FDragX := Spot.X;
      FDragY := Spot.Y;
    end;
    Exit;
  end;
  Place := PlaceAt(X, Y);
  if Shift * [ssMeta, ssCtrl] <> [] then
  begin
    Link := FEditor.LinkAt(Place);
    if Link <> '' then
    begin
      if Assigned(FOnLink) then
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
    2: FEditor.SelectWord(Place);
  else
    FEditor.SelectPara(Place);
  end;
end;

procedure THwpView.MouseMove(Shift: TShiftState; X, Y: Integer);
const
  HandleCursors: array[0..7] of TCursor = (crSizeNWSE, crSizeNS, crSizeNESW, crSizeWE,
    crSizeNWSE, crSizeNS, crSizeNESW, crSizeWE);
var
  Factor: Double;
  Page, PageX, PageY, Index: Integer;
  Spot: THwpSpot;
  IsColumn: Boolean;
  Wanted: TCursor;

  { On the page where the mouse was pressed }
  procedure OnDragPage;
  begin
    PageX := Round((X - PageLeft(FDragPage)) / PixelsPerUnit);
    PageY := Round((Y + FScrollY - FTops[FDragPage]) / PixelsPerUnit);
  end;

begin
  inherited MouseMove(Shift, X, Y);
  if (FAction <> waNone) and not (ssLeft in Shift) then
  begin
    FAction := waNone;
    Invalidate;
  end;
  if FAction <> waNone then
    PlacePages;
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
        OnDragPage;
        FDragX := PageX;
        Invalidate;
        Exit;
      end;
    waRow:
      begin
        OnDragPage;
        FDragY := Max(FArea.Y + 282, PageY);
        Invalidate;
        Exit;
      end;
    waMove:
      begin
        FArea.X := FDragX + Round((X - FLastPoint.X) / PixelsPerUnit);
        FArea.Y := FDragY + Round((Y - FLastPoint.Y) / PixelsPerUnit);
        Invalidate;
        Exit;
      end;
    waSize:
      begin
        OnDragPage;
        { From the left or the top it grows as far as it is pulled away. }
        if HandlePlaces[FHandle, 0] = 0 then
          PageX := FDragX - (PageX - FArea.X)
        else
          Dec(PageX, FArea.X);
        if HandlePlaces[FHandle, 1] = 0 then
          PageY := FDragY - (PageY - FArea.Y)
        else
          Dec(PageY, FArea.Y);
        if Odd(FHandle) then
        begin
          if HandlePlaces[FHandle, 0] = 0.5 then
            FArea.Height := Max(400, PageY)
          else
            FArea.Width := Max(400, PageX);
        end
        else
        begin
          Factor := Max(0.05, Max(PageX / Max(1, FDragX), PageY / Max(1, FDragY)));
          FArea.Width := Round(FDragX * Factor);
          FArea.Height := Round(FDragY * Factor);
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
  else if (PageX < 0) or (PageY < 0) or (PageX > FLayout.Pages[Page].Width) or
    (PageY > FLayout.Pages[Page].Height) then
    Wanted := crArrow
  else if not FReadOnly and FPlaces.EdgeAt(Page, PageX, PageY, Round(3 / PixelsPerUnit), Story,
    Spot, IsColumn, Index) then
  begin
    Wanted := crHSplit;
    if not IsColumn then
      Wanted := crVSplit;
  end
  else if FPlaces.ObjectAt(Page, PageX, PageY, Story, Spot) then
    Wanted := crArrow
  else if (Shift * [ssMeta, ssCtrl] <> []) and (FEditor.LinkAt(PlaceAt(X, Y)) <> '') then
    Wanted := crHandPoint;
  Cursor := Wanted;
end;

procedure THwpView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  if Button = mbLeft then
    FinishDrag;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ Drawing }

{ Finds out once what is selected, for all lines that are drawn }
procedure THwpView.PrepareMarks;
begin
  FMarkColor := SelectionColor;
  if not Focused then
    FMarkColor := QuietSelection;
  FMarksCells := Default(THwpCellRange);
  if FEditor.CellsSelected or (FEditor.SelectedObject is THwpTable) then
    FMarksCells := FEditor.SelectedCells;
  FMarksText := (FEditor.SelectedObject = nil) and FEditor.Selection(FMarkFirst, FMarkLast);
  if not FMarksText then Exit;
  FMarkFrom := FMarkFirst.Para.List.IndexOf(FMarkFirst.Para);
  FMarkTill := FMarkFirst.Para.List.IndexOf(FMarkLast.Para);
end;

{ The ground of what is selected in a line }
procedure THwpView.MarkLine(Canvas: TSlideCanvas; Line: THwpLineBox; X, Y: Integer);
var
  Para, Host: THwpPara;
  From, Till, Index, At, Left, Right: Integer;
begin
  if not FMarksText then Exit;
  { It may be in a table that is in what is selected. }
  Para := Line.Para;
  At := -1;
  while (Para.List <> FMarkFirst.Para.List) and (Para.List.Owner <> nil) do
  begin
    Host := Para.List.Owner.Para;
    At := Host.PlaceOf(Para.List.Owner);
    Para := Host;
  end;
  if Para.List <> FMarkFirst.Para.List then Exit;
  Index := Para.List.IndexOf(Para);
  if (Index < FMarkFrom) or (Index > FMarkTill) then Exit;
  From := 0;
  Till := MaxInt;
  if Index = FMarkFrom then
    From := FMarkFirst.Index;
  if Index = FMarkTill then
    Till := FMarkLast.Index;
  if Para <> Line.Para then
  begin
    if (At < From) or (At >= Till) then Exit;
    From := 0;
    Till := MaxInt;
  end;
  if (Till < Line.Start) or (From > Line.Finish) or (Till = Line.Start) and (Till <> MaxInt) and
    (Line.Finish > Line.Start) then Exit;
  Left := Line.Places[EnsureRange(From - Line.Start, 0, High(Line.Places))];
  Right := Line.Places[EnsureRange(Till, Line.Start, Line.Finish) - Line.Start];
  { The end of a paragraph can be selected, too. }
  if Line.IsLast and (Till = MaxInt) and (Index < FMarkTill) then
    Inc(Right, 400);
  if Right > Left then
    DrawGroundColor(Canvas, (X + Left) / HwpPixel, Y / HwpPixel, (Right - Left) / HwpPixel,
      Line.Height / HwpPixel, FMarkColor);
end;

procedure THwpView.MarkCell(Canvas: TSlideCanvas; Cell: THwpCell; X, Y, Width,
  Height: Integer);
var
  I: Integer;
begin
  if not FMarksCells.IsGiven or not FMarksCells.Holds(Cell) then Exit;
  for I := 0 to High(FMarksCells.Table.Cells) do
    if FMarksCells.Table.Cells[I] = Cell then
    begin
      DrawGroundColor(Canvas, X / HwpPixel, Y / HwpPixel, Width / HwpPixel, Height / HwpPixel,
        FMarkColor);
      Exit;
    end;
end;

procedure THwpView.DrawHandles(Canvas: TVectorCanvas);
var
  Page, I: Integer;
  Spot: THwpSpot;
  Left, Top, Wide, Tall: Double;
begin
  if not FindSelected(Page, Spot) then Exit;
  if FAction in [waSize, waMove] then
  begin
    Page := FDragPage;
    Spot := FArea;
    if FAction = waSize then
    begin
      { The other side stays. }
      if HandlePlaces[FHandle, 0] = 0 then
        Inc(Spot.X, FDragX - Spot.Width);
      if HandlePlaces[FHandle, 1] = 0 then
        Inc(Spot.Y, FDragY - Spot.Height);
    end;
  end;
  Left := PageLeft(Page) + Spot.X * PixelsPerUnit;
  Top := FTops[Page] - FScrollY + Spot.Y * PixelsPerUnit;
  Wide := Spot.Width * PixelsPerUnit;
  Tall := Spot.Height * PixelsPerUnit;
  DrawBox(Canvas, Left, Top, Wide, Tall, 0, clNone, UiAccent);
  if not CanSize(FEditor.SelectedObject) then Exit;
  for I := 0 to 7 do
    DrawBox(Canvas, Left + Wide * HandlePlaces[I, 0] - HandleSize / 2, Top + Tall *
      HandlePlaces[I, 1] - HandleSize / 2, HandleSize, HandleSize, 2, UiSurface, UiAccent);
end;

{ Says which header is open }
procedure THwpView.DrawHeadLabels(Canvas: TVectorCanvas; Page: Integer);
const
  Names: array[0..2] of string = ('', ' (짝수 쪽)', ' (홀수 쪽)');
var
  Shown: THwpPage;
  Left, Top, Bottom, Wide: Double;

  procedure Mark(Y: Double; Name: string; Text: THwpText; Shift: Double);
  var
    Path: TVectorPath;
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
    if Text <> nil then
      Name := Name + Names[EnsureRange(Text.Pages, 0, 2)];
    DrawBox(Canvas, Left + 8, Y + Shift, 16 + Length(UTF8Decode(Name)) * 11, 20, 4,
      UiAccentSoft);
    DrawLabel(Canvas, Left + 16, Y + Shift + 10, Name, 11, UiAccentDark);
  end;

begin
  Shown := FLayout.Pages[Page];
  Left := PageLeft(Page);
  Wide := Shown.Width * PixelsPerUnit;
  Top := FTops[Page] - FScrollY + Shown.BodyY * PixelsPerUnit;
  Bottom := Top + Shown.BodyHeight * PixelsPerUnit;
  Mark(Top - 2, '머리말', Shown.Header, 0);
  Mark(Bottom + 2, '꼬리말', Shown.Footer, -20);
end;

procedure THwpView.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
var
  I: Integer;
  Left, Top, Wide, Tall: Double;
  Canvas: TSlideCanvas;
  Paper: TSlidePath;
  Shown: THwpPage;
begin
  PlacePages;
  ACanvas.Scale := 1;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  DrawBox(ACanvas, 0, 0, AWidth, AHeight, 0, UiCanvas);
  PrepareMarks;
  for I := 0 to FLayout.PageCount - 1 do
  begin
    Shown := FLayout.Pages[I];
    Left := PageLeft(I);
    Top := FTops[I] - FScrollY;
    Wide := Shown.Width * PixelsPerUnit;
    Tall := Shown.Height * PixelsPerUnit;
    if (Top > AHeight) or (Top + Tall < 0) then Continue;
    { A shadow around it }
    DrawBox(ACanvas, Left - 1, Top - 1, Wide + 2, Tall + 3, 1, TColor($D2D2D2));
    Canvas := NewSlideCanvas(ATarget, ACanvas);
    try
      Canvas.Save;
      { A picture can go beyond the edge of the paper. }
      Paper.Clear;
      Paper.Rect(Left, Top, Wide, Tall);
      Canvas.Clip(Paper);
      Canvas.Move(Left, Top);
      Canvas.Stretch(FScale, FScale);
      FPainter.DrawPage(Canvas, Shown);
      if InHeader and not (Canvas is TPlainSlideCanvas) then
        { The text of the page steps back, where something can shine through. }
        DrawGroundColor(Canvas, 0, Shown.BodyY / HwpPixel, Shown.Width / HwpPixel,
          Shown.BodyHeight / HwpPixel, $90FFFFFF);
      Canvas.Restore;
    finally
      Canvas.Free;
    end;
    if InHeader then
      DrawHeadLabels(ACanvas, I);
    if (FAction = waColumn) and (FDragPage = I) then
      DrawBox(ACanvas, Left + FDragX * PixelsPerUnit, Max(0, Top), 1, Min(AHeight, Tall), 0,
        UiAccent);
    if (FAction = waRow) and (FDragPage = I) then
      DrawBox(ACanvas, Left, Top + FDragY * PixelsPerUnit, Wide, 1, 0, UiAccent);
  end;
  DrawHandles(ACanvas);
end;

procedure THwpView.DrawPage(ATarget: TCanvas; Page: Integer; X, Y, Size: Double);
var
  Drawing: TVectorCanvas;
  Canvas: TSlideCanvas;
begin
  PlacePages;
  FMarksText := False;
  FMarksCells := Default(THwpCellRange);
  FPainter.ShowsGridlines := False;
  Drawing := TVectorCanvas.Create(ATarget);
  Canvas := nil;
  try
    Canvas := NewSlideCanvas(ATarget, Drawing);
    Canvas.Save;
    Canvas.Move(X, Y);
    Canvas.Stretch(Size, Size);
    FPainter.DrawPage(Canvas, FLayout.Pages[Page]);
    Canvas.Restore;
  finally
    Canvas.Free;
    Drawing.Free;
    FPainter.ShowsGridlines := True;
  end;
end;

procedure THwpView.Paint;
var
  Drawing: TVectorCanvas;
  R: TRect;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing, Canvas, ClientWidth, ClientHeight);
    if Focused and FBlinkOn and not FEditor.HasSelection then
    begin
      R := CaretRect(FEditor.Caret);
      if R.Bottom > R.Top then
        if R.Bottom - R.Top > 3 then
          DrawBox(Drawing, R.Left, R.Top, Max(1, 1.5 * FScale), R.Bottom - R.Top, 0, UiText)
        else
          DrawBox(Drawing, R.Left, R.Top, R.Right - R.Left, Max(1, 1.5 * FScale), 0, UiText);
    end;
  finally
    Drawing.Free;
  end;
end;

finalization
  HwpClip.Free;

end.
