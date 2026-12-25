{ Shows a PDF file as pages, one below the other, and lets the user write on them, change their
  text and pictures and fill in forms. What is done to the file is in Office.Pdf.Notes,
  Office.Pdf.Edit and Office.Pdf.Document. Beside it is the list with small pages. }
unit Office.PdfView;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Types, Vcl.Backend, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.Menus, Vcl.VectorGraphics, Office.Pdf.Objects, Office.Pdf.Raster,
  Office.Pdf.Text, Office.Pdf.Document, Office.Pdf.Notes, Office.Pdf.Edit, Office.Slide.Shapes,
  Office.Slide.Canvas;

type
  TPdfTool = (ptSelect, ptHighlight, ptUnderline, ptSquiggly, ptStrike, ptNote, ptTextBox, ptInk,
    ptBox, ptEllipse, ptLine, ptArrow, ptErase, ptRedact, ptEditText, ptInsertText, ptPicture,
    ptLink, ptCrop, ptCheck, ptCross, ptSign, ptField);

  { A place between letters of a page }
  TPdfCaret = record
    Page, Index: Integer;
  end;

  TPdfPageEvent = procedure(Sender: TObject; Page: Integer; const Rect: TPdfRect) of object;
  TPdfMessageEvent = procedure(Sender: TObject; const Text: string) of object;
  TPdfNoteEvent = procedure(Sender: TObject; const Note: TPdfNote) of object;
  TPdfFieldEvent = procedure(Sender: TObject; const Field: TPdfField; Widget: Integer;
    X, Y: Integer) of object;

  TPdfView = class(TCustomControl)
  private type
    { What is known of a page. It is thrown away when the page changes. }
    TKept = class
      Num, Stamp: Integer;
      Text: TPdfPageText;
      Notes: TPdfNotes;
      HasNotes: Boolean;
      Picture: TSlidePicture;
      Zoom: Double;
      Small: TSlidePicture;
      SmallStamp, PictureStamp: Integer;
      Used: Int64;
      destructor Destroy; override;
    end;
    TAction = (acNone, acSelect, acDraw, acInk, acMove, acSize, acErase, acOpen);
    TEditKind = (ekNone, ekBlock, ekInsert, ekNewBox, ekBox, ekField);
  private
    FAction: TAction;
    FActionPage, FHandle: Integer;
    FStart, FEnd: TPdfPoint;
    FAnchor, FCaret: TPdfCaret;
    FClicks: Integer;
    FColor: TRgba;
    FDocument: TPdfDocument;
    FEdit: TMemo;
    FEditBlock: TPdfTextBlock;
    FEditField: TPdfField;
    FEditKind: TEditKind;
    FEditNum, FEditPage: Integer;
    FEditRect: TPdfRect;
    FEditText: string;
    FFields: TPdfFields;
    FFieldsAt: Integer;
    FFieldKind: TPdfFieldKind;
    FFieldOptions: TStringArray;
    FFindText: string;
    FFindCase, FFindWords: Boolean;
    FHorzBar, FVertBar: TScrollBar;
    FInk: array of TPdfPoints;
    FKept: TObjectList;
    FClock: Int64;
    FLastClick: QWord;
    FLastPoint: TPoint;
    FNotePage, FNoteNum: Integer;
    FPicturePage, FPictureIndex: Integer;
    FPlacing: Boolean;
    FReadOnly: Boolean;
    FRedactions: array of record
      Page: Integer;
      Rect: TPdfRect;
    end;
    FScale: Double;
    FScrollX, FScrollY: Integer;
    FShowsFields: Boolean;
    FSign: array of TPdfPoints;
    FSignAspect: Double;
    FSignPicture: TBytes;
    FStroke: Double;
    FTextLook: TPdfTextLook;
    FThumbs: TCustomControl;
    FTimer: TTimer;
    FTool: TPdfTool;
    FTops: array of Double;
    FContentWidth, FContentHeight: Double;
    FVersion: Integer;
    FOnChange, FOnTool, FOnZoom: TNotifyEvent;
    FOnField: TPdfFieldEvent;
    FOnLink, FOnRefuse: TPdfMessageEvent;
    FOnNote: TPdfNoteEvent;
    FOnRect: TPdfPageEvent;
    procedure Adopt(ADocument: TPdfDocument);
    procedure DocumentChanged(Sender: TObject);
    procedure TimerTick(Sender: TObject);
    procedure ScrollBarChanged(Sender: TObject);
    function NewBar(Kind: TScrollBarKind): TScrollBar;
    procedure PlacePages;
    procedure ShowBars;
    function Kept(Page: Integer): TKept;
    function TextOfPage(Page: Integer): TPdfPageText;
    function NotesOfPage(Page: Integer): TPdfNotes;
    function PictureZoom(Page: Integer): Double;
    function PaintedPage(Page: Integer; Zoom: Double): TSlidePicture;
    function PageLeft(Page: Integer): Double;
    function RoomWidth: Integer;
    function RoomHeight: Integer;
    { From the page to the control }
    function MatrixOf(Page: Integer): TPdfMatrix;
    function RectOnView(Page: Integer; const R: TPdfRect): TRect;
    { The page at a point, or the nearest one, and the point in its space }
    function PageAt(X, Y: Integer; out P: TPdfPoint; IsNear: Boolean = False): Integer;
    function PointOn(Page, X, Y: Integer): TPdfPoint;
    procedure SetScale(Value: Double);
    procedure SetScrollX(Value: Integer);
    procedure SetScrollY(Value: Integer);
    procedure SetTool(Value: TPdfTool);
    procedure SetShowsFields(Value: Boolean);
    procedure SetReadOnly(Value: Boolean);
    function GetCurrentPage: Integer;
    procedure SetCurrentPage(Value: Integer);
    procedure Changed;
    function Refuse: Boolean;
    procedure Deselect;
    procedure SelectNote(Page, Num: Integer);
    function SelectedRect(out Page: Integer; out R: TPdfRect): Boolean;
    function HandleAt(X, Y: Integer): Integer;
    function DragRect: TPdfRect;
    function MarkSelection(Mark: TPdfMark): Boolean;
    function FieldAt(Page: Integer; const P: TPdfPoint; out Field, Widget: Integer): Boolean;
    function LinkAt(Page: Integer; const P: TPdfPoint): TPdfObj;
    procedure FollowLink(Note: TPdfObj);
    procedure ClickField(Field, Widget, X, Y: Integer);
    procedure FinishDraw;
    procedure FinishInk;
    procedure EraseAt(Page: Integer; const P: TPdfPoint);
    procedure PlaceSign(Page: Integer; const P: TPdfPoint);
    procedure StartEdit(Kind: TEditKind; Page: Integer; const Rect: TPdfRect; const Text: string;
      Size: Double; IsMany: Boolean);
    procedure EditExit(Sender: TObject);
    procedure EditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure PlaceEdit;
    function CompareCarets(const A, B: TPdfCaret): Integer;
    procedure DrawQuads(Canvas: TSlideCanvas; Page: Integer; const Quads: TPdfQuads;
      Color: LongWord);
    procedure DrawFrame(Canvas: TSlideCanvas; const R: TRect; Color: LongWord; IsDashed: Boolean);
    procedure DrawOver(Canvas: TSlideCanvas; Page: Integer);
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
    procedure NewDocument;
    { Raises EPdfPassword when the password does not fit, and EPdfFile for what is no PDF }
    procedure LoadFromBytes(const Data: TBytes; const Password: string = '');
    procedure LoadFromFile(const FileName: string; const Password: string = '');
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);
    { Begins a step for undoing when the document may be changed. Tells why when it may not. }
    function BeginStep(const Name: string): Boolean;
    procedure EndStep;
    { Changes that fail are taken back, and the reason is told. }
    procedure DropStep(Problem: Exception);
    procedure Undo;
    procedure Redo;
    function HasSelection: Boolean;
    function HasObject: Boolean;
    function SelectedText: string;
    procedure SelectAll;
    procedure CopyToClipboard;
    { The mark goes on the selected text. Without any, the next text that is drawn over gets it. }
    procedure Mark(Kind: TPdfMark);
    procedure DeleteSelected;
    { Of the selected note }
    function SelectedNote(out Note: TPdfNote): Boolean;
    procedure SetSelectedColor(Color: TRgba);
    function SelectedPicture(out Picture: TPdfPlaced): Boolean;
    { The page with the selected note or picture, or -1 }
    function SelectedPage: Integer;
    { What the tool for signatures puts down: lines within a box from 0 to 1, or a picture }
    procedure SetSign(const Strokes: array of TPdfPoints; Aspect: Double);
    procedure SetSignPicture(const Data: TBytes);
    { The next field is drawn as this kind. }
    procedure PlaceField(Kind: TPdfFieldKind; const Options: array of string);
    { The text that is selected is to be painted over too. }
    procedure RedactSelection;
    procedure ClearRedactions;
    procedure ApplyRedactions;
    function RedactionCount: Integer;
    { Goes to a note and selects it }
    procedure ShowNote(Page, Num: Integer);
    function Fields: TPdfFields;
    { The one that was clicked last, also with the right button }
    function FieldUnder(out Page, Num: Integer): Boolean;
    { The next field for text, or the one before }
    procedure GoToField(Step: Integer);
    procedure CommitEdit;
    procedure CancelEdit;
    function IsEditing: Boolean;
    { Searches on from what is selected, around the ends of the file }
    function FindNext(const Text: string; Backward, MatchCase, WholeWords: Boolean): Boolean;
    { What was found stays marked until this is empty. }
    procedure ShowFinds(const Text: string; MatchCase, WholeWords: Boolean);
    function ReplaceSelected(const NewText: string): Boolean;
    function ReplaceAll(const Text, NewText: string; MatchCase, WholeWords: Boolean): Integer;
    procedure GoTo_(const Place: TPdfPlace);
    procedure Zoom(Factor: Double);
    procedure ZoomToWidth;
    procedure ZoomToPage;
    function PageCount: Integer;
    { Paints what can be seen at once, and not by and by }
    procedure PaintVisible;
    { A small picture of a page, or nil when it is not ready yet }
    function Thumb(Page: Integer): TSlidePicture;
    procedure MakeThumb(Page: Integer);
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
    { For the printer. Width is that of the page there. }
    procedure PrintPage(ATarget: TCanvas; Page: Integer; X, Y, Width, Height: Double);
    { Where a place of the page is on the control }
    function PointAt(Page: Integer; X, Y: Double): TPoint;
    property Document: TPdfDocument read FDocument;
    property CurrentPage: Integer read GetCurrentPage write SetCurrentPage;
    property Color: TRgba read FColor write FColor;
    property StrokeWidth: Double read FStroke write FStroke;
    property TextLook: TPdfTextLook read FTextLook write FTextLook;
    property Tool: TPdfTool read FTool write SetTool;
    { The places of the fields are marked. }
    property ShowsFields: Boolean read FShowsFields write SetShowsFields;
    property EditMemo: TMemo read FEdit;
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
    { The file, what is selected or the page has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { A list or a date was clicked }
    property OnField: TPdfFieldEvent read FOnField write FOnField;
    { An address outside of the file }
    property OnLink: TPdfMessageEvent read FOnLink write FOnLink;
    { A note was clicked twice }
    property OnNote: TPdfNoteEvent read FOnNote write FOnNote;
    { A rectangle for a link or for cropping was drawn, or a place for a note }
    property OnRect: TPdfPageEvent read FOnRect write FOnRect;
    property OnRefuse: TPdfMessageEvent read FOnRefuse write FOnRefuse;
    property OnTool: TNotifyEvent read FOnTool write FOnTool;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

  { Small pages, to choose, to go to and to move }
  TPdfThumbs = class(TCustomControl)
  private
    FAnchor, FDropAt, FScroll: Integer;
    FIsDown, FIsDragging: Boolean;
    FPlacing: Boolean;
    FPress: TPoint;
    FScrollBar: TScrollBar;
    FSelected: array of Boolean;
    FView: TPdfView;
    FOnChange: TNotifyEvent;
    function CellHeight: Integer;
    function PageRect(Page: Integer): TRect;
    function PageAt(X, Y: Integer): Integer;
    procedure ScrollBarChanged(Sender: TObject);
    procedure SetScroll(Value: Integer);
    procedure ShowBar;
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
    procedure ShowView(AView: TPdfView);
    { The page in front changed, or the file did. }
    procedure Renew;
    { The chosen pages, or the one in front }
    function Selected: TIntegers;
    procedure Select(Page: Integer);
    procedure SelectAll;
    { The first page that can be seen and has no picture yet, or -1 }
    function Missing: Integer;
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
    property View: TPdfView read FView;
    property ScrollY: Integer read FScroll write SetScroll;
  published
    property Align;
    property PopupMenu;
    property Visible;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Forms, Vcl.Clipbrd, Office.Ui, Office.Pdf.Convert, Office.Pdf.Paint,
  Office.Slide.Picture, Office.Slide.Text, Office.Slide.Theme, Office.FieldUndo;

const
  PageGap = 14;
  PageMargin = 20;
  HandleSize = 8;
  SelectionInk = $553B82F6;
  FoundInk = $66FFD400;
  ThumbWidth = 116;
  { No more points than this in the picture of a page }
  MaxPoints = 2.4E7;
  { So many pages keep their pictures. }
  KeptPictures = 10;
  KeptTexts = 60;
  {$ifdef DARWIN}
  { The screens of Macs have four points for one. }
  Density = 2;
  {$else}
  Density = 1;
  {$endif}

{ TPdfView.TKept }

destructor TPdfView.TKept.Destroy;
begin
  Text.Free;
  Picture.Free;
  Small.Free;
  inherited;
end;

{ TPdfView }

constructor TPdfView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FColor := RgbaBytes($FF, $DE, $59, 255);
  FStroke := 2;
  FTextLook := Office.Pdf.Notes.TextLook('Helvetica', 12, RgbaBytes(0, 0, 0, 255));
  FKept := TObjectList.Create(True);
  FNotePage := -1;
  FPicturePage := -1;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  Cursor := crIBeam;
  FHorzBar := NewBar(sbHorizontal);
  FVertBar := NewBar(sbVertical);
  FEdit := TMemo.Create(Self);
  FEdit.Visible := False;
  FEdit.OnExit := EditExit;
  FEdit.OnKeyDown := EditKeyDown;
  InsertInternal(FEdit);
  FTimer := TTimer.Create(Self);
  FTimer.Interval := 10;
  FTimer.Enabled := False;
  FTimer.OnTimer := TimerTick;
  SetBounds(0, 0, 640, 480);
  NewDocument;
end;

destructor TPdfView.Destroy;
begin
  { The list of pages stays, for the next file. }
  if FThumbs <> nil then
    TPdfThumbs(FThumbs).FView := nil;
  if FDocument <> nil then
    FDocument.OnChange := nil;
  inherited Destroy;
  FKept.Free;
  FDocument.Free;
end;

function TPdfView.NewBar(Kind: TScrollBarKind): TScrollBar;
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
procedure TPdfView.Adopt(ADocument: TPdfDocument);
begin
  CancelEdit;
  if FDocument <> nil then
    FDocument.OnChange := nil;
  FKept.Clear;
  FDocument.Free;
  FDocument := ADocument;
  FAction := acNone;
  FAnchor := Default(TPdfCaret);
  FCaret := FAnchor;
  FNotePage := -1;
  FPicturePage := -1;
  FRedactions := nil;
  FFieldsAt := -1;
  FTops := nil;
  FScrollX := 0;
  FScrollY := 0;
  FFindText := '';
  Inc(FVersion);
  FDocument.OnChange := DocumentChanged;
  Tool := ptSelect;
  Changed;
end;

procedure TPdfView.NewDocument;
begin
  Adopt(TPdfDocument.CreateNew);
end;

procedure TPdfView.LoadFromBytes(const Data: TBytes; const Password: string);
begin
  Adopt(TPdfDocument.Create(Data, Password));
end;

procedure TPdfView.LoadFromFile(const FileName, Password: string);
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    LoadFromBytes(Copy(Stream.Bytes, 0, Stream.Size), Password);
  finally
    Stream.Free;
  end;
end;

procedure TPdfView.SaveToFile(const FileName: string);
var
  Stream: TFileStream;
  Data: TBytes;
  Fresh: string;
begin
  CommitEdit;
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
  FDocument.Saved;
end;

{ Pages }

function TPdfView.Kept(Page: Integer): TKept;
var
  I, Num, Stamp: Integer;
begin
  Num := FDocument.PageNumber(Page);
  Stamp := FDocument.PageStamp(Page);
  Result := nil;
  for I := FKept.Count - 1 downto 0 do
    if TKept(FKept[I]).Num = Num then
      Result := TKept(FKept[I]);
  if Result = nil then
  begin
    Result := TKept.Create;
    Result.Num := Num;
    Result.Stamp := Stamp;
    FKept.Add(Result);
  end;
  if Result.Stamp <> Stamp then
  begin
    { The old picture stays until there is a new one. }
    FreeAndNil(Result.Text);
    Result.Notes := nil;
    Result.HasNotes := False;
    Result.Stamp := Stamp;
  end;
  Inc(FClock);
  Result.Used := FClock;
end;

function TPdfView.TextOfPage(Page: Integer): TPdfPageText;
var
  Info, Other: TKept;
  I, Count: Integer;
begin
  Info := Kept(Page);
  if Info.Text = nil then
  begin
    Count := 0;
    Other := nil;
    for I := 0 to FKept.Count - 1 do
      if TKept(FKept[I]).Text <> nil then
      begin
        Inc(Count);
        if (Other = nil) or (TKept(FKept[I]).Used < Other.Used) then
          Other := TKept(FKept[I]);
      end;
    if (Count >= KeptTexts) and (Other <> nil) then
      FreeAndNil(Other.Text);
    Info.Text := TPdfPageText.Create(FDocument.Store, FDocument[Page]);
  end;
  Result := Info.Text;
end;

function TPdfView.NotesOfPage(Page: Integer): TPdfNotes;
var
  Info: TKept;
begin
  Info := Kept(Page);
  if not Info.HasNotes then
  begin
    Info.Notes := ReadNotes(FDocument, Page);
    Info.HasNotes := True;
  end;
  Result := Info.Notes;
end;

function TPdfView.PictureZoom(Page: Integer): Double;
var
  W, H: Double;
begin
  Result := FScale * 96 / 72 * Density;
  FDocument.PageSize(Page, W, H);
  if W * H * Result * Result > MaxPoints then
    Result := Sqrt(MaxPoints / (W * H));
end;

function TPdfView.PaintedPage(Page: Integer; Zoom: Double): TSlidePicture;
var
  Surface: TPdfSurface;
  M: TPdfMatrix;
  W, H: Double;
  {$ifdef DARWIN}
  Data: TBytes;
  {$endif}
begin
  M := PageMatrix(FDocument[Page], Zoom, W, H);
  Surface := TPdfSurface.Create(Max(1, Round(W)), Max(1, Round(H)));
  try
    Surface.Clear($FFFFFFFF);
    try
      PaintPage(FDocument.Store, FDocument[Page], Surface, M);
    except
      { What came before the broken part is shown. }
      on EPdfFile do;
    end;
    {$ifdef DARWIN}
    SetLength(Data, Surface.Width * Surface.Height * 4);
    Move(Surface.Pixels[0], Data[0], Length(Data));
    Result := TSlidePicture.CreatePlain(Data, Surface.Width, Surface.Height);
    {$else}
    Result := TSlidePicture.Create(PngOf(Surface.Pixels, Surface.Width, Surface.Height, False));
    {$endif}
  finally
    Surface.Free;
  end;
end;

function TPdfView.PageCount: Integer;
begin
  Result := FDocument.PageCount;
end;

function TPdfView.RoomWidth: Integer;
begin
  Result := ClientWidth;
  if (FVertBar <> nil) and FVertBar.Visible then
    Dec(Result, FVertBar.Width);
  Result := Max(60, Result);
end;

function TPdfView.RoomHeight: Integer;
begin
  Result := ClientHeight;
  if (FHorzBar <> nil) and FHorzBar.Visible then
    Dec(Result, FHorzBar.Height);
  Result := Max(40, Result);
end;

function TPdfView.PageLeft(Page: Integer): Double;
var
  W, H: Double;
begin
  FDocument.PageSize(Page, W, H);
  Result := Round((Max(RoomWidth, FContentWidth) - W * FScale * 96 / 72) / 2) - FScrollX;
end;

procedure TPdfView.PlacePages;
var
  I: Integer;
  Y, W, H: Double;
begin
  if FPlacing or (FDocument = nil) or (csDestroying in ComponentState) or
    (Length(FTops) = PageCount) then Exit;
  SetLength(FTops, PageCount);
  Y := PageMargin;
  FContentWidth := 0;
  for I := 0 to PageCount - 1 do
  begin
    FTops[I] := Y;
    FDocument.PageSize(I, W, H);
    Y := Round(Y + H * FScale * 96 / 72 + PageGap);
    FContentWidth := Max(FContentWidth, W * FScale * 96 / 72);
  end;
  FContentWidth := FContentWidth + 2 * PageMargin;
  FContentHeight := Y - PageGap + PageMargin;
  ShowBars;
end;

procedure TPdfView.ShowBars;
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

procedure TPdfView.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then Exit;
  FScrollX := FHorzBar.Position;
  FScrollY := FVertBar.Position;
  PlaceEdit;
  Changed;
end;

procedure TPdfView.SetScrollY(Value: Integer);
begin
  PlacePages;
  Value := EnsureRange(Value, 0, Max(0, Ceil(FContentHeight) - RoomHeight));
  if Value = FScrollY then Exit;
  FScrollY := Value;
  FPlacing := True;
  FVertBar.Position := Value;
  FPlacing := False;
  PlaceEdit;
  Changed;
end;

procedure TPdfView.SetScrollX(Value: Integer);
begin
  PlacePages;
  Value := EnsureRange(Value, 0, Max(0, Ceil(FContentWidth) - RoomWidth));
  if Value = FScrollX then Exit;
  FScrollX := Value;
  FPlacing := True;
  FHorzBar.Position := Value;
  FPlacing := False;
  PlaceEdit;
  Invalidate;
end;

procedure TPdfView.SetScale(Value: Double);
var
  Page: Integer;
  Part: Double;
begin
  Value := EnsureRange(Value, 0.1, 6);
  if Abs(Value - FScale) < 0.0005 then Exit;
  PlacePages;
  { What is in the middle stays there. }
  Page := CurrentPage;
  Part := (FScrollY + RoomHeight / 2 - FTops[Page]) / FScale;
  FScale := Value;
  FTops := nil;
  PlacePages;
  ScrollY := Round(FTops[Page] + Part * FScale - RoomHeight / 2);
  ScrollX := Round((FContentWidth - RoomWidth) / 2);
  PlaceEdit;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TPdfView.Zoom(Factor: Double);
begin
  Scale := FScale * Factor;
end;

procedure TPdfView.ZoomToWidth;
var
  W, H: Double;
begin
  FDocument.PageSize(CurrentPage, W, H);
  Scale := (RoomWidth - 2 * PageMargin) / (W * 96 / 72);
end;

procedure TPdfView.ZoomToPage;
var
  W, H: Double;
  Page: Integer;
begin
  Page := CurrentPage;
  FDocument.PageSize(Page, W, H);
  Scale := Min((RoomWidth - 2 * PageMargin) / (W * 96 / 72), (RoomHeight - 2 * PageGap) /
    (H * 96 / 72));
  CurrentPage := Page;
end;

function TPdfView.GetCurrentPage: Integer;
var
  Low, High_, Mid: Integer;
  Y: Double;
begin
  PlacePages;
  { The last one that begins above the upper third }
  Y := FScrollY + RoomHeight / 3;
  Low := 0;
  High_ := High(FTops);
  while Low < High_ do
  begin
    Mid := (Low + High_ + 1) div 2;
    if FTops[Mid] <= Y then
      Low := Mid
    else
      High_ := Mid - 1;
  end;
  { At the end of the file, the last one }
  if (Length(FTops) > 1) and (FScrollY > 0) and (FScrollY >= Ceil(FContentHeight) - RoomHeight)
    then
    Low := High(FTops);
  Result := Low;
end;

procedure TPdfView.SetCurrentPage(Value: Integer);
begin
  PlacePages;
  Value := EnsureRange(Value, 0, PageCount - 1);
  ScrollY := Round(FTops[Value]) - PageGap div 2;
end;

procedure TPdfView.GoTo_(const Place: TPdfPlace);
var
  P: TPoint;
begin
  if Place.Page < 0 then Exit;
  CurrentPage := Place.Page;
  if not Place.HasTop then Exit;
  P := PointAt(Place.Page, Place.X, Place.Y);
  ScrollY := FScrollY + P.Y - PageGap;
end;

function TPdfView.MatrixOf(Page: Integer): TPdfMatrix;
var
  W, H: Double;
begin
  PlacePages;
  Result := PageMatrix(FDocument[Page], FScale * 96 / 72, W, H);
  Result.E := Result.E + PageLeft(Page);
  Result.F := Result.F + FTops[Page] - FScrollY;
end;

function TPdfView.PointAt(Page: Integer; X, Y: Double): TPoint;
var
  A, B: Double;
begin
  MatrixOf(Page).Apply(X, Y, A, B);
  Result := Point(Round(A), Round(B));
end;

function TPdfView.RectOnView(Page: Integer; const R: TPdfRect): TRect;
var
  M: TPdfMatrix;
  X1, Y1, X2, Y2: Double;
begin
  M := MatrixOf(Page);
  M.Apply(R.X1, R.Y1, X1, Y1);
  M.Apply(R.X2, R.Y2, X2, Y2);
  Result := Rect(Round(Min(X1, X2)), Round(Min(Y1, Y2)), Round(Max(X1, X2)), Round(Max(Y1, Y2)));
end;

function TPdfView.PointOn(Page, X, Y: Integer): TPdfPoint;
begin
  MatrixOf(Page).Inverse.Apply(X, Y, Result.X, Result.Y);
end;

function TPdfView.PageAt(X, Y: Integer; out P: TPdfPoint; IsNear: Boolean): Integer;
var
  I: Integer;
  W, H, Top: Double;
begin
  PlacePages;
  Result := -1;
  for I := 0 to PageCount - 1 do
  begin
    FDocument.PageSize(I, W, H);
    Top := FTops[I] - FScrollY;
    if (Y >= Top) and (Y <= Top + H * FScale * 96 / 72) then
    begin
      if IsNear or (X >= PageLeft(I)) and (X <= PageLeft(I) + W * FScale * 96 / 72) then
        Result := I;
      Break;
    end;
    if IsNear and (Y < Top) then
    begin
      Result := Max(0, I);
      Break;
    end;
  end;
  if (Result < 0) and IsNear then
    Result := PageCount - 1;
  if Result >= 0 then
    P := PointOn(Result, X, Y);
end;

{ The pictures of the pages come one by one, so that scrolling never waits for them. }
procedure TPdfView.TimerTick(Sender: TObject);
var
  I, Page, Count: Integer;
  Info, Other: TKept;

  function IsMissing(Index: Integer): Boolean;
  var
    It: TKept;
  begin
    Result := (Index >= 0) and (Index < PageCount);
    if not Result then Exit;
    It := Kept(Index);
    Result := (It.Picture = nil) or (It.PictureStamp <> It.Stamp) or (Abs(It.Zoom -
      PictureZoom(Index)) > 0.001);
  end;

  function IsShown(Index: Integer): Boolean;
  var
    W, H: Double;
  begin
    FDocument.PageSize(Index, W, H);
    Result := (FTops[Index] < FScrollY + ClientHeight) and (FTops[Index] + H * FScale * 96 / 72 >
      FScrollY);
  end;

begin
  PlacePages;
  Page := -1;
  Count := CurrentPage;
  if IsMissing(Count) then
    Page := Count;
  for I := Max(0, Count - 12) to Min(PageCount - 1, Count + 40) do
    if (Page < 0) and IsShown(I) and IsMissing(I) then
      Page := I;
  if Page < 0 then
  begin
    { The list goes before pages that nobody sees yet. }
    if (FThumbs <> nil) and FThumbs.Visible and (TPdfThumbs(FThumbs).Missing >= 0) then
    begin
      MakeThumb(TPdfThumbs(FThumbs).Missing);
      FThumbs.Invalidate;
      Exit;
    end;
    I := Count + 1;
    while (I < PageCount) and IsShown(I) do
      Inc(I);
    if IsMissing(I) then
      Page := I;
  end;
  if Page < 0 then
  begin
    FTimer.Enabled := False;
    Exit;
  end;
  Info := Kept(Page);
  Info.Picture.Free;
  Info.Picture := nil;
  Info.Zoom := PictureZoom(Page);
  Info.PictureStamp := Info.Stamp;
  Info.Picture := PaintedPage(Page, Info.Zoom);
  { Those that were not used for the longest time go. }
  Count := 0;
  Other := nil;
  for I := 0 to FKept.Count - 1 do
    if TKept(FKept[I]).Picture <> nil then
    begin
      Inc(Count);
      if (Other = nil) or (TKept(FKept[I]).Used < Other.Used) then
        Other := TKept(FKept[I]);
    end;
  if (Count > KeptPictures) and (Other <> Info) then
    FreeAndNil(Other.Picture);
  Invalidate;
end;

procedure TPdfView.PaintVisible;
var
  I: Integer;
begin
  for I := 1 to 200 do
  begin
    FTimer.Enabled := True;
    TimerTick(Self);
    if not FTimer.Enabled then Break;
  end;
end;

procedure TPdfView.MakeThumb(Page: Integer);
var
  Info: TKept;
  W, H: Double;
begin
  Info := Kept(Page);
  FDocument.PageSize(Page, W, H);
  FreeAndNil(Info.Small);
  Info.SmallStamp := Info.Stamp;
  Info.Small := PaintedPage(Page, Min(ThumbWidth / W, 150 / H) * Density);
end;

function TPdfView.Thumb(Page: Integer): TSlidePicture;
var
  Info: TKept;
begin
  Info := Kept(Page);
  Result := Info.Small;
  if (Result = nil) or (Info.SmallStamp <> Info.Stamp) then
    FTimer.Enabled := True;
end;

{ Changes }

procedure TPdfView.Changed;
begin
  Invalidate;
  if FTimer <> nil then
    FTimer.Enabled := True;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TPdfView.DocumentChanged(Sender: TObject);
begin
  Inc(FVersion);
  FTops := nil;
  PlacePages;
  { What was selected may be gone. }
  if FAnchor.Page >= PageCount then
    FAnchor := Default(TPdfCaret);
  if FCaret.Page >= PageCount then
    FCaret := FAnchor;
  if FNotePage >= PageCount then
    FNotePage := -1;
  if FPicturePage >= PageCount then
    FPicturePage := -1;
  if FThumbs <> nil then
    TPdfThumbs(FThumbs).Renew;
  Changed;
end;

function TPdfView.Refuse: Boolean;
begin
  Result := FReadOnly or not FDocument.MayChange;
  if Result and Assigned(FOnRefuse) then
    if FReadOnly then
      FOnRefuse(Self, '읽기만 할 수 있게 연 문서입니다.')
    else
      FOnRefuse(Self, '이 문서는 고치지 못하게 보호되어 있습니다.');
end;

function TPdfView.BeginStep(const Name: string): Boolean;
begin
  Result := not Refuse;
  if Result then
    FDocument.BeginStep(Name);
end;

procedure TPdfView.EndStep;
begin
  FDocument.EndStep;
end;

procedure TPdfView.DropStep(Problem: Exception);
begin
  FDocument.DropStep;
  Inc(FVersion);
  if Assigned(FOnRefuse) then
    FOnRefuse(Self, Problem.Message);
end;

procedure TPdfView.Undo;
begin
  CancelEdit;
  Deselect;
  if FDocument.CanUndo then
    FDocument.Undo;
end;

procedure TPdfView.Redo;
begin
  CancelEdit;
  Deselect;
  if FDocument.CanRedo then
    FDocument.Redo;
end;

procedure TPdfView.SetReadOnly(Value: Boolean);
begin
  FReadOnly := Value;
  Invalidate;
end;

procedure TPdfView.SetShowsFields(Value: Boolean);
begin
  FShowsFields := Value;
  Invalidate;
end;

procedure TPdfView.SetTool(Value: TPdfTool);
begin
  CommitEdit;
  if (Value <> ptSelect) and Refuse then Exit;
  FTool := Value;
  FAction := acNone;
  if Value <> ptSelect then
  begin
    FNotePage := -1;
    FPicturePage := -1;
  end;
  if Value in [ptSelect..ptStrike, ptEditText, ptInsertText] then
    Cursor := crIBeam
  else if Value in [ptErase, ptPicture] then
    Cursor := crHandPoint
  else
    Cursor := crCross;
  Invalidate;
  if Assigned(FOnTool) then
    FOnTool(Self);
end;

{ Selection }

function TPdfView.CompareCarets(const A, B: TPdfCaret): Integer;
begin
  Result := A.Page - B.Page;
  if Result = 0 then
    Result := A.Index - B.Index;
end;

function TPdfView.HasSelection: Boolean;
begin
  Result := CompareCarets(FAnchor, FCaret) <> 0;
end;

function TPdfView.HasObject: Boolean;
begin
  Result := (FNotePage >= 0) or (FPicturePage >= 0);
end;

procedure TPdfView.Deselect;
begin
  FAnchor := FCaret;
  FNotePage := -1;
  FPicturePage := -1;
  Invalidate;
end;

function TPdfView.SelectedText: string;
var
  First, Last: TPdfCaret;
  I, From, Till: Integer;
begin
  Result := '';
  if not HasSelection then Exit;
  First := FAnchor;
  Last := FCaret;
  if CompareCarets(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
  for I := First.Page to Last.Page do
  begin
    From := 0;
    Till := High(TextOfPage(I).Letters);
    if I = First.Page then
      From := First.Index;
    if I = Last.Page then
      Till := Min(Till, Last.Index - 1);
    if Result <> '' then
      Result := Result + #10;
    if Till >= From then
      Result := Result + TextOfPage(I).TextOf(From, Till);
  end;
end;

procedure TPdfView.SelectAll;
begin
  FNotePage := -1;
  FPicturePage := -1;
  FAnchor := Default(TPdfCaret);
  FCaret.Page := PageCount - 1;
  FCaret.Index := Length(TextOfPage(FCaret.Page).Letters);
  Changed;
end;

procedure TPdfView.CopyToClipboard;
var
  Note: TPdfNote;
begin
  if HasSelection then
    Clipboard.AsText := SelectedText
  else if SelectedNote(Note) and (Note.Text <> '') then
    Clipboard.AsText := Note.Text;
end;

procedure TPdfView.SelectNote(Page, Num: Integer);
begin
  FAnchor := FCaret;
  FPicturePage := -1;
  FNotePage := Page;
  FNoteNum := Num;
  Changed;
end;

function TPdfView.SelectedNote(out Note: TPdfNote): Boolean;
var
  Notes: TPdfNotes;
  I: Integer;
begin
  Result := False;
  if FNotePage < 0 then Exit;
  Notes := NotesOfPage(FNotePage);
  for I := 0 to High(Notes) do
    if Notes[I].Num = FNoteNum then
    begin
      Note := Notes[I];
      Exit(True);
    end;
  FNotePage := -1;
end;

function TPdfView.SelectedPicture(out Picture: TPdfPlaced): Boolean;
begin
  Result := (FPicturePage >= 0) and (FPictureIndex <= High(TextOfPage(FPicturePage).Pictures));
  if Result then
    Picture := TextOfPage(FPicturePage).Pictures[FPictureIndex];
end;

function TPdfView.SelectedRect(out Page: Integer; out R: TPdfRect): Boolean;
var
  Note: TPdfNote;
  Picture: TPdfPlaced;
begin
  Result := SelectedNote(Note);
  if Result then
  begin
    Page := FNotePage;
    R := Note.Rect;
    Exit;
  end;
  Result := SelectedPicture(Picture);
  if not Result then Exit;
  Page := FPicturePage;
  R := PdfRect(Picture.Left, Picture.Bottom, Picture.Right, Picture.Top);
end;

{ The corner of what is selected, from the upper left one clockwise, or -1 }
function TPdfView.HandleAt(X, Y: Integer): Integer;
var
  Page, I: Integer;
  R: TPdfRect;
  Box: TRect;
  Note: TPdfNote;
  P: TPoint;
begin
  Result := -1;
  if FReadOnly or not SelectedRect(Page, R) then Exit;
  { Marks belong to their text, and notes have one size. }
  if SelectedNote(Note) and ((Note.Kind = 'Highlight') or (Note.Kind = 'Underline') or
    (Note.Kind = 'StrikeOut') or (Note.Kind = 'Squiggly') or (Note.Kind = 'Text')) then Exit;
  Box := RectOnView(Page, R);
  for I := 0 to 3 do
  begin
    case I of
      0: P := Box.TopLeft;
      1: P := Point(Box.Right, Box.Top);
      2: P := Box.BottomRight;
    else
      P := Point(Box.Left, Box.Bottom);
    end;
    if (Abs(X - P.X) <= HandleSize) and (Abs(Y - P.Y) <= HandleSize) then Exit(I);
  end;
end;

{ The rectangle that is drawn, or where the selected thing is pulled to }
function TPdfView.DragRect: TPdfRect;
var
  Page: Integer;
  R: TPdfRect;
  Box: TRect;
  A, B, P, Q: TPoint;
  Ratio: Double;
begin
  Result := PdfRect(Min(FStart.X, FEnd.X), Min(FStart.Y, FEnd.Y), Max(FStart.X, FEnd.X),
    Max(FStart.Y, FEnd.Y));
  if not (FAction in [acMove, acSize]) or not SelectedRect(Page, R) then Exit;
  if FAction = acMove then
    Exit(PdfRect(R.X1 + FEnd.X - FStart.X, R.Y1 + FEnd.Y - FStart.Y, R.X2 + FEnd.X - FStart.X,
      R.Y2 + FEnd.Y - FStart.Y));
  { As it is seen, since the page may be turned }
  Box := RectOnView(Page, R);
  P := PointAt(Page, FStart.X, FStart.Y);
  Q := PointAt(Page, FEnd.X, FEnd.Y);
  A := Box.TopLeft;
  B := Box.BottomRight;
  if FHandle in [0, 3] then
    A.X := Min(B.X - 6, A.X + Q.X - P.X)
  else
    B.X := Max(A.X + 6, B.X + Q.X - P.X);
  if FHandle in [0, 1] then
    A.Y := Min(B.Y - 6, A.Y + Q.Y - P.Y)
  else
    B.Y := Max(A.Y + 6, B.Y + Q.Y - P.Y);
  if (FPicturePage >= 0) and (Box.Height > 0) and (Box.Width > 0) then
  begin
    { Pictures keep their look. }
    Ratio := Max((B.X - A.X) / Box.Width, (B.Y - A.Y) / Box.Height);
    if FHandle in [0, 3] then
      A.X := B.X - Round(Box.Width * Ratio)
    else
      B.X := A.X + Round(Box.Width * Ratio);
    if FHandle in [0, 1] then
      A.Y := B.Y - Round(Box.Height * Ratio)
    else
      B.Y := A.Y + Round(Box.Height * Ratio);
  end;
  Result := PdfRect(PointOn(Page, A.X, A.Y).X, PointOn(Page, A.X, A.Y).Y, PointOn(Page, B.X,
    B.Y).X, PointOn(Page, B.X, B.Y).Y);
  Result := PdfRect(Min(Result.X1, Result.X2), Min(Result.Y1, Result.Y2), Max(Result.X1,
    Result.X2), Max(Result.Y1, Result.Y2));
end;

{ Writing on the pages }

function TPdfView.MarkSelection(Mark: TPdfMark): Boolean;
const
  Names: array[TPdfMark] of string = ('형광펜', '밑줄', '취소선', '물결 밑줄');
var
  First, Last: TPdfCaret;
  I, From, Till: Integer;
  Quads: TPdfQuads;
begin
  Result := HasSelection;
  if not Result or not BeginStep(Names[Mark]) then Exit;
  First := FAnchor;
  Last := FCaret;
  if CompareCarets(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
  try
    for I := First.Page to Last.Page do
    begin
      From := 0;
      Till := High(TextOfPage(I).Letters);
      if I = First.Page then
        From := First.Index;
      if I = Last.Page then
        Till := Min(Till, Last.Index - 1);
      if Till < From then Continue;
      Quads := TextOfPage(I).Quads(From, Till);
      if Quads <> nil then
        AddMark(FDocument, I, Mark, Quads, FColor);
    end;
    EndStep;
  except
    on E: Exception do DropStep(E);
  end;
  FAnchor := FCaret;
  Invalidate;
end;

procedure TPdfView.Mark(Kind: TPdfMark);
const
  Tools: array[TPdfMark] of TPdfTool = (ptHighlight, ptUnderline, ptStrike, ptSquiggly);
begin
  if MarkSelection(Kind) then Exit;
  if FTool = Tools[Kind] then
    Tool := ptSelect
  else
    Tool := Tools[Kind];
end;

procedure TPdfView.DeleteSelected;
var
  Note: TPdfNote;
  Picture: TPdfPlaced;
begin
  if SelectedNote(Note) then
  begin
    if not BeginStep('주석 지우기') then Exit;
    try
      DeleteNote(FDocument, FNotePage, Note.Num);
      EndStep;
    except
      on E: Exception do DropStep(E);
    end;
  end
  else if SelectedPicture(Picture) then
  begin
    if not BeginStep('그림 지우기') then Exit;
    try
      DeletePicture(FDocument, FPicturePage, Picture);
      EndStep;
    except
      on E: Exception do DropStep(E);
    end;
  end;
  Deselect;
  Changed;
end;

procedure TPdfView.SetSelectedColor(Color: TRgba);
var
  Note: TPdfNote;
begin
  FColor := Color;
  if not SelectedNote(Note) or not BeginStep('색상') then Exit;
  try
    SetNoteColor(FDocument, FNotePage, Note.Num, Color);
    EndStep;
  except
    on E: Exception do DropStep(E);
  end;
end;

procedure TPdfView.SetSign(const Strokes: array of TPdfPoints; Aspect: Double);
var
  I: Integer;
begin
  SetLength(FSign, Length(Strokes));
  for I := 0 to High(Strokes) do
    FSign[I] := Copy(Strokes[I]);
  FSignAspect := Aspect;
  FSignPicture := nil;
  Tool := ptSign;
end;

procedure TPdfView.SetSignPicture(const Data: TBytes);
begin
  FSignPicture := Data;
  Tool := ptSign;
end;

procedure TPdfView.PlaceSign(Page: Integer; const P: TPdfPoint);
var
  Width, W, H: Double;
  PW, PH, Num: Integer;
  R: TPdfRect;
begin
  if not BeginStep('서명') then Exit;
  try
    FDocument.PageSize(Page, W, H);
    Width := W / 4;
    if FSignPicture <> nil then
    begin
      Num := AddPictureObject(FDocument.Pdf, FSignPicture, PW, PH);
      H := Width * PH / Max(1, PW);
      R := PdfRect(P.X - Width / 2, P.Y - H / 2, P.X + Width / 2, P.Y + H / 2);
      Num := AddPictureNote(FDocument, Page, R, Num);
    end
    else
    begin
      H := Width / Max(0.2, FSignAspect);
      R := PdfRect(P.X - Width / 2, P.Y - H / 2, P.X + Width / 2, P.Y + H / 2);
      Num := AddDrawnStamp(FDocument, Page, R, FSign, RgbaBytes(0, 0, 0, 255));
    end;
    EndStep;
    Tool := ptSelect;
    SelectNote(Page, Num);
  except
    on E: Exception do DropStep(E);
  end;
end;

procedure TPdfView.PlaceField(Kind: TPdfFieldKind; const Options: array of string);
var
  I: Integer;
begin
  FFieldKind := Kind;
  SetLength(FFieldOptions, Length(Options));
  for I := 0 to High(Options) do
    FFieldOptions[I] := Options[I];
  Tool := ptField;
  if FTool = ptField then
    ShowsFields := True;
end;

{ A rectangle was drawn with one of the tools }
procedure TPdfView.FinishDraw;
const
  Prefixes: array[TPdfFieldKind] of string = ('Text', 'Check', 'Radio', 'Combo', 'List',
    'Button', 'Signature');
var
  R: TPdfRect;
  Page, Num, Flags: Integer;
  IsSmall: Boolean;
begin
  Page := FActionPage;
  R := DragRect;
  IsSmall := (R.Width < 4) and (R.Height < 4);
  case FTool of
    ptBox, ptEllipse, ptLine, ptArrow:
      begin
        if IsSmall or not BeginStep('도형') then Exit;
        try
          if FTool in [ptLine, ptArrow] then
          begin
            { In the direction in which it was drawn }
            R.X1 := FStart.X;
            R.Y1 := FStart.Y;
            R.X2 := FEnd.X;
            R.Y2 := FEnd.Y;
          end;
          Num := AddShape(FDocument, Page, TPdfShape(Ord(FTool) - Ord(ptBox)), R, FColor, FStroke);
          EndStep;
          Tool := ptSelect;
          SelectNote(Page, Num);
        except
          on E: Exception do DropStep(E);
        end;
      end;
    ptNote:
      if Assigned(FOnRect) then
        FOnRect(Self, Page, PdfRect(FStart.X, FStart.Y - 20, FStart.X + 20, FStart.Y));
    ptTextBox:
      begin
        if IsSmall then
          R := PdfRect(FStart.X, FStart.Y - 40, FStart.X + 180, FStart.Y);
        StartEdit(ekNewBox, Page, R, '', FTextLook.Size, True);
      end;
    ptRedact:
      if not IsSmall then
      begin
        SetLength(FRedactions, Length(FRedactions) + 1);
        FRedactions[High(FRedactions)].Page := Page;
        FRedactions[High(FRedactions)].Rect := R;
        Changed;
      end;
    ptLink, ptCrop:
      if not IsSmall and Assigned(FOnRect) then
        FOnRect(Self, Page, R);
    ptField:
      begin
        if IsSmall then
          if FFieldKind in [fkCheck, fkRadio] then
            R := PdfRect(FStart.X, FStart.Y - 14, FStart.X + 14, FStart.Y)
          else
            R := PdfRect(FStart.X, FStart.Y - 22, FStart.X + 160, FStart.Y);
        if not BeginStep('양식 필드') then Exit;
        try
          Flags := 0;
          if (FFieldKind = fkText) and (R.Height > 48) then
            Flags := ffMultiLine;
          AddField(FDocument, Page, FFieldKind, R, FreeFieldName(ReadFields(FDocument),
            Prefixes[FFieldKind]), FFieldOptions, Flags);
          EndStep;
        except
          on E: Exception do DropStep(E);
        end;
      end;
  end;
end;

procedure TPdfView.FinishInk;
begin
  if (Length(FInk) = 0) or not BeginStep('펜') then
  begin
    FInk := nil;
    Exit;
  end;
  try
    AddInk(FDocument, FActionPage, FInk, FColor, FStroke);
    EndStep;
  except
    on E: Exception do DropStep(E);
  end;
  FInk := nil;
end;

procedure TPdfView.EraseAt(Page: Integer; const P: TPdfPoint);
var
  Notes: TPdfNotes;
  I: Integer;
begin
  Notes := NotesOfPage(Page);
  I := NoteAt(Notes, P.X, P.Y);
  if (I < 0) or not BeginStep('주석 지우기') then Exit;
  try
    DeleteNote(FDocument, Page, Notes[I].Num);
    EndStep;
  except
    on E: Exception do DropStep(E);
  end;
end;

procedure TPdfView.RedactSelection;
var
  First, Last: TPdfCaret;
  I, K, From, Till: Integer;
  Quads: TPdfQuads;
begin
  if Refuse or not HasSelection then Exit;
  First := FAnchor;
  Last := FCaret;
  if CompareCarets(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
  for I := First.Page to Last.Page do
  begin
    From := 0;
    Till := High(TextOfPage(I).Letters);
    if I = First.Page then
      From := First.Index;
    if I = Last.Page then
      Till := Min(Till, Last.Index - 1);
    if Till < From then Continue;
    Quads := TextOfPage(I).Quads(From, Till);
    for K := 0 to High(Quads) do
    begin
      SetLength(FRedactions, Length(FRedactions) + 1);
      FRedactions[High(FRedactions)].Page := I;
      FRedactions[High(FRedactions)].Rect := PdfRect(Quads[K].Left, Quads[K].Bottom,
        Quads[K].Right, Quads[K].Top);
    end;
  end;
  FAnchor := FCaret;
  Changed;
end;

procedure TPdfView.ClearRedactions;
begin
  FRedactions := nil;
  Changed;
end;

function TPdfView.RedactionCount: Integer;
begin
  Result := Length(FRedactions);
end;

procedure TPdfView.ApplyRedactions;
var
  I, Page: Integer;
  Rects: TPdfRects;
begin
  if (FRedactions = nil) or not BeginStep('마스킹 적용') then Exit;
  try
    for Page := 0 to PageCount - 1 do
    begin
      Rects := nil;
      for I := 0 to High(FRedactions) do
        if FRedactions[I].Page = Page then
        begin
          SetLength(Rects, Length(Rects) + 1);
          Rects[High(Rects)] := FRedactions[I].Rect;
        end;
      if Rects <> nil then
        RedactPage(FDocument, Page, Rects, RgbaBytes(0, 0, 0, 255));
    end;
    FRedactions := nil;
    EndStep;
    Tool := ptSelect;
  except
    on E: Exception do DropStep(E);
  end;
end;

{ Writing within the page. A box for text stands where the text will be. }

function TPdfView.IsEditing: Boolean;
begin
  Result := FEditKind <> ekNone;
end;

procedure TPdfView.StartEdit(Kind: TEditKind; Page: Integer; const Rect: TPdfRect;
  const Text: string; Size: Double; IsMany: Boolean);
begin
  CommitEdit;
  if Refuse then Exit;
  FEditKind := Kind;
  FEditPage := Page;
  FEditRect := Rect;
  FEditText := Text;
  FEdit.WordWrap := IsMany;
  FEdit.Font.Size := Max(9, Round(Size * FScale));
  SetFieldText(FEdit, Text);
  PlaceEdit;
  FEdit.Visible := True;
  if FEdit.CanFocus then
  begin
    FEdit.SetFocus;
    FEdit.SelectAll;
  end;
end;

procedure TPdfView.PlaceEdit;
var
  R: TRect;
begin
  if FEditKind = ekNone then Exit;
  R := RectOnView(FEditPage, FEditRect);
  FEdit.SetBounds(R.Left - 3, R.Top - 3, Max(60, R.Width + 18), Max(24, R.Height + 8));
end;

procedure TPdfView.CancelEdit;
begin
  if FEditKind = ekNone then Exit;
  FEditKind := ekNone;
  FEdit.Visible := False;
  if CanFocus then
    SetFocus;
  Invalidate;
end;

procedure TPdfView.CommitEdit;
var
  Kind: TEditKind;
  Text: string;
  Num: Integer;
begin
  if FEditKind = ekNone then Exit;
  Kind := FEditKind;
  Text := StringReplace(StringReplace(FEdit.Text, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
  CancelEdit;
  if (Text = FEditText) and (Kind <> ekNewBox) then Exit;
  if (Kind in [ekNewBox, ekInsert]) and (Trim(Text) = '') then Exit;
  if not BeginStep('텍스트') then Exit;
  Num := 0;
  try
    case Kind of
      ekBlock:
        ReplaceBlock(FDocument, FEditPage, TextOfPage(FEditPage), FEditBlock, Text,
          FEditBlock.Look);
      ekInsert:
        InsertText(FDocument, FEditPage, FEditRect.X1, FEditRect.Y2, FEditRect.Width, Text,
          FTextLook);
      ekNewBox:
        Num := AddTextBox(FDocument, FEditPage, FEditRect, Text, FTextLook);
      ekBox:
        if Trim(Text) = '' then
          DeleteNote(FDocument, FEditPage, FEditNum)
        else
          SetTextBox(FDocument, FEditPage, FEditNum, Text, LookOfTextBox(
            FDocument.Pdf.Load(FEditNum)));
      ekField:
        begin
          if (FEditField.MaxLength > 0) and (Length(UTF8Decode(Text)) > FEditField.MaxLength) then
            Text := UTF8Encode(Copy(UTF8Decode(Text), 1, FEditField.MaxLength));
          SetField(FDocument, FEditField, Text);
        end;
    end;
    EndStep;
  except
    on E: Exception do DropStep(E);
  end;
  if Num > 0 then
  begin
    Tool := ptSelect;
    SelectNote(FEditPage, Num);
  end;
end;

procedure TPdfView.EditExit(Sender: TObject);
begin
  CommitEdit;
end;

procedure TPdfView.EditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = vkEscape then
  begin
    CancelEdit;
    Key := 0;
  end
  else if (Key = vkTab) and (FEditKind = ekField) then
  begin
    CommitEdit;
    GoToField(1 - 2 * Ord(ssShift in Shift));
    Key := 0;
  end
  else if (Key = vkReturn) and ((Shift * [ssCtrl, ssMeta] <> []) or (FEditKind = ekField) and
    not FEditField.IsMultiLine) then
  begin
    CommitEdit;
    Key := 0;
  end;
end;

{ Forms and links }

function TPdfView.FieldAt(Page: Integer; const P: TPdfPoint; out Field, Widget: Integer): Boolean;
var
  I, K: Integer;
begin
  if FFieldsAt <> FVersion then
  begin
    FFields := ReadFields(FDocument);
    FFieldsAt := FVersion;
  end;
  for I := 0 to High(FFields) do
    for K := 0 to High(FFields[I].Widgets) do
      if (FFields[I].Widgets[K].Page = Page) and FFields[I].Widgets[K].Rect.Holds(P.X, P.Y) then
      begin
        Field := I;
        Widget := K;
        Exit(True);
      end;
  Result := False;
end;

procedure TPdfView.ClickField(Field, Widget, X, Y: Integer);
var
  It: TPdfField;
  Value: string;
begin
  It := FFields[Field];
  if It.IsReadOnly or (It.Kind in [fkButton, fkSignature]) then Exit;
  case It.Kind of
    fkText:
      begin
        FEditField := It;
        StartEdit(ekField, It.Widgets[Widget].Page, It.Widgets[Widget].Rect, It.Value,
          Min(12, It.Widgets[Widget].Rect.Height * 0.6), It.IsMultiLine);
      end;
    fkCheck, fkRadio:
      begin
        Value := It.Widgets[Widget].OnState;
        if (It.Value = Value) and (It.Kind = fkCheck) then
          Value := 'Off';
        if (It.Value = Value) or not BeginStep('양식 채우기') then Exit;
        try
          SetField(FDocument, It, Value);
          EndStep;
        except
          on E: Exception do DropStep(E);
        end;
      end;
  else
    if not Refuse and Assigned(FOnField) then
      FOnField(Self, It, Widget, X, Y);
  end;
end;

function TPdfView.SelectedPage: Integer;
begin
  Result := FNotePage;
  if Result < 0 then
    Result := FPicturePage;
end;

procedure TPdfView.ShowNote(Page, Num: Integer);
var
  Notes: TPdfNotes;
  Place: TPdfPlace;
  I: Integer;
begin
  Notes := NotesOfPage(Page);
  for I := 0 to High(Notes) do
    if Notes[I].Num = Num then
    begin
      Place.Page := Page;
      Place.X := Notes[I].Rect.X1;
      Place.Y := Notes[I].Rect.Y2 + 60;
      Place.HasTop := True;
      GoTo_(Place);
      Tool := ptSelect;
      SelectNote(Page, Num);
    end;
end;

function TPdfView.Fields: TPdfFields;
var
  P: TPdfPoint;
  I, K: Integer;
begin
  P.X := -1E9;
  P.Y := 0;
  FieldAt(0, P, I, K);
  Result := FFields;
end;

function TPdfView.FieldUnder(out Page, Num: Integer): Boolean;
var
  P: TPdfPoint;
  I, K: Integer;
begin
  Num := 0;
  Page := PageAt(FLastPoint.X, FLastPoint.Y, P);
  Result := (Page >= 0) and FieldAt(Page, P, I, K);
  if Result then
    Num := FFields[I].Widgets[K].Num;
end;

procedure TPdfView.GoToField(Step: Integer);
type
  TSpot = record
    Field, Widget, Page: Integer;
    X, Y: Double;
  end;
var
  Spots: array of TSpot;
  Spot: TSpot;
  I, K, J, Now_: Integer;
  P: TPdfPoint;
begin
  CommitEdit;
  P.X := 0;
  P.Y := 0;
  FieldAt(0, P, I, K);
  Spots := nil;
  { In the order of reading }
  for I := 0 to High(FFields) do
    if not FFields[I].IsReadOnly and (FFields[I].Kind = fkText) then
      for K := 0 to High(FFields[I].Widgets) do
      begin
        Spot.Field := I;
        Spot.Widget := K;
        Spot.Page := FFields[I].Widgets[K].Page;
        if Spot.Page < 0 then Continue;
        Spot.X := FFields[I].Widgets[K].Rect.X1;
        Spot.Y := FFields[I].Widgets[K].Rect.Y2;
        SetLength(Spots, Length(Spots) + 1);
        J := High(Spots);
        while (J > 0) and ((Spots[J - 1].Page > Spot.Page) or (Spots[J - 1].Page = Spot.Page) and
          ((Spots[J - 1].Y < Spot.Y - 4) or (Abs(Spots[J - 1].Y - Spot.Y) <= 4) and
          (Spots[J - 1].X > Spot.X))) do
        begin
          Spots[J] := Spots[J - 1];
          Dec(J);
        end;
        Spots[J] := Spot;
      end;
  if Spots = nil then Exit;
  Now_ := -1;
  if FEditField.Num > 0 then
    for I := 0 to High(Spots) do
      if FFields[Spots[I].Field].Num = FEditField.Num then
        Now_ := I;
  if (Now_ < 0) and (Step < 0) then
    Now_ := 0;
  Now_ := (Now_ + Step + Length(Spots)) mod Length(Spots);
  { So that it can be seen }
  I := PointAt(Spots[Now_].Page, Spots[Now_].X, Spots[Now_].Y).Y;
  if (I < 20) or (I > RoomHeight - 60) then
    ScrollY := FScrollY + I - RoomHeight div 3;
  ClickField(Spots[Now_].Field, Spots[Now_].Widget, 0, 0);
end;

function TPdfView.LinkAt(Page: Integer; const P: TPdfPoint): TPdfObj;
var
  List: TPdfObj;
  I: Integer;
begin
  Result := nil;
  List := FDocument[Page].Get('Annots');
  for I := 0 to List.Count - 1 do
    if List[I].Get('Subtype').IsName('Link') and RectOf(List[I].Get('Rect')).Holds(P.X, P.Y) then
      Result := List[I];
end;

procedure TPdfView.FollowLink(Note: TPdfObj);
var
  Place: TPdfPlace;
  Uri: string;
begin
  Uri := '';
  Place := FDocument.PlaceOfAction(Note, Uri);
  if Uri = '' then
    GoTo_(Place)
  else if ((Pos('http://', LowerCase(Uri)) = 1) or (Pos('https://', LowerCase(Uri)) = 1) or
    (Pos('mailto:', LowerCase(Uri)) = 1)) and Assigned(FOnLink) then
    FOnLink(Self, Uri);
end;

{ Searching }

function TPdfView.FindNext(const Text: string; Backward, MatchCase, WholeWords: Boolean): Boolean;
var
  I, K, Page: Integer;
  Found: TArray<TPdfFound>;
  From, Finish: TPdfCaret;
  R: TPdfQuads;
  Best: Integer;
  P: TPoint;
begin
  Result := False;
  ShowFinds(Text, MatchCase, WholeWords);
  if Text = '' then Exit;
  From := FAnchor;
  Finish := FCaret;
  if CompareCarets(From, Finish) > 0 then
  begin
    From := FCaret;
    Finish := FAnchor;
  end;
  if not HasSelection then
  begin
    { Without a selection it begins at the page in front. }
    From.Page := CurrentPage;
    From.Index := 0;
    Finish := From;
  end;
  for I := 0 to PageCount do
  begin
    if Backward then
      Page := (From.Page - I + 2 * PageCount) mod PageCount
    else
      Page := (Finish.Page + I) mod PageCount;
    Found := TextOfPage(Page).Find(Text, MatchCase, WholeWords);
    Best := -1;
    for K := 0 to High(Found) do
      if Backward then
      begin
        if (I > 0) or (Found[K].First < From.Index) then
          Best := K;
      end
      else if (Best < 0) and ((I > 0) or (Found[K].First >= Finish.Index)) then
        Best := K;
    if Best < 0 then Continue;
    FNotePage := -1;
    FPicturePage := -1;
    FAnchor.Page := Page;
    FAnchor.Index := Found[Best].First;
    FCaret.Page := Page;
    FCaret.Index := Found[Best].Last + 1;
    R := TextOfPage(Page).Quads(Found[Best].First, Found[Best].Last);
    if R <> nil then
    begin
      P := PointAt(Page, R[0].Left, R[0].Top);
      if (P.Y < 20) or (P.Y > RoomHeight - 40) then
        ScrollY := FScrollY + P.Y - RoomHeight div 3;
      if (P.X < 10) or (P.X > RoomWidth - 40) then
        ScrollX := FScrollX + P.X - RoomWidth div 3;
    end;
    Changed;
    Exit(True);
  end;
end;

procedure TPdfView.ShowFinds(const Text: string; MatchCase, WholeWords: Boolean);
begin
  FFindText := Text;
  FFindCase := MatchCase;
  FFindWords := WholeWords;
  Invalidate;
end;

function TPdfView.ReplaceSelected(const NewText: string): Boolean;
var
  Found: array[0..0] of TPdfFound;
begin
  Result := HasSelection and (FAnchor.Page = FCaret.Page);
  if not Result or not BeginStep('바꾸기') then Exit;
  Found[0].First := Min(FAnchor.Index, FCaret.Index);
  Found[0].Last := Max(FAnchor.Index, FCaret.Index) - 1;
  try
    ReplaceFound(FDocument, FAnchor.Page, TextOfPage(FAnchor.Page), Found, NewText);
    EndStep;
    { The search goes on behind it. }
    FCaret.Index := Found[0].First + Length(UTF8Decode(NewText));
    FAnchor.Index := Max(0, FCaret.Index - 1);
  except
    on E: Exception do
    begin
      DropStep(E);
      Result := False;
    end;
  end;
end;

function TPdfView.ReplaceAll(const Text, NewText: string; MatchCase, WholeWords: Boolean): Integer;
var
  Page: Integer;
  Found: TArray<TPdfFound>;
begin
  Result := 0;
  if (Text = '') or not BeginStep('모두 바꾸기') then Exit;
  Deselect;
  try
    for Page := 0 to PageCount - 1 do
    begin
      Found := TextOfPage(Page).Find(Text, MatchCase, WholeWords);
      if Found = nil then Continue;
      ReplaceFound(FDocument, Page, TextOfPage(Page), Found, NewText);
      Inc(Result, Length(Found));
    end;
    EndStep;
  except
    on E: Exception do
    begin
      DropStep(E);
      Result := 0;
    end;
  end;
end;

{ Keys and mouse }

function TPdfView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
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

procedure TPdfView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Command, IsUsed: Boolean;
  Page: Integer;
  R: TPdfRect;
  Step: Double;
  Note: TPdfNote;
  Picture: TPdfPlaced;
begin
  inherited KeyDown(Key, Shift);
  if Key = 0 then Exit;
  Command := Shift * [ssCtrl, ssMeta] <> [];
  IsUsed := True;
  if (Key in [vkLeft, vkRight, vkUp, vkDown]) and not Command and SelectedRect(Page, R) then
  begin
    { What is selected moves a little. }
    Step := 1 + 9 * Ord(ssShift in Shift);
    if not BeginStep('옮기기') then Exit;
    try
      R := PdfRect(R.X1 + Step * (Ord(Key = vkRight) - Ord(Key = vkLeft)), R.Y1 + Step *
        (Ord(Key = vkUp) - Ord(Key = vkDown)), R.X2 + Step * (Ord(Key = vkRight) -
        Ord(Key = vkLeft)), R.Y2 + Step * (Ord(Key = vkUp) - Ord(Key = vkDown)));
      if SelectedNote(Note) then
        SetNoteRect(FDocument, Page, Note.Num, R)
      else if SelectedPicture(Picture) then
        MovePicture(FDocument, Page, Picture, R);
      EndStep;
    except
      on E: Exception do DropStep(E);
    end;
    Key := 0;
    Exit;
  end;
  case Key of
    vkUp:
      if Command then
        ScrollY := 0
      else
        ScrollY := FScrollY - 50;
    vkDown:
      if Command then
        ScrollY := MaxInt div 2
      else
        ScrollY := FScrollY + 50;
    vkLeft:
      if FHorzBar.Visible then
        ScrollX := FScrollX - 50
      else
        CurrentPage := CurrentPage - 1;
    vkRight:
      if FHorzBar.Visible then
        ScrollX := FScrollX + 50
      else
        CurrentPage := CurrentPage + 1;
    vkPrior: ScrollY := FScrollY - RoomHeight + 40;
    vkNext, vkSpace: ScrollY := FScrollY + RoomHeight - 40;
    vkHome: ScrollY := 0;
    vkEnd: ScrollY := MaxInt div 2;
    vkBack, vkDelete:
      if HasObject then
        DeleteSelected
      else
        IsUsed := False;
    vkTab: GoToField(1 - 2 * Ord(ssShift in Shift));
    vkEscape:
      if FTool <> ptSelect then
        Tool := ptSelect
      else
      begin
        Deselect;
        Changed;
      end;
  else
    IsUsed := False;
  end;
  if not IsUsed and Command and not (ssAlt in Shift) then
  begin
    IsUsed := True;
    case Key of
      Ord('A'): SelectAll;
      Ord('C'): CopyToClipboard;
      Ord('Z'):
        if ssShift in Shift then
          Redo
        else
          Undo;
      Ord('Y'): Redo;
    else
      IsUsed := False;
    end;
  end;
  if IsUsed then
    Key := 0;
end;

procedure TPdfView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
const
  ClickTime = 450;
var
  Page, I, K, First, Last: Integer;
  P: TPdfPoint;
  Moment: QWord;
  Notes: TPdfNotes;
  Text: TPdfPageText;
  Sel: TPdfRect;
  Link: TPdfObj;
  Strokes: array of TPdfPoints;

  function NewPoint(X, Y: Double): TPdfPoint;
  begin
    Result.X := X;
    Result.Y := Y;
  end;

begin
  CommitEdit;
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  if (X >= RoomWidth) or (Y >= RoomHeight) then Exit;
  Page := PageAt(X, Y, P);
  Moment := GetTickCount64;
  if (Moment - FLastClick < ClickTime) and (Abs(X - FLastPoint.X) < 4) and
    (Abs(Y - FLastPoint.Y) < 4) and (Button = mbLeft) then
    FClicks := FClicks mod 3 + 1
  else
    FClicks := 1;
  FLastClick := Moment;
  FLastPoint := Point(X, Y);
  if Page < 0 then
  begin
    Deselect;
    Changed;
    Exit;
  end;
  if Button <> mbLeft then
  begin
    { The menu is for what is there. }
    Notes := NotesOfPage(Page);
    I := NoteAt(Notes, P.X, P.Y);
    if (I >= 0) and not HasSelection then
      SelectNote(Page, Notes[I].Num);
    Exit;
  end;
  FStart := P;
  FEnd := P;
  FActionPage := Page;
  case FTool of
    ptNote, ptTextBox, ptBox, ptEllipse, ptLine, ptArrow, ptRedact, ptLink, ptCrop, ptField:
      FAction := acDraw;
    ptInk:
      begin
        FAction := acInk;
        SetLength(FInk, 1);
        SetLength(FInk[0], 1);
        FInk[0][0] := P;
      end;
    ptErase:
      begin
        FAction := acErase;
        EraseAt(Page, P);
      end;
    ptSign: PlaceSign(Page, P);
    ptCheck, ptCross:
      begin
        if not BeginStep('양식 채우기') then Exit;
        try
          { As lines of a pen, so that it can still be moved }
          if FTool = ptCheck then
          begin
            SetLength(Strokes, 1);
            Strokes[0] := [NewPoint(P.X - 5, P.Y), NewPoint(P.X - 1.5, P.Y - 4), NewPoint(P.X + 6,
              P.Y + 5)];
          end
          else
          begin
            SetLength(Strokes, 2);
            Strokes[0] := [NewPoint(P.X - 5, P.Y - 5), NewPoint(P.X + 5, P.Y + 5)];
            Strokes[1] := [NewPoint(P.X - 5, P.Y + 5), NewPoint(P.X + 5, P.Y - 5)];
          end;
          AddInk(FDocument, Page, Strokes, RgbaBytes(0, 0, 0, 255), 1.6);
          EndStep;
        except
          on E: Exception do DropStep(E);
        end;
      end;
    ptInsertText:
      StartEdit(ekInsert, Page, PdfRect(P.X, P.Y - FTextLook.Size * 1.4, P.X + 220,
        P.Y + FTextLook.Size * 0.4), '', FTextLook.Size, True);
    ptEditText:
      begin
        FEditBlock := BlockAt(TextOfPage(Page), P.X, P.Y);
        if FEditBlock.IsFound then
          StartEdit(ekBlock, Page, FEditBlock.Rect, FEditBlock.Text, FEditBlock.Look.Size, True);
      end;
    ptPicture:
      begin
        FHandle := HandleAt(X, Y);
        if FHandle >= 0 then
        begin
          FAction := acSize;
          Exit;
        end;
        FPicturePage := -1;
        Text := TextOfPage(Page);
        for I := 0 to High(Text.Pictures) do
          if (P.X >= Text.Pictures[I].Left) and (P.X <= Text.Pictures[I].Right) and
            (P.Y >= Text.Pictures[I].Bottom) and (P.Y <= Text.Pictures[I].Top) then
          begin
            FPicturePage := Page;
            FPictureIndex := I;
          end;
        if FPicturePage >= 0 then
          FAction := acMove;
        Changed;
      end;
  else
    if FTool = ptSelect then
    begin
      FHandle := HandleAt(X, Y);
      if FHandle >= 0 then
      begin
        FAction := acSize;
        Exit;
      end;
      if FieldAt(Page, P, I, K) then
      begin
        Deselect;
        ClickField(I, K, X, Y);
        Exit;
      end;
      Notes := NotesOfPage(Page);
      I := NoteAt(Notes, P.X, P.Y);
      { Marks lie on text that can still be selected: one click takes the mark. }
      if I >= 0 then
      begin
        SelectNote(Page, Notes[I].Num);
        if FClicks = 2 then
        begin
          if Notes[I].Kind = 'FreeText' then
          begin
            FEditNum := Notes[I].Num;
            StartEdit(ekBox, Page, Notes[I].Rect, Notes[I].Text,
              LookOfTextBox(FDocument.Pdf.Load(FEditNum)).Size, True);
          end
          else
            { A dialog must not open before the button is up again. }
            FAction := acOpen;
          Exit;
        end;
        if (Notes[I].Kind <> 'Highlight') and (Notes[I].Kind <> 'Underline') and
          (Notes[I].Kind <> 'StrikeOut') and (Notes[I].Kind <> 'Squiggly') and not FReadOnly and
          SelectedRect(K, Sel) then
          FAction := acMove
        else
          { Pulling selects the text. }
          FAction := acSelect;
        Text := TextOfPage(Page);
        FAnchor.Page := Page;
        FAnchor.Index := Text.PlaceAt(P.X, P.Y);
        FCaret := FAnchor;
        Exit;
      end;
      Link := LinkAt(Page, P);
      if (Link <> nil) and (FClicks = 1) and not (ssShift in Shift) then
      begin
        FollowLink(Link);
        Exit;
      end;
    end;
    { Text }
    FNotePage := -1;
    FPicturePage := -1;
    Text := TextOfPage(Page);
    if ssShift in Shift then
    begin
      FCaret.Page := Page;
      FCaret.Index := Text.PlaceAt(P.X, P.Y);
    end
    else
    begin
      FAnchor.Page := Page;
      FAnchor.Index := Text.PlaceAt(P.X, P.Y);
      FCaret := FAnchor;
      I := Text.LetterAt(P.X, P.Y, False);
      if (FClicks = 2) and (I >= 0) then
      begin
        Text.WordAt(I, First, Last);
        FAnchor.Index := First;
        FCaret.Index := Last + 1;
      end
      else if (FClicks = 3) and (I >= 0) then
      begin
        FAnchor.Index := Text.Lines[Text.Letters[I].Line].First;
        FCaret.Index := Text.Lines[Text.Letters[I].Line].Last + 1;
      end;
    end;
    FAction := acSelect;
    Changed;
  end;
end;

procedure TPdfView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Page: Integer;
  P: TPdfPoint;
begin
  inherited MouseMove(Shift, X, Y);
  if FAction = acNone then
  begin
    if FTool = ptSelect then
    begin
      Cursor := crArrow;
      Page := PageAt(X, Y, P);
      if HandleAt(X, Y) >= 0 then
        Cursor := crSizeAll
      else if (Page >= 0) and (LinkAt(Page, P) <> nil) then
        Cursor := crHandPoint
      else if (Page >= 0) and (TextOfPage(Page).LetterAt(P.X, P.Y, False) >= 0) then
        Cursor := crIBeam;
    end;
    Exit;
  end;
  if not (ssLeft in Shift) then Exit;
  if FAction = acSelect then
  begin
    if Y < 0 then
      ScrollY := FScrollY + Y
    else if Y > RoomHeight then
      ScrollY := FScrollY + Y - RoomHeight;
    Page := PageAt(X, Y, P, True);
    FCaret.Page := Page;
    FCaret.Index := TextOfPage(Page).PlaceAt(P.X, P.Y);
    if HasSelection then
      FNotePage := -1;
    Changed;
    Exit;
  end;
  FEnd := PointOn(FActionPage, X, Y);
  if FAction = acInk then
  begin
    SetLength(FInk[0], Length(FInk[0]) + 1);
    FInk[0][High(FInk[0])] := FEnd;
  end
  else if FAction = acErase then
  begin
    Page := PageAt(X, Y, P);
    if Page >= 0 then
      EraseAt(Page, P);
  end;
  Invalidate;
end;

procedure TPdfView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Action: TAction;
  R: TPdfRect;
  Note: TPdfNote;
  Picture: TPdfPlaced;
begin
  inherited MouseUp(Button, Shift, X, Y);
  if (Button <> mbLeft) or (FAction = acNone) then Exit;
  Action := FAction;
  case Action of
    acSelect:
      if FTool in [ptHighlight..ptStrike] then
        case FTool of
          ptHighlight: MarkSelection(pmHighlight);
          ptUnderline: MarkSelection(pmUnderline);
          ptSquiggly: MarkSelection(pmSquiggly);
          ptStrike: MarkSelection(pmStrike);
        end;
    acOpen:
      if SelectedNote(Note) and Assigned(FOnNote) then
      begin
        FAction := acNone;
        FOnNote(Self, Note);
      end;
    acDraw: FinishDraw;
    acInk: FinishInk;
    acMove, acSize:
      if (Abs(FEnd.X - FStart.X) + Abs(FEnd.Y - FStart.Y)) * FScale > 1.5 then
      begin
        R := DragRect;
        if BeginStep('옮기기') then
          try
            if SelectedNote(Note) then
              SetNoteRect(FDocument, FNotePage, Note.Num, R)
            else if SelectedPicture(Picture) then
              MovePicture(FDocument, FPicturePage, Picture, R);
            EndStep;
          except
            on E: Exception do DropStep(E);
          end;
      end;
  end;
  FAction := acNone;
  Changed;
end;

procedure TPdfView.Resize;
begin
  inherited Resize;
  if FDocument = nil then Exit;
  FTops := nil;
  PlacePages;
  PlaceEdit;
  Changed;
end;

{ Drawing }

procedure TPdfView.DrawQuads(Canvas: TSlideCanvas; Page: Integer; const Quads: TPdfQuads;
  Color: LongWord);
var
  M: TPdfMatrix;
  Path: TSlidePath;
  I, K: Integer;
  X, Y: Double;
begin
  M := MatrixOf(Page);
  Path.Clear;
  for I := 0 to High(Quads) do
  begin
    for K := 0 to 3 do
    begin
      M.Apply(Quads[I].X[K], Quads[I].Y[K], X, Y);
      if K = 0 then
        Path.M(X, Y)
      else
        Path.L(X, Y);
    end;
    Path.Z;
  end;
  if Quads <> nil then
    Canvas.FillPath(Path, SolidInk(Color));
end;

procedure TPdfView.DrawFrame(Canvas: TSlideCanvas; const R: TRect; Color: LongWord;
  IsDashed: Boolean);
var
  Path: TSlidePath;
  Pen: TSlidePen;
begin
  Pen := Default(TSlidePen);
  Pen.Color := Color;
  Pen.Width := 1.5;
  if IsDashed then
  begin
    SetLength(Pen.Dash, 2);
    Pen.Dash[0] := 5;
    Pen.Dash[1] := 3;
  end;
  Path.Clear;
  Path.Rect(R.Left, R.Top, R.Width, R.Height);
  Canvas.StrokePath(Path, Pen);
end;

{ What is not in the file: selection, what was found, handles and what is being drawn }
procedure TPdfView.DrawOver(Canvas: TSlideCanvas; Page: Integer);
var
  First, Last: TPdfCaret;
  Text: TPdfPageText;
  Found: TArray<TPdfFound>;
  I, K, From, Till, SelPage: Integer;
  R: TPdfRect;
  Box: TRect;
  Path: TSlidePath;
  Pen: TSlidePen;
  P: TPoint;
  Note: TPdfNote;
  Dummy: TPdfPoint;

  procedure FillBox(const B: TRect; Color: LongWord);
  begin
    Path.Clear;
    Path.Rect(B.Left, B.Top, B.Width, B.Height);
    Canvas.FillPath(Path, SolidInk(Color));
  end;

begin
  if FFindText <> '' then
  begin
    Text := TextOfPage(Page);
    Found := Text.Find(FFindText, FFindCase, FFindWords);
    for I := 0 to High(Found) do
      DrawQuads(Canvas, Page, Text.Quads(Found[I].First, Found[I].Last), FoundInk);
  end;
  First := FAnchor;
  Last := FCaret;
  if CompareCarets(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
  if HasSelection and (Page >= First.Page) and (Page <= Last.Page) then
  begin
    Text := TextOfPage(Page);
    From := 0;
    Till := High(Text.Letters);
    if Page = First.Page then
      From := First.Index;
    if Page = Last.Page then
      Till := Min(Till, Last.Index - 1);
    if Till >= From then
      DrawQuads(Canvas, Page, Text.Quads(From, Till), SelectionInk);
  end;
  if FShowsFields then
  begin
    Dummy.X := -1E9;
    Dummy.Y := 0;
    FieldAt(Page, Dummy, I, K);
    for I := 0 to High(FFields) do
      for K := 0 to High(FFields[I].Widgets) do
        if FFields[I].Widgets[K].Page = Page then
          FillBox(RectOnView(Page, FFields[I].Widgets[K].Rect), $303B82F6);
  end;
  for I := 0 to High(FRedactions) do
    if FRedactions[I].Page = Page then
    begin
      Box := RectOnView(Page, FRedactions[I].Rect);
      FillBox(Box, $40D81B1B);
      DrawFrame(Canvas, Box, $FFD81B1B, False);
    end;
  if FTool = ptPicture then
  begin
    Text := TextOfPage(Page);
    for I := 0 to High(Text.Pictures) do
      DrawFrame(Canvas, RectOnView(Page, PdfRect(Text.Pictures[I].Left, Text.Pictures[I].Bottom,
        Text.Pictures[I].Right, Text.Pictures[I].Top)), $805B8DEF, True);
  end;
  if (FAction = acInk) and (FActionPage = Page) and (Length(FInk) > 0) then
  begin
    Path.Clear;
    for I := 0 to High(FInk[0]) do
    begin
      P := PointAt(Page, FInk[0][I].X, FInk[0][I].Y);
      if I = 0 then
        Path.M(P.X, P.Y)
      else
        Path.L(P.X, P.Y);
    end;
    Pen := Default(TSlidePen);
    Pen.Color := FColor shr 24 shl 24 or FColor and $FF shl 16 or FColor and $FF00 or
      FColor shr 16 and $FF;
    Pen.Width := FStroke * FScale * 96 / 72;
    Pen.Cap := 'round';
    Pen.Join := 'round';
    Canvas.StrokePath(Path, Pen);
  end;
  if (FAction = acDraw) and (FActionPage = Page) then
  begin
    if FTool in [ptLine, ptArrow] then
    begin
      Path.Clear;
      P := PointAt(Page, FStart.X, FStart.Y);
      Path.M(P.X, P.Y);
      P := PointAt(Page, FEnd.X, FEnd.Y);
      Path.L(P.X, P.Y);
      Pen := Default(TSlidePen);
      Pen.Color := $FF3B82F6;
      Pen.Width := 1.5;
      Canvas.StrokePath(Path, Pen);
    end
    else
      DrawFrame(Canvas, RectOnView(Page, DragRect), $FF3B82F6, True);
  end;
  if not SelectedRect(SelPage, R) or (SelPage <> Page) then Exit;
  if FAction in [acMove, acSize] then
    R := DragRect;
  Box := RectOnView(Page, R);
  DrawFrame(Canvas, Box, $FF3B82F6, FAction in [acMove, acSize]);
  if FReadOnly or SelectedNote(Note) and ((Note.Kind = 'Highlight') or (Note.Kind = 'Underline')
    or (Note.Kind = 'StrikeOut') or (Note.Kind = 'Squiggly') or (Note.Kind = 'Text')) then Exit;
  for I := 0 to 3 do
  begin
    case I of
      0: P := Box.TopLeft;
      1: P := Point(Box.Right, Box.Top);
      2: P := Box.BottomRight;
    else
      P := Point(Box.Left, Box.Bottom);
    end;
    FillBox(Bounds(P.X - 4, P.Y - 4, 8, 8), $FF3B82F6);
    FillBox(Bounds(P.X - 3, P.Y - 3, 6, 6), $FFFFFFFF);
  end;
end;

procedure TPdfView.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
var
  I: Integer;
  W, H, Left, Top: Double;
  Canvas: TSlideCanvas;
  Info: TKept;
  Whole: TSlideRect;
begin
  PlacePages;
  ACanvas.Scale := 1;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  DrawBox(ACanvas, 0, 0, AWidth, AHeight, 0, UiCanvas);
  Whole := Default(TSlideRect);
  for I := 0 to PageCount - 1 do
  begin
    FDocument.PageSize(I, W, H);
    W := W * FScale * 96 / 72;
    H := H * FScale * 96 / 72;
    Left := PageLeft(I);
    Top := FTops[I] - FScrollY;
    if (Top > AHeight) or (Top + H < 0) then Continue;
    DrawBox(ACanvas, Left - 1, Top - 1, W + 2, H + 3, 1, TColor($D2D2D2));
    DrawBox(ACanvas, Left, Top, W, H, 0, UiSurface);
    Info := Kept(I);
    Canvas := NewSlideCanvas(ATarget, ACanvas);
    try
      Canvas.Save;
      if Info.Picture <> nil then
        Canvas.DrawPicture(Info.Picture, Whole, Left, Top, Info.Picture.Width / Info.Zoom *
          FScale * 96 / 72, Info.Picture.Height / Info.Zoom * FScale * 96 / 72, 1);
      if (Info.Picture = nil) or (Info.PictureStamp <> Info.Stamp) or (Abs(Info.Zoom -
        PictureZoom(I)) > 0.001) then
        FTimer.Enabled := True;
      DrawOver(Canvas, I);
      Canvas.Restore;
    finally
      Canvas.Free;
    end;
  end;
end;

procedure TPdfView.Paint;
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

procedure TPdfView.PrintPage(ATarget: TCanvas; Page: Integer; X, Y, Width, Height: Double);
var
  Drawing: TVectorCanvas;
  Canvas: TSlideCanvas;
  Picture: TSlidePicture;
  Whole: TSlideRect;
  W, H, Factor: Double;
begin
  FDocument.PageSize(Page, W, H);
  Factor := Min(Width / W, Height / H);
  { About 250 points for one inch }
  Picture := PaintedPage(Page, Min(3.5, Sqrt(MaxPoints / (W * H))));
  Drawing := TVectorCanvas.Create(ATarget);
  Canvas := nil;
  try
    Canvas := NewSlideCanvas(ATarget, Drawing);
    Whole := Default(TSlideRect);
    Canvas.DrawPicture(Picture, Whole, X + (Width - W * Factor) / 2, Y + (Height - H * Factor) /
      2, W * Factor, H * Factor, 1);
  finally
    Canvas.Free;
    Drawing.Free;
    Picture.Free;
  end;
end;

{ TPdfThumbs }

constructor TPdfThumbs.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FDropAt := -1;
  FScrollBar := TScrollBar.Create(Self);
  FScrollBar.Kind := sbVertical;
  FScrollBar.Visible := False;
  FScrollBar.SmallChange := 40;
  FScrollBar.OnChange := ScrollBarChanged;
  InsertInternal(FScrollBar);
  Width := 180;
end;

destructor TPdfThumbs.Destroy;
begin
  if (FView <> nil) and (FView.FThumbs = Self) then
    FView.FThumbs := nil;
  inherited Destroy;
end;

procedure TPdfThumbs.ShowView(AView: TPdfView);
begin
  if (FView <> nil) and (FView.FThumbs = Self) then
    FView.FThumbs := nil;
  FView := AView;
  FSelected := nil;
  FScroll := 0;
  if AView <> nil then
  begin
    AView.FThumbs := Self;
    FAnchor := AView.CurrentPage;
  end;
  Renew;
end;

procedure TPdfThumbs.Renew;
var
  Top: Integer;
begin
  if FView = nil then Exit;
  if Length(FSelected) <> FView.PageCount then
  begin
    FSelected := nil;
    SetLength(FSelected, FView.PageCount);
  end;
  ShowBar;
  { The page in front can be seen. }
  Top := FView.CurrentPage * CellHeight;
  if not FIsDown and ((Top < FScroll) or (Top + CellHeight > FScroll + ClientHeight)) then
    ScrollY := Top - (ClientHeight - CellHeight) div 2;
  Invalidate;
end;

function TPdfThumbs.CellHeight: Integer;
begin
  Result := 188;
end;

procedure TPdfThumbs.ShowBar;
var
  Bar, Content: Integer;
begin
  if FPlacing or (FView = nil) then Exit;
  FPlacing := True;
  try
    Bar := Backend.ScrollBarSize;
    Content := FView.PageCount * CellHeight + 8;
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

procedure TPdfThumbs.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then Exit;
  FScroll := FScrollBar.Position;
  Invalidate;
end;

procedure TPdfThumbs.SetScroll(Value: Integer);
begin
  if FView = nil then Exit;
  Value := EnsureRange(Value, 0, Max(0, FView.PageCount * CellHeight + 8 - ClientHeight));
  if Value = FScroll then Exit;
  FScroll := Value;
  FPlacing := True;
  FScrollBar.Position := Value;
  FPlacing := False;
  Invalidate;
end;

function TPdfThumbs.PageRect(Page: Integer): TRect;
var
  W, H, Factor: Double;
begin
  FView.Document.PageSize(Page, W, H);
  Factor := Min(ThumbWidth / W, 150 / H);
  Result := Bounds(Round((ClientWidth - 12 - W * Factor) / 2), Page * CellHeight + 10 +
    Round((150 - H * Factor) / 2) - FScroll,
    Round(W * Factor), Round(H * Factor));
end;

function TPdfThumbs.PageAt(X, Y: Integer): Integer;
begin
  Result := -1;
  if (FView <> nil) and (Y + FScroll >= 0) then
    Result := (Y + FScroll) div CellHeight;
  if (FView <> nil) and (Result >= FView.PageCount) then
    Result := -1;
end;

function TPdfThumbs.Missing: Integer;
var
  I: Integer;
  Info: TPdfView.TKept;
begin
  Result := -1;
  if FView = nil then Exit;
  for I := Max(0, FScroll div CellHeight) to Min(FView.PageCount - 1, (FScroll + ClientHeight) div
    CellHeight) do
  begin
    Info := FView.Kept(I);
    if (Info.Small = nil) or (Info.SmallStamp <> Info.Stamp) then Exit(I);
  end;
end;

function TPdfThumbs.Selected: TIntegers;
var
  I: Integer;
begin
  Result := nil;
  if FView = nil then Exit;
  if Length(FSelected) = FView.PageCount then
    for I := 0 to High(FSelected) do
      if FSelected[I] then
      begin
        SetLength(Result, Length(Result) + 1);
        Result[High(Result)] := I;
      end;
  if Result = nil then
  begin
    SetLength(Result, 1);
    Result[0] := FView.CurrentPage;
  end;
end;

procedure TPdfThumbs.Select(Page: Integer);
begin
  FSelected := nil;
  SetLength(FSelected, FView.PageCount);
  if (Page >= 0) and (Page <= High(FSelected)) then
    FSelected[Page] := True;
  FAnchor := Max(0, Page);
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TPdfThumbs.SelectAll;
var
  I: Integer;
begin
  SetLength(FSelected, FView.PageCount);
  for I := 0 to High(FSelected) do
    FSelected[I] := True;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

function TPdfThumbs.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  ScrollY := FScroll - WheelDelta div 2;
  Result := True;
end;

procedure TPdfThumbs.KeyDown(var Key: Word; Shift: TShiftState);
begin
  inherited KeyDown(Key, Shift);
  if FView = nil then Exit;
  case Key of
    vkUp, vkLeft:
      begin
        FView.CurrentPage := FView.CurrentPage - 1;
        Select(FView.CurrentPage);
      end;
    vkDown, vkRight:
      begin
        FView.CurrentPage := FView.CurrentPage + 1;
        Select(FView.CurrentPage);
      end;
    Ord('A'):
      if Shift * [ssCtrl, ssMeta] <> [] then
        SelectAll
      else
        Exit;
  else
    Exit;
  end;
  Renew;
  Key := 0;
end;

procedure TPdfThumbs.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Page, I: Integer;
begin
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  Page := PageAt(X, Y);
  if Page < 0 then Exit;
  if Length(FSelected) <> FView.PageCount then
    SetLength(FSelected, FView.PageCount);
  if Button <> mbLeft then
  begin
    if not FSelected[Page] then
      Select(Page);
    Exit;
  end;
  FPress := Point(X, Y);
  FIsDown := True;
  if ssShift in Shift then
  begin
    for I := 0 to High(FSelected) do
      FSelected[I] := (I >= Min(FAnchor, Page)) and (I <= Max(FAnchor, Page));
    Invalidate;
  end
  else if Shift * [ssCtrl, ssMeta] <> [] then
  begin
    FSelected[Page] := not FSelected[Page];
    FAnchor := Page;
    Invalidate;
  end
  else if not FSelected[Page] then
  begin
    Select(Page);
    FView.CurrentPage := Page;
  end
  else
    FView.CurrentPage := Page;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TPdfThumbs.MouseMove(Shift: TShiftState; X, Y: Integer);
begin
  inherited MouseMove(Shift, X, Y);
  if not FIsDown or not (ssLeft in Shift) then Exit;
  if not FIsDragging and (Abs(Y - FPress.Y) > 6) and not FView.Refuse then
    FIsDragging := True;
  if not FIsDragging then Exit;
  if Y < 20 then
    ScrollY := FScroll - 20
  else if Y > ClientHeight - 20 then
    ScrollY := FScroll + 20;
  FDropAt := EnsureRange((Y + FScroll + CellHeight div 2) div CellHeight, 0, FView.PageCount);
  Invalidate;
end;

procedure TPdfThumbs.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Page, At, I, Count: Integer;
  List: TIntegers;
begin
  inherited MouseUp(Button, Shift, X, Y);
  if Button <> mbLeft then Exit;
  Page := PageAt(X, Y);
  if FIsDragging then
  begin
    At := FDropAt;
    List := Selected;
    FIsDragging := False;
    FDropAt := -1;
    if FView.BeginStep('쪽 옮기기') then
      try
        FView.Document.MovePages(List, At);
        FView.EndStep;
        { They stay chosen where they are now. }
        Count := 0;
        for I := 0 to High(List) do
          if List[I] < At then
            Inc(Count);
        FSelected := nil;
        SetLength(FSelected, FView.PageCount);
        for I := 0 to High(List) do
          FSelected[At - Count + I] := True;
      except
        on E: Exception do FView.DropStep(E);
      end;
  end
  else if FIsDown and (Page >= 0) and (Shift * [ssShift, ssCtrl, ssMeta] = []) then
    { One of many that were chosen }
    Select(Page);
  FIsDown := False;
  Invalidate;
end;

procedure TPdfThumbs.Resize;
begin
  inherited Resize;
  ShowBar;
end;

procedure TPdfThumbs.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas; AWidth, AHeight: Double);
var
  I, Now_: Integer;
  R: TRect;
  Canvas: TSlideCanvas;
  Picture: TSlidePicture;
  Whole: TSlideRect;
  Color: TColor;
begin
  ACanvas.Scale := 1;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  DrawBox(ACanvas, 0, 0, AWidth, AHeight, 0, UiSubtle);
  if FView = nil then Exit;
  Whole := Default(TSlideRect);
  Now_ := FView.CurrentPage;
  for I := Max(0, FScroll div CellHeight) to Min(FView.PageCount - 1, (FScroll + Ceil(AHeight)) div
    CellHeight) do
  begin
    R := PageRect(I);
    if (I <= High(FSelected)) and FSelected[I] then
      DrawBox(ACanvas, 8, I * CellHeight + 4 - FScroll, AWidth - 28, CellHeight - 6, 6, UiAccentSoft);
    if I = Now_ then
      DrawBox(ACanvas, R.Left - 2, R.Top - 2, R.Width + 4, R.Height + 4, 2, UiAccent)
    else
      DrawBox(ACanvas, R.Left - 1, R.Top - 1, R.Width + 2, R.Height + 2, 1, UiBorderStrong);
    DrawBox(ACanvas, R.Left, R.Top, R.Width, R.Height, 0, UiSurface);
    Picture := FView.Thumb(I);
    if Picture <> nil then
    begin
      Canvas := NewSlideCanvas(ATarget, ACanvas);
      try
        Canvas.DrawPicture(Picture, Whole, R.Left, R.Top, R.Width, R.Height, 1);
      finally
        Canvas.Free;
      end;
    end;
    Color := UiSecondary;
    if I = Now_ then
      Color := UiAccent;
    DrawLabel(ACanvas, (AWidth - 12) / 2 - 4 * Length(IntToStr(I + 1)), R.Bottom + 12, IntToStr(I + 1), 11, Color, I = Now_);
  end;
  if FIsDragging and (FDropAt >= 0) then
    DrawBox(ACanvas, 12, FDropAt * CellHeight + 2 - FScroll, AWidth - 36, 3, 1.5, UiAccent);
end;

procedure TPdfThumbs.Paint;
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

end.
