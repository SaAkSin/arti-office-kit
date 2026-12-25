{ A picture that is looked at and changed. It holds the tool in hand, what is tried out before it is
  applied, the notes that lie over the photo, and the faces that will be covered. From App.tsx,
  Stage.tsx, use-notes.ts, image-document.ts, paint.ts, viewport.ts and crop.ts of apps/image. }
unit Office.ImageView;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Types, Math, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.ExtCtrls,
  Vcl.VectorGraphics, Office.Json, Office.Slide.Shapes, Office.Slide.Theme, Office.Slide.Canvas,
  Office.Image.Bitmap, Office.Image.Codec, Office.Image.Document, Office.Image.Session,
  Office.Image.Faces, Office.Image.Notes;

type
  TImageTool = (itLook, itCrop, itTurn, itResize, itAdjust, itCutout, itErase, itText, itArrow,
    itBox, itNumber, itPen, itMarker, itMosaic, itFaces, itMany, itInfo);

  TImageAction = (iaNone, iaPan, iaCrop, iaRegion, iaDraw, iaStroke, iaMove, iaEnd);

  { The frame for cropping, in points of the picture but not in whole ones }
  TImageCropBox = record
    X, Y, Width, Height: Double;
  end;

  { How the picture becomes a file. MostBytes is 0 without a limit, and Quality only counts for a
    JPEG without one. }
  TImageSaveChoice = record
    Format: TImageFormat;
    Quality, MostBytes: Integer;
    KeepsMetadata: Boolean;
  end;

  TImageStepEvent = procedure(Sender: TObject; Direction: Integer) of object;

  { Finds the faces while the window goes on }
  TFaceFinder = class(TThread)
  private
    FPicture: TBitmapData;
    FFaces: TImageFaces;
    FProblem: string;
  protected
    procedure Execute; override;
  public
    constructor Create(const APicture: TBitmapData);
    property Faces: TImageFaces read FFaces;
    property Problem: string read FProblem;
  end;

  TImageView = class(TCustomControl)
  private
    FAction: TImageAction;
    FBlockSize, FBrushWidth: Integer;
    FMosaicBrush: Boolean;
    FCover: TFaceCover;
    FCrop: TImageCropBox;
    FCropStart: TImageCropBox;
    FCropRatio: Double;
    FCropHandle: string;
    FDown: TFloatPoint;
    FDownX, FDownY: Integer;
    FMoved: Boolean;
    FEncoded: TFittedImage;
    FEncodedKey: string;
    FEndingEdit: Boolean;
    FFaces: TFaceMarks;
    FFinder: TFaceFinder;
    { Those whose answer nobody waits for any more }
    FOldFinders: TObjectList;
    FFinderHead: Integer;
    FFinderTimer: TTimer;
    FFitting, FSpaceDown: Boolean;
    FHasRegion: Boolean;
    FRegion: TImageRect;
    FIsWatched: Boolean;
    FKnowsFaces: Boolean;
    FKeptChoice: TImageSaveChoice;
    FHasChoice: Boolean;
    { Half as large each, the shown picture first }
    FLevels: array of TBitmapData;
    FShownWidth, FShownHeight: Integer;
    { The part that was painted last, in the points of the screen }
    FWindow: TBitmap;
    FWindowKey: string;
    FHasLive, FIsTyping: Boolean;
    FLive: TImageNote;
    { The layer that the live note stands for, or 0 for a new one }
    FLiveLayer: Integer;
    FInkStyle, FMarkerStyle: TNoteStyle;
    FMemo: TMemo;
    FMovedNote: TImageNote;
    FOffsetX, FOffsetY, FOldX, FOldY: Double;
    FOutsideColor: TColor;
    FPictureNumber: Integer;
    FSavedHead: Integer;
    FScale: Double;
    FSelected: Integer;
    FSession: TImageSession;
    FSizeBytes: Int64;
    FStroke, FStrokeShown: TFloatPoints;
    FTip: TPoint;
    FHasTip: Boolean;
    FTool: TImageTool;
    FTrial: TJson;
    FOnChange, FOnSelect, FOnTool, FOnZoom: TNotifyEvent;
    FOnStep: TImageStepEvent;
    FOnProblem: TGetStrProc;
    procedure Changed;
    procedure ChangeStep(const Text: string; Commands: TJson);
    procedure DropLive;
    procedure DrawCrop(Canvas: TSlideCanvas);
    procedure DrawFaces(Canvas: TSlideCanvas);
    procedure DrawMarks(Canvas: TSlideCanvas);
    procedure FinderTick(Sender: TObject);
    procedure FinishFinder;
    procedure FreeOldFinders;
    function FitScale: Double;
    function GetHeight: Integer;
    function GetWidth: Integer;
    function GetModified: Boolean;
    function HandleAt(X, Y: Integer): string;
    function LevelFor(PointScale: Double): Integer;
    function GetIsTrying: Boolean;
    function IsStrokeTool: Boolean;
    function StrokeColor: TSlideColor;
    function StrokeWidth: Double;
    procedure KeepLive;
    procedure ShowLive(const Note: TImageNote; Layer: Integer);
    procedure StartTyping(const Note: TImageNote; Layer: Integer);
    procedure LimitWindow;
    procedure MakeWindow(const Seen: TRect; Density: Integer);
    procedure MemoChange(Sender: TObject);
    procedure MemoExit(Sender: TObject);
    procedure MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    function NewNote(Kind: TNoteKind; const At: TFloatPoint): TImageNote;
    procedure PlaceMemo;
    procedure Problem(E: Exception);
    procedure SetCover(const Value: TFaceCover);
    procedure SetCropRatio(Value: Double);
    procedure SetScale(Value: Double);
    procedure SetShown(const Picture: TBitmapData; Width, Height: Integer);
    procedure SetTool(Value: TImageTool);
    procedure ShowPicture;
    procedure ShowFaces;
    procedure StartOver;
    procedure StopFinder;
    procedure StartSession(ASession: TImageSession);
    procedure StrokeDone;
    procedure ToSelect(Layer: Integer);
    function CursorAt(X, Y: Integer): TCursor;
  protected
    procedure DblClick; override;
    procedure DoExit; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure KeyUp(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseLeave; override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    { A file that cannot be read raises EImageError and leaves the picture as it is. }
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromBytes(const Data: TBytes);
    { A new picture that is not saved anywhere }
    procedure LoadFromBitmap(const Picture: TBitmapData);
    { The choice is kept for the next time. The size of a photo and the place where it was taken do
      not come back then. Writes to a file next to it first. }
    procedure SaveToFile(const FileName: string; const Choice: TImageSaveChoice);
    { The same choice gives the same file at once. }
    function Encoded(const Choice: TImageSaveChoice): TFittedImage;
    { The way it was saved last, or as good as possible }
    function UsualChoice: TImageSaveChoice;
    function IsOpaque: Boolean;
    function ToPng: TBytes;
    procedure CopyToClipboard;
    { Draws all of it into a rectangle of any canvas }
    procedure DrawTo(ACanvas: TCanvas; const Place: TRect);

    { One step. Takes the list over. }
    function Apply(Commands: TJson): Boolean; overload;
    function Apply(const Commands: string): Boolean; overload;
    { Shows what the commands would do. Nothing ends it. Takes the list over. }
    procedure TryOut(Commands: TJson);
    procedure ApplyTrial;
    { False when there was nothing that was only tried out }
    function DropTrial: Boolean;
    procedure CropNow;
    { Applies all that is seen but not in the picture yet }
    procedure Settle;
    procedure EditFirstFrame;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    procedure Undo;
    procedure Redo;
    procedure Escape;

    procedure EditText;
    procedure EndEdit;
    procedure DeleteSelected;
    { False when no note is selected }
    function SelectedNote(out Note: TImageNote): Boolean;
    { What the next note will look like, or how the selected one does }
    function NoteStyle: TNoteStyle;
    { With IsDone False, a slider is still being moved. }
    procedure SetStyle(const Style: TNoteStyle; IsDone: Boolean = True);
    procedure SetNumber(Value: Integer);
    { The kind that the panel is about, also without a tool. False when it is about none. }
    function NoteTool(out Kind: TImageTool): Boolean;

    { Waits until the faces are found }
    procedure WaitForFaces;
    procedure SetFaces(const Marks: TFaceMarks);
    { Takes the tool for them with faces that were found before }
    procedure MarkFaces(const Marks: TFaceMarks);
    procedure ToggleFace(Index: Integer);
    procedure CoverAll(Covered: Boolean);
    procedure CoverFaces;

    procedure Zoom(Factor: Double; X, Y: Integer);
    procedure ZoomToFit;
    function ToPicture(X, Y: Double): TFloatPoint;
    function ToView(const P: TFloatPoint): TPoint;
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
    { The colors of a point of the screen as they were painted last, for tests }
    function PaintedAt(X, Y: Integer): TColor;

    property Action: TImageAction read FAction;
    property BlockSize: Integer read FBlockSize write FBlockSize;
    property BrushWidth: Integer read FBrushWidth write FBrushWidth;
    property MosaicBrush: Boolean read FMosaicBrush write FMosaicBrush;
    property Cover: TFaceCover read FCover write SetCover;
    property CropBox: TImageCropBox read FCrop;
    { Width divided by height, or 0 }
    property CropRatio: Double read FCropRatio write SetCropRatio;
    property Faces: TFaceMarks read FFaces;
    { False while they are looked for }
    property KnowsFaces: Boolean read FKnowsFaces;
    { The file is one that this page has written, so that no other frames are in it }
    property IsSavedHere: Boolean read FHasChoice;
    { A moving picture is only looked at. }
    property IsWatched: Boolean read FIsWatched;
    property IsTyping: Boolean read FIsTyping;
    property IsTrying: Boolean read GetIsTrying;
    property Memo: TMemo read FMemo;
    property Modified: Boolean read GetModified;
    { Another one after each file that was opened, and after each step }
    property PictureNumber: Integer read FPictureNumber;
    { 1 is a point of the screen for each point of the picture. }
    property Scale: Double read FScale write SetScale;
    { The layer, or 0 }
    property Selected: Integer read FSelected;
    property Session: TImageSession read FSession;
    property SizeBytes: Int64 read FSizeBytes;
    property Tool: TImageTool read FTool write SetTool;
    property PictureWidth: Integer read GetWidth;
    property PictureHeight: Integer read GetHeight;
  published
    property Align;
    property Anchors;
    property Enabled;
    { Gives the page round corners and a thin frame. This is the color around them. }
    property OutsideColor: TColor read FOutsideColor write FOutsideColor default clNone;
    property PopupMenu;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The picture has changed, or what is tried out }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { An edit was refused. The text is for the user. }
    property OnProblem: TGetStrProc read FOnProblem write FOnProblem;
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
    { To the picture before or after in the folder }
    property OnStep: TImageStepEvent read FOnStep write FOnStep;
    { Another tool, the faces were found, or the frame for cropping moves }
    property OnTool: TNotifyEvent read FOnTool write FOnTool;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

const
  DrawTools = [itText, itArrow, itBox, itNumber, itPen, itMarker];

function CropBoxOf(X, Y, Width, Height: Double): TImageCropBox;
{ The largest frame with this ratio in the middle. 0 leaves it as it is. }
function FitCropRatio(const Within: TImageCropBox; Ratio: Double): TImageCropBox;
{ Handle is "nw" and the like, or "move". }
function DraggedCrop(const Start: TImageCropBox; const Handle: string; DX, DY: Double; Width,
  Height: Integer; Ratio: Double): TImageCropBox;
{ Whole points inside the picture, at least one each way }
function WholeCrop(const Box: TImageCropBox; Width, Height: Integer): TImageRect;
{ Between two corners, cut to the picture. False when nothing is inside. }
function BoxBetween(const A, B: TFloatPoint; Width, Height: Integer; out Box: TImageRect): Boolean;
{ What went wrong, for the user }
function ImageProblem(E: Exception): string;
{ JPEG, PNG and WebP can be written. }
function CanWriteImage(Format: TImageFormat): Boolean;

implementation

uses
  StrUtils, System.UITypes, Vcl.Clipbrd, Office.Ui, Office.Slide.Picture, Office.FieldUndo;

const
  { Enough for a sharp picture on a large screen, and still quick }
  TrialSide = 1600;
  Margin = 24;
  MostScale = 32;
  LeastScale = 0.05;
  { Points of the screen around a thin line that count as a hit }
  HitSlack = 6;
  ClickSlack = 3;
  { From here on, the points of the picture are squares. }
  SquareScale = 3;
  Checks = 8;
  Handles: array[0..7] of string = ('nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w');
{$ifdef DARWIN}
  { The screens of Macs have four points for one. }
  Density = 2;
{$else}
  Density = 1;
{$endif}
  NoteOfTool: array[itText..itNumber] of TNoteKind = (nkText, nkArrow, nkBox, nkNumber);
  ToolOfNote: array[TNoteKind] of TImageTool = (itText, itArrow, itBox, itNumber);

{ The frame }

{ Min and Max round to a Single when one of the numbers is a whole one. }
function Lesser(A, B: Double): Double;
begin
  Result := B;
  if A < B then
    Result := A;
end;

function Between(Value, Low, High: Double): Double;
begin
  Result := Lesser(Value, High);
  if Value < Low then
    Result := Low;
end;

function CropBoxOf(X, Y, Width, Height: Double): TImageCropBox;
begin
  Result.X := X;
  Result.Y := Y;
  Result.Width := Width;
  Result.Height := Height;
end;

function FitCropRatio(const Within: TImageCropBox; Ratio: Double): TImageCropBox;
begin
  if Ratio <= 0 then Exit(Within);
  Result.Width := Lesser(Within.Width, Within.Height * Ratio);
  Result.Height := Result.Width / Ratio;
  Result.X := Within.X + (Within.Width - Result.Width) / 2;
  Result.Y := Within.Y + (Within.Height - Result.Height) / 2;
end;

function DraggedCrop(const Start: TImageCropBox; const Handle: string; DX, DY: Double; Width,
  Height: Integer; Ratio: Double): TImageCropBox;
var
  Left, Top, Right, Bottom, W: Double;
  FromLeft, FromTop: Boolean;

  function Side(const Name: string): Boolean;
  begin
    Result := Pos(Name, Handle) > 0;
  end;

begin
  if Handle = 'move' then
  begin
    Result := Start;
    Result.X := Between(Start.X + DX, 0, Width - Start.Width);
    Result.Y := Between(Start.Y + DY, 0, Height - Start.Height);
    Exit;
  end;
  Left := Start.X;
  Top := Start.Y;
  Right := Left + Start.Width;
  Bottom := Top + Start.Height;
  if Side('w') then
    Left := Between(Left + DX, 0, Right - 1);
  if Side('e') then
    Right := Between(Right + DX, Left + 1, Width);
  if Side('n') then
    Top := Between(Top + DY, 0, Bottom - 1);
  if Side('s') then
    Bottom := Between(Bottom + DY, Top + 1, Height);
  if Ratio <= 0 then
    Exit(CropBoxOf(Left, Top, Right - Left, Bottom - Top));
  { The side across from the handle stays. The frame may grow until it meets the edge. }
  FromLeft := not Side('w');
  FromTop := not Side('n');
  W := (Bottom - Top) * Ratio;
  if Side('e') or Side('w') then
    W := Right - Left;
  if FromLeft then
    W := Lesser(W, Width - Left)
  else
    W := Lesser(W, Right);
  if FromTop then
    W := Lesser(W, (Height - Top) * Ratio)
  else
    W := Lesser(W, Bottom * Ratio);
  Result := CropBoxOf(Left, Top, W, W / Ratio);
  if not FromLeft then
    Result.X := Right - W;
  if not FromTop then
    Result.Y := Bottom - W / Ratio;
end;

function WholeCrop(const Box: TImageCropBox; Width, Height: Integer): TImageRect;
begin
  Result.X := EnsureRange(RoundAway(Box.X), 0, Width - 1);
  Result.Y := EnsureRange(RoundAway(Box.Y), 0, Height - 1);
  Result.Width := EnsureRange(RoundAway(Box.X + Box.Width) - Result.X, 1, Width - Result.X);
  Result.Height := EnsureRange(RoundAway(Box.Y + Box.Height) - Result.Y, 1, Height - Result.Y);
end;

function BoxBetween(const A, B: TFloatPoint; Width, Height: Integer; out Box: TImageRect): Boolean;
var
  Left, Top, W, H: Double;
begin
  Left := Between(Lesser(A.X, B.X), 0, Width);
  Top := Between(Lesser(A.Y, B.Y), 0, Height);
  W := Between(-Lesser(-A.X, -B.X), 0, Width) - Left;
  H := Between(-Lesser(-A.Y, -B.Y), 0, Height) - Top;
  Result := (W >= 1) and (H >= 1);
  if Result then
    Box := WholeCrop(CropBoxOf(Left, Top, W, H), Width, Height);
end;

function ImageProblem(E: Exception): string;
begin
  Result := E.Message;
  if E is EOutOfMemory then
    Result := '이미지가 너무 커서 처리할 수 없습니다.';
  if not (E is EImageError) then Exit;
  case EImageError(E).Code of
    ieUnsupportedFormat: Result := 'PNG, JPEG, WebP, GIF, BMP 이미지가 아닙니다.';
    ieDamaged: Result := '파일이 손상되어 읽을 수 없습니다.';
    ieOutOfMemory: Result := '이미지가 너무 커서 처리할 수 없습니다.';
    ieCannotFit: Result := '이 용량까지 줄일 수 없습니다. 더 큰 값을 넣으세요.';
  else
    Result := '이미지를 고치지 못했습니다.';
  end;
end;

function CanWriteImage(Format: TImageFormat): Boolean;
begin
  Result := Format in [ifPng, ifJpeg, ifWebp];
end;

{ TFaceFinder }

constructor TFaceFinder.Create(const APicture: TBitmapData);
begin
  FPicture := APicture;
  inherited Create(False);
end;

procedure TFaceFinder.Execute;
begin
  try
    FFaces := FindFaces(FPicture);
  except
    on E: Exception do
      FProblem := E.Message;
  end;
end;

{ TImageView }

constructor TImageView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FFitting := True;
  FOutsideColor := clNone;
  FBlockSize := 16;
  FBrushWidth := 40;
  FCover := Default(TFaceCover);
  FWindow := TBitmap.Create;
  FWindow.PixelFormat := pf32bit;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FMemo := TMemo.Create(Self);
  FMemo.Visible := False;
  FMemo.ParentFont := False;
  FMemo.TabStop := False;
  FMemo.WantReturns := True;
  FMemo.WordWrap := False;
  FMemo.BorderStyle := bsNone;
  FMemo.OnExit := MemoExit;
  FMemo.OnChange := MemoChange;
  FMemo.OnKeyDown := MemoKeyDown;
  InsertInternal(FMemo);
  FOldFinders := TObjectList.Create;
  FFinderTimer := TTimer.Create(Self);
  FFinderTimer.Enabled := False;
  FFinderTimer.Interval := 60;
  FFinderTimer.OnTimer := FinderTick;
  SetBounds(0, 0, 480, 320);
end;

destructor TImageView.Destroy;
begin
  StopFinder;
  { The memo tells that it is left when it goes. }
  if FMemo <> nil then
  begin
    FMemo.OnExit := nil;
    FMemo.OnChange := nil;
  end;
  inherited Destroy;
  FTrial.Free;
  FSession.Free;
  FWindow.Free;
  { This waits for those that still search. }
  FOldFinders.Free;
end;

{ Files }

procedure TImageView.StartSession(ASession: TImageSession);
begin
  StopFinder;
  if FIsTyping then
    DropLive;
  FSession.Free;
  FSession := ASession;
  FreeAndNil(FTrial);
  FFaces := nil;
  FKnowsFaces := False;
  FAction := iaNone;
  FHasLive := False;
  FLiveLayer := 0;
  FHasRegion := False;
  FHasChoice := False;
  FEncodedKey := '';
  FEncoded.Data := nil;
  FIsWatched := FSession.Source.IsAnimated;
  FTool := itLook;
  FSelected := 0;
  FInkStyle := FirstNoteStyle(PictureWidth, PictureHeight);
  FMarkerStyle := FirstMarkerStyle(PictureWidth, PictureHeight);
  FBlockSize := Max(8, RoundAway(Max(PictureWidth, PictureHeight) / 60));
  FBrushWidth := Max(6, RoundAway(Max(PictureWidth, PictureHeight) / 50));
  FFitting := True;
  ShowPicture;
  if Assigned(FOnTool) then
    FOnTool(Self);
  Changed;
end;

procedure TImageView.LoadFromBytes(const Data: TBytes);
var
  Fresh: TImageSession;
begin
  Fresh := TImageSession.Open(Data);
  FSizeBytes := Length(Data);
  FSavedHead := Fresh.Head;
  StartSession(Fresh);
end;

procedure TImageView.LoadFromFile(const FileName: string);
var
  Stream: TFileStream;
  Data: TBytes;
begin
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Data, Stream.Size);
    if Data <> nil then
      Stream.ReadBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
  LoadFromBytes(Data);
end;

procedure TImageView.LoadFromBitmap(const Picture: TBitmapData);
var
  Fresh: TImageSession;
begin
  Fresh := TImageSession.CreateFrom(Picture);
  FSizeBytes := 0;
  { No state has this number. }
  FSavedHead := -1;
  StartSession(Fresh);
end;

function TImageView.UsualChoice: TImageSaveChoice;
begin
  if FHasChoice then
    Exit(FKeptChoice);
  Result.Format := ifPng;
  Result.Quality := 92;
  Result.MostBytes := 0;
  Result.KeepsMetadata := True;
end;

function TImageView.Encoded(const Choice: TImageSaveChoice): TFittedImage;
var
  Key: string;
begin
  Key := Format('%d %d %d %d %d %d', [FPictureNumber, FSession.Head, Ord(Choice.Format),
    Choice.Quality, Choice.MostBytes, Ord(Choice.KeepsMetadata)]);
  if Key <> FEncodedKey then
  begin
    FEncodedKey := '';
    if Choice.MostBytes > 0 then
      FEncoded := FSession.EncodeWithin(Choice.Format, Choice.MostBytes, Choice.KeepsMetadata)
    else
    begin
      FEncoded.Data := FSession.Encode(Choice.Format, Choice.Quality, Choice.KeepsMetadata);
      FEncoded.Width := PictureWidth;
      FEncoded.Height := PictureHeight;
    end;
    FEncodedKey := Key;
  end;
  Result := FEncoded;
end;

procedure TImageView.SaveToFile(const FileName: string; const Choice: TImageSaveChoice);
var
  Made: TFittedImage;
  Stream: TFileStream;
  Partial: string;
begin
  Settle;
  Made := Encoded(Choice);
  Partial := FileName + '.part';
  try
    Stream := TFileStream.Create(Partial, fmCreate);
    try
      Stream.WriteBuffer(Made.Data[0], Length(Made.Data));
    finally
      Stream.Free;
    end;
    if not RenameFile(Partial, FileName) then
      raise EFCreateError.CreateFmt('Cannot write %s', [FileName]);
  except
    SysUtils.DeleteFile(Partial);
    raise;
  end;
  FSizeBytes := Length(Made.Data);
  FSavedHead := FSession.Head;
  FKeptChoice := Choice;
  FHasChoice := True;
  { It can be large. }
  FEncodedKey := '';
  FEncoded.Data := nil;
  Changed;
end;

function TImageView.IsOpaque: Boolean;
begin
  Result := FSession.Composite.IsOpaque;
end;

function TImageView.ToPng: TBytes;
begin
  Settle;
  Result := FSession.Encode(ifPng, 100, False);
end;

procedure TImageView.CopyToClipboard;
begin
  Clipboard.SetPicture(ToPng);
end;

{ The state }

function TImageView.GetWidth: Integer;
begin
  Result := 1;
  if FSession <> nil then
    Result := FSession.Document.Width;
end;

function TImageView.GetHeight: Integer;
begin
  Result := 1;
  if FSession <> nil then
    Result := FSession.Document.Height;
end;

{ Covers that are seen look done. To leave without them would give the faces away. }
function TImageView.GetModified: Boolean;
begin
  Result := (FSession <> nil) and ((FSession.Head <> FSavedHead) or (FTool = itFaces) and
    (CoveredCount(FFaces) > 0) or FIsTyping and FMemo.Modified);
end;

function TImageView.GetIsTrying: Boolean;
begin
  Result := (FTrial <> nil) and not FHasLive;
end;

procedure TImageView.Changed;
begin
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TImageView.Problem(E: Exception);
begin
  if Assigned(FOnProblem) then
    FOnProblem(ImageProblem(E));
end;

procedure TImageView.SetShown(const Picture: TBitmapData; Width, Height: Integer);
var
  IsOther: Boolean;
begin
  IsOther := (Width <> FShownWidth) or (Height <> FShownHeight);
  SetLength(FLevels, 1);
  FLevels[0] := Picture;
  FShownWidth := Width;
  FShownHeight := Height;
  FWindowKey := '';
  if IsOther and FFitting then
    ZoomToFit
  else
    LimitWindow;
  Invalidate;
end;

procedure TImageView.ShowPicture;
begin
  Inc(FPictureNumber);
  SetShown(FSession.Composite, PictureWidth, PictureHeight);
end;

{ Runs one step. When the size of the picture is another one then, all of it is shown again. }
procedure TImageView.ChangeStep(const Text: string; Commands: TJson);
var
  Width, Height: Integer;
begin
  Width := PictureWidth;
  Height := PictureHeight;
  FreeAndNil(FTrial);
  try
    FSession.Apply(Text, Commands);
  except
    on E: Exception do
    begin
      ShowPicture;
      Changed;
      Problem(E);
      raise EAbort.Create('');
    end;
  end;
  if (Width <> PictureWidth) or (Height <> PictureHeight) then
    StartOver;
  ShowPicture;
end;

procedure TImageView.StartOver;
begin
  FFitting := True;
  FCropRatio := 0;
  FCrop := CropBoxOf(0, 0, PictureWidth, PictureHeight);
end;

function TImageView.Apply(Commands: TJson): Boolean;
begin
  if FIsWatched then
  begin
    Commands.Free;
    Exit(False);
  end;
  ToSelect(0);
  try
    ChangeStep('', Commands);
    Result := True;
  except
    on EAbort do
      Result := False;
  end;
  Changed;
end;

function TImageView.Apply(const Commands: string): Boolean;
begin
  Result := Apply(TJson.Parse(Commands));
end;

procedure TImageView.TryOut(Commands: TJson);
var
  Small: TBitmapData;
  Shrunk: Double;
begin
  if (Commands <> nil) and (Commands.Count = 0) then
    FreeAndNil(Commands);
  if (Commands = nil) and (FTrial = nil) then Exit;
  if FTrial <> Commands then
    FTrial.Free;
  FTrial := Commands;
  if Commands = nil then
    SetShown(FSession.Composite, PictureWidth, PictureHeight)
  else
    try
      Small := FSession.Preview(Commands, TrialSide);
      Shrunk := Min(1.0, TrialSide / Max(PictureWidth, PictureHeight));
      SetShown(Small, RoundAway(Small.Width / Shrunk), RoundAway(Small.Height / Shrunk));
    except
      on E: Exception do
      begin
        FreeAndNil(FTrial);
        SetShown(FSession.Composite, PictureWidth, PictureHeight);
        Problem(E);
      end;
    end;
end;

procedure TImageView.ApplyTrial;
var
  Commands: TJson;
begin
  if not IsTrying then Exit;
  Commands := FTrial;
  FTrial := nil;
  Apply(Commands);
end;

function TImageView.DropTrial: Boolean;
begin
  if (FTool = itFaces) and (FFaces <> nil) then
  begin
    FFaces := nil;
    Tool := itLook;
    Exit(True);
  end;
  Result := IsTrying;
  if not Result then Exit;
  TryOut(nil);
  { The panel starts anew. }
  Inc(FPictureNumber);
  Changed;
end;

procedure TImageView.Settle;
begin
  if FSession = nil then Exit;
  EndEdit;
  if FTool = itFaces then
  begin
    { What is still looked for is not waited for. }
    if CoveredCount(FFaces) > 0 then
      CoverFaces;
  end;
  if IsTrying then
    ApplyTrial;
  { A note that is being dragged }
  if FHasLive then
    KeepLive;
end;

procedure TImageView.EditFirstFrame;
begin
  FIsWatched := False;
  Changed;
end;

function TImageView.CanUndo: Boolean;
begin
  Result := (FSession <> nil) and ((FSession.Position > 0) or IsTrying or (FTool = itFaces) and
    (FFaces <> nil));
end;

function TImageView.CanRedo: Boolean;
begin
  Result := (FSession <> nil) and (FSession.Position < FSession.StepCount);
end;

procedure TImageView.Undo;
var
  Width, Height: Integer;
begin
  if (FSession = nil) or FHasLive or DropTrial then Exit;
  Width := PictureWidth;
  Height := PictureHeight;
  ToSelect(0);
  if not FSession.Undo then Exit;
  if (Width <> PictureWidth) or (Height <> PictureHeight) then
    StartOver;
  ShowPicture;
  Changed;
end;

procedure TImageView.Redo;
var
  Width, Height: Integer;
begin
  if (FSession = nil) or FHasLive or DropTrial then Exit;
  Width := PictureWidth;
  Height := PictureHeight;
  ToSelect(0);
  if not FSession.Redo then Exit;
  if (Width <> PictureWidth) or (Height <> PictureHeight) then
    StartOver;
  ShowPicture;
  Changed;
end;

{ Drops what is not done yet, then the selection, then the tool }
procedure TImageView.Escape;
begin
  if DropTrial then Exit;
  if FSelected <> 0 then
    ToSelect(0)
  else
    Tool := itLook;
end;

{ Tools }

procedure TImageView.SetTool(Value: TImageTool);
begin
  if (FSession = nil) or (Value = FTool) or FIsWatched and not (Value in [itLook, itInfo]) then Exit;
  Settle;
  if FTool = itFaces then
  begin
    StopFinder;
    FFaces := nil;
  end;
  if Value <> itLook then
    ToSelect(0);
  FTool := Value;
  FHasTip := False;
  if Value = itCrop then
  begin
    FCropRatio := 0;
    FCrop := CropBoxOf(0, 0, PictureWidth, PictureHeight);
  end;
  if Value = itFaces then
  begin
    FKnowsFaces := False;
    FFinderHead := FSession.Head;
    FFinder := TFaceFinder.Create(FSession.Composite);
    FFinderTimer.Enabled := True;
  end;
  SetShown(FSession.Composite, PictureWidth, PictureHeight);
  if Assigned(FOnTool) then
    FOnTool(Self);
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TImageView.StopFinder;
begin
  FFinderTimer.Enabled := False;
  if FFinder = nil then Exit;
  { It cannot be stopped in the middle. }
  FOldFinders.Add(FFinder);
  FFinder := nil;
  FreeOldFinders;
end;

procedure TImageView.FreeOldFinders;
var
  I: Integer;
begin
  for I := FOldFinders.Count - 1 downto 0 do
    if TFaceFinder(FOldFinders[I]).Finished then
      FOldFinders.Delete(I);
end;

procedure TImageView.FinderTick(Sender: TObject);
begin
  FreeOldFinders;
  if (FFinder <> nil) and FFinder.Finished then
    FinishFinder;
end;

procedure TImageView.WaitForFaces;
begin
  if FFinder <> nil then
    FinishFinder;
end;

procedure TImageView.FinishFinder;
var
  Faces: TImageFaces;
  Why: string;
begin
  FFinderTimer.Enabled := False;
  FFinder.WaitFor;
  Faces := FFinder.Faces;
  Why := FFinder.Problem;
  FreeAndNil(FFinder);
  if (FTool <> itFaces) or (FSession.Head <> FFinderHead) then Exit;
  if (Why <> '') and Assigned(FOnProblem) then
    FOnProblem('얼굴을 찾지 못했습니다. 가릴 곳이 있으면 끌어서 표시하세요.');
  FKnowsFaces := True;
  SetFaces(MarksOfFaces(Faces, PictureWidth, PictureHeight));
end;

procedure TImageView.MarkFaces(const Marks: TFaceMarks);
begin
  Settle;
  FTool := itFaces;
  FKnowsFaces := True;
  SetFaces(Marks);
end;

procedure TImageView.SetFaces(const Marks: TFaceMarks);
begin
  FFaces := Marks;
  ShowFaces;
  if Assigned(FOnTool) then
    FOnTool(Self);
  Changed;
end;

procedure TImageView.ShowFaces;
var
  Small: TBitmapData;
  Shrunk: Double;
begin
  Shrunk := Min(1.0, TrialSide / Max(PictureWidth, PictureHeight));
  Small := FSession.Preview(nil, TrialSide);
  CoverPicture(Small, FFaces, FCover, Shrunk);
  if CoveredCount(FFaces) = 0 then
    SetShown(FSession.Composite, PictureWidth, PictureHeight)
  else
    SetShown(Small, PictureWidth, PictureHeight);
end;

procedure TImageView.SetCover(const Value: TFaceCover);
begin
  FCover := Value;
  if (FTool = itFaces) and FKnowsFaces then
    ShowFaces;
  if Assigned(FOnTool) then
    FOnTool(Self);
end;

procedure TImageView.ToggleFace(Index: Integer);
begin
  if (Index < 0) or (Index > High(FFaces)) then Exit;
  FFaces := Copy(FFaces);
  FFaces[Index].IsCovered := not FFaces[Index].IsCovered;
  SetFaces(FFaces);
end;

procedure TImageView.CoverAll(Covered: Boolean);
var
  I: Integer;
begin
  FFaces := Copy(FFaces);
  for I := 0 to High(FFaces) do
    FFaces[I].IsCovered := Covered;
  SetFaces(FFaces);
end;

procedure TImageView.CoverFaces;
var
  Commands: TJson;
begin
  Commands := CoverCommands(FSession, FFaces, FCover);
  FFaces := nil;
  StopFinder;
  FTool := itLook;
  if Commands.Count > 0 then
    Apply(Commands)
  else
    Commands.Free;
  if Assigned(FOnTool) then
    FOnTool(Self);
end;

procedure TImageView.SetCropRatio(Value: Double);
begin
  FCropRatio := Value;
  FCrop := FitCropRatio(CropBoxOf(0, 0, PictureWidth, PictureHeight), Value);
  Invalidate;
  if Assigned(FOnTool) then
    FOnTool(Self);
end;

procedure TImageView.CropNow;
var
  Area: TImageRect;
begin
  if FTool <> itCrop then Exit;
  Area := WholeCrop(FCrop, PictureWidth, PictureHeight);
  Tool := itLook;
  if (Area.Width <> PictureWidth) or (Area.Height <> PictureHeight) then
    Apply(Format('[{"op":"crop","x":%d,"y":%d,"width":%d,"height":%d}]', [Area.X, Area.Y,
      Area.Width, Area.Height]));
end;

{ Notes }

procedure TImageView.ToSelect(Layer: Integer);
begin
  if Layer = FSelected then Exit;
  FSelected := Layer;
  Invalidate;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

function TImageView.SelectedNote(out Note: TImageNote): Boolean;
var
  I: Integer;
begin
  if FHasLive then
  begin
    Note := FLive;
    Exit(True);
  end;
  Result := False;
  if (FSession <> nil) and (FSelected <> 0) then
    for I := 0 to High(FSession.Document.Layers) do
      if FSession.Document.Layers[I].Id = FSelected then
        Exit(NoteOfLayer(FSession.Document.Layers[I], Note));
end;

function TImageView.NoteTool(out Kind: TImageTool): Boolean;
var
  Note: TImageNote;
begin
  Result := SelectedNote(Note);
  if Result then
    Kind := ToolOfNote[Note.Kind]
  else
  begin
    Kind := FTool;
    Result := FTool in DrawTools;
  end;
end;

function TImageView.NoteStyle: TNoteStyle;
var
  Note: TImageNote;
begin
  Result := FInkStyle;
  if SelectedNote(Note) then
    Result := StyleOfNote(Note, FInkStyle)
  else if FTool = itMarker then
    Result := FMarkerStyle;
end;

{ Shows a note as it would be. The layer that it stands for is hidden for so long. }
procedure TImageView.ShowLive(const Note: TImageNote; Layer: Integer);
begin
  if (FLiveLayer <> Layer) or not FHasLive and (Layer <> 0) then
  begin
    if Layer = 0 then
      TryOut(nil)
    else
      TryOut(TJson.Parse(Format('[{"op":"updateLayer","layer":%d,"visible":false}]', [Layer])));
  end;
  FHasLive := True;
  FLiveLayer := Layer;
  FLive := Note;
  Invalidate;
end;

procedure TImageView.DropLive;
begin
  FHasLive := False;
  FLiveLayer := 0;
  FIsTyping := False;
  FMemo.Visible := False;
  if FTrial <> nil then
    TryOut(nil);
  Invalidate;
end;

{ Makes the live note a layer: one step, or none when nothing has changed }
procedure TImageView.KeepLive;
var
  Note, Before: TImageNote;
  Layer, I: Integer;
begin
  if not FHasLive then Exit;
  Note := FLive;
  Layer := FLiveLayer;
  if (Note.Kind = nkText) and (Trim(Note.Text) = '') then
  begin
    DropLive;
    if Layer <> 0 then
    begin
      ToSelect(0);
      Apply(Format('[{"op":"deleteLayer","layer":%d}]', [Layer]));
    end;
    Exit;
  end;
  if Layer <> 0 then
    for I := 0 to High(FSession.Document.Layers) do
      if (FSession.Document.Layers[I].Id = Layer) and
        NoteOfLayer(FSession.Document.Layers[I], Before) and SameNote(Before, Note) then
      begin
        DropLive;
        Exit;
      end;
  FHasLive := False;
  FLiveLayer := 0;
  FIsTyping := False;
  FMemo.Visible := False;
  try
    ChangeStep('note', NoteCommands(FSession, Note, Layer));
    if Layer = 0 then
      Layer := FSession.Document.Layers[High(FSession.Document.Layers)].Id;
    FSelected := Layer;
  except
    on EAbort do
      FSelected := 0;
  end;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
  Changed;
end;

procedure TImageView.SetStyle(const Style: TNoteStyle; IsDone: Boolean);
var
  Note: TImageNote;
begin
  if not SelectedNote(Note) then
  begin
    if FTool = itMarker then
      FMarkerStyle := Style
    else
      FInkStyle := Style;
    Invalidate;
    Exit;
  end;
  FInkStyle := Style;
  SetNoteStyle(Note, Style);
  if FHasLive then
    FLive := Note
  else
    ShowLive(Note, FSelected);
  if FIsTyping then
    PlaceMemo
  else if IsDone then
    KeepLive;
  Invalidate;
end;

procedure TImageView.SetNumber(Value: Integer);
var
  Note: TImageNote;
begin
  if not SelectedNote(Note) or (Note.Kind <> nkNumber) then Exit;
  Note.Value := EnsureRange(Value, 1, MostNumber);
  ShowLive(Note, FSelected);
  KeepLive;
end;

procedure TImageView.DeleteSelected;
var
  Layer: Integer;
  Note: TImageNote;
begin
  if FHasLive or not SelectedNote(Note) then Exit;
  Layer := FSelected;
  Apply(Format('[{"op":"deleteLayer","layer":%d}]', [Layer]));
end;

function TImageView.NewNote(Kind: TNoteKind; const At: TFloatPoint): TImageNote;
begin
  Result := Default(TImageNote);
  Result.Kind := Kind;
  Result.At := At;
  Result.Finish := At;
  if Kind = nkNumber then
    Result.Value := NextNumber(FSession.Document);
  SetNoteStyle(Result, FInkStyle);
end;

procedure TImageView.EditText;
var
  Note: TImageNote;
begin
  if FIsTyping or not SelectedNote(Note) or (Note.Kind <> nkText) then Exit;
  StartTyping(Note, FSelected);
end;

procedure TImageView.StartTyping(const Note: TImageNote; Layer: Integer);
begin
  ShowLive(Note, Layer);
  FIsTyping := True;
  FMemo.OnChange := nil;
  SetFieldText(FMemo, Note.Text);
  FMemo.Modified := False;
  FMemo.OnChange := MemoChange;
  PlaceMemo;
  FMemo.Visible := True;
  if HandleAllocated and FMemo.CanFocus then
    FMemo.SetFocus;
  FMemo.SelectAll;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

procedure TImageView.PlaceMemo;
var
  Box: TImageRect;
  Place: TPoint;

  function ColorOf(const Text: string): TColor;
  var
    Ink: TSlideColor;
  begin
    Ink := InkOf(Text);
    Result := RGB(Ink shr 16 and 255, Ink shr 8 and 255, Ink and 255);
  end;

begin
  if not FIsTyping then Exit;
  Box := NoteBounds(FLive);
  FMemo.Font.Name := NoteFont;
  { Letters that are too small to read are not typed that small. }
  FMemo.Font.Height := -EnsureRange(Round(FLive.Size * FScale), 12, 160);
  FMemo.Font.Style := [];
  if FLive.Bold then
    FMemo.Font.Style := [fsBold];
  FMemo.Font.Color := ColorOf(FLive.Color);
  if FLive.Plate <> '' then
    FMemo.Color := ColorOf(FLive.Plate)
  else if InkOf(FLive.Color) and $C0C0C0 = $C0C0C0 then
    FMemo.Color := UiSecondary
  else
    FMemo.Color := clWhite;
  Place := ToView(FloatPoint(Box.X, Box.Y));
  { With room for the letter that is typed next }
  FMemo.SetBounds(Place.X, Place.Y, Max(60, Round((Box.Width + FLive.Size) * FScale)),
    Max(-FMemo.Font.Height * 3 div 2 + 4, Round(Box.Height * FScale)));
end;

procedure TImageView.MemoChange(Sender: TObject);
begin
  if not FIsTyping then Exit;
  FLive.Text := StringReplace(StringReplace(FMemo.Text, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
  PlaceMemo;
end;

procedure TImageView.EndEdit;
begin
  if not FIsTyping or FEndingEdit then Exit;
  FEndingEdit := True;
  try
    MemoChange(FMemo);
    if HandleAllocated and FMemo.Focused and CanFocus then
      SetFocus;
    KeepLive;
  finally
    FEndingEdit := False;
  end;
end;

procedure TImageView.MemoExit(Sender: TObject);
begin
  EndEdit;
end;

{ Escape ends the typing, not the text. }
procedure TImageView.MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Key = vkEscape) or (Key = vkReturn) and (Shift * [ssMeta, ssCtrl] <> []) then
  begin
    Key := 0;
    EndEdit;
  end;
end;

{ The window }

function TImageView.FitScale: Double;
begin
  Result := Min(1.0, Min(Max(1, ClientWidth - Margin * 2) / Max(1, FShownWidth),
    Max(1, ClientHeight - Margin * 2) / Max(1, FShownHeight)));
end;

{ In the middle where the picture is smaller than the window. Else its edges do not leave it. }
procedure TImageView.LimitWindow;

  function Along(At, Size, Room: Double): Double;
  begin
    if Size + Margin * 2 <= Room then
      Result := (Room - Size) / 2
    else
      Result := Min(Margin, Max(Room - Size - Margin, At));
  end;

begin
  if FFitting then
    FScale := FitScale;
  FOffsetX := Along(FOffsetX, FShownWidth * FScale, ClientWidth);
  FOffsetY := Along(FOffsetY, FShownHeight * FScale, ClientHeight);
  PlaceMemo;
end;

procedure TImageView.ZoomToFit;
begin
  FFitting := True;
  LimitWindow;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TImageView.Zoom(Factor: Double; X, Y: Integer);
var
  Next: Double;
begin
  Next := EnsureRange(FScale * Factor, Min(LeastScale, FitScale), MostScale);
  Factor := Next / FScale;
  FScale := Next;
  FFitting := False;
  FOffsetX := X - (X - FOffsetX) * Factor;
  FOffsetY := Y - (Y - FOffsetY) * Factor;
  LimitWindow;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TImageView.SetScale(Value: Double);
begin
  Zoom(Value / FScale, ClientWidth div 2, ClientHeight div 2);
end;

function TImageView.ToPicture(X, Y: Double): TFloatPoint;
begin
  Result := FloatPoint((X - FOffsetX) / FScale, (Y - FOffsetY) / FScale);
end;

function TImageView.ToView(const P: TFloatPoint): TPoint;
begin
  Result := Point(Round(P.X * FScale + FOffsetX), Round(P.Y * FScale + FOffsetY));
end;

procedure TImageView.Resize;
begin
  inherited Resize;
  if FSession = nil then Exit;
  LimitWindow;
  Invalidate;
  if FFitting and Assigned(FOnZoom) then
    FOnZoom(Self);
end;

{ The picture with half as many rows and columns. Clear points do not count for the colors. }
function Halved(const B: TBitmapData): TBitmapData;
var
  X, Y, C, Alpha, Sum, I: Integer;
  P: array[0..3] of PByte;
  Up, Down, Target: PByte;
begin
  Result := NewBitmap(Max(1, B.Width div 2), Max(1, B.Height div 2));
  for Y := 0 to Result.Height - 1 do
  begin
    Up := B.Row(Y * 2);
    Down := B.Row(Min(Y * 2 + 1, B.Height - 1));
    Target := Result.Row(Y);
    for X := 0 to Result.Width - 1 do
    begin
      P[0] := Up + X * 8;
      P[1] := Up + Min(X * 2 + 1, B.Width - 1) * 4;
      P[2] := Down + X * 8;
      P[3] := Down + Min(X * 2 + 1, B.Width - 1) * 4;
      Alpha := P[0][3] + P[1][3] + P[2][3] + P[3][3];
      if Alpha = 1020 then
        for C := 0 to 2 do
          Target[C] := (P[0][C] + P[1][C] + P[2][C] + P[3][C] + 2) shr 2
      else if Alpha > 0 then
        for C := 0 to 2 do
        begin
          Sum := Alpha div 2;
          for I := 0 to 3 do
            Inc(Sum, P[I][C] * P[I][3]);
          Target[C] := Sum div Alpha;
        end;
      Target[3] := (Alpha + 2) shr 2;
      Inc(Target, 4);
    end;
  end;
end;

{ The smallest copy that still has a point for each one of the screen }
function TImageView.LevelFor(PointScale: Double): Integer;
begin
  Result := 0;
  while (PointScale <= 0.5) and (Min(FLevels[Result].Width, FLevels[Result].Height) > 1) do
  begin
    if Result = High(FLevels) then
    begin
      SetLength(FLevels, Result + 2);
      FLevels[Result + 1] := Halved(FLevels[Result]);
    end;
    Inc(Result);
    PointScale := PointScale * 2;
  end;
end;

{ Draws the part of the picture in this rectangle of the control into a bitmap, over gray squares
  where it is clear. Whole numbers with 16 bits behind the point }
procedure TImageView.MakeWindow(const Seen: TRect; Density: Integer);
var
  B: TBitmapData;
  Level, X, Y, W, H, C, Alpha, Ground, SX, SY, FX, FY: Integer;
  StepX, StepY, AtX, AtY: Double;
  Places, Shares: array of Integer;
  IsSquare: Boolean;
  Target, Upper, Lower, P, Q: PByte;
  Key: string;
  V: array[0..3] of Integer;
begin
  Key := Format('%d %d %d %d %d %.9g %.9g %.9g', [Seen.Left, Seen.Top, Seen.Right, Seen.Bottom,
    Density, FScale, FOffsetX, FOffsetY]);
  if Key = FWindowKey then Exit;
  FWindowKey := Key;
  W := (Seen.Right - Seen.Left) * Density;
  H := (Seen.Bottom - Seen.Top) * Density;
  if (FWindow.Width <> W) or (FWindow.Height <> H) then
  begin
    { Nothing of the old points is needed. }
    FWindow.SetSize(0, 0);
    FWindow.SetSize(W, H);
  end;
  StepX := FLevels[0].Width / FShownWidth;
  Level := LevelFor(FScale * Density / StepX);
  B := FLevels[Level];
  IsSquare := FScale * Density / StepX >= SquareScale;
  StepX := B.Width / (FShownWidth * FScale * Density);
  StepY := B.Height / (FShownHeight * FScale * Density);
  SetLength(Places, W);
  SetLength(Shares, W);
  for X := 0 to W - 1 do
  begin
    AtX := (Seen.Left * Density + X + 0.5 - FOffsetX * Density) * StepX;
    if not IsSquare then
      AtX := AtX - 0.5;
    AtX := EnsureRange(AtX, 0, B.Width - 1);
    Places[X] := Trunc(AtX);
    Shares[X] := Trunc((AtX - Places[X]) * 256);
    if IsSquare or (Places[X] = B.Width - 1) then
      Shares[X] := 0;
  end;
  for Y := 0 to H - 1 do
  begin
    AtY := (Seen.Top * Density + Y + 0.5 - FOffsetY * Density) * StepY;
    if not IsSquare then
      AtY := AtY - 0.5;
    AtY := EnsureRange(AtY, 0, B.Height - 1);
    SY := Trunc(AtY);
    FY := Trunc((AtY - SY) * 256);
    if IsSquare or (SY = B.Height - 1) then
      FY := 0;
    Upper := B.Row(SY);
    Lower := Upper;
    if FY > 0 then
      Lower := B.Row(SY + 1);
    Target := FWindow.ScanLine[Y];
    for X := 0 to W - 1 do
    begin
      SX := Places[X];
      FX := Shares[X];
      P := Upper + SX * 4;
      if (FX = 0) and (FY = 0) then
        for C := 0 to 3 do
          V[C] := P[C]
      else
      begin
        Q := Lower + SX * 4;
        if FX = 0 then
          for C := 0 to 3 do
            V[C] := (P[C] * (256 - FY) + Q[C] * FY + 128) shr 8
        else
          for C := 0 to 3 do
            V[C] := ((P[C] * (256 - FX) + P[C + 4] * FX) * (256 - FY) + (Q[C] * (256 - FX) +
              Q[C + 4] * FX) * FY + 32768) shr 16;
      end;
      Alpha := V[3];
      if Alpha < 255 then
      begin
        Ground := 255;
        if Odd((X div Density + Seen.Left) div Checks + (Y div Density + Seen.Top) div Checks) then
          Ground := 220;
        for C := 0 to 2 do
          V[C] := (V[C] * Alpha + Ground * (255 - Alpha) + 127) div 255;
      end;
      { Blue comes first in a bitmap. }
      Target[0] := V[2];
      Target[1] := V[1];
      Target[2] := V[0];
      Target[3] := 255;
      Inc(Target, 4);
    end;
  end;
end;

function TImageView.PaintedAt(X, Y: Integer): TColor;
var
  P: PByte;
  Left, Top: Integer;
begin
  Left := Max(0, Round(FOffsetX));
  Top := Max(0, Round(FOffsetY));
  P := FWindow.ScanLine[(Y - Top) * FWindow.Height div Max(1, Min(ClientHeight,
    Round(FOffsetY + FShownHeight * FScale)) - Top)];
  Inc(P, (X - Left) * FWindow.Width div Max(1, Min(ClientWidth, Round(FOffsetX + FShownWidth *
    FScale)) - Left) * 4);
  Result := RGB(P[2], P[1], P[0]);
end;

function Pen(Color: TSlideColor; Width: Double): TSlidePen;
begin
  Result := Default(TSlidePen);
  Result.Color := Color;
  Result.Width := Width;
end;

procedure TImageView.DrawCrop(Canvas: TSlideCanvas);
var
  Path: TSlidePath;
  X, Y, W, H, HX, HY: Double;
  I: Integer;
begin
  X := FOffsetX + FCrop.X * FScale;
  Y := FOffsetY + FCrop.Y * FScale;
  W := FCrop.Width * FScale;
  H := FCrop.Height * FScale;
  { Four parts around it, as some canvases know no holes }
  Path.Clear;
  Path.Rect(0, 0, ClientWidth, Y);
  Path.Rect(0, Y + H, ClientWidth, ClientHeight - Y - H);
  Path.Rect(0, Y, X, H);
  Path.Rect(X + W, Y, ClientWidth - X - W, H);
  Canvas.FillPath(Path, SolidInk($8C000000));
  Path.Clear;
  Path.Rect(X, Y, W, H);
  Canvas.StrokePath(Path, Pen($FFFFFFFF, 1));
  Path.Clear;
  for I := 1 to 2 do
  begin
    Path.M(X + W * I / 3, Y);
    Path.L(X + W * I / 3, Y + H);
    Path.M(X, Y + H * I / 3);
    Path.L(X + W, Y + H * I / 3);
  end;
  Canvas.StrokePath(Path, Pen($66FFFFFF, 1));
  for I := 0 to High(Handles) do
  begin
    HX := X + W / 2;
    HY := Y + H / 2;
    if Pos('w', Handles[I]) > 0 then
      HX := X
    else if Pos('e', Handles[I]) > 0 then
      HX := X + W;
    if Pos('n', Handles[I]) > 0 then
      HY := Y
    else if Pos('s', Handles[I]) > 0 then
      HY := Y + H;
    Path.Clear;
    Path.RoundRect(HX - 5, HY - 5, 10, 10, 2);
    Canvas.FillPath(Path, SolidInk($FFFFFFFF));
    Canvas.StrokePath(Path, Pen($73000000, 1));
  end;
end;

procedure TImageView.DrawFaces(Canvas: TSlideCanvas);
var
  Mark: TFaceMark;
  Path: TSlidePath;
  Line: TSlidePen;
begin
  for Mark in FFaces do
  begin
    Path.Clear;
    Path.RoundRect(FOffsetX + Mark.Box.X * FScale, FOffsetY + Mark.Box.Y * FScale,
      Mark.Box.Width * FScale, Mark.Box.Height * FScale, 4);
    { The dark edge shows it on a light picture. }
    Line := Pen($73000000, 4);
    if not Mark.IsCovered then
      Line.Width := 2.5;
    if not Mark.IsSure then
    begin
      SetLength(Line.Dash, 2);
      Line.Dash[0] := 6;
      Line.Dash[1] := 4;
    end;
    Canvas.StrokePath(Path, Line);
    Line.Color := $FFFFFFFF;
    Line.Width := 2;
    if not Mark.IsCovered then
      Line.Width := 1;
    Canvas.StrokePath(Path, Line);
  end;
end;

{ What is selected, and the region that is being dragged }
procedure TImageView.DrawMarks(Canvas: TSlideCanvas);
var
  Path: TSlidePath;
  Line: TSlidePen;
  Note: TImageNote;
  Box: TImageRect;
  Place: TPoint;
  I: Integer;
begin
  Line := Pen($FF4338CA, 1);
  SetLength(Line.Dash, 2);
  Line.Dash[0] := 4;
  Line.Dash[1] := 4;
  Path.Clear;
  if FHasRegion then
    Path.Rect(FOffsetX + FRegion.X * FScale, FOffsetY + FRegion.Y * FScale, FRegion.Width * FScale,
      FRegion.Height * FScale);
  if not FIsTyping and ((FSelected <> 0) or FHasLive) and SelectedNote(Note) then
    if Note.Kind in [nkText, nkNumber] then
    begin
      Box := NoteBounds(Note);
      Path.Rect(FOffsetX + Box.X * FScale, FOffsetY + Box.Y * FScale, Box.Width * FScale,
        Box.Height * FScale);
    end
    else
      for I := 0 to 1 do
      begin
        Place := ToView(Note.At);
        if I = 1 then
          Place := ToView(Note.Finish);
        Path.Clear;
        Path.Ellipse(Place.X, Place.Y, 6, 6);
        Canvas.FillPath(Path, SolidInk($FFFFFFFF));
        Canvas.StrokePath(Path, Pen($73000000, 1));
        Path.Clear;
      end;
  if not Path.IsEmpty then
    Canvas.StrokePath(Path, Line);
  if FHasTip and (FAction <> iaPan) and not FSpaceDown and IsStrokeTool then
  begin
    { As wide as the line that it draws }
    Path.Clear;
    Path.Ellipse(FTip.X, FTip.Y, Max(1, StrokeWidth * FScale / 2), Max(1, StrokeWidth * FScale /
      2));
    Canvas.StrokePath(Path, Pen($73000000, 2.5));
    Canvas.StrokePath(Path, Pen($FFFFFFFF, 1));
  end;
end;

procedure TImageView.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
var
  Canvas: TSlideCanvas;
  Path: TSlidePath;
  Seen: TRect;
  Line: TSlidePen;
  I: Integer;
  Ground: TColor;
begin
  Ground := ColorToRGB(UiCanvas);
  DrawBox(ACanvas, 0, 0, ClientWidth, ClientHeight, 0, Ground);
  if FSession = nil then Exit;
  Seen := Rect(Max(0, Round(FOffsetX)), Max(0, Round(FOffsetY)), Min(ClientWidth, Round(FOffsetX +
    FShownWidth * FScale)), Min(ClientHeight, Round(FOffsetY + FShownHeight * FScale)));
  if Seen.Right <= Seen.Left then
    Seen.Right := Seen.Left + 1;
  if Seen.Bottom <= Seen.Top then
    Seen.Bottom := Seen.Top + 1;
  { Coarser while it moves under the hand }
  MakeWindow(Seen, IfThen(FAction = iaPan, 1, Density));
  ATarget.StretchDraw(Seen, FWindow);
  Canvas := NewSlideCanvas(ATarget, ACanvas);
  try
    Path.Clear;
    Path.Rect(0, 0, ClientWidth, ClientHeight);
    Canvas.Save;
    Canvas.Clip(Path);
    Canvas.Save;
    Canvas.Move(FOffsetX, FOffsetY);
    Canvas.Stretch(FScale, FScale);
    if (FAction = iaStroke) and (FStrokeShown <> nil) then
    begin
      Path.Clear;
      Path.M(FStrokeShown[0].X, FStrokeShown[0].Y);
      for I := 1 to High(FStrokeShown) do
        Path.L(FStrokeShown[I].X, FStrokeShown[I].Y);
      if High(FStrokeShown) = 0 then
        Path.L(FStrokeShown[0].X + 0.01, FStrokeShown[0].Y);
      Line := Pen(StrokeColor, StrokeWidth);
      Line.Cap := 'round';
      Line.Join := 'round';
      Canvas.StrokePath(Path, Line);
    end;
    if FHasLive and not FIsTyping then
      DrawNote(Canvas, FLive);
    Canvas.Restore;
    if FTool = itFaces then
      DrawFaces(Canvas);
    if FTool = itCrop then
      DrawCrop(Canvas);
    DrawMarks(Canvas);
    Canvas.Restore;
  finally
    Canvas.Free;
  end;
  if FOutsideColor <> clNone then
    DrawCorners(ACanvas, 0, 0, ClientWidth, ClientHeight, 10, FOutsideColor, UiBorder);
end;

procedure TImageView.Paint;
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

procedure TImageView.DrawTo(ACanvas: TCanvas; const Place: TRect);
const
  { A4 at 600 dots to the inch. No printer shows more. }
  MostSide = 7000;
var
  Whole, White: TBitmapData;
  Sheet: TBitmap;
  Shrink: Double;
  X, Y: Integer;
  P, Q: PByte;
begin
  Whole := FSession.Composite;
  Shrink := MostSide / Max(Whole.Width, Whole.Height);
  if Shrink < 1 then
    Whole := Resized(Whole, Max(1, RoundAway(Whole.Width * Shrink)), Max(1,
      RoundAway(Whole.Height * Shrink)));
  if not Whole.IsOpaque then
  begin
    White := NewBitmap(Whole.Width, Whole.Height);
    FillChar(White.Px[0], Length(White.Px), 255);
    DrawOver(White, Whole, 0, 0, 1);
    Whole := White;
  end;
  Sheet := TBitmap.Create;
  try
    Sheet.PixelFormat := pf32bit;
    Sheet.SetSize(Whole.Width, Whole.Height);
    for Y := 0 to Whole.Height - 1 do
    begin
      P := Whole.Row(Y);
      Q := Sheet.ScanLine[Y];
      for X := 1 to Whole.Width do
      begin
        Q[0] := P[2];
        Q[1] := P[1];
        Q[2] := P[0];
        Q[3] := 255;
        Inc(P, 4);
        Inc(Q, 4);
      end;
    end;
    ACanvas.StretchDraw(Place, Sheet);
  finally
    Sheet.Free;
  end;
end;

{ The mouse }

function TImageView.IsStrokeTool: Boolean;
begin
  Result := (FTool in [itPen, itMarker, itErase]) or (FTool = itMosaic) and FMosaicBrush;
end;

function TImageView.StrokeWidth: Double;
begin
  case FTool of
    itPen: Result := FInkStyle.Width;
    itMarker: Result := FMarkerStyle.Width;
  else
    Result := FBrushWidth;
  end;
end;

{ The brushes show where they went in a color that no photo hides. }
function TImageView.StrokeColor: TSlideColor;
begin
  case FTool of
    itPen: Result := InkOf(FInkStyle.Color);
    itMarker: Result := WithOpacity(InkOf(FMarkerStyle.Color), MarkerOpacity);
  else
    Result := $807048E8;
  end;
end;

procedure TImageView.StrokeDone;
var
  List, Step: TJson;
begin
  List := TJson.CreateArray;
  if FTool in [itPen, itMarker] then
  begin
    Step := List.Add(PathJson(FStrokeShown, StrokeWidth));
    Step.Put('op', 'stroke');
    if FTool = itPen then
      Step.Put('color', FInkStyle.Color)
    else
    begin
      Step.Put('color', FMarkerStyle.Color);
      Step.Put('opacity', MarkerOpacity);
    end;
  end
  else
  begin
    Step := List.Add(TJson.CreateObject);
    Step.Put('op', 'erase');
    if FTool = itMosaic then
    begin
      Step.Put('op', 'mosaic');
      Step.Put('blockSize', FBlockSize);
    end;
    Step.Put('path', PathJson(FStrokeShown, StrokeWidth));
  end;
  FStroke := nil;
  FStrokeShown := nil;
  Apply(List);
end;

{ Of the frame for cropping, or "from" and "to" of the selected note }
function TImageView.HandleAt(X, Y: Integer): string;
var
  I: Integer;
  HX, HY: Double;
  Note: TImageNote;
  Place: TPoint;
begin
  Result := '';
  if FTool = itCrop then
  begin
    for I := 0 to High(Handles) do
    begin
      HX := FCrop.X + FCrop.Width / 2;
      HY := FCrop.Y + FCrop.Height / 2;
      if Pos('w', Handles[I]) > 0 then
        HX := FCrop.X
      else if Pos('e', Handles[I]) > 0 then
        HX := FCrop.X + FCrop.Width;
      if Pos('n', Handles[I]) > 0 then
        HY := FCrop.Y
      else if Pos('s', Handles[I]) > 0 then
        HY := FCrop.Y + FCrop.Height;
      if (Abs(FOffsetX + HX * FScale - X) <= 7) and (Abs(FOffsetY + HY * FScale - Y) <= 7) then
        Exit(Handles[I]);
    end;
    if (X >= FOffsetX + FCrop.X * FScale) and (Y >= FOffsetY + FCrop.Y * FScale) and
      (X <= FOffsetX + (FCrop.X + FCrop.Width) * FScale) and
      (Y <= FOffsetY + (FCrop.Y + FCrop.Height) * FScale) then
      Result := 'move';
    Exit;
  end;
  if IsStrokeTool or (FTool in [itMosaic, itFaces]) or not SelectedNote(Note) or
    not (Note.Kind in [nkArrow, nkBox]) then
    Exit;
  Place := ToView(Note.Finish);
  if Hypot(Place.X - X, Place.Y - Y) <= 8 then Exit('to');
  Place := ToView(Note.At);
  if Hypot(Place.X - X, Place.Y - Y) <= 8 then Exit('from');
end;

function TImageView.CursorAt(X, Y: Integer): TCursor;
var
  Handle: string;
  At: TFloatPoint;
begin
  if FSpaceDown or (FSession = nil) then Exit(crHandPoint);
  Handle := HandleAt(X, Y);
  if (Handle = 'nw') or (Handle = 'se') then
    Result := crSizeNWSE
  else if (Handle = 'ne') or (Handle = 'sw') then
    Result := crSizeNESW
  else if (Handle = 'n') or (Handle = 's') then
    Result := crSizeNS
  else if (Handle = 'e') or (Handle = 'w') then
    Result := crSizeWE
  else if Handle <> '' then
    Result := crSizeAll
  else if IsStrokeTool or (FTool = itMosaic) then
    Result := crCross
  else if FTool = itFaces then
  begin
    At := ToPicture(X, Y);
    Result := crCross;
    if MarkAt(FFaces, At.X, At.Y) >= 0 then
      Result := crHandPoint;
  end
  else
  begin
    At := ToPicture(X, Y);
    if not FIsWatched and (FTool <> itCrop) and (NoteAt(FSession.Document, At.X, At.Y,
      HitSlack / FScale) <> 0) then
      Result := crSizeAll
    else if FTool = itText then
      Result := crIBeam
    else if FTool in [itArrow, itBox, itNumber] then
      Result := crCross
    else
      Result := crHandPoint;
  end;
end;

{ With Shift, as far from the other end but in the nearest eighth of a turn }
function Evenly(const Fixed, At: TFloatPoint): TFloatPoint;
var
  Angle, Size: Double;
begin
  Angle := RoundAway(ArcTan2(At.Y - Fixed.Y, At.X - Fixed.X) / (Pi / 4)) * (Pi / 4);
  Size := Hypot(At.X - Fixed.X, At.Y - Fixed.Y);
  Result := FloatPoint(Fixed.X + Size * Cos(Angle), Fixed.Y + Size * Sin(Angle));
end;

procedure SetEnd(var Note: TImageNote; IsFinish: Boolean; At: TFloatPoint; IsEven: Boolean);
var
  Fixed: TFloatPoint;
  Side: Double;
begin
  Fixed := Note.At;
  if not IsFinish then
    Fixed := Note.Finish;
  if IsEven and (Note.Kind = nkBox) then
  begin
    Side := Max(Abs(At.X - Fixed.X), Abs(At.Y - Fixed.Y));
    At := FloatPoint(Fixed.X + Side * IfThen(At.X < Fixed.X, -1, 1), Fixed.Y + Side *
      IfThen(At.Y < Fixed.Y, -1, 1));
  end
  else if IsEven then
    At := Evenly(Fixed, At);
  if IsFinish then
    Note.Finish := At
  else
    Note.At := At;
end;

procedure TImageView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  At: TFloatPoint;
  Layer: Integer;
  Handle: string;
begin
  inherited MouseDown(Button, Shift, X, Y);
  if FSession = nil then Exit;
  { It only ends the typing, and does nothing more. }
  if FIsTyping then
  begin
    EndEdit;
    Exit;
  end;
  if CanFocus then
    SetFocus;
  if FAction <> iaNone then Exit;
  At := ToPicture(X, Y);
  FDown := At;
  FDownX := X;
  FDownY := Y;
  FOldX := FOffsetX;
  FOldY := FOffsetY;
  FMoved := False;
  if (Button = mbMiddle) or (Button = mbLeft) and FSpaceDown then
  begin
    FAction := iaPan;
    Exit;
  end;
  if Button <> mbLeft then Exit;
  Handle := HandleAt(X, Y);
  if FTool = itCrop then
  begin
    FAction := iaPan;
    if Handle <> '' then
      FAction := iaCrop;
    FCropHandle := Handle;
    FCropStart := FCrop;
    Exit;
  end;
  if IsStrokeTool then
  begin
    SetLength(FStroke, 1);
    FStroke[0] := At;
    FStrokeShown := Copy(FStroke);
    FAction := iaStroke;
    Invalidate;
    Exit;
  end;
  if FTool in [itMosaic, itFaces] then
  begin
    if (FTool = itMosaic) or FKnowsFaces then
      FAction := iaRegion;
    Exit;
  end;
  if (Handle <> '') and SelectedNote(FMovedNote) then
  begin
    FCropHandle := Handle;
    FAction := iaEnd;
    Exit;
  end;
  Layer := 0;
  if not FIsWatched then
    Layer := NoteAt(FSession.Document, At.X, At.Y, HitSlack / FScale);
  ToSelect(Layer);
  if Layer <> 0 then
  begin
    SelectedNote(FMovedNote);
    FAction := iaMove;
  end
  else if FTool = itText then
    StartTyping(NewNote(nkText, At), 0)
  else if FTool = itNumber then
  begin
    ShowLive(NewNote(nkNumber, At), 0);
    KeepLive;
  end
  else if FTool in [itArrow, itBox] then
  begin
    FMovedNote := NewNote(NoteOfTool[FTool], At);
    FAction := iaDraw;
  end
  else
    FAction := iaPan;
end;

procedure TImageView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  At: TFloatPoint;
  Note: TImageNote;
begin
  inherited MouseMove(Shift, X, Y);
  if FSession = nil then Exit;
  At := ToPicture(X, Y);
  if IsStrokeTool then
  begin
    FTip := Point(X, Y);
    FHasTip := True;
    Invalidate;
  end;
  if (Abs(X - FDownX) >= ClickSlack) or (Abs(Y - FDownY) >= ClickSlack) then
    FMoved := True;
  case FAction of
    iaNone: Cursor := CursorAt(X, Y);
    iaPan:
      begin
        FFitting := FFitting and not FMoved;
        FOffsetX := FOldX + X - FDownX;
        FOffsetY := FOldY + Y - FDownY;
        LimitWindow;
        Invalidate;
      end;
    iaCrop:
      begin
        FCrop := DraggedCrop(FCropStart, FCropHandle, At.X - FDown.X, At.Y - FDown.Y,
          PictureWidth, PictureHeight, FCropRatio);
        Invalidate;
        if Assigned(FOnTool) then
          FOnTool(Self);
      end;
    iaRegion:
      begin
        FHasRegion := BoxBetween(FDown, At, PictureWidth, PictureHeight, FRegion);
        Invalidate;
      end;
    iaDraw:
      begin
        Note := FMovedNote;
        SetEnd(Note, True, At, ssShift in Shift);
        ShowLive(Note, 0);
      end;
    iaStroke:
      begin
        if ssShift in Shift then
        begin
          SetLength(FStroke, 2);
          FStroke[1] := Evenly(FStroke[0], At);
        end
        else if Hypot(At.X - FStroke[High(FStroke)].X, At.Y - FStroke[High(FStroke)].Y) *
          FScale >= 1 then
        begin
          SetLength(FStroke, Length(FStroke) + 1);
          FStroke[High(FStroke)] := At;
        end;
        FStrokeShown := SmoothLine(FStroke, 2 / FScale);
        Invalidate;
      end;
    iaEnd:
      begin
        Note := FMovedNote;
        SetEnd(Note, FCropHandle = 'to', At, ssShift in Shift);
        ShowLive(Note, FSelected);
      end;
    iaMove:
      if FMoved then
        ShowLive(MovedBy(FMovedNote, At.X - FDown.X, At.Y - FDown.Y), FSelected);
  end;
end;

procedure TImageView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Done: TImageAction;
  WasRegion: Boolean;
  Marks: TFaceMarks;
begin
  inherited MouseUp(Button, Shift, X, Y);
  Done := FAction;
  FAction := iaNone;
  case Done of
    iaPan:
      begin
        FWindowKey := '';
        Invalidate;
      end;
    iaRegion:
      begin
        WasRegion := FHasRegion and (Min(FRegion.Width, FRegion.Height) * FScale >= ClickSlack);
        FHasRegion := False;
        Invalidate;
        if FTool = itFaces then
        begin
          if WasRegion then
          begin
            Marks := Copy(FFaces);
            AddMark(Marks, FRegion, PictureWidth, PictureHeight);
            SetFaces(Marks);
          end
          else
            ToggleFace(MarkAt(FFaces, FDown.X, FDown.Y));
        end
        else if WasRegion then
          Apply(Format('[{"op":"mosaic","blockSize":%d,"region":{"x":%d,"y":%d,"width":%d,' +
            '"height":%d}}]', [FBlockSize, FRegion.X, FRegion.Y, FRegion.Width, FRegion.Height]));
      end;
    iaStroke: StrokeDone;
    iaDraw:
      if FHasLive and (Hypot(FLive.Finish.X - FLive.At.X, FLive.Finish.Y - FLive.At.Y) * FScale >=
        ClickSlack) then
        KeepLive
      else
        DropLive;
    iaMove, iaEnd:
      if FHasLive then
        KeepLive;
  end;
end;

procedure TImageView.MouseLeave;
begin
  inherited MouseLeave;
  FHasTip := False;
  Invalidate;
end;

procedure TImageView.DblClick;
begin
  inherited DblClick;
  if not IsStrokeTool then
    EditText;
end;

procedure TImageView.DoExit;
begin
  FSpaceDown := False;
  inherited DoExit;
end;

function TImageView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200), MousePos.X, MousePos.Y)
  else
  begin
    if ssShift in Shift then
      FOffsetX := FOffsetX + WheelDelta / 12
    else
      FOffsetY := FOffsetY + WheelDelta / 12;
    LimitWindow;
    Invalidate;
  end;
  Result := True;
end;

{ The keyboard }

function TImageView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Shift * [ssCtrl, ssMeta, ssAlt] = []) and ((Key = vkReturn) and (FTool = itCrop) or
    (Key = vkEscape) and ((FTool <> itLook) or (FSelected <> 0)));
end;

procedure TImageView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Pressed: Word;
begin
  inherited KeyDown(Key, Shift);
  if (FSession = nil) or (Shift * [ssCtrl, ssMeta, ssAlt] <> []) then Exit;
  Pressed := Key;
  Key := 0;
  if Pressed = vkSpace then
  begin
    FSpaceDown := True;
    Cursor := crHandPoint;
  end
  else if Pressed = vkEscape then
    Escape
  else if (Pressed = vkReturn) and (FTool = itCrop) then
    CropNow
  else if (Pressed = vkReturn) and (FSelected <> 0) then
    EditText
  else if (Pressed in [vkDelete, vkBack]) and (FSelected <> 0) then
    DeleteSelected
  else if (Pressed = vkPrior) or (Pressed = vkLeft) and (FTool = itLook) then
  begin
    if Assigned(FOnStep) then
      FOnStep(Self, -1);
  end
  else if (Pressed = vkNext) or (Pressed = vkRight) and (FTool = itLook) then
  begin
    if Assigned(FOnStep) then
      FOnStep(Self, 1);
  end
  else
    Key := Pressed;
end;

procedure TImageView.KeyUp(var Key: Word; Shift: TShiftState);
begin
  inherited KeyUp(Key, Shift);
  if Key = vkSpace then
    FSpaceDown := False;
end;

end.
