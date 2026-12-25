{ Shows a page of a whiteboard and lets the user draw on it. From WhiteboardEditor.tsx of
  apps/whiteboard. }
unit Office.BoardView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Math, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Json, Office.Slide.Theme, Office.Slide.Shapes, Office.Slide.Text,
  Office.Slide.Canvas,
  Office.Board.Model, Office.Board.Archive, Office.Board.Shapes, Office.Board.Session,
  Office.Board.Paint;

type
  TBoardTool = (btSelect, btHand, btSticky, btText, btShape, btConnector, btPen, btHighlighter,
    btEraser);

  { What the mouse does while its button is down }
  TBoardAction = (baNone, baPan, baBand, baMove, baResize, baTurn, baConnect, baEnd, baDraw,
    baErase, baMap);

  TBoardView = class(TCustomControl)
  private
    FAction: TBoardAction;
    FMoved, FCopies, FAdds: Boolean;
    FBase: TStringList;
    FCell: TPoint;
    FConnectorColor, FRouting, FPenColor, FMarkerColor, FShape, FStickyColor: string;
    FPenWidth, FMarkerWidth: Double;
    FDown, FLast: TBoardPoint;
    FDownX, FDownY, FOldX, FOldY: Integer;
    FEditedId: string;
    FEndingEdit: Boolean;
    FErased: TStringList;
    FFitting: Boolean;
    FFrom, FTo: TBoardAnchor;
    FGuides: TBoardGuides;
    FHandle: string;
    FHover: TBoardAnchor;
    FMemo: TMemo;
    FMetrics: TSlideMetrics;
    FOffsetX, FOffsetY: Double;
    FOriginal: TBoardRect;
    FOthers: TBoardRects;
    FOutsideColor: TColor;
    FPainter: TBoardPainter;
    { The board as it would be when the mouse is let go }
    FPreview: TJson;
    FScale: Double;
    FSession: TBoardSession;
    FShowsMap: Boolean;
    FSpaceDown: Boolean;
    FStroke: TStrokePoints;
    FTool: TBoardTool;
    FOnChange, FOnLink, FOnSelect, FOnTool, FOnZoom: TNotifyEvent;
    function BoardColorOf(Id: string): TColor;
    procedure BoardChanged(Sender: TObject);
    procedure BoardSelected(Sender: TObject);
    function CursorAt(X, Y: Integer): TCursor;
    procedure DrawArea(ACanvas: TCanvas; const APageId: string; const Box: TBoardRect; X, Y, Width,
      Height: Double; Only: TStrings);
    function PngOfArea(const APageId: string; const Box: TBoardRect; Factor: Double;
      Only: TStrings): TBytes;
    procedure DrawFrame(Canvas: TSlideCanvas; const Box: TBoardRect; Angle: Double);
    procedure DrawMap(Canvas: TSlideCanvas);
    procedure DrawPreview(Canvas: TSlideCanvas);
    procedure DrawSelection(Canvas: TSlideCanvas; Doc: TJson);
    procedure Erase(const Point: TBoardPoint);
    procedure FinishConnector;
    procedure FinishStroke;
    function GetEditing: Boolean;
    { The handle at a place of the control: that of a corner or a side, "turn", "start", "end", or
      "port" with a number for the points where a connector begins }
    function HandleAt(X, Y: Integer): string;
    { Whether all of the selection can be resized }
    function CanResize: Boolean;
    function MapPlace(out Box, World: TBoardRect; out Factor: Double): Boolean;
    procedure MemoExit(Sender: TObject);
    procedure MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure Moving(X, Y: Double; Free: Boolean);
    function PictureData(const Id: string): TBytes;
    procedure PlaceMemo;
    procedure PutPreview(const Id: string; const Frame: TBoardRect);
    procedure Resizing(const Point: TBoardPoint; KeepShape: Boolean);
    procedure SetScale(Value: Double);
    procedure SetShowsMap(Value: Boolean);
    procedure SetTool(Value: TBoardTool);
    procedure StartMove(Copies: Boolean);
    procedure TakePreview(const Fields: array of string);
    procedure ToMap(X, Y: Integer);
  protected
    procedure DblClick; override;
    procedure DoExit; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure KeyUp(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    procedure NewBoard;
    { A file that cannot be opened raises EBoardError and leaves the board as it is. }
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromBytes(const FileName: string; const Data: TBytes);
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);
    function ToSvg: string;
    { A page as a picture whose longer side has at most this many points }
    function ToPng(Page: Integer; LongestSide: Integer = 2400; Factor: Double = 2): TBytes;
    { What is selected with a little room around it, or the page when nothing is }
    function SelectionToPng: TBytes;
    { Draws a page of the board into a rectangle of any canvas }
    procedure DrawPageTo(ACanvas: TCanvas; Page: Integer; X, Y, Width, Height: Double);
    { The same with the units of the board, the left top corner of the page at zero }
    procedure DrawPageOn(Canvas: TSlideCanvas; Page: Integer);
    { The size that a page has when it is exported }
    function PageBox(Page: Integer): TBoardRect;

    { New objects lie in the middle of what is seen. }
    procedure AddTable;
    procedure AddSticker(const Id: string);
    procedure AddLink(const Url, Title: string);
    procedure AddPicture(const Data: TBytes; const Alt: string);
    { Puts one with this text there and lets the user write in it }
    function AddNote(X, Y: Double; IsSticky: Boolean): string;
    function AddShapeAt(X, Y: Double): string;
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    function CanPaste: Boolean;
    procedure Undo;
    procedure Redo;
    procedure Nudge(DX, DY: Double);
    { The value that all of the selection has for a field of its props, or nothing }
    function StyleOf(const Name: string): string;
    procedure SetStyle(const Name, Value: string);
    { Several fields at once. Takes them over. }
    procedure SetStyles(Props: TJson);
    procedure ToggleMark(const Mark: string);
    function HasMark(const Mark: string): Boolean;

    { Lets the user write in an object, or in a cell of a table }
    procedure EditText(const Id: string; Row: Integer = 0; Column: Integer = 0);
    procedure EndEdit(Keep: Boolean = True);

    procedure Zoom(Factor: Double; X, Y: Integer);
    procedure ZoomToFit;
    procedure MakeVisible(const Id: string);
    function ToBoard(X, Y: Double): TBoardPoint;
    function ToView(const Point: TBoardPoint): TPoint;
    function Middle: TBoardPoint;
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);

    property Action: TBoardAction read FAction;
    property Editing: Boolean read GetEditing;
    property Memo: TMemo read FMemo;
    property Painter: TBoardPainter read FPainter;
    property Session: TBoardSession read FSession;
    { 1 is the real size }
    property Scale: Double read FScale write SetScale;
    property ShowsMap: Boolean read FShowsMap write SetShowsMap;
    property Tool: TBoardTool read FTool write SetTool;
    { How new objects look }
    property ConnectorColor: string read FConnectorColor write FConnectorColor;
    property MarkerColor: string read FMarkerColor write FMarkerColor;
    property MarkerWidth: Double read FMarkerWidth write FMarkerWidth;
    property PenColor: string read FPenColor write FPenColor;
    property PenWidth: Double read FPenWidth write FPenWidth;
    property Routing: string read FRouting write FRouting;
    property Shape: string read FShape write FShape;
    property StickyColor: string read FStickyColor write FStickyColor;
  published
    property Align;
    property Anchors;
    property Enabled;
    property Font;
    { Gives the page round corners and a thin frame. This is the color around them. }
    property OutsideColor: TColor read FOutsideColor write FOutsideColor default clNone;
    property PopupMenu;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The board has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { A link was clicked twice. It is the selected object. }
    property OnLink: TNotifyEvent read FOnLink write FOnLink;
    { Something else is selected, or another page is shown }
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
    property OnTool: TNotifyEvent read FOnTool write FOnTool;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

implementation

uses
  System.UITypes, Vcl.Clipbrd, Vcl.Imaging.pngimage, Office.Ui, Office.Slide.Picture,
  Office.Pasteboard, Office.FieldUndo;

const
  SmallestScale = 0.05;
  LargestScale = 6;
  Accent = '#C45234';
  Live = '#1E7A72';
  HandleReach = 8;
  TurnDistance = 26;
  PortDistance = 20;
  AttachReach = 14;
  MapWidth = 180;
  MapHeight = 120;
  MapEdge = 14;
  Handles: array[0..7] of string = ('nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w');

  { Says that the text of the clipboard is objects of a board }
  ClipName = 'arti-office/board';

constructor TBoardView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FOutsideColor := clNone;
  FConnectorColor := '#475569';
  FRouting := 'curved';
  FPenColor := BoardInk;
  FPenWidth := 4;
  FMarkerColor := '#FFE066';
  FMarkerWidth := 22;
  FShape := 'rounded_rectangle';
  FStickyColor := '#FFF3A1';
  FShowsMap := True;
  FMetrics := TScreenMetrics.Create;
  FPainter := TBoardPainter.Create(FMetrics, PictureData);
  FPainter.Hints := True;
  FSession := TBoardSession.Create;
  FBase := TStringList.Create;
  FErased := TStringList.Create;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FMemo := TMemo.Create(Self);
  FMemo.Visible := False;
  FMemo.ParentFont := False;
  FMemo.TabStop := False;
  FMemo.WantReturns := True;
  FMemo.WantTabs := True;
  FMemo.BorderStyle := bsNone;
  FMemo.OnExit := MemoExit;
  FMemo.OnKeyDown := MemoKeyDown;
  InsertInternal(FMemo);
  FSession.OnChange := BoardChanged;
  FSession.OnSelect := BoardSelected;
  SetBounds(0, 0, 480, 320);
end;

destructor TBoardView.Destroy;
begin
  { The memo tells that it is left when it goes. }
  if FMemo <> nil then
    FMemo.OnExit := nil;
  inherited Destroy;
  FSession.OnChange := nil;
  FSession.OnSelect := nil;
  FPreview.Free;
  FBase.Free;
  FErased.Free;
  FPainter.Free;
  FMetrics.Free;
  FSession.Free;
end;

{ Files }

function TBoardView.PictureData(const Id: string): TBytes;
begin
  Result := FSession.Archive.Resource(Id);
end;

procedure TBoardView.NewBoard;
begin
  EndEdit(False);
  FSession.NewBoard('');
  FPainter.ForgetPictures;
  Tool := btSelect;
  ZoomToFit;
end;

procedure TBoardView.LoadFromBytes(const FileName: string; const Data: TBytes);
begin
  EndEdit(False);
  FSession.Load(FileName, Data);
  FPainter.ForgetPictures;
  Tool := btSelect;
  ZoomToFit;
end;

procedure TBoardView.LoadFromFile(const FileName: string);
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    LoadFromBytes(FileName, Copy(Stream.Bytes, 0, Stream.Size));
  finally
    Stream.Free;
  end;
end;

procedure TBoardView.SaveToFile(const FileName: string);
var
  Data, Thumbnail: TBytes;
  Stream: TFileStream;
  Partial: string;
begin
  EndEdit;
  Thumbnail := nil;
  if FSession.IsModified then
    Thumbnail := ToPng(0, 480);
  Data := FSession.Save(Thumbnail);
  Partial := FileName + '.part';
  try
    Stream := TFileStream.Create(Partial, fmCreate);
    try
      Stream.WriteBuffer(Data[0], Length(Data));
    finally
      Stream.Free;
    end;
    if not RenameFile(Partial, FileName) then
      raise EFCreateError.CreateFmt('Cannot write %s', [FileName]);
  except
    SysUtils.DeleteFile(Partial);
    raise;
  end;
  FSession.MarkSaved;
end;

function TBoardView.ToSvg: string;
begin
  EndEdit;
  FPainter.Hints := False;
  try
    Result := FPainter.SvgOf(FSession.Doc, FSession.PageId);
  finally
    FPainter.Hints := True;
  end;
end;

function TBoardView.PageBox(Page: Integer): TBoardRect;
begin
  Result := PageBounds(FSession.Doc, TextIn(BoardPages(FSession.Doc)[Page], 'id'));
end;

procedure TBoardView.DrawArea(ACanvas: TCanvas; const APageId: string; const Box: TBoardRect; X, Y,
  Width, Height: Double; Only: TStrings);
var
  Drawing: TVectorCanvas;
  Target: TSlideCanvas;
  Factor: Double;
  Room: TSlidePath;
  Old: string;
begin
  Factor := Min(Width / Box.W, Height / Box.H);
  Drawing := TVectorCanvas.Create(ACanvas);
  Target := NewSlideCanvas(ACanvas, Drawing);
  Old := FPainter.Editing;
  FPainter.Hints := False;
  FPainter.Editing := '';
  try
    Target.Save;
    Target.Move(X + (Width - Box.W * Factor) / 2, Y + (Height - Box.H * Factor) / 2);
    Target.Stretch(Factor, Factor);
    Target.Move(-Box.X, -Box.Y);
    Room.Clear;
    Room.Rect(Box.X, Box.Y, Box.W, Box.H);
    Target.Clip(Room);
    FPainter.DrawPage(Target, FSession.Doc, APageId, Box, Only);
    Target.Restore;
  finally
    FPainter.Hints := True;
    FPainter.Editing := Old;
    Target.Free;
    Drawing.Free;
  end;
end;

function TBoardView.PngOfArea(const APageId: string; const Box: TBoardRect; Factor: Double;
  Only: TStrings): TBytes;
var
  Bitmap: TBitmap;
  Png: TPngImage;
  Stream: TBytesStream;
begin
  Bitmap := TBitmap.Create;
  Png := TPngImage.Create;
  Stream := TBytesStream.Create(nil);
  try
    Bitmap.PixelFormat := pf24bit;
    Bitmap.SetSize(Max(1, Round(Box.W * Factor)), Max(1, Round(Box.H * Factor)));
    Bitmap.Canvas.Brush.Color := clWhite;
    Bitmap.Canvas.FillRect(Classes.Rect(0, 0, Bitmap.Width, Bitmap.Height));
    DrawArea(Bitmap.Canvas, APageId, Box, 0, 0, Bitmap.Width, Bitmap.Height, Only);
    Png.Assign(Bitmap);
    Png.SaveToStream(Stream);
    Result := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Stream.Free;
    Png.Free;
    Bitmap.Free;
  end;
end;

procedure TBoardView.DrawPageTo(ACanvas: TCanvas; Page: Integer; X, Y, Width, Height: Double);
begin
  DrawArea(ACanvas, TextIn(BoardPages(FSession.Doc)[Page], 'id'), PageBox(Page), X, Y, Width,
    Height, nil);
end;

procedure TBoardView.DrawPageOn(Canvas: TSlideCanvas; Page: Integer);
var
  Box: TBoardRect;
begin
  Box := PageBox(Page);
  FPainter.Hints := False;
  try
    Canvas.Move(-Box.X, -Box.Y);
    FPainter.DrawPage(Canvas, FSession.Doc, TextIn(BoardPages(FSession.Doc)[Page], 'id'), Box);
  finally
    FPainter.Hints := True;
  end;
end;

function TBoardView.ToPng(Page, LongestSide: Integer; Factor: Double): TBytes;
var
  Box: TBoardRect;
begin
  Box := PageBox(Page);
  Result := PngOfArea(TextIn(BoardPages(FSession.Doc)[Page], 'id'), Box,
    Min(Factor, LongestSide / Max(1, Max(Box.W, Box.H))), nil);
end;

function TBoardView.SelectionToPng: TBytes;
const
  Pad = 16;
var
  Box: TBoardRect;
begin
  EndEdit;
  if not FSession.SelectionBounds(Box) then
    Exit(ToPng(FSession.PageIndex));
  Box.X := Box.X - Pad;
  Box.Y := Box.Y - Pad;
  Box.W := Box.W + 2 * Pad;
  Box.H := Box.H + 2 * Pad;
  Result := PngOfArea(FSession.PageId, Box, Min(2, 4000 / Max(1, Max(Box.W, Box.H))),
    FSession.Selection);
end;

{ The state }

procedure TBoardView.BoardChanged(Sender: TObject);
begin
  FreeAndNil(FPreview);
  PlaceMemo;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TBoardView.BoardSelected(Sender: TObject);
begin
  Invalidate;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

function TBoardView.GetEditing: Boolean;
begin
  Result := FEditedId <> '';
end;

procedure TBoardView.SetTool(Value: TBoardTool);
begin
  EndEdit;
  if Value = FTool then
    Exit;
  FTool := Value;
  FHover.ObjectId := '';
  if Value <> btSelect then
    FSession.Select([]);
  Invalidate;
  if Assigned(FOnTool) then
    FOnTool(Self);
end;

procedure TBoardView.SetShowsMap(Value: Boolean);
begin
  FShowsMap := Value;
  Invalidate;
end;

procedure TBoardView.Undo;
begin
  EndEdit;
  FSession.Undo;
end;

procedure TBoardView.Redo;
begin
  EndEdit;
  FSession.Redo;
end;

{ Adding }

function NewStep(const Kind: string; X, Y, Width, Height: Double): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('kind', Kind);
  Result.Put('x', Floor(X - Width / 2 + 0.5));
  Result.Put('y', Floor(Y - Height / 2 + 0.5));
  Result.Put('width', Width);
  Result.Put('height', Height);
end;

function TBoardView.Middle: TBoardPoint;
begin
  Result := ToBoard(ClientWidth / 2, ClientHeight / 2);
end;

function TBoardView.AddNote(X, Y: Double; IsSticky: Boolean): string;
var
  Step: TJson;
begin
  EndEdit;
  if IsSticky then
  begin
    Step := NewStep('sticky', X, Y, 208, 208);
    Step.Put('color', FStickyColor);
    Step.Put('fontSize', StickyFontSize);
    Step.Put('align', 'center');
  end
  else
  begin
    Step := NewStep('text', X, Y + 2, 220, 44);
    Step.Put('fontSize', TextFontSize);
    Step.Put('color', BoardInk);
  end;
  Step.Put('text', '');
  Result := FSession.Add(Step);
  Tool := btSelect;
  FSession.Select([Result]);
  EditText(Result);
end;

function TBoardView.AddShapeAt(X, Y: Double): string;
var
  Step: TJson;
begin
  EndEdit;
  Step := NewStep('shape', X, Y, 196, 116);
  Step.Put('shape', FShape);
  Step.Put('fill', '#FFFFFF');
  Step.Put('stroke', '#CBD5E1');
  Step.Put('strokeWidth', 1.75);
  Step.Put('fontSize', ShapeFontSize);
  Step.Put('align', 'center');
  Step.Put('text', '');
  Result := FSession.Add(Step);
  Tool := btSelect;
  FSession.Select([Result]);
end;

procedure TBoardView.AddTable;
var
  Step: TJson;
begin
  Tool := btSelect;
  Step := NewStep('table', Middle.X, Middle.Y, 390, 174);
  Step.Put('rows', 3);
  Step.Put('cols', 3);
  Step.Put('headerRow', True);
  Step.Put('fontSize', 15);
  FSession.Add(Step);
end;

procedure TBoardView.AddSticker(const Id: string);
var
  Step: TJson;
begin
  Tool := btSelect;
  Step := NewStep('sticker', Middle.X, Middle.Y, 96, 96);
  Step.Put('stickerId', Id);
  FSession.Add(Step);
end;

procedure TBoardView.AddLink(const Url, Title: string);
var
  Step: TJson;
begin
  Tool := btSelect;
  Step := NewStep('link', Middle.X, Middle.Y, 320, 116);
  Step.Put('url', Url);
  if Title = '' then
    Step.Put('title', Url)
  else
    Step.Put('title', Title);
  FSession.Add(Step);
end;

procedure TBoardView.AddPicture(const Data: TBytes; const Alt: string);
begin
  Tool := btSelect;
  FSession.AddImage(Data, Alt, Middle.X, Middle.Y);
end;

{ The clipboard }

procedure TBoardView.CopyToClipboard;
var
  All: TJson;
begin
  EndEdit;
  if FSession.Selection.Count = 0 then
    Exit;
  All := TJson.CreateObject;
  try
    All.Put('kind', ClipName);
    All.Put('objects', TJson.Parse(FSession.SelectionText));
    Clipboard.AsText := All.ToText;
  finally
    All.Free;
  end;
end;

procedure TBoardView.CutToClipboard;
begin
  CopyToClipboard;
  FSession.DeleteSelected;
end;

function TBoardView.CanPaste: Boolean;
begin
  Result := (Clipboard.AsText <> '') or HasClipboardPicture;
end;

procedure TBoardView.PasteFromClipboard;
const
  LongestText = 10000;
var
  Text: string;
  All, Step: TJson;
  Size: TBoardPoint;
begin
  EndEdit;
  Text := Clipboard.AsText;
  if Pos(ClipName, Copy(Text, 1, 60)) > 0 then
  begin
    All := nil;
    try
      try
        All := TJson.Parse(Text);
        FSession.Paste(Member(All, 'objects'), 28, 28);
      except
        on EJsonError do ;
      end;
    finally
      All.Free;
    end;
    Exit;
  end;
  if (Text = '') and HasClipboardPicture then
  begin
    AddPicture(ClipboardPicture, '');
    Exit;
  end;
  Text := Trim(Text);
  if (Text = '') or (Length(Text) > LongestText) then
    Exit;
  Size := TextBoxSize(Text, TextFontSize, False);
  Step := NewStep('text', Middle.X, Middle.Y, Size.X, Size.Y);
  Step.Put('fontSize', TextFontSize);
  Step.Put('color', BoardInk);
  Step.Put('text', Text);
  FSession.Add(Step);
end;

{ The look of the selection }

procedure TBoardView.Nudge(DX, DY: Double);
begin
  if FSession.Selection.Count = 0 then
    Exit;
  StartMove(False);
  Moving(DX, DY, True);
  TakePreview(['x', 'y']);
end;

function TBoardView.StyleOf(const Name: string): string;
var
  I: Integer;
  Value: TJson;
  Text: string;
begin
  Result := '';
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Value := Member(FSession.Find(FSession.Selection[I]).Find('props'), Name);
    Text := '';
    if IsText(Value) then
      Text := Value.AsString
    else if IsNumber(Value) then
      Text := Value.ToText
    else if (Value <> nil) and (Value.Kind = jkBoolean) and Value.AsBoolean then
      Text := '1';
    if (I > 0) and (Text <> Result) then
      Exit('');
    Result := Text;
  end;
end;

procedure TBoardView.SetStyle(const Name, Value: string);
var
  Number: Double;
  Code: Integer;
  Steps, Step, Props, Item: TJson;
  I: Integer;
  Kind: string;
  Size: TBoardPoint;
begin
  EndEdit;
  Steps := TJson.CreateArray;
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Item := FSession.Find(FSession.Selection[I]);
    if IsLocked(Item) then
      Continue;
    Kind := TextIn(Item, 'kind');
    Step := Steps.Add(TJson.CreateObject);
    Step.Put('op', 'update');
    Step.Put('id', FSession.Selection[I]);
    Props := TJson.CreateObject;
    Step.Put('props', Props);
    Val(Value, Number, Code);
    if Code = 0 then
      Props.Put(Name, Number)
    else
      Props.Put(Name, Value);
    if (Name = 'color') and (Kind = 'text') then
      Props.Put('text', RichWithColor(Item.Find('props').Find('text'), Value));
    { A text grows with its letters. }
    if (Name = 'fontSize') and (Kind = 'text') then
    begin
      Size := TextBoxSize(RichToPlain(Item.Find('props').Find('text')), Number,
        HasTextBox(Item.Find('props')));
      Step.Put('width', Size.X);
      Step.Put('height', Size.Y);
    end;
  end;
  FSession.Run(Steps);
end;

procedure TBoardView.SetStyles(Props: TJson);
var
  Steps, Step: TJson;
  I: Integer;
begin
  EndEdit;
  Steps := TJson.CreateArray;
  try
    for I := 0 to FSession.Selection.Count - 1 do
    begin
      if IsLocked(FSession.Find(FSession.Selection[I])) then
        Continue;
      Step := Steps.Add(TJson.CreateObject);
      Step.Put('op', 'update');
      Step.Put('id', FSession.Selection[I]);
      Step.Put('props', Props.Clone);
    end;
  finally
    Props.Free;
  end;
  FSession.Run(Steps);
end;

function MarkField(Item: TJson): string;
begin
  Result := '';
  if (TextIn(Item, 'kind') = 'sticky') or (TextIn(Item, 'kind') = 'text') or
    (TextIn(Item, 'kind') = 'shape') then
    Result := 'text';
end;

function TBoardView.HasMark(const Mark: string): Boolean;
var
  I: Integer;
  Item: TJson;
begin
  Result := FSession.Selection.Count > 0;
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Item := FSession.Find(FSession.Selection[I]);
    Result := Result and (MarkField(Item) <> '') and
      RichHasMark(Item.Find('props').Find('text'), Mark);
  end;
end;

procedure TBoardView.ToggleMark(const Mark: string);
var
  Steps, Step, Props, Item: TJson;
  I: Integer;
begin
  EndEdit;
  Steps := TJson.CreateArray;
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Item := FSession.Find(FSession.Selection[I]);
    if IsLocked(Item) or (MarkField(Item) = '') then
      Continue;
    Step := Steps.Add(TJson.CreateObject);
    Step.Put('op', 'update');
    Step.Put('id', FSession.Selection[I]);
    Props := TJson.CreateObject;
    Props.Put('text', ToggledMark(Item.Find('props').Find('text'), Mark));
    Step.Put('props', Props);
  end;
  FSession.Run(Steps);
end;

{ Writing }

function TBoardView.BoardColorOf(Id: string): TColor;
var
  Item: TJson;
  Color: TSlideColor;
begin
  Item := FSession.Find(Id);
  Color := BoardColor(BoardPaper);
  if TextIn(Item, 'kind') = 'sticky' then
    Color := BoardColor(TextIn(Item.Find('props'), 'color'), Color)
  else if TextIn(Item, 'kind') = 'shape' then
    Color := BoardColor(TextIn(Item.Find('props'), 'fill'), Color)
  else if TextIn(Item, 'kind') = 'text' then
    Color := BoardColor(TextIn(Item.Find('props'), 'background'), Color)
  else
    Color := $FFFFFFFF;
  Result := RGB(Color shr 16 and 255, Color shr 8 and 255, Color and 255);
end;

procedure TBoardView.EditText(const Id: string; Row, Column: Integer);
var
  Item, Rich: TJson;
  Kind: string;
begin
  EndEdit;
  Item := FSession.Find(Id);
  if (Item = nil) or IsLocked(Item) then
    Exit;
  Kind := TextIn(Item, 'kind');
  Rich := nil;
  if Kind = 'table' then
    Rich := CellWords(Item, Row, Column).Rich
  else if Kind = 'connector' then
    Rich := Item.Find('props').Find('label')
  else if MarkField(Item) <> '' then
    Rich := Item.Find('props').Find('text')
  else
    Exit;
  MakeVisible(Id);
  FEditedId := Id;
  FCell := Point(Column, Row);
  FPainter.Editing := Id;
  if Kind = 'table' then
    FPainter.Editing := Id + '|' + IntToStr(Row) + '|' + IntToStr(Column);
  FMemo.Color := BoardColorOf(Id);
  SetFieldText(FMemo, RichToPlain(Rich));
  PlaceMemo;
  FMemo.Visible := True;
  if HandleAllocated and FMemo.CanFocus then
    FMemo.SetFocus;
  FMemo.SelectAll;
  Invalidate;
end;

procedure TBoardView.PlaceMemo;
var
  Item: TJson;
  Words: TBoardWords;
  Place: TPoint;
  Look: TConnectorLook;
  W, H: Integer;
  Color: TSlideColor;
begin
  if not Editing then
    Exit;
  Item := FSession.Find(FEditedId);
  if Item = nil then
    Exit;
  if TextIn(Item, 'kind') = 'table' then
    Words := CellWords(Item, FCell.Y, FCell.X)
  else if TextIn(Item, 'kind') = 'connector' then
  begin
    Look := ConnectorLookOf(FSession.Doc, Item);
    Words := Default(TBoardWords);
    Words.Area := BoardRect(Look.Middle.X - 70, Look.Middle.Y - 14, 140, 28);
    Words.Size := 12.5;
    Words.Align := 'center';
    Words.Color := BoardColor(BoardInk);
  end
  else
    WordsOf(Item, Words);
  { Text that is too small to read is not typed that small. }
  FMemo.Font.Height := -EnsureRange(Round(Words.Size * FScale), 12, 96);
  if Words.Bold then
    FMemo.Font.Style := [fsBold]
  else
    FMemo.Font.Style := [];
  Color := Words.Color;
  FMemo.Font.Color := RGB(Color shr 16 and 255, Color shr 8 and 255, Color and 255);
  if Words.Align = 'center' then
    FMemo.Alignment := taCenter
  else if Words.Align = 'right' then
    FMemo.Alignment := taRightJustify
  else
    FMemo.Alignment := taLeftJustify;
  Place := ToView(BoardPoint(Words.Area.X, Words.Area.Y));
  W := Max(Round(Words.Area.W * FScale), 60);
  H := Max(Round(Words.Area.H * FScale), -FMemo.Font.Height * 3 div 2 + 4);
  FMemo.SetBounds(Place.X, Place.Y, W, H);
end;

procedure TBoardView.EndEdit(Keep: Boolean);
var
  Id, Text, Kind, Name: string;
  Item, Steps, Step, Props, Rich, Patch, Cells: TJson;
  Size: TBoardPoint;
begin
  if not Editing or FEndingEdit then
    Exit;
  FEndingEdit := True;
  try
    Id := FEditedId;
    Text := StringReplace(StringReplace(FMemo.Text, #13#10, #10, [rfReplaceAll]), #13, #10,
      [rfReplaceAll]);
    FEditedId := '';
    FPainter.Editing := '';
    if HandleAllocated and FMemo.Focused and CanFocus then
      SetFocus;
    FMemo.Visible := False;
    Invalidate;
    Item := FSession.Find(Id);
    if Item = nil then
      Exit;
    Kind := TextIn(Item, 'kind');
    if Kind = 'table' then
    begin
      if not Keep or (CellText(Item.Find('props'), FCell.Y, FCell.X) = Text) then
        Exit;
      Patch := TJson.CreateObject;
      Cells := TJson.CreateArray;
      Patch.Put('cells', Cells);
      Step := Cells.Add(TJson.CreateObject);
      Step.Put('row', FCell.Y);
      Step.Put('col', FCell.X);
      Step.Put('text', Text);
      FSession.ChangeTable(Id, Patch);
      Exit;
    end;
    Name := 'text';
    if Kind = 'connector' then
      Name := 'label';
    Rich := Item.Find('props').Find(Name);
    { A text that nothing was written into goes away again. }
    if (Kind = 'text') and (Trim(Text) = '') and ((RichToPlain(Rich) = '') or Keep) then
    begin
      FSession.Select([Id]);
      FSession.DeleteSelected;
      Exit;
    end;
    if not Keep or (RichToPlain(Rich) = Text) then
      Exit;
    Steps := TJson.CreateArray;
    Step := Steps.Add(TJson.CreateObject);
    Step.Put('op', 'update');
    Step.Put('id', Id);
    Props := TJson.CreateObject;
    Props.Put(Name, RichWithText(Rich, Text));
    Step.Put('props', Props);
    if Kind = 'text' then
    begin
      Size := TextBoxSize(Text, NumberOf(Item.Find('props'), 'fontSize', TextFontSize),
        HasTextBox(Item.Find('props')));
      Step.Put('width', Max(Size.X, NumberOf(Item, 'width')));
      Step.Put('height', Max(Size.Y, 24));
    end;
    FSession.Run(Steps);
  finally
    FEndingEdit := False;
  end;
end;

procedure TBoardView.MemoExit(Sender: TObject);
begin
  EndEdit;
end;

procedure TBoardView.MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
var
  Id: string;
  Item, Props: TJson;
  Row, Column, Rows, Columns: Integer;
  Frame: TBoardRect;
  Old: string;
begin
  Id := FEditedId;
  Item := FSession.Find(Id);
  if (Key = vkEscape) and (Item <> nil) then
  begin
    Key := 0;
    { What was written stays, as in the original. }
    EndEdit;
    Exit;
  end;
  if Item = nil then
    Exit;
  if (Key = vkReturn) and (Shift * [ssMeta, ssCtrl] <> []) then
  begin
    Key := 0;
    EndEdit;
    Exit;
  end;
  if (TextIn(Item, 'kind') = 'table') and ((Key = vkTab) or
    (Key = vkReturn) and not (ssShift in Shift)) then
  begin
    Props := Item.Find('props');
    Rows := Props.Find('rowIds').Count;
    Columns := Props.Find('colIds').Count;
    Row := FCell.Y;
    Column := FCell.X;
    if Key = vkReturn then
      Inc(Row)
    else if ssShift in Shift then
      Dec(Column)
    else
      Inc(Column);
    Key := 0;
    if Column >= Columns then
    begin
      Column := 0;
      Inc(Row);
    end
    else if Column < 0 then
    begin
      Column := Columns - 1;
      Dec(Row);
    end;
    EndEdit;
    if (Row >= 0) and (Row < Rows) then
      EditText(Id, Row, Column);
    Exit;
  end;
  if (Key = vkReturn) and (TextIn(Item, 'kind') = 'connector') then
  begin
    Key := 0;
    EndEdit;
    Exit;
  end;
  if (Key = vkTab) and (TextIn(Item, 'kind') = 'sticky') then
  begin
    { Another note beside of this one }
    Key := 0;
    Frame := FrameOf(Item);
    Old := FStickyColor;
    FStickyColor := TextIn(Item.Find('props'), 'color', Old);
    AddNote(Frame.Right + 24 + 104, Frame.Y + 104, True);
    FStickyColor := Old;
  end
  else if Key = vkTab then
  begin
    Key := 0;
    EndEdit;
  end;
end;

{ Places }

function TBoardView.ToBoard(X, Y: Double): TBoardPoint;
begin
  Result.X := (X - FOffsetX) / FScale;
  Result.Y := (Y - FOffsetY) / FScale;
end;

function TBoardView.ToView(const Point: TBoardPoint): TPoint;
begin
  Result := Classes.Point(Round(Point.X * FScale + FOffsetX), Round(Point.Y * FScale + FOffsetY));
end;

procedure TBoardView.SetScale(Value: Double);
begin
  Zoom(Value / FScale, ClientWidth div 2, ClientHeight div 2);
end;

procedure TBoardView.Zoom(Factor: Double; X, Y: Integer);
var
  Kept: TBoardPoint;
begin
  Kept := ToBoard(X, Y);
  FScale := EnsureRange(FScale * Factor, SmallestScale, LargestScale);
  FOffsetX := X - Kept.X * FScale;
  FOffsetY := Y - Kept.Y * FScale;
  FFitting := False;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TBoardView.ZoomToFit;
const
  Edge = 40;
var
  Box: TBoardRect;
begin
  Box := PageBox(FSession.PageIndex);
  FScale := EnsureRange(Min(Max(40, ClientWidth - 2 * Edge) / Box.W,
    Max(40, ClientHeight - 2 * Edge) / Box.H), SmallestScale, 1);
  FOffsetX := Round(ClientWidth / 2 - Box.Center.X * FScale);
  FOffsetY := Round(ClientHeight / 2 - Box.Center.Y * FScale);
  { Stays so until the page is moved, because the control often gets its size later }
  FFitting := True;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TBoardView.MakeVisible(const Id: string);
const
  Edge = 24;
var
  Box: TBoardRect;
  DX, DY: Double;

  function Shift(First, Last, Room: Double): Double;
  begin
    Result := 0;
    if Last > Room - Edge then
      Result := Room - Edge - Last;
    if First + Result < Edge then
      Result := Edge - First;
  end;

begin
  if FSession.Find(Id) = nil then
    Exit;
  Box := FSession.BoundsOf(FSession.Find(Id));
  DX := Shift(Box.X * FScale + FOffsetX, Box.Right * FScale + FOffsetX, ClientWidth);
  DY := Shift(Box.Y * FScale + FOffsetY, Box.Bottom * FScale + FOffsetY, ClientHeight);
  if (DX = 0) and (DY = 0) then
    Exit;
  FOffsetX := FOffsetX + DX;
  FOffsetY := FOffsetY + DY;
  FFitting := False;
  Invalidate;
end;

procedure TBoardView.Resize;
begin
  inherited Resize;
  if FFitting then
    ZoomToFit
  else
    PlaceMemo;
end;

function TBoardView.CanResize: Boolean;
var
  I: Integer;
  Item: TJson;
begin
  Result := (FSession.Selection.Count > 0) and not Editing;
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Item := FSession.Find(FSession.Selection[I]);
    if IsLocked(Item) or (TextIn(Item, 'kind') = 'connector') then
      Exit(False);
  end;
end;

{ The place of a handle on a box, in parts of its size }
function HandlePlace(const Handle: string): TBoardPoint;
begin
  Result := BoardPoint(0.5, 0.5);
  if Pos('w', Handle) > 0 then
    Result.X := 0
  else if Pos('e', Handle) > 0 then
    Result.X := 1;
  if Pos('n', Handle) > 0 then
    Result.Y := 0
  else if Pos('s', Handle) > 0 then
    Result.Y := 1;
end;

function TBoardView.HandleAt(X, Y: Integer): string;
const
  { Above, right, below, left }
  Ports: array[0..3] of string = ('n', 'e', 's', 'w');
var
  Box: TBoardRect;
  Item: TJson;
  I: Integer;
  Look: TConnectorLook;
  Angle, S, C, PX, PY: Double;
  At: TBoardPoint;

  function IsNear(PX, PY: Double; Reach: Double = HandleReach): Boolean;
  begin
    Result := Hypot(PX - X, PY - Y) <= Reach;
  end;

  { A place on the box, with a distance in points of the screen }
  function OnBox(const Place: TBoardPoint; OutX, OutY: Double; Reach: Double): Boolean;
  begin
    PX := (Box.X + Box.W * Place.X - Box.Center.X) * FScale + OutX;
    PY := (Box.Y + Box.H * Place.Y - Box.Center.Y) * FScale + OutY;
    Result := IsNear(Box.Center.X * FScale + FOffsetX + PX * C - PY * S,
      Box.Center.Y * FScale + FOffsetY + PX * S + PY * C, Reach);
  end;

begin
  Result := '';
  if (FTool <> btSelect) or not FSession.SelectionBounds(Box) or Editing then
    Exit;
  Item := FSession.Selected;
  if (Item <> nil) and (TextIn(Item, 'kind') = 'connector') and not IsLocked(Item) then
  begin
    Look := ConnectorLookOf(FSession.Doc, Item);
    if Length(Look.Full.Points) < 4 then
      Exit;
    if IsNear(Look.Full.Points[0] * FScale + FOffsetX, Look.Full.Points[1] * FScale + FOffsetY) then
      Exit('start');
    I := High(Look.Full.Points);
    if IsNear(Look.Full.Points[I - 1] * FScale + FOffsetX,
      Look.Full.Points[I] * FScale + FOffsetY) then
      Result := 'end';
    Exit;
  end;
  if not CanResize then
    Exit;
  Angle := 0;
  if Item <> nil then
    Angle := NumberOf(Item, 'rotation');
  SinCos(Angle * Pi / 180, S, C);
  { A box that is small on the screen has only its corners. }
  for I := 0 to 7 do
    if (Length(Handles[I]) = 2) or (Handles[I][1] in ['n', 's']) and (Box.W * FScale > 40) or
      (Handles[I][1] in ['e', 'w']) and (Box.H * FScale > 40) then
      if OnBox(HandlePlace(Handles[I]), 0, 0, HandleReach) then
        Exit(Handles[I]);
  if Item = nil then
    Exit;
  if OnBox(BoardPoint(0.5, 0), 0, -TurnDistance - PortDistance, HandleReach + 2) then
    Exit('turn');
  if TextIn(Item, 'kind') <> 'stroke' then
    for I := 0 to 3 do
    begin
      At := HandlePlace(Ports[I]);
      if OnBox(At, (At.X - 0.5) * 2 * PortDistance, (At.Y - 0.5) * 2 * PortDistance,
        HandleReach) then
        Exit('port' + IntToStr(I));
    end;
end;

function TBoardView.CursorAt(X, Y: Integer): TCursor;
var
  Handle: string;
begin
  if FSpaceDown or (FTool = btHand) then
    Exit(crHandPoint);
  if FTool <> btSelect then
    Exit(crCross);
  Handle := HandleAt(X, Y);
  if (Handle = 'nw') or (Handle = 'se') then
    Result := crSizeNWSE
  else if (Handle = 'ne') or (Handle = 'sw') then
    Result := crSizeNESW
  else if (Handle = 'n') or (Handle = 's') then
    Result := crSizeNS
  else if (Handle = 'e') or (Handle = 'w') then
    Result := crSizeWE
  else if Handle = 'turn' then
    Result := crHandPoint
  else if Handle <> '' then
    Result := crCross
  else if FSession.ItemAt(ToBoard(X, Y), 6 / FScale) <> nil then
    Result := crSizeAll
  else
    Result := crDefault;
end;

{ The small map in the corner }

function TBoardView.MapPlace(out Box, World: TBoardRect; out Factor: Double): Boolean;
var
  Seen: TBoardRect;
begin
  Result := FShowsMap and (ClientWidth > 520) and (ClientHeight > 320) and
    (BoardObjects(FSession.Doc).Count > 0);
  if not Result then
    Exit;
  Seen.X := ToBoard(0, 0).X;
  Seen.Y := ToBoard(0, 0).Y;
  Seen.W := ClientWidth / FScale;
  Seen.H := ClientHeight / FScale;
  World := UnionRect(PageBox(FSession.PageIndex), Seen);
  Factor := Min(MapWidth / World.W, MapHeight / World.H);
  Box := BoardRect(ClientWidth - MapWidth - MapEdge, ClientHeight - MapHeight - MapEdge, MapWidth,
    MapHeight);
end;

procedure TBoardView.ToMap(X, Y: Integer);
var
  Box, World: TBoardRect;
  Factor: Double;
begin
  if not MapPlace(Box, World, Factor) then
    Exit;
  FOffsetX := ClientWidth / 2 - (World.Center.X + (X - Box.Center.X) / Factor) * FScale;
  FOffsetY := ClientHeight / 2 - (World.Center.Y + (Y - Box.Center.Y) / Factor) * FScale;
  FFitting := False;
  Invalidate;
end;

{ The mouse }

procedure TBoardView.StartMove(Copies: Boolean);
var
  I: Integer;
  List: TList;
  Kind: string;
begin
  FreeAndNil(FPreview);
  FPreview := FSession.Doc.Clone;
  FCopies := Copies;
  FMoved := False;
  FGuides := nil;
  FSession.SelectionBounds(FOriginal);
  FOthers := nil;
  List := PageObjects(FSession.Doc, FSession.PageId);
  try
    for I := 0 to List.Count - 1 do
    begin
      Kind := TextIn(TJson(List[I]), 'kind');
      if (Kind <> 'connector') and (Kind <> 'stroke') and
        not FSession.IsSelected(TextIn(TJson(List[I]), 'id')) then
        FOthers := Concat(FOthers, [FrameOf(TJson(List[I]))]);
    end;
  finally
    List.Free;
  end;
end;

procedure TBoardView.Moving(X, Y: Double; Free: Boolean);
var
  DX, DY: Double;
  I, J: Integer;
  Item, Source, Props, Old: TJson;
  Name: string;
begin
  FGuides := nil;
  if not Free then
  begin
    FGuides := SnapGuides(BoardRect(FOriginal.X + X, FOriginal.Y + Y, FOriginal.W, FOriginal.H),
      FOthers, 6 / FScale, DX, DY);
    X := X + DX;
    Y := Y + DY;
  end;
  X := Floor(X + 0.5);
  Y := Floor(Y + 0.5);
  FLast := BoardPoint(X, Y);
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Source := FSession.Find(FSession.Selection[I]);
    if IsLocked(Source) then
      Continue;
    Item := FindObject(FPreview, FSession.Selection[I]);
    if TextIn(Source, 'kind') <> 'connector' then
    begin
      Item.Put('x', Floor(NumberOf(Source, 'x') + X + 0.5));
      Item.Put('y', Floor(NumberOf(Source, 'y') + Y + 0.5));
      Continue;
    end;
    { Ends that hold on to something go with that. }
    Props := Source.Find('props').Clone;
    for Name in ['start', 'end'] do
      if TextIn(Props.Find(Name), 'objectId') = '' then
      begin
        Props.Find(Name).Put('x', NumberOf(Props.Find(Name), 'x') + X);
        Props.Find(Name).Put('y', NumberOf(Props.Find(Name), 'y') + Y);
      end;
    Old := Props.Find('waypoints');
    if IsList(Old) then
      for J := 0 to Old.Count - 1 do
      begin
        Old[J].Put('x', NumberOf(Old[J], 'x') + X);
        Old[J].Put('y', NumberOf(Old[J], 'y') + Y);
      end;
    Item.Put('props', Props);
  end;
  Invalidate;
end;

{ Makes a step of what the preview has changed in the selection }
procedure TBoardView.TakePreview(const Fields: array of string);
var
  Steps, Step, Item, Source: TJson;
  I: Integer;
  Field: string;
begin
  if FPreview = nil then
    Exit;
  Steps := TJson.CreateArray;
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Source := FSession.Find(FSession.Selection[I]);
    Item := FindObject(FPreview, FSession.Selection[I]);
    if (Item = nil) or SameJson(Item, Source) then
      Continue;
    Step := Steps.Add(TJson.CreateObject);
    Step.Put('op', 'update');
    Step.Put('id', FSession.Selection[I]);
    if TextIn(Item, 'kind') = 'connector' then
      Step.Put('props', Item.Find('props').Clone)
    else
      for Field in Fields do
        Step.Put(Field, Item.Find(Field).Clone);
  end;
  FreeAndNil(FPreview);
  FSession.Run(Steps);
  Invalidate;
end;

procedure TBoardView.PutPreview(const Id: string; const Frame: TBoardRect);
var
  Item: TJson;
begin
  Item := FindObject(FPreview, Id);
  Item.Put('x', Floor(Frame.X + 0.5));
  Item.Put('y', Floor(Frame.Y + 0.5));
  Item.Put('width', Max(24, Floor(Frame.W + 0.5)));
  Item.Put('height', Max(20, Floor(Frame.H + 0.5)));
end;

procedure TBoardView.Resizing(const Point: TBoardPoint; KeepShape: Boolean);
var
  Box, Frame: TBoardRect;
  I: Integer;
  SX, SY, Angle, S, C, DX, DY, OldX, OldY: Double;
  Item: TJson;
begin
  DX := Point.X - FDown.X;
  DY := Point.Y - FDown.Y;
  Item := FSession.Selected;
  if Item <> nil then
  begin
    Angle := NumberOf(Item, 'rotation') * Pi / 180;
    SinCos(-Angle, S, C);
    OldX := DX;
    DX := OldX * C - DY * S;
    DY := OldX * S + DY * C;
    Box := ResizedBox(FrameOf(Item), FHandle, DX, DY, KeepShape);
    if Angle <> 0 then
    begin
      { The corner on the other side stays where it is seen. }
      Frame := FrameOf(Item);
      OldX := Box.Center.X - Frame.Center.X;
      OldY := Box.Center.Y - Frame.Center.Y;
      SinCos(Angle, S, C);
      Box.X := Box.X - OldX + OldX * C - OldY * S;
      Box.Y := Box.Y - OldY + OldX * S + OldY * C;
    end;
    PutPreview(TextIn(Item, 'id'), Box);
  end
  else
  begin
    Box := ResizedBox(FOriginal, FHandle, DX, DY, KeepShape, 40, 32);
    SX := Box.W / FOriginal.W;
    SY := Box.H / FOriginal.H;
    for I := 0 to FSession.Selection.Count - 1 do
    begin
      Frame := FrameOf(FSession.Find(FSession.Selection[I]));
      PutPreview(FSession.Selection[I], BoardRect(Box.X + (Frame.X - FOriginal.X) * SX,
        Box.Y + (Frame.Y - FOriginal.Y) * SY, Frame.W * SX, Frame.H * SY));
    end;
  end;
  Invalidate;
end;

procedure TBoardView.Erase(const Point: TBoardPoint);
var
  List: TList;
  I: Integer;
  Id: string;
begin
  List := PageObjects(FSession.Doc, FSession.PageId);
  try
    for I := 0 to List.Count - 1 do
    begin
      Id := TextIn(TJson(List[I]), 'id');
      if not IsLocked(TJson(List[I])) and (FErased.IndexOf(Id) < 0) and
        FSession.Hits(TJson(List[I]), Point, 8 / FScale) then
      begin
        FErased.Add(Id);
        Invalidate;
      end;
    end;
  finally
    List.Free;
  end;
end;

procedure TBoardView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Item: TJson;
  Id: string;
  Box, World: TBoardRect;
  Factor: Double;
  Ids: TStringList;
begin
  inherited MouseDown(Button, Shift, X, Y);
  if CanFocus and not Focused then
    SetFocus;
  EndEdit;
  FDownX := X;
  FDownY := Y;
  FOldX := X;
  FOldY := Y;
  FDown := ToBoard(X, Y);
  FLast := BoardPoint(0, 0);
  FMoved := False;
  FHandle := '';
  if (Button = mbMiddle) or (Button = mbLeft) and (FSpaceDown or (FTool = btHand)) then
  begin
    FAction := baPan;
    Exit;
  end;
  Item := FSession.ItemAt(FDown, 6 / FScale);
  Id := TextIn(Item, 'id');
  if Button <> mbLeft then
  begin
    { The menu is for what lies there. }
    if Item = nil then
      FSession.Select([])
    else if not FSession.IsSelected(Id) then
    begin
      Ids := TStringList.Create;
      try
        Ids.Add(Id);
        FSession.AddGroups(Ids);
        FSession.SelectList(Ids);
      finally
        Ids.Free;
      end;
    end;
    Exit;
  end;
  if MapPlace(Box, World, Factor) and Box.Contains(X, Y) then
  begin
    FAction := baMap;
    ToMap(X, Y);
    Exit;
  end;
  case FTool of
    btSticky: AddNote(FDown.X, FDown.Y, True);
    btText: AddNote(FDown.X, FDown.Y, False);
    btShape: AddShapeAt(FDown.X, FDown.Y);
    btConnector:
      begin
        FAction := baConnect;
        FFrom := Default(TBoardAnchor);
        FTo := FFrom;
        if not FSession.AnchorAt(FDown, AttachReach / FScale, '', False, FDown, FFrom) then
          FFrom.Place := FDown;
        FTo.Place := FFrom.Place;
      end;
    btPen, btHighlighter:
      begin
        FAction := baDraw;
        SetLength(FStroke, 1);
        FStroke[0].X := FDown.X;
        FStroke[0].Y := FDown.Y;
        FStroke[0].Pressure := 0.5;
      end;
    btEraser:
      begin
        FAction := baErase;
        FErased.Clear;
        Erase(FDown);
      end;
    btSelect:
      begin
        FHandle := HandleAt(X, Y);
        if FHandle <> '' then
        begin
          StartMove(False);
          if FHandle = 'turn' then
            FAction := baTurn
          else if (FHandle = 'start') or (FHandle = 'end') then
            FAction := baEnd
          else if Copy(FHandle, 1, 4) = 'port' then
          begin
            FAction := baConnect;
            Item := FSession.Selected;
            Box := FrameOf(Item);
            FFrom := Default(TBoardAnchor);
            FFrom.ObjectId := TextIn(Item, 'id');
            case FHandle[5] of
              '0': FFrom.Place := BoardPoint(0.5, 0);
              '1': FFrom.Place := BoardPoint(1, 0.5);
              '2': FFrom.Place := BoardPoint(0.5, 1);
            else
              FFrom.Place := BoardPoint(0, 0.5);
            end;
            FFrom.X := FFrom.Place.X;
            FFrom.Y := FFrom.Place.Y;
            FFrom.Place := BoardPoint(Box.X + Box.W * FFrom.X, Box.Y + Box.H * FFrom.Y);
            FTo := Default(TBoardAnchor);
            FTo.Place := FFrom.Place;
          end
          else
            FAction := baResize;
          Exit;
        end;
        if Item = nil then
        begin
          FAction := baBand;
          FAdds := ssShift in Shift;
          FBase.Assign(FSession.Selection);
          Exit;
        end;
        Ids := TStringList.Create;
        try
          Ids.Add(Id);
          FSession.AddGroups(Ids);
          if ssShift in Shift then
          begin
            { With Shift it comes to the selection, or leaves it. }
            FBase.Assign(FSession.Selection);
            if FSession.IsSelected(Id) then
              while Ids.Count > 0 do
              begin
                if FBase.IndexOf(Ids[0]) >= 0 then
                  FBase.Delete(FBase.IndexOf(Ids[0]));
                Ids.Delete(0);
              end
            else
              FBase.AddStrings(Ids);
            FSession.SelectList(FBase);
            Exit;
          end;
          if not FSession.IsSelected(Id) then
            FSession.SelectList(Ids);
        finally
          Ids.Free;
        end;
        if IsLocked(Item) then
          Exit;
        StartMove(ssAlt in Shift);
        FAction := baMove;
      end;
  end;
end;

procedure TBoardView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Point: TBoardPoint;
  Box: TBoardRect;
  List: TList;
  Ids: TStringList;
  I: Integer;
  Item, AnEnd: TJson;
  Anchor: TBoardAnchor;
begin
  inherited MouseMove(Shift, X, Y);
  Point := ToBoard(X, Y);
  if FAction = baNone then
  begin
    Cursor := CursorAt(X, Y);
    if FTool = btConnector then
    begin
      Anchor := FHover;
      if not FSession.AnchorAt(Point, AttachReach / FScale, '', False, Point, FHover) then
        FHover.ObjectId := '';
      if (Anchor.ObjectId <> FHover.ObjectId) or (Anchor.X <> FHover.X) or
        (Anchor.Y <> FHover.Y) then
        Invalidate;
    end;
    Exit;
  end;
  if not FMoved and not (FAction in [baPan, baDraw, baErase, baMap]) and
    (Hypot(X - FDownX, Y - FDownY) < 4) then
    Exit;
  FMoved := True;
  case FAction of
    baPan:
      begin
        FOffsetX := FOffsetX + X - FOldX;
        FOffsetY := FOffsetY + Y - FOldY;
        FFitting := False;
        FOldX := X;
        FOldY := Y;
        Invalidate;
      end;
    baMap: ToMap(X, Y);
    baBand:
      begin
        FOldX := X;
        FOldY := Y;
        Box := BoardRect(Min(Point.X, FDown.X), Min(Point.Y, FDown.Y), Abs(Point.X - FDown.X),
          Abs(Point.Y - FDown.Y));
        List := PageObjects(FSession.Doc, FSession.PageId);
        Ids := TStringList.Create;
        try
          for I := 0 to List.Count - 1 do
            if not IsLocked(TJson(List[I])) and FSession.Meets(TJson(List[I]), Box) then
              Ids.Add(TextIn(TJson(List[I]), 'id'));
          FSession.AddGroups(Ids);
          if FAdds then
            Ids.AddStrings(FBase);
          FSession.SelectList(Ids);
        finally
          Ids.Free;
          List.Free;
        end;
        Invalidate;
      end;
    baMove: Moving(Point.X - FDown.X, Point.Y - FDown.Y, Shift * [ssMeta, ssCtrl] <> []);
    baResize: Resizing(Point, ssShift in Shift);
    baTurn:
      begin
        Item := FSession.Selected;
        FindObject(FPreview, TextIn(Item, 'id')).Put('rotation',
          TurnedTo(FrameOf(Item).Center, Point, ssShift in Shift));
        Invalidate;
      end;
    baEnd:
      begin
        Item := FindObject(FPreview, TextIn(FSession.Selected, 'id'));
        AnEnd := TJson.CreateObject;
        if FSession.AnchorAt(Point, AttachReach / FScale, TextIn(Item, 'id'), False, Point,
          FHover) then
        begin
          AnEnd.Put('objectId', FHover.ObjectId);
          AnEnd.Put('anchorX', FHover.X);
          AnEnd.Put('anchorY', FHover.Y);
        end
        else
        begin
          FHover.ObjectId := '';
          AnEnd.Put('x', Floor(Point.X + 0.5));
          AnEnd.Put('y', Floor(Point.Y + 0.5));
        end;
        Item.Find('props').Put(FHandle, AnEnd);
        Invalidate;
      end;
    baConnect:
      begin
        FTo := Default(TBoardAnchor);
        if not FSession.AnchorAt(Point, AttachReach / FScale, FFrom.ObjectId, True, FFrom.Place,
          FTo) then
          FTo.Place := Point;
        { The side that looks to the other end }
        if FFrom.ObjectId <> '' then
        begin
          Anchor := FFrom;
          if FSession.AnchorAt(FFrom.Place, 1, '', True, FTo.Place, Anchor) and
            (Anchor.ObjectId = FFrom.ObjectId) then
            FFrom := Anchor;
        end;
        FHover := FTo;
        Invalidate;
      end;
    baDraw:
      begin
        SetLength(FStroke, Length(FStroke) + 1);
        FStroke[High(FStroke)].X := Point.X;
        FStroke[High(FStroke)].Y := Point.Y;
        FStroke[High(FStroke)].Pressure := 0.5;
        Invalidate;
      end;
    baErase: Erase(Point);
  end;
end;

function EndOf(const Anchor: TBoardAnchor): TJson;
begin
  Result := TJson.CreateObject;
  if Anchor.ObjectId <> '' then
  begin
    Result.Put('objectId', Anchor.ObjectId);
    Result.Put('anchorX', Anchor.X);
    Result.Put('anchorY', Anchor.Y);
  end
  else
  begin
    Result.Put('x', Floor(Anchor.Place.X + 0.5));
    Result.Put('y', Floor(Anchor.Place.Y + 0.5));
  end;
end;

procedure TBoardView.FinishConnector;
const
  ClickLength = 180;
var
  Step: TJson;
  Normal: TBoardPoint;
begin
  if not FMoved then
  begin
    { A click makes one of its usual length. }
    Normal := BoardPoint(1, 0);
    if FFrom.ObjectId <> '' then
      EndNormal(FFrom.X, FFrom.Y, Normal);
    FTo := Default(TBoardAnchor);
    FTo.Place := BoardPoint(FFrom.Place.X + Normal.X * ClickLength,
      FFrom.Place.Y + Normal.Y * ClickLength);
  end;
  Step := TJson.CreateObject;
  Step.Put('kind', 'connector');
  Step.Put('start', EndOf(FFrom));
  Step.Put('end', EndOf(FTo));
  if (FFrom.ObjectId <> '') or (FTo.ObjectId <> '') or (FRouting = 'elbow') then
    Step.Put('routing', FRouting)
  else
    Step.Put('routing', 'straight');
  Step.Put('color', FConnectorColor);
  Step.Put('strokeWidth', 2);
  Step.Put('startHead', 'none');
  Step.Put('endHead', 'arrow');
  Step.Put('lineStyle', 'solid');
  FHover.ObjectId := '';
  FTool := btSelect;
  FSession.Add(Step);
  if Assigned(FOnTool) then
    FOnTool(Self);
end;

procedure TBoardView.FinishStroke;
var
  Step, Points, Point: TJson;
  I: Integer;
  Box: TBoardRect;
begin
  Box := BoardRect(FStroke[0].X, FStroke[0].Y, 0, 0);
  for I := 1 to High(FStroke) do
    Box := UnionRect(Box, BoardRect(FStroke[I].X, FStroke[I].Y, 0, 0));
  Step := TJson.CreateObject;
  Step.Put('kind', 'stroke');
  Step.Put('x', Box.X);
  Step.Put('y', Box.Y);
  Step.Put('width', Max(8, Box.W));
  Step.Put('height', Max(8, Box.H));
  if FTool = btHighlighter then
  begin
    Step.Put('tool', 'highlighter');
    Step.Put('color', FMarkerColor);
    Step.Put('strokeWidth', FMarkerWidth);
    Step.Put('opacity', 0.35);
  end
  else
  begin
    Step.Put('tool', 'pen');
    Step.Put('color', FPenColor);
    Step.Put('strokeWidth', FPenWidth);
    Step.Put('opacity', 1);
  end;
  Points := TJson.CreateArray;
  Step.Put('points', Points);
  for I := 0 to High(FStroke) do
  begin
    Point := Points.Add(TJson.CreateArray);
    Point.Add(TJson.CreateNumber(FStroke[I].X - Box.X));
    Point.Add(TJson.CreateNumber(FStroke[I].Y - Box.Y));
    Point.Add(TJson.CreateNumber(FStroke[I].Pressure));
  end;
  FStroke := nil;
  FSession.Add(Step);
  { The next stroke is not to be drawn over the frame of this one. }
  FSession.Select([]);
end;

procedure TBoardView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Done: TBoardAction;
begin
  inherited MouseUp(Button, Shift, X, Y);
  Done := FAction;
  FAction := baNone;
  case Done of
    baBand:
      if not FMoved and not FAdds then
        FSession.Select([]);
    baMove:
      begin
        FGuides := nil;
        if FCopies and FMoved then
        begin
          FreeAndNil(FPreview);
          FSession.Duplicate(FLast.X, FLast.Y);
        end
        else if FMoved then
          TakePreview(['x', 'y']);
      end;
    baResize:
      if FMoved then
        TakePreview(['x', 'y', 'width', 'height']);
    baTurn:
      if FMoved then
        TakePreview(['rotation']);
    baEnd:
      begin
        FHover.ObjectId := '';
        if FMoved then
          TakePreview([]);
      end;
    baConnect: FinishConnector;
    baDraw: FinishStroke;
    baErase:
      if FErased.Count > 0 then
      begin
        FSession.SelectList(FErased);
        FErased.Clear;
        FSession.DeleteSelected;
      end;
  end;
  FreeAndNil(FPreview);
  Invalidate;
end;

procedure TBoardView.DblClick;
var
  Item: TJson;
  Kind: string;
  Point: TBoardPoint;
  Frame: TBoardRect;
begin
  inherited DblClick;
  if FTool <> btSelect then
    Exit;
  Point := ToBoard(FDownX, FDownY);
  Item := FSession.ItemAt(Point, 6 / FScale);
  if Item = nil then
    Exit;
  FAction := baNone;
  FreeAndNil(FPreview);
  Kind := TextIn(Item, 'kind');
  if Kind = 'link' then
  begin
    FSession.Select([TextIn(Item, 'id')]);
    if Assigned(FOnLink) then
      FOnLink(Self);
  end
  else if Kind = 'table' then
  begin
    Frame := CellArea(Item, 0, 0);
    EditText(TextIn(Item, 'id'),
      EnsureRange(Trunc((Point.Y - Frame.Y) / Frame.H), 0,
      Item.Find('props').Find('rowIds').Count - 1),
      EnsureRange(Trunc((Point.X - Frame.X) / Frame.W), 0,
      Item.Find('props').Find('colIds').Count - 1));
  end
  else
    EditText(TextIn(Item, 'id'));
end;

function TBoardView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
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
    FFitting := False;
    PlaceMemo;
    Invalidate;
  end;
  Result := True;
end;

{ The keyboard }

function TBoardView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Shift * [ssCtrl, ssMeta, ssAlt] = []) and ((Key = vkReturn) or (Key = vkEscape) and
    ((FSession.Selection.Count > 0) or (FAction <> baNone) or (FTool <> btSelect)));
end;

procedure TBoardView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Pressed: Word;
  Step: Double;
begin
  inherited KeyDown(Key, Shift);
  Pressed := Key;
  if (Shift * [ssCtrl, ssMeta] <> []) and (Shift * [ssAlt, ssShift] = []) then
  begin
    { The others are in the menus. These are also for the field for writing, so they cannot be. }
    case Pressed of
      Ord('C'): CopyToClipboard;
      Ord('X'): CutToClipboard;
      Ord('V'): PasteFromClipboard;
      Ord('A'): FSession.SelectAll;
    else
      Exit;
    end;
    Key := 0;
    Exit;
  end;
  if Shift * [ssCtrl, ssMeta, ssAlt] <> [] then
    Exit;
  Key := 0;
  Step := 1;
  if ssShift in Shift then
    Step := 10;
  case Pressed of
    vkReturn, vkF2:
      if FSession.Selected <> nil then
        EditText(FSession.Selection[0]);
    vkDelete, vkBack: FSession.DeleteSelected;
    vkLeft: Nudge(-Step, 0);
    vkRight: Nudge(Step, 0);
    vkUp: Nudge(0, -Step);
    vkDown: Nudge(0, Step);
    vkSpace: FSpaceDown := True;
    Ord('V'): Tool := btSelect;
    Ord('N'): Tool := btSticky;
    Ord('T'): Tool := btText;
    Ord('R'): Tool := btShape;
    Ord('L'): Tool := btConnector;
    Ord('P'): Tool := btPen;
    Ord('H'): Tool := btHighlighter;
    Ord('E'): Tool := btEraser;
    vkEscape:
      if FAction <> baNone then
      begin
        FAction := baNone;
        FreeAndNil(FPreview);
        FStroke := nil;
        FErased.Clear;
        FGuides := nil;
        FHover.ObjectId := '';
        Invalidate;
      end
      else if FTool <> btSelect then
        Tool := btSelect
      else if FSession.Selection.Count > 0 then
        FSession.Select([])
      else
        Key := Pressed;
  else
    Key := Pressed;
  end;
end;

procedure TBoardView.KeyUp(var Key: Word; Shift: TShiftState);
begin
  inherited KeyUp(Key, Shift);
  if Key = vkSpace then
    FSpaceDown := False;
end;

procedure TBoardView.DoExit;
begin
  inherited DoExit;
  FSpaceDown := False;
end;

{ Drawing }

function Pen(const Color: string; Width: Double; Opacity: Double = 1): TSlidePen;
begin
  Result := Default(TSlidePen);
  Result.Color := WithOpacity(BoardColor(Color), Opacity);
  Result.Width := Width;
  Result.Cap := 'round';
  Result.Join := 'round';
end;

function Dot(X, Y, Radius: Double): TSlidePath;
begin
  Result.Clear;
  Result.Ellipse(X, Y, Radius, Radius);
end;

{ The frame around a box, with its handles. The canvas has the units of the board. }
procedure TBoardView.DrawFrame(Canvas: TSlideCanvas; const Box: TBoardRect; Angle: Double);
var
  Path: TSlidePath;
  I: Integer;
  At: TBoardPoint;
  Unit_: Double;

  procedure Knob(X, Y, Radius: Double);
  begin
    Canvas.FillPath(Dot(X, Y, Radius * Unit_), SolidInk($FFFFFFFF));
    Canvas.StrokePath(Dot(X, Y, Radius * Unit_), Pen(Accent, 1.5 * Unit_));
  end;

begin
  Unit_ := 1 / FScale;
  Canvas.Save;
  if Angle <> 0 then
  begin
    Canvas.Move(Box.Center.X, Box.Center.Y);
    Canvas.Turn(Angle);
    Canvas.Move(-Box.Center.X, -Box.Center.Y);
  end;
  Path.Clear;
  Path.Rect(Box.X, Box.Y, Box.W, Box.H);
  Canvas.StrokePath(Path, Pen(Accent, 1.5 * Unit_));
  if CanResize and (FAction in [baNone, baResize, baTurn]) then
  begin
    for I := 0 to 7 do
    begin
      At := HandlePlace(Handles[I]);
      if (Length(Handles[I]) = 2) or (Handles[I][1] in ['n', 's']) and (Box.W * FScale > 40) or
        (Handles[I][1] in ['e', 'w']) and (Box.H * FScale > 40) then
        Knob(Box.X + Box.W * At.X, Box.Y + Box.H * At.Y, 4);
    end;
    if FSession.Selected <> nil then
    begin
      Knob(Box.Center.X, Box.Y - (TurnDistance + PortDistance) * Unit_, 5);
      if TextIn(FSession.Selected, 'kind') <> 'stroke' then
        for I := 0 to 3 do
        begin
          At := HandlePlace(Handles[I * 2 + 1]);
          Canvas.FillPath(Dot(Box.X + Box.W * At.X + (At.X - 0.5) * 2 * PortDistance * Unit_,
            Box.Y + Box.H * At.Y + (At.Y - 0.5) * 2 * PortDistance * Unit_, 4.5 * Unit_),
            SolidInk(WithOpacity(BoardColor(Accent), 0.45)));
        end;
    end;
  end;
  Canvas.Restore;
end;

procedure TBoardView.DrawSelection(Canvas: TSlideCanvas; Doc: TJson);
var
  I: Integer;
  Item: TJson;
  Look: TConnectorLook;
  Box, All: TBoardRect;
  Path: TSlidePath;
  Points: TDoubles;
  IsAlone: Boolean;
  Lock: TSlidePen;
begin
  IsAlone := FSession.Selection.Count = 1;
  All := BoardRect(0, 0, 0, 0);
  for I := 0 to FSession.Selection.Count - 1 do
  begin
    Item := FindObject(Doc, FSession.Selection[I]);
    if Item = nil then
      Continue;
    if TextIn(Item, 'kind') = 'connector' then
    begin
      Look := ConnectorLookOf(Doc, Item);
      Canvas.StrokePath(Look.Full, Pen(Accent, NumberOf(Item.Find('props'), 'strokeWidth', 2) + 9,
        0.24));
      Points := Look.Full.Points;
      if IsAlone and (Length(Points) >= 4) and not IsLocked(Item) then
      begin
        Canvas.FillPath(Dot(Points[0], Points[1], 5 / FScale), SolidInk($FFFFFFFF));
        Canvas.StrokePath(Dot(Points[0], Points[1], 5 / FScale), Pen(Accent, 1.5 / FScale));
        Canvas.FillPath(Dot(Points[High(Points) - 1], Points[High(Points)], 5 / FScale),
          SolidInk($FFFFFFFF));
        Canvas.StrokePath(Dot(Points[High(Points) - 1], Points[High(Points)], 5 / FScale),
          Pen(Accent, 1.5 / FScale));
      end;
      Box := FSession.BoundsOf(Item);
    end
    else
    begin
      Box := FrameOf(Item);
      if IsLocked(Item) then
      begin
        { A dashed frame for what cannot be changed }
        Path.Clear;
        Path.Rect(Box.X, Box.Y, Box.W, Box.H);
        Lock := Pen('#6E685F', 1.5 / FScale);
        Lock.Dash := [5 / FScale, 4 / FScale];
        Canvas.StrokePath(Path, Lock);
      end
      else if IsAlone then
        DrawFrame(Canvas, Box, NumberOf(Item, 'rotation'))
      else
      begin
        Path.Clear;
        Path.Rect(Box.X, Box.Y, Box.W, Box.H);
        Canvas.StrokePath(Path, Pen(Accent, 1 / FScale, 0.6));
      end;
    end;
    if I = 0 then
      All := Box
    else
      All := UnionRect(All, Box);
  end;
  if (FSession.Selection.Count > 1) and (All.W > 0) then
    DrawFrame(Canvas, All, 0);
end;

procedure TBoardView.DrawPreview(Canvas: TSlideCanvas);
var
  Path: TSlidePath;
  Guide: TBoardGuide;
  Item, Props: TJson;
  Box: TBoardRect;
  Point: TBoardPoint;
begin
  if (FAction = baDraw) and (FStroke <> nil) then
    if FTool = btHighlighter then
      Canvas.FillPath(StrokeOutline(FStroke, FMarkerWidth, True),
        SolidInk(WithOpacity(BoardColor(FMarkerColor), 0.35)))
    else
      Canvas.FillPath(StrokeOutline(FStroke, FPenWidth, False), SolidInk(BoardColor(FPenColor)));
  if FHover.ObjectId <> '' then
  begin
    Box := FrameOf(FSession.Find(FHover.ObjectId));
    Path.Clear;
    Path.RoundRect(Box.X, Box.Y, Box.W, Box.H, 6 / FScale);
    Canvas.StrokePath(Path, Pen(Live, 2 / FScale));
    Canvas.FillPath(Dot(FHover.Place.X, FHover.Place.Y, 5 / FScale), SolidInk(BoardColor(Live)));
  end;
  if (FAction = baConnect) and FMoved then
  begin
    Item := TJson.CreateObject;
    try
      Item.Put('id', ' ');
      Item.Put('kind', 'connector');
      Props := TJson.CreateObject;
      Item.Put('props', Props);
      Props.Put('start', EndOf(FFrom));
      Props.Put('end', EndOf(FTo));
      if (FFrom.ObjectId <> '') or (FTo.ObjectId <> '') or (FRouting = 'elbow') then
        Props.Put('routing', FRouting)
      else
        Props.Put('routing', 'straight');
      Props.Put('endHead', 'arrow');
      Props.Put('color', FConnectorColor);
      Props.Put('strokeWidth', 2);
      FPainter.DrawItem(Canvas, FSession.Doc, Item);
    finally
      Item.Free;
    end;
  end;
  for Guide in FGuides do
  begin
    Path.Clear;
    if Guide.Upright then
    begin
      Path.M(Guide.Value, Guide.First);
      Path.L(Guide.Value, Guide.Last);
    end
    else
    begin
      Path.M(Guide.First, Guide.Value);
      Path.L(Guide.Last, Guide.Value);
    end;
    Canvas.StrokePath(Path, Pen(Live, 1 / FScale));
  end;
  if (FAction = baBand) and FMoved then
  begin
    Point := ToBoard(FOldX, FOldY);
    Path.Clear;
    Path.Rect(Min(Point.X, FDown.X), Min(Point.Y, FDown.Y), Abs(Point.X - FDown.X),
      Abs(Point.Y - FDown.Y));
    Canvas.FillPath(Path, SolidInk(WithOpacity(BoardColor(Accent), 0.08)));
    Canvas.StrokePath(Path, Pen(Accent, 1 / FScale));
  end;
end;

procedure TBoardView.DrawMap(Canvas: TSlideCanvas);
var
  Box, World, Frame: TBoardRect;
  Factor: Double;
  Path: TSlidePath;
  List: TList;
  I: Integer;
  Color: TSlideColor;
begin
  if not MapPlace(Box, World, Factor) then
    Exit;
  Path.Clear;
  Path.RoundRect(Box.X, Box.Y, Box.W, Box.H, 8);
  Canvas.Save;
  Canvas.FillPath(Path, SolidInk($F2FFFFFF));
  Canvas.StrokePath(Path, Pen('#E4DFD5', 1));
  Canvas.Clip(Path);
  Canvas.Move(Box.Center.X, Box.Center.Y);
  Canvas.Stretch(Factor, Factor);
  Canvas.Move(-World.Center.X, -World.Center.Y);
  List := PageObjects(FSession.Doc, FSession.PageId);
  try
    for I := 0 to List.Count - 1 do
    begin
      if TextIn(TJson(List[I]), 'kind') = 'connector' then
        Continue;
      Frame := FrameOf(TJson(List[I]));
      Color := $FFD4CEC3;
      if TextIn(TJson(List[I]), 'kind') = 'sticky' then
        Color := BoardColor(TextIn(TJson(List[I]).Find('props'), 'color'), Color);
      Path.Clear;
      Path.Rect(Frame.X, Frame.Y, Max(Frame.W, 1 / Factor), Max(Frame.H, 1 / Factor));
      Canvas.FillPath(Path, SolidInk(Color));
    end;
  finally
    List.Free;
  end;
  Path.Clear;
  Path.Rect(ToBoard(0, 0).X, ToBoard(0, 0).Y, ClientWidth / FScale, ClientHeight / FScale);
  Canvas.StrokePath(Path, Pen(Accent, 1.5 / Factor));
  Canvas.Restore;
end;

procedure TBoardView.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
var
  Canvas: TSlideCanvas;
  Doc: TJson;
  Seen: TBoardRect;
  Path: TSlidePath;
  Page: TJson;
  I: Integer;
begin
  Canvas := NewSlideCanvas(ATarget, ACanvas);
  try
    Path.Clear;
    Path.Rect(0, 0, ClientWidth, ClientHeight);
    Canvas.Save;
    Canvas.Clip(Path);
    Canvas.FillPath(Path, SolidInk(BoardColor(BoardPaper)));
    Canvas.Move(FOffsetX, FOffsetY);
    Canvas.Stretch(FScale, FScale);
    Seen := BoardRect(ToBoard(0, 0).X, ToBoard(0, 0).Y, ClientWidth / FScale,
      ClientHeight / FScale);
    Doc := FSession.Doc;
    if FPreview <> nil then
      Doc := FPreview;
    FPainter.DrawPage(Canvas, Doc, FSession.PageId, Seen);
    Page := FSession.Page;
    if TextIn(Page, 'format') <> 'freeform' then
    begin
      { What is printed }
      Path.Clear;
      Path.Rect(0, 0, NumberOf(Page, 'width'), NumberOf(Page, 'height'));
      Canvas.StrokePath(Path, Pen('#BEB7AA', 1.2 / FScale));
    end;
    for I := 0 to FErased.Count - 1 do
      if FSession.Find(FErased[I]) <> nil then
      begin
        Seen := FSession.BoundsOf(FSession.Find(FErased[I]));
        Path.Clear;
        Path.Rect(Seen.X, Seen.Y, Seen.W, Seen.H);
        Canvas.FillPath(Path, SolidInk(WithOpacity(BoardColor(BoardPaper), 0.65)));
      end;
    DrawSelection(Canvas, Doc);
    DrawPreview(Canvas);
    Canvas.Restore;
    DrawMap(Canvas);
  finally
    Canvas.Free;
  end;
  if FOutsideColor <> clNone then
    DrawCorners(ACanvas, 0, 0, ClientWidth, ClientHeight, 10, FOutsideColor, UiBorder);
end;

procedure TBoardView.Paint;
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

end.
