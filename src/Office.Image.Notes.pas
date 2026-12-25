{ Texts, arrows, boxes and numbers that are drawn over a photo, the stickers and the places of faces
  that are covered, and lines drawn by hand. Each note is one layer: it is drawn into points here, and
  what was drawn stays in the layer as JSON, so that it can be changed until the file is saved. From
  draw/annotation.ts, note-style.ts and stroke.ts, and faces/face-marks.ts and stickers.ts of
  apps/image. }
unit Office.Image.Notes;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Json, Office.Slide.Shapes, Office.Slide.Theme, Office.Slide.Canvas,
  Office.Pdf.Raster, Office.Image.Bitmap, Office.Image.Document, Office.Image.Session,
  Office.Image.Faces;

type
  { Draws into points in memory }
  TPixelCanvas = class(TSlideCanvas)
  private
    FSurface: TPdfSurface;
    function PathOf(const Path: TSlidePath): TPdfPath;
    function PlaceOf: TPdfMatrix;
  public
    constructor Create(Width, Height: Integer);
    destructor Destroy; override;
    procedure Clip(const Path: TSlidePath); override;
    procedure SetShadow(Color: TSlideColor; DX, DY, Blur: Double); override;
    procedure FillPath(const Path: TSlidePath; const Ink: TSlideInk;
      EvenOdd: Boolean = False); override;
    procedure StrokePath(const Path: TSlidePath; const Pen: TSlidePen); override;
    procedure DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W, H: Double;
      Opacity: Double); override;
    procedure DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y, W,
      H: Double); override;
    procedure DrawLetters(const Letters: TSlideLetters); override;
    procedure BeginLayer(Opacity: Double); override;
    procedure EndLayer(X, W, Y1, Y2: Double); override;
    function Picture: TBitmapData;
  end;

  TNoteKind = (nkText, nkArrow, nkBox, nkNumber);

  { Places are in points of the picture. }
  TImageNote = record
    Kind: TNoteKind;
    { The corner of a text, the middle of a number, the tail of an arrow or a corner of a box }
    At: TFloatPoint;
    { The head of an arrow, or the other corner of a box }
    Finish: TFloatPoint;
    Text: string;
    Value: Integer;
    { The height of the letters }
    Size: Double;
    Color: string;
    Bold: Boolean;
    { What a text stands on, or '' }
    Plate: string;
    { Of the line }
    Width: Double;
  end;

  { How the next note will look }
  TNoteStyle = record
    Color, Plate: string;
    Bold: Boolean;
    Size, Width: Integer;
  end;

  TFaceMark = record
    Id: Integer;
    Box: TImageRect;
    { It may well be something else when it is not. }
    IsSure, IsCovered: Boolean;
  end;
  TFaceMarks = array of TFaceMark;

  TSticker = (stSmile, stLaugh, stBear, stCat, stRabbit, stFlower);
  TCoverKind = (ckMosaic, ckBlur, ckSticker);
  TFaceCover = record
    Kind: TCoverKind;
    { Each face gets another one. }
    IsMixed: Boolean;
    Sticker: TSticker;
  end;

const
  NoteLineHeight = 1.3;
  MostNumber = 999;
  { What a marker lies on can still be read. }
  MarkerOpacity = 0.4;
{$ifdef DARWIN}
  NoteFont = 'Apple SD Gothic Neo';
{$else}
  NoteFont = 'Malgun Gothic';
{$endif}

{ '#e03131' as an opaque color }
function InkOf(const Color: string): TSlideColor;
function NoteBounds(const Note: TImageNote): TImageRect;
function NotePadding(Size: Double): Integer;
function MovedBy(const Note: TImageNote; DX, DY: Double): TImageNote;
procedure DrawNote(Canvas: TSlideCanvas; const Note: TImageNote);
{ False for the photo, and for a layer that was turned or resized since it was drawn }
function NoteOfLayer(const Layer: TImageLayer; out Note: TImageNote): Boolean;
function SameNote(const A, B: TImageNote): Boolean;
{ The step that puts a note on top, or in the place of a layer }
function NoteCommands(Session: TImageSession; const Note: TImageNote; Layer: Integer = 0): TJson;
{ One more than the highest in the picture }
function NextNumber(const Doc: TImageDocument): Integer;
{ The topmost note at a place, or 0. Slack counts as a hit as well. }
function NoteAt(const Doc: TImageDocument; X, Y, Slack: Double): Integer;

{ Sizes that can be read when the whole picture is seen }
function FirstNoteStyle(Width, Height: Integer): TNoteStyle;
function FirstMarkerStyle(Width, Height: Integer): TNoteStyle;
function StyleOfNote(const Note: TImageNote; const Rest: TNoteStyle): TNoteStyle;
procedure SetNoteStyle(var Note: TImageNote; const Style: TNoteStyle);

{ A curve through the middles between the points, so that a quick hand leaves no corners }
function SmoothLine(const Points: TFloatPoints; Step: Double): TFloatPoints;
{ Points in short numbers, and the width }
function PathJson(const Points: TFloatPoints; Width: Double): TJson;

{ In a square with this corner. The disc of the face takes 3/4 of it. }
procedure DrawFaceSticker(Canvas: TSlideCanvas; Sticker: TSticker; X, Y, Side: Double);
function FaceSticker(Sticker: TSticker; Side: Integer): TBitmapData;
{ What the engine found, larger by the hair, the ears and the chin }
function MarksOfFaces(const Faces: TImageFaces; Width, Height: Integer): TFaceMarks;
procedure AddMark(var Marks: TFaceMarks; const Box: TImageRect; Width, Height: Integer);
{ The smallest mark at a place, or -1 }
function MarkAt(const Marks: TFaceMarks; X, Y: Double): Integer;
function CoveredCount(const Marks: TFaceMarks): Integer;
{ How large the blocks are that nobody can be made out in }
function CoverBlock(const Box: TImageRect): Integer;
{ The square of a sticker, whose disc covers all of the mark but the corners }
function StickerBox(const Box: TImageRect): TImageRect;
{ One step that covers the marks for good }
function CoverCommands(Session: TImageSession; const Marks: TFaceMarks;
  const Cover: TFaceCover): TJson;
{ The same on a picture that is smaller by a factor, to show it }
procedure CoverPicture(var B: TBitmapData; const Marks: TFaceMarks; const Cover: TFaceCover;
  Scale: Double);

implementation

uses
  Math, StrUtils, Vcl.Graphics, Vcl.VectorGraphics, Office.Slide.Text, Office.Slide.Picture,
  Office.Image.Filters;

{ TPixelCanvas }

constructor TPixelCanvas.Create(Width, Height: Integer);
begin
  inherited Create;
  FSurface := TPdfSurface.Create(Width, Height);
  FSurface.Clear(0);
end;

destructor TPixelCanvas.Destroy;
begin
  FSurface.Free;
  inherited Destroy;
end;

function TPixelCanvas.PlaceOf: TPdfMatrix;
begin
  Result := Office.Pdf.Raster.Matrix(FMatrix.A, FMatrix.B, FMatrix.C, FMatrix.D, FMatrix.E,
    FMatrix.F);
end;

function TPixelCanvas.PathOf(const Path: TSlidePath): TPdfPath;
var
  I, At: Integer;
begin
  Result.Clear;
  At := 0;
  for I := 0 to High(Path.Verbs) do
    case Path.Verbs[I] of
      Office.Slide.Shapes.pvMove:
        begin
          Result.Move(Path.Points[At], Path.Points[At + 1]);
          Inc(At, 2);
        end;
      Office.Slide.Shapes.pvLine:
        begin
          Result.Line(Path.Points[At], Path.Points[At + 1]);
          Inc(At, 2);
        end;
      Office.Slide.Shapes.pvCurve:
        begin
          Result.Curve(Path.Points[At], Path.Points[At + 1], Path.Points[At + 2],
            Path.Points[At + 3], Path.Points[At + 4], Path.Points[At + 5]);
          Inc(At, 6);
        end;
    else
      Result.Close;
    end;
end;

function PointOf(Color: TSlideColor): TRgba;
begin
  Result := RgbaBytes(Color shr 16 and 255, Color shr 8 and 255, Color and 255, 255);
end;

procedure TPixelCanvas.FillPath(const Path: TSlidePath; const Ink: TSlideInk; EvenOdd: Boolean);
begin
  if Ink.Kind <> inkNone then
    FSurface.Fill(PathOf(Path), PlaceOf, EvenOdd, FSurface.FullClip, nil, PointOf(Ink.Color), nil,
      Ink.Color shr 24, bmNormal);
end;

procedure TPixelCanvas.StrokePath(const Path: TSlidePath; const Pen: TSlidePen);
var
  Line: TPdfPen;
begin
  Line := Default(TPdfPen);
  Line.Width := Pen.Width;
  Line.Miter := 10;
  if Pen.Cap = 'round' then
    Line.Cap := 1
  else if Pen.Cap = 'square' then
    Line.Cap := 2;
  if Pen.Join = 'round' then
    Line.Join := 1
  else if Pen.Join = 'bevel' then
    Line.Join := 2;
  FSurface.Stroke(PathOf(Path), Line, PlaceOf, FSurface.FullClip, nil, PointOf(Pen.Color), nil,
    Pen.Color shr 24, bmNormal);
end;

{ The letters are black on white first. How dark a point is says how much of it they cover. }
procedure TPixelCanvas.DrawLetters(const Letters: TSlideLetters);
var
  Sheet: TBitmap;
  Drawing: TVectorCanvas;
  Target: TPlainSlideCanvas;
  Black: TSlideLetters;
  Cover: TBytes;
  P: PByte;
  X, Y: Integer;
begin
  Sheet := TBitmap.Create;
  Drawing := nil;
  Target := nil;
  try
    Sheet.PixelFormat := pf32bit;
    Sheet.SetSize(FSurface.Width, FSurface.Height);
    Sheet.Canvas.Brush.Color := clWhite;
    Sheet.Canvas.FillRect(Rect(0, 0, Sheet.Width, Sheet.Height));
    Drawing := TVectorCanvas.Create(Sheet.Canvas);
    Target := TPlainSlideCanvas.Create(Drawing);
    Target.Concat(FMatrix);
    Black := Letters;
    Black.Color := $FF000000;
    Target.DrawLetters(Black);
    SetLength(Cover, Sheet.Width * Sheet.Height);
    for Y := 0 to Sheet.Height - 1 do
    begin
      P := Sheet.ScanLine[Y];
      for X := 0 to Sheet.Width - 1 do
        Cover[Y * Sheet.Width + X] := 255 - P[X * 4 + 1];
    end;
  finally
    Target.Free;
    Drawing.Free;
    Sheet.Free;
  end;
  FSurface.FillClip(FSurface.FullClip, Cover, PointOf(Letters.Color), nil, Letters.Color shr 24,
    bmNormal);
end;

{ Notes and stickers need none of these. }

procedure TPixelCanvas.Clip(const Path: TSlidePath);
begin
end;

procedure TPixelCanvas.SetShadow(Color: TSlideColor; DX, DY, Blur: Double);
begin
end;

procedure TPixelCanvas.DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W, H,
  Opacity: Double);
begin
end;

procedure TPixelCanvas.DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y, W,
  H: Double);
begin
end;

procedure TPixelCanvas.BeginLayer(Opacity: Double);
begin
end;

procedure TPixelCanvas.EndLayer(X, W, Y1, Y2: Double);
begin
end;

function TPixelCanvas.Picture: TBitmapData;
var
  I, C, Alpha: Integer;
  P: PByte;
begin
  Result := NewBitmap(FSurface.Width, FSurface.Height);
  if Result.Px = nil then Exit;
  System.Move(FSurface.Pixels[0], Result.Px[0], Length(Result.Px));
  P := @Result.Px[0];
  for I := 1 to Result.Width * Result.Height do
  begin
    Alpha := P[3];
    if (Alpha > 0) and (Alpha < 255) then
      for C := 0 to 2 do
        P[C] := Min(255, (P[C] * 255 + Alpha div 2) div Alpha);
    Inc(P, 4);
  end;
end;

{ Notes }

var
  Metrics: TScreenMetrics;

function InkOf(const Color: string): TSlideColor;
begin
  Result := $FF000000 or LongWord(StrToIntDef('$' + Copy(Color, 2, 6), 0));
end;

function LetterStyle(Size: Double; Bold: Boolean): TLetterStyle;
begin
  Result := Default(TLetterStyle);
  Result.Font := NoteFont;
  Result.Size := Size;
  Result.Bold := Bold;
end;

function WidthOfLetters(const Text: string; const Style: TLetterStyle): Double;
begin
  if Metrics = nil then
    Metrics := TScreenMetrics.Create;
  Result := Metrics.Measure(Text, Style);
end;

function NotePadding(Size: Double): Integer;
begin
  Result := RoundAway(Size * 0.25);
end;

function HasFinish(const Note: TImageNote): Boolean;
begin
  Result := Note.Kind in [nkArrow, nkBox];
end;

{ The head grows with the line, and is never longer than the arrow. }
function HeadLength(const Note: TImageNote): Double;
begin
  Result := Min(Note.Width * 4, Max(Hypot(Note.Finish.X - Note.At.X, Note.Finish.Y - Note.At.Y),
    Note.Width));
end;

function NoteBounds(const Note: TImageNote): TImageRect;
var
  Line: string;
  Lines: TStringArray;
  Widest, Reach: Double;
  Pad, Across: Integer;
begin
  Result := ImageRect(0, 0, 1, 1);
  if Note.Kind = nkText then
  begin
    Lines := Note.Text.Split([#10]);
    Pad := NotePadding(Note.Size);
    Widest := 0;
    for Line in Lines do
      Widest := Max(Widest, WidthOfLetters(Line, LetterStyle(Note.Size, Note.Bold)));
    Result.X := RoundAway(Note.At.X);
    Result.Y := RoundAway(Note.At.Y);
    Result.Width := Max(1, Ceil(Widest) + Pad * 2);
    Result.Height := Ceil(Max(1, Length(Lines)) * Note.Size * NoteLineHeight) + Pad * 2;
    Exit;
  end;
  if Note.Kind = nkNumber then
  begin
    { The circle is one and a half letters high. }
    Across := Ceil(Note.Size * 1.5);
    Exit(ImageRect(RoundAway(Note.At.X - Across / 2), RoundAway(Note.At.Y - Across / 2), Across,
      Across));
  end;
  Reach := Note.Width / 2;
  if Note.Kind = nkArrow then
    Reach := HeadLength(Note);
  Result.X := Floor(Min(Note.At.X, Note.Finish.X) - Reach);
  Result.Y := Floor(Min(Note.At.Y, Note.Finish.Y) - Reach);
  Result.Width := Max(1, Ceil(Max(Note.At.X, Note.Finish.X) + Reach) - Result.X);
  Result.Height := Max(1, Ceil(Max(Note.At.Y, Note.Finish.Y) + Reach) - Result.Y);
end;

function MovedBy(const Note: TImageNote; DX, DY: Double): TImageNote;
begin
  Result := Note;
  Result.At := FloatPoint(Note.At.X + DX, Note.At.Y + DY);
  if HasFinish(Note) then
    Result.Finish := FloatPoint(Note.Finish.X + DX, Note.Finish.Y + DY);
end;

procedure Write(Canvas: TSlideCanvas; const Text: string; X, Baseline: Double;
  const Style: TLetterStyle; Color: TSlideColor);
var
  Letters: TSlideLetters;
begin
  if Text = '' then Exit;
  Letters := Default(TSlideLetters);
  Letters.Text := Text;
  Letters.Style := Style;
  Letters.Color := Color;
  Letters.X := X;
  Letters.Baseline := Baseline;
  Letters.Width := WidthOfLetters(Text, Style);
  Canvas.DrawLetters(Letters);
end;

{ Black letters are read better on it than white ones. }
function IsLight(Color: TSlideColor): Boolean;
begin
  Result := 0.3 * (Color shr 16 and 255) + 0.59 * (Color shr 8 and 255) + 0.11 * (Color and 255) >
    160;
end;

procedure DrawNote(Canvas: TSlideCanvas; const Note: TImageNote);
var
  Box: TImageRect;
  Path: TSlidePath;
  Pen: TSlidePen;
  Style: TLetterStyle;
  Lines: TStringArray;
  I, Pad: Integer;
  Up, Down, LineHeight, Angle, Head, Radius: Double;
  Left, Right: TFloatPoint;
  Text: string;
  Ink: TSlideColor;
begin
  Path.Clear;
  Pen := Default(TSlidePen);
  Pen.Color := InkOf(Note.Color);
  Pen.Width := Note.Width;
  Pen.Cap := 'flat';
  Pen.Join := 'miter';
  Box := NoteBounds(Note);
  case Note.Kind of
    nkText:
      begin
        if Note.Plate <> '' then
        begin
          Path.Rect(Box.X, Box.Y, Box.Width, Box.Height);
          Canvas.FillPath(Path, SolidInk(InkOf(Note.Plate)));
        end;
        Pad := NotePadding(Note.Size);
        Style := LetterStyle(Note.Size, Note.Bold);
        { Taking the bounds has made it. }
        Metrics.Heights(Style, Up, Down);
        LineHeight := Note.Size * NoteLineHeight;
        Lines := Note.Text.Split([#10]);
        for I := 0 to High(Lines) do
          Write(Canvas, Lines[I], Box.X + Pad, Box.Y + Pad + I * LineHeight + (LineHeight - Up -
            Down) / 2 + Up, Style, Pen.Color);
      end;
    nkNumber:
      begin
        Radius := Box.Width / 2;
        Path.Ellipse(Box.X + Radius, Box.Y + Radius, Radius, Radius);
        Canvas.FillPath(Path, SolidInk(Pen.Color));
        Text := IntToStr(Note.Value);
        { Three digits still fit into the circle. }
        Style := LetterStyle(Note.Size, True);
        if Length(Text) = 2 then
          Style.Size := Note.Size * 0.9
        else if Length(Text) > 2 then
          Style.Size := Note.Size * 0.7;
        Ink := $FFFFFFFF;
        if IsLight(Pen.Color) then
          Ink := $FF000000;
        { Digits are about as high as seven tenths of the letters. }
        Write(Canvas, Text, Box.X + Radius - WidthOfLetters(Text, Style) / 2, Box.Y + Radius +
          Style.Size * 0.355, Style, Ink);
      end;
    nkBox:
      begin
        Path.Rect(Min(Note.At.X, Note.Finish.X), Min(Note.At.Y, Note.Finish.Y),
          Abs(Note.Finish.X - Note.At.X), Abs(Note.Finish.Y - Note.At.Y));
        Canvas.StrokePath(Path, Pen);
      end;
  else
    Angle := ArcTan2(Note.Finish.Y - Note.At.Y, Note.Finish.X - Note.At.X);
    Head := HeadLength(Note);
    Left := FloatPoint(Note.Finish.X - Head * Cos(Angle + Pi / 7), Note.Finish.Y - Head *
      Sin(Angle + Pi / 7));
    Right := FloatPoint(Note.Finish.X - Head * Cos(Angle - Pi / 7), Note.Finish.Y - Head *
      Sin(Angle - Pi / 7));
    Pen.Cap := 'round';
    Path.M(Note.At.X, Note.At.Y);
    { It ends inside the head. Its round end would blunt the tip. }
    Path.L((Left.X + Right.X) / 2, (Left.Y + Right.Y) / 2);
    Canvas.StrokePath(Path, Pen);
    Path.Clear;
    Path.M(Note.Finish.X, Note.Finish.Y);
    Path.L(Left.X, Left.Y);
    Path.L(Right.X, Right.Y);
    Path.Z;
    Canvas.FillPath(Path, SolidInk(Pen.Color));
  end;
end;

function PlaceJson(const P: TFloatPoint): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('x', P.X);
  Result.Put('y', P.Y);
end;

function NoteText(const Note: TImageNote): string;
const
  Names: array[TNoteKind] of string = ('text', 'arrow', 'box', 'number');
var
  Value: TJson;
begin
  Value := TJson.CreateObject;
  try
    Value.Put('kind', Names[Note.Kind]);
    if HasFinish(Note) then
    begin
      Value.Put('from', PlaceJson(Note.At));
      Value.Put('to', PlaceJson(Note.Finish));
      Value.Put('color', Note.Color);
      Value.Put('width', Note.Width);
      Exit(Value.ToText);
    end;
    Value.Put('at', PlaceJson(Note.At));
    if Note.Kind = nkNumber then
      Value.Put('value', Note.Value)
    else
      Value.Put('text', Note.Text);
    Value.Put('size', Note.Size);
    Value.Put('color', Note.Color);
    if Note.Kind = nkText then
    begin
      Value.Put('bold', Note.Bold);
      if Note.Plate = '' then
        Value.Put('plate', TJson.CreateNull)
      else
        Value.Put('plate', Note.Plate);
    end;
    Result := Value.ToText;
  finally
    Value.Free;
  end;
end;

function SameNote(const A, B: TImageNote): Boolean;
begin
  Result := NoteText(A) = NoteText(B);
end;

function NoteOfLayer(const Layer: TImageLayer; out Note: TImageNote): Boolean;
var
  Value: TJson;
  Kind: string;

  function NumberIn(Holder: TJson; const Name: string): Double;
  begin
    Result := 0;
    if IsNumber(Member(Holder, Name)) then
      Result := Member(Holder, Name).AsNumber;
  end;

  function PlaceIn(const Name: string; out P: TFloatPoint): Boolean;
  var
    Place: TJson;
  begin
    Place := Value.Find(Name);
    P := FloatPoint(NumberIn(Place, 'x'), NumberIn(Place, 'y'));
    Result := IsNumber(Member(Place, 'x')) and IsNumber(Member(Place, 'y'));
  end;

begin
  Note := Default(TImageNote);
  Result := False;
  if not Layer.HasMeta or (Layer.Meta = '') then Exit;
  Value := nil;
  try
    try
      Value := TJson.Parse(Layer.Meta);
    except
      on E: EJsonError do Exit;
    end;
    Kind := TextOf(Member(Value, 'kind'));
    Note.Color := TextOf(Member(Value, 'color'), '#000000');
    Note.Width := NumberIn(Value, 'width');
    Note.Size := NumberIn(Value, 'size');
    if (Kind = 'arrow') or (Kind = 'box') then
    begin
      Note.Kind := nkArrow;
      if Kind = 'box' then
        Note.Kind := nkBox;
      Result := PlaceIn('from', Note.At) and PlaceIn('to', Note.Finish);
    end
    else if (Kind = 'text') or (Kind = 'number') then
    begin
      Note.Kind := nkText;
      Note.Text := TextOf(Value.Find('text'));
      Note.Plate := TextOf(Value.Find('plate'));
      Note.Bold := (Value.Find('bold') <> nil) and Value.Find('bold').AsBoolean;
      if Kind = 'number' then
      begin
        Note.Kind := nkNumber;
        Note.Value := Trunc(NumberIn(Value, 'value'));
      end;
      Result := PlaceIn('at', Note.At);
    end;
    if Result then
      Note := MovedBy(Note, Layer.X, Layer.Y);
  finally
    Value.Free;
  end;
end;

function NoteCommands(Session: TImageSession; const Note: TImageNote; Layer: Integer): TJson;
const
  Names: array[TNoteKind] of string = ('text', 'arrow', 'box', 'number');
var
  Box: TImageRect;
  Canvas: TPixelCanvas;
  Command: TJson;
begin
  Box := NoteBounds(Note);
  Command := TJson.CreateObject;
  Result := TJson.CreateArray;
  Result.Add(Command);
  if Layer = 0 then
  begin
    Command.Put('op', 'addLayer');
    Command.Put('name', Names[Note.Kind]);
  end
  else
  begin
    Command.Put('op', 'updateLayer');
    Command.Put('layer', Layer);
  end;
  Canvas := TPixelCanvas.Create(Box.Width, Box.Height);
  try
    Canvas.Move(-Box.X, -Box.Y);
    DrawNote(Canvas, Note);
    Command.Put('resource', Session.AddResource(Canvas.Picture));
  finally
    Canvas.Free;
  end;
  Command.Put('x', Box.X);
  Command.Put('y', Box.Y);
  { From the corner of the layer, so that cropping does not spoil it }
  Command.Put('meta', NoteText(MovedBy(Note, -Box.X, -Box.Y)));
end;

function NextNumber(const Doc: TImageDocument): Integer;
var
  I: Integer;
  Note: TImageNote;
begin
  Result := 0;
  for I := 0 to High(Doc.Layers) do
    if NoteOfLayer(Doc.Layers[I], Note) and (Note.Kind = nkNumber) then
      Result := Max(Result, Note.Value);
  Result := Min(MostNumber, Result + 1);
end;

function DistanceToLine(X, Y: Double; const A, B: TFloatPoint): Double;
var
  DX, DY, Along: Double;
begin
  DX := B.X - A.X;
  DY := B.Y - A.Y;
  Along := DX * DX + DY * DY;
  if Along > 0 then
    Along := EnsureRange(((X - A.X) * DX + (Y - A.Y) * DY) / Along, 0, 1);
  Result := Hypot(X - A.X - Along * DX, Y - A.Y - Along * DY);
end;

function NoteAt(const Doc: TImageDocument; X, Y, Slack: Double): Integer;

  function Touches(const Layer: TImageLayer; const Note: TImageNote): Boolean;
  var
    Reach: Double;
    Corners: array[0..4] of TFloatPoint;
    I: Integer;
  begin
    Result := (X >= Layer.X - Slack) and (Y >= Layer.Y - Slack) and
      (X <= Layer.X + Layer.Bitmap.Width + Slack) and (Y <= Layer.Y + Layer.Bitmap.Height + Slack);
    if not Result or not HasFinish(Note) then Exit;
    Reach := Note.Width / 2 + Slack;
    if Note.Kind = nkArrow then
      Exit(DistanceToLine(X, Y, Note.At, Note.Finish) <= Reach);
    Corners[0] := Note.At;
    Corners[1] := FloatPoint(Note.Finish.X, Note.At.Y);
    Corners[2] := Note.Finish;
    Corners[3] := FloatPoint(Note.At.X, Note.Finish.Y);
    Corners[4] := Note.At;
    for I := 0 to 3 do
      if DistanceToLine(X, Y, Corners[I], Corners[I + 1]) <= Reach then Exit(True);
    Result := False;
  end;

var
  I: Integer;
  Note: TImageNote;
begin
  for I := High(Doc.Layers) downto 0 do
    if Doc.Layers[I].IsVisible and NoteOfLayer(Doc.Layers[I], Note) and
      Touches(Doc.Layers[I], Note) then
      Exit(Doc.Layers[I].Id);
  Result := 0;
end;

{ Styles }

function FirstNoteStyle(Width, Height: Integer): TNoteStyle;
var
  Side: Integer;
begin
  Side := Max(Width, Height);
  Result.Color := '#e03131';
  Result.Plate := '';
  Result.Bold := True;
  Result.Size := Max(12, RoundAway(Side / 24));
  Result.Width := Max(2, RoundAway(Side / 220));
end;

{ No one wants to write in its yellow. }
function FirstMarkerStyle(Width, Height: Integer): TNoteStyle;
begin
  Result := FirstNoteStyle(Width, Height);
  Result.Color := '#ffd43b';
  Result.Width := Result.Width * 5;
end;

function StyleOfNote(const Note: TImageNote; const Rest: TNoteStyle): TNoteStyle;
begin
  Result := Rest;
  Result.Color := Note.Color;
  if HasFinish(Note) then
    Result.Width := Round(Note.Width)
  else
    Result.Size := Round(Note.Size);
  if Note.Kind = nkText then
  begin
    Result.Bold := Note.Bold;
    Result.Plate := Note.Plate;
  end;
end;

procedure SetNoteStyle(var Note: TImageNote; const Style: TNoteStyle);
begin
  Note.Color := Style.Color;
  if HasFinish(Note) then
    Note.Width := Style.Width
  else
    Note.Size := Style.Size;
  if Note.Kind = nkText then
  begin
    Note.Bold := Style.Bold;
    Note.Plate := Style.Plate;
  end;
end;

{ Lines drawn by hand }

function SmoothLine(const Points: TFloatPoints; Step: Double): TFloatPoints;
var
  I, J, Parts, Count: Integer;
  From, Turn, Goal: TFloatPoint;
  T, A, B, C: Double;

  procedure Add(const P: TFloatPoint);
  begin
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 16);
    Result[Count] := P;
    Inc(Count);
  end;

begin
  if Length(Points) < 3 then Exit(Copy(Points));
  Result := nil;
  Count := 0;
  From := Points[0];
  Add(From);
  for I := 1 to High(Points) - 1 do
  begin
    Turn := Points[I];
    Goal := Points[I + 1];
    if I < High(Points) - 1 then
      Goal := FloatPoint((Turn.X + Goal.X) / 2, (Turn.Y + Goal.Y) / 2);
    Parts := EnsureRange(Ceil((Hypot(Turn.X - From.X, Turn.Y - From.Y) + Hypot(Goal.X - Turn.X,
      Goal.Y - Turn.Y)) / Step), 1, 16);
    for J := 1 to Parts do
    begin
      T := J / Parts;
      A := Sqr(1 - T);
      B := 2 * T * (1 - T);
      C := T * T;
      Add(FloatPoint(A * From.X + B * Turn.X + C * Goal.X, A * From.Y + B * Turn.Y + C * Goal.Y));
    end;
    From := Goal;
  end;
  SetLength(Result, Count);
end;

function PathJson(const Points: TFloatPoints; Width: Double): TJson;
var
  List, Pair: TJson;
  P: TFloatPoint;
begin
  Result := TJson.CreateObject;
  List := TJson.CreateArray;
  Result.Put('points', List);
  for P in Points do
  begin
    Pair := List.Add(TJson.CreateArray);
    Pair.Add(TJson.CreateNumber(Floor(P.X * 10 + 0.5) / 10));
    Pair.Add(TJson.CreateNumber(Floor(P.Y * 10 + 0.5) / 10));
  end;
  Result.Put('width', Width);
end;

{ Stickers. They are our own drawings, so that nobody has rights in them. }

procedure DrawFaceSticker(Canvas: TSlideCanvas; Sticker: TSticker; X, Y, Side: Double);
const
  Ink = '#3a2a24';
  Yellow = '#ffd43b';
  Brown = '#b07d56';
  Cream = '#f3dcc4';
  Orange = '#f6a04d';
  White = '#eceff3';
  Pink = '#f7b2c4';
  Petal = '#f283a5';
var
  Path: TSlidePath;

  { Turn is in radians. }
  procedure Oval(const Color: string; CX, CY, RX, RY: Double; Turn: Double = 0);
  begin
    Canvas.Save;
    Canvas.Move(CX, CY);
    if Turn <> 0 then
      Canvas.Turn(Turn * 180 / Pi);
    Path.Clear;
    Path.Ellipse(0, 0, RX, RY);
    Canvas.FillPath(Path, SolidInk(InkOf(Color)));
    Canvas.Restore;
  end;

  procedure Stroke(const Color: string; Width: Double);
  var
    Pen: TSlidePen;
  begin
    Pen := Default(TSlidePen);
    Pen.Color := InkOf(Color);
    Pen.Width := Width;
    Pen.Cap := 'round';
    Pen.Join := 'round';
    Canvas.StrokePath(Path, Pen);
  end;

  procedure Corner(const Color: string; X1, Y1, X2, Y2, X3, Y3: Double);
  begin
    Path.Clear;
    Path.M(X1, Y1);
    Path.L(X2, Y2);
    Path.L(X3, Y3);
    Path.Z;
    Canvas.FillPath(Path, SolidInk(InkOf(Color)));
    Stroke(Color, 0.08);
  end;

  { The angles are parts of half a turn. }
  procedure Arc(CX, CY, R, First, Last: Double; Width: Double = 0.07);
  begin
    Path.Clear;
    Path.MoveArc(CX, CY, R, R, First * 180, (Last - First) * 180);
    Stroke(Ink, Width);
  end;

  procedure Line(X1, Y1, X2, Y2: Double);
  begin
    Path.Clear;
    Path.M(X1, Y1);
    Path.L(X2, Y2);
    Stroke(Ink, 0.035);
  end;

  procedure Eyes(Y: Double = -0.12);
  begin
    Oval(Ink, -0.26, Y, 0.075, 0.1);
    Oval(Ink, 0.26, Y, 0.075, 0.1);
  end;

  procedure Snout(Y: Double; const Nose: string);
  begin
    Oval(Nose, 0, Y, 0.09, 0.065);
    Arc(-0.1, Y + 0.1, 0.1, 0.05, 0.95, 0.045);
    Arc(0.1, Y + 0.1, 0.1, 0.05, 0.95, 0.045);
  end;

var
  I, S: Integer;
  Turn: Double;
begin
  Canvas.Save;
  { From -1 to 1, with the middle of the face at 0 }
  Canvas.Move(X + Side / 2, Y + Side / 2);
  Canvas.Stretch(Side / 2, Side / 2);
  case Sticker of
    stSmile:
      begin
        Oval(Yellow, 0, 0, 0.75, 0.75);
        Eyes;
        Arc(0, 0.06, 0.4, 0.15, 0.85);
      end;
    stLaugh:
      begin
        Oval(Yellow, 0, 0, 0.75, 0.75);
        Arc(-0.28, -0.1, 0.13, 1.1, 1.9);
        Arc(0.28, -0.1, 0.13, 1.1, 1.9);
        Oval(Ink, 0, 0.24, 0.34, 0.24);
        Oval(Yellow, 0, 0.08, 0.4, 0.14);
        Oval(Petal, 0, 0.38, 0.18, 0.08);
      end;
    stBear:
      begin
        for I := 0 to 1 do
        begin
          S := I * 2 - 1;
          Oval(Brown, S * 0.56, -0.58, 0.26, 0.26);
          Oval(Cream, S * 0.56, -0.58, 0.14, 0.14);
        end;
        Oval(Brown, 0, 0, 0.75, 0.75);
        Oval(Cream, 0, 0.26, 0.32, 0.26);
        Eyes;
        Snout(0.16, Ink);
      end;
    stCat:
      begin
        for I := 0 to 1 do
        begin
          S := I * 2 - 1;
          Corner(Orange, S * 0.68, -0.28, S * 0.62, -0.9, S * 0.18, -0.68);
          Corner(Pink, S * 0.56, -0.5, S * 0.54, -0.74, S * 0.36, -0.64);
        end;
        Oval(Orange, 0, 0, 0.75, 0.75);
        Eyes;
        Snout(0.14, Petal);
        for I := 0 to 1 do
        begin
          S := I * 2 - 1;
          Line(S * 0.34, 0.2, S * 0.64, 0.13);
          Line(S * 0.34, 0.28, S * 0.63, 0.32);
        end;
      end;
    stRabbit:
      begin
        for I := 0 to 1 do
        begin
          S := I * 2 - 1;
          Oval(White, S * 0.34, -0.66, 0.17, 0.33, S * 0.12);
          Oval(Pink, S * 0.34, -0.66, 0.08, 0.23, S * 0.12);
        end;
        Oval(White, 0, 0, 0.75, 0.75);
        Eyes;
        Oval(Pink, -0.44, 0.12, 0.11, 0.075);
        Oval(Pink, 0.44, 0.12, 0.11, 0.075);
        Snout(0.1, Petal);
      end;
  else
    for I := 0 to 7 do
    begin
      Turn := I * Pi / 4;
      Oval(Petal, Cos(Turn) * 0.64, Sin(Turn) * 0.64, 0.34, 0.3, Turn);
    end;
    Oval(Yellow, 0, 0, 0.6, 0.6);
    Eyes(-0.1);
    Arc(0, 0.04, 0.28, 0.15, 0.85);
  end;
  Canvas.Restore;
end;

function FaceSticker(Sticker: TSticker; Side: Integer): TBitmapData;
var
  Canvas: TPixelCanvas;
begin
  Canvas := TPixelCanvas.Create(Side, Side);
  try
    DrawFaceSticker(Canvas, Sticker, 0, 0, Side);
    Result := Canvas.Picture;
  finally
    Canvas.Free;
  end;
end;

{ Faces }

function WholeBox(X, Y, W, H: Double; Width, Height: Integer): TImageRect;
begin
  Result.X := Max(0, Floor(X));
  Result.Y := Max(0, Floor(Y));
  Result.Width := Min(Width, Ceil(X + W)) - Result.X;
  Result.Height := Min(Height, Ceil(Y + H)) - Result.Y;
end;

{ What is found reaches from the brows to the chin. Hair, ears and jaw give a person away too. }
function MarksOfFaces(const Faces: TImageFaces; Width, Height: Integer): TFaceMarks;
const
  { Below this, about every second one was a button, a medal or a hand. }
  Sure = 0.7;
var
  F: TImageFace;
  Mark: TFaceMark;
  X, Y, W, H: Double;
  I, At: Integer;
begin
  Result := nil;
  for F in Faces do
  begin
    { The places are in single precision, but they are not computed with in it. }
    X := F.X;
    Y := F.Y;
    W := F.Width;
    H := F.Height;
    Mark.IsSure := F.Score >= Sure;
    Mark.IsCovered := True;
    Mark.Id := 0;
    Mark.Box := WholeBox(X - W * 0.18, Y - H * 0.22, W * 1.36, H * 1.34, Width, Height);
    if (Mark.Box.Width <= 0) or (Mark.Box.Height <= 0) then Continue;
    At := Length(Result);
    while (At > 0) and ((Result[At - 1].Box.Y > Mark.Box.Y) or
      (Result[At - 1].Box.Y = Mark.Box.Y) and (Result[At - 1].Box.X > Mark.Box.X)) do
      Dec(At);
    Insert(Mark, Result, At);
  end;
  for I := 0 to High(Result) do
    Result[I].Id := I + 1;
end;

procedure AddMark(var Marks: TFaceMarks; const Box: TImageRect; Width, Height: Integer);
var
  Mark: TFaceMark;
  I: Integer;
begin
  Mark.Id := 1;
  for I := 0 to High(Marks) do
    Mark.Id := Max(Mark.Id, Marks[I].Id + 1);
  Mark.Box := WholeBox(Box.X, Box.Y, Box.Width, Box.Height, Width, Height);
  Mark.IsSure := True;
  Mark.IsCovered := True;
  Insert(Mark, Marks, Length(Marks));
end;

{ A child in front of an adult is the one that is meant. }
function MarkAt(const Marks: TFaceMarks; X, Y: Double): Integer;
var
  I: Integer;
  Box: TImageRect;
begin
  Result := -1;
  for I := 0 to High(Marks) do
  begin
    Box := Marks[I].Box;
    if (X >= Box.X) and (Y >= Box.Y) and (X < Box.X + Box.Width) and (Y < Box.Y + Box.Height) and
      ((Result < 0) or (Box.Width * Box.Height < Marks[Result].Box.Width *
      Marks[Result].Box.Height)) then
      Result := I;
  end;
end;

function CoveredCount(const Marks: TFaceMarks): Integer;
var
  Mark: TFaceMark;
begin
  Result := 0;
  for Mark in Marks do
    Inc(Result, Ord(Mark.IsCovered));
end;

{ Six along the longer side. With ten, a face is still the person that it was. }
function CoverBlock(const Box: TImageRect): Integer;
begin
  Result := Max(2, Ceil(Max(Box.Width, Box.Height) / 6));
end;

function StickerFor(const Cover: TFaceCover; Id: Integer): TSticker;
begin
  Result := Cover.Sticker;
  if Cover.IsMixed then
    Result := TSticker(Id mod (Ord(High(TSticker)) + 1));
end;

function StickerBox(const Box: TImageRect): TImageRect;
var
  Disc: Double;
begin
  Disc := Max(Box.Width, Box.Height);
  Disc := Disc * Double(1.12);
  Result.Width := Ceil(Disc / 0.75);
  Result.Height := Result.Width;
  Result.X := Floor(Box.X + Box.Width / 2 - Result.Width / 2 + 0.5);
  Result.Y := Floor(Box.Y + Box.Height / 2 - Result.Width / 2 + 0.5);
end;

function CoverCommands(Session: TImageSession; const Marks: TFaceMarks;
  const Cover: TFaceCover): TJson;
var
  Mark: TFaceMark;
  Step: TJson;
  Square: TImageRect;

  function AreaJson(const Box: TImageRect): TJson;
  begin
    Result := TJson.CreateObject;
    Result.Put('x', Box.X);
    Result.Put('y', Box.Y);
    Result.Put('width', Box.Width);
    Result.Put('height', Box.Height);
  end;

begin
  Result := TJson.CreateArray;
  for Mark in Marks do
  begin
    if not Mark.IsCovered then Continue;
    Step := Result.Add(TJson.CreateObject);
    if Cover.Kind = ckSticker then
    begin
      Square := StickerBox(Mark.Box);
      Step.Put('op', 'stamp');
      Step.Put('resource', Session.AddResource(FaceSticker(StickerFor(Cover, Mark.Id),
        Square.Width)));
      Step.Put('x', Square.X);
      Step.Put('y', Square.Y);
      Continue;
    end;
    Step.Put('op', 'mosaic');
    Step.Put('blockSize', CoverBlock(Mark.Box));
    Step.Put('region', AreaJson(Mark.Box));
    { What is only blurred can be computed back, so it just softens what the blocks have left. }
    if Cover.Kind = ckBlur then
    begin
      Step := Result.Add(TJson.CreateObject);
      Step.Put('op', 'blur');
      Step.Put('radius', Min(500.0, CoverBlock(Mark.Box) * 0.8));
      Step.Put('region', AreaJson(Mark.Box));
    end;
  end;
end;

procedure CoverPicture(var B: TBitmapData; const Marks: TFaceMarks; const Cover: TFaceCover;
  Scale: Double);
var
  Mark: TFaceMark;
  Area: TImageRect;
  Part: TBitmapData;
  Side: Integer;
begin
  if CoveredCount(Marks) = 0 then Exit;
  B.Own;
  for Mark in Marks do
  begin
    if not Mark.IsCovered then Continue;
    if Cover.Kind = ckSticker then
    begin
      Side := Max(1, RoundAway(StickerBox(Mark.Box).Width * Scale));
      DrawOver(B, FaceSticker(StickerFor(Cover, Mark.Id), Side), RoundAway((Mark.Box.X +
        Mark.Box.Width / 2) * Scale - Side / 2), RoundAway((Mark.Box.Y + Mark.Box.Height / 2) *
        Scale - Side / 2), 1);
      Continue;
    end;
    if not ImageRect(Floor(Mark.Box.X * Scale), Floor(Mark.Box.Y * Scale),
      Ceil(Mark.Box.Width * Scale), Ceil(Mark.Box.Height * Scale)).Clip(B.Width, B.Height,
      Area) then
      Continue;
    Part := CopyArea(B, Area);
    Mosaic(Part, Max(1, RoundAway(CoverBlock(Mark.Box) * Scale)));
    if Cover.Kind = ckBlur then
      Blur(Part, CoverBlock(Mark.Box) * 0.8 * Scale);
    Paste(B, Part, Area.X, Area.Y);
  end;
end;

finalization
  Metrics.Free;
end.
