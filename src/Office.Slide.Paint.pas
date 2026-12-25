{ Draws a slide: the shapes, pictures, tables and texts of a scene, with their fills, lines and
  shadows. What cannot be drawn is a frame with its name. }
unit Office.Slide.Paint;

{$mode objfpc}{$H+}

interface

uses
  Classes, SysUtils, Math, Office.Slide.Shapes, Office.Slide.Theme, Office.Slide.TableStyle,
  Office.Slide.Reader, Office.Slide.Text, Office.Slide.Scene, Office.Slide.Canvas;

type
  TSlidePainter = class;

  { Draws the chart of an item in its box. False when it cannot. }
  TChartEvent = function(Painter: TSlidePainter; Canvas: TSlideCanvas;
    Node: TSceneNode): Boolean of object;

  TSlidePainter = class
  private
    FPictures: TSlidePictures;
    FMetrics: TSlideMetrics;
    FOnChart: TChartEvent;
    procedure DrawBody(Canvas: TSlideCanvas; Node: TSceneNode; FlipH, FlipV: Boolean);
    procedure DrawShape(Canvas: TSlideCanvas; Node: TSceneNode; FlipH, FlipV: Boolean);
    procedure DrawLine(Canvas: TSlideCanvas; Node: TSceneNode);
    procedure DrawEnd(Canvas: TSlideCanvas; const Kind: string; TipX, TipY, FromX, FromY, Wide,
      Long: Double; Color: TSlideColor);
    procedure DrawPicture(Canvas: TSlideCanvas; Node: TSceneNode);
    procedure DrawTable(Canvas: TSlideCanvas; Node: TSceneNode);
    procedure DrawFrame(Canvas: TSlideCanvas; Node: TSceneNode);
    procedure InnerShadow(Canvas: TSlideCanvas; const Path: TSlidePath; const Shadow: TSlideShadow;
      W, H: Double);
    { Begins the shadow of an item, or its glow. False when it has none. }
    function StartShadow(Canvas: TSlideCanvas; Item: TSlideItem): Boolean;
    procedure DrawRun(Canvas: TSlideCanvas; const Run: TGlyphRun; X, Y: Double);
  public
    { Both stay with the caller. }
    constructor Create(APictures: TSlidePictures; AMetrics: TSlideMetrics);
    procedure DrawScene(Canvas: TSlideCanvas; Scene: TScene);
    procedure DrawNode(Canvas: TSlideCanvas; Node: TSceneNode; FlipH: Boolean = False;
      FlipV: Boolean = False);
    { Fills a path. The rectangle is what ramps and pictures are laid out in. }
    procedure Fill(Canvas: TSlideCanvas; const Path: TSlidePath; const Fill: TSlideFill; X, Y, W,
      H: Double);
    procedure Stroke(Canvas: TSlideCanvas; const Path: TSlidePath; const Stroke: TSlideStroke;
      RoundJoin: Boolean = False);
    procedure DrawText(Canvas: TSlideCanvas; const Text: TTextLayout; X, Y: Double);
    { A line of letters in the font for signs of the program. Align is -1, 0 or 1. }
    procedure DrawLabel(Canvas: TSlideCanvas; const Text, Font: string; X, Middle, Size: Double;
      Color: TSlideColor; Align: Integer = -1; Bold: Boolean = False; Italic: Boolean = False);
    property Pictures: TSlidePictures read FPictures;
    property Metrics: TSlideMetrics read FMetrics;
    property OnChart: TChartEvent read FOnChart write FOnChart;
  end;

{ The colors in between, mixed as light mixes }
function RampOf(const Stops: TGradientStops): TGradientStops;
{ The ink for a fill of one color or a ramp }
function InkOf(const Fill: TSlideFill; X, Y, W, H: Double): TSlideInk;
{ Eight rows of eight bits, the left one highest }
type
  TPatternRows = array[0..7] of Byte;
function PatternOf(const Name: string): TPatternRows;
{ What a frame says it is }
function FrameLabel(Item: TSlideItem): string;

implementation

{ Colors }

function ToLight(Value: Integer): Double;
begin
  Result := Value / 255;
  if Result <= 0.04045 then
    Result := Result / 12.92
  else
    Result := Power((Result + 0.055) / 1.055, 2.4);
end;

function FromLight(Value: Double): Integer;
begin
  if Value <= 0.0031308 then
    Value := Value * 12.92
  else
    Value := 1.055 * Power(Value, 1 / 2.4) - 0.055;
  Result := EnsureRange(Round(Value * 255), 0, 255);
end;

{ Between two colors, with the opacity as a plain mean }
function Between(First, Second: TSlideColor; Part: Double): TSlideColor;
var
  Shift: Integer;
  A, B: Double;
begin
  A := First shr 24;
  B := Second shr 24;
  Result := LongWord(Round(A + (B - A) * Part)) shl 24;
  Shift := 0;
  while Shift < 24 do
  begin
    A := ToLight((First shr Shift) and $FF);
    B := ToLight((Second shr Shift) and $FF);
    Result := Result or (LongWord(FromLight(A + (B - A) * Part)) shl Shift);
    Inc(Shift, 8);
  end;
end;

function ColorAt(const Stops: TGradientStops; Pos: Double): TSlideColor;
var
  I: Integer;
begin
  if Pos <= Stops[0].Pos then
    Exit(Stops[0].Color);
  for I := 1 to High(Stops) do
    if Pos <= Stops[I].Pos then
    begin
      if Stops[I].Pos = Stops[I - 1].Pos then
        Exit(Stops[I].Color);
      Exit(Between(Stops[I - 1].Color, Stops[I].Color,
        (Pos - Stops[I - 1].Pos) / (Stops[I].Pos - Stops[I - 1].Pos)));
    end;
  Result := Stops[High(Stops)].Color;
end;

function RampOf(const Stops: TGradientStops): TGradientStops;
const
  Steps = 8;
var
  Sorted, Visible: TGradientStops;
  New: TGradientStop;
  I, K: Integer;

  procedure Add(var List: TGradientStops; const Stop: TGradientStop);
  begin
    SetLength(List, Length(List) + 1);
    List[High(List)] := Stop;
  end;

begin
  Result := nil;
  Sorted := Copy(Stops);
  for I := 1 to High(Sorted) do
  begin
    New := Sorted[I];
    K := I;
    while (K > 0) and (Sorted[K - 1].Pos > New.Pos) do
    begin
      Sorted[K] := Sorted[K - 1];
      Dec(K);
    end;
    Sorted[K] := New;
  end;
  { Where nothing is visible the color does not count: it comes from the others. }
  Visible := nil;
  for I := 0 to High(Sorted) do
    if Sorted[I].Color shr 24 > 0 then
    begin
      New := Sorted[I];
      New.Color := New.Color or $FF000000;
      Add(Visible, New);
    end;
  if Length(Visible) >= 2 then
    for I := 0 to High(Sorted) do
      if Sorted[I].Color shr 24 = 0 then
        Sorted[I].Color := ColorAt(Visible, Sorted[I].Pos) and $FFFFFF;
  for I := 0 to High(Sorted) do
  begin
    Add(Result, Sorted[I]);
    if (I = High(Sorted)) or (Sorted[I + 1].Color = Sorted[I].Color) or
      (Sorted[I + 1].Pos - Sorted[I].Pos < 0.02) then
      Continue;
    for K := 1 to Steps - 1 do
    begin
      New.Pos := Sorted[I].Pos + (Sorted[I + 1].Pos - Sorted[I].Pos) * K / Steps;
      New.Color := Between(Sorted[I].Color, Sorted[I + 1].Color, K / Steps);
      Add(Result, New);
    end;
  end;
end;

function InkOf(const Fill: TSlideFill; X, Y, W, H: Double): TSlideInk;
var
  DX, DY, Size, MiddleX, MiddleY: Double;
begin
  Result := Default(TSlideInk);
  case Fill.Kind of
    fkSolid: Result := SolidInk(Fill.Color);
    fkPattern: Result := SolidInk(Fill.Color);
    fkGradient:
      begin
        if Fill.Stops = nil then Exit;
        if Length(Fill.Stops) = 1 then
          Exit(SolidInk(Fill.Stops[0].Color));
        Result.Stops := RampOf(Fill.Stops);
        if Fill.Path <> '' then
        begin
          Result.Kind := inkRadial;
          MiddleX := Fill.CenterX * W;
          MiddleY := Fill.CenterY * H;
          Result.X1 := X + MiddleX;
          Result.Y1 := Y + MiddleY;
          { As far as the corner that is farthest away }
          Result.Radius := Hypot(Max(MiddleX, W - MiddleX), Max(MiddleY, H - MiddleY));
          Exit;
        end;
        Result.Kind := inkLinear;
        SinCos(Fill.Angle * Pi / 180, DY, DX);
        if Fill.Scaled then
        begin
          DX := DX * H;
          DY := DY * W;
          Size := Hypot(DX, DY);
          if Size > 0 then
          begin
            DX := DX / Size;
            DY := DY / Size;
          end;
        end;
        Size := Abs(DX) * W + Abs(DY) * H;
        Result.X1 := X + W / 2 - DX * Size / 2;
        Result.Y1 := Y + H / 2 - DY * Size / 2;
        Result.X2 := X + W / 2 + DX * Size / 2;
        Result.Y2 := Y + H / 2 + DY * Size / 2;
      end;
  end;
end;

{ Patterns }

type
  TKnownPattern = record
    Name: string;
    Rows: TPatternRows;
  end;

const
  KnownPatterns: array[0..41] of TKnownPattern = (
    (Name: 'horz'; Rows: ($FF, $00, $00, $00, $FF, $00, $00, $00)),
    (Name: 'vert'; Rows: ($88, $88, $88, $88, $88, $88, $88, $88)),
    (Name: 'ltHorz'; Rows: ($FF, $00, $00, $00, $00, $00, $00, $00)),
    (Name: 'ltVert'; Rows: ($80, $80, $80, $80, $80, $80, $80, $80)),
    (Name: 'dkHorz'; Rows: ($FF, $FF, $00, $00, $FF, $FF, $00, $00)),
    (Name: 'dkVert'; Rows: ($CC, $CC, $CC, $CC, $CC, $CC, $CC, $CC)),
    (Name: 'narHorz'; Rows: ($FF, $00, $FF, $00, $FF, $00, $FF, $00)),
    (Name: 'narVert'; Rows: ($AA, $AA, $AA, $AA, $AA, $AA, $AA, $AA)),
    (Name: 'dashHorz'; Rows: ($F0, $00, $00, $00, $0F, $00, $00, $00)),
    (Name: 'dashVert'; Rows: ($80, $80, $80, $80, $08, $08, $08, $08)),
    (Name: 'cross'; Rows: ($FF, $80, $80, $80, $80, $80, $80, $80)),
    (Name: 'dnDiag'; Rows: ($88, $44, $22, $11, $88, $44, $22, $11)),
    (Name: 'upDiag'; Rows: ($11, $22, $44, $88, $11, $22, $44, $88)),
    (Name: 'ltDnDiag'; Rows: ($80, $40, $20, $10, $08, $04, $02, $01)),
    (Name: 'ltUpDiag'; Rows: ($01, $02, $04, $08, $10, $20, $40, $80)),
    (Name: 'dkDnDiag'; Rows: ($CC, $66, $33, $99, $CC, $66, $33, $99)),
    (Name: 'dkUpDiag'; Rows: ($33, $66, $CC, $99, $33, $66, $CC, $99)),
    (Name: 'wdDnDiag'; Rows: ($E1, $F0, $78, $3C, $1E, $0F, $87, $C3)),
    (Name: 'wdUpDiag'; Rows: ($87, $0F, $1E, $3C, $78, $F0, $E1, $C3)),
    (Name: 'dashDnDiag'; Rows: ($80, $40, $20, $10, $00, $00, $00, $00)),
    (Name: 'dashUpDiag'; Rows: ($01, $02, $04, $08, $00, $00, $00, $00)),
    (Name: 'diagCross'; Rows: ($99, $66, $66, $99, $99, $66, $66, $99)),
    (Name: 'smCheck'; Rows: ($CC, $CC, $33, $33, $CC, $CC, $33, $33)),
    (Name: 'lgCheck'; Rows: ($F0, $F0, $F0, $F0, $0F, $0F, $0F, $0F)),
    (Name: 'smGrid'; Rows: ($FF, $88, $88, $88, $FF, $88, $88, $88)),
    (Name: 'lgGrid'; Rows: ($FF, $80, $80, $80, $80, $80, $80, $80)),
    (Name: 'dotGrid'; Rows: ($AA, $00, $80, $00, $80, $00, $80, $00)),
    (Name: 'smConfetti'; Rows: ($01, $10, $02, $40, $08, $80, $04, $20)),
    (Name: 'lgConfetti'; Rows: ($8C, $31, $03, $C6, $18, $63, $30, $C4)),
    (Name: 'horzBrick'; Rows: ($FF, $80, $80, $80, $FF, $08, $08, $08)),
    (Name: 'diagBrick'; Rows: ($80, $40, $20, $10, $08, $14, $22, $41)),
    (Name: 'solidDmnd'; Rows: ($10, $38, $7C, $FE, $7C, $38, $10, $00)),
    (Name: 'openDmnd'; Rows: ($10, $28, $44, $82, $44, $28, $10, $00)),
    (Name: 'dotDmnd'; Rows: ($10, $00, $44, $00, $10, $00, $00, $00)),
    (Name: 'plaid'; Rows: ($AA, $55, $AA, $55, $F0, $F0, $F0, $F0)),
    (Name: 'sphere'; Rows: ($38, $44, $92, $AA, $92, $44, $38, $00)),
    (Name: 'weave'; Rows: ($88, $54, $22, $45, $88, $15, $22, $51)),
    (Name: 'divot'; Rows: ($08, $14, $00, $00, $80, $41, $00, $00)),
    (Name: 'shingle'; Rows: ($80, $40, $20, $E0, $02, $04, $08, $07)),
    (Name: 'wave'; Rows: ($00, $60, $99, $06, $00, $60, $99, $06)),
    (Name: 'trellis'; Rows: ($FF, $55, $FF, $55, $FF, $55, $FF, $55)),
    (Name: 'zigZag'; Rows: ($11, $22, $44, $88, $88, $44, $22, $11)));

  { The order in which the points of a pattern that says how dense it is are set }
  Order: array[0..7, 0..7] of Byte = (
    (0, 32, 8, 40, 2, 34, 10, 42), (48, 16, 56, 24, 50, 18, 58, 26),
    (12, 44, 4, 36, 14, 46, 6, 38), (60, 28, 52, 20, 62, 30, 54, 22),
    (3, 35, 11, 43, 1, 33, 9, 41), (51, 19, 59, 27, 49, 17, 57, 25),
    (15, 47, 7, 39, 13, 45, 5, 37), (63, 31, 55, 23, 61, 29, 53, 21));

function PatternOf(const Name: string): TPatternRows;
var
  Row, Bit, Percent: Integer;
  Known: TKnownPattern;
begin
  if (Copy(Name, 1, 3) = 'pct') and TryStrToInt(Copy(Name, 4, 3), Percent) then
  begin
    for Row := 0 to 7 do
    begin
      Result[Row] := 0;
      for Bit := 0 to 7 do
        if Order[Row, Bit] < Percent / 100 * 64 then
          Result[Row] := Result[Row] or ($80 shr Bit);
    end;
    Exit;
  end;
  for Known in KnownPatterns do
    if Known.Name = Name then
      Exit(Known.Rows);
  Result := PatternOf('cross');
end;

{ TSlidePainter }

constructor TSlidePainter.Create(APictures: TSlidePictures; AMetrics: TSlideMetrics);
begin
  inherited Create;
  FPictures := APictures;
  FMetrics := AMetrics;
end;

procedure TSlidePainter.DrawScene(Canvas: TSlideCanvas; Scene: TScene);
var
  Path: TSlidePath;
  White: TSlideFill;
  I: Integer;
begin
  Path.Clear;
  Path.Rect(0, 0, Scene.Width, Scene.Height);
  White := Default(TSlideFill);
  White.Kind := fkSolid;
  White.Color := $FFFFFFFF;
  Fill(Canvas, Path, White, 0, 0, Scene.Width, Scene.Height);
  Fill(Canvas, Path, Scene.Back, 0, 0, Scene.Width, Scene.Height);
  for I := 0 to Scene.Count - 1 do
    DrawNode(Canvas, Scene[I]);
end;

procedure TSlidePainter.DrawNode(Canvas: TSlideCanvas; Node: TSceneNode; FlipH, FlipV: Boolean);

  function Sign(Value: Boolean): Integer;
  begin
    if Value then Result := -1 else Result := 1;
  end;

begin
  Canvas.Save;
  if (Node.Box.Rotation = 0) and not Node.Box.FlipH and not Node.Box.FlipV then
    Canvas.Move(Node.Box.X, Node.Box.Y)
  else
  begin
    Canvas.Move(Node.Box.X + Node.Box.W / 2, Node.Box.Y + Node.Box.H / 2);
    if Node.Box.Rotation <> 0 then
      Canvas.Turn(Node.Box.Rotation);
    if Node.Box.FlipH or Node.Box.FlipV then
      Canvas.Stretch(Sign(Node.Box.FlipH), Sign(Node.Box.FlipV));
    Canvas.Move(-Node.Box.W / 2, -Node.Box.H / 2);
  end;
  with Node.Item.Reflection do
    if Given and (Node.Box.W >= 1) and (Node.Box.H >= 1) then
    begin
      Canvas.Save;
      Canvas.Move(0, 2 * Node.Box.H + EmuToPixels(Distance));
      Canvas.Stretch(1, -1);
      Canvas.BeginLayer(StartAlpha);
      DrawBody(Canvas, Node, FlipH, FlipV);
      Canvas.EndLayer(-2, Node.Box.W + 4, Node.Box.H, Node.Box.H * (1 - Max(EndPos, 0.02)));
      Canvas.Restore;
    end;
  DrawBody(Canvas, Node, FlipH, FlipV);
  Canvas.Restore;
end;

procedure TSlidePainter.DrawBody(Canvas: TSlideCanvas; Node: TSceneNode; FlipH, FlipV: Boolean);
var
  I: Integer;
begin
  case Node.Item.Kind of
    ikPicture: DrawPicture(Canvas, Node);
    ikTable: DrawTable(Canvas, Node);
    ikChart:
      if not Assigned(FOnChart) or not FOnChart(Self, Canvas, Node) then
        DrawFrame(Canvas, Node);
    ikShape: DrawShape(Canvas, Node, FlipH, FlipV);
  else
    if (Node.Item.Kind = ikFrame) and (Node.Count = 0) then
      if Node.Item.Media <> '' then
        DrawPicture(Canvas, Node)
      else
        DrawFrame(Canvas, Node)
    else
      for I := 0 to Node.Count - 1 do
        DrawNode(Canvas, Node[I], FlipH <> Node.Box.FlipH, FlipV <> Node.Box.FlipV);
  end;
end;

{ Fills and lines }

procedure TSlidePainter.Fill(Canvas: TSlideCanvas; const Path: TSlidePath;
  const Fill: TSlideFill; X, Y, W, H: Double);

  { A ramp that goes out from a point in rectangles, or from the edges in }
  procedure DrawRamp;
  var
    Colors: array of TSlideColor;
    Ramp: array[0..255] of TSlideColor;
    Stops: TGradientStops;
    I, Col, Row, Columns, Rows: Integer;
    MiddleX, MiddleY, PartX, PartY, Part, Step: Double;
  begin
    Stops := RampOf(Fill.Stops);
    for I := 0 to 255 do
      Ramp[I] := ColorAt(Stops, I / 255);
    { Half of the points are enough for a large one. }
    Step := 1;
    while W * H / Sqr(Step) > 500000 do
      Step := Step * 2;
    Columns := Max(1, Ceil(W / Step));
    Rows := Max(1, Ceil(H / Step));
    Colors := nil;
    SetLength(Colors, Columns * Rows);
    MiddleX := Fill.CenterX * Columns;
    MiddleY := Fill.CenterY * Rows;
    for Row := 0 to Rows - 1 do
      for Col := 0 to Columns - 1 do
      begin
        if Fill.Path = 'shape' then
          Part := 1 - Min(1, Min(Min(Col + 0.5, Row + 0.5), Min(Columns - Col - 0.5,
            Rows - Row - 0.5)) / (Min(Columns, Rows) / 2))
        else
        begin
          PartX := Abs(Col + 0.5 - MiddleX);
          if Col + 0.5 < MiddleX then
            PartX := PartX / MiddleX
          else if Columns > MiddleX then
            PartX := PartX / (Columns - MiddleX)
          else
            PartX := 1;
          PartY := Abs(Row + 0.5 - MiddleY);
          if Row + 0.5 < MiddleY then
            PartY := PartY / MiddleY
          else if Rows > MiddleY then
            PartY := PartY / (Rows - MiddleY)
          else
            PartY := 1;
          Part := EnsureRange(Max(PartX, PartY), 0, 1);
        end;
        Colors[Row * Columns + Col] := Ramp[Round(Part * 255)];
      end;
    Canvas.DrawColors(Colors, Columns, X, Y, W, H);
  end;

  procedure DrawPattern;
  var
    Rows: TPatternRows;
    Colors: array of TSlideColor;
    Col, Row, Columns, Count: Integer;
  begin
    Rows := PatternOf(Fill.Pattern);
    Columns := Max(1, Ceil(W));
    Count := Max(1, Ceil(H));
    Colors := nil;
    SetLength(Colors, Columns * Count);
    for Row := 0 to Count - 1 do
      for Col := 0 to Columns - 1 do
        if Rows[Row and 7] and ($80 shr (Col and 7)) <> 0 then
          Colors[Row * Columns + Col] := Fill.Color
        else
          Colors[Row * Columns + Col] := Fill.Back;
    Canvas.DrawColors(Colors, Columns, X, Y, Columns, Count);
  end;

  procedure DrawFilling;
  const
    MaxTiles = 20000;
  var
    Picture: TSlidePicture;
    Density, TileW, TileH, Left, Top, PartX, PartY, At: Double;
  begin
    Picture := FPictures.Find(Fill.Media);
    if (Picture = nil) or (Picture.Width = 0) then Exit;
    if not Fill.IsTiled then
    begin
      Canvas.DrawPicture(Picture, NoCut, X + Fill.Inset.Left * W, Y + Fill.Inset.Top * H,
        W * Max(1 - Fill.Inset.Left - Fill.Inset.Right, 0.01),
        H * Max(1 - Fill.Inset.Top - Fill.Inset.Bottom, 0.01), Fill.Alpha);
      Exit;
    end;
    Density := Picture.Density;
    if Density = 0 then
      Density := 144;
    TileW := Max(Picture.Width * 96 / Density * Fill.TileScaleX, 1);
    TileH := Max(Picture.Height * 96 / Density * Fill.TileScaleY, 1);
    if (W / TileW + 1) * (H / TileH + 1) > MaxTiles then Exit;
    PartX := 0;
    PartY := 0;
    case Fill.TileAlign of
      't', 'ctr', 'b': PartX := 0.5;
      'tr', 'r', 'br': PartX := 1;
    end;
    case Fill.TileAlign of
      'l', 'ctr', 'r': PartY := 0.5;
      'bl', 'b', 'br': PartY := 1;
    end;
    Left := PartX * (W - TileW) + EmuToPixels(Fill.TileX);
    Top := PartY * (H - TileH) + EmuToPixels(Fill.TileY);
    Left := Left - Ceil(Left / TileW) * TileW;
    Top := Top - Ceil(Top / TileH) * TileH;
    while Top < H do
    begin
      At := Left;
      while At < W do
      begin
        Canvas.DrawPicture(Picture, NoCut, X + At, Y + Top, TileW, TileH, Fill.Alpha);
        At := At + TileW;
      end;
      Top := Top + TileH;
    end;
  end;

begin
  if not Fill.IsDrawn or Path.IsEmpty or (W <= 0) or (H <= 0) then Exit;
  if (Fill.Kind = fkPicture) or (Fill.Kind = fkPattern) and (W * H < 4000000) or
    (Fill.Kind = fkGradient) and ((Fill.Path = 'rect') or (Fill.Path = 'shape')) and
    (Length(Fill.Stops) > 1) then
  begin
    Canvas.Save;
    Canvas.Clip(Path);
    case Fill.Kind of
      fkPicture: DrawFilling;
      fkPattern: DrawPattern;
    else
      DrawRamp;
    end;
    Canvas.Restore;
  end
  else
    Canvas.FillPath(Path, InkOf(Fill, X, Y, W, H));
end;

procedure TSlidePainter.Stroke(Canvas: TSlideCanvas; const Path: TSlidePath;
  const Stroke: TSlideStroke; RoundJoin: Boolean);
var
  Pen: TSlidePen;
begin
  if not Stroke.IsDrawn or (Stroke.Fill.Kind = fkPicture) then Exit;
  Pen := Default(TSlidePen);
  Pen.Color := Stroke.Color;
  Pen.Width := StrokeWidth(Stroke);
  Pen.Dash := DashesOf(Stroke.Dash, Pen.Width);
  case Stroke.Cap of
    'rnd', 'round': Pen.Cap := 'round';
    'sq', 'square': Pen.Cap := 'square';
  end;
  Pen.Join := Stroke.Join;
  if (Pen.Join = '') and RoundJoin then
    Pen.Join := 'round';
  Canvas.StrokePath(Path, Pen);
end;

function TSlidePainter.StartShadow(Canvas: TSlideCanvas; Item: TSlideItem): Boolean;
var
  S, C: Double;
begin
  Result := True;
  if (Item.Shadow.Color <> NoColor) and not Item.Shadow.Inner then
  begin
    SinCos(Item.Shadow.Angle * Pi / 180, S, C);
    Canvas.SetShadow(Item.Shadow.Color, EmuToPixels(Item.Shadow.Distance) * C,
      EmuToPixels(Item.Shadow.Distance) * S, EmuToPixels(Item.Shadow.Blur));
  end
  else if Item.Glow.Color <> NoColor then
    Canvas.SetShadow(Item.Glow.Color, 0, 0, EmuToPixels(Item.Glow.Radius))
  else
    Result := False;
end;

{ The shadow that the edge throws on the inside }
procedure TSlidePainter.InnerShadow(Canvas: TSlideCanvas; const Path: TSlidePath;
  const Shadow: TSlideShadow; W, H: Double);
var
  Frame: TSlidePath;
  S, C, Distance, Blur, Pad: Double;
begin
  Distance := EmuToPixels(Shadow.Distance);
  Blur := EmuToPixels(Shadow.Blur);
  SinCos(Shadow.Angle * Pi / 180, S, C);
  Pad := Blur + 2 * Distance + 4;
  Frame.Clear;
  Frame.Rect(-Pad, -Pad, W + 2 * Pad, H + 2 * Pad);
  Frame.Append(Path);
  Canvas.Save;
  Canvas.Clip(Path);
  Canvas.SetShadow(Shadow.Color, Distance * C, Distance * S, Blur);
  Canvas.FillPath(Frame, SolidInk($FF000000), True);
  Canvas.Restore;
end;

{ Shapes }

procedure TSlidePainter.DrawShape(Canvas: TSlideCanvas; Node: TSceneNode; FlipH, FlipV: Boolean);
var
  HasShadow, HasFill, HasInk: Boolean;
  W, H: Double;
  White: TSlideInk;

  { The shadow is thrown once, by the filling or else by the line. }
  procedure Geometry(const Path: TSlidePath; Fills, Strokes: Boolean);
  begin
    if Path.IsEmpty then Exit;
    if Fills and HasFill then
    begin
      Canvas.Save;
      if HasShadow then
      begin
        StartShadow(Canvas, Node.Item);
        if not HasInk then
        begin
          { What is drawn in pieces would throw a shadow for each. }
          White := SolidInk($FFFFFFFF);
          Canvas.FillPath(Path, White);
          Canvas.SetShadow(NoColor, 0, 0, 0);
        end;
      end;
      Fill(Canvas, Path, Node.Fill, 0, 0, W, H);
      Canvas.Restore;
    end;
    if Strokes and Node.Stroke.IsDrawn then
    begin
      Canvas.Save;
      if HasShadow and not HasFill then
        StartShadow(Canvas, Node.Item);
      Stroke(Canvas, Path, Node.Stroke, True);
      Canvas.Restore;
    end;
  end;

begin
  if Node.IsLine then
  begin
    DrawLine(Canvas, Node);
    Exit;
  end;
  W := Node.Box.W;
  H := Node.Box.H;
  HasFill := Node.Fill.IsDrawn;
  HasInk := InkOf(Node.Fill, 0, 0, W, H).Kind <> inkNone;
  if Node.Fill.Kind = fkPattern then
    HasInk := False;
  Canvas.Save;
  HasShadow := StartShadow(Canvas, Node.Item);
  Canvas.Restore;
  Geometry(Node.Paths.FillPath, True, False);
  Geometry(Node.Paths.Path, True, True);
  Geometry(Node.Paths.StrokePath, False, True);
  if (Node.Item.Shadow.Color <> NoColor) and Node.Item.Shadow.Inner and HasFill then
    if Node.Paths.Path.IsEmpty then
      InnerShadow(Canvas, Node.Paths.FillPath, Node.Item.Shadow, W, H)
    else
      InnerShadow(Canvas, Node.Paths.Path, Node.Item.Shadow, W, H);
  if not Node.HasText then Exit;
  { Letters are never mirrored. }
  FlipH := FlipH <> Node.Box.FlipH;
  FlipV := FlipV <> Node.Box.FlipV;
  Canvas.Save;
  if FlipH then
  begin
    Canvas.Move(W, 0);
    Canvas.Stretch(-1, 1);
  end;
  if FlipV then
  begin
    Canvas.Move(0, H);
    Canvas.Stretch(1, -1);
  end;
  DrawText(Canvas, Node.Text, 0, 0);
  Canvas.Restore;
end;

procedure TSlidePainter.DrawEnd(Canvas: TSlideCanvas; const Kind: string; TipX, TipY, FromX,
  FromY, Wide, Long: Double; Color: TSlideColor);
var
  Path: TSlidePath;
  Pen: TSlidePen;
begin
  if (Kind = '') or (Kind = 'none') then Exit;
  Path.Clear;
  case Kind of
    'oval': Path.Ellipse(0, 0, Long / 2, Wide / 2);
    'diamond': Path.Polygon([0, 0, -Long / 2, -Wide / 2, -Long, 0, -Long / 2, Wide / 2]);
    'stealth': Path.Polygon([0, 0, -Long, -Wide / 2, -Long * 0.65, 0, -Long, Wide / 2]);
    'arrow': Path.Polygon([-Long, -Wide / 2, 0, 0, -Long, Wide / 2], False);
  else
    Path.Polygon([0, 0, -Long, Wide / 2, -Long, -Wide / 2]);
  end;
  Canvas.Save;
  Canvas.Move(TipX, TipY);
  Canvas.Turn(ArcTan2(TipY - FromY, TipX - FromX) * 180 / Pi);
  if Kind = 'arrow' then
  begin
    Pen := Default(TSlidePen);
    Pen.Color := Color;
    Pen.Width := Max(1, Wide * 0.12);
    Pen.Cap := 'round';
    Pen.Join := 'round';
    Canvas.StrokePath(Path, Pen);
  end
  else
    Canvas.FillPath(Path, SolidInk(Color));
  Canvas.Restore;
end;

procedure TSlidePainter.DrawLine(Canvas: TSlideCanvas; Node: TSceneNode);
var
  Path: TSlidePath;
  Pen: TSlidePen;
  Curve, Points: TDoubles;
  I, Last: Integer;
  Before, After, Size: Double;
  Item: TSlideItem;

  { The line ends inside of the sign, or its blunt end would show. }
  procedure Shorten(At, Next: Integer; Amount: Double);
  begin
    Size := Hypot(Points[Next] - Points[At], Points[Next + 1] - Points[At + 1]);
    if Size <= Amount then Exit;
    Points[At] := Points[At] + (Points[Next] - Points[At]) * Amount / Size;
    Points[At + 1] := Points[At + 1] + (Points[Next + 1] - Points[At + 1]) * Amount / Size;
  end;

begin
  if Length(Node.Line) < 4 then Exit;
  Item := Node.Item;
  if Node.Stroke.Given and not Node.Stroke.IsDrawn then Exit;
  Pen := Default(TSlidePen);
  Pen.Color := $FF000000;
  Pen.Width := 1;
  if Node.Stroke.Given then
  begin
    Pen.Color := Node.Stroke.Color;
    Pen.Width := StrokeWidth(Node.Stroke);
    Pen.Dash := DashesOf(Node.Stroke.Dash, Pen.Width);
  end;
  case Node.Stroke.Cap of
    'rnd', 'round': Pen.Cap := 'round';
    'sq', 'square': Pen.Cap := 'square';
  end;
  Pen.Join := 'round';
  Points := Copy(Node.Line);
  Last := High(Points) - 1;
  Path.Clear;
  Curve := nil;
  if Copy(Item.Preset, 1, 6) = 'curved' then
    Curve := ConnectorCurve(Points);
  Before := 0;
  After := 0;
  case Item.Stroke.Head.Kind of
    'triangle', 'stealth': Before := Node.HeadLength * 0.6;
  end;
  case Item.Stroke.Tail.Kind of
    'triangle', 'stealth': After := Node.TailLength * 0.6;
  end;
  if Curve = nil then
  begin
    if Before > 0 then
      Shorten(0, 2, Before);
    if After > 0 then
      Shorten(Last, Last - 2, After);
    Path.Polygon(Points, False);
  end
  else
  begin
    Path.M(Points[0], Points[1]);
    I := 0;
    while I + 5 <= High(Curve) do
    begin
      Path.C(Curve[I], Curve[I + 1], Curve[I + 2], Curve[I + 3], Curve[I + 4], Curve[I + 5]);
      Inc(I, 6);
    end;
  end;
  Canvas.Save;
  StartShadow(Canvas, Item);
  Canvas.StrokePath(Path, Pen);
  Canvas.Restore;
  Points := Node.Line;
  DrawEnd(Canvas, Item.Stroke.Head.Kind, Points[0], Points[1], Points[2], Points[3],
    Node.HeadWidth, Node.HeadLength, Pen.Color);
  DrawEnd(Canvas, Item.Stroke.Tail.Kind, Points[Last], Points[Last + 1], Points[Last - 2],
    Points[Last - 1], Node.TailWidth, Node.TailLength, Pen.Color);
end;

procedure TSlidePainter.DrawPicture(Canvas: TSlideCanvas; Node: TSceneNode);
var
  Item: TSlideItem;
  Picture: TSlidePicture;
  Cut: TSlideRect;
  Outline: TSlidePath;
  X, Y, W, H, Wide, High_: Double;
  IsPlain, HasShadow: Boolean;
begin
  Item := Node.Item;
  W := Node.Box.W;
  H := Node.Box.H;
  Outline := Node.Paths.Path;
  if Outline.IsEmpty then
    Outline := Node.Paths.FillPath;
  if Outline.IsEmpty then
    Outline.Rect(0, 0, W, H);
  Picture := FPictures.Find(Item.Media);
  if (Picture = nil) or (Picture.Width = 0) then
  begin
    DrawFrame(Canvas, Node);
    Exit;
  end;
  IsPlain := not Item.HasCustom and ((Item.Preset = '') or (Item.Preset = 'rect'));
  { What is cut off is a part of the picture. A negative part is empty room around it. }
  Cut.Left := Max(Item.Crop.Left, 0);
  Cut.Top := Max(Item.Crop.Top, 0);
  Cut.Right := Max(Item.Crop.Right, 0);
  Cut.Bottom := Max(Item.Crop.Bottom, 0);
  X := 0;
  Y := 0;
  Wide := 1 - Item.Crop.Left - Item.Crop.Right;
  High_ := 1 - Item.Crop.Top - Item.Crop.Bottom;
  if (Wide > 0) and (High_ > 0) then
  begin
    X := W * (Cut.Left - Item.Crop.Left) / Wide;
    Y := H * (Cut.Top - Item.Crop.Top) / High_;
    Wide := W * (1 - Cut.Left - Cut.Right) / Wide;
    High_ := H * (1 - Cut.Top - Cut.Bottom) / High_;
  end
  else
  begin
    Wide := W;
    High_ := H;
  end;
  Canvas.Save;
  HasShadow := StartShadow(Canvas, Item);
  if HasShadow and (not IsPlain or Node.Fill.IsDrawn) then
  begin
    Canvas.FillPath(Outline, SolidInk($FFFFFFFF));
    Canvas.SetShadow(NoColor, 0, 0, 0);
  end;
  if Node.Fill.IsDrawn then
    Fill(Canvas, Outline, Node.Fill, 0, 0, W, H);
  if not IsPlain then
    Canvas.Clip(Outline);
  Canvas.DrawPicture(Picture, Cut, X, Y, Wide, High_, Item.Opacity);
  Canvas.Restore;
  Stroke(Canvas, Outline, Node.Stroke);
  if (Item.Shadow.Color <> NoColor) and Item.Shadow.Inner then
    InnerShadow(Canvas, Outline, Item.Shadow, W, H);
end;

procedure TSlidePainter.DrawTable(Canvas: TSlideCanvas; Node: TSceneNode);
var
  Path: TSlidePath;
  I: Integer;
  W, H: Double;

  procedure Edge(const Line: TSlideStroke; X1, Y1, X2, Y2: Double);
  begin
    if not Line.IsDrawn then Exit;
    Path.Clear;
    Path.M(X1, Y1);
    Path.L(X2, Y2);
    Stroke(Canvas, Path, Line);
  end;

begin
  W := Node.GridX[High(Node.GridX)];
  H := Node.GridY[High(Node.GridY)];
  Path.Clear;
  Path.Rect(0, 0, W, H);
  Fill(Canvas, Path, Node.Item.TableBack, 0, 0, W, H);
  for I := 0 to High(Node.Cells) do
    with Node.Cells[I] do
    begin
      Path.Clear;
      Path.Rect(X, Y, W, H);
      Self.Fill(Canvas, Path, Fill, X, Y, W, H);
    end;
  { A line lies between two cells, so all of them come after the fillings. }
  for I := 0 to High(Node.Cells) do
    with Node.Cells[I] do
    begin
      Edge(Edges[teTop], X, Y, X + W, Y);
      Edge(Edges[teBottom], X, Y + H, X + W, Y + H);
      Edge(Edges[teLeft], X, Y, X, Y + H);
      Edge(Edges[teRight], X + W, Y, X + W, Y + H);
    end;
  for I := 0 to High(Node.Cells) do
    DrawText(Canvas, Node.Cells[I].Text, Node.Cells[I].X, Node.Cells[I].Y);
end;

function FrameLabel(Item: TSlideItem): string;
begin
  if Item.Kind = ikPicture then
    Exit('그림');
  case Item.FrameKind of
    'chart': Result := '차트';
    'smartart': Result := 'SmartArt';
    'ole': Result := '포함된 개체';
    'media': Result := '미디어';
  else
    Result := Item.Name;
    if Result = '' then
      Result := '개체';
  end;
end;

procedure TSlidePainter.DrawFrame(Canvas: TSlideCanvas; Node: TSceneNode);
var
  Path: TSlidePath;
  Pen: TSlidePen;
begin
  Path.Clear;
  Path.RoundRect(0, 0, Node.Box.W, Node.Box.H, Min(4, Min(Node.Box.W, Node.Box.H) / 2));
  Canvas.FillPath(Path, SolidInk($FFF5F5F7));
  Pen := Default(TSlidePen);
  Pen.Color := $FFC7C7CC;
  Pen.Width := 1;
  Pen.Dash := [6, 4];
  Canvas.StrokePath(Path, Pen);
  Canvas.Save;
  Canvas.Clip(Path);
  DrawLabel(Canvas, FrameLabel(Node.Item), 'Arial', Node.Box.W / 2, Node.Box.H / 2,
    Min(16, Node.Box.H / 2), $FF8E8E93, 0);
  Canvas.Restore;
end;

{ Text }

procedure TSlidePainter.DrawLabel(Canvas: TSlideCanvas; const Text, Font: string; X, Middle,
  Size: Double; Color: TSlideColor; Align: Integer; Bold, Italic: Boolean);
var
  Letters: TSlideLetters;
begin
  if Text = '' then Exit;
  Letters := Default(TSlideLetters);
  Letters.Text := Text;
  Letters.Style.Font := Font;
  Letters.Style.Size := Size;
  Letters.Style.Bold := Bold;
  Letters.Style.Italic := Italic;
  Letters.Color := Color;
  Letters.Width := FMetrics.Measure(Text, Letters.Style);
  Letters.X := X;
  if Align = 0 then
    Letters.X := X - Letters.Width / 2
  else if Align > 0 then
    Letters.X := X - Letters.Width;
  Letters.Baseline := Middle + Size * 0.35;
  Letters.Style := DrawnStyle(Letters.Style, Text);
  Canvas.DrawLetters(Letters);
end;

procedure TSlidePainter.DrawRun(Canvas: TSlideCanvas; const Run: TGlyphRun; X, Y: Double);
var
  Letters: TSlideLetters;
  Picture: TSlidePicture;
  S, C: Double;
begin
  if Run.Media <> '' then
  begin
    Picture := FPictures.Find(Run.Media);
    if Picture <> nil then
      Canvas.DrawPicture(Picture, NoCut, X + Run.X, Y + Run.Baseline - Run.Ascent, Run.Width,
        Run.Ascent, 1);
    Exit;
  end;
  if Run.Text = '' then Exit;
  Letters := Default(TSlideLetters);
  Letters.Text := Run.Text;
  Letters.Style := DrawnStyle(Run.Style, Run.Text);
  Letters.X := X + Run.X;
  Letters.Baseline := Y + Run.Baseline;
  Letters.Width := Run.Width;
  Letters.Spacing := Run.Spacing;
  Letters.Underline := (Run.Underline <> '') and (Run.Underline <> 'none');
  Letters.Strike := (Run.Strike <> '') and (Run.Strike <> 'noStrike');
  Letters.RightToLeft := Run.RightToLeft;
  Letters.Color := Run.Color;
  if Run.Gradient.Kind = fkGradient then
    Letters.Color := MeanColor(Run.Gradient.Stops);
  Letters.OutlineColor := Run.OutlineColor;
  if Run.OutlineColor <> NoColor then
    Letters.OutlineWidth := Max(Run.OutlineWidth, 0.5);
  if (Run.Shadow.Color = NoColor) and (Run.Turn = 0) then
  begin
    Canvas.DrawLetters(Letters);
    Exit;
  end;
  Canvas.Save;
  if Run.Shadow.Color <> NoColor then
  begin
    SinCos(Run.Shadow.Angle * Pi / 180, S, C);
    Canvas.SetShadow(Run.Shadow.Color, EmuToPixels(Run.Shadow.Distance) * C,
      EmuToPixels(Run.Shadow.Distance) * S, EmuToPixels(Run.Shadow.Blur));
  end;
  if Run.Turn <> 0 then
  begin
    { Around the upper left corner of the letters }
    Canvas.Move(Letters.X, Letters.Baseline - 0.8 * Run.Style.Size);
    Canvas.Turn(Run.Turn);
    Letters.X := 0;
    Letters.Baseline := 0.8 * Run.Style.Size;
  end;
  Canvas.DrawLetters(Letters);
  Canvas.Restore;
end;

procedure TSlidePainter.DrawText(Canvas: TSlideCanvas; const Text: TTextLayout; X, Y: Double);
var
  L, R: Integer;
  Line: ^TTextLine;
  Path: TSlidePath;
begin
  X := X + Text.Insets.Left;
  Y := Y + Text.Insets.Top;
  { The columns of upright text have no height that a color could fill. }
  if Text.Vertical = '' then
    for L := 0 to High(Text.Lines) do
    begin
      Line := @Text.Lines[L];
      for R := 0 to High(Line^.Runs) do
        if Line^.Runs[R].Highlight <> NoColor then
        begin
          Path.Clear;
          Path.Rect(X + Line^.Runs[R].X, Y + Line^.Top, Line^.Runs[R].Width, Line^.Height);
          Canvas.FillPath(Path, SolidInk(Line^.Runs[R].Highlight));
        end;
    end;
  for L := 0 to High(Text.Lines) do
    for R := 0 to High(Text.Lines[L].Runs) do
      DrawRun(Canvas, Text.Lines[L].Runs[R], X, Y);
end;

end.
