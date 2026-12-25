{ Draws the pages of a Hangul document on a canvas for slides: borders and grounds, tables,
  shapes, pictures and letters. Every letter stands where Hancom Office would have it, whatever
  font of this computer draws it. }
unit Office.Hwp.Paint;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Math, Office.Hwp.Types, Office.Hwp.Document, Office.Hwp.Layout,
  Office.Slide.Shapes, Office.Slide.Theme, Office.Slide.Text, Office.Slide.Canvas,
  Office.Slide.Paint;

const
  { Units of the file in a pixel of the canvas }
  HwpPixel = 75;

type
  { A line is about to be drawn there. The places are in units of the file. }
  THwpLineEvent = procedure(Canvas: TSlideCanvas; Line: THwpLineBox; X, Y: Integer) of object;

  { The ground of a cell was drawn, and its text was not. }
  THwpCellEvent = procedure(Canvas: TSlideCanvas; Cell: THwpCell; X, Y, Width,
    Height: Integer) of object;

  { Letters that are not in the text yet }
  THwpTyping = record
    Para: THwpPara;
    Index: Integer;
    Text: string;
    Look: Integer;
  end;

  THwpPainter = class
  private
    FLayout: THwpLayout;
    FMetrics: TSlideMetrics;
    FPictures: TSlidePictures;
    FFiller: TSlidePainter;
    FOnCell: THwpCellEvent;
    FOnLine: THwpLineEvent;
    { The letters of a cell whose text runs downwards }
    FUpright: Boolean;
    FCanvas: TSlideCanvas;
    function Media(const Name: string): TBytes;
    function MediaMark(const Name: string): Pointer;
    function InkFor(const Fill: THwpFill; out Slide: TSlideFill): Boolean;
    procedure FillPath(const Path: TSlidePath; const Fill: THwpFill; X, Y, W, H: Double);
    procedure DrawLine(X1, Y1, X2, Y2: Double; Kind: Integer; Width: Double; Color: THwpColor);
    procedure DrawSide(X1, Y1, X2, Y2: Double; const Side: THwpBorder);
    procedure DrawBorders(X, Y, W, H: Double; const Fill: THwpBorderFill; Above, Below: Boolean);
    procedure DrawGround(X, Y, W, H: Double; const Fill: THwpBorderFill);
    procedure DrawFrame(Frame: THwpFrame; X, Y, From, Till: Integer);
    procedure DrawTextLine(Line: THwpLineBox; X, Y: Integer);
    procedure DrawLetters(const Text: string; X, Base, Width: Double; const Look: THwpLook;
      Script: THwpScript);
    procedure DrawText(const Text: UnicodeString; const Places: array of Integer; X, Base: Integer;
      const Look: THwpLook);
    procedure DrawObject(Box: THwpObjectBox; X, Y: Integer);
    procedure DrawTable(Box: THwpTableBox; X, Y: Integer);
    procedure DrawShape(Drawing: THwpDrawing; X, Y: Integer);
    procedure DrawPicture(Drawing: THwpDrawing; X, Y: Integer);
    procedure DrawEquation(Equation: THwpEquation; X, Y, W, H: Integer);
    procedure DrawForm(Form: THwpForm; X, Y, W, H: Integer);
    procedure DrawNamed(const Name: string; X, Y, W, H: Double);
    procedure DrawArrow(Kind, Size: Integer; TipX, TipY, FromX, FromY, Width: Double;
      Color: THwpColor);
  public
    Typing: THwpTyping;
    { Shows where tables without lines have their cells }
    ShowsGridlines: Boolean;
    { Both stay with the caller. }
    constructor Create(ALayout: THwpLayout; AMetrics: TSlideMetrics);
    destructor Destroy; override;
    { The canvas counts in pixels at 96 to the inch. }
    procedure DrawPage(Canvas: TSlideCanvas; Page: THwpPage);
    function SvgOf(Page: Integer): string;
    { How wide letters are in a look, in units of the file }
    function WidthOf(const Text: string; const Look: THwpLook): Integer;
    { Of a picture that was changed }
    procedure ForgetPictures;
    property Layout: THwpLayout read FLayout;
    property OnCell: THwpCellEvent read FOnCell write FOnCell;
    property OnLine: THwpLineEvent read FOnLine write FOnLine;
  end;

function HwpSlideColor(Color: THwpColor): TSlideColor;
{ How far below the base line letters of a look stand, for their size }
function HwpDrop(const Look: THwpLook; Script: THwpScript): Double;
{ Letters that only the fonts of Hancom know as others that all fonts have }
function HwpPlainSign(Code: LongWord): LongWord;
procedure DrawGroundColor(Canvas: TSlideCanvas; X, Y, W, H: Double; Color: TSlideColor);

implementation

uses
  Office.Hwp.Fonts, Office.Hwp.Equation, Office.Word.Symbols, Office.Drawio.Xml;

function HwpSlideColor(Color: THwpColor): TSlideColor;
begin
  if Color shr 24 <> 0 then Exit(NoColor);
  Result := $FF000000 or (Color and $FF) shl 16 or (Color and $FF00) or (Color shr 16) and $FF;
end;

function HwpDrop(const Look: THwpLook; Script: THwpScript): Double;
begin
  Result := Look.Offsets[Script] / 100;
  if Look.Superscript then
    Result := Result - 0.3
  else if Look.Subscript then
    Result := Result + 0.15;
end;

function HwpPlainSign(Code: LongWord): LongWord;
const
  Signs: array[0..27, 0..1] of LongWord = (($F0090, $273A), ($F0288, $24EA), ($F0289, $2460),
    ($F028A, $2461), ($F028B, $2462), ($F028C, $2463), ($F028D, $2464), ($F028E, $2465),
    ($F028F, $2466), ($F0290, $2467), ($F0291, $2468), ($F02EC, $25C7), ($F02FB, $25B8),
    ($F02FC, $25BA), ($F031C, $25A0), ($F03A0, $21B5), ($F03C5, $25A1), ($F03DA, $25A1),
    ($F03FF, $25A1), ($F0806, $250C), ($F0807, $252C), ($F0808, $2510), ($F080C, $2514),
    ($F080E, $2518), ($F0810, $2502), ($F081C, $2508), ($F0832, $2550), ($F0848, $2501));
var
  I: Integer;
  Sign: UnicodeString;
begin
  Result := Code;
  if (Code >= $F0000) and (Code < $F1000) then
  begin
    for I := 0 to High(Signs) do
      if Signs[I, 0] = Code then
        Exit(Signs[I, 1]);
  end
  else if (Code >= $F020) and (Code <= $F0FF) then
  begin
    { The signs of Wingdings are the ones that bullets have. }
    Sign := UTF8Decode(DecodeSymbol('Wingdings', Code));
    if Length(Sign) = 1 then
      Result := Ord(Sign[1]);
  end;
end;

function FourDashes(A, B, C, D: Double): TDoubles;
begin
  SetLength(Result, 4);
  Result[0] := A;
  Result[1] := B;
  Result[2] := C;
  Result[3] := D;
end;

{ THwpPainter }

constructor THwpPainter.Create(ALayout: THwpLayout; AMetrics: TSlideMetrics);
begin
  inherited Create;
  FLayout := ALayout;
  FMetrics := AMetrics;
  FPictures := TSlidePictures.Create(Media, MediaMark);
  FFiller := TSlidePainter.Create(FPictures, FMetrics);
end;

destructor THwpPainter.Destroy;
begin
  FFiller.Free;
  FPictures.Free;
  inherited Destroy;
end;

procedure THwpPainter.ForgetPictures;
begin
  FPictures.Clear;
end;

function THwpPainter.Media(const Name: string): TBytes;
begin
  Result := FLayout.Document.PictureBytes(StrToIntDef(Name, 0));
end;

function THwpPainter.MediaMark(const Name: string): Pointer;
begin
  Result := Pointer(PtrInt(StrToIntDef(Name, 0)));
end;

{ Fills }

function THwpPainter.InkFor(const Fill: THwpFill; out Slide: TSlideFill): Boolean;
const
  Patterns: array[0..5] of string = ('horz', 'vert', 'dnDiag', 'upDiag', 'smGrid', 'diagCross');
var
  I, Last: Integer;
  Place: Double;
begin
  Slide := Default(TSlideFill);
  Slide.Alpha := 1;
  if Fill.Alpha > 0 then
    Slide.Alpha := 1 - Fill.Alpha / 255;
  if (Fill.Kinds and 2 <> 0) and (Fill.Picture > 0) then
  begin
    Slide.Kind := fkPicture;
    Slide.Media := IntToStr(Fill.Picture);
    { 0 to 4 repeat it, 5 fits it to the size, the others put it once at some place. }
    Slide.IsTiled := Fill.PictureMode < 5;
    Slide.TileScaleX := 1;
    Slide.TileScaleY := 1;
    Slide.TileAlign := 'tl';
  end
  else if (Fill.Kinds and 4 <> 0) and (Fill.RampColors <> nil) then
  begin
    Slide.Kind := fkGradient;
    Last := High(Fill.RampColors);
    SetLength(Slide.Stops, Last + 1);
    for I := 0 to Last do
    begin
      Place := I / Max(1, Last);
      if (Length(Fill.RampPlaces) = Last + 1) and (Fill.RampPlaces[Last] > 0) then
        Place := Fill.RampPlaces[I] / Fill.RampPlaces[Last];
      Slide.Stops[I].Pos := Place;
      Slide.Stops[I].Color := WithOpacity(HwpSlideColor(Fill.RampColors[I]), Slide.Alpha);
    end;
    { Their angle counts from the bottom, and turns the other way. }
    Slide.Angle := 90 - Fill.Angle;
    while Slide.Angle < 0 do
      Slide.Angle := Slide.Angle + 360;
    if Fill.Ramp in [2, 3] then
      Slide.Path := 'circle'
    else if Fill.Ramp = 4 then
      Slide.Path := 'rect';
    Slide.CenterX := EnsureRange(Fill.CenterX, 0, 100) / 100;
    Slide.CenterY := EnsureRange(Fill.CenterY, 0, 100) / 100;
  end
  else if Fill.Kinds and 1 <> 0 then
  begin
    Slide.Color := WithOpacity(HwpSlideColor(Fill.Color), Slide.Alpha);
    Slide.Kind := fkSolid;
    if Slide.Color = NoColor then
      Slide.Kind := fkNone;
    if (Fill.Pattern >= 0) and (Fill.Pattern <= High(Patterns)) then
    begin
      Slide.Kind := fkPattern;
      Slide.Back := Slide.Color;
      Slide.Color := HwpSlideColor(Fill.PatternColor);
      Slide.Pattern := Patterns[Fill.Pattern];
    end;
  end;
  Result := not (Slide.Kind in [fkUnset, fkNone]);
end;

procedure THwpPainter.FillPath(const Path: TSlidePath; const Fill: THwpFill; X, Y, W, H: Double);
var
  Slide: TSlideFill;
  Under: THwpFill;
begin
  { A color lies below a picture. }
  if (Fill.Kinds and 1 <> 0) and (Fill.Kinds and 6 <> 0) then
  begin
    Under := Fill;
    Under.Kinds := 1;
    FillPath(Path, Under, X, Y, W, H);
  end;
  if InkFor(Fill, Slide) then
    FFiller.Fill(FCanvas, Path, Slide, X, Y, W, H);
end;

procedure THwpPainter.DrawGround(X, Y, W, H: Double; const Fill: THwpBorderFill);
var
  Path: TSlidePath;
begin
  if (Fill.Fill.Kinds = 0) or (W <= 0) or (H <= 0) then Exit;
  Path.Clear;
  Path.Rect(X, Y, W, H);
  FillPath(Path, Fill.Fill, X, Y, W, H);
end;

{ Lines }

{ How far the parts of a double line are away from its middle, and how thick they are, both for
  the width of the whole line. False for one that is no double line. }
function PartsOf(Kind: Integer; out Places, Widths: TDoubles): Boolean;

  procedure Take(const A, B: array of Double);
  var
    I: Integer;
  begin
    SetLength(Places, Length(A));
    SetLength(Widths, Length(A));
    for I := 0 to High(A) do
    begin
      Places[I] := A[I];
      Widths[I] := B[I];
    end;
  end;

begin
  Result := True;
  case Kind of
    8, 13: Take([-1 / 3, 1 / 3], [1 / 3, 1 / 3]);
    9: Take([-0.4, 0.25], [0.2, 0.5]);
    10: Take([-0.25, 0.4], [0.5, 0.2]);
    11: Take([-0.425, 0, 0.425], [0.15, 0.4, 0.15]);
  else
    Result := False;
  end;
end;

procedure THwpPainter.DrawLine(X1, Y1, X2, Y2: Double; Kind: Integer; Width: Double;
  Color: THwpColor);
var
  Pen: TSlidePen;
  Path: TSlidePath;
  Places, Widths: TDoubles;
  I, Count: Integer;
  Length_, UX, UY, Step: Double;

  procedure Dash(const Values: array of Double);
  var
    J: Integer;
  begin
    SetLength(Pen.Dash, Length(Values));
    for J := 0 to High(Values) do
      Pen.Dash[J] := Values[J];
  end;

begin
  if (Kind <= 0) or (Color shr 24 <> 0) then Exit;
  Pen := Default(TSlidePen);
  Pen.Color := HwpSlideColor(Color);
  { Thinner ones cannot be seen on a screen. }
  Pen.Width := Max(Width, 0.4);
  Length_ := Sqrt(Sqr(X2 - X1) + Sqr(Y2 - Y1));
  if Length_ < 0.001 then Exit;
  UX := (X2 - X1) / Length_;
  UY := (Y2 - Y1) / Length_;
  if PartsOf(Kind, Places, Widths) then
  begin
    Width := Max(Width, 1.6);
    for I := 0 to High(Places) do
    begin
      Path.Clear;
      Path.M(X1 - UY * Places[I] * Width, Y1 + UX * Places[I] * Width);
      Path.L(X2 - UY * Places[I] * Width, Y2 + UX * Places[I] * Width);
      Pen.Width := Max(0.4, Widths[I] * Width);
      FCanvas.StrokePath(Path, Pen);
    end;
    Exit;
  end;
  Path.Clear;
  Path.M(X1, Y1);
  if Kind = 12 then
  begin
    Step := Max(2, Width * 2);
    Count := Min(5000, Trunc(Length_ / Step));
    for I := 0 to Count - 1 do
      Path.Q(X1 + UX * (I + 0.5) * Step - UY * Step * (1 - 2 * (I and 1)) * 0.6,
        Y1 + UY * (I + 0.5) * Step + UX * Step * (1 - 2 * (I and 1)) * 0.6,
        X1 + UX * (I + 1) * Step, Y1 + UY * (I + 1) * Step);
  end
  else
    Path.L(X2, Y2);
  Step := Max(Pen.Width, 0.6);
  case Kind of
    2: Dash([Step * 4, Step * 2]);
    3: Dash([Step, Step * 1.5]);
    4: Dash([Step * 6, Step * 2, Step, Step * 2]);
    5: Dash([Step * 6, Step * 2, Step, Step * 2, Step, Step * 2]);
    6: Dash([Step * 8, Step * 3]);
    7:
      begin
        Dash([0.01, Step * 2]);
        Pen.Cap := 'round';
      end;
  end;
  FCanvas.StrokePath(Path, Pen);
end;

procedure THwpPainter.DrawSide(X1, Y1, X2, Y2: Double; const Side: THwpBorder);
begin
  if Side.Kind > 0 then
    DrawLine(X1, Y1, X2, Y2, Side.Kind, HwpLineWidths[Min(Side.Width, High(HwpLineWidths))] *
      96 / 25.4, Side.Color);
end;

procedure THwpPainter.DrawBorders(X, Y, W, H: Double; const Fill: THwpBorderFill; Above,
  Below: Boolean);
begin
  if Fill.Attr shr 2 and 7 <> 0 then
    DrawSide(X, Y + H, X + W, Y, Fill.Diagonal);
  if Fill.Attr shr 5 and 7 <> 0 then
    DrawSide(X, Y, X + W, Y + H, Fill.Diagonal);
  DrawSide(X, Y, X, Y + H, Fill.Sides[0]);
  DrawSide(X + W, Y, X + W, Y + H, Fill.Sides[1]);
  if Above then
    DrawSide(X, Y, X + W, Y, Fill.Sides[2]);
  if Below then
    DrawSide(X, Y + H, X + W, Y + H, Fill.Sides[3]);
end;

{ Text }

function THwpPainter.WidthOf(const Text: string; const Look: THwpLook): Integer;
var
  Wide: UnicodeString;
  I: Integer;
  Code: LongWord;
  Script: THwpScript;
begin
  Result := 0;
  Wide := UTF8Decode(Text);
  I := 1;
  while I <= Length(Wide) do
  begin
    Code := Ord(Wide[I]);
    if (Code >= $D800) and (Code < $DC00) and (I < Length(Wide)) then
    begin
      Code := $10000 + (Code - $D800) shl 10 + (Ord(Wide[I + 1]) and $3FF);
      Inc(I);
    end;
    Inc(I);
    Script := HwpScriptOf(Code);
    Inc(Result, HwpLetterWidth(HwpAdvance(HwpFaceNumber(FLayout.Document.FontName(Script,
      Look.Fonts[Script])), Code), HwpLetterSize(Look, Script), Look.Ratios[Script],
      Look.Spacings[Script], (Code = 32) or (Code = $A0)));
  end;
end;

{ Letters of one script, which take exactly this width }
procedure THwpPainter.DrawLetters(const Text: string; X, Base, Width: Double;
  const Look: THwpLook; Script: THwpScript);
const
  { How much thicker letters are that have to be made bold, as a part of their size }
  BoldLine = 0.045;
var
  Letters: TSlideLetters;
  Ratio, Natural, Drop: Double;
  Outline: TSlideColor;
  Count, I: Integer;
begin
  Letters := Default(TSlideLetters);
  Letters.Text := Text;
  Letters.Style.Font := HwpDrawnFont(FLayout.Document.FontName(Script, Look.Fonts[Script]));
  Letters.Style.Size := HwpLetterSize(Look, Script) / HwpPixel;
  Letters.Style.Bold := Look.Bold;
  Letters.Style.Italic := Look.Italic;
  if Letters.Style.Size <= 0 then Exit;
  Natural := FMetrics.Measure(Text, Letters.Style);
  Letters.Style := DrawnStyle(Letters.Style, Text);
  Count := 0;
  I := 1;
  while I <= Length(Text) do
  begin
    Inc(Count);
    Inc(I, Max(1, ClusterLength(Text, I)));
  end;
  Ratio := Max(Look.Ratios[Script], 1) / 100;
  if Width <= 0 then
    Width := Natural * Ratio;
  Letters.Spacing := (Width / Ratio - Natural) / Max(Count, 1);
  { A single letter that is wider than its place is not made to lap over its neighbors. }
  if (Count = 1) and (Natural > 0) and (Letters.Spacing < 0) and (Natural * Ratio > Width * 1.25) then
  begin
    Ratio := Width / Natural;
    Letters.Spacing := 0;
  end;
  { Neither is one that is narrower: it stands in the middle. }
  if (Count = 1) and (Letters.Spacing > 0) and (Length(Text) > 1) then
  begin
    X := X + (Width - Natural * Ratio) / 2;
    Width := Natural * Ratio;
    Letters.Spacing := 0;
  end;
  Letters.Width := Width / Ratio;
  Letters.Color := HwpSlideColor(Look.Color);
  if Letters.Color = NoColor then
    Letters.Color := $FF000000;
  { Where the font of this computer has no bold letters, they are made thicker. }
  if Look.Bold and not Letters.Style.Bold then
  begin
    Letters.OutlineColor := Letters.Color;
    Letters.OutlineWidth := Letters.Style.Size * BoldLine;
  end;
  Drop := HwpDrop(Look, Script) * Look.Height / HwpPixel;
  FCanvas.Save;
  FCanvas.Move(X, Base + Drop);
  if Ratio <> 1 then
    FCanvas.Stretch(Ratio, 1);
  { A shadow, letters that are raised or cut in, and outlines }
  if (Look.Attr shr 11 and 3 <> 0) and (Look.ShadowColor shr 24 = 0) then
  begin
    Natural := Letters.Style.Size / 100;
    FCanvas.Move(Look.ShadowX * Natural, Look.ShadowY * Natural);
    Outline := Letters.OutlineColor;
    Letters.Color := HwpSlideColor(Look.ShadowColor);
    if Outline <> NoColor then
      Letters.OutlineColor := Letters.Color;
    FCanvas.DrawLetters(Letters);
    FCanvas.Move(-Look.ShadowX * Natural, -Look.ShadowY * Natural);
    Letters.Color := HwpSlideColor(Look.Color);
    Letters.OutlineColor := Outline;
  end;
  if Look.Attr and $6000 <> 0 then
  begin
    Letters.OutlineColor := NoColor;
    Natural := Max(0.6, Letters.Style.Size / 25);
    if Look.Attr and $2000 = 0 then
      Natural := -Natural;
    Letters.Color := $FF808080;
    FCanvas.Move(Natural, Natural);
    FCanvas.DrawLetters(Letters);
    FCanvas.Move(-Natural, -Natural);
    Letters.Color := $FFFFFFFF;
  end
  else if Look.Attr shr 8 and 7 <> 0 then
  begin
    Letters.OutlineColor := Letters.Color;
    Letters.OutlineWidth := Max(0.6, Letters.Style.Size / 20);
    Letters.Color := $FFFFFFFF;
  end;
  FCanvas.DrawLetters(Letters);
  FCanvas.Restore;
end;

procedure DrawGroundColor(Canvas: TSlideCanvas; X, Y, W, H: Double; Color: TSlideColor);
var
  Path: TSlidePath;
begin
  Path.Clear;
  Path.Rect(X, Y, W, H);
  Canvas.FillPath(Path, SolidInk(Color));
end;

function IsAlone(Code: LongWord): Boolean;
begin
  Result := (Code = $B7) or (Code >= $2000) and (Code < $AC00) or (Code >= $E000);
end;

{ Letters of one look. The places are those of every unit and of the end, from X. }
procedure THwpPainter.DrawText(const Text: UnicodeString; const Places: array of Integer; X,
  Base: Integer; const Look: THwpLook);
const
  Dots: array[1..6] of string = ('●', '○', 'ˇ', '~', '･', ':');
var
  I, N, From, Units: Integer;
  Code, Sign: LongWord;
  Script, Current: THwpScript;
  Chunk, Name, CurrentName: string;
  Dot: THwpLook;
  Size, Left, Right, Height: Double;

  procedure Flush(Finish: Integer);
  var
    Place, Room: Double;
  begin
    Place := (X + Places[From]) / HwpPixel;
    Room := (Places[Finish] - Places[From]) / HwpPixel;
    if (Chunk <> '') and FUpright and (Current <> 1) then
    begin
      { The page is turned, and this letter back again. }
      FCanvas.Save;
      FCanvas.Move(Place + Room / 2, Base / HwpPixel - Size * 0.35);
      FCanvas.Turn(-90);
      DrawLetters(Chunk, -Room / 2, Size * 0.35, Room, Look, Current);
      FCanvas.Restore;
    end
    else if Chunk <> '' then
      DrawLetters(Chunk, Place, Base / HwpPixel, Room, Look, Current);
    Chunk := '';
    From := Finish;
  end;

begin
  N := Length(Text);
  if N = 0 then Exit;
  Left := (X + Places[0]) / HwpPixel;
  Right := (X + Places[N]) / HwpPixel;
  Size := Look.Height / HwpPixel;
  if (Look.ShadeColor shr 24 = 0) and (Look.ShadeColor <> $FFFFFF) and (Right > Left) then
    DrawGroundColor(FCanvas, Left, Base / HwpPixel - Size * 0.85, Right - Left, Size,
      HwpSlideColor(Look.ShadeColor));
  Chunk := '';
  From := 0;
  Current := 0;
  CurrentName := '';
  I := 0;
  while I < N do
  begin
    Code := Ord(HwpShownUnit(Text[I + 1]));
    Units := 1;
    if (Code >= $D800) and (Code < $DC00) and (I + 1 < N) then
    begin
      Code := $10000 + (Code - $D800) shl 10 + (Ord(Text[I + 2]) and $3FF);
      Units := 2;
    end;
    if (Code <= 32) or (Code = $A0) or (Code = $2007) then
    begin
      Flush(I);
      From := I + Units;
    end
    else
    begin
      Script := HwpScriptOf(Code);
      Name := FLayout.Document.FontName(Script, Look.Fonts[Script]);
      if (Chunk <> '') and ((Script <> Current) and ((Name <> CurrentName) or
        (Look.Ratios[Script] <> Look.Ratios[Current]) or
        (Look.Sizes[Script] <> Look.Sizes[Current]) or
        (Look.Spacings[Script] <> Look.Spacings[Current]) or
        (Look.Offsets[Script] <> Look.Offsets[Current])) or FUpright) then
        Flush(I);
      Sign := HwpPlainSign(Code);
      { Marks between letters, whose place in the font differs from one to the other }
      if IsAlone(Code) and (Chunk <> '') then
        Flush(I);
      if Chunk = '' then
      begin
        Current := Script;
        CurrentName := Name;
        From := I;
      end;
      Chunk := Chunk + CodePointToUtf8(Sign);
      if IsAlone(Code) then
        Flush(I + Units);
    end;
    Inc(I, Units);
  end;
  Flush(N);
  { What belongs to all letters }
  Height := Base / HwpPixel;
  if Look.Underline = 1 then
    DrawLine(Left, Height + Size * 0.12, Right, Height + Size * 0.12, Look.UnderlineShape + 1,
      Max(0.5, Size / 22), Look.UnderlineColor)
  else if Look.Underline = 3 then
    DrawLine(Left, Height - Size * 0.92, Right, Height - Size * 0.92, Look.UnderlineShape + 1,
      Max(0.5, Size / 22), Look.UnderlineColor);
  if Look.Strike then
    DrawLine(Left, Height - Size * 0.3, Right, Height - Size * 0.3,
      Look.Attr shr 26 and 15 + 1, Max(0.5, Size / 22), Look.StrikeColor);
  I := Look.Attr shr 21 and 15;
  if (I >= 1) and (I <= High(Dots)) then
  begin
    Dot := Look;
    Dot.Height := Look.Height * 3 div 10;
    Dot.Attr := 0;
    FillChar(Dot.Offsets, SizeOf(Dot.Offsets), 0);
    for From := 0 to N - 1 do
      if (Text[From + 1] > ' ') and (Places[From + 1] > Places[From]) then
        DrawLetters(Dots[I], (X + (Places[From] + Places[From + 1]) / 2) / HwpPixel - Size * 0.15,
          Height - Size * 0.9, 0, Dot, 0);
  end;
end;

procedure THwpPainter.DrawTextLine(Line: THwpLineBox; X, Y: Integer);
var
  Para: THwpPara;
  Places: array of Integer;
  Look: THwpLook;
  Control: THwpControl;
  I, J, N, Run, Finish, Units, Base, Shift: Integer;
  Head: string;
  Wide: UnicodeString;

  { The letters from I on up to J }
  procedure Letters(From, Till: Integer);
  var
    K: Integer;
  begin
    SetLength(Places, Till - From + 1);
    for K := From to Till do
      Places[K - From] := Line.Places[K];
    DrawText(Copy(Para.Text, Line.Start + From + 1, Till - From), Places, X + Shift, Base, Look);
  end;

  { Each size of letters has its own place in the line. }
  procedure Stand;
  begin
    Base := Y + Line.BaseOf(Round(Look.Height * 0.85), Look.Height - Round(Look.Height * 0.85));
  end;

  { Text that is not in the paragraph }
  procedure Shown(const Text: UnicodeString; Left: Integer);
  var
    K: Integer;
  begin
    if Text = '' then Exit;
    Stand;
    SetLength(Places, Length(Text) + 1);
    Places[0] := Left;
    for K := 1 to Length(Text) do
      Places[K] := Left + WidthOf(UTF8Encode(Copy(Text, 1, K)), Look);
    DrawText(Text, Places, X, Base, Look);
  end;

  procedure ShowTyping;
  begin
    Look := FLayout.Document.Look(Typing.Look);
    Look.SetUnderline(1);
    Look.UnderlineColor := Look.Color;
    Shown(UTF8Decode(Typing.Text), Line.Places[I]);
    Shift := WidthOf(Typing.Text, Look);
  end;

begin
  Para := Line.Para;
  FLayout.Measure(Line);
  if Assigned(FOnLine) then
    FOnLine(FCanvas, Line, X, Y);
  Base := 0;
  N := Line.Finish - Line.Start;
  Shift := 0;
  for I := 0 to High(Para.Ranges) do
    if (Para.Ranges[I].Tag shr 24 = 2) and (Para.Ranges[I].Start < Line.Finish) and
      (Para.Ranges[I].Finish > Line.Start) then
    begin
      J := EnsureRange(Para.Ranges[I].Start - Line.Start, 0, N);
      Units := EnsureRange(Para.Ranges[I].Finish - Line.Start, 0, N);
      DrawGroundColor(FCanvas, (X + Line.Places[J]) / HwpPixel, Y / HwpPixel,
        (Line.Places[Units] - Line.Places[J]) / HwpPixel, Line.Height / HwpPixel,
        HwpSlideColor(Para.Ranges[I].Tag and $FFFFFF));
    end;
  if Line.IsFirst then
  begin
    Head := FLayout.HeadText(Para, Run);
    if Head <> '' then
    begin
      Look := FLayout.Document.Look(Run);
      Look.SetUnderline(0);
      Look.SetStrike(False);
      Shown(UTF8Decode(Head), Line.HeadX);
    end;
  end;
  I := 0;
  while I <= N do
  begin
    if (Typing.Text <> '') and (Typing.Para = Para) and (Typing.Index = Line.Start + I) and
      (Shift = 0) and ((I < N) or Line.IsLast) then
      ShowTyping;
    if I = N then Break;
    Run := Para.RunAt(Line.Start + I);
    if Run >= 0 then
      Look := FLayout.Document.Look(Para.Runs[Run].Look)
    else
      Look := FLayout.Document.Look(0);
    Stand;
    if Para.Text[Line.Start + I + 1] >= ' ' then
    begin
      Finish := N;
      if (Run >= 0) and (Run < High(Para.Runs)) then
        Finish := Min(N, Para.Runs[Run + 1].Start - Line.Start);
      if (Typing.Text <> '') and (Typing.Para = Para) and (Typing.Index > Line.Start + I) then
        Finish := Min(Finish, Typing.Index - Line.Start);
      J := I + 1;
      while (J < Finish) and (Para.Text[Line.Start + J + 1] >= ' ') do
        Inc(J);
      Letters(I, J);
      I := J;
      Continue;
    end;
    Units := Max(1, Para.UnitsAt(Line.Start + I));
    J := Min(N, I + Units);
    case Ord(Para.Text[Line.Start + I + 1]) of
      24, 30, 31: Letters(I, J);
      9:
        begin
          { The dots or lines that lead to what follows }
          Run := 0;
          if I + 4 <= N then
            Run := Ord(Para.Text[Line.Start + I + 4]) and $FF;
          if (Run > 0) and (Run <= 13) then
            DrawLine((X + Shift + Line.Places[I]) / HwpPixel + 2, Base / HwpPixel -
              Look.Height / HwpPixel * 0.05, (X + Shift + Line.Places[J]) / HwpPixel - 2,
              Base / HwpPixel - Look.Height / HwpPixel * 0.05, Run, 0.6, Look.Color);
        end;
    else
      Control := Para.ControlAt(Line.Start + I);
      if (Control <> nil) and not (Control is THwpObject) then
      begin
        Wide := UTF8Decode(FLayout.ShownText(Control, Line.Page));
        if Wide <> '' then
        begin
          if (Control is THwpText) and THwpText(Control).IsNote then
            Look.SetVertical(1);
          Shown(Wide, Line.Places[I] + Shift);
        end;
      end;
    end;
    I := J;
  end;
  for I := 0 to High(Line.Items) do
    DrawObject(THwpObjectBox(Line.Items[I]), X + Line.Items[I].X, Y + Line.Items[I].Y);
end;

{ Frames }

procedure THwpPainter.DrawFrame(Frame: THwpFrame; X, Y, From, Till: Integer);
var
  I: Integer;
  Box: THwpBox;
  Fill: THwpBorderFill;
  Look: THwpLook;
  Width: Integer;
begin
  for I := 0 to Frame.Count - 1 do
  begin
    Box := Frame[I];
    { What belongs to another page }
    if (Box.Layer = 0) and ((Box.Y + Box.Height <= From) and (Box.Height > 0) and (From > 0) or
      (Box.Y >= Till)) then Continue;
    if Box is THwpLineBox then
      DrawTextLine(THwpLineBox(Box), X + Box.X, Y + Box.Y)
    else if Box is THwpObjectBox then
      DrawObject(THwpObjectBox(Box), X + Box.X, Y + Box.Y)
    else if Box is THwpGroundBox then
    begin
      Fill := FLayout.Document.BorderFill(THwpGroundBox(Box).BorderFill);
      DrawGround((X + Box.X) / HwpPixel, (Y + Box.Y) / HwpPixel, Box.Width / HwpPixel,
        Box.Height / HwpPixel, Fill);
      DrawBorders((X + Box.X) / HwpPixel, (Y + Box.Y) / HwpPixel, Box.Width / HwpPixel,
        Box.Height / HwpPixel, Fill, not THwpGroundBox(Box).OpenAbove,
        not THwpGroundBox(Box).OpenBelow);
    end
    else if Box is THwpRuleBox then
      DrawLine((X + Box.X) / HwpPixel, (Y + Box.Y) / HwpPixel, (X + Box.X + Box.Width) / HwpPixel,
        (Y + Box.Y + Box.Height) / HwpPixel, THwpRuleBox(Box).Kind,
        HwpLineWidths[Min(THwpRuleBox(Box).LineWidth, High(HwpLineWidths))] * 96 / 25.4,
        THwpRuleBox(Box).Color)
    else if Box is THwpNumberBox then
    begin
      if THwpNumberBox(Box).Look >= 0 then
        Look := FLayout.Document.Look(THwpNumberBox(Box).Look)
      else
      begin
        Look := FLayout.Document.Look(0);
        Look.Attr := 0;
        Look.Color := 0;
        Look.Height := 1000;
      end;
      Width := WidthOf(THwpNumberBox(Box).Text, Look);
      case THwpNumberBox(Box).Align of
        haCenter: Width := (Box.Width - Width) div 2;
        haRight: Width := Box.Width - Width;
      else
        Width := 0;
      end;
      DrawLetters(THwpNumberBox(Box).Text, (X + Box.X + Width) / HwpPixel,
        (Y + Box.Y + Box.Height * 0.85) / HwpPixel, 0, Look, 1);
    end;
  end;
end;

{ Objects }

procedure THwpPainter.DrawNamed(const Name: string; X, Y, W, H: Double);
var
  Path: TSlidePath;
  Pen: TSlidePen;
begin
  if (W <= 0) or (H <= 0) then Exit;
  Path.Clear;
  Path.Rect(X, Y, W, H);
  FCanvas.FillPath(Path, SolidInk($FFF4F4F6));
  Pen := Default(TSlidePen);
  Pen.Color := $FFB8BCC4;
  Pen.Width := 1;
  FCanvas.StrokePath(Path, Pen);
  FFiller.DrawLabel(FCanvas, Name, '', X + W / 2, Y + H / 2, EnsureRange(H / 4, 6, 14), $FF6B7280,
    0);
end;

procedure THwpPainter.DrawObject(Box: THwpObjectBox; X, Y: Integer);
var
  I, Left, Top: Integer;
  Shape: THwpShapeBox;
  Mirrors, Spills: Boolean;
  Path: TSlidePath;
begin
  Left := X + Box.InnerX;
  Top := Y + Box.InnerY;
  if Box is THwpTableBox then
    DrawTable(THwpTableBox(Box), Left, Top)
  else if Box.Control is THwpEquation then
    DrawEquation(THwpEquation(Box.Control), Left, Top, Box.InnerWidth, Box.InnerHeight)
  else if Box.Control is THwpForm then
    DrawForm(THwpForm(Box.Control), Left, Top, Box.InnerWidth, Box.InnerHeight)
  else if Box is THwpShapeBox then
  begin
    Shape := THwpShapeBox(Box);
    if THwpShape(Box.Control).Drawing <> nil then
      DrawShape(THwpShape(Box.Control).Drawing, Left, Top);
    for I := 0 to High(Shape.Texts) do
      with Shape.Texts[I] do
      begin
        { The text turns with its shape, but is never mirrored. }
        Mirrors := (Drawing.Angle mod 360 <> 0) and (Drawing.Items = nil);
        if Mirrors then
        begin
          FCanvas.Save;
          FCanvas.Move((Left + X + Width / 2) / HwpPixel, (Top + Y + Height / 2) / HwpPixel);
          FCanvas.Turn(Drawing.Angle);
          FCanvas.Move(-(Left + X + Width / 2) / HwpPixel, -(Top + Y + Height / 2) / HwpPixel);
        end;
        { Lines for which the shape has no room are cut off. }
        Spills := TextY + Frame.Height > Y + Height + HwpPixel * 4;
        if Spills then
        begin
          FCanvas.Save;
          Path.Clear;
          Path.Rect((Left + X) / HwpPixel - 2, (Top + Y) / HwpPixel - 2, Width / HwpPixel + 4,
            Height / HwpPixel + 4);
          FCanvas.Clip(Path);
        end;
        DrawFrame(Frame, Left + X, Top + TextY, 0, MaxInt);
        if Spills then
          FCanvas.Restore;
        if Mirrors then
          FCanvas.Restore;
      end;
  end
  else
    DrawNamed('개체', Left / HwpPixel, Top / HwpPixel, Box.InnerWidth / HwpPixel,
      Box.InnerHeight / HwpPixel);
  if Box.Caption <> nil then
    DrawFrame(Box.Caption, X + Box.CaptionX, Y + Box.CaptionY, 0, MaxInt);
end;

procedure THwpPainter.DrawTable(Box: THwpTableBox; X, Y: Integer);
var
  Table: THwpTable;
  Fill: THwpBorderFill;
  Path: TSlidePath;
  Pen: TSlidePen;
  I, J, Shift: Integer;
  IsCut, WasUpright: Boolean;
begin
  Table := Box.Table;
  if Table.BorderFill > 0 then
  begin
    Fill := FLayout.Document.BorderFill(Table.BorderFill);
    DrawGround(X / HwpPixel, Y / HwpPixel, Box.InnerWidth / HwpPixel, Box.InnerHeight / HwpPixel,
      Fill);
    if Table.CellSpacing <> 0 then
      DrawBorders(X / HwpPixel, Y / HwpPixel, Box.InnerWidth / HwpPixel,
        Box.InnerHeight / HwpPixel, Fill, True, True);
  end;
  for I := 0 to High(Box.Parts) do
    with Box.Parts[I] do
    begin
      for J := 0 to High(Table.Zones) do
        if (Cell.Row >= Table.Zones[J].Row1) and (Cell.Row <= Table.Zones[J].Row2) and
          (Cell.Col >= Table.Zones[J].Col1) and (Cell.Col <= Table.Zones[J].Col2) then
          DrawGround((Box.Parts[I].X + X) / HwpPixel, (Box.Parts[I].Y + Y) / HwpPixel,
            Width / HwpPixel, Height / HwpPixel,
            FLayout.Document.BorderFill(Table.Zones[J].BorderFill));
    end;
  { All grounds, then all lines, so that no cell hides the line of its neighbor }
  for I := 0 to High(Box.Parts) do
    DrawGround((Box.Parts[I].X + X) / HwpPixel, (Box.Parts[I].Y + Y) / HwpPixel,
      Box.Parts[I].Width / HwpPixel, Box.Parts[I].Height / HwpPixel,
      FLayout.Document.BorderFill(Box.Parts[I].Cell.BorderFill));
  if Assigned(FOnCell) then
    for I := 0 to High(Box.Parts) do
      FOnCell(FCanvas, Box.Parts[I].Cell, Box.Parts[I].X + X, Box.Parts[I].Y + Y,
        Box.Parts[I].Width, Box.Parts[I].Height);
  for I := 0 to High(Box.Parts) do
  begin
    Fill := FLayout.Document.BorderFill(Box.Parts[I].Cell.BorderFill);
    if ShowsGridlines and ((Fill.Sides[0].Kind = 0) or (Fill.Sides[1].Kind = 0) or
      (Fill.Sides[2].Kind = 0) or (Fill.Sides[3].Kind = 0)) then
    begin
      Path.Clear;
      Path.Rect((Box.Parts[I].X + X) / HwpPixel, (Box.Parts[I].Y + Y) / HwpPixel,
        Box.Parts[I].Width / HwpPixel, Box.Parts[I].Height / HwpPixel);
      Pen := Default(TSlidePen);
      Pen.Color := $FFF0B8B8;
      Pen.Width := 0.5;
      SetLength(Pen.Dash, 2);
      Pen.Dash[0] := 1.5;
      Pen.Dash[1] := 1.5;
      FCanvas.StrokePath(Path, Pen);
    end;
  end;
  for I := 0 to High(Box.Parts) do
    DrawBorders((Box.Parts[I].X + X) / HwpPixel, (Box.Parts[I].Y + Y) / HwpPixel,
      Box.Parts[I].Width / HwpPixel, Box.Parts[I].Height / HwpPixel,
      FLayout.Document.BorderFill(Box.Parts[I].Cell.BorderFill), True, True);
  for I := 0 to High(Box.Parts) do
  begin
    if Box.Parts[I].Cell.IsUpright then
    begin
      { Lines go from the right to the left. }
      FCanvas.Save;
      WasUpright := FUpright;
      FUpright := True;
      Shift := Box.Parts[I].Width - Table.CellMargin(Box.Parts[I].Cell, 1);
      J := Shift - Table.CellMargin(Box.Parts[I].Cell, 0) - Box.Parts[I].Frame.Height;
      if J > 0 then
        Dec(Shift, J * Box.Parts[I].Cell.VertAlign div 2);
      FCanvas.Move((X + Box.Parts[I].X + Shift) / HwpPixel, (Y + Box.Parts[I].Y +
        Table.CellMargin(Box.Parts[I].Cell, 2)) / HwpPixel);
      FCanvas.Turn(90);
      DrawFrame(Box.Parts[I].Frame, 0, 0, 0, MaxInt);
      FUpright := WasUpright;
      FCanvas.Restore;
      Continue;
    end;
    IsCut := Box.Parts[I].IsCutAbove or Box.Parts[I].IsCutBelow;
    if IsCut then
    begin
      FCanvas.Save;
      Path.Clear;
      Path.Rect((X + Box.Parts[I].X) / HwpPixel, (Y + Box.Parts[I].Y) / HwpPixel - 1,
        Box.Parts[I].Width / HwpPixel, Box.Parts[I].Height / HwpPixel + 2);
      FCanvas.Clip(Path);
    end;
    J := MaxInt;
    if Box.Parts[I].IsCutBelow then
      J := Box.Parts[I].Till;
    DrawFrame(Box.Parts[I].Frame, X + Box.Parts[I].TextX, Y + Box.Parts[I].TextY -
      Box.Parts[I].From, Box.Parts[I].From, J);
    if IsCut then
      FCanvas.Restore;
  end;
end;

{ Shapes }

procedure THwpPainter.DrawArrow(Kind, Size: Integer; TipX, TipY, FromX, FromY, Width: Double;
  Color: THwpColor);
const
  Factors: array[0..2] of Double = (2, 4, 6);
var
  Path: TSlidePath;
  Long_, Wide, D, UX, UY: Double;
  Pen: TSlidePen;
  Ink: TSlideInk;

  procedure Point(Back, Side: Double; First: Boolean = False);
  begin
    if First then
      Path.M(TipX - UX * Back - UY * Side, TipY - UY * Back + UX * Side)
    else
      Path.L(TipX - UX * Back - UY * Side, TipY - UY * Back + UX * Side);
  end;

begin
  if Kind = 0 then Exit;
  D := Sqrt(Sqr(TipX - FromX) + Sqr(TipY - FromY));
  if D < 0.01 then Exit;
  UX := (TipX - FromX) / D;
  UY := (TipY - FromY) / D;
  Width := Max(Width, 3.84);
  Long_ := Width * Factors[EnsureRange(Size div 3, 0, 2)];
  Wide := Width * Factors[EnsureRange(Size mod 3, 0, 2)];
  Path.Clear;
  Ink := SolidInk(HwpSlideColor(Color));
  case Kind of
    2:
      begin
        Point(Long_, -Wide / 2, True);
        Point(0, 0);
        Point(Long_, Wide / 2);
        Pen := Default(TSlidePen);
        Pen.Color := HwpSlideColor(Color);
        Pen.Width := Width;
        FCanvas.StrokePath(Path, Pen);
        Exit;
      end;
    3:
      begin
        Point(Long_, -Wide / 2, True);
        Point(0, 0);
        Point(Long_, Wide / 2);
        Point(Long_ * 0.7, 0);
      end;
    4, 7:
      begin
        Point(-Long_ / 2, 0, True);
        Point(0, Wide / 2);
        Point(Long_ / 2, 0);
        Point(0, -Wide / 2);
      end;
    5, 8: Path.Ellipse(TipX, TipY, Wide / 2, Wide / 2);
    6, 9:
      begin
        Point(-Long_ / 2, -Wide / 2, True);
        Point(-Long_ / 2, Wide / 2);
        Point(Long_ / 2, Wide / 2);
        Point(Long_ / 2, -Wide / 2);
      end;
  else
    Point(Long_, -Wide / 2, True);
    Point(0, 0);
    Point(Long_, Wide / 2);
  end;
  Path.Z;
  FCanvas.FillPath(Path, Ink);
end;

procedure THwpPainter.DrawShape(Drawing: THwpDrawing; X, Y: Integer);
var
  Path: TSlidePath;
  Pen: TSlidePen;
  I, Kind: Integer;
  X1, Y1, X2, Y2, Width, R, A1, A2: Double;
  IsOpen, IsFilled: Boolean;

  { The points are in the shape, and the matrix takes them to the object. }
  procedure Place;
  var
    K: Integer;
    PX, PY: Double;
  begin
    X1 := MaxDouble;
    Y1 := MaxDouble;
    X2 := -MaxDouble;
    Y2 := -MaxDouble;
    K := 0;
    while K < High(Path.Points) do
    begin
      PX := Path.Points[K];
      PY := Path.Points[K + 1];
      Path.Points[K] := EnsureRange((X + Drawing.Matrix[0] * PX + Drawing.Matrix[1] * PY +
        Drawing.Matrix[2]) / HwpPixel, -1E5, 1E5);
      Path.Points[K + 1] := EnsureRange((Y + Drawing.Matrix[3] * PX + Drawing.Matrix[4] * PY +
        Drawing.Matrix[5]) / HwpPixel, -1E5, 1E5);
      X1 := Min(X1, Path.Points[K]);
      X2 := Max(X2, Path.Points[K]);
      Y1 := Min(Y1, Path.Points[K + 1]);
      Y2 := Max(Y2, Path.Points[K + 1]);
      Inc(K, 2);
    end;
  end;

  function PX(Index: Integer): Double;
  begin
    Result := Drawing.Points[Index].X;
  end;

  function PY(Index: Integer): Double;
  begin
    Result := Drawing.Points[Index].Y;
  end;

begin
  if Drawing.Kind = hdGroup then
  begin
    for I := 0 to High(Drawing.Items) do
      DrawShape(Drawing.Items[I], X, Y);
    Exit;
  end;
  if Drawing.Kind = hdPicture then
  begin
    DrawPicture(Drawing, X, Y);
    Exit;
  end;
  Path.Clear;
  IsOpen := False;
  IsFilled := True;
  case Drawing.Kind of
    hdLine, hdConnector:
      begin
        for I := 0 to High(Drawing.Points) do
          if I = 0 then
            Path.M(PX(I), PY(I))
          else
            Path.L(PX(I), PY(I));
        IsOpen := True;
        IsFilled := False;
      end;
    hdEllipse:
      if (Drawing.Round > 0) and (Length(Drawing.Points) >= 7) then
      begin
        { A part of it, from the sixth point to the seventh }
        A1 := ArcTan2(PY(3) - PY(0), PX(3) - PX(0)) * 180 / Pi;
        A2 := ArcTan2(PY(4) - PY(0), PX(4) - PX(0)) * 180 / Pi;
        if A2 <= A1 then
          A2 := A2 + 360;
        Path.MoveArc(PX(0), PY(0), Drawing.OwnWidth / 2, Drawing.OwnHeight / 2, A1, A2 - A1);
        IsOpen := Drawing.Round = 1;
        if Drawing.Round = 2 then
          Path.L(PX(0), PY(0));
        if not IsOpen then
          Path.Z;
      end
      else
        Path.Ellipse(Drawing.OwnWidth / 2, Drawing.OwnHeight / 2, Drawing.OwnWidth / 2,
          Drawing.OwnHeight / 2);
    hdArc:
      if Length(Drawing.Points) >= 3 then
      begin
        { A quarter: the middle, and the ends of the two half axes }
        A1 := ArcTan2(PY(1) - PY(0), PX(1) - PX(0)) * 180 / Pi;
        A2 := ArcTan2(PY(2) - PY(0), PX(2) - PX(0)) * 180 / Pi - A1;
        if A2 > 180 then
          A2 := A2 - 360
        else if A2 < -180 then
          A2 := A2 + 360;
        Path.MoveArc(PX(0), PY(0), Max(Abs(PX(1) - PX(0)), Abs(PX(2) - PX(0))),
          Max(Abs(PY(1) - PY(0)), Abs(PY(2) - PY(0))), A1, A2);
        IsOpen := Drawing.Round = 0;
        if Drawing.Round = 1 then
          Path.L(PX(0), PY(0));
        if not IsOpen then
          Path.Z;
      end;
    hdPolygon:
      begin
        for I := 0 to High(Drawing.Points) do
          if I = 0 then
            Path.M(PX(I), PY(I))
          else
            Path.L(PX(I), PY(I));
        I := High(Drawing.Points);
        IsOpen := (I < 2) or (Abs(PX(0) - PX(I)) + Abs(PY(0) - PY(I)) > 10);
        if not IsOpen then
          Path.Z;
      end;
    hdCurve:
      if Length(Drawing.Points) > 1 then
      begin
        Path.M(PX(0), PY(0));
        I := 1;
        while I <= High(Drawing.Points) do
          if (I - 1 <= High(Drawing.Segments)) and (Drawing.Segments[I - 1] = 1) and
            (I + 2 <= High(Drawing.Points)) then
          begin
            Path.C(PX(I), PY(I), PX(I + 1), PY(I + 1), PX(I + 2), PY(I + 2));
            Inc(I, 3);
          end
          else
          begin
            Path.L(PX(I), PY(I));
            Inc(I);
          end;
        I := High(Drawing.Points);
        IsOpen := Abs(PX(0) - PX(I)) + Abs(PY(0) - PY(I)) > 10;
      end;
  else
    if (Drawing.Kind = hdRect) and (Drawing.Round > 0) then
      Path.RoundRect(0, 0, Drawing.OwnWidth, Drawing.OwnHeight,
        Min(Drawing.OwnWidth, Drawing.OwnHeight) * Min(Drawing.Round, 50) / 100)
    else
      Path.Rect(0, 0, Drawing.OwnWidth, Drawing.OwnHeight);
  end;
  if Path.IsEmpty then Exit;
  Place;
  case Drawing.Kind of
    hdOle:
      begin
        DrawNamed('OLE 개체', X1, Y1, X2 - X1, Y2 - Y1);
        Exit;
      end;
    hdChart:
      begin
        DrawNamed('차트', X1, Y1, X2 - X1, Y2 - Y1);
        Exit;
      end;
    hdText:
      begin
        FFiller.DrawLabel(FCanvas, Drawing.ArtText, Drawing.ArtFont, (X1 + X2) / 2, (Y1 + Y2) / 2,
          Max(4, Min((Y2 - Y1) * 0.8, (X2 - X1) / Max(1, Length(UTF8Decode(Drawing.ArtText))))),
          HwpSlideColor(Drawing.Fill.Color), 0);
        Exit;
      end;
    hdUnknown: Exit;
  end;
  if (Drawing.ShadowKind > 0) and IsFilled and (Drawing.ShadowColor shr 24 = 0) then
  begin
    Path.Transform(1, 1, Drawing.ShadowX / HwpPixel, Drawing.ShadowY / HwpPixel);
    FCanvas.FillPath(Path, SolidInk(HwpSlideColor(Drawing.ShadowColor)));
    Path.Transform(1, 1, -Drawing.ShadowX / HwpPixel, -Drawing.ShadowY / HwpPixel);
  end;
  if IsFilled then
    FillPath(Path, Drawing.Fill, X1, Y1, X2 - X1, Y2 - Y1);
  Kind := Drawing.LineAttr and $3F;
  if (Kind = 0) or (Drawing.LineColor shr 24 <> 0) then Exit;
  Width := Max(Drawing.LineWidth / HwpPixel, 0.5);
  if (Drawing.Kind in [hdLine, hdConnector]) and (Length(Path.Points) = 4) then
    DrawLine(Path.Points[0], Path.Points[1], Path.Points[2], Path.Points[3], Kind, Width,
      Drawing.LineColor)
  else
  begin
    Pen := Default(TSlidePen);
    Pen.Color := HwpSlideColor(Drawing.LineColor);
    Pen.Width := Width;
    R := Max(Width, 0.8);
    case Kind of
      2, 6: Pen.Dash := FourDashes(R * 4, R * 2, R * 4, R * 2);
      3, 7: Pen.Dash := FourDashes(R, R * 1.5, R, R * 1.5);
      4, 5: Pen.Dash := FourDashes(R * 6, R * 2, R, R * 2);
    end;
    FCanvas.StrokePath(Path, Pen);
  end;
  I := High(Path.Points);
  if IsOpen and (I >= 3) then
  begin
    DrawArrow(Drawing.LineAttr shr 10 and $3F, Drawing.LineAttr shr 22 and $F, Path.Points[0], Path.Points[1],
      Path.Points[2], Path.Points[3], Width, Drawing.LineColor);
    DrawArrow(Drawing.LineAttr shr 16 and $3F, Drawing.LineAttr shr 26 and $F, Path.Points[I - 1], Path.Points[I],
      Path.Points[I - 3], Path.Points[I - 2], Width, Drawing.LineColor);
  end;
end;

procedure THwpPainter.DrawPicture(Drawing: THwpDrawing; X, Y: Integer);
var
  Picture: TSlidePicture;
  Cut: TSlideRect;
  Matrix: TSlideMatrix;
  W, H, ScaleX, ScaleY, Opacity: Double;
  Path: TSlidePath;
  Pen: TSlidePen;
  Name: string;
begin
  W := Drawing.OwnWidth / HwpPixel;
  H := Drawing.OwnHeight / HwpPixel;
  if (W <= 0) or (H <= 0) then Exit;
  Picture := FPictures.Find(IntToStr(Drawing.Picture));
  Matrix.A := Drawing.Matrix[0];
  Matrix.C := Drawing.Matrix[1];
  Matrix.E := (X + Drawing.Matrix[2]) / HwpPixel;
  Matrix.B := Drawing.Matrix[3];
  Matrix.D := Drawing.Matrix[4];
  Matrix.F := (Y + Drawing.Matrix[5]) / HwpPixel;
  FCanvas.Save;
  FCanvas.Concat(Matrix);
  if (Picture = nil) or (Picture.Width <= 0) or (Picture.Height <= 0) then
  begin
    Name := '그림';
    if (Drawing.Picture > 0) and (Drawing.Picture <= Length(FLayout.Document.Binaries)) then
      Name := Name + ' (' + UpperCase(FLayout.Document.Binaries[Drawing.Picture - 1].Extension) +
        ')';
    DrawNamed(Name, 0, 0, W, H);
    FCanvas.Restore;
    Exit;
  end;
  { The part that shows is told for the size that the picture has in the file. }
  Cut := NoCut;
  if (Drawing.CropRight > Drawing.CropLeft) and (Drawing.CropBottom > Drawing.CropTop) then
  begin
    ScaleX := HwpPixel;
    if (Drawing.PictureWidth > 0) and (Drawing.PictureHeight > 0) then
    begin
      ScaleX := Drawing.PictureWidth / Picture.Width;
      ScaleY := Drawing.PictureHeight / Picture.Height;
    end
    else
    begin
      if (Drawing.CropLeft = 0) or (Drawing.CropTop = 0) then
        ScaleX := 0;
      if Drawing.CropLeft = 0 then
        ScaleX := Drawing.CropRight / Picture.Width;
      if Drawing.CropTop = 0 then
        ScaleX := Max(ScaleX, Drawing.CropBottom / Picture.Height);
      ScaleY := ScaleX;
    end;
    Cut.Left := EnsureRange(Drawing.CropLeft / ScaleX / Picture.Width, 0, 0.99);
    Cut.Top := EnsureRange(Drawing.CropTop / ScaleY / Picture.Height, 0, 0.99);
    Cut.Right := EnsureRange(1 - Drawing.CropRight / ScaleX / Picture.Width, 0, 0.99 - Cut.Left);
    Cut.Bottom := EnsureRange(1 - Drawing.CropBottom / ScaleY / Picture.Height, 0,
      0.99 - Cut.Top);
    { What is less than a point is only rounding. }
    if Cut.Left * Picture.Width < 0.5 then Cut.Left := 0;
    if Cut.Top * Picture.Height < 0.5 then Cut.Top := 0;
    if Cut.Right * Picture.Width < 0.5 then Cut.Right := 0;
    if Cut.Bottom * Picture.Height < 0.5 then Cut.Bottom := 0;
  end;
  Opacity := 1 - EnsureRange(Drawing.Transparency, 0, 100) / 100;
  { A picture for the ground of a page is made pale by its brightness. }
  if (Drawing.PictureBright > 0) and (Drawing.PictureContrast < 0) then
    Opacity := Opacity * Max(0.15, 1 - Drawing.PictureBright / 100);
  FCanvas.DrawPicture(Picture, Cut, 0, 0, W, H, Opacity);
  if (Drawing.LineWidth > 0) and (Drawing.LineAttr and $3F > 0) and
    (Drawing.LineColor shr 24 = 0) then
  begin
    Path.Clear;
    Path.Rect(0, 0, W, H);
    Pen := Default(TSlidePen);
    Pen.Color := HwpSlideColor(Drawing.LineColor);
    Pen.Width := Drawing.LineWidth / HwpPixel;
    FCanvas.StrokePath(Path, Pen);
  end;
  FCanvas.Restore;
end;

procedure THwpPainter.DrawEquation(Equation: THwpEquation; X, Y, W, H: Integer);
var
  Picture: THwpFormula;
begin
  Picture := THwpFormula.Create(Equation.Script, FMetrics);
  try
    Picture.Draw(FCanvas, X / HwpPixel, Y / HwpPixel, W / HwpPixel, H / HwpPixel,
      Equation.FontSize / HwpPixel, HwpSlideColor(Equation.Color));
  finally
    Picture.Free;
  end;
end;

procedure THwpPainter.DrawForm(Form: THwpForm; X, Y, W, H: Integer);
var
  Path: TSlidePath;
  Pen: TSlidePen;
  Left, Top, Wide, High_, Size: Double;
  Text: string;
  Color: TSlideColor;
begin
  Left := X / HwpPixel;
  Top := Y / HwpPixel;
  Wide := W / HwpPixel;
  High_ := H / HwpPixel;
  Size := EnsureRange(High_ * 0.55, 7, 13);
  Color := HwpSlideColor(Form.ForeColor);
  if Color = NoColor then
    Color := $FF000000;
  Pen := Default(TSlidePen);
  Pen.Color := $FF7A7F87;
  Pen.Width := 1;
  Path.Clear;
  Text := Form.Caption_;
  if Form.Kind in [1, 3] then
  begin
    if Form.Kind = 1 then
      Path.Rect(Left + 2, Top + (High_ - Size) / 2, Size, Size)
    else
      Path.Ellipse(Left + 2 + Size / 2, Top + High_ / 2, Size / 2, Size / 2);
    FCanvas.FillPath(Path, SolidInk($FFFFFFFF));
    FCanvas.StrokePath(Path, Pen);
    if Form.Checked then
    begin
      Path.Clear;
      if Form.Kind = 1 then
      begin
        Path.M(Left + 2 + Size * 0.2, Top + High_ / 2);
        Path.L(Left + 2 + Size * 0.43, Top + High_ / 2 + Size * 0.25);
        Path.L(Left + 2 + Size * 0.8, Top + High_ / 2 - Size * 0.28);
        Pen.Color := $FF000000;
        Pen.Width := 1.5;
        FCanvas.StrokePath(Path, Pen);
      end
      else
      begin
        Path.Ellipse(Left + 2 + Size / 2, Top + High_ / 2, Size / 4, Size / 4);
        FCanvas.FillPath(Path, SolidInk($FF000000));
      end;
    end;
    FFiller.DrawLabel(FCanvas, Text, '', Left + Size + 6, Top + High_ / 2, Size, Color);
    Exit;
  end;
  Path.Rect(Left, Top, Wide, High_);
  if Form.Kind = 0 then
    FCanvas.FillPath(Path, SolidInk($FFF0F0F0))
  else
    FCanvas.FillPath(Path, SolidInk($FFFFFFFF));
  FCanvas.StrokePath(Path, Pen);
  if Form.Kind = 0 then
    FFiller.DrawLabel(FCanvas, Text, '', Left + Wide / 2, Top + High_ / 2, Size, Color, 0)
  else
    FFiller.DrawLabel(FCanvas, Form.Text, '', Left + 4, Top + High_ / 2, Size, Color);
  if Form.Kind = 2 then
  begin
    Path.Clear;
    Path.M(Left + Wide - 13, Top + High_ / 2 - 2);
    Path.L(Left + Wide - 5, Top + High_ / 2 - 2);
    Path.L(Left + Wide - 9, Top + High_ / 2 + 3);
    Path.Z;
    FCanvas.FillPath(Path, SolidInk($FF555A62));
  end;
end;

{ Pages }

procedure THwpPainter.DrawPage(Canvas: TSlideCanvas; Page: THwpPage);
var
  Fill, Empty: THwpBorderFill;
begin
  FCanvas := Canvas;
  FUpright := False;
  DrawGroundColor(Canvas, 0, 0, Page.Width / HwpPixel, Page.Height / HwpPixel, $FFFFFFFF);
  if Page.BorderFill > 0 then
  begin
    Fill := FLayout.Document.BorderFill(Page.BorderFill);
    if not Page.HidesFill then
      if Page.FillsPaper then
        DrawGround(0, 0, Page.Width / HwpPixel, Page.Height / HwpPixel, Fill)
      else
        DrawGround(Page.BorderX / HwpPixel, Page.BorderY / HwpPixel, Page.BorderWidth / HwpPixel,
          Page.BorderHeight / HwpPixel, Fill);
    Empty := Fill;
    Empty.Attr := Empty.Attr and not $FC;
    if not Page.HidesBorder then
      DrawBorders(Page.BorderX / HwpPixel, Page.BorderY / HwpPixel, Page.BorderWidth / HwpPixel,
        Page.BorderHeight / HwpPixel, Empty, True, True);
  end;
  DrawFrame(Page, 0, 0, 0, MaxInt);
end;

function THwpPainter.SvgOf(Page: Integer): string;
var
  Canvas: TSvgSlideCanvas;
begin
  Canvas := TSvgSlideCanvas.Create(FLayout.Pages[Page].Width / HwpPixel,
    FLayout.Pages[Page].Height / HwpPixel);
  try
    DrawPage(Canvas, FLayout.Pages[Page]);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

end.
