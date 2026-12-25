{ Draws slides with the graphics of macOS: turned letters, shadows, ramps of colors, clips and
  layers. On other systems this unit has only the function that says so. }
unit Office.Slide.MacCanvas;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}

interface

uses
  Vcl.Graphics, Office.Slide.Canvas;

{ A canvas that draws where the canvas of the VCL does now, with the units of that one. Nil where
  there is none. Free it before the other one is used again. }
function CreateSystemCanvas(Canvas: TCanvas): TSlideCanvas;

implementation

{$ifndef DARWIN}

function CreateSystemCanvas(Canvas: TCanvas): TSlideCanvas;
begin
  Result := nil;
end;

{$else}

uses
  Classes, SysUtils, Math, CocoaAll, Vcl.Backend, Office.Slide.Shapes, Office.Slide.Theme,
  Office.Slide.Text;

type
  { The name that CocoaAll has for it is longer than Free Pascal can take. }
  SlideBitmapImage = objccategory external (NSBitmapImageRep)
    function initWithSlidePixels(planes: Pointer; width, height, bitsPerSample,
      samplesPerPixel: NSInteger; hasAlpha, isPlanar: ObjCBOOL; colorSpaceName: NSString;
      bytesPerRow, bitsPerPixel: NSInteger): id;
      message 'initWithBitmapDataPlanes:pixelsWide:pixelsHigh:bitsPerSample:samplesPerPixel:hasAlpha:isPlanar:colorSpaceName:bytesPerRow:bitsPerPixel:';
  end;

  TMacSlideCanvas = class(TSlideCanvas)
  private
    FPool: NSAutoreleasePool;
    { The context of a bitmap or of the printer, which is current only while something is drawn }
    FTarget: NSGraphicsContext;
    FHasShadow: Boolean;
    FShadows: array of Boolean;
    function Port: Pointer;
    function PathOf(const Path: TSlidePath): NSBezierPath;
    { What has a ramp or many parts throws one shadow as a whole. }
    procedure BeginWhole;
    procedure EndWhole;
  protected
    procedure MatrixChanged(const Change: TSlideMatrix); override;
  public
    constructor Create(ATarget: NSGraphicsContext);
    destructor Destroy; override;
    procedure Save; override;
    procedure Restore; override;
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
  end;

const
  { Keeps of what was drawn as much as the new color is opaque }
  BlendDestinationIn = 22;

procedure CGContextBeginTransparencyLayer(Context, Info: Pointer); cdecl;
  external name 'CGContextBeginTransparencyLayer';
procedure CGContextEndTransparencyLayer(Context: Pointer); cdecl;
  external name 'CGContextEndTransparencyLayer';
procedure CGContextSetAlpha(Context: Pointer; Alpha: Double); cdecl;
  external name 'CGContextSetAlpha';
procedure CGContextSetBlendMode(Context: Pointer; Mode: LongInt); cdecl;
  external name 'CGContextSetBlendMode';

{$linkframework ApplicationServices}

function ToNS(const S: string): NSString;
begin
  Result := NSString.stringWithUTF8String(PAnsiChar(S));
  if Result = nil then
    Result := NSString.string_;
end;

function ColorOf(Color: TSlideColor): NSColor;
begin
  Result := NSColor.colorWithSRGBRed_green_blue_alpha(((Color shr 16) and $FF) / 255,
    ((Color shr 8) and $FF) / 255, (Color and $FF) / 255, (Color shr 24) / 255);
end;

{ Fonts by their name, their look and their size. Asking the system for one takes long. }
var
  Fonts: NSMutableDictionary = nil;

function FontOf(const Style: TLetterStyle): NSFont;
var
  Key: NSString;
begin
  Key := ToNS(Format('%s|%d|%d|%.3f', [Style.Font, Ord(Style.Bold), Ord(Style.Italic),
    Style.Size]));
  if Fonts = nil then
    Fonts := NSMutableDictionary.alloc.init;
  Result := NSFont(Fonts.objectForKey(Key));
  if Result <> nil then Exit;
  Result := NSFontManager.sharedFontManager.fontWithFamily_traits_weight_size(ToNS(Style.Font), 0,
    5, Style.Size);
  if Result = nil then
    Result := NSFont.fontWithName_size(ToNS(Style.Font), Style.Size);
  if Result = nil then
    Result := NSFont.systemFontOfSize(Style.Size);
  { One after the other: a font without slanted letters would not become bold either. }
  if Style.Bold then
    Result := NSFontManager.sharedFontManager.convertFont_toHaveTrait(Result, NSBoldFontMask);
  if Style.Italic then
    Result := NSFontManager.sharedFontManager.convertFont_toHaveTrait(Result, NSItalicFontMask);
  if Fonts.count > 500 then
    Fonts.removeAllObjects;
  Fonts.setObject_forKey(Result, Key);
end;

{ TMacSlideCanvas }

constructor TMacSlideCanvas.Create(ATarget: NSGraphicsContext);
begin
  inherited Create;
  FPool := NSAutoreleasePool.alloc.init;
  FTarget := ATarget;
  NSGraphicsContext.classSaveGraphicsState;
  if FTarget <> nil then
    NSGraphicsContext.setCurrentContext(FTarget);
  { The state of the target itself }
  NSGraphicsContext.currentContext.saveGraphicsState;
  NSGraphicsContext.currentContext.setImageInterpolation(NSImageInterpolationHigh);
end;

destructor TMacSlideCanvas.Destroy;
begin
  NSGraphicsContext.currentContext.restoreGraphicsState;
  if FTarget <> nil then
    FTarget.flushGraphics;
  NSGraphicsContext.classRestoreGraphicsState;
  FPool.release;
  inherited;
end;

function TMacSlideCanvas.Port: Pointer;
begin
  Result := NSGraphicsContext.currentContext.graphicsPort;
end;

procedure TMacSlideCanvas.MatrixChanged(const Change: TSlideMatrix);
var
  Transform: NSAffineTransform;
  Values: NSAffineTransformStruct;
begin
  Values.m11 := Change.A;
  Values.m12 := Change.B;
  Values.m21 := Change.C;
  Values.m22 := Change.D;
  Values.tX := Change.E;
  Values.tY := Change.F;
  Transform := NSAffineTransform.transform;
  Transform.setTransformStruct(Values);
  Transform.concat;
end;

procedure TMacSlideCanvas.Save;
begin
  inherited;
  NSGraphicsContext.currentContext.saveGraphicsState;
  SetLength(FShadows, Length(FShadows) + 1);
  FShadows[High(FShadows)] := FHasShadow;
end;

procedure TMacSlideCanvas.Restore;
begin
  inherited;
  NSGraphicsContext.currentContext.restoreGraphicsState;
  FHasShadow := FShadows[High(FShadows)];
  SetLength(FShadows, High(FShadows));
end;

function TMacSlideCanvas.PathOf(const Path: TSlidePath): NSBezierPath;
var
  I, P: Integer;

  function Next: NSPoint;
  begin
    Result := NSMakePoint(Path.Points[P], Path.Points[P + 1]);
    Inc(P, 2);
  end;

var
  First, Second, Last: NSPoint;
begin
  Result := NSBezierPath.bezierPath;
  P := 0;
  for I := 0 to High(Path.Verbs) do
    case Path.Verbs[I] of
      pvMove: Result.moveToPoint(Next);
      { A line without a start would raise an exception of the system. }
      pvLine:
        if Result.isEmpty then
          Result.moveToPoint(Next)
        else
          Result.lineToPoint(Next);
      pvCurve:
        begin
          First := Next;
          Second := Next;
          Last := Next;
          if Result.isEmpty then
            Result.moveToPoint(First);
          Result.curveToPoint_controlPoint1_controlPoint2(Last, First, Second);
        end;
      pvClose:
        if not Result.isEmpty then
          Result.closePath;
    end;
end;

procedure TMacSlideCanvas.Clip(const Path: TSlidePath);
begin
  PathOf(Path).addClip;
end;

procedure TMacSlideCanvas.SetShadow(Color: TSlideColor; DX, DY, Blur: Double);
var
  Shadow: NSShadow;
begin
  FHasShadow := Color <> NoColor;
  Shadow := NSShadow(NSShadow.alloc.init.autorelease);
  if FHasShadow then
  begin
    { The system takes these in the units of the target, with y going up. }
    with FMatrix do
    begin
      Shadow.setShadowOffset(NSMakeSize(A * DX + C * DY, -(B * DX + D * DY)));
      Shadow.setShadowBlurRadius(Blur * Sqrt(Abs(A * D - B * C)));
    end;
    Shadow.setShadowColor(ColorOf(Color));
  end
  else
    Shadow.setShadowColor(nil);
  Shadow.set_;
end;

procedure TMacSlideCanvas.BeginWhole;
begin
  NSGraphicsContext.currentContext.saveGraphicsState;
  if FHasShadow then
    CGContextBeginTransparencyLayer(Port, nil);
end;

procedure TMacSlideCanvas.EndWhole;
begin
  if FHasShadow then
    CGContextEndTransparencyLayer(Port);
  NSGraphicsContext.currentContext.restoreGraphicsState;
end;

procedure TMacSlideCanvas.FillPath(const Path: TSlidePath; const Ink: TSlideInk;
  EvenOdd: Boolean);
var
  Shape: NSBezierPath;
  Colors: NSMutableArray;
  Places: array of Double;
  Ramp: NSGradient;
  I: Integer;
begin
  if (Ink.Kind = inkNone) or Path.IsEmpty then Exit;
  Shape := PathOf(Path);
  if EvenOdd then
    Shape.setWindingRule(NSEvenOddWindingRule);
  if (Ink.Kind = inkSolid) or (Length(Ink.Stops) < 2) then
  begin
    if Ink.Kind = inkSolid then
      ColorOf(Ink.Color).setFill
    else
      ColorOf(MeanColor(Ink.Stops)).setFill;
    Shape.fill;
    Exit;
  end;
  Colors := NSMutableArray.array_;
  SetLength(Places, Length(Ink.Stops));
  for I := 0 to High(Ink.Stops) do
  begin
    Colors.addObject(ColorOf(Ink.Stops[I].Color));
    Places[I] := EnsureRange(Ink.Stops[I].Pos, 0, 1);
  end;
  Ramp := NSGradient(NSGradient.alloc.initWithColors_atLocations_colorSpace(Colors, @Places[0],
    NSColorSpace.sRGBColorSpace));
  if Ramp = nil then Exit;
  BeginWhole;
  Shape.addClip;
  if Ink.Kind = inkLinear then
    Ramp.drawFromPoint_toPoint_options(NSMakePoint(Ink.X1, Ink.Y1), NSMakePoint(Ink.X2, Ink.Y2),
      NSGradientDrawsBeforeStartingLocation or NSGradientDrawsAfterEndingLocation)
  else
    Ramp.drawFromCenter_radius_toCenter_radius_options(NSMakePoint(Ink.X1, Ink.Y1), 0,
      NSMakePoint(Ink.X1, Ink.Y1), Ink.Radius, NSGradientDrawsBeforeStartingLocation or
      NSGradientDrawsAfterEndingLocation);
  EndWhole;
  Ramp.release;
end;

procedure TMacSlideCanvas.StrokePath(const Path: TSlidePath; const Pen: TSlidePen);
var
  Shape: NSBezierPath;
  Dash: array of Double;
  I: Integer;
begin
  if (Pen.Color = NoColor) or (Pen.Width <= 0) or Path.IsEmpty then Exit;
  Shape := PathOf(Path);
  Shape.setLineWidth(Pen.Width);
  Shape.setMiterLimit(8);
  if Pen.Cap = 'round' then
    Shape.setLineCapStyle(NSRoundLineCapStyle)
  else if Pen.Cap = 'square' then
    Shape.setLineCapStyle(NSSquareLineCapStyle);
  if Pen.Join = 'round' then
    Shape.setLineJoinStyle(NSRoundLineJoinStyle)
  else if Pen.Join = 'bevel' then
    Shape.setLineJoinStyle(NSBevelLineJoinStyle);
  if Pen.Dash <> nil then
  begin
    SetLength(Dash, Length(Pen.Dash));
    for I := 0 to High(Dash) do
      Dash[I] := Pen.Dash[I];
    Shape.setLineDash_count_phase(@Dash[0], Length(Dash), 0);
  end;
  ColorOf(Pen.Color).setStroke;
  Shape.stroke;
end;

{ An image of plain points. The system copies them, so they are not kept twice. }
function PlainImage(Picture: TSlidePicture): NSImage;
var
  Rep: NSBitmapImageRep;
  Row: Integer;
begin
  Result := nil;
  Rep := NSBitmapImageRep(NSBitmapImageRep.alloc.initWithSlidePixels(nil, Picture.Width,
    Picture.Height, 8, 4, True, False, NSDeviceRGBColorSpace, Picture.Width * 4, 32));
  if Rep = nil then Exit;
  for Row := 0 to Picture.Height - 1 do
    Move(Picture.Data[Row * Picture.Width * 4], PByte(Rep.bitmapData)[Row * Rep.bytesPerRow],
      Picture.Width * 4);
  Result := NSImage.alloc.initWithSize(NSMakeSize(Picture.Width, Picture.Height));
  Result.addRepresentation(Rep);
  Rep.release;
  Picture.Data := nil;
end;

procedure TMacSlideCanvas.DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W,
  H: Double; Opacity: Double);
var
  Image: NSImage;
  Left, Top, Right, Bottom, Wide, High_: Double;
  Size: NSSize;
begin
  if not Picture.HasNative then
  begin
    Picture.HasNative := True;
    if Picture.IsPlain then
      Picture.Native := PlainImage(Picture)
    else if Picture.Data <> nil then
      Picture.Native := NSImage.alloc.initWithData(NSData.dataWithBytes_length(@Picture.Data[0],
        Length(Picture.Data)));
  end;
  Image := NSImage(Picture.Native);
  Wide := 1 - Source.Left - Source.Right;
  High_ := 1 - Source.Top - Source.Bottom;
  if (Image = nil) or (Wide <= 0) or (High_ <= 0) then Exit;
  Size := Image.size;
  if (Size.width <= 0) or (Size.height <= 0) then Exit;
  { Cuts below zero leave room around the picture. }
  Left := Max(Source.Left, 0);
  Top := Max(Source.Top, 0);
  Right := Min(1 - Source.Right, 1);
  Bottom := Min(1 - Source.Bottom, 1);
  Image.drawInRect_fromRect_operation_fraction_respectFlipped_hints(
    NSMakeRect(X + (Left - Source.Left) / Wide * W, Y + (Top - Source.Top) / High_ * H,
    (Right - Left) / Wide * W, (Bottom - Top) / High_ * H),
    { The system counts the rows of a picture from the bottom. }
    NSMakeRect(Left * Size.width, (1 - Bottom) * Size.height, (Right - Left) * Size.width,
    (Bottom - Top) * Size.height), NSCompositeSourceOver, Opacity, True, nil);
end;

procedure TMacSlideCanvas.DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y,
  W, H: Double);
var
  Image: NSBitmapImageRep;
  Rows, I, Alpha: Integer;
  Dest: PByte;
begin
  if (Length(Colors) = 0) or (Columns <= 0) then Exit;
  Rows := Length(Colors) div Columns;
  Image := NSBitmapImageRep(NSBitmapImageRep.alloc.initWithSlidePixels(nil, Columns, Rows, 8, 4,
    True, False, NSDeviceRGBColorSpace, Columns * 4, 32));
  if Image = nil then Exit;
  Dest := PByte(Image.bitmapData);
  { The colors are multiplied by how opaque they are. }
  for I := 0 to Rows * Columns - 1 do
  begin
    Alpha := Colors[I] shr 24;
    Dest[0] := (((Colors[I] shr 16) and $FF) * Alpha + 127) div 255;
    Dest[1] := (((Colors[I] shr 8) and $FF) * Alpha + 127) div 255;
    Dest[2] := ((Colors[I] and $FF) * Alpha + 127) div 255;
    Dest[3] := Alpha;
    Inc(Dest, 4);
  end;
  Image.drawInRect_fromRect_operation_fraction_respectFlipped_hints(NSMakeRect(X, Y, W, H),
    NSMakeRect(0, 0, Columns, Rows), NSCompositeSourceOver, 1, True, nil);
  Image.release;
end;

procedure TMacSlideCanvas.DrawLetters(const Letters: TSlideLetters);
const
  { To the right, as a part of the height }
  Slant = 0.21;
var
  Look: NSMutableDictionary;
  Font: NSFont;
  Place: NSRect;
begin
  if (Letters.Text = '') or (Letters.Color = NoColor) then Exit;
  Font := FontOf(Letters.Style);
  Look := NSMutableDictionary.dictionary;
  Look.setObject_forKey(Font, NSFontAttributeName);
  if Letters.Style.Italic and
    (NSFontManager.sharedFontManager.traitsOfFont(Font) and NSItalicFontMask = 0) then
    Look.setObject_forKey(NSNumber.numberWithDouble(Slant), NSObliquenessAttributeName);
  if Letters.Spacing <> 0 then
    Look.setObject_forKey(NSNumber.numberWithDouble(Letters.Spacing), NSKernAttributeName);
  if Letters.Underline then
    Look.setObject_forKey(NSNumber.numberWithInt(NSUnderlineStyleSingle),
      NSUnderlineStyleAttributeName);
  if Letters.Strike then
    Look.setObject_forKey(NSNumber.numberWithInt(NSUnderlineStyleSingle),
      NSStrikethroughStyleAttributeName);
  { Without the option for line fragments the origin is on the base line. }
  Place := NSMakeRect(Letters.X, Letters.Baseline, 0, 0);
  if (Letters.OutlineColor <> NoColor) and (Letters.OutlineWidth > 0) and
    (Letters.Style.Size > 0) then
  begin
    { The outline lies behind the letters. Its width is told in hundredths of their size. }
    Look.setObject_forKey(NSNumber.numberWithDouble(Letters.OutlineWidth / Letters.Style.Size *
      100), NSStrokeWidthAttributeName);
    Look.setObject_forKey(ColorOf(Letters.OutlineColor), NSStrokeColorAttributeName);
    Look.setObject_forKey(ColorOf(Letters.OutlineColor), NSForegroundColorAttributeName);
    ToNS(Letters.Text).drawWithRect_options_attributes(Place, 0, Look);
    Look.removeObjectForKey(NSStrokeWidthAttributeName);
    Look.removeObjectForKey(NSStrokeColorAttributeName);
  end;
  Look.setObject_forKey(ColorOf(Letters.Color), NSForegroundColorAttributeName);
  ToNS(Letters.Text).drawWithRect_options_attributes(Place, 0, Look);
end;

procedure TMacSlideCanvas.BeginLayer(Opacity: Double);
begin
  NSGraphicsContext.currentContext.saveGraphicsState;
  CGContextSetAlpha(Port, Opacity);
  CGContextBeginTransparencyLayer(Port, nil);
end;

procedure TMacSlideCanvas.EndLayer(X, W, Y1, Y2: Double);
var
  Ramp: NSGradient;
begin
  if Y1 <> Y2 then
  begin
    NSGraphicsContext.currentContext.saveGraphicsState;
    CGContextSetBlendMode(Port, BlendDestinationIn);
    Ramp := NSGradient(NSGradient.alloc.initWithStartingColor_endingColor(NSColor.blackColor,
      NSColor.clearColor));
    Ramp.drawFromPoint_toPoint_options(NSMakePoint(X, Y1), NSMakePoint(X, Y2),
      NSGradientDrawsBeforeStartingLocation or NSGradientDrawsAfterEndingLocation);
    Ramp.release;
    NSGraphicsContext.currentContext.restoreGraphicsState;
  end;
  CGContextEndTransparencyLayer(Port);
  NSGraphicsContext.currentContext.restoreGraphicsState;
end;

procedure FreePicture(Native: Pointer);
begin
  NSObject(Native).release;
end;

{ The VCL makes the context of a bitmap or of the printer the current one only inside of its own
  calls, and has no way to ask for it. It is the first field of that class. }
function TargetOf(Context: TGraphicsContext): NSGraphicsContext;
begin
  Result := nil;
  if Context.ClassName = 'TCocoaBitmapContext' then
    Result := NSGraphicsContext(PPointer(PByte(Context) + Context.ClassParent.InstanceSize)^);
end;

function CreateSystemCanvas(Canvas: TCanvas): TSlideCanvas;
begin
  Result := nil;
  if Pos('TCocoa', Canvas.Context.ClassName) <> 1 then Exit;
  Result := TMacSlideCanvas.Create(TargetOf(Canvas.Context));
end;

initialization
  FreeNativePicture := FreePicture;
{$endif}

end.
