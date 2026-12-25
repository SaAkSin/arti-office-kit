{ A picture as layers, and the steps that change it. From document.rs and command.rs of
  packages/image-engine. A step is an object of JSON with the name of the step in the field op, so
  that a click, a script and later the AI all say the same. }
unit Office.Image.Document;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Json, Office.Image.Bitmap;

type
  TImageLayer = record
    Id: Integer;
    Name: string;
    IsVisible: Boolean;
    { From 0 to 1 }
    Opacity: Double;
    X, Y: Int64;
    Bitmap: TBitmapData;
    { What the app drew into the points, a text or an arrow, so that it can be changed again }
    HasMeta: Boolean;
    Meta: string;
  end;

  TImageDocument = record
    Width, Height: Integer;
    { From the bottom. The first one is the photo, and there is always one. }
    Layers: array of TImageLayer;
    NextId: Integer;
    { Layers of its own, with points that are still shared }
    function Clone: TImageDocument;
    { Raises EImageError when there is no such layer }
    function Position(Id: Integer): Integer;
    { Everything visible in one picture }
    function Composite: TBitmapData;
  end;

  TImageResource = record
    Id: Integer;
    Bitmap: TBitmapData;
  end;
  TImageResources = array of TImageResource;

  { Scale is below 1 when the steps run on a smaller copy. The lengths in them stay those of the
    whole picture. }
  TImageContext = record
    Resources: TImageResources;
    Scale: Double;
    function At(Value: Int64): Int64;
    function Size(Value: Int64): Integer;
    function Scaled(const R: TImageRect): TImageRect;
    function Resource(Id: Integer): TBitmapData;
  end;

const
  { The longest side that a JPEG file can have }
  MaxSide = 65535;

function NewDocument(const Bitmap: TBitmapData): TImageDocument;
{ Raises EImageError. The document may be half changed then. }
procedure ApplyCommand(var Doc: TImageDocument; Command: TJson; const Context: TImageContext);
{ The resource that a step needs, or -1 }
function ResourceOf(Command: TJson): Integer;
procedure ResizeDocument(var Doc: TImageDocument; Width, Height: Integer);

implementation

uses
  Math, StrUtils, Office.Numbers, Office.Image.Filters, Office.Image.Erase;

{$R-}{$Q-}

function NewDocument(const Bitmap: TBitmapData): TImageDocument;
begin
  Result.Width := Bitmap.Width;
  Result.Height := Bitmap.Height;
  Result.Layers := nil;
  SetLength(Result.Layers, 1);
  Result.Layers[0].Id := 1;
  Result.Layers[0].IsVisible := True;
  Result.Layers[0].Opacity := 1;
  Result.Layers[0].Bitmap := Bitmap;
  Result.NextId := 2;
end;

function TImageDocument.Clone: TImageDocument;
begin
  Result := Self;
  Result.Layers := Copy(Layers);
end;

function TImageDocument.Position(Id: Integer): Integer;
var
  I: Integer;
  Known: string;
begin
  Known := '';
  for I := 0 to High(Layers) do
  begin
    if Layers[I].Id = Id then Exit(I);
    Known := Known + IfThen(I > 0, ', ') + IntToStr(Layers[I].Id);
  end;
  raise EImageError.Create(ieUnknownLayer, Format('no layer %d; the layers are %s', [Id, Known]));
end;

function TImageDocument.Composite: TBitmapData;
var
  I, Shown, Only: Integer;
begin
  Shown := 0;
  Only := 0;
  for I := 0 to High(Layers) do
    if Layers[I].IsVisible and (Layers[I].Opacity > 0) then
    begin
      Inc(Shown);
      Only := I;
    end;
  if (Shown = 1) and (Layers[Only].Opacity >= 1) and (Layers[Only].X = 0) and
    (Layers[Only].Y = 0) and (Layers[Only].Bitmap.Width = Width) and
    (Layers[Only].Bitmap.Height = Height) then
    Exit(Layers[Only].Bitmap);
  Result := NewBitmap(Width, Height);
  for I := 0 to High(Layers) do
    if Layers[I].IsVisible and (Layers[I].Opacity > 0) then
      DrawOver(Result, Layers[I].Bitmap, Layers[I].X, Layers[I].Y, Layers[I].Opacity);
end;

{ TImageContext }

function TImageContext.At(Value: Int64): Int64;
begin
  if Scale = 1 then
    Result := Value
  else
    Result := RoundAway(Value * Scale);
end;

function TImageContext.Size(Value: Int64): Integer;
begin
  Result := Max(At(Value), 1);
end;

function TImageContext.Scaled(const R: TImageRect): TImageRect;
begin
  Result := R;
  if Scale = 1 then Exit;
  Result.X := At(R.X);
  Result.Y := At(R.Y);
  Result.Width := Max(At(R.X + R.Width) - Result.X, 1);
  Result.Height := Max(At(R.Y + R.Height) - Result.Y, 1);
end;

function TImageContext.Resource(Id: Integer): TBitmapData;
var
  I: Integer;
begin
  for I := 0 to High(Resources) do
    if Resources[I].Id = Id then
    begin
      Result := Resources[I].Bitmap;
      if Scale <> 1 then
        Result := Resized(Result, Size(Result.Width), Size(Result.Height));
      Exit;
    end;
  raise EImageError.Create(ieUnknownResource,
    Format('no picture was handed over as resource %d', [Id]));
end;

{ Reading the steps }

const
  { The fields of each step. Those with a question mark may be missing. }
  Operations: array[0..25] of string = (
    'crop x y width height', 'rotate degrees', 'straighten degrees', 'flip axis',
    'resize width height', 'brightnessContrast brightness? contrast? layer? region?',
    'hueSaturation hue? saturation? lightness? layer? region?',
    'temperature amount layer? region?', 'gamma value layer? region?', 'autoLevels layer? region?',
    'grayscale layer? region?', 'sepia layer? region?', 'invert layer? region?',
    'sharpen amount layer? region?', 'blur radius layer? region?',
    'mosaic blockSize layer? region? path?', 'erase path? region? layer?',
    'removeBackground tolerance? layer?', 'addLayer resource x? y? name? opacity? meta?',
    'updateLayer layer x? y? name? visible? opacity? resource? meta?', 'stamp resource x y layer?',
    'stroke points width color opacity? layer?', 'deleteLayer layer', 'moveLayer layer to',
    'flatten', '');

procedure Refuse(const Text: string);
begin
  raise EImageError.Create(ieInvalidCommand, Text);
end;

{ The name of the step, after a look at its fields }
function OperationOf(Command: TJson): string;
var
  I, J: Integer;
  Name, Field, Line: string;
  Fields: TStringArray;
  IsKnown: Boolean;
begin
  if not IsRecord(Command) or not IsText(Command.Find('op')) then
    Refuse('a step needs the field op');
  Name := Command.Find('op').AsString;
  Line := '';
  for I := 0 to High(Operations) do
    if (Operations[I] = Name) or StartsStr(Name + ' ', Operations[I]) then
      Line := Operations[I];
  if (Name = '') or (Line = '') then
    Refuse('unknown step ' + Name);
  Fields := Line.Split([' ']);
  for J := 1 to High(Fields) do
    if not EndsStr('?', Fields[J]) and (Command.Find(Fields[J]) = nil) then
      Refuse('missing field ' + Fields[J]);
  for I := 0 to Command.Count - 1 do
  begin
    Field := Command.Keys[I];
    IsKnown := Field = 'op';
    for J := 1 to High(Fields) do
      IsKnown := IsKnown or (Fields[J] = Field) or (Fields[J] = Field + '?');
    if not IsKnown then
      Refuse('unknown field ' + Field);
  end;
  Result := Name;
end;

function Given(Value: TJson; const Key: string): TJson;
begin
  Result := Value.Find(Key);
  if (Result <> nil) and (Result.Kind = jkNull) then
    Result := nil;
end;

function NumberOf(Value: TJson; const Key: string; Default: Double = 0): Double;
var
  V: TJson;
begin
  V := Given(Value, Key);
  if V = nil then Exit(Default);
  if V.Kind <> jkNumber then
    Refuse(Key + ' has to be a number');
  Result := V.AsNumber;
end;

function WholeOf(Value: TJson; const Key: string; Default: Int64 = 0): Int64;
var
  N: Double;
begin
  N := NumberOf(Value, Key, Default);
  if (Frac(N) <> 0) or (Abs(N) > 1E15) then
    Refuse(Key + ' has to be a whole number');
  Result := Trunc(N);
end;

function ResourceOf(Command: TJson): Integer;
begin
  Result := -1;
  if IsRecord(Command) and (Command.Find('resource') <> nil) then
    Result := WholeOf(Command, 'resource', -1);
end;

function InRange(const Name: string; Value, Low, High: Double): Double;
begin
  if (Value >= Low) and (Value <= High) then Exit(Value);
  raise EImageError.Create(ieOutOfRange, Format('%s is %s; it goes from %s to %s', [Name,
    DoubleToJsonText(Value), DoubleToJsonText(Low), DoubleToJsonText(High)]));
end;

function RangeOf(Command: TJson; const Key: string; Low, High: Double; Default: Double = 0): Double;
begin
  Result := InRange(Key, NumberOf(Command, Key, Default), Low, High);
end;

function SideOf(Command: TJson; const Key: string): Integer;
begin
  Result := Trunc(InRange(Key, WholeOf(Command, Key), 1, MaxSide));
end;

function RectOf(Value: TJson): TImageRect;
begin
  if not IsRecord(Value) or (Value.Count <> 4) or (Value.Find('x') = nil) or
    (Value.Find('y') = nil) or (Value.Find('width') = nil) or (Value.Find('height') = nil) then
    Refuse('a region has x, y, width and height');
  Result := ImageRect(WholeOf(Value, 'x'), WholeOf(Value, 'y'), WholeOf(Value, 'width'),
    WholeOf(Value, 'height'));
end;

{ The points of a line, from the corner of the layer }
function PointsOf(List: TJson; const Context: TImageContext;
  const Layer: TImageLayer): TFloatPoints;
var
  I: Integer;
  P: TJson;
begin
  if not IsList(List) or (List.Count = 0) then
    Refuse('a stroke needs at least one point');
  SetLength(Result, List.Count);
  for I := 0 to List.Count - 1 do
  begin
    P := List[I];
    if not IsList(P) or (P.Count <> 2) or not IsNumber(P[0]) or not IsNumber(P[1]) then
      Refuse('a point has two numbers');
    Result[I].X := P[0].AsNumber * Context.Scale - Layer.X;
    Result[I].Y := P[1].AsNumber * Context.Scale - Layer.Y;
  end;
end;

{ Changing the picture }

function TargetOf(const Doc: TImageDocument; Command: TJson): Integer;
begin
  Result := 0;
  if Given(Command, 'layer') <> nil then
    Result := Doc.Position(WholeOf(Command, 'layer'));
end;

{ The part of the layer that a region of the picture covers }
function InsideOf(Region: TImageRect; const Layer: TImageLayer): TImageRect;
begin
  Region.X := Region.X - Layer.X;
  Region.Y := Region.Y - Layer.Y;
  if not Region.Clip(Layer.Bitmap.Width, Layer.Bitmap.Height, Result) then
    raise EImageError.Create(ieOutOfRange, 'the region lies outside the layer or is empty');
end;

procedure MaskOf(Path: TJson; const Context: TImageContext; const Layer: TImageLayer;
  out Width: Double; out Area: TImageRect; out Cover: TCoverage);
begin
  if not IsRecord(Path) or (Path.Find('points') = nil) or (Path.Find('width') = nil) then
    Refuse('a path has points and a width');
  Width := RangeOf(Path, 'width', 0.1, MaxSide) * Context.Scale;
  if not StrokeMask(PointsOf(Path.Find('points'), Context, Layer), Width, Layer.Bitmap.Width,
    Layer.Bitmap.Height, Area, Cover) then
    raise EImageError.Create(ieOutOfRange, 'the path lies outside the layer');
end;

{ The blocks lie on one grid for the whole picture, so that a second stroke beside the first one
  fits to it. }
procedure MosaicAlong(var Layer: TImageLayer; Path: TJson; const Context: TImageContext;
  Block: Integer);
var
  Area, Whole: TImageRect;
  Cover: TCoverage;
  Width: Double;
  Blocks: TBitmapData;
  I, X, Y, C: Integer;
  P, N: PByte;

  function Up(Value, Most: Int64): Int64;
  begin
    Result := Min((Value + Block - 1) div Block * Block, Most);
  end;

begin
  MaskOf(Path, Context, Layer, Width, Area, Cover);
  Whole.X := Area.X div Block * Block;
  Whole.Y := Area.Y div Block * Block;
  Whole.Width := Up(Area.X + Area.Width, Layer.Bitmap.Width) - Whole.X;
  Whole.Height := Up(Area.Y + Area.Height, Layer.Bitmap.Height) - Whole.Y;
  Blocks := CopyArea(Layer.Bitmap, Whole);
  Mosaic(Blocks, Block);
  Layer.Bitmap.Own;
  for I := 0 to High(Cover) do
    if Cover[I] > 0 then
    begin
      X := Area.X + I mod Area.Width;
      Y := Area.Y + I div Area.Width;
      P := Layer.Bitmap.Row(Y) + X * 4;
      N := Blocks.Row(Y - Whole.Y) + (X - Whole.X) * 4;
      for C := 0 to 3 do
        P[C] := ClampByte(P[C] * (1 - Cover[I]) + N[C] * Cover[I] + 0.5);
    end;
end;

procedure RunFilter(var B: TBitmapData; const Op: string; Command: TJson;
  const Context: TImageContext);
begin
  if Op = 'brightnessContrast' then
    BrightnessContrast(B, RangeOf(Command, 'brightness', -100, 100),
      RangeOf(Command, 'contrast', -100, 100))
  else if Op = 'hueSaturation' then
    HueSaturation(B, RangeOf(Command, 'hue', -180, 180), RangeOf(Command, 'saturation', -100, 100),
      RangeOf(Command, 'lightness', -100, 100))
  else if Op = 'temperature' then
    Temperature(B, RangeOf(Command, 'amount', -100, 100))
  else if Op = 'gamma' then
    Gamma(B, RangeOf(Command, 'value', 0.1, 10))
  else if Op = 'autoLevels' then
    AutoLevels(B)
  else if Op = 'grayscale' then
    Grayscale(B)
  else if Op = 'sepia' then
    Sepia(B)
  else if Op = 'invert' then
    Invert(B)
  else if Op = 'sharpen' then
    Sharpen(B, RangeOf(Command, 'amount', 0, 10))
  else if Op = 'blur' then
    Blur(B, RangeOf(Command, 'radius', 0, 500) * Context.Scale)
  else
    Mosaic(B, Context.Size(SideOf(Command, 'blockSize')));
end;

procedure FilterLayer(var Layer: TImageLayer; const Op: string; Command: TJson;
  const Context: TImageContext);
var
  Area: TImageRect;
  Part: TBitmapData;
begin
  if (Op = 'mosaic') and (Given(Command, 'path') <> nil) then
    MosaicAlong(Layer, Given(Command, 'path'), Context,
      Context.Size(SideOf(Command, 'blockSize')))
  else if Given(Command, 'region') = nil then
    RunFilter(Layer.Bitmap, Op, Command, Context)
  else
  begin
    Area := InsideOf(Context.Scaled(RectOf(Given(Command, 'region'))), Layer);
    Part := CopyArea(Layer.Bitmap, Area);
    RunFilter(Part, Op, Command, Context);
    Paste(Layer.Bitmap, Part, Area.X, Area.Y);
  end;
end;

procedure EraseFrom(var Layer: TImageLayer; Command: TJson; const Context: TImageContext);
var
  Area: TImageRect;
  Cover: TCoverage;
  Width: Double;
  I: Integer;
begin
  if Given(Command, 'path') <> nil then
    MaskOf(Given(Command, 'path'), Context, Layer, Width, Area, Cover)
  else if Given(Command, 'region') <> nil then
  begin
    Area := InsideOf(Context.Scaled(RectOf(Given(Command, 'region'))), Layer);
    SetLength(Cover, Area.Width * Area.Height);
    for I := 0 to High(Cover) do
      Cover[I] := 1;
    Width := Min(Area.Width, Area.Height);
  end
  else
    Refuse('erase needs a path or a region');
  EraseThing(Layer.Bitmap, Area, Cover, Width);
end;

procedure DropMeta(var Layer: TImageLayer);
begin
  Layer.HasMeta := False;
  Layer.Meta := '';
end;

procedure CropTo(var Doc: TImageDocument; const Rect: TImageRect);
var
  Area, Part: TImageRect;
  I: Integer;
begin
  if not Rect.Clip(Doc.Width, Doc.Height, Area) then
    raise EImageError.Create(ieOutOfRange,
      Format('the crop is empty or lies outside the picture, which is %d x %d',
      [Doc.Width, Doc.Height]));
  for I := 0 to High(Doc.Layers) do
    with Doc.Layers[I] do
    begin
      X := X - Area.X;
      Y := Y - Area.Y;
      { The photo loses what is cut off. A text or a drawing stays whole, to be moved back in. }
      if (I = 0) and ImageRect(-X, -Y, Area.Width, Area.Height).Clip(Bitmap.Width, Bitmap.Height,
        Part) then
      begin
        Bitmap := CopyArea(Bitmap, Part);
        X := X + Part.X;
        Y := Y + Part.Y;
      end;
    end;
  Doc.Width := Area.Width;
  Doc.Height := Area.Height;
end;

procedure RotateBy(var Doc: TImageDocument; Degrees: Double);
var
  I, Turns, W, H, OutW, OutH: Integer;
  S, C, DX, DY: Double;
  LW, LH, OldX: Int64;
begin
  Degrees := Degrees - Floor(Degrees / 360) * 360;
  if Degrees = 0 then Exit;
  W := Doc.Width;
  H := Doc.Height;
  if Frac(Degrees / 90) = 0 then
  begin
    Turns := Trunc(Degrees / 90);
    for I := 0 to High(Doc.Layers) do
      with Doc.Layers[I] do
      begin
        LW := Bitmap.Width;
        LH := Bitmap.Height;
        Bitmap := QuarterTurns(Bitmap, Turns);
        OldX := X;
        case Turns of
          1:
            begin
              X := H - Y - LH;
              Y := OldX;
            end;
          2:
            begin
              X := W - X - LW;
              Y := H - Y - LH;
            end;
        else
          X := Y;
          Y := W - OldX - LW;
        end;
        HasMeta := False;
        Meta := '';
      end;
    if Turns <> 2 then
    begin
      Doc.Width := H;
      Doc.Height := W;
    end;
    Exit;
  end;
  TurnedSize(W, H, Degrees, OutW, OutH);
  S := Sin(DegToRad(Degrees));
  C := Cos(DegToRad(Degrees));
  for I := 0 to High(Doc.Layers) do
    with Doc.Layers[I] do
    begin
      DX := X + Bitmap.Width / 2 - W / 2;
      DY := Y + Bitmap.Height / 2 - H / 2;
      Bitmap := Turned(Bitmap, Degrees);
      X := RoundAway(OutW / 2 + C * DX - S * DY - Bitmap.Width / 2);
      Y := RoundAway(OutH / 2 + S * DX + C * DY - Bitmap.Height / 2);
      HasMeta := False;
      Meta := '';
    end;
  Doc.Width := OutW;
  Doc.Height := OutH;
end;

procedure Straighten(var Doc: TImageDocument; Degrees: Double);
var
  W, H: Integer;
begin
  if Degrees = 0 then Exit;
  InscribedSize(Doc.Width, Doc.Height, Degrees, W, H);
  RotateBy(Doc, Degrees);
  { One point less on each side, because the turned edge is half clear }
  W := Max(W - 2, 1);
  H := Max(H - 2, 1);
  CropTo(Doc, ImageRect((Doc.Width - W) div 2, (Doc.Height - H) div 2, W, H));
end;

procedure Flip(var Doc: TImageDocument; const Axis: string);
var
  I: Integer;
begin
  if (Axis <> 'horizontal') and (Axis <> 'vertical') then
    Refuse('axis is horizontal or vertical');
  for I := 0 to High(Doc.Layers) do
  begin
    with Doc.Layers[I] do
      if Axis = 'horizontal' then
      begin
        FlipHorizontal(Bitmap);
        X := Doc.Width - X - Bitmap.Width;
      end
      else
      begin
        FlipVertical(Bitmap);
        Y := Doc.Height - Y - Bitmap.Height;
      end;
    DropMeta(Doc.Layers[I]);
  end;
end;

procedure ResizeDocument(var Doc: TImageDocument; Width, Height: Integer);
var
  SX, SY: Double;
  I: Integer;
begin
  if (Width = Doc.Width) and (Height = Doc.Height) then Exit;
  SX := Width / Doc.Width;
  SY := Height / Doc.Height;
  for I := 0 to High(Doc.Layers) do
  begin
    with Doc.Layers[I] do
    begin
      Bitmap := Resized(Bitmap, Max(RoundAway(Bitmap.Width * SX), 1),
        Max(RoundAway(Bitmap.Height * SY), 1));
      X := RoundAway(X * SX);
      Y := RoundAway(Y * SY);
    end;
    DropMeta(Doc.Layers[I]);
  end;
  Doc.Width := Width;
  Doc.Height := Height;
end;

procedure AddLayer(var Doc: TImageDocument; Command: TJson; const Context: TImageContext);
var
  Layer: TImageLayer;
begin
  Layer.Id := Doc.NextId;
  Layer.Opacity := RangeOf(Command, 'opacity', 0, 1, 1);
  Layer.Bitmap := Context.Resource(WholeOf(Command, 'resource'));
  Layer.Name := TextOf(Command.Find('name'));
  Layer.IsVisible := True;
  Layer.X := Context.At(WholeOf(Command, 'x'));
  Layer.Y := Context.At(WholeOf(Command, 'y'));
  Layer.HasMeta := IsText(Command.Find('meta'));
  Layer.Meta := TextOf(Command.Find('meta'));
  SetLength(Doc.Layers, Length(Doc.Layers) + 1);
  Doc.Layers[High(Doc.Layers)] := Layer;
  Inc(Doc.NextId);
end;

procedure UpdateLayer(var Doc: TImageDocument; Command: TJson; const Context: TImageContext);
var
  At: Integer;
begin
  At := Doc.Position(WholeOf(Command, 'layer'));
  with Doc.Layers[At] do
  begin
    Opacity := RangeOf(Command, 'opacity', 0, 1, Opacity);
    if Given(Command, 'resource') <> nil then
    begin
      Bitmap := Context.Resource(WholeOf(Command, 'resource'));
      HasMeta := False;
      Meta := '';
    end;
    if Given(Command, 'x') <> nil then
      X := Context.At(WholeOf(Command, 'x'));
    if Given(Command, 'y') <> nil then
      Y := Context.At(WholeOf(Command, 'y'));
    if Given(Command, 'visible') <> nil then
      IsVisible := Given(Command, 'visible').AsBoolean;
    Name := TextOf(Command.Find('name'), Name);
    if IsText(Command.Find('meta')) then
    begin
      HasMeta := True;
      Meta := Command.Find('meta').AsString;
    end;
  end;
end;

procedure DrawStroke(var Layer: TImageLayer; Command: TJson; const Context: TImageContext);
var
  Color: string;
  Value, Code: Integer;
  Opacity, Width: Double;
begin
  Color := TextOf(Command.Find('color'));
  Value := 0;
  Code := 1;
  if (Length(Color) = 7) and (Color[1] = '#') and (Color[2] in ['0'..'9', 'a'..'f', 'A'..'F']) then
    Val('$' + Copy(Color, 2, 6), Value, Code);
  if Code <> 0 then
    Refuse('color is ' + Color + '; it is written like #ff0000');
  Width := RangeOf(Command, 'width', 0.1, MaxSide) * Context.Scale;
  Opacity := RangeOf(Command, 'opacity', 0, 1, 1);
  PaintStroke(Layer.Bitmap, PointsOf(Command.Find('points'), Context, Layer), Width,
    Value shr 16, Value shr 8 and $FF, Value and $FF, Opacity);
end;

procedure ApplyCommand(var Doc: TImageDocument; Command: TJson; const Context: TImageContext);
var
  Op: string;
  At, I, Target: Integer;
  Layer: TImageLayer;
  Bitmap: TBitmapData;
begin
  Op := OperationOf(Command);
  if Op = 'crop' then
    CropTo(Doc, Context.Scaled(ImageRect(WholeOf(Command, 'x'), WholeOf(Command, 'y'),
      WholeOf(Command, 'width'), WholeOf(Command, 'height'))))
  else if Op = 'rotate' then
    RotateBy(Doc, RangeOf(Command, 'degrees', -360, 360))
  else if Op = 'straighten' then
    Straighten(Doc, RangeOf(Command, 'degrees', -45, 45))
  else if Op = 'flip' then
    Flip(Doc, TextOf(Command.Find('axis')))
  else if Op = 'resize' then
    ResizeDocument(Doc, Context.Size(SideOf(Command, 'width')),
      Context.Size(SideOf(Command, 'height')))
  else if Op = 'erase' then
    EraseFrom(Doc.Layers[TargetOf(Doc, Command)], Command, Context)
  else if Op = 'removeBackground' then
  begin
    At := TargetOf(Doc, Command);
    RemoveBackground(Doc.Layers[At].Bitmap, RangeOf(Command, 'tolerance', 0, 100, 30));
  end
  else if Op = 'addLayer' then
    AddLayer(Doc, Command, Context)
  else if Op = 'updateLayer' then
    UpdateLayer(Doc, Command, Context)
  else if Op = 'stamp' then
  begin
    At := TargetOf(Doc, Command);
    Bitmap := Context.Resource(WholeOf(Command, 'resource'));
    DrawOver(Doc.Layers[At].Bitmap, Bitmap, Context.At(WholeOf(Command, 'x')) - Doc.Layers[At].X,
      Context.At(WholeOf(Command, 'y')) - Doc.Layers[At].Y, 1);
  end
  else if Op = 'stroke' then
    DrawStroke(Doc.Layers[TargetOf(Doc, Command)], Command, Context)
  else if (Op = 'deleteLayer') or (Op = 'moveLayer') then
  begin
    At := Doc.Position(WholeOf(Command, 'layer'));
    Layer := Doc.Layers[At];
    if Op = 'moveLayer' then
    begin
      Target := EnsureRange(WholeOf(Command, 'to'), -1, MaxInt);
      if (Target < 0) or (Target > High(Doc.Layers)) then
        raise EImageError.Create(ieOutOfRange, Format('to is %d; it goes from 0 to %d', [Target,
          High(Doc.Layers)]));
    end
    else if Length(Doc.Layers) = 1 then
      Refuse('the only layer cannot be deleted; hide it instead');
    for I := At to High(Doc.Layers) - 1 do
      Doc.Layers[I] := Doc.Layers[I + 1];
    if Op = 'deleteLayer' then
      SetLength(Doc.Layers, High(Doc.Layers))
    else
    begin
      for I := High(Doc.Layers) downto Target + 1 do
        Doc.Layers[I] := Doc.Layers[I - 1];
      Doc.Layers[Target] := Layer;
    end;
  end
  else if Op = 'flatten' then
  begin
    Bitmap := Doc.Composite;
    SetLength(Doc.Layers, 1);
    with Doc.Layers[0] do
    begin
      X := 0;
      Y := 0;
      Opacity := 1;
      IsVisible := True;
    end;
    Doc.Layers[0].Bitmap := Bitmap;
    DropMeta(Doc.Layers[0]);
  end
  else
    FilterLayer(Doc.Layers[TargetOf(Doc, Command)], Op, Command, Context);
end;

end.
