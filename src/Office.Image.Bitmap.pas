{ The points of pictures: cutting, turning, mirroring, other sizes and laying one on another. From
  bitmap.rs, geometry.rs and error.rs of packages/image-engine. }
unit Office.Image.Bitmap;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  TImageError = (ieUnsupportedFormat, ieDamaged, ieOutOfMemory, ieInvalidCommand, ieOutOfRange,
    ieUnknownLayer, ieUnknownResource, ieEncodeFailed, ieCannotFit);

  { The text is English and meant for a log. The app says it in its own words by Code. }
  EImageError = class(Exception)
  public
    Code: TImageError;
    { Which command of a list failed, or -1 }
    Index: Integer;
    constructor Create(ACode: TImageError; const Text: string);
  end;

  { Red, green, blue and alpha for each point, which are not multiplied, from top to bottom.
    Pictures that are copied share their points until Own is called. }
  TBitmapData = record
    Width, Height: Integer;
    Px: TBytes;
    { Before the points are written }
    procedure Own; inline;
    function Row(Y: Integer): PByte; inline;
    function IsOpaque: Boolean;
  end;

  { It may reach outside the picture. }
  TImageRect = record
    X, Y, Width, Height: Int64;
    { The part inside a picture of this size. False when nothing is left. }
    function Clip(W, H: Integer; out Area: TImageRect): Boolean;
  end;

  TFloatPoint = record
    X, Y: Double;
  end;
  TFloatPoints = array of TFloatPoint;

function ImageRect(X, Y, Width, Height: Int64): TImageRect;
function FloatPoint(X, Y: Double): TFloatPoint;
{ Halves go away from zero. }
function RoundAway(Value: Double): Int64;
function ClampByte(Value: Double): Byte; inline;

{ Clear black }
function NewBitmap(Width, Height: Integer): TBitmapData;
function BitmapFrom(Width, Height: Integer; const Px: TBytes): TBitmapData;
function CopyArea(const B: TBitmapData; const Area: TImageRect): TBitmapData;
procedure Paste(var B: TBitmapData; const Part: TBitmapData; X, Y: Integer);
{ Lays Source over the picture. Opacity goes from 0 to 1. }
procedure DrawOver(var B: TBitmapData; const Source: TBitmapData; X, Y: Int64; Opacity: Double);

procedure FlipHorizontal(var B: TBitmapData);
procedure FlipVertical(var B: TBitmapData);
{ Clockwise, 1 to 3 times }
function QuarterTurns(const B: TBitmapData; Turns: Integer): TBitmapData;
{ The size of the box around a turned picture }
procedure TurnedSize(Width, Height: Integer; Degrees: Double; out W, H: Integer);
{ The largest upright part with the same proportions inside a turned picture }
procedure InscribedSize(Width, Height: Integer; Degrees: Double; out W, H: Integer);
{ Clockwise by any angle, with clear corners }
function Turned(const B: TBitmapData; Degrees: Double): TBitmapData;
function Resized(const B: TBitmapData; Width, Height: Integer): TBitmapData;

implementation

uses
  Math;

{$R-}{$Q-}

{ EImageError }

constructor EImageError.Create(ACode: TImageError; const Text: string);
begin
  inherited Create(Text);
  Code := ACode;
  Index := -1;
end;

function ImageRect(X, Y, Width, Height: Int64): TImageRect;
begin
  Result.X := X;
  Result.Y := Y;
  Result.Width := Width;
  Result.Height := Height;
end;

function FloatPoint(X, Y: Double): TFloatPoint;
begin
  Result.X := X;
  Result.Y := Y;
end;

function RoundAway(Value: Double): Int64;
begin
  Result := Trunc(Value);
  if Abs(Value - Result) >= 0.5 then
    Inc(Result, Sign(Value));
end;

function ClampByte(Value: Double): Byte;
begin
  if Value >= 255 then
    Result := 255
  else if Value > 0 then
    Result := Trunc(Value)
  else
    Result := 0;
end;

{ TBitmapData }

procedure TBitmapData.Own;
begin
  { The same length, but no longer shared }
  SetLength(Px, Length(Px));
end;

function TBitmapData.Row(Y: Integer): PByte;
begin
  Result := PByte(Px) + PtrInt(Y) * Width * 4;
end;

function TBitmapData.IsOpaque: Boolean;
var
  I: Integer;
begin
  I := 3;
  while I < Length(Px) do
  begin
    if Px[I] <> 255 then Exit(False);
    Inc(I, 4);
  end;
  Result := True;
end;

{ TImageRect }

function TImageRect.Clip(W, H: Integer; out Area: TImageRect): Boolean;

  procedure Cut(At, Size: Int64; Whole: Integer; out First, Count: Int64);
  begin
    First := EnsureRange(At, 0, Whole);
    if (Size > 0) and (At > High(Int64) - Size) then
      Count := Whole - First
    else
      Count := EnsureRange(At + Size, 0, Whole) - First;
  end;

begin
  Cut(X, Width, W, Area.X, Area.Width);
  Cut(Y, Height, H, Area.Y, Area.Height);
  Result := (Area.Width > 0) and (Area.Height > 0);
end;

{ Making pictures }

function ByteLength(Width, Height: Integer): Integer;
begin
  if (Width < 1) or (Height < 1) then
    raise EImageError.Create(ieOutOfRange, 'a picture needs at least one pixel');
  if Int64(Width) * Height * 4 > MaxInt then
    raise EImageError.Create(ieOutOfMemory, 'not enough memory for a picture of this size');
  Result := Width * Height * 4;
end;

function NewBitmap(Width, Height: Integer): TBitmapData;
begin
  Result.Width := Width;
  Result.Height := Height;
  Result.Px := nil;
  try
    SetLength(Result.Px, ByteLength(Width, Height));
  except
    on E: EOutOfMemory do
      raise EImageError.Create(ieOutOfMemory, 'not enough memory for a picture of this size');
  end;
end;

function BitmapFrom(Width, Height: Integer; const Px: TBytes): TBitmapData;
begin
  if Length(Px) <> ByteLength(Width, Height) then
    raise EImageError.Create(ieOutOfRange,
      'the pixel data does not match width x height x 4');
  Result.Width := Width;
  Result.Height := Height;
  Result.Px := Px;
end;

function CopyArea(const B: TBitmapData; const Area: TImageRect): TBitmapData;
var
  Y: Integer;
begin
  Result := NewBitmap(Area.Width, Area.Height);
  for Y := 0 to Result.Height - 1 do
    Move(B.Row(Area.Y + Y)[Area.X * 4], Result.Row(Y)^, Result.Width * 4);
end;

procedure Paste(var B: TBitmapData; const Part: TBitmapData; X, Y: Integer);
var
  Row: Integer;
begin
  B.Own;
  for Row := 0 to Part.Height - 1 do
    Move(Part.Row(Row)^, B.Row(Y + Row)[X * 4], Part.Width * 4);
end;

procedure DrawOver(var B: TBitmapData; const Source: TBitmapData; X, Y: Int64; Opacity: Double);
var
  Area: TImageRect;
  Whole, SA, DA, Total, Row, I, C: Integer;
  S, D: PByte;
begin
  if not ImageRect(X, Y, Source.Width, Source.Height).Clip(B.Width, B.Height, Area) then Exit;
  B.Own;
  Whole := Trunc(Opacity * 255 + 0.5);
  for Row := 0 to Area.Height - 1 do
  begin
    S := Source.Row(Area.Y - Y + Row) + (Area.X - X) * 4;
    D := B.Row(Area.Y + Row) + Area.X * 4;
    for I := 1 to Area.Width do
    begin
      SA := (S[3] * Whole + 127) div 255;
      if (SA = 255) or (D[3] = 0) and (SA > 0) then
      begin
        PLongWord(D)^ := PLongWord(S)^;
        D[3] := SA;
      end
      else if SA > 0 then
      begin
        DA := D[3] * (255 - SA);
        Total := SA * 255 + DA;
        for C := 0 to 2 do
          D[C] := (S[C] * SA * 255 + D[C] * DA + Total div 2) div Total;
        D[3] := (Total + 127) div 255;
      end;
      Inc(S, 4);
      Inc(D, 4);
    end;
  end;
end;

{ Turning }

procedure Mirror(First, Last: PLongWord);
var
  C: LongWord;
begin
  while First < Last do
  begin
    C := First^;
    First^ := Last^;
    Last^ := C;
    Inc(First);
    Dec(Last);
  end;
end;

procedure FlipHorizontal(var B: TBitmapData);
var
  Y: Integer;
begin
  B.Own;
  for Y := 0 to B.Height - 1 do
    Mirror(PLongWord(B.Row(Y)), PLongWord(B.Row(Y)) + B.Width - 1);
end;

procedure FlipVertical(var B: TBitmapData);
var
  Y, Size: Integer;
  Line: TBytes;
begin
  B.Own;
  Size := B.Width * 4;
  SetLength(Line, Size);
  for Y := 0 to B.Height div 2 - 1 do
  begin
    Move(B.Row(Y)^, Line[0], Size);
    Move(B.Row(B.Height - 1 - Y)^, B.Row(Y)^, Size);
    Move(Line[0], B.Row(B.Height - 1 - Y)^, Size);
  end;
end;

function QuarterTurns(const B: TBitmapData; Turns: Integer): TBitmapData;
var
  X, Y, Step: Integer;
  S, D: PLongWord;
begin
  if Turns = 2 then
  begin
    Result := B;
    Result.Own;
    Mirror(PLongWord(Result.Row(0)), PLongWord(Result.Row(0)) + B.Width * B.Height - 1);
    Exit;
  end;
  Result := NewBitmap(B.Height, B.Width);
  for Y := 0 to B.Width - 1 do
  begin
    D := PLongWord(Result.Row(Y));
    if Turns = 1 then
    begin
      S := PLongWord(B.Row(B.Height - 1)) + Y;
      Step := -B.Width;
    end
    else
    begin
      S := PLongWord(B.Row(0)) + B.Width - 1 - Y;
      Step := B.Width;
    end;
    for X := 1 to B.Height do
    begin
      D^ := S^;
      Inc(D);
      Inc(S, Step);
    end;
  end;
end;

procedure TurnedSize(Width, Height: Integer; Degrees: Double; out W, H: Integer);
var
  S, C: Double;

  { What is taken away keeps a rounding error from adding an empty row. }
  function Size(V: Double): Integer;
  begin
    Result := Max(Ceil(V - 1E-6), 1);
  end;

begin
  S := Abs(Sin(DegToRad(Degrees)));
  C := Abs(Cos(DegToRad(Degrees)));
  W := Size(Width * C + Height * S);
  H := Size(Width * S + Height * C);
end;

procedure InscribedSize(Width, Height: Integer; Degrees: Double; out W, H: Integer);
var
  S, C, K: Double;
begin
  S := Abs(Sin(DegToRad(Degrees)));
  C := Abs(Cos(DegToRad(Degrees)));
  K := Min(Width / (Width * C + Height * S), Height / (Width * S + Height * C));
  W := Max(Floor(Width * K), 1);
  H := Max(Floor(Height * K), 1);
end;

function Turned(const B: TBitmapData; Degrees: Double): TBitmapData;
var
  S, C, MidX, MidY, OutX, OutY, DX, DY, SX, SY, FX, FY, Alpha: Double;
  Sums: array[0..3] of Double;
  W, H, X, Y, X0, Y0: Integer;
  P: PByte;

  procedure Add(AtX, AtY: Integer; Weight: Double);
  var
    From: PByte;
  begin
    { Outside counts as clear, which softens the edge. }
    if (AtX < 0) or (AtY < 0) or (AtX >= B.Width) or (AtY >= B.Height) then Exit;
    From := B.Row(AtY) + AtX * 4;
    Alpha := From[3] * Weight;
    Sums[0] := Sums[0] + From[0] * Alpha;
    Sums[1] := Sums[1] + From[1] * Alpha;
    Sums[2] := Sums[2] + From[2] * Alpha;
    Sums[3] := Sums[3] + Alpha;
  end;

begin
  TurnedSize(B.Width, B.Height, Degrees, W, H);
  Result := NewBitmap(W, H);
  S := Sin(DegToRad(Degrees));
  C := Cos(DegToRad(Degrees));
  MidX := B.Width / 2;
  MidY := B.Height / 2;
  OutX := W / 2;
  OutY := H / 2;
  for Y := 0 to H - 1 do
  begin
    P := Result.Row(Y);
    DY := Y + 0.5 - OutY;
    for X := 0 to W - 1 do
    begin
      DX := X + 0.5 - OutX;
      SX := C * DX + S * DY + MidX - 0.5;
      SY := -S * DX + C * DY + MidY - 0.5;
      X0 := Floor(SX);
      Y0 := Floor(SY);
      if (X0 >= -1) and (Y0 >= -1) and (X0 < B.Width) and (Y0 < B.Height) then
      begin
        FX := SX - X0;
        FY := SY - Y0;
        FillChar(Sums, SizeOf(Sums), 0);
        Add(X0, Y0, (1 - FX) * (1 - FY));
        Add(X0 + 1, Y0, FX * (1 - FY));
        Add(X0, Y0 + 1, (1 - FX) * FY);
        Add(X0 + 1, Y0 + 1, FX * FY);
        if Sums[3] > 0 then
        begin
          P[0] := ClampByte(Sums[0] / Sums[3] + 0.5);
          P[1] := ClampByte(Sums[1] / Sums[3] + 0.5);
          P[2] := ClampByte(Sums[2] / Sums[3] + 0.5);
          P[3] := ClampByte(Sums[3] + 0.5);
        end;
      end;
      Inc(P, 4);
    end;
  end;
end;

{ Other sizes }

type
  TShares = record
    First: Integer;
    Parts: array of Single;
  end;
  TAllShares = array of TShares;

{ For each point of the result: the first point that it is made of, and how much each one from there
  on counts. Lanczos with three waves, which are wider for smaller pictures so that every point
  counts. }
function LanczosShares(From, Into: Integer): TAllShares;
var
  Ratio, Stretch, Reach, Center, T, Total: Double;
  List: array of Double;
  I, J, Last: Integer;

  function Wave(T: Double): Double;
  begin
    if T = 0 then
      Result := 1
    else
      Result := Sin(Pi * T) / (Pi * T);
  end;

begin
  Ratio := From / Into;
  Stretch := Max(Ratio, 1);
  Reach := 3 * Stretch;
  SetLength(Result, Into);
  for I := 0 to Into - 1 do
  begin
    Center := (I + 0.5) * Ratio;
    Result[I].First := Max(Floor(Center - Reach), 0);
    Last := Min(Ceil(Center + Reach), From);
    SetLength(List, Last - Result[I].First);
    Total := 0;
    for J := 0 to High(List) do
    begin
      T := (Result[I].First + J + 0.5 - Center) / Stretch;
      if Abs(T) < 3 then
        List[J] := Wave(T) * Wave(T / 3)
      else
        List[J] := 0;
      Total := Total + List[J];
    end;
    SetLength(Result[I].Parts, Length(List));
    for J := 0 to High(List) do
      Result[I].Parts[J] := List[J] / Total;
  end;
end;

function Resized(const B: TBitmapData; Width, Height: Integer): TBitmapData;
type
  TLine = array of Single;
var
  Columns, Rows: TAllShares;
  { The rows of the picture that are in use, each in the place of its number }
  Ring: array of TLine;
  Line: TLine;
  X, Y, I, C, Size, Ready: Integer;
  Alpha, W: Single;
  S: PByte;
  D, From: PSingle;
  P: PByte;
  Sums: array[0..3] of Single;
begin
  if (Width = B.Width) and (Height = B.Height) then Exit(B);
  Result := NewBitmap(Width, Height);
  Columns := LanczosShares(B.Width, Width);
  Rows := LanczosShares(B.Height, Height);
  Size := 0;
  for Y := 0 to Height - 1 do
    Size := Max(Size, Length(Rows[Y].Parts));
  SetLength(Ring, Size);
  for I := 0 to Size - 1 do
    SetLength(Ring[I], Width * 4);
  SetLength(Line, Width * 4);
  Ready := 0;
  for Y := 0 to Height - 1 do
  begin
    Ready := Max(Ready, Rows[Y].First);
    while Ready < Rows[Y].First + Length(Rows[Y].Parts) do
    begin
      D := @Ring[Ready mod Size][0];
      for X := 0 to Width - 1 do
      begin
        S := B.Row(Ready) + Columns[X].First * 4;
        Sums[0] := 0;
        Sums[1] := 0;
        Sums[2] := 0;
        Sums[3] := 0;
        for I := 0 to High(Columns[X].Parts) do
        begin
          Alpha := S[3] * Columns[X].Parts[I];
          Sums[0] := Sums[0] + S[0] * Alpha;
          Sums[1] := Sums[1] + S[1] * Alpha;
          Sums[2] := Sums[2] + S[2] * Alpha;
          Sums[3] := Sums[3] + Alpha;
          Inc(S, 4);
        end;
        Move(Sums, D^, SizeOf(Sums));
        Inc(D, 4);
      end;
      Inc(Ready);
    end;
    FillChar(Line[0], Length(Line) * SizeOf(Single), 0);
    for I := 0 to High(Rows[Y].Parts) do
    begin
      W := Rows[Y].Parts[I];
      From := @Ring[(Rows[Y].First + I) mod Size][0];
      D := @Line[0];
      for X := 1 to Width * 4 do
      begin
        D^ := D^ + From^ * W;
        Inc(D);
        Inc(From);
      end;
    end;
    P := Result.Row(Y);
    D := @Line[0];
    for X := 1 to Width do
    begin
      if D[3] > 0 then
      begin
        for C := 0 to 2 do
          P[C] := ClampByte(D[C] / D[3] + 0.5);
        P[3] := ClampByte(D[3] + 0.5);
      end;
      Inc(P, 4);
      Inc(D, 4);
    end;
  end;
end;

end.
