{ Colors, sharpness, mosaics, the ground behind things, and the lines of brushes. From filters.rs,
  cutout.rs and stroke.rs of packages/image-engine. Some of it follows ImageFilters.js (MIT, see
  NOTICE). All of them change the picture itself. }
unit Office.Image.Filters;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Image.Bitmap;

type
  TCoverage = array of Single;

{ Both go from -100 to 100. }
procedure BrightnessContrast(var B: TBitmapData; Brightness, Contrast: Double);
{ Hue from -180 to 180, the others from -100 to 100 }
procedure HueSaturation(var B: TBitmapData; Hue, Saturation, Lightness: Double);
{ From -100, colder, to 100, warmer }
procedure Temperature(var B: TBitmapData; Amount: Double);
{ Above 1 the middle gets brighter, below 1 darker. }
procedure Gamma(var B: TBitmapData; Value: Double);
{ Spreads the tones from black to white }
procedure AutoLevels(var B: TBitmapData);
procedure Grayscale(var B: TBitmapData);
procedure Sepia(var B: TBitmapData);
procedure Invert(var B: TBitmapData);
{ From 0 to 10 }
procedure Sharpen(var B: TBitmapData; Amount: Double);
{ Radius is the standard deviation. }
procedure Blur(var B: TBitmapData; Radius: Double);
procedure Mosaic(var B: TBitmapData; Block: Integer);
{ Makes the ground clear that reaches the edges. Tolerance goes from 0 to 100. The result is how
  many points it was. }
function RemoveBackground(var B: TBitmapData; Tolerance: Double): Integer;

{ A line in one color with round ends. It does not get denser where it crosses itself. }
procedure PaintStroke(var B: TBitmapData; const Points: TFloatPoints; Width: Double;
  Red, Green, Blue: Byte; Opacity: Double);
{ The part of a picture of the size W and H that the line passes over, and how much of each point.
  False when it passes by. }
function StrokeMask(const Points: TFloatPoints; Width: Double; W, H: Integer; out Area: TImageRect;
  out Cover: TCoverage): Boolean;

implementation

uses
  Math;

{$R-}{$Q-}

type
  TToneTable = array[0..255] of Byte;

procedure MapTones(var B: TBitmapData; const Red, Green, Blue: TToneTable);
var
  P, Stop: PByte;
begin
  B.Own;
  P := B.Row(0);
  Stop := P + Length(B.Px);
  while P < Stop do
  begin
    P[0] := Red[P[0]];
    P[1] := Green[P[1]];
    P[2] := Blue[P[2]];
    Inc(P, 4);
  end;
end;

procedure BrightnessContrast(var B: TBitmapData; Brightness, Contrast: Double);
var
  T: TToneTable;
  I: Integer;
begin
  for I := 0 to 255 do
    T[I] := ClampByte((I * ((Brightness + 100) / 100) - 127.5) * ((Contrast + 100) / 100) + 127.5 +
      0.5);
  MapTones(B, T, T, T);
end;

procedure Gamma(var B: TBitmapData; Value: Double);
var
  T: TToneTable;
  I: Integer;
begin
  T[0] := 0;
  for I := 1 to 255 do
    T[I] := ClampByte(Power(I / 255, 1 / Value) * 255 + 0.5);
  MapTones(B, T, T, T);
end;

procedure Temperature(var B: TBitmapData; Amount: Double);
var
  Red, Green, Blue: TToneTable;
  Shift: Double;
  I: Integer;
begin
  Shift := Amount / 100 * 0.3;
  for I := 0 to 255 do
  begin
    Red[I] := ClampByte(I * (1 + Shift) + 0.5);
    Green[I] := I;
    Blue[I] := ClampByte(I * (1 - Shift) + 0.5);
  end;
  MapTones(B, Red, Green, Blue);
end;

procedure Invert(var B: TBitmapData);
var
  P, Stop: PLongWord;
begin
  B.Own;
  P := PLongWord(B.Row(0));
  Stop := P + Length(B.Px) div 4;
  while P < Stop do
  begin
    P^ := P^ xor $FFFFFF;
    Inc(P);
  end;
end;

function Luma(P: PByte): Integer; inline;
begin
  Result := (P[0] * 299 + P[1] * 587 + P[2] * 114 + 500) div 1000;
end;

procedure Grayscale(var B: TBitmapData);
var
  P, Stop: PByte;
  V: Integer;
begin
  B.Own;
  P := B.Row(0);
  Stop := P + Length(B.Px);
  while P < Stop do
  begin
    V := Luma(P);
    P[0] := V;
    P[1] := V;
    P[2] := V;
    Inc(P, 4);
  end;
end;

procedure Sepia(var B: TBitmapData);
var
  P, Stop: PByte;
  Red, Green, Blue: Integer;
begin
  B.Own;
  P := B.Row(0);
  Stop := P + Length(B.Px);
  while P < Stop do
  begin
    Red := P[0];
    Green := P[1];
    Blue := P[2];
    P[0] := Min((Red * 393 + Green * 769 + Blue * 189 + 500) div 1000, 255);
    P[1] := Min((Red * 349 + Green * 686 + Blue * 168 + 500) div 1000, 255);
    P[2] := Min((Red * 272 + Green * 534 + Blue * 131 + 500) div 1000, 255);
    Inc(P, 4);
  end;
end;

{ The darkest and the brightest half percent become black and white. All three colors take the same
  curve, so that they keep their hue. }
procedure AutoLevels(var B: TBitmapData);
var
  Counts: array[0..255] of Integer;
  Total, Seen, Low, High_, I: Integer;
  P, Stop: PByte;
  T: TToneTable;
begin
  FillChar(Counts, SizeOf(Counts), 0);
  Total := 0;
  P := B.Row(0);
  Stop := P + Length(B.Px);
  while P < Stop do
  begin
    if P[3] > 0 then
    begin
      Inc(Counts[Luma(P)]);
      Inc(Total);
    end;
    Inc(P, 4);
  end;
  if Total = 0 then Exit;
  Low := 0;
  Seen := Counts[0];
  while Seen <= Total div 200 do
  begin
    Inc(Low);
    Inc(Seen, Counts[Low]);
  end;
  High_ := 255;
  Seen := Counts[255];
  while Seen <= Total div 200 do
  begin
    Dec(High_);
    Inc(Seen, Counts[High_]);
  end;
  if High_ <= Low then Exit;
  for I := 0 to 255 do
    T[I] := ClampByte((I - Low) * 255 / (High_ - Low) + 0.5);
  MapTones(B, T, T, T);
end;

procedure HueSaturation(var B: TBitmapData; Hue, Saturation, Lightness: Double);
var
  Turn, Gain, Light, R, G, Bl, Most, Least, Chroma, L, H, S, Reach: Single;
  P, Stop: PByte;

  { Hues count in sixths of the circle: 0 is red, 2 green and 4 blue. }
  function Wrap(V: Single): Single; inline;
  begin
    if V < 0 then
      Result := V + 6
    else if V >= 6 then
      Result := V - 6
    else
      Result := V;
  end;

  function Shade(Shift: Single): Byte; inline;
  var
    Share: Single;
  begin
    Share := Abs(Wrap(H + Shift) - 3) - 1;
    if Share < 0 then
      Share := 0
    else if Share > 1 then
      Share := 1;
    Result := ClampByte((L + Reach * (2 * Share - 1)) * 255 + 0.5);
  end;

begin
  B.Own;
  Turn := Hue / 60;
  Gain := 1 + Saturation / 100;
  Light := Lightness / 100;
  P := B.Row(0);
  Stop := P + Length(B.Px);
  while P < Stop do
  begin
    R := P[0] / 255;
    G := P[1] / 255;
    Bl := P[2] / 255;
    Most := Max(Max(R, G), Bl);
    Least := Min(Min(R, G), Bl);
    Chroma := Most - Least;
    L := (Most + Least) / 2;
    H := 0;
    S := 0;
    if Chroma > 0 then
    begin
      if R = Most then
        H := (G - Bl) / Chroma
      else if G = Most then
        H := (Bl - R) / Chroma + 2
      else
        H := (R - G) / Chroma + 4;
      H := Wrap(Wrap(H) + Turn);
      S := Chroma / (1 - Abs(2 * L - 1));
    end;
    S := Min(S * Gain, 1);
    if Light > 0 then
      L := L + (1 - L) * Light
    else
      L := L + L * Light;
    Reach := S * Min(L, 1 - L);
    P[0] := Shade(0);
    P[1] := Shade(4);
    P[2] := Shade(2);
    Inc(P, 4);
  end;
end;

procedure Mosaic(var B: TBitmapData; Block: Integer);
var
  X, Y, X0, Y0, X1, Y1, C, Count: Integer;
  Sums: array[0..3] of Int64;
  P: PByte;
  Color: LongWord;
begin
  B.Own;
  Block := Max(Block, 1);
  Y0 := 0;
  while Y0 < B.Height do
  begin
    Y1 := Min(Int64(Y0) + Block, B.Height);
    X0 := 0;
    while X0 < B.Width do
    begin
      X1 := Min(Int64(X0) + Block, B.Width);
      Count := (X1 - X0) * (Y1 - Y0);
      FillChar(Sums, SizeOf(Sums), 0);
      for Y := Y0 to Y1 - 1 do
      begin
        P := B.Row(Y) + X0 * 4;
        for X := X0 to X1 - 1 do
        begin
          Inc(Sums[0], P[0]);
          Inc(Sums[1], P[1]);
          Inc(Sums[2], P[2]);
          Inc(Sums[3], P[3]);
          Inc(P, 4);
        end;
      end;
      Color := 0;
      for C := 3 downto 0 do
        Color := Color shl 8 or LongWord((2 * Sums[C] + Count) div (2 * Int64(Count)));
      for Y := Y0 to Y1 - 1 do
        FillDWord(B.Row(Y)[X0 * 4], X1 - X0, Color);
      X0 := X1;
    end;
    Y0 := Y1;
  end;
end;

{ Every point moves away from the mean of its eight neighbors. }
procedure Sharpen(var B: TBitmapData; Amount: Double);
const
  One = 1 shl 16;
var
  Gain, Size, X, Y, C, Left, Right, Delta, Value: Integer;
  Above, Line, Swap: TBytes;
  Below, P: PByte;
begin
  B.Own;
  Gain := RoundAway(Amount * One / 16);
  Size := B.Width * 4;
  SetLength(Above, Size);
  SetLength(Line, Size);
  Move(B.Row(0)^, Above[0], Size);
  for Y := 0 to B.Height - 1 do
  begin
    P := B.Row(Y);
    Move(P^, Line[0], Size);
    if Y + 1 < B.Height then
      Below := B.Row(Y + 1)
    else
      Below := @Line[0];
    for X := 0 to B.Width - 1 do
    begin
      Left := -4 * Ord(X > 0);
      Right := 4 * Ord(X + 1 < B.Width);
      for C := X * 4 to X * 4 + 2 do
      begin
        Delta := 12 * Line[C] - (Above[C + Left] + Above[C + Right] + Below[C + Left] +
          Below[C + Right]) - 2 * (Above[C] + Below[C] + Line[C + Left] + Line[C + Right]);
        Value := SarLongint(Line[C] * One + Gain * Delta + One div 2, 16);
        if Value < 0 then
          Value := 0
        else if Value > 255 then
          Value := 255;
        P[C] := Value;
      end;
    end;
    Swap := Above;
    Above := Line;
    Line := Swap;
  end;
end;

{ Blurring: three means over boxes come close to a bell curve. }

type
  TMean = record
    Half: LongWord;
    Factor: QWord;
  end;

function MeanOver(Radius: Integer): TMean;
begin
  Result.Half := Radius;
  Result.Factor := (QWord(1) shl 40) div QWord(2 * Radius + 1) + 1;
end;

procedure BlurRows(var B: TBitmapData; Radius: Integer);
var
  Mean: TMean;
  Line: array of LongWord;
  Pad, X, Y, C: Integer;
  P, Add, Sub: PByte;
  Sums: array[0..3] of LongWord;
begin
  Mean := MeanOver(Radius);
  { The first and the last point are repeated, so that the box never leaves the row. }
  Pad := Radius + 1;
  SetLength(Line, B.Width + 2 * Pad);
  for Y := 0 to B.Height - 1 do
  begin
    P := B.Row(Y);
    FillDWord(Line[0], Pad, PLongWord(P)^);
    Move(P^, Line[Pad], B.Width * 4);
    FillDWord(Line[Pad + B.Width], Pad, PLongWord(P)[B.Width - 1]);
    FillChar(Sums, SizeOf(Sums), 0);
    Add := @Line[1];
    for X := 0 to 2 * Radius do
    begin
      for C := 0 to 3 do
        Inc(Sums[C], Add[C]);
      Inc(Add, 4);
    end;
    Sub := @Line[1];
    for X := 1 to B.Width do
    begin
      for C := 0 to 3 do
      begin
        P[C] := ((Sums[C] + Mean.Half) * Mean.Factor) shr 40;
        Sums[C] := Sums[C] + Add[C] - Sub[C];
      end;
      Inc(P, 4);
      Inc(Add, 4);
      Inc(Sub, 4);
    end;
  end;
end;

procedure BlurColumns(var B: TBitmapData; Radius: Integer);
var
  Mean: TMean;
  Size, Count, I, Y: Integer;
  Sums: array of LongWord;
  First, Last, Ring: TBytes;
  P, Add, Sub: PByte;
begin
  Mean := MeanOver(Radius);
  Size := B.Width * 4;
  SetLength(Sums, Size);
  for Y := -Radius to Radius do
  begin
    P := B.Row(EnsureRange(Y, 0, B.Height - 1));
    for I := 0 to Size - 1 do
      Inc(Sums[I], P[I]);
  end;
  SetLength(First, Size);
  SetLength(Last, Size);
  Move(B.Row(0)^, First[0], Size);
  Move(B.Row(B.Height - 1)^, Last[0], Size);
  { The rows that are already written but still count }
  Count := Min(Radius + 1, B.Height);
  SetLength(Ring, Size * Count);
  for Y := 0 to B.Height - 1 do
  begin
    P := B.Row(Y);
    Move(P^, Ring[(Y mod Count) * Size], Size);
    for I := 0 to Size - 1 do
      P[I] := ((Sums[I] + Mean.Half) * Mean.Factor) shr 40;
    if Y + Radius + 1 < B.Height then
      Add := B.Row(Y + Radius + 1)
    else
      Add := @Last[0];
    if Y < Radius then
      Sub := @First[0]
    else
      Sub := @Ring[((Y - Radius) mod Count) * Size];
    for I := 0 to Size - 1 do
      Sums[I] := Sums[I] + Add[I] - Sub[I];
  end;
end;

procedure Blur(var B: TBitmapData; Radius: Double);
var
  Low, I, C, R: Integer;
  Square, Small: Double;
  IsClear: Boolean;
  P, Stop: PByte;
begin
  B.Own;
  IsClear := not B.IsOpaque;
  Stop := B.Row(0) + Length(B.Px);
  if IsClear then
  begin
    P := B.Row(0);
    while P < Stop do
    begin
      for C := 0 to 2 do
        P[C] := (P[C] * P[3] + 127) div 255;
      Inc(P, 4);
    end;
  end;
  Square := 12 * Radius * Radius;
  Low := Floor(Sqrt(Square / 3 + 1));
  if not Odd(Low) then
    Dec(Low);
  Low := Max(Low, 1);
  Small := RoundAway((Square - 3 * Low * Low - 12 * Low - 9) / (-4 * Low - 4));
  for I := 0 to 2 do
  begin
    R := (Low - 1) div 2 + Ord(I >= Small);
    if R = 0 then Continue;
    BlurRows(B, R);
    BlurColumns(B, R);
  end;
  if IsClear then
  begin
    P := B.Row(0);
    while P < Stop do
    begin
      if P[3] > 0 then
        for C := 0 to 2 do
          P[C] := Min((P[C] * 255 + P[3] div 2) div P[3], 255);
      Inc(P, 4);
    end;
  end;
end;

{ The ground: up to four colors of the edges, spreading inwards from there }

function RemoveBackground(var B: TBitmapData; Tolerance: Double): Integer;
type
  TGroup = record
    Sums: array[0..2] of Double;
    N: Double;
  end;
var
  Groups: array of TGroup;
  Colors: array of array[0..2] of Integer;
  W, H, Step, I, J, X, Y, C, Count: Integer;
  Total, Limit: Double;
  Swap: TGroup;
  Visited: array of Boolean;
  Stack: array of Integer;
  Px: PByte;

  procedure Sample(At: Integer);
  var
    P: PByte;
    G, C, Best: Integer;
    Square, Distance, Least: Double;
  begin
    P := Px + At * 4;
    { Points that are nearly clear say nothing. }
    if P[3] < 16 then Exit;
    Best := -1;
    Least := 0;
    for G := 0 to High(Groups) do
    begin
      Square := 0;
      for C := 0 to 2 do
        Square := Square + Sqr(Groups[G].Sums[C] / Groups[G].N - P[C]);
      Distance := Sqrt(Square / 3);
      if (Best < 0) or (Distance < Least) then
      begin
        Best := G;
        Least := Distance;
      end;
    end;
    if (Best < 0) or (Least > 30) then
    begin
      Best := Length(Groups);
      SetLength(Groups, Best + 1);
      FillChar(Groups[Best], SizeOf(TGroup), 0);
    end;
    for C := 0 to 2 do
      Groups[Best].Sums[C] := Groups[Best].Sums[C] + P[C];
    Groups[Best].N := Groups[Best].N + 1;
  end;

  procedure Visit(At: Integer);
  var
    P: PByte;
    I: Integer;
    IsLike: Boolean;
  begin
    if Visited[At] then Exit;
    P := Px + At * 4;
    IsLike := P[3] < 16;
    I := 0;
    while not IsLike and (I < Length(Colors)) do
    begin
      IsLike := Sqr(P[0] - Colors[I][0]) + Sqr(P[1] - Colors[I][1]) + Sqr(P[2] - Colors[I][2]) <=
        Limit;
      Inc(I);
    end;
    if not IsLike then Exit;
    Visited[At] := True;
    if Count = Length(Stack) then
      SetLength(Stack, Count * 2 + 1024);
    Stack[Count] := At;
    Inc(Count);
  end;

begin
  Result := 0;
  B.Own;
  Px := B.Row(0);
  W := B.Width;
  H := B.Height;
  Step := Max(Max(2 * (W + H) - 4, 1) div 512, 1);
  X := 0;
  while X < W do
  begin
    Sample(X);
    Sample((H - 1) * W + X);
    Inc(X, Step);
  end;
  Y := 0;
  while Y < H do
  begin
    Sample(Y * W);
    Sample(Y * W + W - 1);
    Inc(Y, Step);
  end;
  Total := 0;
  for I := 0 to High(Groups) do
    Total := Total + Groups[I].N;
  { Rare colors are only noise. }
  J := 0;
  for I := 0 to High(Groups) do
    if Groups[I].N >= Max(Total * 0.05, 1) then
    begin
      Groups[J] := Groups[I];
      Inc(J);
    end;
  SetLength(Groups, J);
  for I := 1 to High(Groups) do
  begin
    J := I;
    while (J > 0) and (Groups[J - 1].N < Groups[J].N) do
    begin
      Swap := Groups[J];
      Groups[J] := Groups[J - 1];
      Groups[J - 1] := Swap;
      Dec(J);
    end;
  end;
  if Groups = nil then Exit;
  SetLength(Colors, Min(Length(Groups), 4));
  for I := 0 to High(Colors) do
    for C := 0 to 2 do
      Colors[I][C] := Floor(Groups[I].Sums[C] / Groups[I].N + 0.5);
  Limit := Sqr(EnsureRange(Tolerance, 0, 100) * 255 / 100) * 3;
  SetLength(Visited, W * H);
  Count := 0;
  for X := 0 to W - 1 do
  begin
    Visit(X);
    Visit((H - 1) * W + X);
  end;
  for Y := 0 to H - 1 do
  begin
    Visit(Y * W);
    Visit(Y * W + W - 1);
  end;
  while Count > 0 do
  begin
    Dec(Count);
    I := Stack[Count];
    if Px[I * 4 + 3] > 0 then
    begin
      Px[I * 4 + 3] := 0;
      Inc(Result);
    end;
    X := I mod W;
    if X > 0 then
      Visit(I - 1);
    if X + 1 < W then
      Visit(I + 1);
    if I >= W then
      Visit(I - W);
    if I + W < W * H then
      Visit(I + W);
  end;
end;

{ The lines of brushes }

type
  { One row of a line, from X on }
  TRowEvent = procedure(Context: Pointer; Y, X, Count: Integer; Cover: PSingle);

procedure EachRow(const Points: TFloatPoints; Width: Double; Columns, Lines: Integer;
  Event: TRowEvent; Context: Pointer);
var
  Reach, Top, Bottom, Y, Left, Right, Fall, P, Q, Away, DX, DY, Square, Along: Double;
  Row: TCoverage;
  I, Line, First, Last, From, UpTo, L, R, X: Integer;
  A, B, U, V: TFloatPoint;

  function Within(Value: Double; Most: Integer): Integer;
  begin
    if Value <= 0 then
      Result := 0
    else if Value >= Most then
      Result := Most
    else
      Result := Trunc(Value);
  end;

  function Part(Value: Double): Double; inline;
  begin
    if Value < 0 then
      Result := 0
    else if Value > 1 then
      Result := 1
    else
      Result := Value;
  end;

begin
  if Points = nil then Exit;
  { Half a point more softens the edge. }
  Reach := Width / 2 + 0.5;
  Top := Points[0].Y;
  Bottom := Top;
  for I := 1 to High(Points) do
  begin
    Top := Min(Top, Points[I].Y);
    Bottom := Max(Bottom, Points[I].Y);
  end;
  First := Within(Int(Top - Reach) - Ord(Frac(Top - Reach) < 0), Lines);
  Last := Within(Int(Bottom + Reach) + Ord(Frac(Bottom + Reach) > 0), Lines);
  SetLength(Row, Columns);
  for Line := First to Last - 1 do
  begin
    Y := Line + 0.5;
    From := Columns;
    UpTo := 0;
    for I := 0 to Max(High(Points) - 1, 0) do
    begin
      A := Points[I];
      B := Points[Min(I + 1, High(Points))];
      { The part of the row that can be near enough }
      if A.Y <= B.Y then
      begin
        U := A;
        V := B;
      end
      else
      begin
        U := B;
        V := A;
      end;
      if (Y < U.Y - Reach) or (Y > V.Y + Reach) then Continue;
      Fall := V.Y - U.Y;
      if Fall = 0 then
      begin
        P := U.X;
        Q := V.X;
      end
      else
      begin
        P := U.X + (V.X - U.X) * Part((Y - Reach - U.Y) / Fall);
        Q := U.X + (V.X - U.X) * Part((Y + Reach - U.Y) / Fall);
      end;
      Left := Min(P, Q) - Reach;
      Right := Max(P, Q) + Reach;
      L := Within(Left, Columns);
      R := Within(Int(Right) + Ord(Frac(Right) > 0), Columns);
      DX := B.X - A.X;
      DY := B.Y - A.Y;
      Square := DX * DX + DY * DY;
      for X := L to R - 1 do
      begin
        Along := 0;
        if Square > 0 then
          Along := Part(((X + 0.5 - A.X) * DX + (Y - A.Y) * DY) / Square);
        Away := Sqrt(Sqr(X + 0.5 - A.X - Along * DX) + Sqr(Y - A.Y - Along * DY));
        Row[X] := Max(Row[X], Part(Reach - Away));
      end;
      From := Min(From, L);
      UpTo := Max(UpTo, R);
    end;
    if From < UpTo then
    begin
      Event(Context, Line, From, UpTo - From, @Row[From]);
      FillChar(Row[From], (UpTo - From) * SizeOf(Single), 0);
    end;
  end;
end;

type
  TPainting = record
    Bitmap: ^TBitmapData;
    Color: array[0..2] of Byte;
    Opacity: Single;
  end;

  TMeasuring = record
    Left, Top, Right, Bottom: Integer;
    Cover: TCoverage;
  end;

procedure PaintRow(Context: Pointer; Y, X, Count: Integer; Cover: PSingle);
var
  P: PByte;
  Over, Under, Alpha: Single;
  C: Integer;
  Painting: ^TPainting;
begin
  Painting := Context;
  P := Painting.Bitmap.Row(Y) + X * 4;
  while Count > 0 do
  begin
    Over := Cover^ * Painting.Opacity;
    if Over > 0 then
    begin
      Under := P[3] / 255 * (1 - Over);
      Alpha := Over + Under;
      for C := 0 to 2 do
        P[C] := ClampByte((Painting.Color[C] * Over + P[C] * Under) / Alpha + 0.5);
      P[3] := ClampByte(Alpha * 255 + 0.5);
    end;
    Inc(P, 4);
    Inc(Cover);
    Dec(Count);
  end;
end;

procedure PaintStroke(var B: TBitmapData; const Points: TFloatPoints; Width: Double;
  Red, Green, Blue: Byte; Opacity: Double);
var
  Painting: TPainting;
begin
  B.Own;
  Painting.Bitmap := @B;
  Painting.Color[0] := Red;
  Painting.Color[1] := Green;
  Painting.Color[2] := Blue;
  Painting.Opacity := Opacity;
  EachRow(Points, Width, B.Width, B.Height, PaintRow, @Painting);
end;

procedure MeasureRow(Context: Pointer; Y, X, Count: Integer; Cover: PSingle);
var
  M: ^TMeasuring;
begin
  M := Context;
  M.Left := Min(M.Left, X);
  M.Right := Max(M.Right, X + Count);
  M.Top := Min(M.Top, Y);
  M.Bottom := Y + 1;
end;

procedure KeepRow(Context: Pointer; Y, X, Count: Integer; Cover: PSingle);
var
  M: ^TMeasuring;
begin
  M := Context;
  Move(Cover^, M.Cover[(Y - M.Top) * (M.Right - M.Left) + X - M.Left], Count * SizeOf(Single));
end;

function StrokeMask(const Points: TFloatPoints; Width: Double; W, H: Integer; out Area: TImageRect;
  out Cover: TCoverage): Boolean;
var
  M: TMeasuring;
begin
  M.Left := W;
  M.Top := H;
  M.Right := 0;
  M.Bottom := 0;
  EachRow(Points, Width, W, H, MeasureRow, @M);
  Cover := nil;
  Area := ImageRect(0, 0, 0, 0);
  if M.Left >= M.Right then Exit(False);
  Area := ImageRect(M.Left, M.Top, M.Right - M.Left, M.Bottom - M.Top);
  SetLength(M.Cover, Area.Width * Area.Height);
  EachRow(Points, Width, W, H, KeepRow, @M);
  Cover := M.Cover;
  Result := True;
end;

end.
