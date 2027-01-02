{ Where the faces in a picture are. From faces.rs and face_net.rs of packages/image-engine.
  Everything happens here, on the points at hand: nothing is sent anywhere.

  The network YuNet knows faces of about 10 to 300 points, so the picture is looked at in several
  sizes and the answers are put together. In a group photo looked at in one size, the back rows are
  lost. Only this one network is understood. Its layers are always a mix of all planes at one point
  and then a square of 3 by 3 within each plane. }
unit Office.Image.Faces;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Image.Bitmap;

type
  { In points of the picture. It may reach outside. }
  TImageFace = record
    X, Y, Width, Height: Single;
    { How sure it is, from 0 to 1 }
    Score: Single;
  end;
  TImageFaces = array of TImageFace;

  TSingles = array of Single;

  { Several planes of the same size, one after another }
  TPlanes = record
    Count, Width, Height: Integer;
    Data: TSingles;
    function Row(Plane, Y: Integer): PSingle; inline;
  end;

  { What the network says about one grid of places }
  TFaceLevel = record
    Stride, Width: Integer;
    IsFace, IsThing: TSingles;
    { The middle, then the width and height as logarithms }
    Place: TPlanes;
  end;
  TFaceLevels = array[0..2] of TFaceLevel;

{ Every face once, the surest first }
function FindFaces(const Picture: TBitmapData): TImageFaces;
function NewPlanes(Count, Width, Height: Integer): TPlanes;
{ Takes planes of blue, green and red from 0 to 255, whose sides can be divided by 32 }
function RunFaceNet(const Input: TPlanes): TFaceLevels;

implementation

uses
  Classes, Math, {$ifdef ARTI_FPC}ArtiKernels, ArtiMatrix, {$endif}Office.Drawio.Xml, Office.Image.FaceModel;

{$R-}{$Q-}

const
  { The sides have to be a multiple of this, because the coarsest grid is that much smaller. }
  Stride = 32;

type
  { A mix of all planes at one point, and the square of 3 by 3 within each plane after it }
  TPair = record
    Inputs: Integer;
    Point, PointBase, Square, SquareBase: TSingles;
  end;

  TNet = record
    IsReady: Boolean;
    Stem, StemBase: TSingles;
    { By size: the picture is halved between two stages. }
    Stages: array[0..4] of array of TPair;
    Joins: array[0..2] of TPair;
    { What it is, whether it is anything, and where }
    Heads: array[0..2, 0..2] of TPair;
  end;

var
  Net: TNet;
  { Two threads may look for faces at once. }
  NetLock: TRTLCriticalSection;

{ Reading the file, which is made of numbered fields }

type
  TField = record
    Number, From, Size: Integer;
  end;

function NextNumber(const Data: TBytes; var At: Integer): Int64;
var
  Shift: Integer;
begin
  Result := 0;
  Shift := 0;
  repeat
    if At > High(Data) then
      raise EImageError.Create(ieDamaged, 'the face model cannot be read');
    Result := Result or Int64(Data[At] and $7F) shl Shift;
    Inc(Shift, 7);
    Inc(At);
  until Data[At - 1] < $80;
end;

function NextField(const Data: TBytes; var At: Integer; Stop: Integer; out Field: TField): Boolean;
var
  Key: Int64;
begin
  Result := At < Stop;
  if not Result then Exit;
  Key := NextNumber(Data, At);
  Field.Number := Key shr 3;
  case Key and 7 of
    0:
      begin
        Field.From := At;
        NextNumber(Data, At);
        Field.Size := At - Field.From;
        Exit;
      end;
    1: Field.Size := 8;
    2: Field.Size := NextNumber(Data, At);
    5: Field.Size := 4;
  else
    raise EImageError.Create(ieDamaged, 'the face model cannot be read');
  end;
  Field.From := At;
  Inc(At, Field.Size);
end;

type
  TTable = class
    Values: TSingles;
  end;

procedure ReadNet;
var
  Data, Part: TBytes;
  Tables: TStringList;
  I, At, Used: Integer;
  Text, Name: string;
  Graph, Tensor, Field: TField;
  Table: TTable;

  function Take(const Name: string): TSingles;
  var
    I: Integer;
  begin
    I := Tables.IndexOf(Name);
    if I < 0 then
      raise EImageError.Create(ieDamaged, 'the face model cannot be read');
    Result := TTable(Tables.Objects[I]).Values;
  end;

  function Pair(const Point, Square, SquareBase: string): TPair;
  begin
    Result.Point := Take(Point + '.weight');
    Result.PointBase := Take(Point + '.bias');
    Result.Square := Take(Square);
    Result.SquareBase := Take(SquareBase);
    Result.Inputs := Length(Result.Point) div Length(Result.PointBase);
  end;

  { The export gave some of them numbers for names. }
  function Body(const Point: string; Square: Integer): TPair;
  begin
    Result := Pair(Point, IntToStr(Square), IntToStr(Square + 1));
  end;

  procedure ReadStage(Index, First, Count, Square: Integer);
  var
    I: Integer;
  begin
    SetLength(Net.Stages[Index], Count);
    for I := 0 to Count - 1 do
      Net.Stages[Index][I] := Body(Format('backbone.model%d.conv%d.conv1', [First + I div 2,
        I mod 2 + 1]), Square + 3 * I);
  end;

  function Head(Level: Integer; const What: string): TPair;
  var
    Name: string;
  begin
    Name := Format('bbox_head.multi_level_%s.%d', [What, Level]);
    Result := Pair(Name + '.conv1', Name + '.conv2.weight', Name + '.conv2.bias');
  end;

begin
  SetLength(Data, FaceModelSize + 3);
  Used := 0;
  for I := 0 to High(FaceModel) do
  begin
    Text := FaceModel[I];
    DecodeBase64(Text, Part);
    Move(Part[0], Data[Used], Length(Part));
    Inc(Used, Length(Part));
  end;
  SetLength(Data, FaceModelSize);
  Tables := TStringList.Create;
  Tables.OwnsObjects := True;
  Tables.CaseSensitive := True;
  try
    { The tables of numbers are field 5 of field 7. }
    At := 0;
    while NextField(Data, At, Length(Data), Graph) do
      if Graph.Number = 7 then Break;
    At := Graph.From;
    while NextField(Data, At, Graph.From + Graph.Size, Tensor) do
    begin
      if Tensor.Number <> 5 then Continue;
      Table := TTable.Create;
      Name := '';
      I := Tensor.From;
      while NextField(Data, I, Tensor.From + Tensor.Size, Field) do
        if Field.Number = 8 then
          SetString(Name, PAnsiChar(@Data[Field.From]), Field.Size)
        else if Field.Number in [4, 9] then
        begin
          SetLength(Table.Values, Field.Size div 4);
          if Table.Values <> nil then
            Move(Data[Field.From], Table.Values[0], Length(Table.Values) * 4);
        end;
      Tables.AddObject(Name, Table);
    end;
    Net.Stem := Take('420');
    Net.StemBase := Take('421');
    SetLength(Net.Stages[0], 1);
    Net.Stages[0][0] := Body('backbone.model0.conv2.conv1', 423);
    ReadStage(1, 1, 4, 426);
    ReadStage(2, 3, 2, 438);
    ReadStage(3, 4, 2, 444);
    ReadStage(4, 5, 2, 450);
    Net.Joins[0] := Body('neck.lateral_convs.0.conv1', 462);
    Net.Joins[1] := Body('neck.lateral_convs.1.conv1', 459);
    Net.Joins[2] := Body('neck.lateral_convs.2.conv1', 456);
    for I := 0 to 2 do
    begin
      Net.Heads[I, 0] := Head(I, 'cls');
      Net.Heads[I, 1] := Head(I, 'obj');
      Net.Heads[I, 2] := Head(I, 'bbox');
    end;
    Net.IsReady := True;
  finally
    Tables.Free;
  end;
end;

procedure NeedNet;
begin
  EnterCriticalSection(NetLock);
  try
    if not Net.IsReady then
      ReadNet;
  finally
    LeaveCriticalSection(NetLock);
  end;
end;

{ The arithmetic. The Free Pascal of Arti Studio (ARTI_FPC) brings units that use the vector
  instructions of the processor, several times as fast as the loops here. }

function TPlanes.Row(Plane, Y: Integer): PSingle;
begin
  Result := PSingle(Data) + (PtrInt(Plane) * Height + Y) * Width;
end;

function NewPlanes(Count, Width, Height: Integer): TPlanes;
begin
  Result.Count := Count;
  Result.Width := Width;
  Result.Height := Height;
  Result.Data := nil;
  SetLength(Result.Data, PtrInt(Count) * Width * Height);
end;

procedure AddScaled(Dest, A: PSingle; Count: Integer; W: Single);
{$ifdef ARTI_FPC}
begin
  VecMulAdd(Dest, W, A, Dest, Count);
end;
{$else}
var
  Stop: PSingle;
begin
  Stop := Dest + Count;
  while Dest + 4 <= Stop do
  begin
    Dest[0] := Dest[0] + A[0] * W;
    Dest[1] := Dest[1] + A[1] * W;
    Dest[2] := Dest[2] + A[2] * W;
    Dest[3] := Dest[3] + A[3] * W;
    Inc(Dest, 4);
    Inc(A, 4);
  end;
  while Dest < Stop do
  begin
    Dest^ := Dest^ + A^ * W;
    Inc(Dest);
    Inc(A);
  end;
end;
{$endif}

procedure DropNegative(var P: TPlanes);
var
  I: Integer;
begin
  for I := 0 to High(P.Data) do
    if P.Data[I] < 0 then
      P.Data[I] := 0;
end;

{ The first layer: squares of 3 by 3 over all three colors, at every second place }
function RunStem(const Input: TPlanes): TPlanes;
var
  Columns: TSingles;
  Y, C, KY, X, W, I: Integer;
  Part, Line, Dest: PSingle;
begin
  Result := NewPlanes(Length(Net.StemBase), Input.Width div 2, Input.Height div 2);
  W := Result.Width;
  { The columns to the left, at and to the right of each place, pulled apart only once }
  SetLength(Columns, 27 * W);
  for Y := 0 to Result.Height - 1 do
  begin
    for C := 0 to 2 do
      for KY := 0 to 2 do
      begin
        Part := @Columns[(C * 3 + KY) * 3 * W];
        I := Y * 2 + KY - 1;
        if (I < 0) or (I >= Input.Height) then
        begin
          FillChar(Part^, 3 * W * SizeOf(Single), 0);
          Continue;
        end;
        Line := Input.Row(C, I);
        for X := 0 to W - 1 do
        begin
          if X > 0 then
            Part[X] := Line[X * 2 - 1]
          else
            Part[X] := 0;
          Part[W + X] := Line[X * 2];
          Part[W * 2 + X] := Line[X * 2 + 1];
        end;
      end;
    for C := 0 to High(Net.StemBase) do
    begin
      Dest := Result.Row(C, Y);
      for X := 0 to W - 1 do
        Dest[X] := Net.StemBase[C];
      for I := 0 to 26 do
        AddScaled(Dest, @Columns[I * W], W, Net.Stem[C * 27 + I]);
    end;
  end;
end;

{ Every plane of the result is the sum of all planes of the input, each with its own weight. Nearly all
  of the time goes here. }
function MixPlanes(const Pair: TPair; const Input: TPlanes): TPlanes;
var
  Y, C, I, X, W: Integer;
  Dest, A, B, E, F: PSingle;
  WA, WB, WE, WF: Single;
  Weights: PSingle;
{$ifdef ARTI_FPC}
  Places: PtrInt;
{$endif}
begin
  W := Input.Width;
  Result := NewPlanes(Length(Pair.PointBase), W, Input.Height);
{$ifdef ARTI_FPC}
  { On a processor without vector instructions the loop below is faster. }
  if VectorLevel <> vlPascal then
  begin
    Places := PtrInt(W) * Input.Height;
    for C := 0 to Result.Count - 1 do
      FillDWord(Result.Row(C, 0)^, Places, PLongWord(@Pair.PointBase[C])^);
    { The planes are the rows of a matrix. MatMul adds the product to what is there. }
    MatMul(Result.Count, Places, Pair.Inputs, 1, PSingle(Pair.Point), Pair.Inputs,
      PSingle(Input.Data), Places, 1, PSingle(Result.Data), Places);
    Exit;
  end;
{$endif}
  for Y := 0 to Input.Height - 1 do
    for C := 0 to Result.Count - 1 do
    begin
      Weights := @Pair.Point[C * Pair.Inputs];
      Dest := Result.Row(C, Y);
      for X := 0 to W - 1 do
        Dest[X] := Pair.PointBase[C];
      { Four at a time, so that the row is read and written less often }
      I := 0;
      while I + 4 <= Pair.Inputs do
      begin
        A := Input.Row(I, Y);
        B := Input.Row(I + 1, Y);
        E := Input.Row(I + 2, Y);
        F := Input.Row(I + 3, Y);
        WA := Weights[I];
        WB := Weights[I + 1];
        WE := Weights[I + 2];
        WF := Weights[I + 3];
        for X := 0 to W - 1 do
          Dest[X] := Dest[X] + (A[X] * WA + B[X] * WB + E[X] * WE + F[X] * WF);
        Inc(I, 4);
      end;
      while I < Pair.Inputs do
      begin
        AddScaled(Dest, Input.Row(I, Y), W, Weights[I]);
        Inc(I);
      end;
    end;
end;

function RunPair(const Pair: TPair; const Input: TPlanes): TPlanes;
var
  Mixed: TPlanes;
  Nothing: TSingles;
  Y, C, X, K, W: Integer;
  Dest, Line: PSingle;
begin
  if Input.Count <> Pair.Inputs then
    raise EImageError.Create(ieDamaged, 'the face model cannot be read');
  W := Input.Width;
  Mixed := MixPlanes(Pair, Input);
  { Outside the picture everything is zero. }
  Result := NewPlanes(Mixed.Count, W, Input.Height);
  SetLength(Nothing, W);
  for C := 0 to Mixed.Count - 1 do
    for Y := 0 to Input.Height - 1 do
    begin
      Dest := Result.Row(C, Y);
      for X := 0 to W - 1 do
        Dest[X] := Pair.SquareBase[C];
      for K := 0 to 2 do
      begin
        if (Y + K - 1 < 0) or (Y + K - 1 >= Input.Height) then Continue;
        Line := Mixed.Row(C, Y + K - 1);
        AddScaled(Dest + 1, Line, W - 1, Pair.Square[C * 9 + K * 3]);
        AddScaled(Dest, Line, W, Pair.Square[C * 9 + K * 3 + 1]);
        AddScaled(Dest, Line + 1, W - 1, Pair.Square[C * 9 + K * 3 + 2]);
      end;
    end;
end;

{ The largest of every two by two }
function Halved(const Input: TPlanes): TPlanes;
var
  C, X, Y: Integer;
  Top, Bottom, Dest: PSingle;
begin
  Result := NewPlanes(Input.Count, Input.Width div 2, Input.Height div 2);
  for C := 0 to Input.Count - 1 do
    for Y := 0 to Result.Height - 1 do
    begin
      Top := Input.Row(C, Y * 2);
      Bottom := Input.Row(C, Y * 2 + 1);
      Dest := Result.Row(C, Y);
      for X := 0 to Result.Width - 1 do
        Dest[X] := Max(Max(Top[X * 2], Top[X * 2 + 1]), Max(Bottom[X * 2], Bottom[X * 2 + 1]));
    end;
end;

{ Adds the coarser planes, each of their places spread over four }
procedure AddDoubled(var Fine: TPlanes; const Coarse: TPlanes);
var
  C, X, Y: Integer;
  From, Dest: PSingle;
begin
  for C := 0 to Fine.Count - 1 do
    for Y := 0 to Fine.Height - 1 do
    begin
      From := Coarse.Row(C, Y div 2);
      Dest := Fine.Row(C, Y);
      for X := 0 to Fine.Width - 1 do
        Dest[X] := Dest[X] + From[X div 2];
    end;
end;

function Squashed(const P: TPlanes): TSingles;
var
  I: Integer;
begin
  SetLength(Result, Length(P.Data));
  for I := 0 to High(Result) do
    Result[I] := 1 / (1 + Exp(-P.Data[I]));
end;

function RunFaceNet(const Input: TPlanes): TFaceLevels;
var
  P: TPlanes;
  Features: array[0..2] of TPlanes;
  I, J: Integer;
begin
  NeedNet;
  if (Input.Count <> 3) or (Input.Width mod Stride <> 0) or (Input.Height mod Stride <> 0) then
    raise EImageError.Create(ieOutOfRange,
      'the face model needs three planes with sides that are a multiple of 32');
  P := RunStem(Input);
  DropNegative(P);
  for I := 0 to High(Net.Stages) do
  begin
    if I > 0 then
      P := Halved(P);
    for J := 0 to High(Net.Stages[I]) do
    begin
      P := RunPair(Net.Stages[I][J], P);
      DropNegative(P);
    end;
    { The two finest sizes are not read out. }
    if I >= 2 then
      Features[I - 2] := P;
  end;
  P.Data := nil;
  for I := 2 downto 0 do
  begin
    if I < 2 then
    begin
      SetLength(Features[I].Data, Length(Features[I].Data));
      AddDoubled(Features[I], Features[I + 1]);
    end;
    Features[I] := RunPair(Net.Joins[I], Features[I]);
    DropNegative(Features[I]);
  end;
  for I := 0 to 2 do
  begin
    Result[I].Stride := 8 shl I;
    Result[I].Width := Features[I].Width;
    Result[I].IsFace := Squashed(RunPair(Net.Heads[I, 0], Features[I]));
    Result[I].IsThing := Squashed(RunPair(Net.Heads[I, 1], Features[I]));
    Result[I].Place := RunPair(Net.Heads[I, 2], Features[I]);
  end;
end;

{ Looking at the picture }

const
  { The longest side of the largest look. Faces that are under 10 points there are not found. }
  Largest = 2400;
  { A smaller picture is also looked at enlarged, up to twice and to this side. }
  EnlargeTo = 1280;
  { The smallest look, for a face that fills the picture }
  Smallest = 320;
  { What counts as a face. Below 0.6 there were only wrong finds in the photos it was tried with.
    The margin is for photos unlike them, because a missed face does more harm than a wrong mark. }
  Found = 0.55;

type
  { The picture at one size, with black on the sides to fill it up }
  TLook = record
    Planes: TPlanes;
    { The part that is picture }
    Width, Height: Integer;
    Scale: Single;
  end;

  TSpan = record
    First: Integer;
    Shares: TSingles;
  end;
  TSpans = array of TSpan;

function EmptyLook(Width, Height: Integer; Scale: Single): TLook;
begin
  Result.Width := Width;
  Result.Height := Height;
  Result.Scale := Scale;
  Result.Planes := NewPlanes(3, (Width + Stride - 1) div Stride * Stride,
    (Height + Stride - 1) div Stride * Stride);
end;

{ For each place the first of the places that it is made of, and the share of each: a mean when the
  picture shrinks, a mix of two neighbors when it grows }
function SpansOf(From, Into: Integer): TSpans;
var
  Step, At, Start, Stop: Single;
  I, J, Last: Integer;
begin
  Step := From / Into;
  SetLength(Result, Into);
  for I := 0 to Into - 1 do
    with Result[I] do
      if From = 1 then
      begin
        First := 0;
        SetLength(Shares, 1);
        Shares[0] := 1;
      end
      else if Step <= 1 then
      begin
        At := EnsureRange((I + 0.5) * Step - 0.5, 0, From - 1);
        First := Min(Trunc(At), From - 2);
        SetLength(Shares, 2);
        Shares[1] := At - First;
        Shares[0] := 1 - Shares[1];
      end
      else
      begin
        Start := I * Step;
        Stop := Min((I + 1) * Step, From);
        First := Min(Trunc(Start), From - 1);
        Last := EnsureRange(Ceil(Stop), First + 1, From);
        SetLength(Shares, Last - First);
        for J := First to Last - 1 do
          Shares[J - First] := Max(Min(J + 1, Stop) - Max(J, Start), 0) / Step;
      end;
end;

function LookAt(const Picture: TBitmapData; Scale: Single): TLook;
var
  Across, Down: TSpans;
  Sums: TSingles;
  X, Y, C, I, J: Integer;
  P: PByte;
  Share, Alpha: Single;
  Sum, Dest: PSingle;
begin
  Result := EmptyLook(Max(RoundAway(Picture.Width * Scale), 1),
    Max(RoundAway(Picture.Height * Scale), 1), Scale);
  Across := SpansOf(Picture.Width, Result.Width);
  Down := SpansOf(Picture.Height, Result.Height);
  SetLength(Sums, Result.Width * 3);
  for Y := 0 to Result.Height - 1 do
  begin
    FillChar(Sums[0], Length(Sums) * SizeOf(Single), 0);
    for I := 0 to High(Down[Y].Shares) do
      for X := 0 to Result.Width - 1 do
      begin
        P := Picture.Row(Down[Y].First + I) + Across[X].First * 4;
        Sum := @Sums[X * 3];
        for J := 0 to High(Across[X].Shares) do
        begin
          Share := Across[X].Shares[J] * Down[Y].Shares[I];
          if P[3] = 255 then
          begin
            Sum[0] := Sum[0] + Share * P[0];
            Sum[1] := Sum[1] + Share * P[1];
            Sum[2] := Sum[2] + Share * P[2];
          end
          else
          begin
            { What is clear counts as white, the way the picture is looked at. }
            Alpha := P[3] / 255;
            for C := 0 to 2 do
              Sum[C] := Sum[C] + Share * (P[C] * Alpha + 255 * (1 - Alpha));
          end;
          Inc(P, 4);
        end;
      end;
    for C := 0 to 2 do
    begin
      Dest := Result.Planes.Row(2 - C, Y);
      for X := 0 to Result.Width - 1 do
        Dest[X] := Sums[X * 3 + C];
    end;
  end;
end;

function HalfLook(const Look: TLook): TLook;
var
  C, X, Y, Right: Integer;
  Top, Bottom, Dest: PSingle;
begin
  Result := EmptyLook(Max(Look.Width div 2, 1), Max(Look.Height div 2, 1), Look.Scale / 2);
  for C := 0 to 2 do
    for Y := 0 to Result.Height - 1 do
    begin
      Top := Look.Planes.Row(C, Y * 2);
      Bottom := Look.Planes.Row(C, Min(Y * 2 + 1, Look.Height - 1));
      Dest := Result.Planes.Row(C, Y);
      for X := 0 to Result.Width - 1 do
      begin
        Right := Min(X * 2 + 1, Look.Width - 1);
        Dest[X] := (Top[X * 2] + Top[Right] + Bottom[X * 2] + Bottom[Right]) / 4;
      end;
    end;
end;

{ Two finds of one face, or one that lies mostly inside the other }
function IsSameFace(const A, B: TImageFace): Boolean;
var
  Shared, AreaA, AreaB: Single;
begin
  Shared := Max(Min(A.X + A.Width, B.X + B.Width) - Max(A.X, B.X), 0) *
    Max(Min(A.Y + A.Height, B.Y + B.Height) - Max(A.Y, B.Y), 0);
  AreaA := A.Width * A.Height;
  AreaB := B.Width * B.Height;
  Result := (Shared > 0.35 * (AreaA + AreaB - Shared)) or (Shared > 0.6 * Min(AreaA, AreaB));
end;

function FindFaces(const Picture: TBitmapData): TImageFaces;
var
  Longest, Side, I, J, Count: Integer;
  Look: TLook;
  Levels: TFaceLevels;
  All: TImageFaces;
  Face: TImageFace;
  IsKnown: Boolean;

  procedure Collect(const Level: TFaceLevel);
  var
    I, Places: Integer;
    Score, X, Y, W, H: Single;
  begin
    Places := Length(Level.IsFace);
    for I := 0 to Places - 1 do
    begin
      Score := Sqrt(Level.IsFace[I] * Level.IsThing[I]);
      if Score < Found then Continue;
      X := (I mod Level.Width + Level.Place.Data[I]) * Level.Stride;
      Y := (I div Level.Width + Level.Place.Data[Places + I]) * Level.Stride;
      W := Exp(Level.Place.Data[2 * Places + I]) * Level.Stride;
      H := Exp(Level.Place.Data[3 * Places + I]) * Level.Stride;
      Face.X := (X - W / 2) / Look.Scale;
      Face.Y := (Y - H / 2) / Look.Scale;
      Face.Width := W / Look.Scale;
      Face.Height := H / Look.Scale;
      Face.Score := Score;
      SetLength(All, Length(All) + 1);
      All[High(All)] := Face;
    end;
  end;

begin
  Longest := Max(Picture.Width, Picture.Height);
  Side := Min(Longest, Largest);
  if Longest < EnlargeTo then
    Side := Min(Longest * 2, EnlargeTo);
  Look := LookAt(Picture, Side / Longest);
  repeat
    Levels := RunFaceNet(Look.Planes);
    for I := 0 to 2 do
      Collect(Levels[I]);
    if Side div 2 < Smallest then Break;
    Side := Side div 2;
    Look := HalfLook(Look);
  until False;
  { The surest first. Equal ones keep their order. }
  for I := 1 to High(All) do
  begin
    Face := All[I];
    J := I;
    while (J > 0) and (All[J - 1].Score < Face.Score) do
    begin
      All[J] := All[J - 1];
      Dec(J);
    end;
    All[J] := Face;
  end;
  SetLength(Result, Length(All));
  Count := 0;
  for I := 0 to High(All) do
  begin
    IsKnown := False;
    for J := 0 to Count - 1 do
      IsKnown := IsKnown or IsSameFace(Result[J], All[I]);
    if not IsKnown then
    begin
      Result[Count] := All[I];
      Inc(Count);
    end;
  end;
  SetLength(Result, Count);
end;

initialization
  InitCriticalSection(NetLock);

finalization
  DoneCriticalSection(NetLock);
end.
