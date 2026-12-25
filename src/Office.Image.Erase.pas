{ Takes a small thing out of a photo and fills the place from what is around it. From erase.rs of
  packages/image-engine.

  The hole is filled so that every small patch in it looks like some patch outside (Wexler,
  Shechtman and Irani, "Space-Time Completion of Video", 2007), from a coarse copy up to the full
  size. The patches are found with the random search of Barnes et al., "PatchMatch", 2009. The
  random numbers are the same each time, because a step has to give the same picture again when it
  is redone. }
unit Office.Image.Erase;

{$mode delphi}{$H+}

interface

uses
  Office.Image.Bitmap, Office.Image.Filters;

{ Cover says for each point of Area how much of it goes, from 0 to 1. Width is about how wide the
  thing is across. }
procedure EraseThing(var B: TBitmapData; const Area: TImageRect; const Cover: TCoverage;
  Width: Double);

implementation

uses
  SysUtils, Math;

{$R-}{$Q-}

const
  { Patches are 7 by 7. }
  Reach = 3;
  { Coarse copies are made until the hole is about this thin. }
  Thin = 4;
  { How much of what is around is looked at, in widths of the hole }
  Around = 4;
  { How many patches the first guess compares for one point }
  Tries = 3000;

type
  TPoint4 = array[0..3] of Single;
  PPoint4 = ^TPoint4;
  TFlags = array of Boolean;
  TPlaces = array of Integer;

  TRandom = class
  private
    FSeed: LongWord;
  public
    constructor Create;
    function Below(Limit: LongWord): LongWord;
  end;

  TLevel = class
  public
    Width, Height: Integer;
    Px: array of TPoint4;
    { To be filled }
    Hole: TFlags;
    { The middles of patches that lie wholly outside the hole }
    Sources: TFlags;
    { The middles of patches that touch the hole, row by row }
    Targets: TPlaces;
    { How much the patch around a target counts: less the deeper it lies in the hole }
    Worth: TCoverage;
    { For each target the middle of the patch that it looks like, -1 elsewhere }
    Like: TPlaces;
    procedure Prepare;
    function HasSources: Boolean;
    function AllSources: TPlaces;
    { Half the size. Nil when nothing would be left to look at. }
    function Half: TLevel;
    procedure FillFromEdge(Random: TRandom);
    procedure Guess(Coarse: TLevel; Random: TRandom);
    { How different two patches are, without the points in Open. Counting stops above Most. }
    function Difference(T, S: Integer; Most: Single; Open: PBoolean): Single;
    procedure Search(Random: TRandom; Sweeps, Far: Integer);
    procedure Vote;
  end;

constructor TRandom.Create;
begin
  inherited Create;
  FSeed := $9E3779B9;
end;

function TRandom.Below(Limit: LongWord): LongWord;
begin
  FSeed := FSeed xor (FSeed shl 13);
  FSeed := FSeed xor (FSeed shr 17);
  FSeed := FSeed xor (FSeed shl 5);
  Result := FSeed mod Max(Limit, 1);
end;

{ TLevel }

procedure TLevel.Prepare;
const
  Deep = MaxInt div 2;
var
  Rows, Near: TFlags;
  Depth: TPlaces;
  I, J, X, Y, Count, A, B: Integer;
begin
  { Everything within reach of the hole, in a square }
  Count := Width * Height;
  SetLength(Rows, Count);
  SetLength(Near, Count);
  for I := 0 to Count - 1 do
    if Hole[I] then
    begin
      X := I mod Width;
      for J := I - Min(X, Reach) to I + Min(Width - 1 - X, Reach) do
        Rows[J] := True;
    end;
  for I := 0 to Count - 1 do
    if Rows[I] then
    begin
      Y := I div Width;
      for J := -Min(Y, Reach) to Min(Height - 1 - Y, Reach) do
        Near[I + J * Width] := True;
    end;
  { How many steps each point is from the outside }
  SetLength(Depth, Count);
  for I := 0 to Count - 1 do
    if Hole[I] then
    begin
      A := Deep;
      B := Deep;
      if I mod Width > 0 then
        A := Depth[I - 1];
      if I >= Width then
        B := Depth[I - Width];
      Depth[I] := Min(Deep, Min(A, B) + 1);
    end;
  for I := Count - 1 downto 0 do
  begin
    A := Deep;
    B := Deep;
    if I mod Width + 1 < Width then
      A := Depth[I + 1];
    if I div Width + 1 < Height then
      B := Depth[I + Width];
    Depth[I] := Min(Depth[I], Min(A, B) + 1);
  end;
  SetLength(Worth, Count);
  SetLength(Sources, Count);
  SetLength(Like, Count);
  SetLength(Targets, Count);
  J := 0;
  for I := 0 to Count - 1 do
  begin
    Worth[I] := IntPower(0.75, Min(Depth[I], 40));
    X := I mod Width;
    Y := I div Width;
    Sources[I] := not Near[I] and (X >= Reach) and (Y >= Reach) and (X + Reach < Width) and
      (Y + Reach < Height);
    Like[I] := -1;
    if Near[I] then
    begin
      Targets[J] := I;
      Inc(J);
    end;
  end;
  SetLength(Targets, J);
end;

function TLevel.HasSources: Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Sources) do
    if Sources[I] then Exit(True);
  Result := False;
end;

function TLevel.AllSources: TPlaces;
var
  I, N: Integer;
begin
  SetLength(Result, Length(Sources));
  N := 0;
  for I := 0 to High(Sources) do
    if Sources[I] then
    begin
      Result[N] := I;
      Inc(N);
    end;
  SetLength(Result, N);
end;

function TLevel.Half: TLevel;
var
  X, Y, At, To_, C: Integer;
begin
  if Min(Width div 2, Height div 2) < 4 * Reach then Exit(nil);
  Result := TLevel.Create;
  Result.Width := Width div 2;
  Result.Height := Height div 2;
  SetLength(Result.Px, Result.Width * Result.Height);
  SetLength(Result.Hole, Result.Width * Result.Height);
  for Y := 0 to Result.Height - 1 do
    for X := 0 to Result.Width - 1 do
    begin
      At := 2 * Y * Width + 2 * X;
      To_ := Y * Result.Width + X;
      Result.Hole[To_] := Hole[At] or Hole[At + 1] or Hole[At + Width] or Hole[At + Width + 1];
      for C := 0 to 3 do
        Result.Px[To_][C] := (Px[At][C] + Px[At + 1][C] + Px[At + Width][C] +
          Px[At + Width + 1][C]) / 4;
    end;
  Result.Prepare;
  if not Result.HasSources then
    FreeAndNil(Result);
end;

function TLevel.Difference(T, S: Integer; Most: Single; Open: PBoolean): Single;
var
  TX, TY, FromX, ToX, Y, I, Row: Integer;
  P, Q: PPoint4;
  Sum, D: Single;
begin
  TX := T mod Width;
  TY := T div Width;
  FromX := Max(TX - Reach, 0);
  ToX := Min(TX + Reach, Width - 1);
  Sum := 0;
  for Y := Max(TY - Reach, 0) to Min(TY + Reach, Height - 1) do
  begin
    Row := Y * Width + FromX;
    P := @Px[Row];
    { The patch around S lies wholly inside. }
    Q := @Px[S + Row - T];
    for I := 0 to ToX - FromX do
    begin
      if (Open = nil) or not Open[Row + I] then
      begin
        D := P[0] - Q[0];
        Sum := Sum + D * D;
        D := P[1] - Q[1];
        Sum := Sum + D * D;
        D := P[2] - Q[2];
        Sum := Sum + D * D;
        D := P[3] - Q[3];
        Sum := Sum + D * D;
      end;
      Inc(P);
      Inc(Q);
    end;
    if Sum > Most then Exit(Infinity);
  end;
  Result := Sum;
end;

{ The first guess, from the edge inwards: each point becomes the middle of the patch that fits best
  to what is known around it. Carrying the colors themselves inwards would leave a smear, and only
  the plainest patches look like a smear. }
procedure TLevel.FillFromEdge(Random: TRandom);
var
  List, Edge: TPlaces;
  Open: TFlags;
  I, N, T, X, Y, AX, AY, Count, First, Stride, S, Best, Compared: Integer;
  Least, D: Single;
  IsEdge: Boolean;
begin
  List := AllSources;
  Open := Copy(Hole);
  Compared := Min(Length(List), Tries);
  Stride := Length(List) div Compared;
  repeat
    SetLength(Edge, Length(Open));
    Count := 0;
    for I := 0 to High(Open) do
    begin
      if not Open[I] then Continue;
      X := I mod Width;
      Y := I div Width;
      IsEdge := False;
      for AY := Max(Y - 1, 0) to Min(Y + 1, Height - 1) do
        for AX := Max(X - 1, 0) to Min(X + 1, Width - 1) do
          if not Open[AY * Width + AX] then
            IsEdge := True;
      if IsEdge then
      begin
        Edge[Count] := I;
        Inc(Count);
      end;
    end;
    for I := 0 to Count - 1 do
    begin
      T := Edge[I];
      First := Random.Below(Length(List));
      Least := Infinity;
      Best := T;
      for N := 0 to Compared - 1 do
      begin
        S := List[(First + N * Stride) mod Length(List)];
        D := Difference(T, S, Least, @Open[0]);
        if D < Least then
        begin
          Least := D;
          Best := S;
        end;
      end;
      Px[T] := Px[Best];
    end;
    for I := 0 to Count - 1 do
      Open[Edge[I]] := False;
  until Count = 0;
end;

{ Takes over what the coarse copy found, or starts with any patch }
procedure TLevel.Guess(Coarse: TLevel; Random: TRandom);
var
  List: TPlaces;
  I, T, X, Y, S, Found: Integer;

  function CoarsePlace: Integer;
  begin
    Result := Min(Y div 2, Coarse.Height - 1) * Coarse.Width + Min(X div 2, Coarse.Width - 1);
  end;

begin
  List := AllSources;
  for I := 0 to High(Targets) do
  begin
    T := Targets[I];
    X := T mod Width;
    Y := T div Width;
    Found := -1;
    if Coarse <> nil then
    begin
      S := Coarse.Like[CoarsePlace];
      if S >= 0 then
      begin
        S := (2 * (S div Coarse.Width) + Y mod 2) * Width + 2 * (S mod Coarse.Width) + X mod 2;
        if (S < Length(Sources)) and Sources[S] then
          Found := S;
      end;
    end;
    if Found < 0 then
      Found := List[Random.Below(Length(List))];
    Like[T] := Found;
  end;
  if Coarse <> nil then
    for I := 0 to High(Hole) do
      if Hole[I] then
      begin
        X := I mod Width;
        Y := I div Width;
        Px[I] := Coarse.Px[CoarsePlace];
      end;
end;

{ Looks for a better patch for every target: next to what its neighbors found, and at random ever
  nearer to its own }
procedure TLevel.Search(Random: TRandom; Sweeps, Far: Integer);
var
  Sweep, N, T, Step, By, I, Best, Radius, Middle, X, Y: Integer;
  Least: Single;

  procedure Consider(S: Integer);
  var
    D: Single;
  begin
    if (S < 0) or (S > High(Sources)) or not Sources[S] then Exit;
    D := Difference(T, S, Least, nil);
    if D < Least then
    begin
      Least := D;
      Best := S;
    end;
  end;

  function Near(At, Limit: Integer): Integer;
  var
    Low: Integer;
  begin
    Low := Max(At - Radius, 0);
    Result := Low + Integer(Random.Below(Min(At + Radius, Limit - 1) - Low + 1));
  end;

begin
  for Sweep := 0 to Sweeps - 1 do
  begin
    Step := -1;
    if Odd(Sweep) then
      Step := 1;
    for N := 0 to High(Targets) do
    begin
      if Odd(Sweep) then
        T := Targets[High(Targets) - N]
      else
        T := Targets[N];
      Best := Like[T];
      Least := Difference(T, Best, Infinity, nil);
      for I := 0 to 1 do
      begin
        By := Step;
        if I = 1 then
          By := Step * Width;
        if (T + By >= 0) and (T + By < Length(Like)) and (Like[T + By] >= 0) then
          Consider(Like[T + By] - By);
      end;
      Radius := Min(Max(Width, Height), Min(Far, 1 shl 20));
      Middle := Like[T];
      while Radius >= 1 do
      begin
        X := Near(Middle mod Width, Width);
        Y := Near(Middle div Width, Height);
        Consider(Y * Width + X);
        Radius := Radius div 2;
      end;
      Like[T] := Best;
    end;
  end;
end;

procedure SortSingles(var List: TCoverage; L, R: Integer);
var
  I, J: Integer;
  Pivot, T: Single;
begin
  while L < R do
  begin
    I := L;
    J := R;
    Pivot := List[(L + R) div 2];
    repeat
      while List[I] < Pivot do Inc(I);
      while List[J] > Pivot do Dec(J);
      if I <= J then
      begin
        T := List[I];
        List[I] := List[J];
        List[J] := T;
        Inc(I);
        Dec(J);
      end;
    until I > J;
    SortSingles(List, L, J);
    L := I;
  end;
end;

{ Every point of the hole becomes what the patches over it say, the likelier ones more. }
procedure TLevel.Vote;
var
  Differences, Sorted, Weights: TCoverage;
  Sums: array of TPoint4;
  I, T, S, TX, TY, X, Y, C, At: Integer;
  Spread, Weight: Single;
begin
  SetLength(Differences, Length(Targets));
  for I := 0 to High(Targets) do
    Differences[I] := Difference(Targets[I], Like[Targets[I]], Infinity, nil);
  Sorted := Copy(Differences);
  SortSingles(Sorted, 0, High(Sorted));
  Spread := Max(Sorted[Length(Sorted) div 4], 1) / 2;
  SetLength(Sums, Length(Px));
  SetLength(Weights, Length(Px));
  for I := 0 to High(Targets) do
  begin
    T := Targets[I];
    S := Like[T];
    Weight := Max(Exp(-Differences[I] / Spread), 1E-6) * Worth[T];
    TX := T mod Width;
    TY := T div Width;
    for Y := Max(TY - Reach, 0) to Min(TY + Reach, Height - 1) do
      for X := Max(TX - Reach, 0) to Min(TX + Reach, Width - 1) do
      begin
        At := Y * Width + X;
        if not Hole[At] then Continue;
        for C := 0 to 3 do
          Sums[At][C] := Sums[At][C] + Px[S + At - T][C] * Weight;
        Weights[At] := Weights[At] + Weight;
      end;
  end;
  for I := 0 to High(Px) do
    if Weights[I] > 0 then
      for C := 0 to 3 do
        Px[I][C] := Sums[I][C] / Weights[I];
end;

procedure EraseThing(var B: TBitmapData; const Area: TImageRect; const Cover: TCoverage;
  Width: Double);
var
  Margin, I, C, At, Coarsest, Rounds, Sweeps, Far: Integer;
  Part: TImageRect;
  Levels: array of TLevel;
  Random: TRandom;
  Next: TLevel;
  Whole: TBitmapData;
  Thick: Double;
  Over: Single;
  P: PByte;

  function CoverAt(I: Integer): Single;
  var
    X, Y: Int64;
  begin
    X := I mod Part.Width + Part.X - Area.X;
    Y := I div Part.Width + Part.Y - Area.Y;
    if (X < 0) or (Y < 0) or (X >= Area.Width) or (Y >= Area.Height) then
      Result := 0
    else
      Result := Cover[Y * Area.Width + X];
  end;

begin
  Margin := Trunc(EnsureRange(Width * Around, 48, 320));
  Part.X := Max(Area.X - Margin, 0);
  Part.Y := Max(Area.Y - Margin, 0);
  Part.Width := Min(Area.X + Area.Width + Margin, B.Width) - Part.X;
  Part.Height := Min(Area.Y + Area.Height + Margin, B.Height) - Part.Y;
  Whole := CopyArea(B, Part);
  Random := TRandom.Create;
  try
    SetLength(Levels, 1);
    Levels[0] := TLevel.Create;
    Levels[0].Width := Whole.Width;
    Levels[0].Height := Whole.Height;
    SetLength(Levels[0].Px, Whole.Width * Whole.Height);
    SetLength(Levels[0].Hole, Length(Levels[0].Px));
    for I := 0 to High(Levels[0].Px) do
    begin
      for C := 0 to 3 do
        Levels[0].Px[I][C] := Whole.Px[I * 4 + C];
      Levels[0].Hole[I] := CoverAt(I) > 0;
    end;
    Levels[0].Prepare;
    if Levels[0].Targets = nil then Exit;
    if not Levels[0].HasSources then
      raise EImageError.Create(ieOutOfRange,
        'there is nothing around the place to fill it from; make it smaller');
    Thick := Width;
    while Thick > Thin do
    begin
      Next := Levels[High(Levels)].Half;
      if Next = nil then Break;
      SetLength(Levels, Length(Levels) + 1);
      Levels[High(Levels)] := Next;
      Thick := Thick / 2;
    end;
    Coarsest := High(Levels);
    Levels[Coarsest].FillFromEdge(Random);
    Levels[Coarsest].Guess(nil, Random);
    for At := Coarsest downto 0 do
    begin
      { The coarse copies are cheap and decide what goes where. The last ones only sharpen it. }
      if At = Coarsest then
      begin
        Rounds := 10;
        Sweeps := 4;
        Far := MaxInt;
      end
      else
      begin
        Rounds := EnsureRange(At, 1, 5);
        Sweeps := 2;
        Far := 16;
      end;
      for I := 1 to Rounds do
      begin
        Levels[At].Search(Random, Sweeps, Far);
        Levels[At].Vote;
      end;
      if At > 0 then
        Levels[At - 1].Guess(Levels[At], Random);
    end;
    for I := 0 to High(Levels[0].Px) do
    begin
      Over := CoverAt(I);
      if Over <= 0 then Continue;
      P := @Whole.Px[I * 4];
      for C := 0 to 3 do
        P[C] := ClampByte(P[C] * (1 - Over) + Levels[0].Px[I][C] * Over + 0.5);
    end;
    Paste(B, Whole, Part.X, Part.Y);
  finally
    Random.Free;
    for I := 0 to High(Levels) do
      Levels[I].Free;
  end;
end;

end.
