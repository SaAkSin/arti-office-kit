{ Draws paths into a picture in memory: filled and stroked with smooth edges, cut by clips and by
  soft masks, mixed as PDF files ask for it. Nothing of the system is used, so that a page looks
  the same everywhere. }
unit Office.Pdf.Raster;

{$mode delphi}{$H+}{$modeswitch advancedrecords}
{$inline on}

interface

uses
  SysUtils;

type
  { x' = A x + C y + E and y' = B x + D y + F }
  TPdfMatrix = record
    A, B, C, D, E, F: Double;
    { What is done first is this one, and then Other. }
    function Times(const Other: TPdfMatrix): TPdfMatrix;
    procedure Apply(X, Y: Double; out X2, Y2: Double); inline;
    function Inverse: TPdfMatrix;
    function Det: Double; inline;
    { How much larger a length becomes, on average }
    function Scale: Double;
  end;

  TPathVerb = (pvMove, pvLine, pvCurve, pvClose);

  TPdfPath = record
    Verbs: array of TPathVerb;
    Points: array of Double;
    VerbCount, PointCount: Integer;
    procedure Clear;
    procedure Move(X, Y: Double);
    procedure Line(X, Y: Double);
    procedure Curve(X1, Y1, X2, Y2, X3, Y3: Double);
    { With one point for the curve, as in TrueType }
    procedure Bend(X1, Y1, X2, Y2: Double);
    procedure Close;
    procedure Rect(X, Y, W, H: Double);
    procedure Ellipse(CX, CY, RX, RY: Double);
    procedure Append(const Other: TPdfPath; const M: TPdfMatrix);
    { The last point }
    function LastX: Double;
    function LastY: Double;
    function IsEmpty: Boolean;
    { False when there are no points }
    function Bounds(const M: TPdfMatrix; out X1, Y1, X2, Y2: Double): Boolean;
    { Whether all of it is one upright rectangle }
    function IsRect(out X1, Y1, X2, Y2: Double): Boolean;
  private
    procedure Add(Verb: TPathVerb; Count: Integer);
  end;

  { Red is the lowest byte, and the highest one says how opaque it is. The colors are multiplied by
    that. }
  TRgba = LongWord;
  PRgba = ^TRgba;
  TRgbaArray = array of TRgba;

  { What may be drawn on. Cover is nil when it is all of the rectangle. }
  TPdfClip = record
    X1, Y1, X2, Y2: Integer;
    Cover: TBytes;
    function IsEmpty: Boolean;
  end;

  TBlendMode = (bmNormal, bmMultiply, bmScreen, bmOverlay, bmDarken, bmLighten, bmDodge, bmBurn,
    bmHardLight, bmSoftLight, bmDifference, bmExclusion, bmHue, bmSaturation, bmColor,
    bmLuminosity);

  { Where the colors come from when it is not one alone }
  TPdfPaint = class
  public
    { Colors for the points from X on in a row, multiplied by how opaque they are }
    procedure Row(X, Y, Count: Integer; Dest: PRgba); virtual; abstract;
  end;

  TPdfPen = record
    Width, Miter, Phase: Double;
    { 0 is flat or a point, 1 is round, and 2 is square or cut off. }
    Cap, Join: Integer;
    Dash: array of Double;
  end;

  TPdfSurface = class
  private
    FAccum: array of Single;
    FMin, FMax: array of Integer;
    FTop, FBottom: Integer;
    { The clip for the lines that are added }
    FLeft, FRight, FUp, FDown: Integer;
    FRow: TBytes;
    FColors: TRgbaArray;
    procedure AddLine(X1, Y1, X2, Y2: Double);
    procedure AddPart(X1, Y1, X2, Y2: Double);
    procedure AddPath(const Path: TPdfPath; const M: TPdfMatrix);
    procedure AddStroke(const Path: TPdfPath; const Pen: TPdfPen; const M: TPdfMatrix);
    procedure BeginArea(const Clip: TPdfClip);
    { The covers of one row in FRow, and clears it }
    function TakeRow(Y: Integer; EvenOdd: Boolean; out X1, X2: Integer): Boolean;
    procedure Paint(const Clip: TPdfClip; const Mask: TBytes; EvenOdd: Boolean; Color: TRgba;
      Source: TPdfPaint; Alpha: Integer; Mode: TBlendMode);
    procedure MixRow(X, Y, Count: Integer; Covers: PByte; Color: TRgba; Colors: PRgba;
      Mode: TBlendMode);
  public
    Width, Height: Integer;
    Pixels: TRgbaArray;
    constructor Create(AWidth, AHeight: Integer);
    procedure Clear(Color: TRgba);
    function FullClip: TPdfClip;
    { Color or Source, whichever is given. Alpha goes up to 255. Mask has a byte for each point. }
    procedure Fill(const Path: TPdfPath; const M: TPdfMatrix; EvenOdd: Boolean;
      const Clip: TPdfClip; const Mask: TBytes; Color: TRgba; Source: TPdfPaint; Alpha: Integer;
      Mode: TBlendMode);
    procedure Stroke(const Path: TPdfPath; const Pen: TPdfPen; const M: TPdfMatrix;
      const Clip: TPdfClip; const Mask: TBytes; Color: TRgba; Source: TPdfPaint; Alpha: Integer;
      Mode: TBlendMode);
    { All points of the clip }
    procedure FillClip(const Clip: TPdfClip; const Mask: TBytes; Color: TRgba;
      Source: TPdfPaint; Alpha: Integer; Mode: TBlendMode);
    function ClipWith(const Clip: TPdfClip; const Path: TPdfPath; const M: TPdfMatrix;
      EvenOdd: Boolean): TPdfClip;
    { Another surface of the same size over this one }
    procedure DrawSurface(Other: TPdfSurface; const Clip: TPdfClip; const Mask: TBytes;
      Alpha: Integer; Mode: TBlendMode);
  end;

const
  UnitMatrix: TPdfMatrix = (A: 1; B: 0; C: 0; D: 1; E: 0; F: 0);

function Matrix(A, B, C, D, E, F: Double): TPdfMatrix;
{ From parts between 0 and 1 }
function Rgba(R, G, B: Double; A: Double = 1): TRgba;
function RgbaBytes(R, G, B, A: Integer): TRgba; inline;
function Div255(Value: Integer): Integer; inline;

implementation

uses
  Math;

{$R-}{$Q-}

function Matrix(A, B, C, D, E, F: Double): TPdfMatrix;
begin
  Result.A := A;
  Result.B := B;
  Result.C := C;
  Result.D := D;
  Result.E := E;
  Result.F := F;
end;

function TPdfMatrix.Times(const Other: TPdfMatrix): TPdfMatrix;
begin
  Result.A := A * Other.A + B * Other.C;
  Result.B := A * Other.B + B * Other.D;
  Result.C := C * Other.A + D * Other.C;
  Result.D := C * Other.B + D * Other.D;
  Result.E := E * Other.A + F * Other.C + Other.E;
  Result.F := E * Other.B + F * Other.D + Other.F;
end;

procedure TPdfMatrix.Apply(X, Y: Double; out X2, Y2: Double);
begin
  X2 := A * X + C * Y + E;
  Y2 := B * X + D * Y + F;
end;

function TPdfMatrix.Det: Double;
begin
  Result := A * D - B * C;
end;

function TPdfMatrix.Scale: Double;
begin
  Result := Sqrt(Abs(Det));
end;

function TPdfMatrix.Inverse: TPdfMatrix;
var
  T: Double;
begin
  T := Det;
  if Abs(T) < 1E-14 then Exit(UnitMatrix);
  Result.A := D / T;
  Result.B := -B / T;
  Result.C := -C / T;
  Result.D := A / T;
  Result.E := (C * F - D * E) / T;
  Result.F := (B * E - A * F) / T;
end;

function Div255(Value: Integer): Integer;
begin
  Value := Value + 128;
  Result := (Value + Value shr 8) shr 8;
end;

function RgbaBytes(R, G, B, A: Integer): TRgba;
begin
  Result := LongWord(R) or LongWord(G) shl 8 or LongWord(B) shl 16 or LongWord(A) shl 24;
end;

function Rgba(R, G, B, A: Double): TRgba;
begin
  A := EnsureRange(A, 0, 1);
  Result := RgbaBytes(Round(EnsureRange(R, 0, 1) * A * 255), Round(EnsureRange(G, 0, 1) * A * 255),
    Round(EnsureRange(B, 0, 1) * A * 255), Round(A * 255));
end;

{ TPdfPath }

procedure TPdfPath.Clear;
begin
  VerbCount := 0;
  PointCount := 0;
end;

procedure TPdfPath.Add(Verb: TPathVerb; Count: Integer);
begin
  if VerbCount = Length(Verbs) then
    SetLength(Verbs, VerbCount * 2 + 8);
  Verbs[VerbCount] := Verb;
  Inc(VerbCount);
  if PointCount + Count > Length(Points) then
    SetLength(Points, PointCount * 2 + 24);
end;

procedure TPdfPath.Move(X, Y: Double);
begin
  Add(pvMove, 2);
  Points[PointCount] := X;
  Points[PointCount + 1] := Y;
  Inc(PointCount, 2);
end;

procedure TPdfPath.Line(X, Y: Double);
begin
  if VerbCount = 0 then
  begin
    Move(X, Y);
    Exit;
  end;
  Add(pvLine, 2);
  Points[PointCount] := X;
  Points[PointCount + 1] := Y;
  Inc(PointCount, 2);
end;

procedure TPdfPath.Curve(X1, Y1, X2, Y2, X3, Y3: Double);
begin
  if VerbCount = 0 then
    Move(X1, Y1);
  Add(pvCurve, 6);
  Points[PointCount] := X1;
  Points[PointCount + 1] := Y1;
  Points[PointCount + 2] := X2;
  Points[PointCount + 3] := Y2;
  Points[PointCount + 4] := X3;
  Points[PointCount + 5] := Y3;
  Inc(PointCount, 6);
end;

procedure TPdfPath.Bend(X1, Y1, X2, Y2: Double);
var
  X, Y: Double;
begin
  X := LastX;
  Y := LastY;
  Curve(X + (X1 - X) * 2 / 3, Y + (Y1 - Y) * 2 / 3, X2 + (X1 - X2) * 2 / 3,
    Y2 + (Y1 - Y2) * 2 / 3, X2, Y2);
end;

procedure TPdfPath.Close;
begin
  if (VerbCount > 0) and (Verbs[VerbCount - 1] <> pvClose) then
    Add(pvClose, 0);
end;

procedure TPdfPath.Rect(X, Y, W, H: Double);
begin
  Move(X, Y);
  Line(X + W, Y);
  Line(X + W, Y + H);
  Line(X, Y + H);
  Close;
end;

procedure TPdfPath.Ellipse(CX, CY, RX, RY: Double);
const
  K = 0.5522847498;
begin
  Move(CX + RX, CY);
  Curve(CX + RX, CY + RY * K, CX + RX * K, CY + RY, CX, CY + RY);
  Curve(CX - RX * K, CY + RY, CX - RX, CY + RY * K, CX - RX, CY);
  Curve(CX - RX, CY - RY * K, CX - RX * K, CY - RY, CX, CY - RY);
  Curve(CX + RX * K, CY - RY, CX + RX, CY - RY * K, CX + RX, CY);
  Close;
end;

function TPdfPath.LastX: Double;
begin
  Result := 0;
  if PointCount > 0 then
    Result := Points[PointCount - 2];
end;

function TPdfPath.LastY: Double;
begin
  Result := 0;
  if PointCount > 0 then
    Result := Points[PointCount - 1];
end;

function TPdfPath.IsEmpty: Boolean;
begin
  Result := PointCount = 0;
end;

procedure TPdfPath.Append(const Other: TPdfPath; const M: TPdfMatrix);
var
  I, First: Integer;
begin
  First := VerbCount;
  if VerbCount + Other.VerbCount > Length(Verbs) then
    SetLength(Verbs, VerbCount * 2 + Other.VerbCount);
  for I := 0 to Other.VerbCount - 1 do
    Verbs[First + I] := Other.Verbs[I];
  Inc(VerbCount, Other.VerbCount);
  First := PointCount;
  if PointCount + Other.PointCount > Length(Points) then
    SetLength(Points, PointCount * 2 + Other.PointCount);
  for I := 0 to Other.PointCount div 2 - 1 do
    M.Apply(Other.Points[2 * I], Other.Points[2 * I + 1], Points[First + 2 * I],
      Points[First + 2 * I + 1]);
  Inc(PointCount, Other.PointCount);
end;

function TPdfPath.Bounds(const M: TPdfMatrix; out X1, Y1, X2, Y2: Double): Boolean;
var
  I: Integer;
  X, Y: Double;
begin
  X1 := 0;
  Y1 := 0;
  X2 := 0;
  Y2 := 0;
  Result := PointCount > 0;
  for I := 0 to PointCount div 2 - 1 do
  begin
    M.Apply(Points[2 * I], Points[2 * I + 1], X, Y);
    if I = 0 then
    begin
      X1 := X;
      X2 := X;
      Y1 := Y;
      Y2 := Y;
    end
    else
    begin
      X1 := Min(X1, X);
      X2 := Max(X2, X);
      Y1 := Min(Y1, Y);
      Y2 := Max(Y2, Y);
    end;
  end;
end;

function TPdfPath.IsRect(out X1, Y1, X2, Y2: Double): Boolean;
var
  I, N: Integer;
begin
  Result := False;
  X1 := 0;
  Y1 := 0;
  X2 := 0;
  Y2 := 0;
  N := PointCount div 2;
  if not (N in [4, 5]) or (Verbs[0] <> pvMove) then Exit;
  for I := 1 to VerbCount - 1 do
    if not (Verbs[I] in [pvLine, pvClose]) then Exit;
  if (N = 5) and ((Abs(Points[8] - Points[0]) > 1E-6) or (Abs(Points[9] - Points[1]) > 1E-6)) then
    Exit;
  if not ((Points[0] = Points[2]) and (Points[3] = Points[5]) and (Points[4] = Points[6]) and
    (Points[7] = Points[1]) or (Points[1] = Points[3]) and (Points[2] = Points[4]) and
    (Points[5] = Points[7]) and (Points[6] = Points[0])) then Exit;
  X1 := Min(Points[0], Points[4]);
  X2 := Max(Points[0], Points[4]);
  Y1 := Min(Points[1], Points[5]);
  Y2 := Max(Points[1], Points[5]);
  Result := True;
end;

function TPdfClip.IsEmpty: Boolean;
begin
  Result := (X2 <= X1) or (Y2 <= Y1);
end;

{ TPdfSurface }

constructor TPdfSurface.Create(AWidth, AHeight: Integer);
begin
  inherited Create;
  Width := Max(AWidth, 1);
  Height := Max(AHeight, 1);
  SetLength(Pixels, Width * Height);
  SetLength(FMin, Height);
  SetLength(FMax, Height);
  SetLength(FRow, Width + 2);
  SetLength(FColors, Width + 2);
end;

procedure TPdfSurface.Clear(Color: TRgba);
begin
  FillDWord(Pixels[0], Length(Pixels), Color);
end;

function TPdfSurface.FullClip: TPdfClip;
begin
  Result.X1 := 0;
  Result.Y1 := 0;
  Result.X2 := Width;
  Result.Y2 := Height;
  Result.Cover := nil;
end;

procedure TPdfSurface.BeginArea(const Clip: TPdfClip);
var
  Y: Integer;
begin
  if FAccum = nil then
    SetLength(FAccum, (Width + 2) * Height);
  FLeft := Clip.X1;
  FRight := Clip.X2;
  FUp := Clip.Y1;
  FDown := Clip.Y2;
  FTop := FDown;
  FBottom := FUp;
  for Y := FUp to FDown - 1 do
  begin
    FMin[Y] := MaxInt;
    FMax[Y] := -1;
  end;
end;

{ A line that lies between the left and the right end }
procedure TPdfSurface.AddPart(X1, Y1, X2, Y2: Double);
var
  Dir, DX, X, XNext, DY, D, XA, XB, S, X0Floor, X0F, A0, X1F, AM, A: Double;
  Y, X0I, X1I, I, Base: Integer;
begin
  if Y1 = Y2 then Exit;
  Dir := 1;
  if Y1 > Y2 then
  begin
    Dir := -1;
    D := X1; X1 := X2; X2 := D;
    D := Y1; Y1 := Y2; Y2 := D;
  end;
  if (Y2 <= FUp) or (Y1 >= FDown) then Exit;
  DX := (X2 - X1) / (Y2 - Y1);
  X := X1;
  if Y1 < FUp then
  begin
    X := X + (FUp - Y1) * DX;
    Y1 := FUp;
  end;
  if Y2 > FDown then
    Y2 := FDown;
  Y := Trunc(Y1);
  if Y < FTop then
    FTop := Y;
  while Y < Y2 do
  begin
    DY := Min(Y + 1, Y2) - Max(Y, Y1);
    XNext := EnsureRange(X + DX * DY, FLeft, FRight);
    D := DY * Dir;
    if X < XNext then
    begin
      XA := X;
      XB := XNext;
    end
    else
    begin
      XA := XNext;
      XB := X;
    end;
    X0I := Trunc(XA);
    X0Floor := X0I;
    X1I := Ceil(XB);
    Base := Y * (Width + 2);
    if X0I < FMin[Y] then
      FMin[Y] := X0I;
    if X1I <= X0I + 1 then
    begin
      { All of it is in one point. }
      XA := (X + XNext) * 0.5 - X0Floor;
      FAccum[Base + X0I] := FAccum[Base + X0I] + D * (1 - XA);
      FAccum[Base + X0I + 1] := FAccum[Base + X0I + 1] + D * XA;
      if X0I + 1 > FMax[Y] then
        FMax[Y] := X0I + 1;
    end
    else
    begin
      S := 1 / (XB - XA);
      X0F := XA - X0Floor;
      A0 := 0.5 * S * (1 - X0F) * (1 - X0F);
      X1F := XB - X1I + 1;
      AM := 0.5 * S * X1F * X1F;
      FAccum[Base + X0I] := FAccum[Base + X0I] + D * A0;
      if X1I = X0I + 2 then
        FAccum[Base + X0I + 1] := FAccum[Base + X0I + 1] + D * (1 - A0 - AM)
      else
      begin
        A := S * (1.5 - X0F);
        FAccum[Base + X0I + 1] := FAccum[Base + X0I + 1] + D * (A - A0);
        for I := X0I + 2 to X1I - 2 do
          FAccum[Base + I] := FAccum[Base + I] + D * S;
        A := A + (X1I - X0I - 3) * S;
        FAccum[Base + X1I - 1] := FAccum[Base + X1I - 1] + D * (1 - A - AM);
      end;
      FAccum[Base + X1I] := FAccum[Base + X1I] + D * AM;
      if X1I > FMax[Y] then
        FMax[Y] := X1I;
    end;
    X := XNext;
    if Y >= FBottom then
      FBottom := Y + 1;
    Inc(Y);
  end;
end;

procedure TPdfSurface.AddLine(X1, Y1, X2, Y2: Double);

  { The rest is on one side of the end at Edge, which it crosses once at most. }
  procedure Cut(Edge: Double; IsLeft: Boolean; var XA, YA, XB, YB: Double);
  var
    Y: Double;
    OutA, OutB: Boolean;
  begin
    if IsLeft then
    begin
      OutA := XA < Edge;
      OutB := XB < Edge;
    end
    else
    begin
      OutA := XA > Edge;
      OutB := XB > Edge;
    end;
    if not OutA and not OutB then Exit;
    if OutA and OutB then
    begin
      AddPart(Edge, YA, Edge, YB);
      YA := YB;
      XA := Edge;
      XB := Edge;
      Exit;
    end;
    Y := YA + (Edge - XA) * (YB - YA) / (XB - XA);
    if OutA then
    begin
      AddPart(Edge, YA, Edge, Y);
      XA := Edge;
      YA := Y;
    end
    else
    begin
      AddPart(Edge, Y, Edge, YB);
      XB := Edge;
      YB := Y;
    end;
  end;

begin
  if IsNan(X1) or IsNan(Y1) or IsNan(X2) or IsNan(Y2) then Exit;
  { Far away places would lose the exact ones. }
  X1 := EnsureRange(X1, -1E7, 1E7);
  Y1 := EnsureRange(Y1, -1E7, 1E7);
  X2 := EnsureRange(X2, -1E7, 1E7);
  Y2 := EnsureRange(Y2, -1E7, 1E7);
  if (Y1 <= FUp) and (Y2 <= FUp) or (Y1 >= FDown) and (Y2 >= FDown) or (Y1 = Y2) then Exit;
  if (X1 >= FRight) and (X2 >= FRight) then Exit;
  Cut(FLeft, True, X1, Y1, X2, Y2);
  Cut(FRight, False, X1, Y1, X2, Y2);
  if Y1 <> Y2 then
    AddPart(X1, Y1, X2, Y2);
end;

{ How many lines stand for a curve }
function CurveSteps(X0, Y0, X1, Y1, X2, Y2, X3, Y3: Double): Integer; inline;
var
  D: Double;
begin
  D := Max(Sqr(X0 - 2 * X1 + X2) + Sqr(Y0 - 2 * Y1 + Y2),
    Sqr(X1 - 2 * X2 + X3) + Sqr(Y1 - 2 * Y2 + Y3));
  if not (D < 1E12) then Exit(64);
  Result := EnsureRange(Ceil(Sqrt(Sqrt(D) * 0.75 / 0.15)), 1, 64);
end;

procedure TPdfSurface.AddPath(const Path: TPdfPath; const M: TPdfMatrix);
var
  I, P, K, Steps: Integer;
  X, Y, SX, SY, X1, Y1, X2, Y2, X3, Y3, NX, NY, PX, PY, T, U: Double;
begin
  P := 0;
  X := 0;
  Y := 0;
  SX := 0;
  SY := 0;
  for I := 0 to Path.VerbCount - 1 do
    case Path.Verbs[I] of
      pvMove:
        begin
          AddLine(X, Y, SX, SY);
          M.Apply(Path.Points[P], Path.Points[P + 1], X, Y);
          SX := X;
          SY := Y;
          Inc(P, 2);
        end;
      pvLine:
        begin
          M.Apply(Path.Points[P], Path.Points[P + 1], X1, Y1);
          AddLine(X, Y, X1, Y1);
          X := X1;
          Y := Y1;
          Inc(P, 2);
        end;
      pvCurve:
        begin
          M.Apply(Path.Points[P], Path.Points[P + 1], X1, Y1);
          M.Apply(Path.Points[P + 2], Path.Points[P + 3], X2, Y2);
          M.Apply(Path.Points[P + 4], Path.Points[P + 5], X3, Y3);
          Steps := CurveSteps(X, Y, X1, Y1, X2, Y2, X3, Y3);
          NX := X;
          NY := Y;
          for K := 1 to Steps do
          begin
            T := K / Steps;
            U := 1 - T;
            PX := U * U * U * X + 3 * U * U * T * X1 + 3 * U * T * T * X2 + T * T * T * X3;
            PY := U * U * U * Y + 3 * U * U * T * Y1 + 3 * U * T * T * Y2 + T * T * T * Y3;
            AddLine(NX, NY, PX, PY);
            NX := PX;
            NY := PY;
          end;
          X := NX;
          Y := NY;
          Inc(P, 6);
        end;
      pvClose:
        begin
          AddLine(X, Y, SX, SY);
          X := SX;
          Y := SY;
        end;
    end;
  AddLine(X, Y, SX, SY);
end;

type
  TDots = array of record
    X, Y: Double;
  end;

procedure TPdfSurface.AddStroke(const Path: TPdfPath; const Pen: TPdfPen; const M: TPdfMatrix);
var
  Half, Flat: Double;
  Dots: TDots;
  Count: Integer;
  RoundSteps: Integer;
  Turned: Boolean;

  { A shape without holes, always the same way round }
  procedure Shape(const P: array of Double);
  var
    K, N, A, B: Integer;
    Q: array[0..15] of Double;
  begin
    N := Length(P) div 2;
    for K := 0 to N - 1 do
      M.Apply(P[2 * K], P[2 * K + 1], Q[2 * K], Q[2 * K + 1]);
    Flat := 0;
    for K := 0 to N - 1 do
    begin
      A := K;
      B := (K + 1) mod N;
      Flat := Flat + Q[2 * A] * Q[2 * B + 1] - Q[2 * B] * Q[2 * A + 1];
    end;
    for K := 0 to N - 1 do
    begin
      A := K;
      B := (K + 1) mod N;
      if Flat >= 0 then
        AddLine(Q[2 * A], Q[2 * A + 1], Q[2 * B], Q[2 * B + 1])
      else
        AddLine(Q[2 * B], Q[2 * B + 1], Q[2 * A], Q[2 * A + 1]);
    end;
  end;

  procedure Disc(X, Y: Double);
  var
    K: Integer;
    A, AX, AY, BX, BY, FX, FY: Double;
  begin
    M.Apply(X + Half, Y, AX, AY);
    FX := AX;
    FY := AY;
    for K := 1 to RoundSteps do
    begin
      if K = RoundSteps then
      begin
        BX := FX;
        BY := FY;
      end
      else
      begin
        A := K * 2 * Pi / RoundSteps;
        M.Apply(X + Half * Cos(A), Y + Half * Sin(A), BX, BY);
      end;
      if Turned then
        AddLine(BX, BY, AX, AY)
      else
        AddLine(AX, AY, BX, BY);
      AX := BX;
      AY := BY;
    end;
  end;

  procedure Join(const DX1, DY1, DX2, DY2, X, Y: Double);
  var
    Cross, Dot, NX1, NY1, NX2, NY2, K, L: Double;
  begin
    Cross := DX1 * DY2 - DY1 * DX2;
    Dot := DX1 * DX2 + DY1 * DY2;
    if (Abs(Cross) < 1E-9) and (Dot > 0) then Exit;
    if Pen.Join = 1 then
    begin
      Disc(X, Y);
      Exit;
    end;
    { The outer side }
    K := Half;
    if Cross > 0 then
      K := -Half;
    NX1 := X - DY1 * K;
    NY1 := Y + DX1 * K;
    NX2 := X - DY2 * K;
    NY2 := Y + DX2 * K;
    { How far the point goes, for half of the width }
    L := (1 + Dot) / 2;
    if (Pen.Join = 0) and (L > 1E-9) and (1 / Sqrt(L) <= Pen.Miter) then
    begin
      L := 1 / (1 + Dot);
      Shape([X, Y, NX1, NY1, X + ((NX1 - X) + (NX2 - X)) * L, Y + ((NY1 - Y) + (NY2 - Y)) * L,
        NX2, NY2]);
    end
    else
      Shape([X, Y, NX1, NY1, NX2, NY2]);
  end;

  { One line of dots, closed or with ends }
  procedure Trace(const P: TDots; N: Integer; Closed: Boolean);
  var
    K, L, First, Last: Integer;
    DX, DY, Len, X1, Y1, X2, Y2: Double;
    DirX, DirY: array of Double;
    Q: TDots;
  begin
    { Dots at the same place have no direction. }
    SetLength(Q, N);
    L := 0;
    for K := 0 to N - 1 do
      if (L = 0) or (Abs(P[K].X - Q[L - 1].X) > 1E-9) or (Abs(P[K].Y - Q[L - 1].Y) > 1E-9) then
      begin
        Q[L] := P[K];
        Inc(L);
      end;
    if Closed and (L > 1) and (Abs(Q[0].X - Q[L - 1].X) < 1E-9) and
      (Abs(Q[0].Y - Q[L - 1].Y) < 1E-9) then
      Dec(L);
    N := L;
    if N = 0 then Exit;
    if N = 1 then
    begin
      if Pen.Cap = 1 then
        Disc(Q[0].X, Q[0].Y)
      else if Pen.Cap = 2 then
        Shape([Q[0].X - Half, Q[0].Y - Half, Q[0].X + Half, Q[0].Y - Half, Q[0].X + Half,
          Q[0].Y + Half, Q[0].X - Half, Q[0].Y + Half]);
      Exit;
    end;
    if N = 2 then
      Closed := False;
    Last := N - 2;
    if Closed then
      Last := N - 1;
    SetLength(DirX, N);
    SetLength(DirY, N);
    for K := 0 to Last do
    begin
      DX := Q[(K + 1) mod N].X - Q[K].X;
      DY := Q[(K + 1) mod N].Y - Q[K].Y;
      Len := Sqrt(DX * DX + DY * DY);
      DirX[K] := DX / Len;
      DirY[K] := DY / Len;
      X1 := Q[K].X;
      Y1 := Q[K].Y;
      X2 := Q[(K + 1) mod N].X;
      Y2 := Q[(K + 1) mod N].Y;
      if not Closed and (Pen.Cap = 2) then
      begin
        if K = 0 then
        begin
          X1 := X1 - DirX[K] * Half;
          Y1 := Y1 - DirY[K] * Half;
        end;
        if K = Last then
        begin
          X2 := X2 + DirX[K] * Half;
          Y2 := Y2 + DirY[K] * Half;
        end;
      end;
      DX := -DirY[K] * Half;
      DY := DirX[K] * Half;
      Shape([X1 + DX, Y1 + DY, X2 + DX, Y2 + DY, X2 - DX, Y2 - DY, X1 - DX, Y1 - DY]);
    end;
    First := 1;
    if Closed then
      First := 0;
    for K := First to Last do
      Join(DirX[(K + N - 1) mod N], DirY[(K + N - 1) mod N], DirX[K], DirY[K], Q[K].X, Q[K].Y);
    if not Closed and (Pen.Cap = 1) then
    begin
      Disc(Q[0].X, Q[0].Y);
      Disc(Q[N - 1].X, Q[N - 1].Y);
    end;
  end;

  procedure Emit(Closed: Boolean);
  var
    K, Index, N: Integer;
    Rest, Len, At, Total, X, Y: Double;
    IsOn: Boolean;
    Part: TDots;

    procedure Put(PX, PY: Double);
    begin
      if N = Length(Part) then
        SetLength(Part, N * 2 + 8);
      Part[N].X := PX;
      Part[N].Y := PY;
      Inc(N);
    end;

  begin
    if Count = 0 then Exit;
    Total := 0;
    for K := 0 to High(Pen.Dash) do
      Total := Total + Pen.Dash[K];
    if not (Total * M.Scale > 0.1) then
    begin
      Trace(Dots, Count, Closed);
      Exit;
    end;
    if Closed then
    begin
      SetLength(Dots, Count + 1);
      Dots[Count] := Dots[0];
      Inc(Count);
    end;
    At := Pen.Phase;
    if At < 0 then
      At := At + Total * 2 * Ceil(-At / (Total * 2));
    At := At - Int(At / (Total * 2)) * Total * 2;
    Index := 0;
    while At >= Pen.Dash[Index mod Length(Pen.Dash)] do
    begin
      At := At - Pen.Dash[Index mod Length(Pen.Dash)];
      Inc(Index);
      if Index > 10000 then Break;
    end;
    IsOn := not Odd(Index);
    Rest := Pen.Dash[Index mod Length(Pen.Dash)] - At;
    N := 0;
    Part := nil;
    if IsOn then
      Put(Dots[0].X, Dots[0].Y);
    for K := 0 to Count - 2 do
    begin
      Len := Sqrt(Sqr(Dots[K + 1].X - Dots[K].X) + Sqr(Dots[K + 1].Y - Dots[K].Y));
      if Len = 0 then Continue;
      At := 0;
      while Len - At > Rest do
      begin
        At := At + Rest;
        X := Dots[K].X + (Dots[K + 1].X - Dots[K].X) * At / Len;
        Y := Dots[K].Y + (Dots[K + 1].Y - Dots[K].Y) * At / Len;
        if IsOn then
        begin
          Put(X, Y);
          { A part without a length still has its direction, for round and square ends. }
          Trace(Part, N, False);
          N := 0;
        end
        else
        begin
          N := 0;
          Put(X, Y);
        end;
        IsOn := not IsOn;
        Inc(Index);
        Rest := Pen.Dash[Index mod Length(Pen.Dash)];
      end;
      Rest := Rest - (Len - At);
      if IsOn then
        Put(Dots[K + 1].X, Dots[K + 1].Y);
    end;
    if IsOn and (N > 0) then
      Trace(Part, N, False);
  end;

  procedure Dot(X, Y: Double);
  begin
    if Count = Length(Dots) then
      SetLength(Dots, Count * 2 + 16);
    Dots[Count].X := X;
    Dots[Count].Y := Y;
    Inc(Count);
  end;

var
  I, P, K, Steps: Integer;
  X, Y, AX, AY, BX, BY, CX, CY, DX, DY, T, U: Double;
begin
  Half := Pen.Width / 2;
  { A line is never thinner than a point of the picture. }
  if Half * M.Scale < 0.5 then
    if M.Scale > 1E-9 then
      Half := 0.5 / M.Scale
    else
      Exit;
  Turned := M.Det < 0;
  RoundSteps := EnsureRange(Round(4 * Sqrt(Half * M.Scale)) + 6, 8, 64);
  Count := 0;
  P := 0;
  for I := 0 to Path.VerbCount - 1 do
    case Path.Verbs[I] of
      pvMove:
        begin
          if Count > 1 then
            Emit(False);
          Count := 0;
          Dot(Path.Points[P], Path.Points[P + 1]);
          Inc(P, 2);
        end;
      pvLine:
        begin
          Dot(Path.Points[P], Path.Points[P + 1]);
          Inc(P, 2);
        end;
      pvCurve:
        begin
          X := Dots[Count - 1].X;
          Y := Dots[Count - 1].Y;
          M.Apply(X, Y, AX, AY);
          M.Apply(Path.Points[P], Path.Points[P + 1], BX, BY);
          M.Apply(Path.Points[P + 2], Path.Points[P + 3], CX, CY);
          M.Apply(Path.Points[P + 4], Path.Points[P + 5], DX, DY);
          Steps := CurveSteps(AX, AY, BX, BY, CX, CY, DX, DY) + 1;
          for K := 1 to Steps do
          begin
            T := K / Steps;
            U := 1 - T;
            Dot(U * U * U * X + 3 * U * U * T * Path.Points[P] + 3 * U * T * T *
              Path.Points[P + 2] + T * T * T * Path.Points[P + 4],
              U * U * U * Y + 3 * U * U * T * Path.Points[P + 1] + 3 * U * T * T *
              Path.Points[P + 3] + T * T * T * Path.Points[P + 5]);
          end;
          Inc(P, 6);
        end;
      pvClose:
        begin
          X := Dots[0].X;
          Y := Dots[0].Y;
          Emit(True);
          Count := 0;
          Dot(X, Y);
        end;
    end;
  if (Count > 1) or (Count = 1) and (Path.VerbCount = 1) then
    Emit(False);
end;

function TPdfSurface.TakeRow(Y: Integer; EvenOdd: Boolean; out X1, X2: Integer): Boolean;
var
  X, Base: Integer;
  Sum, V: Single;
  Cover: Integer;
begin
  X1 := FMin[Y];
  X2 := Min(FMax[Y] + 1, FRight);
  Result := X1 < X2;
  if FMax[Y] < 0 then Exit(False);
  Base := Y * (Width + 2);
  Sum := 0;
  for X := X1 to X2 - 1 do
  begin
    Sum := Sum + FAccum[Base + X];
    V := Abs(Sum);
    if EvenOdd then
    begin
      V := V - 2 * Int(V / 2);
      if V > 1 then
        V := 2 - V;
    end;
    Cover := Trunc(V * 255 + 0.5);
    if Cover > 255 then
      Cover := 255;
    FRow[X] := Cover;
  end;
  { Lines behind the right end were left out, and what is open there goes on. }
  if (X2 < FRight) and (Abs(Sum) > 0.002) then
  begin
    FillChar(FRow[X2], FRight - X2, FRow[X2 - 1]);
    X2 := FRight;
  end;
  { The lines on the right end count for nothing, and there is room for them. }
  FillChar(FAccum[Base + X1], (FMax[Y] - X1 + 1) * SizeOf(Single), 0);
end;

{ Mixing }

function Channel(Mode: TBlendMode; B, S: Integer): Integer;
var
  X, D: Double;
begin
  case Mode of
    bmMultiply: Result := Div255(B * S);
    bmScreen: Result := B + S - Div255(B * S);
    bmOverlay: Result := Channel(bmHardLight, S, B);
    bmDarken: Result := Min(B, S);
    bmLighten: Result := Max(B, S);
    bmDodge:
      if B = 0 then
        Result := 0
      else if S >= 255 then
        Result := 255
      else
        Result := Min(255, B * 255 div (255 - S));
    bmBurn:
      if B = 255 then
        Result := 255
      else if S = 0 then
        Result := 0
      else
        Result := 255 - Min(255, (255 - B) * 255 div S);
    bmHardLight:
      if S < 128 then
        Result := Div255(B * S * 2)
      else
        Result := Channel(bmScreen, B, 2 * S - 255);
    bmSoftLight:
      if S < 128 then
        Result := B - Div255((255 - 2 * S) * Div255(B * (255 - B)))
      else
      begin
        X := B / 255;
        if X <= 0.25 then
          D := ((16 * X - 12) * X + 4) * X
        else
          D := Sqrt(X);
        Result := B + Round((2 * S - 255) * (D - X));
      end;
    bmDifference: Result := Abs(B - S);
    bmExclusion: Result := B + S - 2 * Div255(B * S);
  else
    Result := S;
  end;
end;

type
  TThree = array[0..2] of Integer;

function LightOf(const C: TThree): Integer; inline;
begin
  Result := (C[0] * 77 + C[1] * 151 + C[2] * 28) shr 8;
end;

function WithLight(const C: TThree; L: Integer): TThree;
var
  D, I, Low, High_, N: Integer;
begin
  D := L - LightOf(C);
  for I := 0 to 2 do
    Result[I] := C[I] + D;
  L := LightOf(Result);
  Low := MinIntValue(Result);
  High_ := MaxIntValue(Result);
  if Low < 0 then
    for I := 0 to 2 do
    begin
      N := Max(L - Low, 1);
      Result[I] := L + (Result[I] - L) * L div N;
    end;
  if High_ > 255 then
    for I := 0 to 2 do
    begin
      N := Max(High_ - L, 1);
      Result[I] := L + (Result[I] - L) * (255 - L) div N;
    end;
  for I := 0 to 2 do
    Result[I] := EnsureRange(Result[I], 0, 255);
end;

function SpreadOf(const C: TThree): Integer;
begin
  Result := MaxIntValue(C) - MinIntValue(C);
end;

function WithSpread(const C: TThree; S: Integer): TThree;
var
  Low, D, I: Integer;
begin
  Low := MinIntValue(C);
  D := SpreadOf(C);
  for I := 0 to 2 do
    if D = 0 then
      Result[I] := 0
    else
      Result[I] := (C[I] - Low) * S div D;
end;

function Blend(Mode: TBlendMode; const B, S: TThree): TThree;
var
  I: Integer;
begin
  case Mode of
    bmHue: Result := WithLight(WithSpread(S, SpreadOf(B)), LightOf(B));
    bmSaturation: Result := WithLight(WithSpread(B, SpreadOf(S)), LightOf(B));
    bmColor: Result := WithLight(S, LightOf(B));
    bmLuminosity: Result := WithLight(B, LightOf(S));
  else
    for I := 0 to 2 do
      Result[I] := Channel(Mode, B[I], S[I]);
  end;
end;

procedure TPdfSurface.MixRow(X, Y, Count: Integer; Covers: PByte; Color: TRgba; Colors: PRgba;
  Mode: TBlendMode);
var
  Dest: PRgba;
  I, K, C, SA, BA, RA, Rest: Integer;
  S, D: LongWord;
  A, B, M: TThree;
  Shift: Integer;
begin
  Dest := @Pixels[Y * Width + X];
  for I := 0 to Count - 1 do
  begin
    C := Covers^;
    Inc(Covers);
    if C <> 0 then
    begin
      if Colors <> nil then
        S := Colors^
      else
        S := Color;
      SA := S shr 24;
      if Mode = bmNormal then
      begin
        if (C = 255) and (SA = 255) then
          Dest^ := S
        else if SA <> 0 then
        begin
          { Two channels at a time }
          D := (S and $FF00FF) * LongWord(C) + $800080;
          D := ((D + (D shr 8) and $FF00FF) shr 8) and $FF00FF;
          S := ((S shr 8) and $FF00FF) * LongWord(C) + $800080;
          S := (S + (S shr 8) and $FF00FF) and $FF00FF00;
          S := S or D;
          Rest := 255 - S shr 24;
          D := (Dest^ and $FF00FF) * LongWord(Rest) + $800080;
          D := ((D + (D shr 8) and $FF00FF) shr 8) and $FF00FF;
          BA := ((Dest^ shr 8) and $FF00FF) * LongWord(Rest) + $800080;
          Dest^ := S + D + ((LongWord(BA) + (LongWord(BA) shr 8) and $FF00FF) and $FF00FF00);
        end;
      end
      else if SA <> 0 then
      begin
        D := Dest^;
        BA := D shr 24;
        for K := 0 to 2 do
        begin
          Shift := K * 8;
          A[K] := Min(255, ((S shr Shift) and $FF) * 255 div LongWord(SA));
          if BA > 0 then
            B[K] := Min(255, ((D shr Shift) and $FF) * 255 div LongWord(BA))
          else
            B[K] := 0;
        end;
        SA := Div255(SA * C);
        M := Blend(Mode, B, A);
        RA := SA + BA - Div255(SA * BA);
        S := LongWord(RA) shl 24;
        for K := 0 to 2 do
          S := S or LongWord(EnsureRange(Div255((255 - SA) * ((D shr (K * 8)) and $FF)) +
            Div255(SA * (Div255((255 - BA) * A[K]) + Div255(BA * M[K]))), 0, 255)) shl (K * 8);
        Dest^ := S;
      end;
    end;
    Inc(Dest);
    if Colors <> nil then
      Inc(Colors);
  end;
end;

procedure TPdfSurface.Paint(const Clip: TPdfClip; const Mask: TBytes; EvenOdd: Boolean;
  Color: TRgba; Source: TPdfPaint; Alpha: Integer; Mode: TBlendMode);
var
  Y, X, X1, X2: Integer;
  Row: PByte;
begin
  for Y := Max(FTop, Clip.Y1) to Min(FBottom, Clip.Y2) - 1 do
  begin
    if not TakeRow(Y, EvenOdd, X1, X2) then Continue;
    if Clip.Cover <> nil then
    begin
      Row := @Clip.Cover[(Y - Clip.Y1) * (Clip.X2 - Clip.X1) + X1 - Clip.X1];
      for X := X1 to X2 - 1 do
      begin
        if FRow[X] <> 0 then
          FRow[X] := Div255(FRow[X] * Row^);
        Inc(Row);
      end;
    end;
    if Mask <> nil then
    begin
      Row := @Mask[Y * Width + X1];
      for X := X1 to X2 - 1 do
      begin
        FRow[X] := Div255(FRow[X] * Row^);
        Inc(Row);
      end;
    end;
    if Alpha < 255 then
      for X := X1 to X2 - 1 do
        FRow[X] := Div255(FRow[X] * Alpha);
    while (X1 < X2) and (FRow[X1] = 0) do
      Inc(X1);
    while (X1 < X2) and (FRow[X2 - 1] = 0) do
      Dec(X2);
    if X1 >= X2 then Continue;
    if Source <> nil then
    begin
      Source.Row(X1, Y, X2 - X1, @FColors[0]);
      MixRow(X1, Y, X2 - X1, @FRow[X1], 0, @FColors[0], Mode);
    end
    else
      MixRow(X1, Y, X2 - X1, @FRow[X1], Color, nil, Mode);
  end;
end;

procedure TPdfSurface.Fill(const Path: TPdfPath; const M: TPdfMatrix; EvenOdd: Boolean;
  const Clip: TPdfClip; const Mask: TBytes; Color: TRgba; Source: TPdfPaint; Alpha: Integer;
  Mode: TBlendMode);
begin
  if Clip.IsEmpty or (Path.VerbCount < 2) then Exit;
  BeginArea(Clip);
  AddPath(Path, M);
  Paint(Clip, Mask, EvenOdd, Color, Source, Alpha, Mode);
end;

procedure TPdfSurface.Stroke(const Path: TPdfPath; const Pen: TPdfPen; const M: TPdfMatrix;
  const Clip: TPdfClip; const Mask: TBytes; Color: TRgba; Source: TPdfPaint; Alpha: Integer;
  Mode: TBlendMode);
begin
  if Clip.IsEmpty or (Path.VerbCount < 1) then Exit;
  BeginArea(Clip);
  AddStroke(Path, Pen, M);
  Paint(Clip, Mask, False, Color, Source, Alpha, Mode);
end;

procedure TPdfSurface.FillClip(const Clip: TPdfClip; const Mask: TBytes; Color: TRgba;
  Source: TPdfPaint; Alpha: Integer; Mode: TBlendMode);
var
  Path: TPdfPath;
begin
  Path := Default(TPdfPath);
  Path.Rect(Clip.X1, Clip.Y1, Clip.X2 - Clip.X1, Clip.Y2 - Clip.Y1);
  Fill(Path, UnitMatrix, False, Clip, Mask, Color, Source, Alpha, Mode);
end;

function TPdfSurface.ClipWith(const Clip: TPdfClip; const Path: TPdfPath; const M: TPdfMatrix;
  EvenOdd: Boolean): TPdfClip;
var
  BX1, BY1, BX2, BY2, RX1, RY1, RX2, RY2: Double;
  X, Y, X1, X2, W, Old: Integer;
begin
  Result := Clip;
  if Clip.IsEmpty then Exit;
  if not Path.Bounds(M, BX1, BY1, BX2, BY2) or IsNan(BX1 + BX2 + BY1 + BY2) then
  begin
    Result.X2 := Result.X1;
    Exit;
  end;
  { Straight rectangles need no bytes. Points that they touch belong to them. }
  if Path.IsRect(RX1, RY1, RX2, RY2) and ((M.B = 0) and (M.C = 0) or (M.A = 0) and
    (M.D = 0)) and (Clip.Cover = nil) then
  begin
    Result.X1 := Max(Clip.X1, Floor(EnsureRange(BX1, -1E6, 1E6) + 0.0001));
    Result.Y1 := Max(Clip.Y1, Floor(EnsureRange(BY1, -1E6, 1E6) + 0.0001));
    Result.X2 := Min(Clip.X2, Ceil(EnsureRange(BX2, -1E6, 1E6) - 0.0001));
    Result.Y2 := Min(Clip.Y2, Ceil(EnsureRange(BY2, -1E6, 1E6) - 0.0001));
    Exit;
  end;
  Result.X1 := Max(Clip.X1, Floor(EnsureRange(BX1, -1E6, 1E6)));
  Result.Y1 := Max(Clip.Y1, Floor(EnsureRange(BY1, -1E6, 1E6)));
  Result.X2 := Min(Clip.X2, Ceil(EnsureRange(BX2, -1E6, 1E6)));
  Result.Y2 := Min(Clip.Y2, Ceil(EnsureRange(BY2, -1E6, 1E6)));
  Result.Cover := nil;
  if Result.IsEmpty then Exit;
  W := Result.X2 - Result.X1;
  SetLength(Result.Cover, W * (Result.Y2 - Result.Y1));
  Old := Clip.X2 - Clip.X1;
  BeginArea(Result);
  AddPath(Path, M);
  for Y := Max(FTop, Result.Y1) to Min(FBottom, Result.Y2) - 1 do
  begin
    if not TakeRow(Y, EvenOdd, X1, X2) then Continue;
    if Clip.Cover = nil then
      Move(FRow[X1], Result.Cover[(Y - Result.Y1) * W + X1 - Result.X1], X2 - X1)
    else
      for X := X1 to X2 - 1 do
        Result.Cover[(Y - Result.Y1) * W + X - Result.X1] :=
          Div255(FRow[X] * Clip.Cover[(Y - Clip.Y1) * Old + X - Clip.X1]);
  end;
end;

type
  TSurfacePaint = class(TPdfPaint)
    Surface: TPdfSurface;
    procedure Row(X, Y, Count: Integer; Dest: PRgba); override;
  end;

procedure TSurfacePaint.Row(X, Y, Count: Integer; Dest: PRgba);
begin
  Move(Surface.Pixels[Y * Surface.Width + X], Dest^, Count * SizeOf(TRgba));
end;

procedure TPdfSurface.DrawSurface(Other: TPdfSurface; const Clip: TPdfClip; const Mask: TBytes;
  Alpha: Integer; Mode: TBlendMode);
var
  Source: TSurfacePaint;
begin
  Source := TSurfacePaint.Create;
  try
    Source.Surface := Other;
    FillClip(Clip, Mask, 0, Source, Alpha, Mode);
  finally
    Source.Free;
  end;
end;

end.
