{ The outlines of what lies on a whiteboard: shapes, connectors with their heads, strokes of the pen
  and stickers. From shape-paths.ts, paper-style.ts and stickers.tsx of apps/whiteboard and from
  stroke.rs of packages/whiteboard-engine. }
unit Office.Board.Shapes;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Math, Office.Json, Office.Slide.Shapes, Office.Board.Model;

const
  StickerIds: array[0..18] of string = ('star', 'heart', 'check', 'thumbsup', 'bulb', 'fire',
    'trophy', 'medal', 'flag', 'rocket', 'sparkle', 'arrow', 'speech', 'pencil', 'book', 'clock',
    'one', 'two', 'three');
  BoardShapes: array[0..7] of string = ('rectangle', 'rounded_rectangle', 'ellipse', 'triangle',
    'diamond', 'star', 'speech_bubble', 'block_arrow');

type
  { An arrow of two lines, one that is filled, or a ring }
  THeadKind = (hkNone, hkChevron, hkStealth, hkRing);

  TConnectorHead = record
    Kind: THeadKind;
    Path: TSlidePath;
    Center: TBoardPoint;
    Radius: Double;
  end;

  { Where an end of a connector is, and the way out of the side that it holds on to }
  TConnectorEnd = record
    Point, Normal: TBoardPoint;
    HasNormal: Boolean;
  end;

  TConnectorLook = record
    { Shaft stops where the heads begin. }
    Shaft, Full: TSlidePath;
    StartHead, EndHead: TConnectorHead;
    Middle: TBoardPoint;
  end;

{ The path data of SVG. What cannot be read ends it. }
function SvgToPath(const Data: string): TSlidePath;
function ShapeOutline(const Shape: string; Width, Height: Double; Inset: Double = 0): TSlidePath;
{ Where the words of a shape are }
function ShapeTextArea(const Shape: string; Width, Height: Double): TBoardRect;
{ The shadow of the lower edge of a note, which bends up a little }
function LiftShadow(const Frame: TBoardRect): TSlidePath;
{ The dashes of a line that is solid, dashed or dotted }
function LineDashes(const Style: string; Width: Double): TDoubles;

function EndNormal(AnchorX, AnchorY: Double; out Normal: TBoardPoint): Boolean;
function ConnectorEndOf(Doc, AnEnd: TJson): TConnectorEnd;
function ConnectorLook(const First, Last: TConnectorEnd; const Ways: TBoardPoints; Width: Double;
  const FirstHead, LastHead, Routing: string): TConnectorLook;
function WaypointsOf(Props: TJson): TBoardPoints;
{ The look of a connector of the board }
function ConnectorLookOf(Doc, Item: TJson): TConnectorLook;

{ The outline of a stroke with its pressure }
function StrokeOutline(const Points: TStrokePoints; Width: Double; Highlighter: Boolean):
  TSlidePath;
{ A sticker as SVG, 100 by 100 }
function StickerSvg(const Id, Tint: string): string;

implementation

function Round2(Value: Double): Double;
begin
  Result := Floor(Value * 100 + 0.5) / 100;
end;

function Point2(X, Y: Double): TBoardPoint;
begin
  Result := BoardPoint(Round2(X), Round2(Y));
end;

{ An arc by its ends, as SVG has it }
procedure ArcBetween(var Path: TSlidePath; X1, Y1, RX, RY, Slant: Double; Large, Sweep: Boolean;
  X2, Y2: Double);
var
  S, C, DX, DY, X, Y, Scale, Under, Factor, CX, CY, Start, Extent: Double;
  Part: TSlidePath;
  I: Integer;
begin
  if (RX = 0) or (RY = 0) or ((X1 = X2) and (Y1 = Y2)) then
  begin
    Path.L(X2, Y2);
    Exit;
  end;
  SinCos(DegToRad(Slant), S, C);
  RX := Abs(RX);
  RY := Abs(RY);
  DX := (X1 - X2) / 2;
  DY := (Y1 - Y2) / 2;
  X := C * DX + S * DY;
  Y := C * DY - S * DX;
  Scale := Sqr(X / RX) + Sqr(Y / RY);
  if Scale > 1 then
  begin
    RX := RX * Sqrt(Scale);
    RY := RY * Sqrt(Scale);
  end;
  Under := Sqr(RX * Y) + Sqr(RY * X);
  Factor := Sqrt(Max((Sqr(RX * RY) - Under) / Under, 0));
  if Large = Sweep then
    Factor := -Factor;
  CX := Factor * RX * Y / RY;
  CY := -Factor * RY * X / RX;
  Start := RadToDeg(ArcTan2((Y - CY) / RY, (X - CX) / RX));
  Extent := RadToDeg(ArcTan2((-Y - CY) / RY, (-X - CX) / RX)) - Start;
  if Sweep and (Extent < 0) then
    Extent := Extent + 360
  else if not Sweep and (Extent > 0) then
    Extent := Extent - 360;
  Part.Clear;
  Part.MoveArc(0, 0, RX, RY, Start, Extent);
  { Only the curves. The first point is where the path is already. }
  I := 2;
  while I + 5 <= High(Part.Points) do
  begin
    Path.C(
      C * (Part.Points[I] + CX) - S * (Part.Points[I + 1] + CY) + (X1 + X2) / 2,
      S * (Part.Points[I] + CX) + C * (Part.Points[I + 1] + CY) + (Y1 + Y2) / 2,
      C * (Part.Points[I + 2] + CX) - S * (Part.Points[I + 3] + CY) + (X1 + X2) / 2,
      S * (Part.Points[I + 2] + CX) + C * (Part.Points[I + 3] + CY) + (Y1 + Y2) / 2,
      C * (Part.Points[I + 4] + CX) - S * (Part.Points[I + 5] + CY) + (X1 + X2) / 2,
      S * (Part.Points[I + 4] + CX) + C * (Part.Points[I + 5] + CY) + (Y1 + Y2) / 2);
    Inc(I, 6);
  end;
end;

function SvgToPath(const Data: string): TSlidePath;
var
  At: Integer;
  Verb: Char;
  X, Y, X0, Y0, A, B, C, D, E, F, G: Double;
  Relative: Boolean;

  procedure Skip;
  begin
    while (At <= Length(Data)) and (Data[At] in [' ', ',', #9, #10, #13]) do
      Inc(At);
  end;

  function Next: Double;
  var
    From: Integer;
    HasDot: Boolean;
  begin
    Skip;
    From := At;
    HasDot := False;
    if (At <= Length(Data)) and (Data[At] in ['-', '+']) then
      Inc(At);
    while (At <= Length(Data)) and ((Data[At] in ['0'..'9']) or
      ((Data[At] = '.') and not HasDot)) do
    begin
      if Data[At] = '.' then
        HasDot := True;
      Inc(At);
    end;
    Val(Copy(Data, From, At - From), Result, From);
  end;

  function HasNumber: Boolean;
  begin
    Skip;
    Result := (At <= Length(Data)) and (Data[At] in ['0'..'9', '-', '+', '.']);
  end;

  { The numbers of a verb with small letters count from where the path is. }
  procedure Pair(out PX, PY: Double);
  begin
    PX := Next;
    PY := Next;
    if Relative then
    begin
      PX := PX + X;
      PY := PY + Y;
    end;
  end;

begin
  Result.Clear;
  At := 1;
  X := 0;
  Y := 0;
  X0 := 0;
  Y0 := 0;
  Verb := ' ';
  repeat
    Skip;
    if At > Length(Data) then
      Exit;
    if Data[At] in ['A'..'Z', 'a'..'z'] then
    begin
      Verb := Data[At];
      Inc(At);
      if not (Verb in ['Z', 'z']) and not HasNumber then
        Exit;
    end
    else if not HasNumber or (Verb in ['Z', 'z', ' ']) then
      Exit;
    Relative := Verb in ['a'..'z'];
    case UpCase(Verb) of
      'M':
        begin
          Pair(X, Y);
          X0 := X;
          Y0 := Y;
          Result.M(X, Y);
          if Relative then
            Verb := 'l'
          else
            Verb := 'L';
        end;
      'L':
        begin
          Pair(A, B);
          X := A;
          Y := B;
          Result.L(X, Y);
        end;
      'H':
        begin
          A := Next;
          if Relative then
            A := A + X;
          X := A;
          Result.L(X, Y);
        end;
      'V':
        begin
          A := Next;
          if Relative then
            A := A + Y;
          Y := A;
          Result.L(X, Y);
        end;
      'Q':
        begin
          Pair(A, B);
          Pair(C, D);
          Result.Q(A, B, C, D);
          X := C;
          Y := D;
        end;
      'C':
        begin
          Pair(A, B);
          Pair(C, D);
          Pair(E, F);
          Result.C(A, B, C, D, E, F);
          X := E;
          Y := F;
        end;
      'A':
        begin
          A := Next;
          B := Next;
          C := Next;
          D := Next;
          E := Next;
          Pair(F, G);
          ArcBetween(Result, X, Y, A, B, C, D <> 0, E <> 0, F, G);
          X := F;
          Y := G;
        end;
      'Z':
        begin
          Result.Z;
          X := X0;
          Y := Y0;
        end;
    else
      Exit;
    end;
  until False;
end;

function ShapeOutline(const Shape: string; Width, Height, Inset: Double): TSlidePath;
var
  X, Y, W, H, R, Angle, Head, Body: Double;
  I: Integer;
begin
  Result.Clear;
  X := Inset;
  Y := Inset;
  W := Max(1, Width - Inset * 2);
  H := Max(1, Height - Inset * 2);
  if Shape = 'rectangle' then
    Result.RoundRect(X, Y, W, H, Min(3, Min(W, H) * 0.04))
  else if Shape = 'ellipse' then
    Result.Ellipse(X + W / 2, Y + H / 2, W / 2, H / 2)
  else if Shape = 'triangle' then
    Result.Polygon([X + W / 2, Y, X + W, Y + H, X, Y + H])
  else if Shape = 'diamond' then
    Result.Polygon([X + W / 2, Y, X + W, Y + H / 2, X + W / 2, Y + H, X, Y + H / 2])
  else if Shape = 'star' then
  begin
    for I := 0 to 9 do
    begin
      Angle := -Pi / 2 + I * Pi / 5;
      R := 1;
      if Odd(I) then
        R := 0.44;
      if I = 0 then
        Result.M(X + W / 2 + Cos(Angle) * R * W / 2, Y + H / 2 + Sin(Angle) * R * H / 2 + H * 0.04)
      else
        Result.L(X + W / 2 + Cos(Angle) * R * W / 2, Y + H / 2 + Sin(Angle) * R * H / 2 +
          H * 0.04);
    end;
    Result.Z;
  end
  else if Shape = 'speech_bubble' then
  begin
    Body := H * 0.8;
    R := Min(14, Min(W, Body) * 0.2);
    Result.M(X + R, Y);
    Result.L(X + W - R, Y);
    Result.Arc(X + W - R, Y + R, R, R, -90, 90);
    Result.L(X + W, Y + Body - R);
    Result.Arc(X + W - R, Y + Body - R, R, R, 0, 90);
    Result.L(X + W * 0.34, Y + Body);
    Result.L(X + W * 0.13, Y + H);
    Result.L(X + W * 0.16, Y + Body);
    Result.L(X + R, Y + Body);
    Result.Arc(X + R, Y + Body - R, R, R, 90, 90);
    Result.L(X, Y + R);
    Result.Arc(X + R, Y + R, R, R, 180, 90);
    Result.Z;
  end
  else if Shape = 'block_arrow' then
  begin
    Head := Min(W * 0.42, H * 0.85);
    Result.Polygon([X, Y + H * 0.27, X + W - Head, Y + H * 0.27, X + W - Head, Y, X + W,
      Y + H / 2, X + W - Head, Y + H, X + W - Head, Y + H * 0.73, X, Y + H * 0.73]);
  end
  else
    Result.RoundRect(X, Y, W, H, Min(14, Min(W, H) * 0.22));
end;

function ShapeTextArea(const Shape: string; Width, Height: Double): TBoardRect;

  function Inner(Left, Top, Right, Bottom: Double): TBoardRect;
  begin
    Result := BoardRect(Width * Left, Height * Top, Width * (1 - Left - Right),
      Height * (1 - Top - Bottom));
  end;

begin
  if Shape = 'ellipse' then
    Result := Inner(0.15, 0.15, 0.15, 0.15)
  else if Shape = 'triangle' then
    Result := Inner(0.24, 0.4, 0.24, 0.06)
  else if Shape = 'diamond' then
    Result := Inner(0.22, 0.22, 0.22, 0.22)
  else if Shape = 'star' then
    Result := Inner(0.3, 0.32, 0.3, 0.22)
  else if Shape = 'speech_bubble' then
    Result := Inner(0.08, 0.06, 0.08, 0.24)
  else if Shape = 'block_arrow' then
    Result := Inner(0.06, 0.28, 0.3, 0.28)
  else
    Result := Inner(0.08, 0.08, 0.08, 0.08);
end;

function LiftShadow(const Frame: TBoardRect): TSlidePath;
var
  Inset, Lift, X0, X1, Top: Double;
begin
  Inset := Min(18, Frame.W * 0.08);
  Lift := Min(9, Frame.H * 0.045);
  X0 := Frame.X + Inset;
  X1 := Frame.Right - Inset * 0.45;
  Top := Frame.Bottom - Min(18, Frame.H * 0.12);
  Result.Clear;
  Result.M(X0, Top);
  Result.L(X1, Top);
  Result.L(X1, Frame.Bottom + Lift);
  Result.Q(Frame.X + Frame.W * 0.55, Frame.Bottom + Lift * 0.25, X0, Frame.Bottom + Lift * 0.45);
  Result.Z;
end;

function LineDashes(const Style: string; Width: Double): TDoubles;
begin
  Result := nil;
  if Style = 'dashed' then
    Result := [Round2(Max(6, Width * 3.2)), Round2(Max(4.5, Width * 2.4))]
  else if Style = 'dotted' then
    Result := [0.01, Round2(Max(5.5, Width * 2.8))];
end;

{ Connectors }

function EndNormal(AnchorX, AnchorY: Double; out Normal: TBoardPoint): Boolean;
begin
  Result := True;
  if AnchorY <= 0.05 then
    Normal := BoardPoint(0, -1)
  else if AnchorY >= 0.95 then
    Normal := BoardPoint(0, 1)
  else if AnchorX <= 0.05 then
    Normal := BoardPoint(-1, 0)
  else if AnchorX >= 0.95 then
    Normal := BoardPoint(1, 0)
  else
  begin
    Normal := BoardPoint(0, 0);
    Result := False;
  end;
end;

function ConnectorEndOf(Doc, AnEnd: TJson): TConnectorEnd;
begin
  Result.HasNormal := False;
  Result.Normal := BoardPoint(0, 0);
  if EndPoint(Doc, AnEnd, Result.Point) and IsText(Member(AnEnd, 'objectId')) and
    IsNumber(Member(AnEnd, 'anchorX')) and IsNumber(Member(AnEnd, 'anchorY')) then
    Result.HasNormal := EndNormal(NumberOf(AnEnd, 'anchorX'), NumberOf(AnEnd, 'anchorY'),
      Result.Normal);
end;

function Between(const A, B: TBoardPoint): Double;
begin
  Result := Hypot(B.X - A.X, B.Y - A.Y);
end;

{ The way from one point to the other, one long }
function Toward(const From, Target: TBoardPoint): TBoardPoint;
var
  Size: Double;
begin
  Size := Between(From, Target);
  if Size < 1e-4 then
    Exit(BoardPoint(1, 0));
  Result := BoardPoint((Target.X - From.X) / Size, (Target.Y - From.Y) / Size);
end;

function PulledBack(const Point, Way: TBoardPoint; By: Double): TBoardPoint;
begin
  Result := Point2(Point.X - Way.X * By, Point.Y - Way.Y * By);
end;

function MadeHead(const Name: string; const Tip, Way: TBoardPoint; Width: Double;
  out Pullback: Double): TConnectorHead;
var
  Size, Angle, S, C, Half, BX, BY: Double;
begin
  Result.Kind := hkNone;
  Result.Path.Clear;
  Result.Center := Tip;
  Result.Radius := 0;
  Pullback := 0;
  Size := Max(9.5, Width * 3.8 + 2);
  Angle := ArcTan2(Way.Y, Way.X);
  if Name = 'arrow' then
  begin
    Result.Kind := hkChevron;
    Pullback := Max(0.8, Width * 0.4);
    Result.Path.M(Tip.X - Cos(Angle - 0.52) * Size, Tip.Y - Sin(Angle - 0.52) * Size);
    Result.Path.L(Tip.X, Tip.Y);
    Result.Path.L(Tip.X - Cos(Angle + 0.52) * Size, Tip.Y - Sin(Angle + 0.52) * Size);
  end
  else if Name = 'triangle' then
  begin
    Result.Kind := hkStealth;
    Size := Size * 1.12;
    Pullback := Size * 0.72;
    Half := Size * 0.42;
    SinCos(Angle, S, C);
    BX := Tip.X - C * Size;
    BY := Tip.Y - S * Size;
    Result.Path.Polygon([Tip.X, Tip.Y, BX - S * Half, BY + C * Half, Tip.X - C * Size * 0.78,
      Tip.Y - S * Size * 0.78, BX + S * Half, BY - C * Half]);
  end
  else if Name = 'circle' then
  begin
    Result.Kind := hkRing;
    Result.Radius := Max(3.6, Width * 1.65);
    Pullback := Result.Radius * 0.9;
  end;
end;

{ Lines with their corners rounded }
function RoundedLine(const Points: TBoardPoints; Radius: Double): TSlidePath;
var
  I: Integer;
  D1, D2, R: Double;
  Before, Here, After: TBoardPoint;
begin
  Result.Clear;
  if Length(Points) = 0 then
    Exit;
  Result.M(Points[0].X, Points[0].Y);
  for I := 1 to High(Points) - 1 do
  begin
    Before := Points[I - 1];
    Here := Points[I];
    After := Points[I + 1];
    D1 := Between(Before, Here);
    D2 := Between(Here, After);
    if (Radius <= 0) or (D1 < 0.01) or (D2 < 0.01) then
    begin
      Result.L(Here.X, Here.Y);
      Continue;
    end;
    R := Min(Radius, Min(D1, D2) * 0.45);
    Result.L(Here.X - (Here.X - Before.X) / D1 * R, Here.Y - (Here.Y - Before.Y) / D1 * R);
    Result.Q(Here.X, Here.Y, Here.X + (After.X - Here.X) / D2 * R,
      Here.Y + (After.Y - Here.Y) / D2 * R);
  end;
  if Length(Points) > 1 then
    Result.L(Points[High(Points)].X, Points[High(Points)].Y);
end;

function Straightened(const Raw: TBoardPoints): TBoardPoints;
var
  I, N: Integer;
  Once: TBoardPoints;
  A, B, P: TBoardPoint;
begin
  Once := nil;
  for I := 0 to High(Raw) do
    if (Once = nil) or (Between(Once[High(Once)], Raw[I]) >= 0.5) then
      Once := Concat(Once, [Raw[I]]);
  Result := nil;
  for I := 0 to High(Once) do
  begin
    P := Once[I];
    N := Length(Result);
    if N >= 2 then
    begin
      A := Result[N - 2];
      B := Result[N - 1];
      if ((Abs(A.X - B.X) < 0.5) and (Abs(B.X - P.X) < 0.5)) or
        ((Abs(A.Y - B.Y) < 0.5) and (Abs(B.Y - P.Y) < 0.5)) then
      begin
        Result[N - 1] := P;
        Continue;
      end;
    end;
    Result := Concat(Result, [P]);
  end;
end;

{ Where a connector goes when its end holds on to nothing }
function GuessedWay(const DX, DY: Double; IsLast: Boolean): TBoardPoint;
var
  Side: Double;
begin
  Side := 1;
  if IsLast then
    Side := -1;
  if Abs(DX) >= Abs(DY) then
  begin
    if DX < 0 then
      Side := -Side;
    Result := BoardPoint(Side, 0);
  end
  else
  begin
    if DY < 0 then
      Side := -Side;
    Result := BoardPoint(0, Side);
  end;
end;

function ElbowPoints(const First, Last: TConnectorEnd): TBoardPoints;
var
  DX, DY, Stub, Middle: Double;
  N1, N2, P1, P2: TBoardPoint;
  Flat1, Flat2: Boolean;

  procedure Add(X, Y: Double);
  begin
    Result := Concat(Result, [BoardPoint(X, Y)]);
  end;

begin
  DX := Last.Point.X - First.Point.X;
  DY := Last.Point.Y - First.Point.Y;
  Stub := EnsureRange(Hypot(DX, DY) * 0.22, 14, 28);
  P1 := First.Point;
  N1 := GuessedWay(DX, DY, False);
  if First.HasNormal then
  begin
    N1 := First.Normal;
    P1 := BoardPoint(P1.X + N1.X * Stub, P1.Y + N1.Y * Stub);
  end;
  P2 := Last.Point;
  N2 := GuessedWay(DX, DY, True);
  if Last.HasNormal then
  begin
    N2 := Last.Normal;
    P2 := BoardPoint(P2.X + N2.X * Stub, P2.Y + N2.Y * Stub);
  end;
  Flat1 := Abs(N1.X) > 0.5;
  Flat2 := Abs(N2.X) > 0.5;
  Result := [First.Point];
  if First.HasNormal then
    Add(P1.X, P1.Y);
  if Flat1 and not Flat2 then
    Add(P2.X, P1.Y)
  else if not Flat1 and Flat2 then
    Add(P1.X, P2.Y)
  else if (Flat1 and ((P2.X - P1.X) * N1.X >= 0)) or
    (not Flat1 and ((P2.Y - P1.Y) * N1.Y < 0)) then
  begin
    Middle := (P1.X + P2.X) / 2;
    Add(Middle, P1.Y);
    Add(Middle, P2.Y);
  end
  else
  begin
    Middle := (P1.Y + P2.Y) / 2;
    Add(P1.X, Middle);
    Add(P2.X, Middle);
  end;
  if Last.HasNormal then
    Add(P2.X, P2.Y);
  Add(Last.Point.X, Last.Point.Y);
  Result := Straightened(Result);
end;

function HalfWay(const Points: TBoardPoints): TBoardPoint;
var
  I: Integer;
  Total, Gone, Part, T: Double;
begin
  Total := 0;
  for I := 1 to High(Points) do
    Total := Total + Between(Points[I - 1], Points[I]);
  Gone := 0;
  for I := 1 to High(Points) do
  begin
    Part := Between(Points[I - 1], Points[I]);
    if (Gone + Part >= Total / 2) and (Part > 1e-4) then
    begin
      T := (Total / 2 - Gone) / Part;
      Exit(Point2(Points[I - 1].X + (Points[I].X - Points[I - 1].X) * T,
        Points[I - 1].Y + (Points[I].Y - Points[I - 1].Y) * T));
    end;
    Gone := Gone + Part;
  end;
  Result := Points[Length(Points) div 2];
end;

function ConnectorLook(const First, Last: TConnectorEnd; const Ways: TBoardPoints; Width: Double;
  const FirstHead, LastHead, Routing: string): TConnectorLook;
var
  Points, Shaft: TBoardPoints;
  C1, C2, Way1, Way2, A, B: TBoardPoint;
  Handle, Back1, Back2, Radius, DX, DY: Double;
  N: Integer;

  procedure Curve(var Path: TSlidePath; const P1, P2: TBoardPoint);
  begin
    Path.Clear;
    Path.M(P1.X, P1.Y);
    Path.C(C1.X, C1.Y, C2.X, C2.Y, P2.X, P2.Y);
  end;

begin
  A := First.Point;
  B := Last.Point;
  if (Routing = 'curved') and (Length(Ways) = 0) then
  begin
    DX := B.X - A.X;
    DY := B.Y - A.Y;
    Handle := EnsureRange(Hypot(DX, DY) * 0.42, 36, 156);
    Way1 := GuessedWay(DX, DY, False);
    if First.HasNormal then
      Way1 := First.Normal;
    Way2 := GuessedWay(DX, DY, True);
    if Last.HasNormal then
      Way2 := Last.Normal;
    C1 := Point2(A.X + Way1.X * Handle, A.Y + Way1.Y * Handle);
    C2 := Point2(B.X + Way2.X * Handle, B.Y + Way2.Y * Handle);
    Way1 := Toward(C1, A);
    Way2 := Toward(C2, B);
    Result.StartHead := MadeHead(FirstHead, A, Way1, Width, Back1);
    Result.EndHead := MadeHead(LastHead, B, Way2, Width, Back2);
    Curve(Result.Full, A, B);
    Curve(Result.Shaft, PulledBack(A, Way1, Back1), PulledBack(B, Way2, Back2));
    Result.Middle := Point2((A.X + 3 * C1.X + 3 * C2.X + B.X) / 8,
      (A.Y + 3 * C1.Y + 3 * C2.Y + B.Y) / 8);
    Exit;
  end;
  if (Routing = 'elbow') and (Length(Ways) = 0) then
    Points := ElbowPoints(First, Last)
  else
    Points := Concat([A], Ways, [B]);
  { Two ends at one place leave one point. }
  if Length(Points) < 2 then
    Points := [A, B];
  N := High(Points);
  Way1 := Toward(Points[1], A);
  Way2 := Toward(Points[N - 1], B);
  Result.StartHead := MadeHead(FirstHead, A, Way1, Width, Back1);
  Result.EndHead := MadeHead(LastHead, B, Way2, Width, Back2);
  Shaft := Copy(Points);
  if (Back1 > 0) and (Between(Points[1], A) > Back1) then
    Shaft[0] := PulledBack(A, Way1, Back1);
  if (Back2 > 0) and (Between(Points[N - 1], B) > Back2) then
    Shaft[N] := PulledBack(B, Way2, Back2);
  Radius := 0;
  if Routing = 'elbow' then
    Radius := 12
  else if Routing = 'curved' then
    Radius := 20
  else if Length(Ways) > 0 then
    Radius := 6;
  Result.Shaft := RoundedLine(Shaft, Radius);
  Result.Full := RoundedLine(Points, Radius);
  Result.Middle := HalfWay(Points);
end;

function WaypointsOf(Props: TJson): TBoardPoints;
var
  I: Integer;
  List: TJson;
begin
  Result := nil;
  List := Member(Props, 'waypoints');
  if not IsList(List) then
    Exit;
  SetLength(Result, List.Count);
  for I := 0 to List.Count - 1 do
    Result[I] := BoardPoint(NumberOf(List[I], 'x'), NumberOf(List[I], 'y'));
end;

function ConnectorLookOf(Doc, Item: TJson): TConnectorLook;
var
  Props: TJson;
begin
  Props := Item.Find('props');
  Result := ConnectorLook(ConnectorEndOf(Doc, Props.Find('start')),
    ConnectorEndOf(Doc, Props.Find('end')), WaypointsOf(Props),
    NumberOf(Props, 'strokeWidth', 2), TextIn(Props, 'startHead', 'none'),
    TextIn(Props, 'endHead', 'none'), TextIn(Props, 'routing', 'straight'));
end;

{ Strokes }

function StrokeOutline(const Points: TStrokePoints; Width: Double; Highlighter: Boolean):
  TSlidePath;
var
  Clean: TStrokePoints;
  Edge: TBoardPoints;
  I, N: Integer;
  DX, DY, Size, R: Double;
  P: TStrokePoint;

  function RadiusAt(Pressure: Double): Double;
  begin
    if Highlighter then
      Result := Max(Width / 2, 1)
    else
      Result := Max(Width / 2 * (0.4 + 0.6 * Pressure), 0.5);
  end;

  function Middle(const A, B: TBoardPoint): TBoardPoint;
  begin
    Result := BoardPoint((A.X + B.X) / 2, (A.Y + B.Y) / 2);
  end;

var
  M: TBoardPoint;
begin
  Result.Clear;
  if (Length(Points) = 0) or (Width <= 0) then
    Exit;
  SetLength(Clean, Length(Points));
  N := 0;
  for I := 0 to High(Points) do
  begin
    P := Points[I];
    P.Pressure := EnsureRange(P.Pressure, 0.05, 1);
    if (N > 0) and (Sqr(P.X - Clean[N - 1].X) + Sqr(P.Y - Clean[N - 1].Y) < 1e-4) then
      Continue;
    Clean[N] := P;
    Inc(N);
  end;
  if N = 1 then
  begin
    R := RadiusAt(Clean[0].Pressure);
    Result.Ellipse(Clean[0].X, Clean[0].Y, R, R);
    Exit;
  end;
  { The hand shakes less than what was measured. The end stays where it is. }
  P := Clean[N - 1];
  for I := 1 to N - 1 do
  begin
    Clean[I].X := Clean[I - 1].X + (Clean[I].X - Clean[I - 1].X) * 0.65;
    Clean[I].Y := Clean[I - 1].Y + (Clean[I].Y - Clean[I - 1].Y) * 0.65;
    Clean[I].Pressure := Clean[I - 1].Pressure + (Clean[I].Pressure - Clean[I - 1].Pressure) * 0.5;
  end;
  Clean[N - 1].X := P.X;
  Clean[N - 1].Y := P.Y;
  SetLength(Edge, N * 2);
  for I := 0 to N - 1 do
  begin
    DX := Clean[Min(I + 1, N - 1)].X - Clean[Max(I - 1, 0)].X;
    DY := Clean[Min(I + 1, N - 1)].Y - Clean[Max(I - 1, 0)].Y;
    Size := Hypot(DX, DY);
    if Size > 1e-6 then
      M := BoardPoint(-DY / Size, DX / Size)
    else
      M := BoardPoint(0, 1);
    R := RadiusAt(Clean[I].Pressure);
    Edge[I] := BoardPoint(Clean[I].X + M.X * R, Clean[I].Y + M.Y * R);
    Edge[N * 2 - 1 - I] := BoardPoint(Clean[I].X - M.X * R, Clean[I].Y - M.Y * R);
  end;
  M := Middle(Edge[High(Edge)], Edge[0]);
  Result.M(M.X, M.Y);
  for I := 0 to High(Edge) do
  begin
    M := Middle(Edge[I], Edge[(I + 1) mod Length(Edge)]);
    Result.Q(Edge[I].X, Edge[I].Y, M.X, M.Y);
  end;
  Result.Z;
end;

{ Stickers }

const
  Ink = '#221D17';
  Paper = '#FFFDF8';
  Yellow = '#F5C542';
  Orange = '#EE8C3A';
  Red = '#E0574F';
  Green = '#4FA66A';
  Blue = '#4C86D0';
  Purple = '#8C6CC7';
  Skin = '#F7CB7C';
  Outlined = '" stroke="' + Ink + '" stroke-width="3.2" stroke-linejoin="round"/>';
  Drawn = '" stroke="' + Ink + '" stroke-width="3.2"/>';
  Round_ = '" stroke-linecap="round"/>';

function Num(Value: Double): string;
begin
  Str(Value: 0: 1, Result);
end;

function StarData(CX, CY, Outer, Inner: Double): string;
var
  I: Integer;
  R, Angle: Double;
begin
  Result := '';
  for I := 0 to 9 do
  begin
    Angle := -Pi / 2 + I * Pi / 5;
    R := Outer;
    if Odd(I) then
      R := Inner;
    if I = 0 then
      Result := 'M'
    else
      Result := Result + ' L';
    Result := Result + Num(CX + Cos(Angle) * R) + ' ' + Num(CY + Sin(Angle) * R);
  end;
  Result := Result + ' Z';
end;

function SparkleData(CX, CY, R: Double): string;
var
  Q: Double;

  function P(X, Y: Double): string;
  var
    Second: string;
  begin
    Str(X: 0: 2, Result);
    Str(Y: 0: 2, Second);
    Result := Result + ' ' + Second;
  end;

begin
  Q := R * 0.26;
  Result := 'M' + P(CX, CY - R) + ' Q' + P(CX + Q, CY - Q) + ' ' + P(CX + R, CY) + ' Q' +
    P(CX + Q, CY + Q) + ' ' + P(CX, CY + R) + ' Q' + P(CX - Q, CY + Q) + ' ' + P(CX - R, CY) +
    ' Q' + P(CX - Q, CY - Q) + ' ' + P(CX, CY - R) + ' Z';
end;

function StickerSvg(const Id, Tint: string): string;

  { The color of the user where it is one }
  function Tinted(const Default: string): string;
  var
    I: Integer;
    IsColor: Boolean;
  begin
    Result := Trim(Tint);
    IsColor := (Length(Result) >= 3) and (Length(Result) <= 24);
    for I := 1 to Length(Result) do
      if Result[1] = '#' then
        IsColor := IsColor and (Length(Result) in [4..9]) and
          ((I = 1) or (Result[I] in ['0'..'9', 'a'..'f', 'A'..'F']))
      else
        IsColor := IsColor and (Result[I] in ['a'..'z', 'A'..'Z']);
    if not IsColor then
      Result := Default;
  end;

  { With an edge of paper around it }
  function Cut(const Inner: string): string;
  begin
    Result := '<g stroke="' + Paper + '" stroke-width="10" stroke-linejoin="round" fill="' + Paper +
      '">' + Inner + '</g>' + Inner;
  end;

  function Shape(const Data, Fill: string; const Ending: string = Outlined): string;
  begin
    Result := '<path d="' + Data + '" fill="' + Fill + Ending;
  end;

  function Disc(X, Y, R: Integer; const Fill: string; const Ending: string = Drawn): string;
  begin
    Result := '<circle cx="' + IntToStr(X) + '" cy="' + IntToStr(Y) + '" r="' + IntToStr(R) +
      '" fill="' + Fill + Ending;
  end;

  function Box(X, Y, W, H, R: Integer; const Fill: string): string;
  begin
    Result := '<rect x="' + IntToStr(X) + '" y="' + IntToStr(Y) + '" width="' + IntToStr(W) +
      '" height="' + IntToStr(H) + '" rx="' + IntToStr(R) + '" fill="' + Fill + Drawn;
  end;

  function Line(const Data, Color, Width: string): string;
  begin
    Result := '<path d="' + Data + '" fill="none" stroke="' + Color + '" stroke-width="' + Width +
      '" stroke-linejoin="round' + Round_;
  end;

  function Digit(const Color: string; Number: Integer): string;
  begin
    Result := Cut(Disc(50, 50, 38, Tinted(Color))) + '<text x="50" y="65" text-anchor="middle" ' +
      'font-size="46" font-weight="800" fill="' + Paper + '" font-family="system-ui, sans-serif">' +
      IntToStr(Number) + '</text>';
  end;

begin
  if Id = 'star' then
    Result := Cut(Shape(StarData(50, 52, 40, 18), Tinted(Yellow)))
  else if Id = 'heart' then
    Result := Cut(Shape('M50 84 C20 62 12 42 18 28 C24 14 40 16 50 30 C60 16 76 14 82 28 ' +
      'C88 42 80 62 50 84 Z', Tinted(Red)))
  else if Id = 'check' then
    Result := Cut(Disc(50, 50, 38, Tinted(Green))) + Line('M30 52 L44 66 L72 36', Paper, '8')
  else if Id = 'thumbsup' then
    Result := Cut(Box(14, 46, 18, 38, 3, Tinted(Blue)) + Shape('M34 48 H46 L52 24 ' +
      'C54 18 63 18 64 26 L62 44 H78 C84 44 88 50 86 56 L80 78 C79 82 76 84 72 84 H34 Z', Skin))
  else if Id = 'bulb' then
    Result := Line('M50 4V11M18 18L23 23M82 18L77 23M8 42H15M85 42H92', Orange, '3.5') +
      Cut(Shape('M36 66 C36 56 24 50 24 38 C24 24 36 14 50 14 C64 14 76 24 76 38 ' +
      'C76 50 64 56 64 66 Z', Tinted(Yellow), Drawn) + Box(38, 66, 24, 16, 4, '#B8B0A4')) +
      Line('M39 74H61M44 88H56', Ink, '3')
  else if Id = 'fire' then
    Result := Cut(Shape('M50 12 C66 28 80 44 76 64 C73 78 62 88 50 88 C36 88 24 78 24 62 ' +
      'C24 46 36 38 38 26 C42 32 45 34 46 28 C48 22 48 16 50 12 Z', Tinted(Orange))) +
      Shape('M50 48 C58 56 62 64 58 74 C56 80 52 82 50 82 C44 82 40 76 42 68 C43 60 47 54 50 48 Z',
      Yellow, '"/>')
  else if Id = 'trophy' then
    Result := Cut('<path d="M30 26 H16 C16 42 23 50 34 50 M70 26 H84 C84 42 77 50 66 50" ' +
      'fill="none" stroke="' + Ink + '" stroke-width="3.5' + Round_ +
      Shape('M28 16 H72 V36 C72 52 62 62 50 62 C38 62 28 52 28 36 Z', Tinted(Yellow), Drawn) +
      Box(44, 62, 12, 12, 0, Tinted(Yellow)) + Box(30, 74, 40, 12, 3, Orange))
  else if Id = 'medal' then
    Result := Cut(Shape('M28 8 H44 L56 40 H40 Z', Blue, Drawn) + Shape('M72 8 H56 L44 40 H60 Z',
      Red, Drawn) + Disc(50, 64, 25, Tinted(Yellow))) + Shape(StarData(50, 65, 13, 6), Orange, '"/>')
  else if Id = 'flag' then
    Result := Cut(Shape('M28 18 H80 L70 34 L80 50 H28 Z', Tinted(Red)) + Box(20, 10, 8, 80, 3,
      '#9A6A43'))
  else if Id = 'rocket' then
    Result := Cut(Shape('M40 76 L50 92 L60 76 Z', Orange, Drawn) + Shape('M36 54 L20 70 V80 ' +
      'L38 72 Z M64 54 L80 70 V80 L62 72 Z', Red, Drawn) + Shape('M50 8 C68 24 72 48 64 76 H36 ' +
      'C28 48 32 24 50 8 Z', Paper, Drawn) + Disc(50, 38, 9, Tinted(Blue)))
  else if Id = 'sparkle' then
    Result := Cut(Shape(SparkleData(42, 56, 34), Tinted(Yellow), Drawn) +
      Shape(SparkleData(76, 22, 15), Tinted(Yellow), '" stroke="' + Ink + '" stroke-width="2.8"/>'))
  else if Id = 'arrow' then
    Result := Cut(Shape('M12 38 H54 V20 L88 50 L54 80 V62 H12 Z', Tinted(Green)))
  else if Id = 'speech' then
    Result := Cut(Shape('M14 24 Q14 12 26 12 H74 Q86 12 86 24 V56 Q86 68 74 68 H46 L26 86 L30 68 ' +
      'H26 Q14 68 14 56 Z', Tinted('#CFE3F7'), Drawn)) + Disc(34, 40, 5, Ink, '"/>') +
      Disc(50, 40, 5, Ink, '"/>') + Disc(66, 40, 5, Ink, '"/>')
  else if Id = 'pencil' then
    Result := Cut('<g transform="rotate(-45 50 50)">' + Box(22, 38, 48, 24, 0, Tinted(Yellow)) +
      Box(10, 38, 12, 24, 3, '#F2A99F') + Shape('M70 38 L92 50 L70 62 Z', Skin, Drawn) +
      Shape('M85 46 L92 50 L85 54 Z', Ink, '"/>') + '</g>')
  else if Id = 'book' then
    Result := Cut(Shape('M50 26 C40 18 24 16 10 20 V78 C24 74 40 76 50 84 Z', Paper, Drawn) +
      Shape('M50 26 C60 18 76 16 90 20 V78 C76 74 60 76 50 84 Z', Paper, Drawn) +
      Shape('M10 78 C24 74 40 76 50 84 C60 76 76 74 90 78 V86 H10 Z', Tinted(Blue), Drawn))
  else if Id = 'clock' then
    Result := Cut(Disc(50, 50, 38, Paper, '" stroke="' + Ink + '" stroke-width="4"/>')) +
      Line('M50 18V23M50 77V82M18 50H23M77 50H82', Ink, '3') +
      Line('M50 50 V28 M50 50 L66 60', Tinted(Red), '4.5') + Disc(50, 50, 4, Ink, '"/>')
  else if Id = 'one' then
    Result := Digit(Red, 1)
  else if Id = 'two' then
    Result := Digit(Blue, 2)
  else if Id = 'three' then
    Result := Digit(Purple, 3)
  else
    Result := Cut(Disc(50, 50, 36, Tinted(Yellow)));
end;

end.
