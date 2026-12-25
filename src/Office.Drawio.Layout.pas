unit Office.Drawio.Layout;

{ Where the shapes and lines of a page are: the boxes of all cells, the ways that lines take
  between them, and the places of labels. The calculations are those of draw.io (mxGraphView,
  mxEdgeStyle and mxPerimeter of mxGraph, and Shapes.js and Graph.js of draw.io, Apache License
  2.0), at the size of the page. }

interface

uses
  SysUtils, Classes, Math, Office.Drawio.Style, Office.Drawio.Document;

type
  TDiagramRect = record
    X, Y, Width, Height: Double;
  end;

  { A point that may be missing }
  TMaybePoint = record
    X, Y: Double;
    Given: Boolean;
  end;
  TMaybePoints = array of TMaybePoint;

  TCellPlace = class
  private
    { How far each point is from the start }
    FLengths: array of Double;
  public
    Cell: TDiagramCell;
    { The cell that this one lies in, or nil below a layer }
    Parent: TCellPlace;
    { Where the places of the cells inside are counted from }
    OriginX, OriginY: Double;
    { The box, before it is turned }
    Box: TDiagramRect;
    { From where the label is placed: for a shape a distance from its box, for a line the point of
      the label }
    LabelX, LabelY: Double;
    { The points of a line, with both ends }
    Points: TDiagramPoints;
    Length: Double;
    { False for a line without two ends }
    Placed: Boolean;
    function Style: TCellStyle;
    function IsEdge: Boolean;
    function CenterX: Double;
    function CenterY: Double;
    function Rotation: Double;
    { The box around the turned shape, or around the line }
    function Bounds: TDiagramRect;
    { The point of a line at X, from -1 at its start to 1 at its end, and Y beside it }
    function PointAt(X, Y, DX, DY: Double): TDiagramPoint;
    { The reverse: which X and Y have this point }
    function RelativeOf(X, Y: Double): TDiagramPoint;
  end;

  TDiagramLayout = class
  private
    FPage: TDiagramPage;
    FPlaces: TStringList;
    { In the order in which they are drawn }
    FOrder: TList;
    { The cells of each parent }
    FInside: TStringList;
    function GetCount: Integer;
    function GetItem(Index: Integer): TCellPlace;
    function PlaceOf(Cell: TDiagramCell): TCellPlace;
    procedure PlaceVertex(Place: TCellPlace);
    procedure PlaceEdge(Place: TCellPlace);
    procedure AddInside(const Id: string);
    function IsShown(Cell: TDiagramCell): Boolean;
    function VisibleEnd(Edge: TDiagramCell; AtSource: Boolean): TDiagramCell;
  public
    constructor Create(Page: TDiagramPage);
    destructor Destroy; override;
    { nil for a cell that is not shown }
    function Find(const Id: string): TCellPlace;
    { The box around everything that is shown. False for an empty page. }
    function Extent(out Box: TDiagramRect): Boolean;
    property Page: TDiagramPage read FPage;
    { The cells that are shown, back to front }
    property Count: Integer read GetCount;
    property Items[Index: Integer]: TCellPlace read GetItem; default;
  end;

function DiagramRect(X, Y, Width, Height: Double): TDiagramRect;
function RectHolds(const Box: TDiagramRect; X, Y: Double): Boolean;
function JoinRects(const First, Second: TDiagramRect): TDiagramRect;
{ Turned clockwise by Angle degrees around a point }
function TurnPoint(X, Y, Angle, CenterX, CenterY: Double): TDiagramPoint;
{ Those of Math take a whole number next to a Double for a sign that Single is enough. }
function Max(A, B: Double): Double;
function Min(A, B: Double): Double;
{ Half goes up, as in JavaScript }
function RoundUp(Value: Double): Double;
{ The square of the distance from a point to a part of a line }
function SegmentDistance(X1, Y1, X2, Y2, X, Y: Double): Double;
{ The place on the outline of a shape at which a line from its middle to a point leaves it }
function OutlinePoint(Place: TCellPlace; X, Y: Double): TDiagramPoint;

implementation

type
  TPolygon = array of TDiagramPoint;

const
  MaskWest = 1;
  MaskNorth = 2;
  MaskSouth = 4;
  MaskEast = 8;
  MaskAll = 15;

function Max(A, B: Double): Double;
begin
  Result := A;
  if B > A then
    Result := B;
end;

function Min(A, B: Double): Double;
begin
  Result := A;
  if B < A then
    Result := B;
end;

function DiagramRect(X, Y, Width, Height: Double): TDiagramRect;
begin
  Result.X := X;
  Result.Y := Y;
  Result.Width := Width;
  Result.Height := Height;
end;

function RectHolds(const Box: TDiagramRect; X, Y: Double): Boolean;
begin
  Result := (Box.X <= X) and (Box.X + Box.Width >= X) and (Box.Y <= Y) and
    (Box.Y + Box.Height >= Y);
end;

function JoinRects(const First, Second: TDiagramRect): TDiagramRect;
begin
  Result.X := Min(First.X, Second.X);
  Result.Y := Min(First.Y, Second.Y);
  Result.Width := Max(First.X + First.Width, Second.X + Second.Width) - Result.X;
  Result.Height := Max(First.Y + First.Height, Second.Y + Second.Height) - Result.Y;
end;

function Turned(X, Y, CosA, SinA, CenterX, CenterY: Double): TDiagramPoint;
begin
  X := X - CenterX;
  Y := Y - CenterY;
  Result := DiagramPoint(X * CosA - Y * SinA + CenterX, Y * CosA + X * SinA + CenterY);
end;

function TurnPoint(X, Y, Angle, CenterX, CenterY: Double): TDiagramPoint;
begin
  { Without the noise of a calculation }
  if Angle = 0 then
    Exit(DiagramPoint(X, Y));
  Result := Turned(X, Y, Cos(DegToRad(Angle)), Sin(DegToRad(Angle)), CenterX, CenterY);
end;

function TurnedBounds(const Box: TDiagramRect; Angle: Double): TDiagramRect;
var
  I: Integer;
  P: TDiagramPoint;
begin
  Result := Box;
  if Angle = 0 then
    Exit;
  for I := 0 to 3 do
  begin
    P := TurnPoint(Box.X + Box.Width * (I and 1), Box.Y + Box.Height * (I shr 1), Angle,
      Box.X + Box.Width / 2, Box.Y + Box.Height / 2);
    if I = 0 then
      Result := DiagramRect(P.X, P.Y, 0, 0)
    else
      Result := JoinRects(Result, DiagramRect(P.X, P.Y, 0, 0));
  end;
end;

function RoundUp(Value: Double): Double;
begin
  { Floor would give an integer of 32 bits. }
  Result := Int(Value + 0.5);
  if Result > Value + 0.5 then
    Result := Result - 1;
end;

{ To the tenth }
function Tenth(Value: Double): Double;
begin
  Result := RoundUp(Value * 10) / 10;
end;

{ The millionths take the noise of calculations away. }
function Millionth(Value: Double): Double;
begin
  Result := RoundUp(Value * 1E6) / 1E6;
end;

function Clamp(Value, Low, High: Double): Double;
begin
  Result := Max(Low, Min(High, Value));
end;

function Maybe(X, Y: Double): TMaybePoint;
begin
  Result.X := X;
  Result.Y := Y;
  Result.Given := True;
end;

function NoPoint: TMaybePoint;
begin
  Result.X := 0;
  Result.Y := 0;
  Result.Given := False;
end;

procedure Push(var List: TMaybePoints; const P: TMaybePoint);
begin
  SetLength(List, Length(List) + 1);
  List[High(List)] := P;
end;

procedure TakeAt(var List: TMaybePoints; Index: Integer);
var
  I: Integer;
begin
  for I := Index to High(List) - 1 do
    List[I] := List[I + 1];
  SetLength(List, Length(List) - 1);
end;

function CrossPoint(X0, Y0, X1, Y1, X2, Y2, X3, Y3: Double): TMaybePoint;
const
  Epsilon = 0.000001;
var
  Denominator, A, B: Double;
begin
  Result := NoPoint;
  Denominator := (Y3 - Y2) * (X1 - X0) - (X3 - X2) * (Y1 - Y0);
  if Denominator = 0 then
    Exit;
  A := ((X3 - X2) * (Y0 - Y2) - (Y3 - Y2) * (X0 - X2)) / Denominator;
  B := ((X1 - X0) * (Y0 - Y2) - (Y1 - Y0) * (X0 - X2)) / Denominator;
  if (A >= -Epsilon) and (A <= 1 + Epsilon) and (B >= -Epsilon) and (B <= 1 + Epsilon) then
    Result := Maybe(X0 + A * (X1 - X0), Y0 + A * (Y1 - Y0));
end;

function SegmentDistance(X1, Y1, X2, Y2, X, Y: Double): Double;
var
  Dot, Along: Double;
begin
  X2 := X2 - X1;
  Y2 := Y2 - Y1;
  X := X - X1;
  Y := Y - Y1;
  Dot := X * X2 + Y * Y2;
  if Dot <= 0 then
    Along := 0
  else
  begin
    X := X2 - X;
    Y := Y2 - Y;
    Dot := X * X2 + Y * Y2;
    if Dot <= 0 then
      Along := 0
    else
      Along := Dot * Dot / (X2 * X2 + Y2 * Y2);
  end;
  Result := Max(0, X * X + Y * Y - Along);
end;

{ ---- Outlines ---- }

{ Where the line between two points crosses the outline, next to the second point }
function CrossPolygon(const Outline: TPolygon; CenterX, CenterY, X, Y: Double): TMaybePoint;
var
  I: Integer;
  P: TMaybePoint;
  Square, Best: Double;
begin
  Result := NoPoint;
  Best := 0;
  for I := 0 to High(Outline) - 1 do
  begin
    P := CrossPoint(Outline[I].X, Outline[I].Y, Outline[I + 1].X, Outline[I + 1].Y, CenterX,
      CenterY, X, Y);
    if not P.Given then
      Continue;
    Square := Sqr(X - P.X) + Sqr(Y - P.Y);
    if not Result.Given or (Best > Square) then
    begin
      Best := Square;
      Result := P;
    end;
  end;
end;

function PolygonPerimeter(const Box: TDiagramRect; const Outline: TPolygon; X, Y: Double;
  Orthogonal: Boolean): TMaybePoint;
var
  CenterX, CenterY, FromX, FromY: Double;
begin
  Result := NoPoint;
  CenterX := Box.X + Box.Width / 2;
  CenterY := Box.Y + Box.Height / 2;
  if Orthogonal then
  begin
    FromX := CenterX;
    FromY := CenterY;
    if (X < Box.X) or (X > Box.X + Box.Width) then
    begin
      FromY := Y;
      Result := CrossPolygon(Outline, FromX, FromY, X, Y);
      if not Result.Given then
      begin
        if X > FromX then
          FromX := Box.X - 1
        else
          FromX := Box.X + Box.Width + 1;
        Result := CrossPolygon(Outline, FromX, FromY, X, Y);
      end;
    end
    else
    begin
      FromX := X;
      Result := CrossPolygon(Outline, FromX, FromY, X, Y);
      if not Result.Given and ((Y < Box.Y) or (Y > Box.Y + Box.Height)) then
      begin
        if Y > FromY then
          FromY := Box.Y - 1
        else
          FromY := Box.Y + Box.Height + 1;
        Result := CrossPolygon(Outline, FromX, FromY, X, Y);
      end;
    end;
  end;
  if not Result.Given then
    Result := CrossPolygon(Outline, CenterX, CenterY, X, Y);
end;

function RectanglePerimeter(const Box: TDiagramRect; X, Y: Double; Orthogonal: Boolean):
  TMaybePoint;
var
  CenterX, CenterY, Alpha, Beta, T: Double;
begin
  CenterX := Box.X + Box.Width / 2;
  CenterY := Box.Y + Box.Height / 2;
  Alpha := ArcTan2(Y - CenterY, X - CenterX);
  Beta := Pi / 2 - Alpha;
  T := ArcTan2(Box.Height, Box.Width);
  if (Alpha < -Pi + T) or (Alpha > Pi - T) then
    Result := Maybe(Box.X, CenterY - Box.Width * Tan(Alpha) / 2)
  else if Alpha < -T then
    Result := Maybe(CenterX - Box.Height * Tan(Beta) / 2, Box.Y)
  else if Alpha < T then
    Result := Maybe(Box.X + Box.Width, CenterY + Box.Width * Tan(Alpha) / 2)
  else
    Result := Maybe(CenterX + Box.Height * Tan(Beta) / 2, Box.Y + Box.Height);
  if not Orthogonal then
    Exit;
  if (X >= Box.X) and (X <= Box.X + Box.Width) then
    Result.X := X
  else if (Y >= Box.Y) and (Y <= Box.Y + Box.Height) then
    Result.Y := Y;
  if X < Box.X then
    Result.X := Box.X
  else if X > Box.X + Box.Width then
    Result.X := Box.X + Box.Width;
  if Y < Box.Y then
    Result.Y := Box.Y
  else if Y > Box.Y + Box.Height then
    Result.Y := Box.Y + Box.Height;
end;

function EllipsePerimeter(const Box: TDiagramRect; X, Y: Double; Orthogonal: Boolean):
  TMaybePoint;
var
  A, B, CenterX, CenterY, DX, DY, T: Double;
begin
  A := Box.Width / 2;
  B := Box.Height / 2;
  CenterX := Box.X + A;
  CenterY := Box.Y + B;
  DX := Int(Millionth(X - CenterX));
  DY := Int(Millionth(Y - CenterY));
  if DX = 0 then
  begin
    if DY = 0 then
      Exit(Maybe(X, Y));
    Exit(Maybe(CenterX, CenterY + B * Sign(DY)));
  end;
  if Orthogonal then
  begin
    if (Y >= Box.Y) and (Y <= Box.Y + Box.Height) and (B > 0) then
    begin
      T := Sqrt(Max(0, A * A * (1 - Sqr(Y - CenterY) / (B * B))));
      if X <= Box.X then
        T := -T;
      Exit(Maybe(CenterX + T, Y));
    end;
    if (X >= Box.X) and (X <= Box.X + Box.Width) and (A > 0) then
    begin
      T := Sqrt(Max(0, B * B * (1 - Sqr(X - CenterX) / (A * A))));
      if Y <= Box.Y then
        T := -T;
      Exit(Maybe(X, CenterY + T));
    end;
  end;
  T := Sqrt(B * B * DX * DX + A * A * DY * DY);
  if T = 0 then
    Exit(Maybe(CenterX, CenterY));
  T := A * B / T;
  Result := Maybe(CenterX + T * DX, CenterY + T * DY);
end;

function RhombusPerimeter(const Box: TDiagramRect; X, Y: Double; Orthogonal: Boolean):
  TMaybePoint;
var
  CenterX, CenterY, ToX, ToY, EdgeX, EdgeY: Double;
begin
  CenterX := Box.X + Box.Width / 2;
  CenterY := Box.Y + Box.Height / 2;
  if CenterX = X then
  begin
    if CenterY > Y then
      Exit(Maybe(CenterX, Box.Y));
    Exit(Maybe(CenterX, Box.Y + Box.Height));
  end;
  if CenterY = Y then
  begin
    if CenterX > X then
      Exit(Maybe(Box.X, CenterY));
    Exit(Maybe(Box.X + Box.Width, CenterY));
  end;
  ToX := CenterX;
  ToY := CenterY;
  if Orthogonal then
    if (X >= Box.X) and (X <= Box.X + Box.Width) then
      ToX := X
    else if (Y >= Box.Y) and (Y <= Box.Y + Box.Height) then
      ToY := Y;
  EdgeX := Box.X;
  if X >= CenterX then
    EdgeX := Box.X + Box.Width;
  EdgeY := Box.Y;
  if Y >= CenterY then
    EdgeY := Box.Y + Box.Height;
  Result := CrossPoint(X, Y, ToX, ToY, CenterX, EdgeY, EdgeX, CenterY);
end;

function TrianglePerimeter(const Box: TDiagramRect; const Direction: string; X, Y: Double;
  Orthogonal: Boolean): TMaybePoint;
var
  North, South, West, Vertical, AtBase: Boolean;
  CenterX, CenterY, Alpha, T: Double;
  Start, Corner, Finish: TDiagramPoint;
begin
  North := Direction = 'north';
  South := Direction = 'south';
  West := Direction = 'west';
  Vertical := North or South;
  CenterX := Box.X + Box.Width / 2;
  CenterY := Box.Y + Box.Height / 2;
  Start := DiagramPoint(Box.X, Box.Y);
  Corner := DiagramPoint(Box.X + Box.Width, CenterY);
  Finish := DiagramPoint(Box.X, Box.Y + Box.Height);
  if North then
  begin
    Start := Finish;
    Corner := DiagramPoint(CenterX, Box.Y);
    Finish := DiagramPoint(Box.X + Box.Width, Box.Y + Box.Height);
  end
  else if South then
  begin
    Corner := DiagramPoint(CenterX, Box.Y + Box.Height);
    Finish := DiagramPoint(Box.X + Box.Width, Box.Y);
  end
  else if West then
  begin
    Start := DiagramPoint(Box.X + Box.Width, Box.Y);
    Corner := DiagramPoint(Box.X, CenterY);
    Finish := DiagramPoint(Box.X + Box.Width, Box.Y + Box.Height);
  end;
  if Vertical then
  begin
    Alpha := ArcTan2(X - CenterX, Y - CenterY);
    T := ArcTan2(Box.Width, Box.Height);
  end
  else
  begin
    Alpha := ArcTan2(Y - CenterY, X - CenterX);
    T := ArcTan2(Box.Height, Box.Width);
  end;
  if North or West then
    AtBase := (Alpha > -T) and (Alpha < T)
  else
    AtBase := (Alpha < -Pi + T) or (Alpha > Pi - T);
  if AtBase then
  begin
    if Orthogonal and ((Vertical and (X >= Start.X) and (X <= Finish.X)) or
      (not Vertical and (Y >= Start.Y) and (Y <= Finish.Y))) then
    begin
      if Vertical then
        Exit(Maybe(X, Start.Y));
      Exit(Maybe(Start.X, Y));
    end;
    if North then
      Exit(Maybe(CenterX + Box.Height * Tan(Alpha) / 2, Box.Y + Box.Height));
    if South then
      Exit(Maybe(CenterX - Box.Height * Tan(Alpha) / 2, Box.Y));
    if West then
      Exit(Maybe(Box.X + Box.Width, CenterY + Box.Width * Tan(Alpha) / 2));
    Exit(Maybe(Box.X, CenterY - Box.Width * Tan(Alpha) / 2));
  end;
  if Orthogonal then
    if (Y >= Box.Y) and (Y <= Box.Y + Box.Height) then
    begin
      if not Vertical then
        if West then
          CenterX := Box.X + Box.Width
        else
          CenterX := Box.X;
      CenterY := Y;
    end
    else if (X >= Box.X) and (X <= Box.X + Box.Width) then
    begin
      CenterX := X;
      if Vertical then
        if North then
          CenterY := Box.Y + Box.Height
        else
          CenterY := Box.Y;
    end;
  if (Vertical and (X <= Box.X + Box.Width / 2)) or
    (not Vertical and (Y <= Box.Y + Box.Height / 2)) then
    Result := CrossPoint(X, Y, CenterX, CenterY, Start.X, Start.Y, Corner.X, Corner.Y)
  else
    Result := CrossPoint(X, Y, CenterX, CenterY, Corner.X, Corner.Y, Finish.X, Finish.Y);
  if not Result.Given then
    Result := Maybe(CenterX, CenterY);
end;

{ The outline of a shape that is drawn from the left to the right, turned to its direction }
function DirectedOutline(const Box: TDiagramRect; const Points: array of Double;
  const Direction: string): TPolygon;
var
  I, Count: Integer;
  X, Y, CenterX, CenterY: Double;
begin
  Count := Length(Points) div 2;
  SetLength(Result, Count + 1);
  CenterX := Box.X + Box.Width / 2;
  CenterY := Box.Y + Box.Height / 2;
  for I := 0 to Count - 1 do
  begin
    X := Points[I * 2];
    Y := Points[I * 2 + 1];
    if (Direction = 'north') or (Direction = 'south') then
    begin
      X := CenterX + X - Box.Height / 2;
      Y := CenterY + Y - Box.Width / 2;
    end
    else
    begin
      X := Box.X + X;
      Y := Box.Y + Y;
    end;
    if Direction = 'north' then
      Result[I] := Turned(X, Y, 0, -1, CenterX, CenterY)
    else if Direction = 'west' then
      Result[I] := Turned(X, Y, -1, 0, CenterX, CenterY)
    else if Direction = 'south' then
      Result[I] := Turned(X, Y, 0, 1, CenterX, CenterY)
    else
      Result[I] := DiagramPoint(X, Y);
  end;
  Result[Count] := Result[0];
end;

{ How much of a side is cut off by the shapes whose "size" is a part of it or, with "fixedSize", a
  length }
function CutOf(Style: TCellStyle; Side, Part, Fixed: Double): Double;
begin
  if Style.Text('fixedSize', '0') <> '0' then
    Result := Clamp(Style.Number('size', Fixed), 0, Side)
  else
    Result := Side * Clamp(Style.Number('size', Part), 0, 1);
end;

function CalloutPerimeter(const Box: TDiagramRect; Style: TCellStyle; X, Y: Double;
  Orthogonal: Boolean): TMaybePoint;
var
  Direction, FlipKey: string;
  Size, W, H, DX, DX2, Base, Tail: Double;
  Body: TDiagramRect;
  P: TMaybePoint;
  AtStart: Boolean;
begin
  Direction := Style.Text('direction', 'east');
  Size := Clamp(Style.Number('size', 30), 0, Box.Height);
  Tail := RoundUp(Size);
  Body := Box;
  { The side with the tail does not belong to the body. }
  FlipKey := 'flipV';
  if (Direction = 'north') or (Direction = 'south') then
    FlipKey := 'flipH';
  AtStart := (Direction = 'south') or (Direction = 'west');
  if Style.Flag(FlipKey) then
    AtStart := not AtStart;
  if (Direction = 'north') or (Direction = 'south') then
  begin
    if AtStart then
      Body.X := Body.X + Tail;
    Body.Width := Body.Width - Tail;
  end
  else
  begin
    if AtStart then
      Body.Y := Body.Y + Tail;
    Body.Height := Body.Height - Tail;
  end;
  Result := RectanglePerimeter(Body, X, Y, Orthogonal);
  if not Orthogonal or Style.Flag(FlipKey) then
    Exit;
  W := Box.Width;
  H := Box.Height;
  if (Direction = 'north') or (Direction = 'south') then
  begin
    W := Box.Height;
    H := Box.Width;
  end;
  Size := Clamp(Style.Number('size', 30), 0, H);
  DX := W * Clamp(Style.Number('position', 0.5), 0, 1);
  DX2 := W * Clamp(Style.Number('position2', 0.5), 0, 1);
  Base := Clamp(Style.Number('base', 20), 0, W);
  P := PolygonPerimeter(Box, DirectedOutline(Box, [0, 0, W, 0, W, H - Size, Min(W, DX + Base),
    H - Size, DX2, H, Max(0, DX), H - Size, 0, H - Size], Direction), X, Y, True);
  if P.Given and (Min(Abs(P.X - X), Abs(P.Y - Y)) < 0.01) and
    (Max(Abs(P.X - Result.X), Abs(P.Y - Result.Y)) > 0.5) then
    Result := P;
end;

function PerimeterOf(const Name: string; const Box: TDiagramRect; Style: TCellStyle; X, Y: Double;
  Orthogonal: Boolean): TMaybePoint;
var
  Direction: string;
  W, H, CX, CY, Cut, Wide: Double;
  Vertical: Boolean;

  function Around(const Points: array of Double; const Turn: string): TMaybePoint;
  begin
    Result := PolygonPerimeter(Box, DirectedOutline(Box, Points, Turn), X, Y, Orthogonal);
  end;

  { Beside a line through the middle }
  function Beside(Next, Middle: Double): Double;
  begin
    Result := Style.Number('strokeWidth', 1) / 2 - 1;
    if (Name = 'backbonePerimeter') and Style.Has('backboneSize') then
      Result := Result + Style.Number('backboneSize') / 2 - 1;
    if Next < Middle then
      Result := -(Result + 1);
    Result := Middle + Result;
  end;

begin
  Result := NoPoint;
  Direction := Style.Text('direction', 'east');
  Vertical := (Direction = 'north') or (Direction = 'south');
  W := Box.Width;
  H := Box.Height;
  CX := Box.X + W / 2;
  CY := Box.Y + H / 2;
  if Name = 'rectanglePerimeter' then
    Result := RectanglePerimeter(Box, X, Y, Orthogonal)
  else if Name = 'orthogonalPerimeter' then
    Result := RectanglePerimeter(Box, X, Y, True)
  else if (Name = 'ellipsePerimeter') or (Name = 'cloudPerimeter') then
    Result := EllipsePerimeter(Box, X, Y, Orthogonal)
  else if Name = 'rhombusPerimeter' then
    Result := RhombusPerimeter(Box, X, Y, Orthogonal)
  else if Name = 'trianglePerimeter' then
    Result := TrianglePerimeter(Box, Direction, X, Y, Orthogonal)
  else if Name = 'centerPerimeter' then
    Result := Maybe(CX, CY)
  else if Name = 'calloutPerimeter' then
    Result := CalloutPerimeter(Box, Style, X, Y, Orthogonal)
  else if Name = 'lifelinePerimeter' then
  begin
    Cut := Style.Number('size', 40);
    Wide := Box.Y + H;
    if Style.Flag('lifelineMirror') then
      Wide := Wide - Cut;
    Result := Maybe(Beside(X, CX), Min(Wide, Max(Box.Y + Cut, Y)));
  end
  else if Name = 'backbonePerimeter' then
  begin
    if Vertical then
      Result := Maybe(Beside(X, CX), Clamp(Y, Box.Y, Box.Y + H))
    else
      Result := Maybe(Clamp(X, Box.X, Box.X + W), Beside(Y, CY));
  end
  else
  begin
    { The rest are shapes with corners, given as they are when they point to the right. }
    if Vertical then
    begin
      Wide := H;
      H := W;
      W := Wide;
    end;
    if Name = 'parallelogramPerimeter' then
    begin
      Cut := CutOf(Style, W, 0.2, 20);
      if not Vertical and (Style.Text('fixedSize', '0') <> '0') then
        Cut := Min(Cut, W / 2);
      { It looks the same from the other side. }
      if Vertical then
        Result := Around([Cut, 0, W, 0, W - Cut, H, 0, H], 'south')
      else
        Result := Around([Cut, 0, W, 0, W - Cut, H, 0, H], 'east');
    end
    else if Name = 'trapezoidPerimeter' then
    begin
      Cut := CutOf(Style, W, 0.2, 20);
      if (Direction = 'east') and (Style.Text('fixedSize', '0') <> '0') then
        Cut := Min(Cut, W / 2);
      Result := Around([Cut, 0, W - Cut, 0, W, H, 0, H], Direction);
    end
    else if Name = 'stepPerimeter' then
    begin
      Cut := CutOf(Style, W, 0.2, 20);
      Result := Around([0, 0, W - Cut, 0, W, H / 2, W - Cut, H, 0, H, Cut, H / 2], Direction);
    end
    else if (Name = 'hexagonPerimeter2') or (Name = 'hexagonPerimeter') then
    begin
      Cut := W / 4;
      if Name = 'hexagonPerimeter2' then
        Cut := CutOf(Style, W, 0.25, 20);
      Result := Around([Cut, 0, W - Cut, 0, W, H / 2, W - Cut, H, Cut, H, 0, H / 2], Direction);
    end;
  end;
end;

{ ---- Ends of lines ---- }

function GrownBox(Place: TCellPlace; Border: Double): TDiagramRect;
begin
  Border := Border + Place.Style.Number('perimeterSpacing');
  Result := DiagramRect(Place.Box.X - Border, Place.Box.Y - Border, Place.Box.Width + 2 * Border,
    Place.Box.Height + 2 * Border);
end;

function PerimeterPoint(Place: TCellPlace; X, Y: Double; Orthogonal: Boolean; Border: Double):
  TDiagramPoint;
var
  Name: string;
  Box: TDiagramRect;
  P: TMaybePoint;
  FlipH, FlipV: Boolean;
begin
  Name := Place.Style.Text('perimeter');
  if (Name <> '') and not Place.IsEdge then
  begin
    Box := GrownBox(Place, Border);
    if (Box.Width > 0) or (Box.Height > 0) then
    begin
      FlipH := Place.Style.Flag('flipH');
      FlipV := Place.Style.Flag('flipV');
      if FlipH then
        X := 2 * Box.X + Box.Width - X;
      if FlipV then
        Y := 2 * Box.Y + Box.Height - Y;
      P := PerimeterOf(Name, Box, Place.Style, X, Y, Orthogonal);
      if P.Given then
      begin
        if FlipH then
          P.X := 2 * Box.X + Box.Width - P.X;
        if FlipV then
          P.Y := 2 * Box.Y + Box.Height - P.Y;
        Exit(DiagramPoint(P.X, P.Y));
      end;
    end;
  end;
  if Place.IsEdge then
    Result := Place.PointAt(0, 0, 0, 0)
  else
    Result := DiagramPoint(Place.CenterX, Place.CenterY);
end;

function OutlinePoint(Place: TCellPlace; X, Y: Double): TDiagramPoint;
var
  P: TDiagramPoint;
begin
  P := TurnPoint(X, Y, -Place.Rotation, Place.CenterX, Place.CenterY);
  P := PerimeterPoint(Place, P.X, P.Y, False, 0);
  Result := TurnPoint(P.X, P.Y, Place.Rotation, Place.CenterX, Place.CenterY);
end;

{ The end of a line that its style puts at a place of the shape }
function FixedEnd(Edge, Terminal: TCellPlace; AtSource: Boolean): TMaybePoint;
var
  Look, Shape: TCellStyle;
  Prefix, Direction: string;
  Box: TDiagramRect;
  CenterX, CenterY, X, Y, Turn, Rotation, Swap: Double;
  FlipH, FlipV: Boolean;
  P: TDiagramPoint;

  function QuarterTurn(const Point: TDiagramPoint): TDiagramPoint;
  begin
    Result := Point;
    if Turn <> 0 then
      Result := Turned(Point.X, Point.Y, RoundUp(Cos(DegToRad(Turn))), RoundUp(Sin(DegToRad(
        Turn))), CenterX, CenterY);
  end;

begin
  Result := NoPoint;
  Look := Edge.Style;
  if Terminal <> nil then
  begin
    if Terminal.Style.Text('perimeter') = 'centerPerimeter' then
      Exit(Maybe(Terminal.CenterX, Terminal.CenterY));
    Prefix := 'entry';
    if AtSource then
      Prefix := 'exit';
    if not Look.Has(Prefix + 'X') or not Look.Has(Prefix + 'Y') then
      Exit;
    Shape := Terminal.Style;
    Box := GrownBox(Terminal, 0);
    CenterX := Box.X + Box.Width / 2;
    CenterY := Box.Y + Box.Height / 2;
    Direction := Shape.Text('direction');
    Turn := 0;
    if Shape.Flag('anchorPointDirection', True) then
    begin
      if Direction = 'north' then
        Turn := 270
      else if Direction = 'west' then
        Turn := 180
      else if Direction = 'south' then
        Turn := 90;
    end;
    { Without the older way, the box is turned even when the points are not. }
    if ((Direction = 'north') or (Direction = 'south')) and
      ((Turn <> 0) or not Shape.Flag('legacyAnchorPoints', True)) then
    begin
      Swap := Box.Width;
      Box.Width := Box.Height;
      Box.Height := Swap;
      Box.X := CenterX - Box.Width / 2;
      Box.Y := CenterY - Box.Height / 2;
    end;
    X := Box.X + Look.Number(Prefix + 'X') * Box.Width + Look.Number(Prefix + 'Dx');
    Y := Box.Y + Look.Number(Prefix + 'Y') * Box.Height + Look.Number(Prefix + 'Dy');
    P := DiagramPoint(X, Y);
    Rotation := Shape.Number('rotation');
    FlipH := Shape.Flag('flipH') and not Terminal.IsEdge;
    FlipV := Shape.Flag('flipV') and not Terminal.IsEdge;
    if (Direction = 'north') or (Direction = 'south') then
    begin
      FlipH := FlipV;
      FlipV := Shape.Flag('flipH') and not Terminal.IsEdge;
    end;
    if Shape.Flag('legacyAnchorPoints', True) then
    begin
      if Look.Flag(Prefix + 'Perimeter', True) then
      begin
        P := QuarterTurn(P);
        P := PerimeterPoint(Terminal, P.X, P.Y, False, 0);
        Turn := 0;
      end
      else
      begin
        if FlipH then
          P.X := 2 * CenterX - P.X;
        if FlipV then
          P.Y := 2 * CenterY - P.Y;
      end;
      P := TurnPoint(P.X, P.Y, Rotation + Turn, CenterX, CenterY);
    end
    else
    begin
      if FlipH then
        P.X := 2 * CenterX - P.X;
      if FlipV then
        P.Y := 2 * CenterY - P.Y;
      P := QuarterTurn(P);
      if Look.Flag(Prefix + 'Perimeter', True) then
        P := PerimeterPoint(Terminal, P.X, P.Y, False, 0);
      P := TurnPoint(P.X, P.Y, Rotation, CenterX, CenterY);
    end;
    Result := Maybe(P.X, P.Y);
  end
  else if AtSource and Edge.Cell.HasSourcePoint then
    Result := Maybe(Edge.Cell.SourcePoint.X + Edge.OriginX, Edge.Cell.SourcePoint.Y + Edge.OriginY)
  else if not AtSource and Edge.Cell.HasTargetPoint then
    Result := Maybe(Edge.Cell.TargetPoint.X + Edge.OriginX, Edge.Cell.TargetPoint.Y + Edge.OriginY);
end;

{ ---- Ways of lines ---- }

type
  TWayKind = (wkNone, wkOrthogonal, wkSegment, wkElbow, wkSideToSide, wkTopToBottom, wkEntity,
    wkLoop);

  { What the ends of a line are for the calculation of its way: a shape, or a point }
  TTerminal = record
    Given: Boolean;
    Place: TCellPlace;
    Box: TDiagramRect;
  end;

function WayKindOf(Style: TCellStyle): TWayKind;
var
  Name: string;
begin
  Result := wkNone;
  if Style.Flag('noEdgeStyle') then
    Exit;
  Name := Style.Text('edgeStyle');
  if Name = 'orthogonalEdgeStyle' then
    Result := wkOrthogonal
  else if Name = 'segmentEdgeStyle' then
    Result := wkSegment
  else if Name = 'elbowEdgeStyle' then
    Result := wkElbow
  else if Name = 'sideToSideEdgeStyle' then
    Result := wkSideToSide
  else if Name = 'topToBottomEdgeStyle' then
    Result := wkTopToBottom
  else if Name = 'entityRelationEdgeStyle' then
    Result := wkEntity
  else if Name = 'loopEdgeStyle' then
    Result := wkLoop;
end;

function TerminalOf(Place: TCellPlace): TTerminal;
begin
  Result.Place := Place;
  Result.Given := Place <> nil;
  Result.Box := DiagramRect(0, 0, 0, 0);
  if Place <> nil then
    Result.Box := Place.Box;
end;

{ A fixed end takes the place of the shape. }
procedure PutPoint(var Terminal: TTerminal; const P: TMaybePoint);
begin
  if not P.Given then
    Exit;
  Terminal.Given := True;
  Terminal.Place := nil;
  Terminal.Box := DiagramRect(P.X, P.Y, 0, 0);
end;

function RoutingX(const Terminal: TTerminal): Double;
begin
  Result := Terminal.Box.X + Terminal.Box.Width / 2;
  if Terminal.Place <> nil then
    Result := Result + Terminal.Place.Style.Number('routingCenterX') * Terminal.Box.Width;
end;

function RoutingY(const Terminal: TTerminal): Double;
begin
  Result := Terminal.Box.Y + Terminal.Box.Height / 2;
  if Terminal.Place <> nil then
    Result := Result + Terminal.Place.Style.Number('routingCenterY') * Terminal.Box.Height;
end;

function ReverseSides(Sides: Integer): Integer;
begin
  Result := ((Sides and MaskWest) shl 3) or ((Sides and MaskNorth) shl 1) or
    ((Sides and MaskSouth) shr 1) or ((Sides and MaskEast) shr 3);
end;

{ The sides at which a line may touch a shape }
function SidesOf(Terminal, Edge: TCellPlace; AtSource: Boolean; Default: Integer): Integer;
const
  { West, north, east, south: each quarter turn goes one on. }
  Turns: array[0..3] of Integer = (MaskWest, MaskNorth, MaskEast, MaskSouth);
var
  Text: string;
  Rotation: Double;
  Quarter: Integer;
begin
  Text := 'targetPortConstraint';
  if AtSource then
    Text := 'sourcePortConstraint';
  Text := Terminal.Style.Text('portConstraint', Edge.Style.Text(Text));
  if Text = '' then
    Exit(Default);
  Rotation := 0;
  if Terminal.Style.Flag('portConstraintRotation') then
    Rotation := Terminal.Style.Number('rotation');
  Quarter := 0;
  if Rotation > 45 then
  begin
    Quarter := 1;
    if Rotation >= 135 then
      Quarter := 2;
  end
  else if Rotation < -45 then
  begin
    Quarter := 3;
    if Rotation <= -135 then
      Quarter := 2;
  end;
  Result := 0;
  if Pos('west', Text) > 0 then
    Result := Result or Turns[Quarter];
  if Pos('north', Text) > 0 then
    Result := Result or Turns[(1 + Quarter) mod 4];
  if Pos('east', Text) > 0 then
    Result := Result or Turns[(2 + Quarter) mod 4];
  if Pos('south', Text) > 0 then
    Result := Result or Turns[(3 + Quarter) mod 4];
end;

type
  TPair = array[0..1] of Integer;

  { The way of one line. Way begins with its first end, which may be missing, and the points are
    added to it. }
  TWayFinder = class
  private
    FEdge: TCellPlace;
    { The points that were set by hand, on the page }
    FHints: TMaybePoints;
    { The fixed ends }
    FStart, FFinish: TMaybePoint;
    FSource, FTarget: TTerminal;
    procedure Add(X, Y: Double);
    function OutsideBoth(X, Y: Double): Boolean;
    function JettySize(AtSource: Boolean): Double;
    procedure SideToSide;
    procedure TopToBottom;
    procedure Elbow;
    procedure Entity;
    procedure Loop;
    procedure Segment;
    procedure Orthogonal;
  public
    Way: TMaybePoints;
    procedure Run(Kind: TWayKind);
  end;

procedure TWayFinder.Add(X, Y: Double);
begin
  Push(Way, Maybe(X, Y));
end;

function TWayFinder.OutsideBoth(X, Y: Double): Boolean;
begin
  Result := not RectHolds(FTarget.Box, X, Y) and not RectHolds(FSource.Box, X, Y);
end;

function TWayFinder.JettySize(AtSource: Boolean): Double;
const
  Buffer = 10;
var
  Style: TCellStyle;
  Text, Prefix: string;
begin
  Style := FEdge.Style;
  Prefix := 'target';
  if AtSource then
    Prefix := 'source';
  Text := Style.Text(Prefix + 'JettySize', Style.Text('jettySize'));
  if Text <> 'auto' then
  begin
    if (Text = '') or not ReadNumber(Text, Result) then
      Result := Buffer;
    Exit;
  end;
  Prefix := 'end';
  if AtSource then
    Prefix := 'start';
  if Style.Has(Prefix + 'Arrow') then
    Result := Max(2, Ceil((Style.Number(Prefix + 'Size', 6) + Buffer) / Buffer)) * Buffer
  else
    Result := 2 * Buffer;
end;

procedure TWayFinder.SideToSide;
var
  L, R, X, Y1, Y2, T, B: Double;
  Hint: TMaybePoint;
  Before: Integer;
begin
  Hint := NoPoint;
  if Length(FHints) > 0 then
    Hint := FHints[0];
  PutPoint(FSource, FStart);
  PutPoint(FTarget, FFinish);
  if not FSource.Given or not FTarget.Given then
    Exit;
  L := Max(FSource.Box.X, FTarget.Box.X);
  R := Min(FSource.Box.X + FSource.Box.Width, FTarget.Box.X + FTarget.Box.Width);
  if Hint.Given then
    X := Hint.X
  else
    X := RoundUp(Millionth(R + (L - R) / 2));
  Y1 := RoutingY(FSource);
  Y2 := RoutingY(FTarget);
  if Hint.Given then
  begin
    if (Hint.Y >= FSource.Box.Y) and (Hint.Y <= FSource.Box.Y + FSource.Box.Height) then
      Y1 := Hint.Y;
    if (Hint.Y >= FTarget.Box.Y) and (Hint.Y <= FTarget.Box.Y + FTarget.Box.Height) then
      Y2 := Hint.Y;
  end;
  Before := Length(Way);
  if OutsideBoth(X, Y1) then
    Add(X, Y1);
  if OutsideBoth(X, Y2) then
    Add(X, Y2);
  if Length(Way) > Before then
    Exit;
  if Hint.Given then
  begin
    if OutsideBoth(X, Hint.Y) then
      Add(X, Hint.Y);
  end
  else
  begin
    T := Max(FSource.Box.Y, FTarget.Box.Y);
    B := Min(FSource.Box.Y + FSource.Box.Height, FTarget.Box.Y + FTarget.Box.Height);
    Add(X, T + (B - T) / 2);
  end;
end;

procedure TWayFinder.TopToBottom;
var
  L, R, X, Y, T, B: Double;
  Hint: TMaybePoint;
  Before: Integer;
begin
  Hint := NoPoint;
  if Length(FHints) > 0 then
    Hint := FHints[0];
  PutPoint(FSource, FStart);
  PutPoint(FTarget, FFinish);
  if not FSource.Given or not FTarget.Given then
    Exit;
  T := Max(FSource.Box.Y, FTarget.Box.Y);
  B := Min(FSource.Box.Y + FSource.Box.Height, FTarget.Box.Y + FTarget.Box.Height);
  X := RoutingX(FSource);
  if Hint.Given and (Hint.X >= FSource.Box.X) and (Hint.X <= FSource.Box.X + FSource.Box.Width) then
    X := Hint.X;
  if Hint.Given then
    Y := Hint.Y
  else
    Y := RoundUp(Millionth(B + (T - B) / 2));
  Before := Length(Way);
  if OutsideBoth(X, Y) then
    Add(X, Y);
  if Hint.Given and (Hint.X >= FTarget.Box.X) and (Hint.X <= FTarget.Box.X + FTarget.Box.Width) then
    X := Hint.X
  else
    X := RoutingX(FTarget);
  if OutsideBoth(X, Y) then
    Add(X, Y);
  if Length(Way) > Before then
    Exit;
  if Hint.Given then
  begin
    if OutsideBoth(Hint.X, Y) then
      Add(Hint.X, Y);
  end
  else
  begin
    L := Max(FSource.Box.X, FTarget.Box.X);
    R := Min(FSource.Box.X + FSource.Box.Width, FTarget.Box.X + FTarget.Box.Width);
    Add(L + (R - L) / 2, Y);
  end;
end;

procedure TWayFinder.Elbow;
var
  Vertical, Horizontal: Boolean;
  All: TDiagramRect;
begin
  Vertical := False;
  Horizontal := False;
  if FSource.Given and FTarget.Given then
    if Length(FHints) > 0 then
    begin
      All := JoinRects(FSource.Box, FTarget.Box);
      Vertical := (FHints[0].Y < All.Y) or (FHints[0].Y > All.Y + All.Height);
      Horizontal := (FHints[0].X < All.X) or (FHints[0].X > All.X + All.Width);
    end
    else
    begin
      Vertical := Millionth(Max(FSource.Box.X, FTarget.Box.X)) =
        Millionth(Min(FSource.Box.X + FSource.Box.Width, FTarget.Box.X + FTarget.Box.Width));
      if not Vertical then
        Horizontal := Millionth(Max(FSource.Box.Y, FTarget.Box.Y)) =
          Millionth(Min(FSource.Box.Y + FSource.Box.Height, FTarget.Box.Y + FTarget.Box.Height));
    end;
  if not Horizontal and (Vertical or (FEdge.Style.Text('elbow') = 'vertical')) then
    TopToBottom
  else
    SideToSide;
end;

procedure TWayFinder.Entity;
var
  Segment, SourceEnd, TargetEnd, X0, Y0, X1, Y1, StartX, FinishX, X: Double;
  SourceLeft, TargetLeft: Boolean;
  Sides: Integer;
begin
  Segment := FEdge.Style.Number('segment', 30);
  SourceLeft := False;
  TargetLeft := True;
  if FSource.Given then
    if FSource.Place.Cell.Relative then
      SourceLeft := FSource.Place.Cell.X <= 0.5
    else if FTarget.Given then
    begin
      TargetEnd := FTarget.Box.X + FTarget.Box.Width;
      if FFinish.Given then
        TargetEnd := FFinish.X;
      SourceEnd := FSource.Box.X;
      if FStart.Given then
        SourceEnd := FStart.X;
      SourceLeft := Millionth(TargetEnd) < Millionth(SourceEnd);
    end;
  if FTarget.Given then
    if FTarget.Place.Cell.Relative then
      TargetLeft := FTarget.Place.Cell.X <= 0.5
    else if FSource.Given or FStart.Given then
    begin
      SourceEnd := FSource.Box.X + FSource.Box.Width;
      if FStart.Given then
        SourceEnd := FStart.X;
      TargetEnd := FTarget.Box.X;
      if FFinish.Given then
        TargetEnd := FFinish.X;
      TargetLeft := Millionth(SourceEnd) < Millionth(TargetEnd);
    end;
  if FStart.Given then
    PutPoint(FSource, FStart)
  else if FSource.Given then
  begin
    Sides := SidesOf(FSource.Place, FEdge, True, 0);
    if (Sides <> 0) and (Sides <> MaskWest or MaskEast) then
      SourceLeft := Sides = MaskWest;
  end
  else
    Exit;
  if FFinish.Given then
    PutPoint(FTarget, FFinish)
  else if FTarget.Given then
  begin
    Sides := SidesOf(FTarget.Place, FEdge, False, 0);
    if (Sides <> 0) and (Sides <> MaskWest or MaskEast) then
      TargetLeft := Sides = MaskWest;
  end;
  if not FSource.Given or not FTarget.Given then
    Exit;
  X0 := FSource.Box.X;
  StartX := X0 - Segment;
  if not SourceLeft then
  begin
    X0 := X0 + FSource.Box.Width;
    StartX := X0 + Segment;
  end;
  X1 := FTarget.Box.X;
  FinishX := X1 - Segment;
  if not TargetLeft then
  begin
    X1 := X1 + FTarget.Box.Width;
    FinishX := X1 + Segment;
  end;
  Y0 := RoutingY(FSource);
  Y1 := RoutingY(FTarget);
  if SourceLeft = TargetLeft then
  begin
    if SourceLeft then
      X := Min(X0, X1) - Segment
    else
      X := Max(X0, X1) + Segment;
    Add(X, Y0);
    Add(X, Y1);
  end
  else if (Millionth(StartX) < Millionth(FinishX)) = SourceLeft then
  begin
    Add(StartX, Y0);
    Add(StartX, Y0 + (Y1 - Y0) / 2);
    Add(FinishX, Y0 + (Y1 - Y0) / 2);
    Add(FinishX, Y1);
  end
  else
  begin
    Add(StartX, Y0);
    Add(FinishX, Y1);
  end;
end;

procedure TWayFinder.Loop;
var
  I: Integer;
  Hint: TMaybePoint;
  X, Y, DX, DY, Segment: Double;
  Direction: string;
  Box: TDiagramRect;
begin
  if FStart.Given and FFinish.Given then
  begin
    for I := 0 to High(FHints) do
      Add(FHints[I].X, FHints[I].Y);
    Exit;
  end;
  if not FSource.Given then
    Exit;
  Box := FSource.Box;
  Hint := NoPoint;
  if Length(FHints) > 0 then
  begin
    Hint := FHints[0];
    if RectHolds(Box, Hint.X, Hint.Y) then
      Hint := NoPoint;
  end;
  X := 0;
  Y := 0;
  DX := 0;
  DY := 0;
  Segment := FEdge.Style.Number('segment', 10);
  Direction := FEdge.Style.Text('direction', 'west');
  if (Direction = 'north') or (Direction = 'south') then
  begin
    X := RoutingX(FSource);
    DX := Segment;
  end
  else
  begin
    Y := RoutingY(FSource);
    DY := Segment;
  end;
  if Hint.Given and (Hint.X >= Box.X) and (Hint.X <= Box.X + Box.Width) then
  begin
    X := RoutingX(FSource);
    DX := Max(Abs(X - Hint.X), DY);
    Y := Hint.Y;
    DY := 0;
  end
  else if Hint.Given then
  begin
    X := Hint.X;
    DY := Max(Abs(Y - Hint.Y), DY);
  end
  else if Direction = 'north' then
    Y := Box.Y - 2 * DX
  else if Direction = 'south' then
    Y := Box.Y + Box.Height + 2 * DX
  else if Direction = 'east' then
    X := Box.X - 2 * DY
  else
    X := Box.X + Box.Width + 2 * DY;
  Add(X - DX, Y - DY);
  Add(X + DX, Y + DY);
end;

{ To the tenths that the ways with right angles are calculated with }
function TenthPoint(const P: TMaybePoint): TMaybePoint;
begin
  Result := P;
  Result.X := Tenth(Millionth(P.X));
  Result.Y := Tenth(Millionth(P.Y));
end;

function TenthBox(const Box: TDiagramRect): TDiagramRect;
begin
  Result := DiagramRect(Tenth(Millionth(Box.X)), Tenth(Millionth(Box.Y)),
    Tenth(Millionth(Box.Width)), Tenth(Millionth(Box.Height)));
end;

procedure TWayFinder.Segment;
var
  Source, Target: TTerminal;
  Start, Finish, Hint, P, Last, EndPoint, CurrentPoint, CurrentHint: TMaybePoint;
  Hints, Found: TMaybePoints;
  Horizontal, FixedAlongX, FixedAlongY, InRow, InColumn, HasEnd: Boolean;
  Row, Column: Boolean;
  Current: TTerminal;
  I: Integer;

  procedure Clean(var Point: TMaybePoint; const Fixed: TMaybePoint);
  begin
    if not Fixed.Given then
      Exit;
    if Abs(Point.X - Fixed.X) < 1 then
      Point.X := Fixed.X;
    if Abs(Point.Y - Fixed.Y) < 1 then
      Point.Y := Fixed.Y;
  end;

  function OutOfRow(const Fixed: TMaybePoint; const Terminal: TTerminal): Boolean;
  begin
    if Fixed.Given then
      Result := Fixed.Y <> Hint.Y
    else
      Result := Terminal.Given and ((Hint.Y < Terminal.Box.Y) or
        (Hint.Y > Terminal.Box.Y + Terminal.Box.Height));
  end;

  function OutOfColumn(const Fixed: TMaybePoint; const Terminal: TTerminal): Boolean;
  begin
    if Fixed.Given then
      Result := Fixed.X <> Hint.X
    else
      Result := Terminal.Given and ((Hint.X < Terminal.Box.X) or
        (Hint.X > Terminal.Box.X + Terminal.Box.Width));
  end;

begin
  Source := FSource;
  Source.Box := TenthBox(Source.Box);
  Target := FTarget;
  Target.Box := TenthBox(Target.Box);
  Start := TenthPoint(FStart);
  Finish := TenthPoint(FFinish);
  Last := NoPoint;
  if (Length(Way) > 0) and Way[0].Given then
    Last := Maybe(Millionth(Way[0].X), Millionth(Way[0].Y));
  Horizontal := True;
  HasEnd := False;
  EndPoint := NoPoint;
  Found := nil;
  P := Start;
  if not P.Given and Source.Given then
    P := Maybe(RoutingX(Source), RoutingY(Source));
  if Length(FHints) > 0 then
  begin
    SetLength(Hints, Length(FHints));
    for I := 0 to High(Hints) do
      Hints[I] := Maybe(Millionth(FHints[I].X), Millionth(FHints[I].Y));
    Clean(Hints[0], P);
    EndPoint := Finish;
    HasEnd := EndPoint.Given;
    Clean(Hints[High(Hints)], EndPoint);
    Hint := Hints[0];
    Current := Source;
    CurrentPoint := Start;
    CurrentHint := Hint;
    if CurrentPoint.Given then
      Current.Given := False;
    for I := 0 to 1 do
    begin
      FixedAlongY := CurrentPoint.Given and (CurrentPoint.X = CurrentHint.X);
      FixedAlongX := CurrentPoint.Given and (CurrentPoint.Y = CurrentHint.Y);
      InRow := Current.Given and (CurrentHint.Y >= Current.Box.Y) and
        (CurrentHint.Y <= Current.Box.Y + Current.Box.Height);
      InColumn := Current.Given and (CurrentHint.X >= Current.Box.X) and
        (CurrentHint.X <= Current.Box.X + Current.Box.Width);
      Row := FixedAlongX or (not CurrentPoint.Given and InRow);
      Column := FixedAlongY or (not CurrentPoint.Given and InColumn);
      if not ((I = 0) and Row and Column) then
      begin
        if CurrentPoint.Given and not FixedAlongX and not FixedAlongY and (InRow or InColumn) then
        begin
          Horizontal := InRow;
          Break;
        end;
        if Row or Column then
        begin
          Horizontal := Row;
          if (I = 1) and Odd(Length(Hints)) then
            Horizontal := Column;
          Break;
        end;
      end;
      Current := Target;
      CurrentPoint := Finish;
      if CurrentPoint.Given then
        Current.Given := False;
      CurrentHint := Hints[High(Hints)];
      if FixedAlongX and FixedAlongY then
      begin
        TakeAt(Hints, 0);
        { Nothing but the start was set. }
        if Length(Hints) = 0 then
          Break;
      end;
    end;
    if Horizontal and OutOfRow(Start, Source) then
      Push(Found, Maybe(P.X, Hint.Y))
    else if not Horizontal and OutOfColumn(Start, Source) then
      Push(Found, Maybe(Hint.X, P.Y));
    if Horizontal then
      P.Y := Hint.Y
    else
      P.X := Hint.X;
    for I := 0 to High(Hints) do
    begin
      Horizontal := not Horizontal;
      Hint := Hints[I];
      if Horizontal then
        P.Y := Hint.Y
      else
        P.X := Hint.X;
      Push(Found, P);
    end;
  end
  else
    Hint := P;
  P := Finish;
  if not P.Given and Target.Given then
    P := Maybe(RoutingX(Target), RoutingY(Target));
  if P.Given and Hint.Given then
    if Horizontal and OutOfRow(Finish, Target) then
      Push(Found, Maybe(P.X, Hint.Y))
    else if not Horizontal and OutOfColumn(Finish, Target) then
      Push(Found, Maybe(Hint.X, P.Y));
  if not Source.Given or (Source.Place <> Target.Place) or
    not FEdge.Style.Flag('innerLoopWaypoints') then
  begin
    if not Start.Given and Source.Given then
      while (Length(Found) > 0) and RectHolds(Source.Box, Found[0].X, Found[0].Y) do
        TakeAt(Found, 0);
    if not Finish.Given and Target.Given then
      while (Length(Found) > 0) and RectHolds(Target.Box, Found[High(Found)].X,
        Found[High(Found)].Y) do
        TakeAt(Found, High(Found));
  end;
  for I := 0 to High(Found) do
  begin
    P := Maybe(Tenth(Found[I].X), Tenth(Found[I].Y));
    if not Last.Given or (Abs(Last.X - P.X) >= 1) or (Abs(Last.Y - P.Y) >= 1) then
    begin
      Push(Way, P);
      Last := P;
    end;
  end;
  { The last point must not be where the end is. }
  if HasEnd and (Length(Way) > 0) and Way[High(Way)].Given and
    (Abs(EndPoint.X - Way[High(Way)].X) <= 1) and (Abs(EndPoint.Y - Way[High(Way)].Y) <= 1) then
  begin
    TakeAt(Way, High(Way));
    if (Length(Way) > 0) and Way[High(Way)].Given then
      Clean(Way[High(Way)], EndPoint);
  end;
end;

procedure TWayFinder.Orthogonal;
const
  { Which way to go next: the direction in the lowest bits, how far in the others }
  Routes: array[0..3, 0..3, 0..6] of Integer = (
    ((513, 2308, 2081, 2562, 0, 0, 0), (513, 1090, 514, 2184, 2114, 2561, 0),
     (513, 1090, 514, 2564, 2184, 2562, 0), (513, 2308, 2561, 1090, 514, 2568, 2308)),
    ((514, 1057, 513, 2308, 2081, 2562, 0), (514, 2184, 2114, 2561, 0, 0, 0),
     (514, 2184, 2562, 1057, 513, 2564, 2184), (514, 1057, 513, 2568, 2308, 2561, 0)),
    ((1090, 514, 1057, 513, 2308, 2081, 2562), (2114, 2561, 0, 0, 0, 0, 0),
     (1090, 2562, 1057, 513, 2564, 2184, 0), (1090, 514, 1057, 513, 2308, 2561, 2568)),
    ((2081, 2562, 0, 0, 0, 0, 0), (1057, 513, 1090, 514, 2184, 2114, 2561),
     (1057, 513, 1090, 514, 2184, 2562, 2564), (1057, 2561, 1090, 514, 2568, 2308, 0)));
  StepX: array[0..6] of Integer = (-1, 0, 1, 0, -1, 0, 1);
  StepY: array[0..6] of Integer = (0, -1, 0, 1, 0, -1, 0);
var
  Boxes: array[0..1] of TDiagramRect;
  Terminals: array[0..1] of TTerminal;
  Ends: array[0..1] of TMaybePoint;
  Buffer: array[0..1] of Double;
  { Where on the shape, as parts of its size }
  PartX, PartY: array[0..1] of Double;
  Allowed, Side, Sideways, Upright, First, Second, Wish: TPair;
  Limits: array[0..1, 0..8] of Double;
  Gaps: array[0..4] of Double;
  Places: array[0..11, 0..1] of Double;
  Total, DX, DY, Limit, Delta: Double;
  LeftGap, TopGap, RightGap, BottomGap, SideGap, UpGap: Double;
  I, Quarter, SourceIndex, TargetIndex, At, LastTurn, FirstTurn, Turn, Pattern, Next, Reach, Which:
    Integer;
  AtSource, AtTarget, AtMiddle, Ordered: Boolean;
begin
  Terminals[0] := FSource;
  Terminals[1] := FTarget;
  Ends[0] := TenthPoint(FStart);
  Ends[1] := TenthPoint(FFinish);
  for I := 0 to 1 do
  begin
    if Terminals[I].Given then
      Boxes[I] := TenthBox(Terminals[I].Box)
    else
      Boxes[I] := DiagramRect(Ends[I].X, Ends[I].Y, 1, 1);
    Buffer[I] := JettySize(I = 0);
  end;
  Total := Buffer[0] + Buffer[1];
  if (Length(FHints) > 0) or (Ends[0].Given and Ends[1].Given and
    (Sqr(Ends[1].X - Ends[0].X) + Sqr(Ends[1].Y - Ends[0].Y) < Total * Total)) then
  begin
    Segment;
    Exit;
  end;
  for I := 0 to 1 do
  begin
    Allowed[I] := MaskAll;
    if Terminals[I].Given then
    begin
      Allowed[I] := SidesOf(Terminals[I].Place, FEdge, I = 0, MaskAll);
      Boxes[I] := TurnedBounds(Boxes[I], Terminals[I].Place.Rotation);
    end;
    if (Boxes[I].Width = 0) or (Boxes[I].Height = 0) then
      Exit;
  end;
  FillChar(Limits, SizeOf(Limits), 0);
  for I := 0 to 1 do
  begin
    Limits[I][1] := Boxes[I].X - Buffer[I];
    Limits[I][2] := Boxes[I].Y - Buffer[I];
    Limits[I][4] := Boxes[I].X + Boxes[I].Width + Buffer[I];
    Limits[I][8] := Boxes[I].Y + Boxes[I].Height + Buffer[I];
    Side[I] := 0;
    PartX[I] := 0;
    PartY[I] := 0;
    if not Terminals[I].Given then
      Continue;
    PartX[I] := 0.5;
    PartY[I] := 0.5;
    if not Ends[I].Given then
      Continue;
    PartX[I] := (Ends[I].X - Boxes[I].X) / Boxes[I].Width;
    if Abs(Ends[I].X - Boxes[I].X) <= 1 then
      Side[I] := MaskWest
    else if Abs(Ends[I].X - Boxes[I].X - Boxes[I].Width) <= 1 then
      Side[I] := MaskEast;
    PartY[I] := (Ends[I].Y - Boxes[I].Y) / Boxes[I].Height;
    if Abs(Ends[I].Y - Boxes[I].Y) <= 1 then
      Side[I] := MaskNorth
    else if Abs(Ends[I].Y - Boxes[I].Y - Boxes[I].Height) <= 1 then
      Side[I] := MaskSouth;
  end;
  { The pictures of all quarters are turned to one. }
  DX := (Boxes[0].X + Boxes[0].Width / 2) - (Boxes[1].X + Boxes[1].Width / 2);
  DY := (Boxes[0].Y + Boxes[0].Height / 2) - (Boxes[1].Y + Boxes[1].Height / 2);
  Quarter := 0;
  if DX < 0 then
  begin
    Quarter := 1;
    if DY < 0 then
      Quarter := 2;
  end
  else if DY <= 0 then
  begin
    Quarter := 3;
    if DX = 0 then
      Quarter := 2;
  end;
  TopGap := Boxes[0].Y - (Boxes[1].Y + Boxes[1].Height);
  LeftGap := Boxes[0].X - (Boxes[1].X + Boxes[1].Width);
  BottomGap := Boxes[1].Y - (Boxes[0].Y + Boxes[0].Height);
  RightGap := Boxes[1].X - (Boxes[0].X + Boxes[0].Width);
  Gaps[0] := 0;
  Gaps[1] := Max(LeftGap - Total, 0);
  Gaps[2] := Max(TopGap - Total, 0);
  Gaps[4] := Max(BottomGap - Total, 0);
  Gaps[3] := Max(RightGap - Total, 0);
  Sideways[0] := MaskEast;
  if LeftGap >= RightGap then
    Sideways[0] := MaskWest;
  Upright[0] := MaskSouth;
  if TopGap >= BottomGap then
    Upright[0] := MaskNorth;
  Sideways[1] := ReverseSides(Sideways[0]);
  Upright[1] := ReverseSides(Upright[0]);
  SideGap := Max(LeftGap, RightGap);
  UpGap := Max(TopGap, BottomGap);
  Ordered := False;
  for I := 0 to 1 do
  begin
    First[I] := 0;
    Second[I] := 0;
    if Side[I] <> 0 then
      Continue;
    if Sideways[I] and Allowed[I] = 0 then
      Sideways[I] := ReverseSides(Sideways[I]);
    if Upright[I] and Allowed[I] = 0 then
      Upright[I] := ReverseSides(Upright[I]);
    First[I] := Upright[I];
    Second[I] := Sideways[I];
  end;
  if (UpGap > 0) and (SideGap > 0) then
    if (Sideways[0] and Allowed[0] > 0) and (Upright[1] and Allowed[1] > 0) then
    begin
      First[0] := Sideways[0];
      Second[0] := Upright[0];
      First[1] := Upright[1];
      Second[1] := Sideways[1];
      Ordered := True;
    end
    else if (Upright[0] and Allowed[0] > 0) and (Sideways[1] and Allowed[1] > 0) then
    begin
      First[0] := Upright[0];
      Second[0] := Sideways[0];
      First[1] := Sideways[1];
      Second[1] := Upright[1];
      Ordered := True;
    end;
  if not Ordered and (UpGap > 0) then
  begin
    First := Upright;
    Second := Sideways;
    Ordered := True;
  end;
  if not Ordered and (SideGap > 0) then
  begin
    First := Sideways;
    Second := Upright;
  end;
  for I := 0 to 1 do
  begin
    if Side[I] <> 0 then
      Continue;
    if First[I] and Allowed[I] = 0 then
      First[I] := Second[I];
    Wish[I] := (First[I] and Allowed[I]) or ((Second[I] and Allowed[I]) shl 8);
    { The wishes of the other end come last. }
    if I = 0 then
      Wish[I] := Wish[I] or ((First[1] and Allowed[I]) shl 16) or
        ((Second[1] and Allowed[I]) shl 24)
    else
      Wish[I] := Wish[I] or ((Second[0] and Allowed[I]) shl 16) or
        ((First[0] and Allowed[I]) shl 24);
    if Wish[I] and $F = 0 then
      Wish[I] := Wish[I] shl 8;
    if Wish[I] and $F00 = 0 then
      Wish[I] := (Wish[I] and $F) or (Wish[I] shr 8);
    if Wish[I] and $F0000 = 0 then
      Wish[I] := (Wish[I] and $FFFF) or ((Wish[I] and $F000000) shr 8);
    Side[I] := Wish[I] and $F;
    if (Allowed[I] = MaskWest) or (Allowed[I] = MaskNorth) or (Allowed[I] = MaskEast) or
      (Allowed[I] = MaskSouth) then
      Side[I] := Allowed[I];
  end;
  if (Side[0] = 0) or (Side[1] = 0) then
    Exit;
  SourceIndex := Side[0];
  if SourceIndex = MaskEast then
    SourceIndex := 3;
  TargetIndex := Side[1];
  if TargetIndex = MaskEast then
    TargetIndex := 3;
  Dec(SourceIndex, Quarter);
  Dec(TargetIndex, Quarter);
  if SourceIndex < 1 then
    Inc(SourceIndex, 4);
  if TargetIndex < 1 then
    Inc(TargetIndex, 4);
  if (SourceIndex > 4) or (TargetIndex > 4) then
    Exit;
  FillChar(Places, SizeOf(Places), 0);
  Places[0][0] := Boxes[0].X;
  Places[0][1] := Boxes[0].Y;
  case Side[0] of
    MaskWest:
      begin
        Places[0][0] := Places[0][0] - Buffer[0];
        Places[0][1] := Places[0][1] + PartY[0] * Boxes[0].Height;
      end;
    MaskSouth:
      begin
        Places[0][0] := Places[0][0] + PartX[0] * Boxes[0].Width;
        Places[0][1] := Places[0][1] + Boxes[0].Height + Buffer[0];
      end;
    MaskEast:
      begin
        Places[0][0] := Places[0][0] + Boxes[0].Width + Buffer[0];
        Places[0][1] := Places[0][1] + PartY[0] * Boxes[0].Height;
      end;
    MaskNorth:
      begin
        Places[0][0] := Places[0][0] + PartX[0] * Boxes[0].Width;
        Places[0][1] := Places[0][1] - Buffer[0];
      end;
  end;
  At := 0;
  LastTurn := 1;
  if Side[0] and (MaskEast or MaskWest) > 0 then
    LastTurn := 0;
  FirstTurn := LastTurn;
  for I := 0 to 6 do
  begin
    Pattern := Routes[SourceIndex - 1][TargetIndex - 1][I];
    if Pattern = 0 then
      Break;
    Next := Pattern and $F;
    if Next = MaskEast then
      Next := 3;
    Next := Next + Quarter;
    if Next > 4 then
      Dec(Next, 4);
    Turn := 1 - Next mod 2;
    if Turn <> LastTurn then
    begin
      Inc(At);
      Places[At] := Places[At - 1];
    end;
    AtTarget := Pattern and 2048 > 0;
    AtSource := Pattern and 1024 > 0;
    AtMiddle := Pattern and 512 > 0;
    Reach := ((Pattern and 480) shr 5) shl Quarter;
    if Reach > $F then
      Reach := Reach shr 4;
    if (AtSource or AtTarget) and (Reach < 9) then
    begin
      Which := 1;
      if AtSource then
        Which := 0;
      if AtMiddle and (Turn = 0) then
        Limit := Boxes[Which].X + PartX[Which] * Boxes[Which].Width
      else if AtMiddle then
        Limit := Boxes[Which].Y + PartY[Which] * Boxes[Which].Height
      else
        Limit := Limits[Which][Reach];
      if Turn = 0 then
        Delta := (Limit - Places[At][0]) * StepX[Next - 1]
      else
        Delta := (Limit - Places[At][1]) * StepY[Next - 1];
      if Delta > 0 then
        if Turn = 0 then
          Places[At][0] := Places[At][0] + StepX[Next - 1] * Delta
        else
          Places[At][1] := Places[At][1] + StepY[Next - 1] * Delta;
    end
    else if AtMiddle then
    begin
      Places[At][0] := Places[At][0] + StepX[Next - 1] * Abs(Gaps[Next] / 2);
      Places[At][1] := Places[At][1] + StepY[Next - 1] * Abs(Gaps[Next] / 2);
    end;
    if (At > 0) and (Places[At][Turn] = Places[At - 1][Turn]) then
      Dec(At)
    else
      LastTurn := Turn;
  end;
  for I := 0 to At do
  begin
    if I = At then
    begin
      Turn := 1;
      if Side[1] and (MaskEast or MaskWest) > 0 then
        Turn := 0;
      Next := 1;
      if Turn = FirstTurn then
        Next := 0;
      if Next <> (At + 1) mod 2 then
        Break;
    end;
    Add(Tenth(Places[I][0]), Tenth(Places[I][1]));
  end;
  I := 1;
  while I <= High(Way) do
    if Way[I - 1].Given and Way[I].Given and (Way[I - 1].X = Way[I].X) and
      (Way[I - 1].Y = Way[I].Y) then
      TakeAt(Way, I)
    else
      Inc(I);
end;

procedure TWayFinder.Run(Kind: TWayKind);
var
  I: Integer;
begin
  case Kind of
    wkOrthogonal: Orthogonal;
    wkSegment: Segment;
    wkElbow: Elbow;
    wkSideToSide: SideToSide;
    wkTopToBottom: TopToBottom;
    wkEntity: Entity;
    wkLoop: Loop;
  else
    for I := 0 to High(FHints) do
      Push(Way, FHints[I]);
  end;
end;

{ ---- TCellPlace ---- }

function TCellPlace.Style: TCellStyle;
begin
  Result := Cell.Look;
end;

function TCellPlace.IsEdge: Boolean;
begin
  Result := Cell.Kind = ckEdge;
end;

function TCellPlace.CenterX: Double;
begin
  Result := Box.X + Box.Width / 2;
end;

function TCellPlace.CenterY: Double;
begin
  Result := Box.Y + Box.Height / 2;
end;

function TCellPlace.Rotation: Double;
begin
  Result := 0;
  if not IsEdge then
    Result := Style.Number('rotation');
end;

function TCellPlace.Bounds: TDiagramRect;
begin
  Result := TurnedBounds(Box, Rotation);
end;

function TCellPlace.PointAt(X, Y, DX, DY: Double): TDiagramPoint;
var
  Distance, Part, StepX, StepY, NormalX, NormalY, Segment: Double;
  I: Integer;
begin
  if High(Points) < 1 then
    Exit(DiagramPoint(CenterX + DX, CenterY + DY));
  Distance := RoundUp(Millionth((X / 2 + 0.5) * Length));
  I := 1;
  while (I < High(Points)) and (Distance >= RoundUp(Millionth(FLengths[I]))) do
    Inc(I);
  Segment := FLengths[I] - FLengths[I - 1];
  StepX := Points[I].X - Points[I - 1].X;
  StepY := Points[I].Y - Points[I - 1].Y;
  Part := 0;
  NormalX := 0;
  NormalY := 0;
  if Segment <> 0 then
  begin
    Part := (Distance - FLengths[I - 1]) / Segment;
    NormalX := StepY / Segment;
    NormalY := StepX / Segment;
  end;
  Result := DiagramPoint(Points[I - 1].X + StepX * Part + NormalX * Y + DX,
    Points[I - 1].Y + StepY * Part - NormalY * Y + DY);
end;

function TCellPlace.RelativeOf(X, Y: Double): TDiagramPoint;
var
  I, Nearest: Integer;
  Distance, Best, StepX, StepY, Segment, Along: Double;
begin
  Result := DiagramPoint(0, 0);
  if (High(Points) < 1) or (Length = 0) then
    Exit;
  Nearest := 1;
  Best := 0;
  for I := 1 to High(Points) do
  begin
    Distance := SegmentDistance(Points[I - 1].X, Points[I - 1].Y, Points[I].X, Points[I].Y, X, Y);
    if (I = 1) or (Distance <= Best) then
    begin
      Best := Distance;
      Nearest := I;
    end;
  end;
  StepX := Points[Nearest].X - Points[Nearest - 1].X;
  StepY := Points[Nearest].Y - Points[Nearest - 1].Y;
  Segment := Sqrt(StepX * StepX + StepY * StepY);
  Along := 0;
  if Segment > 0 then
    Along := Clamp(((X - Points[Nearest - 1].X) * StepX + (Y - Points[Nearest - 1].Y) * StepY) /
      Segment, 0, Segment);
  Best := Sqrt(Best);
  { To the right of the way that the line goes is below. }
  if StepX * (Y - Points[Nearest - 1].Y) - StepY * (X - Points[Nearest - 1].X) > 0 then
    Best := -Best;
  Result := DiagramPoint((FLengths[Nearest - 1] + Along) / Length * 2 - 1, Best);
end;

{ ---- TDiagramLayout ---- }

constructor TDiagramLayout.Create(Page: TDiagramPage);
var
  I: Integer;
begin
  inherited Create;
  FPage := Page;
  FPlaces := TStringList.Create;
  FPlaces.CaseSensitive := True;
  FPlaces.Sorted := True;
  FOrder := TList.Create;
  FInside := TStringList.Create;
  FInside.CaseSensitive := True;
  FInside.Sorted := True;
  FInside.OwnsObjects := True;
  for I := 0 to Page.Count - 1 do
    if Page[I].Parent <> '' then
    begin
      if FInside.IndexOf(Page[I].Parent) < 0 then
        FInside.AddObject(Page[I].Parent, TList.Create);
      TList(FInside.Objects[FInside.IndexOf(Page[I].Parent)]).Add(Page[I]);
    end;
  for I := 0 to Page.Count - 1 do
    if Page.Find(Page[I].Parent) = nil then
      AddInside(Page[I].Id);
end;

destructor TDiagramLayout.Destroy;
var
  I: Integer;
begin
  if FPlaces <> nil then
    for I := 0 to FPlaces.Count - 1 do
      FPlaces.Objects[I].Free;
  FPlaces.Free;
  FOrder.Free;
  FInside.Free;
  inherited Destroy;
end;

procedure TDiagramLayout.AddInside(const Id: string);
var
  Index, I: Integer;
  Cells: TList;
  Cell: TDiagramCell;
  Place: TCellPlace;
begin
  Index := FInside.IndexOf(Id);
  if Index < 0 then
    Exit;
  Cells := TList(FInside.Objects[Index]);
  { A cell that lies in itself is shown once. }
  FInside.Objects[Index] := nil;
  FInside.Delete(Index);
  try
    for I := 0 to Cells.Count - 1 do
    begin
      Cell := TDiagramCell(Cells[I]);
      if not Cell.Visible then
        Continue;
      if (Cell.Kind <> ckOther) and not FPage.IsLayer(Cell) then
      begin
        Place := PlaceOf(Cell);
        if (Place <> nil) and Place.Placed then
          FOrder.Add(Place);
      end;
      if not Cell.Collapsed then
        AddInside(Cell.Id);
    end;
  finally
    Cells.Free;
  end;
end;

function TDiagramLayout.GetCount: Integer;
begin
  Result := FOrder.Count;
end;

function TDiagramLayout.GetItem(Index: Integer): TCellPlace;
begin
  Result := TCellPlace(FOrder[Index]);
end;

function TDiagramLayout.Find(const Id: string): TCellPlace;
var
  Index: Integer;
begin
  Result := nil;
  Index := FPlaces.IndexOf(Id);
  if Index >= 0 then
    Result := TCellPlace(FPlaces.Objects[Index]);
  if (Result <> nil) and not Result.Placed then
    Result := nil;
end;

function TDiagramLayout.IsShown(Cell: TDiagramCell): Boolean;
var
  Steps: Integer;
begin
  Steps := 0;
  Result := (Cell <> nil) and Cell.Visible;
  while Result and (Cell <> nil) and (Steps <= FPage.Count) do
  begin
    Cell := FPage.Find(Cell.Parent);
    Result := (Cell = nil) or (Cell.Visible and not Cell.Collapsed);
    Inc(Steps);
  end;
end;

function TDiagramLayout.VisibleEnd(Edge: TDiagramCell; AtSource: Boolean): TDiagramCell;
var
  Cell: TDiagramCell;
  Steps: Integer;
begin
  if AtSource then
    Cell := FPage.Find(Edge.Source)
  else
    Cell := FPage.Find(Edge.Target);
  Result := Cell;
  Steps := 0;
  while (Cell <> nil) and (Steps <= FPage.Count) do
  begin
    if not Result.Visible or Cell.Collapsed then
      Result := Cell;
    Cell := FPage.Find(Cell.Parent);
    Inc(Steps);
  end;
  if (Result <> nil) and ((Result.Kind = ckOther) or FPage.IsLayer(Result)) then
    Result := nil;
end;

function TDiagramLayout.PlaceOf(Cell: TDiagramCell): TCellPlace;
var
  Index: Integer;
  Above: TDiagramCell;
begin
  Result := nil;
  if (Cell = nil) or (Cell.Id = '') then
    Exit;
  Index := FPlaces.IndexOf(Cell.Id);
  if Index >= 0 then
    Exit(TCellPlace(FPlaces.Objects[Index]));
  if not IsShown(Cell) then
    Exit;
  Result := TCellPlace.Create;
  Result.Cell := Cell;
  FPlaces.AddObject(Cell.Id, Result);
  Above := FPage.Find(Cell.Parent);
  if Above <> nil then
  begin
    { Layers and cells that hold others alone have a place of their own as well. }
    if (Above.Kind <> ckOther) and not FPage.IsLayer(Above) then
      Result.Parent := PlaceOf(Above);
    if Result.Parent <> nil then
    begin
      Result.OriginX := Result.Parent.OriginX;
      Result.OriginY := Result.Parent.OriginY;
    end;
  end;
  if Result.IsEdge then
    PlaceEdge(Result)
  else
    PlaceVertex(Result);
end;

procedure TDiagramLayout.PlaceVertex(Place: TCellPlace);
var
  Cell: TDiagramCell;
  P: TDiagramPoint;
  Style: TCellStyle;
  Position: string;
  Wide, Part: Double;
begin
  Cell := Place.Cell;
  Style := Place.Style;
  Place.Placed := True;
  if Cell.Relative and (Place.Parent <> nil) then
  begin
    if Place.Parent.IsEdge then
    begin
      Place.Placed := Place.Parent.Placed;
      P := Place.Parent.PointAt(Cell.X, Cell.Y, Cell.OffsetX, Cell.OffsetY);
      Place.OriginX := P.X;
      Place.OriginY := P.Y;
    end
    else
    begin
      Place.OriginX := Place.OriginX + Cell.X * Place.Parent.Box.Width + Cell.OffsetX;
      Place.OriginY := Place.OriginY + Cell.Y * Place.Parent.Box.Height + Cell.OffsetY;
    end;
  end
  else
  begin
    Place.LabelX := Cell.OffsetX;
    Place.LabelY := Cell.OffsetY;
    Place.OriginX := Place.OriginX + Cell.X;
    Place.OriginY := Place.OriginY + Cell.Y;
  end;
  Place.Box := DiagramRect(Place.OriginX, Place.OriginY, Cell.Width, Cell.Height);
  if Cell.Relative and (Place.Parent <> nil) and (Place.Parent.Rotation <> 0) then
  begin
    P := TurnPoint(Place.CenterX, Place.CenterY, Place.Parent.Rotation, Place.Parent.CenterX,
      Place.Parent.CenterY);
    Place.Box.X := P.X - Cell.Width / 2;
    Place.Box.Y := P.Y - Cell.Height / 2;
  end;
  { The label may be beside the shape. }
  Position := Style.Text('labelPosition', 'center');
  Wide := Style.Number('labelWidth', Cell.Width);
  if Position = 'left' then
    Place.LabelX := Place.LabelX - Wide
  else if Position = 'right' then
    Place.LabelX := Place.LabelX + Cell.Width
  else if Position = 'center' then
  begin
    Part := 0.5;
    if Style.Text('align', 'center') = 'left' then
      Part := 0
    else if Style.Text('align', 'center') = 'right' then
      Part := 1;
    Place.LabelX := Place.LabelX - (Wide - Cell.Width) * Part;
  end;
  Position := Style.Text('verticalLabelPosition', 'middle');
  if Position = 'top' then
    Place.LabelY := Place.LabelY - Cell.Height
  else if Position = 'bottom' then
    Place.LabelY := Place.LabelY + Cell.Height;
end;

procedure TDiagramLayout.PlaceEdge(Place: TCellPlace);
var
  Cell, SourceCell, TargetCell: TDiagramCell;
  Style: TCellStyle;
  Source, Target: TCellPlace;
  Finder: TWayFinder;
  Kind, StyleKind: TWayKind;
  P: TDiagramPoint;
  I: Integer;
  LeftX, TopY, RightX, BottomY: Double;
  { Its parts are level or upright. }
  Straight: Boolean;

  { Another cell can stand for the end. }
  function PortOf(Terminal: TCellPlace; const Key: string): TCellPlace;
  var
    Port: TCellPlace;
  begin
    Result := Terminal;
    if Style.Has(Key) then
    begin
      Port := PlaceOf(FPage.Find(Style.Text(Key)));
      if Port <> nil then
        Result := Port;
    end;
  end;

  function FloatingEnd(Terminal, Opposite: TCellPlace; AtSource: Boolean): TMaybePoint;
  var
    Next: TMaybePoint;
    Turn, CosA, SinA, Border: Double;
    Quarters: Boolean;
    Key: string;
    Point: TDiagramPoint;
  begin
    if AtSource then
    begin
      Terminal := PortOf(Terminal, 'sourcePort');
      Key := 'sourcePerimeterSpacing';
      Next := Finder.Way[1];
    end
    else
    begin
      Terminal := PortOf(Terminal, 'targetPort');
      Key := 'targetPerimeterSpacing';
      Next := Finder.Way[High(Finder.Way) - 1];
    end;
    if not Next.Given and (Opposite <> nil) then
      Next := Maybe(Opposite.CenterX, Opposite.CenterY);
    Turn := Terminal.Rotation;
    Quarters := Frac(Turn / 90) = 0;
    CosA := Cos(DegToRad(Turn));
    SinA := Sin(DegToRad(Turn));
    if Quarters then
    begin
      CosA := RoundUp(CosA);
      SinA := RoundUp(SinA);
    end;
    Border := Style.Number('perimeterSpacing') + Style.Number(Key);
    Point := DiagramPoint(Next.X, Next.Y);
    if Turn <> 0 then
      Point := Turned(Point.X, Point.Y, CosA, -SinA, Terminal.CenterX, Terminal.CenterY);
    Point := PerimeterPoint(Terminal, Point.X, Point.Y, Quarters and Straight,
      Border);
    if Turn <> 0 then
      Point := Turned(Point.X, Point.Y, CosA, SinA, Terminal.CenterX, Terminal.CenterY);
    Result := Maybe(Point.X, Point.Y);
  end;

  function Same(const First, Second: TMaybePoint): Boolean;
  begin
    Result := (Abs(First.X - Second.X) < 0.01) and (Abs(First.Y - Second.Y) < 0.01);
  end;

begin
  Cell := Place.Cell;
  Style := Place.Style;
  Place.Placed := False;
  SourceCell := VisibleEnd(Cell, True);
  TargetCell := VisibleEnd(Cell, False);
  Source := PlaceOf(SourceCell);
  Target := PlaceOf(TargetCell);
  { An end at a line that is not shown }
  if (Source <> nil) and Source.IsEdge and not Source.Placed then
    Source := nil;
  if (Target <> nil) and Target.IsEdge and not Target.Placed then
    Target := nil;
  if (Source = nil) and ((FPage.Find(Cell.Source) <> nil) or not Cell.HasSourcePoint) then
    Exit;
  if (Target = nil) and ((FPage.Find(Cell.Target) <> nil) or not Cell.HasTargetPoint) then
    Exit;
  StyleKind := WayKindOf(Style);
  Straight := StyleKind in [wkOrthogonal, wkSegment, wkElbow, wkSideToSide, wkTopToBottom, wkEntity];
  if Style.Has('orthogonal') then
    Straight := Style.Flag('orthogonal');
  Finder := TWayFinder.Create;
  try
    Finder.FEdge := Place;
    Finder.FStart := FixedEnd(Place, Source, True);
    Finder.FFinish := FixedEnd(Place, Target, False);
    if (Length(Cell.Points) > 0) and ((Style.Text('collapsedPoints', '1') <> '0') or
      ((SourceCell = FPage.Find(Cell.Source)) and (TargetCell = FPage.Find(Cell.Target)))) then
    begin
      SetLength(Finder.FHints, Length(Cell.Points));
      for I := 0 to High(Cell.Points) do
        Finder.FHints[I] := Maybe(Cell.Points[I].X + Place.OriginX,
          Cell.Points[I].Y + Place.OriginY);
    end;
    Finder.FSource := TerminalOf(PortOf(Source, 'sourcePort'));
    Finder.FTarget := TerminalOf(PortOf(Target, 'targetPort'));
    Kind := StyleKind;
    if (Source <> nil) and (Source = Target) and (Length(Finder.FHints) < 2) and
      (not Style.Flag('orthogonalLoop') or (not (Style.Has('exitX') and Style.Has('exitY')) and
      not (Style.Has('entryX') and Style.Has('entryY')))) then
      Kind := wkLoop;
    Push(Finder.Way, Finder.FStart);
    Finder.Run(Kind);
    Push(Finder.Way, Finder.FFinish);
    if not Finder.Way[High(Finder.Way)].Given and (Target <> nil) then
      Finder.Way[High(Finder.Way)] := FloatingEnd(Target, Source, False);
    if not Finder.Way[0].Given and (Source <> nil) then
      Finder.Way[0] := FloatingEnd(Source, Target, True);
    if ((Kind = wkOrthogonal) and (Length(Finder.FHints) = 0)) or
      (Kind in [wkElbow, wkSideToSide, wkTopToBottom, wkEntity]) then
      for I := High(Finder.Way) - 1 downto 1 do
        if (Length(Finder.Way) > 2) and (Same(Finder.Way[I], Finder.Way[I + 1]) or
          Same(Finder.Way[I], Finder.Way[I - 1])) then
          TakeAt(Finder.Way, I);
    if not Finder.Way[0].Given or not Finder.Way[High(Finder.Way)].Given then
      Exit;
    SetLength(Place.Points, Length(Finder.Way));
    SetLength(Place.FLengths, Length(Finder.Way));
    LeftX := MaxDouble;
    TopY := MaxDouble;
    RightX := -MaxDouble;
    BottomY := -MaxDouble;
    for I := 0 to High(Finder.Way) do
    begin
      Place.Points[I] := DiagramPoint(Finder.Way[I].X, Finder.Way[I].Y);
      if I = 0 then
        Place.FLengths[I] := 0
      else
        Place.FLengths[I] := Place.FLengths[I - 1] + Sqrt(Sqr(Place.Points[I].X -
          Place.Points[I - 1].X) + Sqr(Place.Points[I].Y - Place.Points[I - 1].Y));
      LeftX := Min(LeftX, Place.Points[I].X);
      TopY := Min(TopY, Place.Points[I].Y);
      RightX := Max(RightX, Place.Points[I].X);
      BottomY := Max(BottomY, Place.Points[I].Y);
    end;
    Place.Length := Place.FLengths[High(Place.FLengths)];
    Place.Box := DiagramRect(LeftX, TopY, Max(1, RightX - LeftX), Max(1, BottomY - TopY));
    Place.Placed := True;
    if Cell.Relative then
      P := Place.PointAt(Cell.X, Cell.Y, Cell.OffsetX, Cell.OffsetY)
    else
      P := DiagramPoint((Place.Points[0].X + Place.Points[High(Place.Points)].X) / 2 +
        Cell.OffsetX, (Place.Points[0].Y + Place.Points[High(Place.Points)].Y) / 2 + Cell.OffsetY);
    Place.LabelX := P.X;
    Place.LabelY := P.Y;
  finally
    Finder.Free;
  end;
end;

function TDiagramLayout.Extent(out Box: TDiagramRect): Boolean;
var
  I: Integer;
begin
  Box := DiagramRect(0, 0, 0, 0);
  Result := Count > 0;
  for I := 0 to Count - 1 do
    if I = 0 then
      Box := Items[I].Bounds
    else
      Box := JoinRects(Box, Items[I].Bounds);
end;

end.
