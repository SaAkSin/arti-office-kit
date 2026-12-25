unit Office.Drawio.Shapes;

{ What is painted for the shapes and lines of a diagram. The outlines are those of draw.io
  (mxShape and its kinds in mxGraph, Shapes.js and mxER.js of draw.io, Apache License 2.0). The
  result is a list of paths at their places on the page, which can be shown on a screen or written
  as SVG. A shape that is not known is painted as a rectangle, as draw.io does. }

interface

uses
  SysUtils, Classes, Math, Office.Drawio.Style, Office.Drawio.Document, Office.Drawio.Layout;

type
  TPathStepKind = (skMove, skLine, skCurve, skClose);

  TPathStep = record
    Kind: TPathStepKind;
    { A curve has two points that pull it before its end. }
    X1, Y1, X2, Y2, X, Y: Double;
  end;
  TPathSteps = array of TPathStep;

  { One path that is filled, drawn along, or both, or a picture }
  TDiagramMark = class
  public
    Steps: TPathSteps;
    { Empty for none. Otherwise "#rrggbb", or another colour as the file has it. }
    Fill, Stroke: string;
    { A second colour that the fill changes to, at this side }
    Gradient, GradientSide: string;
    StrokeWidth: Double;
    { The lengths of the drawn and the empty parts in turn }
    Dash: array of Double;
    { From 0, not to be seen, to 1 }
    FillAlpha, StrokeAlpha: Double;
    Shadow: Boolean;
    { A picture instead of a path: its address, and where it is before it is turned }
    Picture: string;
    PictureBox: TDiagramRect;
    KeepsShape: Boolean;
    { The box around the path }
    function Bounds: TDiagramRect;
    { Whether a point is on the filled part, or near the line }
    function Holds(X, Y, Near: Double): Boolean;
  end;

  TShapePainter = class
  private
    FMarks: TList;
    FPlace: TCellPlace;
    FStyle: TCellStyle;
    { How points are moved to the page }
    FX, FY, FTurnCos, FTurnSin, FCenterX, FCenterY: Double;
    FFlipH, FFlipV: Boolean;
    FSteps: TPathSteps;
    FLastX, FLastY: Double;
    { What the next path is painted with }
    FFill, FStroke, FGradient: string;
    FFillAlpha, FStrokeAlpha: Double;
    FWidth: Double;
    FDashed, FShadow, FRounded: Boolean;
    function GetCount: Integer;
    function GetMark(Index: Integer): TDiagramMark;
    function Map(X, Y: Double): TDiagramPoint;
    procedure Start;
    procedure MoveTo(X, Y: Double);
    procedure LineTo(X, Y: Double);
    procedure CurveTo(X1, Y1, X2, Y2, X, Y: Double);
    procedure QuadTo(X1, Y1, X, Y: Double);
    { A quarter of an ellipse }
    procedure ArcTo(X, Y: Double; Clockwise: Boolean = True);
    procedure Close;
    procedure Put(WithFill, WithStroke: Boolean);
    procedure Both;
    procedure Draw;
    procedure PutFill;
    procedure Rect(X, Y, W, H: Double);
    procedure RoundRect(X, Y, W, H, R: Double);
    procedure Ellipse(X, Y, W, H: Double);
    procedure Line(X1, Y1, X2, Y2: Double);
    { Corners, which are cut round when the shape is }
    procedure Corners(const Points: array of Double; Rounded, Closed: Boolean;
      Sharp: Integer = -1);
    procedure Outline(const Points: array of Double; Closed: Boolean = True; Sharp: Integer = -1);
    { An outline whose parts are lines, or bent towards a point }
    procedure Bent(X0, Y0: Double; const Parts: array of TPathStep);
    procedure Shade(const Points: array of Double; const Key: string);
    function Size(const Key: string; Default, Limit: Double): Double;
    function Part(const Key: string; Default, Side: Double): Double;
    function Cut(Side, PartOf, Fixed: Double): Double;
    function ArcSize(W, H: Double): Double;
    procedure Rectangle(X, Y, W, H: Double);
    procedure Footer(X, Y, W, H: Double);
    procedure Swimlane(W, H: Double);
    procedure PaintShape(const Name: string; W, H: Double);
    function PaintArrowShape(const Name: string; W, H: Double): Boolean;
    function PaintFlowShape(const Name: string; W, H: Double): Boolean;
    function PaintUmlShape(const Name: string; W, H: Double): Boolean;
    procedure PaintPicture(W, H: Double; IsLabel: Boolean);
    procedure PaintVertex;
    procedure PaintEdge;
    procedure PaintBand(const Points: TDiagramPoints; Open: Boolean);
    procedure SetUp;
  public
    constructor Create;
    destructor Destroy; override;
    procedure Clear;
    { Adds what is painted for a cell, without its label }
    procedure Paint(Place: TCellPlace);
    { Gives the marks to the caller, who frees them }
    function TakeMarks: TList;
    property Count: Integer read GetCount;
    property Marks[Index: Integer]: TDiagramMark read GetMark; default;
  end;

{ The part of a shape that its label may take, before it is turned }
function LabelSpace(Place: TCellPlace): TDiagramRect;
{ "#rrggbb" or a word, without what is only for a dark screen. Default is for automatic colours. }
function PlainColour(const Text, Default: string): string;

implementation

const
  Kappa = 0.5522847498307936;
  NearlyNothing = 1E-9;

function PlainColour(const Text, Default: string): string;
var
  Ends: Integer;
begin
  Result := Trim(Text);
  if (Result = '') or (Result = 'none') or (Result = 'transparent') then
    Exit('');
  { "light-dark(#ffffff, #121212)" }
  if Copy(Result, 1, 11) = 'light-dark(' then
  begin
    Ends := Pos(',', Result);
    if Ends > 0 then
      Result := Trim(Copy(Result, 12, Ends - 12));
  end;
  if (Result = 'default') or (Result = 'inherit') or (Copy(Result, 1, 4) = 'var(') then
    Result := Default;
end;

{ ---- TDiagramMark ---- }

function TDiagramMark.Bounds: TDiagramRect;
var
  I: Integer;
  First: Boolean;

  procedure Take(X, Y: Double);
  begin
    if First then
      Result := DiagramRect(X, Y, 0, 0)
    else
      Result := JoinRects(Result, DiagramRect(X, Y, 0, 0));
    First := False;
  end;

begin
  Result := PictureBox;
  First := True;
  for I := 0 to High(Steps) do
    if Steps[I].Kind <> skClose then
    begin
      if Steps[I].Kind = skCurve then
      begin
        Take(Steps[I].X1, Steps[I].Y1);
        Take(Steps[I].X2, Steps[I].Y2);
      end;
      Take(Steps[I].X, Steps[I].Y);
    end;
end;

function TDiagramMark.Holds(X, Y, Near: Double): Boolean;
const
  Pieces = 8;
var
  I, J: Integer;
  LastX, LastY, StartX, StartY, T, U: Double;
  Inside, IsNear: Boolean;

  procedure Side(ToX, ToY: Double);
  begin
    if (LastY > Y) <> (ToY > Y) then
      if X < (ToX - LastX) * (Y - LastY) / (ToY - LastY) + LastX then
        Inside := not Inside;
    if SegmentDistance(LastX, LastY, ToX, ToY, X, Y) <= Near * Near then
      IsNear := True;
    LastX := ToX;
    LastY := ToY;
  end;

begin
  if Picture <> '' then
    Exit(RectHolds(PictureBox, X, Y));
  Inside := False;
  IsNear := False;
  Near := Near + StrokeWidth / 2;
  LastX := 0;
  LastY := 0;
  StartX := 0;
  StartY := 0;
  for I := 0 to High(Steps) do
    case Steps[I].Kind of
      skMove:
        begin
          StartX := Steps[I].X;
          StartY := Steps[I].Y;
          LastX := StartX;
          LastY := StartY;
        end;
      skLine: Side(Steps[I].X, Steps[I].Y);
      skClose: Side(StartX, StartY);
      skCurve:
        begin
          StartX := LastX;
          StartY := LastY;
          for J := 1 to Pieces do
          begin
            T := J / Pieces;
            U := 1 - T;
            Side(U * U * U * StartX + 3 * U * U * T * Steps[I].X1 + 3 * U * T * T * Steps[I].X2 +
              T * T * T * Steps[I].X, U * U * U * StartY + 3 * U * U * T * Steps[I].Y1 +
              3 * U * T * T * Steps[I].Y2 + T * T * T * Steps[I].Y);
          end;
        end;
    end;
  Result := ((Fill <> '') and Inside) or IsNear;
end;

{ ---- TShapePainter ---- }

constructor TShapePainter.Create;
begin
  inherited Create;
  FMarks := TList.Create;
end;

destructor TShapePainter.Destroy;
begin
  if FMarks <> nil then
    Clear;
  FMarks.Free;
  inherited Destroy;
end;

procedure TShapePainter.Clear;
var
  I: Integer;
begin
  for I := 0 to FMarks.Count - 1 do
    TObject(FMarks[I]).Free;
  FMarks.Clear;
end;

function TShapePainter.TakeMarks: TList;
begin
  Result := FMarks;
  FMarks := TList.Create;
end;

function TShapePainter.GetCount: Integer;
begin
  Result := FMarks.Count;
end;

function TShapePainter.GetMark(Index: Integer): TDiagramMark;
begin
  Result := TDiagramMark(FMarks[Index]);
end;

function TShapePainter.Map(X, Y: Double): TDiagramPoint;
begin
  X := X + FX;
  Y := Y + FY;
  if FFlipH then
    X := 2 * FCenterX - X;
  if FFlipV then
    Y := 2 * FCenterY - Y;
  X := X - FCenterX;
  Y := Y - FCenterY;
  Result := DiagramPoint(X * FTurnCos - Y * FTurnSin + FCenterX,
    X * FTurnSin + Y * FTurnCos + FCenterY);
end;

procedure TShapePainter.Start;
begin
  FSteps := nil;
  FLastX := 0;
  FLastY := 0;
end;

procedure TShapePainter.MoveTo(X, Y: Double);
var
  P: TDiagramPoint;
begin
  P := Map(X, Y);
  SetLength(FSteps, Length(FSteps) + 1);
  FSteps[High(FSteps)].Kind := skMove;
  FSteps[High(FSteps)].X := P.X;
  FSteps[High(FSteps)].Y := P.Y;
  FLastX := X;
  FLastY := Y;
end;

procedure TShapePainter.LineTo(X, Y: Double);
begin
  MoveTo(X, Y);
  FSteps[High(FSteps)].Kind := skLine;
end;

procedure TShapePainter.CurveTo(X1, Y1, X2, Y2, X, Y: Double);
var
  P: TDiagramPoint;
begin
  LineTo(X, Y);
  FSteps[High(FSteps)].Kind := skCurve;
  P := Map(X1, Y1);
  FSteps[High(FSteps)].X1 := P.X;
  FSteps[High(FSteps)].Y1 := P.Y;
  P := Map(X2, Y2);
  FSteps[High(FSteps)].X2 := P.X;
  FSteps[High(FSteps)].Y2 := P.Y;
end;

procedure TShapePainter.QuadTo(X1, Y1, X, Y: Double);
begin
  CurveTo(FLastX + (X1 - FLastX) * 2 / 3, FLastY + (Y1 - FLastY) * 2 / 3, X + (X1 - X) * 2 / 3,
    Y + (Y1 - Y) * 2 / 3, X, Y);
end;

procedure TShapePainter.ArcTo(X, Y: Double; Clockwise: Boolean);
begin
  { It begins upright or level, and ends the other way. }
  if ((X - FLastX) * (Y - FLastY) < 0) = Clockwise then
    CurveTo(FLastX, FLastY + (Y - FLastY) * Kappa, X + (FLastX - X) * Kappa, Y, X, Y)
  else
    CurveTo(FLastX + (X - FLastX) * Kappa, FLastY, X, Y + (FLastY - Y) * Kappa, X, Y);
end;

procedure TShapePainter.Close;
begin
  if Length(FSteps) = 0 then
    Exit;
  SetLength(FSteps, Length(FSteps) + 1);
  FSteps[High(FSteps)].Kind := skClose;
end;

procedure TShapePainter.Put(WithFill, WithStroke: Boolean);
var
  Mark: TDiagramMark;
  Lengths: TStringList;
  I: Integer;
  Value, Factor: Double;
begin
  WithFill := WithFill and (FFill <> '');
  WithStroke := WithStroke and (FStroke <> '') and (FWidth > 0);
  if (Length(FSteps) = 0) or not (WithFill or WithStroke) then
    Exit;
  Mark := TDiagramMark.Create;
  FMarks.Add(Mark);
  Mark.Steps := Copy(FSteps);
  Mark.FillAlpha := FFillAlpha;
  Mark.StrokeAlpha := FStrokeAlpha;
  Mark.Shadow := FShadow;
  if WithFill then
  begin
    Mark.Fill := FFill;
    Mark.Gradient := FGradient;
    Mark.GradientSide := FStyle.Text('gradientDirection', 'south');
  end;
  if not WithStroke then
    Exit;
  Mark.Stroke := FStroke;
  Mark.StrokeWidth := FWidth;
  if not FDashed then
    Exit;
  Factor := FWidth;
  if FStyle.Flag('fixDash') then
    Factor := 1;
  Lengths := TStringList.Create;
  try
    Lengths.Delimiter := ' ';
    Lengths.DelimitedText := FStyle.Text('dashPattern', '3 3');
    for I := 0 to Lengths.Count - 1 do
      if ReadNumber(Lengths[I], Value) and (Value >= 0) then
      begin
        SetLength(Mark.Dash, Length(Mark.Dash) + 1);
        Mark.Dash[High(Mark.Dash)] := Max(0.5, Value * Factor);
      end;
    { A single length is used for both. }
    if Odd(Length(Mark.Dash)) then
    begin
      SetLength(Mark.Dash, Length(Mark.Dash) + 1);
      Mark.Dash[High(Mark.Dash)] := Mark.Dash[High(Mark.Dash) - 1];
    end;
  finally
    Lengths.Free;
  end;
end;

procedure TShapePainter.Both;
begin
  Put(True, True);
  FShadow := False;
end;

procedure TShapePainter.Draw;
begin
  Put(False, True);
end;

procedure TShapePainter.PutFill;
begin
  Put(True, False);
end;

procedure TShapePainter.Rect(X, Y, W, H: Double);
begin
  Start;
  MoveTo(X, Y);
  LineTo(X + W, Y);
  LineTo(X + W, Y + H);
  LineTo(X, Y + H);
  Close;
end;

procedure TShapePainter.RoundRect(X, Y, W, H, R: Double);
begin
  R := Min(R, Min(W / 2, H / 2));
  Start;
  MoveTo(X + R, Y);
  LineTo(X + W - R, Y);
  ArcTo(X + W, Y + R);
  LineTo(X + W, Y + H - R);
  ArcTo(X + W - R, Y + H);
  LineTo(X + R, Y + H);
  ArcTo(X, Y + H - R);
  LineTo(X, Y + R);
  ArcTo(X + R, Y);
  Close;
end;

procedure TShapePainter.Ellipse(X, Y, W, H: Double);
begin
  Start;
  MoveTo(X + W, Y + H / 2);
  ArcTo(X + W / 2, Y + H);
  ArcTo(X, Y + H / 2);
  ArcTo(X + W / 2, Y);
  ArcTo(X + W, Y + H / 2);
  Close;
end;

procedure TShapePainter.Line(X1, Y1, X2, Y2: Double);
begin
  Start;
  MoveTo(X1, Y1);
  LineTo(X2, Y2);
  Draw;
end;

procedure TShapePainter.Corners(const Points: array of Double; Rounded, Closed: Boolean;
  Sharp: Integer);
var
  List: TDiagramPoints;
  Last, P, Next: TDiagramPoint;
  I, Total: Integer;
  Arc, DX, DY, Distance, Step: Double;
begin
  Total := Length(Points) div 2;
  if Total = 0 then
    Exit;
  SetLength(List, Total);
  for I := 0 to Total - 1 do
    List[I] := DiagramPoint(Points[I * 2], Points[I * 2 + 1]);
  Last := List[Total - 1];
  if Closed and Rounded then
  begin
    { It begins in the middle of a side. }
    SetLength(List, Total + 1);
    for I := Total downto 1 do
      List[I] := List[I - 1];
    List[0] := DiagramPoint(Last.X + (List[1].X - Last.X) / 2, Last.Y + (List[1].Y - Last.Y) / 2);
    Inc(Total);
  end;
  Arc := FStyle.Number('arcSize', 20) / 2;
  P := List[0];
  MoveTo(P.X, P.Y);
  I := 1;
  while (I < Total - 1) or (Closed and (I < Total)) do
  begin
    Next := List[I];
    DX := P.X - Next.X;
    DY := P.Y - Next.Y;
    if Rounded and ((DX <> 0) or (DY <> 0)) and (I - 1 <> Sharp) then
    begin
      Distance := Sqrt(DX * DX + DY * DY);
      Step := Min(Arc, Distance / 2) / Distance;
      LineTo(Next.X + DX * Step, Next.Y + DY * Step);
      P := List[(I + 1) mod Total];
      while (I < Total - 2) and (RoundUp(P.X - Next.X) = 0) and (RoundUp(P.Y - Next.Y) = 0) do
      begin
        P := List[(I + 2) mod Total];
        Inc(I);
      end;
      DX := P.X - Next.X;
      DY := P.Y - Next.Y;
      Distance := Max(1, Sqrt(DX * DX + DY * DY));
      Step := Min(Arc, Distance / 2) / Distance;
      P := DiagramPoint(Next.X + DX * Step, Next.Y + DY * Step);
      QuadTo(Next.X, Next.Y, P.X, P.Y);
    end
    else
    begin
      LineTo(Next.X, Next.Y);
      P := Next;
    end;
    Inc(I);
  end;
  if Closed then
    Close
  else
    LineTo(Last.X, Last.Y);
end;

procedure TShapePainter.Outline(const Points: array of Double; Closed: Boolean; Sharp: Integer);
begin
  Start;
  Corners(Points, FRounded, Closed, Sharp);
  Both;
end;

function ToPoint(X, Y: Double): TPathStep;
begin
  Result.Kind := skLine;
  Result.X := X;
  Result.Y := Y;
end;

function BentTo(X1, Y1, X, Y: Double): TPathStep;
begin
  Result.Kind := skCurve;
  Result.X1 := X1;
  Result.Y1 := Y1;
  Result.X := X;
  Result.Y := Y;
end;

procedure TShapePainter.Bent(X0, Y0: Double; const Parts: array of TPathStep);
type
  TBentPart = record
    From, Pull, Till: TDiagramPoint;
    IsLine, HasCorner: Boolean;
    { What is cut off at both ends }
    CutStart, CutEnd: Double;
  end;
var
  Bends: array of TBentPart;
  I, Next: Integer;
  Arc, DX0, DY0, DX1, DY1, D0, D1, T: Double;
  P, A, B, Pull: TDiagramPoint;

  function PointOn(const Bend: TBentPart; S, T: Double): TDiagramPoint;

    function Mix(P0, P1, P2: Double): Double;
    begin
      Result := (1 - S) * (1 - T) * P0 + (S * (1 - T) + T * (1 - S)) * P1 + S * T * P2;
    end;

  begin
    Result := DiagramPoint(Mix(Bend.From.X, Bend.Pull.X, Bend.Till.X),
      Mix(Bend.From.Y, Bend.Pull.Y, Bend.Till.Y));
  end;

begin
  Start;
  Arc := FStyle.Number('arcSize', 20) / 2;
  if not FRounded or (Arc <= 0) then
  begin
    MoveTo(X0, Y0);
    for I := 0 to High(Parts) do
      if Parts[I].Kind = skLine then
        LineTo(Parts[I].X, Parts[I].Y)
      else
        QuadTo(Parts[I].X1, Parts[I].Y1, Parts[I].X, Parts[I].Y);
    Close;
    Both;
    Exit;
  end;
  SetLength(Bends, Length(Parts));
  P := DiagramPoint(X0, Y0);
  for I := 0 to High(Parts) do
  begin
    Bends[I].From := P;
    P := DiagramPoint(Parts[I].X, Parts[I].Y);
    Bends[I].Till := P;
    Bends[I].IsLine := Parts[I].Kind = skLine;
    if Bends[I].IsLine then
      Bends[I].Pull := DiagramPoint((Bends[I].From.X + P.X) / 2, (Bends[I].From.Y + P.Y) / 2)
    else
      Bends[I].Pull := DiagramPoint(Parts[I].X1, Parts[I].Y1);
  end;
  if (P.X <> X0) or (P.Y <> Y0) then
  begin
    SetLength(Bends, Length(Bends) + 1);
    I := High(Bends);
    Bends[I].From := P;
    Bends[I].Till := DiagramPoint(X0, Y0);
    Bends[I].Pull := DiagramPoint((P.X + X0) / 2, (P.Y + Y0) / 2);
    Bends[I].IsLine := True;
  end;
  for I := 0 to High(Bends) do
  begin
    Next := (I + 1) mod Length(Bends);
    DX0 := Bends[I].Till.X - Bends[I].Pull.X;
    DY0 := Bends[I].Till.Y - Bends[I].Pull.Y;
    DX1 := Bends[Next].Pull.X - Bends[Next].From.X;
    DY1 := Bends[Next].Pull.Y - Bends[Next].From.Y;
    D0 := Sqrt(DX0 * DX0 + DY0 * DY0);
    D1 := Sqrt(DX1 * DX1 + DY1 * DY1);
    if Abs(DX0 * DY1 - DY0 * DX1) > 1E-6 * D0 * D1 then
    begin
      Bends[I].HasCorner := True;
      Bends[I].CutEnd := Min(0.5, Arc / Max(1, 2 * D0));
      Bends[Next].CutStart := Min(0.5, Arc / Max(1, 2 * D1));
    end;
  end;
  P := PointOn(Bends[0], Bends[0].CutStart, Bends[0].CutStart);
  MoveTo(P.X, P.Y);
  for I := 0 to High(Bends) do
  begin
    T := 1 - Bends[I].CutEnd;
    P := PointOn(Bends[I], T, T);
    if Bends[I].IsLine then
      LineTo(P.X, P.Y)
    else
    begin
      Pull := PointOn(Bends[I], Bends[I].CutStart, T);
      QuadTo(Pull.X, Pull.Y, P.X, P.Y);
    end;
    if not Bends[I].HasCorner then
      Continue;
    Next := (I + 1) mod Length(Bends);
    A := PointOn(Bends[I], T, 1);
    B := PointOn(Bends[Next], 0, Bends[Next].CutStart);
    Pull := PointOn(Bends[Next], Bends[Next].CutStart, Bends[Next].CutStart);
    CurveTo(P.X + (A.X - P.X) * 4 / 3, P.Y + (A.Y - P.Y) * 4 / 3, Pull.X + (B.X - Pull.X) * 4 / 3,
      Pull.Y + (B.Y - Pull.Y) * 4 / 3, Pull.X, Pull.Y);
  end;
  Close;
  Both;
end;

{ A part of a shape that is darker, or lighter below nothing }
procedure TShapePainter.Shade(const Points: array of Double; const Key: string);
var
  Amount, Alpha: Double;
  Colour, Second: string;
begin
  Amount := Max(-1, Min(1, FStyle.Number(Key)));
  if Amount = 0 then
    Exit;
  Alpha := FFillAlpha;
  Colour := FFill;
  Second := FGradient;
  FFillAlpha := FStyle.Number('opacity', 100) / 100 * Abs(Amount);
  FGradient := '';
  FFill := '#000000';
  if Amount < 0 then
    FFill := '#ffffff';
  Start;
  Corners(Points, False, True);
  PutFill;
  FFillAlpha := Alpha;
  FFill := Colour;
  FGradient := Second;
end;

function TShapePainter.Size(const Key: string; Default, Limit: Double): Double;
begin
  Result := Max(0, Min(Limit, FStyle.Number(Key, Default)));
end;

function TShapePainter.Part(const Key: string; Default, Side: Double): Double;
begin
  Result := Side * Max(0, Min(1, FStyle.Number(Key, Default)));
end;

function TShapePainter.Cut(Side, PartOf, Fixed: Double): Double;
begin
  if FStyle.Text('fixedSize', '0') <> '0' then
    Result := Size('size', Fixed, Side)
  else
    Result := Part('size', PartOf, Side);
end;

function TShapePainter.ArcSize(W, H: Double): Double;
var
  Factor: Double;
begin
  if FStyle.Flag('absoluteArcSize') then
    Exit(Min(W / 2, Min(H / 2, FStyle.Number('arcSize', 20) / 2)));
  Factor := FStyle.Number('arcSize', 15) / 100;
  Result := Min(W * Factor, H * Factor);
end;

procedure TShapePainter.Rectangle(X, Y, W, H: Double);
begin
  if FRounded then
    RoundRect(X, Y, W, H, ArcSize(W, H))
  else
    Rect(X, Y, W, H);
  Both;
end;

{ A bar at the bottom of a rectangle }
procedure TShapePainter.Footer(X, Y, W, H: Double);
var
  Bar, R, Side, T, PX, BX: Double;
  Fill, Stroke: string;
begin
  Bar := Min(H, FStyle.Number('footerSize'));
  if Bar <= 0 then
    Exit;
  Fill := FFill;
  Stroke := FStroke;
  if FStyle.Has('footerColor') then
    FStroke := PlainColour(FStyle.Text('footerColor'), '#000000');
  FFill := FStroke;
  R := 0;
  if FRounded then
    R := ArcSize(W, H);
  Side := Min(W / 2, R);
  Start;
  if Bar >= R then
  begin
    MoveTo(X, Y + H - Bar);
    LineTo(X, Y + H - R);
    QuadTo(X, Y + H, X + Side, Y + H);
    LineTo(X + W - Side, Y + H);
    QuadTo(X + W, Y + H, X + W, Y + H - R);
    LineTo(X + W, Y + H - Bar);
  end
  else
  begin
    T := 1 - Sqrt(Bar / R);
    PX := Side * T * T;
    BX := Side * T;
    MoveTo(X + PX, Y + H - Bar);
    QuadTo(X + BX, Y + H, X + Side, Y + H);
    LineTo(X + W - Side, Y + H);
    QuadTo(X + W - BX, Y + H, X + W - PX, Y + H - Bar);
  end;
  Close;
  Both;
  FFill := Fill;
  FStroke := Stroke;
end;

procedure TShapePainter.Swimlane(W, H: Double);
var
  Title, Side, Along, R, Foot, T, PX, BX: Double;
  Level: Boolean;
  LaneFill, Fill, Second, Stroke: string;

  { A point with its place along the title and its place down from it }
  procedure Go(Across, Down: Double; First: Boolean = False);
  begin
    if not Level then
    begin
      T := Across;
      Across := Down;
      Down := T;
    end;
    if First then
      MoveTo(Across, Down)
    else
      LineTo(Across, Down);
  end;

  procedure Bend(X1, Y1, X, Y: Double);
  begin
    if Level then
      QuadTo(X1, Y1, X, Y)
    else
      QuadTo(Y1, X1, Y, X);
  end;

begin
  Level := FStyle.Flag('horizontal', True);
  Title := Max(0, FStyle.Number('startSize', 40));
  if (Title = 0) and not FStyle.Flag('fixedHeader', True) then
    Exit;
  Side := H;
  Along := W;
  if not Level then
  begin
    Side := W;
    Along := H;
  end;
  Title := Min(Title, Side);
  LaneFill := PlainColour(FStyle.Text('swimlaneFillColor'), '#ffffff');
  R := 0;
  if FRounded then
  begin
    if FStyle.Flag('absoluteArcSize') then
      R := Min(W / 2, Min(H / 2, FStyle.Number('arcSize', 20) / 2))
    else
      R := Title * FStyle.Number('arcSize', 15) / 100 * 3;
    R := Min(Side - Title, Min(Title, R));
  end;
  Fill := FFill;
  Second := FGradient;
  Start;
  if FRounded and Level then
  begin
    MoveTo(W, Title);
    LineTo(W, R);
    QuadTo(W, 0, W - Min(W / 2, R), 0);
    LineTo(Min(W / 2, R), 0);
    QuadTo(0, 0, 0, R);
    LineTo(0, Title);
  end
  else if FRounded then
  begin
    MoveTo(Title, 0);
    LineTo(R, 0);
    QuadTo(0, 0, 0, Min(H / 2, R));
    LineTo(0, H - Min(H / 2, R));
    QuadTo(0, H, R, H);
    LineTo(Title, H);
  end
  else
  begin
    Go(0, Title, True);
    Go(0, 0);
    Go(Along, 0);
    Go(Along, Title);
  end;
  Put(True, FStyle.Flag('swimlaneHead', True));
  if Title < Side then
  begin
    FFill := LaneFill;
    FGradient := '';
    Start;
    if FRounded and Level then
    begin
      MoveTo(0, Title);
      LineTo(0, H - R);
      QuadTo(0, H, Min(W / 2, R), H);
      LineTo(W - Min(W / 2, R), H);
      QuadTo(W, H, W, H - R);
      LineTo(W, Title);
    end
    else if FRounded then
    begin
      MoveTo(Title, H);
      LineTo(W - R, H);
      QuadTo(W, H, W, H - Min(H / 2, R));
      LineTo(W, Min(H / 2, R));
      QuadTo(W, 0, W - R, 0);
      LineTo(Title, 0);
    end
    else
    begin
      Go(0, Title, True);
      Go(0, Side);
      Go(Along, Side);
      Go(Along, Title);
    end;
    Put(True, FStyle.Flag('swimlaneBody', True));
  end;
  FShadow := False;
  if FStyle.Flag('swimlaneLine', True) and (Title <> 0) then
  begin
    Start;
    Go(0, Title, True);
    Go(Along, Title);
    Draw;
  end;
  FFill := Fill;
  FGradient := Second;
  Foot := Min(Max(0, FStyle.Number('footerSize')), Side - Title);
  if Foot > 0 then
  begin
    Start;
    PX := Min(Along / 2, R);
    if Foot >= R then
    begin
      Go(0, Side - Foot, True);
      Go(0, Side - R);
      Bend(0, Side, PX, Side);
      Go(Along - PX, Side);
      Bend(Along, Side, Along, Side - R);
      Go(Along, Side - Foot);
    end
    else
    begin
      BX := 1 - Sqrt(Foot / R);
      Go(PX * BX * BX, Side - Foot, True);
      Bend(PX * BX, Side, PX, Side);
      Go(Along - PX, Side);
      Bend(Along - PX * BX, Side, Along - PX * BX * BX, Side - Foot);
    end;
    Close;
    Both;
  end;
  if FStyle.Has('separatorColor') then
  begin
    Stroke := FStroke;
    FStroke := PlainColour(FStyle.Text('separatorColor'), '#000000');
    FDashed := True;
    if Level then
      Line(W, Title, W, H)
    else
      Line(Title, 0, W, 0);
    FDashed := False;
    FStroke := Stroke;
  end;
end;

function TShapePainter.PaintArrowShape(const Name: string; W, H: Double): Boolean;
var
  Wide, Head, Top, Bottom, DX, DY, S: Double;
begin
  Result := True;
  if (Name = 'singleArrow') or (Name = 'doubleArrow') then
  begin
    Wide := Part('arrowWidth', 0.3, H);
    Head := Part('arrowSize', 0.2, W);
    Top := (H - Wide) / 2;
    Bottom := Top + Wide;
    if Name = 'singleArrow' then
      Outline([0, Top, W - Head, Top, W - Head, 0, W, H / 2, W - Head, H, W - Head, Bottom, 0,
        Bottom])
    else
      Outline([0, H / 2, Head, 0, Head, Top, W - Head, Top, W - Head, 0, W, H / 2, W - Head, H,
        W - Head, Bottom, Head, Bottom, Head, H]);
  end
  else if Name = 'corner' then
  begin
    DX := Size('dx', 20, W);
    DY := Size('dy', 20, H);
    Outline([0, 0, W, 0, W, DY, DX, DY, DX, H, 0, H]);
  end
  else if Name = 'tee' then
  begin
    DX := Size('dx', 20, W);
    DY := Size('dy', 20, H);
    Outline([0, 0, W, 0, W, DY, (W + DX) / 2, DY, (W + DX) / 2, H, (W - DX) / 2, H,
      (W - DX) / 2, DY, 0, DY]);
  end
  else if Name = 'cross' then
  begin
    S := Min(W, H);
    S := Max(0, Min(S, S * FStyle.Number('size', 0.2)));
    Top := (H - S) / 2;
    DX := (W - S) / 2;
    FRounded := False;
    Outline([0, Top, DX, Top, DX, 0, DX + S, 0, DX + S, Top, W, Top, W, Top + S, DX + S, Top + S,
      DX + S, H, DX, H, DX, Top + S, 0, Top + S]);
  end
  else if Name = 'crossbar' then
  begin
    Start;
    MoveTo(0, 0);
    LineTo(0, H);
    MoveTo(W, 0);
    LineTo(W, H);
    MoveTo(0, H / 2);
    LineTo(W, H / 2);
    Both;
  end
  else if Name = 'curlyBracket' then
  begin
    FFill := '';
    S := Part('size', 0.5, W);
    Outline([W, 0, S, 0, S, H / 2, 0, H / 2, S, H / 2, S, H, W, H], False);
  end
  else
    Result := False;
end;

function TShapePainter.PaintFlowShape(const Name: string; W, H: Double): Boolean;
var
  S, DX, DY, Arc, TabX: Double;
  I: Integer;
  Left, Lid: Boolean;

  procedure Waist(Top: Double);
  begin
    Start;
    MoveTo(0, Top);
    CurveTo(0, Top + DY, W, Top + DY, W, Top);
  end;

begin
  Result := True;
  if Name = 'hexagon' then
  begin
    if FStyle.Text('fixedSize', '0') <> '0' then
      S := Size('size', 20, W / 2)
    else
      S := Part('size', 0.25, W);
    Outline([S, 0, W - S, 0, W, H / 2, W - S, H, S, H, 0, H / 2]);
  end
  else if Name = 'parallelogram' then
  begin
    S := Cut(W, 0.2, 20);
    Outline([0, H, S, 0, W, 0, W - S, H]);
  end
  else if Name = 'trapezoid' then
  begin
    S := Min(W / 2, Cut(W, 0.2, 20));
    Outline([0, H, S, 0, W - S, 0, W, H]);
  end
  else if Name = 'step' then
  begin
    S := Cut(W, 0.2, 20);
    Outline([0, 0, W - S, 0, W, H / 2, W - S, H, 0, H, S, H / 2]);
  end
  else if Name = 'card' then
  begin
    S := Size('size', 30, Min(W, H));
    Outline([S, 0, W, 0, W, H, 0, H, 0, S]);
  end
  else if Name = 'manualInput' then
  begin
    S := Min(H, FStyle.Number('size', 30));
    Outline([0, H, 0, S, W, 0, W, H]);
  end
  else if Name = 'loopLimit' then
  begin
    S := Min(W / 2, Min(H, FStyle.Number('size', 20)));
    Outline([S, 0, W - S, 0, W, S * 0.8, W, H, 0, H, 0, S * 0.8]);
  end
  else if Name = 'offPageConnector' then
  begin
    S := Part('size', 3 / 8, H);
    Outline([0, 0, W, 0, W, H - S, W / 2, H, 0, H - S]);
  end
  else if Name = 'callout' then
  begin
    S := Size('size', 30, H);
    DX := Part('position', 0.5, W);
    TabX := Part('position2', 0.5, W);
    DY := Size('base', 20, W);
    Outline([0, 0, W, 0, W, H - S, Min(W, DX + DY), H - S, TabX, H, Max(0, DX), H - S, 0, H - S],
      True, 4);
  end
  else if Name = 'document' then
  begin
    DY := Part('size', 0.3, H);
    S := DY / 2;
    if FRounded then
      S := 0;
    Bent(0, 0, [ToPoint(W, 0), ToPoint(W, H - DY / 2), BentTo(W * 3 / 4, H - DY * 1.4, W / 2,
      H - DY / 2), BentTo(W / 4, H + DY * 0.4, 0, H - DY / 2), ToPoint(0, S)]);
  end
  else if Name = 'tape' then
  begin
    DY := Part('size', 0.4, H);
    Bent(0, DY / 2, [BentTo(W / 4, DY * 1.4, W / 2, DY / 2), BentTo(W * 3 / 4, -DY * 0.4, W,
      DY / 2), ToPoint(W, H - DY / 2), BentTo(W * 3 / 4, H - DY * 1.4, W / 2, H - DY / 2),
      BentTo(W / 4, H + DY * 0.4, 0, H - DY / 2), ToPoint(0, DY / 2)]);
  end
  else if Name = 'dataStorage' then
  begin
    S := Cut(W, 0.1, 20);
    Bent(S, 0, [ToPoint(W, 0), BentTo(W - S * 2, H / 2, W, H), ToPoint(S, H), BentTo(-S, H / 2, S,
      0)]);
  end
  else if Name = 'or' then
    Bent(0, 0, [BentTo(W, 0, W, H / 2), BentTo(W, H, 0, H)])
  else if Name = 'xor' then
    Bent(0, 0, [BentTo(W, 0, W, H / 2), BentTo(W, H, 0, H), BentTo(W / 2, H / 2, 0, 0)])
  else if Name = 'delay' then
  begin
    DX := Min(W, H / 2);
    Start;
    MoveTo(0, 0);
    LineTo(W - DX, 0);
    QuadTo(W, 0, W, H / 2);
    QuadTo(W, H, W - DX, H);
    LineTo(0, H);
    Close;
    Both;
  end
  else if Name = 'display' then
  begin
    DX := Min(W, H / 2);
    S := Min(W - DX, Max(0, FStyle.Number('size', 0.25)) * W);
    Start;
    MoveTo(0, H / 2);
    LineTo(S, 0);
    LineTo(W - DX, 0);
    QuadTo(W, 0, W, H / 2);
    QuadTo(W, H, W - DX, H);
    LineTo(S, H);
    Close;
    Both;
  end
  else if Name = 'switch' then
  begin
    Start;
    MoveTo(0, 0);
    QuadTo(W / 2, H / 2, W, 0);
    QuadTo(W / 2, H / 2, W, H);
    QuadTo(W / 2, H / 2, 0, H);
    QuadTo(W / 2, H / 2, 0, 0);
    Both;
  end
  else if Name = 'cloud' then
  begin
    Start;
    MoveTo(0.25 * W, 0.25 * H);
    CurveTo(0.05 * W, 0.25 * H, 0, 0.5 * H, 0.16 * W, 0.55 * H);
    CurveTo(0, 0.66 * H, 0.18 * W, 0.9 * H, 0.31 * W, 0.8 * H);
    CurveTo(0.4 * W, H, 0.7 * W, H, 0.8 * W, 0.8 * H);
    CurveTo(W, 0.8 * H, W, 0.6 * H, 0.875 * W, 0.5 * H);
    CurveTo(W, 0.3 * H, 0.8 * W, 0.1 * H, 0.625 * W, 0.2 * H);
    CurveTo(0.5 * W, 0.05 * H, 0.3 * W, 0.05 * H, 0.25 * W, 0.25 * H);
    Close;
    Both;
  end
  else if (Name = 'cylinder') or (Name = 'datastore') then
  begin
    if Name = 'datastore' then
      DY := Min(H / 2, RoundUp(H / 8) + FWidth - 1)
    else if FStyle.Has('size') then
      DY := Part('size', 0, H)
    else
      DY := Min(40, RoundUp(H / 5));
    Start;
    MoveTo(0, DY);
    CurveTo(0, -DY / 3, W, -DY / 3, W, DY);
    LineTo(W, H - DY);
    CurveTo(W, H + DY / 3, 0, H + DY / 3, 0, H - DY);
    Close;
    Both;
    if Name = 'cylinder' then
    begin
      Waist(DY);
      Draw;
    end
    else
    begin
      Start;
      for I := 0 to 2 do
      begin
        MoveTo(0, DY + I * DY / 2);
        CurveTo(0, 2 * DY + I * DY / 2, W, 2 * DY + I * DY / 2, W, DY + I * DY / 2);
      end;
      Draw;
    end;
  end
  else if (Name = 'cylinder2') or (Name = 'cylinder3') then
  begin
    S := Size('size', 15, H / 2);
    Lid := (Name = 'cylinder2') or FStyle.Flag('lid', True);
    if S = 0 then
    begin
      Rect(0, 0, W, H);
      Both;
      Exit;
    end;
    Start;
    if Lid then
    begin
      MoveTo(0, S);
      ArcTo(W / 2, 0);
      ArcTo(W, S);
    end
    else
    begin
      MoveTo(0, 0);
      ArcTo(W / 2, S, False);
      ArcTo(W, 0, False);
    end;
    LineTo(W, H - S);
    ArcTo(W / 2, H);
    ArcTo(0, H - S);
    Close;
    Both;
    if Lid then
    begin
      Start;
      MoveTo(W, S);
      ArcTo(W / 2, 2 * S);
      ArcTo(0, S);
      Draw;
    end;
  end
  else if (Name = 'note') or (Name = 'note2') then
  begin
    S := Size('size', 30, Min(W, H));
    FRounded := False;
    Outline([0, 0, W - S, 0, W, S, W, H, 0, H]);
    Shade([W - S, 0, W - S, S, W, S], 'darkOpacity');
    Start;
    MoveTo(W - S, 0);
    LineTo(W - S, S);
    LineTo(W, S);
    Draw;
  end
  else if Name = 'cube' then
  begin
    S := Size('size', 20, Min(W, H));
    FRounded := False;
    Outline([0, 0, W - S, 0, W, S, W, H, S, H, 0, H - S]);
    Shade([0, 0, W - S, 0, W, S, S, S], 'darkOpacity');
    Shade([0, 0, S, S, S, H, 0, H - S], 'darkOpacity2');
    Start;
    MoveTo(S, H);
    LineTo(S, S);
    LineTo(0, 0);
    MoveTo(S, S);
    LineTo(W, S);
    Draw;
  end
  else if Name = 'folder' then
  begin
    DX := Size('tabWidth', 60, W);
    DY := Size('tabHeight', 20, H);
    Left := FStyle.Text('tabPosition', 'right') = 'left';
    FRounded := FStyle.Flag('rounded');
    Arc := FStyle.Number('arcSize', 0.1);
    if not FStyle.Flag('absoluteArcSize') then
      Arc := Min(W, H) * Arc;
    Arc := Min(Arc, Min(W / 2, (H - DY) / 2));
    DX := Min(W - Arc, Max(DX, Arc));
    if not FRounded then
      Arc := 0;
    Start;
    if Left then
    begin
      MoveTo(Arc, DY);
      LineTo(Arc, 0);
      LineTo(DX, 0);
      LineTo(DX, DY);
    end
    else
    begin
      MoveTo(W - DX, DY);
      LineTo(W - DX, 0);
      LineTo(W - Arc, 0);
      LineTo(W - Arc, DY);
    end;
    if FRounded then
    begin
      MoveTo(0, Arc + DY);
      ArcTo(Arc, DY);
      LineTo(W - Arc, DY);
      ArcTo(W, Arc + DY);
      LineTo(W, H - Arc);
      ArcTo(W - Arc, H);
      LineTo(Arc, H);
      ArcTo(0, H - Arc);
    end
    else
    begin
      MoveTo(0, DY);
      LineTo(W, DY);
      LineTo(W, H);
      LineTo(0, H);
    end;
    Close;
    Both;
    if FStyle.Text('folderSymbol') = 'triangle' then
    begin
      Start;
      MoveTo(W - 30, DY + 20);
      LineTo(W - 20, DY + 10);
      LineTo(W - 10, DY + 20);
      Close;
      Draw;
    end;
  end
  else if (Name = 'process') or (Name = 'process2') or (Name = 'internalStorage') then
  begin
    Rectangle(0, 0, W, H);
    Arc := 0;
    if FRounded then
      Arc := Min(W, H) * FStyle.Number('arcSize', 15) / 100;
    Start;
    if Name = 'internalStorage' then
    begin
      DX := Max(Arc, Min(W, FStyle.Number('dx', 20)));
      DY := Max(Arc, Min(H, FStyle.Number('dy', 20)));
      Line(0, DY, W, DY);
      Line(DX, 0, DX, H);
    end
    else
    begin
      if FStyle.Flag('fixedSize') then
        S := Size('size', 0.1, W)
      else
        S := Part('size', 0.1, W);
      S := RoundUp(Max(S, Arc));
      MoveTo(S, 0);
      LineTo(S, H);
      MoveTo(W - S, 0);
      LineTo(W - S, H);
      Draw;
    end;
    Footer(0, 0, W, H);
  end
  else if Name = 'plus' then
  begin
    Rectangle(0, 0, W, H);
    S := Min(W / 5, H / 5) + 1;
    Start;
    MoveTo(W / 2, S);
    LineTo(W / 2, H - S);
    MoveTo(S, H / 2);
    LineTo(W - S, H / 2);
    Draw;
    Footer(0, 0, W, H);
  end
  else if (Name = 'tapeData') or (Name = 'orEllipse') or (Name = 'sumEllipse') or
    (Name = 'lineEllipse') then
  begin
    Ellipse(0, 0, W, H);
    Both;
    if Name = 'tapeData' then
      Line(W / 2, H, W, H)
    else if Name = 'sumEllipse' then
    begin
      S := 0.145;
      Line(W * S, H * S, W * (1 - S), H * (1 - S));
      Line(W * (1 - S), H * S, W * S, H * (1 - S));
    end
    else
    begin
      if (Name = 'orEllipse') or (FStyle.Text('line') <> 'vertical') then
        Line(0, H / 2, W, H / 2);
      if (Name = 'orEllipse') or (FStyle.Text('line') = 'vertical') then
        Line(W / 2, 0, W / 2, H);
    end;
  end
  else
    Result := False;
end;

function TShapePainter.PaintUmlShape(const Name: string; W, H: Double): Boolean;
var
  S, Arc, DX, DY, Top, Bottom, Middle: Double;
  Text, Stroke, Fill: string;
  Mirror: Boolean;

  procedure Jetty(Y: Double);
  begin
    MoveTo(DX / 2, Y);
    LineTo(DX, Y);
    LineTo(DX, Y + DY);
    LineTo(DX / 2, Y + DY);
  end;

begin
  Result := True;
  if Name = 'umlActor' then
  begin
    Ellipse(W / 4, 0, W / 2, H / 4);
    Both;
    Start;
    MoveTo(W / 2, H / 4);
    LineTo(W / 2, 2 * H / 3);
    MoveTo(W / 2, H / 3);
    LineTo(0, H / 3);
    MoveTo(W / 2, H / 3);
    LineTo(W, H / 3);
    MoveTo(W / 2, 2 * H / 3);
    LineTo(0, H);
    MoveTo(W / 2, 2 * H / 3);
    LineTo(W, H);
    Draw;
  end
  else if Name = 'umlBoundary' then
  begin
    Line(0, H / 4, 0, H * 3 / 4);
    Line(0, H / 2, W / 6, H / 2);
    Ellipse(W / 6, 0, W * 5 / 6, H);
    Both;
  end
  else if Name = 'umlEntity' then
  begin
    Ellipse(0, 0, W, H);
    Both;
    Line(W / 8, H, W * 7 / 8, H);
  end
  else if Name = 'umlDestroy' then
  begin
    Start;
    MoveTo(W, 0);
    LineTo(0, H);
    MoveTo(0, 0);
    LineTo(W, H);
    Draw;
  end
  else if Name = 'umlControl' then
  begin
    Line(W * 3 / 8, H / 8 * 1.1, W * 5 / 8, 0);
    Ellipse(0, H / 8, W, H * 7 / 8);
    Both;
    Line(W * 3 / 8, H / 8 * 1.1, W * 5 / 8, H / 4);
  end
  else if Name = 'umlLifeline' then
  begin
    Mirror := FStyle.Flag('lifelineMirror');
    Bottom := H;
    S := Size('size', 40, H);
    if Mirror then
    begin
      S := Size('size', 40, H / 2);
      Bottom := H - S;
    end;
    Text := FStyle.Text('participant');
    if Text = 'umlLifeline' then
      Text := '';
    PaintShape(Text, W, S);
    if Mirror then
    begin
      FY := FY + H - S;
      PaintShape(Text, W, S);
      FY := FY - (H - S);
    end;
    if S < Bottom then
    begin
      Stroke := FStroke;
      Mirror := FDashed;
      FDashed := FStyle.Flag('lifelineDashed', True);
      if FStyle.Has('lifelineColor') then
        FStroke := PlainColour(FStyle.Text('lifelineColor'), '#000000');
      Line(W / 2, S, W / 2, Bottom);
      FStroke := Stroke;
      FDashed := Mirror;
    end;
  end
  else if Name = 'umlFrame' then
  begin
    DX := Min(W, Max(10, FStyle.Number('width', 60)));
    DY := Min(H, Max(15, FStyle.Number('height', 30)));
    Fill := FFill;
    FFill := PlainColour(FStyle.Text('swimlaneFillColor'), '#ffffff');
    Rect(0, 0, W, H);
    PutFill;
    FFill := Fill;
    FRounded := False;
    Outline([0, 0, DX, 0, DX, Max(0, DY - 15), Max(0, DX - 10), DY, 0, DY]);
    Start;
    MoveTo(DX, 0);
    LineTo(W, 0);
    LineTo(W, H);
    LineTo(0, H);
    LineTo(0, DY);
    Draw;
  end
  else if Name = 'umlState' then
  begin
    Arc := 0;
    if FStyle.Flag('rounded') then
    begin
      Arc := FStyle.Number('arcSize', 0.1);
      if not FStyle.Flag('absoluteArcSize') then
        Arc := Min(W, H) * Arc;
      Arc := Min(Arc, Min(W / 2, H / 2));
    end;
    Text := FStyle.Text('umlStateConnection');
    DX := 0;
    if Text <> '' then
      DX := 10;
    Start;
    MoveTo(DX, Arc);
    ArcTo(DX + Arc, 0);
    LineTo(W - Arc, 0);
    ArcTo(W, Arc);
    LineTo(W, H - Arc);
    ArcTo(W - Arc, H);
    LineTo(DX + Arc, H);
    ArcTo(DX, H - Arc);
    Close;
    Both;
    if FStyle.Text('umlStateSymbol') = 'collapseState' then
    begin
      RoundRect(W - 40, H - 20, 10, 10, 3);
      Draw;
      RoundRect(W - 20, H - 20, 10, 10, 3);
      Draw;
      Line(W - 30, H - 15, W - 20, H - 15);
    end;
    if Text <> '' then
    begin
      Ellipse(0, H / 2 - 10, 20, 20);
      Both;
    end;
    if Text = 'connPointRefExit' then
    begin
      Start;
      MoveTo(5, H / 2 - 5);
      LineTo(15, H / 2 + 5);
      MoveTo(15, H / 2 - 5);
      LineTo(5, H / 2 + 5);
      Draw;
    end;
  end
  else if (Name = 'module') or (Name = 'component') then
  begin
    if Name = 'module' then
    begin
      DX := FStyle.Number('jettyWidth', 20);
      DY := FStyle.Number('jettyHeight', 10);
      Top := Min(DY, H - DY);
      Bottom := Min(Top + 2 * DY, H - DY);
    end
    else
    begin
      DX := FStyle.Number('jettyWidth', 32);
      DY := FStyle.Number('jettyHeight', 12);
      Top := 0.3 * H - DY / 2;
      Bottom := 0.7 * H - DY / 2;
    end;
    Middle := DX / 2;
    FRounded := False;
    Outline([Middle, 0, W, 0, W, H, Middle, H, Middle, Bottom + DY, 0, Bottom + DY, 0, Bottom,
      Middle, Bottom, Middle, Top + DY, 0, Top + DY, 0, Top, Middle, Top]);
    Start;
    Jetty(Top);
    Jetty(Bottom);
    Draw;
  end
  else if Name = 'associativeEntity' then
  begin
    Rectangle(0, 0, W, H);
    Start;
    Corners([W / 2, 0, W, H / 2, W / 2, H, 0, H / 2], FRounded, True);
    Draw;
    Footer(0, 0, W, H);
  end
  else if (Name = 'startState') or (Name = 'endState') then
  begin
    S := Min(4, Min(W / 5, H / 5));
    if (W > 0) and (H > 0) then
    begin
      Ellipse(S, S, W - 2 * S, H - 2 * S);
      Both;
    end;
    if Name = 'endState' then
    begin
      Ellipse(0, 0, W, H);
      Draw;
    end;
  end
  else
    Result := False;
end;

procedure TShapePainter.PaintShape(const Name: string; W, H: Double);
var
  S: Double;
  Drawing: Boolean;
  Stroke: string;

  procedure Border(const Key: string; X, Y: Double);
  begin
    if FStyle.Text(Key, '1') = '1' then
    begin
      LineTo(X, Y);
      Drawing := True;
    end
    else
      MoveTo(X, Y);
  end;

begin
  if Name = 'ellipse' then
  begin
    Ellipse(0, 0, W, H);
    Both;
    S := Min(Max(0, FStyle.Number('centerRadius')), Min(W / 2, H / 2));
    if S > 0 then
    begin
      Stroke := FFill;
      FFill := FStroke;
      if FStyle.Has('centerColor') then
        FFill := PlainColour(FStyle.Text('centerColor'), '#000000');
      Ellipse(W / 2 - S, H / 2 - S, 2 * S, 2 * S);
      PutFill;
      FFill := Stroke;
    end;
  end
  else if Name = 'doubleEllipse' then
  begin
    Ellipse(0, 0, W, H);
    Both;
    S := FStyle.Number('margin', Min(3 + FWidth, Min(W / 5, H / 5)));
    if (W > 2 * S) and (H > 2 * S) then
    begin
      Ellipse(S, S, W - 2 * S, H - 2 * S);
      Draw;
    end;
  end
  else if (Name = 'rhombus') or (Name = 'sortShape') then
  begin
    Outline([W / 2, 0, W, H / 2, W / 2, H, 0, H / 2]);
    if Name = 'sortShape' then
      Line(0, H / 2, W, H / 2);
  end
  else if Name = 'triangle' then
    Outline([0, 0, W, H / 2, 0, H])
  else if Name = 'actor' then
  begin
    Start;
    MoveTo(0, H);
    CurveTo(0, 3 * H / 5, 0, 2 * H / 5, W / 2, 2 * H / 5);
    CurveTo(W / 6, 2 * H / 5, W / 6, 0, W / 2, 0);
    CurveTo(W * 5 / 6, 0, W * 5 / 6, 2 * H / 5, W / 2, 2 * H / 5);
    CurveTo(W, 2 * H / 5, W, 3 * H / 5, W, H);
    Close;
    Both;
  end
  else if Name = 'line' then
    Line(0, H / 2, W, H / 2)
  else if (Name = 'swimlane') or (Name = 'table') then
    Swimlane(W, H)
  else if (Name = 'partialRectangle') or (Name = 'tableRow') then
  begin
    Rect(0, 0, W, H);
    PutFill;
    FShadow := False;
    Start;
    Drawing := False;
    MoveTo(0, 0);
    Border('top', W, 0);
    Border('right', W, H);
    Border('bottom', 0, H);
    if FStyle.Text('left', '1') = '1' then
      Border('left', 0, 0);
    if Drawing then
      Draw;
  end
  else if Name = 'waypoint' then
  begin
    S := Max(0, FStyle.Number('size', 6) - 2) + 2 * FWidth;
    Stroke := FFill;
    FFill := FStroke;
    Ellipse((W - S) / 2, (H - S) / 2, S, S);
    PutFill;
    FFill := Stroke;
  end
  else if Name = 'image' then
    PaintPicture(W, H, False)
  else if not PaintFlowShape(Name, W, H) and not PaintArrowShape(Name, W, H) and
    not PaintUmlShape(Name, W, H) then
  begin
    Rectangle(0, 0, W, H);
    Footer(0, 0, W, H);
    if (Name = 'label') and FStyle.Has('image') then
      PaintPicture(W, H, True);
  end;
end;

{ A picture that is the shape, or that is beside the label }
procedure TShapePainter.PaintPicture(W, H: Double; IsLabel: Boolean);
var
  Mark: TDiagramMark;
  Box: TDiagramRect;
  Space: Double;
  P: TDiagramPoint;
  Fill, Stroke: string;
begin
  Box := DiagramRect(0, 0, W, H);
  if IsLabel then
  begin
    Box.Width := FStyle.Number('imageWidth', 24);
    Box.Height := FStyle.Number('imageHeight', 24);
    Space := FStyle.Number('spacing', 2) + 5;
    if FStyle.Text('imageAlign', 'left') = 'center' then
      Box.X := (W - Box.Width) / 2
    else if FStyle.Text('imageAlign', 'left') = 'right' then
      Box.X := W - Box.Width - Space
    else
      Box.X := Space;
    if FStyle.Text('imageVerticalAlign', 'middle') = 'top' then
      Box.Y := Space
    else if FStyle.Text('imageVerticalAlign', 'middle') = 'bottom' then
      Box.Y := H - Box.Height - Space
    else
      Box.Y := (H - Box.Height) / 2;
  end;
  if not FStyle.Has('image') then
  begin
    Rectangle(0, 0, W, H);
    Exit;
  end;
  Fill := FFill;
  Stroke := FStroke;
  FFill := PlainColour(FStyle.Text('imageBackground'), '#ffffff');
  FStroke := PlainColour(FStyle.Text('imageBorder'), '#000000');
  if not IsLabel then
  begin
    Rect(0, 0, W, H);
    PutFill;
  end;
  Mark := TDiagramMark.Create;
  FMarks.Add(Mark);
  Mark.Picture := FStyle.Text('image');
  Mark.FillAlpha := FFillAlpha;
  Mark.StrokeAlpha := FFillAlpha;
  Mark.KeepsShape := IsLabel or FStyle.Flag('imageAspect', True);
  { Its middle turns with the shape. The picture itself stays upright. }
  P := Map(Box.X + Box.Width / 2, Box.Y + Box.Height / 2);
  if Abs(FTurnCos) < NearlyNothing then
  begin
    Space := Box.Width;
    Box.Width := Box.Height;
    Box.Height := Space;
  end;
  Mark.PictureBox := DiagramRect(P.X - Box.Width / 2, P.Y - Box.Height / 2, Box.Width, Box.Height);
  if not IsLabel then
  begin
    Rect(0, 0, W, H);
    Draw;
  end;
  FFill := Fill;
  FStroke := Stroke;
end;

procedure TShapePainter.SetUp;
var
  Opacity: Double;
begin
  FX := 0;
  FY := 0;
  FTurnCos := 1;
  FTurnSin := 0;
  FCenterX := 0;
  FCenterY := 0;
  FFlipH := False;
  FFlipV := False;
  FStroke := PlainColour(FStyle.Text('strokeColor'), '#000000');
  FFill := FStyle.Text('fillColor');
  if FFill = 'strokeColor' then
    FFill := FStroke
  else
    FFill := PlainColour(FFill, '#ffffff');
  if FStroke = 'fillColor' then
    FStroke := FFill;
  FGradient := '';
  if FFill <> '' then
    FGradient := PlainColour(FStyle.Text('gradientColor'), '#ffffff');
  FWidth := FStyle.Number('strokeWidth', 1);
  Opacity := FStyle.Number('opacity', 100) / 100;
  FFillAlpha := Opacity * FStyle.Number('fillOpacity', 100) / 100;
  FStrokeAlpha := Opacity * FStyle.Number('strokeOpacity', 100) / 100;
  FDashed := FStyle.Flag('dashed');
  FShadow := FStyle.Flag('shadow');
  FRounded := FStyle.Flag('rounded');
end;

procedure TShapePainter.PaintVertex;
var
  Turn, W, H, Swap: Double;
  Direction, Name: string;
begin
  Direction := FStyle.Text('direction');
  Turn := FPlace.Rotation;
  if Direction = 'north' then
    Turn := Turn + 270
  else if Direction = 'west' then
    Turn := Turn + 180
  else if Direction = 'south' then
    Turn := Turn + 90;
  FTurnCos := Cos(DegToRad(Turn));
  FTurnSin := Sin(DegToRad(Turn));
  FCenterX := FPlace.CenterX;
  FCenterY := FPlace.CenterY;
  FFlipH := FStyle.Flag('flipH');
  FFlipV := FStyle.Flag('flipV');
  W := FPlace.Box.Width;
  H := FPlace.Box.Height;
  if (Direction = 'north') or (Direction = 'south') then
  begin
    Swap := W;
    W := H;
    H := Swap;
    FFlipH := FFlipV;
    FFlipV := FStyle.Flag('flipH');
  end;
  FX := FCenterX - W / 2;
  FY := FCenterY - H / 2;
  Name := FStyle.Text('shape', 'label');
  if (W > 0) and (H > 0) or (Name = 'line') then
    PaintShape(Name, W, H);
end;

{ ---- Lines ---- }

type
  { The end of a line, before the line is made shorter for its arrow }
  TArrow = record
    Name: string;
    { Where it points, and where the line ends }
    X, Y, EndX, EndY: Double;
    UnitX, UnitY, Size, Wide: Double;
    Filled, AtSource: Boolean;
  end;

function ArrowOf(Style: TCellStyle; var Points: TDiagramPoints; AtSource: Boolean; Wide: Double):
  TArrow;
var
  Prefix: string;
  P0, PE: TDiagramPoint;
  Distance, Whole, Factor: Double;

  procedure Back(Along, Extra: Double);
  begin
    Result.EndX := Result.X - Result.UnitX * (Along * Whole + Extra);
    Result.EndY := Result.Y - Result.UnitY * (Along * Whole + Extra);
  end;

begin
  Prefix := 'end';
  P0 := Points[High(Points) - 1];
  PE := Points[High(Points)];
  if AtSource then
  begin
    Prefix := 'start';
    P0 := Points[1];
    PE := Points[0];
  end;
  Result.Name := Style.Text(Prefix + 'Arrow');
  Result.AtSource := AtSource;
  Result.Filled := Style.Flag(Prefix + 'Fill', True);
  Result.Size := Style.Number(Prefix + 'Size', 6);
  Result.Wide := Wide;
  Result.X := PE.X;
  Result.Y := PE.Y;
  Result.EndX := PE.X;
  Result.EndY := PE.Y;
  Distance := Sqrt(Sqr(PE.X - P0.X) + Sqr(PE.Y - P0.Y));
  if (Result.Name = '') or (Distance = 0) then
  begin
    Result.Name := '';
    Exit;
  end;
  Result.UnitX := (PE.X - P0.X) / Distance;
  Result.UnitY := (PE.Y - P0.Y) / Distance;
  { Two sizes are used by the arrows: with and without one more. }
  Whole := Result.Size + Wide;
  Factor := Wide * 1.118;
  if (Result.Name = 'classic') or (Result.Name = 'classicThin') then
    Back(0.75, Factor)
  else if (Result.Name = 'block') or (Result.Name = 'blockThin') or (Result.Name = 'async') then
    Back(1, Factor)
  else if (Result.Name = 'open') or (Result.Name = 'openThin') then
    Back(0, 2 * Factor)
  else if Result.Name = 'oval' then
    Back(0, Result.Size / 2)
  else if Result.Name = 'doubleBlock' then
    Back(2, Factor)
  else if Result.Name = 'diamond' then
    Back(1, Wide * 0.7071)
  else if Result.Name = 'diamondThin' then
    Back(1, Wide * 0.9862)
  else if (Result.Name = 'manyOptional') or (((Result.Name = 'ERzeroToMany') or
    (Result.Name = 'ERzeroToOne')) and not Result.Filled) then
    Back(2, 2 - Wide / 2)
  else if (Result.Name = 'box') or (Result.Name = 'halfCircle') then
    Back(1, 1)
  else if (Result.Name = 'circle') or (Result.Name = 'circlePlus') then
    Back(2, Wide);
  if AtSource then
    Points[0] := DiagramPoint(Result.EndX, Result.EndY)
  else
    Points[High(Points)] := DiagramPoint(Result.EndX, Result.EndY);
end;

procedure PaintArrow(Painter: TShapePainter; const Arrow: TArrow);
var
  NX, NY, UX, UY, PX, PY, Half, Factor: Double;
  Name: string;

  { A point that is so many arrow lengths back from the end, and so many beside it }
  procedure At(Back, Beside: Double; First: Boolean = False);
  begin
    if First then
      Painter.MoveTo(PX - Back * NX - Beside * NY, PY - Back * NY + Beside * NX)
    else
      Painter.LineTo(PX - Back * NX - Beside * NY, PY - Back * NY + Beside * NX);
  end;

  procedure Finish;
  begin
    if Arrow.Filled then
      Painter.Both
    else
      Painter.Draw;
  end;

  procedure Round(Back, Radius: Double);
  begin
    Painter.Ellipse(PX - Back * NX - Radius, PY - Back * NY - Radius, 2 * Radius, 2 * Radius);
  end;

var
  Fill: string;
begin
  Name := Arrow.Name;
  if Name = '' then
    Exit;
  UX := Arrow.UnitX;
  UY := Arrow.UnitY;
  NX := UX * (Arrow.Size + Arrow.Wide);
  NY := UY * (Arrow.Size + Arrow.Wide);
  Half := 0.5;
  if (Name = 'classicThin') or (Name = 'blockThin') or (Name = 'openThin') then
    Half := 1 / 3;
  Factor := 1.118;
  if Name = 'diamond' then
    Factor := 0.7071
  else if Name = 'diamondThin' then
    Factor := 0.9862
  else if Name = 'openAsync' then
    Factor := 0;
  PX := Arrow.X - UX * Arrow.Wide * Factor;
  PY := Arrow.Y - UY * Arrow.Wide * Factor;
  Painter.Start;
  if (Name = 'classic') or (Name = 'classicThin') or (Name = 'block') or (Name = 'blockThin') then
  begin
    At(0, 0, True);
    At(1, Half);
    if Name[1] = 'c' then
      At(0.75, 0);
    At(1, -Half);
    Painter.Close;
    Finish;
    Exit;
  end;
  if (Name = 'open') or (Name = 'openThin') then
  begin
    At(1, Half, True);
    At(0, 0);
    At(1, -Half);
    Painter.Draw;
    Exit;
  end;
  if (Name = 'async') or (Name = 'openAsync') then
  begin
    if not Arrow.AtSource then
      Half := -Half;
    At(0, 0, True);
    At(1, Half);
    if Name = 'openAsync' then
      Painter.Draw
    else
    begin
      At(1, 0);
      Painter.Close;
      Finish;
    end;
    Exit;
  end;
  if Name = 'doubleBlock' then
  begin
    At(0, 0, True);
    At(1, 0.5);
    At(1, -0.5);
    Painter.Close;
    At(1, 0, True);
    At(2, 0.5);
    At(2, -0.5);
    Painter.Close;
    Finish;
    Exit;
  end;
  if (Name = 'diamond') or (Name = 'diamondThin') then
  begin
    Half := 0.5;
    if Name = 'diamondThin' then
      Half := 1 / 3.4;
    At(0, 0, True);
    At(0.5, Half);
    At(1, 0);
    At(0.5, -Half);
    Painter.Close;
    Finish;
    Exit;
  end;
  { The others begin at the end itself. }
  PX := Arrow.X;
  PY := Arrow.Y;
  if Name = 'oval' then
  begin
    Round(0, Arrow.Size / 2);
    Finish;
    Exit;
  end;
  if (Name = 'circle') or (Name = 'circlePlus') then
  begin
    Round((Arrow.Size + 2 * Arrow.Wide) / (Arrow.Size + Arrow.Wide), Arrow.Size + Arrow.Wide);
    Finish;
    if Name = 'circle' then
      Exit;
    NX := UX * (Arrow.Size + 2 * Arrow.Wide);
    NY := UY * (Arrow.Size + 2 * Arrow.Wide);
    Half := Arrow.Wide;
    Painter.Start;
    Painter.MoveTo(PX - UX * Half, PY - UY * Half);
    Painter.LineTo(PX - 2 * NX + UX * Half, PY - 2 * NY + UY * Half);
    Painter.MoveTo(PX - NX - NY + UY * Half, PY - NY + NX - UX * Half);
    Painter.LineTo(PX + NY - NX - UY * Half, PY - NY - NX + UX * Half);
    Painter.Draw;
    Exit;
  end;
  NX := NX + UX;
  NY := NY + UY;
  if Name = 'baseDash' then
  begin
    At(0, 0.5, True);
    At(0, -0.5);
  end
  else if Name = 'dash' then
  begin
    At(0.5, 0.5, True);
    At(1.5, -0.5);
  end
  else if Name = 'cross' then
  begin
    At(0.5, 0.5, True);
    At(1.5, -0.5);
    At(0.5, -0.5, True);
    At(1.5, 0.5);
  end
  else if Name = 'box' then
  begin
    At(0, 0.5, True);
    At(0, -0.5);
    At(1, -0.5);
    At(1, 0.5);
    Painter.Close;
    Finish;
    Exit;
  end
  else if Name = 'halfCircle' then
  begin
    At(0, 1, True);
    Painter.QuadTo(PX - NX - NY, PY - NY + NX, PX - NX, PY - NY);
    Painter.QuadTo(PX - NX + NY, PY - NY - NX, PX + NY, PY - NX);
  end
  else if Name = 'ERone' then
  begin
    At(0.5, 0.5, True);
    At(0.5, -0.5);
  end
  else if Name = 'ERmandOne' then
  begin
    At(0.5, 0.5, True);
    At(0.5, -0.5);
    At(1, 0.5, True);
    At(1, -0.5);
  end
  else if (Name = 'ERmany') or (Name = 'ERoneToMany') then
  begin
    if Name = 'ERoneToMany' then
    begin
      At(1, 0.5, True);
      At(1, -0.5);
    end;
    At(0, -0.5, True);
    At(1, 0);
    At(0, 0.5);
  end
  else if (Name = 'ERzeroToMany') or (Name = 'ERzeroToOne') or (Name = 'manyOptional') then
  begin
    Round(1.5, Arrow.Size / 2);
    if Arrow.Filled and (Name <> 'manyOptional') then
    begin
      Fill := Painter.FFill;
      Painter.FFill := '#ffffff';
      Painter.Both;
      Painter.FFill := Fill;
    end
    else
      Finish;
    Painter.Start;
    if Name = 'manyOptional' then
    begin
      At(0, 0, True);
      At(1, 0);
    end;
    if Name = 'ERzeroToOne' then
    begin
      At(0.5, 0.5, True);
      At(0.5, -0.5);
      if not Arrow.Filled then
      begin
        Painter.MoveTo(PX - NX - UX * Arrow.Wide / 2, PY - NY - UY * Arrow.Wide / 2);
        At(0, 0);
      end;
    end
    else
    begin
      At(0, -0.5, True);
      At(1, 0);
      At(0, 0.5);
      if not Arrow.Filled and (Name = 'ERzeroToMany') then
      begin
        At(1, 0, True);
        At(0, 0);
      end;
    end;
  end
  else
    Exit;
  Painter.Draw;
end;

{ Which side of a line a point is on, and past which end when it is on the line }
function SideOfLine(X1, Y1, X2, Y2, X, Y: Double): Integer;
var
  Value: Double;
begin
  X2 := X2 - X1;
  Y2 := Y2 - Y1;
  X := X - X1;
  Y := Y - Y1;
  Value := X * Y2 - Y * X2;
  if Value = 0 then
  begin
    Value := X * X2 + Y * Y2;
    if Value > 0 then
    begin
      X := X - X2;
      Y := Y - Y2;
      Value := X * X2 + Y * Y2;
      if Value < 0 then
        Value := 0;
    end;
  end;
  Result := Sign(Value);
end;

{ A line that is as wide as an arrow of paper, or two lines side by side }
procedure TShapePainter.PaintBand(const Points: TDiagramPoints; Open: Boolean);
type
  TBackStep = record
    Kind: TPathStepKind;
    X1, Y1, X, Y: Double;
  end;
var
  Backs: array of TBackStep;
  Edge, Wide, StartWide, EndWide, StartSize, EndSize, Distance, NX, NY, NX1, NY1, NX2, NY2,
    FirstX, FirstY, OX, OY, Bend, Along, OutX, OutY, InX, InY: Double;
  I, Side: Integer;
  AtStart, AtEnd: Boolean;
  Last: TDiagramPoint;

  procedure Later(Kind: TPathStepKind; X1, Y1, X, Y: Double);
  begin
    SetLength(Backs, Length(Backs) + 1);
    Backs[High(Backs)].Kind := Kind;
    Backs[High(Backs)].X1 := X1;
    Backs[High(Backs)].Y1 := Y1;
    Backs[High(Backs)].X := X;
    Backs[High(Backs)].Y := Y;
  end;

  procedure Head(const P: TDiagramPoint; NX, NY, Size, Wide: Double; First: Boolean);
  var
    Ratio, OX, OY, SX, SY: Double;
  begin
    Ratio := Edge / Wide;
    OX := Edge * NY / 2;
    OY := -Edge * NX / 2;
    SX := (FWidth / 2 + Size) * NX;
    SY := (FWidth / 2 + Size) * NY;
    if First then
      MoveTo(P.X - OX + SX, P.Y - OY + SY)
    else
      LineTo(P.X - OX + SX, P.Y - OY + SY);
    LineTo(P.X - OX / Ratio + SX, P.Y - OY / Ratio + SY);
    LineTo(P.X + FWidth / 2 * NX, P.Y + FWidth / 2 * NY);
    LineTo(P.X + OX / Ratio + SX, P.Y + OY / Ratio + SY);
    LineTo(P.X + OX + SX, P.Y + OY + SY);
  end;

begin
  if Open then
    Edge := FStyle.Number('width', 4)
  else
    Edge := FStyle.Number('width', 10);
  Edge := Max(0.01, Edge + Max(0, FWidth - 1));
  StartWide := Edge + FStyle.Number('startWidth', 20) + FWidth;
  EndWide := Edge + FStyle.Number('endWidth', 20) + FWidth;
  StartSize := FStyle.Number('startSize', 6) * 3 + FWidth;
  EndSize := FStyle.Number('endSize', 6) * 3 + FWidth;
  AtStart := FStyle.Has('startArrow') and not Open;
  AtEnd := FStyle.Has('endArrow') and not Open;
  Wide := 0;
  if not Open then
    Wide := FWidth / 2;
  NX := Points[1].X - Points[0].X;
  NY := Points[1].Y - Points[0].Y;
  Distance := Sqrt(NX * NX + NY * NY);
  if Distance = 0 then
    Exit;
  NX := NX / Distance;
  NY := NY / Distance;
  NX1 := NX;
  NY1 := NY;
  FirstX := NX;
  FirstY := NY;
  OX := Edge * NY;
  OY := -Edge * NX;
  Start;
  if AtStart then
    Head(Points[0], NX, NY, StartSize, StartWide, True)
  else
  begin
    OutX := Points[0].X + OX / 2 + Wide * NX;
    OutY := Points[0].Y + OY / 2 + Wide * NY;
    InX := Points[0].X - OX / 2 + Wide * NX;
    InY := Points[0].Y - OY / 2 + Wide * NY;
    if Open then
    begin
      MoveTo(OutX, OutY);
      Later(skLine, 0, 0, InX, InY);
    end
    else
    begin
      MoveTo(InX, InY);
      LineTo(OutX, OutY);
    end;
  end;
  for I := 0 to High(Points) - 2 do
  begin
    Side := SideOfLine(Points[I].X, Points[I].Y, Points[I + 1].X, Points[I + 1].Y,
      Points[I + 2].X, Points[I + 2].Y);
    NX2 := Points[I + 2].X - Points[I + 1].X;
    NY2 := Points[I + 2].Y - Points[I + 1].Y;
    Distance := Sqrt(NX2 * NX2 + NY2 * NY2);
    if Distance = 0 then
      Continue;
    NX1 := NX2 / Distance;
    NY1 := NY2 / Distance;
    Bend := Max(Sqrt(Max(0, (NX * NX1 + NY * NY1 + 1) / 2)), 0.04);
    NX2 := NX + NX1;
    NY2 := NY + NY1;
    Distance := Sqrt(NX2 * NX2 + NY2 * NY2);
    if Distance = 0 then
      Continue;
    NX2 := NX2 / Distance;
    NY2 := NY2 / Distance;
    if (Side <> 0) and FRounded then
      Along := Max(0.1, Max(Bend, Min(FWidth / 200 + 0.04, 0.35)))
    else
      Along := Max(Bend, 0.06);
    OutX := Points[I + 1].X + NY2 * Edge / 2 / Along;
    OutY := Points[I + 1].Y - NX2 * Edge / 2 / Along;
    InX := Points[I + 1].X - NY2 * Edge / 2 / Along;
    InY := Points[I + 1].Y + NX2 * Edge / 2 / Along;
    if (Side = 0) or not FRounded then
    begin
      LineTo(OutX, OutY);
      Later(skLine, 0, 0, InX, InY);
    end
    else if Side = -1 then
    begin
      LineTo(InX + NY * Edge, InY - NX * Edge);
      QuadTo(OutX, OutY, InX + NY1 * Edge, InY - NX1 * Edge);
      Later(skLine, 0, 0, InX, InY);
    end
    else
    begin
      LineTo(OutX, OutY);
      Later(skCurve, InX, InY, OutX - NY * Edge, OutY + NX * Edge);
      Later(skLine, 0, 0, OutX - NY1 * Edge, OutY + NX1 * Edge);
    end;
    NX := NX1;
    NY := NY1;
  end;
  OX := Edge * NY1;
  OY := -Edge * NX1;
  Last := Points[High(Points)];
  if AtEnd then
    Head(Last, -NX, -NY, EndSize, EndWide, False)
  else
  begin
    LineTo(Last.X - Wide * NX1 + OX / 2, Last.Y - Wide * NY1 + OY / 2);
    if Open then
      MoveTo(Last.X - Wide * NX1 - OX / 2, Last.Y - Wide * NY1 - OY / 2)
    else
      LineTo(Last.X - Wide * NX1 - OX / 2, Last.Y - Wide * NY1 - OY / 2);
  end;
  for I := High(Backs) downto 0 do
    if Backs[I].Kind = skLine then
      LineTo(Backs[I].X, Backs[I].Y)
    else
      QuadTo(Backs[I].X1, Backs[I].Y1, Backs[I].X, Backs[I].Y);
  if Open then
  begin
    Draw;
    Exit;
  end;
  Close;
  Both;
  { The arrows lie over the bends. }
  if Length(Points) < 3 then
    Exit;
  if AtStart then
  begin
    Start;
    Head(Points[0], FirstX, FirstY, StartSize, StartWide, True);
    Draw;
  end;
  if AtEnd then
  begin
    Start;
    Head(Last, -NX, -NY, EndSize, EndWide, True);
    Draw;
  end;
end;

{ Lines along a curve, for shapes that are made of straight parts }
function CurvePoints(const Points: TDiagramPoints): TDiagramPoints;
const
  Steps = 16;
var
  I, J: Integer;
  T, U: Double;
  From, Till: TDiagramPoint;
begin
  SetLength(Result, 1 + (Length(Points) - 2) * Steps);
  Result[0] := Points[0];
  From := Points[0];
  for I := 1 to High(Points) - 1 do
  begin
    Till := Points[I + 1];
    if I < High(Points) - 1 then
      Till := DiagramPoint((Points[I].X + Till.X) / 2, (Points[I].Y + Till.Y) / 2);
    for J := 1 to Steps do
    begin
      T := J / Steps;
      U := 1 - T;
      Result[(I - 1) * Steps + J] := DiagramPoint(U * U * From.X + 2 * U * T * Points[I].X +
        T * T * Till.X, U * U * From.Y + 2 * U * T * Points[I].Y + T * T * Till.Y);
    end;
    From := Till;
  end;
end;

procedure TShapePainter.PaintEdge;
var
  Points: TDiagramPoints;
  Flat: array of Double;
  Source, Target: TArrow;
  I: Integer;
  Name, Stroke, Fill: string;
  P: TDiagramPoint;
begin
  { Points that are next to each other are one. }
  Points := nil;
  for I := 0 to High(FPlace.Points) do
    if (I = 0) or (Abs(FPlace.Points[I].X - FPlace.Points[I - 1].X) >= 1) or
      (Abs(FPlace.Points[I].Y - FPlace.Points[I - 1].Y) >= 1) then
    begin
      SetLength(Points, Length(Points) + 1);
      Points[High(Points)] := FPlace.Points[I];
    end;
  if Length(Points) < 2 then
    Exit;
  Name := FStyle.Text('shape', 'connector');
  if (Name = 'link') or (Name = 'flexArrow') then
  begin
    if FStyle.Flag('curved') and (Length(Points) > 2) then
      Points := CurvePoints(Points);
    PaintBand(Points, Name = 'link');
    Exit;
  end;
  Source := ArrowOf(FStyle, Points, True, FWidth);
  Target := ArrowOf(FStyle, Points, False, FWidth);
  Start;
  if FStyle.Flag('curved') then
  begin
    MoveTo(Points[0].X, Points[0].Y);
    for I := 1 to High(Points) - 2 do
      QuadTo(Points[I].X, Points[I].Y, (Points[I].X + Points[I + 1].X) / 2,
        (Points[I].Y + Points[I + 1].Y) / 2);
    P := Points[High(Points) - 1];
    QuadTo(P.X, P.Y, Points[High(Points)].X, Points[High(Points)].Y);
  end
  else
  begin
    SetLength(Flat, Length(Points) * 2);
    for I := 0 to High(Points) do
    begin
      Flat[I * 2] := Points[I].X;
      Flat[I * 2 + 1] := Points[I].Y;
    end;
    Corners(Flat, FRounded, False);
  end;
  Draw;
  FShadow := False;
  FDashed := False;
  FGradient := '';
  Stroke := FStroke;
  Fill := FFill;
  FFillAlpha := FStrokeAlpha;
  FFill := Stroke;
  if FStyle.Has('startFillColor') then
    FFill := PlainColour(FStyle.Text('startFillColor'), '#000000');
  if FStyle.Has('startStrokeColor') then
    FStroke := PlainColour(FStyle.Text('startStrokeColor'), '#000000');
  PaintArrow(Self, Source);
  FStroke := Stroke;
  FFill := Stroke;
  if FStyle.Has('endFillColor') then
    FFill := PlainColour(FStyle.Text('endFillColor'), '#000000');
  if FStyle.Has('endStrokeColor') then
    FStroke := PlainColour(FStyle.Text('endStrokeColor'), '#000000');
  PaintArrow(Self, Target);
  FStroke := Stroke;
  FFill := Fill;
end;

procedure TShapePainter.Paint(Place: TCellPlace);
begin
  FPlace := Place;
  FStyle := Place.Style;
  SetUp;
  if Place.IsEdge then
    PaintEdge
  else
    PaintVertex;
end;

{ ---- Labels ---- }

function LabelSpace(Place: TCellPlace): TDiagramRect;
var
  Style: TCellStyle;
  Name, Direction: string;
  W, H, S, Left, Top, Right, Bottom, Swap: Double;
  Sideways, FlipH, FlipV: Boolean;
begin
  Result := Place.Box;
  Style := Place.Style;
  Name := Style.Text('shape', 'label');
  Direction := Style.Text('direction', 'east');
  Sideways := (Direction = 'north') or (Direction = 'south');
  W := Result.Width;
  H := Result.Height;
  if Name = 'umlControl' then
    Exit(DiagramRect(Result.X, Result.Y + H / 8, W, H * 7 / 8));
  if Name = 'umlLifeline' then
  begin
    if Style.Flag('lifelineMirror') then
      H := H / 2;
    Result.Height := Max(0, Min(H, Style.Number('size', 40)));
    Exit;
  end;
  if Name = 'doubleEllipse' then
  begin
    S := Style.Number('margin', Min(3 + Style.Number('strokeWidth', 1), Min(W / 5, H / 5)));
    Exit(DiagramRect(Result.X + S, Result.Y + S, W - 2 * S, H - 2 * S));
  end;
  if (Name = 'swimlane') or (Name = 'table') then
  begin
    S := Max(0, Style.Number('startSize', 40));
    if (S = 0) and not Style.Flag('fixedHeader', True) then
      Exit;
    { The title turns with the shape. }
    Name := Direction;
    if not Style.Flag('horizontal', True) then
      if Direction = 'east' then
        Name := 'title west'
      else if Direction = 'south' then
        Name := 'east'
      else if Direction = 'west' then
        Name := 'south'
      else
        Name := 'west';
    if Name = 'title west' then
      Result.Width := Min(W, S)
    else if Name = 'east' then
      Result.Height := Min(H, S)
    else if Name = 'west' then
    begin
      Result.Height := Min(H, S);
      Result.Y := Result.Y + H - Result.Height;
    end
    else if Name = 'south' then
    begin
      Result.Width := Min(W, S);
      Result.X := Result.X + W - Result.Width;
    end
    else
      Result.Width := Min(W, S);
    Exit;
  end;
  Left := 0;
  Top := 0;
  Right := 0;
  Bottom := 0;
  if Sideways then
  begin
    Swap := W;
    W := H;
    H := Swap;
  end;
  if (Name = 'process') or (Name = 'process2') then
  begin
    if Style.Flag('fixedSize') then
      S := Max(0, Min(W, Style.Number('size', 0.1)))
    else
      S := W * Max(0, Min(1, Style.Number('size', 0.1)));
    Left := RoundUp(S);
    Right := Left;
  end
  else if Name = 'callout' then
    Bottom := Style.Number('size', 30)
  else if Name = 'umlBoundary' then
    Left := W / 6
  else if Name = 'umlFrame' then
  begin
    Right := W - Style.Number('width', 60);
    Bottom := H - Style.Number('height', 30);
  end
  else if Style.Flag('boundedLbl') then
  begin
    if Name = 'cube' then
    begin
      Left := Style.Number('size', 20);
      Top := Left;
    end
    else if Name = 'note2' then
    begin
      Top := Min(H, Style.Number('size', 15));
      Bottom := Max(0, Style.Number('size', 15));
    end
    else if Name = 'document' then
      Bottom := Style.Number('size', 0.3) * H
    else if Name = 'tape' then
    begin
      Top := Style.Number('size', 0.4) * H;
      Bottom := Top;
    end
    else if Name = 'cylinder' then
      Top := Min(40, H * Style.Number('size', 0.15) * 2)
    else if Name = 'cylinder3' then
    begin
      S := Style.Number('size', 15);
      if not Style.Flag('lid', True) then
        S := S / 2;
      Top := Min(H, S * 2);
      Bottom := Max(0, S * 0.3);
    end
    else if Name = 'folder' then
      Top := Min(H, Style.Number('tabHeight', 15))
    else if Name = 'manualInput' then
      Top := Style.Number('size', 30)
    else if (Name = 'umlState') and Style.Has('umlStateConnection') then
      Left := 10;
  end;
  { The sides turn with the shape. }
  FlipH := Style.Flag('flipH');
  FlipV := Style.Flag('flipV');
  if Sideways then
  begin
    FlipH := FlipV;
    FlipV := Style.Flag('flipH');
  end;
  if FlipH then
  begin
    Swap := Left;
    Left := Right;
    Right := Swap;
  end;
  if FlipV then
  begin
    Swap := Top;
    Top := Bottom;
    Bottom := Swap;
  end;
  Left := RoundUp(Max(0, Min(W, Left)));
  Right := RoundUp(Max(0, Min(W, Right)));
  Top := RoundUp(Max(0, Min(H, Top)));
  Bottom := RoundUp(Max(0, Min(H, Bottom)));
  if Direction = 'south' then
    Result := DiagramRect(Result.X + Bottom, Result.Y + Left, Result.Width - Top - Bottom,
      Result.Height - Left - Right)
  else if Direction = 'west' then
    Result := DiagramRect(Result.X + Right, Result.Y + Bottom, Result.Width - Left - Right,
      Result.Height - Top - Bottom)
  else if Direction = 'north' then
    Result := DiagramRect(Result.X + Top, Result.Y + Right, Result.Width - Top - Bottom,
      Result.Height - Left - Right)
  else
    Result := DiagramRect(Result.X + Left, Result.Y + Top, Result.Width - Left - Right,
      Result.Height - Top - Bottom);
end;

end.
