{ The preset shapes of DrawingML as polygons and paths, in the size of their box. From
  preset-geometry.ts of packages/pptx-render. }
unit Office.Slide.Shapes;

{ The mode of Delphi has no case for strings. }
{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Math;

type
  TPathVerb = (pvMove, pvLine, pvCurve, pvClose);
  TPathVerbs = array of TPathVerb;
  TDoubles = array of Double;
  TDoublesList = array of TDoubles;

  { Lines and curves. A move and a line have one point, a curve has three. }
  TSlidePath = record
    Verbs: TPathVerbs;
    { x and y in turn }
    Points: TDoubles;
    procedure Clear;
    function IsEmpty: Boolean;
    procedure M(X, Y: Double);
    procedure L(X, Y: Double);
    procedure Q(X1, Y1, X, Y: Double);
    procedure C(X1, Y1, X2, Y2, X, Y: Double);
    procedure Z;
    { A part of an ellipse, clockwise for a positive sweep. The angles are in degrees. }
    procedure Arc(CX, CY, RX, RY, Start, Sweep: Double);
    { The same with a new part that begins at its start, or with a line to there }
    procedure MoveArc(CX, CY, RX, RY, Start, Sweep: Double);
    procedure LineArc(CX, CY, RX, RY, Start, Sweep: Double);
    procedure Ellipse(CX, CY, RX, RY: Double; Backwards: Boolean = False);
    procedure Rect(X, Y, Width, Height: Double);
    procedure RoundRect(X, Y, Width, Height, Radius: Double);
    { x and y in turn }
    procedure Polygon(const Values: TDoubles; Closed: Boolean = True);
    procedure Append(const Other: TSlidePath);
    { Every point is taken times the factor and moved. }
    procedure Transform(ScaleX, ScaleY, DX, DY: Double);
    { Straight lines instead of the curves. Every part is one array. }
    function Flatten: TDoublesList;
  private
    procedure Verb(Value: TPathVerb);
    procedure Point(X, Y: Double);
  end;

  TSlideAdjust = record
    Name: string;
    Value: Double;
  end;
  TSlideAdjusts = array of TSlideAdjust;

  { What is filled, what is outlined, and what is both }
  TPresetPaths = record
    Path, FillPath, StrokePath: TSlidePath;
  end;

function AdjustOf(const Adjusts: TSlideAdjusts; const Name: string; Default: Double): Double;
procedure SetAdjust(var Adjusts: TSlideAdjusts; const Name: string; Value: Double);

function IsConnectorPreset(const Preset: string): Boolean;
function IsPillPreset(const Preset: string): Boolean;
{ The corners of a connector, with its flips in them }
function ConnectorPoints(const Preset: string; W, H: Double; FlipH, FlipV: Boolean;
  const Adjusts: TSlideAdjusts): TDoubles;
{ The same as one curve, six numbers for every corner after the first. Empty for two corners. }
function ConnectorCurve(const Points: TDoubles): TDoubles;
{ Empty for a preset that is no polygon }
function PresetPolygon(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts): TDoubles;
{ False for a preset that is unknown }
function PresetPath(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts;
  out Paths: TPresetPaths): Boolean;

implementation

const
  D2R = Pi / 180;

function Doubles(const Values: array of Double): TDoubles;
var
  I: Integer;
begin
  SetLength(Result, Length(Values));
  for I := 0 to High(Values) do
    Result[I] := Values[I];
end;

function Clamp(Value, Low, High: Double): Double;
begin
  Result := Min(Max(Value, Low), High);
end;

{ TSlidePath }

procedure TSlidePath.Clear;
begin
  Verbs := nil;
  Points := nil;
end;

function TSlidePath.IsEmpty: Boolean;
begin
  Result := Verbs = nil;
end;

procedure TSlidePath.Verb(Value: TPathVerb);
begin
  SetLength(Verbs, Length(Verbs) + 1);
  Verbs[High(Verbs)] := Value;
end;

procedure TSlidePath.Point(X, Y: Double);
begin
  SetLength(Points, Length(Points) + 2);
  Points[High(Points) - 1] := X;
  Points[High(Points)] := Y;
end;

procedure TSlidePath.M(X, Y: Double);
begin
  Verb(pvMove);
  Point(X, Y);
end;

procedure TSlidePath.L(X, Y: Double);
begin
  Verb(pvLine);
  Point(X, Y);
end;

procedure TSlidePath.C(X1, Y1, X2, Y2, X, Y: Double);
begin
  Verb(pvCurve);
  Point(X1, Y1);
  Point(X2, Y2);
  Point(X, Y);
end;

procedure TSlidePath.Q(X1, Y1, X, Y: Double);
var
  X0, Y0: Double;
begin
  X0 := X1;
  Y0 := Y1;
  if Length(Points) >= 2 then
  begin
    X0 := Points[High(Points) - 1];
    Y0 := Points[High(Points)];
  end;
  C(X0 + (X1 - X0) * 2 / 3, Y0 + (Y1 - Y0) * 2 / 3, X + (X1 - X) * 2 / 3, Y + (Y1 - Y) * 2 / 3,
    X, Y);
end;

procedure TSlidePath.Z;
begin
  Verb(pvClose);
end;

procedure TSlidePath.Arc(CX, CY, RX, RY, Start, Sweep: Double);
var
  Segments, I: Integer;
  S, W, Step, K, A1, A2, X1, Y1, X2, Y2: Double;
begin
  if Sweep = 0 then Exit;
  S := Start * D2R;
  W := Sweep * D2R;
  Segments := Max(1, Ceil(Abs(W) / (Pi / 2)));
  Step := W / Segments;
  K := 4 / 3 * Tan(Step / 4);
  for I := 0 to Segments - 1 do
  begin
    A1 := S + I * Step;
    A2 := A1 + Step;
    X1 := CX + RX * Cos(A1);
    Y1 := CY + RY * Sin(A1);
    X2 := CX + RX * Cos(A2);
    Y2 := CY + RY * Sin(A2);
    C(X1 - K * RX * Sin(A1), Y1 + K * RY * Cos(A1), X2 + K * RX * Sin(A2),
      Y2 - K * RY * Cos(A2), X2, Y2);
  end;
end;

procedure TSlidePath.MoveArc(CX, CY, RX, RY, Start, Sweep: Double);
begin
  M(CX + RX * Cos(Start * D2R), CY + RY * Sin(Start * D2R));
  Arc(CX, CY, RX, RY, Start, Sweep);
end;

procedure TSlidePath.LineArc(CX, CY, RX, RY, Start, Sweep: Double);
begin
  L(CX + RX * Cos(Start * D2R), CY + RY * Sin(Start * D2R));
  Arc(CX, CY, RX, RY, Start, Sweep);
end;

procedure TSlidePath.Ellipse(CX, CY, RX, RY: Double; Backwards: Boolean);
begin
  if Backwards then
    MoveArc(CX, CY, RX, RY, 0, -360)
  else
    MoveArc(CX, CY, RX, RY, 0, 360);
  Z;
end;

procedure TSlidePath.Rect(X, Y, Width, Height: Double);
begin
  M(X, Y);
  L(X + Width, Y);
  L(X + Width, Y + Height);
  L(X, Y + Height);
  Z;
end;

procedure TSlidePath.RoundRect(X, Y, Width, Height, Radius: Double);
var
  R: Double;
begin
  R := Clamp(Radius, 0, Min(Width, Height) / 2);
  if R <= 0 then
  begin
    Rect(X, Y, Width, Height);
    Exit;
  end;
  M(X + R, Y);
  L(X + Width - R, Y);
  Arc(X + Width - R, Y + R, R, R, 270, 90);
  L(X + Width, Y + Height - R);
  Arc(X + Width - R, Y + Height - R, R, R, 0, 90);
  L(X + R, Y + Height);
  Arc(X + R, Y + Height - R, R, R, 90, 90);
  L(X, Y + R);
  Arc(X + R, Y + R, R, R, 180, 90);
  Z;
end;

procedure TSlidePath.Polygon(const Values: TDoubles; Closed: Boolean);
var
  I: Integer;
begin
  for I := 0 to Length(Values) div 2 - 1 do
    if I = 0 then
      M(Values[0], Values[1])
    else
      L(Values[I * 2], Values[I * 2 + 1]);
  if Closed and (Values <> nil) then
    Z;
end;

procedure TSlidePath.Append(const Other: TSlidePath);
begin
  Verbs := Concat(Verbs, Other.Verbs);
  Points := Concat(Points, Other.Points);
end;

procedure TSlidePath.Transform(ScaleX, ScaleY, DX, DY: Double);
var
  I: Integer;
begin
  Points := Copy(Points);
  for I := 0 to Length(Points) div 2 - 1 do
  begin
    Points[I * 2] := Points[I * 2] * ScaleX + DX;
    Points[I * 2 + 1] := Points[I * 2 + 1] * ScaleY + DY;
  end;
end;

function TSlidePath.Flatten: TDoublesList;
const
  Steps = 12;
var
  I, At, Step: Integer;
  X, Y, StartX, StartY, FromX, FromY: Double;

  procedure Add(AX, AY: Double);
  var
    Last: Integer;
  begin
    if Result = nil then
      SetLength(Result, 1);
    Last := High(Result);
    SetLength(Result[Last], Length(Result[Last]) + 2);
    Result[Last][High(Result[Last]) - 1] := AX;
    Result[Last][High(Result[Last])] := AY;
    X := AX;
    Y := AY;
  end;

begin
  Result := nil;
  At := 0;
  X := 0;
  Y := 0;
  StartX := 0;
  StartY := 0;
  for I := 0 to High(Verbs) do
    case Verbs[I] of
      pvMove:
        begin
          SetLength(Result, Length(Result) + 1);
          Add(Points[At], Points[At + 1]);
          StartX := X;
          StartY := Y;
          Inc(At, 2);
        end;
      pvLine:
        begin
          Add(Points[At], Points[At + 1]);
          Inc(At, 2);
        end;
      pvCurve:
        begin
          { The start of the curve stays the same while it is walked. }
          FromX := X;
          FromY := Y;
          for Step := 1 to Steps do
            Add(Power(1 - Step / Steps, 3) * FromX +
              3 * Sqr(1 - Step / Steps) * (Step / Steps) * Points[At] +
              3 * (1 - Step / Steps) * Sqr(Step / Steps) * Points[At + 2] +
              Power(Step / Steps, 3) * Points[At + 4],
              Power(1 - Step / Steps, 3) * FromY +
              3 * Sqr(1 - Step / Steps) * (Step / Steps) * Points[At + 1] +
              3 * (1 - Step / Steps) * Sqr(Step / Steps) * Points[At + 3] +
              Power(Step / Steps, 3) * Points[At + 5]);
          Inc(At, 6);
        end;
      pvClose:
        if (X <> StartX) or (Y <> StartY) then
          Add(StartX, StartY);
    end;
end;

{ Adjusts }

function AdjustOf(const Adjusts: TSlideAdjusts; const Name: string; Default: Double): Double;
var
  I: Integer;
begin
  for I := High(Adjusts) downto 0 do
    if Adjusts[I].Name = Name then
      Exit(Adjusts[I].Value);
  Result := Default;
end;

procedure SetAdjust(var Adjusts: TSlideAdjusts; const Name: string; Value: Double);
var
  I: Integer;
begin
  for I := 0 to High(Adjusts) do
    if Adjusts[I].Name = Name then
    begin
      Adjusts[I].Value := Value;
      Exit;
    end;
  SetLength(Adjusts, Length(Adjusts) + 1);
  Adjusts[High(Adjusts)].Name := Name;
  Adjusts[High(Adjusts)].Value := Value;
end;

function Fraction(const Adjusts: TSlideAdjusts; const Name: string; Default: Double): Double;
begin
  Result := Clamp(AdjustOf(Adjusts, Name, Default) / 100000, 0, 1);
end;

{ Callouts reach out of their box. }
function WideFraction(const Adjusts: TSlideAdjusts; const Name: string; Default: Double): Double;
begin
  Result := Clamp(AdjustOf(Adjusts, Name, Default) / 100000, -2, 2);
end;

{ Connectors }

function IsConnectorPreset(const Preset: string): Boolean;

  function Numbered(const Prefix: string): Boolean;
  begin
    Result := (Length(Preset) = Length(Prefix) + 1) and
      (Copy(Preset, 1, Length(Prefix)) = Prefix) and (Preset[Length(Preset)] in ['0'..'9']);
  end;

begin
  Result := (Preset = 'line') or (Preset = 'straightConnector') or
    Numbered('straightConnector') or Numbered('bentConnector') or Numbered('curvedConnector');
end;

function IsPillPreset(const Preset: string): Boolean;
begin
  Result := (Preset = 'flowChartTerminator') or (Preset = 'flowChartAlternateProcess');
end;

function BentPoints(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts): TDoubles;
var
  Number: Integer;
  X1, X2, Y1: Double;

  function Adj(const Name: string; Default: Double): Double;
  begin
    Result := Clamp(AdjustOf(Adjusts, Name, Default * 100000) / 100000, -2, 3);
  end;

begin
  Number := Ord(Preset[Length(Preset)]) - Ord('0');
  if Number = 0 then
    Number := 2;
  if Number <= 2 then
    Result := Doubles([0, 0, W, 0, W, H])
  else if Number = 3 then
  begin
    X1 := W * Adj('adj1', 0.5);
    Result := Doubles([0, 0, X1, 0, X1, H, W, H]);
  end
  else if Number = 4 then
  begin
    X1 := W * Adj('adj1', 0.5);
    Y1 := H * Adj('adj2', 0.5);
    Result := Doubles([0, 0, X1, 0, X1, Y1, W, Y1, W, H]);
  end
  else
  begin
    X1 := W * Adj('adj1', 0.333);
    Y1 := H * Adj('adj2', 0.5);
    X2 := W * Adj('adj3', 0.667);
    Result := Doubles([0, 0, X1, 0, X1, Y1, X2, Y1, X2, H, W, H]);
  end;
end;

function ConnectorPoints(const Preset: string; W, H: Double; FlipH, FlipV: Boolean;
  const Adjusts: TSlideAdjusts): TDoubles;
var
  I: Integer;
begin
  if (Copy(Preset, 1, 13) = 'bentConnector') or (Copy(Preset, 1, 15) = 'curvedConnector') then
    Result := BentPoints(Preset, W, H, Adjusts)
  else
    Result := Doubles([0, 0, W, H]);
  for I := 0 to High(Result) do
    if not Odd(I) and FlipH then
      Result[I] := W - Result[I]
    else if Odd(I) and FlipV then
      Result[I] := H - Result[I];
end;

function ConnectorCurve(const Points: TDoubles): TDoubles;
var
  Count, I: Integer;

  function P(Index, Axis: Integer): Double;
  begin
    Result := Points[Index * 2 + Axis];
  end;

  procedure Add(Axis: Integer; At: Integer);
  var
    Before, After: Double;
  begin
    Before := P(Max(I - 2, 0), Axis);
    After := P(Min(I + 1, Count - 1), Axis);
    Result[At] := P(I - 1, Axis) + (P(I, Axis) - Before) / 6;
    Result[At + 2] := P(I, Axis) - (After - P(I - 1, Axis)) / 6;
    Result[At + 4] := P(I, Axis);
  end;

begin
  Result := nil;
  Count := Length(Points) div 2;
  if Count < 3 then Exit;
  SetLength(Result, (Count - 1) * 6);
  for I := 1 to Count - 1 do
  begin
    Add(0, (I - 1) * 6);
    Add(1, (I - 1) * 6 + 1);
  end;
end;

{ Polygons }

const
  Bolt: array[0..19] of Integer = (8472, 0, 12860, 6672, 11050, 6672, 16577, 12007, 14767, 12007,
    21600, 21600, 10800, 14387, 12377, 14387, 5333, 6667, 7778, 6667);
  Seal1: array[0..47] of Integer = (
    10800, 5800, 14522, 0, 14155, 5325, 18380, 4457, 16702, 7315, 21097, 8137,
    17607, 10475, 21600, 13290, 16837, 12942, 18145, 18095, 14020, 14457, 13247, 19737,
    10532, 14935, 8485, 21600, 7715, 15627, 4762, 17617, 5667, 13937, 135, 14587,
    3722, 11775, 0, 8837, 4627, 7992, 2777, 4912, 7772, 6142, 8485, 1017);
  Seal2: array[0..55] of Integer = (
    11462, 4342, 14790, 0, 14525, 5777, 18007, 3172, 16380, 6532, 21600, 6645,
    16985, 9402, 18270, 11290, 16380, 12310, 18877, 15632, 14640, 14350, 14942, 17370,
    12180, 15935, 11612, 18842, 9872, 17370, 8700, 19712, 7527, 18125, 4917, 21600,
    4805, 18240, 1285, 17825, 3330, 15370, 0, 12877, 3935, 11592, 1172, 8270,
    5372, 7817, 4502, 3625, 8550, 6382, 9722, 1887);

{ From the grid of 21600 that the older shapes were drawn on }
function OnGrid(const Values: array of Integer; W, H: Double): TDoubles;
var
  I: Integer;
begin
  SetLength(Result, Length(Values));
  for I := 0 to High(Values) do
    if Odd(I) then
      Result[I] := Values[I] / 21600 * H
    else
      Result[I] := Values[I] / 21600 * W;
end;

function StarPoints(Count: Integer; W, H, Inner: Double): TDoubles;
var
  I: Integer;
  Angle, Part: Double;
begin
  SetLength(Result, Count * 4);
  for I := 0 to Count * 2 - 1 do
  begin
    Angle := -Pi / 2 + I * Pi / Count;
    Part := 1;
    if Odd(I) then
      Part := Min(Inner * 2, 1);
    Result[I * 2] := W / 2 + Cos(Angle) * W / 2 * Part;
    Result[I * 2 + 1] := H / 2 + Sin(Angle) * H / 2 * Part;
  end;
end;

function GearPoints(Teeth: Integer; W, H, Inner: Double): TDoubles;
const
  Offsets: array[0..3] of Double = (-0.38, -0.16, 0.16, 0.38);
var
  I, J: Integer;
  Pitch, Angle, Part: Double;
begin
  SetLength(Result, Teeth * 8);
  Pitch := 360 / Teeth;
  for I := 0 to Teeth - 1 do
    for J := 0 to 3 do
    begin
      Angle := (-90 + I * Pitch + Offsets[J] * Pitch) * D2R;
      Part := 1;
      if J in [0, 3] then
        Part := Inner;
      Result[(I * 4 + J) * 2] := W / 2 + Cos(Angle) * W / 2 * Part;
      Result[(I * 4 + J) * 2 + 1] := H / 2 + Sin(Angle) * H / 2 * Part;
    end;
end;

function WedgePolygon(W, H, TipX, TipY: Double): TDoubles;
var
  G, NX, NY, B: Double;
begin
  G := Min(W, H) * 0.1;
  NX := (TipX - W / 2) / W;
  NY := (TipY - H / 2) / H;
  if Abs(NY) >= Abs(NX) then
  begin
    B := Clamp(TipX, 2 * G, W - 2 * G);
    if NY >= 0 then
      Exit(Doubles([0, 0, W, 0, W, H, B + G, H, TipX, TipY, B - G, H, 0, H]));
    Exit(Doubles([0, 0, B - G, 0, TipX, TipY, B + G, 0, W, 0, W, H, 0, H]));
  end;
  B := Clamp(TipY, 2 * G, H - 2 * G);
  if NX >= 0 then
    Exit(Doubles([0, 0, W, 0, W, B - G, TipX, TipY, W, B + G, W, H, 0, H]));
  Result := Doubles([0, 0, W, 0, W, H, 0, H, 0, B + G, TipX, TipY, 0, B - G]);
end;

function NotEqualPoints(W, H: Double; const Adjusts: TSlideAdjusts): TDoubles;
var
  A1, A3, DY1, DY2, DX1, HC, VC, HD2, X1, X8, Y1, Y2, Y3, Y4, Lean, XAdj, Len, BHW: Double;
  X3, X4, X5, X6, X7, DX7, DY3, RX, LX, RY, LY: Double;
begin
  A1 := Min(Fraction(Adjusts, 'adj1', 23520), 0.5);
  A3 := Min(Fraction(Adjusts, 'adj3', 11760), 1 - 2 * A1);
  DY1 := H * A1;
  DY2 := H * A3 / 2;
  DX1 := W * 73490 / 200000;
  HC := W / 2;
  VC := H / 2;
  HD2 := H / 2;
  X1 := HC - DX1;
  X8 := HC + DX1;
  Y2 := VC - DY2;
  Y3 := VC + DY2;
  Y1 := Y2 - DY1;
  Y4 := Y3 + DY1;
  Lean := (Clamp(AdjustOf(Adjusts, 'adj2', 6600000), 4200000, 6600000) - 5400000) / 60000;
  XAdj := HD2 * Tan(Lean * D2R);
  Len := Hypot(XAdj, HD2);
  BHW := Len * DY1 / HD2;
  X7 := HC + XAdj - BHW / 2;
  X6 := X7 - XAdj * Y1 / HD2;
  X5 := X7 - XAdj * Y2 / HD2;
  X4 := X7 - XAdj * Y3 / HD2;
  X3 := X7 - XAdj * Y4 / HD2;
  DX7 := DY1 * HD2 / Len;
  DY3 := DY1 * XAdj / Len;
  if Lean > 0 then
  begin
    RX := X7 + DX7;
    LX := X7;
    RY := DY3;
    LY := 0;
  end
  else
  begin
    RX := X7 + BHW;
    LX := X7 + BHW - DX7;
    RY := 0;
    LY := -DY3;
  end;
  Result := Doubles([X1, Y1, X6, Y1, LX, LY, RX, RY, X6 + BHW, Y1, X8, Y1, X8, Y2, X5 + BHW, Y2,
    X4 + BHW, Y3, X8, Y3, X8, Y4, X3 + BHW, Y4, W - LX, H - LY, W - RX, H - RY, X3, Y4, X1, Y4,
    X1, Y3, X4, Y3, X5, Y2, X1, Y2]);
end;

{ A box with an arrow out of one of its sides }
function ArrowCallout(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts): TDoubles;
var
  SS, A1, A2, A3, A4, Head, Shaft, Along, Across, P1, P2, Box: Double;
  Upright: Boolean;
  I: Integer;
  Swap: Double;

  function Positive(const Name: string; Default: Double): Double;
  begin
    Result := Max(AdjustOf(Adjusts, Name, Default) / 100000, 0);
  end;

begin
  SS := Min(W, H);
  Upright := (Preset = 'upArrowCallout') or (Preset = 'downArrowCallout');
  if Upright then
  begin
    Along := H;
    Across := W;
  end
  else
  begin
    Along := W;
    Across := H;
  end;
  A2 := Min(Positive('adj2', 25000), 0.5 * Across / SS);
  A1 := Min(Positive('adj1', 25000), A2 * 2);
  A3 := Min(Positive('adj3', 25000), Along / SS);
  A4 := Min(Positive('adj4', 64977), 1 - A3 * SS / Along);
  Head := SS * A2;
  Shaft := SS * A1 / 2;
  { Across the arrow and along it, as if it pointed to 0 }
  P1 := SS * A3;
  P2 := Along - Along * A4;
  Box := Along;
  Result := Doubles([0, P2, Across / 2 - Shaft, P2, Across / 2 - Shaft, P1, Across / 2 - Head, P1,
    Across / 2, 0, Across / 2 + Head, P1, Across / 2 + Shaft, P1, Across / 2 + Shaft, P2,
    Across, P2, Across, Box, 0, Box]);
  for I := 0 to Length(Result) div 2 - 1 do
  begin
    if (Preset = 'downArrowCallout') or (Preset = 'rightArrowCallout') then
      Result[I * 2 + 1] := Along - Result[I * 2 + 1];
    if not Upright then
    begin
      Swap := Result[I * 2];
      Result[I * 2] := Result[I * 2 + 1];
      Result[I * 2 + 1] := Swap;
    end;
  end;
end;

function PresetPolygon(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts): TDoubles;
var
  SS, A, B, C, D, E, X1, X2, X3, X4, Y1, Y2, Y3, Y4, CX, CY: Double;

  function F(const Name: string; Default: Double): Double;
  begin
    Result := Fraction(Adjusts, Name, Default);
  end;

  function Star(Count: Integer; Default: Double): TDoubles;
  begin
    Result := StarPoints(Count, W, H, F('adj', Default));
  end;

begin
  Result := nil;
  if (Preset = '') or (W <= 0) or (H <= 0) then Exit;
  SS := Min(W, H);
  CX := W / 2;
  CY := H / 2;
  case Preset of
    'triangle': Result := Doubles([W * F('adj', 50000), 0, W, H, 0, H]);
    'rtTriangle': Result := Doubles([0, 0, W, H, 0, H]);
    'diamond', 'flowChartDecision': Result := Doubles([CX, 0, W, CY, CX, H, 0, CY]);
    'parallelogram':
      begin
        A := SS * F('adj', 25000);
        Result := Doubles([A, 0, W, 0, W - A, H, 0, H]);
      end;
    'trapezoid':
      begin
        A := SS * F('adj', 25000);
        Result := Doubles([A, 0, W - A, 0, W, H, 0, H]);
      end;
    'pentagon': Result := Doubles([CX, 0, W, H * 0.382, W * 0.809, H, W * 0.191, H, 0, H * 0.382]);
    'hexagon':
      begin
        A := SS * F('adj', 25000);
        Result := Doubles([A, 0, W - A, 0, W, CY, W - A, H, A, H, 0, CY]);
      end;
    'octagon':
      begin
        A := SS * F('adj', 29289);
        Result := Doubles([A, 0, W - A, 0, W, A, W, H - A, W - A, H, A, H, 0, H - A, 0, A]);
      end;
    'mathPlus':
      begin
        A := SS * F('adj1', 23520);
        X1 := CX - W * 73490 / 200000;
        X4 := CX + W * 73490 / 200000;
        X2 := CX - A;
        X3 := CX + A;
        Y1 := CY - H * 73490 / 200000;
        Y4 := CY + H * 73490 / 200000;
        Y2 := CY - A;
        Y3 := CY + A;
        Result := Doubles([X1, Y2, X2, Y2, X2, Y1, X3, Y1, X3, Y2, X4, Y2, X4, Y3, X3, Y3, X3, Y4,
          X2, Y4, X2, Y3, X1, Y3]);
      end;
    'mathNotEqual': Result := NotEqualPoints(W, H, Adjusts);
    'plus':
      begin
        A := SS * F('adj', 25000);
        X2 := W - A;
        Y2 := H - A;
        Result := Doubles([A, 0, X2, 0, X2, A, W, A, W, Y2, X2, Y2, X2, H, A, H, A, Y2, 0, Y2,
          0, A, A, A]);
      end;
    'rightArrow', 'notchedRightArrow', 'leftArrow':
      begin
        A := H * F('adj1', 50000);
        B := Min(W, SS * F('adj2', 50000));
        Y1 := (H - A) / 2;
        Y2 := (H + A) / 2;
        X1 := W - B;
        if Preset = 'leftArrow' then
          Result := Doubles([W, Y1, B, Y1, B, 0, 0, CY, B, H, B, Y2, W, Y2])
        else if Preset = 'rightArrow' then
          Result := Doubles([0, Y1, X1, Y1, X1, 0, W, CY, X1, H, X1, Y2, 0, Y2])
        else
          Result := Doubles([0, Y1, X1, Y1, X1, 0, W, CY, X1, H, X1, Y2, 0, Y2, B * A / H, CY]);
      end;
    'upArrow', 'downArrow':
      begin
        A := W * F('adj1', 50000);
        B := Min(H, SS * F('adj2', 50000));
        X1 := (W - A) / 2;
        X2 := (W + A) / 2;
        Y1 := H - B;
        if Preset = 'upArrow' then
          Result := Doubles([X1, H, X1, B, 0, B, CX, 0, W, B, X2, B, X2, H])
        else
          Result := Doubles([X1, 0, X1, Y1, 0, Y1, CX, H, W, Y1, X2, Y1, X2, 0]);
      end;
    'upArrowCallout', 'downArrowCallout', 'leftArrowCallout', 'rightArrowCallout':
      Result := ArrowCallout(Preset, W, H, Adjusts);
    'leftRightArrow':
      begin
        A := H * F('adj1', 50000);
        B := Min(CX, SS * F('adj2', 50000));
        Y1 := (H - A) / 2;
        Y2 := (H + A) / 2;
        Result := Doubles([0, CY, B, 0, B, Y1, W - B, Y1, W - B, 0, W, CY, W - B, H, W - B, Y2,
          B, Y2, B, H]);
      end;
    'upDownArrow':
      begin
        A := W * F('adj1', 50000);
        B := Min(CY, SS * F('adj2', 50000));
        X1 := (W - A) / 2;
        X2 := (W + A) / 2;
        Result := Doubles([CX, 0, W, B, X2, B, X2, H - B, W, H - B, CX, H, 0, H - B, X1, H - B,
          X1, B, 0, B]);
      end;
    'chevron':
      begin
        A := SS * F('adj', 50000);
        Result := Doubles([0, 0, W - A, 0, W, CY, W - A, H, 0, H, A, CY]);
      end;
    'homePlate':
      begin
        A := SS * F('adj', 50000);
        Result := Doubles([0, 0, W - A, 0, W, CY, W - A, H, 0, H]);
      end;
    'snip1Rect':
      begin
        A := SS * F('adj', 16667);
        Result := Doubles([0, 0, W - A, 0, W, A, W, H, 0, H]);
      end;
    'snip2SameRect':
      begin
        A := SS * F('adj1', 16667);
        B := SS * F('adj2', 0);
        Result := Doubles([A, 0, W - A, 0, W, A, W, H - B, W - B, H, B, H, 0, H - B, 0, A]);
      end;
    'snip2DiagRect':
      begin
        A := SS * F('adj1', 0);
        B := SS * F('adj2', 16667);
        Result := Doubles([A, 0, W - B, 0, W, B, W, H - A, W - A, H, B, H, 0, H - B, 0, A]);
      end;
    'halfFrame':
      begin
        Y1 := SS * F('adj1', 33333);
        X1 := SS * F('adj2', 33333);
        Result := Doubles([0, 0, W, 0, Max(W - Y1 * W / H, X1), Y1, X1, Y1, X1,
          Max(H - X1 * H / W, Y1), 0, H]);
      end;
    'corner':
      begin
        Y1 := SS * F('adj1', 50000);
        X1 := SS * F('adj2', 50000);
        Result := Doubles([0, 0, X1, 0, X1, H - Y1, W, H - Y1, W, H, 0, H]);
      end;
    'diagStripe': Result := Doubles([0, H * F('adj', 50000), W * F('adj', 50000), 0, W, 0, 0, H]);
    'lightningBolt': Result := OnGrid(Bolt, W, H);
    'flowChartPreparation': Result := Doubles([W * 0.2, 0, W * 0.8, 0, W, CY, W * 0.8, H, W * 0.2,
      H, 0, CY]);
    'flowChartManualInput': Result := Doubles([0, H / 5, W, 0, W, H, 0, H]);
    'flowChartManualOperation': Result := Doubles([0, 0, W, 0, W * 0.8, H, W * 0.2, H]);
    'flowChartOffpageConnector': Result := Doubles([0, 0, W, 0, W, H * 0.8, CX, H, 0, H * 0.8]);
    'flowChartExtract': Result := Doubles([CX, 0, W, H, 0, H]);
    'flowChartMerge': Result := Doubles([0, 0, W, 0, CX, H]);
    'flowChartCollate': Result := Doubles([0, 0, W, 0, CX, CY, W, H, 0, H, CX, CY]);
    'gear6': Result := GearPoints(6, W, H, 1 - Min(F('adj1', 15000) * 2, 0.6));
    'gear9': Result := GearPoints(9, W, H, 1 - Min(F('adj1', 10000) * 2, 0.6));
    'quadArrow':
      begin
        A := SS * F('adj1', 22500) / 2;
        B := SS * F('adj2', 22500);
        C := SS * F('adj3', 22500);
        Result := Doubles([CX, 0, CX + B, C, CX + A, C, CX + A, CY - A, W - C, CY - A, W - C,
          CY - B, W, CY, W - C, CY + B, W - C, CY + A, CX + A, CY + A, CX + A, H - C, CX + B,
          H - C, CX, H, CX - B, H - C, CX - A, H - C, CX - A, CY + A, C, CY + A, C, CY + B, 0, CY,
          C, CY - B, C, CY - A, CX - A, CY - A, CX - A, C, CX - B, C]);
      end;
    'bentArrow':
      begin
        A := SS * F('adj1', 25000);
        B := SS * F('adj2', 25000);
        C := SS * F('adj3', 25000);
        D := Max(B, A / 2);
        E := W - C;
        Result := Doubles([0, H, 0, D - A / 2, E, D - A / 2, E, D - B, W, D, E, D + B, E,
          D + A / 2, A, D + A / 2, A, H]);
      end;
    'wedgeRectCallout': Result := WedgePolygon(W, H, CX + W * WideFraction(Adjusts, 'adj1',
      -20833), CY + H * WideFraction(Adjusts, 'adj2', 62500));
    'irregularSeal1': Result := OnGrid(Seal1, W, H);
    'irregularSeal2': Result := OnGrid(Seal2, W, H);
    'star4': Result := Star(4, 12500);
    'star5': Result := Star(5, 19098);
    'star6': Result := Star(6, 28868);
    'star7': Result := Star(7, 34601);
    'star8': Result := Star(8, 37500);
    'star10': Result := Star(10, 42533);
    'star12': Result := Star(12, 37500);
    'star16': Result := Star(16, 37500);
    'star24': Result := Star(24, 37500);
    'star32': Result := Star(32, 37500);
  end;
end;

{ Paths }

type
  TCornerKind = (ckNone, ckRound, ckSnip);

{ The corners go clockwise from the top left. }
procedure CornerRect(var P: TSlidePath; W, H, TL, TR, BR, BL: Double; KTL, KTR, KBR,
  KBL: TCornerKind);
begin
  P.M(TL, 0);
  P.L(W - TR, 0);
  if KTR = ckRound then
    P.Arc(W - TR, TR, TR, TR, 270, 90)
  else if KTR = ckSnip then
    P.L(W, TR);
  P.L(W, H - BR);
  if KBR = ckRound then
    P.Arc(W - BR, H - BR, BR, BR, 0, 90)
  else if KBR = ckSnip then
    P.L(W - BR, H);
  P.L(BL, H);
  if KBL = ckRound then
    P.Arc(BL, H - BL, BL, BL, 90, 90)
  else if KBL = ckSnip then
    P.L(0, H - BL);
  P.L(0, TL);
  if KTL = ckRound then
    P.Arc(TL, TL, TL, TL, 180, 90)
  else if KTL = ckSnip then
    P.L(TL, 0);
  P.Z;
end;

procedure CloudBlob(var P: TSlidePath; W, H: Double);
const
  U: array[0..61] of Double = (0.2, 0.85, 0.06, 0.86, 0, 0.72, 0.02, 0.59, 0.03, 0.47, 0.11, 0.39,
    0.2, 0.42, 0.19, 0.26, 0.29, 0.14, 0.4, 0.2, 0.45, 0.07, 0.6, 0.04, 0.67, 0.14, 0.76, 0.04,
    0.91, 0.1, 0.92, 0.26, 0.99, 0.31, 1, 0.46, 0.97, 0.56, 1, 0.69, 0.94, 0.81, 0.85, 0.82,
    0.83, 0.94, 0.72, 0.98, 0.65, 0.91, 0.58, 1, 0.45, 1, 0.39, 0.91, 0.33, 0.98, 0.23, 0.95,
    0.2, 0.85);
var
  I: Integer;
begin
  P.M(U[0] * W, U[1] * H);
  I := 1;
  while I + 2 <= 30 do
  begin
    P.C(U[I * 2] * W, U[I * 2 + 1] * H, U[I * 2 + 2] * W, U[I * 2 + 3] * H, U[I * 2 + 4] * W,
      U[I * 2 + 5] * H);
    Inc(I, 3);
  end;
  P.Z;
end;

procedure WedgeTail(var P: TSlidePath; W, H, TipX, TipY: Double);
var
  G, NX, NY, B, Edge: Double;
begin
  G := Min(W, H) * 0.1;
  NX := (TipX - W / 2) / W;
  NY := (TipY - H / 2) / H;
  Edge := 0;
  if Abs(NY) >= Abs(NX) then
  begin
    B := Clamp(TipX, 2 * G, W - 2 * G);
    if NY >= 0 then
      Edge := H;
    P.Polygon(Doubles([B - G, Edge, TipX, TipY, B + G, Edge]));
  end
  else
  begin
    B := Clamp(TipY, 2 * G, H - 2 * G);
    if NX >= 0 then
      Edge := W;
    P.Polygon(Doubles([Edge, B - G, TipX, TipY, Edge, B + G]));
  end;
end;

procedure CircularArrow(var P: TSlidePath; Left: Boolean; W, H: Double;
  const Adjusts: TSlideAdjusts);
var
  SS, CX, CY, T, HeadSpan, Start, Finish, HeadR, RXO, RYO, RXI, RYI, RXM, RYM: Double;
  Total, Sweep, BodyEnd: Double;

  function Turn(A1, A2: Double): Double;
  begin
    Result := A2 - A1 - Floor((A2 - A1) / 360) * 360;
  end;

  procedure LineTo(Angle, RX, RY: Double);
  begin
    P.L(CX + RX * Cos(Angle * D2R), CY + RY * Sin(Angle * D2R));
  end;

begin
  SS := Min(W, H);
  CX := W / 2;
  CY := H / 2;
  T := SS * Fraction(Adjusts, 'adj1', 12500);
  HeadSpan := Min(AdjustOf(Adjusts, 'adj2', 1142319) / 60000, 90);
  if Left then
    Finish := AdjustOf(Adjusts, 'adj3', 1142319) / 60000
  else
    Finish := AdjustOf(Adjusts, 'adj3', 20457681) / 60000;
  Start := AdjustOf(Adjusts, 'adj4', 10800000) / 60000;
  HeadR := Max(SS * Fraction(Adjusts, 'adj5', 12500), T * 0.75);
  RXO := Max(CX - HeadR, 0);
  RYO := Max(CY - HeadR, 0);
  RXI := Max(RXO - T, 0);
  RYI := Max(RYO - T, 0);
  RXM := (RXO + RXI) / 2;
  RYM := (RYO + RYI) / 2;
  if Left then
  begin
    Total := Turn(Finish, Start);
    if Total = 0 then
      Total := 250;
    Total := -Total;
    HeadSpan := -HeadSpan;
  end
  else
  begin
    Total := Turn(Start, Finish);
    if Total = 0 then
      Total := 250;
  end;
  Sweep := Total - HeadSpan;
  BodyEnd := Start + Sweep;
  P.MoveArc(CX, CY, RXO, RYO, Start, Sweep);
  LineTo(BodyEnd, RXM + HeadR, RYM + HeadR);
  LineTo(BodyEnd + HeadSpan, RXM, RYM);
  LineTo(BodyEnd, Max(RXM - HeadR, 0), Max(RYM - HeadR, 0));
  P.LineArc(CX, CY, RXI, RYI, BodyEnd, -Sweep);
  P.Z;
end;

{ An arrow that bows over from the left to the right }
function BowArrow(var P: TSlidePath; Up: Boolean; W, H: Double;
  const Adjusts: TSlideAdjusts): Boolean;
var
  SS, A1, A2, A3, TH, AW, WR, IDY, AH, DX, X3, X5, X6, X7, DH, Y1, Polar, Angle, Sign: Double;

  function Y(Value: Double): Double;
  begin
    Result := Value;
    if Up then
      Result := H - Value;
  end;

begin
  Result := False;
  SS := Min(W, H);
  Sign := 1;
  if Up then
    Sign := -1;
  A1 := Clamp(AdjustOf(Adjusts, 'adj1', 25000), 0, 100000);
  A2 := Clamp(AdjustOf(Adjusts, 'adj2', 50000), 0, 50000 * W / SS);
  TH := SS * A1 / 100000;
  AW := SS * A2 / 100000;
  WR := W / 2 - (TH + AW) / 4;
  if WR <= 0 then Exit;
  IDY := Sqrt(Max(4 * WR * WR - TH * TH, 0)) * H / (2 * WR);
  A3 := Clamp(AdjustOf(Adjusts, 'adj3', 25000), 0, 100000 * IDY / SS);
  AH := SS * A3 / 100000;
  DX := Sqrt(Max(H * H - AH * AH, 0)) * WR / H;
  X3 := WR + TH;
  X5 := WR + DX;
  X7 := X3 + DX;
  DH := (AW - TH) / 2;
  X6 := W - AW / 2;
  Y1 := H - AH;
  Polar := ArcTan2(DX, AH);
  Angle := ArcTan2(WR * Sin(Polar), H * Cos(Polar)) / D2R;
  P.M(X6, Y(H));
  P.L(X5 - DH, Y(Y1));
  P.L(X5, Y(Y1));
  P.Arc(WR, Y(H), WR, H, Sign * (270 + Angle), -Sign * (90 + Angle));
  P.L(TH, Y(H));
  P.Arc(X3, Y(H), WR, H, Sign * 180, Sign * (90 + Angle));
  P.L(X7 + DH, Y(Y1));
  P.Z;
  Result := True;
end;

function PresetPath(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts;
  out Paths: TPresetPaths): Boolean;
var
  SS, CX, CY, A, B, C, D, E, G, X1, X2, X3, Y1, Y2, Y3, Y4, T0, T3: Double;
  I: Integer;
  P: TSlidePath absolute Paths;

  function F(const Name: string; Default: Double): Double;
  begin
    Result := Fraction(Adjusts, Name, Default);
  end;

  function Angle(const Name: string; Default: Double): Double;
  begin
    Result := AdjustOf(Adjusts, Name, Default) / 60000;
  end;

  { Clockwise from one angle to the other. Default stands for no way at all. }
  function Turn(A1, A2, Default: Double): Double;
  begin
    Result := A2 - A1 - Floor((A2 - A1) / 360) * 360;
    if Result = 0 then
      Result := Default;
  end;

  function OnEllipse(Degrees, RX, RY: Double): Double;
  begin
    Result := ArcTan2(RX * Sin(Degrees * D2R), RY * Cos(Degrees * D2R)) / D2R;
  end;

begin
  Paths := Default(TPresetPaths);
  Result := False;
  if (Preset = '') or (W <= 0) or (H <= 0) then Exit;
  Result := True;
  SS := Min(W, H);
  CX := W / 2;
  CY := H / 2;
  case Preset of
    'arc':
      begin
        A := Angle('adj1', 16200000);
        B := Turn(A, Angle('adj2', 0), 90);
        Paths.FillPath.M(CX, CY);
        Paths.FillPath.LineArc(CX, CY, CX, CY, A, B);
        Paths.FillPath.Z;
        Paths.StrokePath.MoveArc(CX, CY, CX, CY, A, B);
      end;
    'chord':
      begin
        A := Angle('adj1', 2700000);
        P.MoveArc(CX, CY, CX, CY, A, Turn(A, Angle('adj2', 16200000), 180));
        P.Z;
      end;
    'pie':
      begin
        A := Angle('adj1', 0);
        P.M(CX, CY);
        P.LineArc(CX, CY, CX, CY, A, Turn(A, Angle('adj2', 16200000), 270));
        P.Z;
      end;
    'blockArc':
      begin
        A := Angle('adj1', 10800000);
        B := Turn(A, Angle('adj2', 0), 180);
        C := SS * F('adj3', 25000);
        P.MoveArc(CX, CY, CX, CY, A, B);
        P.LineArc(CX, CY, Max(CX - C, 0), Max(CY - C, 0), A + B, -B);
        P.Z;
      end;
    'circularArrow', 'leftCircularArrow':
      CircularArrow(P, Preset = 'leftCircularArrow', W, H, Adjusts);
    'donut':
      begin
        A := SS * F('adj', 25000);
        P.Ellipse(CX, CY, CX, CY);
        P.Ellipse(CX, CY, Max(CX - A, 0), Max(CY - A, 0), True);
      end;
    'frame':
      begin
        A := SS * F('adj1', 12500);
        P.Rect(0, 0, W, H);
        P.Polygon(Doubles([A, A, A, H - A, W - A, H - A, W - A, A]));
      end;
    'round1Rect':
      CornerRect(P, W, H, 0, SS * F('adj', 16667), 0, 0, ckNone, ckRound, ckNone, ckNone);
    'round2SameRect':
      begin
        A := SS * F('adj1', 16667);
        B := SS * F('adj2', 0);
        CornerRect(P, W, H, A, A, B, B, ckRound, ckRound, ckRound, ckRound);
      end;
    'round2DiagRect':
      begin
        A := SS * F('adj1', 16667);
        B := SS * F('adj2', 0);
        CornerRect(P, W, H, A, B, A, B, ckRound, ckRound, ckRound, ckRound);
      end;
    'snipRoundRect':
      CornerRect(P, W, H, SS * F('adj1', 16667), SS * F('adj2', 16667), 0, 0, ckRound, ckSnip,
        ckNone, ckNone);
    'mathEqual':
      begin
        A := Min(F('adj1', 23520), 0.36745);
        B := Min(F('adj2', 11760), 1 - 2 * A);
        X1 := CX - W * 73490 / 200000;
        X2 := CX + W * 73490 / 200000;
        Y2 := CY - H * B / 2;
        Y3 := CY + H * B / 2;
        Y1 := Y2 - H * A;
        Y4 := Y3 + H * A;
        P.Polygon(Doubles([X1, Y1, X2, Y1, X2, Y2, X1, Y2]));
        P.Polygon(Doubles([X1, Y3, X2, Y3, X2, Y4, X1, Y4]));
      end;
    'funnel':
      begin
        D := SS / 20;
        A := H / 4;
        B := CX / 4;
        C := A / 4;
        E := ArcTan2(A * Sin(8 * D2R), CX * Cos(8 * D2R)) / D2R;
        T0 := OnEllipse(180 - E, CX, A);
        T3 := OnEllipse(E, CX, A);
        P.MoveArc(CX, A, CX, A, T0, T3 + 360 - T0);
        P.LineArc(CX, H - C, B, C, T3, T0 - T3);
        P.Z;
        P.MoveArc(CX, A, Max(CX - D, 0), Max(A - D, 0), 180, -360);
        P.Z;
      end;
    'heart':
      begin
        P.M(0.5 * W, 0.3 * H);
        P.C(0.5 * W, 0.12 * H, 0.36 * W, 0.01 * H, 0.22 * W, 0.01 * H);
        P.C(0.06 * W, 0.01 * H, 0, 0.15 * H, 0, 0.28 * H);
        P.C(0, 0.5 * H, 0.2 * W, 0.65 * H, 0.5 * W, H);
        P.C(0.8 * W, 0.65 * H, W, 0.5 * H, W, 0.28 * H);
        P.C(W, 0.15 * H, 0.94 * W, 0.01 * H, 0.78 * W, 0.01 * H);
        P.C(0.64 * W, 0.01 * H, 0.5 * W, 0.12 * H, 0.5 * W, 0.3 * H);
        P.Z;
      end;
    'moon':
      begin
        P.MoveArc(W, CY, W, CY, 270, -180);
        P.Arc(W, CY, W * (1 - F('adj', 50000)), CY, 90, 180);
        P.Z;
      end;
    'sun':
      begin
        A := W * F('adj', 25000);
        B := H * F('adj', 25000);
        for I := 0 to 7 do
        begin
          G := I * 45 * D2R;
          P.Polygon(Doubles([
            CX + A * 1.35 * Cos(G - 12 * D2R), CY + B * 1.35 * Sin(G - 12 * D2R),
            CX + CX * Cos(G), CY + CY * Sin(G),
            CX + A * 1.35 * Cos(G + 12 * D2R), CY + B * 1.35 * Sin(G + 12 * D2R)]));
        end;
        P.Ellipse(CX, CY, A, B);
      end;
    'cloud': CloudBlob(P, W, H);
    'cloudCallout':
      begin
        A := W * WideFraction(Adjusts, 'adj1', -20833);
        B := H * WideFraction(Adjusts, 'adj2', 62500);
        CloudBlob(P, W, H);
        P.Ellipse(CX + A * 0.72, CY + B * 0.72, SS * 0.075, SS * 0.075);
        P.Ellipse(CX + A * 0.92, CY + B * 0.92, SS * 0.045, SS * 0.045);
      end;
    'teardrop':
      begin
        A := Clamp(AdjustOf(Adjusts, 'adj', 100000) / 100000, 0, 2);
        X1 := CX + CX * A;
        Y1 := CY - CY * A;
        P.MoveArc(CX, CY, CX, CY, 0, 270);
        P.Q(CX + (X1 - CX) / 2, Y1, X1, Y1);
        P.Q(W, (Y1 + CY) / 2, W, CY);
        P.Z;
      end;
    'plaque':
      begin
        A := SS * F('adj', 16667);
        P.M(A, 0);
        P.L(W - A, 0);
        P.Arc(W, 0, A, A, 180, -90);
        P.L(W, H - A);
        P.Arc(W, H, A, A, 270, -90);
        P.L(A, H);
        P.Arc(0, H, A, A, 0, -90);
        P.L(0, A);
        P.Arc(0, 0, A, A, 90, -90);
        P.Z;
      end;
    'cube':
      begin
        A := SS * F('adj', 25000);
        P.Polygon(Doubles([0, A, A, 0, W, 0, W, H - A, W - A, H, 0, H]));
        Paths.StrokePath.Polygon(Doubles([0, A, W - A, A, W, 0]), False);
        Paths.StrokePath.Polygon(Doubles([W - A, A, W - A, H]), False);
      end;
    'can', 'flowChartMagneticDisk':
      begin
        A := H / 6;
        if Preset = 'can' then
          A := H * F('adj', 25000) / 2;
        P.M(0, A);
        P.L(0, H - A);
        P.Arc(CX, H - A, CX, A, 180, -180);
        P.L(W, A);
        P.Arc(CX, A, CX, A, 0, -180);
        P.Z;
        Paths.StrokePath.MoveArc(CX, A, CX, A, 180, -180);
      end;
    'flowChartMagneticDrum':
      begin
        A := W / 6;
        P.MoveArc(W - A, CY, A, CY, 270, 180);
        P.L(A, H);
        P.Arc(A, CY, A, CY, 90, 180);
        P.Z;
        Paths.StrokePath.MoveArc(W - A, CY, A, CY, 270, -180);
      end;
    'bevel':
      begin
        A := SS * F('adj', 12500);
        P.Rect(0, 0, W, H);
        with Paths.StrokePath do
        begin
          Polygon(Doubles([A, A, W - A, A, W - A, H - A, A, H - A]));
          Polygon(Doubles([0, 0, A, A]), False);
          Polygon(Doubles([W, 0, W - A, A]), False);
          Polygon(Doubles([W, H, W - A, H - A]), False);
          Polygon(Doubles([0, H, A, H - A]), False);
        end;
      end;
    'foldedCorner':
      begin
        A := SS * F('adj', 16667);
        P.Polygon(Doubles([0, 0, W, 0, W, H - A, W - A, H, 0, H]));
        Paths.StrokePath.Polygon(Doubles([W - A, H, W - 0.8 * A, H - 0.8 * A, W, H - A]), False);
      end;
    'smileyFace':
      begin
        P.Ellipse(CX, CY, CX, CY);
        A := WideFraction(Adjusts, 'adj', 4653);
        with Paths.StrokePath do
        begin
          Ellipse(0.35 * W, 0.37 * H, 0.05 * W, 0.05 * H);
          Ellipse(0.65 * W, 0.37 * H, 0.05 * W, 0.05 * H);
          M(0.3 * W, 0.67 * H);
          Q(CX, H * Clamp(0.67 + 4 * A, 0.4, 0.95), 0.7 * W, 0.67 * H);
        end;
      end;
    'noSmoking':
      begin
        A := SS * F('adj', 18750);
        B := Max(CX - A, 0);
        C := Max(CY - A, 0);
        P.Ellipse(CX, CY, CX, CY);
        P.Ellipse(CX, CY, B, C, True);
        X1 := CX + B * Cos(225 * D2R);
        Y1 := CY + C * Sin(225 * D2R);
        X2 := CX + B * Cos(45 * D2R);
        Y2 := CY + C * Sin(45 * D2R);
        D := Hypot(X2 - X1, Y2 - Y1);
        if D = 0 then
          D := 1;
        E := -(Y2 - Y1) / D * (A / 2);
        G := (X2 - X1) / D * (A / 2);
        P.Polygon(Doubles([X1 + E, Y1 + G, X2 + E, Y2 + G, X2 - E, Y2 - G, X1 - E, Y1 - G]));
      end;
    'ribbon', 'ribbon2':
      begin
        P.Polygon(Doubles([0, 0.25, 0.25, 0.25, 0.25, 1, 0, 1, 0.0833, 0.625]));
        P.Polygon(Doubles([1, 0.25, 0.75, 0.25, 0.75, 1, 1, 1, 0.9167, 0.625]));
        P.Polygon(Doubles([0.125, 0, 0.875, 0, 0.875, 0.75, 0.125, 0.75]));
        if Preset = 'ribbon' then
          P.Transform(W, H, 0, 0)
        else
          P.Transform(W, -H, 0, H);
      end;
    'wave':
      begin
        A := H * Min(F('adj1', 12500), 0.25);
        P.M(0, A);
        P.C(W / 6, 0, W / 3, 0, CX, A);
        P.C(2 * W / 3, 2 * A, 5 * W / 6, 2 * A, W, A);
        P.L(W, H - A);
        P.C(5 * W / 6, H, 2 * W / 3, H, CX, H - A);
        P.C(W / 3, H - 2 * A, W / 6, H - 2 * A, 0, H - A);
        P.Z;
      end;
    'doubleWave':
      begin
        A := H * Min(F('adj1', 6250), 0.2);
        P.M(0, A);
        P.C(W / 12, 0, W / 6, 0, W / 4, A);
        P.C(W / 3, 2 * A, 5 * W / 12, 2 * A, CX, A);
        P.C(7 * W / 12, 0, 2 * W / 3, 0, 3 * W / 4, A);
        P.C(5 * W / 6, 2 * A, 11 * W / 12, 2 * A, W, A);
        P.L(W, H - A);
        P.C(11 * W / 12, H, 5 * W / 6, H, 3 * W / 4, H - A);
        P.C(2 * W / 3, H - 2 * A, 7 * W / 12, H - 2 * A, CX, H - A);
        P.C(5 * W / 12, H, W / 3, H, W / 4, H - A);
        P.C(W / 6, H - 2 * A, W / 12, H - 2 * A, 0, H - A);
        P.Z;
      end;
    'uturnArrow':
      begin
        A := SS * F('adj1', 25000);
        B := 0.75 * A;
        C := W - B;
        D := (C + A / 2) / 2;
        E := Min(CY, D);
        P.M(0, H);
        P.L(0, E);
        P.Arc(D, E, D, E, 180, 180);
        P.L(C + A / 2, H - A);
        P.L(C + B, H - A);
        P.L(C, H);
        P.L(C - B, H - A);
        P.L(C - A / 2, H - A);
        P.L(C - A / 2, E);
        P.Arc(D, E, Max(D - A, 0), Max(E - A, E * 0.2), 0, -180);
        P.L(A, H);
        P.Z;
      end;
    'curvedDownArrow', 'curvedUpArrow':
      Result := BowArrow(P, Preset = 'curvedUpArrow', W, H, Adjusts);
    'curvedRightArrow':
      begin
        A := SS * F('adj1', 25000);
        B := Max(W - 1.5 * A, 0);
        P.M(0, 0);
        P.Arc(0, CY, W, CY, 270, 90);
        P.L((W + B) / 2, Min(H, CY + 1.2 * A));
        P.L(B, CY);
        P.L(W - A, CY);
        P.Arc(0, CY, Max(W - A, 0), Max(CY - A, 0), 0, -90);
        P.L(0, 0);
        P.Z;
      end;
    'stripedRightArrow':
      begin
        A := H * F('adj1', 50000);
        X1 := W - Min(W, SS * F('adj2', 50000));
        Y1 := (H - A) / 2;
        Y2 := (H + A) / 2;
        X2 := SS * 5 / 32;
        P.Polygon(Doubles([X2, Y1, X1, Y1, X1, 0, W, CY, X1, H, X1, Y2, X2, Y2]));
        P.Polygon(Doubles([0, Y1, SS / 32, Y1, SS / 32, Y2, 0, Y2]));
        P.Polygon(Doubles([SS / 16, Y1, SS / 8, Y1, SS / 8, Y2, SS / 16, Y2]));
      end;
    'swooshArrow':
      begin
        A := H * Clamp(AdjustOf(Adjusts, 'adj1', 25000), 1, 75000) / 100000;
        B := SS * Clamp(AdjustOf(Adjusts, 'adj2', 16667), 0, 70000 * W / SS) / 100000;
        C := SS / 8;
        D := Tan(Pi / 28);
        X1 := W - B;
        Y2 := C + A;
        X2 := X1 + A * D;
        X3 := X2 + C * D;
        Y3 := Y2 + C;
        P.M(0, H);
        P.Q(W / 6, H / 3, X1, C);
        P.L(X1 - C * D, 0);
        P.L(W, Y3 / 2 + H / 20);
        P.L(X3, Y3);
        P.L(X2, Y2);
        P.Q(W / 4, Y2 + H / 12, 0, H);
        P.Z;
      end;
    'wedgeRoundRectCallout':
      begin
        A := SS * F('adj3', 16667);
        CornerRect(P, W, H, A, A, A, A, ckRound, ckRound, ckRound, ckRound);
        WedgeTail(P, W, H, CX + W * WideFraction(Adjusts, 'adj1', -20833),
          CY + H * WideFraction(Adjusts, 'adj2', 62500));
      end;
    'wedgeEllipseCallout':
      begin
        A := W * WideFraction(Adjusts, 'adj1', -20833);
        B := H * WideFraction(Adjusts, 'adj2', 62500);
        P.Ellipse(CX, CY, CX, CY);
        G := ArcTan2(B, A);
        P.Polygon(Doubles([CX + CX * Cos(G - 0.3), CY + CY * Sin(G - 0.3), CX + A, CY + B,
          CX + CX * Cos(G + 0.3), CY + CY * Sin(G + 0.3)]));
      end;
    'flowChartPredefinedProcess':
      begin
        P.Rect(0, 0, W, H);
        Paths.StrokePath.Polygon(Doubles([W / 8, 0, W / 8, H]), False);
        Paths.StrokePath.Polygon(Doubles([7 * W / 8, 0, 7 * W / 8, H]), False);
      end;
    'flowChartInternalStorage':
      begin
        P.Rect(0, 0, W, H);
        Paths.StrokePath.Polygon(Doubles([W / 8, 0, W / 8, H]), False);
        Paths.StrokePath.Polygon(Doubles([0, H / 8, W, H / 8]), False);
      end;
    'flowChartDocument':
      begin
        P.M(0, 0);
        P.L(W, 0);
        P.L(W, 0.83 * H);
        P.C(0.75 * W, 0.72 * H, 0.58 * W, 0.72 * H, 0.5 * W, 0.83 * H);
        P.C(0.42 * W, 0.94 * H, 0.25 * W, 0.94 * H, 0, 0.83 * H);
        P.Z;
      end;
    'flowChartMultidocument':
      begin
        P.M(0, 0.12 * H);
        P.L(0.88 * W, 0.12 * H);
        P.L(0.88 * W, 0.85 * H);
        P.C(0.66 * W, 0.74 * H, 0.51 * W, 0.74 * H, 0.44 * W, 0.85 * H);
        P.C(0.37 * W, 0.96 * H, 0.22 * W, 0.96 * H, 0, 0.85 * H);
        P.Z;
        Paths.StrokePath.Polygon(Doubles([0.06 * W, 0.12 * H, 0.06 * W, 0.06 * H, 0.94 * W,
          0.06 * H, 0.94 * W, 0.6 * H]), False);
        Paths.StrokePath.Polygon(Doubles([0.12 * W, 0.06 * H, 0.12 * W, 0, W, 0, W, 0.53 * H]),
          False);
      end;
    'ellipse', 'circle', 'flowChartConnector': P.Ellipse(CX, CY, CX, CY);
    'flowChartOr':
      begin
        P.Ellipse(CX, CY, CX, CY);
        Paths.StrokePath.Polygon(Doubles([CX, 0, CX, H]), False);
        Paths.StrokePath.Polygon(Doubles([0, CY, W, CY]), False);
      end;
    'flowChartSummingJunction':
      begin
        P.Ellipse(CX, CY, CX, CY);
        A := CX * Sqrt(0.5);
        B := CY * Sqrt(0.5);
        Paths.StrokePath.Polygon(Doubles([CX - A, CY - B, CX + A, CY + B]), False);
        Paths.StrokePath.Polygon(Doubles([CX + A, CY - B, CX - A, CY + B]), False);
      end;
    'flowChartSort':
      begin
        P.Polygon(Doubles([CX, 0, W, CY, CX, H, 0, CY]));
        Paths.StrokePath.Polygon(Doubles([0, CY, W, CY]), False);
      end;
    'flowChartDelay':
      begin
        P.M(0, 0);
        P.L(CX, 0);
        P.Arc(CX, CY, CX, CY, 270, 180);
        P.L(0, H);
        P.Z;
      end;
    'flowChartDisplay':
      begin
        P.M(0, CY);
        P.L(W / 6, 0);
        P.L(5 * W / 6, 0);
        P.Arc(5 * W / 6, CY, W / 6, CY, 270, 180);
        P.L(W / 6, H);
        P.Z;
      end;
    'flowChartPunchedTape':
      begin
        A := 0.1 * H;
        P.M(0, A);
        P.C(W / 6, 0, W / 3, 0, CX, A);
        P.C(2 * W / 3, 2 * A, 5 * W / 6, 2 * A, W, A);
        P.L(W, H - A);
        P.C(5 * W / 6, H - 2 * A, 2 * W / 3, H - 2 * A, CX, H - A);
        P.C(W / 3, H, W / 6, H, 0, H - A);
        P.Z;
      end;
    'leftBracket':
      begin
        A := Min(CY, SS * F('adj', 8333));
        Paths.StrokePath.MoveArc(W, A, W, A, 270, -90);
        Paths.StrokePath.L(0, H - A);
        Paths.StrokePath.Arc(W, H - A, W, A, 180, -90);
      end;
    'rightBracket':
      begin
        A := Min(CY, SS * F('adj', 8333));
        Paths.StrokePath.MoveArc(0, A, W, A, 270, 90);
        Paths.StrokePath.L(W, H - A);
        Paths.StrokePath.Arc(0, H - A, W, A, 0, 90);
      end;
    'leftBrace':
      begin
        A := Min(H / 4, SS * F('adj1', 8333));
        B := H * F('adj2', 50000);
        with Paths.StrokePath do
        begin
          MoveArc(W, A, CX, A, 270, -90);
          L(CX, B - A);
          Arc(0, B - A, CX, A, 0, 90);
          Arc(0, B + A, CX, A, 270, 90);
          L(CX, H - A);
          Arc(W, H - A, CX, A, 180, -90);
        end;
      end;
    'rightBrace':
      begin
        A := Min(H / 4, SS * F('adj1', 8333));
        B := H * F('adj2', 50000);
        with Paths.StrokePath do
        begin
          MoveArc(0, A, CX, A, 270, 90);
          L(CX, B - A);
          Arc(W, B - A, CX, A, 180, -90);
          Arc(W, B + A, CX, A, 270, -90);
          L(CX, H - A);
          Arc(0, H - A, CX, A, 0, 90);
        end;
      end;
  else
    Result := False;
  end;
end;

end.
