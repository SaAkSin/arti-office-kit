{ The yellow handles that change the form of a shape, such as how round its corners are. They stand
  where the outlines in Office.Slide.Shapes have the point that they move. }
unit Office.Slide.Adjust;

{$mode objfpc}{$H+}

interface

uses
  SysUtils, Math, Office.Slide.Shapes;

{ Where the handles are in the box of the shape, x and y in turn. Empty when it has none. }
function AdjustHandles(const Preset: string; W, H: Double;
  const Adjusts: TSlideAdjusts): TDoubles;
{ Sets the values that belong to a handle which is pulled to this point. Returns their names. }
function PullHandle(const Preset: string; Index: Integer; W, H, X, Y: Double;
  var Adjusts: TSlideAdjusts): TStringArray;

implementation

type
  { Goes over the handles of a shape, and either lists them all or pulls one of them }
  TAdjustWork = object
    W, H, Short: Double;
    Adjusts: TSlideAdjusts;
    Places: TDoubles;
    { The one that is pulled, or -1, and where to }
    Target: Integer;
    PullX, PullY: Double;
    Names: TStringArray;
    function Value(const Name: string; Default: Double): Double;
    function Pulled(X, Y: Double): Boolean;
    procedure Give(const Name: string; Part, Low, High: Double);
    procedure Edge(const Name: string; Default, High: Double; FromRight: Boolean = False;
      AtBottom: Boolean = False);
    procedure Rim(const Name: string; Default: Double);
    procedure Ring(const Name: string; Default: Double);
    procedure Star(Default: Double);
    procedure Tip;
    procedure Arrow(const Side: string);
    procedure Across(const Name: string; Default, High: Double; AtMiddle: Boolean = False);
    procedure Bracket(X: Double);
    procedure Brace(X: Double);
    procedure Visit(const Preset: string);
  end;

const
  { The value of a whole length }
  Whole = 100000;

function TAdjustWork.Value(const Name: string; Default: Double): Double;
begin
  Result := AdjustOf(Adjusts, Name, Default);
end;

{ Tells of the next handle. True when it is the one that is pulled. }
function TAdjustWork.Pulled(X, Y: Double): Boolean;
begin
  Result := Length(Places) div 2 = Target;
  Insert(X, Places, Length(Places));
  Insert(Y, Places, Length(Places));
end;

procedure TAdjustWork.Give(const Name: string; Part, Low, High: Double);
begin
  SetAdjust(Adjusts, Name, EnsureRange(Round(Part * Whole), Low, High));
  Insert(Name, Names, Length(Names));
end;

{ On an upper or lower side, as a part of the shorter side }
procedure TAdjustWork.Edge(const Name: string; Default, High: Double; FromRight,
  AtBottom: Boolean);
var
  X, Y: Double;
begin
  X := Short * Value(Name, Default) / Whole;
  if FromRight then
    X := W - X;
  Y := 0;
  if AtBottom then
    Y := H;
  if not Pulled(X, Y) then Exit;
  X := PullX;
  if FromRight then
    X := W - X;
  Give(Name, X / Short, 0, High);
end;

{ An angle on the ellipse in the box }
procedure TAdjustWork.Rim(const Name: string; Default: Double);
var
  Angle, S, C: Double;
begin
  SinCos(Value(Name, Default) / 60000 * Pi / 180, S, C);
  if not Pulled(W / 2 * (1 + C), H / 2 * (1 + S)) then Exit;
  Angle := ArcTan2((PullY - H / 2) / H, (PullX - W / 2) / W) * 180 / Pi;
  if Angle < 0 then
    Angle := Angle + 360;
  SetAdjust(Adjusts, Name, Round(Angle * 60000));
  Insert(Name, Names, Length(Names));
end;

procedure TAdjustWork.Ring(const Name: string; Default: Double);
begin
  if Pulled(Short * Value(Name, Default) / Whole, H / 2) then
    Give(Name, PullX / Short, 0, 50000);
end;

{ The first corner between two points }
procedure TAdjustWork.Star(Default: Double);
var
  Part, S, C: Double;
begin
  Part := Min(Value('adj', Default) / Whole * 2, 1);
  SinCos(-Pi / 2 + Pi / 5, S, C);
  if Pulled(W / 2 * (1 + C * Part), H / 2 * (1 + S * Part)) then
    Give('adj', Sqrt(Sqr((PullX - W / 2) / W) + Sqr((PullY - H / 2) / H)), 0, 50000);
end;

{ The end of the tail of a callout }
procedure TAdjustWork.Tip;
begin
  if not Pulled(W / 2 + W * Value('adj1', -20833) / Whole, H / 2 + H * Value('adj2', 62500) /
    Whole) then Exit;
  Give('adj1', (PullX - W / 2) / W, -200000, 200000);
  Give('adj2', (PullY - H / 2) / H, -200000, 200000);
end;

{ How thick the shaft is, and how long the head }
procedure TAdjustWork.Arrow(const Side: string);
var
  Part, Long: Double;
begin
  Part := (1 - Value('adj1', 50000) / Whole) / 2;
  Long := Short * Value('adj2', 50000) / Whole;
  case Side of
    'right', 'left', 'both':
      begin
        if Pulled(W * Ord(Side = 'left') + W / 2 * Ord(Side = 'both'), H * Part) then
          Give('adj1', (H - 2 * PullY) / H, 0, Whole);
        case Side of
          'left':
            if Pulled(Min(W, Long), 0) then
              Give('adj2', PullX / Short, 0, Whole);
          'both':
            if Pulled(W - Min(W / 2, Long), 0) then
              Give('adj2', (W - PullX) / Short, 0, Whole);
        else
          if Pulled(W - Min(W, Long), 0) then
            Give('adj2', (W - PullX) / Short, 0, Whole);
        end;
      end;
  else
    if Pulled(W * Part, H * Ord(Side = 'up') + H / 2 * Ord(Side = 'updown')) then
      Give('adj1', (W - 2 * PullX) / W, 0, Whole);
    case Side of
      'up':
        if Pulled(0, Min(H, Long)) then
          Give('adj2', PullY / Short, 0, Whole);
      'updown':
        if Pulled(0, Min(H / 2, Long)) then
          Give('adj2', PullY / Short, 0, Whole);
    else
      if Pulled(0, H - Min(H, Long)) then
        Give('adj2', (H - PullY) / Short, 0, Whole);
    end;
  end;
end;

{ A part of the width }
procedure TAdjustWork.Across(const Name: string; Default, High: Double; AtMiddle: Boolean);
begin
  if Pulled(W * Value(Name, Default) / Whole, H / 2 * Ord(AtMiddle)) then
    Give(Name, PullX / W, 0, High);
end;

procedure TAdjustWork.Bracket(X: Double);
begin
  if Pulled(X, Min(H / 2, Short * Value('adj', 8333) / Whole)) then
    Give('adj', PullY / Short, 0, 50000);
end;

procedure TAdjustWork.Brace(X: Double);
begin
  if Pulled(W / 2, Min(H / 4, Short * Value('adj1', 8333) / Whole)) then
    Give('adj1', PullY / Short, 0, 50000);
  if Pulled(X, H * Value('adj2', 50000) / Whole) then
    Give('adj2', PullY / H, 0, Whole);
end;

procedure TAdjustWork.Visit(const Preset: string);
var
  T, Half, Middle: Double;
begin
  case Preset of
    'roundRect', 'plaque': Edge('adj', 16667, 50000);
    'round1Rect', 'snip1Rect': Edge('adj', 16667, 50000, True);
    'round2SameRect', 'snip2SameRect':
      begin
        Edge('adj1', 16667, 50000);
        Edge('adj2', 0, 50000, False, True);
      end;
    'round2DiagRect':
      begin
        Edge('adj1', 16667, 50000);
        Edge('adj2', 0, 50000, True);
      end;
    'snipRoundRect':
      begin
        Edge('adj1', 16667, 50000);
        Edge('adj2', 16667, 50000, True);
      end;
    'snip2DiagRect':
      begin
        Edge('adj1', 0, 50000);
        Edge('adj2', 16667, 50000, True);
      end;
    'parallelogram': Edge('adj', 25000, Whole);
    'trapezoid', 'hexagon', 'plus': Edge('adj', 25000, 50000);
    'octagon': Edge('adj', 29289, 50000);
    'chevron', 'homePlate': Edge('adj', 50000, Whole, True);
    'triangle', 'diagStripe': Across('adj', 50000, Whole);
    'halfFrame':
      begin
        if Pulled(0, Short * Value('adj1', 33333) / Whole) then
          Give('adj1', PullY / Short, 0, Whole);
        Edge('adj2', 33333, Whole);
      end;
    'corner':
      begin
        if Pulled(W, H - Short * Value('adj1', 50000) / Whole) then
          Give('adj1', (H - PullY) / Short, 0, Whole);
        Edge('adj2', 50000, Whole);
      end;
    'frame':
      begin
        T := Short * Value('adj1', 12500) / Whole;
        if Pulled(T, T) then
          Give('adj1', PullX / Short, 0, 50000);
      end;
    'bevel':
      begin
        T := Short * Value('adj', 12500) / Whole;
        if Pulled(T, T) then
          Give('adj', PullX / Short, 0, 50000);
      end;
    'cube':
      begin
        T := Short * Value('adj', 25000) / Whole;
        if Pulled(W - T, T) then
          Give('adj', PullY / Short, 0, Whole);
      end;
    'foldedCorner': Edge('adj', 16667, 50000, True, True);
    'can':
      if Pulled(W / 2, H * Value('adj', 25000) / Whole) then
        Give('adj', PullY / H, 0, 50000);
    'pie':
      begin
        Rim('adj1', 0);
        Rim('adj2', 16200000);
      end;
    'arc':
      begin
        Rim('adj1', 16200000);
        Rim('adj2', 0);
      end;
    'chord':
      begin
        Rim('adj1', 2700000);
        Rim('adj2', 16200000);
      end;
    'blockArc':
      begin
        Rim('adj1', 10800000);
        Rim('adj2', 0);
        Ring('adj3', 25000);
      end;
    'donut': Ring('adj', 25000);
    'noSmoking': Ring('adj', 18750);
    'moon': Across('adj', 50000, 87500, True);
    'sun':
      if Pulled(W / 2 + W * Value('adj', 25000) / Whole, H / 2) then
        Give('adj', (PullX - W / 2) / W, 12500, 46875);
    'teardrop':
      begin
        T := Value('adj', Whole) / Whole;
        if Pulled(W / 2 * (1 + T), H / 2 * (1 - T)) then
          Give('adj', (PullX - W / 2) / W - (PullY - H / 2) / H, 0, 200000);
      end;
    'smileyFace':
      if Pulled(W / 2, H * EnsureRange(0.67 + 4 * Value('adj', 4653) / Whole, 0.4, 0.95)) then
        Give('adj', (PullY / H - 0.67) / 4, -4653, 4653);
    'wave':
      if Pulled(0, H * Min(Value('adj1', 12500), 25000) / Whole) then
        Give('adj1', PullY / H, 0, 25000);
    'doubleWave':
      if Pulled(0, H * Min(Value('adj1', 6250), 20000) / Whole) then
        Give('adj1', PullY / H, 0, 20000);
    'rightArrow', 'notchedRightArrow', 'stripedRightArrow': Arrow('right');
    'leftArrow': Arrow('left');
    'upArrow': Arrow('up');
    'downArrow': Arrow('down');
    'leftRightArrow': Arrow('both');
    'upDownArrow': Arrow('updown');
    'uturnArrow': Edge('adj1', 25000, 50000, False, True);
    'curvedRightArrow':
      if Pulled(W - Short * Value('adj1', 25000) / Whole, H / 2) then
        Give('adj1', (W - PullX) / Short, 0, 50000);
    'bentArrow':
      begin
        Edge('adj1', 25000, 50000, False, True);
        T := Short * Value('adj1', 25000) / Whole;
        Half := Short * Value('adj2', 25000) / Whole;
        Middle := Max(Half, T / 2);
        if Pulled(W - Short * Value('adj3', 25000) / Whole, Middle - Half) then
          Give('adj2', (Middle - PullY) / Short, 0, 50000);
        if Pulled(W - Short * Value('adj3', 25000) / Whole, Middle + Half) then
          Give('adj3', (W - PullX) / Short, 0, 50000);
      end;
    'quadArrow':
      begin
        T := Short * Value('adj1', 22500) / Whole / 2;
        if Pulled(W / 2 + T, H / 2 - T) then
          Give('adj1', (PullX - W / 2) * 2 / Short, 0, 50000);
        if Pulled(W / 2 + Short * Value('adj2', 22500) / Whole, Short * Value('adj3', 22500) /
          Whole) then
        begin
          Give('adj2', (PullX - W / 2) / Short, 0, 50000);
          Give('adj3', PullY / Short, 0, 50000);
        end;
      end;
    'mathPlus':
      if Pulled(W / 2 + Short * Value('adj1', 23520) / Whole, H / 2) then
        Give('adj1', (PullX - W / 2) / Short, 0, 36745);
    'mathEqual':
      begin
        T := H / 2 * (1 - Min(Value('adj2', 11760) / Whole, 1));
        if Pulled(W / 2, T - H * Min(Value('adj1', 23520) / Whole, 0.36745)) then
          Give('adj1', (T - PullY) / H, 0, 36745);
        if Pulled(W / 2, T) then
          Give('adj2', (H / 2 - PullY) * 2 / H, 0, 50000);
      end;
    'star4': Star(12500);
    'star5': Star(19098);
    'star6': Star(28868);
    'star7': Star(34601);
    'star10': Star(42533);
    'star8', 'star12', 'star16', 'star24', 'star32': Star(37500);
    'wedgeRectCallout', 'wedgeEllipseCallout', 'cloudCallout': Tip;
    'wedgeRoundRectCallout':
      begin
        Tip;
        Edge('adj3', 16667, 50000);
      end;
    'leftBracket': Bracket(0);
    'rightBracket': Bracket(W);
    'leftBrace': Brace(0);
    'rightBrace': Brace(W);
  end;
end;

procedure Start(out Work: TAdjustWork; W, H: Double; const Adjusts: TSlideAdjusts);
begin
  Work := Default(TAdjustWork);
  Work.W := Max(W, 1);
  Work.H := Max(H, 1);
  Work.Short := Min(Work.W, Work.H);
  Work.Adjusts := Copy(Adjusts);
  Work.Target := -1;
end;

function AdjustHandles(const Preset: string; W, H: Double;
  const Adjusts: TSlideAdjusts): TDoubles;
var
  Work: TAdjustWork;
begin
  Start(Work, W, H, Adjusts);
  Work.Visit(Preset);
  Result := Work.Places;
end;

function PullHandle(const Preset: string; Index: Integer; W, H, X, Y: Double;
  var Adjusts: TSlideAdjusts): TStringArray;
var
  Work: TAdjustWork;
begin
  Start(Work, W, H, Adjusts);
  Work.Target := Index;
  Work.PullX := X;
  Work.PullY := Y;
  Work.Visit(Preset);
  Adjusts := Work.Adjusts;
  Result := Work.Names;
end;

end.
