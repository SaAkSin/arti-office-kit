{ A slide as it is drawn: every item with its box, its outline and its laid out text in pixels of
  1/96 inch. From build-slide.ts of packages/pptx-render. }
unit Office.Slide.Scene;

{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Classes, Math, Contnrs, Office.Slide.Shapes, Office.Slide.Theme,
  Office.Slide.TableStyle, Office.Slide.Reader, Office.Slide.Text;

type
  TSceneBox = record
    X, Y, W, H: Double;
    { Degrees, clockwise around the middle }
    Rotation: Double;
    FlipH, FlipV: Boolean;
    { From the inside of the box, with its corner at 0 and 0, to the outside and back }
    procedure ToOuter(var AX, AY: Double);
    procedure ToInner(var AX, AY: Double);
  end;

  TSceneCell = record
    X, Y, W, H: Double;
    { The place in Rows of the item, and the column where it begins }
    Row, Index, Col, ColSpan, RowSpan: Integer;
    Fill: TSlideFill;
    Edges: TTableEdges;
    Text: TTextLayout;
  end;
  TSceneCells = array of TSceneCell;

  TSceneNode = class
  private
    FChildren: TObjectList;
    function GetChild(Index: Integer): TSceneNode;
    function GetCount: Integer;
  public
    { Belongs to who read the slide }
    Item: TSlideItem;
    Parent: TSceneNode;
    { It comes from the layout or the master. }
    IsDecoration: Boolean;
    Box: TSceneBox;
    { Inside of the box }
    Paths: TPresetPaths;
    { The corners of a connector, x and y in turn }
    IsLine: Boolean;
    Line: TDoubles;
    HeadWidth, HeadLength, TailWidth, TailLength: Double;
    Fill: TSlideFill;
    Stroke: TSlideStroke;
    HasText: Boolean;
    Text: TTextLayout;
    { What the space of the children is taken times }
    ScaleX, ScaleY: Double;
    Cells: TSceneCells;
    GridX, GridY: TDoubles;
    constructor Create;
    destructor Destroy; override;
    { From the inside of the box to the slide and back }
    procedure ToSlide(var X, Y: Double);
    procedure FromSlide(var X, Y: Double);
    property Children[Index: Integer]: TSceneNode read GetChild; default;
    property Count: Integer read GetCount;
  end;

  { Another text in place of the one in the file, such as what is being typed. Row and Cell are -1
    for a shape. Arrays must be copied before they are changed. }
  TBodyEvent = procedure(Item: TSlideItem; Row, Cell: Integer; var Body: TSlideBody) of object;

  TScene = class
  private
    FNodes: TObjectList;
    FMetrics: TSlideMetrics;
    FAspect: TAspectOf;
    FOnBody: TBodyEvent;
    function BodyOf(Item: TSlideItem; Row, Cell: Integer): TSlideBody;
    function GetNode(Index: Integer): TSceneNode;
    function GetCount: Integer;
    function Build(Item: TSlideItem; OffsetX, OffsetY, ScaleX, ScaleY: Double): TSceneNode;
    procedure BuildShape(Node: TSceneNode);
    procedure BuildTable(Node: TSceneNode);
    procedure BuildGroup(Node: TSceneNode);
  public
    Width, Height: Double;
    Back: TSlideFill;
    { The metrics stay with the caller. }
    constructor Create(AWidth, AHeight: Double; const ABack: TSlideFill; AMetrics: TSlideMetrics;
      AAspect: TAspectOf = nil);
    destructor Destroy; override;
    procedure Add(Items: TSlideItems; AreDecorations: Boolean);
    { The node of an item. Nil when it is not drawn. }
    function Find(const Path: TNodePath): TSceneNode;
    property Nodes[Index: Integer]: TSceneNode read GetNode; default;
    property Count: Integer read GetCount;
    { Set it before the items are added. }
    property OnBody: TBodyEvent read FOnBody write FOnBody;
  end;

{ The outline of a preset in its box. Unknown ones are rectangles. }
function OutlineOf(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts): TPresetPaths;
{ The lengths of dashes and gaps for a line. Empty for a solid one. }
function DashesOf(const Name: string; Width: Double): TDoubles;
{ Never thinner than half a pixel }
function StrokeWidth(const Stroke: TSlideStroke): Double;

implementation

function DashesOf(const Name: string; Width: Double): TDoubles;

  function List(const Values: array of Integer): TDoubles;
  var
    I: Integer;
  begin
    Result := nil;
    SetLength(Result, Length(Values));
    for I := 0 to High(Values) do
      Result[I] := Values[I] * Width;
  end;

begin
  case Name of
    'dot': Result := List([1, 3]);
    'sysDot': Result := List([1, 1]);
    'dash': Result := List([4, 3]);
    'sysDash': Result := List([3, 1]);
    'lgDash': Result := List([8, 3]);
    'dashDot': Result := List([4, 3, 1, 3]);
    'sysDashDot': Result := List([3, 1, 1, 1]);
    'lgDashDot': Result := List([8, 3, 1, 3]);
    'lgDashDotDot': Result := List([8, 3, 1, 3, 1, 3]);
    'dashDotDot': Result := List([4, 3, 1, 3, 1, 3]);
    'sysDashDotDot': Result := List([3, 1, 1, 1, 1, 1]);
  else
    Result := nil;
  end;
end;

function StrokeWidth(const Stroke: TSlideStroke): Double;
begin
  Result := Max(EmuToPixels(Stroke.Width), 0.5);
end;

function OutlineOf(const Preset: string; W, H: Double; const Adjusts: TSlideAdjusts): TPresetPaths;
var
  Points: TDoubles;
begin
  Result := Default(TPresetPaths);
  if (Preset <> '') and (Preset <> 'rect') then
    if Preset = 'roundRect' then
    begin
      Result.Path.RoundRect(0, 0, W, H,
        Min(W, H) * EnsureRange(AdjustOf(Adjusts, 'adj', 16667), 0, 50000) / 100000);
      Exit;
    end
    else if IsPillPreset(Preset) then
    begin
      Result.Path.RoundRect(0, 0, W, H, Min(W, H) / 2);
      Exit;
    end
    else
    begin
      Points := PresetPolygon(Preset, W, H, Adjusts);
      if Points <> nil then
      begin
        Result.Path.Polygon(Points);
        Exit;
      end;
      if PresetPath(Preset, W, H, Adjusts, Result) then Exit;
      Result := Default(TPresetPaths);
    end;
  Result.Path.Rect(0, 0, W, H);
end;

{ TSceneBox }

procedure TSceneBox.ToOuter(var AX, AY: Double);
var
  DX, DY, S, C: Double;
begin
  DX := AX - W / 2;
  DY := AY - H / 2;
  if FlipH then
    DX := -DX;
  if FlipV then
    DY := -DY;
  SinCos(Rotation * Pi / 180, S, C);
  AX := X + W / 2 + DX * C - DY * S;
  AY := Y + H / 2 + DX * S + DY * C;
end;

procedure TSceneBox.ToInner(var AX, AY: Double);
var
  DX, DY, S, C, T: Double;
begin
  DX := AX - X - W / 2;
  DY := AY - Y - H / 2;
  SinCos(-Rotation * Pi / 180, S, C);
  T := DX * C - DY * S;
  DY := DX * S + DY * C;
  DX := T;
  if FlipH then
    DX := -DX;
  if FlipV then
    DY := -DY;
  AX := DX + W / 2;
  AY := DY + H / 2;
end;

{ TSceneNode }

constructor TSceneNode.Create;
begin
  inherited Create;
  ScaleX := 1;
  ScaleY := 1;
end;

destructor TSceneNode.Destroy;
begin
  FChildren.Free;
  inherited;
end;

function TSceneNode.GetChild(Index: Integer): TSceneNode;
begin
  Result := TSceneNode(FChildren[Index]);
end;

function TSceneNode.GetCount: Integer;
begin
  Result := 0;
  if FChildren <> nil then
    Result := FChildren.Count;
end;

procedure TSceneNode.ToSlide(var X, Y: Double);
var
  Node: TSceneNode;
begin
  Node := Self;
  while Node <> nil do
  begin
    Node.Box.ToOuter(X, Y);
    Node := Node.Parent;
  end;
end;

procedure TSceneNode.FromSlide(var X, Y: Double);
begin
  if Parent <> nil then
    Parent.FromSlide(X, Y);
  Box.ToInner(X, Y);
end;

{ TScene }

constructor TScene.Create(AWidth, AHeight: Double; const ABack: TSlideFill;
  AMetrics: TSlideMetrics; AAspect: TAspectOf);
begin
  inherited Create;
  FNodes := TObjectList.Create(True);
  Width := AWidth;
  Height := AHeight;
  Back := ABack;
  FMetrics := AMetrics;
  FAspect := AAspect;
end;

destructor TScene.Destroy;
begin
  FNodes.Free;
  inherited;
end;

function TScene.BodyOf(Item: TSlideItem; Row, Cell: Integer): TSlideBody;
begin
  if Row < 0 then
    Result := Item.Body
  else
    Result := Item.Rows[Row][Cell].Body;
  if Assigned(FOnBody) then
    FOnBody(Item, Row, Cell, Result);
end;

function TScene.GetNode(Index: Integer): TSceneNode;
begin
  Result := TSceneNode(FNodes[Index]);
end;

function TScene.GetCount: Integer;
begin
  Result := FNodes.Count;
end;

function TScene.Find(const Path: TNodePath): TSceneNode;

  function Search(Node: TSceneNode): TSceneNode;
  var
    I: Integer;
  begin
    if SamePath(Node.Item.Path, Path) then
      Exit(Node);
    Result := nil;
    if Node.Item.Kind = ikGroup then
      for I := 0 to Node.Count - 1 do
      begin
        Result := Search(Node[I]);
        if Result <> nil then Exit;
      end;
  end;

var
  I: Integer;
begin
  Result := nil;
  for I := 0 to Count - 1 do
    if not Nodes[I].IsDecoration then
    begin
      Result := Search(Nodes[I]);
      if Result <> nil then Exit;
    end;
end;

procedure TScene.Add(Items: TSlideItems; AreDecorations: Boolean);
var
  I: Integer;
  Node: TSceneNode;
begin
  for I := 0 to Items.Count - 1 do
  begin
    if AreDecorations and (Items[I].Kind = ikFrame) and (Items[I].Count = 0) and
      (Items[I].Media = '') then
      Continue;
    Node := Build(Items[I], 0, 0, 1, 1);
    if Node = nil then Continue;
    Node.IsDecoration := AreDecorations;
    FNodes.Add(Node);
  end;
end;

function TScene.Build(Item: TSlideItem; OffsetX, OffsetY, ScaleX, ScaleY: Double): TSceneNode;
var
  X, Y, W, H, Turn: Double;
begin
  Result := nil;
  if Item.Kind = ikHidden then Exit;
  Result := TSceneNode.Create;
  Result.Item := Item;
  X := EmuToPixels(Item.X);
  Y := EmuToPixels(Item.Y);
  W := EmuToPixels(Item.Width);
  H := EmuToPixels(Item.Height);
  { A box that lies on its side grows with the other direction. }
  Turn := Item.Rotation - 180 * Floor(Item.Rotation / 180);
  if (ScaleX <> ScaleY) and (Abs(Turn - 90) < 0.5) then
  begin
    Result.Box.W := W * ScaleY;
    Result.Box.H := H * ScaleX;
  end
  else
  begin
    Result.Box.W := W * ScaleX;
    Result.Box.H := H * ScaleY;
  end;
  Result.Box.X := (X + W / 2) * ScaleX + OffsetX - Result.Box.W / 2;
  Result.Box.Y := (Y + H / 2) * ScaleY + OffsetY - Result.Box.H / 2;
  Result.Box.Rotation := Item.Rotation;
  Result.Box.FlipH := Item.FlipH;
  Result.Box.FlipV := Item.FlipV;
  Result.Fill := Item.Fill;
  if Item.UseBack and Back.IsGiven then
    Result.Fill := Back;
  Result.Stroke := Item.Stroke;
  case Item.Kind of
    ikShape, ikPicture: BuildShape(Result);
    ikGroup: BuildGroup(Result);
    ikTable: BuildTable(Result);
    ikFrame:
      if Item.Count > 0 then
        BuildGroup(Result)
      else
        Result.Paths.Path.Rect(0, 0, Result.Box.W, Result.Box.H);
  end;
end;

procedure TScene.BuildShape(Node: TSceneNode);
var
  Item: TSlideItem;
  W, H, LineWidth: Double;

  function EndSize(Size: Integer): Double;
  begin
    case Size of
      0: Result := 2;
      2: Result := 5;
    else
      Result := 3;
    end;
    Result := Max(LineWidth * Result, 4);
  end;

begin
  Item := Node.Item;
  W := Node.Box.W;
  H := Node.Box.H;
  if Item.HasCustom then
  begin
    { The arrays are copied when they change. }
    Node.Paths := Item.Custom;
    Node.Paths.Path.Transform(W, H, 0, 0);
    Node.Paths.FillPath.Transform(W, H, 0, 0);
    Node.Paths.StrokePath.Transform(W, H, 0, 0);
  end
  else if IsConnectorPreset(Item.Preset) and (Item.Kind = ikShape) then
  begin
    Node.IsLine := True;
    Node.Line := ConnectorPoints(Item.Preset, W, H, Item.FlipH, Item.FlipV, Item.Adjusts);
    Node.Box.FlipH := False;
    Node.Box.FlipV := False;
    LineWidth := 12700;
    if Item.Stroke.Given then
      LineWidth := Item.Stroke.Width;
    LineWidth := Max(EmuToPixels(LineWidth), 1);
    Node.HeadWidth := EndSize(Item.Stroke.Head.Width);
    Node.HeadLength := EndSize(Item.Stroke.Head.Length);
    Node.TailWidth := EndSize(Item.Stroke.Tail.Width);
    Node.TailLength := EndSize(Item.Stroke.Tail.Length);
  end
  else
    Node.Paths := OutlineOf(Item.Preset, W, H, Item.Adjusts);
  if Item.NoGeometry and (Item.Kind = ikShape) then
  begin
    Node.Fill := Default(TSlideFill);
    Node.Fill.Kind := fkNone;
    Node.Stroke := Default(TSlideStroke);
  end;
  if Item.Body.Paragraphs <> nil then
  begin
    Node.HasText := True;
    Node.Text := LayoutBody(BodyOf(Item, -1, -1), W, H, FMetrics, Default(TLayoutOptions), FAspect);
  end;
end;

procedure TScene.BuildGroup(Node: TSceneNode);
var
  Item: TSlideItem;
  Child: TSceneNode;
  W, H: Double;
  I: Integer;
begin
  Item := Node.Item;
  Node.FChildren := TObjectList.Create(True);
  W := EmuToPixels(Item.ChildWidth);
  H := EmuToPixels(Item.ChildHeight);
  if W > 0 then
    Node.ScaleX := Node.Box.W / W;
  if H > 0 then
    Node.ScaleY := Node.Box.H / H;
  for I := 0 to Item.Count - 1 do
  begin
    Child := Build(Item[I], -EmuToPixels(Item.ChildX) * Node.ScaleX,
      -EmuToPixels(Item.ChildY) * Node.ScaleY, Node.ScaleX, Node.ScaleY);
    if Child = nil then Continue;
    Child.Parent := Node;
    Node.FChildren.Add(Child);
  end;
end;

procedure TScene.BuildTable(Node: TSceneNode);
var
  Item: TSlideItem;
  Heights: TDoubles;
  Options: TLayoutOptions;
  Scale, Total, Needed, Wide, High_, Extra: Double;
  R, C, I, K, Last: Integer;
  Layout: TTextLayout;
  Cell: ^TSlideCell;
  New: TSceneCell;
  Edge: TSlideStroke;

  function ColumnX(Index: Integer): Double;
  begin
    if Index > High(Node.GridX) then
      Index := High(Node.GridX);
    Result := Node.GridX[Index];
  end;

begin
  Item := Node.Item;
  Options := Default(TLayoutOptions);
  Options.IsCell := True;
  Scale := 1;
  if Item.Width > 0 then
    Scale := Node.Box.W / EmuToPixels(Item.Width);
  SetLength(Node.GridX, Length(Item.ColumnWidths) + 1);
  Node.GridX[0] := 0;
  for C := 0 to High(Item.ColumnWidths) do
    Node.GridX[C + 1] := Node.GridX[C] + EmuToPixels(Item.ColumnWidths[C]) * Scale;
  Scale := 1;
  if Item.Height > 0 then
    Scale := Node.Box.H / EmuToPixels(Item.Height);
  Heights := nil;
  SetLength(Heights, Length(Item.RowHeights));
  for R := 0 to High(Heights) do
    Heights[R] := EmuToPixels(Item.RowHeights[R]) * Scale;
  Total := Node.GridX[High(Node.GridX)];
  if Abs(Total - Node.Box.W) > 0.5 then
    Node.Box.W := Total;
  { Rows grow with their text. Cells over several rows come last. }
  for I := 0 to 1 do
    for R := 0 to High(Item.Rows) do
      for C := 0 to High(Item.Rows[R]) do
      begin
        Cell := @Item.Rows[R][C];
        if Cell^.Merged or ((Cell^.RowSpan > 1) <> (I = 1)) or
          (Cell^.Body.Paragraphs = nil) then
          Continue;
        Last := Min(R + Cell^.RowSpan, Length(Heights)) - 1;
        High_ := 0;
        for K := R to Last do
          High_ := High_ + Heights[K];
        Wide := ColumnX(Cell^.Col + Cell^.ColSpan) - ColumnX(Cell^.Col);
        Layout := LayoutBody(BodyOf(Item, R, C), Wide, High_, FMetrics, Options, FAspect);
        Needed := Layout.InkBottom;
        if (Cell^.Body.Vertical <> '') or (Needed = 0) then
          Needed := Layout.ContentHeight;
        Needed := Needed + Layout.Insets.Top + Layout.Insets.Bottom;
        if Needed <= High_ then Continue;
        Extra := (Needed - High_) / (Last - R + 1);
        for K := R to Last do
          Heights[K] := Heights[K] + Extra;
      end;
  SetLength(Node.GridY, Length(Heights) + 1);
  Node.GridY[0] := 0;
  for R := 0 to High(Heights) do
    Node.GridY[R + 1] := Node.GridY[R] + Heights[R];
  if Node.GridY[High(Node.GridY)] > Node.Box.H + 0.5 then
    Node.Box.H := Node.GridY[High(Node.GridY)];
  for R := 0 to High(Item.Rows) do
    for C := 0 to High(Item.Rows[R]) do
    begin
      Cell := @Item.Rows[R][C];
      if Cell^.Merged then Continue;
      New := Default(TSceneCell);
      New.Row := R;
      New.Index := C;
      New.Col := Cell^.Col;
      New.ColSpan := Cell^.ColSpan;
      New.RowSpan := Cell^.RowSpan;
      New.X := ColumnX(Cell^.Col);
      New.W := ColumnX(Cell^.Col + Cell^.ColSpan) - New.X;
      New.Y := Node.GridY[R];
      New.H := Node.GridY[Min(R + Cell^.RowSpan, High(Node.GridY))] - New.Y;
      New.Fill := Cell^.Fill;
      New.Edges := Cell^.Edges;
      if Item.RightToLeft then
      begin
        New.X := Total - New.X - New.W;
        Edge := New.Edges[teLeft];
        New.Edges[teLeft] := New.Edges[teRight];
        New.Edges[teRight] := Edge;
      end;
      if Cell^.Body.Paragraphs <> nil then
        New.Text := LayoutBody(BodyOf(Item, R, C), New.W, New.H, FMetrics, Options, FAspect);
      SetLength(Node.Cells, Length(Node.Cells) + 1);
      Node.Cells[High(Node.Cells)] := New;
    end;
end;

end.
