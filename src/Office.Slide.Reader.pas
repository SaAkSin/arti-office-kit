{ What is on a slide: shapes, pictures, groups, tables and charts, with everything that they
  take from the layout, the master and the theme. From parse.ts and index.ts of
  packages/pptx-engine. The XML stays as it is. Every item knows its place in it. }
unit Office.Slide.Reader;

{ The mode of Delphi has no case for strings. }
{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Classes, Math, Contnrs, Office.Drawio.Xml, Office.Word.Package, Office.Slide.Shapes,
  Office.Slide.Theme, Office.Slide.TableStyle;

const
  MaxGroupDepth = 64;
  MaxSlideItems = 10000;

type
  { The places of the nodes from the root of the slide down }
  TNodePath = array of Integer;

  TSlideRun = record
    { a:r, a:fld, a:br, or a:endParaRPr for a paragraph without letters }
    Node: TXmlNode;
    { A line break is #10. }
    Text: string;
    { Such as slidenum }
    Field: string;
    { Points, or 0 when nobody says it }
    Size: Double;
    Bold, Italic: Boolean;
    { small, all or empty }
    Caps: string;
    { sng and so on, or empty }
    Underline, Strike: string;
    { NoColor when nobody says it }
    Color, Highlight: TSlideColor;
    Font: string;
    { For the latin letters, when Font is for others }
    LatinFont: string;
    { Points }
    Spacing: Double;
    { Percent, up for positive ones }
    Baseline: Double;
    OutlineColor: TSlideColor;
    OutlineWidth: Double;
    Gradient: TSlideFill;
    Shadow: TSlideShadow;
    Link: string;
    { It is there for its look only. }
    IsMark: Boolean;
    { Something that is no text, such as a formula, with its letters in Text }
    IsRaw: Boolean;
  end;
  TSlideRuns = array of TSlideRun;

  TSlideTab = record
    Pos: Double;
    Align: string;
  end;
  TSlideTabs = array of TSlideTab;

  TSlideParagraph = record
    Node: TXmlNode;
    Runs: TSlideRuns;
    Level: Integer;
    { What it says, with what it inherits }
    Look: TSlideTextLook;
    RightToLeft: Boolean;
    { EMU }
    MarginRight, TabSize: Double;
    Tabs: TSlideTabs;
  end;
  TSlideParagraphs = array of TSlideParagraph;

  TSlideBody = record
    { p:txBody or a:txBody. Nil when there is none. }
    Node: TXmlNode;
    Paragraphs: TSlideParagraphs;
    { t, ctr, b or empty }
    Anchor: string;
    AnchorCenter: Boolean;
    { EMU }
    Insets: TSlideRect;
    { none, shrink or resize }
    Autofit: string;
    { Of 1. 0 when nothing is stored. }
    FontScale, LineReduction: Double;
    Wrap: Boolean;
    { eaVert, vert, vert270, wordArtVert or empty }
    Vertical: string;
    Columns: Integer;
    ColumnGap: Double;
    function HasLetters: Boolean;
    function Text: string;
  end;

  TSlideCell = record
    Node: TXmlNode;
    Body: TSlideBody;
    Fill: TSlideFill;
    Edges: TTableEdges;
    ColSpan, RowSpan: Integer;
    { Another cell covers it. }
    Merged: Boolean;
    { The column where it begins }
    Col: Integer;
  end;
  TSlideCells = array of TSlideCell;
  TSlideRows = array of TSlideCells;

  { What cannot be shown but has a frame is an ikFrame. What is hidden stays ikHidden. }
  TSlideItemKind = (ikShape, ikPicture, ikGroup, ikTable, ikChart, ikFrame, ikHidden);

  TSlideItem = class
  private
    FChildren: TObjectList;
    function GetChild(Index: Integer): TSlideItem;
    function GetCount: Integer;
  public
    Kind: TSlideItemKind;
    { The element of the slide, and what is shown of it. They differ for alternate content. }
    Outer, Node: TXmlNode;
    Path: TNodePath;
    Id, Name, Description: string;
    { The kind of the placeholder. Empty when the item is none. }
    Holder, HolderIndex: string;
    { EMU, and degrees clockwise }
    X, Y, Width, Height, Rotation: Double;
    FlipH, FlipV: Boolean;
    { The item says itself where it is. }
    HasFrame: Boolean;
    IsTextBox, IsConnector: Boolean;
    Preset: string;
    Adjusts: TSlideAdjusts;
    { Drawn by hand. The points are parts of the box. }
    HasCustom: Boolean;
    Custom: TPresetPaths;
    { Neither a shape nor a placeholder is said, so only the text shows. }
    NoGeometry: Boolean;
    Fill: TSlideFill;
    { It shows the background of the slide. }
    UseBack: Boolean;
    Stroke: TSlideStroke;
    Shadow: TSlideShadow;
    Glow: TSlideGlow;
    Reflection: TSlideReflection;
    SoftEdge: Double;
    Body: TSlideBody;
    { The part with the picture, and what is cut off on every side }
    Media: string;
    Crop: TSlideRect;
    Opacity: Double;
    { video, audio or empty }
    Player: string;
    { The space in which the children have their numbers }
    ChildX, ChildY, ChildWidth, ChildHeight: Double;
    { EMU }
    ColumnWidths, RowHeights: TDoubles;
    Rows: TSlideRows;
    TableStyleId: string;
    TableFlags: TTableFlags;
    TableBack: TSlideFill;
    RightToLeft: Boolean;
    { The part of a chart, and its kind for a frame: chart, smartart, ole, media or unknown }
    ChartPart, FrameKind: string;
    { The numbers of the shapes that a connector holds on to, or -1 }
    StartShape, StartSite, EndShape, EndSite: Integer;
    constructor Create;
    destructor Destroy; override;
    property Children[Index: Integer]: TSlideItem read GetChild; default;
    property Count: Integer read GetCount;
  end;

  TSlideItems = class(TObjectList)
  private
    function GetSlideItem(Index: Integer): TSlideItem;
  public
    property Items[Index: Integer]: TSlideItem read GetSlideItem; default;
  end;

  { Everything that one part needs from others to be read }
  TReadPlace = record
    { Where the numbers of relations are looked up }
    Part: string;
    Layout, Master: TSlideHolders;
    HasLayers: Boolean;
    { Of the master. The one of the presentation counts where there is no placeholder. }
    Title, Body, Other, Usual: TSlideStyle;
    GroupFill: TSlideFill;
  end;

  TSlideReader = class
  private
    FPackage: TWordPackage;
    FTheme: TSlideTheme;
    FPlace: TReadPlace;
    FTableStyles: TXmlNode;
    FCount: Integer;
    { p: or dsp: }
    FPrefix: string;
    function Tag(const AName: string): string;
    procedure ReadFrame(Item: TSlideItem; Frame: TXmlNode);
    procedure ReadIdentity(Item: TSlideItem; Node: TXmlNode; const Holder: string);
    procedure InheritFrame(Item: TSlideItem; Frame: TXmlNode);
    procedure ReadGeometry(Item: TSlideItem; Look: TXmlNode);
    procedure ReadLook(Item: TSlideItem; Node, Look: TXmlNode);
    function StyleStroke(Node: TXmlNode): TSlideStroke;
    procedure ReadShape(Item: TSlideItem; Node: TXmlNode);
    procedure ReadConnector(Item: TSlideItem; Node: TXmlNode);
    procedure ReadPicture(Item: TSlideItem; Node: TXmlNode);
    procedure ReadGroup(Item: TSlideItem; Node: TXmlNode; Depth: Integer);
    procedure ReadGraphicFrame(Item: TSlideItem; Node: TXmlNode);
    procedure ReadTable(Item: TSlideItem; Table: TXmlNode);
    procedure ReadDiagram(Item: TSlideItem; Data: TXmlNode);
    function ReadItem(Node: TXmlNode; const Path: TNodePath; Depth: Integer): TSlideItem;
    function MediaOf(Blip: TXmlNode): string;
    function ReadParagraph(Node: TXmlNode; const Layers: array of TSlideStyle): TSlideParagraph;
    function ReadRun(Node: TXmlNode; const Look: TSlideTextLook): TSlideRun;
  public
    constructor Create(APackage: TWordPackage; ATheme: TSlideTheme; const APlace: TReadPlace;
      ATableStyles: TXmlNode);
    { The text in p:txBody and the like. Layers are the styles below its own one. }
    function ReadBody(Node: TXmlNode; const Layers: array of TSlideStyle;
      const Insets: TSlideRect): TSlideBody;
    { Adds the items of the tree in the root of a slide, a layout or a master. }
    procedure ReadItems(Root: TXmlNode; Items: TSlideItems);
    { The p:bg of a slide, a layout or a master }
    function ReadBackground(Root: TXmlNode): TSlideFill;
  end;

function IsHiddenItem(Node: TXmlNode): Boolean;
{ The p:cNvPr of an item }
function IdentityOf(Node: TXmlNode): TXmlNode;
{ The element that holds the properties of the frame: p:spPr, p:grpSpPr or the frame itself }
function LookNodeOf(Node: TXmlNode): TXmlNode;
function FrameNodeOf(Node: TXmlNode): TXmlNode;
{ The columns where the cells of a row begin }
function ColumnsOfRow(const Row: TSlideCells): TNodePath;
function PathWith(const Path: TNodePath; Index: Integer): TNodePath;
function SamePath(const A, B: TNodePath): Boolean;
{ Children of the tree that are items }
function IsItemName(const Name: string): Boolean;
{ The parts of p:custGeom as parts of the box }
function ReadCustomShape(Node: TXmlNode; Width, Height: Double; out Paths: TPresetPaths): Boolean;
{ The letters of a formula and the like }
function RawLetters(Node: TXmlNode): string;

implementation

uses
  Office.Word.Types;

var
  PlainNumbers: TFormatSettings;

{ Small things }

function PathWith(const Path: TNodePath; Index: Integer): TNodePath;
begin
  Result := Copy(Path);
  SetLength(Result, Length(Result) + 1);
  Result[High(Result)] := Index;
end;

function SamePath(const A, B: TNodePath): Boolean;
var
  I: Integer;
begin
  Result := Length(A) = Length(B);
  if Result then
    for I := 0 to High(A) do
      if A[I] <> B[I] then
        Exit(False);
end;

function IsItemName(const Name: string): Boolean;
begin
  case Name of
    'p:sp', 'p:pic', 'p:grpSp', 'p:graphicFrame', 'p:cxnSp', 'p:contentPart',
      'mc:AlternateContent': Result := True;
  else
    Result := False;
  end;
end;

function IdentityOf(Node: TXmlNode): TXmlNode;
var
  Item: TXmlNode;
begin
  Result := nil;
  if Node = nil then Exit;
  for Item in Node.Items do
    if (Item.Name <> '') and (Pos(':nv', Item.Name) > 0) then
      Exit(Item.Child('p:cNvPr'));
  if Node.Name = 'mc:AlternateContent' then
    for Item in Node.Items do
      if (Item.Name = 'mc:Choice') or (Item.Name = 'mc:Fallback') then
      begin
        Result := IdentityOf(Item.Child);
        if Result <> nil then Exit;
      end;
end;

function IsHiddenItem(Node: TXmlNode): Boolean;
begin
  Node := IdentityOf(Node);
  Result := (Node <> nil) and IsTrue(Node.Attribute('hidden'));
end;

function LookNodeOf(Node: TXmlNode): TXmlNode;
begin
  if Node = nil then Exit(nil);
  case Node.Name of
    'p:grpSp': Result := Node.Child('p:grpSpPr');
    'p:graphicFrame': Result := Node;
  else
    Result := Node.Child('p:spPr');
  end;
end;

function FrameNodeOf(Node: TXmlNode): TXmlNode;
begin
  Result := LookNodeOf(Node);
  if Result <> nil then
    if Node.Name = 'p:graphicFrame' then
      Result := Result.Child('p:xfrm')
    else
      Result := Result.Child('a:xfrm');
end;

function ColumnsOfRow(const Row: TSlideCells): TNodePath;
var
  I, J, Col, Followers: Integer;
  AllMerged: Boolean;
begin
  Result := nil;
  SetLength(Result, Length(Row));
  Col := 0;
  for I := 0 to High(Row) do
  begin
    Result[I] := Col;
    AllMerged := Row[I].ColSpan > 1;
    Followers := 0;
    for J := I + 1 to Min(High(Row), I + Row[I].ColSpan - 1) do
    begin
      Inc(Followers);
      AllMerged := AllMerged and Row[J].Merged;
    end;
    { Some files leave out the cells that are covered. }
    if AllMerged and (Followers = Row[I].ColSpan - 1) then
      Inc(Col)
    else
      Inc(Col, Row[I].ColSpan);
  end;
end;

{ TSlideBody }

function TSlideBody.HasLetters: Boolean;
var
  P, R: Integer;
begin
  for P := 0 to High(Paragraphs) do
    for R := 0 to High(Paragraphs[P].Runs) do
      if Paragraphs[P].Runs[R].Text <> '' then
        Exit(True);
  Result := False;
end;

function TSlideBody.Text: string;
var
  P, R: Integer;
begin
  Result := '';
  for P := 0 to High(Paragraphs) do
  begin
    if P > 0 then
      Result := Result + #10;
    for R := 0 to High(Paragraphs[P].Runs) do
      Result := Result + Paragraphs[P].Runs[R].Text;
  end;
end;

{ TSlideItem }

constructor TSlideItem.Create;
begin
  inherited Create;
  Opacity := 1;
  StartShape := -1;
  EndShape := -1;
end;

destructor TSlideItem.Destroy;
begin
  FChildren.Free;
  inherited;
end;

function TSlideItem.GetChild(Index: Integer): TSlideItem;
begin
  Result := TSlideItem(FChildren[Index]);
end;

function TSlideItem.GetCount: Integer;
begin
  if FChildren = nil then
    Result := 0
  else
    Result := FChildren.Count;
end;

function TSlideItems.GetSlideItem(Index: Integer): TSlideItem;
begin
  Result := TSlideItem(inherited Items[Index]);
end;

{ Shapes drawn by hand }

type
  TGuides = class
  private
    FNames: TStringList;
    FValues: TDoubles;
    procedure Put(const Name: string; Value: Double);
  public
    constructor Create(W, H: Double);
    destructor Destroy; override;
    function Value(const Text: string): Double;
    procedure Read(List: TXmlNode);
  end;

constructor TGuides.Create(W, H: Double);
var
  S: Double;

  procedure Parts(const Name: string; Size: Double; const Divisors: array of Integer);
  var
    Divisor: Integer;
  begin
    for Divisor in Divisors do
      Put(Name + IntToStr(Divisor), Size / Divisor);
  end;

begin
  inherited Create;
  FNames := TStringList.Create;
  FNames.CaseSensitive := True;
  FNames.Sorted := True;
  S := Min(W, H);
  Put('w', W);
  Put('h', H);
  Put('ss', S);
  Put('ls', Max(W, H));
  Put('hc', W / 2);
  Put('vc', H / 2);
  Put('l', 0);
  Put('t', 0);
  Put('r', W);
  Put('b', H);
  Parts('wd', W, [2, 3, 4, 5, 6, 8, 10, 12, 32]);
  Parts('hd', H, [2, 3, 4, 5, 6, 8, 10, 12]);
  Parts('ssd', S, [2, 4, 6, 8, 16, 32]);
  Put('cd2', 10800000);
  Put('cd4', 5400000);
  Put('cd8', 2700000);
  Put('3cd4', 16200000);
  Put('3cd8', 8100000);
  Put('5cd8', 13500000);
  Put('7cd8', 18900000);
end;

destructor TGuides.Destroy;
begin
  FNames.Free;
  inherited;
end;

procedure TGuides.Put(const Name: string; Value: Double);
var
  At: Integer;
begin
  if FNames.Find(Name, At) then
    At := PtrInt(FNames.Objects[At])
  else
  begin
    At := Length(FValues);
    SetLength(FValues, At + 1);
    FNames.AddObject(Name, TObject(PtrInt(At)));
  end;
  FValues[At] := Value;
end;

function TGuides.Value(const Text: string): Double;
var
  At: Integer;
begin
  if TryStrToFloat(Text, Result, PlainNumbers) then Exit;
  Result := 0;
  if FNames.Find(Text, At) then
    Result := FValues[PtrInt(FNames.Objects[At])];
end;

procedure TGuides.Read(List: TXmlNode);
var
  Item: TXmlNode;
  Words: TStringList;
  X, Y, Z, V: Double;

  function Word(Index: Integer): Double;
  begin
    if Index < Words.Count then
      Result := Value(Words[Index])
    else
      Result := 0;
  end;

  function Radians(Angle: Double): Double;
  begin
    Result := Angle / 60000 * Pi / 180;
  end;

begin
  if List = nil then Exit;
  Words := TStringList.Create;
  try
    Words.Delimiter := ' ';
    for Item in List.Items do
      if (Item.Name = 'a:gd') and (Item.Attribute('name') <> '') and
        (Item.Attribute('fmla') <> '') then
      begin
        Words.DelimitedText := Trim(Item.Attribute('fmla'));
        if Words.Count = 0 then Continue;
        X := Word(1);
        Y := Word(2);
        Z := Word(3);
        V := 0;
        case Words[0] of
          'val': V := X;
          '*/':
            if Z <> 0 then
              V := X * Y / Z;
          '+-': V := X + Y - Z;
          '+/':
            if Z <> 0 then
              V := (X + Y) / Z;
          '?:':
            if X > 0 then
              V := Y
            else
              V := Z;
          'abs': V := Abs(X);
          'min': V := Min(X, Y);
          'max': V := Max(X, Y);
          'pin': V := Min(Max(Y, X), Z);
          'mod': V := Sqrt(X * X + Y * Y + Z * Z);
          'sqrt': V := Sqrt(Max(X, 0));
          'at2': V := ArcTan2(Y, X) * 180 / Pi * 60000;
          'cat2': V := X * Cos(ArcTan2(Z, Y));
          'sat2': V := X * Sin(ArcTan2(Z, Y));
          'cos': V := X * Cos(Radians(Y));
          'sin': V := X * Sin(Radians(Y));
          'tan': V := X * Tan(Radians(Y));
        end;
        Put(Item.Attribute('name'), V);
      end;
  finally
    Words.Free;
  end;
end;

{ The angle of the points where a ray meets an ellipse is another one than that of the ray. }
function EllipseAngle(Angle, RX, RY: Double): Double;
begin
  if (RX = RY) or (RX = 0) or (RY = 0) then
    Exit(Angle);
  Result := ArcTan2(Sin(Angle) * RX, Cos(Angle) * RY);
  Result := Result + 2 * Pi * Floor((Angle - Result) / (2 * Pi) + 0.5);
end;

function ReadCustomShape(Node: TXmlNode; Width, Height: Double; out Paths: TPresetPaths): Boolean;
var
  Guides: TGuides;
  Item, Step: TXmlNode;
  Path: TSlidePath;
  X, Y, StartX, StartY, RX, RY, From, Sweep, Turns, Size: Double;
  W, H: Double;
  NoFill, NoLine: Boolean;
  Points: TDoubles;

  procedure ReadPoints(Count: Integer);
  var
    Point: TXmlNode;
  begin
    Points := nil;
    for Point in Step.Items do
      if (Point.Name = 'a:pt') and (Length(Points) < Count * 2) then
      begin
        SetLength(Points, Length(Points) + 2);
        Points[High(Points) - 1] := Guides.Value(Point.Attribute('x', '0'));
        Points[High(Points)] := Guides.Value(Point.Attribute('y', '0'));
      end;
    if Length(Points) < Count * 2 then
      Points := nil
    else
    begin
      X := Points[High(Points) - 1];
      Y := Points[High(Points)];
    end;
  end;

  function Widest(Axis: Integer): Double;
  var
    I: Integer;
  begin
    Result := 0;
    I := Axis;
    while I <= High(Path.Points) do
    begin
      Result := Max(Result, Path.Points[I]);
      Inc(I, 2);
    end;
  end;

begin
  Paths := Default(TPresetPaths);
  Guides := TGuides.Create(Width, Height);
  try
    Guides.Read(Node.Child('a:avLst'));
    Guides.Read(Node.Child('a:gdLst'));
    if Node.Child('a:pathLst') <> nil then
      for Item in Node.Child('a:pathLst').Items do
        if Item.Name = 'a:path' then
        begin
          Path.Clear;
          X := 0;
          Y := 0;
          StartX := 0;
          StartY := 0;
          for Step in Item.Items do
            case Step.Name of
              'a:moveTo':
                begin
                  ReadPoints(1);
                  if Points = nil then Continue;
                  StartX := X;
                  StartY := Y;
                  Path.M(X, Y);
                end;
              'a:lnTo':
                begin
                  ReadPoints(1);
                  if Points <> nil then
                    Path.L(X, Y);
                end;
              'a:quadBezTo':
                begin
                  ReadPoints(2);
                  if Points <> nil then
                    Path.Q(Points[0], Points[1], X, Y);
                end;
              'a:cubicBezTo':
                begin
                  ReadPoints(3);
                  if Points <> nil then
                    Path.C(Points[0], Points[1], Points[2], Points[3], X, Y);
                end;
              'a:arcTo':
                begin
                  RX := Guides.Value(Step.Attribute('wR', '0'));
                  RY := Guides.Value(Step.Attribute('hR', '0'));
                  From := Guides.Value(Step.Attribute('stAng', '0')) / 60000 * Pi / 180;
                  Sweep := Guides.Value(Step.Attribute('swAng', '0')) / 60000 * Pi / 180;
                  if Sweep = 0 then Continue;
                  Turns := EllipseAngle(From + Sweep, RX, RY);
                  From := EllipseAngle(From, RX, RY);
                  Turns := Turns - From;
                  Turns := Turns + 2 * Pi * Floor((Sweep - Turns) / (2 * Pi) + 0.5);
                  Size := Abs(Turns);
                  if Size > 2 * Pi then
                    Turns := Sign(Turns) * (2 * Pi + Size - 2 * Pi * Floor(Size / (2 * Pi)));
                  X := X - RX * Cos(From);
                  Y := Y - RY * Sin(From);
                  Path.Arc(X, Y, RX, RY, From * 180 / Pi, Turns * 180 / Pi);
                  X := X + RX * Cos(From + Turns);
                  Y := Y + RY * Sin(From + Turns);
                end;
              'a:close':
                begin
                  Path.Z;
                  X := StartX;
                  Y := StartY;
                end;
            end;
          if Path.IsEmpty then Continue;
          W := EmuOf(Item, 'w', 0);
          if W = 0 then
            W := Width;
          if W = 0 then
            W := Widest(0);
          if W = 0 then
            W := 1;
          H := EmuOf(Item, 'h', 0);
          if H = 0 then
            H := Height;
          if H = 0 then
            H := Widest(1);
          if H = 0 then
            H := 1;
          Path.Transform(1 / W, 1 / H, 0, 0);
          NoFill := Item.Attribute('fill') = 'none';
          case Item.Attribute('stroke') of
            '0', 'false', 'none': NoLine := True;
          else
            NoLine := False;
          end;
          if NoFill and NoLine then Continue;
          if NoFill then
            Paths.StrokePath.Append(Path)
          else if NoLine then
            Paths.FillPath.Append(Path)
          else
            Paths.Path.Append(Path);
        end;
  finally
    Guides.Free;
  end;
  Result := not (Paths.Path.IsEmpty and Paths.FillPath.IsEmpty and Paths.StrokePath.IsEmpty);
end;

{ TSlideReader }

constructor TSlideReader.Create(APackage: TWordPackage; ATheme: TSlideTheme;
  const APlace: TReadPlace; ATableStyles: TXmlNode);
begin
  inherited Create;
  FPackage := APackage;
  FTheme := ATheme;
  FPlace := APlace;
  FTableStyles := ATableStyles;
  FPrefix := 'p:';
end;

function TSlideReader.Tag(const AName: string): string;
begin
  Result := FPrefix + AName;
end;

procedure TSlideReader.ReadFrame(Item: TSlideItem; Frame: TXmlNode);
var
  Node: TXmlNode;
begin
  if Frame = nil then Exit;
  Node := Frame.Child('a:off');
  Item.X := EmuOf(Node, 'x', 0);
  Item.Y := EmuOf(Node, 'y', 0);
  Node := Frame.Child('a:ext');
  Item.HasFrame := Node <> nil;
  Item.Width := EmuOf(Node, 'cx', 0);
  Item.Height := EmuOf(Node, 'cy', 0);
  Item.Rotation := EmuOf(Frame, 'rot', 0) / 60000;
  Item.FlipH := IsTrue(Frame.Attribute('flipH'));
  Item.FlipV := IsTrue(Frame.Attribute('flipV'));
end;

procedure TSlideReader.ReadIdentity(Item: TSlideItem; Node: TXmlNode; const Holder: string);
var
  Place: TXmlNode;
begin
  Node := Node.Child(Tag(Holder));
  if Node = nil then Exit;
  Item.Id := AttributeAt(Node, Tag('cNvPr'), 'id');
  Item.Name := AttributeAt(Node, Tag('cNvPr'), 'name');
  Item.Description := AttributeAt(Node, Tag('cNvPr'), 'descr');
  Place := NodeAt(Node, 'p:nvPr/p:ph');
  if Place = nil then Exit;
  Item.Holder := Place.Attribute('type', 'body');
  Item.HolderIndex := Place.Attribute('idx');
end;

procedure TSlideReader.InheritFrame(Item: TSlideItem; Frame: TXmlNode);
var
  Layer: Integer;
  Holders: TSlideHolders;
  At: Integer;
begin
  if Item.HasFrame or (Item.Holder = '') then Exit;
  for Layer := 0 to 1 do
  begin
    if Layer = 0 then
      Holders := FPlace.Layout
    else
      Holders := FPlace.Master;
    At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htFrame);
    if At < 0 then Continue;
    Item.Width := Holders[At].Width;
    Item.Height := Holders[At].Height;
    if Frame = nil then
    begin
      Item.X := Holders[At].X;
      Item.Y := Holders[At].Y;
      Item.Rotation := Holders[At].Rotation;
      Item.FlipH := Holders[At].FlipH;
      Item.FlipV := Holders[At].FlipV;
    end;
    Exit;
  end;
end;

procedure TSlideReader.ReadGeometry(Item: TSlideItem; Look: TXmlNode);
var
  Node: TXmlNode;
begin
  if Look = nil then Exit;
  Node := Look.Child('a:prstGeom');
  if Node <> nil then
  begin
    Item.Preset := Node.Attribute('prst');
    Item.Adjusts := ReadAdjusts(Node.Child('a:avLst'));
  end;
  Node := Look.Child('a:custGeom');
  if Node <> nil then
    Item.HasCustom := ReadCustomShape(Node, Item.Width, Item.Height, Item.Custom);
end;

function TSlideReader.StyleStroke(Node: TXmlNode): TSlideStroke;
var
  Number: Integer;
  Color: TSlideColor;
begin
  Result := Default(TSlideStroke);
  Node := NodeAt(Node, Tag('style') + '/a:lnRef');
  Number := Round(EmuOf(Node, 'idx', 0));
  if Number <= 0 then Exit;
  Color := FTheme.ColorIn(Node);
  Result := FTheme.StyleStroke(Number, Color);
  if not Result.Given and (Color <> NoColor) then
  begin
    Result.Given := True;
    Result.Fill.Kind := fkSolid;
    Result.Fill.Color := Color;
    Result.Width := 12700;
  end;
end;

procedure TSlideReader.ReadLook(Item: TSlideItem; Node, Look: TXmlNode);
var
  Style, Effect: TXmlNode;
  Color: TSlideColor;
begin
  if Look <> nil then
  begin
    Item.Fill := FTheme.FillIn(Look, FPlace.Part, NoColor, FPlace.GroupFill);
    Item.Stroke := FTheme.StrokeIn(Look, FPlace.Part);
    Item.Shadow := FTheme.ShadowIn(Look);
    Item.Glow := FTheme.GlowIn(Look);
    Effect := NodeAt(Look, 'a:effectLst/a:reflection');
    if Effect <> nil then
    begin
      Item.Reflection.Given := True;
      Item.Reflection.Blur := EmuOf(Effect, 'blurRad', 0);
      Item.Reflection.StartAlpha := EmuOf(Effect, 'stA', 100000) / 100000;
      Item.Reflection.EndPos := EmuOf(Effect, 'endPos', 100000) / 100000;
      Item.Reflection.Distance := EmuOf(Effect, 'dist', 0);
    end;
    Item.SoftEdge := EmuOf(NodeAt(Look, 'a:effectLst/a:softEdge'), 'rad', 0);
  end;
  Style := Node.Child(Tag('style'));
  if Style = nil then Exit;
  if not Item.Fill.IsGiven and (EmuOf(Style.Child('a:fillRef'), 'idx', 0) > 0) then
  begin
    Color := FTheme.ColorIn(Style.Child('a:fillRef'));
    Item.Fill := FTheme.StyleFill(Round(EmuOf(Style.Child('a:fillRef'), 'idx', 0)), Color);
    if not Item.Fill.IsGiven and (Color <> NoColor) then
    begin
      Item.Fill.Kind := fkSolid;
      Item.Fill.Color := Color;
    end;
  end;
  if not Item.Stroke.Given then
    Item.Stroke := StyleStroke(Node);
  if (Item.Shadow.Color = NoColor) and (Item.Glow.Color = NoColor) then
  begin
    Effect := FTheme.StyleEffect(Round(EmuOf(Style.Child('a:effectRef'), 'idx', 0)));
    if Effect <> nil then
    begin
      Color := FTheme.ColorIn(Style.Child('a:effectRef'));
      Item.Shadow := FTheme.ShadowIn(Effect, Color);
      Item.Glow := FTheme.GlowIn(Effect, Color);
    end;
  end;
end;

procedure TSlideReader.ReadShape(Item: TSlideItem; Node: TXmlNode);
var
  Look, Text: TXmlNode;
  Layers: array of TSlideStyle;
  Holders: TSlideHolders;
  Insets: TSlideRect;
  Layer, At, P, R: Integer;
  FontColor: TSlideColor;

  procedure AddLayer(const Style: TSlideStyle);
  begin
    if not Style.Given then Exit;
    SetLength(Layers, Length(Layers) + 1);
    Layers[High(Layers)] := Style;
  end;

  function Styled(Color: TSlideColor): TSlideStyle;
  var
    I: Integer;
  begin
    Result := Default(TSlideStyle);
    Result.Given := True;
    for I := 0 to 8 do
    begin
      Result.Levels[I].Clear;
      Result.Levels[I].Given := True;
      Result.Levels[I].Color := Color;
    end;
  end;

  procedure TakeInset(var Value: Double; Inherited_: Double);
  begin
    if Value = Unset then
      Value := Inherited_;
  end;

begin
  Item.Kind := ikShape;
  ReadIdentity(Item, Node, 'nvSpPr');
  Look := Node.Child(Tag('spPr'));
  ReadFrame(Item, NodeAt(Look, 'a:xfrm'));
  InheritFrame(Item, NodeAt(Look, 'a:xfrm'));
  ReadGeometry(Item, Look);
  ReadLook(Item, Node, Look);
  Item.UseBack := IsTrue(Node.Attribute('useBgFill')) and not Item.Fill.IsDrawn;
  if not Item.Fill.IsGiven and (Item.Holder <> '') then
    for Layer := 0 to 1 do
    begin
      if Layer = 0 then
        Holders := FPlace.Layout
      else
        Holders := FPlace.Master;
      At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htLook);
      if (At < 0) or (Holders[At].FillNode = nil) then Continue;
      Item.Fill := FTheme.FillIn(Holders[At].FillNode, FPlace.Part);
      Break;
    end;
  Item.IsTextBox := IsTrue(AttributeAt(Node, Tag('nvSpPr') + '/' + Tag('cNvSpPr'), 'txBox'));
  Item.NoGeometry := (Item.Preset = '') and not Item.HasCustom and (Item.Holder = '');
  Text := Node.Child(Tag('txBody'));
  if Text = nil then Exit;
  Layers := nil;
  FontColor := FTheme.ColorIn(NodeAt(Node, Tag('style') + '/a:fontRef'));
  if FontColor <> NoColor then
    AddLayer(Styled(FontColor));
  Insets.Left := Unset;
  Insets.Top := Unset;
  Insets.Right := Unset;
  Insets.Bottom := Unset;
  if Item.Holder = '' then
    AddLayer(FPlace.Usual)
  else
  begin
    for Layer := 0 to 1 do
    begin
      if Layer = 0 then
        Holders := FPlace.Layout
      else
        Holders := FPlace.Master;
      At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htStyle);
      if At >= 0 then
        AddLayer(Holders[At].Style);
      At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htInsets);
      if At >= 0 then
      begin
        TakeInset(Insets.Left, Holders[At].Insets.Left);
        TakeInset(Insets.Top, Holders[At].Insets.Top);
        TakeInset(Insets.Right, Holders[At].Insets.Right);
        TakeInset(Insets.Bottom, Holders[At].Insets.Bottom);
      end;
    end;
    if IsTitleKind(Item.Holder) then
      AddLayer(FPlace.Title)
    else if IsBodyKind(Item.Holder) then
      AddLayer(FPlace.Body)
    else
      AddLayer(FPlace.Other);
  end;
  Item.Body := ReadBody(Text, Layers, Insets);
  if Item.Holder <> '' then
    for Layer := 0 to 1 do
    begin
      if Layer = 0 then
        Holders := FPlace.Layout
      else
        Holders := FPlace.Master;
      At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htAnchor);
      if (Item.Body.Anchor = '') and (At >= 0) then
        Item.Body.Anchor := Holders[At].Anchor;
      At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htAnchorCenter);
      if not NodeAt(Text, 'a:bodyPr').Has('anchorCtr') and (At >= 0) then
      begin
        Item.Body.AnchorCenter := Holders[At].AnchorCenter = tsYes;
        Break;
      end;
    end;
  if FontColor <> NoColor then
    for P := 0 to High(Item.Body.Paragraphs) do
      for R := 0 to High(Item.Body.Paragraphs[P].Runs) do
        if Item.Body.Paragraphs[P].Runs[R].Color = NoColor then
          Item.Body.Paragraphs[P].Runs[R].Color := FontColor;
end;

procedure TSlideReader.ReadConnector(Item: TSlideItem; Node: TXmlNode);
var
  Look, Ends: TXmlNode;
  Style: TSlideStroke;
  Fallback: TSlideColor;
begin
  Item.Kind := ikShape;
  Item.IsConnector := True;
  ReadIdentity(Item, Node, 'nvCxnSpPr');
  Look := Node.Child(Tag('spPr'));
  ReadFrame(Item, NodeAt(Look, 'a:xfrm'));
  ReadGeometry(Item, Look);
  if Item.Preset = '' then
    Item.Preset := 'line';
  ReadLook(Item, Node, Look);
  Item.Fill := Default(TSlideFill);
  Item.Fill.Kind := fkNone;
  Style := StyleStroke(Node);
  Fallback := NoColor;
  if Style.Fill.Kind = fkSolid then
    Fallback := Style.Fill.Color;
  if Fallback = NoColor then
    Fallback := FTheme.Scheme('dk1');
  if Fallback = NoColor then
    Fallback := $FF000000;
  if NodeAt(Look, 'a:ln') <> nil then
    Item.Stroke := FTheme.StrokeIn(Look, FPlace.Part, NoColor, Fallback)
  else
    Item.Stroke := Style;
  if not Item.Stroke.Given then
  begin
    Item.Stroke.Given := True;
    Item.Stroke.Fill.Kind := fkSolid;
    Item.Stroke.Fill.Color := Fallback;
    Item.Stroke.Width := 12700;
  end;
  Ends := NodeAt(Node, Tag('nvCxnSpPr') + '/' + Tag('cNvCxnSpPr'));
  Item.StartShape := Round(EmuOf(NodeAt(Ends, 'a:stCxn'), 'id', -1));
  Item.StartSite := Round(EmuOf(NodeAt(Ends, 'a:stCxn'), 'idx', 0));
  Item.EndShape := Round(EmuOf(NodeAt(Ends, 'a:endCxn'), 'id', -1));
  Item.EndSite := Round(EmuOf(NodeAt(Ends, 'a:endCxn'), 'idx', 0));
end;

function TSlideReader.MediaOf(Blip: TXmlNode): string;
var
  Item, Inner: TXmlNode;
begin
  Result := '';
  if Blip = nil then Exit;
  if Blip.Attribute('r:embed') <> '' then
    Result := FPackage.Target(FPlace.Part, Blip.Attribute('r:embed'));
  if (Result <> '') or (Blip.Child('a:extLst') = nil) then Exit;
  { Drawings with vectors have their number in an extension. }
  for Item in Blip.Child('a:extLst').Items do
    for Inner in Item.Items do
      if (Copy(Inner.Name, Pos(':', Inner.Name) + 1, MaxInt) = 'svgBlip') and
        (Inner.Attribute('r:embed') <> '') then
        Exit(FPackage.Target(FPlace.Part, Inner.Attribute('r:embed')));
end;

procedure TSlideReader.ReadPicture(Item: TSlideItem; Node: TXmlNode);
var
  Look, Blip, Place, Ext, Inner: TXmlNode;
  Holders: TSlideHolders;
  Layer, At: Integer;
begin
  Item.Kind := ikPicture;
  ReadIdentity(Item, Node, 'nvPicPr');
  Look := Node.Child(Tag('spPr'));
  ReadFrame(Item, NodeAt(Look, 'a:xfrm'));
  InheritFrame(Item, NodeAt(Look, 'a:xfrm'));
  ReadGeometry(Item, Look);
  if (Item.Preset = '') and not Item.HasCustom and (Item.Holder <> '') then
    for Layer := 0 to 1 do
    begin
      if Layer = 0 then
        Holders := FPlace.Layout
      else
        Holders := FPlace.Master;
      At := FindHolder(Holders, Item.Holder, Item.HolderIndex, htLook);
      if (At < 0) or (Holders[At].Preset = '') then Continue;
      Item.Preset := Holders[At].Preset;
      Item.Adjusts := Holders[At].Adjusts;
      Break;
    end;
  if Look <> nil then
    ReadLook(Item, Node, Look);
  Blip := NodeAt(Node, Tag('blipFill') + '/a:blip');
  Item.Media := MediaOf(Blip);
  Place := NodeAt(Node, Tag('blipFill') + '/a:srcRect');
  Item.Crop.Left := EmuOf(Place, 'l', 0) / 100000;
  Item.Crop.Top := EmuOf(Place, 't', 0) / 100000;
  Item.Crop.Right := EmuOf(Place, 'r', 0) / 100000;
  Item.Crop.Bottom := EmuOf(Place, 'b', 0) / 100000;
  Item.Opacity := EnsureRange(EmuOf(NodeAt(Blip, 'a:alphaModFix'), 'amt', 100000) / 100000, 0, 1);
  Place := NodeAt(Node, Tag('nvPicPr') + '/p:nvPr');
  if Place = nil then Exit;
  if Place.Child('a:videoFile') <> nil then
    Item.Player := 'video'
  else if (Place.Child('a:audioFile') <> nil) or (Place.Child('a:wavAudioFile') <> nil) then
    Item.Player := 'audio'
  else if Place.Child('p:extLst') <> nil then
    for Ext in Place.Child('p:extLst').Items do
    begin
      Inner := Ext.Child('p14:media');
      if Inner <> nil then
        case LowerCase(ExtractFileExt(FPackage.Target(FPlace.Part, Inner.Attribute('r:embed')))) of
          '': ;
          '.mp3', '.wav', '.m4a', '.aac', '.ogg', '.flac', '.wma': Item.Player := 'audio';
        else
          Item.Player := 'video';
        end;
    end;
end;

procedure TSlideReader.ReadGroup(Item: TSlideItem; Node: TXmlNode; Depth: Integer);
var
  Look, Frame, Box: TXmlNode;
  Outer, Fill: TSlideFill;
  Child: TSlideItem;
  I: Integer;
begin
  Item.Kind := ikGroup;
  ReadIdentity(Item, Node, 'nvGrpSpPr');
  Look := Node.Child(Tag('grpSpPr'));
  Frame := NodeAt(Look, 'a:xfrm');
  ReadFrame(Item, Frame);
  Item.ChildX := Item.X;
  Item.ChildY := Item.Y;
  Item.ChildWidth := Item.Width;
  Item.ChildHeight := Item.Height;
  if Frame <> nil then
  begin
    Box := Frame.Child('a:chOff');
    if (Box <> nil) or (Frame.Child('a:chExt') <> nil) then
    begin
      Item.ChildX := EmuOf(Box, 'x', 0);
      Item.ChildY := EmuOf(Box, 'y', 0);
      Box := Frame.Child('a:chExt');
      if EmuOf(Box, 'cx', 0) <> 0 then
        Item.ChildWidth := EmuOf(Box, 'cx', 0);
      if EmuOf(Box, 'cy', 0) <> 0 then
        Item.ChildHeight := EmuOf(Box, 'cy', 0);
    end;
  end;
  Item.FChildren := TObjectList.Create(True);
  if Depth >= MaxGroupDepth then Exit;
  Outer := FPlace.GroupFill;
  if (Look <> nil) and (Look.Child('a:grpFill') = nil) then
  begin
    Fill := FTheme.FillIn(Look, FPlace.Part);
    if Fill.IsGiven then
      FPlace.GroupFill := Fill;
  end;
  for I := 0 to High(Node.Items) do
    if IsItemName(Node.Items[I].Name) or (Node.Items[I].Name = Tag('sp')) then
    begin
      Child := ReadItem(Node.Items[I], PathWith(Item.Path, I), Depth + 1);
      if Child <> nil then
        Item.FChildren.Add(Child);
    end;
  FPlace.GroupFill := Outer;
end;

{ Tables }

procedure TSlideReader.ReadTable(Item: TSlideItem; Table: TXmlNode);
const
  EdgeNames: array[TTableEdge] of string = ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB');
var
  Node, CellNode, Look, Line: TXmlNode;
  Style: TTableStyle;
  Flag: TTableFlag;
  HasLines: Boolean;
  Row, I: Integer;
  Columns: TNodePath;
  Cell: TSlideCell;
  Part: TTablePart;
  Edges: TTableEdges;
  Edge: TTableEdge;
  Layers: array of TSlideStyle;
  Insets: TSlideRect;

  function PartStyle: TSlideStyle;
  var
    Level: Integer;
  begin
    Result := Default(TSlideStyle);
    Result.Given := True;
    for Level := 0 to 8 do
    begin
      Result.Levels[Level].Clear;
      Result.Levels[Level].Given := True;
      if Part.Bold then
        Result.Levels[Level].Bold := tsYes;
      Result.Levels[Level].Color := Part.Color;
      if Part.FontRef <> '' then
      begin
        Result.Levels[Level].Latin := FTheme.Font('+' + Part.FontRef + '-lt');
        Result.Levels[Level].EastAsian := FTheme.Font('+' + Part.FontRef + '-ea');
        if Result.Levels[Level].EastAsian <> '' then
          Result.Levels[Level].EastAsianRef := '+' + Part.FontRef + '-ea';
        Result.Levels[Level].Complex := FTheme.Font('+' + Part.FontRef + '-cs');
      end;
      if Part.Latin <> '' then
        Result.Levels[Level].Latin := Part.Latin;
      if Part.EastAsian <> '' then
      begin
        Result.Levels[Level].EastAsian := Part.EastAsian;
        Result.Levels[Level].EastAsianRef := '';
      end;
      if Part.Complex <> '' then
        Result.Levels[Level].Complex := Part.Complex;
    end;
  end;

begin
  Item.Kind := ikTable;
  Look := Table.Child('a:tblPr');
  if Look <> nil then
  begin
    if Look.Child('a:tableStyleId') <> nil then
      Item.TableStyleId := Look.Child('a:tableStyleId').Text;
    for Flag := Low(TTableFlag) to High(TTableFlag) do
      if IsTrue(Look.Attribute(FlagNames[Flag])) then
        Include(Item.TableFlags, Flag);
    Item.RightToLeft := IsTrue(Look.Attribute('rtl'));
  end;
  if Table.Child('a:tblGrid') <> nil then
    for Node in Table.Child('a:tblGrid').Items do
      if Node.Name = 'a:gridCol' then
      begin
        SetLength(Item.ColumnWidths, Length(Item.ColumnWidths) + 1);
        Item.ColumnWidths[High(Item.ColumnWidths)] := EmuOf(Node, 'w', 0);
      end;
  HasLines := False;
  for Node in Table.Items do
    if Node.Name = 'a:tr' then
    begin
      Row := Length(Item.Rows);
      SetLength(Item.Rows, Row + 1);
      SetLength(Item.RowHeights, Row + 1);
      Item.RowHeights[Row] := EmuOf(Node, 'h', 0);
      for CellNode in Node.Items do
        if CellNode.Name = 'a:tc' then
        begin
          Cell := Default(TSlideCell);
          Cell.Node := CellNode;
          Cell.ColSpan := Max(1, Round(EmuOf(CellNode, 'gridSpan', 1)));
          Cell.RowSpan := Max(1, Round(EmuOf(CellNode, 'rowSpan', 1)));
          Cell.Merged := IsTrue(CellNode.Attribute('hMerge')) or
            IsTrue(CellNode.Attribute('vMerge'));
          for Edge := Low(TTableEdge) to High(TTableEdge) do
            HasLines := HasLines or (NodeAt(CellNode, 'a:tcPr/' + EdgeNames[Edge]) <> nil);
          SetLength(Item.Rows[Row], Length(Item.Rows[Row]) + 1);
          Item.Rows[Row][High(Item.Rows[Row])] := Cell;
        end;
    end;
  if (Item.TableStyleId <> '') or HasLines then
    Style := FindTableStyle(Item.TableStyleId, FTableStyles, FTheme)
  else
    Style := FindTableStyle(NoStyleGrid, FTableStyles, FTheme);
  Item.TableBack := Style.Back;
  for Row := 0 to High(Item.Rows) do
  begin
    Columns := ColumnsOfRow(Item.Rows[Row]);
    for I := 0 to High(Item.Rows[Row]) do
    begin
      Cell := Item.Rows[Row][I];
      Cell.Col := Columns[I];
      Part := CellPart(Style, Item.TableFlags, Row, Cell.Col, Length(Item.Rows),
        Length(Item.ColumnWidths));
      Edges := CellEdges(Style, Item.TableFlags, Row, Cell.Col, Length(Item.Rows),
        Length(Item.ColumnWidths));
      Look := Cell.Node.Child('a:tcPr');
      if Cell.Node.Child('a:txBody') <> nil then
      begin
        Layers := nil;
        if Part.Given then
        begin
          SetLength(Layers, 1);
          Layers[0] := PartStyle;
        end;
        if FPlace.Usual.Given then
        begin
          SetLength(Layers, Length(Layers) + 1);
          Layers[High(Layers)] := FPlace.Usual;
        end;
        Insets.Left := EmuOf(Look, 'marL', 91440);
        Insets.Right := EmuOf(Look, 'marR', 91440);
        Insets.Top := EmuOf(Look, 'marT', 45720);
        Insets.Bottom := EmuOf(Look, 'marB', 45720);
        Cell.Body := ReadBody(Cell.Node.Child('a:txBody'), Layers, Insets);
        Cell.Body.Insets := Insets;
        if (Look <> nil) and Look.Has('anchor') then
          Cell.Body.Anchor := Look.Attribute('anchor');
      end;
      if Look <> nil then
        Cell.Fill := FTheme.FillIn(Look, FPlace.Part);
      if not Cell.Fill.IsGiven then
        Cell.Fill := Part.Fill;
      for Edge := Low(TTableEdge) to High(TTableEdge) do
      begin
        Line := NodeAt(Look, EdgeNames[Edge]);
        if (Line <> nil) and ((Line.Attribute('w') <> '0') or (Line.Child('a:noFill') <> nil)) then
          Cell.Edges[Edge] := FTheme.StrokeOf(Line, FPlace.Part);
        { A line of the style also stands where the cell says that there is none. PowerPoint does
          not do so, but the original does. }
        if not Cell.Edges[Edge].IsDrawn then
          Cell.Edges[Edge] := Edges[Edge];
      end;
      Item.Rows[Row][I] := Cell;
    end;
  end;
end;

{ A diagram comes with a drawing of itself in another part. }
procedure TSlideReader.ReadDiagram(Item: TSlideItem; Data: TXmlNode);
var
  DataPart, Drawing: string;
  Root, Tree, Node: TXmlNode;
  Relation: TWordRelation;
  Place: TReadPlace;
  Child: TSlideItem;
  I: Integer;
  RightMost, BottomMost, Turn, HalfW, HalfH: Double;
begin
  DataPart := FPackage.Target(FPlace.Part, AttributeAt(Data, 'dgm:relIds', 'r:dm'));
  if DataPart = '' then Exit;
  Root := FPackage.Root(DataPart);
  Drawing := '';
  if NodeAt(Root, 'dgm:extLst') <> nil then
    for Node in Root.Child('dgm:extLst').Items do
      if AttributeAt(Node, 'dsp:dataModelExt', 'relId') <> '' then
        Drawing := FPackage.Target(FPlace.Part, AttributeAt(Node, 'dsp:dataModelExt', 'relId'));
  if Drawing = '' then
    for Relation in FPackage.RelationsFrom(FPlace.Part) do
      if (Copy(Relation.Kind, Length(Relation.Kind) - 13, 14) = 'diagramDrawing') then
        Drawing := FPackage.Target(FPlace.Part, Relation.Id);
  if Drawing = '' then Exit;
  Tree := NodeAt(FPackage.Root(Drawing), 'dsp:spTree');
  if Tree = nil then Exit;
  Place := FPlace;
  FPlace := Default(TReadPlace);
  FPlace.Part := Drawing;
  FPrefix := 'dsp:';
  Item.FChildren := TObjectList.Create(True);
  RightMost := 0;
  BottomMost := 0;
  try
    for I := 0 to High(Tree.Items) do
      if Tree.Items[I].Name = 'dsp:sp' then
      begin
        Child := TSlideItem.Create;
        Item.FChildren.Add(Child);
        Child.Path := Item.Path;
        Child.Outer := Tree.Items[I];
        Child.Node := Tree.Items[I];
        ReadShape(Child, Tree.Items[I]);
        Node := Tree.Items[I].Child('dsp:txXfrm');
        if (Node <> nil) and (Child.Body.Node <> nil) then
        begin
          { The text has a place of its own. }
          Item.FChildren.Add(TSlideItem.Create);
          with TSlideItem(Item.FChildren.Last) do
          begin
            Kind := ikShape;
            Path := Item.Path;
            Outer := Tree.Items[I];
            Node := Outer;
            Preset := 'rect';
            Fill.Kind := fkNone;
            Body := Child.Body;
          end;
          Turn := Child.Rotation;
          Child.Body := Default(TSlideBody);
          Child := TSlideItem(Item.FChildren.Last);
          ReadFrame(Child, Node);
          Child.Rotation := Child.Rotation + Turn;
        end;
        Turn := Child.Rotation * Pi / 180;
        HalfW := Abs(Child.Width / 2 * Cos(Turn)) + Abs(Child.Height / 2 * Sin(Turn));
        HalfH := Abs(Child.Width / 2 * Sin(Turn)) + Abs(Child.Height / 2 * Cos(Turn));
        RightMost := Max(RightMost, Child.X + Child.Width / 2 + HalfW);
        BottomMost := Max(BottomMost, Child.Y + Child.Height / 2 + HalfH);
      end;
  finally
    FPrefix := 'p:';
    FPlace := Place;
  end;
  if Item.FChildren.Count = 0 then
  begin
    FreeAndNil(Item.FChildren);
    Exit;
  end;
  Item.ChildX := 0;
  Item.ChildY := 0;
  Item.ChildWidth := Item.Width;
  Item.ChildHeight := Item.Height;
  { The drawing is older than the frame when it is far bigger. }
  if RightMost > Item.Width * 1.2 then
    Item.ChildWidth := RightMost;
  if BottomMost > Item.Height * 1.2 then
    Item.ChildHeight := BottomMost;
end;

function FindPicture(Node: TXmlNode; Depth: Integer): TXmlNode;
var
  Item: TXmlNode;
begin
  Result := nil;
  if (Node = nil) or (Depth > 6) then Exit;
  Result := Node.Child('p:pic');
  if Result <> nil then Exit;
  for Item in Node.Items do
    if Item.Name <> '' then
    begin
      Result := FindPicture(Item, Depth + 1);
      if Result <> nil then Exit;
    end;
end;

procedure TSlideReader.ReadGraphicFrame(Item: TSlideItem; Node: TXmlNode);
var
  Data, Picture: TXmlNode;
  Address: string;
  Preview: TSlideItem;
begin
  Item.Kind := ikFrame;
  Item.FrameKind := 'unknown';
  ReadIdentity(Item, Node, 'nvGraphicFramePr');
  ReadFrame(Item, Node.Child('p:xfrm'));
  Data := NodeAt(Node, 'a:graphic/a:graphicData');
  if Data = nil then Exit;
  Address := Data.Attribute('uri');
  if Pos('/table', Address) > 0 then
  begin
    Item.FrameKind := 'table';
    if (Data.Child('a:tbl') <> nil) and (NodeAt(Data, 'a:tbl/a:tblGrid/a:gridCol') <> nil) and
      (NodeAt(Data, 'a:tbl/a:tr') <> nil) then
      ReadTable(Item, Data.Child('a:tbl'));
  end
  else if Pos('/chart', Address) > 0 then
  begin
    Item.FrameKind := 'chart';
    if Data.Child('c:chart') <> nil then
      Item.ChartPart := FPackage.Target(FPlace.Part, AttributeAt(Data, 'c:chart', 'r:id'));
    if Item.ChartPart <> '' then
      Item.Kind := ikChart;
  end
  else if (Pos('/diagram', Address) > 0) or (Pos('SmartArt', Address) > 0) then
  begin
    Item.FrameKind := 'smartart';
    ReadDiagram(Item, Data);
  end
  else if Pos('/ole', Address) > 0 then
  begin
    Item.FrameKind := 'ole';
    Picture := FindPicture(Data, 0);
    if AttributeAt(Picture, 'p:blipFill/a:blip', 'r:embed') = '' then Exit;
    Preview := TSlideItem.Create;
    try
      ReadPicture(Preview, Picture);
      Item.Media := Preview.Media;
      Item.Crop := Preview.Crop;
      Item.Fill := Preview.Fill;
      Item.Opacity := Preview.Opacity;
    finally
      Preview.Free;
    end;
  end;
end;

function TSlideReader.ReadItem(Node: TXmlNode; const Path: TNodePath; Depth: Integer): TSlideItem;
var
  Choice, Inner: TXmlNode;
  Id: TXmlNode;
begin
  Result := nil;
  Inc(FCount);
  if FCount > MaxSlideItems then Exit;
  Result := TSlideItem.Create;
  try
    Result.Outer := Node;
    Result.Node := Node;
    Result.Path := Path;
    Id := IdentityOf(Node);
    if Id <> nil then
    begin
      Result.Id := Id.Attribute('id');
      Result.Name := Id.Attribute('name');
    end;
    if IsHiddenItem(Node) then
    begin
      ReadFrame(Result, FrameNodeOf(Node));
      Result.Kind := ikHidden;
      Exit;
    end;
    case Node.Name of
      'p:sp': ReadShape(Result, Node);
      'p:pic': ReadPicture(Result, Node);
      'p:grpSp': ReadGroup(Result, Node, Depth);
      'p:graphicFrame': ReadGraphicFrame(Result, Node);
      'p:cxnSp': ReadConnector(Result, Node);
      'mc:AlternateContent':
        begin
          for Choice in Node.Items do
            if (Choice.Name = 'mc:Choice') and (Choice.Child('p:graphicFrame') <> nil) then
            begin
              Inner := Choice.Child('p:graphicFrame');
              Result.Node := Inner;
              ReadGraphicFrame(Result, Inner);
              if Result.Kind <> ikFrame then Exit;
            end;
          Inner := Node.Child('mc:Fallback');
          if (Inner <> nil) and (Inner.Child('p:pic') <> nil) then
          begin
            Result.Node := Inner.Child('p:pic');
            ReadPicture(Result, Result.Node);
          end
          else if (Inner <> nil) and (Inner.Child('p:sp') <> nil) then
          begin
            Result.Node := Inner.Child('p:sp');
            ReadShape(Result, Result.Node);
          end
          else
            Result.Kind := ikHidden;
        end;
    else
      Result.Kind := ikFrame;
      Result.FrameKind := 'unknown';
    end;
  except
    Result.Free;
    raise;
  end;
end;

procedure TSlideReader.ReadItems(Root: TXmlNode; Items: TSlideItems);
var
  Tree, CommonData: TXmlNode;
  Path: TNodePath;
  Item: TSlideItem;
  I: Integer;
begin
  CommonData := NodeAt(Root, 'p:cSld');
  Tree := NodeAt(CommonData, 'p:spTree');
  if Tree = nil then Exit;
  Path := PathWith(PathWith(nil, Root.IndexOf(CommonData)), CommonData.IndexOf(Tree));
  FCount := 0;
  for I := 0 to High(Tree.Items) do
    if IsItemName(Tree.Items[I].Name) then
    begin
      Item := ReadItem(Tree.Items[I], PathWith(Path, I), 0);
      if Item <> nil then
        Items.Add(Item);
    end;
end;

function TSlideReader.ReadBackground(Root: TXmlNode): TSlideFill;
var
  Node: TXmlNode;
  Color: TSlideColor;
begin
  Result := Default(TSlideFill);
  Node := NodeAt(Root, 'p:cSld/p:bg');
  if Node = nil then Exit;
  if Node.Child('p:bgPr') <> nil then
    Exit(FTheme.FillIn(Node.Child('p:bgPr'), FPlace.Part));
  Node := Node.Child('p:bgRef');
  if Node = nil then Exit;
  Color := FTheme.ColorIn(Node);
  if EmuOf(Node, 'idx', 0) >= 1 then
    Result := FTheme.StyleFill(Round(EmuOf(Node, 'idx', 0)), Color);
  if not Result.IsGiven and (Color <> NoColor) then
  begin
    Result.Kind := fkSolid;
    Result.Color := Color;
  end;
end;

{ Text }

function TSlideReader.ReadBody(Node: TXmlNode; const Layers: array of TSlideStyle;
  const Insets: TSlideRect): TSlideBody;
var
  Look, Item: TXmlNode;
  All: array of TSlideStyle;
  Own: TSlideStyle;
  I: Integer;

  function Inset(const Name: string; Given, Default: Double): Double;
  begin
    if Given = Unset then
      Given := Default;
    Result := EmuOf(Look, Name, Given);
  end;

  function Ratio(const Name: string): Double;
  begin
    Result := PartOf(AttributeAt(Look, 'a:normAutofit', Name), 0);
    if Result < 0 then
      Result := 0;
  end;

begin
  Result := Default(TSlideBody);
  Result.Node := Node;
  Result.Wrap := True;
  Result.Columns := 1;
  Result.Autofit := 'none';
  Look := Node.Child('a:bodyPr');
  Result.Insets.Left := Inset('lIns', Insets.Left, 91440);
  Result.Insets.Top := Inset('tIns', Insets.Top, 45720);
  Result.Insets.Right := Inset('rIns', Insets.Right, 91440);
  Result.Insets.Bottom := Inset('bIns', Insets.Bottom, 45720);
  if Look <> nil then
  begin
    Result.Anchor := Look.Attribute('anchor');
    if (Result.Anchor <> 't') and (Result.Anchor <> 'ctr') and (Result.Anchor <> 'b') then
      Result.Anchor := '';
    Result.AnchorCenter := IsTrue(Look.Attribute('anchorCtr'));
    Result.Wrap := Look.Attribute('wrap') <> 'none';
    if Look.Child('a:normAutofit') <> nil then
      Result.Autofit := 'shrink'
    else if Look.Child('a:spAutoFit') <> nil then
      Result.Autofit := 'resize';
    Result.FontScale := Ratio('fontScale');
    Result.LineReduction := Ratio('lnSpcReduction');
    case Look.Attribute('vert') of
      'eaVert', 'vert', 'vert270', 'wordArtVert': Result.Vertical := Look.Attribute('vert');
    end;
    Result.Columns := EnsureRange(Round(EmuOf(Look, 'numCol', 1)), 1, 16);
    if Result.Columns > 1 then
      Result.ColumnGap := EmuOf(Look, 'spcCol', 0);
  end;
  All := nil;
  Own := FTheme.ReadStyle(Node.Child('a:lstStyle'), FPlace.Part);
  if Own.Given then
  begin
    SetLength(All, 1);
    All[0] := Own;
  end;
  for I := 0 to High(Layers) do
  begin
    SetLength(All, Length(All) + 1);
    All[High(All)] := Layers[I];
  end;
  for Item in Node.Items do
    if Item.Name = 'a:p' then
    begin
      SetLength(Result.Paragraphs, Length(Result.Paragraphs) + 1);
      Result.Paragraphs[High(Result.Paragraphs)] := ReadParagraph(Item, All);
    end;
end;

{ The letters in a formula. What old programs show counts first. }
function RawLetters(Node: TXmlNode): string;

  function Collect(Item: TXmlNode): string;
  var
    Inner: TXmlNode;
  begin
    if (Item.Name = 'a:t') or (Item.Name = 'm:t') then
      Exit(LettersOf(Item));
    Result := '';
    for Inner in Item.Items do
      if Inner.Name <> '' then
        Result := Result + Collect(Inner);
  end;

begin
  Result := '';
  if Node.Child('mc:Fallback') <> nil then
    Result := Collect(Node.Child('mc:Fallback'));
  if Result = '' then
    Result := Collect(Node);
end;

function TSlideReader.ReadParagraph(Node: TXmlNode;
  const Layers: array of TSlideStyle): TSlideParagraph;
var
  Look, Item: TXmlNode;
  Inherited_, RunLook, Own: TSlideTextLook;
  I, J: Integer;
  Run: TSlideRun;
  HasLetters: Boolean;
  Tab: TSlideTab;
  Bullet: TSlideBullet;

  procedure Add(const Value: TSlideRun);
  begin
    SetLength(Result.Runs, Length(Result.Runs) + 1);
    Result.Runs[High(Result.Runs)] := Value;
    HasLetters := HasLetters or (Value.Text <> '') or (Value.Field <> '') or Value.IsRaw;
  end;

begin
  Result := Default(TSlideParagraph);
  Result.Node := Node;
  Look := Node.Child('a:pPr');
  if Look <> nil then
    Result.Level := EnsureRange(Round(EmuOf(Look, 'lvl', 0)), 0, 8);
  Inherited_.Clear;
  for I := 0 to High(Layers) do
    if Layers[I].Given then
      if Layers[I].Levels[Result.Level].Given then
        Inherited_.Inherit(Layers[I].Levels[Result.Level])
      else
        Inherited_.Inherit(Layers[I].Levels[0]);
  { What the paragraph says about its letters }
  RunLook.Clear;
  if NodeAt(Look, 'a:defRPr') <> nil then
  begin
    FTheme.ReadRunLook(Look.Child('a:defRPr'), NoColor, RunLook);
    RunLook.Given := True;
  end;
  RunLook.Inherit(Inherited_);
  HasLetters := False;
  for Item in Node.Items do
    case Item.Name of
      'a:r', 'a:fld':
        begin
          Run := ReadRun(Item, RunLook);
          if Item.Name = 'a:fld' then
            Run.Field := Item.Attribute('type');
          Add(Run);
        end;
      'a:br':
        begin
          Run := ReadRun(Item, RunLook);
          Run.Text := #10;
          Add(Run);
        end;
      'mc:AlternateContent', 'a14:m':
        begin
          Run := ReadRun(Item, RunLook);
          Run.Text := RawLetters(Item);
          Run.IsRaw := True;
          Add(Run);
        end;
      'a:endParaRPr':
        if not HasLetters then
        begin
          Result.Runs := nil;
          Run := ReadRun(Item, RunLook);
          Run.Text := '';
          Run.IsMark := True;
          Add(Run);
        end;
    end;
  { What it says about itself }
  Own := FTheme.ReadLevel(Look, FPlace.Part);
  Own.Inherit(Inherited_);
  if (Look <> nil) and (Look.Child('a:lnSpc') <> nil) then
    ReadSpacing(Look.Child('a:lnSpc'), Own.LinePoints, Own.LinePercent);
  Bullet := ReadBullet(FTheme, Look, FPlace.Part);
  if (Bullet.Kind = bkUnset) and (Look <> nil) and (Own.Bullet.Kind > bkNone) then
  begin
    if Look.Child('a:buFontTx') <> nil then
      Own.Bullet.Font := '';
    if Look.Child('a:buSzTx') <> nil then
    begin
      Own.Bullet.Percent := 0;
      Own.Bullet.Points := 0;
    end;
    if Look.Child('a:buClrTx') <> nil then
      Own.Bullet.Color := NoColor;
  end;
  Result.Look := Own;
  Result.Look.Size := RunLook.Size;
  Result.Look.Color := RunLook.Color;
  Result.Look.Bold := RunLook.Bold;
  Result.Look.Italic := RunLook.Italic;
  Result.Look.Latin := RunLook.Latin;
  Result.Look.EastAsian := RunLook.EastAsian;
  Result.TabSize := 0;
  if Look = nil then Exit;
  Result.RightToLeft := IsTrue(Look.Attribute('rtl'));
  Result.MarginRight := EmuOf(Look, 'marR', 0);
  Result.TabSize := EmuOf(Look, 'defTabSz', 0);
  if Look.Child('a:tabLst') = nil then Exit;
  for Item in Look.Child('a:tabLst').Items do
    if (Item.Name = 'a:tab') and Item.Has('pos') then
    begin
      Tab.Pos := EmuOf(Item, 'pos', 0);
      Tab.Align := Item.Attribute('algn');
      I := Length(Result.Tabs);
      SetLength(Result.Tabs, I + 1);
      J := I;
      while (J > 0) and (Result.Tabs[J - 1].Pos > Tab.Pos) do
      begin
        Result.Tabs[J] := Result.Tabs[J - 1];
        Dec(J);
      end;
      Result.Tabs[J] := Tab;
    end;
end;

type
  TLetterSet = (lsLatin, lsEastAsian, lsComplex);

{ The kind of letters that decides which font a run takes }
procedure LooksOf(const Text: string; out HasEastAsian, HasComplex, HasKana, HasHangul, HasHan,
  OnlySymbols: Boolean);
var
  At: Integer;
  Code: LongWord;
  Count: Integer;
begin
  HasEastAsian := False;
  HasComplex := False;
  HasKana := False;
  HasHangul := False;
  HasHan := False;
  OnlySymbols := True;
  Count := 0;
  At := 1;
  while At <= Length(Text) do
  begin
    Code := CodePointAt(Text, At);
    Inc(At, CharLength(Text, At));
    case Code of
      9, 10, 13, 32: Continue;
      $F000..$F0FF: ;
    else
      OnlySymbols := False;
    end;
    Inc(Count);
    case Code of
      $1100..$11FF, $2E80..$303E, $3041..$33FF, $3400..$9FFF, $A960..$A97F, $AC00..$D7A3,
        $F900..$FAFF, $FE30..$FE4F, $FF00..$FFEF: HasEastAsian := True;
      $0590..$07BF, $08A0..$08FF, $0900..$0DFF, $0E00..$0EFF, $1000..$109F, $1780..$17FF,
        $FB1D..$FDFF, $FE70..$FEFF: HasComplex := True;
    end;
    case Code of
      $3040..$30FF, $31F0..$31FF: HasKana := True;
      $AC00..$D7AF, $1100..$11FF: HasHangul := True;
      $3400..$9FFF, $F900..$FAFF: HasHan := True;
    end;
  end;
  OnlySymbols := OnlySymbols and (Count > 0);
end;

function TSlideReader.ReadRun(Node: TXmlNode; const Look: TSlideTextLook): TSlideRun;
var
  Props, Link, Item: TXmlNode;
  HasEastAsian, HasComplex, HasKana, HasHangul, HasHan, OnlySymbols: Boolean;
  Script, Latin, EastAsian, Complex, Symbol, Address: string;
  Relation: TWordRelation;
  Fill: TSlideFill;

  function FontIn(const Name: string): string;
  begin
    Result := AttributeAt(Props, Name, 'typeface');
    if Result <> '' then
      Result := FTheme.Font(Result, Script);
  end;

begin
  Result := Default(TSlideRun);
  Result.Node := Node;
  if (Node.Name = 'a:endParaRPr') then
    Props := Node
  else
    Props := Node.Child('a:rPr');
  { The original forgets how a line break looks. The next letters decide about the line. }
  if Node.Name = 'a:br' then
    Props := nil;
  if Node.Child('a:t') <> nil then
    Result.Text := LettersOf(Node.Child('a:t'));
  { Links }
  Link := NodeAt(Props, 'a:hlinkClick');
  if Link <> nil then
  begin
    Address := Link.Attribute('r:id');
    if (Address <> '') and FPackage.Relation(FPlace.Part, Address, Relation) then
      Result.Link := Relation.Target
    else if Link.Attribute('action') <> '' then
      Result.Link := 'action:' + Link.Attribute('action');
  end;
  { Colors }
  if Props <> nil then
  begin
    Result.Color := FTheme.ColorIn(Props.Child('a:solidFill'));
    if Props.Child('a:gradFill') <> nil then
    begin
      Fill := FTheme.FillIn(Props, FPlace.Part);
      if (Fill.Kind = fkGradient) and (Fill.Stops <> nil) then
      begin
        Result.Gradient := Fill;
        if Result.Color = NoColor then
          Result.Color := Fill.Stops[Length(Fill.Stops) div 2].Color;
      end;
    end;
    Result.Highlight := FTheme.ColorIn(Props.Child('a:highlight'));
    Result.Shadow := FTheme.ShadowIn(Props);
    Item := Props.Child('a:ln');
    if Item <> nil then
    begin
      Result.OutlineColor := FTheme.ColorIn(Item.Child('a:solidFill'));
      Result.OutlineWidth := EmuOf(Item, 'w', 9525);
    end;
  end;
  if (Result.Color = NoColor) and (Result.Link <> '') then
    Result.Color := FTheme.Scheme('hlink');
  if Result.Color = NoColor then
    Result.Color := Look.Color;
  if Result.Shadow.Color = NoColor then
    Result.Shadow := Look.Shadow;
  { Fonts }
  LooksOf(Result.Text, HasEastAsian, HasComplex, HasKana, HasHangul, HasHan, OnlySymbols);
  Script := '';
  if Props <> nil then
  begin
    Script := ScriptOfLanguage(Props.Attribute('altLang'));
    if Script = '' then
      Script := ScriptOfLanguage(Props.Attribute('lang'));
  end;
  if Script = '' then
    if HasKana then
      Script := 'ja'
    else if HasHangul then
      Script := 'ko'
    else if Look.Script <> '' then
      Script := Look.Script
    else if HasHan then
      Script := 'han';
  Latin := FontIn('a:latin');
  if Latin = '' then
    Latin := Look.Latin;
  EastAsian := FontIn('a:ea');
  if (EastAsian = '') and (AttributeAt(Props, 'a:ea', 'typeface') = '') and
    (Look.EastAsianRef <> '') then
    EastAsian := FTheme.Font(Look.EastAsianRef, Script);
  if EastAsian = '' then
    EastAsian := Look.EastAsian;
  Complex := FontIn('a:cs');
  if Complex = '' then
    Complex := Look.Complex;
  Symbol := FontIn('a:sym');
  if OnlySymbols and (Symbol <> '') then
    Result.Font := Symbol
  else
  begin
    if HasComplex then
      Result.Font := Complex
    else if HasEastAsian then
      Result.Font := EastAsian;
    if Result.Font = '' then
      Result.Font := Latin;
    if Result.Font = '' then
      Result.Font := EastAsian;
    if Result.Font = '' then
      Result.Font := FTheme.Font('+mn-lt');
    if (EastAsian <> '') and (Result.Font = EastAsian) and (Latin <> EastAsian) then
      Result.LatinFont := Latin;
  end;
  { The rest }
  Result.Size := Look.Size;
  Result.Bold := Look.Bold = tsYes;
  Result.Italic := Look.Italic = tsYes;
  Result.Caps := Look.Caps;
  if Props <> nil then
  begin
    if Props.Has('sz') then
      Result.Size := EmuOf(Props, 'sz', Result.Size * 100) / 100;
    if Props.Has('b') then
      Result.Bold := IsTrue(Props.Attribute('b'));
    if Props.Has('i') then
      Result.Italic := IsTrue(Props.Attribute('i'));
    if Props.Has('cap') then
      Result.Caps := Props.Attribute('cap');
    Result.Underline := Props.Attribute('u');
    Result.Strike := Props.Attribute('strike');
    Result.Spacing := EmuOf(Props, 'spc', 0) / 100;
    Result.Baseline := PartOf(Props.Attribute('baseline'), 0) * 100;
  end;
  if Result.Caps = 'none' then
    Result.Caps := '';
  if Result.Strike = 'noStrike' then
    Result.Strike := '';
  if (Result.Link <> '') and (Result.Underline = '') then
    Result.Underline := 'sng';
  if Result.Underline = 'none' then
    Result.Underline := '';
end;

initialization
  PlainNumbers := DefaultFormatSettings;
  PlainNumbers.DecimalSeparator := '.';
  PlainNumbers.ThousandSeparator := #0;
end.
