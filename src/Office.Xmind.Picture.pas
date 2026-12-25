{ The picture of a map: where each topic stands, and how it is drawn. The same picture goes
  on the screen, on paper and into an SVG file. The view, the themes and their sizes come
  from the engine. The arrangement is this unit's own. }
unit Office.Xmind.Picture;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Types, Vcl.Graphics, Vcl.VectorGraphics, Office.Json,
  Office.Xmind.Types, Office.Xmind.Theme, Office.Xmind.Document;

type
  TMapRect = record
    Left, Top, Right, Bottom: Double;
  end;

  TMapNodeKind = (nkCentral, nkMain, nkSub, nkSummary);

  { A topic that is shown }
  TMapNode = class
  public
    Id, Title: string;
    Kind: TMapNodeKind;
    Parent: TMapNode;
    { Those that are shown. A folded topic has none, only HiddenCount. }
    Children, Summaries: TList;
    HiddenCount: Integer;
    { The place among the branches of its parent }
    Index: Integer;
    { How many levels below the central topic, and the number of its main branch }
    Level, Branch: Integer;
    Folded: Boolean;
    { 1 grows to the right and -1 to the left; 0 lists its topics below }
    Side: Integer;
    X, Y, Width, Height: Double;
    { The topic with all that is below it }
    Extent: TMapRect;

    Lines, Tags, Markers: array of string;
    FontName: string;
    FontSize, FontWeight: Double;
    FontStyle: TFontStyles;
    Align: TAlignment;
    TextColor, Fill, Border, TagFill, TagText: string;
    BorderWidth, Radius, PaddingX, PaddingY: Double;
    HasNote: Boolean;
    Link, ImageName: string;
    ImageWidth, ImageHeight: Double;
    Underlined: Boolean;
    { The line that leads to it }
    LineColor, LineClass, LinePattern: string;
    LineWidth: Double;
    { Of a summary }
    First, Last: Integer;
    constructor Create;
    destructor Destroy; override;
    function Bounds: TMapRect;
  private
    { Room that a summary or a boundary needs beside it }
    PadBefore, PadAfter, PadBelow, Block: Double;
  end;

  TMapPicture = class
  private
    FBounds: TMapRect;
    FDocument: TXmindDocument;
    FImages: TStringList;
    FLayout: TMapLayout;
    FLook: TThemeLook;
    FMeasure: TVectorCanvas;
    FNodes: TObjectList;
    FRainbow, FTapered: Boolean;
    FRoot: TMapNode;
    FView: TJson;
    function GetNode(Index: Integer): TMapNode;
    function GetNodeCount: Integer;
    function AddNode(View: TJson; Parent: TMapNode; Branch: Integer): TMapNode;
    procedure Dress(Node: TMapNode; View: TJson);
    function FindImage(const EntryName: string): TGraphic;
    procedure Measure(Node: TMapNode; GivenWidth: Double);
    function TagText(Node: TMapNode; Index: Integer): string;
    function TagWidth(Node: TMapNode; Index: Integer): Double;
    procedure ReserveRoom;

    function GapBetween(Node: TMapNode): Double;
    function BlockOf(Node: TMapNode; Side: Integer): Double;
    procedure PlaceBeside(Node: TMapNode; Side: Integer; List: TList);
    procedure PlaceBelow(Node: TMapNode);
    function PlaceListed(Node: TMapNode): Double;
    procedure PlaceTimeline;
    procedure PlaceSummaries(Node: TMapNode);
    procedure FindExtent(Node: TMapNode);
    procedure MoveNode(Node: TMapNode; DX, DY: Double);
    function RangeExtent(Node: TMapNode; First, Last: Integer): TMapRect;

    procedure DrawBoundaries(Canvas: TVectorCanvas);
    procedure DrawLineTo(Canvas: TVectorCanvas; Node: TMapNode);
    procedure DrawNode(Canvas: TVectorCanvas; Node: TMapNode);
    procedure DrawMarker(Canvas: TVectorCanvas; const Marker: string; X, Y, Size: Double;
      const Color: string);
    procedure DrawTags(Canvas: TVectorCanvas; Node: TMapNode);
    procedure DrawShadow(Canvas: TVectorCanvas; Node: TMapNode);
    { The lines go below the topics, and their titles above them. }
    procedure DrawRelationships(Canvas: TVectorCanvas; Titles: Boolean);
    procedure DrawSummary(Canvas: TVectorCanvas; Node: TMapNode);
    { The curve of a line between topics }
    procedure PlaceTitle(const Points: array of TPointF; Width, Height: Double;
      out X, Y: Double);
    function CurveOf(Line: TJson; out Points: array of TPointF): Boolean;
  protected
    { The width of text in the font of FMeasure }
    function TextWidth(const Text: string): Double; virtual;
  public
    constructor Create;
    destructor Destroy; override;
    { Arranges a sheet anew }
    procedure Build(ADocument: TXmindDocument; SheetIndex: Integer);
    procedure Draw(Canvas: TVectorCanvas); overload;
    { Leaves out the topics that cannot be seen in Area }
    procedure Draw(Canvas: TVectorCanvas; const Area: TMapRect); overload;
    { The whole map as a file in the SVG format }
    function ToSvg(const FallbackFonts: string = ''): string;

    function FindNode(const Id: string): TMapNode;
    { The topic at a point of the map, or nil }
    function NodeAt(X, Y: Double): TMapNode;
    { The topic whose button for folding is at a point }
    function KnobAt(X, Y: Double; Selected: TMapNode): TMapNode;
    procedure KnobPlace(Node: TMapNode; out X, Y: Double);
    procedure DrawKnob(Canvas: TVectorCanvas; Node: TMapNode);
    { The id of the line between topics at a point, or '' }
    function RelationshipAt(X, Y, Reach: Double): string;
    { Shows that a line between topics is selected: it is drawn over in this color, with dots at its ends. }
    procedure DrawHandles(Canvas: TVectorCanvas; const Id: string; Color: TColor);
    property Bounds: TMapRect read FBounds;
    property Layout: TMapLayout read FLayout;
    property Look: TThemeLook read FLook;
    property Nodes[Index: Integer]: TMapNode read GetNode;
    property NodeCount: Integer read GetNodeCount;
    property Root: TMapNode read FRoot;
    property View: TJson read FView;
  end;

const
  KnobRadius = 7;

function MapRect(Left, Top, Right, Bottom: Double): TMapRect;
{ A color of the format on the screen. What is no color is Default. }
function MapColor(const Color: string; Default: TColor = clNone): TColor;

implementation

uses
  Math, Vcl.Imaging.pngimage, Vcl.Imaging.jpeg, Office.Numbers, Office.Xmind.View;

const
  { A topic is at most this wide, in sizes of its text }
  MaxWidth = 30;
  MaxImageSide = 400;
  { The labels below a title, and the marks for a note and a link among them }
  TagSize = 11;
  TagHeight = 18;
  TagRow = 22;
  TagGap = 4;
  NoteWidth = 24;
  LinkEdge = 22;
  MaxTagWidth = 198;
  { The markers before a title, in sizes of its text }
  MarkerSize = 1.2;
  MarkerGap = 0.18;
  MarkerRoom = 0.42;
  { Between a main topic and the topics below it, on top of the gap of the theme }
  FirstGap = 10;
  { In a tree the topics stand this far to the right of their parent, and the line runs
    down this far from its left side. }
  ListIndent = 42;
  ListTrunk = 18;
  TimelineGap = 48;
  { Below the central topic of a map that grows down }
  RootGap = 101;
  { How far a line begins inside of the central topic, which is drawn over it }
  HiddenStart = 6;
  BracketEdge = 16;
  BracketRoom = 46;
  BoundaryPad = 10;
  BoundaryTitlePad = 15;
  BoundaryTitleHeight = 18;
  BoundaryInset = 12;
  { The margin around the map in a file }
  Margin = 32;

function MapRect(Left, Top, Right, Bottom: Double): TMapRect;
begin
  Result.Left := Left;
  Result.Top := Top;
  Result.Right := Right;
  Result.Bottom := Bottom;
end;

{ In whole pixels, so that the boxes of the topics end on them }
function LineHeight(FontSize: Double): Double;
begin
  Result := Floor(FontSize * 1.42 + 0.5);
end;

{ The line that letters stand on, below the top of a line }
function BaselineOf(FontSize: Double): Double;
begin
  Result := LineHeight(FontSize) / 2 + FontSize * 0.345;
end;

procedure Include(var A: TMapRect; const B: TMapRect);
begin
  A.Left := Min(A.Left, B.Left);
  A.Top := Min(A.Top, B.Top);
  A.Right := Max(A.Right, B.Right);
  A.Bottom := Max(A.Bottom, B.Bottom);
end;

function MapColor(const Color: string; Default: TColor): TColor;
var
  Value: Integer;
begin
  if not IsHexColor(LowerCase(Copy(Color, 1, 7))) then Exit(Default);
  Value := StrToInt('$' + Copy(Color, 2, 6));
  Result := RGB(Value shr 16, (Value shr 8) and $FF, Value and $FF);
end;

{ '#rrggbb' from a value of the file, or '' }
function CleanColor(const Value: string): string;
begin
  Result := LowerCase(Copy(Value, 1, 7));
  if not (Length(Value) in [7, 9]) or not IsHexColor(Result) then
    Result := '';
end;

{ A length such as "14pt". The numbers of the format are used as pixels, as the themes
  write them. }
function ReadLength(const Value: string; Smallest, Largest, Default: Double): Double;
var
  Count, Points: Integer;
begin
  Count := 0;
  Points := 0;
  while (Count < Length(Value)) and (Value[Count + 1] in ['0'..'9', '.']) do
  begin
    Inc(Count);
    if Value[Count] = '.' then
      Inc(Points);
  end;
  if (Count = 0) or (Count > 12) or (Points > 1) or (Value[1] = '.') or
    (Value[Count] = '.') then Exit(Default);
  if (Value[1] = '0') and (Count > 1) and (Value[2] <> '.') then Exit(Default);
  Result := EnsureRange(JsonTextToDouble(Copy(Value, 1, Count)), Smallest, Largest);
end;

{ The size of letters in pixels. The file has it in points, unless it says "px". }
function ReadFontSize(const Value: string; Default: Double): Double;
begin
  Result := ReadLength(Value, 0, 10000, -1);
  if (Result < 1) or (Result > 400) then Exit(Default);
  if Copy(Value, Length(Value) - 1, 2) <> 'px' then
    Result := Result * 96 / 72;
  Result := EnsureRange(Result, 8, 96);
end;

{ TMapNode }

constructor TMapNode.Create;
begin
  inherited Create;
  Children := TList.Create;
  Summaries := TList.Create;
end;

destructor TMapNode.Destroy;
begin
  Summaries.Free;
  Children.Free;
  inherited Destroy;
end;

function TMapNode.Bounds: TMapRect;
begin
  Result := MapRect(X, Y, X + Width, Y + Height);
end;

{ TMapPicture }

constructor TMapPicture.Create;
begin
  inherited Create;
  FNodes := TObjectList.Create;
  FImages := TStringList.Create;
  FImages.OwnsObjects := True;
  FImages.CaseSensitive := True;
  FMeasure := TVectorCanvas.Create(nil);
  FLook := ThemeLook(DefaultThemeId);
end;

destructor TMapPicture.Destroy;
begin
  FView.Free;
  FMeasure.Free;
  FImages.Free;
  FNodes.Free;
  inherited Destroy;
end;

function TMapPicture.GetNode(Index: Integer): TMapNode;
begin
  Result := TMapNode(FNodes[Index]);
end;

function TMapPicture.GetNodeCount: Integer;
begin
  Result := FNodes.Count;
end;

function TMapPicture.TextWidth(const Text: string): Double;
begin
  Result := FMeasure.TextWidth(Text);
end;

{ A picture of the archive, or nil when it cannot be shown. Nothing outside of the file is
  ever read. }
function TMapPicture.FindImage(const EntryName: string): TGraphic;
var
  Data: TBytes;
  Stream: TBytesStream;
  Index: Integer;
begin
  Index := FImages.IndexOf(EntryName);
  if Index >= 0 then Exit(TGraphic(FImages.Objects[Index]));
  Result := nil;
  if IsResourceEntry(EntryName) and FDocument.ReadEntry(EntryName, Data) and
    (Length(Data) > 8) then
  begin
    if (Data[0] = $89) and (Data[1] = $50) then
      Result := TPngImage.Create
    else if (Data[0] = $FF) and (Data[1] = $D8) then
      Result := TJPEGImage.Create;
    if Result <> nil then
    begin
      Stream := TBytesStream.Create(Data);
      try
        try
          Result.LoadFromStream(Stream);
        except
          { A picture that is broken is left out. The file keeps it. }
          on E: Exception do
            FreeAndNil(Result);
        end;
      finally
        Stream.Free;
      end;
    end;
  end;
  FImages.AddObject(EntryName, Result);
end;

procedure TMapPicture.Build(ADocument: TXmindDocument; SheetIndex: Integer);
var
  Settings: TLineSettings;
  Theme: string;
  I: Integer;
  Half: Integer;
  Right, Left: TList;
begin
  if FDocument <> ADocument then
    FImages.Clear;
  FDocument := ADocument;
  FNodes.Clear;
  FreeAndNil(FView);
  FView := SheetToView(FDocument[SheetIndex], SheetIndex);
  Theme := RecognizeTheme(FDocument[SheetIndex].Find('theme'));
  if Theme = '' then
    Theme := DefaultThemeId;
  FLook := ThemeLook(Theme);
  Settings := SheetLineSettings(FDocument[SheetIndex]);
  FRainbow := Settings.Rainbow;
  FTapered := Settings.Tapered;
  FLayout := mlBoth;
  for I := 0 to Ord(High(TMapLayout)) do
    if MapLayoutNames[TMapLayout(I)] = FView.Find('layout').AsString then
      FLayout := TMapLayout(I);

  FRoot := AddNode(FView.Find('root'), nil, 0);
  ReserveRoom;
  FRoot.X := -FRoot.Width / 2;
  FRoot.Y := -FRoot.Height / 2;
  case FLayout of
    mlRight, mlLeft:
      PlaceBeside(FRoot, 1 - 2 * Ord(FLayout = mlLeft), FRoot.Children);
    mlDown:
      PlaceBelow(FRoot);
    mlTree:
      PlaceListed(FRoot);
    mlTimeline:
      PlaceTimeline;
  else
    Right := TList.Create;
    Left := TList.Create;
    try
      Half := (FRoot.Children.Count + 1) div 2;
      for I := 0 to FRoot.Children.Count - 1 do
        if I < Half then
          Right.Add(FRoot.Children[I])
        else
          Left.Add(FRoot.Children[I]);
      PlaceBeside(FRoot, 1, Right);
      PlaceBeside(FRoot, -1, Left);
    finally
      Left.Free;
      Right.Free;
    end;
  end;
  FindExtent(FRoot);
  FBounds := FRoot.Extent;
end;

function TMapPicture.AddNode(View: TJson; Parent: TMapNode; Branch: Integer): TMapNode;
var
  List: TJson;
  Child, Summary: TMapNode;
  I: Integer;

  function CountAll(Topics: TJson): Integer;
  var
    J: Integer;
  begin
    Result := Topics.Count;
    for J := 0 to Topics.Count - 1 do
      Inc(Result, CountAll(Topics[J].Find('children')));
  end;

begin
  Result := TMapNode.Create;
  FNodes.Add(Result);
  Result.Id := View.Find('id').AsString;
  Result.Title := View.Find('title').AsString;
  Result.Parent := Parent;
  Result.Branch := Branch;
  Result.Side := 1;
  if Parent <> nil then
    Result.Level := Parent.Level + 1;
  Result.Kind := TMapNodeKind(Min(Result.Level, 2));
  Dress(Result, View);
  List := View.Find('children');
  { The central topic is never folded: there would be nothing to see. }
  Result.Folded := View.Find('folded').AsBoolean and (Parent <> nil);
  if Result.Folded then
  begin
    Result.HiddenCount := CountAll(List);
    Exit;
  end;
  for I := 0 to List.Count - 1 do
  begin
    if Parent = nil then
      Branch := I;
    Child := AddNode(List[I], Result, Branch);
    Child.Index := I;
    Result.Children.Add(Child);
  end;
  List := View.Find('summaries');
  for I := 0 to List.Count - 1 do
  begin
    Summary := TMapNode.Create;
    FNodes.Add(Summary);
    Summary.Kind := nkSummary;
    Summary.Parent := Result;
    Summary.Level := Result.Level + 1;
    Summary.Side := 1;
    Summary.Id := List[I].Find('topicId').AsString;
    Summary.Title := List[I].Find('title').AsString;
    Summary.First := Trunc(List[I].Find('start').AsNumber);
    Summary.Last := Trunc(List[I].Find('end').AsNumber);
    Summary.Branch := Branch;
    if Parent = nil then
      Summary.Branch := Summary.First;
    Dress(Summary, nil);
    Result.Summaries.Add(Summary);
  end;
end;

{ The looks of a topic: those of its level in the theme, and what is set on it }
procedure TMapPicture.Dress(Node: TMapNode; View: TJson);
var
  Shape: TThemeShape;
  Colors: TThemeColors;
  Style, Line, List: TJson;
  Text: string;
  GivenWidth, Natural: Double;
  Graphic: TGraphic;
  I: Integer;

  function StyleText(const Key: string): string;
  begin
    Result := TextOf(Member(Style, Key));
  end;

begin
  Style := Member(View, 'style');
  Line := Member(View, 'line');
  with FLook.Branches[Node.Branch mod 4] do
  begin
    Node.TagFill := TagColors.Fill;
    Node.TagText := TagColors.Text;
    if Node.Kind = nkCentral then
    begin
      Node.TagFill := MixColors(FLook.Ground, FLook.StrongText, 0.1);
      Node.TagText := FLook.Text;
    end;
    Node.LineColor := Color;
    case Node.Kind of
      nkCentral:
        begin
          Shape := FLook.Central;
          Colors := FLook.CentralColors;
        end;
      nkMain:
        begin
          Shape := FLook.Main;
          Colors := Main;
        end;
    else
      Shape := FLook.Sub;
      Colors := Sub;
    end;
  end;
  if Node.Kind = nkSummary then
  begin
    { A box in the colors of the map: it belongs to no branch. }
    Colors.Fill := FLook.Ground;
    Colors.Text := FLook.StrongText;
    Colors.Border := MixColors(FLook.Text, FLook.Ground, 0.4);
    Shape.Border := tbOutline;
    Shape.BorderWidth := 1.5;
    Shape.Radius := 8;
    Shape.PaddingX := 12;
    Shape.PaddingY := 6;
    Shape.FontWeight := 600;
  end;
  Node.FontSize := Shape.FontSize;
  if (Node.Kind = nkSub) and (Node.Level > 2) then
    Node.FontSize := FLook.DeepSizes[Min(Node.Level - 3, 2)];
  Node.FontWeight := Shape.FontWeight;
  Node.PaddingX := Shape.PaddingX;
  Node.PaddingY := Shape.PaddingY;
  Node.Radius := Shape.Radius;
  Node.BorderWidth := Shape.BorderWidth;
  Node.Underlined := Shape.Border = tbUnderline;
  Node.TextColor := Colors.Text;
  Node.Fill := Colors.Fill;
  Node.Border := Colors.Border;
  Node.Align := taLeftJustify;
  if Node.Kind = nkCentral then
    Node.Align := taCenter;

  { The line: what is set on the topic, then on those above it, then the theme's }
  if not FRainbow then
    Node.LineColor := FLook.StrongText;
  Node.LineWidth := ThemeSubLine;
  Node.LineClass := 'curve';
  if Node.Level <= 1 then
    Node.LineWidth := ThemeMainLine
  else if FLook.SubBranch = tbRoundedElbow then
    Node.LineClass := 'roundedElbow';
  if (Node.Parent <> nil) and (Node.Kind <> nkSummary) then
  begin
    if Node.Parent.Parent <> nil then
      Node.LineColor := Node.Parent.LineColor;
    Node.LinePattern := Node.Parent.LinePattern;
  end;
  if CleanColor(TextOf(Member(Line, 'color'))) <> '' then
    Node.LineColor := CleanColor(TextOf(Member(Line, 'color')));
  if Member(Line, 'pattern') <> nil then
    Node.LinePattern := Member(Line, 'pattern').AsString;
  if Member(Line, 'width') <> nil then
    Node.LineWidth := ReadLength(Member(Line, 'width').AsString, 1, 20, Node.LineWidth);
  Text := ClassWord(TextOf(Member(Line, 'shape')), BranchLinePrefix);
  if Text <> '' then
    Node.LineClass := Text;

  { On a box a label has the color of the ground, or it would not show. }
  if (Node.Fill <> '') and (Node.Kind <> nkSummary) then
    Node.TagFill := FLook.Ground;
  Text := StyleText('fill');
  if Text = 'none' then
    Node.Fill := ''
  else if CleanColor(Text) <> '' then
  begin
    Node.Fill := CleanColor(Text);
    Node.Radius := Max(Node.Radius, 6);
  end;
  if CleanColor(StyleText('color')) <> '' then
    Node.TextColor := CleanColor(StyleText('color'))
  { The text of the theme can be lost on a color that is set on the topic. }
  else if (CleanColor(Text) <> '') and (ContrastRatio(Node.TextColor, Node.Fill) < 4.5) then
  begin
    Node.TextColor := '#232425';
    if ContrastRatio('#ffffff', Node.Fill) > ContrastRatio('#232425', Node.Fill) then
      Node.TextColor := '#ffffff';
  end;
  Node.FontSize := ReadFontSize(StyleText('fontSize'), Node.FontSize);
  Node.FontWeight := ReadLength(StyleText('fontWeight'), 100, 900, Node.FontWeight);
  if StyleText('fontWeight') = 'bold' then
    Node.FontWeight := 700;
  Node.FontName := StyleText('fontFamily');
  Node.FontStyle := [];
  if Node.FontWeight >= 600 then
    Node.FontStyle := [fsBold];
  if StyleText('fontStyle') = 'italic' then
    System.Include(Node.FontStyle, fsItalic);
  if Pos('underline', StyleText('textDecoration')) > 0 then
    System.Include(Node.FontStyle, fsUnderline);
  if Pos('line-through', StyleText('textDecoration')) > 0 then
    System.Include(Node.FontStyle, fsStrikeOut);
  Text := StyleText('textAlign');
  if Text = 'left' then
    Node.Align := taLeftJustify
  else if Text = 'center' then
    Node.Align := taCenter
  else if Text = 'right' then
    Node.Align := taRightJustify;

  GivenWidth := 0;
  if View <> nil then
  begin
    List := View.Find('labels');
    SetLength(Node.Tags, List.Count);
    for I := 0 to List.Count - 1 do
      Node.Tags[I] := List[I].AsString;
    List := View.Find('markers');
    SetLength(Node.Markers, List.Count);
    for I := 0 to List.Count - 1 do
      Node.Markers[I] := List[I].AsString;
    Node.HasNote := TrimBlanks(TextOf(View.Find('note'))) <> '';
    Node.Link := TextOf(View.Find('link'));
    if View.Find('width') <> nil then
      GivenWidth := EnsureRange(View.Find('width').AsNumber, 40, 2000);
    Node.ImageName := TextOf(Member(View.Find('image'), 'entryName'));
    if Node.ImageName <> '' then
    begin
      Graphic := FindImage(Node.ImageName);
      if Graphic = nil then
        Node.ImageName := ''
      else
      begin
        Node.ImageWidth := Graphic.Width;
        Node.ImageHeight := Graphic.Height;
        if IsNumber(View.Find('image').Find('width')) then
          Node.ImageWidth := View.Find('image').Find('width').AsNumber;
        if IsNumber(View.Find('image').Find('height')) then
          Node.ImageHeight := View.Find('image').Find('height').AsNumber
        else if Graphic.Width > 0 then
          Node.ImageHeight := Node.ImageWidth * Graphic.Height / Graphic.Width;
        Natural := Max(Node.ImageWidth, Node.ImageHeight);
        if Natural > MaxImageSide then
        begin
          Node.ImageWidth := Node.ImageWidth * MaxImageSide / Natural;
          Node.ImageHeight := Node.ImageHeight * MaxImageSide / Natural;
        end;
        if (Node.ImageWidth < 1) or (Node.ImageHeight < 1) then
          Node.ImageName := '';
      end;
    end;
  end;
  Measure(Node, GivenWidth);
end;

{ The markers before the title }
function MarkRoom(Node: TMapNode): Double;
begin
  Result := 0;
  if Node.Markers <> nil then
    Result := (Length(Node.Markers) * (MarkerSize + MarkerGap) - MarkerGap + MarkerRoom) *
      Node.FontSize;
end;

{ The labels, and behind them a mark for a note and the link }
function TagCount(Node: TMapNode): Integer;
begin
  Result := Length(Node.Tags) + Ord(Node.HasNote) + Ord(Node.Link <> '');
end;

{ The text of a label. The mark for a note has none. }
function TMapPicture.TagText(Node: TMapNode; Index: Integer): string;
begin
  if Index < Length(Node.Tags) then Exit(Node.Tags[Index]);
  if Node.HasNote and (Index = Length(Node.Tags)) then Exit('');
  Result := StringReplace(Node.Link, #10, ' ', [rfReplaceAll]);
end;

function TMapPicture.TagWidth(Node: TMapNode; Index: Integer): Double;
var
  Text: string;
begin
  Text := TagText(Node, Index);
  if Text = '' then Exit(NoteWidth);
  FMeasure.Font.Name := DefaultFontName;
  FMeasure.FontSize := TagSize;
  FMeasure.Font.Style := [fsBold];
  Result := 16;
  if Index >= Length(Node.Tags) then
  begin
    FMeasure.Font.Style := [];
    Result := LinkEdge + 8;
  end;
  Result := Min(Result + TextWidth(Text), MaxTagWidth);
end;

{ Breaks the title into lines, and finds the size of the topic }
procedure TMapPicture.Measure(Node: TMapNode; GivenWidth: Double);
var
  Room, Full, Widest, Total: Double;
  Broken: Boolean;
  Text, Line, Word: string;
  At, Next, Size: Integer;

  procedure AddLine(const ALine: string);
  begin
    SetLength(Node.Lines, Length(Node.Lines) + 1);
    Node.Lines[High(Node.Lines)] := ALine;
    Total := TextWidth(ALine);
    if High(Node.Lines) = 0 then
      Total := Total + MarkRoom(Node);
    Widest := Max(Widest, Total);
    { The markers stand in the first line only. }
    Room := Full;
  end;

  function CharSize(Place: Integer): Integer;
  begin
    case Text[Place] of
      #$F0..#$FF: Result := 4;
      #$E0..#$EF: Result := 3;
      #$C0..#$DF: Result := 2;
    else
      Result := 1;
    end;
  end;

  { Lines break at blanks, and between letters of Chinese, Japanese and Korean. }
  procedure TakeWord;
  var
    Code: Integer;
  begin
    Word := '';
    while Next <= Length(Text) do
    begin
      if IsBlankAt(Text, Next, Size) then
      begin
        { Blanks stay with the word before them. }
        while (Next <= Length(Text)) and (Text[Next] <> #10) and IsBlankAt(Text, Next, Size) do
        begin
          Word := Word + Copy(Text, Next, Size);
          Inc(Next, Size);
        end;
        Exit;
      end;
      Size := CharSize(Next);
      Code := 0;
      if Size = 3 then
        Code := ((Ord(Text[Next]) and $F) shl 12) or ((Ord(Text[Next + 1]) and $3F) shl 6);
      Word := Word + Copy(Text, Next, Size);
      Inc(Next, Size);
      if ((Code >= $3040) and (Code < $A000)) or ((Code >= $AC00) and (Code < $D7C0)) then
      begin
        { A mark that ends a sentence stays with it. }
        if (Next > Length(Text)) or not (Text[Next] in ['.', ',', '!', '?', ')', ']', ':', ';',
          '"', '''', '%', ' ', #9]) then Exit;
      end;
    end;
  end;

begin
  FMeasure.Font.Name := Node.FontName;
  if Node.FontName = '' then
    FMeasure.Font.Name := DefaultFontName;
  FMeasure.Font.Style := Node.FontStyle;
  FMeasure.FontSize := Node.FontSize;
  Full := MaxWidth * Node.FontSize - 2 * Node.PaddingX;
  if GivenWidth > 0 then
    Full := Max(20, GivenWidth - 2 * Node.PaddingX);
  Room := Max(20, Full - MarkRoom(Node));
  Broken := False;
  Widest := 0;
  Text := StringReplace(StringReplace(Node.Title, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
  { A line or a paragraph separator of Unicode }
  Text := StringReplace(Text, #$E2#$80#$A8, #10, [rfReplaceAll]);
  Text := StringReplace(Text, #$E2#$80#$A9, #10, [rfReplaceAll]);
  Line := '';
  Next := 1;
  while Next <= Length(Text) do
  begin
    if Text[Next] = #10 then
    begin
      AddLine(Line);
      Line := '';
      Inc(Next);
      Continue;
    end;
    TakeWord;
    if (Line <> '') and (TextWidth(Line + TrimBlanksRight(Word)) > Room) then
    begin
      AddLine(TrimBlanksRight(Line));
      Line := '';
      Broken := True;
    end;
    { A word that is wider than a whole line is cut. }
    while TextWidth(TrimBlanksRight(Word)) > Room do
    begin
      At := 1;
      while (At <= Length(Word)) and ((At = 1) or
        (TextWidth(Copy(Word, 1, At - 1)) <= Room)) do
      begin
        Inc(At);
        while (At <= Length(Word)) and (Ord(Word[At]) and $C0 = $80) do
          Inc(At);
      end;
      { One letter less than what was too wide }
      if At > 2 then
      begin
        repeat
          Dec(At);
        until (At <= 2) or (Ord(Word[At]) and $C0 <> $80);
      end;
      while (At <= Length(Word)) and (Ord(Word[At]) and $C0 = $80) do
        Inc(At);
      if At > Length(Word) then Break;
      AddLine(Copy(Word, 1, At - 1));
      Broken := True;
      Word := Copy(Word, At, MaxInt);
    end;
    Line := Line + Word;
  end;
  if (Line <> '') or (Node.Lines = nil) or Text.EndsWith(#10) then
    AddLine(TrimBlanksRight(Line));

  Total := Widest;
  if Broken then
    Total := Full;
  Node.Height := Length(Node.Lines) * LineHeight(Node.FontSize);
  if Node.ImageName <> '' then
  begin
    Total := Max(Total, Node.ImageWidth);
    Node.Height := Node.Height + Node.ImageHeight + 6;
  end;
  if TagCount(Node) > 0 then
  begin
    Widest := -TagGap;
    for At := 0 to TagCount(Node) - 1 do
      Widest := Widest + TagWidth(Node, At) + TagGap;
    Total := Max(Total, Widest);
    Node.Height := Node.Height + TagRow;
  end;
  if GivenWidth > 0 then
    Node.Width := GivenWidth
  else
    Node.Width := Max(Total, Node.FontSize) + 2 * Node.PaddingX;
  Node.Height := Node.Height + 2 * Node.PaddingY;
end;

{ Room beside the branches that a boundary goes around }
procedure TMapPicture.ReserveRoom;
var
  List, Range: TJson;
  Owner, First, Last: TMapNode;
  I: Integer;
  Before: Double;
begin
  List := FView.Find('boundaries');
  for I := 0 to List.Count - 1 do
  begin
    Owner := FindNode(List[I].Find('topicId').AsString);
    if Owner = nil then Continue;
    Range := List[I].Find('range');
    First := Owner;
    Last := Owner;
    if IsRecord(Range) then
    begin
      if Owner.Children.Count = 0 then Continue;
      First := TMapNode(Owner.Children[Trunc(Range.Find('start').AsNumber)]);
      Last := TMapNode(Owner.Children[Trunc(Range.Find('end').AsNumber)]);
    end;
    if FLayout = mlDown then
    begin
      Before := BoundaryPad;
      Last.PadAfter := Last.PadAfter + BoundaryPad;
      { All topics of the row go down, so that it stays one. }
      if First.Parent <> nil then
        First.Parent.PadBelow := Max(First.Parent.PadBelow, BoundaryPad + 6 +
          (BoundaryTitlePad + BoundaryTitleHeight / 2 - BoundaryPad) *
          Ord(List[I].Find('title').AsString <> ''));
    end
    else
    begin
      { Main topics stand further apart by themselves. }
      Before := 13 - 8 * Ord(First.Level = 1);
      Last.PadAfter := Last.PadAfter + Before;
      if List[I].Find('title').AsString <> '' then
        Before := Before + BoundaryTitlePad + BoundaryTitleHeight / 2 - BoundaryPad;
    end;
    First.PadBefore := First.PadBefore + Before;
  end;
end;

function TMapPicture.FindNode(const Id: string): TMapNode;
var
  I: Integer;
begin
  for I := 0 to FNodes.Count - 1 do
    if TMapNode(FNodes[I]).Id = Id then Exit(TMapNode(FNodes[I]));
  Result := nil;
end;

{ Places }

{ Between the topics below a topic, in the direction in which they stand side by side }
function TMapPicture.GapBetween(Node: TMapNode): Double;
begin
  if FLayout = mlDown then
  begin
    if Node.Level = 0 then Exit(2 * ThemeMainGapY);
    Exit(2 * ThemeSubGapY);
  end;
  if Node.Level = 0 then Exit(ThemeMainGapY);
  Result := ThemeSubGapY;
end;

{ The room that a topic takes with all that is below it: its height beside its parent, and
  its width in the layout that grows down }
function TMapPicture.BlockOf(Node: TMapNode; Side: Integer): Double;
var
  I, J: Integer;
  Sum, Covered: Double;
  Child, Summary: TMapNode;
begin
  Sum := 0;
  for I := 0 to Node.Children.Count - 1 do
  begin
    Child := TMapNode(Node.Children[I]);
    if I > 0 then
      Sum := Sum + GapBetween(Node);
    Sum := Sum + BlockOf(Child, Side) + Child.PadBefore + Child.PadAfter;
  end;
  for I := 0 to Node.Summaries.Count - 1 do
  begin
    Summary := TMapNode(Node.Summaries[I]);
    Covered := (Summary.Last - Summary.First) * GapBetween(Node);
    for J := Summary.First to Summary.Last do
    begin
      Child := TMapNode(Node.Children[J]);
      Covered := Covered + Child.Block + Child.PadBefore + Child.PadAfter;
    end;
    if FLayout = mlDown then
      Covered := Summary.Width - Covered
    else
      Covered := Summary.Height - Covered;
    if Covered > 0 then
    begin
      Child := TMapNode(Node.Children[Summary.Last]);
      Child.PadAfter := Child.PadAfter + Covered + GapBetween(Node);
      Sum := Sum + Covered + GapBetween(Node);
    end;
  end;
  { Half a gap on both sides of all of them, which the topics below have by themselves }
  if (Node.Level = 1) and (Node.Children.Count > 0) then
    Sum := Sum + GapBetween(Node);
  if FLayout = mlDown then
    Node.Block := Max(Node.Width, Sum)
  else
    Node.Block := Max(Node.Height, Sum);
  Result := Node.Block;
end;

procedure TMapPicture.PlaceBeside(Node: TMapNode; Side: Integer; List: TList);
var
  I: Integer;
  Child: TMapNode;
  Total, Top, Gap: Double;
begin
  if List.Count = 0 then Exit;
  Gap := 2 * ThemeSubGapX;
  if Node.Level = 1 then
    Gap := FirstGap + ThemeSubGapX
  else if Node.Level = 0 then
  begin
    { Each side of the map has a height of its own. }
    BlockOf(Node, Side);
    Gap := ThemeMainGapX;
  end;
  Total := (List.Count - 1) * GapBetween(Node);
  for I := 0 to List.Count - 1 do
  begin
    Child := TMapNode(List[I]);
    Total := Total + Child.Block + Child.PadBefore + Child.PadAfter;
  end;
  Top := Node.Y + Node.Height / 2 - Total / 2;
  for I := 0 to List.Count - 1 do
  begin
    Child := TMapNode(List[I]);
    Child.Side := Side;
    if Side > 0 then
      Child.X := Node.X + Node.Width + Gap
    else
      Child.X := Node.X - Gap - Child.Width;
    Child.Y := Top + Child.PadBefore + (Child.Block - Child.Height) / 2;
    PlaceBeside(Child, Side, Child.Children);
    Top := Top + Child.PadBefore + Child.Block + Child.PadAfter + GapBetween(Node);
  end;
end;

procedure TMapPicture.PlaceBelow(Node: TMapNode);
var
  I: Integer;
  Child: TMapNode;
  Total, Left: Double;
begin
  if Node.Children.Count = 0 then Exit;
  if Node.Level = 0 then
    BlockOf(Node, 0);
  Total := (Node.Children.Count - 1) * GapBetween(Node);
  for I := 0 to Node.Children.Count - 1 do
  begin
    Child := TMapNode(Node.Children[I]);
    Total := Total + Child.Block + Child.PadBefore + Child.PadAfter;
  end;
  Left := Node.X + Node.Width / 2 - Total / 2;
  for I := 0 to Node.Children.Count - 1 do
  begin
    Child := TMapNode(Node.Children[I]);
    Child.Side := 0;
    Child.X := Left + Child.PadBefore + (Child.Block - Child.Width) / 2;
    Child.Y := Node.Y + Node.Height + ThemeSubGapX + Node.PadBelow;
    if Node.Level = 0 then
      Child.Y := Node.Y + Node.Height + RootGap + Node.PadBelow;
    PlaceBelow(Child);
    Left := Left + Child.PadBefore + Child.Block + Child.PadAfter + GapBetween(Node);
  end;
end;

{ Lists the topics below their parent, each a step to the right. Returns where they end. }
function TMapPicture.PlaceListed(Node: TMapNode): Double;
var
  I, J: Integer;
  Child, Summary: TMapNode;
  Top, Half: Double;
begin
  Result := Node.Y + Node.Height;
  { The topics below the main ones have half a gap above and below them. }
  Half := 0;
  if Node.Level > 0 then
    Half := ThemeSubGapY / 2;
  if Node.Level > 1 then
    Result := Result + Half;
  for I := 0 to Node.Children.Count - 1 do
  begin
    Child := TMapNode(Node.Children[I]);
    Child.Side := 0;
    Child.X := Node.X + ListIndent;
    Child.Y := Result + Half + Child.PadBefore;
    if Node.Level = 0 then
      Child.Y := Child.Y + ThemeMainGapY;
    Result := PlaceListed(Child);
    for J := 0 to Node.Summaries.Count - 1 do
    begin
      Summary := TMapNode(Node.Summaries[J]);
      if Summary.Last <> I then Continue;
      Top := TMapNode(Node.Children[Summary.First]).Y;
      Result := Max(Result, Top + Summary.Height + Half);
    end;
    Result := Result + Child.PadAfter;
  end;
end;

{ The main topics in a row after the central one, each with its topics listed below it }
procedure TMapPicture.PlaceTimeline;
var
  I: Integer;
  Child: TMapNode;
  Left: Double;
begin
  Left := FRoot.X + FRoot.Width + TimelineGap;
  for I := 0 to FRoot.Children.Count - 1 do
  begin
    Child := TMapNode(FRoot.Children[I]);
    Child.Side := 0;
    Child.X := Left + Child.PadBefore;
    Child.Y := FRoot.Y;
    PlaceListed(Child);
    FindExtent(Child);
    Left := Child.Extent.Right + Child.PadAfter + TimelineGap;
    if Child.Extent.Right > Child.X + Child.Width then
      Left := Left + ThemeSubGapX;
  end;
end;

function TMapPicture.RangeExtent(Node: TMapNode; First, Last: Integer): TMapRect;
var
  I: Integer;
begin
  Result := TMapNode(Node.Children[First]).Extent;
  for I := First + 1 to Last do
    Include(Result, TMapNode(Node.Children[I]).Extent);
end;

procedure TMapPicture.MoveNode(Node: TMapNode; DX, DY: Double);
begin
  Node.X := Node.X + DX;
  Node.Y := Node.Y + DY;
  Node.Extent := Node.Bounds;
end;

{ Summaries stand behind the branches that they cover, seen from the parent. }
procedure TMapPicture.PlaceSummaries(Node: TMapNode);
var
  I, Side: Integer;
  Summary: TMapNode;
  Range: TMapRect;
begin
  for I := 0 to Node.Summaries.Count - 1 do
  begin
    Summary := TMapNode(Node.Summaries[I]);
    Range := RangeExtent(Node, Summary.First, Summary.Last);
    { On both sides of a map a summary stands beside those on the side where it begins. }
    Side := TMapNode(Node.Children[Summary.First]).Side;
    if (FLayout = mlBoth) and (Node = FRoot) then
      while (Summary.Last > Summary.First) and
        (TMapNode(Node.Children[Summary.Last]).Side <> Side) do
      begin
        Dec(Summary.Last);
        Range := RangeExtent(Node, Summary.First, Summary.Last);
      end;
    Summary.Side := Side;
    if (FLayout = mlDown) or ((FLayout = mlTimeline) and (Node = FRoot)) then
    begin
      Summary.X := (Range.Left + Range.Right - Summary.Width) / 2;
      Summary.Y := Range.Bottom + BracketRoom;
      Summary.Side := 0;
    end
    else
    begin
      if Side >= 0 then
      begin
        Summary.X := Range.Right + BracketRoom;
        Summary.Side := 1;
      end
      else
        Summary.X := Range.Left - BracketRoom - Summary.Width;
      Summary.Y := (Range.Top + Range.Bottom - Summary.Height) / 2;
    end;
    MoveNode(Summary, 0, 0);
  end;
end;

procedure TMapPicture.FindExtent(Node: TMapNode);
var
  I: Integer;
begin
  Node.Extent := Node.Bounds;
  for I := 0 to Node.Children.Count - 1 do
  begin
    FindExtent(TMapNode(Node.Children[I]));
    Include(Node.Extent, TMapNode(Node.Children[I]).Extent);
  end;
  PlaceSummaries(Node);
  for I := 0 to Node.Summaries.Count - 1 do
    Include(Node.Extent, TMapNode(Node.Summaries[I]).Extent);
end;

{ Drawing }

procedure SetPattern(Canvas: TVectorCanvas; const Pattern: string; Width: Double);
begin
  if Pattern = 'dash' then
    Canvas.SetDash([Width * 4, Width * 3])
  else if (Pattern = 'dot') or (Pattern = 'round-dot') then
    Canvas.SetDash([Width, Width * 2])
  else if Pattern = 'dash-dot' then
    Canvas.SetDash([Width * 4, Width * 2, Width, Width * 2])
  else if Pattern = 'dash-dot-dot' then
    Canvas.SetDash([Width * 4, Width * 2, Width, Width * 2, Width, Width * 2])
  else
    Canvas.SetDash([]);
end;

procedure SetStroke(Canvas: TVectorCanvas; const Color: string; Width: Double);
begin
  Canvas.FillColor := clNone;
  Canvas.StrokeColor := MapColor(Color);
  Canvas.StrokeWidth := Width;
end;

procedure SetFill(Canvas: TVectorCanvas; const Color: string);
begin
  Canvas.FillColor := MapColor(Color);
  Canvas.StrokeColor := clNone;
end;

{ The open head of a line, with sides of a length }
procedure DrawPoint(Canvas: TVectorCanvas; FromX, FromY, X, Y, Length, Spread, Width: Double;
  const Color: string);
var
  Path: TVectorPath;
  Distance, DX, DY: Double;
begin
  Distance := Hypot(X - FromX, Y - FromY);
  if Distance < 0.01 then Exit;
  DX := (X - FromX) / Distance;
  DY := (Y - FromY) / Distance;
  Path := TVectorPath.Create;
  try
    Path.MoveTo(X - DX * Length - DY * Spread, Y - DY * Length + DX * Spread);
    Path.LineTo(X, Y);
    Path.LineTo(X - DX * Length + DY * Spread, Y - DY * Length - DX * Spread);
    SetStroke(Canvas, Color, Width);
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

{ A filled head that points from one place to another }
procedure DrawArrow(Canvas: TVectorCanvas; FromX, FromY, X, Y, Size: Double;
  const Color: string);
var
  Path: TVectorPath;
  Distance, DX, DY: Double;
begin
  Distance := Hypot(X - FromX, Y - FromY);
  if Distance < 0.01 then Exit;
  DX := (X - FromX) / Distance * Size;
  DY := (Y - FromY) / Distance * Size;
  Path := TVectorPath.Create;
  try
    Path.MoveTo(X, Y);
    Path.LineTo(X - DX - DY * 0.5, Y - DY + DX * 0.5);
    Path.LineTo(X - DX + DY * 0.5, Y - DY - DX * 0.5);
    Path.Close;
    SetFill(Canvas, Color);
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TMapPicture.DrawLineTo(Canvas: TVectorCanvas; Node: TMapNode);
const
  Steps = 24;
  { Where the curve bends, on the way to a main topic and to those below }
  Bends: array[Boolean] of Double = (0.5, 0.55);
var
  Path: TVectorPath;
  Parent: TMapNode;
  X0, Y0, X1, Y1, X2, Y2, X3, Y3, T, U, PX, PY, NX, NY, Half, Distance, Radius, Middle: Double;
  Points: array[0..Steps] of TPointF;
  Color, Shape: string;
  Downward, Listed: Boolean;
  I: Integer;

  { The end of a line at a topic. With an underline it goes on below the text. }
  function MiddleOf(ANode: TMapNode): Double;
  begin
    Result := ANode.Y + ANode.Height / 2;
    if ANode.Underlined and (ANode.Kind <> nkCentral) then
      Result := ANode.Y + ANode.Height - ANode.BorderWidth / 2;
  end;

begin
  Parent := Node.Parent;
  Shape := Node.LineClass;
  if (Parent = nil) or (Shape = 'none') then Exit;
  Color := Node.LineColor;
  { The lines below the main topics are weaker. The ground shines through. }
  if Node.Level > 1 then
    Color := MixColors(FLook.Ground, Color, ThemeSubLineOpacity);
  Downward := FLayout = mlDown;
  Listed := (FLayout in [mlTree, mlTimeline]) and
    not ((FLayout = mlTimeline) and (Parent = FRoot));
  Path := TVectorPath.Create;
  try
    SetStroke(Canvas, Color, Node.LineWidth);
    SetPattern(Canvas, Node.LinePattern, Node.LineWidth);
    if Listed then
    begin
      { Down along the left side of the parent, and then to the topic }
      X0 := Parent.X + Min(ListTrunk, Parent.Width / 2);
      Y0 := Parent.Y + Parent.Height;
      if Parent = FRoot then
        Y0 := Y0 - HiddenStart;
      X3 := Node.X;
      Y3 := MiddleOf(Node);
      Radius := Min(ThemeCornerRadius, X3 - X0);
      if Shape = 'straight' then
        Radius := 0;
      Path.MoveTo(X0, Y0);
      Path.LineTo(X0, Y3 - Radius);
      Path.CurveTo(X0, Y3 - Radius * 0.45, X0 + Radius * 0.45, Y3, X0 + Radius, Y3);
      Path.LineTo(X3, Y3);
      Canvas.DrawPath(Path);
      Exit;
    end;
    if (FLayout = mlTimeline) and (Parent = FRoot) then
    begin
      { From each one to the next }
      X0 := FRoot.X + FRoot.Width - HiddenStart;
      Y0 := MiddleOf(FRoot);
      if Node.Index > 0 then
      begin
        X0 := TMapNode(FRoot.Children[Node.Index - 1]).X +
          TMapNode(FRoot.Children[Node.Index - 1]).Width;
        Y0 := MiddleOf(TMapNode(FRoot.Children[Node.Index - 1]));
      end;
      X3 := Node.X - 2;
      Y3 := MiddleOf(Node);
      Middle := (X0 + X3) / 2;
      Path.MoveTo(X0, Y0);
      Path.CurveTo(Middle, Y0, Middle, Y3, X3, Y3);
      Canvas.DrawPath(Path);
      Radius := Max(6, Node.LineWidth * 2.5);
      Canvas.SetDash([]);
      DrawPoint(Canvas, X3 - 1, Y3, X3, Y3, Radius, Radius * 0.7, Node.LineWidth, Color);
      Exit;
    end;
    if Downward then
    begin
      X0 := Parent.X + Parent.Width / 2;
      Y0 := Parent.Y + Parent.Height - HiddenStart * Ord(Parent = FRoot);
      X3 := Node.X + Node.Width / 2;
      Y3 := Node.Y;
      Middle := (Y0 + Y3) / 2;
      X1 := X0;
      Y1 := Middle;
      X2 := X3;
      Y2 := Middle;
    end
    else
    begin
      X0 := Parent.X;
      X3 := Node.X + Node.Width;
      if Node.Side > 0 then
      begin
        X0 := Parent.X + Parent.Width;
        X3 := Node.X;
      end;
      Y0 := MiddleOf(Parent);
      Y3 := MiddleOf(Node);
      if Parent = FRoot then
        X0 := X0 - HiddenStart * Node.Side;
      Middle := X0 + (X3 - X0) * Bends[(Node.Level > 1) and
        ((Shape = 'curve') or (Shape = 'arrowedCurve'))];
      X1 := Middle;
      Y1 := Y0;
      X2 := Middle;
      Y2 := Y3;
    end;

    if FTapered and (Parent = FRoot) and ((Shape = 'curve') or (Shape = 'arrowedCurve')) then
    begin
      { A filled shape that narrows along the curve }
      for I := 0 to Steps do
      begin
        T := I / Steps;
        U := 1 - T;
        PX := U * U * U * X0 + 3 * U * U * T * X1 + 3 * U * T * T * X2 + T * T * T * X3;
        PY := U * U * U * Y0 + 3 * U * U * T * Y1 + 3 * U * T * T * Y2 + T * T * T * Y3;
        NX := U * U * (X1 - X0) + 2 * U * T * (X2 - X1) + T * T * (X3 - X2);
        NY := U * U * (Y1 - Y0) + 2 * U * T * (Y2 - Y1) + T * T * (Y3 - Y2);
        Distance := Max(Hypot(NX, NY), 0.001);
        Half := (Node.LineWidth + Min(Node.LineWidth * 2, 4) * U * U) / 2;
        Points[I].X := PX - NY / Distance * Half;
        Points[I].Y := PY + NX / Distance * Half;
        if I = 0 then
          Path.MoveTo(PX + NY / Distance * Half, PY - NX / Distance * Half)
        else
          Path.LineTo(PX + NY / Distance * Half, PY - NX / Distance * Half);
      end;
      for I := Steps downto 0 do
        Path.LineTo(Points[I].X, Points[I].Y);
      Path.Close;
      SetFill(Canvas, Color);
      Canvas.DrawPath(Path);
      Exit;
    end;

    Path.MoveTo(X0, Y0);
    if Shape = 'straight' then
      Path.LineTo(X3, Y3)
    else if (Shape = 'elbow') or (Shape = 'roundedElbow') then
    begin
      Radius := 0;
      if Shape = 'roundedElbow' then
        Radius := Min(ThemeCornerRadius, Min(Abs(X3 - X0), Abs(Y3 - Y0)) / 2);
      if Radius < 0.5 then
      begin
        Path.LineTo(X1, Y1);
        Path.LineTo(X2, Y2);
      end
      else if Downward then
      begin
        NX := Sign(X3 - X0) * Radius;
        Path.LineTo(X1, Y1 - Radius);
        Path.CurveTo(X1, Y1 - Radius * 0.45, X1 + NX * 0.45, Y1, X1 + NX, Y1);
        Path.LineTo(X2 - NX, Y2);
        Path.CurveTo(X2 - NX * 0.45, Y2, X2, Y2 + Radius * 0.45, X2, Y2 + Radius);
      end
      else
      begin
        NX := Sign(X3 - X0) * Radius;
        NY := Sign(Y3 - Y0) * Radius;
        Path.LineTo(X1 - NX, Y1);
        Path.CurveTo(X1 - NX * 0.45, Y1, X1, Y1 + NY * 0.45, X1, Y1 + NY);
        Path.LineTo(X2, Y2 - NY);
        Path.CurveTo(X2, Y2 - NY * 0.45, X2 + NX * 0.45, Y2, X2 + NX, Y2);
      end;
      Path.LineTo(X3, Y3);
    end
    else
      Path.CurveTo(X1, Y1, X2, Y2, X3, Y3);
    Canvas.DrawPath(Path);
    if Shape = 'arrowedCurve' then
    begin
      Canvas.SetDash([]);
      DrawArrow(Canvas, X2, Y2, X3, Y3, 6 + Node.LineWidth * 1.5, Color);
    end;
  finally
    Canvas.SetDash([]);
    Path.Free;
  end;
end;

procedure SetNodeFont(Canvas: TVectorCanvas; Node: TMapNode);
begin
  Canvas.Font.Name := Node.FontName;
  if Node.FontName = '' then
    Canvas.Font.Name := DefaultFontName;
  Canvas.Font.Style := Node.FontStyle;
  Canvas.Font.Color := MapColor(Node.TextColor);
  Canvas.FontSize := Node.FontSize;
end;

{ The same signs as in the other versions of the office, on a square of 16 units. The file
  keeps the names of the markers. }
procedure TMapPicture.DrawMarker(Canvas: TVectorCanvas; const Marker: string;
  X, Y, Size: Double; const Color: string);
const
  Shares: array[0..8] of string = ('start', 'oct', 'quarter', '3oct', 'half', '5oct',
    '3quar', '7oct', 'done');
  Priorities: array['1'..'9'] of string = ('#d64541', '#e0762b', '#e2b322', '#3f9a52',
    '#1f8f8a', '#2f6fc4', '#5a4fc0', '#6d7480', '#c3c8d0');
  ColorNames: array[0..10] of string = ('red', 'orange', 'yellow', 'green', 'dark-green',
    'blue', 'dark-blue', 'purple', 'pink', 'gray', 'dark-gray');
  NamedColors: array[0..10] of string = ('#d64541', '#e0762b', '#e2b322', '#3f9a52',
    '#1f6b45', '#2f8fd6', '#2a4f9e', '#8250c4', '#d9609a', '#8a919c', '#4b5360');
  ShareColor = '#2f6fc4';
var
  Path: TVectorPath;
  Step, Radius: Double;
  I, Share, Named: Integer;
  Number, Prefix: string;

  function AtX(V: Double): Double;
  begin
    Result := X + V * Step;
  end;

  function AtY(V: Double): Double;
  begin
    Result := Y + V * Step;
  end;

  procedure Circle(Reach: Double);
  begin
    Path.Clear;
    Path.Ellipse(AtX(8 - Reach), AtY(8 - Reach), 2 * Reach * Step, 2 * Reach * Step);
  end;

  { Below a sign, so that it stands out from any color }
  procedure Ground(Width: Double);
  begin
    SetFill(Canvas, FLook.Ground);
    Canvas.StrokeColor := MapColor(FLook.Ground);
    Canvas.StrokeWidth := Width * Step;
    Canvas.DrawPath(Path);
  end;

begin
  Step := Size / 16;
  Path := TVectorPath.Create;
  try
    Share := -1;
    Named := -1;
    Number := '';
    if Copy(Marker, 1, 5) = 'task-' then
      for I := 0 to High(Shares) do
        if Copy(Marker, 6, MaxInt) = Shares[I] then
          Share := I;
    Prefix := Copy(Marker, 1, 5);
    if (Prefix = 'flag-') or (Prefix = 'star-') then
      for I := 0 to High(ColorNames) do
        if Copy(Marker, 6, MaxInt) = ColorNames[I] then
          Named := I;
    if (Length(Marker) = 10) and (Copy(Marker, 1, 9) = 'priority-') and
      (Marker[10] in ['1'..'9']) then
      Number := Marker[10];

    if Share >= 0 then
    begin
      Circle(7);
      Ground(2);
      Circle(6.25);
      SetStroke(Canvas, ShareColor, 1.5 * Step);
      if Share = 8 then
        Canvas.FillColor := MapColor(ShareColor);
      Canvas.DrawPath(Path);
      Path.Clear;
      if Share = 8 then
      begin
        Path.MoveTo(AtX(4.9), AtY(8.3));
        Path.LineTo(AtX(7.1), AtY(10.5));
        Path.LineTo(AtX(11.2), AtY(5.9));
        SetStroke(Canvas, '#ffffff', 1.6 * Step);
        Canvas.DrawPath(Path);
      end
      else if Share > 0 then
      begin
        Path.MoveTo(AtX(8), AtY(8));
        Path.Arc(AtX(8), AtY(8), 3.9 * Step, -90, Share * 45);
        Path.Close;
        SetFill(Canvas, ShareColor);
        Canvas.DrawPath(Path);
      end;
    end
    else if Number <> '' then
    begin
      Circle(7);
      Ground(2);
      SetFill(Canvas, Priorities[Number[1]]);
      Canvas.DrawPath(Path);
      Canvas.Font.Name := DefaultFontName;
      Canvas.Font.Style := [fsBold];
      Canvas.Font.Color := MapColor('#ffffff');
      if Number[1] in ['3', '9'] then
        Canvas.Font.Color := MapColor('#1f2328');
      Canvas.FontSize := 10.5 * Step;
      Canvas.DrawText(AtX(8) - Canvas.TextWidth(Number) / 2, AtY(11.7), Number);
    end
    else if Named >= 0 then
    begin
      if Prefix = 'flag-' then
      begin
        Path.MoveTo(AtX(4), AtY(3.2));
        Path.LineTo(AtX(12.6), AtY(3.2));
        Path.LineTo(AtX(10.5), AtY(6));
        Path.LineTo(AtX(12.6), AtY(8.8));
        Path.LineTo(AtX(4), AtY(8.8));
      end
      else
        for I := 0 to 9 do
        begin
          Radius := 6.4;
          if Odd(I) then
            Radius := 2.9;
          if I = 0 then
            Path.MoveTo(AtX(8), AtY(8.4 - Radius))
          else
            Path.LineTo(AtX(8 + Radius * Sin(Pi / 5 * I)), AtY(8.4 - Radius * Cos(Pi / 5 * I)));
        end;
      Path.Close;
      Ground(3.2);
      SetStroke(Canvas, NamedColors[Named], 1.2 * Step);
      Canvas.FillColor := MapColor(NamedColors[Named]);
      Canvas.DrawPath(Path);
      if Prefix = 'flag-' then
      begin
        Path.Clear;
        Path.MoveTo(AtX(4), AtY(2.4));
        Path.LineTo(AtX(4), AtY(13.8));
        SetStroke(Canvas, NamedColors[Named], 1.6 * Step);
        Canvas.DrawPath(Path);
      end;
    end
    else
    begin
      Circle(5.75);
      SetStroke(Canvas, Color, 1.5 * Step);
      Canvas.DrawPath(Path);
      Circle(1.9);
      SetFill(Canvas, Color);
      Canvas.DrawPath(Path);
    end;
  finally
    Path.Free;
  end;
end;

{ The soft shadow below a box, or a ring around the central one on a dark ground }
procedure TMapPicture.DrawShadow(Canvas: TVectorCanvas; Node: TMapNode);
const
  Steps = 14;
var
  Path: TVectorPath;
  Down, Blur, Inset, Strength, Share, Reach: Double;
  Color: string;
  I: Integer;

  procedure Layer(Spread, Amount: Double);
  begin
    Path.Clear;
    Path.RoundRect(Node.X - Spread, Node.Y - Spread + Down, Node.Width + 2 * Spread,
      Node.Height + 2 * Spread, Max(0, Min(Node.Radius, Node.Height / 2) + Spread));
    SetFill(Canvas, MixColors(FLook.Ground, Color, Amount));
    Canvas.DrawPath(Path);
  end;

begin
  if (Node.Fill = '') or (Node.Kind in [nkSub, nkSummary]) then Exit;
  Path := TVectorPath.Create;
  try
    Down := 0;
    if Node.Kind = nkCentral then
    begin
      if ContrastRatio(FLook.Ground, '#ffffff') > 4.5 then
      begin
        Color := FLook.Band[0];
        Layer(6, 0.08);
        Exit;
      end;
      Color := FLook.Band[5];
      Down := 10;
      Blur := 24;
      Inset := 12;
      Strength := 0.5;
    end
    else
    begin
      { Only a box that has the whole color of its branch lifts off the ground. }
      if FLook.Main.Fill <> tfSolid then Exit;
      Color := FLook.Branches[Node.Branch mod 4].Color;
      Down := 6;
      Blur := 14;
      Inset := 8;
      Strength := 0.6;
    end;
    { From the outside to the middle, each layer a little stronger }
    for I := 1 to Steps do
    begin
      Share := I / Steps;
      Reach := Blur * (1 - Share * 1.5);
      Layer(Reach - Inset, Strength * Share * Share * (3 - 2 * Share));
    end;
  finally
    Path.Free;
  end;
end;

{ The row below the title: labels, then a mark for a note and the link }
procedure TMapPicture.DrawTags(Canvas: TVectorCanvas; Node: TMapNode);
var
  Path: TVectorPath;
  Left, Top, Size, X, Y, Row: Double;
  Text: string;
  I: Integer;
begin
  Path := TVectorPath.Create;
  try
    Top := Node.Y + Node.Height - Node.PaddingY - TagHeight;
    Left := Node.X + Node.PaddingX;
    if Node.Align <> taLeftJustify then
    begin
      Row := -TagGap;
      for I := 0 to TagCount(Node) - 1 do
        Row := Row + TagWidth(Node, I) + TagGap;
      Row := Node.Width - 2 * Node.PaddingX - Row;
      if Node.Align = taCenter then
        Row := Row / 2;
      Left := Left + Row;
    end;
    for I := 0 to TagCount(Node) - 1 do
    begin
      Text := TagText(Node, I);
      { This leaves the font of the label in FMeasure. }
      Size := TagWidth(Node, I);
      Path.Clear;
      Path.RoundRect(Left, Top, Size, TagHeight, TagHeight / 2);
      SetFill(Canvas, Node.TagFill);
      Canvas.DrawPath(Path);
      X := Left + 6;
      Y := Top + 3;
      if Text = '' then
      begin
        Path.Clear;
        Path.MoveTo(X + 2.25, Y + 3);
        Path.LineTo(X + 9.75, Y + 3);
        Path.MoveTo(X + 2.25, Y + 6);
        Path.LineTo(X + 9.75, Y + 6);
        Path.MoveTo(X + 2.25, Y + 9);
        Path.LineTo(X + 6.75, Y + 9);
        SetStroke(Canvas, Node.TagText, 1.5);
        Canvas.DrawPath(Path);
      end
      else
      begin
        X := Left + 8;
        if I >= Length(Node.Tags) then
        begin
          { Two links of a chain }
          Path.Clear;
          Path.MoveTo(X + 3.1, Y + 6.9);
          Path.CurveTo(X + 3.9, Y + 7.75, X + 5.3, Y + 7.75, X + 6.1, Y + 6.9);
          Path.LineTo(X + 7.7, Y + 5.3);
          Path.CurveTo(X + 9.7, Y + 3.3, X + 6.7, Y + 0.3, X + 4.7, Y + 2.3);
          Path.LineTo(X + 4.2, Y + 2.8);
          Path.MoveTo(X + 4.9, Y + 5.1);
          Path.CurveTo(X + 4.1, Y + 4.25, X + 2.7, Y + 4.25, X + 1.9, Y + 5.1);
          Path.LineTo(X + 0.3, Y + 6.7);
          Path.CurveTo(X - 1.7, Y + 8.7, X + 1.3, Y + 11.7, X + 3.3, Y + 9.7);
          Path.LineTo(X + 3.8, Y + 9.2);
          SetStroke(Canvas, Node.TagText, 1.5);
          Canvas.DrawPath(Path);
          X := Left + LinkEdge;
        end;
        if X + TextWidth(Text) > Left + Size - 7 then
        begin
          while (Text <> '') and (X + TextWidth(Text + '…') > Left + Size - 7) do
            repeat
              SetLength(Text, Length(Text) - 1);
            until (Text = '') or (Ord(Text[Length(Text)]) < $80) or
              (Ord(Text[Length(Text)]) >= $C0);
          if (Text <> '') and (Ord(Text[Length(Text)]) >= $C0) then
            SetLength(Text, Length(Text) - 1);
          Text := Text + '…';
        end;
        Canvas.Font.Assign(FMeasure.Font);
        Canvas.FontSize := TagSize;
        Canvas.Font.Color := MapColor(Node.TagText);
        Canvas.DrawText(X, Top + 13, Text);
      end;
      Left := Left + Size + TagGap;
    end;
  finally
    Path.Free;
  end;
end;

procedure TMapPicture.DrawNode(Canvas: TVectorCanvas; Node: TMapNode);
var
  Path: TVectorPath;
  Left, Room, Top, Place, Size, Marks: Double;
  I, J: Integer;
begin
  Path := TVectorPath.Create;
  try
    if (Node.Fill <> '') or ((Node.Border <> '') and not Node.Underlined) then
    begin
      { The outline lies inside of the box. }
      Size := 0;
      if (Node.Border <> '') and not Node.Underlined then
        Size := Node.BorderWidth;
      Path.RoundRect(Node.X + Size / 2, Node.Y + Size / 2, Node.Width - Size,
        Node.Height - Size, Min(Node.Radius, Node.Height / 2) - Size / 2);
      Canvas.FillColor := MapColor(Node.Fill);
      Canvas.StrokeColor := clNone;
      if (Node.Border <> '') and not Node.Underlined then
      begin
        Canvas.StrokeColor := MapColor(Node.Border);
        Canvas.StrokeWidth := Node.BorderWidth;
      end;
      Canvas.DrawPath(Path);
    end;
    if Node.Underlined and (Node.Kind <> nkCentral) then
    begin
      Path.Clear;
      Path.MoveTo(Node.X, Node.Y + Node.Height - Node.BorderWidth / 2);
      Path.LineTo(Node.X + Node.Width, Node.Y + Node.Height - Node.BorderWidth / 2);
      if Node.Level > 1 then
        SetStroke(Canvas, MixColors(FLook.Ground, Node.LineColor, ThemeSubLineOpacity),
          Node.LineWidth)
      else
        SetStroke(Canvas, Node.LineColor, Node.LineWidth);
      Canvas.DrawPath(Path);
    end;

    Top := Node.Y + Node.PaddingY;
    Left := Node.X + Node.PaddingX;
    Room := Node.Width - 2 * Node.PaddingX;
    if Node.ImageName <> '' then
    begin
      Place := Left;
      if Node.Align = taCenter then
        Place := Node.X + (Node.Width - Node.ImageWidth) / 2;
      Canvas.DrawGraphic(Place, Top, Node.ImageWidth, Node.ImageHeight,
        FindImage(Node.ImageName));
      Top := Top + Node.ImageHeight + 6;
    end;
    Size := LineHeight(Node.FontSize);
    SetNodeFont(Canvas, Node);
    for I := 0 to High(Node.Lines) do
    begin
      { The markers stand before the first line, and go with it. }
      Marks := MarkRoom(Node) * Ord(I = 0);
      Place := Left;
      if Node.Align <> taLeftJustify then
      begin
        FMeasure.Font.Assign(Canvas.Font);
        FMeasure.FontSize := Node.FontSize;
        Place := Room - TextWidth(Node.Lines[I]) - Marks;
        if Node.Align = taCenter then
          Place := Place / 2;
        Place := Left + Place;
      end;
      if I = 0 then
      begin
        for J := 0 to High(Node.Markers) do
          DrawMarker(Canvas, Node.Markers[J],
            Place + J * (MarkerSize + MarkerGap) * Node.FontSize,
            Top + (Size - (MarkerSize + 0.1) * Node.FontSize) / 2, MarkerSize * Node.FontSize,
            Node.TextColor);
        SetNodeFont(Canvas, Node);
      end;
      if Node.Lines[I] <> '' then
        Canvas.DrawText(Place + Marks, Top + Size * I + BaselineOf(Node.FontSize),
          Node.Lines[I]);
    end;
    if TagCount(Node) > 0 then
      DrawTags(Canvas, Node);
  finally
    Path.Free;
  end;
end;

procedure TMapPicture.DrawSummary(Canvas: TVectorCanvas; Node: TMapNode);
const
  Curve = 10;
var
  Path: TVectorPath;
  Range: TMapRect;
  Edge, Middle, Bend, Radius: Double;
begin
  Range := RangeExtent(Node.Parent, Node.First, Node.Last);
  Path := TVectorPath.Create;
  try
    if Node.Side = 0 then
    begin
      Edge := Range.Bottom + BracketEdge;
      Radius := Min(Curve, (Range.Right - Range.Left) / 2);
      Bend := Edge + Curve;
      Middle := (Range.Left + Range.Right) / 2;
      Path.MoveTo(Range.Left, Edge);
      Path.CurveTo(Range.Left, Edge + 5, Range.Left + Radius / 2, Bend, Range.Left + Radius, Bend);
      Path.LineTo(Range.Right - Radius, Bend);
      Path.CurveTo(Range.Right - Radius / 2, Bend, Range.Right, Edge + 5, Range.Right, Edge);
      Path.MoveTo(Middle, Bend);
      Path.LineTo(Middle, Bend + Curve);
    end
    else
    begin
      Edge := Range.Right + BracketEdge;
      if Node.Side < 0 then
        Edge := Range.Left - BracketEdge;
      Radius := Min(Curve, (Range.Bottom - Range.Top) / 2);
      Bend := Edge + Curve * Node.Side;
      Middle := (Range.Top + Range.Bottom) / 2;
      Path.MoveTo(Edge, Range.Top);
      Path.CurveTo((Edge + Bend) / 2, Range.Top, Bend, Range.Top + Radius / 2, Bend,
        Range.Top + Radius);
      Path.LineTo(Bend, Range.Bottom - Radius);
      Path.CurveTo(Bend, Range.Bottom - Radius / 2, (Edge + Bend) / 2, Range.Bottom, Edge,
        Range.Bottom);
      Path.MoveTo(Bend, Middle);
      Path.LineTo(Bend + Curve * Node.Side, Middle);
    end;
    SetStroke(Canvas, Node.Border, 1.5);
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TMapPicture.DrawBoundaries(Canvas: TVectorCanvas);
var
  List, Item, Range, Style: TJson;
  Owner: TMapNode;
  R: TMapRect;
  Path: TVectorPath;
  Color, Fill, Title, Shape: string;
  Width, Size: Double;
  I: Integer;
begin
  List := FView.Find('boundaries');
  Path := TVectorPath.Create;
  try
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Owner := FindNode(Item.Find('topicId').AsString);
      if Owner = nil then Continue;
      Range := Item.Find('range');
      if IsText(Range) then
        R := Owner.Extent
      else if Owner.Children.Count > 0 then
        R := RangeExtent(Owner, Trunc(Range.Find('start').AsNumber),
          Trunc(Range.Find('end').AsNumber))
      else
        Continue;
      Title := Item.Find('title').AsString;
      Style := Item.Find('style');
      Color := CleanColor(TextOf(Style.Find('color')));
      if Color = '' then
        Color := MixColors(FLook.Text, FLook.Ground, 0.3);
      Fill := MixColors(FLook.Ground, Color, 0.08);
      if TextOf(Style.Find('fill')) = 'none' then
        Fill := ''
      else if CleanColor(TextOf(Style.Find('fill'))) <> '' then
        Fill := CleanColor(TextOf(Style.Find('fill')));
      Width := ReadLength(TextOf(Style.Find('width')), 1, 20, 1.5);
      R := MapRect(R.Left - BoundaryPad, R.Top - BoundaryPad, R.Right + BoundaryPad,
        R.Bottom + BoundaryPad);
      if Title <> '' then
      begin
        Title := StringReplace(Title, #10, ' ', [rfReplaceAll]);
        R.Top := R.Top - BoundaryTitlePad + BoundaryPad;
        FMeasure.Font.Name := DefaultFontName;
        FMeasure.Font.Style := [fsBold];
        FMeasure.FontSize := 12;
        Size := TextWidth(Title) + 10;
        if R.Right - R.Left < Size + 2 * BoundaryInset then
          if Owner.Side >= 0 then
            R.Right := R.Left + Size + 2 * BoundaryInset
          else
            R.Left := R.Right - Size - 2 * BoundaryInset;
      end;
      Path.Clear;
      Shape := ClassWord(TextOf(Style.Find('shape')), BoundaryShapePrefix);
      if (Shape = 'rect') or (Shape = 'polygon') then
        Path.Rectangle(R.Left, R.Top, R.Right - R.Left, R.Bottom - R.Top)
      else
        Path.RoundRect(R.Left, R.Top, R.Right - R.Left, R.Bottom - R.Top, 10);
      Canvas.FillColor := MapColor(Fill);
      Canvas.StrokeColor := MapColor(Color);
      Canvas.StrokeWidth := Width;
      if Style.Find('pattern') <> nil then
        SetPattern(Canvas, Style.Find('pattern').AsString, Width);
      Canvas.DrawPath(Path);
      Canvas.SetDash([]);
      if Title <> '' then
      begin
        { On a piece of the ground, where the outline stops }
        Path.Clear;
        Path.Rectangle(R.Left + BoundaryInset, R.Top - BoundaryTitleHeight / 2, Size,
          BoundaryTitleHeight);
        SetFill(Canvas, FLook.Ground);
        Canvas.DrawPath(Path);
        Canvas.Font.Name := DefaultFontName;
        Canvas.Font.Style := [fsBold];
        Canvas.FontSize := 12;
        Canvas.Font.Color := MapColor(FLook.Text);
        Canvas.DrawText(R.Left + BoundaryInset + 5, R.Top + 4, Title);
      end;
    end;
  finally
    Path.Free;
  end;
end;

{ Where a line from the middle of a box to a point leaves the box }
procedure LeaveBox(Node: TMapNode; ToX, ToY: Double; out X, Y: Double);
var
  CenterX, CenterY, DX, DY, Share: Double;
begin
  CenterX := Node.X + Node.Width / 2;
  CenterY := Node.Y + Node.Height / 2;
  DX := ToX - CenterX;
  DY := ToY - CenterY;
  Share := 1;
  if Abs(DX) > 0.01 then
    Share := Min(Share, Node.Width / 2 / Abs(DX));
  if Abs(DY) > 0.01 then
    Share := Min(Share, Node.Height / 2 / Abs(DY));
  X := CenterX + DX * Share;
  Y := CenterY + DY * Share;
end;

function TMapPicture.CurveOf(Line: TJson; out Points: array of TPointF): Boolean;
var
  A, B: TMapNode;
  Curve: TJson;
  AX, AY, BX, BY, X, Y, DX, DY, Distance, Bend, Angle: Double;
begin
  A := FindNode(Line.Find('fromId').AsString);
  B := FindNode(Line.Find('toId').AsString);
  { An end can be in a folded branch. }
  Result := (A <> nil) and (B <> nil) and (A <> B);
  if not Result then Exit;
  AX := A.X + A.Width / 2;
  AY := A.Y + A.Height / 2;
  BX := B.X + B.Width / 2;
  BY := B.Y + B.Height / 2;
  Curve := Line.Find('curve');
  if Curve <> nil then
  begin
    { The points of the file are measured from the middle of each topic. }
    Points[1].X := AX + EnsureRange(Curve.Find('from').Find('x').AsNumber, -20000, 20000);
    Points[1].Y := AY + EnsureRange(Curve.Find('from').Find('y').AsNumber, -20000, 20000);
    Points[2].X := BX + EnsureRange(Curve.Find('to').Find('x').AsNumber, -20000, 20000);
    Points[2].Y := BY + EnsureRange(Curve.Find('to').Find('y').AsNumber, -20000, 20000);
  end
  else
  begin
    { Out of the sides that face each other, as in the other versions of the office }
    DX := BX - AX;
    DY := BY - AY;
    Distance := Hypot(DX, DY);
    Bend := EnsureRange(Distance * 0.3, 50, 200);
    if Distance < 150 then
    begin
      X := 200;
      if (A.Side < 0) or ((A.Level = 0) and (DX > 0)) then
        X := -200;
      Points[1].X := AX + X;
      Points[1].Y := AY;
      Points[2].X := BX + X;
      Points[2].Y := BY;
    end
    else if Abs(DX) > Abs(DY) * 1.5 then
    begin
      Points[1].X := AX + Sign(DX) * (A.Width / 2 + Bend);
      Points[1].Y := AY;
      Points[2].X := BX - Sign(DX) * (B.Width / 2 + Bend);
      Points[2].Y := BY;
    end
    else if Abs(DY) > Abs(DX) * 1.5 then
    begin
      Points[1].X := AX;
      Points[1].Y := AY + Sign(DY) * (A.Height / 2 + Bend);
      Points[2].X := BX;
      Points[2].Y := BY - Sign(DY) * (B.Height / 2 + Bend);
    end
    else
    begin
      Angle := ArcTan2(DY, DX);
      Bend := Bend * 0.7;
      Points[1].X := AX + A.Width / 2 * Cos(Angle) + Sign(DX) * Bend;
      Points[1].Y := AY + A.Height / 2 * Sin(Angle) + Sign(DY) * Bend;
      Points[2].X := BX - B.Width / 2 * Cos(Angle) - Sign(DX) * Bend;
      Points[2].Y := BY - B.Height / 2 * Sin(Angle) - Sign(DY) * Bend;
    end;
  end;
  LeaveBox(A, Points[1].X, Points[1].Y, X, Y);
  Points[0].X := X;
  Points[0].Y := Y;
  LeaveBox(B, Points[2].X, Points[2].Y, X, Y);
  Points[3].X := X;
  Points[3].Y := Y;
end;

{ The place on a curve that is next to its middle and where a title covers no topic. When
  there is none it is the one where the title covers least. }
procedure TMapPicture.PlaceTitle(const Points: array of TPointF; Width, Height: Double;
  out X, Y: Double);
const
  Steps = 40;
  Margin = 3;
var
  I, J, Way: Integer;
  T, U, AtX, AtY, Covered, Least, W, H: Double;
begin
  Least := Infinity;
  for I := 0 to Steps - 2 do
    for Way := 0 to 1 do
    begin
      T := 0.5 + I / (2 * Steps) * (1 - 2 * Way);
      U := 1 - T;
      AtX := U * U * U * Points[0].X + 3 * U * U * T * Points[1].X +
        3 * U * T * T * Points[2].X + T * T * T * Points[3].X;
      AtY := U * U * U * Points[0].Y + 3 * U * U * T * Points[1].Y +
        3 * U * T * T * Points[2].Y + T * T * T * Points[3].Y;
      Covered := 0;
      for J := 0 to FNodes.Count - 1 do
      begin
        W := Min(AtX + Width / 2 + Margin, Nodes[J].X + Nodes[J].Width) -
          Max(AtX - Width / 2 - Margin, Nodes[J].X);
        H := Min(AtY + Height / 2 + Margin, Nodes[J].Y + Nodes[J].Height) -
          Max(AtY - Height / 2 - Margin, Nodes[J].Y);
        if (W > 0) and (H > 0) then
          Covered := Covered + W * H;
      end;
      if Covered < Least then
      begin
        Least := Covered;
        X := AtX;
        Y := AtY;
        if Covered = 0 then Exit;
      end;
    end;
end;

procedure TMapPicture.DrawRelationships(Canvas: TVectorCanvas; Titles: Boolean);
var
  List, Item, Style: TJson;
  Points: array[0..3] of TPointF;
  Path: TVectorPath;
  Color, Title, Shape: string;
  Width, X, Y, Room: Double;
  I: Integer;

  function StyleText(const Key: string): string;
  begin
    Result := TextOf(Member(Style, Key));
  end;

  procedure DrawTitle;
  begin
    Title := StringReplace(Item.Find('title').AsString, #10, ' ', [rfReplaceAll]);
    if Title = '' then Exit;
    Canvas.Font.Name := DefaultFontName;
    Canvas.Font.Style := [];
    Canvas.FontSize := 12;
    FMeasure.Font.Assign(Canvas.Font);
    FMeasure.FontSize := 12;
    Room := TextWidth(Title) + 16;
    PlaceTitle(Points, Room, 21, X, Y);
    Path.Clear;
    Path.RoundRect(X - Room / 2, Y - 10.5, Room, 21, 6);
    SetFill(Canvas, FLook.Ground);
    Canvas.DrawPath(Path);
    Canvas.Font.Color := MapColor(FLook.Text);
    Canvas.DrawText(X - Room / 2 + 8, Y + 4, Title);
  end;

  procedure DrawEnd(const Value, Default: string; const From, Tip: TPointF);
  var
    Kind: string;
  begin
    Kind := ClassWord(Value, ArrowShapePrefix);
    if Kind = '' then
      Kind := Default;
    if Kind = 'normal' then
      DrawPoint(Canvas, From.X, From.Y, Tip.X, Tip.Y, 10.4, 6, Width, Color)
    else if Kind <> 'none' then
      DrawArrow(Canvas, From.X, From.Y, Tip.X, Tip.Y, 7 + Width * 1.5, Color);
  end;

begin
  List := FView.Find('relationships');
  Path := TVectorPath.Create;
  try
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      if not CurveOf(Item, Points) then Continue;
      if Titles then
      begin
        DrawTitle;
        Continue;
      end;
      Style := Item.Find('style');
      Color := CleanColor(StyleText('color'));
      if Color = '' then
        Color := MixColors(FLook.Text, FLook.Ground, 0.3);
      Width := ReadLength(StyleText('width'), 1, 20, 1.5);
      Shape := ClassWord(StyleText('shape'), RelationshipShapePrefix);
      Path.Clear;
      Path.MoveTo(Points[0].X, Points[0].Y);
      if Shape = 'straight' then
        Path.LineTo(Points[3].X, Points[3].Y)
      else if (Shape = 'angled') or (Shape = 'zigzag') then
      begin
        Path.LineTo(Points[1].X, Points[1].Y);
        Path.LineTo(Points[2].X, Points[2].Y);
        Path.LineTo(Points[3].X, Points[3].Y);
      end
      else
        Path.CurveTo(Points[1].X, Points[1].Y, Points[2].X, Points[2].Y, Points[3].X,
          Points[3].Y);
      SetStroke(Canvas, Color, Width);
      if StyleText('pattern') = '' then
        Canvas.SetDash([5, 5])
      else
        SetPattern(Canvas, StyleText('pattern'), Width);
      Canvas.DrawPath(Path);
      Canvas.SetDash([]);
      DrawEnd(StyleText('end'), 'normal', Points[2], Points[3]);
      DrawEnd(StyleText('begin'), 'none', Points[1], Points[0]);
    end;
  finally
    Path.Free;
  end;
end;

procedure TMapPicture.Draw(Canvas: TVectorCanvas);
begin
  Draw(Canvas, MapRect(-Infinity, -Infinity, Infinity, Infinity));
end;

procedure TMapPicture.Draw(Canvas: TVectorCanvas; const Area: TMapRect);
const
  { Lines, brackets and knobs reach beyond the topics. }
  Reach = 60;
var
  I: Integer;

  function InArea(const R: TMapRect): Boolean;
  begin
    Result := (R.Right + Reach >= Area.Left) and (R.Left - Reach <= Area.Right) and
      (R.Bottom + Reach >= Area.Top) and (R.Top - Reach <= Area.Bottom);
  end;

  function LineInArea(Node: TMapNode): Boolean;
  var
    R: TMapRect;
  begin
    if Node.Parent = nil then Exit(False);
    { In a timeline the line comes from the topic before. }
    if (FLayout = mlTimeline) and (Node.Parent = FRoot) then Exit(True);
    R := Node.Bounds;
    Include(R, Node.Parent.Bounds);
    if Node.Kind = nkSummary then
      Include(R, Node.Parent.Extent);
    Result := InArea(R);
  end;

begin
  if FRoot = nil then Exit;
  for I := 0 to FNodes.Count - 1 do
    if InArea(Nodes[I].Bounds) then
      DrawShadow(Canvas, Nodes[I]);
  DrawBoundaries(Canvas);
  for I := 0 to FNodes.Count - 1 do
    if LineInArea(Nodes[I]) then
      if Nodes[I].Kind = nkSummary then
        DrawSummary(Canvas, Nodes[I])
      else
        DrawLineTo(Canvas, Nodes[I]);
  DrawRelationships(Canvas, False);
  for I := 0 to FNodes.Count - 1 do
    if InArea(Nodes[I].Bounds) then
    begin
      DrawNode(Canvas, Nodes[I]);
      if Nodes[I].HiddenCount > 0 then
        DrawKnob(Canvas, Nodes[I]);
    end;
  DrawRelationships(Canvas, True);
end;

function TMapPicture.ToSvg(const FallbackFonts: string): string;
var
  Canvas: TSvgCanvas;
  Path: TVectorPath;
  Width, Height: Double;
begin
  { Lines between topics and boundaries can reach out a little. }
  Width := FBounds.Right - FBounds.Left + 2 * Margin;
  Height := FBounds.Bottom - FBounds.Top + 2 * Margin;
  Canvas := TSvgCanvas.Create(Width, Height);
  Path := TVectorPath.Create;
  try
    if FallbackFonts <> '' then
      Canvas.FallbackFonts := FallbackFonts;
    Path.Rectangle(0, 0, Width, Height);
    SetFill(Canvas, FLook.Ground);
    Canvas.DrawPath(Path);
    Canvas.OffsetX := Margin - FBounds.Left;
    Canvas.OffsetY := Margin - FBounds.Top;
    Draw(Canvas);
    Result := Canvas.Content;
  finally
    Path.Free;
    Canvas.Free;
  end;
end;

{ Finding }

function TMapPicture.NodeAt(X, Y: Double): TMapNode;
var
  I: Integer;
begin
  for I := FNodes.Count - 1 downto 0 do
  begin
    Result := Nodes[I];
    if (X >= Result.X - 2) and (X <= Result.X + Result.Width + 2) and (Y >= Result.Y - 1) and
      (Y <= Result.Y + Result.Height + 1) then Exit;
  end;
  Result := nil;
end;

procedure TMapPicture.KnobPlace(Node: TMapNode; out X, Y: Double);
begin
  X := Node.X + Node.Width + KnobRadius + 4;
  Y := Node.Y + Node.Height / 2;
  if Node.Underlined then
    Y := Node.Y + Node.Height - 1;
  if FLayout = mlDown then
  begin
    X := Node.X + Node.Width / 2;
    Y := Node.Y + Node.Height + KnobRadius + 3;
  end
  else if FLayout in [mlTree, mlTimeline] then
  begin
    { On the line that runs down from the topic }
    X := Node.X + ListTrunk;
    Y := Node.Y + Node.Height + KnobRadius + 2;
  end
  else if Node.Side < 0 then
    X := Node.X - KnobRadius - 4;
end;

function TMapPicture.KnobAt(X, Y: Double; Selected: TMapNode): TMapNode;
var
  I: Integer;
  PX, PY: Double;
begin
  for I := 0 to FNodes.Count - 1 do
  begin
    Result := Nodes[I];
    if (Result.HiddenCount = 0) and
      not ((Result = Selected) and (Result.Level > 0) and (Result.Children.Count > 0)) then
      Continue;
    KnobPlace(Result, PX, PY);
    if Hypot(X - PX, Y - PY) <= KnobRadius + 2 then Exit;
  end;
  Result := nil;
end;

{ A button beside a topic: plus where the branch is folded, minus where it is open }
procedure TMapPicture.DrawKnob(Canvas: TVectorCanvas; Node: TMapNode);
var
  Path: TVectorPath;
  X, Y: Double;
begin
  KnobPlace(Node, X, Y);
  Path := TVectorPath.Create;
  try
    Path.Ellipse(X - KnobRadius + 0.5, Y - KnobRadius + 0.5, KnobRadius * 2 - 1,
      KnobRadius * 2 - 1);
    Canvas.FillColor := MapColor('#ffffff');
    Canvas.StrokeColor := MapColor('#d7dbe0');
    Canvas.StrokeWidth := 1;
    Canvas.DrawPath(Path);
    Path.Clear;
    Path.Rectangle(X - 3, Y - 1, 6, 2);
    if Node.HiddenCount > 0 then
      Path.Rectangle(X - 1, Y - 3, 2, 6);
    SetFill(Canvas, '#5c6066');
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TMapPicture.DrawHandles(Canvas: TVectorCanvas; const Id: string; Color: TColor);
var
  List: TJson;
  Points: array[0..3] of TPointF;
  Path: TVectorPath;
  I: Integer;
begin
  List := FView.Find('relationships');
  Path := TVectorPath.Create;
  try
    for I := 0 to List.Count - 1 do
      if (List[I].Find('id').AsString = Id) and CurveOf(List[I], Points) then
      begin
        Path.MoveTo(Points[0].X, Points[0].Y);
        Path.CurveTo(Points[1].X, Points[1].Y, Points[2].X, Points[2].Y, Points[3].X,
          Points[3].Y);
        Canvas.FillColor := clNone;
        Canvas.StrokeColor := Color;
        Canvas.StrokeWidth := 2;
        Canvas.DrawPath(Path);
        Path.Clear;
        Path.Ellipse(Points[0].X - 4, Points[0].Y - 4, 8, 8);
        Path.Ellipse(Points[3].X - 4, Points[3].Y - 4, 8, 8);
        Canvas.FillColor := Color;
        Canvas.StrokeColor := clNone;
        Canvas.DrawPath(Path);
        Break;
      end;
  finally
    Path.Free;
  end;
end;

function TMapPicture.RelationshipAt(X, Y, Reach: Double): string;
const
  Steps = 32;
var
  List: TJson;
  Points: array[0..3] of TPointF;
  I, J: Integer;
  T, U, PX, PY: Double;
begin
  List := FView.Find('relationships');
  for I := List.Count - 1 downto 0 do
    if CurveOf(List[I], Points) then
      for J := 0 to Steps do
      begin
        T := J / Steps;
        U := 1 - T;
        PX := U * U * U * Points[0].X + 3 * U * U * T * Points[1].X +
          3 * U * T * T * Points[2].X + T * T * T * Points[3].X;
        PY := U * U * U * Points[0].Y + 3 * U * U * T * Points[1].Y +
          3 * U * T * T * Points[2].Y + T * T * T * Points[3].Y;
        if Hypot(X - PX, Y - PY) <= Reach then Exit(List[I].Find('id').AsString);
      end;
  Result := '';
end;

end.
