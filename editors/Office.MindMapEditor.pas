{ The editor for mind maps: its menus and tools, and the panels to the right of a map. These are
  the theme, the format of a topic, and the note of one. One of them is open at a time. }
unit Office.MindMapEditor;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.Menus, Vcl.Dialogs,
  Vcl.VectorGraphics, Office.Ui, Office.MindMapView, Office.Editor, Office.Chrome, Office.Panels;

type
  TMapPanel = class(TSidePanel)
  private
    FMap: TMindMapView;
  public
    { The map that the panel is about. Show it anew after each change. }
    procedure ShowMap(AMap: TMindMapView); virtual;
    property Map: TMindMapView read FMap;
  end;

  TThemePanel = class(TMapPanel)
  private
    FTheme: Integer;
    { The menu items for the theme, which know how to set it }
    FMenus: array[0..2] of TMenuItem;
    FRainbowItem, FTaperedItem: TMenuItem;
    procedure DrawOption(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawSkeleton(ACanvas: TVectorCanvas; Part: TUiPart; X, Y, Wide: Double);
    procedure DrawBand(ACanvas: TVectorCanvas; Part: TUiPart; X, Y, Wide: Double);
    procedure DrawGround(ACanvas: TVectorCanvas; Part: TUiPart; X, Y, Wide: Double);
  protected
    function ArrangeBody(Left, Top, Wide: Double): Double; override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure SetItems(Skeletons, Bands, Grounds, Rainbow, Tapered: TMenuItem);
    { The number of the theme, see Office.Xmind.Theme }
    property Theme: Integer read FTheme write FTheme;
  end;

  TFormatPanel = class(TMapPanel)
  private
    FClearItem, FBoldItem, FItalicItem, FUnderlineItem, FStrikeItem: TMenuItem;
    FPopup: TPopupMenu;
    FPopupStyle: string;
    FShowsLines: Boolean;
    procedure AlignClick(Sender: TObject);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    procedure ShapeClick(Sender: TObject);
    procedure SizeClick(Sender: TObject);
    procedure TabClick(Sender: TObject);
  protected
    function ArrangeBody(Left, Top, Wide: Double): Double; override;
    { What is set on the topic itself }
    function StyleOf(const Name: string): string; override;
    procedure SetStyle(const Name, Value: string); override;
    procedure GetColors(var Colors: array of string; out Caption: string); override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure SetItems(Clear, Bold, Italic, Underline, Strike: TMenuItem);
  end;

  TNotePanel = class(TMapPanel)
  private
    FNote: TMemo;
    FTopic: string;
    procedure DrawField(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure NoteEnter(Sender: TObject);
    procedure NoteExit(Sender: TObject);
  protected
    function ArrangeBody(Left, Top, Wide: Double): Double; override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure ShowMap(AMap: TMindMapView); override;
    { Puts what was typed into the topic it was typed for }
    procedure Commit;
    { The map is about to go }
    procedure Forget;
    property Note: TMemo read FNote;
  end;

  { A mind map }
  TMindMapPage = class(TDocumentPage)
  private
    FView: TMindMapView;
    procedure MapReject(Sender: TObject);
  protected
    procedure MakeView; override;
    procedure Silence; override;
    function GetControl: TWinControl; override;
    function GetModified: Boolean; override;
    procedure DoLoad(const AFileName, Password: string); override;
    procedure DoSave(const AFileName: string); override;
  public
    class function Kind: string; override;
    class function Reads(const AFileName: string): Boolean; override;
    class function ProblemOf(E: Exception): string; override;
    procedure SetUpDialog(Dialog: TSaveDialog; const Name: string); override;
    { For the selected topic. Labels are separated by commas. }
    procedure SetLabels(const Text: string);
    procedure SetLink(const Text: string);
    procedure EndEdit; override;
    function IsTyping: Boolean; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    function CanFit: Boolean; override;
    procedure ZoomToFit; override;
    property View: TMindMapView read FView;
  end;

  { The menus "토픽" and "지도". They work on the map in front. }
  TMindMapCommands = class(TOfficeCommands)
  private
    FBandMenu, FGroundMenu, FLayoutMenu, FMapMenu, FSkeletonMenu, FTopicMenu: TMenuItem;
    FColors: TColorDialog;
    FFormat: TFormatPanel;
    FItems: TStringList;
    FNotes: TNotePanel;
    FPage: TDocumentPage;
    FPanel: TMapPanel;
    FTheme: TThemePanel;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    procedure AddTools(Ribbon: TRibbon);
    function GetItem(const Name: string): TMenuItem;
    function GetView: TMindMapView;
    { The number of the theme that the map has }
    function ThemeNumber: Integer;
    procedure ClosePanel(Sender: TObject);
    procedure ExportOutlineClick(Sender: TObject);
    procedure FoldAllClick(Sender: TObject);
    procedure ImportOutlineClick(Sender: TObject);
    procedure SheetClick(Sender: TObject);
    procedure ShowPanel(APanel: TMapPanel);
    procedure BoldClick(Sender: TObject);
    procedure BoundaryClick(Sender: TObject);
    procedure ChildClick(Sender: TObject);
    procedure ClearStyleClick(Sender: TObject);
    procedure ColorClick(Sender: TObject);
    procedure ConnectClick(Sender: TObject);
    procedure DecorationClick(Sender: TObject);
    procedure DeleteClick(Sender: TObject);
    procedure EditTitleClick(Sender: TObject);
    procedure FoldClick(Sender: TObject);
    procedure ItalicClick(Sender: TObject);
    procedure LabelsClick(Sender: TObject);
    procedure LayoutClick(Sender: TObject);
    procedure LinkClick(Sender: TObject);
    procedure PanelClick(Sender: TObject);
    procedure RainbowClick(Sender: TObject);
    procedure SiblingClick(Sender: TObject);
    procedure SummaryClick(Sender: TObject);
    procedure TaperedClick(Sender: TObject);
    procedure ThemeClick(Sender: TObject);
  public
    constructor CreateIn(AEditor: TOfficeEditor); override;
    destructor Destroy; override;
    class function PageClass: TDocumentPageClass; override;
    class function NewName: string; override;
    class function NewCaption: string; override;
    class function NewKeys: TShortCut; override;
    class function Masks: string; override;
    class function MakesSvg: Boolean; override;
    { The document in front. The menus are also there while there is none. }
    procedure ShowPage(APage: TDocumentPage); override;
    procedure Commit; override;
    procedure Forget(APage: TDocumentPage); override;
    procedure ShowBar(Bar: TSheetBar); override;
    procedure SelectSheet(Index: Integer); override;
    procedure AddSheet; override;
    procedure RenameSheet; override;
    procedure DeleteSheet; override;
    function ToSvg: string; override;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property TopicMenu: TMenuItem read FTopicMenu;
    property LayoutMenu: TMenuItem read FLayoutMenu;
    property SkeletonMenu: TMenuItem read FSkeletonMenu;
    property BandMenu: TMenuItem read FBandMenu;
    property GroundMenu: TMenuItem read FGroundMenu;
    property Notes: TNotePanel read FNotes;
    { The panel that is open, or nil }
    property Panel: TMapPanel read FPanel;
    property View: TMindMapView read GetView;
  end;

  { Mind maps as a component. See TOfficeEditor. }
  TOfficeMindMap = class(TOfficeEditor)
  private
    FTools: TMindMapCommands;
    function GetView: TMindMapView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TMindMapCommands read FTools;
    { The document in front, or nil }
    property View: TMindMapView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Backend, Vcl.Forms, Office.Json, Office.Xmind.Types,
  Office.Xmind.Document, Office.Xmind.Picture, Office.Xmind.Theme, Office.Xmind.View,
  Office.Prompt;

const
  { From the title of a value to the next one }
  GroupPitch = 63;

{ TMapPanel }

procedure TMapPanel.ShowMap(AMap: TMindMapView);
begin
  FMap := AMap;
  if Visible then
    Renew;
end;

{ TThemePanel }

constructor TThemePanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Title := '지도 테마';
end;

procedure TThemePanel.SetItems(Skeletons, Bands, Grounds, Rainbow, Tapered: TMenuItem);
begin
  FMenus[0] := Skeletons;
  FMenus[1] := Bands;
  FMenus[2] := Grounds;
  FRainbowItem := Rainbow;
  FTaperedItem := Tapered;
end;

function TThemePanel.ArrangeBody(Left, Top, Wide: Double): Double;
const
  Titles: array[0..2] of string = ('모양', '색', '바탕');
  Columns: array[0..2] of Integer = (2, 2, 3);
  Heights: array[0..2] of Integer = (100, 57, 78);
  Gap = 6;
var
  Group, I: Integer;
  Room: Double;
  Part: TUiPart;
begin
  Result := Top;
  if FMenus[0] = nil then Exit;
  for Group := 0 to 2 do
  begin
    AddHeading(Left + 2, Result, Titles[Group]);
    Result := Result + 23;
    Room := (Wide - Gap * (Columns[Group] - 1)) / Columns[Group];
    for I := 0 to FMenus[Group].Count - 1 do
    begin
      Part := AddPart(upCustom, Left + (I mod Columns[Group]) * (Room + Gap),
        Result + (I div Columns[Group]) * (Heights[Group] + Gap + 1), Room, Heights[Group],
        FMenus[Group][I].Caption);
      Part.Item := FMenus[Group][I];
      Part.Tag := I;
      Part.Data := IntToStr(Group);
      Part.OnDraw := DrawOption;
    end;
    Result := Result + ((FMenus[Group].Count - 1) div Columns[Group] + 1) *
      (Heights[Group] + Gap + 1) + 7;
  end;
  AddHeading(Left + 2, Result, '선');
  Part := AddPart(upSwitch, Left + 2, Result + 24, Wide, 28, FTaperedItem.Caption);
  Part.Item := FTaperedItem;
  Part := AddPart(upSwitch, Left + 2, Result + 52, Wide, 28, FRainbowItem.Caption);
  Part.Item := FRainbowItem;
  Result := AddWrapped(Left + 2, Result + 90, Wide, '테마는 시트마다 따로 고릅니다.', 12,
    UiSecondary);
end;

procedure TThemePanel.DrawOption(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Ink: TColor;
  X, Y, Wide: Double;
begin
  Ink := UiSecondary;
  if Part.IsChecked then
  begin
    Ink := UiAccentDark;
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiAccentSoft, UiAccent);
  end
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiHover);
  X := Part.X + 7;
  Y := Part.Y + 5;
  Wide := Part.Width - 14;
  case StrToInt(Part.Data) of
    0: DrawSkeleton(ACanvas, Part, X, Y, Wide);
    1: DrawBand(ACanvas, Part, X, Y, Wide);
  else
    DrawGround(ACanvas, Part, X, Y, Wide);
  end;
  DrawLabel(ACanvas, Part.X + 9, Part.Y + Part.Height - 14, Part.Caption, 12, Ink);
end;

{ The small pictures are maps in the colors of the theme that they stand for. }

procedure Curve(Canvas: TVectorCanvas; const Points: array of Double; Color: TColor;
  Width: Double; Tail: Double = 0);
var
  Path: TVectorPath;
begin
  Path := TVectorPath.Create;
  try
    Path.MoveTo(Points[0], Points[1]);
    Path.CurveTo(Points[2], Points[3], Points[4], Points[5], Points[6], Points[7]);
    if Tail <> 0 then
      Path.LineTo(Points[6] + Tail, Points[7]);
    Canvas.FillColor := clNone;
    Canvas.StrokeColor := Color;
    Canvas.StrokeWidth := Width;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure Topic(Canvas: TVectorCanvas; X, Y, Width, Height, Radius: Double;
  const Colors: TThemeColors; Outlined: Boolean; TextWidth: Double);
var
  Border: TColor;
begin
  Border := clNone;
  if Outlined then
    Border := MapColor(Colors.Border);
  DrawBox(Canvas, X, Y, Width, Height, Min(Radius, Height / 2), MapColor(Colors.Fill), Border,
    1.25);
  DrawBox(Canvas, X + (Width - TextWidth) / 2 - 1, Y + Height / 2 - 1.125, TextWidth + 2, 2.25,
    1.1, MapColor(Colors.Text));
end;

{ Draws on a grid that is Grid wide, at a place of the surface }
procedure TThemePanel.DrawSkeleton(ACanvas: TVectorCanvas; Part: TUiPart; X, Y, Wide: Double);
var
  Look: TThemeLook;
  OldX, OldY, OldScale, Middle, Base, From, Target: Double;
  Branch, I: Integer;
  Underlined: Boolean;
  Line: TColor;
begin
  Look := ThemeLook(ThemeId(Part.Tag * 24 + FTheme mod 24));
  OldX := ACanvas.OffsetX;
  OldY := ACanvas.OffsetY;
  OldScale := ACanvas.Scale;
  ACanvas.OffsetX := ACanvas.MapX(X);
  ACanvas.OffsetY := ACanvas.MapY(Y);
  ACanvas.Scale := OldScale * Wide / 120;
  DrawBox(ACanvas, 0, 0, 120, 68, 5, MapColor(Look.Ground), UiBorder);
  Underlined := Look.Main.Border = tbUnderline;
  for Branch := 0 to 1 do
  begin
    Middle := 15 + 38 * Branch;
    Base := Middle + 6;
    From := Middle;
    if Underlined then
      From := Base;
    Line := MapColor(Look.Branches[Branch].Color);
    Curve(ACanvas, [45, 34, 55, 34, 54, From, 64, From], Line, 1.75, 30 * Ord(Underlined));
    Line := MixColor(MapColor(Look.Ground), Line, ThemeSubLineOpacity);
    for I := 0 to 1 do
    begin
      Target := Middle - 6 + 12 * I;
      if Underlined then
        Target := Target + 3.5;
      if Look.SubBranch = tbRoundedElbow then
        DrawLines(ACanvas, Format('M94 %dH97V%dH100', [Round(From), Round(Target)]), Line, 1.1)
      else
        Curve(ACanvas, [94, From, 97.5, From, 97, Target, 100.5, Target], Line, 1.1,
          12.5 * Ord(Underlined));
      Target := Middle - 6 + 12 * I;
      if Look.Branches[Branch].Sub.Fill <> '' then
        DrawBox(ACanvas, 100, Target - 3.75, 14, 7.5, 2.5,
          MapColor(Look.Branches[Branch].Sub.Fill));
      DrawBox(ACanvas, 102.5, Target - 0.9, 10 - Ord(Look.Branches[Branch].Sub.Fill <> ''), 1.8,
        0.9, MixColor(MapColor(Look.Ground), MapColor(Look.Branches[Branch].Sub.Text), 0.8));
    end;
    Topic(ACanvas, 64, Middle - 6, 30, 12, Look.Main.Radius, Look.Branches[Branch].Main,
      Look.Main.Border = tbOutline, 16 + 8 * Ord(Underlined));
  end;
  Topic(ACanvas, 9, 25, 36, 18, Look.Central.Radius * 0.45, Look.CentralColors,
    Look.CentralColors.Border <> '', 20);
  ACanvas.OffsetX := OldX;
  ACanvas.OffsetY := OldY;
  ACanvas.Scale := OldScale;
end;

procedure TThemePanel.DrawBand(ACanvas: TVectorCanvas; Part: TUiPart; X, Y, Wide: Double);
var
  Look: TThemeLook;
  I: Integer;
  Back: TColor;
begin
  Look := ThemeLook(ThemeId(Part.Tag * 3));
  for I := 0 to High(Look.Band) do
    { Each reaches below the next one, so that no line shows between them }
    DrawBox(ACanvas, X + I * Wide / 6, Y, Wide - I * Wide / 6, 23, 0, MapColor(Look.Band[I]));
  Back := UiSurface;
  if Part.IsChecked then
    Back := UiAccentSoft
  else if Part.IsHot then
    Back := UiHover;
  DrawCorners(ACanvas, X, Y, Wide, 23, 5, Back, UiBorder);
end;

procedure TThemePanel.DrawGround(ACanvas: TVectorCanvas; Part: TUiPart; X, Y, Wide: Double);
var
  Look: TThemeLook;
  OldX, OldY, OldScale, EndX, EndY, Side: Double;
  I: Integer;
  Line: TColor;
  Colors: TThemeColors;
begin
  Look := ThemeLook(ThemeId(FTheme div 3 * 3 + Part.Tag));
  OldX := ACanvas.OffsetX;
  OldY := ACanvas.OffsetY;
  OldScale := ACanvas.Scale;
  ACanvas.OffsetX := ACanvas.MapX(X);
  ACanvas.OffsetY := ACanvas.MapY(Y);
  ACanvas.Scale := OldScale * Wide / 72;
  DrawBox(ACanvas, 0, 0, 72, 44, 5, MapColor(Look.Ground), UiBorder);
  for I := 0 to 3 do
  begin
    Side := 1 - 2 * (I div 2);
    EndX := 36 + 22 * Side;
    EndY := 9 + 26 * (I mod 2);
    Line := MapColor(Look.Branches[I].Color);
    Curve(ACanvas, [36 + 10 * Side, 22, 36 + 17 * Side, 22, EndX - 7 * Side, EndY, EndX, EndY],
      Line, 1.5);
    DrawBox(ACanvas, Min(EndX, EndX + 8 * Side) - 1.5, EndY - 1.75, 11, 3.5, 1.7, Line);
  end;
  Colors := Look.CentralColors;
  if Colors.Fill = '' then
    Colors.Fill := Look.Ground;
  Colors.Text := Colors.Fill;
  Topic(ACanvas, 24, 16, 24, 12, 5, Colors, Colors.Border <> '', 0);
  ACanvas.OffsetX := OldX;
  ACanvas.OffsetY := OldY;
  ACanvas.Scale := OldScale;
end;

{ TFormatPanel }

constructor TFormatPanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Title := '서식';
  FPopup := TPopupMenu.Create(Self);
end;

procedure TFormatPanel.SetItems(Clear, Bold, Italic, Underline, Strike: TMenuItem);
begin
  FClearItem := Clear;
  FBoldItem := Bold;
  FItalicItem := Italic;
  FUnderlineItem := Underline;
  FStrikeItem := Strike;
end;

function TFormatPanel.StyleOf(const Name: string): string;
begin
  Result := '';
  if (Map = nil) or (Map.Selected = nil) then Exit;
  Result := TextOf(Member(Member(Member(Map.Editor.FindTopic(Map.SelectedId), 'style'),
    'properties'), Name));
end;

procedure TFormatPanel.GetColors(var Colors: array of string; out Caption: string);
var
  I: Integer;
begin
  Caption := '테마 색';
  for I := 0 to 5 do
    Colors[I] := Map.Picture.Look.Band[I];
  Colors[6] := '#ffffff';
  Colors[7] := '#d7dbe0';
  Colors[8] := '#6b7079';
  Colors[9] := '#232425';
end;

procedure TFormatPanel.SetStyle(const Name, Value: string);
begin
  if Map <> nil then
    Map.SetTopicStyle(Name, Value);
  Renew;
end;

const
  Widths: array[0..4] of string = ('1pt', '2pt', '3pt', '4pt', '6pt');
  WidthNames: array[0..4] of string = ('1 pt', '2 pt', '3 pt', '4 pt', '6 pt');
  Patterns: array[0..5] of string = ('solid', 'dash', 'dot', 'dash-dot', 'dash-dot-dot',
    'round-dot');
  PatternNames: array[0..5] of string = ('실선', '파선', '사각 점선', '파선-점선', '파선-점선-점선',
    '둥근 점선');
  Cases: array[0..3] of string = ('', 'uppercase', 'lowercase', 'capitalize');
  CaseNames: array[0..3] of string = ('입력한 그대로', '모두 대문자', '모두 소문자',
    '단어 첫 글자만 대문자');

function NameOf(const Value: string; const Values, Names: array of string;
  const Default: string): string;
var
  I: Integer;
begin
  for I := 0 to High(Values) do
    if Values[I] = Value then Exit(Names[I]);
  Result := Default;
end;

function TFormatPanel.ArrangeBody(Left, Top, Wide: Double): Double;
const
  Aligns: array[0..2] of string = ('left', 'center', 'right');
  AlignIcons: array[0..2] of string = ('AlignLeft', 'AlignCenter', 'AlignRight');
  AlignHints: array[0..2] of string = ('왼쪽 정렬', '가운데 정렬', '오른쪽 정렬');
  Shapes: array[0..5] of string = ('curve', 'straight', 'elbow', 'roundedElbow',
    'arrowedCurve', 'none');
  ShapeIcons: array[0..5] of string = ('LineCurve', 'LineStraight', 'LineElbow',
    'LineRoundedElbow', 'LineArrowedCurve', 'LineNone');
  ShapeHints: array[0..5] of string = ('곡선', '직선', '꺾은선', '둥근 꺾은선', '화살표 곡선',
    '선 없음');
var
  Node: TMapNode;
  Y, Cell: Double;

  function Add(Kind: TUiPartKind; X, Wide: Double; const Caption: string;
    Click: TNotifyEvent; const Data: string = ''; Tag: Integer = 0): TUiPart;
  begin
    Result := AddPart(Kind, X, Y, Wide, 28, Caption);
    Result.OnClick := Click;
    Result.Data := Data;
    Result.Tag := Tag;
  end;

  procedure AddCell(Index: Integer; const Icon, Hint: string; Item: TMenuItem;
    Click: TNotifyEvent; const Data: string; Checked: Boolean);
  var
    Part: TUiPart;
  begin
    Part := Add(upOutline, Left + Index * (Cell + 4), Cell, '', Click, Data);
    Part.Icon := Icon;
    Part.Hint := Hint;
    Part.Item := Item;
    Part.Checked := Checked;
  end;

  procedure Group(const Caption: string);
  begin
    AddHeading(Left + 2, Y, Caption);
    Y := Y + 24;
  end;

var
  I: Integer;
  Part: TUiPart;
  Text: string;
begin
  Y := Top;
  Node := nil;
  if Map <> nil then
    Node := Map.Selected;
  if Node = nil then
    Exit(AddWrapped(Left + 2, Y, Wide - 4, '토픽을 고르면 서식을 바꿀 수 있습니다.', 13,
      UiSecondary));
  Cell := (Wide - 7 * 4) / 8;
  Part := Add(upOutline, Left, Ceil(WidthOf('서식 지우기', 13)) + 26, '서식 지우기', nil);
  Part.Item := FClearItem;
  Y := Y + 44;

  { The two groups. The central topic has no line of its own. }
  if Node.Parent <> nil then
  begin
    AddPart(upFrame, Left, Y, Wide, 34);
    for I := 0 to 1 do
    begin
      Part := AddPart(upQuick, Left + 3 + I * (Wide - 6) / 2, Y + 3, (Wide - 6) / 2, 28);
      Part.Caption := NameOf(IntToStr(I), ['0', '1'], ['글자', '선'], '');
      Part.Checked := FShowsLines = (I = 1);
      Part.Bold := Part.Checked;
      Part.Tag := I;
      Part.OnClick := TabClick;
      if not Part.Checked then
        Part.Color := UiSecondary;
    end;
    Y := Y + 50;
  end;

  if FShowsLines and (Node.Parent <> nil) then
  begin
    Group('모양');
    for I := 0 to High(Shapes) do
      AddCell(I, ShapeIcons[I], ShapeHints[I], nil, ShapeClick, Shapes[I],
        Node.LineClass = Shapes[I]);
    Y := Y + GroupPitch - 24;
    Group('색');
    Y := AddColor(Left, Y, Wide, 'line-color', '자동') + GroupPitch - 52;
    Group('굵기');
    Text := FormatFloat('0.#', Node.LineWidth) + ' pt';
    if StyleOf('line-width') = '' then
      Text := '자동';
    Add(upDrop, Left, Wide, NameOf(StyleOf('line-width'), Widths, WidthNames, Text), ListClick,
      'line-width');
    Y := Y + GroupPitch - 24;
    Group('선 종류');
    Text := Node.LinePattern;
    if Text = '' then
      Text := 'solid';
    Add(upDrop, Left, Wide, NameOf(Text, Patterns, PatternNames, '실선'), ListClick,
      'line-pattern');
    Exit(Y + 28);
  end;

  Group('글꼴');
  Text := Node.FontName;
  if Text = '' then
    Text := '기본 글꼴';
  Add(upDrop, Left, Wide, Text, ListClick, 'fo:font-family');
  Y := Y + GroupPitch - 24;
  Group('크기(pt)');
  Part := Add(upOutline, Left, 32, '', SizeClick, 'smaller', -1);
  Part.Icon := 'Minus';
  Part.Hint := '글자 작게';
  Part := AddPart(upField, Left + 36, Y, 82, 28, FormatFloat('0.#', Round(Node.FontSize * 1.5) / 2));
  Part.Center := True;
  Part.Data := 'size';
  Part := Add(upOutline, Left + 122, 32, '', SizeClick, 'larger', 1);
  Part.Icon := 'Plus';
  Part.Hint := '글자 크게';
  Y := Y + GroupPitch - 24;
  Group('모양');
  AddCell(0, 'Bold', '굵게', FBoldItem, nil, '', False);
  AddCell(1, 'Italic', '기울임꼴', FItalicItem, nil, '', False);
  AddCell(2, 'Underline', '밑줄', FUnderlineItem, nil, '', False);
  AddCell(3, 'Strike', '취소선', FStrikeItem, nil, '', False);
  Y := Y + GroupPitch - 24;
  Group('글자 색');
  Y := AddColor(Left, Y, Wide, 'fo:color', '테마대로') + GroupPitch - 52;
  Group('채우기 색');
  Y := AddColor(Left, Y, Wide, 'svg:fill', '테마대로') + GroupPitch - 52;
  Group('정렬');
  Text := StyleOf('fo:text-align');
  if Text = '' then
    Text := 'center';
  for I := 0 to 2 do
    AddCell(I, AlignIcons[I], AlignHints[I], nil, AlignClick, Aligns[I],
      Text = Aligns[I]);
  Y := Y + GroupPitch - 24;
  Group('영문 대소문자');
  Add(upDrop, Left, Wide, NameOf(StyleOf('fo:text-transform'), Cases, CaseNames, CaseNames[0]),
    ListClick, 'fo:text-transform');
  Result := Y + 28;
end;

procedure TFormatPanel.TabClick(Sender: TObject);
begin
  FShowsLines := TUiPart(Sender).Tag = 1;
  Palette := '';
  Renew;
end;

procedure TFormatPanel.AlignClick(Sender: TObject);
begin
  SetStyle('fo:text-align', TUiPart(Sender).Data);
end;

procedure TFormatPanel.ShapeClick(Sender: TObject);
begin
  SetStyle('line-class', BranchLinePrefix + TUiPart(Sender).Data);
end;

procedure TFormatPanel.SizeClick(Sender: TObject);
begin
  SetStyle('fo:font-size', Format('%dpt', [EnsureRange(Round(Map.Selected.FontSize * 0.75) +
    TUiPart(Sender).Tag, 6, 96)]));
end;

procedure TFormatPanel.ListClick(Sender: TObject);
var
  Part: TUiPart;

  procedure Fill(const Values, Names: array of string);
  var
    I: Integer;
    Item: TMenuItem;
  begin
    for I := 0 to High(Values) do
    begin
      Item := NewItem(Names[I], scNone, ListPick, FPopup);
      Item.Hint := Values[I];
      Item.RadioItem := True;
      Item.Checked := Names[I] = Part.Caption;
      FPopup.Items.Add(Item);
    end;
  end;

var
  I: Integer;
begin
  Part := TUiPart(Sender);
  FPopupStyle := Part.Data;
  FPopup.Items.Clear;
  if FPopupStyle = 'line-width' then
  begin
    Fill([''], ['자동']);
    Fill(Widths, WidthNames);
  end
  else if FPopupStyle = 'line-pattern' then
    Fill(Patterns, PatternNames)
  else if FPopupStyle = 'fo:text-transform' then
    Fill(Cases, CaseNames)
  else
  begin
    Fill([''], ['기본 글꼴']);
    for I := 0 to Screen.Fonts.Count - 1 do
      { The ones with a dot are those of the system for itself. }
      if Copy(Screen.Fonts[I], 1, 1) <> '.' then
        Fill([Screen.Fonts[I]], [Screen.Fonts[I]]);
  end;
  FPopup.PopupAt(Self, Round(Part.X), Round(Part.Y - Scroll + Part.Height + 2));
end;

procedure TFormatPanel.ListPick(Sender: TObject);
begin
  SetStyle(FPopupStyle, TMenuItem(Sender).Hint);
end;

{ TNotePanel }

constructor TNotePanel.Create(AOwner: TComponent);
begin
  FNote := TMemo.Create(Self);
  inherited Create(AOwner);
  Title := '메모';
  FNote.Parent := Self;
  FNote.BorderStyle := bsNone;
  FNote.ParentFont := False;
  FNote.Font.Height := -13;
  FNote.Font.Color := UiText;
  FNote.Color := UiSubtle;
  FNote.ScrollBars := ssVertical;
  FNote.OnEnter := NoteEnter;
  FNote.OnExit := NoteExit;
end;

function TNotePanel.ArrangeBody(Left, Top, Wide: Double): Double;
var
  Node: TMapNode;
  Part: TUiPart;
  Room: Double;
begin
  Node := nil;
  if Map <> nil then
    Node := Map.Selected;
  FNote.Visible := Node <> nil;
  Result := 0;
  if Node = nil then
  begin
    AddWrapped(Left, Top, Wide, '토픽을 고르면 그 메모가 여기에 열립니다.', 13, UiSecondary);
    Exit;
  end;
  AddText(Left, Top, Wide, StringReplace(Node.Title, #10, ' ', [rfReplaceAll]), 13, UiText, True);
  Room := Max(60, Height - Top - 28 - 38);
  { The memo has no frame of its own, so that this one can be round. }
  Part := AddPart(upCustom, Left, Top + 28, Wide, Room);
  Part.OnDraw := DrawField;
  FNote.SetBounds(Round(Left) + 9, Round(Top) + 36, Round(Wide) - 18, Round(Room) - 16);
  AddText(Left, Top + 28 + Room + 8, Wide, '다른 곳을 누르면 지도에 반영됩니다.', 12, UiSecondary);
end;

procedure TNotePanel.DrawField(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if FNote.Focused then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiSubtle, UiAccent, 2)
  else
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiSubtle, UiBorder);
end;

procedure TNotePanel.ShowMap(AMap: TMindMapView);
var
  Node: TMapNode;
  Text, Id: string;
begin
  if AMap <> Map then
    Commit;
  Node := nil;
  if AMap <> nil then
    Node := AMap.Selected;
  Id := '';
  if Node <> nil then
    Id := Node.Id;
  if (AMap <> Map) or (Id <> FTopic) then
    Commit;
  inherited ShowMap(AMap);
  { What is being typed stays, whatever else changes in the map. }
  if (Id = FTopic) and FNote.Modified then Exit;
  Text := '';
  if Node <> nil then
    NoteText(AMap.Editor.FindTopic(Id).Find('notes'), Text);
  FTopic := Id;
  if FNote.Text <> Text then
    FNote.Text := Text;
  FNote.Modified := False;
end;

procedure TNotePanel.Commit;
begin
  if (Map = nil) or (FTopic = '') or not FNote.Modified then Exit;
  { Before the edit, which shows the map anew }
  FNote.Modified := False;
  if not Map.Editor.SetNote(FTopic, FNote.Text) and Assigned(Map.OnReject) then
    Map.OnReject(Map);
end;

procedure TNotePanel.Forget;
begin
  FMap := nil;
  FTopic := '';
  FNote.Modified := False;
end;

procedure TNotePanel.NoteEnter(Sender: TObject);
begin
  Invalidate;
end;

procedure TNotePanel.NoteExit(Sender: TObject);
begin
  Commit;
  Invalidate;
end;

{ TMindMapPage }

procedure TMindMapPage.MakeView;
begin
  FView := TMindMapView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.NewTopicText := '새 토픽';
  FView.OutsideColor := UiCanvas;
  FView.OnChange := StateChanged;
  FView.OnSelect := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnReject := MapReject;
  FView.OnLink := ViewLink;
  FView.NewMap('시트 1', '중심 주제');
end;

procedure TMindMapPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnSelect := nil;
  FView.OnZoom := nil;
end;

function TMindMapPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TMindMapPage.GetModified: Boolean;
begin
  Result := FView.Modified;
end;

procedure TMindMapPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TMindMapPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TMindMapPage.Kind: string;
begin
  Result := 'mindmap';
end;

class function TMindMapPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.xmind');
end;

class function TMindMapPage.ProblemOf(E: Exception): string;
begin
  if not (E is EMindMapFile) then Exit('');
  case EMindMapFile(E).Status of
    xsLegacyFormat: Result := '예전 형식의 파일이라 열 수 없습니다.';
    xsEncrypted: Result := '암호가 걸린 파일이라 열 수 없습니다.';
    xsRejected: Result := '파일의 크기나 구조 때문에 열 수 없습니다.';
  else
    Result := '읽을 수 없는 파일입니다.';
  end;
end;

procedure TMindMapPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '마인드맵|*.xmind';
  Dialog.DefaultExt := 'xmind';
end;

procedure TMindMapPage.MapReject(Sender: TObject);
begin
  MessageDlg('이 값은 파일에 적을 수 없어서 바꾸지 않았습니다.', mtWarning, [mbOK], 0);
end;

procedure TMindMapPage.SetLabels(const Text: string);
var
  Parts: TStringList;
  Values: array of string;
  I: Integer;
begin
  FView.EndEdit;
  Values := nil;
  Parts := TStringList.Create;
  try
    Parts.StrictDelimiter := True;
    Parts.QuoteChar := #0;
    Parts.Delimiter := ',';
    Parts.DelimitedText := Text;
    for I := 0 to Parts.Count - 1 do
      if Trim(Parts[I]) <> '' then
      begin
        SetLength(Values, Length(Values) + 1);
        Values[High(Values)] := Trim(Parts[I]);
      end;
  finally
    Parts.Free;
  end;
  if not FView.Editor.SetLabels(FView.SelectedId, Values) then
    MapReject(FView);
end;

procedure TMindMapPage.SetLink(const Text: string);
begin
  FView.EndEdit;
  if Text = FView.Selected.Link then Exit;
  if not FView.Editor.SetLink(FView.SelectedId, Text) then
    MapReject(FView);
end;

procedure TMindMapPage.EndEdit;
begin
  FView.EndEdit;
end;

function TMindMapPage.IsTyping: Boolean;
begin
  Result := FView.Editing;
end;

function TMindMapPage.CanUndo: Boolean;
begin
  Result := FView.CanUndo;
end;

function TMindMapPage.CanRedo: Boolean;
begin
  Result := FView.CanRedo;
end;

procedure TMindMapPage.Undo;
begin
  FView.Undo;
end;

procedure TMindMapPage.Redo;
begin
  FView.Redo;
end;

function TMindMapPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TMindMapPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

function TMindMapPage.CanFit: Boolean;
begin
  Result := True;
end;

procedure TMindMapPage.ZoomToFit;
begin
  FView.ZoomToFit;
end;

{ TMindMapCommands }

constructor TMindMapCommands.CreateIn(AEditor: TOfficeEditor);
const
  Layouts: array[0..5] of string = ('오른쪽', '왼쪽', '양쪽', '아래', '트리', '타임라인');
  Skeletons: array[0..3] of string = ('알약', '캡슐', '선', '블록');
  Bands: array[0..7] of string = ('종이', '슬레이트', '이끼', '항구', '황토', '자두', '신호', '양귀비');
  Grounds: array[0..2] of string = ('밝게', '어둡게', '옅은 색');
var
  I: Integer;

  function NewMenu(const Caption: string): TMenuItem;
  begin
    Result := TMenuItem.Create(Self);
    Result.Caption := Caption;
    AEditor.MenuBar.Items.Insert(AEditor.MenuBar.Items.IndexOf(AEditor.ViewMenu), Result);
  end;

  procedure Line(Parent: TMenuItem);
  begin
    Parent.Add(NewItem('-', scNone, nil, Self));
  end;

  function List(const Name, Caption: string; const Names: array of string;
    Click: TNotifyEvent): TMenuItem;
  var
    J: Integer;
  begin
    Result := Add(FMapMenu, Name, Caption, nil);
    for J := 0 to High(Names) do
      Add(Result, Name + IntToStr(J), Names[J], Click, J).RadioItem := True;
  end;

  { These stand among what the editor has already. }
  procedure Put(Menu, Before: TMenuItem; const Name, Caption: string; Click: TNotifyEvent);
  var
    Item: TMenuItem;
  begin
    Item := Add(Menu, Name, Caption, Click);
    Menu.Remove(Item);
    Menu.Insert(Menu.IndexOf(Before), Item);
  end;

begin
  inherited CreateIn(AEditor);
  FItems := TStringList.Create;
  FColors := AEditor.ColorDialog;
  FTopicMenu := NewMenu('토픽');
  Add(FTopicMenu, 'Child', '하위 토픽 추가 (Tab)', ChildClick);
  Add(FTopicMenu, 'Sibling', '형제 토픽 추가 (Return)', SiblingClick);
  Add(FTopicMenu, 'EditTitle', '제목 고치기 (F2)', EditTitleClick);
  Add(FTopicMenu, 'Fold', '접기 또는 펴기', FoldClick, 0, scCtrl + vkSlash);
  Add(FTopicMenu, 'Delete', '지우기 (Delete)', DeleteClick);
  Line(FTopicMenu);
  Add(FTopicMenu, 'Connect', '연결선 잇기', ConnectClick);
  Add(FTopicMenu, 'Summary', '요약 넣기', SummaryClick);
  Add(FTopicMenu, 'Boundary', '경계 넣기', BoundaryClick);
  Add(FTopicMenu, 'Note', '메모', PanelClick, 3);
  Add(FTopicMenu, 'Labels', '라벨...', LabelsClick);
  Add(FTopicMenu, 'Link', '링크...', LinkClick);
  Line(FTopicMenu);
  Add(FTopicMenu, 'Bold', '굵게', BoldClick, 0, scCtrl + Ord('B'));
  Add(FTopicMenu, 'Italic', '기울임꼴', ItalicClick, 0, scCtrl + Ord('I'));
  Add(FTopicMenu, 'Underline', '밑줄', DecorationClick, 0, scCtrl + Ord('U'));
  Add(FTopicMenu, 'Strike', '취소선', DecorationClick, 1, scCtrl + scShift + Ord('X'));
  Add(FTopicMenu, 'TextColor', '글자 색...', ColorClick);
  Add(FTopicMenu, 'FillColor', '채우기 색...', ColorClick, 1);
  Add(FTopicMenu, 'ClearStyle', '서식 지우기', ClearStyleClick);
  Add(FTopicMenu, 'Format', '서식', PanelClick, 2);

  FMapMenu := NewMenu('지도');
  FLayoutMenu := List('Layout', '배치', Layouts, LayoutClick);
  FSkeletonMenu := List('Skeleton', '테마 모양', Skeletons, ThemeClick);
  FBandMenu := List('Band', '테마 색', Bands, ThemeClick);
  FGroundMenu := List('Ground', '테마 바탕', Grounds, ThemeClick);
  Add(FMapMenu, 'Theme', '테마', PanelClick, 1);
  Add(FMapMenu, 'Rainbow', '가지마다 다른 색', RainbowClick);
  Add(FMapMenu, 'Tapered', '끝이 가늘어지는 선', TaperedClick);
  Line(FMapMenu);
  Add(FMapMenu, 'AddSheet', '시트 추가', SheetClick, 0);
  Add(FMapMenu, 'RenameSheet', '시트 이름 바꾸기...', SheetClick, 1);
  Add(FMapMenu, 'DeleteSheet', '시트 삭제', SheetClick, 2);

  Put(AEditor.ViewMenu, AEditor.ZoomInItem, 'FoldAll', '모두 접기', FoldAllClick);
  Put(AEditor.ViewMenu, AEditor.ZoomInItem, 'UnfoldAll', '모두 펴기', FoldAllClick);
  AEditor.ViewMenu.Insert(AEditor.ViewMenu.IndexOf(AEditor.ZoomInItem),
    NewItem('-', scNone, nil, Self));
  Put(AEditor.FileMenu, AEditor.ExportSvgItem, 'ImportOutline',
    '마크다운 개요에서 마인드맵 만들기...', ImportOutlineClick);
  Put(AEditor.FileMenu, AEditor.ExportSvgItem, 'ExportOutline', '마크다운 개요로 내보내기...',
    ExportOutlineClick);
  AddTools(AEditor.Ribbon);

  FTheme := TThemePanel.Create(Self);
  FTheme.SetItems(FSkeletonMenu, FBandMenu, FGroundMenu, Items['Rainbow'], Items['Tapered']);
  FFormat := TFormatPanel.Create(Self);
  FFormat.SetItems(Items['ClearStyle'], Items['Bold'], Items['Italic'], Items['Underline'],
    Items['Strike']);
  FFormat.ColorDialog := FColors;
  FNotes := TNotePanel.Create(Self);
  for I := 0 to ComponentCount - 1 do
    if Components[I] is TMapPanel then
      with TMapPanel(Components[I]) do
      begin
        Visible := False;
        Parent := AEditor.Stage;
        Align := alRight;
        OnClose := ClosePanel;
      end;
end;

destructor TMindMapCommands.Destroy;
begin
  inherited Destroy;
  FItems.Free;
end;

function TMindMapCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, ShortCut, Click, Self);
  Result.Tag := Tag;
  { The key is taken away while another kind of document has it. }
  FItems.AddObject(Name + '=' + IntToStr(ShortCut), Result);
  Menu.Add(Result);
end;

function TMindMapCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TMindMapCommands.GetView: TMindMapView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TMindMapPage(FPage).View;
end;

procedure TMindMapCommands.AddTools(Ribbon: TRibbon);
begin
  Ribbon.BeginTools('mindmap');
  Ribbon.AddTool('Child', Items['Child']);
  Ribbon.AddTool('Sibling', Items['Sibling']);
  Ribbon.AddGap;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddTool('Underline', Items['Underline']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddTool('TextFormat', Items['Format']);
  Ribbon.AddGap;
  Ribbon.AddTool('Relationship', Items['Connect']);
  Ribbon.AddTool('Summary', Items['Summary']);
  Ribbon.AddTool('Boundary', Items['Boundary']);
  Ribbon.AddTool('Note', Items['Note']);
  Ribbon.AddTool('Label', Items['Labels']);
  Ribbon.AddTool('Link', Items['Link']);
  Ribbon.AddGap;
  Ribbon.AddList('Layout', FLayoutMenu, 96);
  Ribbon.AddTool('Theme', Items['Theme']);
  Ribbon.AddTool('FoldAll', Items['FoldAll']);
  Ribbon.AddTool('UnfoldAll', Items['UnfoldAll']);
  Ribbon.AddGap;
  Ribbon.AddTool('ZoomOut', Host.ZoomOutItem);
  Ribbon.AddTool('ZoomIn', Host.ZoomInItem);
  Ribbon.AddTool('Fit', Host.ZoomFitItem);
end;

class function TMindMapCommands.PageClass: TDocumentPageClass;
begin
  Result := TMindMapPage;
end;

class function TMindMapCommands.NewName: string;
begin
  Result := '마인드맵';
end;

class function TMindMapCommands.NewCaption: string;
begin
  Result := '새 마인드맵';
end;

class function TMindMapCommands.NewKeys: TShortCut;
begin
  Result := scCtrl + Ord('N');
end;

class function TMindMapCommands.Masks: string;
begin
  Result := '*.xmind';
end;

class function TMindMapCommands.MakesSvg: Boolean;
begin
  Result := True;
end;

function TMindMapCommands.ThemeNumber: Integer;
var
  Id: string;
begin
  Id := RecognizeTheme(View.Document[View.SheetIndex].Find('theme'));
  Result := 0;
  if Id <> '' then
    Result := ThemeIndex(Id);
end;

procedure TMindMapCommands.ShowPage(APage: TDocumentPage);
var
  IsMap, HasTopic, BelowRoot: Boolean;
  Settings: TLineSettings;
  Item: TMenuItem;
  Name: string;
  Theme, I: Integer;

  procedure Choose(Menu: TMenuItem; Index: Integer);
  var
    J: Integer;
  begin
    for J := 0 to Menu.Count - 1 do
      Menu[J].Checked := J = Index;
  end;

begin
  { Each kind of document has menus of its own, and some of them have the same keys. }
  FTopicMenu.Visible := (APage = nil) or (APage is TMindMapPage);
  FMapMenu.Visible := FTopicMenu.Visible;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if FTopicMenu.Visible then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
  end;
  FPage := nil;
  if APage is TMindMapPage then
    FPage := APage;
  IsMap := View <> nil;
  HasTopic := IsMap and (View.Selected <> nil);
  BelowRoot := HasTopic and (View.Selected.Kind in [nkMain, nkSub]);
  for I := 0 to FTopicMenu.Count - 1 do
    FTopicMenu[I].Enabled := HasTopic;
  for Name in TStringArray.Create('Sibling', 'Summary', 'Boundary', 'Fold') do
    Items[Name].Enabled := BelowRoot;
  { Delete also takes away a line between topics, when that is selected. }
  for Name in TStringArray.Create('Delete', 'EditTitle', 'Format', 'Note', 'FoldAll', 'UnfoldAll',
    'ExportOutline') do
    Items[Name].Enabled := IsMap;
  for I := 0 to FMapMenu.Count - 1 do
    FMapMenu[I].Enabled := IsMap;
  Items['Bold'].Checked := HasTopic and (fsBold in View.Selected.FontStyle);
  Items['Italic'].Checked := HasTopic and (fsItalic in View.Selected.FontStyle);
  Items['Underline'].Checked := HasTopic and (fsUnderline in View.Selected.FontStyle);
  Items['Strike'].Checked := HasTopic and (fsStrikeOut in View.Selected.FontStyle);
  Items['Boundary'].Checked := BelowRoot and View.HasBoundary;
  Items['Connect'].Checked := IsMap and View.Connecting;
  Items['Theme'].Checked := IsMap and (FPanel = FTheme);
  Items['Format'].Checked := IsMap and (FPanel = FFormat);
  Items['Note'].Checked := IsMap and (FPanel = FNotes);
  if IsMap then
  begin
    Choose(FLayoutMenu, Ord(View.Picture.Layout));
    Theme := ThemeNumber;
    Choose(FSkeletonMenu, Theme div 24);
    Choose(FBandMenu, Theme div 3 mod 8);
    Choose(FGroundMenu, Theme mod 3);
    FTheme.Theme := Theme;
    Settings := SheetLineSettings(View.Document[View.SheetIndex]);
    Items['Rainbow'].Checked := Settings.Rainbow;
    Items['Tapered'].Checked := Settings.Tapered;
  end;
  if FPanel <> nil then
  begin
    FPanel.Visible := IsMap;
    FPanel.ShowMap(View);
  end;
end;

procedure TMindMapCommands.Commit;
begin
  FNotes.Commit;
end;

procedure TMindMapCommands.Forget(APage: TDocumentPage);
begin
  FNotes.Forget;
end;

{ The same button closes the panel again. }
procedure TMindMapCommands.ShowPanel(APanel: TMapPanel);
begin
  FNotes.Commit;
  if FPanel <> nil then
    FPanel.Visible := False;
  if FPanel = APanel then
    FPanel := nil
  else
    FPanel := APanel;
  Host.UpdateCommands;
end;

procedure TMindMapCommands.ClosePanel(Sender: TObject);
begin
  if FPanel <> nil then
    ShowPanel(FPanel);
  if FPage <> nil then
    FPage.FocusEditor;
end;

{ Sheets }

procedure TMindMapCommands.ShowBar(Bar: TSheetBar);
var
  Names: TStringList;
  I: Integer;
begin
  Names := TStringList.Create;
  try
    for I := 0 to View.Document.SheetCount - 1 do
      Names.Add(TextOf(View.Document[I].Find('title')));
    Bar.SetSheets(Names, View.SheetIndex);
  finally
    Names.Free;
  end;
end;

procedure TMindMapCommands.SelectSheet(Index: Integer);
begin
  if Index = View.SheetIndex then Exit;
  View.SheetIndex := Index;
  Host.UpdateCommands;
end;

procedure TMindMapCommands.AddSheet;
begin
  View.AddSheet(Format('시트 %d', [View.Document.SheetCount + 1]), '중심 주제');
end;

procedure TMindMapCommands.RenameSheet;
var
  Name: string;
begin
  Name := Host.SheetBar.Sheets[View.SheetIndex];
  if AskText('시트 이름 바꾸기', '', '', Name) and (Trim(Name) <> '') then
    View.RenameSheet(Trim(Name));
  FPage.FocusEditor;
end;

procedure TMindMapCommands.DeleteSheet;
begin
  if View.Document.SheetCount < 2 then
    MessageDlg('마지막 남은 시트는 지울 수 없습니다.', mtInformation, [mbOK], 0)
  else if Backend.MessageBox(Application.Title, Format('"%s" 시트와 그 안의 내용이 모두 ' +
    '지워집니다. 되돌릴 수 없습니다.', [Host.SheetBar.Sheets[View.SheetIndex]]), mtWarning,
    ['시트 삭제', '취소'], 1, 1) = 0 then
    View.DeleteSheet;
end;

procedure TMindMapCommands.SheetClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: AddSheet;
    1: RenameSheet;
    2: DeleteSheet;
  end;
end;

{ Outlines and pictures }

function TMindMapCommands.ToSvg: string;
begin
  Result := View.ToSvg('-apple-system, sans-serif');
end;

procedure TMindMapCommands.ExportOutlineClick(Sender: TObject);
begin
  if View <> nil then
    Host.ExportText('마크다운|*.md', 'md', View.ToOutline);
end;

procedure TMindMapCommands.ImportOutlineClick(Sender: TObject);
var
  Lines: TStringList;
  Fresh: TDocumentPage;
  Name: string;
begin
  if not Host.OpenDialog.Execute then Exit;
  Name := Host.OpenDialog.FileName;
  Lines := TStringList.Create;
  try
    try
      Lines.LoadFromFile(Name);
    except
      on E: Exception do
      begin
        Host.ShowProblem(Format('"%s" 파일을 열지 못했습니다.', [ExtractFileName(Name)]), E.Message);
        Exit;
      end;
    end;
    Fresh := Host.NewPage(TMindMapPage, ChangeFileExt(ExtractFileName(Name), ''));
    if Fresh = nil then Exit;
    TMindMapPage(Fresh).View.LoadFromOutline(Lines.Text, '제목 없음');
    { Not saved anywhere yet }
    TMindMapPage(Fresh).View.Modified := True;
    Fresh.FocusEditor;
  finally
    Lines.Free;
  end;
  Host.UpdateCommands;
end;

procedure TMindMapCommands.FoldAllClick(Sender: TObject);
begin
  if View <> nil then
    View.FoldAll(Sender = Items['FoldAll']);
end;

{ Topics }

procedure TMindMapCommands.ChildClick(Sender: TObject);
begin
  if View <> nil then
    View.AddChild;
end;

procedure TMindMapCommands.SiblingClick(Sender: TObject);
begin
  if View <> nil then
    View.AddSibling;
end;

procedure TMindMapCommands.EditTitleClick(Sender: TObject);
begin
  if View <> nil then
    View.EditTitle;
end;

procedure TMindMapCommands.FoldClick(Sender: TObject);
begin
  if View <> nil then
    View.ToggleFold;
end;

procedure TMindMapCommands.DeleteClick(Sender: TObject);
begin
  if View <> nil then
    View.DeleteSelected;
end;

procedure TMindMapCommands.ConnectClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Connect;
  if View.Connecting then
    Host.Status := '연결할 토픽을 누르세요. Esc를 누르면 그만둡니다.';
end;

procedure TMindMapCommands.SummaryClick(Sender: TObject);
begin
  if View <> nil then
    View.AddSummary('요약');
end;

procedure TMindMapCommands.BoundaryClick(Sender: TObject);
begin
  if View = nil then Exit;
  { The same command takes it away again. }
  if View.HasBoundary then
    View.DeleteBoundaries
  else
    View.AddBoundary('');
end;

procedure TMindMapCommands.PanelClick(Sender: TObject);
begin
  case TMenuItem(Sender).Tag of
    1: ShowPanel(FTheme);
    2: ShowPanel(FFormat);
  else
    ShowPanel(FNotes);
    if (FPanel = FNotes) and FNotes.Note.CanFocus then
      FNotes.Note.SetFocus
    else if FPage <> nil then
      FPage.FocusEditor;
  end;
end;

procedure TMindMapCommands.LabelsClick(Sender: TObject);
var
  Text: string;
  I: Integer;
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  Text := '';
  for I := 0 to High(View.Selected.Tags) do
  begin
    if I > 0 then
      Text := Text + ', ';
    Text := Text + View.Selected.Tags[I];
  end;
  if AskText('라벨', '쉼표로 나누어 여러 개를 적을 수 있습니다', '', Text) then
    TMindMapPage(FPage).SetLabels(Text);
  FPage.FocusEditor;
end;

procedure TMindMapCommands.LinkClick(Sender: TObject);
var
  Text: string;
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  Text := View.Selected.Link;
  if AskText('링크', '웹 주소(http, https)나 메일 주소(mailto)를 적습니다', 'https://', Text) then
    TMindMapPage(FPage).SetLink(Trim(Text));
  FPage.FocusEditor;
end;

procedure TMindMapCommands.BoldClick(Sender: TObject);
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  if fsBold in View.Selected.FontStyle then
    View.SetTopicStyle('fo:font-weight', '400')
  else
    View.SetTopicStyle('fo:font-weight', '700');
end;

procedure TMindMapCommands.ItalicClick(Sender: TObject);
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  if fsItalic in View.Selected.FontStyle then
    View.SetTopicStyle('fo:font-style', 'normal')
  else
    View.SetTopicStyle('fo:font-style', 'italic');
end;

procedure TMindMapCommands.DecorationClick(Sender: TObject);
const
  Names: array[Boolean, Boolean] of string = (('none', 'line-through'),
    ('underline', 'underline line-through'));
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  View.SetTopicStyle('fo:text-decoration', Names[
    (fsUnderline in View.Selected.FontStyle) <> (Sender = Items['Underline']),
    (fsStrikeOut in View.Selected.FontStyle) <> (Sender = Items['Strike'])]);
end;

procedure TMindMapCommands.ColorClick(Sender: TObject);
const
  Names: array[0..1] of string = ('fo:color', 'svg:fill');
var
  Color: LongInt;
  Kind: Integer;
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  Kind := TMenuItem(Sender).Tag;
  if Kind = 0 then
    FColors.Color := MapColor(View.Selected.TextColor, clBlack)
  else
    FColors.Color := MapColor(View.Selected.Fill, clWhite);
  if not FColors.Execute then Exit;
  Color := ColorToRGB(FColors.Color);
  View.SetTopicStyle(Names[Kind], LowerCase(Format('#%.2x%.2x%.2x', [Color and $FF,
    (Color shr 8) and $FF, (Color shr 16) and $FF])));
end;

procedure TMindMapCommands.ClearStyleClick(Sender: TObject);
begin
  if (View = nil) or (View.Selected = nil) then Exit;
  View.EndEdit;
  View.Editor.ClearStyle(View.SelectedId);
end;

procedure TMindMapCommands.LayoutClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.EndEdit;
  View.Editor.SetLayout(TMapLayout(TMenuItem(Sender).Tag));
  View.ZoomToFit;
end;

procedure TMindMapCommands.ThemeClick(Sender: TObject);
var
  Theme: Integer;
begin
  if View = nil then Exit;
  { The themes are all combinations of a shape, a color and a ground. }
  Theme := ThemeNumber;
  if TMenuItem(Sender).Parent = FSkeletonMenu then
    Theme := TMenuItem(Sender).Tag * 24 + Theme mod 24
  else if TMenuItem(Sender).Parent = FBandMenu then
    Theme := Theme div 24 * 24 + TMenuItem(Sender).Tag * 3 + Theme mod 3
  else
    Theme := Theme div 3 * 3 + TMenuItem(Sender).Tag;
  View.EndEdit;
  View.Editor.SetTheme(ThemeId(Theme));
end;

procedure TMindMapCommands.RainbowClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.EndEdit;
  View.Editor.SetRainbow(not Items['Rainbow'].Checked);
end;

procedure TMindMapCommands.TaperedClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.EndEdit;
  View.Editor.SetTapered(not Items['Tapered'].Checked);
end;

{ TOfficeMindMap }

constructor TOfficeMindMap.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TMindMapCommands(AddFormat(TMindMapCommands));
end;

function TOfficeMindMap.GetView: TMindMapView;
begin
  Result := FTools.View;
end;

end.
