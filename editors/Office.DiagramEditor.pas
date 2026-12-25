{ What the window has for a diagram: its menus, the shapes at the left and the format at the right }
unit Office.DiagramEditor;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus,
  Vcl.VectorGraphics, Office.Ui, Office.DiagramView, Office.Drawio.Document,
  Office.Drawio.Picture, Office.Editor, Office.Chrome, Office.Panels;

type
  { The shapes that can be added. A click puts one into the middle, and it can also be dragged
    onto the page. }
  TShapePanel = class(TOfficeSurface)
  private
    FDragged: TUiPart;
    { A small diagram and its picture for each shape }
    FDocuments, FPictures: TObjectList;
    FView: TOfficeDiagramView;
    procedure DrawShape(ACanvas: TVectorCanvas; Part: TUiPart);
    function PictureOf(Index: Integer): TDiagramPicture;
    procedure ShapeClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure DrawFixed(ACanvas: TVectorCanvas); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Adds a shape, in the middle or at a point of the control for the page }
    procedure AddShape(Index: Integer); overload;
    procedure AddShape(Index, X, Y: Integer); overload;
    property View: TOfficeDiagramView read FView write FView;
  end;

  { The format of what is selected, or of the page }
  TDiagramPanel = class(TSidePanel)
  private
    FPopup: TPopupMenu;
    FView: TOfficeDiagramView;
    procedure CellClick(Sender: TObject);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    procedure SizeClick(Sender: TObject);
    procedure SwitchClick(Sender: TObject);
  protected
    function ArrangeBody(Left, Top, Wide: Double): Double; override;
    procedure GetColors(var Colors: array of string; out Caption: string); override;
    function IsMixed(const Name: string): Boolean; override;
    procedure SetStyle(const Name, Value: string); override;
    function StyleOf(const Name: string): string; override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure ShowView(AView: TOfficeDiagramView);
  end;

  { A diagram }
  TDiagramPage = class(TDocumentPage)
  private
    FView: TOfficeDiagramView;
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
    function PlainName(const Name: string): string; override;
    function FullName(const Name: string): string; override;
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
    property View: TOfficeDiagramView read FView;
  end;

  { The menus "도형", "배치" and "페이지". They work on the diagram in front. }
  TDiagramCommands = class(TOfficeCommands)
  private
    FArrangeMenu, FLineMenu, FPageMenu, FShapeMenu: TMenuItem;
    FItems: TStringList;
    FOnShow: TNotifyEvent;
    FPage: TDocumentPage;
    FPanel: TDiagramPanel;
    FPopup: TPopupMenu;
    FShapes: TShapePanel;
    FShowsPanel, FShowsShapes: Boolean;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TOfficeDiagramView;
    procedure AlignClick(Sender: TObject);
    procedure FontClick(Sender: TObject);
    procedure LineClick(Sender: TObject);
    procedure PageClick(Sender: TObject);
    procedure PanelClose(Sender: TObject);
    procedure ShapeClick(Sender: TObject);
    procedure ViewClick(Sender: TObject);
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
      Colors: TColorDialog);
    destructor Destroy; override;
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function NewName: string; override;
    class function NewCaption: string; override;
    class function Masks: string; override;
    class function MakesSvg: Boolean; override;
    class function MakesPng: Boolean; override;
    procedure ShowBar(Bar: TSheetBar); override;
    procedure SelectSheet(Index: Integer); override;
    function ToSvg: string; override;
    function ToPng: TBytes; override;
    procedure AddTools(Ribbon: TRibbon; ViewMenu, ZoomIn, ZoomOut, ZoomFit: TMenuItem);
    { Asks for the new name of the page in front }
    procedure RenameSheet; override;
    { Asks before the page goes }
    procedure DeleteSheet; override;
    procedure AddSheet; override;
    { The document in front, or nil when it is no diagram }
    procedure ShowPage(APage: TDocumentPage); override;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Panel: TDiagramPanel read FPanel;
    property Shapes: TShapePanel read FShapes;
    property View: TOfficeDiagramView read GetView;
    { One of the panels was opened or closed. }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { Diagrams as a component. See TOfficeEditor. }
  TOfficeDiagram = class(TOfficeEditor)
  private
    FTools: TDiagramCommands;
    function GetView: TOfficeDiagramView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TDiagramCommands read FTools;
    { The document in front, or nil }
    property View: TOfficeDiagramView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Types, Vcl.Backend, Vcl.Forms, Office.Drawio.Style, Office.Drawio.Layout,
  Office.Prompt;

type
  TPaletteShape = record
    { A section begins where Group is given. }
    Group, Name, Style, Value: string;
    Width, Height: Integer;
    IsLine: Boolean;
  end;

const
  Wrapped = 'whiteSpace=wrap;html=1;';
  { The styles are those that the palette of draw.io uses, so that its editor takes them for its
    own shapes. }
  PaletteShapes: array[0..56] of TPaletteShape = (
    (Group: '일반'; Name: '사각형'; Style: 'rounded=0;' + Wrapped; Value: ''; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '둥근 사각형'; Style: 'rounded=1;' + Wrapped; Value: ''; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '글자'; Style: 'text;html=1;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;'; Value: '글자'; Width: 60; Height: 30; IsLine: False),
    (Group: ''; Name: '타원'; Style: 'ellipse;' + Wrapped; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '정사각형'; Style: Wrapped + 'aspect=fixed;'; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '원'; Style: 'ellipse;' + Wrapped + 'aspect=fixed;'; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '마름모'; Style: 'rhombus;' + Wrapped; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '평행사변형'; Style: 'shape=parallelogram;perimeter=parallelogramPerimeter;' + Wrapped + 'fixedSize=1;'; Value: ''; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '육각형'; Style: 'shape=hexagon;perimeter=hexagonPerimeter2;' + Wrapped + 'fixedSize=1;'; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '삼각형'; Style: 'triangle;' + Wrapped; Value: ''; Width: 60; Height: 80; IsLine: False),
    (Group: ''; Name: '사다리꼴'; Style: 'shape=trapezoid;perimeter=trapezoidPerimeter;' + Wrapped + 'fixedSize=1;'; Value: ''; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '원통'; Style: 'shape=cylinder3;' + Wrapped + 'boundedLbl=1;backgroundOutline=1;size=15;'; Value: ''; Width: 60; Height: 80; IsLine: False),
    (Group: ''; Name: '구름'; Style: 'ellipse;shape=cloud;' + Wrapped; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '정육면체'; Style: 'shape=cube;' + Wrapped + 'boundedLbl=1;backgroundOutline=1;darkOpacity=0.05;darkOpacity2=0.1;'; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '화살 모양 단계'; Style: 'shape=step;perimeter=stepPerimeter;' + Wrapped + 'fixedSize=1;'; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '메모'; Style: 'shape=note;' + Wrapped + 'backgroundOutline=1;darkOpacity=0.05;size=20;'; Value: ''; Width: 80; Height: 100; IsLine: False),
    (Group: ''; Name: '카드'; Style: 'shape=card;' + Wrapped + 'size=20;'; Value: ''; Width: 80; Height: 100; IsLine: False),
    (Group: ''; Name: '말풍선'; Style: 'shape=callout;' + Wrapped + 'perimeter=calloutPerimeter;'; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '사람'; Style: 'shape=umlActor;verticalLabelPosition=bottom;verticalAlign=top;html=1;outlineConnect=0;'; Value: ''; Width: 30; Height: 60; IsLine: False),
    (Group: ''; Name: '제목이 있는 칸'; Style: 'swimlane;' + Wrapped; Value: '제목'; Width: 200; Height: 200; IsLine: False),
    (Group: ''; Name: '옆으로 누운 칸'; Style: 'swimlane;horizontal=0;' + Wrapped; Value: '제목'; Width: 200; Height: 200; IsLine: False),
    (Group: '순서도'; Name: '시작과 끝'; Style: 'rounded=1;' + Wrapped + 'arcSize=50;'; Value: '시작'; Width: 120; Height: 50; IsLine: False),
    (Group: ''; Name: '처리'; Style: 'rounded=0;' + Wrapped; Value: '처리'; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '판단'; Style: 'rhombus;' + Wrapped; Value: '판단'; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '자료'; Style: 'shape=parallelogram;perimeter=parallelogramPerimeter;' + Wrapped + 'fixedSize=1;'; Value: '자료'; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '미리 정한 처리'; Style: 'shape=process;' + Wrapped + 'backgroundOutline=1;'; Value: ''; Width: 120; Height: 60; IsLine: False),
    (Group: ''; Name: '문서'; Style: 'shape=document;' + Wrapped + 'boundedLbl=1;'; Value: ''; Width: 120; Height: 80; IsLine: False),
    (Group: ''; Name: '테이프'; Style: 'shape=tape;' + Wrapped; Value: ''; Width: 120; Height: 100; IsLine: False),
    (Group: ''; Name: '내부 저장소'; Style: 'shape=internalStorage;' + Wrapped + 'backgroundOutline=1;'; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '저장한 자료'; Style: 'shape=dataStorage;' + Wrapped + 'fixedSize=1;'; Value: ''; Width: 100; Height: 80; IsLine: False),
    (Group: ''; Name: '손으로 넣기'; Style: 'shape=manualInput;' + Wrapped; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '반복 한계'; Style: 'shape=loopLimit;' + Wrapped; Value: ''; Width: 100; Height: 80; IsLine: False),
    (Group: ''; Name: '지연'; Style: 'shape=delay;' + Wrapped; Value: ''; Width: 80; Height: 40; IsLine: False),
    (Group: ''; Name: '표시'; Style: 'shape=display;' + Wrapped; Value: ''; Width: 80; Height: 40; IsLine: False),
    (Group: ''; Name: '다른 쪽 연결'; Style: 'shape=offPageConnector;' + Wrapped; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '또는'; Style: 'shape=orEllipse;perimeter=ellipsePerimeter;' + Wrapped + 'backgroundOutline=1;'; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: 'UML'; Name: '클래스'; Style: 'verticalAlign=top;align=left;overflow=fill;html=1;whiteSpace=wrap;'; Value: '<p style="margin:0px;margin-top:4px;text-align:center;"><b>Class</b></p><hr size="1" style="border-style:solid;"/><p style="margin:0px;margin-left:4px;">+ field: Type</p><hr size="1" style="border-style:solid;"/>' + '<p style="margin:0px;margin-left:4px;">+ method(): Type</p>'; Width: 160; Height: 90; IsLine: False),
    (Group: ''; Name: '행위자'; Style: 'shape=umlActor;verticalLabelPosition=bottom;verticalAlign=top;html=1;'; Value: 'Actor'; Width: 30; Height: 60; IsLine: False),
    (Group: ''; Name: '유스케이스'; Style: 'ellipse;' + Wrapped; Value: 'Use Case'; Width: 140; Height: 70; IsLine: False),
    (Group: ''; Name: '패키지'; Style: 'shape=folder;fontStyle=1;spacingTop=10;tabWidth=40;tabHeight=14;tabPosition=left;html=1;whiteSpace=wrap;'; Value: 'package'; Width: 70; Height: 50; IsLine: False),
    (Group: ''; Name: '구성 요소'; Style: 'shape=module;align=left;spacingLeft=20;align=center;verticalAlign=top;whiteSpace=wrap;html=1;'; Value: 'Module'; Width: 100; Height: 50; IsLine: False),
    (Group: ''; Name: '생명선'; Style: 'shape=umlLifeline;perimeter=lifelinePerimeter;' + Wrapped + 'container=1;dropTarget=0;collapsible=0;recursiveResize=0;outlineConnect=0;portConstraint=eastwest;'; Value: ':Object'; Width: 100; Height: 300; IsLine: False),
    (Group: ''; Name: '경계'; Style: 'shape=umlBoundary;' + Wrapped; Value: ''; Width: 100; Height: 80; IsLine: False),
    (Group: ''; Name: '제어'; Style: 'ellipse;shape=umlControl;' + Wrapped; Value: ''; Width: 70; Height: 80; IsLine: False),
    (Group: ''; Name: '엔티티'; Style: 'ellipse;shape=umlEntity;' + Wrapped; Value: ''; Width: 80; Height: 80; IsLine: False),
    (Group: ''; Name: '틀'; Style: 'shape=umlFrame;' + Wrapped + 'pointerEvents=0;'; Value: 'frame'; Width: 300; Height: 200; IsLine: False),
    (Group: '선'; Name: '선'; Style: 'endArrow=none;html=1;rounded=0;'; Value: ''; Width: 50; Height: 50; IsLine: True),
    (Group: ''; Name: '파선'; Style: 'endArrow=none;dashed=1;html=1;rounded=0;'; Value: ''; Width: 50; Height: 50; IsLine: True),
    (Group: ''; Name: '점선'; Style: 'endArrow=none;dashed=1;html=1;dashPattern=1 3;strokeWidth=2;rounded=0;'; Value: ''; Width: 50; Height: 50; IsLine: True),
    (Group: ''; Name: '화살표'; Style: 'endArrow=classic;html=1;rounded=0;'; Value: ''; Width: 50; Height: 50; IsLine: True),
    (Group: ''; Name: '양쪽 화살표'; Style: 'endArrow=classic;startArrow=classic;html=1;rounded=0;'; Value: ''; Width: 50; Height: 50; IsLine: True),
    (Group: ''; Name: '굵은 화살표'; Style: 'shape=flexArrow;endArrow=classic;html=1;rounded=0;'; Value: ''; Width: 50; Height: 50; IsLine: True),
    (Group: ''; Name: '상속'; Style: 'endArrow=block;endSize=16;endFill=0;html=1;rounded=0;'; Value: ''; Width: 160; Height: 0; IsLine: True),
    (Group: ''; Name: '구현'; Style: 'endArrow=block;dashed=1;endFill=0;endSize=12;html=1;rounded=0;'; Value: ''; Width: 160; Height: 0; IsLine: True),
    (Group: ''; Name: '의존'; Style: 'endArrow=open;endSize=12;dashed=1;html=1;rounded=0;'; Value: ''; Width: 160; Height: 0; IsLine: True),
    (Group: ''; Name: '집합'; Style: 'endArrow=open;html=1;endSize=12;startArrow=diamondThin;startSize=14;startFill=0;rounded=0;'; Value: ''; Width: 160; Height: 0; IsLine: True),
    (Group: ''; Name: '합성'; Style: 'endArrow=open;html=1;endSize=12;startArrow=diamondThin;startSize=14;startFill=1;rounded=0;'; Value: ''; Width: 160; Height: 0; IsLine: True));

  PanelGap = 10;
  LineNames: array[0..4] of string = ('곧은 선', '꺾은선', '둥근 꺾은선', '곡선', '관계선');
  LineStyles: array[0..4] of string = (
    'edgeStyle=none;curved=;rounded=0;',
    'edgeStyle=orthogonalEdgeStyle;curved=;rounded=0;',
    'edgeStyle=orthogonalEdgeStyle;curved=;rounded=1;',
    'edgeStyle=orthogonalEdgeStyle;curved=1;rounded=0;',
    'edgeStyle=entityRelationEdgeStyle;curved=;rounded=0;');

{ TShapePanel }

constructor TShapePanel.Create(AOwner: TComponent);
begin
  FDocuments := TObjectList.Create;
  FPictures := TObjectList.Create;
  inherited Create(AOwner);
  Background := UiCanvas;
  RightGap := PanelGap;
  Width := 216;
end;

destructor TShapePanel.Destroy;
begin
  FPictures.Free;
  FDocuments.Free;
  inherited Destroy;
end;

procedure TShapePanel.Arrange;
const
  Columns = 4;
  CellWidth = 47;
  CellHeight = 42;
var
  I, Column: Integer;
  Top: Double;
  Part: TUiPart;
begin
  Top := 12;
  Column := 0;
  for I := 0 to High(PaletteShapes) do
  begin
    if PaletteShapes[I].Group <> '' then
    begin
      if Column > 0 then
        Top := Top + CellHeight;
      if I > 0 then
        Top := Top + 10;
      AddText(16, Top, Width - 40, PaletteShapes[I].Group, 12, UiSecondary, True);
      Top := Top + 24;
      Column := 0;
    end;
    if Column = Columns then
    begin
      Column := 0;
      Top := Top + CellHeight;
    end;
    Part := AddPart(upCustom, 8 + Column * CellWidth, Top, CellWidth, CellHeight);
    Part.Hint := PaletteShapes[I].Name;
    Part.Tag := I;
    Part.OnClick := ShapeClick;
    Part.OnDraw := DrawShape;
    Inc(Column);
  end;
  ContentHeight := Top + CellHeight + 12;
end;

procedure TShapePanel.DrawBack(ACanvas: TVectorCanvas);
begin
  inherited DrawBack(ACanvas);
  DrawBox(ACanvas, 0, 0, Width - PanelGap, Height, 10, UiSurface);
end;

procedure TShapePanel.DrawFixed(ACanvas: TVectorCanvas);
begin
  DrawCorners(ACanvas, 0, 0, Width - PanelGap, Height, 10, UiCanvas, UiBorder);
end;

function TShapePanel.PictureOf(Index: Integer): TDiagramPicture;
var
  Document: TDiagramDocument;
  Id, Letter, Thin: string;
begin
  while FPictures.Count <= Index do
  begin
    with PaletteShapes[FPictures.Count] do
    begin
      Document := TDiagramDocument.CreateNew('');
      FDocuments.Add(Document);
      { Lines of one pixel, though it is drawn small. A label would be too small to read. }
      Thin := PaletteShapes[FPictures.Count].Style + 'strokeWidth=' +
        IntToStr(EnsureRange(Round(Max(Width / 33, Height / 28)), 1, 20)) + ';';
      Letter := '';
      if IsLine then
      begin
        Id := Document.AddEdge('1', '', Thin, '', '');
        Document.SetEnd(Id, True, 0, Height);
        Document.SetEnd(Id, False, Width, 0);
      end
      else
      begin
        if Copy(Thin, 1, 5) = 'text;' then
        begin
          Letter := '가';
          Thin := Thin + 'fontSize=24;';
        end;
        Document.AddVertex('1', Letter, Thin, 0, 0, Width, Height);
      end;
    end;
    FPictures.Add(TDiagramPicture.Create);
    TDiagramPicture(FPictures.Last).Build(Document.Page);
  end;
  Result := TDiagramPicture(FPictures[Index]);
end;

procedure TShapePanel.DrawShape(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Shape: TDiagramPicture;
  Factor, OldScale, OldX, OldY: Double;
begin
  if Part.IsHot then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, Part.Width - 2, Part.Height - 2, 6, UiHover);
  Shape := PictureOf(Part.Tag);
  Factor := Min(1, Min((Part.Width - 14) / Max(1, Shape.Bounds.Width),
    (Part.Height - 14) / Max(1, Shape.Bounds.Height)));
  OldScale := ACanvas.Scale;
  OldX := ACanvas.OffsetX;
  OldY := ACanvas.OffsetY;
  ACanvas.OffsetX := OldX + OldScale * (Part.X + Part.Width / 2 - (Shape.Bounds.X +
    Shape.Bounds.Width / 2) * Factor);
  ACanvas.OffsetY := OldY + OldScale * (Part.Y + Part.Height / 2 - (Shape.Bounds.Y +
    Shape.Bounds.Height / 2) * Factor);
  ACanvas.Scale := OldScale * Factor;
  Shape.Draw(ACanvas);
  ACanvas.Scale := OldScale;
  ACanvas.OffsetX := OldX;
  ACanvas.OffsetY := OldY;
end;

procedure TShapePanel.ShapeClick(Sender: TObject);
begin
  AddShape(TUiPart(Sender).Tag);
end;

procedure TShapePanel.AddShape(Index: Integer);
begin
  if FView = nil then Exit;
  with PaletteShapes[Index] do
    if IsLine then
      FView.AddLine(Style)
    else
      FView.AddShape(Style, Value, Width, Height);
  if FView.CanFocus then
    FView.SetFocus;
end;

procedure TShapePanel.AddShape(Index, X, Y: Integer);
var
  PageX, PageY: Double;
begin
  if FView = nil then Exit;
  PageX := (X - FView.ToView(0, 0).X) / FView.Scale;
  PageY := (Y - FView.ToView(0, 0).Y) / FView.Scale;
  with PaletteShapes[Index] do
    if IsLine then
      FView.AddLine(Style, PageX, PageY)
    else
      FView.AddShape(Style, Value, Width, Height, PageX, PageY);
  if FView.CanFocus then
    FView.SetFocus;
end;

procedure TShapePanel.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  I: Integer;
begin
  inherited MouseDown(Button, Shift, X, Y);
  FDragged := nil;
  if Button = mbLeft then
    for I := 0 to PartCount - 1 do
      if Parts[I].CanClick and Parts[I].Contains(X, Y) then
        FDragged := Parts[I];
end;

procedure TShapePanel.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Part: TUiPart;
  P: TPoint;
begin
  Part := FDragged;
  FDragged := nil;
  { Dropped on the page }
  if (Part <> nil) and (FView <> nil) and (X >= Width) then
  begin
    P := FView.ScreenToClient(ClientToScreen(Point(X, Y)));
    if PtInRect(FView.ClientRect, P) then
    begin
      AddShape(Part.Tag, P.X, P.Y);
      Exit;
    end;
  end;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ TDiagramPanel }

type
  TListEntry = record
    { The text of the item, and the styles that it stands for }
    Name, Patch: string;
  end;

const
  WidthList: array[0..5] of TListEntry = (
    (Name: '1 px'; Patch: 'strokeWidth='), (Name: '2 px'; Patch: 'strokeWidth=2'),
    (Name: '3 px'; Patch: 'strokeWidth=3'), (Name: '4 px'; Patch: 'strokeWidth=4'),
    (Name: '6 px'; Patch: 'strokeWidth=6'), (Name: '10 px'; Patch: 'strokeWidth=10'));
  PatternList: array[0..2] of TListEntry = (
    (Name: '실선'; Patch: 'dashed=;dashPattern='), (Name: '파선'; Patch: 'dashed=1;dashPattern='),
    (Name: '점선'; Patch: 'dashed=1;dashPattern=1 3'));
  OpacityList: array[0..4] of TListEntry = (
    (Name: '100%'; Patch: 'opacity='), (Name: '75%'; Patch: 'opacity=75'),
    (Name: '50%'; Patch: 'opacity=50'), (Name: '25%'; Patch: 'opacity=25'),
    (Name: '10%'; Patch: 'opacity=10'));
  { "*" stands for "start" or "end". }
  ArrowList: array[0..11] of TListEntry = (
    (Name: '없음'; Patch: '*Arrow=none;*Fill=0'),
    (Name: '화살표'; Patch: '*Arrow=classic;*Fill=1'),
    (Name: '열린 화살표'; Patch: '*Arrow=open;*Fill=0'),
    (Name: '삼각형'; Patch: '*Arrow=block;*Fill=1'),
    (Name: '빈 삼각형'; Patch: '*Arrow=block;*Fill=0'),
    (Name: '원'; Patch: '*Arrow=oval;*Fill=1'),
    (Name: '빈 원'; Patch: '*Arrow=oval;*Fill=0'),
    (Name: '마름모'; Patch: '*Arrow=diamondThin;*Fill=1'),
    (Name: '빈 마름모'; Patch: '*Arrow=diamondThin;*Fill=0'),
    (Name: '하나 (ER)'; Patch: '*Arrow=ERone;*Fill=0'),
    (Name: '여럿 (ER)'; Patch: '*Arrow=ERmany;*Fill=0'),
    (Name: '없거나 여럿 (ER)'; Patch: '*Arrow=ERzeroToMany;*Fill=0'));

constructor TDiagramPanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Title := '서식';
  FPopup := TPopupMenu.Create(Self);
end;

procedure TDiagramPanel.ShowView(AView: TOfficeDiagramView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

procedure TDiagramPanel.GetColors(var Colors: array of string; out Caption: string);
const
  { The pale fillings and their lines that draw.io offers first }
  Fills: array[0..9] of string = ('#ffffff', '#f5f5f5', '#dae8fc', '#d5e8d4', '#ffe6cc',
    '#fff2cc', '#f8cecc', '#e1d5e7', '#b1ddf0', '#fad7ac');
  Inks: array[0..9] of string = ('#000000', '#666666', '#6c8ebf', '#82b366', '#d79b00',
    '#d6b656', '#b85450', '#9673a6', '#10739e', '#b46504');
var
  I: Integer;
begin
  Caption := '자주 쓰는 색';
  for I := 0 to 9 do
    if (Palette = 'fillColor') or (Palette = 'background') then
      Colors[I] := Fills[I]
    else
      Colors[I] := Inks[I];
end;

function TDiagramPanel.StyleOf(const Name: string): string;
var
  Color: LongInt;
begin
  Result := '';
  if FView = nil then Exit;
  if Name = 'background' then
  begin
    if FView.Document.Page.Model <> nil then
      Result := FView.Document.Page.Model.Attribute(Name);
  end
  else
    Result := FView.StyleOf(Name);
  { What the style sheet of draw.io says }
  if (Result = 'default') and (Name = 'fillColor') then
    Result := '#ffffff'
  else if (Result = 'default') and (Name = 'strokeColor') then
    Result := '#000000';
  { Automatic colours, and names }
  if (Copy(Name, Length(Name) - 4, 5) = 'Color') or (Name = 'background') then
    if DiagramColor(Result) = clNone then
      Result := ''
    else if Copy(Result, 1, 1) <> '#' then
    begin
      Color := DiagramColor(Result);
      Result := LowerCase(Format('#%.2x%.2x%.2x', [Color and $FF, (Color shr 8) and $FF,
        (Color shr 16) and $FF]));
    end;
end;

function TDiagramPanel.IsMixed(const Name: string): Boolean;
begin
  Result := (Name <> 'background') and (FView <> nil) and (FView.StyleOf(Name, 'none') = '');
end;

procedure TDiagramPanel.SetStyle(const Name, Value: string);
begin
  if FView = nil then Exit;
  if Name = 'background' then
    FView.Document.SetModelAttribute(Name, Value)
  else if (Value = '') and ((Name = 'fillColor') or (Name = 'strokeColor')) then
    FView.SetStyle(Name, 'none')
  else
    FView.SetStyle(Name, Value);
  Renew;
end;

function TDiagramPanel.ArrangeBody(Left, Top, Wide: Double): Double;
const
  Pitch = 63;
  FontIcons: array[0..3] of string = ('Bold', 'Italic', 'Underline', 'Strike');
  FontHints: array[0..3] of string = ('굵게', '기울임꼴', '밑줄', '취소선');
  Aligns: array[0..5] of string = ('left', 'center', 'right', 'top', 'middle', 'bottom');
  AlignIcons: array[0..5] of string = ('AlignLeft', 'AlignCenter', 'AlignRight', 'TextTop',
    'TextMiddle', 'TextBottom');
  AlignHints: array[0..5] of string = ('왼쪽 정렬', '가운데 정렬', '오른쪽 정렬', '위쪽 정렬',
    '세로 가운데 정렬', '아래쪽 정렬');
var
  Y, Cell: Double;
  Part: TUiPart;

  function Add(Kind: TUiPartKind; X, Wide: Double; const Caption: string;
    Click: TNotifyEvent; const Data: string = ''; Tag: Integer = 0): TUiPart;
  begin
    Result := AddPart(Kind, X, Y, Wide, 28, Caption);
    Result.OnClick := Click;
    Result.Data := Data;
    Result.Tag := Tag;
  end;

  procedure Group(const Caption: string);
  begin
    AddHeading(Left + 2, Y, Caption);
    Y := Y + 24;
  end;

  { Which entry of a list the selected cells have }
  function NameOf(const List: array of TListEntry; const Role, Default: string): string;
  var
    Entries: TStyleEntries;
    J, K: Integer;
    Fits: Boolean;
    Value: string;
  begin
    for J := 0 to High(List) do
    begin
      Entries := ParseStyle(StringReplace(List[J].Patch, '*', Role, [rfReplaceAll]));
      Fits := True;
      for K := 0 to High(Entries) do
      begin
        Value := StyleOf(Entries[K].Key);
        if (Entries[K].Value = '') and ((Value = '0') or (Value = '1') and
          (Entries[K].Key = 'strokeWidth') or (Value = '100')) then
          Value := '';
        if (Entries[K].Key = Role + 'Fill') and (Value = '') then
          Value := '1';
        if (Entries[K].Key = Role + 'Arrow') and (Value = '') then
          Value := 'none';
        if (Entries[K].Key = Role + 'Fill') and (StyleOf(Role + 'Arrow') <> 'block') and
          (StyleOf(Role + 'Arrow') <> 'oval') and (StyleOf(Role + 'Arrow') <> 'diamondThin') then
          Value := Entries[K].Value;
        Fits := Fits and (Value = Entries[K].Value) and not IsMixed(Entries[K].Key);
      end;
      if Fits then Exit(List[J].Name);
    end;
    Result := Default;
  end;

var
  I: Integer;
  HasShape, HasLine: Boolean;
  Id, Text: string;
begin
  Y := Top;
  if FView = nil then Exit(Y);
  Cell := (Wide - 7 * 4) / 8;
  if not FView.HasSelection then
  begin
    Group('바탕색');
    Y := AddColor(Left, Y, Wide, 'background', '없음') + 12;
    Part := Add(upSwitch, Left + 2, Wide, '격자 보이기', SwitchClick, 'grid');
    Part.Checked := FView.ShowsGrid;
    Y := Y + 40;
    Exit(AddWrapped(Left + 2, Y, Wide - 4, '도형이나 선을 고르면 서식을 바꿀 수 있습니다.', 13,
      UiSecondary));
  end;
  HasShape := False;
  HasLine := False;
  for Id in FView.Document.Selection do
    if FView.Document.Page.Find(Id).Kind = ckEdge then
      HasLine := True
    else
      HasShape := True;
  if HasShape then
  begin
    Group('채우기 색');
    Y := AddColor(Left, Y, Wide, 'fillColor', '채우지 않음') + Pitch - 52;
  end;
  Group('선 색');
  Y := AddColor(Left, Y, Wide, 'strokeColor', '선 없음') + Pitch - 52;
  Group('선 굵기와 종류');
  Text := StyleOf('strokeWidth');
  if Text <> '' then
    Text := Text + ' px';
  Add(upDrop, Left, (Wide - 6) / 2, NameOf(WidthList, '', Text), ListClick, 'width');
  Add(upDrop, Left + (Wide + 6) / 2, (Wide - 6) / 2, NameOf(PatternList, '', ''), ListClick,
    'pattern');
  Y := Y + Pitch - 24;
  if HasLine then
  begin
    Group('시작과 끝 모양');
    Add(upDrop, Left, (Wide - 6) / 2, NameOf(ArrowList, 'start', ''), ListClick, 'start');
    Add(upDrop, Left + (Wide + 6) / 2, (Wide - 6) / 2, NameOf(ArrowList, 'end', ''), ListClick,
      'end');
    Y := Y + Pitch - 24;
  end;
  Group('글자 색');
  Y := AddColor(Left, Y, Wide, 'fontColor', '기본 색') + Pitch - 52;
  Group('글자 크기와 모양');
  Part := Add(upOutline, Left, 28, '', SizeClick, 'smaller', -1);
  Part.Icon := 'Minus';
  Part.Hint := '글자 작게';
  Part := AddPart(upField, Left + 32, Y, 44, 28, StyleOf('fontSize'));
  if (Part.Caption = '') and not IsMixed('fontSize') then
    Part.Caption := IntToStr(12 - Ord(HasLine));
  Part.Center := True;
  Part.Data := 'size';
  Part := Add(upOutline, Left + 80, 28, '', SizeClick, 'larger', 1);
  Part.Icon := 'Plus';
  Part.Hint := '글자 크게';
  for I := 0 to 3 do
  begin
    Part := Add(upOutline, Left + 120 + I * 32, 28, '', CellClick, 'font', 1 shl I);
    Part.Icon := FontIcons[I];
    Part.Hint := FontHints[I];
    Part.Checked := FView.HasFont(1 shl I);
  end;
  Y := Y + Pitch - 24;
  if HasShape then
  begin
    Group('글자 자리');
    for I := 0 to 5 do
    begin
      Text := 'align';
      if I > 2 then
        Text := 'verticalAlign';
      Part := Add(upOutline, Left + I * (Cell + 4) + 8 * Ord(I > 2), Cell, '', CellClick, Text, I);
      Part.Icon := AlignIcons[I];
      Part.Hint := AlignHints[I];
      Part.Checked := StyleOf(Text) = Aligns[I];
      if (StyleOf(Text) = '') and not IsMixed(Text) and ((I = 1) or (I = 4)) then
        Part.Checked := True;
    end;
    Y := Y + Pitch - 24;
  end;
  Group('투명도');
  Add(upDrop, Left, Wide, NameOf(OpacityList, '', StyleOf('opacity') + '%'), ListClick, 'opacity');
  Y := Y + 40;
  Part := Add(upSwitch, Left + 2, Wide, '둥근 모서리', SwitchClick, 'rounded');
  Part.Checked := StyleOf('rounded') = '1';
  Y := Y + 28;
  Part := Add(upSwitch, Left + 2, Wide, '그림자', SwitchClick, 'shadow');
  Part.Checked := StyleOf('shadow') = '1';
  Result := Y + 28;
end;

procedure TDiagramPanel.CellClick(Sender: TObject);
const
  Aligns: array[0..5] of string = ('left', 'center', 'right', 'top', 'middle', 'bottom');
var
  Part: TUiPart;
begin
  Part := TUiPart(Sender);
  if Part.Data = 'font' then
    FView.ToggleFont(Part.Tag)
  else
    FView.SetStyle(Part.Data, Aligns[Part.Tag]);
  Renew;
end;

procedure TDiagramPanel.SwitchClick(Sender: TObject);
var
  Part: TUiPart;
begin
  Part := TUiPart(Sender);
  if Part.Data = 'grid' then
    FView.ShowsGrid := not FView.ShowsGrid
  else if StyleOf(Part.Data) = '1' then
    FView.SetStyle(Part.Data, '0')
  else
    FView.SetStyle(Part.Data, '1');
  Renew;
end;

procedure TDiagramPanel.SizeClick(Sender: TObject);
var
  Size: Double;
begin
  Size := 12;
  if (StyleOf('fontSize') = '') or not ReadNumber(StyleOf('fontSize'), Size) then
    Size := 12;
  FView.SetStyle('fontSize', IntToStr(EnsureRange(Round(Size) + TUiPart(Sender).Tag, 4, 200)));
  Renew;
end;

procedure TDiagramPanel.ListClick(Sender: TObject);
var
  Part: TUiPart;

  procedure Fill(const List: array of TListEntry);
  var
    I: Integer;
    Item: TMenuItem;
  begin
    for I := 0 to High(List) do
    begin
      Item := NewItem(List[I].Name, scNone, ListPick, FPopup);
      Item.Hint := StringReplace(List[I].Patch, '*', Part.Data, [rfReplaceAll]);
      Item.RadioItem := True;
      Item.Checked := List[I].Name = Part.Caption;
      FPopup.Items.Add(Item);
    end;
  end;

begin
  Part := TUiPart(Sender);
  FPopup.Items.Clear;
  if Part.Data = 'width' then
    Fill(WidthList)
  else if Part.Data = 'pattern' then
    Fill(PatternList)
  else if Part.Data = 'opacity' then
    Fill(OpacityList)
  else
    Fill(ArrowList);
  FPopup.PopupAt(Self, Round(Part.X), Round(Part.Y - Scroll + Part.Height + 2));
end;

procedure TDiagramPanel.ListPick(Sender: TObject);
begin
  FView.SetStyles(TMenuItem(Sender).Hint);
  Renew;
end;

{ TDiagramPage }

procedure TDiagramPage.MakeView;
begin
  FView := TOfficeDiagramView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OutsideColor := UiCanvas;
  FView.OnChange := StateChanged;
  FView.OnSelect := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.NewDiagram('페이지 1');
end;

procedure TDiagramPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnSelect := nil;
  FView.OnZoom := nil;
end;

function TDiagramPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TDiagramPage.GetModified: Boolean;
begin
  Result := FView.Document.Modified;
end;

procedure TDiagramPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TDiagramPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TDiagramPage.Kind: string;
begin
  Result := 'diagram';
end;

class function TDiagramPage.Reads(const AFileName: string): Boolean;
begin
  Result := DiagramFormatOf(AFileName) in [dfDrawio, dfDio, dfSvg, dfPng];
end;

class function TDiagramPage.ProblemOf(E: Exception): string;
begin
  if not (E is EDiagramFile) then Exit('');
  case EDiagramFile(E).Problem of
    dpNoOriginal: Result := '이 그림에는 고칠 수 있는 다이어그램이 들어 있지 않습니다.';
    dpBrokenPicture: Result := '그림 파일이 손상되어 읽을 수 없습니다.';
    dpNoDiagram: Result := '파일 안에 다이어그램이 없습니다.';
    dpUnsupported: Result := '이 형식의 다이어그램은 열 수 없습니다.';
  else
    Result := '읽을 수 없는 파일입니다.';
  end;
end;

procedure TDiagramPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '다이어그램|*.drawio|다이어그램(DIO)|*.dio|' +
    '다이어그램이 든 SVG 그림|*.drawio.svg|다이어그램이 든 PNG 그림|*.drawio.png';
  Dialog.DefaultExt := 'drawio';
  case FView.Document.Format of
    dfDio: Dialog.FilterIndex := 2;
    dfSvg: Dialog.FilterIndex := 3;
    dfPng: Dialog.FilterIndex := 4;
  end;
end;

procedure TDiagramPage.EndEdit;
begin
  FView.EndEdit;
end;

function TDiagramPage.IsTyping: Boolean;
begin
  Result := FView.Editing;
end;

function TDiagramPage.CanUndo: Boolean;
begin
  Result := FView.Document.CanUndo;
end;

function TDiagramPage.CanRedo: Boolean;
begin
  Result := FView.Document.CanRedo;
end;

procedure TDiagramPage.Undo;
begin
  FView.Undo;
end;

procedure TDiagramPage.Redo;
begin
  FView.Redo;
end;

function TDiagramPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TDiagramPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

function TDiagramPage.CanFit: Boolean;
begin
  Result := True;
end;

procedure TDiagramPage.ZoomToFit;
begin
  FView.ZoomToFit;
end;

{ "a.drawio.svg" as "a", as the dialog adds the extension even to a name that has it }
function TDiagramPage.PlainName(const Name: string): string;
var
  Extension: string;
begin
  Extension := ExtractFileExt(Name);
  if DiagramFormatOf(Name) in [dfSvg, dfPng] then
    Extension := '.drawio' + Extension;
  Result := Copy(Name, 1, Length(Name) - Length(Extension));
end;

{ The dialog knows only the last part of ".drawio.svg". Without the first part the file would be
  a picture that cannot be opened as a diagram again. "a.txt" becomes "a.txt.drawio". }
function TDiagramPage.FullName(const Name: string): string;
var
  Extension: string;
begin
  Result := Name;
  if DiagramFormatOf(Name) <> dfNone then Exit;
  Extension := LowerCase(ExtractFileExt(Name));
  if (Extension = '.svg') or (Extension = '.png') then
    Result := ChangeFileExt(Name, '.drawio' + Extension)
  else
    Result := Name + '.drawio';
end;

{ TDiagramCommands }

constructor TDiagramCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.ViewMenu, AEditor.ZoomInItem, AEditor.ZoomOutItem,
    AEditor.ZoomFitItem);
  OnShow := AEditor.PartChanged;
  FShapes.Parent := AEditor.Stage;
  FPanel.Parent := AEditor.Stage;
  Host := AEditor;
end;

class function TDiagramCommands.PageClass: TDocumentPageClass;
begin
  Result := TDiagramPage;
end;

class function TDiagramCommands.NewName: string;
begin
  Result := '다이어그램';
end;

class function TDiagramCommands.NewCaption: string;
begin
  Result := '새 다이어그램';
end;

class function TDiagramCommands.Masks: string;
begin
  Result := '*.drawio;*.dio;*.drawio.svg;*.drawio.png';
end;

class function TDiagramCommands.MakesSvg: Boolean;
begin
  Result := True;
end;

class function TDiagramCommands.MakesPng: Boolean;
begin
  Result := True;
end;

procedure TDiagramCommands.ShowBar(Bar: TSheetBar);
var
  Names: TStringList;
  I: Integer;
begin
  Names := TStringList.Create;
  try
    for I := 0 to View.Document.PageCount - 1 do
      Names.Add(View.Document[I].Name);
    Bar.SetSheets(Names, View.PageIndex, '페이지');
  finally
    Names.Free;
  end;
end;

procedure TDiagramCommands.SelectSheet(Index: Integer);
begin
  View.PageIndex := Index;
end;

function TDiagramCommands.ToSvg: string;
begin
  Result := View.ToSvg;
end;

function TDiagramCommands.ToPng: TBytes;
begin
  Result := View.ToPng;
end;

constructor TDiagramCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
  Colors: TColorDialog);
var
  I: Integer;

  function NewMenu(const Caption: string): TMenuItem;
  begin
    Result := TMenuItem.Create(Self);
    Result.Caption := Caption;
    Result.Visible := False;
    Menu.Items.Insert(Menu.Items.IndexOf(Before), Result);
  end;

  procedure Line(Parent: TMenuItem);
  begin
    Parent.Add(NewItem('-', scNone, nil, Self));
  end;

  { The same command in the menu for the right button }
  procedure Repeated(const Name, First: string);
  begin
    Add(FPopup.Items, Name, Items[First].Caption, Items[First].OnClick, Items[First].Tag);
  end;

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FShapeMenu := NewMenu('도형');
  FArrangeMenu := NewMenu('배치');
  FPageMenu := NewMenu('페이지');

  Add(FShapeMenu, 'Edit', '글 고치기 (F2)', ShapeClick, 0);
  Add(FShapeMenu, 'Duplicate', '하나 더 만들기', ShapeClick, 1, scCtrl + Ord('D'));
  Add(FShapeMenu, 'Delete', '지우기 (Delete)', ShapeClick, 2);
  Add(FShapeMenu, 'DeleteLines', '이어진 선까지 지우기', ShapeClick, 3);
  Line(FShapeMenu);
  Add(FShapeMenu, 'Connect', '고른 둘을 선으로 잇기', ShapeClick, 4);
  FLineMenu := Add(FShapeMenu, 'Line', '선 모양', nil);
  for I := 0 to High(LineNames) do
    Add(FLineMenu, 'Line' + IntToStr(I), LineNames[I], LineClick, I).RadioItem := True;
  Add(FShapeMenu, 'Reverse', '선 방향 바꾸기', ShapeClick, 5);
  Line(FShapeMenu);
  Add(FShapeMenu, 'Bold', '굵게', FontClick, 1, scCtrl + Ord('B'));
  Add(FShapeMenu, 'Italic', '기울임꼴', FontClick, 2, scCtrl + Ord('I'));
  Add(FShapeMenu, 'Underline', '밑줄', FontClick, 4, scCtrl + Ord('U'));
  Add(FShapeMenu, 'Strike', '취소선', FontClick, 8, scCtrl + scShift + Ord('X'));
  Line(FShapeMenu);
  Add(FShapeMenu, 'Fold', '접기 또는 펴기', ShapeClick, 6);
  Add(FShapeMenu, 'Lock', '잠그기', ShapeClick, 7, scCtrl + Ord('L'));

  Add(FArrangeMenu, 'Front', '맨 앞으로', ShapeClick, 8, scCtrl + scShift + Ord('F'));
  Add(FArrangeMenu, 'Back', '맨 뒤로', ShapeClick, 9, scCtrl + scShift + Ord('B'));
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Group', '그룹으로 묶기', ShapeClick, 10, scCtrl + Ord('G'));
  Add(FArrangeMenu, 'Ungroup', '그룹 풀기', ShapeClick, 11, scCtrl + scShift + Ord('U'));
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Turn', '오른쪽으로 90도 돌리기', ShapeClick, 12, scCtrl + Ord('R'));
  Add(FArrangeMenu, 'FlipH', '좌우 뒤집기', ShapeClick, 13);
  Add(FArrangeMenu, 'FlipV', '상하 뒤집기', ShapeClick, 14);
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Left', '왼쪽 맞춤', AlignClick, Ord(dsLeft));
  Add(FArrangeMenu, 'Center', '가로 가운데 맞춤', AlignClick, Ord(dsCenter));
  Add(FArrangeMenu, 'Right', '오른쪽 맞춤', AlignClick, Ord(dsRight));
  Add(FArrangeMenu, 'Top', '위쪽 맞춤', AlignClick, Ord(dsTop));
  Add(FArrangeMenu, 'Middle', '세로 가운데 맞춤', AlignClick, Ord(dsMiddle));
  Add(FArrangeMenu, 'Bottom', '아래쪽 맞춤', AlignClick, Ord(dsBottom));
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'SpaceX', '가로 간격 같게', AlignClick, 10);
  Add(FArrangeMenu, 'SpaceY', '세로 간격 같게', AlignClick, 11);

  Add(FPageMenu, 'AddPage', '페이지 추가', PageClick, 0);
  Add(FPageMenu, 'CopyPage', '페이지 복제', PageClick, 1);
  Add(FPageMenu, 'RenamePage', '페이지 이름 바꾸기...', PageClick, 2);
  Add(FPageMenu, 'DeletePage', '페이지 삭제', PageClick, 3);

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'Cut', '잘라내기', ShapeClick, 20);
  Add(FPopup.Items, 'Copy', '복사', ShapeClick, 21);
  Add(FPopup.Items, 'Paste', '붙여넣기', ShapeClick, 22);
  Add(FPopup.Items, 'All', '모두 선택', ShapeClick, 23);
  Line(FPopup.Items);
  Repeated('PopupEdit', 'Edit');
  Repeated('PopupDuplicate', 'Duplicate');
  Repeated('PopupDelete', 'Delete');
  Line(FPopup.Items);
  Repeated('PopupFront', 'Front');
  Repeated('PopupBack', 'Back');
  Repeated('PopupGroup', 'Group');
  Repeated('PopupUngroup', 'Ungroup');

  FShowsShapes := True;
  FShowsPanel := True;
  FShapes := TShapePanel.Create(Self);
  FShapes.Visible := False;
  FShapes.Align := alLeft;
  FPanel := TDiagramPanel.Create(Self);
  FPanel.Visible := False;
  FPanel.Align := alRight;
  FPanel.ColorDialog := Colors;
  FPanel.OnClose := PanelClose;
end;

destructor TDiagramCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TDiagramCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Dg' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TDiagramCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TDiagramCommands.GetView: TOfficeDiagramView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TDiagramPage(FPage).View;
end;

procedure TDiagramCommands.AddTools(Ribbon: TRibbon; ViewMenu, ZoomIn, ZoomOut,
  ZoomFit: TMenuItem);
begin
  Add(ViewMenu, 'Shapes', '도형 모음', ViewClick, 0);
  Add(ViewMenu, 'Panel', '서식 패널', ViewClick, 1);
  Add(ViewMenu, 'Grid', '격자', ViewClick, 2);
  Ribbon.BeginTools('diagram');
  Ribbon.AddTool('Shapes', Items['Shapes']);
  Ribbon.AddGap;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddTool('Underline', Items['Underline']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddTool('TextFormat', Items['Panel']);
  Ribbon.AddGap;
  Ribbon.AddTool('Relationship', Items['Connect']);
  Ribbon.AddList('LineElbow', FLineMenu, 112);
  Ribbon.AddGap;
  Ribbon.AddTool('Copy', Items['Duplicate']);
  Ribbon.AddTool('Trash', Items['Delete']);
  Ribbon.AddTool('Front', Items['Front']);
  Ribbon.AddTool('Back', Items['Back']);
  Ribbon.AddTool('Group', Items['Group']);
  Ribbon.AddTool('Ungroup', Items['Ungroup']);
  Ribbon.AddTool('Turn', Items['Turn']);
  Ribbon.AddGap;
  Ribbon.AddTool('Grid', Items['Grid']);
  Ribbon.AddTool('ZoomOut', ZoomOut);
  Ribbon.AddTool('ZoomIn', ZoomIn);
  Ribbon.AddTool('Fit', ZoomFit);
end;

procedure TDiagramCommands.ShowPage(APage: TDocumentPage);
var
  I, Count: Integer;
  Item: TMenuItem;
  HasLine: Boolean;
  Id: string;
begin
  if (APage <> nil) and not (APage is TDiagramPage) then
    APage := nil;
  FPage := APage;
  FShapeMenu.Visible := APage <> nil;
  FArrangeMenu.Visible := APage <> nil;
  FPageMenu.Visible := APage <> nil;
  Items['Shapes'].Visible := APage <> nil;
  Items['Panel'].Visible := APage <> nil;
  Items['Grid'].Visible := APage <> nil;
  FShapes.View := View;
  FShapes.Visible := FShowsShapes and (View <> nil);
  FPanel.Visible := FShowsPanel and (View <> nil);
  FPanel.ShowView(View);
  Count := 0;
  if View <> nil then
    Count := View.SelectionCount;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    { Most are for what is selected. }
    Item.Enabled := (Count > 0) or (APage <> nil) and
      ((TMethod(Item.OnClick).Code = @TDiagramCommands.PageClick) or
      (TMethod(Item.OnClick).Code = @TDiagramCommands.ViewClick) or (Item.Tag >= 22) and
      (Item.Tag <= 23));
  end;
  if View = nil then Exit;
  View.PopupMenu := FPopup;
  HasLine := False;
  for Id in View.Document.Selection do
    if View.Document.Page.Find(Id).Kind = ckEdge then
      HasLine := True;
  Items['Line'].Enabled := HasLine;
  Items['Reverse'].Enabled := HasLine;
  Items['Edit'].Enabled := Count = 1;
  Items['PopupEdit'].Enabled := Count = 1;
  Items['Connect'].Enabled := (Count = 2) and not HasLine;
  Items['Fold'].Enabled := (Count = 1) and (View.Selected <> nil) and
    (View.Document.Page.ChildrenOf(View.Selected.Id) <> nil);
  Items['Group'].Enabled := Count > 1;
  Items['PopupGroup'].Enabled := Count > 1;
  for I := Ord(dsLeft) to Ord(dsBottom) do
    FArrangeMenu[FArrangeMenu.IndexOf(Items['Left']) + I].Enabled := Count > 1;
  Items['SpaceX'].Enabled := Count > 2;
  Items['SpaceY'].Enabled := Count > 2;
  Items['DeletePage'].Enabled := View.Document.PageCount > 1;
  Items['Bold'].Checked := View.HasFont(1);
  Items['Italic'].Checked := View.HasFont(2);
  Items['Underline'].Checked := View.HasFont(4);
  Items['Strike'].Checked := View.HasFont(8);
  Items['Lock'].Checked := View.StyleOf('locked') = '1';
  Items['Shapes'].Checked := FShowsShapes;
  Items['Panel'].Checked := FShowsPanel;
  Items['Grid'].Checked := View.ShowsGrid;
  for I := 0 to High(LineStyles) do
  begin
    FLineMenu[I].Enabled := HasLine;
    FLineMenu[I].Checked := HasLine and
      (View.StyleOf('edgeStyle', 'none') = StyleValue(LineStyles[I], 'edgeStyle')) and
      ((View.StyleOf('curved') = '1') = (StyleValue(LineStyles[I], 'curved') = '1')) and
      ((View.StyleOf('rounded') = '1') = (StyleValue(LineStyles[I], 'rounded') = '1'));
  end;
end;

procedure TDiagramCommands.ShapeClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.EditLabel;
    1: View.Duplicate;
    2: View.DeleteSelected;
    3: View.DeleteSelected(True);
    4: View.ConnectSelected;
    5: View.ReverseLines;
    6:
      if View.Selected <> nil then
        View.Fold(View.Selected.Id);
    7:
      if View.StyleOf('locked') = '1' then
        View.SetStyle('locked', '')
      else
        View.SetStyle('locked', '1');
    8, 9: View.Reorder(TMenuItem(Sender).Tag = 8);
    10: View.Group;
    11: View.Ungroup;
    12: View.Turn(90);
    13: View.Flip('flipH');
    14: View.Flip('flipV');
    20: View.CutToClipboard;
    21: View.CopyToClipboard;
    22: View.PasteFromClipboard;
    23: View.SelectAll;
  end;
  if not View.Editing and View.CanFocus then
    View.SetFocus;
end;

procedure TDiagramCommands.FontClick(Sender: TObject);
begin
  if View <> nil then
    View.ToggleFont(TMenuItem(Sender).Tag);
end;

procedure TDiagramCommands.LineClick(Sender: TObject);
begin
  if View <> nil then
    View.SetStyles(LineStyles[TMenuItem(Sender).Tag]);
end;

procedure TDiagramCommands.AlignClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag >= 10 then
    View.Distribute(TMenuItem(Sender).Tag = 11)
  else
    View.AlignSelected(TDiagramSide(TMenuItem(Sender).Tag));
end;

procedure TDiagramCommands.ViewClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: FShowsShapes := not FShowsShapes;
    1: FShowsPanel := not FShowsPanel;
    2: View.ShowsGrid := not View.ShowsGrid;
  end;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TDiagramCommands.PanelClose(Sender: TObject);
begin
  FShowsPanel := False;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TDiagramCommands.PageClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: AddSheet;
    1: View.DuplicatePage(View.Document.Page.Name + ' 사본');
    2: RenameSheet;
    3: DeleteSheet;
  end;
end;

procedure TDiagramCommands.AddSheet;
begin
  View.AddPage(Format('페이지 %d', [View.Document.PageCount + 1]));
end;

procedure TDiagramCommands.RenameSheet;
var
  Name: string;
begin
  Name := View.Document.Page.Name;
  if AskText('페이지 이름', '', '', Name) and (Trim(Name) <> '') then
    View.RenamePage(Trim(Name));
  if View.CanFocus then
    View.SetFocus;
end;

procedure TDiagramCommands.DeleteSheet;
begin
  { It can be undone, so there is no question. }
  View.DeletePage;
end;

{ TOfficeDiagram }

constructor TOfficeDiagram.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TDiagramCommands(AddFormat(TDiagramCommands));
end;

function TOfficeDiagram.GetView: TOfficeDiagramView;
begin
  Result := FTools.View;
end;

end.
