{ What the window has for a whiteboard: its menus, the shapes, stickers and templates at the left and
  the format at the right }
unit Office.BoardEditor;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus,
  Vcl.VectorGraphics, Office.Ui, Office.Board.Model, Office.Board.Session, Office.BoardView,
  Office.Editor, Office.Chrome, Office.Panels;

type
  { What can be put on the page. A shape goes where the page is clicked next, or into the middle with
    two clicks. A sticker comes at once. A template asks for its place. }
  TBoardShelf = class(TOfficeSurface)
  private
    FView: TBoardView;
    FOnTemplate: TIndexEvent;
    procedure DrawItem(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawTemplate(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure ShapeClick(Sender: TObject);
    procedure ShapeDblClick(Sender: TObject);
    procedure StickerClick(Sender: TObject);
    procedure TemplateClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure DrawFixed(ACanvas: TVectorCanvas); override;
  public
    constructor Create(AOwner: TComponent); override;
    property View: TBoardView read FView write FView;
    property OnTemplate: TIndexEvent read FOnTemplate write FOnTemplate;
  end;

  { The format of what is selected, of the tool that is held, or of the page }
  TBoardPanel = class(TSidePanel)
  private
    FPopup: TPopupMenu;
    FView: TBoardView;
    { The kind of all that is selected, or '' }
    function Kind: string;
    procedure AlignClick(Sender: TObject);
    procedure DrawPair(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawSwatch(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    procedure MarkClick(Sender: TObject);
    procedure PairClick(Sender: TObject);
    procedure PageClick(Sender: TObject);
    procedure SizeClick(Sender: TObject);
    procedure SwatchClick(Sender: TObject);
    procedure TableClick(Sender: TObject);
    procedure ToolClick(Sender: TObject);
    procedure WidthClick(Sender: TObject);
  protected
    function ArrangeBody(Left, Top, Wide: Double): Double; override;
    procedure GetColors(var Colors: array of string; out Caption: string); override;
    function IsMixed(const Name: string): Boolean; override;
    procedure SetStyle(const Name, Value: string); override;
    function StyleOf(const Name: string): string; override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure ShowView(AView: TBoardView);
  end;

  { Looks through all pages, the one in front first }
  TBoardFindBar = class(TFindBar)
  private
    { The last place, and for what }
    FAt: Integer;
    FSought: string;
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  public
    constructor Create(AOwner: TComponent); override;
  end;

  { A whiteboard }
  TBoardPage = class(TDocumentPage)
  private
    FView: TBoardView;
    procedure BoardLink(Sender: TObject);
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
    procedure Load(const AFileName: string; const Password: string = ''); override;
    procedure EndEdit; override;
    function IsTyping: Boolean; override;
    procedure FocusEditor; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    function CanFit: Boolean; override;
    procedure ZoomToFit; override;
    property View: TBoardView read FView;
  end;

  { The menus "그리기", "배치" and "쪽". They work on the whiteboard in front. }
  TBoardCommands = class(TOfficeCommands)
  private
    FArrangeMenu, FDrawMenu, FFormatMenu, FGridMenu, FPageMenu: TMenuItem;
    FFindBar: TBoardFindBar;
    FItems: TStringList;
    FOnShow: TNotifyEvent;
    FPage: TDocumentPage;
    FPanel: TBoardPanel;
    FPopup: TPopupMenu;
    FShelf: TBoardShelf;
    FShowsPanel, FShowsShelf: Boolean;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    procedure FocusView;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TBoardView;
    procedure AlignClick(Sender: TObject);
    procedure EditClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure FormatClick(Sender: TObject);
    procedure GridClick(Sender: TObject);
    procedure InsertClick(Sender: TObject);
    procedure MarkClick(Sender: TObject);
    procedure PageClick(Sender: TObject);
    procedure PanelClose(Sender: TObject);
    procedure ShowClick(Sender: TObject);
    procedure TemplatePick(Sender: TObject; Index: Integer);
    procedure ToolClick(Sender: TObject);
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
    class function Prints: Boolean; override;
    procedure ShowBar(Bar: TSheetBar); override;
    procedure SelectSheet(Index: Integer); override;
    function ToSvg: string; override;
    function ToPng: TBytes; override;
    procedure AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut, ZoomFit: TMenuItem);
    procedure AddSheet; override;
    { Asks for the new name of the page in front }
    procedure RenameSheet; override;
    procedure DeleteSheet; override;
    { Asks which pages, and puts them behind the last one as pictures to draw on }
    procedure ImportPdf(const FileName: string);
    procedure ImportPages(const FileName, Range: string);
    procedure Print; override;
    { The whiteboard in front, or nil when the page is something else }
    procedure ShowPage(APage: TDocumentPage); override;
    property FindBar: TBoardFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Panel: TBoardPanel read FPanel;
    property Shelf: TBoardShelf read FShelf;
    property View: TBoardView read GetView;
    { One of the panels was opened or closed. }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { Whiteboards as a component. See TOfficeEditor. }
  TOfficeBoard = class(TOfficeEditor)
  private
    FTools: TBoardCommands;
    function GetView: TBoardView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TBoardCommands read FTools;
    { The document in front, or nil }
    property View: TBoardView read GetView;
  end;

{ "1-3, 5" as numbers from 1 in their order, at most Limit of them. Nothing means all. }
function PagesOfRange(const Text: string; Count, Limit: Integer): TIntegerDynArray;

implementation

uses
  Math, StrUtils, System.UITypes, Vcl.Backend, Vcl.Clipbrd, Vcl.Forms, Vcl.Printers, Office.Json,
  Office.Slide.Theme, Office.Slide.Shapes, Office.Slide.Canvas, Office.SlideShow,
  Office.Board.Edit, Office.Board.Shapes, Office.Board.Paint, Office.Board.Templates,
  Office.BoardShow, Office.Pdf.Document, Office.Pdf.Objects, Office.Pdf.Convert,
  Office.Xmind.Types, Office.Xmind.Picture, Office.Numbers, Office.Prompt;

const
  PanelGap = 10;
  MostPdfPages = 50;
  ShapeNames: array[0..7] of string = ('사각형', '둥근 사각형', '타원', '삼각형', '마름모', '별',
    '말풍선', '블록 화살표');
  StickerNames: array[0..18] of string = ('별', '하트', '확인', '좋아요', '아이디어', '불꽃',
    '트로피', '메달', '깃발', '로켓', '반짝임', '화살표', '말풍선', '연필', '책', '시계', '1', '2',
    '3');
  FormatNames: array[0..3] of string = ('자유 캔버스', '16:9 와이드', 'A4 세로', 'A4 가로');
  FormatIds: array[0..3] of string = ('freeform', 'wide_16_9', 'a4_portrait', 'a4_landscape');
  GridNames: array[0..2] of string = ('점 격자', '선 격자', '격자 없음');
  GridIds: array[0..2] of string = ('dot', 'line', 'blank');
  ToolNames: array[TBoardTool] of string = ('선택', '손바닥 (이동)', '포스트잇', '텍스트', '도형',
    '연결선', '펜', '형광펜', '지우개');
  ToolKeys: array[TBoardTool] of string = ('Select', 'Hand', 'Sticky', 'Text', 'Shape',
    'Connector', 'Pen', 'Marker', 'Eraser');

function PagesOfRange(const Text: string; Count, Limit: Integer): TIntegerDynArray;
var
  Chosen: TBits;
  Parts: TStringArray;
  Part, First, Last: string;
  I, A, B, Found: Integer;

  procedure Take(Number: Integer);
  begin
    if (Number < 1) or (Number > Count) or Chosen[Number] or (Found = Limit) then Exit;
    Chosen[Number] := True;
    Inc(Found);
  end;

begin
  Result := nil;
  Found := 0;
  Chosen := TBits.Create(Count + 1);
  try
    if Trim(Text) = '' then
      for I := 1 to Count do
        Take(I);
    Parts := Text.Split([',']);
    for Part in Parts do
    begin
      I := Pos('-', Part);
      if I = 0 then
      begin
        Take(StrToIntDef(Trim(Part), 0));
        Continue;
      end;
      First := Trim(Copy(Part, 1, I - 1));
      Last := Trim(Copy(Part, I + 1, MaxInt));
      if not TryStrToInt(First, A) or not TryStrToInt(Last, B) then Continue;
      A := Max(1, A);
      B := Min(Count, B);
      for I := Min(A, B) to Max(A, B) do
        Take(I);
    end;
    SetLength(Result, Found);
    Found := 0;
    for I := 1 to Count do
      if Chosen[I] then
      begin
        Result[Found] := I;
        Inc(Found);
      end;
  finally
    Chosen.Free;
  end;
end;

function NumberToText(Value: Double): string;
begin
  { RoundTo multiplies by a hundredth, which is not exact on ARM: 20 becomes 20.000000000000004. }
  Result := DoubleToJsonText(Round(Value * 100) / 100);
end;

function ShapeName(const Id: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(BoardShapes) do
    if BoardShapes[I] = Id then
      Result := ShapeNames[I];
end;

{ TBoardShelf }

constructor TBoardShelf.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Background := UiCanvas;
  RightGap := PanelGap;
  Width := 216;
end;

procedure TBoardShelf.Arrange;
const
  Columns = 4;
  Cell = 47;
var
  Top: Double;
  Column, I: Integer;
  Group: TTemplateGroup;
  IsFirst: Boolean;
  Part: TUiPart;

  procedure Heading(const Caption: string);
  begin
    if Column > 0 then
      Top := Top + Cell;
    Column := 0;
    if Top > 12 then
      Top := Top + 10;
    AddText(16, Top, Width - 40, Caption, 12, UiSecondary, True);
    Top := Top + 24;
  end;

  function NewCell(const Hint: string; Tag: Integer; Click: TNotifyEvent): TUiPart;
  begin
    if Column = Columns then
    begin
      Column := 0;
      Top := Top + Cell;
    end;
    Result := AddPart(upCustom, 8 + Column * Cell, Top, Cell, Cell);
    Result.Hint := Hint;
    Result.Tag := Tag;
    Result.OnClick := Click;
    Result.OnDraw := DrawItem;
    Inc(Column);
  end;

begin
  Top := 12;
  Column := 0;
  Heading('도형');
  for I := 0 to High(BoardShapes) do
  begin
    Part := NewCell(ShapeNames[I], I, ShapeClick);
    Part.OnDblClick := ShapeDblClick;
    Part.Data := 'shape';
    Part.Checked := (FView <> nil) and (FView.Tool = btShape) and (FView.Shape = BoardShapes[I]);
  end;
  Heading('스티커');
  for I := 0 to High(StickerIds) do
    NewCell(StickerNames[I] + ' 스티커', I, StickerClick).Data := 'sticker';
  for Group := Low(TTemplateGroup) to High(TTemplateGroup) do
  begin
    IsFirst := True;
    for I := 0 to High(BoardTemplates) do
      if BoardTemplates[I].Group = Group then
      begin
        if IsFirst then
          Heading('템플릿: ' + TemplateGroupNames[Group]);
        IsFirst := False;
        Part := AddPart(upCustom, 8, Top, Width - PanelGap - 16, 30, BoardTemplates[I].Title);
        Part.Hint := BoardTemplates[I].About;
        Part.Tag := I;
        Part.OnClick := TemplateClick;
        Part.OnDraw := DrawTemplate;
        Top := Top + 30;
      end;
  end;
  ContentHeight := Top + 12;
end;

procedure TBoardShelf.DrawBack(ACanvas: TVectorCanvas);
begin
  inherited DrawBack(ACanvas);
  DrawBox(ACanvas, 0, 0, Width - PanelGap, Height, 10, UiSurface);
end;

procedure TBoardShelf.DrawFixed(ACanvas: TVectorCanvas);
begin
  DrawCorners(ACanvas, 0, 0, Width - PanelGap, Height, 10, UiCanvas, UiBorder);
end;

procedure TBoardShelf.DrawItem(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Canvas: TPlainSlideCanvas;
  Pen: TSlidePen;
  Shape: string;
  Wide, Tall: Double;
begin
  if Part.IsChecked then
    DrawBox(ACanvas, Part.X + 2, Part.Y + 2, Part.Width - 4, Part.Height - 4, 6, UiAccentSoft,
      UiAccent)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X + 2, Part.Y + 2, Part.Width - 4, Part.Height - 4, 6, UiHover);
  Canvas := TPlainSlideCanvas.Create(ACanvas);
  try
    if Part.Data = 'sticker' then
    begin
      DrawSticker(Canvas, StickerIds[Part.Tag], '', BoardRect(Part.X + 9, Part.Y + 9,
        Part.Width - 18, Part.Height - 18));
      Exit;
    end;
    Shape := BoardShapes[Part.Tag];
    Wide := 28;
    Tall := 28;
    if (Shape = 'rectangle') or (Shape = 'rounded_rectangle') or (Shape = 'block_arrow') then
      Tall := 20;
    Canvas.Move(Part.X + (Part.Width - Wide) / 2, Part.Y + (Part.Height - Tall) / 2);
    Pen := Default(TSlidePen);
    Pen.Color := $FF252423;
    Pen.Width := 1.5;
    Canvas.StrokePath(ShapeOutline(Shape, Wide, Tall), Pen);
  finally
    Canvas.Free;
  end;
end;

procedure TBoardShelf.DrawTemplate(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y + 1, Part.Width, Part.Height - 2, 6, UiHover);
  DrawIcon(ACanvas, 'Template', Part.X + 7, Part.Y + (Part.Height - IconSize('Template')) / 2,
    UiSecondary);
  DrawLabel(ACanvas, Part.X + 34, Part.Y + Part.Height / 2, Fit(Part.Caption, Part.Width - 40, 13),
    13, UiText);
end;

procedure TBoardShelf.ShapeClick(Sender: TObject);
begin
  if FView = nil then Exit;
  FView.Shape := BoardShapes[TUiPart(Sender).Tag];
  FView.Tool := btShape;
  Renew;
end;

procedure TBoardShelf.ShapeDblClick(Sender: TObject);
var
  Place: TBoardPoint;
begin
  if FView = nil then Exit;
  FView.Shape := BoardShapes[TUiPart(Sender).Tag];
  Place := FView.Middle;
  FView.AddShapeAt(Place.X, Place.Y);
  FView.Tool := btSelect;
end;

procedure TBoardShelf.StickerClick(Sender: TObject);
begin
  if FView = nil then Exit;
  FView.AddSticker(StickerIds[TUiPart(Sender).Tag]);
  if FView.CanFocus then
    FView.SetFocus;
end;

procedure TBoardShelf.TemplateClick(Sender: TObject);
begin
  if Assigned(FOnTemplate) then
    FOnTemplate(Self, TUiPart(Sender).Tag);
end;

{ TBoardPanel }

type
  TNamedValue = record
    Name, Value: string;
  end;

const
  StickyColors: array[0..7] of string = ('#FFF3A1', '#FFD1D8', '#FFDAB3', '#CCF0D2', '#CBE4FF',
    '#E3D7FF', '#C2EFEA', '#FFFFFF');
  InkColors: array[0..7] of string = ('#1F1D1A', '#475569', '#2563EB', '#0D9488', '#16A34A',
    '#D97706', '#E11D48', '#7C3AED');
  MarkerColors: array[0..5] of string = ('#FFE066', '#FFAFCC', '#A7F3D0', '#93C5FD', '#FDBA74',
    '#DDD6FE');
  { A filling and its line }
  ShapePairs: array[0..7, 0..1] of string = (('#FFFFFF', '#CBD5E1'), ('#F7F5F0', '#C7C0B3'),
    ('#EEF6FF', '#60A5FA'), ('#ECFDF3', '#34D399'), ('#FFFBEB', '#F59E0B'),
    ('#FFF1F2', '#FB7185'), ('#F5F3FF', '#A78BFA'), ('transparent', '#94A3B8'));
  TextPairs: array[0..5, 0..1] of string = (('transparent', ''), ('#FFFFFF', '#E4DFD5'),
    ('#F7F5F0', '#E4DFD5'), ('#FFF3A1', ''), ('#EEF6FF', '#BFDBFE'), ('#ECFDF3', '#A7F3D0'));
  FontSizes: array[0..5] of Integer = (14, 16, 20, 24, 32, 48);
  DashList: array[0..2] of TNamedValue = ((Name: '실선'; Value: 'solid'),
    (Name: '파선'; Value: 'dashed'), (Name: '점선'; Value: 'dotted'));
  HeadList: array[0..3] of TNamedValue = ((Name: '없음'; Value: 'none'),
    (Name: '화살표'; Value: 'arrow'), (Name: '삼각형'; Value: 'triangle'),
    (Name: '원'; Value: 'circle'));
  RouteList: array[0..2] of TNamedValue = ((Name: '곧은 선'; Value: 'straight'),
    (Name: '곡선'; Value: 'curved'), (Name: '꺾은선'; Value: 'elbow'));
  PenWidths: array[0..2] of string = ('2', '4', '8');
  MarkerWidths: array[0..2] of string = ('16', '22', '32');
  LineWidths: array[0..2] of string = ('1.5', '2.5', '4');

constructor TBoardPanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Title := '서식';
  FPopup := TPopupMenu.Create(Self);
end;

procedure TBoardPanel.ShowView(AView: TBoardView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

function TBoardPanel.Kind: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to FView.Session.Selection.Count - 1 do
    if I = 0 then
      Result := TextIn(FView.Session.Find(FView.Session.Selection[I]), 'kind')
    else if TextIn(FView.Session.Find(FView.Session.Selection[I]), 'kind') <> Result then
      Exit('');
end;

procedure TBoardPanel.GetColors(var Colors: array of string; out Caption: string);
const
  Papers: array[0..9] of string = ('#ffffff', '#fffdf8', '#faf8f3', '#f7f5f0', '#eef6ff',
    '#ecfdf3', '#fffbeb', '#fff1f2', '#f5f3ff', '#1f1d1a');
  Inks: array[0..9] of string = ('#1f1d1a', '#475569', '#94a3b8', '#2563eb', '#0d9488', '#16a34a',
    '#d97706', '#e11d48', '#7c3aed', '#ffffff');
var
  I: Integer;
begin
  Caption := '자주 쓰는 색';
  for I := 0 to 9 do
    if (Palette = 'fill') or (Palette = 'paper') or (Palette = 'sticky') then
      Colors[I] := Papers[I]
    else
      Colors[I] := Inks[I];
end;

{ "sticky" and "paper" stand for the color of a note and of the page. }
function TBoardPanel.StyleOf(const Name: string): string;
var
  Ground: TJson;
begin
  Result := '';
  if FView = nil then Exit;
  if Name = 'paper' then
  begin
    Ground := FView.Session.Page.Find('background');
    Result := TextIn(Ground, 'color', BoardPaper);
  end
  else if Name = 'sticky' then
    Result := FView.StyleOf('color')
  else
    Result := FView.StyleOf(Name);
  if (Copy(Result, 1, 1) <> '#') and ((Name = 'fill') or (Name = 'stroke')) then
    Result := '';
end;

function TBoardPanel.IsMixed(const Name: string): Boolean;
begin
  Result := (Name <> 'paper') and (FView <> nil) and (FView.Session.Selection.Count > 1) and
    (StyleOf(Name) = '');
end;

procedure TBoardPanel.SetStyle(const Name, Value: string);
begin
  if FView = nil then Exit;
  if Name = 'paper' then
  begin
    if Value = '' then
      FView.Session.SetPaper(BoardPaper)
    else
      FView.Session.SetPaper(UpperCase(Value));
  end
  else if Name = 'sticky' then
    FView.SetStyle('color', UpperCase(IfThen(Value = '', StickyColors[0], Value)))
  else if (Value = '') and ((Name = 'fill') or (Name = 'stroke')) then
    FView.SetStyle(Name, 'transparent')
  else if Value = '' then
    FView.SetStyle(Name, BoardInk)
  else
    FView.SetStyle(Name, UpperCase(Value));
  Renew;
end;

function NameIn(const List: array of TNamedValue; const Value: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(List) do
    if List[I].Value = Value then
      Result := List[I].Name;
end;

function TBoardPanel.ArrangeBody(Left, Top, Wide: Double): Double;
const
  MarkIcons: array[0..3] of string = ('Bold', 'Italic', 'Underline', 'Strike');
  MarkIds: array[0..3] of string = ('bold', 'italic', 'underline', 'strike');
  MarkHints: array[0..3] of string = ('굵게', '기울임꼴', '밑줄', '취소선');
  AlignIcons: array[0..2] of string = ('AlignLeft', 'AlignCenter', 'AlignRight');
  AlignIds: array[0..2] of string = ('left', 'center', 'right');
  AlignHints: array[0..2] of string = ('왼쪽 정렬', '가운데 정렬', '오른쪽 정렬');
var
  Y: Double;

  procedure Group(const Caption: string);
  begin
    AddHeading(Left + 2, Y, Caption);
    Y := Y + 24;
  end;

  function Add(Kind: TUiPartKind; X, Room: Double; const Caption: string; Click: TNotifyEvent;
    const Data: string = ''; Tag: Integer = 0): TUiPart;
  begin
    Result := AddPart(Kind, X, Y, Room, 28, Caption);
    Result.OnClick := Click;
    Result.Data := Data;
    Result.Tag := Tag;
  end;

  { Round fields of color in one row }
  procedure Swatches(const Colors: array of string; const Name, Current: string);
  var
    I: Integer;
    Part: TUiPart;
  begin
    for I := 0 to High(Colors) do
    begin
      Part := AddPart(upCustom, Left + I * 31, Y, 27, 27, Colors[I]);
      Part.Hint := Colors[I];
      Part.Data := Name;
      Part.OnClick := SwatchClick;
      Part.OnDraw := DrawSwatch;
      Part.Checked := SameText(Colors[I], Current);
    end;
    Y := Y + 36;
  end;

  procedure Pairs(const Name: string);
  var
    I, Last: Integer;
    Part: TUiPart;
    Fill: string;
  begin
    Last := High(ShapePairs);
    if Name = 'text' then
      Last := High(TextPairs);
    for I := 0 to Last do
    begin
      if Name = 'text' then
        Fill := TextPairs[I, 0]
      else
        Fill := ShapePairs[I, 0];
      Part := AddPart(upCustom, Left + I * 31, Y, 27, 27);
      Part.Hint := IfThen(Fill = 'transparent', '채우지 않음', Fill);
      Part.Data := Name;
      Part.Tag := I;
      Part.OnClick := PairClick;
      Part.OnDraw := DrawPair;
      if Name = 'text' then
        Part.Checked := SameText(FView.StyleOf('background'), Fill) or
          (FView.StyleOf('background') = '') and (I = 0) and not IsMixed('background')
      else
        Part.Checked := SameText(FView.StyleOf('fill'), Fill) and
          SameText(FView.StyleOf('stroke'), ShapePairs[I, 1]);
    end;
    Y := Y + 36;
  end;

  procedure Widths(const Names: array of string; const Name, Current: string);
  var
    I: Integer;
  begin
    for I := 0 to High(Names) do
      Add(upOutline, Left + I * (Wide + 6) / 3, (Wide - 12) / 3, Names[I] + ' px', WidthClick,
        Name + '=' + Names[I]).Checked := Names[I] = Current;
    Y := Y + 40;
  end;

  procedure Letters(HasAlign: Boolean);
  var
    I: Integer;
    Part: TUiPart;
    Text: string;
  begin
    Group('글자 크기와 모양');
    Part := Add(upOutline, Left, 28, '', SizeClick, 'smaller', -1);
    Part.Icon := 'Minus';
    Part.Hint := '글자 작게';
    Text := StyleOf('fontSize');
    if (Text = '') and not IsMixed('fontSize') then
      if Kind = 'sticky' then
        Text := IntToStr(StickyFontSize)
      else if Kind = 'text' then
        Text := IntToStr(TextFontSize)
      else
        Text := IntToStr(ShapeFontSize);
    Part := Add(upField, Left + 32, 44, Text, nil, 'size');
    Part.Center := True;
    Part := Add(upOutline, Left + 80, 28, '', SizeClick, 'larger', 1);
    Part.Icon := 'Plus';
    Part.Hint := '글자 크게';
    if HasAlign then
      for I := 0 to 3 do
      begin
        Part := Add(upOutline, Left + 120 + I * 32, 28, '', MarkClick, MarkIds[I]);
        Part.Icon := MarkIcons[I];
        Part.Hint := MarkHints[I];
        Part.Checked := FView.HasMark(MarkIds[I]);
      end;
    Y := Y + 34;
    if HasAlign then
    begin
      Text := StyleOf('align');
      for I := 0 to 2 do
      begin
        Part := Add(upOutline, Left + I * 32, 28, '', AlignClick, AlignIds[I]);
        Part.Icon := AlignIcons[I];
        Part.Hint := AlignHints[I];
        Part.Checked := Text = AlignIds[I];
      end;
      Y := Y + 34;
    end;
    Y := Y + 6;
  end;

  procedure Lists(const Caption: string; const Names, Values: array of string);
  var
    I: Integer;
    Room: Double;
  begin
    Group(Caption);
    Room := (Wide - 6 * High(Names)) / Length(Names);
    for I := 0 to High(Names) do
      Add(upDrop, Left + I * (Room + 6), Room, Values[I], ListClick, Names[I]);
    Y := Y + 40;
  end;

  procedure ForSticky;
  begin
    Group('종이 색');
    if FView.Tool = btSticky then
      Swatches(StickyColors, 'tool.sticky', FView.StickyColor)
    else
      Swatches(StickyColors, 'color', FView.StyleOf('color'));
  end;

  procedure ForPage;
  var
    I: Integer;
    Format, Grid: string;
  begin
    Group('쪽 바탕색');
    Y := AddColor(Left, Y, Wide, 'paper', '기본 색') + 12;
    Group('격자');
    Grid := FView.Session.Grid;
    for I := 0 to 2 do
      Add(upOutline, Left + I * (Wide + 6) / 3, (Wide - 12) / 3, GridNames[I], PageClick, 'grid',
        I).Checked := Grid = GridIds[I];
    Y := Y + 40;
    Group('쪽 크기');
    Format := TextIn(FView.Session.Page, 'format');
    for I := 0 to 3 do
    begin
      Add(upOutline, Left + (I mod 2) * (Wide + 6) / 2, (Wide - 6) / 2, FormatNames[I], PageClick,
        'format', I).Checked := Format = FormatIds[I];
      if Odd(I) then
        Y := Y + 34;
    end;
    Y := AddWrapped(Left + 2, Y + 8, Wide - 4, '개체를 고르면 서식을 바꿀 수 있습니다.', 13,
      UiSecondary);
  end;

  procedure ForTable;
  const
    Names: array[0..3] of string = ('+ 행', '- 행', '+ 열', '- 열');
  var
    I: Integer;
    Props: TJson;
  begin
    if FView.Session.Selected = nil then Exit;
    Props := FView.Session.Selected.Find('props');
    Group('행과 열');
    for I := 0 to 3 do
      Add(upOutline, Left + I * (Wide + 6) / 4, (Wide - 18) / 4, Names[I], TableClick, 'table',
        I).Enabled := (I = 0) or (I = 2) or (I = 1) and (Props.Find('rowIds').Count > 1) or
        (I = 3) and (Props.Find('colIds').Count > 1);
    Y := Y + 40;
    Add(upSwitch, Left + 2, Wide, '머리글', TableClick, 'table', 4).Checked :=
      FlagIn(Props, 'headerRow');
    Y := Y + 40;
    Letters(False);
  end;

var
  Part: TUiPart;
  Which: string;
begin
  Y := Top;
  if FView = nil then Exit(Y);
  if FView.Session.Selection.Count = 0 then
  begin
    case FView.Tool of
      btSticky: ForSticky;
      btConnector:
        begin
          Group('선 색');
          Swatches(InkColors, 'tool.connector', FView.ConnectorColor);
          Lists('선 모양', ['tool.routing'], [NameIn(RouteList, FView.Routing)]);
        end;
      btPen:
        begin
          Group('펜 색');
          Swatches(InkColors, 'tool.pen', FView.PenColor);
          Group('굵기');
          Widths(PenWidths, 'tool.pen', NumberToText(FView.PenWidth));
        end;
      btHighlighter:
        begin
          Group('형광펜 색');
          Swatches(MarkerColors, 'tool.marker', FView.MarkerColor);
          Group('굵기');
          Widths(MarkerWidths, 'tool.marker', NumberToText(FView.MarkerWidth));
        end;
    else
      ForPage;
    end;
    Exit(Y);
  end;
  Which := Kind;
  if (FView.Session.Selected <> nil) and IsLocked(FView.Session.Selected) then
  begin
    Y := AddWrapped(Left + 2, Y, Wide - 4, '잠긴 개체입니다. 고치려면 잠금을 푸세요.', 13,
      UiSecondary) + 8;
    Part := Add(upOutline, Left, Wide, '잠금 해제', ToolClick, 'unlock');
    Part.Icon := 'Lock';
    Exit(Y + 40);
  end;
  if Which = 'sticky' then
  begin
    ForSticky;
    Y := AddColor(Left, Y, Wide, 'sticky', '기본 색') + 12;
    Letters(True);
  end
  else if Which = 'text' then
  begin
    Group('글자 색');
    Swatches(InkColors, 'color', FView.StyleOf('color'));
    Y := AddColor(Left, Y, Wide, 'color', '기본 색') + 12;
    Group('글상자 배경');
    Pairs('text');
    Letters(True);
  end
  else if Which = 'shape' then
  begin
    Group('채우기와 선');
    Pairs('shape');
    Group('채우기 색');
    Y := AddColor(Left, Y, Wide, 'fill', '채우지 않음') + 12;
    Group('선 색');
    Y := AddColor(Left, Y, Wide, 'stroke', '선 없음') + 12;
    Lists('도형과 선 종류', ['shape', 'lineStyle'], [ShapeName(StyleOf('shape')),
      NameIn(DashList, IfThen((StyleOf('lineStyle') = '') and not IsMixed('lineStyle'), 'solid',
      StyleOf('lineStyle')))]);
    Letters(True);
  end
  else if Which = 'connector' then
  begin
    Group('선 색');
    Swatches(InkColors, 'color', FView.StyleOf('color'));
    Y := AddColor(Left, Y, Wide, 'color', '기본 색') + 12;
    Group('굵기');
    Widths(LineWidths, 'strokeWidth', StyleOf('strokeWidth'));
    Lists('선 모양과 종류', ['routing', 'lineStyle'], [NameIn(RouteList, StyleOf('routing')),
      NameIn(DashList, StyleOf('lineStyle'))]);
    Lists('시작과 끝 모양', ['startHead', 'endHead'], [NameIn(HeadList, StyleOf('startHead')),
      NameIn(HeadList, StyleOf('endHead'))]);
  end
  else if Which = 'stroke' then
  begin
    Group('선 색');
    if FView.StyleOf('tool') = 'highlighter' then
    begin
      Swatches(MarkerColors, 'color', FView.StyleOf('color'));
      Group('굵기');
      Widths(MarkerWidths, 'width', StyleOf('width'));
    end
    else
    begin
      Swatches(InkColors, 'color', FView.StyleOf('color'));
      Group('굵기');
      Widths(PenWidths, 'width', StyleOf('width'));
    end;
  end
  else if Which = 'table' then
    ForTable
  else
    Y := AddWrapped(Left + 2, Y, Wide - 4, Format('%d개 선택됨', [
      FView.Session.Selection.Count]), 13, UiSecondary);
  Result := Y;
end;

procedure TBoardPanel.DrawSwatch(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Color: TColor;
begin
  Color := MapColor(Part.Caption);
  if Part.IsChecked then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 13.5, clNone, UiAccent, 2)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 13.5, UiHover);
  DrawBox(ACanvas, Part.X + 4, Part.Y + 4, 19, 19, 9.5, Color,
    Office.Ui.MixColor(Color, UiText, 0.22));
end;

procedure TBoardPanel.DrawPair(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Fill, Line: TColor;
  FillText, LineText: string;
begin
  if Part.Data = 'text' then
  begin
    FillText := TextPairs[Part.Tag, 0];
    LineText := TextPairs[Part.Tag, 1];
  end
  else
  begin
    FillText := ShapePairs[Part.Tag, 0];
    LineText := ShapePairs[Part.Tag, 1];
  end;
  Fill := clNone;
  if FillText <> 'transparent' then
    Fill := MapColor(FillText);
  if LineText <> '' then
    Line := MapColor(LineText)
  else if Fill = clNone then
    Line := UiTertiary
  else
    Line := Office.Ui.MixColor(Fill, UiText, 0.22);
  if Part.IsChecked then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 7, clNone, UiAccent, 2)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 7, UiHover);
  DrawBox(ACanvas, Part.X + 4, Part.Y + 4, 19, 19, 5, Fill, Line, 1.5);
  if FillText = 'transparent' then
    DrawLines(ACanvas, Format('M%d %dL%d %d', [Round(Part.X) + 8, Round(Part.Y) + 19,
      Round(Part.X) + 19, Round(Part.Y) + 8]), Line, 1.2);
end;

procedure TBoardPanel.SwatchClick(Sender: TObject);
var
  Part: TUiPart;
begin
  Part := TUiPart(Sender);
  if Part.Data = 'tool.sticky' then
    FView.StickyColor := Part.Caption
  else if Part.Data = 'tool.connector' then
    FView.ConnectorColor := Part.Caption
  else if Part.Data = 'tool.pen' then
    FView.PenColor := Part.Caption
  else if Part.Data = 'tool.marker' then
    FView.MarkerColor := Part.Caption
  else
  begin
    { The next note has the same color. }
    if Kind = 'sticky' then
      FView.StickyColor := Part.Caption;
    FView.SetStyle(Part.Data, Part.Caption);
  end;
  Renew;
end;

procedure TBoardPanel.PairClick(Sender: TObject);
var
  Part: TUiPart;
  Props: TJson;
begin
  Part := TUiPart(Sender);
  Props := TJson.CreateObject;
  if Part.Data = 'text' then
  begin
    Props.Put('background', TextPairs[Part.Tag, 0]);
    Props.Put('borderColor', TextPairs[Part.Tag, 1]);
  end
  else
  begin
    Props.Put('fill', ShapePairs[Part.Tag, 0]);
    Props.Put('stroke', ShapePairs[Part.Tag, 1]);
  end;
  FView.SetStyles(Props);
  Renew;
end;

procedure TBoardPanel.WidthClick(Sender: TObject);
var
  Name, Value: string;
begin
  Name := TUiPart(Sender).Data;
  Value := Copy(Name, Pos('=', Name) + 1, MaxInt);
  Name := Copy(Name, 1, Pos('=', Name) - 1);
  if Name = 'tool.pen' then
    FView.PenWidth := StrToIntDef(Value, 4)
  else if Name = 'tool.marker' then
    FView.MarkerWidth := StrToIntDef(Value, 22)
  else
    FView.SetStyle(Name, Value);
  Renew;
end;

procedure TBoardPanel.SizeClick(Sender: TObject);
var
  Size, Next: Double;
  Code, I, Step: Integer;
  Part: TUiPart;
  Patch: TJson;
begin
  Part := FindPart('size');
  Val(Part.Caption, Size, Code);
  if Code <> 0 then
    Size := TextFontSize;
  Step := TUiPart(Sender).Tag;
  { To the next of the usual sizes, and beyond them in fours }
  Next := Size + Step * 4;
  if Step > 0 then
  begin
    for I := High(FontSizes) downto 0 do
      if FontSizes[I] > Size then
        Next := FontSizes[I];
  end
  else
    for I := 0 to High(FontSizes) do
      if FontSizes[I] < Size then
        Next := FontSizes[I];
  if Kind = 'table' then
  begin
    Patch := TJson.CreateObject;
    Patch.Put('fontSize', EnsureRange(Next, 10, 96));
    FView.Session.ChangeTable(FView.Session.Selection[0], Patch);
  end
  else
    FView.SetStyle('fontSize', NumberToText(EnsureRange(Next, 10, 96)));
  Renew;
end;

procedure TBoardPanel.MarkClick(Sender: TObject);
begin
  FView.ToggleMark(TUiPart(Sender).Data);
  Renew;
end;

procedure TBoardPanel.AlignClick(Sender: TObject);
begin
  FView.SetStyle('align', TUiPart(Sender).Data);
  Renew;
end;

procedure TBoardPanel.PageClick(Sender: TObject);
var
  Part: TUiPart;
begin
  Part := TUiPart(Sender);
  if Part.Data = 'grid' then
    FView.Session.SetGrid(GridIds[Part.Tag])
  else
  begin
    FView.Session.SetPageFormat(FormatIds[Part.Tag]);
    FView.ZoomToFit;
  end;
  Renew;
end;

procedure TBoardPanel.TableClick(Sender: TObject);
var
  Props, Patch: TJson;
begin
  FView.EndEdit;
  Props := FView.Session.Selected.Find('props');
  Patch := TJson.CreateObject;
  case TUiPart(Sender).Tag of
    0: Patch.Put('rows', Props.Find('rowIds').Count + 1);
    1: Patch.Put('rows', Props.Find('rowIds').Count - 1);
    2: Patch.Put('cols', Props.Find('colIds').Count + 1);
    3: Patch.Put('cols', Props.Find('colIds').Count - 1);
  else
    Patch.Put('headerRow', not FlagIn(Props, 'headerRow'));
  end;
  FView.Session.ChangeTable(FView.Session.Selection[0], Patch);
  Renew;
end;

procedure TBoardPanel.ToolClick(Sender: TObject);
begin
  FView.Session.ToggleLock;
  Renew;
end;

procedure TBoardPanel.ListClick(Sender: TObject);
var
  Part: TUiPart;
  I: Integer;

  procedure Entry(const Name, Value: string);
  var
    Item: TMenuItem;
  begin
    Item := NewItem(Name, scNone, ListPick, FPopup);
    Item.Hint := Part.Data + '=' + Value;
    Item.RadioItem := True;
    Item.Checked := Name = Part.Caption;
    FPopup.Items.Add(Item);
  end;

  procedure Fill(const List: array of TNamedValue);
  var
    J: Integer;
  begin
    for J := 0 to High(List) do
      Entry(List[J].Name, List[J].Value);
  end;

begin
  Part := TUiPart(Sender);
  FPopup.Items.Clear;
  if Part.Data = 'shape' then
    for I := 0 to High(BoardShapes) do
      Entry(ShapeNames[I], BoardShapes[I])
  else if Part.Data = 'lineStyle' then
    Fill(DashList)
  else if (Part.Data = 'routing') or (Part.Data = 'tool.routing') then
    Fill(RouteList)
  else
    Fill(HeadList);
  FPopup.PopupAt(Self, Round(Part.X), Round(Part.Y - Scroll + Part.Height + 2));
end;

procedure TBoardPanel.ListPick(Sender: TObject);
var
  Name, Value: string;
begin
  Name := TMenuItem(Sender).Hint;
  Value := Copy(Name, Pos('=', Name) + 1, MaxInt);
  Name := Copy(Name, 1, Pos('=', Name) - 1);
  if Name = 'tool.routing' then
    FView.Routing := Value
  else
  begin
    if Name = 'routing' then
      FView.Routing := Value;
    FView.SetStyle(Name, Value);
  end;
  Renew;
end;

{ TBoardFindBar }

constructor TBoardFindBar.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  OnlyFinds := True;
end;

function TBoardFindBar.SelectedText: string;
begin
  Result := '';
end;

function TBoardFindBar.Search(const Text: string; Backward: Boolean): Boolean;
var
  Board: TBoardView;
  Hits: TBoardHits;
  I: Integer;
begin
  Board := TBoardView(View);
  Hits := Board.Session.Search(Text);
  Result := Hits <> nil;
  if not Result then Exit;
  { The page in front comes first in the list, so the place is looked for by the object. }
  FAt := -1;
  if (FSought = Text) and (Board.Session.Selection.Count = 1) then
    for I := 0 to High(Hits) do
      if Hits[I].ObjectId = Board.Session.Selection[0] then
        FAt := I;
  FSought := Text;
  if FAt < 0 then
    FAt := IfThen(Backward, High(Hits), 0)
  else if Backward then
    FAt := (FAt + High(Hits)) mod Length(Hits)
  else
    FAt := (FAt + 1) mod Length(Hits);
  Board.Session.PageId := Hits[FAt].PageId;
  Board.Session.Select([Hits[FAt].ObjectId]);
  Board.MakeVisible(Hits[FAt].ObjectId);
end;

function TBoardFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := 0;
end;

procedure TBoardFindBar.ReplaceFound(const Text, Replacement: string);
begin
end;

{ TBoardPage }

procedure TBoardPage.MakeView;
begin
  FView := TBoardView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OutsideColor := UiCanvas;
  FView.OnChange := StateChanged;
  FView.OnSelect := StateChanged;
  FView.OnTool := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := BoardLink;
  FView.NewBoard;
end;

procedure TBoardPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnSelect := nil;
  FView.OnTool := nil;
  FView.OnZoom := nil;
end;

function TBoardPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TBoardPage.GetModified: Boolean;
begin
  Result := FView.Session.IsModified or FView.Editing and FView.Memo.Modified;
end;

procedure TBoardPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TBoardPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TBoardPage.Kind: string;
begin
  Result := 'board';
end;

class function TBoardPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.whiteboard') or IsExcalidrawName(AFileName);
end;

class function TBoardPage.ProblemOf(E: Exception): string;
begin
  Result := '';
  if E is EBoardError then
    Result := '파일이 손상되었거나 화이트보드 파일이 아닙니다.';
end;

procedure TBoardPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '화이트보드|*.whiteboard';
  Dialog.DefaultExt := 'whiteboard';
end;

procedure TBoardPage.EndEdit;
begin
  FView.EndEdit;
end;

function TBoardPage.IsTyping: Boolean;
begin
  Result := FView.Editing;
end;

procedure TBoardPage.FocusEditor;
begin
  if FView.CanFocus and not FView.Editing then
    FView.SetFocus;
end;

function TBoardPage.CanUndo: Boolean;
begin
  Result := FView.Session.CanUndo;
end;

function TBoardPage.CanRedo: Boolean;
begin
  Result := FView.Session.CanRedo;
end;

procedure TBoardPage.Undo;
begin
  FView.Undo;
end;

procedure TBoardPage.Redo;
begin
  FView.Redo;
end;

function TBoardPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TBoardPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

function TBoardPage.CanFit: Boolean;
begin
  Result := True;
end;

procedure TBoardPage.ZoomToFit;
begin
  FView.ZoomToFit;
end;

procedure TBoardPage.BoardLink(Sender: TObject);
begin
  if FView.Session.Selected <> nil then
    ViewLink(Sender, FView.StyleOf('url'));
end;

{ A drawing of another program stays as it is. What was taken out of it is a new board. }
procedure TBoardPage.Load(const AFileName, Password: string);
begin
  inherited Load(AFileName, Password);
  if IsExcalidrawName(AFileName) then
    ForgetFile(Copy(Title, 1, Pos('.excalidraw', LowerCase(Title)) - 1));
end;

{ TBoardCommands }

constructor TBoardCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu, AEditor.ZoomInItem,
    AEditor.ZoomOutItem, AEditor.ZoomFitItem);
  OnShow := AEditor.PartChanged;
  FShelf.Parent := AEditor.Stage;
  FPanel.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  Host := AEditor;
end;

class function TBoardCommands.PageClass: TDocumentPageClass;
begin
  Result := TBoardPage;
end;

class function TBoardCommands.NewName: string;
begin
  Result := '화이트보드';
end;

class function TBoardCommands.NewCaption: string;
begin
  Result := '새 화이트보드';
end;

class function TBoardCommands.Masks: string;
begin
  Result := '*.whiteboard;*.excalidraw;*.excalidraw.png;*.excalidraw.svg';
end;

class function TBoardCommands.MakesSvg: Boolean;
begin
  Result := True;
end;

class function TBoardCommands.MakesPng: Boolean;
begin
  Result := True;
end;

class function TBoardCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure TBoardCommands.ShowBar(Bar: TSheetBar);
var
  Names: TStringList;
  I: Integer;
begin
  Names := TStringList.Create;
  try
    for I := 0 to View.Session.PageCount - 1 do
      Names.Add(View.Session.PageTitle(I));
    Bar.SetSheets(Names, View.Session.PageIndex, '쪽');
  finally
    Names.Free;
  end;
end;

procedure TBoardCommands.SelectSheet(Index: Integer);
begin
  View.EndEdit;
  View.Session.PageId := TextIn(BoardPages(View.Session.Doc)[Index], 'id');
end;

function TBoardCommands.ToSvg: string;
begin
  Result := View.ToSvg;
end;

function TBoardCommands.ToPng: TBytes;
begin
  Result := View.ToPng(View.Session.PageIndex);
end;

constructor TBoardCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
  Colors: TColorDialog);
var
  I: Integer;
  Tool: TBoardTool;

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

  procedure Repeated(const Name, First: string);
  begin
    Add(FPopup.Items, Name, Items[First].Caption, Items[First].OnClick, Items[First].Tag);
  end;

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FDrawMenu := NewMenu('그리기');
  FArrangeMenu := NewMenu('배치');
  FPageMenu := NewMenu('쪽');

  for Tool := Low(TBoardTool) to High(TBoardTool) do
    Add(FDrawMenu, ToolKeys[Tool], ToolNames[Tool], ToolClick, Ord(Tool)).RadioItem := True;
  Line(FDrawMenu);
  Add(FDrawMenu, 'Picture', '그림...', InsertClick, 0);
  Add(FDrawMenu, 'Table', '표', InsertClick, 1);
  Add(FDrawMenu, 'Link', '링크 카드...', InsertClick, 2, scCtrl + Ord('K'));
  Line(FDrawMenu);
  Add(FDrawMenu, 'Bold', '굵게', MarkClick, 0, scCtrl + Ord('B'));
  Add(FDrawMenu, 'Italic', '기울임꼴', MarkClick, 1, scCtrl + Ord('I'));
  Add(FDrawMenu, 'Underline', '밑줄', MarkClick, 2, scCtrl + Ord('U'));
  Add(FDrawMenu, 'Strike', '취소선', MarkClick, 3, scCtrl + scShift + Ord('X'));

  Add(FArrangeMenu, 'Duplicate', '복제', EditClick, 0, scCtrl + Ord('D'));
  Add(FArrangeMenu, 'Delete', '삭제', EditClick, 1);
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Front', '맨 앞으로', EditClick, 2, scCtrl + scShift + Ord('F'));
  Add(FArrangeMenu, 'Forward', '앞으로 가져오기', EditClick, 3);
  Add(FArrangeMenu, 'Backward', '뒤로 보내기', EditClick, 4);
  Add(FArrangeMenu, 'Back', '맨 뒤로', EditClick, 5, scCtrl + scShift + Ord('B'));
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Group', '그룹화', EditClick, 6, scCtrl + Ord('G'));
  Add(FArrangeMenu, 'Ungroup', '그룹 해제', EditClick, 7, scCtrl + scShift + Ord('G'));
  Add(FArrangeMenu, 'Lock', '잠금', EditClick, 8, scCtrl + scShift + Ord('L'));
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Left', '왼쪽 정렬', AlignClick, Ord(bsLeft));
  Add(FArrangeMenu, 'Center', '가로 가운데 정렬', AlignClick, Ord(bsCenter));
  Add(FArrangeMenu, 'Right', '오른쪽 정렬', AlignClick, Ord(bsRight));
  Add(FArrangeMenu, 'Top', '위쪽 정렬', AlignClick, Ord(bsTop));
  Add(FArrangeMenu, 'Middle', '세로 가운데 정렬', AlignClick, Ord(bsMiddle));
  Add(FArrangeMenu, 'Bottom', '아래쪽 정렬', AlignClick, Ord(bsBottom));
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'SpaceX', '가로 균등 분배', AlignClick, 10);
  Add(FArrangeMenu, 'SpaceY', '세로 균등 분배', AlignClick, 11);

  Add(FPageMenu, 'AddPage', '쪽 추가', PageClick, 0);
  Add(FPageMenu, 'CopyPage', '쪽 복제', PageClick, 1);
  Add(FPageMenu, 'RenamePage', '이름 바꾸기...', PageClick, 2);
  Add(FPageMenu, 'DeletePage', '쪽 삭제', PageClick, 3);
  Add(FPageMenu, 'PageUp', '앞으로 옮기기', PageClick, 4);
  Add(FPageMenu, 'PageDown', '뒤로 옮기기', PageClick, 5);
  Line(FPageMenu);
  FFormatMenu := Add(FPageMenu, 'Format', '쪽 크기', nil);
  for I := 0 to High(FormatNames) do
    Add(FFormatMenu, 'Format' + IntToStr(I), FormatNames[I], FormatClick, I).RadioItem := True;
  FGridMenu := Add(FPageMenu, 'Grid', '격자', nil);
  for I := 0 to High(GridNames) do
    Add(FGridMenu, 'Grid' + IntToStr(I), GridNames[I], GridClick, I).RadioItem := True;
  Line(FPageMenu);
  Add(FPageMenu, 'Pdf', 'PDF 쪽 불러오기...', PageClick, 6);

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'CopyPicture', '그림으로 복사', EditClick, 24);
  Line(FPopup.Items);
  Add(FPopup.Items, 'Copy', '복사', EditClick, 20);
  Add(FPopup.Items, 'Cut', '잘라내기', EditClick, 21);
  Add(FPopup.Items, 'Paste', '붙여넣기', EditClick, 22);
  Repeated('PopupDuplicate', 'Duplicate');
  Add(FPopup.Items, 'All', '전체 선택', EditClick, 23);
  Line(FPopup.Items);
  Repeated('PopupGroup', 'Group');
  Repeated('PopupUngroup', 'Ungroup');
  Repeated('PopupLock', 'Lock');
  Line(FPopup.Items);
  Repeated('PopupFront', 'Front');
  Repeated('PopupForward', 'Forward');
  Repeated('PopupBackward', 'Backward');
  Repeated('PopupBack', 'Back');
  Line(FPopup.Items);
  Repeated('PopupDelete', 'Delete');

  FShowsShelf := True;
  FShowsPanel := True;
  FShelf := TBoardShelf.Create(Self);
  FShelf.Visible := False;
  FShelf.Align := alLeft;
  FShelf.OnTemplate := TemplatePick;
  FPanel := TBoardPanel.Create(Self);
  FPanel.Visible := False;
  FPanel.Align := alRight;
  FPanel.ColorDialog := Colors;
  FPanel.OnClose := PanelClose;
  FFindBar := TBoardFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
end;

destructor TBoardCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TBoardCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Wb' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TBoardCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TBoardCommands.GetView: TBoardView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TBoardPage(FPage).View;
end;

procedure TBoardCommands.FocusView;
begin
  if (View <> nil) and not View.Editing and View.CanFocus then
    View.SetFocus;
end;

procedure TBoardCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
  ZoomFit: TMenuItem);
begin
  Add(EditMenu, 'Find', '찾기...', FindClick, 0, scCtrl + Ord('F'));
  Add(ViewMenu, 'Shelf', '도형과 템플릿', ViewClick, 0);
  Add(ViewMenu, 'Panel', '서식 패널', ViewClick, 1);
  Add(ViewMenu, 'Map', '미니맵', ViewClick, 2);
  Add(ViewMenu, 'Show', '발표', ShowClick, 0, vkF5);
  Ribbon.BeginTools('board');
  Ribbon.AddTool('Shapes', Items['Shelf']);
  Ribbon.AddGap;
  Ribbon.AddTool('Cursor', Items['Select']);
  Ribbon.AddTool('Hand', Items['Hand']);
  Ribbon.AddTool('Sticky', Items['Sticky']);
  Ribbon.AddTool('TextBox', Items['Text']);
  Ribbon.AddTool('Connector', Items['Connector']);
  Ribbon.AddTool('Pen', Items['Pen']);
  Ribbon.AddTool('Highlight', Items['Marker']);
  Ribbon.AddTool('Eraser', Items['Eraser']);
  Ribbon.AddGap;
  Ribbon.AddTool('Picture', Items['Picture']);
  Ribbon.AddTool('Table', Items['Table']);
  Ribbon.AddTool('Link', Items['Link']);
  Ribbon.AddTool('PdfPage', Items['Pdf']);
  Ribbon.AddGap;
  Ribbon.AddTool('TextFormat', Items['Panel']);
  Ribbon.AddTool('Copy', Items['Duplicate']);
  Ribbon.AddTool('Trash', Items['Delete']);
  Ribbon.AddTool('Front', Items['Front']);
  Ribbon.AddTool('Back', Items['Back']);
  Ribbon.AddTool('Group', Items['Group']);
  Ribbon.AddTool('Ungroup', Items['Ungroup']);
  Ribbon.AddTool('Lock', Items['Lock']);
  Ribbon.AddGap;
  Ribbon.AddTool('PlayStart', Items['Show']);
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.AddTool('Minimap', Items['Map']);
  Ribbon.AddTool('ZoomOut', ZoomOut);
  Ribbon.AddTool('ZoomIn', ZoomIn);
  Ribbon.AddTool('Fit', ZoomFit);
end;

procedure TBoardCommands.ShowPage(APage: TDocumentPage);
var
  I, Count, Free: Integer;
  Item: TMenuItem;
  Code: Pointer;
  Session: TBoardSession;
  HasGroup, AllLocked: Boolean;
  Tool: TBoardTool;
  Name, Which: string;
  Each: TJson;
begin
  if (APage <> nil) and not (APage is TBoardPage) then
    APage := nil;
  FPage := APage;
  FDrawMenu.Visible := APage <> nil;
  FArrangeMenu.Visible := APage <> nil;
  FPageMenu.Visible := APage <> nil;
  for Name in TStringArray.Create('Find', 'Shelf', 'Panel', 'Map', 'Show') do
    Items[Name].Visible := APage <> nil;
  FShelf.View := View;
  FShelf.Visible := FShowsShelf and (View <> nil);
  if FShelf.Visible then
    FShelf.Renew;
  FPanel.Visible := FShowsPanel and (View <> nil);
  FPanel.ShowView(View);
  if (View = nil) or (FFindBar.View <> View) then
    FFindBar.Close;
  Count := 0;
  Free := 0;
  HasGroup := False;
  if View <> nil then
  begin
    Session := View.Session;
    Count := Session.Selection.Count;
    for I := 0 to Count - 1 do
    begin
      Each := Session.Find(Session.Selection[I]);
      if not IsLocked(Each) then
        Inc(Free);
      HasGroup := HasGroup or (TextIn(Each, 'groupId') <> '');
    end;
  end;
  AllLocked := (Count > 0) and (Free = 0);
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    { Most are for what is selected. }
    Code := TMethod(Item.OnClick).Code;
    if (Code = @TBoardCommands.EditClick) and (Item.Tag < 20) or
      (Code = @TBoardCommands.AlignClick) or (Code = @TBoardCommands.MarkClick) then
      Item.Enabled := Free > 0
    else
      Item.Enabled := APage <> nil;
  end;
  if View = nil then Exit;
  View.PopupMenu := FPopup;
  Session := View.Session;
  Items['Copy'].Enabled := Count > 0;
  Items['Cut'].Enabled := Free > 0;
  Items['Paste'].Enabled := View.CanPaste;
  Items['Lock'].Enabled := Count > 0;
  Items['PopupLock'].Enabled := Count > 0;
  if AllLocked then
    Items['Lock'].Caption := '잠금 해제'
  else
    Items['Lock'].Caption := '잠금';
  Items['PopupLock'].Caption := Items['Lock'].Caption;
  Items['Lock'].Checked := AllLocked;
  Items['Group'].Enabled := Free > 1;
  Items['PopupGroup'].Enabled := Free > 1;
  Items['Ungroup'].Enabled := HasGroup and (Free > 0);
  Items['PopupUngroup'].Enabled := HasGroup and (Free > 0);
  for I := Ord(bsLeft) to Ord(bsBottom) do
    FArrangeMenu[FArrangeMenu.IndexOf(Items['Left']) + I].Enabled := Free > 1;
  Items['SpaceX'].Enabled := Free > 2;
  Items['SpaceY'].Enabled := Free > 2;
  Items['Bold'].Checked := View.HasMark('bold');
  Items['Italic'].Checked := View.HasMark('italic');
  Items['Underline'].Checked := View.HasMark('underline');
  Items['Strike'].Checked := View.HasMark('strike');
  Items['DeletePage'].Enabled := Session.PageCount > 1;
  Items['PageUp'].Enabled := Session.PageIndex > 0;
  Items['PageDown'].Enabled := Session.PageIndex < Session.PageCount - 1;
  Which := TextIn(Session.Page, 'format');
  for I := 0 to High(FormatIds) do
    FFormatMenu[I].Checked := FormatIds[I] = Which;
  Which := Session.Grid;
  for I := 0 to High(GridIds) do
    FGridMenu[I].Checked := GridIds[I] = Which;
  for Tool := Low(TBoardTool) to High(TBoardTool) do
    Items[ToolKeys[Tool]].Checked := View.Tool = Tool;
  Items['Shelf'].Checked := FShowsShelf;
  Items['Panel'].Checked := FShowsPanel;
  Items['Map'].Checked := View.ShowsMap;
end;

procedure TBoardCommands.ToolClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Tool := TBoardTool(TMenuItem(Sender).Tag);
  FocusView;
end;

procedure TBoardCommands.InsertClick(Sender: TObject);
const
  Kinds = '그림|*.png;*.jpg;*.jpeg;*.gif;*.webp;*.bmp';
var
  Dialog: TOpenDialog;
  Values: TStringArray;
  Stream: TFileStream;
  Data: TBytes;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0:
      begin
        Dialog := TOpenDialog.Create(nil);
        try
          Dialog.Filter := Kinds;
          if not Dialog.Execute then Exit;
          Stream := TFileStream.Create(Dialog.FileName, fmOpenRead or fmShareDenyWrite);
          try
            SetLength(Data, Stream.Size);
            if Data <> nil then
              Stream.ReadBuffer(Data[0], Length(Data));
          finally
            Stream.Free;
          end;
          try
            View.AddPicture(Data, ExtractFileName(Dialog.FileName));
          except
            on E: EBoardError do
              MessageDlg('이 그림은 넣을 수 없습니다. PNG, JPEG, GIF, WebP 그림을 넣을 수 있습니다.',
                mtError, [mbOK], 0);
          end;
        finally
          Dialog.Free;
        end;
      end;
    1: View.AddTable;
    2:
      begin
        Values := TStringArray.Create('', '');
        if not AskValues('링크 카드 추가', '', ['text:주소 (http, https, mailto)',
          'text:제목 (선택)'], Values) then Exit;
        Values[0] := Trim(Values[0]);
        if not IsWebLink(Values[0]) then
          MessageDlg('올바른 http, https 또는 mailto 주소를 입력하세요.', mtInformation, [mbOK], 0)
        else
          View.AddLink(Values[0], Trim(Values[1]));
      end;
  end;
  FocusView;
end;

procedure TBoardCommands.EditClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.EndEdit;
  case TMenuItem(Sender).Tag of
    0: View.Session.Duplicate;
    1: View.Session.DeleteSelected;
    2: View.Session.Order(blFront);
    3: View.Session.Order(blForward);
    4: View.Session.Order(blBackward);
    5: View.Session.Order(blBack);
    6: View.Session.Group;
    7: View.Session.Ungroup;
    8: View.Session.ToggleLock;
    20: View.CopyToClipboard;
    21: View.CutToClipboard;
    22: View.PasteFromClipboard;
    23: View.Session.SelectAll;
    24: Clipboard.SetPicture(View.SelectionToPng);
  end;
  FocusView;
end;

procedure TBoardCommands.MarkClick(Sender: TObject);
const
  Marks: array[0..3] of string = ('bold', 'italic', 'underline', 'strike');
begin
  if View <> nil then
    View.ToggleMark(Marks[TMenuItem(Sender).Tag]);
end;

procedure TBoardCommands.AlignClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.EndEdit;
  if TMenuItem(Sender).Tag >= 10 then
    View.Session.Distribute(TMenuItem(Sender).Tag = 11)
  else
    View.Session.Align(TBoardSide(TMenuItem(Sender).Tag));
end;

procedure TBoardCommands.FormatClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Session.SetPageFormat(FormatIds[TMenuItem(Sender).Tag]);
  View.ZoomToFit;
end;

procedure TBoardCommands.GridClick(Sender: TObject);
begin
  if View <> nil then
    View.Session.SetGrid(GridIds[TMenuItem(Sender).Tag]);
end;

procedure TBoardCommands.ViewClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: FShowsShelf := not FShowsShelf;
    1: FShowsPanel := not FShowsPanel;
    2: View.ShowsMap := not View.ShowsMap;
  end;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TBoardCommands.PanelClose(Sender: TObject);
begin
  FShowsPanel := False;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TBoardCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure TBoardCommands.ShowClick(Sender: TObject);
var
  Form: TSlideShowForm;
  Last: Integer;
begin
  if View = nil then Exit;
  View.EndEdit;
  Form := TSlideShowForm.CreateShow(nil, TBoardShow.CreateFor(View), View.Session.PageIndex);
  try
    Form.Run;
    Last := Form.Slides.Index;
  finally
    Form.Free;
  end;
  { The page that was shown last is the one to go on with. }
  View.Session.PageId := TextIn(BoardPages(View.Session.Doc)[Last], 'id');
  FocusView;
end;

procedure TBoardCommands.TemplatePick(Sender: TObject; Index: Integer);
var
  Answer: Integer;
begin
  if View = nil then Exit;
  View.EndEdit;
  Answer := 0;
  if View.Session.HasObjects then
    Answer := Backend.MessageBox(Application.Title, Format('"%s" 템플릿을 어디에 넣을까요?',
      [BoardTemplates[Index].Title]), mtConfirmation, ['새 쪽으로 추가', '취소',
      '지금 쪽에 넣기'], 0, 1);
  if Answer = 1 then Exit;
  View.Session.ApplyTemplate(BuiltinTemplate(BoardTemplates[Index].Id,
    (Answer = 0) and View.Session.HasObjects));
  View.ZoomToFit;
  FocusView;
end;

procedure TBoardCommands.PageClick(Sender: TObject);
var
  Dialog: TOpenDialog;
begin
  if View = nil then Exit;
  View.EndEdit;
  case TMenuItem(Sender).Tag of
    0: AddSheet;
    1: View.Session.DuplicatePage;
    2: RenameSheet;
    3: DeleteSheet;
    4: View.Session.MovePage(View.Session.PageIndex - 1);
    5: View.Session.MovePage(View.Session.PageIndex + 1);
    6:
      begin
        Dialog := TOpenDialog.Create(nil);
        try
          Dialog.Filter := 'PDF 문서|*.pdf';
          if Dialog.Execute then
            ImportPdf(Dialog.FileName);
        finally
          Dialog.Free;
        end;
      end;
  end;
  FocusView;
end;

procedure TBoardCommands.AddSheet;
begin
  View.EndEdit;
  View.Session.AddPage(TextIn(View.Session.Page, 'format', 'freeform'));
  View.ZoomToFit;
end;

procedure TBoardCommands.RenameSheet;
var
  Name: string;
begin
  Name := View.Session.PageTitle(View.Session.PageIndex);
  if AskText('이름 바꾸기', '', '', Name) and (Trim(Name) <> '') then
    View.Session.RenamePage(Trim(Name));
  FocusView;
end;

procedure TBoardCommands.DeleteSheet;
begin
  { It can be undone, so there is no question. }
  if View.Session.PageCount > 1 then
    View.Session.DeletePage;
end;

function OpenPdf(const FileName: string): TPdfDocument;
var
  Stream: TFileStream;
  Data: TBytes;
begin
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyWrite);
  try
    SetLength(Data, Stream.Size);
    if Data <> nil then
      Stream.ReadBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
  Result := TPdfDocument.Create(Data);
end;

procedure TBoardCommands.ImportPdf(const FileName: string);
var
  Doc: TPdfDocument;
  Count: Integer;
  Range: string;
begin
  try
    Doc := OpenPdf(FileName);
    try
      Count := Doc.PageCount;
    finally
      Doc.Free;
    end;
    Range := '';
    if Count > 1 then
    begin
      Range := Format('1-%d', [Min(Count, MostPdfPages)]);
      if not AskText('PDF 쪽 불러오기', Format('전체 쪽 수: %d. 쪽 범위 (예: 1-5, 8 · 최대 %d쪽)',
        [Count, MostPdfPages]), '', Range) then Exit;
    end;
    ImportPages(FileName, Range);
  except
    on E: Exception do
      MessageDlg('PDF를 불러오지 못했습니다: ' + PdfProblem(E), mtError, [mbOK], 0);
  end;
end;

procedure TBoardCommands.ImportPages(const FileName, Range: string);
const
  { One and a half times the size on paper }
  Dpi = 108;
var
  Doc: TPdfDocument;
  Numbers: TIntegerDynArray;
  Next: TJson;
  First, Name: string;
  Wide, Tall: Double;
  Number: Integer;
begin
  Doc := OpenPdf(FileName);
  Next := nil;
  try
    Numbers := PagesOfRange(Range, Doc.PageCount, MostPdfPages);
    if Numbers = nil then
      raise Exception.Create('고른 쪽이 없습니다.');
    Name := ChangeFileExt(ExtractFileName(FileName), '');
    First := '';
    Next := View.Session.Doc.Clone;
    for Number in Numbers do
    begin
      Doc.PageSize(Number - 1, Wide, Tall);
      View.Session.AddPictureTo(Next, Format('%s (%d)', [Name, Number]),
        PageToPicture(Doc, Number - 1, Dpi, False), Max(1, Round(Wide * Dpi / 72)),
        Max(1, Round(Tall * Dpi / 72)), First);
    end;
    View.Session.Commit(Next, First);
    Next := nil;
    View.ZoomToFit;
  finally
    Next.Free;
    Doc.Free;
  end;
end;

procedure TBoardCommands.Print;
var
  I: Integer;
  Box: TBoardRect;
begin
  if View = nil then Exit;
  View.EndEdit;
  Box := View.PageBox(0);
  Printer.Title := ChangeFileExt(FPage.Title, '');
  Printer.ShowDialog := True;
  if Box.W >= Box.H then
    Printer.Orientation := poLandscape
  else
    Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    for I := 0 to View.Session.PageCount - 1 do
    begin
      if I > 0 then
        Printer.NewPage;
      { As large as the paper allows, in its middle }
      View.DrawPageTo(Printer.Canvas, I, 0, 0, Printer.PageWidth, Printer.PageHeight);
    end;
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

{ TOfficeBoard }

constructor TOfficeBoard.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TBoardCommands(AddFormat(TBoardCommands));
end;

function TOfficeBoard.GetView: TBoardView;
begin
  Result := FTools.View;
end;

end.
