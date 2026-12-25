{ What the window has for a presentation: its menus and tools, the row for searching, the shapes to
  choose from and the slide show }
unit Office.SlideEditor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus, Vcl.VectorGraphics,
  Office.Ui, Office.Slide.Theme, Office.Slide.Reader, Office.Slide.Nodes, Office.Slide.Document,
  Office.SlideView, Office.Editor, Office.Chrome, Office.Panels, Office.TablePicker;

type
  TSlideFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  public
    constructor Create(AOwner: TComponent); override;
  end;

  TShapeEvent = procedure(Sender: TObject; const Preset: string) of object;

  { All shapes as small drawings }
  TShapePicker = class(TOfficeSurface)
  private
    FForChange: Boolean;
    FOnPick: TShapeEvent;
    procedure DrawShape(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure ShapeClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure Open(X, Y: Integer; AForChange: Boolean);
    { The shape is for what is selected, and not a new one. }
    property ForChange: Boolean read FForChange;
    property OnPick: TShapeEvent read FOnPick write FOnPick;
  end;

  { A presentation with the row of its slides }
  TSlidePage = class(TDocumentPage)
  private
    FView: TSlideView;
    FStrip: TSlideStrip;
    procedure SlidesChanged(Sender: TObject);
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
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    function CanFit: Boolean; override;
    procedure ZoomToFit; override;
    property View: TSlideView read FView;
    property Strip: TSlideStrip read FStrip;
  end;

  { The menus "서식", "삽입", "슬라이드", "정렬" and "표". They work on the document in front. }
  TSlideCommands = class(TOfficeCommands)
  private
    FAccentMenu, FAlignMenu, FArrangeMenu, FDashMenu, FFontMenu, FFormatMenu, FInsertMenu,
      FLayoutMenu, FNewMenu, FOrderMenu, FSizeMenu, FPaperMenu, FSlideMenu, FSpaceMenu,
      FStyleMenu, FTableMenu, FTurnMenu, FWeightMenu: TMenuItem;
    FColors: TColorDialog;
    FFindBar: TSlideFindBar;
    FItems: TStringList;
    FHidesStrip: Boolean;
    FPage: TDocumentPage;
    FPalette: TColorPalette;
    FPicker: TTablePicker;
    FPopup, FStripPopup: TPopupMenu;
    FRibbon: TRibbon;
    FShapes: TShapePicker;
    { The layouts of the menus, and for which look of which document they were read }
    FLayouts: TSlideLayouts;
    FLayoutsOf: TSlideDocument;
    FLayoutsText: string;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    { Below the button of this command when that can be seen }
    procedure BelowTool(Item: TMenuItem; out X, Y: Integer);
    procedure FocusView;
    function GetDocument: TSlideDocument;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TSlideView;
    { NoColor is for none. }
    procedure GiveColor(Color: TSlideColor);
    function PaletteColor(Index: Integer): LongWord;
    procedure SetFontSize(Points: Double);
    procedure ShowLayouts;
    procedure ShowLook;
    procedure ShowTable;
    procedure AlignClick(Sender: TObject);
    procedure AnchorClick(Sender: TObject);
    procedure ArrangeClick(Sender: TObject);
    procedure ClipClick(Sender: TObject);
    procedure ColorClick(Sender: TObject);
    procedure ColorMore(Sender: TObject);
    procedure ColorPick(Sender: TObject; Index: Integer);
    procedure DashClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure FlagClick(Sender: TObject);
    procedure FontClick(Sender: TObject);
    procedure FontNameClick(Sender: TObject);
    procedure FontSizeClick(Sender: TObject);
    procedure LayoutClick(Sender: TObject);
    procedure LineUpClick(Sender: TObject);
    procedure NewSlideClick(Sender: TObject);
    procedure PaperClick(Sender: TObject);
    procedure ParaClick(Sender: TObject);
    procedure PictureClick(Sender: TObject);
    procedure ShapePick(Sender: TObject; const Preset: string);
    procedure ShapesClick(Sender: TObject);
    procedure ShowClick(Sender: TObject);
    procedure SlideClick(Sender: TObject);
    procedure SpaceClick(Sender: TObject);
    procedure StripClick(Sender: TObject);
    procedure StyleClick(Sender: TObject);
    procedure TableAsk(Sender: TObject);
    procedure TableClick(Sender: TObject);
    procedure TableNewClick(Sender: TObject);
    procedure TablePick(Sender: TObject; Rows, Cols: Integer);
    procedure TextBoxClick(Sender: TObject);
    procedure TurnClick(Sender: TObject);
    procedure WeightClick(Sender: TObject);
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
      Colors: TColorDialog);
    destructor Destroy; override;
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function NewName: string; override;
    class function NewCaption: string; override;
    class function Masks: string; override;
    class function Prints: Boolean; override;
    procedure ShowBar(Bar: TSheetBar); override;
    function Space: TRect; override;
    procedure AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut, ZoomReset,
      ZoomFit: TMenuItem);
    { The document in front, or nil when it is of another kind }
    procedure ShowPage(APage: TDocumentPage); override;
    { Which slide is shown, for the bar at the bottom }
    function CountText: string;
    procedure Print; override;
    { Begins with this slide }
    procedure StartShow(First: Integer);
    property Document: TSlideDocument read GetDocument;
    property FindBar: TSlideFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Palette: TColorPalette read FPalette;
    property Picker: TTablePicker read FPicker;
    property Shapes: TShapePicker read FShapes;
    property View: TSlideView read GetView;
    { The row of slides was opened or closed }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { Presentations as a component. See TOfficeEditor. }
  TOfficeSlides = class(TOfficeEditor)
  private
    FTools: TSlideCommands;
    function GetView: TSlideView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TSlideCommands read FTools;
    { The document in front, or nil }
    property View: TSlideView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Forms, Vcl.Printers, Office.Slide.Shapes, Office.Slide.TableStyle,
  Office.Slide.Scene, Office.Slide.Canvas, Office.Slide.Gallery, Office.SlideShow,
  Office.Word.Types, Office.Prompt;

const
  FontNames: array[0..13] of string = ('맑은 고딕', 'Apple SD Gothic Neo', '나눔고딕', '바탕', '돋움', '굴림',
    'Aptos', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Times New Roman',
    'Verdana');
  FontSizes: array[0..18] of Integer = (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44,
    48, 54, 60, 96);
  LineNames: array[0..5] of string = ('1.0', '1.15', '1.5', '2.0', '2.5', '3.0');
  LinePercents: array[0..5] of Integer = (100, 115, 150, 200, 250, 300);
  { The names of the layouts that every presentation of PowerPoint has }
  LayoutNames: array[0..5] of string = ('Title Slide', 'Title and Content', 'Section Header',
    'Two Content', 'Title Only', 'Blank');
  LayoutTitles: array[0..5] of string = ('제목 슬라이드', '제목 및 내용', '구역 머리글', '콘텐츠 2개', '제목만',
    '빈 화면');
  PaperNames: array[0..3] of string = ('와이드스크린 (16:9)', '표준 (4:3)', 'A4 용지 (210 × 297mm)',
    'A3 용지 (297 × 420mm)');
  { EMU, the longer side first }
  Papers: array[0..3, 0..1] of Integer = ((12192000, 6858000), (9144000, 6858000),
    (297 * 36000, 210 * 36000), (420 * 36000, 297 * 36000));
  PaperRoom = 18000;
  EmuPerCm = 360000;
  { In quarters of a point }
  Weights: array[0..8] of Integer = (1, 2, 3, 4, 6, 9, 12, 18, 24);
  EmuPerQuarter = 3175;
  DashNames: array[0..4] of string = ('실선', '파선', '점선', '일점쇄선', '긴 파선');
  Dashes: array[0..4] of string = ('solid', 'dash', 'sysDot', 'dashDot', 'lgDash');
  StyleNames: array[0..10] of string = ('스타일 없음', '표 눈금', '밝은 스타일 1', '밝은 스타일 2',
    '밝은 스타일 3', '보통 스타일 1', '보통 스타일 2', '보통 스타일 3', '보통 스타일 4', '어두운 스타일 1', '어두운 스타일 2');
  FlagTitles: array[TTableFlag] of string = ('머리글 행', '요약 행', '첫째 열', '마지막 열', '줄무늬 행',
    '줄무늬 열');
  ThemeColors: array[0..9] of string = ('bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2',
    'accent3', 'accent4', 'accent5', 'accent6');
  { The space before or behind a paragraph, in points }
  ParaSpace = 6;
  ShapeCell = 28;
  ShapesInRow = 12;

{ TSlideFindBar }

constructor TSlideFindBar.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  HasCase := False;
end;

function TSlideFindBar.SelectedText: string;
begin
  Result := '';
  if TSlideView(View).Document.HasTextSelection then
    Result := TSlideView(View).Document.SelectedText;
end;

function TSlideFindBar.Search(const Text: string; Backward: Boolean): Boolean;
begin
  Result := TSlideView(View).Document.FindText(Text, not Backward);
end;

function TSlideFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := TSlideView(View).Document.ReplaceAll(Text, Replacement);
end;

procedure TSlideFindBar.ReplaceFound(const Text, Replacement: string);
begin
  if (SelectedText = '') or not UnicodeSameText(UTF8Decode(SelectedText), UTF8Decode(Text)) then
    Exit;
  if Replacement = '' then
    TSlideView(View).Document.Erase(True, False)
  else
    TSlideView(View).Document.TypeText(Replacement, ekOther);
end;

{ TShapePicker }

constructor TShapePicker.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Visible := False;
end;

procedure TShapePicker.Open(X, Y: Integer; AForChange: Boolean);
begin
  if Visible and (AForChange = FForChange) then
  begin
    Visible := False;
    Exit;
  end;
  FForChange := AForChange;
  Scroll := 0;
  SetBounds(EnsureRange(X, 4, Max(4, Parent.ClientWidth - 364)), Y, 36 + ShapesInRow * ShapeCell,
    Max(120, Min(440, Parent.ClientHeight - Y - 12)));
  Renew;
  Visible := True;
  BringToFront;
end;

procedure TShapePicker.Arrange;
var
  I, Column: Integer;
  Top: Double;
  Part: TUiPart;
begin
  Top := 8;
  Column := 0;
  for I := 0 to High(GalleryShapes) do
  begin
    if GalleryShapes[I].Preset = '' then
    begin
      { A line is made and not what another shape becomes. }
      if Column > 0 then
        Top := Top + ShapeCell + 4;
      Column := 0;
      AddText(12, Top, Width - 24, GalleryShapes[I].Name, 11, UiSecondary);
      Top := Top + 20;
      Continue;
    end;
    if Column = ShapesInRow then
    begin
      Top := Top + ShapeCell;
      Column := 0;
    end;
    Part := AddPart(upCustom, 12 + Column * ShapeCell, Top, ShapeCell, ShapeCell);
    Part.Tag := I;
    Part.Data := GalleryShapes[I].Preset;
    Part.Hint := GalleryShapes[I].Name;
    Part.Enabled := not FForChange or not IsConnectorPreset(Part.Data) and
      (Pos('lineArrow', Part.Data) <> 1);
    if Part.Enabled then
      Part.OnClick := ShapeClick;
    Part.OnDraw := DrawShape;
    Inc(Column);
  end;
  ContentHeight := Top + ShapeCell + 10;
end;

procedure TShapePicker.DrawBack(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, 0, 0, Width, Height, 0, UiSurface, UiBorderStrong);
end;

procedure TShapePicker.DrawShape(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Paths: TPresetPaths;
  Canvas: TPlainSlideCanvas;
  Pen: TSlidePen;
  Tall: Double;
  Ink: TColor;
begin
  if Part.IsHot then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, ShapeCell - 2, ShapeCell - 2, 4, UiHover);
  Ink := UiText;
  if not Part.Enabled then
    Ink := Office.Ui.MixColor(UiSurface, Ink, 0.35);
  if Part.Data = 'line' then
    DrawLines(ACanvas, Format('M%d %dl14 -14', [Round(Part.X) + 7, Round(Part.Y) + 21]), Ink, 1.2)
  else if Part.Data = 'lineArrow' then
    DrawLines(ACanvas, Format('M%d %dl14 -14M%d %dh6v6', [Round(Part.X) + 7, Round(Part.Y) + 21,
      Round(Part.X) + 15, Round(Part.Y) + 7]), Ink, 1.2)
  else if Part.Data = 'lineArrowDouble' then
    DrawLines(ACanvas, Format('M%d %dl14 -14M%d %dh6v6M%d %dv6h6', [Round(Part.X) + 7,
      Round(Part.Y) + 21, Round(Part.X) + 15, Round(Part.Y) + 7, Round(Part.X) + 7,
      Round(Part.Y) + 15]), Ink, 1.2)
  else if Part.Data = 'bentConnector3' then
    DrawLines(ACanvas, Format('M%d %dh7v-14h7', [Round(Part.X) + 7, Round(Part.Y) + 21]), Ink,
      1.2)
  else if Part.Data = 'curvedConnector3' then
    DrawLines(ACanvas, Format('M%d %dc8 0 6 -14 14 -14', [Round(Part.X) + 7,
      Round(Part.Y) + 21]), Ink, 1.2)
  else
  begin
    { Signs of a flow chart are flat. }
    Tall := 18;
    if (Pos('flowChart', Part.Data) = 1) or (Pos('wedge', Part.Data) = 1) then
      Tall := 13;
    Paths := OutlineOf(Part.Data, 18, Tall, nil);
    Pen := Default(TSlidePen);
    { The other way round than the colors of the VCL }
    Pen.Color := $FF000000 or LongWord(RgbToColor(LongWord(ColorToRGB(Ink))));
    Pen.Width := 1.2;
    Canvas := TPlainSlideCanvas.Create(ACanvas);
    try
      Canvas.Move(Part.X + 5, Part.Y + (ShapeCell - Tall) / 2);
      Canvas.StrokePath(Paths.Path, Pen);
      Canvas.StrokePath(Paths.StrokePath, Pen);
    finally
      Canvas.Free;
    end;
  end;
end;

procedure TShapePicker.ShapeClick(Sender: TObject);
begin
  Visible := False;
  if Assigned(FOnPick) then
    FOnPick(Self, TUiPart(Sender).Data);
end;

{ TSlidePage }

procedure TSlidePage.MakeView;
begin
  FStrip := TSlideStrip.Create(Self);
  FStrip.Parent := Self;
  FStrip.Align := alLeft;
  FView := TSlideView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FStrip.View := FView;
  FView.OnChange := SlidesChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
  FStrip.SlidesChanged;
end;

procedure TSlidePage.Silence;
begin
  FView.OnChange := nil;
  FView.OnZoom := nil;
  FStrip.View := nil;
end;

function TSlidePage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TSlidePage.GetModified: Boolean;
begin
  Result := FView.Document.Modified;
end;

procedure TSlidePage.DoLoad(const AFileName, Password: string);
begin
  FStrip.Clear;
  FView.LoadFromFile(AFileName);
end;

procedure TSlidePage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TSlidePage.Kind: string;
begin
  Result := 'slide';
end;

class function TSlidePage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.pptx') or
    SameText(ExtractFileExt(AFileName), '.pptm');
end;

class function TSlidePage.ProblemOf(E: Exception): string;
begin
  Result := '';
  { The package is read as that of a Word document is. }
  if E is EWordFile then
    if E.Message = 'encrypted' then
      Result := '암호가 걸린 파일이라 열 수 없습니다.'
    else
      Result := '파일이 손상되었거나 이 형식의 파일이 아닙니다.';
end;

procedure TSlidePage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '프레젠테이션|*.pptx';
  Dialog.DefaultExt := 'pptx';
  { A file with macros keeps its kind, as Office does not open it otherwise. }
  if SameText(ExtractFileExt(Name), '.pptm') then
  begin
    Dialog.Filter := '매크로가 있는 프레젠테이션|*.pptm';
    Dialog.DefaultExt := 'pptm';
  end;
end;

function TSlidePage.CanUndo: Boolean;
begin
  Result := FView.Document.CanUndo;
end;

function TSlidePage.CanRedo: Boolean;
begin
  Result := FView.Document.CanRedo;
end;

procedure TSlidePage.Undo;
begin
  FView.Document.Undo;
end;

procedure TSlidePage.Redo;
begin
  FView.Document.Redo;
end;

function TSlidePage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TSlidePage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Zoom(Factor);
end;

function TSlidePage.CanFit: Boolean;
begin
  Result := True;
end;

procedure TSlidePage.ZoomToFit;
begin
  FView.ZoomToFit;
end;

procedure TSlidePage.SlidesChanged(Sender: TObject);
begin
  FStrip.SlidesChanged;
  StateChanged(Sender);
end;

{ TSlideCommands }

constructor TSlideCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu, AEditor.ZoomInItem,
    AEditor.ZoomOutItem, AEditor.ZoomResetItem, AEditor.ZoomFitItem);
  OnShow := AEditor.PartChanged;
  FFindBar.Parent := AEditor.Stage;
  { These lie over the document. }
  FPalette.Parent := AEditor;
  FPicker.Parent := AEditor;
  FShapes.Parent := AEditor;
  Host := AEditor;
end;

class function TSlideCommands.PageClass: TDocumentPageClass;
begin
  Result := TSlidePage;
end;

class function TSlideCommands.NewName: string;
begin
  Result := '프레젠테이션';
end;

class function TSlideCommands.NewCaption: string;
begin
  Result := '새 프레젠테이션';
end;

class function TSlideCommands.Masks: string;
begin
  Result := '*.pptx;*.pptm';
end;

class function TSlideCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure TSlideCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(CountText);
end;

function TSlideCommands.Space: TRect;
begin
  Result := Rect(0, 0, 0, 0);
end;

constructor TSlideCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
  Colors: TColorDialog);
var
  I: Integer;
  Flag: TTableFlag;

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

  { The same command in a menu for the right button }
  procedure Repeated(Popup: TPopupMenu; const First: string);
  begin
    Add(Popup.Items, 'Popup' + First, Items[First].Caption, Items[First].OnClick,
      Items[First].Tag);
  end;

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FColors := Colors;
  FFormatMenu := NewMenu('서식');
  FInsertMenu := NewMenu('삽입');
  FSlideMenu := NewMenu('슬라이드');
  FArrangeMenu := NewMenu('도형');
  FTableMenu := NewMenu('표');

  FFontMenu := Add(FFormatMenu, 'Font', '글꼴', nil);
  for I := 0 to High(FontNames) do
    if Screen.Fonts.IndexOf(FontNames[I]) >= 0 then
      Add(FFontMenu, 'Font' + IntToStr(I), FontNames[I], FontNameClick, I).RadioItem := True;
  FSizeMenu := Add(FFormatMenu, 'Size', '글자 크기', nil);
  for I := 0 to High(FontSizes) do
    Add(FSizeMenu, 'Size' + IntToStr(I), IntToStr(FontSizes[I]), FontSizeClick,
      FontSizes[I]).RadioItem := True;
  Add(FSizeMenu, 'SizeOther', '직접 입력...', FontSizeClick, 5002);
  Add(FFormatMenu, 'Larger', '글꼴 크기 크게', FontSizeClick, 5000);
  Add(FFormatMenu, 'Smaller', '글꼴 크기 작게', FontSizeClick, 5001);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bold', '굵게', FontClick, 0, scCtrl + Ord('B'));
  Add(FFormatMenu, 'Italic', '기울임꼴', FontClick, 1, scCtrl + Ord('I'));
  Add(FFormatMenu, 'Underline', '밑줄', FontClick, 2, scCtrl + Ord('U'));
  Add(FFormatMenu, 'Strike', '취소선', FontClick, 3, scCtrl + scShift + Ord('X'));
  Add(FFormatMenu, 'Superscript', '위 첨자', FontClick, 4);
  Add(FFormatMenu, 'Subscript', '아래 첨자', FontClick, 5);
  Add(FFormatMenu, 'TextColor', '글꼴 색...', ColorClick, 0);
  Add(FFormatMenu, 'Highlight', '텍스트 강조 색...', ColorClick, 1);
  Add(FFormatMenu, 'ClearFormat', '모든 서식 지우기', FontClick, 6);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bullets', '글머리 기호', ParaClick, 0);
  Add(FFormatMenu, 'Numbers', '번호 매기기', ParaClick, 1);
  Add(FFormatMenu, 'IndentLess', '내어쓰기', ParaClick, 2);
  Add(FFormatMenu, 'IndentMore', '들여쓰기', ParaClick, 3);
  Line(FFormatMenu);
  Add(FFormatMenu, 'AlignLeft', '왼쪽 맞춤', AlignClick, 0, scCtrl + Ord('L'));
  Add(FFormatMenu, 'AlignCenter', '가운데 맞춤', AlignClick, 1, scCtrl + Ord('E'));
  Add(FFormatMenu, 'AlignRight', '오른쪽 맞춤', AlignClick, 2, scCtrl + Ord('R'));
  Add(FFormatMenu, 'AlignJustify', '양쪽 맞춤', AlignClick, 3, scCtrl + Ord('J'));
  Add(FFormatMenu, 'TextTop', '텍스트 위쪽 맞춤', AnchorClick, 0);
  Add(FFormatMenu, 'TextMiddle', '텍스트 세로 가운데', AnchorClick, 1);
  Add(FFormatMenu, 'TextBottom', '텍스트 아래쪽 맞춤', AnchorClick, 2);
  FSpaceMenu := Add(FFormatMenu, 'Spacing', '줄 간격', nil);
  for I := 0 to High(LineNames) do
    Add(FSpaceMenu, 'Space' + IntToStr(I), LineNames[I], SpaceClick, I);
  Line(FSpaceMenu);
  Add(FSpaceMenu, 'SpaceBefore', '단락 앞에 공백 추가', SpaceClick, 10);
  Add(FSpaceMenu, 'SpaceAfter', '단락 뒤에 공백 추가', SpaceClick, 11);

  Add(FInsertMenu, 'NewTable', '표 삽입...', TableNewClick);
  Add(FInsertMenu, 'Picture', '그림...', PictureClick);
  Add(FInsertMenu, 'Shapes', '도형...', ShapesClick, 0);
  Add(FInsertMenu, 'TextBox', '텍스트 상자', TextBoxClick);

  Add(FSlideMenu, 'NewSlide', '새 슬라이드', NewSlideClick, -1, scCtrl + scShift + Ord('N'));
  FNewMenu := Add(FSlideMenu, 'NewWith', '레이아웃 선택 후 새 슬라이드', nil);
  FLayoutMenu := Add(FSlideMenu, 'Layout', '레이아웃', nil);
  Add(FSlideMenu, 'Duplicate', '슬라이드 복제', SlideClick, 0);
  Add(FSlideMenu, 'Delete', '슬라이드 삭제', SlideClick, 1);
  Add(FSlideMenu, 'Hide', '슬라이드 숨기기', SlideClick, 2);
  Line(FSlideMenu);
  FPaperMenu := Add(FSlideMenu, 'Paper', '슬라이드 크기', nil);
  for I := 0 to High(PaperNames) do
    Add(FPaperMenu, 'Paper' + IntToStr(I), PaperNames[I], PaperClick, I);
  Line(FPaperMenu);
  Add(FPaperMenu, 'Landscape', '가로', PaperClick, 10);
  Add(FPaperMenu, 'Portrait', '세로', PaperClick, 11);
  Add(FPaperMenu, 'PaperOther', '사용자 지정 크기...', PaperClick, 12);
  Add(FSlideMenu, 'Back', '배경 채우기...', ColorClick, 4);
  Add(FSlideMenu, 'BackAll', '모든 슬라이드의 배경 채우기...', ColorClick, 5);
  Line(FSlideMenu);
  Add(FSlideMenu, 'ShowStart', '처음부터 슬라이드 쇼', ShowClick, 0, vkF5);
  Add(FSlideMenu, 'ShowHere', '현재 슬라이드부터 슬라이드 쇼', ShowClick, 1, scShift + vkF5);

  Add(FArrangeMenu, 'Fill', '채우기...', ColorClick, 2);
  Add(FArrangeMenu, 'LineColor', '윤곽선 색...', ColorClick, 3);
  FWeightMenu := Add(FArrangeMenu, 'Weight', '윤곽선 두께', nil);
  for I := 0 to High(Weights) do
    Add(FWeightMenu, 'Weight' + IntToStr(I), Format('%gpt', [Weights[I] / 4]), WeightClick, I);
  FDashMenu := Add(FArrangeMenu, 'Dash', '윤곽선 종류', nil);
  for I := 0 to High(DashNames) do
    Add(FDashMenu, 'Dash' + IntToStr(I), DashNames[I], DashClick, I);
  Add(FArrangeMenu, 'ChangeShape', '도형 모양 변경...', ShapesClick, 1);
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'Group', '그룹', ArrangeClick, 10, scCtrl + Ord('G'));
  Add(FArrangeMenu, 'Ungroup', '그룹 해제', ArrangeClick, 11, scCtrl + scShift + Ord('G'));
  FOrderMenu := Add(FArrangeMenu, 'Order', '순서', nil);
  Add(FOrderMenu, 'Front', '맨 앞으로 가져오기', ArrangeClick, Ord(soFront));
  Add(FOrderMenu, 'Forward', '앞으로 가져오기', ArrangeClick, Ord(soForward));
  Add(FOrderMenu, 'Backward', '뒤로 보내기', ArrangeClick, Ord(soBackward));
  Add(FOrderMenu, 'ToBack', '맨 뒤로 보내기', ArrangeClick, Ord(soBack));
  FAlignMenu := Add(FArrangeMenu, 'Align', '맞춤', nil);
  Add(FAlignMenu, 'ItemsLeft', '왼쪽 맞춤', LineUpClick, Ord(aiLeft));
  Add(FAlignMenu, 'ItemsCenter', '가운데 맞춤', LineUpClick, Ord(aiCenter));
  Add(FAlignMenu, 'ItemsRight', '오른쪽 맞춤', LineUpClick, Ord(aiRight));
  Add(FAlignMenu, 'ItemsTop', '위쪽 맞춤', LineUpClick, Ord(aiTop));
  Add(FAlignMenu, 'ItemsMiddle', '중간 맞춤', LineUpClick, Ord(aiMiddle));
  Add(FAlignMenu, 'ItemsBottom', '아래쪽 맞춤', LineUpClick, Ord(aiBottom));
  Line(FAlignMenu);
  Add(FAlignMenu, 'SpreadH', '가로 간격을 동일하게', LineUpClick, 10);
  Add(FAlignMenu, 'SpreadV', '세로 간격을 동일하게', LineUpClick, 11);
  FTurnMenu := Add(FArrangeMenu, 'Turn', '회전', nil);
  Add(FTurnMenu, 'TurnRight', '오른쪽으로 90° 회전', TurnClick, 0);
  Add(FTurnMenu, 'TurnLeft', '왼쪽으로 90° 회전', TurnClick, 1);
  Add(FTurnMenu, 'FlipH', '좌우 대칭', TurnClick, 2);
  Add(FTurnMenu, 'FlipV', '상하 대칭', TurnClick, 3);
  Line(FArrangeMenu);
  Add(FArrangeMenu, 'CopyItem', '복제', ArrangeClick, 12, scCtrl + Ord('D'));
  Add(FArrangeMenu, 'DeleteItem', '삭제', ArrangeClick, 13);

  Add(FTableMenu, 'RowAbove', '위에 행 삽입', TableClick, Ord(tcRowAbove));
  Add(FTableMenu, 'RowBelow', '아래에 행 삽입', TableClick, Ord(tcRowBelow));
  Add(FTableMenu, 'ColumnLeft', '왼쪽에 열 삽입', TableClick, Ord(tcColumnLeft));
  Add(FTableMenu, 'ColumnRight', '오른쪽에 열 삽입', TableClick, Ord(tcColumnRight));
  Line(FTableMenu);
  Add(FTableMenu, 'RowDelete', '행 삭제', TableClick, Ord(tcDeleteRow));
  Add(FTableMenu, 'ColumnDelete', '열 삭제', TableClick, Ord(tcDeleteColumn));
  Line(FTableMenu);
  Add(FTableMenu, 'MergeRight', '오른쪽과 병합', TableClick, Ord(tcMergeRight));
  Add(FTableMenu, 'MergeDown', '아래와 병합', TableClick, Ord(tcMergeDown));
  Add(FTableMenu, 'SplitCell', '셀 분할', TableClick, Ord(tcSplit));
  Add(FTableMenu, 'CellColor', '셀 음영...', ColorClick, 6);
  Line(FTableMenu);
  FStyleMenu := Add(FTableMenu, 'Style', '표 스타일', nil);
  for I := 0 to High(StyleNames) do
    Add(FStyleMenu, 'Style' + IntToStr(I), StyleNames[I], StyleClick, I).RadioItem := True;
  FAccentMenu := Add(FTableMenu, 'Accent', '표 스타일의 색', nil);
  Add(FAccentMenu, 'Accent0', '기본', StyleClick, 100).RadioItem := True;
  for I := 1 to 6 do
    Add(FAccentMenu, 'Accent' + IntToStr(I), Format('강조 %d', [I]), StyleClick,
      100 + I).RadioItem := True;
  for Flag := Low(TTableFlag) to High(TTableFlag) do
    Add(FTableMenu, 'Flag' + IntToStr(Ord(Flag)), FlagTitles[Flag], FlagClick, Ord(Flag));

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'Cut', '잘라내기', ClipClick, 0);
  Add(FPopup.Items, 'Copy', '복사', ClipClick, 1);
  Add(FPopup.Items, 'Paste', '붙여넣기', ClipClick, 2);
  Line(FPopup.Items);
  Repeated(FPopup, 'RowAbove');
  Repeated(FPopup, 'RowBelow');
  Repeated(FPopup, 'ColumnLeft');
  Repeated(FPopup, 'ColumnRight');
  Repeated(FPopup, 'RowDelete');
  Repeated(FPopup, 'ColumnDelete');
  Repeated(FPopup, 'MergeRight');
  Repeated(FPopup, 'MergeDown');
  Repeated(FPopup, 'SplitCell');
  Line(FPopup.Items);
  Repeated(FPopup, 'Front');
  Repeated(FPopup, 'Forward');
  Repeated(FPopup, 'Backward');
  Repeated(FPopup, 'ToBack');
  Repeated(FPopup, 'Group');
  Repeated(FPopup, 'Ungroup');
  Line(FPopup.Items);
  Repeated(FPopup, 'Fill');
  Repeated(FPopup, 'LineColor');
  Repeated(FPopup, 'DeleteItem');
  Repeated(FPopup, 'Back');

  FStripPopup := TPopupMenu.Create(Self);
  Repeated(FStripPopup, 'NewSlide');
  Repeated(FStripPopup, 'Duplicate');
  Repeated(FStripPopup, 'Delete');
  Line(FStripPopup.Items);
  Repeated(FStripPopup, 'Hide');
  Repeated(FStripPopup, 'ShowHere');

  FFindBar := TSlideFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FPalette := TColorPalette.Create(Self);
  FPalette.OnPick := ColorPick;
  FPalette.OnMore := ColorMore;
  FPicker := TTablePicker.Create(Self);
  FPicker.OnPick := TablePick;
  FPicker.OnMore := TableAsk;
  FShapes := TShapePicker.Create(Self);
  FShapes.OnPick := ShapePick;
end;

destructor TSlideCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TSlideCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Sl' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TSlideCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TSlideCommands.GetView: TSlideView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TSlidePage(FPage).View;
end;

function TSlideCommands.GetDocument: TSlideDocument;
begin
  Result := nil;
  if View <> nil then
    Result := View.Document;
end;

procedure TSlideCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut, ZoomReset,
  ZoomFit: TMenuItem);
begin
  FRibbon := Ribbon;
  Add(EditMenu, 'Find', '찾기와 바꾸기...', FindClick, 0, scCtrl + Ord('F'));
  Add(ViewMenu, 'Strip', '슬라이드 목록', StripClick);
  Ribbon.BeginTools('slide');
  Ribbon.BeginPage('홈');
  Ribbon.AddLarge('Paste', Items['Paste']);
  Ribbon.AddGap;
  Ribbon.AddTool('Cut', Items['Cut']);
  Ribbon.AddRow;
  Ribbon.AddTool('Copy', Items['Copy']);
  Ribbon.AddGap;
  Ribbon.AddLarge('NewSlide', Items['NewSlide']);
  Ribbon.AddLarge('SlideLayout', FLayoutMenu);
  Ribbon.AddGap;
  Ribbon.AddList('None', FFontMenu, 142);
  Ribbon.AddList('None', FSizeMenu, 58);
  Ribbon.AddTool('Larger', Items['Larger']);
  Ribbon.AddTool('Smaller', Items['Smaller']);
  Ribbon.AddTool('ClearFormat', Items['ClearFormat']);
  Ribbon.AddRow;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddTool('Underline', Items['Underline']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddTool('Superscript', Items['Superscript']);
  Ribbon.AddTool('Subscript', Items['Subscript']);
  Ribbon.AddTool('MarkColor', Items['Highlight']);
  Ribbon.AddTool('TextColor', Items['TextColor']);
  Ribbon.AddGap;
  Ribbon.AddTool('Bullets', Items['Bullets']);
  Ribbon.AddTool('Numbers', Items['Numbers']);
  Ribbon.AddTool('IndentLess', Items['IndentLess']);
  Ribbon.AddTool('IndentMore', Items['IndentMore']);
  Ribbon.AddChoice('LineSpacing', FSpaceMenu);
  Ribbon.AddRow;
  Ribbon.AddTool('AlignLeft', Items['AlignLeft']);
  Ribbon.AddTool('AlignCenter', Items['AlignCenter']);
  Ribbon.AddTool('AlignRight', Items['AlignRight']);
  Ribbon.AddTool('AlignJustify', Items['AlignJustify']);
  Ribbon.AddTool('TextTop', Items['TextTop']);
  Ribbon.AddTool('TextMiddle', Items['TextMiddle']);
  Ribbon.AddTool('TextBottom', Items['TextBottom']);
  Ribbon.AddGap;
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.BeginPage('삽입');
  Ribbon.AddLarge('NewSlide', FNewMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Table', Items['NewTable']);
  Ribbon.AddLarge('Picture', Items['Picture']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Shapes', Items['Shapes']);
  Ribbon.AddLarge('TextBox', Items['TextBox']);
  Ribbon.BeginPage('디자인');
  Ribbon.AddLarge('PageSize', FPaperMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('FillColor', Items['Back']);
  Ribbon.AddLarge('Theme', Items['BackAll']);
  Ribbon.BeginPage('도형 서식');
  Ribbon.AddLarge('Shapes', Items['ChangeShape']);
  Ribbon.AddGap;
  Ribbon.AddLarge('FillColor', Items['Fill']);
  Ribbon.AddLarge('LineColor', Items['LineColor']);
  Ribbon.AddLarge('LineWeight', FWeightMenu);
  Ribbon.AddLarge('LineDash', FDashMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Front', FOrderMenu);
  Ribbon.AddLarge('AlignItems', FAlignMenu);
  Ribbon.AddLarge('Turn', FTurnMenu);
  Ribbon.AddGap;
  Ribbon.AddTool('Group', Items['Group']);
  Ribbon.AddTool('Copy', Items['CopyItem']);
  Ribbon.AddRow;
  Ribbon.AddTool('Ungroup', Items['Ungroup']);
  Ribbon.AddTool('Trash', Items['DeleteItem']);
  Ribbon.BeginPage('표');
  Ribbon.AddLarge('Table', Items['NewTable']);
  Ribbon.AddGap;
  Ribbon.AddTool('RowAbove', Items['RowAbove']);
  Ribbon.AddTool('ColumnLeft', Items['ColumnLeft']);
  Ribbon.AddTool('RowDelete', Items['RowDelete']);
  Ribbon.AddRow;
  Ribbon.AddTool('RowBelow', Items['RowBelow']);
  Ribbon.AddTool('ColumnRight', Items['ColumnRight']);
  Ribbon.AddTool('ColumnDelete', Items['ColumnDelete']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Merge', Items['MergeRight']);
  Ribbon.AddLarge('Merge', Items['MergeDown']);
  Ribbon.AddLarge('SplitCells', Items['SplitCell']);
  Ribbon.AddLarge('Shading', Items['CellColor']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Grid', FStyleMenu);
  Ribbon.AddLarge('Theme', FAccentMenu);
  Ribbon.AddLarge('RepeatHeader', Items['Flag0']);
  Ribbon.AddLarge('Table', Items['Flag4']);
  Ribbon.BeginPage('슬라이드 쇼');
  Ribbon.AddLarge('PlayStart', Items['ShowStart']);
  Ribbon.AddLarge('PlayCurrent', Items['ShowHere']);
  Ribbon.AddGap;
  Ribbon.AddLarge('HideSlide', Items['Hide']);
  Ribbon.BeginPage('보기');
  Ribbon.AddLarge('Slides', Items['Strip']);
  Ribbon.AddGap;
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('PageWidth', ZoomReset);
  Ribbon.AddLarge('Fit', ZoomFit);
end;

procedure TSlideCommands.FocusView;
begin
  if (View <> nil) and View.CanFocus then
    View.SetFocus;
end;

procedure TSlideCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
begin
  if (APage <> nil) and not (APage is TSlidePage) then
    APage := nil;
  FPage := APage;
  FFormatMenu.Visible := APage <> nil;
  FInsertMenu.Visible := APage <> nil;
  FSlideMenu.Visible := APage <> nil;
  FArrangeMenu.Visible := APage <> nil;
  FTableMenu.Visible := APage <> nil;
  Items['Find'].Visible := APage <> nil;
  Items['Strip'].Visible := APage <> nil;
  Items['Strip'].Checked := not FHidesStrip;
  FPalette.Close;
  FPicker.Visible := False;
  FShapes.Visible := False;
  if FFindBar.Visible and (FFindBar.View <> View) then
    if View = nil then
      FFindBar.Close
    else
      FFindBar.View := View;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    Item.Enabled := APage <> nil;
  end;
  if View = nil then Exit;
  View.PopupMenu := FPopup;
  TSlidePage(FPage).Strip.PopupMenu := FStripPopup;
  TSlidePage(FPage).Strip.Visible := not FHidesStrip;
  ShowLayouts;
  ShowLook;
  ShowTable;
end;

procedure TSlideCommands.ShowLayouts;
var
  I, K: Integer;
  Text, Name, Current: string;
  Item: TMenuItem;
begin
  FLayouts := Document.Layouts;
  Text := '';
  for I := 0 to High(FLayouts) do
    Text := Text + FLayouts[I].PartName + '=' + FLayouts[I].Name + #10;
  if (Text <> FLayoutsText) or (FLayoutsOf <> Document) then
  begin
    FLayoutsText := Text;
    FLayoutsOf := Document;
    FLayoutMenu.Clear;
    FNewMenu.Clear;
    for I := 0 to High(FLayouts) do
    begin
      Name := FLayouts[I].Name;
      for K := 0 to High(LayoutNames) do
        if Name = LayoutNames[K] then
          Name := LayoutTitles[K];
      Name := StringReplace(Name, '&', '&&', [rfReplaceAll]);
      Item := NewItem(Name, scNone, LayoutClick, FLayoutMenu);
      Item.Tag := I;
      Item.RadioItem := True;
      FLayoutMenu.Add(Item);
      Item := NewItem(Name, scNone, NewSlideClick, FNewMenu);
      Item.Tag := I;
      FNewMenu.Add(Item);
    end;
  end;
  Current := '';
  if Document.SlideCount > 0 then
    Current := Document[Document.Current].LayoutPart;
  for I := 0 to High(FLayouts) do
    FLayoutMenu[I].Checked := (Current <> '') and (FLayouts[I].PartName = Current);
end;

{ What is selected, and what the letters there look like }
procedure TSlideCommands.ShowLook;
const
  Texts: array[0..23] of string = ('Font', 'Size', 'Larger', 'Smaller', 'Bold', 'Italic',
    'Underline', 'Strike', 'Superscript', 'Subscript', 'TextColor', 'Highlight', 'ClearFormat',
    'Bullets', 'Numbers', 'IndentLess', 'IndentMore', 'AlignLeft', 'AlignCenter', 'AlignRight',
    'AlignJustify', 'TextTop', 'TextMiddle', 'TextBottom');
  Shapes: array[0..12] of string = ('Fill', 'LineColor', 'Weight', 'Dash', 'Order', 'Align',
    'Turn', 'CopyItem', 'DeleteItem', 'Front', 'Forward', 'Backward', 'ToBack');
var
  Run: TSlideRun;
  Para: TSlideParagraph;
  Anchor, Name: string;
  HasText, HasItems, HasShape, HasGroup, InText, IsWide: Boolean;
  I, K, Long, Short: Integer;
  Item: TSlideItem;
  Page: Office.Slide.Document.TSlidePage;
begin
  HasText := Document.LookOf(Run, Para, Anchor);
  for Name in Texts do
    Items[Name].Enabled := HasText;
  FSpaceMenu.Enabled := HasText;
  Items['Bold'].Checked := HasText and Run.Bold;
  Items['Italic'].Checked := HasText and Run.Italic;
  Items['Underline'].Checked := HasText and (Run.Underline <> '');
  Items['Strike'].Checked := HasText and (Run.Strike <> '');
  Items['Superscript'].Checked := HasText and (Run.Baseline > 0);
  Items['Subscript'].Checked := HasText and (Run.Baseline < 0);
  Items['Bullets'].Checked := HasText and (Para.Look.Bullet.Kind in [bkChar, bkPicture]);
  Items['Numbers'].Checked := HasText and (Para.Look.Bullet.Kind = bkNumber);
  Items['AlignLeft'].Checked := HasText and (Para.Look.Align in [saUnset, saLeft]);
  Items['AlignCenter'].Checked := HasText and (Para.Look.Align = saCenter);
  Items['AlignRight'].Checked := HasText and (Para.Look.Align = saRight);
  Items['AlignJustify'].Checked := HasText and (Para.Look.Align = saJustify);
  Items['TextTop'].Checked := HasText and ((Anchor = 't') or (Anchor = ''));
  Items['TextMiddle'].Checked := HasText and (Anchor = 'ctr');
  Items['TextBottom'].Checked := HasText and (Anchor = 'b');
  FFontMenu.Hint := '';
  FSizeMenu.Hint := '';
  if HasText then
  begin
    FFontMenu.Hint := Run.Font;
    if Run.Size > 0 then
      FSizeMenu.Hint := Format('%g', [Round(Run.Size * 10) / 10])
    else
      FSizeMenu.Hint := '18';
  end;
  for I := 0 to FFontMenu.Count - 1 do
    FFontMenu[I].Checked := HasText and SameText(FFontMenu[I].Caption, Run.Font);
  for I := 0 to FSizeMenu.Count - 1 do
    FSizeMenu[I].Checked := HasText and (FSizeMenu[I].Caption = FSizeMenu.Hint);
  FRibbon.SetColor('TextColor', clBlack);
  if HasText and (Run.Color <> NoColor) then
    FRibbon.SetColor('TextColor', RgbToColor(Run.Color and $FFFFFF));
  FRibbon.SetColor('MarkColor', clWhite);
  if HasText and (Run.Highlight <> NoColor) then
    FRibbon.SetColor('MarkColor', RgbToColor(Run.Highlight and $FFFFFF));

  { A cell or a letter is not what is cut out as an item. }
  InText := Document.HasCaret;
  HasItems := Document.Selected <> nil;
  HasShape := False;
  HasGroup := False;
  Page := nil;
  if Document.SlideCount > 0 then
    Page := Document[Document.Current];
  for I := 0 to High(Document.Selected) do
  begin
    Item := Page.Find(Document.Selected[I]);
    if Item = nil then Continue;
    HasShape := HasShape or (Item.Kind = ikShape) and not Item.IsConnector;
    HasGroup := HasGroup or (Item.Kind = ikGroup);
  end;
  for Name in Shapes do
    Items[Name].Enabled := HasItems;
  Items['ChangeShape'].Enabled := HasShape;
  Items['Group'].Enabled := (Length(Document.Selected) > 1) and not InText;
  Items['Ungroup'].Enabled := HasGroup and not InText;
  Items['SpreadH'].Enabled := Length(Document.Selected) > 2;
  Items['SpreadV'].Enabled := Length(Document.Selected) > 2;
  Items['Cut'].Enabled := HasItems and (not InText or Document.HasTextSelection);
  Items['Copy'].Enabled := Items['Cut'].Enabled;
  for K := 0 to FPopup.Items.Count - 1 do
    { A command that has nothing to do is only in the way there. }
    if Copy(FPopup.Items[K].Name, 1, 7) = 'SlPopup' then
    begin
      Name := Copy(FPopup.Items[K].Name, 8, MaxInt);
      FPopup.Items[K].Visible := not InText and Items[Name].Enabled;
      if Name = 'Back' then
        FPopup.Items[K].Visible := not HasItems;
    end;

  Items['Hide'].Checked := (Page <> nil) and Page.IsHidden;
  Items['PopupHide'].Checked := Items['Hide'].Checked;
  Items['Delete'].Enabled := Document.SlideCount > 1;
  Items['PopupDelete'].Enabled := Document.SlideCount > 1;
  IsWide := Document.Width >= Document.Height;
  Long := Round(Max(Document.Width, Document.Height));
  Short := Round(Min(Document.Width, Document.Height));
  for I := 0 to High(Papers) do
    Items['Paper' + IntToStr(I)].Checked := (Abs(Long - Papers[I, 0]) <= PaperRoom) and
      (Abs(Short - Papers[I, 1]) <= PaperRoom);
  Items['Landscape'].Checked := IsWide;
  Items['Portrait'].Checked := not IsWide;
end;

procedure TSlideCommands.ShowTable;
const
  Changes: array[TTableChange] of string = ('RowAbove', 'RowBelow', 'ColumnLeft', 'ColumnRight',
    'RowDelete', 'ColumnDelete', 'MergeRight', 'MergeDown', 'SplitCell');
var
  Change: TTableChange;
  Flag: TTableFlag;
  Item: TSlideItem;
  IsTable: Boolean;
  Family, Accent, I: Integer;
begin
  Item := Document.SelectedItem;
  IsTable := (Item <> nil) and (Item.Kind = ikTable);
  for Change := Low(TTableChange) to High(TTableChange) do
  begin
    Items[Changes[Change]].Enabled := IsTable and Document.CanChangeTable(Change);
    Items['Popup' + Changes[Change]].Visible := Items[Changes[Change]].Enabled;
  end;
  Items['CellColor'].Enabled := IsTable;
  FStyleMenu.Enabled := IsTable;
  FAccentMenu.Enabled := IsTable;
  Family := -1;
  Accent := -1;
  if IsTable then
    FamilyOfStyle(Item.TableStyleId, Family, Accent);
  for I := 0 to FStyleMenu.Count - 1 do
    FStyleMenu[I].Checked := I = Family;
  for I := 0 to FAccentMenu.Count - 1 do
    FAccentMenu[I].Checked := (Family >= 0) and (I = Accent);
  for Flag := Low(TTableFlag) to High(TTableFlag) do
  begin
    Items['Flag' + IntToStr(Ord(Flag))].Enabled := IsTable;
    Items['Flag' + IntToStr(Ord(Flag))].Checked := IsTable and (Flag in Item.TableFlags);
  end;
end;

function TSlideCommands.CountText: string;
var
  Count: Integer;
begin
  Result := Format('슬라이드 %d/%d', [Document.Current + 1, Document.SlideCount]);
  Count := Length(Document.Selected);
  if (Count > 1) and not Document.HasCaret then
    Result := Result + Format(' · 개체 %d개 선택', [Count]);
end;

procedure TSlideCommands.Print;
var
  I: Integer;
  Wide, Tall, Scale: Double;
  IsFirst: Boolean;
begin
  if View = nil then Exit;
  Printer.Title := ChangeFileExt(FPage.Title, '');
  Printer.ShowDialog := True;
  if Document.Width >= Document.Height then
    Printer.Orientation := poLandscape
  else
    Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    IsFirst := True;
    for I := 0 to Document.SlideCount - 1 do
    begin
      if Document[I].IsHidden then Continue;
      if not IsFirst then
        Printer.NewPage;
      IsFirst := False;
      { As large as the paper allows, in its middle }
      Wide := Document.Width;
      Tall := Document.Height;
      Scale := Min(Printer.PageWidth / Wide, Printer.PageHeight / Tall);
      View.Drawer.DrawTo(Printer.Canvas, I, (Printer.PageWidth - Wide * Scale) / 2,
        (Printer.PageHeight - Tall * Scale) / 2, Wide * Scale);
    end;
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

procedure TSlideCommands.StartShow(First: Integer);
var
  Form: TSlideShowForm;
begin
  if (View = nil) or (Document.SlideCount = 0) then Exit;
  Form := TSlideShowForm.CreateFor(nil, View.Drawer, First);
  try
    Form.Run;
    { The user goes on with the slide that was shown last. }
    View.GoToSlide(Form.Slides.Index);
  finally
    Form.Free;
  end;
  FocusView;
end;

{ Commands }

procedure TSlideCommands.ClipClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.CutToClipboard;
    1: View.CopyToClipboard;
    2: View.PasteFromClipboard;
  end;
  FocusView;
end;

procedure TSlideCommands.FontClick(Sender: TObject);
const
  Values: array[Boolean] of TTriState = (tsYes, tsNo);
var
  Change: TRunChange;
  IsOn: Boolean;
begin
  if View = nil then Exit;
  Change := NoRunChange;
  IsOn := TMenuItem(Sender).Checked;
  case TMenuItem(Sender).Tag of
    0..3: Change.Switches[TRunSwitch(TMenuItem(Sender).Tag)] := Values[IsOn];
    4, 5:
      begin
        Change.HasBaseline := True;
        if not IsOn then
          if TMenuItem(Sender).Tag = 4 then
            Change.Baseline := 30
          else
            Change.Baseline := -25;
      end;
  else
    Change.Clear := True;
  end;
  Document.FormatText(Change);
  FocusView;
end;

procedure TSlideCommands.FontNameClick(Sender: TObject);
var
  Change: TRunChange;
begin
  if View = nil then Exit;
  Change := NoRunChange;
  Change.Font := FontNames[TMenuItem(Sender).Tag];
  Document.FormatText(Change);
  FocusView;
end;

procedure TSlideCommands.SetFontSize(Points: Double);
var
  Change: TRunChange;
begin
  Change := NoRunChange;
  Change.Size := EnsureRange(Points, 1, 4000);
  Document.FormatText(Change);
end;

procedure TSlideCommands.FontSizeClick(Sender: TObject);
var
  Change: TRunChange;
  Text: string;
  Size: Double;
begin
  if View = nil then Exit;
  Change := NoRunChange;
  case TMenuItem(Sender).Tag of
    5000, 5001:
      begin
        { Every size on its own, so that a heading stays larger than what is below it }
        Change.Step := 1 - 2 * Ord(TMenuItem(Sender).Tag = 5001);
        Document.FormatText(Change);
      end;
    5002:
      begin
        Text := FSizeMenu.Hint;
        if AskText('글자 크기', '1부터 4000 사이의 포인트로 적습니다', '', Text) and
          TryStrToFloat(Trim(Text), Size) and (Size >= 1) and (Size <= 4000) then
          SetFontSize(Size);
      end;
  else
    SetFontSize(TMenuItem(Sender).Tag);
  end;
  FocusView;
end;

procedure TSlideCommands.BelowTool(Item: TMenuItem; out X, Y: Integer);
var
  Part: TUiPart;
begin
  Part := FRibbon.FindPart(HintOf(Item));
  X := 12;
  Y := FRibbon.Top + FRibbon.Height + 2;
  if Part <> nil then
  begin
    X := Round(Part.X);
    Y := FRibbon.Top + Round(Part.Y + Part.Height) + 2;
  end;
end;

function TSlideCommands.PaletteColor(Index: Integer): LongWord;
var
  Amount: Double;
  Rgb: LongWord;

  function Channel(Shift: Integer): LongWord;
  var
    Value: Double;
  begin
    Value := (Rgb shr Shift) and $FF;
    if Amount > 0 then
      Value := Value + (255 - Value) * Amount
    else
      Value := Value * (1 + Amount);
    Result := LongWord(Round(Value)) shl Shift;
  end;

begin
  if Index >= 60 then
    Exit(UsualColors[Index - 60]);
  Rgb := Document[Document.Current].Theme.Scheme(ThemeColors[Index mod 10]) and $FFFFFF;
  if Index < 10 then
    Exit(Rgb);
  Amount := PaletteTints[Min(Index mod 10, 3), Index div 10 - 1];
  Result := Channel(16) or Channel(8) or Channel(0);
end;

procedure TSlideCommands.ColorClick(Sender: TObject);
const
  Sources: array[0..6] of string = ('TextColor', 'Highlight', 'Fill', 'LineColor', 'Back',
    'BackAll', 'CellColor');
  Nones: array[0..6] of string = ('자동', '강조 없음', '채우기 없음', '윤곽선 없음', '레이아웃의 배경',
    '레이아웃의 배경', '음영 없음');
var
  Rgbs: TPaletteColors;
  Tag, I, X, Y: Integer;
begin
  if (View = nil) or (Document.SlideCount = 0) then Exit;
  Tag := TMenuItem(Sender).Tag;
  SetLength(Rgbs, 60 + Length(UsualColors));
  for I := 0 to High(Rgbs) do
    Rgbs[I] := PaletteColor(I);
  BelowTool(TMenuItem(Sender), X, Y);
  FPicker.Visible := False;
  FShapes.Visible := False;
  FPalette.Open(Rgbs, Sources[Tag], Nones[Tag], X, Y);
end;

procedure TSlideCommands.GiveColor(Color: TSlideColor);
var
  Source: string;
  Change: TRunChange;
begin
  Source := FPalette.Source;
  FPalette.Close;
  if View = nil then Exit;
  if (Source = 'TextColor') or (Source = 'Highlight') then
  begin
    Change := NoRunChange;
    if Source = 'Highlight' then
    begin
      Change.HasHighlight := True;
      Change.Highlight := Color;
    end
    else if Color = NoColor then
      Change.Color := Document[Document.Current].Theme.Scheme('tx1')
    else
      Change.Color := Color;
    Document.FormatText(Change);
  end
  else if (Source = 'Fill') or (Source = 'CellColor') then
    Document.SetFill(Color)
  else if Source = 'LineColor' then
  begin
    if Color = NoColor then
      Document.ClearStroke
    else
      Document.SetStroke(Color);
  end
  else
    Document.SetBackground(Color, Source = 'BackAll');
  FocusView;
end;

procedure TSlideCommands.ColorPick(Sender: TObject; Index: Integer);
begin
  if View = nil then Exit;
  if Index < 0 then
    GiveColor(NoColor)
  else
    GiveColor($FF000000 or PaletteColor(Index));
end;

procedure TSlideCommands.ColorMore(Sender: TObject);
begin
  if (View = nil) or not FColors.Execute then Exit;
  { The dialog gives blue first. }
  GiveColor($FF000000 or LongWord(RgbToColor(LongWord(ColorToRGB(FColors.Color)))) and $FFFFFF);
end;

procedure TSlideCommands.ParaClick(Sender: TObject);
var
  Change: TParaChange;
begin
  if View = nil then Exit;
  Change := NoParaChange;
  case TMenuItem(Sender).Tag of
    0, 1:
      if TMenuItem(Sender).Checked then
        Change.Bullet := bkNone
      else if TMenuItem(Sender).Tag = 0 then
      begin
        Change.Bullet := bkChar;
        Change.BulletText := '•';
      end
      else
      begin
        Change.Bullet := bkNumber;
        Change.Scheme := 'arabicPeriod';
      end;
  else
    Change.LevelStep := 2 * TMenuItem(Sender).Tag - 5;
  end;
  Document.FormatParagraphs(Change);
  FocusView;
end;

procedure TSlideCommands.AlignClick(Sender: TObject);
const
  Aligns: array[0..3] of TSlideAlign = (saLeft, saCenter, saRight, saJustify);
var
  Change: TParaChange;
begin
  if View = nil then Exit;
  Change := NoParaChange;
  Change.Align := Aligns[TMenuItem(Sender).Tag];
  Document.FormatParagraphs(Change);
  FocusView;
end;

procedure TSlideCommands.AnchorClick(Sender: TObject);
const
  Anchors: array[0..2] of string = ('t', 'ctr', 'b');
begin
  if View = nil then Exit;
  Document.SetTextAnchor(Anchors[TMenuItem(Sender).Tag]);
  FocusView;
end;

procedure TSlideCommands.SpaceClick(Sender: TObject);
var
  Change: TParaChange;
  Run: TSlideRun;
  Para: TSlideParagraph;
  Anchor: string;
begin
  if (View = nil) or not Document.LookOf(Run, Para, Anchor) then Exit;
  Change := NoParaChange;
  { The same command takes the space away again. }
  case TMenuItem(Sender).Tag of
    10:
      begin
        Change.HasBefore := True;
        Change.Before := ParaSpace * Ord(Para.Look.BeforePoints <= 0);
      end;
    11:
      begin
        Change.HasAfter := True;
        Change.After := ParaSpace * Ord(Para.Look.AfterPoints <= 0);
      end;
  else
    Change.LinePercent := LinePercents[TMenuItem(Sender).Tag];
  end;
  Document.FormatParagraphs(Change);
  FocusView;
end;

procedure TSlideCommands.TextBoxClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.InsertKind := 'text';
  FRibbon.Status := '슬라이드를 누르거나 끌어서 텍스트 상자를 놓으세요. Esc를 누르면 그만둡니다.';
  FocusView;
end;

procedure TSlideCommands.ShapesClick(Sender: TObject);
var
  X, Y: Integer;
begin
  if View = nil then Exit;
  FPalette.Close;
  FPicker.Visible := False;
  BelowTool(TMenuItem(Sender), X, Y);
  FShapes.Open(X, Y, TMenuItem(Sender).Tag = 1);
end;

procedure TSlideCommands.ShapePick(Sender: TObject; const Preset: string);
begin
  if View = nil then Exit;
  if FShapes.ForChange then
    Document.SetPreset(Preset)
  else
  begin
    View.InsertKind := Preset;
    FRibbon.Status := '슬라이드를 누르거나 끌어서 도형을 놓으세요. Esc를 누르면 그만둡니다.';
  end;
  FocusView;
end;

procedure TSlideCommands.PictureClick(Sender: TObject);
var
  Dialog: TOpenDialog;
begin
  if View = nil then Exit;
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := '그림|*.png;*.jpg;*.jpeg;*.gif;*.bmp';
    if Dialog.Execute then
      try
        View.InsertPictureFile(Dialog.FileName);
      except
        on E: Exception do
          MessageDlg('그림을 넣지 못했습니다.' + #10#10 + E.Message, mtError, [mbOK], 0);
      end;
  finally
    Dialog.Free;
  end;
  FocusView;
end;

{ With the layout that was chosen, or the one that usually follows }
procedure TSlideCommands.NewSlideClick(Sender: TObject);
var
  Index, I: Integer;
  Current: string;
begin
  if (View = nil) or (FLayouts = nil) then Exit;
  Index := TMenuItem(Sender).Tag;
  if Index < 0 then
  begin
    Index := 0;
    Current := '';
    if Document.SlideCount > 0 then
      Current := Document[Document.Current].LayoutPart;
    for I := 0 to High(FLayouts) do
      if (Current <> '') and (FLayouts[I].PartName = Current) then
        Index := I;
    { Behind a title or an empty slide comes one with content. }
    if (FLayouts[Index].Name = LayoutNames[0]) or (FLayouts[Index].Name = LayoutNames[5]) and
      (Document.SlideCount = 1) then
      for I := 0 to High(FLayouts) do
        if FLayouts[I].Name = LayoutNames[1] then
          Index := I;
  end;
  Document.AddSlide(FLayouts[Index]);
  FocusView;
end;

procedure TSlideCommands.LayoutClick(Sender: TObject);
begin
  if View = nil then Exit;
  Document.SetLayout(FLayouts[TMenuItem(Sender).Tag]);
  FocusView;
end;

procedure TSlideCommands.SlideClick(Sender: TObject);
begin
  if (View = nil) or (Document.SlideCount = 0) then Exit;
  case TMenuItem(Sender).Tag of
    0: Document.DuplicateSlide;
    1: Document.DeleteSlide;
    2: Document.SetSlideHidden(not Document[Document.Current].IsHidden);
  end;
  FocusView;
end;

procedure TSlideCommands.PaperClick(Sender: TObject);
var
  Tag, At: Integer;
  Long, Short, Wide, Tall: Double;
  Text: string;
  Portrait: Boolean;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  Portrait := Document.Width < Document.Height;
  Long := Max(Document.Width, Document.Height);
  Short := Min(Document.Width, Document.Height);
  if Tag = 12 then
  begin
    Text := Format('%g, %g', [Round(Document.Width / EmuPerCm * 100) / 100,
      Round(Document.Height / EmuPerCm * 100) / 100]);
    if not AskText('슬라이드 크기', '너비와 높이를 센티미터로, 쉼표로 나누어 적습니다', '', Text) then Exit;
    At := Pos(',', Text);
    if not TryStrToFloat(Trim(Copy(Text, 1, At - 1)), Wide) or
      not TryStrToFloat(Trim(Copy(Text, At + 1, MaxInt)), Tall) or (Min(Wide, Tall) < 2.54) or
      (Max(Wide, Tall) > 142.24) then
    begin
      MessageDlg('너비와 높이는 2.54부터 142.24 사이로 적어 주세요.', mtInformation, [mbOK], 0);
      Exit;
    end;
    Document.SetSlideSize(Wide * EmuPerCm, Tall * EmuPerCm);
  end
  else
  begin
    if Tag >= 10 then
      Portrait := Tag = 11
    else
    begin
      Long := Papers[Tag, 0];
      Short := Papers[Tag, 1];
    end;
    if Portrait then
      Document.SetSlideSize(Short, Long)
    else
      Document.SetSlideSize(Long, Short);
  end;
  TSlidePage(FPage).Strip.Clear;
  FocusView;
end;

procedure TSlideCommands.ShowClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 0 then
    StartShow(0)
  else
    StartShow(Document.Current);
end;

procedure TSlideCommands.WeightClick(Sender: TObject);
begin
  if View = nil then Exit;
  Document.SetStroke(NoColor, Weights[TMenuItem(Sender).Tag] * EmuPerQuarter);
  FocusView;
end;

procedure TSlideCommands.DashClick(Sender: TObject);
begin
  if View = nil then Exit;
  Document.SetStroke(NoColor, 0, Dashes[TMenuItem(Sender).Tag]);
  FocusView;
end;

procedure TSlideCommands.ArrangeClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    10: Document.Group;
    11: Document.Ungroup;
    12: Document.DuplicateSelected(20 * EmuPerPixel, 20 * EmuPerPixel);
    13: Document.DeleteSelected;
  else
    Document.Reorder(TShapeOrder(TMenuItem(Sender).Tag));
  end;
  FocusView;
end;

procedure TSlideCommands.LineUpClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag >= 10 then
    Document.DistributeSelected(TMenuItem(Sender).Tag = 11)
  else
    Document.AlignSelected(TAlignItems(TMenuItem(Sender).Tag));
  FocusView;
end;

procedure TSlideCommands.TurnClick(Sender: TObject);
var
  Selected: TNodePaths;
  I: Integer;
  Item: TSlideItem;
  Angle: Double;
  FlipH, FlipV: Boolean;
begin
  if View = nil then Exit;
  Selected := Copy(Document.Selected);
  Document.BeginEdit;
  try
    for I := 0 to High(Selected) do
    begin
      Item := Document[Document.Current].Find(Selected[I]);
      if (Item = nil) or (Item.Kind in [ikTable, ikChart, ikFrame]) then Continue;
      Angle := Item.Rotation;
      FlipH := Item.FlipH;
      FlipV := Item.FlipV;
      case TMenuItem(Sender).Tag of
        0: Angle := Angle + 90;
        1: Angle := Angle + 270;
        2: FlipH := not FlipH;
        3: FlipV := not FlipV;
      end;
      Document.SetFrame(Selected[I], Item.X, Item.Y, Item.Width, Item.Height,
        Angle - 360 * Floor(Angle / 360), FlipH, FlipV);
    end;
  finally
    Document.EndEdit;
  end;
  FocusView;
end;

procedure TSlideCommands.TableNewClick(Sender: TObject);
var
  X, Y: Integer;
begin
  if View = nil then Exit;
  FPalette.Close;
  FShapes.Visible := False;
  BelowTool(TMenuItem(Sender), X, Y);
  FPicker.Open(X, Y);
end;

procedure TSlideCommands.TablePick(Sender: TObject; Rows, Cols: Integer);
begin
  if View = nil then Exit;
  View.InsertTable(Rows, Cols);
  FocusView;
end;

procedure TSlideCommands.TableAsk(Sender: TObject);
var
  Rows, Cols: Integer;
begin
  Rows := 5;
  Cols := 4;
  if AskSize('표 삽입', Rows, Cols, 75, 75) then
    TablePick(Sender, Rows, Cols);
end;

procedure TSlideCommands.TableClick(Sender: TObject);
begin
  if View = nil then Exit;
  Document.ChangeTable(TTableChange(TMenuItem(Sender).Tag));
  FocusView;
end;

procedure TSlideCommands.StyleClick(Sender: TObject);
var
  Family, Accent: Integer;
begin
  if (View = nil) or (Document.SelectedItem = nil) then Exit;
  { A style of the file itself counts as the usual one. }
  if not FamilyOfStyle(Document.SelectedItem.TableStyleId, Family, Accent) then
    FamilyOfStyle(DefaultTableStyle, Family, Accent);
  if TMenuItem(Sender).Tag >= 100 then
    Accent := TMenuItem(Sender).Tag - 100
  else
    Family := TMenuItem(Sender).Tag;
  Document.SetTableStyle(TableStyleOf(Family, Accent));
  FocusView;
end;

procedure TSlideCommands.FlagClick(Sender: TObject);
begin
  if View = nil then Exit;
  Document.SetTableFlag(TTableFlag(TMenuItem(Sender).Tag), not TMenuItem(Sender).Checked);
  FocusView;
end;

procedure TSlideCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure TSlideCommands.StripClick(Sender: TObject);
begin
  FHidesStrip := not FHidesStrip;
  if Assigned(FOnShow) then
    FOnShow(Self);
  FocusView;
end;

{ TOfficeSlides }

constructor TOfficeSlides.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TSlideCommands(AddFormat(TSlideCommands));
end;

function TOfficeSlides.GetView: TSlideView;
begin
  Result := FTools.View;
end;

end.
