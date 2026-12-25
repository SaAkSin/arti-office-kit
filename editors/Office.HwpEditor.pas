{ What the window has for a HWP document: its menus and tools, the row for searching and the
  outline }
unit Office.HwpEditor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus, Office.Ui,
  Office.Hwp.Types, Office.Hwp.Document, Office.Hwp.Edit, Office.HwpView, Office.Editor,
  Office.Chrome, Office.Panels, Office.TablePicker;

type
  THwpOutline = class(THeadingPanel)
  private
    FView: THwpView;
    FHeadings: THwpHeadings;
  protected
    function ListHeadings: Boolean; override;
    procedure GoToHeading(Place: Integer); override;
  public
    procedure ShowView(AView: THwpView);
  end;

  { Searching and replacing in all of the text }
  THwpFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  end;

  { A HWP document }
  THwpPage = class(TDocumentPage)
  private
    FView: THwpView;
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
    procedure SetUpDialog(Dialog: TSaveDialog; const Name: string); override;
    function LossesIn(const AFileName: string): string; override;
    function LossQuestion(const AFileName, Losses: string): string; override;
    procedure AgreeToLosses(const AFileName: string); override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    property View: THwpView read FView;
  end;

  { The menus "서식", "입력", "쪽", "표" and "개체". They work on the document in front. }
  THwpCommands = class(TOfficeCommands)
  private
    FBorderMenu, FBreakMenu, FColumnMenu, FFontMenu, FFormatMenu, FInsertMenu, FMarginMenu,
      FNumberMenu, FObjectMenu, FOrientMenu, FPageMenu, FPaperMenu, FRatioMenu, FShapeMenu,
      FSizeMenu, FSpaceMenu, FStyleMenu, FTableMenu, FTrackMenu, FWrapMenu: TMenuItem;
    FColors: TColorDialog;
    FFindBar: THwpFindBar;
    FItems: TStringList;
    FOutline: THwpOutline;
    FPage: TDocumentPage;
    FPalette: TColorPalette;
    FPicker: TTablePicker;
    FPopup: TPopupMenu;
    FRibbon: TRibbon;
    FShowsOutline: Boolean;
    { The document whose styles are in the menu }
    FStylesOf: THwpDocument;
    { The number of words is only counted when the text has changed. }
    FCountedOf: THwpDocument;
    FCountedVersion: Int64;
    FCountText: string;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    { Below the button of this command when that can be seen }
    procedure BelowTool(Item: TMenuItem; out X, Y: Integer);
    procedure FocusView;
    function GetEditor: THwpEditor;
    function GetItem(const Name: string): TMenuItem;
    function GetView: THwpView;
    procedure GiveColor(Color: THwpColor);
    function PaletteColor(Index: Integer): LongWord;
    { The section of the page with the caret }
    function Section: Integer;
    function PageDef: THwpPageDef;
    procedure SetFontSize(Size: Integer);
    procedure ShowLook;
    procedure ShowPageDef;
    procedure ShowStyles(Current: Integer);
    procedure AlignClick(Sender: TObject);
    procedure BorderClick(Sender: TObject);
    procedure BreakClick(Sender: TObject);
    procedure ClipClick(Sender: TObject);
    procedure ColorClick(Sender: TObject);
    procedure ColorMore(Sender: TObject);
    procedure ColorPick(Sender: TObject; Index: Integer);
    procedure ColumnClick(Sender: TObject);
    procedure EquationClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure FontClick(Sender: TObject);
    procedure FontNameClick(Sender: TObject);
    procedure FontSizeClick(Sender: TObject);
    procedure HeaderClick(Sender: TObject);
    procedure LinkClick(Sender: TObject);
    procedure MarginClick(Sender: TObject);
    procedure NoteClick(Sender: TObject);
    procedure NumberClick(Sender: TObject);
    procedure ObjectOpen(Sender: TObject; Control: THwpObject);
    procedure ObjectSizeClick(Sender: TObject);
    procedure OrientClick(Sender: TObject);
    procedure OutlineClick(Sender: TObject);
    procedure PaperClick(Sender: TObject);
    procedure ParaClick(Sender: TObject);
    procedure PictureClick(Sender: TObject);
    procedure RatioClick(Sender: TObject);
    procedure ShapeClick(Sender: TObject);
    procedure SpaceClick(Sender: TObject);
    procedure StyleClick(Sender: TObject);
    procedure TableAsk(Sender: TObject);
    procedure TableClick(Sender: TObject);
    procedure TableNewClick(Sender: TObject);
    procedure TablePick(Sender: TObject; Rows, Cols: Integer);
    procedure TrackClick(Sender: TObject);
    procedure WidthClick(Sender: TObject);
    procedure WrapClick(Sender: TObject);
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
    procedure AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
      ZoomReset: TMenuItem);
    { The document in front, or nil when it is of another kind }
    procedure ShowPage(APage: TDocumentPage); override;
    { Pages, words and letters, for the bar at the bottom }
    function CountText: string;
    { Shows the pages in the print dialog of the system, where they can also be saved as PDF }
    procedure Print; override;
    property Editor: THwpEditor read GetEditor;
    property FindBar: THwpFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Outline: THwpOutline read FOutline;
    property Palette: TColorPalette read FPalette;
    property Picker: TTablePicker read FPicker;
    property View: THwpView read GetView;
    { The outline was opened or closed }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { HWP and HWPX documents as a component. See TOfficeEditor. }
  TOfficeHwp = class(TOfficeEditor)
  private
    FTools: THwpCommands;
    function GetView: THwpView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: THwpCommands read FTools;
    { The document in front, or nil }
    property View: THwpView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Forms, Vcl.Printers, Office.Prompt;

const
  FontNames: array[0..17] of string = ('함초롬바탕', '함초롬돋움', '한컴바탕', '한컴돋움', '휴먼명조', 'HY헤드라인M',
    '맑은 고딕', 'Apple SD Gothic Neo', 'AppleMyungjo', '나눔고딕', '나눔명조', '바탕', '돋움', '굴림', '궁서',
    'Arial', 'Times New Roman', 'Courier New');
  { In points }
  FontSizes: array[0..15] of Integer = (8, 9, 10, 11, 12, 13, 14, 15, 16, 18, 20, 24, 28, 32, 40,
    48);
  { In per cent of the letters, as Hangul says it }
  LineSpaces: array[0..6] of Integer = (100, 130, 160, 180, 200, 250, 300);
  Ratios: array[0..5] of Integer = (100, 95, 90, 80, 110, 120);
  Tracks: array[0..6] of Integer = (0, -3, -5, -10, -15, 5, 10);
  { As the palette of the office has them }
  ThemeColors: array[0..9] of LongWord = ($FFFFFF, $000000, $E8E8E8, $0E2841, $156082, $E97132,
    $196B24, $0F9ED5, $A02B93, $4EA72E);
  MarginNames: array[0..3] of string = ('기본(한글)', '좁게', '보통', '공문서');
  { Left, right, top, bottom, header and footer in millimeters }
  Margins: array[0..3, 0..5] of Integer = ((30, 30, 20, 15, 15, 15), (13, 13, 13, 13, 0, 0),
    (25, 25, 25, 25, 10, 10), (20, 20, 20, 10, 10, 10));
  PaperNames: array[0..7] of string = ('A4', 'A3', 'A5', 'B4 (JIS)', 'B5 (JIS)', 'Letter',
    'Legal', '16절');
  { In tenths of a millimeter }
  Papers: array[0..7, 0..1] of Integer = ((2100, 2970), (2970, 4200), (1480, 2100),
    (2570, 3640), (1820, 2570), (2159, 2794), (2159, 3556), (1900, 2680));
  BorderNames: array[0..7] of string = ('모든 테두리', '바깥쪽 테두리', '안쪽 테두리', '위쪽 테두리', '아래쪽 테두리',
    '왼쪽 테두리', '오른쪽 테두리', '테두리 없음');
  WrapNames: array[0..4] of string = ('글자처럼 취급', '어울림', '자리 차지', '글 뒤로', '글 앞으로');
  UnitsPerMm = 7200 / 25.4;
  { An indent as the file has it: twice as large as on paper }
  IndentStep = 2000;
  ParaSpace = 1000;

{ THwpOutline }

procedure THwpOutline.ShowView(AView: THwpView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

function THwpOutline.ListHeadings: Boolean;
var
  I: Integer;
begin
  Result := FView <> nil;
  if not Result then Exit;
  FHeadings := FView.Editor.Headings;
  for I := 0 to High(FHeadings) do
    AddLine(FHeadings[I].Text, FHeadings[I].Level, I);
end;

procedure THwpOutline.GoToHeading(Place: Integer);
begin
  { The text may have changed since. }
  FHeadings := FView.Editor.Headings;
  if Place > High(FHeadings) then Exit;
  FView.Editor.Select(HwpPlace(FHeadings[Place].Para, 0), HwpPlace(FHeadings[Place].Para, 0));
  FView.ScrollTo(FView.Editor.Caret);
  if FView.CanFocus then
    FView.SetFocus;
end;

{ THwpFindBar }

function THwpFindBar.SelectedText: string;
begin
  Result := THwpView(View).Editor.SelectedText;
end;

function THwpFindBar.Search(const Text: string; Backward: Boolean): Boolean;
var
  Editor: THwpEditor;
  From, First, Last: THwpPlace;
begin
  Editor := THwpView(View).Editor;
  if Editor.Selection(First, Last) then
    From := Last
  else
  begin
    First := Editor.Caret;
    From := First;
  end;
  { Backwards, what is selected would be found again. }
  if Backward then
  begin
    From := First;
    Dec(From.Index);
  end;
  Result := Editor.FindText(Text, From, MatchCase, Backward, First, Last);
  if not Result then Exit;
  Editor.Select(First, Last);
  THwpView(View).ShowCaret;
end;

function THwpFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := THwpView(View).Editor.ReplaceAll(Text, Replacement, MatchCase);
end;

procedure THwpFindBar.ReplaceFound(const Text, Replacement: string);
var
  Selected: string;
  Editor: THwpEditor;
begin
  Editor := THwpView(View).Editor;
  Selected := Editor.SelectedText;
  if (Selected = '') or (Selected <> Text) and
    (MatchCase or not UnicodeSameText(UTF8Decode(Selected), UTF8Decode(Text))) then Exit;
  if Replacement = '' then
    Editor.DeleteSelection
  else
    Editor.InsertText(Replacement);
end;

{ THwpPage }

procedure THwpPage.MakeView;
begin
  FView := THwpView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OnChange := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
end;

procedure THwpPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnZoom := nil;
end;

function THwpPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function THwpPage.GetModified: Boolean;
begin
  Result := FView.Editor.Modified;
end;

procedure THwpPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure THwpPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function THwpPage.Kind: string;
begin
  Result := 'hwp';
end;

class function THwpPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.hwp') or
    SameText(ExtractFileExt(AFileName), '.hwpx');
end;

procedure THwpPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '한글 문서|*.hwp|한글 표준 문서|*.hwpx';
  Dialog.DefaultExt := 'hwp';
  if SameText(ExtractFileExt(Name), '.hwpx') then
  begin
    Dialog.FilterIndex := 2;
    Dialog.DefaultExt := 'hwpx';
  end;
end;

function THwpPage.CanUndo: Boolean;
begin
  Result := FView.Editor.CanUndo;
end;

function THwpPage.CanRedo: Boolean;
begin
  Result := FView.Editor.CanRedo;
end;

procedure THwpPage.Undo;
begin
  FView.Editor.Undo;
  FView.ShowCaret;
end;

procedure THwpPage.Redo;
begin
  FView.Editor.Redo;
  FView.ShowCaret;
end;

function THwpPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure THwpPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Zoom(Factor);
end;

{ These are already in the words of the user. }
function THwpPage.LossesIn(const AFileName: string): string;
var
  Losses: TStringList;
  I: Integer;
begin
  Result := '';
  Losses := TStringList.Create;
  try
    FView.ListLosses(AFileName, Losses);
    for I := 0 to Losses.Count - 1 do
      if Pos(#10 + Losses[I] + #10, Agreed) = 0 then
        Result := Result + #10'- ' + Losses[I];
    Result := Copy(Result, 2, MaxInt);
  finally
    Losses.Free;
  end;
end;

function THwpPage.LossQuestion(const AFileName, Losses: string): string;
begin
  Result := inherited LossQuestion(AFileName, Losses) +
    ' 모두 남기려면 열었던 형식 그대로 저장하세요.';
end;

procedure THwpPage.AgreeToLosses(const AFileName: string);
var
  Losses: TStringList;
begin
  Losses := TStringList.Create;
  try
    FView.ListLosses(AFileName, Losses);
    Agreed := Agreed + StringReplace(#10 + Losses.Text, #13, '', [rfReplaceAll]);
  finally
    Losses.Free;
  end;
end;

{ THwpCommands }

constructor THwpCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu, AEditor.ZoomInItem,
    AEditor.ZoomOutItem, AEditor.ZoomResetItem);
  OnShow := AEditor.PartChanged;
  FOutline.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  { These lie over the document. }
  FPalette.Parent := AEditor;
  FPicker.Parent := AEditor;
  Host := AEditor;
end;

class function THwpCommands.PageClass: TDocumentPageClass;
begin
  Result := THwpPage;
end;

class function THwpCommands.NewName: string;
begin
  Result := '한글 문서';
end;

class function THwpCommands.NewCaption: string;
begin
  Result := '새 한글 문서';
end;

class function THwpCommands.Masks: string;
begin
  Result := '*.hwp;*.hwpx';
end;

class function THwpCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure THwpCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(CountText);
end;

{ The pages reach to the edges, but not a panel at the left. }
function THwpCommands.Space: TRect;
begin
  Result := Rect(0, 0, 0, 0);
  if FOutline.Visible then
    Result := Rect(12, 10, 0, 0);
end;

constructor THwpCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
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
  procedure Repeated(const First: string);
  begin
    Add(FPopup.Items, 'Popup' + First, Items[First].Caption, Items[First].OnClick,
      Items[First].Tag);
  end;

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FColors := Colors;
  FFormatMenu := NewMenu('서식');
  FInsertMenu := NewMenu('입력');
  FPageMenu := NewMenu('쪽');
  FTableMenu := NewMenu('표');
  FObjectMenu := NewMenu('개체');

  FStyleMenu := Add(FFormatMenu, 'Style', '스타일', nil);
  FFontMenu := Add(FFormatMenu, 'Font', '글꼴', nil);
  { A document is often for a computer that has the fonts of Hangul, so these are always here. }
  for I := 0 to High(FontNames) do
    if (I <= 5) or (Screen.Fonts.IndexOf(FontNames[I]) >= 0) then
      Add(FFontMenu, 'Font' + IntToStr(I), FontNames[I], FontNameClick, I).RadioItem := True;
  FSizeMenu := Add(FFormatMenu, 'Size', '글자 크기', nil);
  for I := 0 to High(FontSizes) do
    Add(FSizeMenu, 'Size' + IntToStr(I), IntToStr(FontSizes[I]), FontSizeClick,
      FontSizes[I] * 100).RadioItem := True;
  Add(FSizeMenu, 'SizeOther', '직접 입력...', FontSizeClick, 3);
  Add(FFormatMenu, 'Larger', '글자 크게', FontSizeClick, 1);
  Add(FFormatMenu, 'Smaller', '글자 작게', FontSizeClick, 2);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bold', '진하게', FontClick, 0, scCtrl + Ord('B'));
  Add(FFormatMenu, 'Italic', '기울임', FontClick, 1, scCtrl + Ord('I'));
  Add(FFormatMenu, 'Underline', '밑줄', FontClick, 2, scCtrl + Ord('U'));
  Add(FFormatMenu, 'Strike', '취소선', FontClick, 3, scCtrl + scShift + Ord('X'));
  Add(FFormatMenu, 'Superscript', '위 첨자', FontClick, 4);
  Add(FFormatMenu, 'Subscript', '아래 첨자', FontClick, 5);
  Add(FFormatMenu, 'TextColor', '글자 색...', ColorClick, 0);
  Add(FFormatMenu, 'Highlight', '글자 배경색...', ColorClick, 1);
  FRatioMenu := Add(FFormatMenu, 'Ratio', '장평', nil);
  for I := 0 to High(Ratios) do
    Add(FRatioMenu, 'Ratio' + IntToStr(I), Format('%d%%', [Ratios[I]]), RatioClick, I);
  FTrackMenu := Add(FFormatMenu, 'LetterSpacing', '자간', nil);
  for I := 0 to High(Tracks) do
    Add(FTrackMenu, 'LetterSpacing' + IntToStr(I), Format('%d%%', [Tracks[I]]), TrackClick, I);
  Add(FFormatMenu, 'ClearFormat', '글자 모양 지우기', FontClick, 6);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bullets', '글머리표', ParaClick, 0);
  Add(FFormatMenu, 'Numbers', '문단 번호', ParaClick, 1);
  Add(FFormatMenu, 'IndentLess', '내어쓰기', ParaClick, 2);
  Add(FFormatMenu, 'IndentMore', '들여쓰기', ParaClick, 3);
  Line(FFormatMenu);
  Add(FFormatMenu, 'AlignJustify', '양쪽 정렬', AlignClick, Ord(haJustify), scCtrl + Ord('J'));
  Add(FFormatMenu, 'AlignLeft', '왼쪽 정렬', AlignClick, Ord(haLeft), scCtrl + Ord('L'));
  Add(FFormatMenu, 'AlignCenter', '가운데 정렬', AlignClick, Ord(haCenter), scCtrl + Ord('E'));
  Add(FFormatMenu, 'AlignRight', '오른쪽 정렬', AlignClick, Ord(haRight), scCtrl + Ord('R'));
  Add(FFormatMenu, 'AlignSpread', '배분 정렬', AlignClick, Ord(haDistribute));
  FSpaceMenu := Add(FFormatMenu, 'Spacing', '줄 간격', nil);
  for I := 0 to High(LineSpaces) do
    Add(FSpaceMenu, 'Space' + IntToStr(I), Format('%d%%', [LineSpaces[I]]), SpaceClick, I);
  Add(FSpaceMenu, 'SpaceOther', '직접 입력...', SpaceClick, 12);
  Line(FSpaceMenu);
  Add(FSpaceMenu, 'SpaceBefore', '문단 위 간격 넣기', SpaceClick, 10);
  Add(FSpaceMenu, 'SpaceAfter', '문단 아래 간격 넣기', SpaceClick, 11);
  Add(FFormatMenu, 'ParaColor', '문단 배경색...', ColorClick, 2);

  Add(FInsertMenu, 'NewTable', '표 만들기...', TableNewClick);
  Add(FInsertMenu, 'Picture', '그림...', PictureClick);
  FShapeMenu := Add(FInsertMenu, 'Shapes', '도형', nil);
  Add(FShapeMenu, 'TextBox', '글상자', ShapeClick, 0);
  Add(FShapeMenu, 'ShapeRect', '직사각형', ShapeClick, 1);
  Add(FShapeMenu, 'ShapeEllipse', '타원', ShapeClick, 2);
  Add(FShapeMenu, 'ShapeLine', '직선', ShapeClick, 3);
  Add(FInsertMenu, 'Equation', '수식...', EquationClick);
  Line(FInsertMenu);
  Add(FInsertMenu, 'Footnote', '각주', NoteClick, 0);
  Add(FInsertMenu, 'Endnote', '미주', NoteClick, 1);
  Add(FInsertMenu, 'Link', '하이퍼링크...', LinkClick, 0, scCtrl + Ord('K'));
  Add(FInsertMenu, 'Unlink', '하이퍼링크 지우기', LinkClick, 1);

  FPaperMenu := Add(FPageMenu, 'Paper', '용지 종류', nil);
  for I := 0 to High(PaperNames) do
    Add(FPaperMenu, 'Paper' + IntToStr(I), Format('%s (%g × %g mm)', [PaperNames[I],
      Papers[I, 0] / 10, Papers[I, 1] / 10]), PaperClick, I);
  FOrientMenu := Add(FPageMenu, 'Orientation', '용지 방향', nil);
  Add(FOrientMenu, 'Portrait', '세로', OrientClick, 0);
  Add(FOrientMenu, 'Landscape', '가로', OrientClick, 1);
  FMarginMenu := Add(FPageMenu, 'Margins', '용지 여백', nil);
  for I := 0 to High(MarginNames) do
    Add(FMarginMenu, 'Margin' + IntToStr(I), MarginNames[I], MarginClick, I);
  Add(FMarginMenu, 'MarginOther', '직접 입력...', MarginClick, 100);
  FColumnMenu := Add(FPageMenu, 'Columns', '단', nil);
  for I := 1 to 3 do
    Add(FColumnMenu, 'Columns' + IntToStr(I), Format('%d단', [I]), ColumnClick, I);
  FBreakMenu := Add(FPageMenu, 'Breaks', '나누기', nil);
  Add(FBreakMenu, 'BreakPage', '쪽 나누기 (⌘Return)', BreakClick, 0);
  Add(FBreakMenu, 'BreakColumn', '단 나누기', BreakClick, 1);
  Add(FBreakMenu, 'BreakLine', '줄 나누기 (⇧Return)', BreakClick, 2);
  Line(FPageMenu);
  Add(FPageMenu, 'Header', '머리말', HeaderClick, 0);
  Add(FPageMenu, 'Footer', '꼬리말', HeaderClick, 1);
  Add(FPageMenu, 'CloseHeader', '머리말과 꼬리말 닫기 (Esc)', HeaderClick, 2);
  FNumberMenu := Add(FPageMenu, 'PageNumber', '쪽 번호', nil);
  Add(FNumberMenu, 'NumberTop', '위쪽 가운데', NumberClick, 2);
  Add(FNumberMenu, 'NumberTopRight', '위쪽 오른쪽', NumberClick, 3);
  Add(FNumberMenu, 'NumberBottom', '아래쪽 가운데', NumberClick, 5);
  Add(FNumberMenu, 'NumberBottomRight', '아래쪽 오른쪽', NumberClick, 6);
  Add(FNumberMenu, 'NumberNone', '없음', NumberClick, 0);
  Line(FNumberMenu);
  Add(FNumberMenu, 'NumberHere', '현재 위치에 넣기', NumberClick, 100);

  Add(FTableMenu, 'RowAbove', '위에 줄 추가', TableClick, 0);
  Add(FTableMenu, 'RowBelow', '아래에 줄 추가', TableClick, 1);
  Add(FTableMenu, 'ColumnLeft', '왼쪽에 칸 추가', TableClick, 2);
  Add(FTableMenu, 'ColumnRight', '오른쪽에 칸 추가', TableClick, 3);
  Line(FTableMenu);
  Add(FTableMenu, 'RowDelete', '줄 지우기', TableClick, 4);
  Add(FTableMenu, 'ColumnDelete', '칸 지우기', TableClick, 5);
  Add(FTableMenu, 'TableDelete', '표 지우기', TableClick, 6);
  Line(FTableMenu);
  Add(FTableMenu, 'MergeCells', '셀 합치기', TableClick, 7);
  Add(FTableMenu, 'SplitCells', '셀 나누기...', TableClick, 8);
  Add(FTableMenu, 'EvenColumns', '셀 너비를 같게', TableClick, 9);
  Add(FTableMenu, 'EvenRows', '셀 높이를 같게', TableClick, 10);
  Add(FTableMenu, 'RepeatHeader', '제목 줄 반복', TableClick, 11);
  Line(FTableMenu);
  FBorderMenu := Add(FTableMenu, 'Borders', '테두리', nil);
  for I := 0 to High(BorderNames) do
    Add(FBorderMenu, 'Border' + IntToStr(I), BorderNames[I], BorderClick, I);
  Add(FTableMenu, 'CellColor', '셀 배경색...', ColorClick, 3);
  Add(FTableMenu, 'CellTop', '셀 위쪽 정렬', TableClick, 12);
  Add(FTableMenu, 'CellMiddle', '셀 세로 가운데 정렬', TableClick, 13);
  Add(FTableMenu, 'CellBottom', '셀 아래쪽 정렬', TableClick, 14);
  Line(FTableMenu);
  Add(FTableMenu, 'TableSelect', '표 선택 (Esc)', TableClick, 15);

  FWrapMenu := Add(FObjectMenu, 'Wrap', '본문과의 배치', nil);
  for I := 0 to High(WrapNames) do
    Add(FWrapMenu, 'Wrap' + IntToStr(I), WrapNames[I], WrapClick, I);
  Add(FObjectMenu, 'ObjectSize', '크기...', ObjectSizeClick);
  Add(FObjectMenu, 'EquationEdit', '수식 고치기...', EquationClick, 1);

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'Cut', '오려 두기', ClipClick, 0);
  Add(FPopup.Items, 'Copy', '복사하기', ClipClick, 1);
  Add(FPopup.Items, 'Paste', '붙이기', ClipClick, 2);
  Add(FPopup.Items, 'PastePlain', '글자만 붙이기', ClipClick, 3);
  Line(FPopup.Items);
  Repeated('Link');
  Repeated('Unlink');
  Line(FPopup.Items);
  Repeated('RowAbove');
  Repeated('RowBelow');
  Repeated('ColumnLeft');
  Repeated('ColumnRight');
  Repeated('RowDelete');
  Repeated('ColumnDelete');
  Repeated('MergeCells');
  Repeated('SplitCells');
  Line(FPopup.Items);
  Repeated('ObjectSize');
  Repeated('EquationEdit');

  FFindBar := THwpFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FOutline := THwpOutline.Create(Self);
  FOutline.Visible := False;
  FOutline.Align := alLeft;
  FPalette := TColorPalette.Create(Self);
  FPalette.OnPick := ColorPick;
  FPalette.OnMore := ColorMore;
  FPicker := TTablePicker.Create(Self);
  FPicker.OnPick := TablePick;
  FPicker.OnMore := TableAsk;
end;

destructor THwpCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function THwpCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Hw' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function THwpCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function THwpCommands.GetView: THwpView;
begin
  Result := nil;
  if FPage <> nil then
    Result := THwpPage(FPage).View;
end;

function THwpCommands.GetEditor: THwpEditor;
begin
  Result := nil;
  if View <> nil then
    Result := View.Editor;
end;

procedure THwpCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
  ZoomReset: TMenuItem);
begin
  FRibbon := Ribbon;
  EditMenu.Add(NewItem('-', scNone, nil, Self));
  Add(EditMenu, 'Find', '찾기와 바꾸기...', FindClick, 0, scCtrl + Ord('F'));
  ViewMenu.Add(NewItem('-', scNone, nil, Self));
  Add(ViewMenu, 'Outline', '개요', OutlineClick);
  Add(ViewMenu, 'PageWidth', '폭 맞춤', WidthClick);
  Ribbon.BeginTools('hwp');
  Ribbon.BeginPage('홈');
  Ribbon.AddLarge('Paste', Items['Paste']);
  Ribbon.AddGap;
  Ribbon.AddTool('Cut', Items['Cut']);
  Ribbon.AddRow;
  Ribbon.AddTool('Copy', Items['Copy']);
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
  Ribbon.AddTool('AlignJustify', Items['AlignJustify']);
  Ribbon.AddTool('AlignLeft', Items['AlignLeft']);
  Ribbon.AddTool('AlignCenter', Items['AlignCenter']);
  Ribbon.AddTool('AlignRight', Items['AlignRight']);
  Ribbon.AddTool('Shading', Items['ParaColor']);
  Ribbon.AddGap;
  Ribbon.AddList('None', FStyleMenu, 142);
  Ribbon.AddRow;
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.BeginPage('입력');
  Ribbon.AddLarge('Table', Items['NewTable']);
  Ribbon.AddLarge('Picture', Items['Picture']);
  Ribbon.AddLarge('Shapes', FShapeMenu);
  Ribbon.AddLarge('Formula', Items['Equation']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Note', Items['Footnote']);
  Ribbon.AddLarge('Quote', Items['Endnote']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Link', Items['Link']);
  Ribbon.BeginPage('쪽');
  Ribbon.AddLarge('PageSize', FPaperMenu);
  Ribbon.AddLarge('Orientation', FOrientMenu);
  Ribbon.AddLarge('Margins', FMarginMenu);
  Ribbon.AddLarge('Columns', FColumnMenu);
  Ribbon.AddLarge('PageBreak', FBreakMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Header', Items['Header']);
  Ribbon.AddLarge('Footer', Items['Footer']);
  Ribbon.AddLarge('PageNumber', FNumberMenu);
  Ribbon.BeginPage('표');
  Ribbon.AddLarge('Table', Items['NewTable']);
  Ribbon.AddGap;
  Ribbon.AddTool('RowAbove', Items['RowAbove']);
  Ribbon.AddTool('ColumnLeft', Items['ColumnLeft']);
  Ribbon.AddTool('RowDelete', Items['RowDelete']);
  Ribbon.AddTool('TableDelete', Items['TableDelete']);
  Ribbon.AddRow;
  Ribbon.AddTool('RowBelow', Items['RowBelow']);
  Ribbon.AddTool('ColumnRight', Items['ColumnRight']);
  Ribbon.AddTool('ColumnDelete', Items['ColumnDelete']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Merge', Items['MergeCells']);
  Ribbon.AddLarge('SplitCells', Items['SplitCells']);
  Ribbon.AddLarge('PageWidth', Items['EvenColumns']);
  Ribbon.AddLarge('RepeatHeader', Items['RepeatHeader']);
  Ribbon.AddGap;
  Ribbon.AddTool('TextTop', Items['CellTop']);
  Ribbon.AddTool('TextMiddle', Items['CellMiddle']);
  Ribbon.AddTool('TextBottom', Items['CellBottom']);
  Ribbon.AddRow;
  Ribbon.AddChoice('Borders', FBorderMenu);
  Ribbon.AddTool('Shading', Items['CellColor']);
  Ribbon.BeginPage('개체');
  Ribbon.AddLarge('Wrap', FWrapMenu);
  Ribbon.AddLarge('Properties', Items['ObjectSize']);
  Ribbon.AddLarge('Formula', Items['EquationEdit']);
  Ribbon.BeginPage('보기');
  Ribbon.AddLarge('Outline', Items['Outline']);
  Ribbon.AddGap;
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('Fit', ZoomReset);
  Ribbon.AddLarge('PageWidth', Items['PageWidth']);
end;

procedure THwpCommands.FocusView;
begin
  if (View <> nil) and View.CanFocus then
    View.SetFocus;
end;

procedure THwpCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
begin
  if (APage <> nil) and not (APage is THwpPage) then
    APage := nil;
  FPage := APage;
  FFormatMenu.Visible := APage <> nil;
  FInsertMenu.Visible := APage <> nil;
  FPageMenu.Visible := APage <> nil;
  FTableMenu.Visible := APage <> nil;
  FObjectMenu.Visible := APage <> nil;
  Items['Find'].Visible := APage <> nil;
  Items['Outline'].Visible := APage <> nil;
  Items['PageWidth'].Visible := APage <> nil;
  Items['Outline'].Checked := FShowsOutline;
  FPalette.Close;
  FPicker.Visible := False;
  if FFindBar.Visible and (FFindBar.View <> View) then
    if View = nil then
      FFindBar.Close
    else
      FFindBar.View := View;
  FOutline.Visible := FShowsOutline and (View <> nil);
  FOutline.ShowView(View);
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    Item.Enabled := APage <> nil;
  end;
  if View = nil then
  begin
    { Another one may be made in the same place. }
    FStylesOf := nil;
    FCountedOf := nil;
    Exit;
  end;
  View.PopupMenu := FPopup;
  View.OnOpenObject := ObjectOpen;
  ShowLook;
  ShowPageDef;
  if View.ReadOnly then
    { A document that is only for reading }
    for I := 0 to FItems.Count - 1 do
      if (Pos(';' + FItems.Names[I] + ';', ';Copy;Find;Outline;PageWidth;') = 0) then
        TMenuItem(FItems.Objects[I]).Enabled := False;
end;

{ What the letters at the caret look like }
procedure THwpCommands.ShowLook;
var
  Look: THwpLook;
  Para: THwpParaLook;
  Cells: THwpCellRange;
  Name: string;
  Script: THwpScript;
  Index, I, Wrap: Integer;
  InTable, HasLink, HasObject: Boolean;
  Shown: THwpObject;

  procedure Enable(const Names: array of string; Value: Boolean);
  var
    J: Integer;
  begin
    for J := 0 to High(Names) do
    begin
      Items[Names[J]].Enabled := Value;
      if FItems.IndexOfName('Popup' + Names[J]) >= 0 then
        { It would only be in the way elsewhere. }
        Items['Popup' + Names[J]].Visible := Value;
    end;
  end;

begin
  Look := Editor.CaretLook;
  Para := Editor.CaretParaLook;
  Items['Bold'].Checked := Look.Bold;
  Items['Italic'].Checked := Look.Italic;
  Items['Underline'].Checked := Look.Underline <> 0;
  Items['Strike'].Checked := Look.Strike;
  Items['Superscript'].Checked := Look.Superscript;
  Items['Subscript'].Checked := Look.Subscript;
  Items['Bullets'].Checked := Para.Head = hhBullet;
  Items['Numbers'].Checked := Para.Head = hhNumber;
  Items['AlignJustify'].Checked := Para.Align = haJustify;
  Items['AlignLeft'].Checked := Para.Align = haLeft;
  Items['AlignCenter'].Checked := Para.Align = haCenter;
  Items['AlignRight'].Checked := Para.Align = haRight;
  Items['AlignSpread'].Checked := Para.Align in [haDistribute, haSplit];
  for I := 0 to High(LineSpaces) do
    Items['Space' + IntToStr(I)].Checked := (Para.SpacingKind = hsPercent) and
      (Para.SpacingValue = LineSpaces[I]);
  { The letter before the caret tells which of the fonts is meant. }
  Script := 0;
  Index := Editor.Caret.Index;
  if (Index > 0) and (Index <= Length(Editor.Caret.Para.Text)) and
    (Editor.Caret.Para.Text[Index] > ' ') then
    Script := HwpScriptOf(Ord(Editor.Caret.Para.Text[Index]));
  for I := 0 to High(Ratios) do
    Items['Ratio' + IntToStr(I)].Checked := Look.Ratios[Script] = Ratios[I];
  for I := 0 to High(Tracks) do
    Items['LetterSpacing' + IntToStr(I)].Checked := Look.Spacings[Script] = Tracks[I];
  Name := View.Document.FontName(Script, Look.Fonts[Script]);
  FFontMenu.Hint := Name;
  for I := 0 to FFontMenu.Count - 1 do
    FFontMenu[I].Checked := SameText(FFontMenu[I].Caption, Name);
  FSizeMenu.Hint := Format('%g', [Look.Height / 100]);
  for I := 0 to FSizeMenu.Count - 1 do
    FSizeMenu[I].Checked := FSizeMenu[I].Tag = Look.Height;
  ShowStyles(Editor.Caret.Para.Style);
  FRibbon.SetColor('TextColor', TColor(Look.Color and $FFFFFF));
  if Look.ShadeColor = NoHwpColor then
    FRibbon.SetColor('MarkColor', clWhite)
  else
    FRibbon.SetColor('MarkColor', TColor(Look.ShadeColor and $FFFFFF));

  HasLink := Editor.LinkAt(Editor.Caret) <> '';
  Items['Unlink'].Enabled := HasLink;
  Items['PopupUnlink'].Visible := HasLink;
  Items['Cut'].Enabled := Editor.HasSelection;
  Items['Copy'].Enabled := Editor.HasSelection;
  Cells := Editor.SelectedCells;
  InTable := Cells.IsGiven;
  Enable(['RowAbove', 'RowBelow', 'ColumnLeft', 'ColumnRight', 'RowDelete', 'ColumnDelete',
    'SplitCells', 'EvenColumns', 'EvenRows', 'TableDelete', 'RepeatHeader', 'Borders',
    'CellColor', 'CellTop', 'CellMiddle', 'CellBottom', 'TableSelect'], InTable);
  Enable(['MergeCells'], InTable and Cells.IsWide);
  Items['RepeatHeader'].Checked := InTable and
    (Cells.Table.CellAt(Cells.Top, Cells.Left) <> nil) and
    (Cells.Table.CellAt(Cells.Top, Cells.Left).Flags and 4 <> 0);
  Shown := Editor.SelectedObject;
  HasObject := Shown <> nil;
  Items['Wrap'].Enabled := HasObject;
  Enable(['ObjectSize'], Shown is THwpShape);
  Enable(['EquationEdit'], Shown is THwpEquation);
  Wrap := -1;
  if HasObject then
    if Shown.IsLetter then
      Wrap := 0
    else
      Wrap := 1 + Ord(Shown.Wrap);
  for I := 0 to High(WrapNames) do
    Items['Wrap' + IntToStr(I)].Checked := Wrap = I;
end;

function THwpCommands.Section: Integer;
begin
  Result := Editor.SectionOf(Editor.Caret.Para);
end;

function THwpCommands.PageDef: THwpPageDef;
begin
  Result := Default(THwpPageDef);
  if View.Document.Sections[Section].Def <> nil then
    Result := View.Document.Sections[Section].Def.Page;
end;

function Millimeters(Value: Double): Integer;
begin
  Result := Round(Value * UnitsPerMm);
end;

{ The size of the paper and so on, for the section with the caret }
procedure THwpCommands.ShowPageDef;
var
  Page: THwpPageDef;
  I, Columns, Where: Integer;
  InBody: Boolean;

  function Near(Value: Integer; Wanted: Double): Boolean;
  begin
    Result := Abs(Value - Wanted * UnitsPerMm) < 150;
  end;

begin
  Page := PageDef;
  for I := 0 to High(Margins) do
    FMarginMenu[I].Checked := Near(Page.Left, Margins[I, 0]) and Near(Page.Right, Margins[I, 1])
      and Near(Page.Top, Margins[I, 2]) and Near(Page.Bottom, Margins[I, 3]);
  Items['Portrait'].Checked := not Page.Landscape;
  Items['Landscape'].Checked := Page.Landscape;
  for I := 0 to High(Papers) do
    FPaperMenu[I].Checked := Near(Min(Page.Width, Page.Height), Papers[I, 0] / 10) and
      Near(Max(Page.Width, Page.Height), Papers[I, 1] / 10);
  Columns := Editor.ColumnCount(Section);
  for I := 1 to 3 do
    Items['Columns' + IntToStr(I)].Checked := Columns = I;
  Where := Editor.PageNumberPlace;
  for I := 0 to FNumberMenu.Count - 1 do
    FNumberMenu[I].Checked := (FNumberMenu[I].Caption <> '-') and (FNumberMenu[I].Tag = Where);
  Items['CloseHeader'].Enabled := View.InHeader;
  { A page cannot end inside of a table or a header. }
  InBody := Editor.Caret.Para.List.Owner = nil;
  Items['BreakPage'].Enabled := InBody;
  Items['BreakColumn'].Enabled := InBody;
  InBody := not (Editor.Caret.Para.List.Owner is THwpText);
  Items['Footnote'].Enabled := InBody;
  Items['Endnote'].Enabled := InBody;
end;

procedure THwpCommands.ShowStyles(Current: Integer);
var
  I: Integer;
  Item: TMenuItem;
begin
  if (FStylesOf <> View.Document) or (FStyleMenu.Count = 0) then
  begin
    FStylesOf := View.Document;
    FStyleMenu.Clear;
    for I := 0 to High(View.Document.Styles) do
    begin
      { Styles for letters are the few with another kind. }
      if View.Document.Styles[I].Kind and 1 = 1 then Continue;
      Item := NewItem(StringReplace(View.Document.Styles[I].Name, '&', '&&', [rfReplaceAll]),
        scNone, StyleClick, FStyleMenu);
      Item.Tag := I;
      Item.RadioItem := True;
      FStyleMenu.Add(Item);
    end;
  end;
  FStyleMenu.Hint := '';
  if (Current >= 0) and (Current < Length(View.Document.Styles)) then
    FStyleMenu.Hint := View.Document.Styles[Current].Name;
  for I := 0 to FStyleMenu.Count - 1 do
    FStyleMenu[I].Checked := FStyleMenu[I].Tag = Current;
end;

function THwpCommands.CountText: string;
var
  Paras: THwpParas;
  Para: THwpPara;
  Unit_: WideChar;
  Words, Letters: Integer;
  InWord: Boolean;
begin
  if (FCountedOf <> View.Document) or (FCountedVersion <> Editor.Version) then
  begin
    FCountedOf := View.Document;
    FCountedVersion := Editor.Version;
    Words := 0;
    Letters := 0;
    Paras := Editor.AllParas;
    for Para in Paras do
    begin
      InWord := False;
      for Unit_ in UTF8Decode(Para.PlainText) do
        if Unit_ <= ' ' then
        begin
          InWord := False;
          Inc(Letters, Ord(Unit_ = ' '));
        end
        else
        begin
          Inc(Words, Ord(not InWord));
          InWord := True;
          Inc(Letters);
        end;
    end;
    FCountText := Format('낱말 %d개 · 글자 %d개', [Words, Letters]);
  end;
  Result := Format('%d/%d쪽 · %s', [View.CurrentPage + 1, View.PageCount, FCountText]);
end;

procedure THwpCommands.Print;
var
  I: Integer;
  Size: Double;
  Paper: TPoint;
begin
  if View = nil then Exit;
  Printer.Title := ChangeFileExt(FPage.Title, '');
  Printer.ShowDialog := True;
  Paper := View.PageSize(0);
  if Paper.X > Paper.Y then
    Printer.Orientation := poLandscape
  else
    Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    for I := 0 to View.PageCount - 1 do
    begin
      if I > 0 then
        Printer.NewPage;
      Paper := View.PageSize(I);
      { As large as it is, in the middle of the paper. A larger page is made to fit. What
        printers leave free at the edges is within the margins of most documents. }
      Size := Printer.PixelsPerInch / 96;
      if (Paper.X * Size > Printer.PageWidth * 1.08) or
        (Paper.Y * Size > Printer.PageHeight * 1.08) then
        Size := Min(Printer.PageWidth / Paper.X, Printer.PageHeight / Paper.Y);
      View.DrawPage(Printer.Canvas, I, (Printer.PageWidth - Paper.X * Size) / 2,
        (Printer.PageHeight - Paper.Y * Size) / 2, Size);
    end;
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

{ Commands }

procedure THwpCommands.ClipClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.CutToClipboard;
    1: View.CopyToClipboard;
    2: View.PasteFromClipboard;
    3: View.PastePlain;
  end;
  FocusView;
end;

procedure THwpCommands.FontClick(Sender: TObject);
const
  Kinds: array[0..3] of THwpLookKind = (hlBold, hlItalic, hlUnderline, hlStrike);
var
  IsOn: Boolean;
  Tag: Integer;
begin
  if View = nil then Exit;
  IsOn := TMenuItem(Sender).Checked;
  Tag := TMenuItem(Sender).Tag;
  case Tag of
    0..3: Editor.FormatText(Kinds[Tag], Ord(not IsOn));
    4, 5: Editor.FormatText(hlVertical, Ord(not IsOn) * (9 - 2 * Tag));
  else
    Editor.FormatText(hlPlain, 0);
  end;
  FocusView;
end;

procedure THwpCommands.FontNameClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.FormatText(hlFont, 0, FontNames[TMenuItem(Sender).Tag]);
  FocusView;
end;

procedure THwpCommands.SetFontSize(Size: Integer);
begin
  Editor.FormatText(hlSize, EnsureRange(Size, 100, 409600));
end;

procedure THwpCommands.FontSizeClick(Sender: TObject);
var
  Now: Integer;
  Text: string;
  Size: Double;
begin
  if View = nil then Exit;
  Now := Editor.CaretLook.Height;
  case TMenuItem(Sender).Tag of
    { By a point, as in Hangul }
    1: SetFontSize((Now div 100 + 1) * 100);
    2: SetFontSize(((Now + 99) div 100 - 1) * 100);
    3:
      begin
        Text := Format('%g', [Now / 100]);
        if AskText('글자 크기', '1부터 4096 사이의 포인트로 적습니다', '', Text) and
          TryStrToFloat(Trim(Text), Size) and (Size >= 1) and (Size <= 4096) then
          SetFontSize(Round(Size * 100));
      end;
  else
    SetFontSize(TMenuItem(Sender).Tag);
  end;
  FocusView;
end;

procedure THwpCommands.RatioClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.FormatText(hlRatio, Ratios[TMenuItem(Sender).Tag]);
  FocusView;
end;

procedure THwpCommands.TrackClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.FormatText(hlSpacing, Tracks[TMenuItem(Sender).Tag]);
  FocusView;
end;

procedure THwpCommands.StyleClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.SetStyle(TMenuItem(Sender).Tag);
  FocusView;
end;

procedure THwpCommands.BelowTool(Item: TMenuItem; out X, Y: Integer);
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

{ Red in the highest byte }
function THwpCommands.PaletteColor(Index: Integer): LongWord;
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
  Rgb := ThemeColors[Index mod 10];
  if Index < 10 then
    Exit(Rgb);
  Amount := PaletteTints[Min(Index mod 10, 3), Index div 10 - 1];
  Result := Channel(16) or Channel(8) or Channel(0);
end;

procedure THwpCommands.ColorClick(Sender: TObject);
const
  Sources: array[0..3] of string = ('TextColor', 'Highlight', 'ParaColor', 'CellColor');
  Nones: array[0..3] of string = ('검정', '배경색 없음', '배경색 없음', '배경색 없음');
var
  Rgbs: TPaletteColors;
  I, X, Y: Integer;
begin
  if View = nil then Exit;
  SetLength(Rgbs, 60 + Length(UsualColors));
  for I := 0 to High(Rgbs) do
    Rgbs[I] := PaletteColor(I);
  BelowTool(TMenuItem(Sender), X, Y);
  FPicker.Visible := False;
  FPalette.Open(Rgbs, Sources[TMenuItem(Sender).Tag], Nones[TMenuItem(Sender).Tag], X, Y);
end;

procedure THwpCommands.GiveColor(Color: THwpColor);
var
  Source: string;
begin
  if View = nil then Exit;
  Source := FPalette.Source;
  FPalette.Close;
  if Source = 'TextColor' then
  begin
    if Color = NoHwpColor then
      Color := 0;
    Editor.FormatText(hlColor, Color);
  end
  else if Source = 'Highlight' then
    Editor.FormatText(hlShade, Color)
  else if Source = 'ParaColor' then
    Editor.FormatParas(hpFill, Color)
  else
    Editor.SetCellColor(Color);
  FocusView;
end;

procedure THwpCommands.ColorPick(Sender: TObject; Index: Integer);
begin
  if Index < 0 then
    GiveColor(NoHwpColor)
  else
    { The file has blue in the highest byte, as the program has. }
    GiveColor(THwpColor(RgbToColor(PaletteColor(Index))));
end;

procedure THwpCommands.ColorMore(Sender: TObject);
begin
  if (View = nil) or not FColors.Execute then Exit;
  GiveColor(THwpColor(ColorToRGB(FColors.Color)));
end;

procedure THwpCommands.ParaClick(Sender: TObject);
const
  Kinds: array[0..1] of THwpHead = (hhBullet, hhNumber);
var
  Tag: Integer;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  if Tag <= 1 then
    if TMenuItem(Sender).Checked then
      Editor.SetList(hhNone)
    else
      Editor.SetList(Kinds[Tag])
  else if Editor.CaretParaLook.Head <> hhNone then
    Editor.ChangeLevel(2 * Tag - 5)
  else
    Editor.FormatParas(hpLeft, Editor.CaretParaLook.Left + (2 * Tag - 5) * IndentStep);
  FocusView;
end;

procedure THwpCommands.AlignClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.FormatParas(hpAlign, TMenuItem(Sender).Tag);
  FocusView;
end;

procedure THwpCommands.SpaceClick(Sender: TObject);
var
  Tag, Value: Integer;
  Text: string;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  case Tag of
    { The same command takes it away again. }
    10: Editor.FormatParas(hpBefore, ParaSpace * Ord(Editor.CaretParaLook.Before = 0));
    11: Editor.FormatParas(hpAfter, ParaSpace * Ord(Editor.CaretParaLook.After = 0));
    12:
      begin
        Text := '160';
        if Editor.CaretParaLook.SpacingKind = hsPercent then
          Text := IntToStr(Editor.CaretParaLook.SpacingValue);
        if AskText('줄 간격', '50부터 500 사이의 퍼센트로 적습니다', '', Text) and
          TryStrToInt(Trim(StringReplace(Text, '%', '', [])), Value) and (Value >= 50) and
          (Value <= 500) then
          Editor.FormatParas(hpSpacing, Value);
      end;
  else
    Editor.FormatParas(hpSpacing, LineSpaces[Tag]);
  end;
  FocusView;
end;

procedure THwpCommands.BreakClick(Sender: TObject);
const
  Kinds: array[0..2] of string = ('page', 'column', 'line');
begin
  if View = nil then Exit;
  Editor.InsertBreak(Kinds[TMenuItem(Sender).Tag]);
  View.ShowCaret;
  FocusView;
end;

procedure THwpCommands.PictureClick(Sender: TObject);
var
  Dialog: TOpenDialog;
begin
  if View = nil then Exit;
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := '그림|*.png;*.jpg;*.jpeg;*.bmp';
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

procedure THwpCommands.ShapeClick(Sender: TObject);
const
  Kinds: array[0..3] of THwpDrawingKind = (hdRect, hdRect, hdEllipse, hdLine);
begin
  if View = nil then Exit;
  Editor.InsertShape(Kinds[TMenuItem(Sender).Tag], TMenuItem(Sender).Tag = 0, 14173, 5669);
  View.ShowCaret;
  FocusView;
end;

procedure THwpCommands.ObjectOpen(Sender: TObject; Control: THwpObject);
begin
  if Control is THwpEquation then
    EquationClick(Items['EquationEdit']);
end;

procedure THwpCommands.EquationClick(Sender: TObject);
var
  Equation: THwpEquation;
  Script: string;
begin
  if View = nil then Exit;
  Equation := nil;
  Script := '';
  if (TMenuItem(Sender).Tag = 1) and (Editor.SelectedObject is THwpEquation) then
  begin
    Equation := THwpEquation(Editor.SelectedObject);
    { It is asked for in one line, where a line break of the file is a space. }
    Script := StringReplace(StringReplace(Equation.Script, #13, '', [rfReplaceAll]), #10, ' ',
      [rfReplaceAll]);
  end;
  if AskText('수식', '한글의 수식 스크립트로 적습니다', '{a+b} over 2', Script) then
    View.SetEquation(Equation, Trim(Script));
  FocusView;
end;

procedure THwpCommands.NoteClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.InsertNote(TMenuItem(Sender).Tag = 1);
  View.ShowCaret;
  FocusView;
end;

procedure THwpCommands.LinkClick(Sender: TObject);
var
  Link: string;
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 1 then
    Editor.RemoveLink
  else
  begin
    Link := Editor.LinkAt(Editor.Caret);
    if AskText('하이퍼링크', '웹 주소(http, https)나 메일 주소(mailto)를 적습니다', 'https://', Link) then
    begin
      Link := Trim(Link);
      if (Link <> '') and (Pos(':', Link) = 0) then
        Link := 'https://' + Link;
      if Link <> '' then
        Editor.SetLink(Link);
    end;
  end;
  FocusView;
end;

procedure THwpCommands.HeaderClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag <= 1 then
    View.EditHeader(TMenuItem(Sender).Tag = 0)
  else
    View.CloseHeader;
  FocusView;
end;

procedure THwpCommands.NumberClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 100 then
    Editor.InsertPageNumber
  else
    Editor.SetPageNumbers(TMenuItem(Sender).Tag);
  FocusView;
end;

procedure THwpCommands.MarginClick(Sender: TObject);
var
  Page: THwpPageDef;
  I: Integer;
  Values: array[0..5] of Double;
  Text: string;
  Parts: TStringList;
begin
  if View = nil then Exit;
  Page := PageDef;
  if TMenuItem(Sender).Tag < 100 then
    for I := 0 to 5 do
      Values[I] := Margins[TMenuItem(Sender).Tag, I]
  else
  begin
    Text := Format('%.1f, %.1f, %.1f, %.1f, %.1f, %.1f', [Page.Left / UnitsPerMm, Page.Right /
      UnitsPerMm, Page.Top / UnitsPerMm, Page.Bottom / UnitsPerMm, Page.Header / UnitsPerMm,
      Page.Footer / UnitsPerMm]);
    if not AskText('용지 여백', '왼쪽, 오른쪽, 위쪽, 아래쪽, 머리말, 꼬리말을 밀리미터로 적습니다',
      '30, 30, 20, 15, 15, 15', Text) then Exit;
    Parts := TStringList.Create;
    try
      Parts.StrictDelimiter := True;
      Parts.Delimiter := ',';
      Parts.DelimitedText := Text;
      for I := 0 to 5 do
        if (Parts.Count <> 6) or not TryStrToFloat(Trim(Parts[I]), Values[I]) or
          (Values[I] < 0) or (Values[I] > 500) then
        begin
          MessageDlg('0부터 500 사이의 숫자 여섯 개를 쉼표로 나누어 적어 주세요.', mtInformation, [mbOK], 0);
          Exit;
        end;
    finally
      Parts.Free;
    end;
    if (Millimeters(Values[0] + Values[1] + 10) > Page.PaperWidth) or
      (Millimeters(Values[2] + Values[3] + Values[4] + Values[5] + 10) > Page.PaperHeight) then
    begin
      MessageDlg('여백이 너무 커서 글이 들어갈 자리가 없습니다.', mtInformation, [mbOK], 0);
      Exit;
    end;
  end;
  Page.Left := Millimeters(Values[0]);
  Page.Right := Millimeters(Values[1]);
  Page.Top := Millimeters(Values[2]);
  Page.Bottom := Millimeters(Values[3]);
  Page.Header := Millimeters(Values[4]);
  Page.Footer := Millimeters(Values[5]);
  Editor.SetPage(Section, Page);
  FocusView;
end;

procedure THwpCommands.OrientClick(Sender: TObject);
var
  Page: THwpPageDef;
begin
  if (View = nil) or TMenuItem(Sender).Checked then Exit;
  Page := PageDef;
  { The file keeps the size of the paper as it stands, and says that it lies. }
  Page.Attr := Page.Attr and not 1 or LongWord(TMenuItem(Sender).Tag);
  Editor.SetPage(Section, Page);
  FocusView;
end;

procedure THwpCommands.PaperClick(Sender: TObject);
var
  Page: THwpPageDef;
begin
  if View = nil then Exit;
  Page := PageDef;
  Page.Width := Millimeters(Papers[TMenuItem(Sender).Tag, 0] / 10);
  Page.Height := Millimeters(Papers[TMenuItem(Sender).Tag, 1] / 10);
  Editor.SetPage(Section, Page);
  FocusView;
end;

procedure THwpCommands.ColumnClick(Sender: TObject);
begin
  if View = nil then Exit;
  Editor.SetColumns(Section, TMenuItem(Sender).Tag, Millimeters(8));
  FocusView;
end;

procedure THwpCommands.TableNewClick(Sender: TObject);
var
  X, Y: Integer;
begin
  if View = nil then Exit;
  FPalette.Close;
  BelowTool(TMenuItem(Sender), X, Y);
  FPicker.Open(X, Y);
end;

procedure THwpCommands.TablePick(Sender: TObject; Rows, Cols: Integer);
begin
  if View = nil then Exit;
  Editor.InsertTable(Rows, Cols);
  View.ShowCaret;
  FocusView;
end;

procedure THwpCommands.TableAsk(Sender: TObject);
var
  Rows, Cols: Integer;
begin
  Rows := 5;
  Cols := 4;
  if AskSize('표', Rows, Cols, 500, 63) then
    TablePick(Sender, Rows, Cols);
end;

procedure THwpCommands.TableClick(Sender: TObject);
var
  Tag, Rows, Cols: Integer;
begin
  if (View = nil) or not Editor.SelectedCells.IsGiven then Exit;
  Tag := TMenuItem(Sender).Tag;
  case Tag of
    0, 1: Editor.InsertRow(Tag = 1);
    2, 3: Editor.InsertColumn(Tag = 3);
    4: Editor.DeleteRows;
    5: Editor.DeleteColumns;
    6: Editor.DeleteTable;
    7: Editor.MergeCells;
    8:
      begin
        Rows := 1;
        Cols := 2;
        if AskSize('셀 나누기', Rows, Cols, 20, 20) then
          Editor.SplitCells(Rows, Cols);
      end;
    9: Editor.EvenColumns;
    10: Editor.EvenRows;
    11: Editor.SetHeaderRow(not TMenuItem(Sender).Checked);
    12..14: Editor.SetCellAlign(Tag - 12);
  else
    Editor.SelectObject(Editor.SelectedCells.Table);
  end;
  FocusView;
end;

procedure THwpCommands.BorderClick(Sender: TObject);
begin
  if View = nil then Exit;
  { 0.12 millimeters, as new tables have them }
  Editor.SetBorders(THwpSides(TMenuItem(Sender).Tag), 1, 1, 0);
  FocusView;
end;

procedure THwpCommands.WrapClick(Sender: TObject);
begin
  if (View = nil) or (Editor.SelectedObject = nil) then Exit;
  Editor.SetWrap(Editor.SelectedObject, TMenuItem(Sender).Tag);
  FocusView;
end;

procedure THwpCommands.ObjectSizeClick(Sender: TObject);
var
  Text: string;
  At: Integer;
  Wide, Tall: Double;
  Shown: THwpObject;
begin
  if (View = nil) or not (Editor.SelectedObject is THwpShape) then Exit;
  Shown := Editor.SelectedObject;
  Text := Format('%.1f, %.1f', [Shown.Width / UnitsPerMm, Shown.Height / UnitsPerMm]);
  if AskText('크기', '너비와 높이를 밀리미터로, 쉼표로 나누어 적습니다', '', Text) then
  begin
    At := Pos(',', Text);
    if TryStrToFloat(Trim(Copy(Text, 1, At - 1)), Wide) and
      TryStrToFloat(Trim(Copy(Text, At + 1, MaxInt)), Tall) and (Wide >= 1) and (Tall >= 1) and
      (Wide <= 1000) and (Tall <= 1000) then
      Editor.ResizeObject(Shown, Millimeters(Wide), Millimeters(Tall))
    else
      MessageDlg('1부터 1000 사이의 숫자 두 개를 쉼표로 나누어 적어 주세요.', mtInformation, [mbOK], 0);
  end;
  FocusView;
end;

procedure THwpCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure THwpCommands.OutlineClick(Sender: TObject);
begin
  FShowsOutline := not FShowsOutline;
  if Assigned(FOnShow) then
    FOnShow(Self);
  FocusView;
end;

procedure THwpCommands.WidthClick(Sender: TObject);
begin
  if View <> nil then
    View.ZoomToWidth;
  FocusView;
end;

{ TOfficeHwp }

constructor TOfficeHwp.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := THwpCommands(AddFormat(THwpCommands));
end;

function TOfficeHwp.GetView: THwpView;
begin
  Result := FTools.View;
end;

end.
