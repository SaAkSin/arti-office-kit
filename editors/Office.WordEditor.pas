{ What the window has for a Word document: its menus and tools, the row for searching, the outline
  and the field where the size of a new table is shown }
unit Office.WordEditor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus, Vcl.VectorGraphics,
  Office.Ui, Office.Word.Types, Office.Word.Document, Office.Word.Lines, Office.Word.Tables,
  Office.WordView, Office.Editor, Office.Chrome, Office.Panels, Office.TablePicker;

type
  TWordOutline = class(THeadingPanel)
  private
    FView: TWordView;
  protected
    function ListHeadings: Boolean; override;
    procedure GoToHeading(Place: Integer); override;
  public
    procedure ShowView(AView: TWordView);
  end;

  { Searching and replacing in the text of the page }
  TWordFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  end;

  { A Word document }
  TWordPage = class(TDocumentPage)
  private
    FView: TWordView;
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
    function LossesIn(const AFileName: string): string; override;
    function LossQuestion(const AFileName, Losses: string): string; override;
    procedure AgreeToLosses(const AFileName: string); override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    property View: TWordView read FView;
  end;

  { The menus "서식", "삽입", "레이아웃", "표" and "검토". They work on the document in front. }
  TWordCommands = class(TOfficeCommands)
  private
    FExportHwpItem: TMenuItem;
    FBorderMenu, FBreakMenu, FColumnMenu, FFontMenu, FFormatMenu, FHeaderMenu, FInsertMenu,
      FLayoutMenu, FMarginMenu, FNumberMenu, FOrientMenu, FPaperMenu, FReviewMenu, FSizeMenu,
      FSpaceMenu, FStyleMenu, FTableMenu: TMenuItem;
    FColors: TColorDialog;
    FFindBar: TWordFindBar;
    FItems: TStringList;
    FOutline: TWordOutline;
    FPage: TDocumentPage;
    FPalette: TColorPalette;
    FPicker: TTablePicker;
    FPopup: TPopupMenu;
    FRibbon: TRibbon;
    FShowsOutline: Boolean;
    { The styles of the menu, and for which look of which document they were read }
    FStyleIds: TStringList;
    FStylesOf: TWordDocument;
    FStylesVersion: Int64;
    { The number of words is only counted when the text has changed. }
    FCountedOf: TWordDocument;
    FCountedVersion: Int64;
    FCountText: string;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    { Below the button of this command when that can be seen }
    procedure ExportHwpClick(Sender: TObject);
    procedure BelowTool(Item: TMenuItem; out X, Y: Integer);
    procedure FocusView;
    function GetDocument: TWordDocument;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TWordView;
    procedure GiveColor(const Rgb, Theme, Tint, Shade: string);
    { A color of the palette, with its name in the file when it belongs to the theme }
    function PaletteColor(Index: Integer; out Theme, Tint, Shade: string): LongWord;
    procedure SetFontSize(HalfPoints: Integer);
    procedure ShowLook;
    procedure ShowSection;
    procedure ShowStyles(const Current: string);
    procedure AlignClick(Sender: TObject);
    procedure BorderClick(Sender: TObject);
    procedure BreakClick(Sender: TObject);
    procedure ClipClick(Sender: TObject);
    procedure ColorClick(Sender: TObject);
    procedure ColorMore(Sender: TObject);
    procedure ColorPick(Sender: TObject; Index: Integer);
    procedure ColumnClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure FontClick(Sender: TObject);
    procedure FontNameClick(Sender: TObject);
    procedure FontSizeClick(Sender: TObject);
    procedure HeaderClick(Sender: TObject);
    procedure LinkClick(Sender: TObject);
    procedure MarginClick(Sender: TObject);
    procedure NumberClick(Sender: TObject);
    procedure OrientClick(Sender: TObject);
    procedure OutlineClick(Sender: TObject);
    procedure PaperClick(Sender: TObject);
    procedure ParaClick(Sender: TObject);
    procedure PictureClick(Sender: TObject);
    procedure ReviewClick(Sender: TObject);
    procedure SpaceClick(Sender: TObject);
    procedure StyleClick(Sender: TObject);
    procedure TableAsk(Sender: TObject);
    procedure TableClick(Sender: TObject);
    procedure TableNewClick(Sender: TObject);
    procedure TablePick(Sender: TObject; Rows, Cols: Integer);
    procedure WidthClick(Sender: TObject);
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
    property Document: TWordDocument read GetDocument;
    property FindBar: TWordFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Outline: TWordOutline read FOutline;
    property Palette: TColorPalette read FPalette;
    property Picker: TTablePicker read FPicker;
    property View: TWordView read GetView;
    { The outline was opened or closed }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
    { The document as a HWP file }
    property ExportHwpItem: TMenuItem read FExportHwpItem;
  end;

  { Word documents as a component. See TOfficeEditor. }
  TOfficeWord = class(TOfficeEditor)
  private
    FTools: TWordCommands;
    function GetView: TWordView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TWordCommands read FTools;
    { The document in front, or nil }
    property View: TWordView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Forms, Vcl.Printers, Office.Word.Styles, Office.Word.Pages,
  Office.Odt.Files, Office.Hwp.Document, Office.Hwp.FromWord, Office.HwpView, Office.Prompt;

const
  FontNames: array[0..13] of string = ('맑은 고딕', 'Apple SD Gothic Neo', '나눔고딕', '바탕', '돋움', '굴림',
    'Aptos', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Times New Roman',
    'Verdana');
  { In half points }
  FontSizes: array[0..16] of Integer = (16, 18, 20, 21, 22, 24, 28, 32, 36, 40, 44, 48, 52, 56,
    72, 96, 144);
  { The styles that every document can have, with their names in files }
  StyleNames: array[0..13] of string = ('표준', '간격 없음', '제목 1', '제목 2', '제목 3', '제목 4', '제목 5',
    '제목 6', '제목', '부제', '인용', '강한 인용', '목록 단락', '캡션');
  StyleIds: array[0..13] of string = ('Normal', 'NoSpacing', 'Heading1', 'Heading2', 'Heading3',
    'Heading4', 'Heading5', 'Heading6', 'Title', 'Subtitle', 'Quote', 'IntenseQuote',
    'ListParagraph', 'Caption');
  StyleTitles: array[0..13] of string = ('normal', 'no spacing', 'heading 1', 'heading 2',
    'heading 3', 'heading 4', 'heading 5', 'heading 6', 'title', 'subtitle', 'quote',
    'intense quote', 'list paragraph', 'caption');
  LineNames: array[0..6] of string = ('1.0', '1.15', '1.5', '1.6', '2.0', '2.5', '3.0');
  { In parts of a line, of which it has 240 }
  LineSpaces: array[0..6] of Integer = (240, 276, 360, 384, 480, 600, 720);
  { As the palette has them, and as files call them }
  ThemeColors: array[0..9] of string = ('background1', 'text1', 'background2', 'text2',
    'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6');
  MarginNames: array[0..4] of string = ('기본', '좁게', '보통', '넓게', 'Office 2003');
  { Top and bottom, and then the sides }
  Margins: array[0..4, 0..1] of Integer = ((1440, 1440), (720, 720), (1440, 1080), (1440, 2880),
    (1440, 1800));
  PaperNames: array[0..9] of string = ('A4', 'A3', 'A5', 'B4 (JIS)', 'B5 (JIS)', 'Letter',
    'Legal', 'Executive', 'Tabloid', 'Statement');
  Papers: array[0..9, 0..1] of Integer = ((11906, 16838), (16838, 23811), (8391, 11906),
    (14572, 20639), (10319, 14572), (12240, 15840), (12240, 20160), (10440, 15120),
    (15840, 24480), (7920, 12240));
  BorderNames: array[0..7] of string = ('모든 테두리', '바깥쪽 테두리', '안쪽 테두리', '위쪽 테두리', '아래쪽 테두리',
    '왼쪽 테두리', '오른쪽 테두리', '테두리 없음');
  SectionStarts: array[3..6] of string = ('nextPage', 'continuous', 'evenPage', 'oddPage');
  TwipsPerCm = 1440 / 2.54;
  { An indent, and the space before or behind a paragraph }
  IndentStep = 400;
  ParaSpace = 200;

{ TWordOutline }

procedure TWordOutline.ShowView(AView: TWordView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

function TWordOutline.ListHeadings: Boolean;
var
  Headings: TWordHeadings;
  I: Integer;
begin
  Result := FView <> nil;
  if not Result then Exit;
  Headings := FView.Document.Headings;
  for I := 0 to High(Headings) do
    AddLine(Headings[I].Text, Headings[I].Level, Headings[I].Para);
end;

procedure TWordOutline.GoToHeading(Place: Integer);
begin
  FView.CloseHeader;
  FView.Document.Select(FView.Document.Place(Place, 0), FView.Document.Place(Place, 0));
  FView.ScrollTo(FView.Document.Caret);
  if FView.CanFocus then
    FView.SetFocus;
end;

{ TWordFindBar }

function TWordFindBar.SelectedText: string;
begin
  Result := TWordView(View).Document.SelectedText;
end;

function TWordFindBar.Search(const Text: string; Backward: Boolean): Boolean;
var
  Document: TWordDocument;
  From, First, Behind: TWordPlace;
begin
  Document := TWordView(View).Document;
  { Backwards, what is selected would be found again. }
  From := Document.SelectionEnd;
  if Backward then
  begin
    From := Document.SelectionStart;
    Dec(From.Offset);
  end;
  Result := Document.FindText(Text, From, MatchCase, First, Behind, Backward);
  if not Result then Exit;
  Document.Select(First, Behind);
  TWordView(View).ShowCaret;
end;

function TWordFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := TWordView(View).Document.ReplaceAll(Text, Replacement, MatchCase);
end;

procedure TWordFindBar.ReplaceFound(const Text, Replacement: string);
var
  Selected: string;
  Document: TWordDocument;
begin
  Document := TWordView(View).Document;
  Selected := Document.SelectedText;
  if (Selected = '') or (Selected <> Text) and
    (MatchCase or not UnicodeSameText(UTF8Decode(Selected), UTF8Decode(Text))) then Exit;
  if Replacement = '' then
    Document.DeleteSelection
  else
    Document.InsertText(Replacement);
end;

{ TWordPage }

procedure TWordPage.MakeView;
begin
  FView := TWordView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OnChange := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
end;

procedure TWordPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnZoom := nil;
end;

function TWordPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TWordPage.GetModified: Boolean;
begin
  Result := FView.Document.Modified;
end;

procedure TWordPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TWordPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TWordPage.Kind: string;
begin
  Result := 'word';
end;

class function TWordPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.docx') or
    SameText(ExtractFileExt(AFileName), '.docm') or
    SameText(ExtractFileExt(AFileName), '.odt');
end;

class function TWordPage.ProblemOf(E: Exception): string;
begin
  Result := '';
  if (E is EWordFile) or (E is EOdtFile) then
    if E.Message = 'encrypted' then
      Result := '암호가 걸린 파일이라 열 수 없습니다.'
    else
      Result := '파일이 손상되었거나 이 형식의 파일이 아닙니다.';
end;

procedure TWordPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '워드 문서|*.docx|OpenDocument 문서|*.odt';
  Dialog.DefaultExt := 'docx';
  if SameText(ExtractFileExt(Name), '.odt') then
  begin
    Dialog.FilterIndex := 2;
    Dialog.DefaultExt := 'odt';
  end;
  { A file with macros keeps its kind, as Word does not open it otherwise. }
  if SameText(ExtractFileExt(Name), '.docm') then
  begin
    Dialog.Filter := '매크로가 있는 워드 문서|*.docm';
    Dialog.DefaultExt := 'docm';
  end;
end;

function TWordPage.CanUndo: Boolean;
begin
  Result := FView.Document.CanUndo;
end;

function TWordPage.CanRedo: Boolean;
begin
  Result := FView.Document.CanRedo;
end;

procedure TWordPage.Undo;
begin
  FView.Document.Undo;
  FView.ShowCaret;
end;

procedure TWordPage.Redo;
begin
  FView.Document.Redo;
  FView.ShowCaret;
end;

function TWordPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TWordPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

function TWordPage.LossesIn(const AFileName: string): string;
const
  Names: array[0..4] of string = ('changes', 'comments', 'drawings', 'equations', 'columns');
  Texts: array[0..4] of string = ('변경 내용 추적 표시', '메모', '일부 도형',
    '수식의 모양(글자는 남습니다)', '쪽 중간에서 바뀌는 용지와 머리글');
var
  Losses: TStringList;
  I: Integer;
begin
  Result := '';
  if not SameText(ExtractFileExt(AFileName), '.odt') then Exit;
  Losses := TStringList.Create;
  try
    FView.ListLosses(Losses);
    for I := 0 to High(Names) do
      if (Losses.IndexOf(Names[I]) >= 0) and (Pos(Names[I], Agreed) = 0) then
        Result := Result + #10'- ' + Texts[I];
    Result := Copy(Result, 2, MaxInt);
  finally
    Losses.Free;
  end;
end;

function TWordPage.LossQuestion(const AFileName, Losses: string): string;
begin
  Result := inherited LossQuestion(AFileName, Losses) +
    ' 모두 남기려면 워드 문서(.docx)로 저장하세요.';
end;

procedure TWordPage.AgreeToLosses(const AFileName: string);
var
  Losses: TStringList;
begin
  Losses := TStringList.Create;
  try
    FView.ListLosses(Losses);
    Agreed := Agreed + ' ' + Losses.CommaText;
  finally
    Losses.Free;
  end;
end;

{ TWordCommands }

constructor TWordCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu, AEditor.ZoomInItem,
    AEditor.ZoomOutItem, AEditor.ZoomResetItem);
  FExportHwpItem := NewItem('한글 문서로 내보내기...', scNone, ExportHwpClick, Self);
  AEditor.FileMenu.Insert(AEditor.FileMenu.IndexOf(AEditor.ExportPngItem) + 1, FExportHwpItem);
  OnShow := AEditor.PartChanged;
  FOutline.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  { These lie over the document. }
  FPalette.Parent := AEditor;
  FPicker.Parent := AEditor;
  Host := AEditor;
end;

class function TWordCommands.PageClass: TDocumentPageClass;
begin
  Result := TWordPage;
end;

class function TWordCommands.NewName: string;
begin
  Result := '워드 문서';
end;

class function TWordCommands.NewCaption: string;
begin
  Result := '새 워드 문서';
end;

class function TWordCommands.Masks: string;
begin
  Result := '*.docx;*.docm;*.odt';
end;

class function TWordCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure TWordCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(CountText);
end;

{ The pages reach to the edges, but not a panel at the left. }
function TWordCommands.Space: TRect;
begin
  Result := Rect(0, 0, 0, 0);
  if FOutline.Visible then
    Result := Rect(12, 10, 0, 0);
end;

{ The Word document stays as it is: what comes out is another document. }
procedure TWordCommands.ExportHwpClick(Sender: TObject);
var
  Made: THwpDocument;
  Losses: TStringList;
  Dialog: TSaveDialog;
begin
  if FPage = nil then Exit;
  FPage.EndEdit;
  Made := nil;
  Dialog := Host.SaveDialog;
  Losses := TStringList.Create;
  try
    try
      Made := WordToHwp(View.Document, Losses);
      if (Losses.Count > 0) and not Host.Asks('한글 문서에서는 일부 내용이 바뀌거나 빠집니다.'#10#10 +
        '- ' + StringReplace(Trim(StringReplace(Losses.Text, #13, '', [rfReplaceAll])), #10,
        #10'- ', [rfReplaceAll]) + #10#10'그래도 내보낼까요? 워드 문서는 그대로 남습니다.',
        '내보내기') then
        Exit;
      Dialog.Filter := '한글 문서|*.hwp|한글 표준 문서|*.hwpx';
      Dialog.DefaultExt := 'hwp';
      Dialog.FilterIndex := 1;
      Dialog.FileName := ChangeFileExt(FPage.Title, '');
      if not Dialog.Execute then Exit;
      SaveHwpFile(Made, Dialog.FileName);
      Host.Status := '내보냈습니다: ' + Dialog.FileName;
    finally
      Losses.Free;
      Made.Free;
    end;
  except
    on E: Exception do
      Host.ShowProblem('한글 문서로 내보내지 못했습니다.', E.Message);
  end;
end;

constructor TWordCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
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
  FStyleIds := TStringList.Create;
  FColors := Colors;
  FFormatMenu := NewMenu('서식');
  FInsertMenu := NewMenu('삽입');
  FLayoutMenu := NewMenu('레이아웃');
  FTableMenu := NewMenu('표');
  FReviewMenu := NewMenu('검토');

  FStyleMenu := Add(FFormatMenu, 'Style', '스타일', nil);
  FFontMenu := Add(FFormatMenu, 'Font', '글꼴', nil);
  for I := 0 to High(FontNames) do
    if Screen.Fonts.IndexOf(FontNames[I]) >= 0 then
      Add(FFontMenu, 'Font' + IntToStr(I), FontNames[I], FontNameClick, I).RadioItem := True;
  FSizeMenu := Add(FFormatMenu, 'Size', '글자 크기', nil);
  for I := 0 to High(FontSizes) do
    Add(FSizeMenu, 'Size' + IntToStr(I), Format('%g', [FontSizes[I] / 2]), FontSizeClick,
      FontSizes[I]).RadioItem := True;
  Add(FSizeMenu, 'SizeOther', '직접 입력...', FontSizeClick, 1002);
  Add(FFormatMenu, 'Larger', '글자 크게', FontSizeClick, 1000);
  Add(FFormatMenu, 'Smaller', '글자 작게', FontSizeClick, 1001);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bold', '굵게', FontClick, 0, scCtrl + Ord('B'));
  Add(FFormatMenu, 'Italic', '기울임꼴', FontClick, 1, scCtrl + Ord('I'));
  Add(FFormatMenu, 'Underline', '밑줄', FontClick, 2, scCtrl + Ord('U'));
  Add(FFormatMenu, 'Strike', '취소선', FontClick, 3, scCtrl + scShift + Ord('X'));
  Add(FFormatMenu, 'Superscript', '위 첨자', FontClick, 4);
  Add(FFormatMenu, 'Subscript', '아래 첨자', FontClick, 5);
  Add(FFormatMenu, 'TextColor', '글자 색...', ColorClick, 0);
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
  FSpaceMenu := Add(FFormatMenu, 'Spacing', '줄 및 단락 간격', nil);
  for I := 0 to High(LineNames) do
    Add(FSpaceMenu, 'Space' + IntToStr(I), LineNames[I], SpaceClick, I);
  Line(FSpaceMenu);
  Add(FSpaceMenu, 'SpaceBefore', '단락 앞에 공백 추가', SpaceClick, 10);
  Add(FSpaceMenu, 'SpaceAfter', '단락 뒤에 공백 추가', SpaceClick, 11);
  Add(FFormatMenu, 'ParaColor', '단락 음영...', ColorClick, 2);

  Add(FInsertMenu, 'PageBreak', '페이지 나누기 (⌘Return)', BreakClick, 0);
  Add(FInsertMenu, 'NewTable', '표 삽입...', TableNewClick);
  Add(FInsertMenu, 'Picture', '그림...', PictureClick);
  Add(FInsertMenu, 'Link', '링크...', LinkClick, 0, scCtrl + Ord('K'));
  Add(FInsertMenu, 'Unlink', '링크 제거', LinkClick, 1);
  Line(FInsertMenu);
  Add(FInsertMenu, 'Header', '머리글', HeaderClick, 0);
  Add(FInsertMenu, 'Footer', '바닥글', HeaderClick, 1);
  FHeaderMenu := Add(FInsertMenu, 'HeaderKinds', '머리글 설정', nil);
  Add(FHeaderMenu, 'TitlePage', '첫 페이지를 다르게', HeaderClick, 2);
  Add(FHeaderMenu, 'EvenOdd', '짝수와 홀수 페이지를 다르게', HeaderClick, 3);
  Add(FHeaderMenu, 'CloseHeader', '머리글과 바닥글 닫기 (Esc)', HeaderClick, 4);
  FNumberMenu := Add(FInsertMenu, 'PageNumber', '페이지 번호', nil);
  Add(FNumberMenu, 'NumberTop', '위쪽 가운데', NumberClick, 0);
  Add(FNumberMenu, 'NumberBottom', '아래쪽 가운데', NumberClick, 1);
  Add(FNumberMenu, 'NumberHere', '현재 위치', NumberClick, 2);
  Add(FNumberMenu, 'NumberAll', '전체 페이지 수', NumberClick, 3);

  FMarginMenu := Add(FLayoutMenu, 'Margins', '여백', nil);
  for I := 0 to High(MarginNames) do
    Add(FMarginMenu, 'Margin' + IntToStr(I), MarginNames[I], MarginClick, I);
  Add(FMarginMenu, 'MarginOther', '사용자 지정 여백...', MarginClick, 100);
  FOrientMenu := Add(FLayoutMenu, 'Orientation', '용지 방향', nil);
  Add(FOrientMenu, 'Portrait', '세로', OrientClick, 0);
  Add(FOrientMenu, 'Landscape', '가로', OrientClick, 1);
  FPaperMenu := Add(FLayoutMenu, 'Paper', '크기', nil);
  for I := 0 to High(PaperNames) do
    Add(FPaperMenu, 'Paper' + IntToStr(I), Format('%s (%.1f × %.1f cm)', [PaperNames[I],
      Papers[I, 0] / TwipsPerCm, Papers[I, 1] / TwipsPerCm]), PaperClick, I);
  FColumnMenu := Add(FLayoutMenu, 'Columns', '단', nil);
  for I := 1 to 3 do
    Add(FColumnMenu, 'Columns' + IntToStr(I), Format('%d단', [I]), ColumnClick, I);
  FBreakMenu := Add(FLayoutMenu, 'Breaks', '나누기', nil);
  Add(FBreakMenu, 'BreakPage', '페이지', BreakClick, 0);
  Add(FBreakMenu, 'BreakColumn', '단', BreakClick, 1);
  Add(FBreakMenu, 'BreakLine', '줄 바꿈 (⇧Return)', BreakClick, 2);
  Line(FBreakMenu);
  Add(FBreakMenu, 'BreakNext', '구역, 다음 페이지부터', BreakClick, 3);
  Add(FBreakMenu, 'BreakHere', '구역, 이어서', BreakClick, 4);
  Add(FBreakMenu, 'BreakEven', '구역, 짝수 페이지부터', BreakClick, 5);
  Add(FBreakMenu, 'BreakOdd', '구역, 홀수 페이지부터', BreakClick, 6);

  Add(FTableMenu, 'RowAbove', '위에 행 삽입', TableClick, 0);
  Add(FTableMenu, 'RowBelow', '아래에 행 삽입', TableClick, 1);
  Add(FTableMenu, 'ColumnLeft', '왼쪽에 열 삽입', TableClick, 2);
  Add(FTableMenu, 'ColumnRight', '오른쪽에 열 삽입', TableClick, 3);
  Line(FTableMenu);
  Add(FTableMenu, 'RowDelete', '행 삭제', TableClick, 4);
  Add(FTableMenu, 'ColumnDelete', '열 삭제', TableClick, 5);
  Add(FTableMenu, 'TableDelete', '표 삭제', TableClick, 6);
  Line(FTableMenu);
  Add(FTableMenu, 'MergeCells', '셀 병합', TableClick, 7);
  Add(FTableMenu, 'SplitCells', '셀 분할...', TableClick, 8);
  Add(FTableMenu, 'EvenColumns', '열 너비를 같게', TableClick, 9);
  Add(FTableMenu, 'RepeatHeader', '머리글 행 반복', TableClick, 10);
  Line(FTableMenu);
  FBorderMenu := Add(FTableMenu, 'Borders', '테두리', nil);
  for I := 0 to High(BorderNames) do
    Add(FBorderMenu, 'Border' + IntToStr(I), BorderNames[I], BorderClick, I);
  Add(FTableMenu, 'CellColor', '셀 음영...', ColorClick, 3);
  Add(FTableMenu, 'CellTop', '셀 위쪽 맞춤', TableClick, 11);
  Add(FTableMenu, 'CellMiddle', '셀 가운데 맞춤', TableClick, 12);
  Add(FTableMenu, 'CellBottom', '셀 아래쪽 맞춤', TableClick, 13);
  Line(FTableMenu);
  Add(FTableMenu, 'TableLeft', '표를 왼쪽에', TableClick, 14);
  Add(FTableMenu, 'TableCenter', '표를 가운데에', TableClick, 15);
  Add(FTableMenu, 'TableRight', '표를 오른쪽에', TableClick, 16);

  Add(FReviewMenu, 'Track', '변경 내용 추적', ReviewClick, 0, scCtrl + scShift + Ord('E'));
  Add(FReviewMenu, 'ShowChanges', '변경 내용 표시', ReviewClick, 1);
  Line(FReviewMenu);
  Add(FReviewMenu, 'Accept', '적용', ReviewClick, 2);
  Add(FReviewMenu, 'Reject', '적용 안 함', ReviewClick, 3);
  Add(FReviewMenu, 'AcceptAll', '모두 적용', ReviewClick, 4);
  Add(FReviewMenu, 'RejectAll', '모두 적용 안 함', ReviewClick, 5);

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'Cut', '잘라내기', ClipClick, 0);
  Add(FPopup.Items, 'Copy', '복사', ClipClick, 1);
  Add(FPopup.Items, 'Paste', '붙여넣기', ClipClick, 2);
  Add(FPopup.Items, 'PastePlain', '텍스트만 붙여넣기', ClipClick, 3);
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
  Repeated('Accept');
  Repeated('Reject');

  FFindBar := TWordFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FOutline := TWordOutline.Create(Self);
  FOutline.Visible := False;
  FOutline.Align := alLeft;
  FPalette := TColorPalette.Create(Self);
  FPalette.OnPick := ColorPick;
  FPalette.OnMore := ColorMore;
  FPicker := TTablePicker.Create(Self);
  FPicker.OnPick := TablePick;
  FPicker.OnMore := TableAsk;
end;

destructor TWordCommands.Destroy;
begin
  FItems.Free;
  FStyleIds.Free;
  inherited Destroy;
end;

function TWordCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Wd' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TWordCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TWordCommands.GetView: TWordView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TWordPage(FPage).View;
end;

function TWordCommands.GetDocument: TWordDocument;
begin
  Result := nil;
  if View <> nil then
    Result := View.Document;
end;

procedure TWordCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
  ZoomReset: TMenuItem);
begin
  FRibbon := Ribbon;
  EditMenu.Add(NewItem('-', scNone, nil, Self));
  Add(EditMenu, 'Find', '찾기와 바꾸기...', FindClick, 0, scCtrl + Ord('F'));
  ViewMenu.Add(NewItem('-', scNone, nil, Self));
  Add(ViewMenu, 'Outline', '개요', OutlineClick);
  Add(ViewMenu, 'PageWidth', '페이지 너비에 맞춤', WidthClick);
  Ribbon.SetColor('TextColor', clBlack);
  Ribbon.SetColor('MarkColor', clWhite);
  Ribbon.BeginTools('word');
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
  Ribbon.AddTool('AlignLeft', Items['AlignLeft']);
  Ribbon.AddTool('AlignCenter', Items['AlignCenter']);
  Ribbon.AddTool('AlignRight', Items['AlignRight']);
  Ribbon.AddTool('AlignJustify', Items['AlignJustify']);
  Ribbon.AddTool('Shading', Items['ParaColor']);
  Ribbon.AddGap;
  Ribbon.AddList('None', FStyleMenu, 142);
  Ribbon.AddRow;
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.BeginPage('삽입');
  Ribbon.AddLarge('PageBreak', Items['PageBreak']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Table', Items['NewTable']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Picture', Items['Picture']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Link', Items['Link']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Header', Items['Header']);
  Ribbon.AddLarge('Footer', Items['Footer']);
  Ribbon.AddLarge('PageNumber', FNumberMenu);
  Ribbon.AddLarge('Properties', FHeaderMenu);
  Ribbon.BeginPage('레이아웃');
  Ribbon.AddLarge('Margins', FMarginMenu);
  Ribbon.AddLarge('Orientation', FOrientMenu);
  Ribbon.AddLarge('PageSize', FPaperMenu);
  Ribbon.AddLarge('Columns', FColumnMenu);
  Ribbon.AddLarge('PageBreak', FBreakMenu);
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
  Ribbon.BeginPage('검토');
  Ribbon.AddLarge('TrackChanges', Items['Track']);
  Ribbon.AddLarge('Source', Items['ShowChanges']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Accept', Items['Accept']);
  Ribbon.AddLarge('Reject', Items['Reject']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Accept', Items['AcceptAll']);
  Ribbon.AddLarge('Reject', Items['RejectAll']);
  Ribbon.BeginPage('보기');
  Ribbon.AddLarge('Outline', Items['Outline']);
  Ribbon.AddGap;
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('Fit', ZoomReset);
  Ribbon.AddLarge('PageWidth', Items['PageWidth']);
end;

procedure TWordCommands.FocusView;
begin
  if (View <> nil) and View.CanFocus then
    View.SetFocus;
end;

procedure TWordCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
begin
  if (APage <> nil) and not (APage is TWordPage) then
    APage := nil;
  FPage := APage;
  FFormatMenu.Visible := APage <> nil;
  FInsertMenu.Visible := APage <> nil;
  FLayoutMenu.Visible := APage <> nil;
  FTableMenu.Visible := APage <> nil;
  FReviewMenu.Visible := APage <> nil;
  FExportHwpItem.Enabled := APage <> nil;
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
    Exit;
  View.PopupMenu := FPopup;
  ShowLook;
  ShowSection;
end;

{ What the letters at the caret look like }
procedure TWordCommands.ShowLook;
var
  Look: TWordRunLook;
  Para: TWordParaResult;
  Cells: TWordCellRange;
  Name, Text: string;
  I: Integer;
  InTable, HasLink, HasChanges: Boolean;

  procedure EnableTable(const Names: array of string; Value: Boolean);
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
  Look := Document.CaretLook.Look;
  Para := Document.ParaLook(Document.Story, Document.Caret.Para);
  Items['Bold'].Checked := wrBold in Look.IsOn;
  Items['Italic'].Checked := wrItalic in Look.IsOn;
  Items['Underline'].Checked := Look.HasUnderline;
  Items['Strike'].Checked := wrStrike in Look.IsOn;
  Items['Superscript'].Checked := Look.Vertical = wvSuperscript;
  Items['Subscript'].Checked := Look.Vertical = wvSubscript;
  Items['Bullets'].Checked := Document.ListKind = wlBullet;
  Items['Numbers'].Checked := Document.ListKind = wlNumber;
  Items['AlignLeft'].Checked := Para.Align <= waLeft;
  Items['AlignCenter'].Checked := Para.Align = waCenter;
  Items['AlignRight'].Checked := Para.Align = waRight;
  Items['AlignJustify'].Checked := Para.Align in [waJustify, waDistribute];
  for I := 0 to High(LineSpaces) do
    Items['Space' + IntToStr(I)].Checked := (Para.Look.LineRule = wlAuto) and
      (Para.Look.Line = LineSpaces[I]);
  { The letter before the caret tells which of the fonts is meant. }
  Name := Look.Ascii;
  Text := Copy(Document.ParaText(Document.Caret.Para), 1, Document.Caret.Offset);
  I := Length(Text);
  while (I > 1) and (Ord(Text[I]) and $C0 = $80) do
    Dec(I);
  if (Text <> '') and (Text[I] >= #$E1) and (Text[I] < #$EF) and (Text[I] <> #$E2) then
    Name := Look.EastAsia;
  { Word takes this one where nothing is said. }
  if Name = '' then
    Name := 'Times New Roman';
  FFontMenu.Hint := Name;
  for I := 0 to FFontMenu.Count - 1 do
    FFontMenu[I].Checked := SameText(FFontMenu[I].Caption, Name);
  FSizeMenu.Hint := Format('%g', [Look.Size / 2]);
  for I := 0 to FSizeMenu.Count - 1 do
    FSizeMenu[I].Checked := FSizeMenu[I].Tag = Look.Size;
  if Para.Style <> nil then
    ShowStyles(Para.Style.Id)
  else
    ShowStyles('');
  FRibbon.SetColor('TextColor', RgbToColor(StrToIntDef('$' + Look.Color, 0)));
  FRibbon.SetColor('MarkColor', clWhite);
  for I := 0 to High(HighlightNames) do
    if SameText(HighlightNames[I], Look.Highlight) then
      FRibbon.SetColor('MarkColor', RgbToColor(HighlightColors[I]));

  HasLink := Document.LinkAt(Document.Caret) <> '';
  Items['Unlink'].Enabled := HasLink;
  Items['PopupUnlink'].Visible := HasLink;
  Items['Cut'].Enabled := Document.HasSelection;
  Items['Copy'].Enabled := Document.HasSelection;
  Cells := SelectedCells(Document);
  InTable := Cells.IsGiven;
  EnableTable(['RowAbove', 'RowBelow', 'ColumnLeft', 'ColumnRight', 'RowDelete', 'ColumnDelete',
    'SplitCells', 'EvenColumns'], InTable and CanChangeCells(Cells.Table));
  EnableTable(['MergeCells'], InTable and Cells.IsWide and CanChangeCells(Cells.Table));
  EnableTable(['TableDelete', 'RepeatHeader', 'Borders', 'CellColor', 'CellTop', 'CellMiddle',
    'CellBottom', 'TableLeft', 'TableCenter', 'TableRight'], InTable);
  Items['RepeatHeader'].Checked := InTable and Cells.Table.Rows[Cells.Top].IsHeader;
  Items['Track'].Checked := Document.Track;
  Items['ShowChanges'].Checked := View.ShowsChanges;
  HasChanges := Document.HasChanges;
  Items['Accept'].Enabled := HasChanges;
  Items['Reject'].Enabled := HasChanges;
  Items['AcceptAll'].Enabled := HasChanges;
  Items['RejectAll'].Enabled := HasChanges;
  Items['PopupAccept'].Visible := HasChanges;
  Items['PopupReject'].Visible := HasChanges;
end;

{ The size of the paper and so on, for the section with the caret }
procedure TWordCommands.ShowSection;
var
  Section: TWordSection;
  I, Short, Long: Integer;
begin
  Section := Document.Sections[View.Pages[View.CurrentPage].Section];
  Short := Min(Section.Width, Section.Height);
  Long := Max(Section.Width, Section.Height);
  for I := 0 to High(Margins) do
    FMarginMenu[I].Checked := (Section.Top = Margins[I, 0]) and (Section.Bottom = Margins[I, 0])
      and (Section.Left = Margins[I, 1]) and (Section.Right = Margins[I, 1]);
  Items['Portrait'].Checked := Section.Width <= Section.Height;
  Items['Landscape'].Checked := Section.Width > Section.Height;
  for I := 0 to High(Papers) do
    FPaperMenu[I].Checked := (Abs(Short - Papers[I, 0]) < 15) and (Abs(Long - Papers[I, 1]) < 15);
  for I := 1 to 3 do
    Items['Columns' + IntToStr(I)].Checked := Max(1, Length(Section.Columns)) = I;
  Items['TitlePage'].Checked := Section.TitlePage;
  Items['EvenOdd'].Checked := Document.EvenOdd;
  Items['CloseHeader'].Enabled := View.InHeader;
  { A table of contents or a section cannot begin inside of a table or a header. }
  for I := 0 to FBreakMenu.Count - 1 do
    FBreakMenu[I].Enabled := not View.InHeader and
      ((FBreakMenu[I].Tag < 3) or not SelectedCells(Document).IsGiven);
  Items['PageBreak'].Enabled := not View.InHeader;
end;

procedure TWordCommands.ShowStyles(const Current: string);
var
  I, J: Integer;
  Style: TWordStyle;
  Item: TMenuItem;

  procedure AddStyle(const Id, Caption: string);
  begin
    Item := NewItem(StringReplace(Caption, '&', '&&', [rfReplaceAll]), scNone, StyleClick,
      FStyleMenu);
    Item.Tag := FStyleIds.Add(Id);
    Item.RadioItem := True;
    FStyleMenu.Add(Item);
  end;

begin
  if (FStylesOf <> Document) or (FStylesVersion <> Document.LookVersion) then
  begin
    FStylesOf := Document;
    FStylesVersion := Document.LookVersion;
    FStyleMenu.Clear;
    FStyleIds.Clear;
    for I := 0 to High(StyleIds) do
    begin
      { A document of another language has other names inside of the file. }
      Style := Document.Styles.FindByName(StyleTitles[I], wsParagraph);
      if Style <> nil then
        AddStyle(Style.Id, StyleNames[I])
      else if StyleIds[I] <> 'Caption' then
        AddStyle(StyleIds[I], StyleNames[I]);
    end;
    for I := 0 to Document.Styles.Count - 1 do
    begin
      Style := Document.Styles[I];
      if (Style.Kind = wsParagraph) and (Style.Quick or Style.Custom) and not Style.Hidden and
        (FStyleIds.IndexOf(Style.Id) < 0) and (Style.Name <> '') then
        AddStyle(Style.Id, Style.Name);
    end;
  end;
  FStyleMenu.Hint := Current;
  for J := 0 to FStyleMenu.Count - 1 do
    FStyleMenu[J].Checked := SameText(FStyleIds[FStyleMenu[J].Tag], Current);
  Style := Document.Styles.Find(Current);
  if Style <> nil then
    FStyleMenu.Hint := Style.Name;
end;

function TWordCommands.CountText: string;
var
  Story: TWordStory;
  Text: string;
  I, J, Words, Letters: Integer;
  InWord: Boolean;
begin
  if (FCountedOf <> Document) or (FCountedVersion <> Document.Version) then
  begin
    FCountedOf := Document;
    FCountedVersion := Document.Version;
    Words := 0;
    Letters := 0;
    Story := Document.Body;
    for I := 0 to Story.Count - 1 do
    begin
      Text := StringReplace(Story.Text(I), ObjectSign, '', [rfReplaceAll]);
      InWord := False;
      for J := 1 to Length(Text) do
        if Text[J] in [#1..' '] then
        begin
          InWord := False;
          Inc(Letters, Ord(Text[J] = ' '));
        end
        else
        begin
          Inc(Words, Ord(not InWord));
          InWord := True;
          { Not for the other bytes of a letter }
          Inc(Letters, Ord(Ord(Text[J]) and $C0 <> $80));
        end;
    end;
    FCountText := Format('낱말 %d개 · 글자 %d개', [Words, Letters]);
  end;
  Result := Format('%d/%d쪽 · %s', [View.CurrentPage + 1, View.PageCount, FCountText]);
end;

procedure TWordCommands.Print;
var
  Drawing: TVectorCanvas;
  Page: Office.Word.Pages.TWordPage;
  I: Integer;
  Size: Double;
begin
  if View = nil then Exit;
  Printer.Title := ChangeFileExt(FPage.Title, '');
  Printer.ShowDialog := True;
  Page := View.Pages[0];
  if Page.Width > Page.Height then
    Printer.Orientation := poLandscape
  else
    Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    for I := 0 to View.PageCount - 1 do
    begin
      if I > 0 then
        Printer.NewPage;
      Page := View.Pages[I];
      Drawing := TVectorCanvas.Create(Printer.Canvas);
      try
        { As large as it is, in the middle of the paper. A larger page is made to fit. What
          printers leave free at the edges is within the margins of most documents. }
        Size := Printer.PixelsPerInch / 72;
        if (Page.Width * Size > Printer.PageWidth * 1.08) or
          (Page.Height * Size > Printer.PageHeight * 1.08) then
          Size := Min(Printer.PageWidth / Page.Width, Printer.PageHeight / Page.Height);
        Drawing.Scale := Size;
        Drawing.OffsetX := (Printer.PageWidth - Page.Width * Size) / 2;
        Drawing.OffsetY := (Printer.PageHeight - Page.Height * Size) / 2;
        View.DrawPage(Drawing, I);
      finally
        Drawing.Free;
      end;
    end;
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

{ Commands }

procedure TWordCommands.ClipClick(Sender: TObject);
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

procedure TWordCommands.FontClick(Sender: TObject);
const
  Verticals: array[4..5] of string = ('superscript', 'subscript');
var
  IsOn: Boolean;
begin
  if View = nil then Exit;
  IsOn := TMenuItem(Sender).Checked;
  case TMenuItem(Sender).Tag of
    0: Document.ToggleText(wrBold);
    1: Document.ToggleText(wrItalic);
    2:
      if IsOn then
        Document.FormatText([SetProp('w:u', ['w:val', 'none'])])
      else
        Document.FormatText([SetProp('w:u', ['w:val', 'single'])]);
    3: Document.ToggleText(wrStrike);
    4, 5:
      if IsOn then
        Document.FormatText([DropProp('w:vertAlign')])
      else
        Document.FormatText([SetProp('w:vertAlign', ['w:val',
          Verticals[TMenuItem(Sender).Tag]])]);
  else
    Document.ClearFormat;
  end;
  FocusView;
end;

procedure TWordCommands.FontNameClick(Sender: TObject);
var
  Name: string;
begin
  if View = nil then Exit;
  Name := FontNames[TMenuItem(Sender).Tag];
  Document.FormatText([SetProp('w:rFonts', ['w:ascii', Name, 'w:eastAsia', Name, 'w:hAnsi', Name,
    'w:cs', Name])]);
  FocusView;
end;

procedure TWordCommands.SetFontSize(HalfPoints: Integer);
var
  Size: string;
begin
  Size := IntToStr(EnsureRange(HalfPoints, 2, 3276));
  Document.FormatText([SetProp('w:sz', ['w:val', Size]), SetProp('w:szCs', ['w:val', Size])]);
end;

procedure TWordCommands.FontSizeClick(Sender: TObject);
var
  Now, I: Integer;
  Text: string;
  Size: Double;
begin
  if View = nil then Exit;
  Now := Document.CaretLook.Look.Size;
  case TMenuItem(Sender).Tag of
    1000:
      begin
        { To the next one of the list }
        I := 0;
        while (I < High(FontSizes)) and (FontSizes[I] <= Now) do
          Inc(I);
        if FontSizes[I] > Now then
          SetFontSize(FontSizes[I])
        else
          SetFontSize(Now + 20);
      end;
    1001:
      begin
        I := High(FontSizes);
        while (I > 0) and (FontSizes[I] >= Now) do
          Dec(I);
        if FontSizes[I] < Now then
          SetFontSize(FontSizes[I])
        else
          SetFontSize(Now - 2);
      end;
    1002:
      begin
        Text := Format('%g', [Now / 2]);
        if AskText('글자 크기', '1부터 1638 사이의 포인트로 적습니다', '', Text) and
          TryStrToFloat(Trim(Text), Size) and (Size >= 1) and (Size <= 1638) then
          SetFontSize(Round(Size * 2));
      end;
  else
    SetFontSize(TMenuItem(Sender).Tag);
  end;
  FocusView;
end;

procedure TWordCommands.StyleClick(Sender: TObject);
var
  Id: string;
begin
  if View = nil then Exit;
  Id := FStyleIds[TMenuItem(Sender).Tag];
  Document.BeginEdit;
  try
    Id := Document.EnsureStyle(Id);
    if Id <> '' then
      Document.SetStyle(Id);
  finally
    Document.EndEdit;
  end;
  FocusView;
end;

procedure TWordCommands.BelowTool(Item: TMenuItem; out X, Y: Integer);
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

function TWordCommands.PaletteColor(Index: Integer; out Theme, Tint, Shade: string): LongWord;
var
  Amount: Double;
begin
  Theme := '';
  Tint := '';
  Shade := '';
  if Index >= 60 then
    Exit(UsualColors[Index - 60]);
  Theme := ThemeColors[Index mod 10];
  if Index >= 10 then
  begin
    Amount := PaletteTints[Min(Index mod 10, 3), Index div 10 - 1];
    if Amount > 0 then
      Tint := IntToHex(Round(255 * (1 - Amount)), 2)
    else
      Shade := IntToHex(Round(255 * (1 + Amount)), 2);
  end;
  Result := LongWord(StrToIntDef('$' + Document.Styles.Theme.Color(Theme, Tint, Shade), 0));
end;

procedure TWordCommands.ColorClick(Sender: TObject);
const
  Sources: array[0..3] of string = ('TextColor', 'Highlight', 'ParaColor', 'CellColor');
  Nones: array[0..3] of string = ('자동', '강조 없음', '음영 없음', '음영 없음');
var
  Rgbs: TPaletteColors;
  Tag, I, X, Y: Integer;
  Theme, Tint, Shade: string;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  if Tag = 1 then
  begin
    { Text can only be marked with these. }
    SetLength(Rgbs, Length(HighlightColors));
    for I := 0 to High(Rgbs) do
      Rgbs[I] := HighlightColors[I];
  end
  else
  begin
    SetLength(Rgbs, 60 + Length(UsualColors));
    for I := 0 to High(Rgbs) do
      Rgbs[I] := PaletteColor(I, Theme, Tint, Shade);
  end;
  BelowTool(TMenuItem(Sender), X, Y);
  FPicker.Visible := False;
  FPalette.Open(Rgbs, Sources[Tag], Nones[Tag], X, Y);
end;

{ An empty Rgb is for no color. }
procedure TWordCommands.GiveColor(const Rgb, Theme, Tint, Shade: string);
var
  Source: string;
  Change: TWordPropChange;

  { Slot is the attribute for a theme color, and Prefix what its tint and shade begin with. }
  function Named(const Name, Slot, Prefix, Value: string): TWordPropChange;
  var
    Attributes: array of string;

    procedure Put(const Key, Text: string);
    begin
      if Text = '' then Exit;
      SetLength(Attributes, Length(Attributes) + 2);
      Attributes[High(Attributes) - 1] := Key;
      Attributes[High(Attributes)] := Text;
    end;

  begin
    Attributes := nil;
    if Prefix = 'w:themeFill' then
    begin
      Put('w:val', 'clear');
      Put('w:color', 'auto');
      Put('w:fill', Value);
    end
    else
      Put('w:val', Value);
    Put(Slot, Theme);
    Put(Prefix + 'Tint', Tint);
    Put(Prefix + 'Shade', Shade);
    Result := SetProp(Name, Attributes);
  end;

begin
  if View = nil then Exit;
  Source := FPalette.Source;
  FPalette.Close;
  if Source = 'TextColor' then
  begin
    if Rgb = '' then
      Change := DropProp('w:color')
    else
      Change := Named('w:color', 'w:themeColor', 'w:theme', Rgb);
    Document.FormatText([Change]);
  end
  else
  begin
    if Rgb = '' then
      Change := DropProp('w:shd')
    else
      Change := Named('w:shd', 'w:themeFill', 'w:themeFill', Rgb);
    if Source = 'CellColor' then
      FormatCells(Document, [Change])
    else
      Document.FormatParas([Change]);
  end;
  FocusView;
end;

procedure TWordCommands.ColorPick(Sender: TObject; Index: Integer);
var
  Theme, Tint, Shade, Rgb: string;
begin
  if View = nil then Exit;
  if FPalette.Source = 'Highlight' then
  begin
    FPalette.Close;
    if Index < 0 then
      Document.FormatText([DropProp('w:highlight')])
    else
      Document.FormatText([SetProp('w:highlight', ['w:val', HighlightNames[Index]])]);
    FocusView;
    Exit;
  end;
  Rgb := '';
  Theme := '';
  Tint := '';
  Shade := '';
  if Index >= 0 then
    Rgb := IntToHex(PaletteColor(Index, Theme, Tint, Shade), 6);
  GiveColor(Rgb, Theme, Tint, Shade);
end;

procedure TWordCommands.ColorMore(Sender: TObject);
begin
  if (View = nil) or not FColors.Execute then Exit;
  { The dialog gives blue first }
  GiveColor(IntToHex(LongWord(RgbToColor(LongWord(ColorToRGB(FColors.Color)))), 6), '', '', '');
end;

procedure TWordCommands.ParaClick(Sender: TObject);
const
  Kinds: array[0..1] of TWordListKind = (wlBullet, wlNumber);
var
  Tag, Left: Integer;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  if Tag <= 1 then
    if TMenuItem(Sender).Checked then
      Document.SetList(wlNone)
    else
      Document.SetList(Kinds[Tag])
  else if Document.ListKind <> wlNone then
    Document.ChangeLevel(2 * Tag - 5)
  else
  begin
    Left := Document.ParaLook(Document.Story, Document.SelectionStart.Para).Look.Left;
    Document.FormatParas([MergeProp('w:ind', ['w:left',
      IntToStr(Max(0, Left + (2 * Tag - 5) * IndentStep)), 'w:leftChars', '', 'w:start', ''])]);
  end;
  FocusView;
end;

procedure TWordCommands.AlignClick(Sender: TObject);
const
  Names: array[0..3] of string = ('left', 'center', 'right', 'both');
begin
  if View = nil then Exit;
  Document.FormatParas([SetProp('w:jc', ['w:val', Names[TMenuItem(Sender).Tag]])]);
  FocusView;
end;

procedure TWordCommands.SpaceClick(Sender: TObject);
const
  Names: array[10..11] of string = ('w:before', 'w:after');
  Lines: array[10..11] of string = ('w:beforeLines', 'w:afterLines');
  Autos: array[10..11] of string = ('w:beforeAutospacing', 'w:afterAutospacing');
var
  Tag, Now: Integer;
  Para: TWordParaResult;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  if Tag < 10 then
    Document.FormatParas([MergeProp('w:spacing', ['w:line', IntToStr(LineSpaces[Tag]),
      'w:lineRule', 'auto'])])
  else
  begin
    Para := Document.ParaLook(Document.Story, Document.SelectionStart.Para);
    Now := Para.SpaceBefore;
    if Tag = 11 then
      Now := Para.SpaceAfter;
    { The same command takes it away again. }
    Now := ParaSpace * Ord(Now = 0);
    Document.FormatParas([MergeProp('w:spacing', [Names[Tag], IntToStr(Now), Lines[Tag], '',
      Autos[Tag], ''])]);
  end;
  FocusView;
end;

procedure TWordCommands.BreakClick(Sender: TObject);
const
  Kinds: array[0..2] of string = ('page', 'column', 'line');
var
  Tag: Integer;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  if Tag <= 2 then
    Document.InsertBreak(Kinds[Tag])
  else
    Document.InsertSectionBreak(SectionStarts[Tag]);
  View.ShowCaret;
  FocusView;
end;

procedure TWordCommands.PictureClick(Sender: TObject);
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

procedure TWordCommands.LinkClick(Sender: TObject);
var
  Link: string;
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 1 then
    Document.RemoveLink
  else
  begin
    Link := Document.LinkAt(Document.Caret);
    if AskText('링크', '웹 주소(http, https)나 메일 주소(mailto)를 적습니다', 'https://', Link) then
    begin
      Link := Trim(Link);
      if (Link <> '') and (Link[1] <> '#') and (Pos(':', Link) = 0) then
        Link := 'https://' + Link;
      Document.BeginEdit;
      try
        if Document.LinkAt(Document.Caret) <> '' then
          Document.RemoveLink;
        Document.InsertLink(Link, '');
      finally
        Document.EndEdit;
      end;
    end;
  end;
  FocusView;
end;

procedure TWordCommands.HeaderClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0, 1: View.EditHeader(TMenuItem(Sender).Tag = 0);
    2: Document.FormatSection(View.Pages[View.CurrentPage].Section,
      [SwitchProp('w:titlePg', not TMenuItem(Sender).Checked)]);
    3: Document.EvenOdd := not TMenuItem(Sender).Checked;
  else
    View.CloseHeader;
  end;
  FocusView;
end;

procedure TWordCommands.NumberClick(Sender: TObject);
var
  Last: Integer;
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag >= 2 then
  begin
    if TMenuItem(Sender).Tag = 2 then
      Document.InsertField('PAGE')
    else
      Document.InsertField('NUMPAGES');
    FocusView;
    Exit;
  end;
  View.EditHeader(TMenuItem(Sender).Tag = 0);
  Document.BeginEdit;
  try
    Last := Document.Story.Count - 1;
    Document.Select(Document.Place(Last, MaxInt), Document.Place(Last, MaxInt));
    if Document.ParaText(Last) <> '' then
      Document.SplitParagraph;
    Document.FormatParas([SetProp('w:jc', ['w:val', 'center'])]);
    Document.InsertField('PAGE');
  finally
    Document.EndEdit;
  end;
  FocusView;
end;

procedure TWordCommands.MarginClick(Sender: TObject);
var
  Section, I: Integer;
  Sides: array[0..3] of Integer;
  Values: array[0..3] of Double;
  Text: string;
  Parts: TStringList;
begin
  if View = nil then Exit;
  Section := View.Pages[View.CurrentPage].Section;
  if TMenuItem(Sender).Tag < 100 then
    for I := 0 to 3 do
      Sides[I] := Margins[TMenuItem(Sender).Tag, I div 2]
  else
  begin
    with Document.Sections[Section] do
      Text := Format('%.2f, %.2f, %.2f, %.2f', [Top / TwipsPerCm, Bottom / TwipsPerCm,
        Left / TwipsPerCm, Right / TwipsPerCm]);
    if not AskText('사용자 지정 여백', '위쪽, 아래쪽, 왼쪽, 오른쪽을 센티미터로 적습니다',
      '2.54, 2.54, 2.54, 2.54', Text) then Exit;
    Parts := TStringList.Create;
    try
      Parts.StrictDelimiter := True;
      Parts.Delimiter := ',';
      Parts.DelimitedText := Text;
      for I := 0 to 3 do
        if (Parts.Count <> 4) or not TryStrToFloat(Trim(Parts[I]), Values[I]) or
          (Values[I] < 0) or (Values[I] > 50) then
        begin
          MessageDlg('0부터 50 사이의 숫자 네 개를 쉼표로 나누어 적어 주세요.', mtInformation, [mbOK], 0);
          Exit;
        end;
    finally
      Parts.Free;
    end;
    for I := 0 to 3 do
      Sides[I] := Round(Values[I] * TwipsPerCm);
    with Document.Sections[Section] do
      if (Sides[0] + Sides[1] > Height - 720) or (Sides[2] + Sides[3] > Width - 720) then
      begin
        MessageDlg('여백이 너무 커서 글이 들어갈 자리가 없습니다.', mtInformation, [mbOK], 0);
        Exit;
      end;
  end;
  Document.FormatSection(Section, [MergeProp('w:pgMar', ['w:top', IntToStr(Sides[0]), 'w:bottom',
    IntToStr(Sides[1]), 'w:left', IntToStr(Sides[2]), 'w:right', IntToStr(Sides[3])])]);
  FocusView;
end;

procedure TWordCommands.OrientClick(Sender: TObject);
var
  Index: Integer;
  Orient: string;
begin
  if (View = nil) or TMenuItem(Sender).Checked then Exit;
  Index := View.Pages[View.CurrentPage].Section;
  Orient := '';
  if TMenuItem(Sender).Tag = 1 then
    Orient := 'landscape';
  { The margins turn with the paper. }
  with Document.Sections[Index] do
    Document.FormatSection(Index, [MergeProp('w:pgSz', ['w:w', IntToStr(Height), 'w:h',
      IntToStr(Width), 'w:orient', Orient]), MergeProp('w:pgMar', ['w:top', IntToStr(Left),
      'w:right', IntToStr(Top), 'w:bottom', IntToStr(Right), 'w:left', IntToStr(Bottom)])]);
  FocusView;
end;

procedure TWordCommands.PaperClick(Sender: TObject);
var
  Index, Wide, Tall: Integer;
begin
  if View = nil then Exit;
  Index := View.Pages[View.CurrentPage].Section;
  Wide := Papers[TMenuItem(Sender).Tag, 0];
  Tall := Papers[TMenuItem(Sender).Tag, 1];
  if Items['Landscape'].Checked then
  begin
    Wide := Tall;
    Tall := Papers[TMenuItem(Sender).Tag, 0];
  end;
  Document.FormatSection(Index, [MergeProp('w:pgSz', ['w:w', IntToStr(Wide), 'w:h',
    IntToStr(Tall), 'w:code', ''])]);
  FocusView;
end;

procedure TWordCommands.ColumnClick(Sender: TObject);
begin
  if View = nil then Exit;
  Document.FormatSection(View.Pages[View.CurrentPage].Section, [SetProp('w:cols', ['w:num',
    IntToStr(TMenuItem(Sender).Tag), 'w:space', '720'])]);
  FocusView;
end;

procedure TWordCommands.TableNewClick(Sender: TObject);
var
  X, Y: Integer;
begin
  if View = nil then Exit;
  FPalette.Close;
  BelowTool(TMenuItem(Sender), X, Y);
  FPicker.Open(X, Y);
end;

procedure TWordCommands.TablePick(Sender: TObject; Rows, Cols: Integer);
begin
  if View = nil then Exit;
  InsertWordTable(Document, Rows, Cols);
  View.ShowCaret;
  FocusView;
end;

procedure TWordCommands.TableAsk(Sender: TObject);
var
  Rows, Cols: Integer;
begin
  Rows := 5;
  Cols := 4;
  if AskSize('표 삽입', Rows, Cols, 500, 63) then
    TablePick(Sender, Rows, Cols);
end;

procedure TWordCommands.TableClick(Sender: TObject);
const
  Verticals: array[11..13] of string = ('top', 'center', 'bottom');
  Places: array[14..16] of string = ('left', 'center', 'right');
var
  Tag, Rows, Cols: Integer;
begin
  if (View = nil) or not SelectedCells(Document).IsGiven then Exit;
  Tag := TMenuItem(Sender).Tag;
  case Tag of
    0, 1: InsertTableRow(Document, Tag = 1);
    2, 3: InsertTableColumn(Document, Tag = 3);
    4: DeleteTableRows(Document);
    5: DeleteTableColumns(Document);
    6: DeleteWordTable(Document);
    7: MergeTableCells(Document);
    8:
      begin
        Rows := 1;
        Cols := 2;
        if AskSize('셀 분할', Rows, Cols, 20, 20) then
          SplitTableCells(Document, Rows, Cols);
      end;
    9: EvenColumns(Document);
    10: FormatRows(Document, [SwitchProp('w:tblHeader', not TMenuItem(Sender).Checked)]);
    11..13: FormatCells(Document, [SetProp('w:vAlign', ['w:val', Verticals[Tag]])]);
  else
    FormatTable(Document, [SetProp('w:jc', ['w:val', Places[Tag]]), DropProp('w:tblInd')]);
  end;
  FocusView;
end;

procedure TWordCommands.BorderClick(Sender: TObject);
begin
  if View = nil then Exit;
  SetCellBorders(Document, TWordBorderSet(TMenuItem(Sender).Tag), 'single', 4, 'auto');
  FocusView;
end;

procedure TWordCommands.ReviewClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: Document.Track := not TMenuItem(Sender).Checked;
    1: View.ShowsChanges := not View.ShowsChanges;
    2, 3: Document.ResolveSelected(TMenuItem(Sender).Tag = 2);
  else
    Document.ResolveAll(TMenuItem(Sender).Tag = 4);
  end;
  if Assigned(FOnShow) then
    FOnShow(Self);
  FocusView;
end;

procedure TWordCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure TWordCommands.OutlineClick(Sender: TObject);
begin
  FShowsOutline := not FShowsOutline;
  if Assigned(FOnShow) then
    FOnShow(Self);
  FocusView;
end;

procedure TWordCommands.WidthClick(Sender: TObject);
begin
  if View <> nil then
    View.ZoomToWidth;
  FocusView;
end;

{ TOfficeWord }

constructor TOfficeWord.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TWordCommands(AddFormat(TWordCommands));
end;

function TOfficeWord.GetView: TWordView;
begin
  Result := FTools.View;
end;

end.
