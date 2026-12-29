{ What the window has for a workbook: its menus and tools, the bar with the formula, the row for
  searching and the palette of colors }
unit Office.SheetEditor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.StdCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Ui, Office.Sheet.Styles, Office.SheetView, Office.Editor,
  Office.Chrome, Office.Panels;

type
  { The name of the selected cells, and what is typed in the active one }
  TFormulaBar = class(TOfficeSurface)
  private
    FName: TEdit;
    FText: TMemo;
    FUpdating: Boolean;
    FView: TSheetView;
    procedure ButtonClick(Sender: TObject);
    procedure NameKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure NameExit(Sender: TObject);
    procedure TextChange(Sender: TObject);
    procedure TextKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure ViewEdit(Sender: TObject);
  protected
    procedure Arrange; override;
  public
    constructor Create(AOwner: TComponent); override;
    { Shows the active cell of a workbook, or nothing for nil }
    procedure ShowView(AView: TSheetView);
    property NameEdit: TEdit read FName;
    property TextMemo: TMemo read FText;
  end;

  { Searching and replacing in the cells of the sheet }
  TSheetFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  public
    constructor Create(AOwner: TComponent); override;
  end;

  { A workbook }
  TSheetPage = class(TDocumentPage)
  private
    FView: TSheetView;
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
    function CanLeave: Boolean; override;
    procedure EndEdit; override;
    function IsTyping: Boolean; override;
    procedure FocusEditor; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    property View: TSheetView read FView;
  end;

  { The menus "셀", "서식", "수식", "데이터" and "시트". They work on the workbook in front. }
  TSheetCommands = class(TOfficeCommands)
  private
    FBar: TFormulaBar;
    FBorderMenu, FCellMenu, FDataMenu, FFontMenu, FFormatMenu, FFormulaMenu, FFreezeMenu,
      FHiddenMenu, FMergeMenu, FNumberMenu, FPasteMenu, FSheetMenu, FSizeMenu, FSpaceMenu,
      FSumMenu: TMenuItem;
    FCategories: array of TMenuItem;
    FColors: TColorDialog;
    FFindBar: TSheetFindBar;
    FItems: TStringList;
    FPage: TDocumentPage;
    FPalette: TColorPalette;
    FPopup: TPopupMenu;
    FRibbon: TRibbon;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TSheetView;
    procedure AlignClick(Sender: TObject);
    procedure BorderClick(Sender: TObject);
    procedure CellClick(Sender: TObject);
    procedure ColorClick(Sender: TObject);
    procedure ColorMore(Sender: TObject);
    procedure ColorPick(Sender: TObject; Index: Integer);
    procedure GiveColor(const Color: TSheetColor);
    { A color of the palette }
    function PaletteColor(Index: Integer): TSheetColor;
    procedure DataClick(Sender: TObject);
    procedure FocusView;
    procedure FontClick(Sender: TObject);
    procedure FontNameClick(Sender: TObject);
    procedure FontSizeClick(Sender: TObject);
    procedure FreezeClick(Sender: TObject);
    procedure FunctionClick(Sender: TObject);
    procedure HiddenClick(Sender: TObject);
    procedure MergeClick(Sender: TObject);
    procedure NumberClick(Sender: TObject);
    procedure SheetClick(Sender: TObject);
    procedure SumClick(Sender: TObject);
    { One of the names of a font, a size or a format }
    procedure SetFontSize(Size: Double);
    procedure ShowLook;
    procedure ShowHidden;
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
      Colors: TColorDialog);
    destructor Destroy; override;
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function NewName: string; override;
    class function NewCaption: string; override;
    class function Masks: string; override;
    procedure ShowBar(Bar: TSheetBar); override;
    function Space: TRect; override;
    procedure AddTools(Ribbon: TRibbon; EditMenu, ZoomIn, ZoomOut, ZoomReset: TMenuItem);
    { The document in front, or nil when it is no workbook }
    procedure ShowPage(APage: TDocumentPage); override;
    { The names of the sheets that are not hidden. Active is the place of the one in front. }
    procedure ListSheets(Names: TStrings; out Active: Integer);
    { Goes to one of these sheets }
    procedure SelectSheet(Index: Integer); override;
    procedure AddSheet; override;
    { Asks for the new name of the sheet in front }
    procedure RenameSheet; override;
    procedure DeleteSheet; override;
    { "합계: 6" for the cells that are selected }
    function SumText: string;
    property Bar: TFormulaBar read FBar;
    property FindBar: TSheetFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Palette: TColorPalette read FPalette;
    property View: TSheetView read GetView;
  end;

  { Spreadsheets as a component. See TOfficeEditor. }
  TOfficeSheet = class(TOfficeEditor)
  private
    FTools: TSheetCommands;
    function GetView: TSheetView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TSheetCommands read FTools;
    { The document in front, or nil }
    property View: TSheetView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Forms, Office.Sheet.Types, Office.Sheet.Refs,
  Office.Sheet.NumberFormat, Office.Sheet.Model, Office.Sheet.Document, Office.Prompt,
  Office.FieldUndo;

const
  FontNames: array[0..13] of string = ('맑은 고딕', 'Apple SD Gothic Neo', '나눔고딕', '바탕', '돋움', '굴림',
    'Aptos Narrow', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Times New Roman',
    'Verdana');
  FontSizes: array[0..15] of Integer = (8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36,
    48, 72);
  NumberNames: array[0..10] of string = ('일반', '숫자', '통화', '회계', '날짜', '긴 날짜', '시간', '백분율',
    '분수', '지수', '텍스트');
  NumberFormats: array[0..10] of string = ('General', '#,##0.00', '"₩"#,##0',
    '_-"₩"* #,##0_-;-"₩"* #,##0_-;_-"₩"* "-"_-;_-@_-', 'yyyy-mm-dd',
    'yyyy"년" m"월" d"일"', 'h:mm:ss', '0.00%', '# ?/?', '0.00E+00', '@');
  BorderNames: array[0..8] of string = ('모든 테두리', '바깥쪽 테두리', '굵은 바깥쪽 테두리', '안쪽 테두리',
    '위쪽 테두리', '아래쪽 테두리', '왼쪽 테두리', '오른쪽 테두리', '테두리 없음');
  BorderKinds: array[0..8] of TBorderKind = (bkAll, bkOutline, bkOutline, bkInside, bkTop,
    bkBottom, bkLeft, bkRight, bkNone);
  SumNames: array[0..4] of string = ('합계', '평균', '숫자 개수', '최대값', '최소값');
  SumFunctions: array[0..4] of string = ('SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN');
  CategoryNames: array[0..6] of string = ('재무', '논리', '텍스트', '날짜와 시간', '찾기와 참조', '수학', '통계');
  CategoryIcons: array[0..6] of string = ('Won', 'Logic', 'SheetText', 'Clock', 'Search', 'Function',
    'Statistics');
  CategoryFunctions: array[0..6] of string = (
    'PMT,PV,FV,NPV,IRR,RATE,NPER,IPMT,PPMT,SLN,DB,DDB',
    'IF,IFS,AND,OR,NOT,XOR,IFERROR,IFNA,SWITCH,TRUE,FALSE,LET',
    'LEFT,RIGHT,MID,LEN,TRIM,TEXT,VALUE,CONCAT,TEXTJOIN,SUBSTITUTE,REPLACE,FIND,SEARCH,UPPER,' +
      'LOWER,PROPER,REPT,EXACT',
    'TODAY,NOW,DATE,TIME,YEAR,MONTH,DAY,HOUR,MINUTE,SECOND,WEEKDAY,EDATE,EOMONTH,DATEDIF,' +
      'NETWORKDAYS,WORKDAY',
    'VLOOKUP,HLOOKUP,XLOOKUP,INDEX,MATCH,XMATCH,OFFSET,INDIRECT,CHOOSE,FILTER,SORT,UNIQUE,' +
      'TRANSPOSE,ROW,COLUMN',
    'SUM,SUMIF,SUMIFS,SUMPRODUCT,ROUND,ROUNDUP,ROUNDDOWN,INT,MOD,ABS,POWER,SQRT,CEILING,FLOOR,' +
      'RAND,RANDBETWEEN',
    'AVERAGE,AVERAGEIF,AVERAGEIFS,COUNT,COUNTA,COUNTBLANK,COUNTIF,COUNTIFS,MAX,MIN,MEDIAN,' +
      'MODE.SNGL,STDEV.S,VAR.S,RANK.EQ,LARGE,SMALL,PERCENTILE.INC');

{ TFormulaBar }

constructor TFormulaBar.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Height := 31;
  FName := TEdit.Create(Self);
  FName.Parent := Self;
  FName.BorderStyle := bsNone;
  FName.SetBounds(12, 7, 84, 18);
  FName.Font.Size := 10;
  FName.AccessibleName := '이름 상자';
  FName.TabStop := False;
  FName.OnKeyDown := NameKeyDown;
  FName.OnExit := NameExit;
  FText := TMemo.Create(Self);
  FText.Parent := Self;
  FText.BorderStyle := bsNone;
  FText.SetBounds(200, 6, 200, 20);
  FText.Font.Size := 10;
  FText.AccessibleName := '수식 입력줄';
  FText.TabStop := False;
  FText.WordWrap := False;
  FText.WantTabs := True;
  FText.OnChange := TextChange;
  FText.OnKeyDown := TextKeyDown;
end;

procedure TFormulaBar.Arrange;
var
  Part: TUiPart;

  procedure Button(Left: Double; const Icon, Hint: string; Tag: Integer; Enabled: Boolean);
  begin
    Part := AddPart(upIcon, Left, 3, 24, 24);
    Part.Icon := Icon;
    Part.Color := UiSecondary;
    Part.Hint := Hint;
    Part.Tag := Tag;
    Part.Enabled := Enabled;
    Part.OnClick := ButtonClick;
  end;

begin
  if FText = nil then
    Exit;
  Part := AddPart(upLine, 0, Height - 1, Width, 1);
  Part.Color := UiBorder;
  Part := AddPart(upLine, 104, 6, 1, 18);
  Part.Color := UiBorder;
  Button(110, 'Close', '입력 취소 (Esc)', 0, (FView <> nil) and FView.Editing);
  Button(134, 'Check', '입력 (Return)', 1, (FView <> nil) and FView.Editing);
  Button(158, 'Function', '수식 입력', 2, FView <> nil);
  Part := AddPart(upLine, 188, 6, 1, 18);
  Part.Color := UiBorder;
  FText.SetBounds(196, 6, Max(40, Width - 204), 20);
end;

procedure TFormulaBar.ShowView(AView: TSheetView);
begin
  if (FView <> nil) and (FView <> AView) then
  begin
    FView.OnEditText := nil;
    FView.Partner := nil;
  end;
  FView := AView;
  if FView = nil then
    Exit;
  FView.OnEditText := ViewEdit;
  FView.Partner := FText;
  ViewEdit(FView);
end;

procedure TFormulaBar.ViewEdit(Sender: TObject);
var
  Text: string;
begin
  if FUpdating then
    Exit;
  FUpdating := True;
  try
    if not FName.Focused then
      SetFieldText(FName, FView.SelectionName);
    Text := FView.EditorText;
    if FText.Text <> Text then
      SetFieldText(FText, Text);
  finally
    FUpdating := False;
  end;
  Renew;
end;

procedure TFormulaBar.ButtonClick(Sender: TObject);
begin
  if FView = nil then
    Exit;
  case TUiPart(Sender).Tag of
    0: FView.EndEdit(False);
    1: FView.EndEdit;
  else
    if FView.Editing then
      Exit;
    if Copy(FView.EditorText, 1, 1) = '=' then
      FView.EditCell
    else
      FView.BeginEdit('=');
  end;
end;

procedure TFormulaBar.NameKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (FView = nil) or not (Key in [vkReturn, vkEscape]) then
    Exit;
  if (Key = vkReturn) and not FView.GoToName(FName.Text) then
    { Such a cell does not exist. The name stays to be corrected. }
    FName.SelectAll
  else if FView.CanFocus then
    FView.SetFocus;
  Key := 0;
end;

procedure TFormulaBar.NameExit(Sender: TObject);
begin
  if FView <> nil then
    SetFieldText(FName, FView.SelectionName);
end;

procedure TFormulaBar.TextChange(Sender: TObject);
begin
  if FUpdating or (FView = nil) then
    Exit;
  FUpdating := True;
  try
    FView.EditorText := FText.Text;
  finally
    FUpdating := False;
  end;
  Renew;
end;

procedure TFormulaBar.TextKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if FView = nil then
    Exit;
  if (Key = vkReturn) and (ssAlt in Shift) then
    FText.SelText := #10
  else if Key in [vkReturn, vkTab] then
  begin
    if FView.EndEdit then
    begin
      if FView.CanFocus then
        FView.SetFocus;
      FView.Next(Key = vkTab, ssShift in Shift);
    end;
  end
  else if Key = vkEscape then
  begin
    FView.EndEdit(False);
    if FView.CanFocus then
      FView.SetFocus;
  end
  else
    Exit;
  Key := 0;
end;

{ TSheetFindBar }

constructor TSheetFindBar.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  HasCase := False;
end;

function TSheetFindBar.SelectedText: string;
begin
  { What is in a cell is rarely what is looked for next. }
  Result := '';
end;

function TSheetFindBar.Search(const Text: string; Backward: Boolean): Boolean;
begin
  Result := TSheetView(View).Find(Text, Backward);
end;

function TSheetFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := TSheetView(View).ReplaceAll(Text, Replacement);
end;

procedure TSheetFindBar.ReplaceFound(const Text, Replacement: string);
begin
  TSheetView(View).Replace(Text, Replacement);
end;

{ TSheetPage }

procedure TSheetPage.MakeView;
begin
  FView := TSheetView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OnChange := StateChanged;
  FView.OnSelect := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnProblem := ViewRefuse;
end;

procedure TSheetPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnSelect := nil;
  FView.OnZoom := nil;
  FView.OnEditText := nil;
end;

function TSheetPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TSheetPage.GetModified: Boolean;
begin
  Result := FView.Document.Modified;
end;

procedure TSheetPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TSheetPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TSheetPage.Kind: string;
begin
  Result := 'sheet';
end;

class function TSheetPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.xlsx') or
    SameText(ExtractFileExt(AFileName), '.xlsm');
end;

procedure TSheetPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '스프레드시트|*.xlsx';
  Dialog.DefaultExt := 'xlsx';
  { A file with macros keeps its kind, as Office does not open it otherwise. }
  if SameText(ExtractFileExt(Name), '.xlsm') then
  begin
    Dialog.Filter := '매크로가 있는 스프레드시트|*.xlsm';
    Dialog.DefaultExt := 'xlsm';
  end;
end;

procedure TSheetPage.EndEdit;
begin
  { A formula that cannot be taken stays in its cell. }
  FView.EndEdit;
end;

function TSheetPage.IsTyping: Boolean;
begin
  Result := FView.Editing;
end;

procedure TSheetPage.FocusEditor;
begin
  if FView.CanFocus and not FView.Editing then
    FView.SetFocus;
end;

function TSheetPage.CanUndo: Boolean;
begin
  Result := FView.Document.CanUndo;
end;

function TSheetPage.CanRedo: Boolean;
begin
  Result := FView.Document.CanRedo;
end;

procedure TSheetPage.Undo;
begin
  FView.Undo;
end;

procedure TSheetPage.Redo;
begin
  FView.Redo;
end;

function TSheetPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TSheetPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

function TSheetPage.CanLeave: Boolean;
begin
  Result := not FView.Editing;
end;

{ TSheetCommands }

constructor TSheetCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ZoomInItem, AEditor.ZoomOutItem,
    AEditor.ZoomResetItem);
  FBar.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  { These lie over the document. }
  FPalette.Parent := AEditor;
  Host := AEditor;
end;

class function TSheetCommands.PageClass: TDocumentPageClass;
begin
  Result := TSheetPage;
end;

class function TSheetCommands.NewName: string;
begin
  Result := '스프레드시트';
end;

class function TSheetCommands.NewCaption: string;
begin
  Result := '새 스프레드시트';
end;

class function TSheetCommands.Masks: string;
begin
  Result := '*.xlsx;*.xlsm';
end;

procedure TSheetCommands.ShowBar(Bar: TSheetBar);
var
  Names: TStringList;
  I: Integer;
begin
  Names := TStringList.Create;
  try
    ListSheets(Names, I);
    Bar.SetSheets(Names, I);
  finally
    Names.Free;
  end;
  Bar.SetNote(SumText);
end;

function TSheetCommands.Space: TRect;
begin
  { The cells reach to the edges. }
  Result := Rect(0, 0, 0, 0);
end;

constructor TSheetCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
  Colors: TColorDialog);
var
  I, J: Integer;
  Names: TStringList;
  Item: TMenuItem;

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
  FCellMenu := NewMenu('셀');
  FFormatMenu := NewMenu('서식');
  FFormulaMenu := NewMenu('수식');
  FDataMenu := NewMenu('데이터');
  FSheetMenu := NewMenu('시트');

  Add(FCellMenu, 'Cut', '잘라내기 (⌘X)', CellClick, 0);
  Add(FCellMenu, 'Copy', '복사 (⌘C)', CellClick, 1);
  FPasteMenu := Add(FCellMenu, 'Paste', '붙여넣기', nil);
  Add(FPasteMenu, 'PasteAll', '붙여넣기 (⌘V)', CellClick, 2);
  Add(FPasteMenu, 'PasteValues', '값만', CellClick, 3);
  Add(FPasteMenu, 'PasteFormats', '서식만', CellClick, 4);
  Line(FCellMenu);
  Add(FCellMenu, 'InsertRow', '위에 행 삽입', CellClick, 5);
  Add(FCellMenu, 'InsertColumn', '왼쪽에 열 삽입', CellClick, 6);
  Add(FCellMenu, 'DeleteRow', '행 삭제', CellClick, 7);
  Add(FCellMenu, 'DeleteColumn', '열 삭제', CellClick, 8);
  Line(FCellMenu);
  FSpaceMenu := Add(FCellMenu, 'Space', '행과 열 크기', nil);
  Add(FSpaceMenu, 'RowHeight', '행 높이...', CellClick, 9);
  Add(FSpaceMenu, 'RowUsual', '행 높이 자동', CellClick, 10);
  Add(FSpaceMenu, 'ColumnWidth', '열 너비...', CellClick, 11);
  Add(FSpaceMenu, 'ColumnFit', '열 너비 맞춤', CellClick, 12);
  Line(FSpaceMenu);
  Add(FSpaceMenu, 'HideRow', '행 숨기기', CellClick, 13);
  Add(FSpaceMenu, 'ShowRow', '행 숨기기 취소', CellClick, 14);
  Add(FSpaceMenu, 'HideColumn', '열 숨기기', CellClick, 15);
  Add(FSpaceMenu, 'ShowColumn', '열 숨기기 취소', CellClick, 16);
  Line(FCellMenu);
  Add(FCellMenu, 'FillDown', '아래로 채우기', CellClick, 17, scCtrl + Ord('D'));
  Add(FCellMenu, 'FillRight', '오른쪽으로 채우기', CellClick, 18, scCtrl + Ord('R'));
  Line(FCellMenu);
  Add(FCellMenu, 'Clear', '내용 지우기 (Delete)', CellClick, 19);
  Add(FCellMenu, 'ClearFormats', '서식 지우기', CellClick, 20);
  Add(FCellMenu, 'ClearAll', '모두 지우기', CellClick, 21);

  Add(FFormatMenu, 'Bold', '굵게', FontClick, 0, scCtrl + Ord('B'));
  Add(FFormatMenu, 'Italic', '기울임꼴', FontClick, 1, scCtrl + Ord('I'));
  Add(FFormatMenu, 'Underline', '밑줄', FontClick, 2, scCtrl + Ord('U'));
  Add(FFormatMenu, 'Strike', '취소선', FontClick, 3, scCtrl + scShift + Ord('X'));
  FFontMenu := Add(FFormatMenu, 'Font', '글꼴', nil);
  for I := 0 to High(FontNames) do
    if Screen.Fonts.IndexOf(FontNames[I]) >= 0 then
      Add(FFontMenu, 'Font' + IntToStr(I), FontNames[I], FontNameClick, I).RadioItem := True;
  FSizeMenu := Add(FFormatMenu, 'Size', '글자 크기', nil);
  for I := 0 to High(FontSizes) do
    Add(FSizeMenu, 'Size' + IntToStr(I), IntToStr(FontSizes[I]), FontSizeClick, FontSizes[I])
      .RadioItem := True;
  Add(FFormatMenu, 'Larger', '글자 크게', FontSizeClick, 1000);
  Add(FFormatMenu, 'Smaller', '글자 작게', FontSizeClick, 1001);
  Line(FFormatMenu);
  Add(FFormatMenu, 'TextColor', '글자 색...', ColorClick, 0);
  Add(FFormatMenu, 'FillColor', '채우기 색...', ColorClick, 1);
  FBorderMenu := Add(FFormatMenu, 'Border', '테두리', nil);
  for I := 0 to High(BorderNames) do
    Add(FBorderMenu, 'Border' + IntToStr(I), BorderNames[I], BorderClick, I);
  Line(FFormatMenu);
  Add(FFormatMenu, 'AlignLeft', '왼쪽 맞춤', AlignClick, 0);
  Add(FFormatMenu, 'AlignCenter', '가운데 맞춤', AlignClick, 1);
  Add(FFormatMenu, 'AlignRight', '오른쪽 맞춤', AlignClick, 2);
  Add(FFormatMenu, 'AlignTop', '위쪽 맞춤', AlignClick, 3);
  Add(FFormatMenu, 'AlignMiddle', '세로 가운데 맞춤', AlignClick, 4);
  Add(FFormatMenu, 'AlignBottom', '아래쪽 맞춤', AlignClick, 5);
  Add(FFormatMenu, 'Wrap', '자동 줄 바꿈', AlignClick, 6);
  Add(FFormatMenu, 'IndentLess', '내어쓰기', AlignClick, 7);
  Add(FFormatMenu, 'IndentMore', '들여쓰기', AlignClick, 8);
  FMergeMenu := Add(FFormatMenu, 'Merge', '셀 병합', nil);
  Add(FMergeMenu, 'MergeCenter', '병합하고 가운데 맞춤', MergeClick, 0);
  Add(FMergeMenu, 'MergeCells', '셀 병합', MergeClick, 1);
  Add(FMergeMenu, 'Unmerge', '셀 병합 해제', MergeClick, 2);
  Line(FFormatMenu);
  FNumberMenu := Add(FFormatMenu, 'Number', '표시 형식', nil);
  for I := 0 to High(NumberNames) do
    Add(FNumberMenu, 'Number' + IntToStr(I), NumberNames[I], NumberClick, I).RadioItem := True;
  Add(FNumberMenu, 'NumberOther', '사용자 지정...', NumberClick, 100).RadioItem := True;
  Add(FFormatMenu, 'Currency', '통화 표시', NumberClick, 2);
  Add(FFormatMenu, 'Percent', '백분율로 표시', NumberClick, 101);
  Add(FFormatMenu, 'Comma', '쉼표로 자릿수 나누기', NumberClick, 102);
  Add(FFormatMenu, 'DecimalMore', '소수 자릿수 늘리기', NumberClick, 103);
  Add(FFormatMenu, 'DecimalLess', '소수 자릿수 줄이기', NumberClick, 104);

  FSumMenu := Add(FFormulaMenu, 'Sum', '자동 합계', nil);
  for I := 0 to High(SumNames) do
    Add(FSumMenu, 'Sum' + IntToStr(I), SumNames[I], SumClick, I);
  Line(FFormulaMenu);
  SetLength(FCategories, Length(CategoryNames));
  Names := TStringList.Create;
  try
    for I := 0 to High(CategoryNames) do
    begin
      FCategories[I] := Add(FFormulaMenu, 'Category' + IntToStr(I), CategoryNames[I], nil);
      Names.CommaText := CategoryFunctions[I];
      for J := 0 to Names.Count - 1 do
      begin
        Item := NewItem(Names[J], scNone, FunctionClick, Self);
        Item.Hint := Names[J];
        FCategories[I].Add(Item);
      end;
    end;
  finally
    Names.Free;
  end;

  Add(FDataMenu, 'SortUp', '오름차순 정렬', DataClick, 0);
  Add(FDataMenu, 'SortDown', '내림차순 정렬', DataClick, 1);
  Line(FDataMenu);
  FFreezeMenu := Add(FDataMenu, 'Freeze', '틀 고정', nil);
  Add(FFreezeMenu, 'FreezeHere', '고른 셀의 위와 왼쪽 고정', FreezeClick, 0);
  Add(FFreezeMenu, 'FreezeRow', '첫 행 고정', FreezeClick, 1);
  Add(FFreezeMenu, 'FreezeColumn', '첫 열 고정', FreezeClick, 2);
  Add(FFreezeMenu, 'Unfreeze', '틀 고정 취소', FreezeClick, 3);

  Add(FSheetMenu, 'AddSheet', '시트 추가', SheetClick, 0);
  Add(FSheetMenu, 'RenameSheet', '시트 이름 바꾸기...', SheetClick, 1);
  Add(FSheetMenu, 'DeleteSheet', '시트 삭제', SheetClick, 2);
  Line(FSheetMenu);
  Add(FSheetMenu, 'SheetBefore', '이전 시트 (⌃Page Up)', SheetClick, 6);
  Add(FSheetMenu, 'SheetAfter', '다음 시트 (⌃Page Down)', SheetClick, 7);
  Line(FSheetMenu);
  Add(FSheetMenu, 'SheetLeft', '왼쪽으로 옮기기', SheetClick, 3);
  Add(FSheetMenu, 'SheetRight', '오른쪽으로 옮기기', SheetClick, 4);
  Line(FSheetMenu);
  Add(FSheetMenu, 'HideSheet', '시트 숨기기', SheetClick, 5);
  FHiddenMenu := Add(FSheetMenu, 'Hidden', '숨긴 시트 보이기', nil);

  FPopup := TPopupMenu.Create(Self);
  Repeated('Cut');
  Repeated('Copy');
  Repeated('PasteAll');
  Repeated('PasteValues');
  Line(FPopup.Items);
  Repeated('InsertRow');
  Repeated('InsertColumn');
  Repeated('DeleteRow');
  Repeated('DeleteColumn');
  Line(FPopup.Items);
  Repeated('Clear');
  Repeated('SortUp');
  Repeated('SortDown');
  Line(FPopup.Items);
  Repeated('RowHeight');
  Repeated('ColumnWidth');
  Repeated('HideRow');
  Repeated('HideColumn');
  Repeated('ShowRow');
  Repeated('ShowColumn');

  FBar := TFormulaBar.Create(Self);
  FBar.Visible := False;
  FBar.Align := alTop;
  FFindBar := TSheetFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FPalette := TColorPalette.Create(Self);
  FPalette.OnPick := ColorPick;
  FPalette.OnMore := ColorMore;
end;

destructor TSheetCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TSheetCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Sh' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TSheetCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TSheetCommands.GetView: TSheetView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TSheetPage(FPage).View;
end;

procedure TSheetCommands.AddTools(Ribbon: TRibbon; EditMenu, ZoomIn, ZoomOut,
  ZoomReset: TMenuItem);
var
  I: Integer;
begin
  FRibbon := Ribbon;
  EditMenu.Add(NewItem('-', scNone, nil, Self));
  Add(EditMenu, 'Find', '찾기와 바꾸기...', DataClick, 2, scCtrl + Ord('F'));
  Ribbon.SetColor('TextColor', clBlack);
  Ribbon.SetColor('FillColor', clWhite);
  Ribbon.BeginTools('sheet');
  Ribbon.BeginPage('홈');
  Ribbon.AddLarge('Paste', FPasteMenu);
  Ribbon.AddGap;
  Ribbon.AddTool('Cut', Items['Cut']);
  Ribbon.AddRow;
  Ribbon.AddTool('Copy', Items['Copy']);
  Ribbon.AddGap;
  Ribbon.AddList('None', FFontMenu, 128);
  Ribbon.AddList('None', FSizeMenu, 56);
  Ribbon.AddTool('Larger', Items['Larger']);
  Ribbon.AddTool('Smaller', Items['Smaller']);
  Ribbon.AddRow;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddTool('Underline', Items['Underline']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddTool('TextColor', Items['TextColor']);
  Ribbon.AddTool('FillColor', Items['FillColor']);
  Ribbon.AddChoice('Borders', FBorderMenu);
  Ribbon.AddGap;
  Ribbon.AddTool('TextTop', Items['AlignTop']);
  Ribbon.AddTool('TextMiddle', Items['AlignMiddle']);
  Ribbon.AddTool('TextBottom', Items['AlignBottom']);
  Ribbon.AddTool('Wrap', Items['Wrap']);
  Ribbon.AddChoice('Merge', FMergeMenu);
  Ribbon.AddRow;
  Ribbon.AddTool('AlignLeft', Items['AlignLeft']);
  Ribbon.AddTool('AlignCenter', Items['AlignCenter']);
  Ribbon.AddTool('AlignRight', Items['AlignRight']);
  Ribbon.AddTool('IndentLess', Items['IndentLess']);
  Ribbon.AddTool('IndentMore', Items['IndentMore']);
  Ribbon.AddGap;
  Ribbon.AddList('None', FNumberMenu, 158);
  Ribbon.AddRow;
  Ribbon.AddTool('Won', Items['Currency']);
  Ribbon.AddTool('Percent', Items['Percent']);
  Ribbon.AddTool('Comma', Items['Comma']);
  Ribbon.AddTool('DecimalMore', Items['DecimalMore']);
  Ribbon.AddTool('DecimalLess', Items['DecimalLess']);
  Ribbon.AddGap;
  Ribbon.AddTool('RowAbove', Items['InsertRow']);
  Ribbon.AddTool('ColumnLeft', Items['InsertColumn']);
  Ribbon.AddChoice('CellFormat', FSpaceMenu);
  Ribbon.AddRow;
  Ribbon.AddTool('RowDelete', Items['DeleteRow']);
  Ribbon.AddTool('ColumnDelete', Items['DeleteColumn']);
  Ribbon.AddTool('Eraser', Items['Clear']);
  Ribbon.AddGap;
  Ribbon.AddChoice('Sum', FSumMenu);
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.AddRow;
  Ribbon.AddTool('SortUp', Items['SortUp']);
  Ribbon.AddTool('SortDown', Items['SortDown']);
  Ribbon.BeginPage('수식');
  Ribbon.AddLarge('Sum', FSumMenu);
  Ribbon.AddGap;
  for I := 0 to High(FCategories) do
    Ribbon.AddLarge(CategoryIcons[I], FCategories[I]);
  Ribbon.BeginPage('데이터');
  Ribbon.AddLarge('SortUp', Items['SortUp']);
  Ribbon.AddLarge('SortDown', Items['SortDown']);
  Ribbon.AddGap;
  Ribbon.AddLarge('FillDown', Items['FillDown']);
  Ribbon.AddLarge('IndentMore', Items['FillRight']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Search', Items['Find']);
  Ribbon.BeginPage('보기');
  Ribbon.AddLarge('Freeze', FFreezeMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('Fit', ZoomReset);
end;

procedure TSheetCommands.FocusView;
begin
  if (View <> nil) and not View.Editing and View.CanFocus then
    View.SetFocus;
end;

procedure TSheetCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
  Works: Boolean;
begin
  if (APage <> nil) and not (APage is TSheetPage) then
    APage := nil;
  FPage := APage;
  FCellMenu.Visible := APage <> nil;
  FFormatMenu.Visible := APage <> nil;
  FFormulaMenu.Visible := APage <> nil;
  FDataMenu.Visible := APage <> nil;
  FSheetMenu.Visible := APage <> nil;
  Items['Find'].Visible := APage <> nil;
  FBar.Visible := APage <> nil;
  FBar.ShowView(View);
  FPalette.Close;
  if FFindBar.Visible and (FFindBar.View <> View) then
    if View = nil then
      FFindBar.Close
    else
      FFindBar.View := View;
  Works := (View <> nil) and View.Sheet.State.IsWorksheet;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    Item.Enabled := Works;
  end;
  if View = nil then
    Exit;
  View.PopupMenu := FPopup;
  for I := 0 to FSheetMenu.Count - 1 do
    FSheetMenu[I].Enabled := True;
  ShowHidden;
  if Works then
    ShowLook;
end;

{ Such as 0 or #,##0.0 }
function IsPlainNumber(const Pattern: string): Boolean;
var
  I: Integer;
begin
  for I := 1 to Length(Pattern) do
    if not (Pattern[I] in ['0', '#', ',', '.']) then
      Exit(False);
  Result := True;
end;

{ What the active cell looks like }
procedure TSheetCommands.ShowLook;
var
  Look: TCellLook;
  I: Integer;
  Known: Boolean;
begin
  Look := View.Look;
  Items['Bold'].Checked := Look.Bold;
  Items['Italic'].Checked := Look.Italic;
  Items['Underline'].Checked := Look.Underline or Look.DoubleUnderline;
  Items['Strike'].Checked := Look.Strike;
  Items['AlignLeft'].Checked := Look.Horizontal = 'left';
  Items['AlignCenter'].Checked := Look.Horizontal = 'center';
  Items['AlignRight'].Checked := Look.Horizontal = 'right';
  Items['AlignTop'].Checked := Look.Vertical = 'top';
  Items['AlignMiddle'].Checked := Look.Vertical = 'center';
  Items['AlignBottom'].Checked := (Look.Vertical = 'bottom') or (Look.Vertical = '');
  Items['Wrap'].Checked := Look.Wrap;
  Items['IndentLess'].Enabled := Look.Indent > 0;
  Items['Unmerge'].Enabled := View.IsMerged;
  Items['MergeCenter'].Enabled := not View.ActiveArea.IsCell and not View.IsMerged;
  Items['MergeCells'].Enabled := Items['MergeCenter'].Enabled;
  Items['Unfreeze'].Enabled := (View.Sheet.State.FrozenRows > 0) or
    (View.Sheet.State.FrozenColumns > 0);
  FFontMenu.Hint := Look.FontName;
  for I := 0 to FFontMenu.Count - 1 do
    FFontMenu[I].Checked := SameText(FFontMenu[I].Caption, Look.FontName);
  FSizeMenu.Hint := Format('%g', [Look.FontSize]);
  for I := 0 to FSizeMenu.Count - 1 do
    FSizeMenu[I].Checked := FSizeMenu[I].Tag = Look.FontSize;
  Known := False;
  for I := 0 to High(NumberFormats) do
  begin
    FNumberMenu[I].Checked := SameText(Look.NumberFormat, NumberFormats[I]);
    Known := Known or FNumberMenu[I].Checked;
  end;
  Items['NumberOther'].Checked := False;
  FNumberMenu.Hint := '사용자 지정';
  if not Known then
    if IsPercentPattern(Look.NumberFormat) then
      FNumberMenu.Hint := '백분율'
    else if IsDatePattern(Look.NumberFormat) then
      FNumberMenu.Hint := '날짜'
    else if IsPlainNumber(Look.NumberFormat) then
      FNumberMenu.Hint := '숫자';
  FRibbon.SetColor('TextColor', RgbToColor(View.Document.Styles.RgbOf(Look.FontColor, 0)));
  FRibbon.SetColor('FillColor', RgbToColor(View.Document.Styles.RgbOf(Look.Fill, $FFFFFF)));
end;

procedure TSheetCommands.ShowHidden;
var
  I, Shown: Integer;
  Item: TMenuItem;
begin
  FHiddenMenu.Clear;
  Shown := 0;
  for I := 0 to View.Document.SheetCount - 1 do
    if View.Document[I].State.Hidden then
    begin
      Item := NewItem(StringReplace(View.Document[I].State.Name, '&', '&&', [rfReplaceAll]),
        scNone, HiddenClick, FHiddenMenu);
      Item.Tag := I;
      FHiddenMenu.Add(Item);
    end
    else
      Inc(Shown);
  FHiddenMenu.Enabled := FHiddenMenu.Count > 0;
  Items['HideSheet'].Enabled := Shown > 1;
  Items['DeleteSheet'].Enabled := Shown > 1;
  Items['SheetLeft'].Enabled := View.SheetIndex > 0;
  Items['SheetRight'].Enabled := View.SheetIndex < View.Document.SheetCount - 1;
end;

{ Commands }

procedure TSheetCommands.CellClick(Sender: TObject);
var
  Tag: Integer;

  { Asks for a size and sets it }
  procedure AskSize(Axis: TSheetAxis; const Title, Hint: string; Now, Most: Double);
  var
    Text: string;
    Size: Double;
  begin
    Text := Format('%.4g', [Now]);
    if not AskText(Title, Hint, '', Text) then
      Exit;
    if not TryStrToFloat(Trim(Text), Size) or (Size < 0) or (Size > Most) then
      MessageDlg(Format('0부터 %g 사이의 숫자를 적어 주세요.', [Most]), mtInformation, [mbOK], 0)
    else if Size = 0 then
      View.HideLines(Axis, True)
    else
      View.SetLineSize(Axis, Size);
  end;

begin
  if View = nil then
    Exit;
  Tag := TMenuItem(Sender).Tag;
  case Tag of
    0: View.CutToClipboard;
    1: View.CopyToClipboard;
    2: View.PasteFromClipboard;
    3: View.PasteFromClipboard(pkValues);
    4: View.PasteFromClipboard(pkFormats);
    5: View.InsertLines(saRow);
    6: View.InsertLines(saColumn);
    7: View.DeleteLines(saRow);
    8: View.DeleteLines(saColumn);
    9: AskSize(saRow, '행 높이', '포인트로 적습니다. 0은 숨기기입니다.', View.Sheet.RowHeight(
      View.Picture.Row), 409);
    10: View.SetLineSize(saRow, -1);
    11: AskSize(saColumn, '열 너비', '글자 수로 적습니다. 0은 숨기기입니다.', View.Sheet.ColumnWidth(
      View.Picture.Column), 255);
    12: View.FitColumns;
    13, 14: View.HideLines(saRow, Tag = 13);
    15, 16: View.HideLines(saColumn, Tag = 15);
    17: View.FillDown;
    18: View.FillRight;
    19: View.Clear;
    20: View.Clear(False, True);
    21: View.Clear(True, True);
  end;
  FocusView;
end;

procedure TSheetCommands.FontClick(Sender: TObject);
var
  Change: TStyleChange;
  Turned: Boolean;
begin
  if View = nil then
    Exit;
  Change.Clear;
  Turned := not TMenuItem(Sender).Checked;
  case TMenuItem(Sender).Tag of
    0:
      begin
        Change.Fields := [sfBold];
        Change.Bold := Turned;
      end;
    1:
      begin
        Change.Fields := [sfItalic];
        Change.Italic := Turned;
      end;
    2:
      begin
        Change.Fields := [sfUnderline];
        Change.Underline := Turned;
      end;
    3:
      begin
        Change.Fields := [sfStrike];
        Change.Strike := Turned;
      end;
  end;
  View.SetStyle(Change);
end;

procedure TSheetCommands.FontNameClick(Sender: TObject);
var
  Change: TStyleChange;
begin
  if View = nil then
    Exit;
  Change.Clear;
  Change.Fields := [sfFontName];
  Change.FontName := FontNames[TMenuItem(Sender).Tag];
  View.SetStyle(Change);
  FocusView;
end;

procedure TSheetCommands.SetFontSize(Size: Double);
var
  Change: TStyleChange;
begin
  Change.Clear;
  Change.Fields := [sfFontSize];
  Change.FontSize := EnsureRange(Size, 1, 409);
  View.SetStyle(Change);
end;

procedure TSheetCommands.FontSizeClick(Sender: TObject);
var
  Now: Double;
  I: Integer;
begin
  if View = nil then
    Exit;
  Now := View.Look.FontSize;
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
          SetFontSize(Now + 10);
      end;
    1001:
      begin
        I := High(FontSizes);
        while (I > 0) and (FontSizes[I] >= Now) do
          Dec(I);
        if FontSizes[I] < Now then
          SetFontSize(FontSizes[I])
        else
          SetFontSize(Now - 1);
      end;
  else
    SetFontSize(TMenuItem(Sender).Tag);
  end;
  FocusView;
end;

procedure TSheetCommands.ColorClick(Sender: TObject);
const
  Sources: array[0..1] of string = ('TextColor', 'FillColor');
  Nones: array[0..1] of string = ('자동', '채우지 않음');
var
  Rgbs: TPaletteColors;
  Part: TUiPart;
  I, X, Y: Integer;
begin
  if (View = nil) or not View.EndEdit then
    Exit;
  { Below its button when that can be seen }
  Part := FRibbon.FindPart(HintOf(TMenuItem(Sender)));
  X := 12;
  Y := FRibbon.Top + FRibbon.Height + 2;
  if Part <> nil then
  begin
    X := Round(Part.X);
    Y := FRibbon.Top + Round(Part.Y + Part.Height) + 2;
  end;
  SetLength(Rgbs, 60 + Length(UsualColors));
  for I := 0 to High(Rgbs) do
    Rgbs[I] := View.Document.Styles.RgbOf(PaletteColor(I), 0) and $FFFFFF;
  FPalette.Open(Rgbs, Sources[TMenuItem(Sender).Tag], Nones[TMenuItem(Sender).Tag], X, Y);
end;

function TSheetCommands.PaletteColor(Index: Integer): TSheetColor;
begin
  if Index >= 60 then
    Result := RgbColor(UsualColors[Index - 60])
  else if Index < 10 then
    Result := ThemeSheetColor(Index, 0)
  else
    Result := ThemeSheetColor(Index mod 10, PaletteTints[Min(Index mod 10, 3), Index div 10 - 1]);
end;

procedure TSheetCommands.ColorPick(Sender: TObject; Index: Integer);
begin
  if Index < 0 then
    GiveColor(NoSheetColor)
  else
    GiveColor(PaletteColor(Index));
end;

procedure TSheetCommands.GiveColor(const Color: TSheetColor);
var
  Change: TStyleChange;
begin
  if View = nil then
    Exit;
  Change.Clear;
  if FPalette.Source = 'FillColor' then
  begin
    Change.Fields := [sfFill];
    Change.Fill := Color;
  end
  else
  begin
    Change.Fields := [sfFontColor];
    Change.FontColor := Color;
  end;
  FPalette.Close;
  View.SetStyle(Change);
  FocusView;
end;

procedure TSheetCommands.ColorMore(Sender: TObject);
var
  Rgb, Now: LongWord;
begin
  if View = nil then
    Exit;
  Now := View.Document.Styles.RgbOf(View.Look.FontColor, 0);
  if FPalette.Source = 'FillColor' then
    Now := View.Document.Styles.RgbOf(View.Look.Fill, $FFFFFF);
  FColors.Color := RgbToColor(Now);
  if not FColors.Execute then
    Exit;
  { The dialog gives blue first }
  Rgb := LongWord(ColorToRGB(FColors.Color));
  GiveColor(RgbColor(LongWord(RgbToColor(Rgb))));
end;

procedure TSheetCommands.BorderClick(Sender: TObject);
var
  Style: string;
begin
  if View = nil then
    Exit;
  Style := 'thin';
  if TMenuItem(Sender).Tag = 2 then
    Style := 'medium';
  View.SetBorders(BorderKinds[TMenuItem(Sender).Tag], SheetLine(Style, RgbColor(0)));
  FocusView;
end;

procedure TSheetCommands.AlignClick(Sender: TObject);
const
  Horizontal: array[0..2] of string = ('left', 'center', 'right');
  Vertical: array[3..5] of string = ('top', 'center', 'bottom');
var
  Change: TStyleChange;
  Tag: Integer;
begin
  if View = nil then
    Exit;
  Tag := TMenuItem(Sender).Tag;
  Change.Clear;
  case Tag of
    0..2:
      begin
        Change.Fields := [sfHorizontal];
        { The same one again gives back what the kind of the value asks for. }
        Change.Horizontal := '';
        if not TMenuItem(Sender).Checked then
          Change.Horizontal := Horizontal[Tag];
      end;
    3..5:
      begin
        Change.Fields := [sfVertical];
        Change.Vertical := Vertical[Tag];
      end;
    6:
      begin
        Change.Fields := [sfWrap];
        Change.Wrap := not TMenuItem(Sender).Checked;
      end;
  else
    Change.Fields := [sfIndent];
    Change.Indent := EnsureRange(View.Look.Indent + 2 * Tag - 15, 0, 15);
    { Only these can be indented }
    if (View.Look.Horizontal <> 'left') and (View.Look.Horizontal <> 'right') then
    begin
      Include(Change.Fields, sfHorizontal);
      Change.Horizontal := 'left';
    end;
  end;
  View.SetStyle(Change);
end;

procedure TSheetCommands.MergeClick(Sender: TObject);
begin
  if (View <> nil) and (View.IsMerged = (TMenuItem(Sender).Tag = 2)) then
    View.ToggleMerge(TMenuItem(Sender).Tag = 0);
  FocusView;
end;

procedure TSheetCommands.NumberClick(Sender: TObject);
var
  Change: TStyleChange;
  Text: string;
begin
  if View = nil then
    Exit;
  Change.Clear;
  Change.Fields := [sfNumberFormat];
  case TMenuItem(Sender).Tag of
    100:
      begin
        Text := View.Look.NumberFormat;
        if not AskText('표시 형식', '예: #,##0.00  yyyy-mm-dd  0.0%  @', 'General', Text) or
          (Trim(Text) = '') then
          Exit;
        Change.NumberFormat := Trim(Text);
      end;
    101: Change.NumberFormat := '0%';
    102: Change.NumberFormat := '#,##0';
    103:
      begin
        View.ChangeDecimals(1);
        Exit;
      end;
    104:
      begin
        View.ChangeDecimals(-1);
        Exit;
      end;
  else
    Change.NumberFormat := NumberFormats[TMenuItem(Sender).Tag];
  end;
  View.SetStyle(Change);
  FocusView;
end;

procedure TSheetCommands.SumClick(Sender: TObject);
begin
  if View <> nil then
    View.InsertFunction(SumFunctions[TMenuItem(Sender).Tag]);
end;

procedure TSheetCommands.FunctionClick(Sender: TObject);
begin
  if View <> nil then
    View.TypeFunction(TMenuItem(Sender).Hint);
end;

procedure TSheetCommands.DataClick(Sender: TObject);
begin
  if View = nil then
    Exit;
  if TMenuItem(Sender).Tag = 2 then
  begin
    if View.EndEdit then
      FFindBar.Open(View);
    Exit;
  end;
  View.Sort(TMenuItem(Sender).Tag = 1);
  FocusView;
end;

procedure TSheetCommands.FreezeClick(Sender: TObject);
begin
  if View = nil then
    Exit;
  case TMenuItem(Sender).Tag of
    0:
      if (View.Picture.Row = 0) and (View.Picture.Column = 0) then
        MessageDlg('고정할 행의 아래나 열의 오른쪽에 있는 셀을 먼저 골라 주세요.', mtInformation, [mbOK], 0)
      else
        View.Freeze(View.Picture.Row, View.Picture.Column);
    1: View.Freeze(1, 0);
    2: View.Freeze(0, 1);
  else
    View.Freeze(0, 0);
  end;
  FocusView;
end;

{ Sheets }

procedure TSheetCommands.ListSheets(Names: TStrings; out Active: Integer);
var
  I: Integer;
begin
  Active := 0;
  Names.Clear;
  for I := 0 to View.Document.SheetCount - 1 do
    if not View.Document[I].State.Hidden then
    begin
      if I = View.SheetIndex then
        Active := Names.Count;
      Names.Add(View.Document[I].State.Name);
    end;
end;

procedure TSheetCommands.SelectSheet(Index: Integer);
var
  I: Integer;
begin
  for I := 0 to View.Document.SheetCount - 1 do
    if not View.Document[I].State.Hidden then
    begin
      if Index = 0 then
      begin
        View.SheetIndex := I;
        Exit;
      end;
      Dec(Index);
    end;
end;

procedure TSheetCommands.SheetClick(Sender: TObject);
begin
  if View = nil then
    Exit;
  case TMenuItem(Sender).Tag of
    0: AddSheet;
    1: RenameSheet;
    2: DeleteSheet;
    3: View.MoveSheet(-1);
    4: View.MoveSheet(1);
    5: View.HideSheet;
    6: View.StepSheet(-1);
    7: View.StepSheet(1);
  end;
end;

procedure TSheetCommands.HiddenClick(Sender: TObject);
begin
  if View <> nil then
    View.ShowSheet(TMenuItem(Sender).Tag);
end;

procedure TSheetCommands.AddSheet;
begin
  View.AddSheet;
end;

procedure TSheetCommands.RenameSheet;
var
  Name: string;
begin
  if not View.EndEdit then
    Exit;
  Name := View.Sheet.State.Name;
  if AskText('시트 이름', '', '', Name) and (Trim(Name) <> '') then
    View.RenameSheet(Trim(Name));
  FocusView;
end;

procedure TSheetCommands.DeleteSheet;
begin
  { It can be undone, so there is no question. }
  View.DeleteSheet;
end;

function TSheetCommands.SumText: string;
var
  Sums: TSheetSums;

  { Written as the active cell writes its numbers }
  function Written(Value: Double): string;
  begin
    Result := '';
    if IsPlainNumber(View.Look.NumberFormat) or IsPercentPattern(View.Look.NumberFormat) or
      (Pos('₩', View.Look.NumberFormat) > 0) then
      Result := Trim(FormatSheetValue(NumberValue(Value), View.Look.NumberFormat, False).Text);
    if Result = '' then
      Result := GeneralText(Value);
  end;

begin
  Result := '';
  if not View.Sheet.State.IsWorksheet then
    Exit;
  Sums := View.Sums;
  if Sums.Filled < 2 then
    Exit;
  Result := Format('개수: %d', [Sums.Filled]);
  if Sums.Numbers > 0 then
    Result := Format('평균: %s   %s   합계: %s', [Written(Sums.Sum / Sums.Numbers), Result,
      Written(Sums.Sum)]);
end;

{ TOfficeSheet }

constructor TOfficeSheet.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TSheetCommands(AddFormat(TSheetCommands));
end;

function TOfficeSheet.GetView: TSheetView;
begin
  Result := FTools.View;
end;

end.
