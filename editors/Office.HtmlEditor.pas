{ The commands for HTML: the menus, the panels for the style of an element and of the page, the
  search bar and the presentation. After apps/html/src/renderer (App.tsx, components/StylePanel,
  FloatToolbar, InsertMenu and FindBar, tweaks/HtmlTweaksPanel) }
unit Office.HtmlEditor;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Forms, Vcl.StdCtrls, Vcl.Menus,
  Office.Ui, Office.Json, Office.HtmlView, Office.HtmlPreview, Office.Html.Edit,
  Office.Html.Page, Office.Editor, Office.Chrome, Office.Panels, Office.Fields;

type
  THtmlPanelEvent = procedure(Sender: TObject; const Command: string) of object;

  { What the element that is selected looks like }
  THtmlStylePanel = class(TFieldPanel)
  private
    FView: THtmlView;
    FKeepsRatio: Boolean;
    FOnCommand: THtmlPanelEvent;
    procedure BuildBox(IsImage: Boolean);
    procedure BuildImage;
    procedure BuildText;
    procedure ChangeSize(const Name: string; Value: Double);
  protected
    procedure Build; override;
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
    procedure Pressed(const Name: string; Tag: Integer); override;
    procedure Picked(const Name: string; Index: Integer); override;
    procedure Slid(const Name: string; Value: Double; IsDone: Boolean); override;
    procedure ColorPicked(const Name, Color: string); override;
    procedure Typed(const Name, Text: string); override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure ShowView(AView: THtmlView);
    property View: THtmlView read FView;
    { What needs a dialog or another tab }
    property OnCommand: THtmlPanelEvent read FOnCommand write FOnCommand;
  end;

  { Colors, sizes and spaces for all of the page }
  THtmlTweaksPanel = class(TFieldPanel)
  private
    FView: THtmlView;
    FTweaks: THtmlTweaks;
    { The page before the panel opened, and what the last change made of it }
    FBefore, FMade: string;
    procedure Apply;
  protected
    procedure Build; override;
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
    procedure Pressed(const Name: string; Tag: Integer); override;
    procedure Slid(const Name: string; Value: Double; IsDone: Boolean); override;
    procedure ColorPicked(const Name, Color: string); override;
  public
    procedure ShowView(AView: THtmlView);
    property View: THtmlView read FView;
  end;

  THtmlFindBar = class(TFindBar)
  private
    { The preview was alone before the bar opened. }
    FWasPreview: Boolean;
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  public
    procedure OpenFor(AView: THtmlView);
    procedure Close; override;
  end;

  { The page alone on the screen. It works as it does for its readers. }
  THtmlShowForm = class(TForm)
  private
    FPreview: THtmlPreview;
    FSlide: Integer;
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure PageMessage(Sender: TObject; Message_: TJson);
  public
    constructor CreateFor(AOwner: TComponent; View: THtmlView);
    { Returns when the user has left. }
    procedure Run;
    property Preview: THtmlPreview read FPreview;
  end;

  { An HTML document }
  THtmlPage = class(TDocumentPage)
  private
    FView: THtmlView;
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
    procedure EndEdit; override;
    function IsTyping: Boolean; override;
    procedure FocusEditor; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    property View: THtmlView read FView;
  end;

  { The menus "넣기", "요소" and "슬라이드". They work on the document in front. }
  THtmlCommands = class(TOfficeCommands)
  private
    FInsertMenu, FElementMenu, FSlideMenu, FTemplateMenu, FDeviceMenu: TMenuItem;
    FSlidePopup: TPopupMenu;
    FFindBar: THtmlFindBar;
    FPanel: THtmlStylePanel;
    FTweaks: THtmlTweaksPanel;
    FPage: TDocumentPage;
    { The page whose picture was opened to be changed }
    FReload: THtmlView;
    FShowsStyle, FShowsTweaks: Boolean;
    FNote: string;
    FNoteEnd: QWord;
    { The slide that the popup menu is for }
    FMenuSlide: Integer;
    FItems: TStringList;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    function GetItem(const Name: string): TMenuItem;
    function GetNote: string;
    function GetView: THtmlView;
    procedure DeviceClick(Sender: TObject);
    procedure EditClick(Sender: TObject);
    procedure ExportPageClick(Sender: TObject);
    procedure ExportPdfClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure InsertClick(Sender: TObject);
    procedure ModeClick(Sender: TObject);
    procedure NextModeClick(Sender: TObject);
    procedure PanelClick(Sender: TObject);
    procedure PanelClose(Sender: TObject);
    procedure PanelCommand(Sender: TObject; const Command: string);
    procedure PictureClick(Sender: TObject);
    procedure PresentClick(Sender: TObject);
    procedure SlideClick(Sender: TObject);
    procedure TemplateClick(Sender: TObject);
    procedure ViewCommand(Sender: TObject; const Command: string);
    procedure ViewFlush(Sender: TObject);
    procedure ViewProblem(Sender: TObject; const Text: string);
    procedure ViewSlideMenu(Sender: TObject; Index, X, Y: Integer);
    function AskPicture(out Name: string): Boolean;
    procedure Changed;
    procedure Finished;
    procedure Tell(const Text: string);
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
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
    function StatusText: string; override;
    { Also puts what is not only for HTML into the menus "파일", "편집" and "보기" }
    procedure AddTools(Ribbon: TRibbon; FileMenu, PrintItem, EditMenu, ViewMenu, ZoomIn, ZoomOut,
      ZoomReset: TMenuItem);
    { The document in front, or nil when it is no HTML }
    procedure ShowPage(APage: TDocumentPage); override;
    procedure Present;
    procedure Print; override;
    { For the bar below: where one is, and how much there is }
    function PlaceText: string;
    property FindBar: THtmlFindBar read FFindBar;
    property Panel: THtmlStylePanel read FPanel;
    property Tweaks: THtmlTweaksPanel read FTweaks;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property View: THtmlView read GetView;
    { What the user should know, for a few seconds }
    property Note: string read GetNote;
    { Something else is to be seen. }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { HTML documents as a component. See TOfficeEditor. }
  TOfficeHtml = class(TOfficeEditor)
  private
    FTools: THtmlCommands;
    function GetView: THtmlView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: THtmlCommands read FTools;
    { The document in front, or nil }
    property View: THtmlView read GetView;
  end;

var
  { The presentation while it runs }
  HtmlShowForm: THtmlShowForm;

implementation

uses
{$ifdef DARWIN}
  CocoaAll,
{$endif}
  Math, StrUtils, System.UITypes, Vcl.CodeEditor, Office.Html.Assets, Office.Html.Slides,
  Office.Html.Templates, Office.Image.Codec, Office.PdfPrint, Office.Prompt;

const
  PictureFilter = '이미지|*.png;*.jpg;*.jpeg;*.gif;*.webp;*.svg;*.bmp;*.avif';
  NeedsFile = '이미지를 바꾸거나 편집하기 전에 파일을 저장하세요';
  Weights: array[0..5] of string = ('300', '400', '500', '600', '700', '800');
  Fits: array[0..3] of string = ('fill', 'contain', 'cover', 'none');
  FitNames: array[0..3] of string = ('늘리기', '전체 표시', '잘라서 채우기', '원본 크기');
  Aligns: array[0..3] of string = ('left', 'center', 'right', 'justify');
  AlignNames: array[0..3] of string = ('왼쪽', '가운데', '오른쪽', '양쪽');

function ListOf(const Names: array of string): TStringArray;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Names));
  for I := 0 to High(Names) do
    Result[I] := Names[I];
end;

{ Numbers of a style have a point, whatever the system uses. }
function ReadNumber(const Text: string; out Value: Double): Boolean;
var
  Place: Integer;
begin
  Val(Trim(Text), Value, Place);
  Result := (Trim(Text) <> '') and (Place = 0) and not IsNan(Value) and not IsInfinite(Value);
end;

function NumberText(Value: Double): string;
var
  Settings: TFormatSettings;
begin
  Settings := DefaultFormatSettings;
  Settings.DecimalSeparator := '.';
  Result := FormatFloat('0.####', Value, Settings);
end;

{ THtmlStylePanel }

constructor THtmlStylePanel.Create(AOwner: TComponent);
begin
  FKeepsRatio := True;
  inherited Create(AOwner);
end;

procedure THtmlStylePanel.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FView) then
    FView := nil;
end;

procedure THtmlStylePanel.ShowView(AView: THtmlView);
begin
  if AView <> FView then
  begin
    EndFields;
    FView := AView;
    if AView <> nil then
      AView.FreeNotification(Self);
  end;
  Title := '스타일';
  if (FView <> nil) and (FView.Element <> nil) then
    if FView.Extras <> nil then
      Title := Format('%d개 선택', [Length(FView.SelectedSids)])
    else
      Title := '<' + FView.Element.Tag + '>';
  if Visible then
    Renew;
end;

procedure THtmlStylePanel.Build;
var
  IsImage: Boolean;
begin
  if (FView = nil) or (FView.Element = nil) then
  begin
    AddHint('미리보기에서 요소를 클릭해 선택, 더블클릭으로 텍스트 편집, Shift+클릭으로 여러 개를 ' +
      '선택하세요.');
    Exit;
  end;
  if FView.State = esMade then
  begin
    AddHint('이 요소는 페이지 스크립트가 생성한 것으로 소스에 없습니다. 소스에서 편집하세요.');
    Exit;
  end;
  if FView.State = esChanged then
    AddHint('페이지 스크립트가 이 요소를 변경했습니다. 소스에 쓴 편집이 스크립트에 의해 덮어써질 ' +
      '수 있습니다.');
  AddButton(0, 4, 'up', '위로').Enabled := FView.CanMove(False);
  AddButton(1, 4, 'down', '아래로').Enabled := FView.CanMove(True);
  AddButton(2, 4, 'duplicate', '복제').Enabled := FView.Extras = nil;
  AddButton(3, 4, 'delete', '삭제');
  EndRow;
  if FView.CanEditText or (FView.Pending <> nil) then
  begin
    AddButton(0, 2, 'edit', '텍스트 편집').Enabled := FView.CanEditText;
    AddButton(1, 2, 'revert', '되돌리기').Enabled := FView.Pending <> nil;
    EndRow;
  end;
  if FView.Computed = nil then
  begin
    AddHint('스타일은 미리보기가 보일 때 고칠 수 있습니다.');
    Exit;
  end;
  IsImage := FView.Element.Tag = 'img';
  if IsImage then
    BuildImage
  else
    BuildText;
  BuildBox(IsImage);
end;

procedure THtmlStylePanel.BuildText;
var
  Weight: string;
  Names: TStringArray;
  I: Integer;
begin
  AddLabel('타이포그래피');
  AddEdit(0, 'font-size', '글자 크기', FView.StyleOf('fontSize'));
  EndEdits;
  Weight := FView.StyleOf('fontWeight');
  AddButton(0, 4, 'smaller', '가−').Hint := '글꼴 크기 줄이기';
  AddButton(1, 4, 'larger', '가+').Hint := '글꼴 크기 키우기';
  AddButton(2, 4, 'bold', '굵게').Checked := StrToIntDef(Weight, 400) >= 600;
  AddButton(3, 4, 'italic', '기울임').Checked := FView.StyleOf('fontStyle') = 'italic';
  EndRow;
  for I := 0 to High(Aligns) do
    AddButton(I, 4, 'align', AlignNames[I], I).Checked := FView.StyleOf('textAlign') = Aligns[I];
  EndRow;
  Names := ListOf(Weights);
  I := AnsiIndexStr(Weight, Weights);
  if I < 0 then
  begin
    SetLength(Names, Length(Names) + 1);
    I := High(Names);
    Names[I] := Weight;
  end;
  AddList('weight', '굵기', Names, I);
  AddColors('color', '색상', FView.StyleOf('color'));
end;

procedure THtmlStylePanel.BuildImage;
var
  I: Integer;
begin
  AddButton(0, 2, 'replace', '이미지 바꾸기…');
  AddButton(1, 2, 'picture', '이미지 편집…').Hint := '자르기와 배경 제거는 이미지 탭에서 합니다';
  EndRow;
  AddButton(0, 2, 'turn', '왼쪽으로 회전', 0);
  AddButton(1, 2, 'turn', '오른쪽으로 회전', 1);
  EndRow;
  AddButton(0, 2, 'flip', '좌우 반전', 1);
  AddButton(1, 2, 'flip', '상하 반전', 0);
  EndRow;
  I := ImageAlignOf(FView.StyleOf('marginLeft'), FView.StyleOf('marginRight'));
  AddButton(0, 3, 'place', '왼쪽', -1).Checked := I = -1;
  AddButton(1, 3, 'place', '가운데', 0).Checked := I = 0;
  AddButton(2, 3, 'place', '오른쪽', 1).Checked := I = 1;
  EndRow;
  AddEdit(0, 'alt', '대체 텍스트', FView.PictureOf('alt'), 1);
  EndEdits;
  AddList('fit', '맞춤', ListOf(FitNames), Max(0, AnsiIndexStr(FView.StyleOf('objectFit'),
    Fits)));
  if StrToIntDef(FView.PictureOf('naturalWidth'), 0) > 0 then
    AddFact('원본 이미지 크기', FView.PictureOf('naturalWidth') + ' × ' +
      FView.PictureOf('naturalHeight'));
end;

procedure THtmlStylePanel.BuildBox(IsImage: Boolean);
var
  Value: Double;
begin
  AddLabel('크기');
  AddEdit(0, 'width', '너비', FView.StyleOf('width'));
  AddEdit(1, 'height', '높이', FView.StyleOf('height'));
  EndEdits;
  if IsImage then
  begin
    AddCheck('ratio', '가로세로 비율 고정', FKeepsRatio);
    AddButton(0, 1, 'size', '크기 다시 설정');
    EndRow;
  end;
  if not IsImage then
    AddColors('background', '배경색', FView.StyleOf('background'), True);
  if not ReadNumber(FView.StyleOf('opacity'), Value) then
    Value := 1;
  AddSlide('opacity', '불투명도', Round(Value * 100), 0, 100, 5, '%');
  AddEdit(0, 'border-radius', '모서리', FView.StyleOf('borderRadius'));
  AddEdit(1, 'padding', '여백', FView.StyleOf('padding'));
  EndEdits;
  if FView.HasTextRun and (FView.Extras = nil) then
  begin
    AddLabel('텍스트');
    AddMemo('text', FView.TextRun);
  end;
  AddEdit(0, 'css', '사용자 지정 스타일', '', 1);
  EditOf('css').TextHint := 'letter-spacing: 2px; box-shadow: …';
  EndEdits;
end;

procedure THtmlStylePanel.Pressed(const Name: string; Tag: Integer);
var
  Settings: THtmlSettings;
  Turn: TImageTurn;
  Size: Double;
  Text: string;
begin
  if (FView = nil) or (FView.Element = nil) then Exit;
  Settings := nil;
  if Name = 'up' then
    FView.MoveSelected(False)
  else if Name = 'down' then
    FView.MoveSelected(True)
  else if Name = 'duplicate' then
    FView.DuplicateSelected
  else if Name = 'delete' then
    FView.RemoveSelected
  else if Name = 'edit' then
    FView.EditText
  else if Name = 'revert' then
    FView.RevertStyles
  else if Name = 'bold' then
    FView.SetStyleValue('font-weight', IfThen(StrToIntDef(FView.StyleOf('fontWeight'), 400) >= 600,
      '400', '700'))
  else if Name = 'italic' then
    FView.SetStyleValue('font-style', IfThen(FView.StyleOf('fontStyle') = 'italic', 'normal',
      'italic'))
  else if (Name = 'smaller') or (Name = 'larger') then
  begin
    if not ReadNumber(FView.StyleOf('fontSize'), Size) or (Size <= 0) then
      Size := 16;
    if Name = 'larger' then
      Size := Size + 2
    else if Size - 2 < 8 then
      Size := 8
    else
      Size := Size - 2;
    FView.SetStyleValue('font-size', NumberText(Size) + 'px');
  end
  else if Name = 'align' then
    FView.SetStyleValue('text-align', Aligns[Tag])
  else if Name = 'place' then
    FView.SetStyles(ImageAlignSettings(Tag))
  else if (Name = 'turn') or (Name = 'flip') then
  begin
    Turn := ReadImageTurn(FView.StyleOf('transform'));
    if Name = 'turn' then
      Turn := TurnedImage(Turn, Tag = 1)
    else
      Turn := FlippedImage(Turn, Tag = 1);
    Text := ImageTurnText(Turn);
    if Text = '' then
      AddNoSetting(Settings, 'transform')
    else
      AddSetting(Settings, 'transform', Text);
    FView.SetStyles(Settings);
  end
  else if Name = 'size' then
  begin
    AddNoSetting(Settings, 'width');
    AddNoSetting(Settings, 'height');
    FView.SetStyles(Settings);
  end
  else if Name = 'ratio' then
    FKeepsRatio := not FKeepsRatio
  else if Assigned(FOnCommand) then
    FOnCommand(Self, Name);
end;

procedure THtmlStylePanel.Picked(const Name: string; Index: Integer);
begin
  if FView = nil then Exit;
  if Name = 'fit' then
    FView.SetStyleValue('object-fit', Fits[Index])
  { The one below these is what the page has already. }
  else if (Name = 'weight') and (Index <= High(Weights)) then
    FView.SetStyleValue('font-weight', Weights[Index]);
end;

procedure THtmlStylePanel.Slid(const Name: string; Value: Double; IsDone: Boolean);
begin
  if (FView <> nil) and (FView.Element <> nil) then
    FView.SetStyleValue(Name, NumberText(Value / 100));
end;

procedure THtmlStylePanel.ColorPicked(const Name, Color: string);
begin
  if FView = nil then Exit;
  if Name = 'background' then
    FView.SetStyles(BackgroundSettings(Color, FView.StyleOf('backgroundImage')))
  else if Color <> '' then
    FView.SetStyleValue(Name, Color);
end;

procedure THtmlStylePanel.ChangeSize(const Name: string; Value: Double);
var
  Settings: THtmlSettings;
  Wide, High: Double;
begin
  Settings := nil;
  AddSetting(Settings, Name, NumberText(Value) + 'px');
  if FKeepsRatio and (FView.Element.Tag = 'img') and ReadNumber(FView.StyleOf('width'), Wide) and
    ReadNumber(FView.StyleOf('height'), High) and (Wide > 0) and (High > 0) then
    if Name = 'width' then
      AddSetting(Settings, 'height', IntToStr(Round(Value * High / Wide)) + 'px')
    else
      AddSetting(Settings, 'width', IntToStr(Round(Value * Wide / High)) + 'px');
  FView.SetStyles(Settings);
end;

procedure THtmlStylePanel.Typed(const Name, Text: string);
var
  Value: Double;
begin
  if (FView = nil) or (FView.Element = nil) then Exit;
  if Name = 'text' then
    FView.SetElementText(StringReplace(Text, #13#10, #10, [rfReplaceAll]))
  else if Name = 'alt' then
    FView.SetAttribute('alt', Text)
  else if Name = 'css' then
  begin
    if Trim(Text) <> '' then
      FView.SetStyles(ReadDeclarations(Trim(Text)));
  end
  else if ReadNumber(Text, Value) and (Value >= Ord(Name = 'font-size')) and (Value <= 5000) then
    if (Name = 'width') or (Name = 'height') then
      ChangeSize(Name, Value)
    else
      FView.SetStyleValue(Name, NumberText(Value) + 'px');
end;

{ THtmlTweaksPanel }

procedure THtmlTweaksPanel.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FView) then
    FView := nil;
end;

procedure THtmlTweaksPanel.ShowView(AView: THtmlView);
begin
  if AView <> FView then
  begin
    FView := AView;
    FTweaks := DefaultTweaks;
    if AView <> nil then
    begin
      AView.FreeNotification(Self);
      FBefore := AView.Text;
      FMade := FBefore;
    end;
  end;
  Title := '스타일 미세 조정';
  if Visible then
    Renew;
end;

procedure THtmlTweaksPanel.Build;
const
  Spaces: array[0..2] of string = ('촘촘', '보통', '여유');
  Corners: array[0..2] of string = ('직각', '보통', '둥글게');
var
  Each: THtmlPalette;
  I: Integer;
begin
  if FView = nil then Exit;
  AddHint('팔레트, 글꼴, 여백을 바로 바꿉니다.');
  AddLabel('색상 팔레트');
  for Each := Low(THtmlPalette) to High(THtmlPalette) do
  begin
    AddButton(Ord(Each) mod 2, 2, 'palette', PaletteNames[Each], Ord(Each)).Checked :=
      FTweaks.Palette = Each;
    if Ord(Each) mod 2 = 1 then
      EndRow;
  end;
  AddColors('accent', '강조색', FTweaks.Accent);
  AddSlide('scale', '글꼴 크기', FTweaks.FontScale, 85, 125, 5, '%');
  { In hundredths, as the sliders show whole numbers }
  AddSlide('line', '줄간격', Round(FTweaks.LineHeight * 100), 135, 185, 5, '%');
  AddLabel('여백 밀도');
  for I := 0 to 2 do
    AddButton(I, 3, 'density', Spaces[I], I).Checked := FTweaks.Density = I;
  EndRow;
  AddLabel('모서리 둥글기');
  for I := 0 to 2 do
    AddButton(I, 3, 'radius', Corners[I], I).Checked := FTweaks.Radius = I;
  EndRow;
  AddButton(0, 1, 'reset', '원래대로');
  EndRow;
end;

procedure THtmlTweaksPanel.Apply;
begin
  if FView = nil then Exit;
  if FView.Text <> FMade then
    { Someone has changed the page in between. That stays. }
    FBefore := '';
  FView.ApplyTweaks(FTweaks);
  FMade := FView.Text;
end;

procedure THtmlTweaksPanel.Pressed(const Name: string; Tag: Integer);
begin
  if FView = nil then Exit;
  if Name = 'reset' then
  begin
    FTweaks := DefaultTweaks;
    if (FBefore <> '') and (FView.Text = FMade) then
    begin
      if FView.Text <> FBefore then
        FView.ReplaceRange(0, Length(FView.Text), FBefore);
      FMade := FView.Text;
    end
    else
      Apply;
    Exit;
  end;
  if Name = 'palette' then
  begin
    FTweaks.Palette := THtmlPalette(Tag);
    FTweaks.Accent := PaletteColors[FTweaks.Palette, 4];
  end
  else if Name = 'density' then
    FTweaks.Density := Tag
  else if Name = 'radius' then
    FTweaks.Radius := Tag;
  Apply;
end;

procedure THtmlTweaksPanel.Slid(const Name: string; Value: Double; IsDone: Boolean);
begin
  if Name = 'scale' then
    FTweaks.FontScale := Round(Value)
  else
    FTweaks.LineHeight := Round(Value) / 100;
  { One step to undo for one move }
  if IsDone then
    Apply;
end;

procedure THtmlTweaksPanel.ColorPicked(const Name, Color: string);
begin
  if Color = '' then Exit;
  FTweaks.Accent := Color;
  Apply;
end;

{ THtmlFindBar }

{ What is found is shown in the source, so there must be one. }
procedure THtmlFindBar.OpenFor(AView: THtmlView);
begin
  if not Visible or (View <> AView) then
    FWasPreview := AView.Mode = vmPreview;
  if AView.Mode = vmPreview then
    AView.Mode := vmSplit;
  Open(AView);
end;

procedure THtmlFindBar.Close;
var
  Old: THtmlView;
begin
  if not Visible then Exit;
  Old := THtmlView(View);
  View := nil;
  inherited Close;
  if Old = nil then Exit;
  if FWasPreview and (Old.Mode = vmSplit) then
    Old.Mode := vmPreview;
  Old.FocusView;
end;

function THtmlFindBar.SelectedText: string;
begin
  Result := THtmlView(View).Source.SelText;
end;

function THtmlFindBar.Search(const Text: string; Backward: Boolean): Boolean;
begin
  Result := THtmlView(View).Find(Text, MatchCase, Backward);
end;

function THtmlFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := THtmlView(View).ReplaceAll(Text, Replacement, MatchCase);
end;

procedure THtmlFindBar.ReplaceFound(const Text, Replacement: string);
var
  Selected: string;
begin
  Selected := SelectedText;
  if (Selected = Text) or not MatchCase and AnsiSameText(Selected, Text) then
    THtmlView(View).ReplaceSelection(Replacement);
end;

{ THtmlShowForm }

constructor THtmlShowForm.CreateFor(AOwner: TComponent; View: THtmlView);
begin
  CreateNew(AOwner);
  BorderStyle := bsNone;
  Color := clWhite;
  Caption := '프레젠테이션';
  SetBounds(0, 0, Screen.Width, Screen.Height);
  KeyPreview := True;
  OnKeyDown := FormKeyDown;
  FSlide := View.Slide;
  FPreview := THtmlPreview.Create(Self);
  FPreview.Align := alClient;
  FPreview.Parent := Self;
  FPreview.FileName := View.FileName;
  FPreview.OnMessage := PageMessage;
  FPreview.OnLink := View.OnLink;
  FPreview.Stage(PlainStage(1));
  FPreview.ShowPage(View.PageForShow);
end;

procedure THtmlShowForm.PageMessage(Sender: TObject; Message_: TJson);
var
  Kind: string;
  Order: TJson;
begin
  if (Message_.Find('type') = nil) or not IsText(Message_.Find('type')) then Exit;
  Kind := Message_.Find('type').AsString;
  if Kind = 'gx:ready' then
  begin
    Order := TJson.CreateObject;
    Order.Put('type', 'gx:setMode');
    Order.Put('mode', 'browse');
    FPreview.Send(Order);
    if FSlide > 0 then
    begin
      Order := TJson.CreateObject;
      Order.Put('type', 'gx:goToSlide');
      Order.Put('index', FSlide * 1.0);
      FPreview.Send(Order);
      { Links may load the page anew, and that begins at its start. }
      FSlide := 0;
    end;
    FPreview.FocusPage;
  end
  else if (Kind = 'gx:keyCommand') and IsText(Message_.Find('command')) then
    if AnsiIndexStr(Message_.Find('command').AsString, ['escape', 'present', 'presentHere']) >= 0
    then
      ModalResult := mrCancel;
end;

procedure THtmlShowForm.FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Key <> vkEscape) and (Key <> vkF5) then Exit;
  Key := 0;
  ModalResult := mrCancel;
end;

procedure THtmlShowForm.Run;
{$ifdef DARWIN}
var
  Old: NSApplicationPresentationOptions;
{$endif}
begin
{$ifdef DARWIN}
  { Without the menu bar and the Dock, as they would lie over the page }
  Old := NSApplication(NSApp).presentationOptions;
  NSApplication(NSApp).setPresentationOptions(NSApplicationPresentationHideDock or
    NSApplicationPresentationHideMenuBar);
  try
    ShowModal;
  finally
    NSApplication(NSApp).setPresentationOptions(Old);
  end;
{$else}
  ShowModal;
{$endif}
end;

{ THtmlPage }

procedure THtmlPage.MakeView;
begin
  FView := THtmlView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OnChange := StateChanged;
  FView.OnSelect := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
  FView.NewPage;
end;

procedure THtmlPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnSelect := nil;
  FView.OnZoom := nil;
  FView.OnFlush := nil;
  FView.OnProblem := nil;
  FView.OnCommand := nil;
  FView.OnSlideMenu := nil;
end;

function THtmlPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function THtmlPage.GetModified: Boolean;
begin
  Result := FView.Modified;
end;

procedure THtmlPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure THtmlPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function THtmlPage.Kind: string;
begin
  Result := 'html';
end;

class function THtmlPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.html') or
    SameText(ExtractFileExt(AFileName), '.htm');
end;

procedure THtmlPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := 'HTML 문서|*.html;*.htm';
  Dialog.DefaultExt := 'html';
end;

procedure THtmlPage.EndEdit;
begin
  FView.Flush;
end;

function THtmlPage.IsTyping: Boolean;
begin
  Result := FView.IsTyping;
end;

procedure THtmlPage.FocusEditor;
begin
  FView.FocusView;
end;

function THtmlPage.CanUndo: Boolean;
begin
  Result := FView.CanUndo;
end;

function THtmlPage.CanRedo: Boolean;
begin
  Result := FView.CanRedo;
end;

procedure THtmlPage.Undo;
begin
  FView.Undo;
end;

procedure THtmlPage.Redo;
begin
  FView.Redo;
end;

function THtmlPage.Percent: Integer;
begin
  Result := FView.Zoom;
end;

procedure THtmlPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Zoom := 100
  else
    FView.Zoom := Round(FView.Zoom * Factor);
end;

{ THtmlCommands }

constructor THtmlCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.FileMenu, AEditor.PrintItem, AEditor.EditMenu,
    AEditor.ViewMenu, AEditor.ZoomInItem, AEditor.ZoomOutItem, AEditor.ZoomResetItem);
  OnShow := AEditor.PartChanged;
  FPanel.Parent := AEditor.Stage;
  FTweaks.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  Host := AEditor;
end;

class function THtmlCommands.PageClass: TDocumentPageClass;
begin
  Result := THtmlPage;
end;

class function THtmlCommands.NewName: string;
begin
  Result := '제목 없는 HTML';
end;

class function THtmlCommands.NewCaption: string;
begin
  Result := '새 HTML 문서';
end;

class function THtmlCommands.Masks: string;
begin
  Result := '*.html;*.htm';
end;

class function THtmlCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure THtmlCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(PlaceText);
end;

function THtmlCommands.StatusText: string;
begin
  Result := Note;
end;

constructor THtmlCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
  Colors: TColorDialog);
const
  Devices: array[THtmlDevice] of string = ('데스크톱', '태블릿', '휴대폰', '인쇄 용지');
  SlideNames: array[0..4] of string = ('새 슬라이드', '슬라이드 복제', '위로 이동', '아래로 이동',
    '슬라이드 삭제');
var
  Device: THtmlDevice;
  Item: TMenuItem;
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

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FShowsStyle := True;
  FInsertMenu := NewMenu('넣기');
  FElementMenu := NewMenu('요소');
  FSlideMenu := NewMenu('슬라이드');

  Add(FInsertMenu, 'Heading', '제목', InsertClick, Ord(niHeading));
  Add(FInsertMenu, 'Paragraph', '단락', InsertClick, Ord(niParagraph));
  Add(FInsertMenu, 'Picture', '이미지...', PictureClick, 0);
  Add(FInsertMenu, 'PictureUrl', 'URL에서 이미지...', PictureClick, 1);
  Add(FInsertMenu, 'Table', '표...', InsertClick, Ord(niTable));
  Add(FInsertMenu, 'List', '목록', InsertClick, Ord(niList));
  Add(FInsertMenu, 'Button', '버튼', InsertClick, Ord(niButton));
  Add(FInsertMenu, 'Section', '섹션', InsertClick, Ord(niSection));
  Add(FInsertMenu, 'Divider', '구분선', InsertClick, Ord(niDivider));
  Line(FInsertMenu);
  FTemplateMenu := Add(FInsertMenu, 'Templates', '서식', nil);
  for I := 0 to TemplateCount - 1 do
    Add(FTemplateMenu, 'Template' + IntToStr(I), TemplateNames[I], TemplateClick, I);
  Add(FInsertMenu, 'Skeleton', '스켈레톤 삽입', TemplateClick, -1);

  { The keys for these are those of the page and of the source, which know what is typed into. }
  Add(FElementMenu, 'EditText', '텍스트 편집', EditClick, 0);
  Add(FElementMenu, 'Bold', '굵게', EditClick, 1);
  Add(FElementMenu, 'Italic', '기울임', EditClick, 2);
  Line(FElementMenu);
  Add(FElementMenu, 'Cut', '잘라내기', EditClick, 3);
  Add(FElementMenu, 'Copy', '복사', EditClick, 4);
  Add(FElementMenu, 'Paste', '붙여넣기', EditClick, 5);
  Add(FElementMenu, 'PastePlain', '글자만 붙여넣기', EditClick, 6);
  Line(FElementMenu);
  Add(FElementMenu, 'MoveUp', '위로 이동', EditClick, 7);
  Add(FElementMenu, 'MoveDown', '아래로 이동', EditClick, 8);
  Add(FElementMenu, 'Duplicate', '요소 복제', EditClick, 9);
  Add(FElementMenu, 'Delete', '요소 삭제', EditClick, 10);
  Line(FElementMenu);
  Add(FElementMenu, 'Replace', '이미지 바꾸기...', PictureClick, 2);
  Add(FElementMenu, 'EditPicture', '이미지 편집...', PictureClick, 3);

  FSlidePopup := TPopupMenu.Create(Self);
  for I := 0 to High(SlideNames) do
  begin
    if I in [2, 4] then
    begin
      Line(FSlideMenu);
      FSlidePopup.Items.Add(NewItem('-', scNone, nil, Self));
    end;
    Add(FSlideMenu, 'Slide' + IntToStr(I), SlideNames[I], SlideClick, I);
    Item := NewItem(SlideNames[I], scNone, SlideClick, Self);
    { From 10 on it is for the slide below the mouse. }
    Item.Tag := 10 + I;
    FSlidePopup.Items.Add(Item);
  end;

  FDeviceMenu := TMenuItem.Create(Self);
  FDeviceMenu.Caption := '기기';
  for Device := Low(THtmlDevice) to High(THtmlDevice) do
    Add(FDeviceMenu, 'Device' + IntToStr(Ord(Device)), Devices[Device], DeviceClick,
      Ord(Device)).RadioItem := True;

  FFindBar := THtmlFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FPanel := THtmlStylePanel.Create(Self);
  FPanel.Visible := False;
  FPanel.Align := alRight;
  FPanel.ColorDialog := Colors;
  FPanel.OnClose := PanelClose;
  FPanel.OnCommand := PanelCommand;
  FTweaks := THtmlTweaksPanel.Create(Self);
  FTweaks.Visible := False;
  FTweaks.Align := alRight;
  FTweaks.ColorDialog := Colors;
  FTweaks.OnClose := PanelClose;
end;

destructor THtmlCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

procedure THtmlCommands.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FReload) then
    FReload := nil;
end;

function THtmlCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Ht' + Name;
  Result.Tag := Tag;
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function THtmlCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function THtmlCommands.GetView: THtmlView;
begin
  Result := nil;
  if FPage <> nil then
    Result := THtmlPage(FPage).View;
end;

procedure THtmlCommands.AddTools(Ribbon: TRibbon; FileMenu, PrintItem, EditMenu, ViewMenu, ZoomIn,
  ZoomOut, ZoomReset: TMenuItem);
var
  Item: TMenuItem;

  { Above the item for printing }
  procedure AddExport(const Name, Caption: string; Click: TNotifyEvent);
  begin
    Item := Add(FileMenu, Name, Caption, Click);
    FileMenu.Remove(Item);
    FileMenu.Insert(FileMenu.IndexOf(PrintItem), Item);
  end;

begin
  AddExport('ExportPage', 'HTML 파일 하나로 내보내기...', ExportPageClick);
  AddExport('ExportPdf', 'PDF로 내보내기...', ExportPdfClick);
  Add(EditMenu, 'Find', '찾기 및 바꾸기...', FindClick, 0, scCtrl + Ord('F'));
  Add(ViewMenu, 'Present', '프레젠테이션', PresentClick, 0, vkF5);
  Add(ViewMenu, 'Preview', '미리보기', ModeClick, Ord(vmPreview)).RadioItem := True;
  Add(ViewMenu, 'Split', '분할', ModeClick, Ord(vmSplit)).RadioItem := True;
  Add(ViewMenu, 'Source', '소스', ModeClick, Ord(vmSource)).RadioItem := True;
  Add(ViewMenu, 'NextMode', '다음 보기로', NextModeClick, 0, scCtrl + vkBackslash);
  ViewMenu.Add(FDeviceMenu);
  Add(ViewMenu, 'Style', '스타일 패널', PanelClick, 0);
  Add(ViewMenu, 'Tweaks', '스타일 미세 조정', PanelClick, 1);

  Ribbon.BeginTools('html');
  Ribbon.AddTool('HtmlHeading', Items['Heading']);
  Ribbon.AddTool('HtmlParagraph', Items['Paragraph']);
  Ribbon.AddTool('Picture', Items['Picture']);
  Ribbon.AddTool('Table', Items['Table']);
  Ribbon.AddTool('Bullets', Items['List']);
  Ribbon.AddTool('HtmlButton', Items['Button']);
  Ribbon.AddTool('HtmlSection', Items['Section']);
  Ribbon.AddTool('Rule', Items['Divider']);
  Ribbon.AddGap;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddGap;
  Ribbon.AddTool('HtmlPreview', Items['Preview']);
  Ribbon.AddTool('HtmlSplit', Items['Split']);
  Ribbon.AddTool('Source', Items['Source']);
  Ribbon.AddList('None', FDeviceMenu, 104);
  Ribbon.AddGap;
  Ribbon.AddTool('Properties', Items['Style']);
  Ribbon.AddTool('HtmlSliders', Items['Tweaks']);
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.AddTool('HtmlPresent', Items['Present']);
  Ribbon.AddGap;
  Ribbon.AddTool('ZoomOut', ZoomOut);
  Ribbon.AddTool('ZoomIn', ZoomIn);
end;

procedure THtmlCommands.ShowPage(APage: TDocumentPage);
const
  Shared: array[0..10] of string = ('ExportPage', 'ExportPdf', 'Find', 'Present', 'Preview',
    'Split', 'Source', 'NextMode', 'Style', 'Tweaks', 'Device0');
  ForElement: array[0..5] of string = ('EditText', 'Bold', 'Italic', 'Cut', 'Copy', 'Delete');
var
  I: Integer;
  Item: TMenuItem;
  IsNew, HasElement, IsImage: Boolean;
  Name: string;
begin
  if (APage <> nil) and not (APage is THtmlPage) then
    APage := nil;
  IsNew := APage <> FPage;
  FPage := APage;
  FInsertMenu.Visible := APage <> nil;
  FElementMenu.Visible := APage <> nil;
  FSlideMenu.Visible := (APage <> nil) and (View.SlideCount > 0);
  FDeviceMenu.Visible := APage <> nil;
  for Name in Shared do
    Items[Name].Visible := APage <> nil;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    Item.Enabled := APage <> nil;
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
  end;
  if IsNew then
  begin
    if FFindBar.Visible then
      FFindBar.Close;
    FShowsTweaks := False;
    if (FReload <> nil) and (FReload = View) then
    begin
      { The picture may be another one now. }
      FReload := nil;
      View.Reload;
    end;
  end;
  FPanel.Visible := FShowsStyle and not FShowsTweaks and (View <> nil) and (View.Mode <> vmSource);
  FPanel.ShowView(View);
  FTweaks.Visible := FShowsTweaks and (View <> nil);
  if FShowsTweaks then
    FTweaks.ShowView(View)
  else
    FTweaks.ShowView(nil);
  if View = nil then Exit;
  View.OnFlush := ViewFlush;
  View.OnProblem := ViewProblem;
  View.OnCommand := ViewCommand;
  View.OnSlideMenu := ViewSlideMenu;

  HasElement := (View.Element <> nil) and (View.State <> esMade);
  IsImage := HasElement and (View.Element.Tag = 'img') and (View.Extras = nil);
  for Name in ForElement do
    Items[Name].Enabled := HasElement;
  Items['EditText'].Enabled := HasElement and View.CanEditText;
  Items['Duplicate'].Enabled := HasElement and (View.Extras = nil);
  Items['MoveUp'].Enabled := HasElement and View.CanMove(False);
  Items['MoveDown'].Enabled := HasElement and View.CanMove(True);
  Items['Replace'].Enabled := IsImage;
  Items['EditPicture'].Enabled := IsImage;
  Items['Skeleton'].Enabled := View.IsEmpty;
  Items['Preview'].Checked := View.Mode = vmPreview;
  Items['Split'].Checked := View.Mode = vmSplit;
  Items['Source'].Checked := View.Mode = vmSource;
  Items['Style'].Checked := FPanel.Visible;
  Items['Tweaks'].Checked := FTweaks.Visible;
  for I := 0 to FDeviceMenu.Count - 1 do
    FDeviceMenu[I].Checked := I = Ord(View.Device);
  if View.SlideCount > 0 then
  begin
    Items['Slide1'].Enabled := View.CanEditSlide(View.Slide);
    Items['Slide2'].Enabled := View.CanEditSlide(View.Slide) and (View.Slide > 0);
    Items['Slide3'].Enabled := View.CanEditSlide(View.Slide) and
      (View.Slide < View.SlideCount - 1);
    Items['Slide4'].Enabled := View.CanEditSlide(View.Slide) and (View.SlideCount > 1);
  end;
end;

procedure THtmlCommands.Changed;
begin
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure THtmlCommands.Finished;
begin
  if View <> nil then
    View.FocusView;
end;

procedure THtmlCommands.Tell(const Text: string);
begin
  FNote := Text;
  FNoteEnd := GetTickCount64 + 6000;
  Changed;
end;

function THtmlCommands.GetNote: string;
begin
  Result := '';
  if (View <> nil) and (GetTickCount64 < FNoteEnd) then
    Result := FNote;
end;

function THtmlCommands.PlaceText: string;
begin
  Result := '';
  if View = nil then Exit;
  if View.SlideCount > 0 then
    Result := Format('슬라이드 %d / %d', [View.Slide + 1, View.SlideCount])
  else if (View.Device = hdPaper) and (View.PageCount > 0) then
    Result := Format('%d / %d쪽', [View.PaperPage + 1, View.PageCount]);
  if View.Mode <> vmPreview then
    Result := Trim(Result + '   ' + Format('줄 %d, 열 %d', [View.Source.Caret.Line,
      View.Source.Caret.Col]));
end;

{ What the page tells }

procedure THtmlCommands.ViewFlush(Sender: TObject);
begin
  if Sender = FPanel.View then
    FPanel.EndFields;
end;

procedure THtmlCommands.ViewProblem(Sender: TObject; const Text: string);
begin
  if Sender = View then
    Tell(Text);
end;

procedure THtmlCommands.ViewCommand(Sender: TObject; const Command: string);
begin
  if Sender <> View then Exit;
  if (Command = 'find') or (Command = 'replace') then
    FFindBar.OpenFor(View)
  else
    Present;
end;

procedure THtmlCommands.ViewSlideMenu(Sender: TObject; Index, X, Y: Integer);
var
  CanEdit: Boolean;
begin
  if (Sender <> View) or (View = nil) then Exit;
  FMenuSlide := Index;
  CanEdit := View.CanEditSlide(Index);
  FSlidePopup.Items[1].Enabled := CanEdit;
  FSlidePopup.Items[3].Enabled := CanEdit and (Index > 0);
  FSlidePopup.Items[4].Enabled := CanEdit and (Index < View.SlideCount - 1);
  FSlidePopup.Items[6].Enabled := CanEdit and (View.SlideCount > 1);
  FSlidePopup.PopupAt(View.Rail, X, Y);
end;

{ Commands }

procedure THtmlCommands.InsertClick(Sender: TObject);
var
  Kind: THtmlInsert;
  Values: TStringArray;
  Rows, Columns: Integer;
begin
  if View = nil then Exit;
  Kind := THtmlInsert(TMenuItem(Sender).Tag);
  Rows := 3;
  Columns := 3;
  if Kind = niTable then
  begin
    Values := ListOf(['3', '3']);
    if not AskValues('표', '', ['text:행', 'text:열'], Values) then Exit;
    Rows := EnsureRange(StrToIntDef(Trim(Values[0]), 3), 1, 50);
    Columns := EnsureRange(StrToIntDef(Trim(Values[1]), 3), 1, 20);
  end;
  View.InsertNew(Kind, '', Rows, Columns);
  Finished;
end;

{ A picture of the user, copied to where the page can find it. Gives the name for the page. }
function THtmlCommands.AskPicture(out Name: string): Boolean;
var
  Dialog: TOpenDialog;
begin
  Result := False;
  Name := '';
  if FPage.FileName = '' then
  begin
    MessageDlg(NeedsFile, mtInformation, [mbOK], 0);
    Exit;
  end;
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := PictureFilter;
    if not Dialog.Execute then Exit;
    try
      Name := AddPictureFile(FPage.FileName, Dialog.FileName);
      Result := Name <> '';
    except
      on E: Exception do
        MessageDlg('이미지를 넣지 못했습니다. ' + E.Message, mtError, [mbOK], 0);
    end;
  finally
    Dialog.Free;
  end;
end;

procedure THtmlCommands.PictureClick(Sender: TObject);
var
  Name: string;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0:
      if AskPicture(Name) then
        View.InsertNew(niImage, Name);
    1:
      begin
        Name := '';
        if AskText('URL에서 이미지', '이미지의 웹 주소를 적습니다', 'https://', Name) then
          if AnsiStartsText('https://', Trim(Name)) or AnsiStartsText('http://', Trim(Name)) then
            View.InsertNew(niImage, Trim(Name))
          else if Trim(Name) <> '' then
            Tell('https://로 시작하는 주소를 적으세요.');
      end;
    2: PanelCommand(Self, 'replace');
    3: PanelCommand(Self, 'picture');
  end;
  if FReload = nil then
    Finished;
end;

procedure THtmlCommands.PanelCommand(Sender: TObject; const Command: string);
var
  Name: string;
  Sid: Integer;
begin
  if (View = nil) or (View.Element = nil) or (View.Element.Tag <> 'img') then Exit;
  Sid := View.Selected;
  if Command = 'replace' then
  begin
    if AskPicture(Name) and (View.Selected = Sid) then
      View.SetAttribute('src', Name);
  end
  else if Command = 'picture' then
  begin
    if FPage.FileName = '' then
    begin
      MessageDlg(NeedsFile, mtInformation, [mbOK], 0);
      Exit;
    end;
    Name := PictureFile(FPage.FileName, View.AttributeOf('src'));
    if (Name = '') or not FileExists(Name) or (ImageFormatOfFile(Name) = ifNone) then
      Tell('이 이미지는 문서 폴더에 있는 PNG, JPEG, WebP, GIF, BMP 파일이 아니어서 편집할 수 없습니다.')
    else
    begin
      FReload := View;
      FReload.FreeNotification(Self);
      { A picture is changed in a tab of its own. }
      Host.OpenOther(Name);
    end;
  end;
end;

procedure THtmlCommands.TemplateClick(Sender: TObject);
var
  Index: Integer;
begin
  if View = nil then Exit;
  Index := TMenuItem(Sender).Tag;
  if Index < 0 then
  begin
    if View.IsEmpty then
      View.ReplacePage(EmptyPage);
  end
  else if View.IsEmpty or (MessageDlg('현재 문서 내용을 선택한 서식으로 바꿀까요? (실행 취소로 ' +
    '되돌릴 수 있습니다)', mtConfirmation, [mbYes, mbCancel], 0) = mrYes) then
    View.ReplacePage(TemplatePage(Index));
  Finished;
end;

procedure THtmlCommands.EditClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.EditText;
    1: View.WrapText('strong');
    2: View.WrapText('em');
    3: View.CutSelected;
    4: View.CopySelected;
    5: View.Paste;
    6: View.Paste(True);
    7: View.MoveSelected(False);
    8: View.MoveSelected(True);
    9: View.DuplicateSelected;
    10: View.RemoveSelected;
  end;
end;

procedure THtmlCommands.SlideClick(Sender: TObject);
var
  Index: Integer;
begin
  if (View = nil) or (View.SlideCount = 0) then Exit;
  Index := View.Slide;
  if TMenuItem(Sender).Tag >= 10 then
    Index := FMenuSlide;
  case TMenuItem(Sender).Tag mod 10 of
    0: View.AddSlide(Index);
    1: View.DuplicateSlide(Index);
    2: View.MoveSlide(Index, Index - 1);
    3: View.MoveSlide(Index, Index + 1);
    4: View.RemoveSlide(Index);
  end;
end;

procedure THtmlCommands.ModeClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Mode := THtmlMode(TMenuItem(Sender).Tag);
  Changed;
  Finished;
end;

procedure THtmlCommands.NextModeClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Mode := THtmlMode((Ord(View.Mode) + 1) mod 3);
  Changed;
  Finished;
end;

procedure THtmlCommands.DeviceClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Device := THtmlDevice(TMenuItem(Sender).Tag);
  Changed;
end;

procedure THtmlCommands.PanelClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 1 then
    FShowsTweaks := not FShowsTweaks
  else
  begin
    FShowsStyle := FShowsTweaks or not FShowsStyle;
    FShowsTweaks := False;
    { There is nothing to choose in the source alone. }
    if FShowsStyle and (View.Mode = vmSource) then
      View.Mode := vmSplit;
  end;
  Changed;
end;

procedure THtmlCommands.PanelClose(Sender: TObject);
begin
  if Sender = FTweaks then
    FShowsTweaks := False
  { The sign for closing, whose owner is the panel }
  else if FTweaks.Visible then
    FShowsTweaks := False
  else
    FShowsStyle := False;
  Changed;
  Finished;
end;

procedure THtmlCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.OpenFor(View);
end;

procedure THtmlCommands.PresentClick(Sender: TObject);
begin
  Present;
end;

procedure THtmlCommands.Present;
begin
  if (View = nil) or (HtmlShowForm <> nil) then Exit;
  View.Flush;
  HtmlShowForm := THtmlShowForm.CreateFor(Self, View);
  try
    HtmlShowForm.Run;
  finally
    FreeAndNil(HtmlShowForm);
  end;
  Finished;
end;

procedure THtmlCommands.ExportPageClick(Sender: TObject);
var
  Dialog: TSaveDialog;
  Skipped: TStringList;
  Text: string;
  Stream: TFileStream;
begin
  if View = nil then Exit;
  View.Flush;
  Dialog := TSaveDialog.Create(nil);
  Dialog.InitialDir := ExtractFileDir(FPage.FileName);
  Skipped := TStringList.Create;
  try
    Dialog.Filter := 'HTML 파일|*.html;*.htm';
    Dialog.DefaultExt := 'html';
    Dialog.FileName := SingleFileName(FPage.Title);
    if not Dialog.Execute then Exit;
    try
      Text := SingleFileHtml(View.Text, FPage.FileName, Skipped);
      Stream := TFileStream.Create(Dialog.FileName, fmCreate);
      try
        if Text <> '' then
          Stream.WriteBuffer(Text[1], Length(Text));
      finally
        Stream.Free;
      end;
      if Skipped.Count > 0 then
        Tell(Format('내보냈지만 %d개의 자산을 인라인할 수 없습니다 (예: %s)', [Skipped.Count,
          Skipped[0]]))
      else
        Tell('내보냈습니다: ' + Dialog.FileName);
    except
      on E: Exception do
        MessageDlg('내보내지 못했습니다. ' + E.Message, mtError, [mbOK], 0);
    end;
  finally
    Skipped.Free;
    Dialog.Free;
  end;
end;

procedure THtmlCommands.ExportPdfClick(Sender: TObject);
var
  Dialog: TSaveDialog;
begin
  if View = nil then Exit;
  Dialog := TSaveDialog.Create(nil);
  Dialog.InitialDir := ExtractFileDir(FPage.FileName);
  try
    Dialog.Filter := 'PDF 문서|*.pdf';
    Dialog.DefaultExt := 'pdf';
    Dialog.FileName := ChangeFileExt(FPage.Title, '');
    if not Dialog.Execute then Exit;
    if View.MakePdf(Dialog.FileName) then
      Tell('내보냈습니다: ' + Dialog.FileName)
    else
      MessageDlg('PDF로 내보내지 못했습니다.', mtError, [mbOK], 0);
  finally
    Dialog.Free;
  end;
end;

{ The browser lays the page out on its paper, and the printer gets that. }
procedure THtmlCommands.Print;
var
  Id: TGuid;
  Name: string;
begin
  if View = nil then Exit;
  CreateGUID(Id);
  Name := IncludeTrailingPathDelimiter(GetTempDir) + 'arti-office-print-' +
    LowerCase(Copy(GUIDToString(Id), 2, 36)) + '.pdf';
  try
    if not View.MakePdf(Name) then
      raise Exception.Create('인쇄할 쪽을 만들지 못했습니다.');
    PrintPdfFile(Name, ChangeFileExt(FPage.Title, ''));
  finally
    if FileExists(Name) then
      DeleteFile(Name);
  end;
end;

{ TOfficeHtml }

constructor TOfficeHtml.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := THtmlCommands(AddFormat(THtmlCommands));
end;

function TOfficeHtml.GetView: THtmlView;
begin
  Result := FTools.View;
end;

end.
