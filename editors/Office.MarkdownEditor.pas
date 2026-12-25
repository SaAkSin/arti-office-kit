{ What the window has for a Markdown document: its menus, the outline beside the page and the row
  for searching }
unit Office.MarkdownEditor;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Forms, Vcl.StdCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Ui, Office.MarkdownView, Office.Markdown.Types, Office.Markdown.Edit,
  Vcl.CodeEditor,
  Office.Editor, Office.TextEditor, Office.Chrome, Office.Panels;

type
  TMarkdownOutline = class(THeadingPanel)
  private
    FView: TOfficeMarkdownView;
  protected
    function ListHeadings: Boolean; override;
    procedure GoToHeading(Place: Integer); override;
  public
    procedure ShowView(AView: TOfficeMarkdownView);
  end;

  { Searching and replacing in the text of the page }
  TMarkdownFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  end;

  { A Markdown document, or its source in place of the page }
  TMarkdownPage = class(TDocumentPage)
  private
    FCard: TTextCard;
    FShowsSource: Boolean;
    { The source as it came from the page }
    FSource: string;
    FView: TOfficeMarkdownView;
    function GetSourceEditor: TCodeEditor;
    procedure SetShowsSource(Value: Boolean);
    { Takes what was typed into the source over to the page }
    procedure TakeSource;
  protected
    procedure MakeView; override;
    procedure Silence; override;
    function GetControl: TWinControl; override;
    function GetModified: Boolean; override;
    procedure DoLoad(const AFileName, Password: string); override;
    procedure DoSave(const AFileName: string); override;
    procedure ViewLink(Sender: TObject; const Link: string); override;
  public
    class function Kind: string; override;
    class function Reads(const AFileName: string): Boolean; override;
    procedure SetUpDialog(Dialog: TSaveDialog; const Name: string); override;
    function PlainName(const Name: string): string; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    property View: TOfficeMarkdownView read FView;
    { The page is hidden, and its source is there instead. }
    property ShowsSource: Boolean read FShowsSource write SetShowsSource;
    property SourceEditor: TCodeEditor read GetSourceEditor;
  end;

  { The menus "서식" and "넣기". They work on the document in front. }
  TMarkdownCommands = class(TOfficeCommands)
  private
    FFormatMenu, FInsertMenu, FStyleMenu, FTableMenu: TMenuItem;
    FFindBar: TMarkdownFindBar;
    FOutline: TMarkdownOutline;
    FPage: TDocumentPage;
    FPopup: TPopupMenu;
    FShowsOutline: Boolean;
    FItems: TStringList;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TOfficeMarkdownView;
    procedure CodeClick(Sender: TObject);
    procedure CopyClick(Sender: TObject);
    procedure CutClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure FormulaClick(Sender: TObject);
    procedure InsertClick(Sender: TObject);
    procedure LanguageClick(Sender: TObject);
    procedure LinkClick(Sender: TObject);
    procedure ListClick(Sender: TObject);
    procedure MarkClick(Sender: TObject);
    procedure OutlineClick(Sender: TObject);
    procedure PasteClick(Sender: TObject);
    procedure PictureClick(Sender: TObject);
    procedure PopupOpened(Sender: TObject);
    procedure PropertiesClick(Sender: TObject);
    procedure SelectAllClick(Sender: TObject);
    procedure SourceClick(Sender: TObject);
    procedure StyleClick(Sender: TObject);
    procedure TableClick(Sender: TObject);
    procedure ThingOpened(Sender: TObject; const Place: TMdPlace);
    procedure Finished;
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem);
    destructor Destroy; override;
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function NewCaption: string; override;
    class function NewKeys: TShortCut; override;
    class function Masks: string; override;
    procedure ShowBar(Bar: TSheetBar); override;
    { Also puts what is not only for Markdown into the menus "편집" and "보기" }
    procedure AddTools(Ribbon: TRibbon; EditMenu, ViewMenu: TMenuItem);
    { The document in front, or nil when it is no Markdown }
    procedure ShowPage(APage: TDocumentPage); override;
    property FindBar: TMarkdownFindBar read FFindBar;
    property Outline: TMarkdownOutline read FOutline;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property View: TOfficeMarkdownView read GetView;
    { The outline or the source was asked for. }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { Markdown documents as a component. See TOfficeEditor. }
  TOfficeMarkdown = class(TOfficeEditor)
  private
    FTools: TMarkdownCommands;
    function GetView: TOfficeMarkdownView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TMarkdownCommands read FTools;
    { The document in front, or nil also while its source is there }
    property View: TOfficeMarkdownView read GetView;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Clipbrd, Office.Prompt;

const
  StyleNames: array[0..6] of string = ('본문', '제목 1', '제목 2', '제목 3', '제목 4', '제목 5',
    '제목 6');

{ TMarkdownOutline }

procedure TMarkdownOutline.ShowView(AView: TOfficeMarkdownView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

function TMarkdownOutline.ListHeadings: Boolean;
var
  Headings: TMdHeadings;
  I: Integer;
begin
  Result := FView <> nil;
  if not Result then Exit;
  Headings := FView.Editor.Headings;
  for I := 0 to High(Headings) do
    AddLine(Headings[I].Text, Headings[I].Level, Headings[I].Leaf);
end;

procedure TMarkdownOutline.GoToHeading(Place: Integer);
begin
  FView.Editor.MoveTo(MdPlace(Place, 0));
  FView.ScrollToLeaf(Place);
  if FView.CanFocus then
    FView.SetFocus;
end;

{ TMarkdownFindBar }

function TMarkdownFindBar.SelectedText: string;
begin
  Result := '';
  if TOfficeMarkdownView(View).Editor.HasSelection then
    Result := TOfficeMarkdownView(View).Editor.SelectedText;
end;

function TMarkdownFindBar.Search(const Text: string; Backward: Boolean): Boolean;
var
  Page: TOfficeMarkdownView;
  R: TRect;
begin
  Page := TOfficeMarkdownView(View);
  Result := Page.Editor.Find(Text, MatchCase, Backward);
  if not Result then Exit;
  R := Page.CaretRect(Page.Editor.Caret);
  if (R.Top < 20) or (R.Bottom > Page.ClientHeight - 40) then
    Page.Scroll := Page.Scroll + R.Top - Page.ClientHeight div 3;
end;

function TMarkdownFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := TOfficeMarkdownView(View).Editor.ReplaceAll(Text, Replacement, MatchCase);
end;

procedure TMarkdownFindBar.ReplaceFound(const Text, Replacement: string);
var
  Selected: string;
begin
  Selected := SelectedText;
  if (Selected = Text) or not MatchCase and (FoldCase(Selected) = FoldCase(Text)) then
    if Replacement = '' then
      TOfficeMarkdownView(View).Editor.DeleteSelection
    else
      TOfficeMarkdownView(View).Editor.InsertText(Replacement);
end;

{ TMarkdownPage }

procedure TMarkdownPage.MakeView;
begin
  FView := TOfficeMarkdownView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OutsideColor := UiCanvas;
  FView.Placeholder := '내용을 입력하세요';
  FView.OnChange := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
end;

procedure TMarkdownPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnZoom := nil;
  if FCard <> nil then
    FCard.Editor.OnChange := nil;
end;

function TMarkdownPage.GetSourceEditor: TCodeEditor;
begin
  Result := nil;
  if FCard <> nil then
    Result := FCard.Editor;
end;

function TMarkdownPage.GetControl: TWinControl;
begin
  Result := FView;
  if FShowsSource then
    Result := FCard.Editor;
end;

function TMarkdownPage.GetModified: Boolean;
begin
  Result := FView.Editor.Modified or FShowsSource and FCard.Editor.Modified;
end;

procedure TMarkdownPage.TakeSource;
begin
  if not FShowsSource or (FCard.Editor.Text = FSource) then Exit;
  FView.Editor.ReplaceDocument(FCard.Editor.Text);
  FSource := FCard.Editor.Text;
end;

procedure TMarkdownPage.SetShowsSource(Value: Boolean);
begin
  if Value = FShowsSource then Exit;
  if Value then
  begin
    if FCard = nil then
    begin
      FCard := TTextCard.Create(Self);
      FCard.Parent := Self;
      FCard.Align := alClient;
      FCard.Editor.OnChange := StateChanged;
    end;
    FCard.Editor.Text := FView.Editor.Save;
    { The editor may write the ends of the lines in another way. }
    FSource := FCard.Editor.Text;
  end
  else
    TakeSource;
  FShowsSource := Value;
  FView.Visible := not Value;
  FCard.Visible := Value;
  StateChanged(Self);
end;

procedure TMarkdownPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TMarkdownPage.DoSave(const AFileName: string);
begin
  TakeSource;
  FView.SaveToFile(AFileName);
  if FShowsSource then
    FCard.Editor.Modified := False;
end;

{ What a link to a heading is called, as on GitHub }
function AnchorOf(const Heading: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Heading) do
    case Heading[I] of
      'A'..'Z': Result := Result + LowerCase(Heading[I]);
      ' ': Result := Result + '-';
      'a'..'z', '0'..'9', '-', '_', #$80..#$FF: Result := Result + Heading[I];
    end;
end;

procedure TMarkdownPage.ViewLink(Sender: TObject; const Link: string);
var
  Headings: TMdHeadings;
  I: Integer;
begin
  { To a heading of the same document }
  if Copy(Link, 1, 1) = '#' then
  begin
    Headings := FView.Editor.Headings;
    for I := 0 to High(Headings) do
      if AnchorOf(Headings[I].Text) = Copy(Link, 2, MaxInt) then
      begin
        FView.ScrollToLeaf(Headings[I].Leaf);
        Exit;
      end;
  end;
  { To the text of a note }
  if Copy(Link, 1, 2) = '[^' then
  begin
    for I := 0 to FView.Editor.Root.Count - 1 do
      with FView.Editor.Root[I] do
        if (Kind = nkFootnote) and (Name = Copy(Link, 3, MaxInt)) then
          FView.ScrollToLeaf(FView.Editor.IndexOfLeaf(Items[0]));
    Exit;
  end;
  inherited ViewLink(Sender, Link);
end;

class function TMarkdownPage.Kind: string;
begin
  Result := 'markdown';
end;

class function TMarkdownPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.md') or
    SameText(ExtractFileExt(AFileName), '.markdown');
end;

procedure TMarkdownPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  SetUpTextDialog(Dialog, Name);
end;

function TMarkdownPage.PlainName(const Name: string): string;
begin
  Result := PlainTextName(Name);
end;

function TMarkdownPage.CanUndo: Boolean;
begin
  if FShowsSource then
    Result := FCard.Editor.CanUndo
  else
    Result := FView.Editor.CanUndo;
end;

function TMarkdownPage.CanRedo: Boolean;
begin
  if FShowsSource then
    Result := FCard.Editor.CanRedo
  else
    Result := FView.Editor.CanRedo;
end;

procedure TMarkdownPage.Undo;
begin
  if FShowsSource then
    FCard.Editor.Undo
  else
    FView.Editor.Undo;
end;

procedure TMarkdownPage.Redo;
begin
  if FShowsSource then
    FCard.Editor.Redo
  else
    FView.Editor.Redo;
end;

function TMarkdownPage.Percent: Integer;
begin
  Result := 0;
  if not FShowsSource then
    Result := Round(FView.Scale * 100);
end;

procedure TMarkdownPage.ZoomBy(Factor: Double);
begin
  if FShowsSource then Exit;
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

{ TMarkdownCommands }

constructor TMarkdownCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu);
  OnShow := AEditor.PartChanged;
  FOutline.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  Host := AEditor;
end;

class function TMarkdownCommands.PageClass: TDocumentPageClass;
begin
  Result := TMarkdownPage;
end;

class function TMarkdownCommands.NewCaption: string;
begin
  Result := '새 마크다운 문서';
end;

class function TMarkdownCommands.NewKeys: TShortCut;
begin
  Result := scCtrl + scAlt + Ord('N');
end;

class function TMarkdownCommands.Masks: string;
begin
  Result := '*.md;*.markdown';
end;

procedure TMarkdownCommands.ShowBar(Bar: TSheetBar);
var
  Words, Characters: Integer;
begin
  View.Editor.CountWords(Words, Characters);
  Bar.SetText(Format('낱말 %d개 · 글자 %d개', [Words, Characters]));
end;

constructor TMarkdownCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem);
const
  Command = scCtrl;
var
  I: Integer;
  Context: TMenuItem;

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
  FFormatMenu := NewMenu('서식');
  FInsertMenu := NewMenu('넣기');
  FTableMenu := NewMenu('표');

  FStyleMenu := Add(FFormatMenu, 'Style', '문단 모양', nil);
  for I := 0 to High(StyleNames) do
    Add(FStyleMenu, 'Style' + IntToStr(I), StyleNames[I], StyleClick, I,
      Command + scAlt + Ord('0') + I).RadioItem := True;
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bold', '굵게', MarkClick, Ord(mmBold), Command + Ord('B'));
  Add(FFormatMenu, 'Italic', '기울임꼴', MarkClick, Ord(mmItalic), Command + Ord('I'));
  Add(FFormatMenu, 'Strike', '취소선', MarkClick, Ord(mmStrike), Command + scShift + Ord('X'));
  Add(FFormatMenu, 'Highlight', '형광펜', MarkClick, Ord(mmHighlight), Command + scShift + Ord('H'));
  Add(FFormatMenu, 'Code', '코드', MarkClick, Ord(mmCode), Command + Ord('E'));
  Add(FFormatMenu, 'Clear', '글자 모양 지우기', InsertClick, 9);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Bullets', '글머리표 목록', ListClick, Ord(nkBullets), Command + scShift + Ord('8'));
  Add(FFormatMenu, 'Numbers', '번호 목록', ListClick, Ord(nkNumbers), Command + scShift + Ord('7'));
  Add(FFormatMenu, 'Tasks', '할 일 목록', ListClick, Ord(nkTasks), Command + scShift + Ord('9'));
  Add(FFormatMenu, 'Indent', '들여쓰기 (Tab)', InsertClick, 10);
  Add(FFormatMenu, 'Outdent', '내어쓰기 (Shift+Tab)', InsertClick, 11);
  Line(FFormatMenu);
  Add(FFormatMenu, 'Quote', '인용문', InsertClick, 0, Command + scShift + Ord('B'));
  Add(FFormatMenu, 'CodeBlock', '코드 블록', CodeClick, 0, Command + scAlt + Ord('C'));
  Add(FFormatMenu, 'Language', '코드 언어...', LanguageClick);
  Line(FFormatMenu);
  Add(FFormatMenu, 'MoveUp', '위로 옮기기', InsertClick, 12);
  Add(FFormatMenu, 'MoveDown', '아래로 옮기기', InsertClick, 13);

  Add(FInsertMenu, 'Link', '링크...', LinkClick, 0, Command + Ord('K'));
  Add(FInsertMenu, 'Picture', '그림...', PictureClick);
  Add(FInsertMenu, 'Table', '표', InsertClick, 2);
  Add(FInsertMenu, 'Rule', '가로줄', InsertClick, 1);
  Add(FInsertMenu, 'Formula', '수식...', FormulaClick, 0);
  Add(FInsertMenu, 'FormulaBlock', '수식 블록...', FormulaClick, 1);
  Add(FInsertMenu, 'Footnote', '각주', InsertClick, 3);
  Line(FInsertMenu);
  Add(FInsertMenu, 'Properties', '문서 속성...', PropertiesClick);

  Add(FTableMenu, 'RowAbove', '위에 행 넣기', TableClick, 0);
  Add(FTableMenu, 'RowBelow', '아래에 행 넣기', TableClick, 1);
  Add(FTableMenu, 'ColumnLeft', '왼쪽에 열 넣기', TableClick, 2);
  Add(FTableMenu, 'ColumnRight', '오른쪽에 열 넣기', TableClick, 3);
  Line(FTableMenu);
  Add(FTableMenu, 'AlignLeft', '왼쪽 맞춤', TableClick, 4);
  Add(FTableMenu, 'AlignCenter', '가운데 맞춤', TableClick, 5);
  Add(FTableMenu, 'AlignRight', '오른쪽 맞춤', TableClick, 6);
  Line(FTableMenu);
  Add(FTableMenu, 'RowDelete', '행 지우기', TableClick, 7);
  Add(FTableMenu, 'ColumnDelete', '열 지우기', TableClick, 8);
  Add(FTableMenu, 'TableDelete', '표 지우기', TableClick, 9);

  FPopup := TPopupMenu.Create(Self);
  FPopup.OnPopup := PopupOpened;
  Context := FPopup.Items;
  Add(Context, 'Cut', '잘라내기', CutClick);
  Add(Context, 'Copy', '복사', CopyClick);
  Add(Context, 'Paste', '붙여넣기', PasteClick, 0);
  Add(Context, 'PastePlain', '글자만 붙여넣기', PasteClick, 1);
  Add(Context, 'SelectAll', '모두 선택', SelectAllClick);
  Line(Context);
  Add(Context, 'PopupLink', '링크...', LinkClick);
  Add(Context, 'PopupTable', '표', nil);
  for I := 0 to FTableMenu.Count - 1 do
    Items['PopupTable'].Add(NewItem(FTableMenu[I].Caption, scNone, FTableMenu[I].OnClick, Self));
  for I := 0 to FTableMenu.Count - 1 do
    Items['PopupTable'][I].Tag := FTableMenu[I].Tag;

  FFindBar := TMarkdownFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FOutline := TMarkdownOutline.Create(Self);
  FOutline.Visible := False;
  FOutline.Align := alLeft;
end;

destructor TMarkdownCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TMarkdownCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Md' + Name;
  Result.Tag := Tag;
  { The menu for maps has some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TMarkdownCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

procedure TMarkdownCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu: TMenuItem);
begin
  Add(EditMenu, 'Find', '찾기...', FindClick, 0, scCtrl + Ord('F'));
  Add(ViewMenu, 'Source', '원문 보기', SourceClick, 0, scCtrl + vkSlash);
  Add(ViewMenu, 'Outline', '개요', OutlineClick);
  Ribbon.BeginTools('markdown');
  Ribbon.AddList('None', FStyleMenu, 104);
  Ribbon.AddGap;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddTool('Highlight', Items['Highlight']);
  Ribbon.AddTool('Code', Items['Code']);
  Ribbon.AddTool('Link', Items['Link']);
  Ribbon.AddGap;
  Ribbon.AddTool('Bullets', Items['Bullets']);
  Ribbon.AddTool('Numbers', Items['Numbers']);
  Ribbon.AddTool('Tasks', Items['Tasks']);
  Ribbon.AddTool('Quote', Items['Quote']);
  Ribbon.AddGap;
  Ribbon.AddTool('Table', Items['Table']);
  Ribbon.AddTool('Picture', Items['Picture']);
  Ribbon.AddTool('Formula', Items['Formula']);
  Ribbon.AddTool('Rule', Items['Rule']);
  Ribbon.AddGap;
  Ribbon.AddTool('Search', Items['Find']);
  Ribbon.AddTool('Source', Items['Source']);
  Ribbon.AddTool('Properties', Items['Properties']);
  Ribbon.AddTool('Outline', Items['Outline']);
end;

function TMarkdownCommands.GetView: TOfficeMarkdownView;
begin
  Result := nil;
  if (FPage <> nil) and not TMarkdownPage(FPage).ShowsSource then
    Result := TMarkdownPage(FPage).View;
end;

procedure TMarkdownCommands.ShowPage(APage: TDocumentPage);
var
  I, Level: Integer;
  Editor: TMdEditor;
  InTable: Boolean;
  Item: TMenuItem;
begin
  if (APage <> nil) and not (APage is TMarkdownPage) then
    APage := nil;
  FPage := APage;
  FFormatMenu.Visible := APage <> nil;
  FInsertMenu.Visible := APage <> nil;
  FTableMenu.Visible := APage <> nil;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    Item.Enabled := View <> nil;
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
  end;
  if APage <> nil then
  begin
    TMarkdownPage(APage).View.PopupMenu := FPopup;
    TMarkdownPage(APage).View.OnThing := ThingOpened;
  end;
  Items['Find'].Visible := APage <> nil;
  Items['Source'].Visible := APage <> nil;
  Items['Outline'].Visible := APage <> nil;
  Items['Source'].Enabled := APage <> nil;
  Items['Source'].Checked := (APage <> nil) and TMarkdownPage(APage).ShowsSource;
  Items['Outline'].Checked := FShowsOutline;
  FOutline.Visible := FShowsOutline and (View <> nil);
  FOutline.ShowView(View);
  if FFindBar.Visible and (FFindBar.View <> View) then
    if View = nil then
      FFindBar.Close
    else
      FFindBar.View := View;
  if View = nil then Exit;
  Editor := View.Editor;
  Level := Editor.HeadingLevel;
  for I := 0 to FStyleMenu.Count - 1 do
    FStyleMenu[I].Checked := I = Level;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if TMethod(Item.OnClick).Code = @TMarkdownCommands.MarkClick then
      Item.Checked := Editor.HasMark(TMdMark(Item.Tag))
    else if TMethod(Item.OnClick).Code = @TMarkdownCommands.ListClick then
      Item.Checked := Editor.IsInside(TMdKind(Item.Tag));
  end;
  Items['Link'].Checked := Editor.CurrentLink <> '';
  Items['Quote'].Checked := Editor.IsInside(nkQuote);
  Items['CodeBlock'].Checked := Editor.IsInside(nkCode);
  Items['Language'].Enabled := Editor.IsInside(nkCode);
  InTable := Editor.IsInside(nkCell);
  for I := 0 to FTableMenu.Count - 1 do
    FTableMenu[I].Enabled := InTable;
  Items['Table'].Enabled := not InTable;
end;

procedure TMarkdownCommands.Finished;
begin
  if (View <> nil) and View.CanFocus then
    View.SetFocus;
end;

{ Commands }

procedure TMarkdownCommands.StyleClick(Sender: TObject);
begin
  if View <> nil then
    View.Editor.SetHeading(TMenuItem(Sender).Tag);
  Finished;
end;

procedure TMarkdownCommands.MarkClick(Sender: TObject);
begin
  if View <> nil then
    View.Editor.ToggleMark(TMdMark(TMenuItem(Sender).Tag));
  Finished;
end;

procedure TMarkdownCommands.ListClick(Sender: TObject);
begin
  if View <> nil then
    View.Editor.ToggleList(TMdKind(TMenuItem(Sender).Tag));
  Finished;
end;

procedure TMarkdownCommands.CodeClick(Sender: TObject);
begin
  if View <> nil then
    View.Editor.ToggleCode;
  Finished;
end;

procedure TMarkdownCommands.InsertClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.Editor.ToggleQuote;
    1: View.Editor.InsertRule;
    2: View.Editor.InsertTable(3, 3);
    3: View.Editor.InsertFootnote;
    9: View.Editor.ClearMarks;
    10: View.Editor.Indent;
    11: View.Editor.Outdent;
    12: View.Editor.MoveBlock(False);
    13: View.Editor.MoveBlock(True);
  end;
  Finished;
end;

procedure TMarkdownCommands.TableClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0, 1: View.Editor.AddRow(TMenuItem(Sender).Tag = 1);
    2, 3: View.Editor.AddColumn(TMenuItem(Sender).Tag = 3);
    4: View.Editor.AlignColumn(maLeft);
    5: View.Editor.AlignColumn(maCenter);
    6: View.Editor.AlignColumn(maRight);
    7: View.Editor.DeleteRow;
    8: View.Editor.DeleteColumn;
    9: View.Editor.DeleteTable;
  end;
  Finished;
end;

procedure TMarkdownCommands.LanguageClick(Sender: TObject);
var
  Name: string;
  Leaf: Integer;
begin
  if (View = nil) or not View.Editor.IsInside(nkCode) then Exit;
  Leaf := View.Editor.Caret.Leaf;
  Name := View.Editor.Leaves[Leaf].Name;
  if AskText('코드 언어', '예: pascal, python, json', '', Name) then
    View.Editor.SetCodeLanguage(Leaf, Trim(Name));
  Finished;
end;

procedure TMarkdownCommands.LinkClick(Sender: TObject);
var
  Address: string;
begin
  if View = nil then Exit;
  Address := View.Editor.CurrentLink;
  if AskText('링크', '비워 두면 링크를 없앱니다', 'https://', Address) then
    View.Editor.SetLink(Trim(Address));
  Finished;
end;

procedure TMarkdownCommands.PictureClick(Sender: TObject);
var
  Dialog: TOpenDialog;
  Source, Folder: string;
begin
  if View = nil then Exit;
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := '그림|*.png;*.jpg;*.jpeg;*.gif;*.svg;*.webp;*.bmp';
    if Dialog.Execute then
    begin
      { As seen from the document, when it is known where that is }
      Source := Dialog.FileName;
      Folder := View.Directory;
      if (FPage.FileName <> '') and (Folder <> '') then
        Source := ExtractRelativePath(IncludeTrailingPathDelimiter(Folder), Source);
      View.Editor.InsertImage(StringReplace(Source, ' ', '%20', [rfReplaceAll]),
        ChangeFileExt(ExtractFileName(Dialog.FileName), ''));
    end;
  finally
    Dialog.Free;
  end;
  Finished;
end;

procedure TMarkdownCommands.FormulaClick(Sender: TObject);
var
  Text: string;
begin
  if View = nil then Exit;
  Text := '';
  if AskText('수식', 'LaTeX로 적습니다', 'E = mc^2', Text) then
    if TMenuItem(Sender).Tag = 1 then
      View.Editor.InsertFormulaBlock(Text)
    else
      View.Editor.InsertFormula(Text);
  Finished;
end;

{ A double click on a formula or a picture }
procedure TMarkdownCommands.ThingOpened(Sender: TObject; const Place: TMdPlace);
var
  Span: TMdSpan;
begin
  if (View = nil) or not View.Editor.ThingAt(Place, Span) then Exit;
  case Span.Kind of
    skMath:
      if AskText('수식', 'LaTeX로 적습니다', '', Span.Text) and (Trim(Span.Text) <> '') then
        View.Editor.ReplaceThing(Place, Span);
    skImage:
      if AskText('그림 설명', '그림을 볼 수 없는 사람에게 대신 읽어 줍니다', '', Span.Text) then
        View.Editor.ReplaceThing(Place, Span);
  end;
  Finished;
end;

procedure TMarkdownCommands.PropertiesClick(Sender: TObject);
var
  Text: string;
begin
  if View = nil then Exit;
  Text := View.Editor.PropertiesText;
  if AskLines('문서 속성', '문서 맨 위에 YAML로 저장됩니다. 한 줄에 "이름: 값"을 하나씩 적습니다.', Text) then
    View.Editor.SetPropertiesText(Text);
  Finished;
end;

procedure TMarkdownCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure TMarkdownCommands.SourceClick(Sender: TObject);
begin
  if FPage = nil then Exit;
  TMarkdownPage(FPage).ShowsSource := not TMarkdownPage(FPage).ShowsSource;
  FPage.FocusEditor;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TMarkdownCommands.OutlineClick(Sender: TObject);
begin
  FShowsOutline := not FShowsOutline;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TMarkdownCommands.PopupOpened(Sender: TObject);
begin
  if View = nil then Exit;
  Items['Cut'].Enabled := View.Editor.HasSelection;
  Items['Copy'].Enabled := View.Editor.HasSelection;
  Items['PopupTable'].Visible := View.Editor.IsInside(nkCell);
end;

procedure TMarkdownCommands.CutClick(Sender: TObject);
begin
  if View <> nil then
    View.CutToClipboard;
end;

procedure TMarkdownCommands.CopyClick(Sender: TObject);
begin
  if View <> nil then
    View.CopyToClipboard;
end;

procedure TMarkdownCommands.PasteClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 1 then
    View.PastePlain
  else
    View.PasteFromClipboard;
end;

procedure TMarkdownCommands.SelectAllClick(Sender: TObject);
begin
  if View <> nil then
    View.Editor.SelectAll;
end;

{ TOfficeMarkdown }

constructor TOfficeMarkdown.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TMarkdownCommands(AddFormat(TMarkdownCommands));
end;

function TOfficeMarkdown.GetView: TOfficeMarkdownView;
begin
  Result := FTools.View;
end;

end.
