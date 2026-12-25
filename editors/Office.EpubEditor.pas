{ What the window has for an EPUB book: its menus and tools, the row for searching and the table
  of contents }
unit Office.EpubEditor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus, Office.Ui,
  Office.Epub.Book, Office.Epub.Layout, Office.EpubView, Office.Editor, Office.Chrome,
  Office.Panels;

type
  { The table of contents, or the chapters of a book without one }
  TEpubToc = class(THeadingPanel)
  private
    FView: TEpubView;
  protected
    function Heading: string; override;
    function EmptyText: string; override;
    function ListHeadings: Boolean; override;
    procedure GoToHeading(Place: Integer); override;
  public
    procedure ShowView(AView: TEpubView);
  end;

  { Searching and replacing in the whole book }
  TEpubFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  end;

  { A book }
  TEpubPage = class(TDocumentPage)
  private
    FView: TEpubView;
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
    property View: TEpubView read FView;
  end;

  { The menu "책". It works on the book in front. }
  TEpubCommands = class(TOfficeCommands)
  private
    FBookMenu, FDeviceMenu, FLetterMenu, FLineMenu, FThemeMenu: TMenuItem;
    FFindBar: TEpubFindBar;
    FItems: TStringList;
    FOutline: TEpubToc;
    FPage: TDocumentPage;
    FPopup: TPopupMenu;
    FRibbon: TRibbon;
    FShowsOutline: Boolean;
    { How the reader wants books. It is the same for all of them. }
    FPrefs: TEpubPrefs;
    FHasPrefs: Boolean;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    procedure FocusView;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TEpubView;
    procedure ShowLook;
    procedure ChapterClick(Sender: TObject);
    procedure ClipClick(Sender: TObject);
    procedure DeviceClick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure InfoClick(Sender: TObject);
    procedure LetterClick(Sender: TObject);
    procedure LineClick(Sender: TObject);
    procedure MarkClick(Sender: TObject);
    procedure OutlineClick(Sender: TObject);
    procedure PreviewClick(Sender: TObject);
    procedure ThemeClick(Sender: TObject);
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem);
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
    { Where the reader is, for the bar at the bottom }
    function CountText: string;
    procedure Print; override;
    property FindBar: TEpubFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Outline: TEpubToc read FOutline;
    property View: TEpubView read GetView;
    { The table of contents was opened or closed }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { EPUB books as a component. See TOfficeEditor. }
  TOfficeEpub = class(TOfficeEditor)
  private
    FTools: TEpubCommands;
    function GetView: TEpubView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TEpubCommands read FTools;
    { The document in front, or nil }
    property View: TEpubView read GetView;
  end;

{ For keeping the place in a book: "3:12:0", and back again }
function TextOfPlace(const Place: TEpubPlace): string;
function PlaceOfText(const Text: string): TEpubPlace;

implementation

uses
  Math, Vcl.Printers;

const
  { As the original has them }
  LetterScales: array[0..7] of Double = (0.75, 0.9, 1, 1.15, 1.3, 1.5, 1.75, 2);
  LineHeights: array[0..5] of Double = (0, 1.2, 1.5, 1.8, 2, 2.5);
  DeviceNames: array[TEpubDevice] of string = ('창에 맞춤', '전자책 단말기', '휴대폰', '태블릿');
  ThemeNames: array[TEpubTheme] of string = ('밝게', '세피아', '어둡게');

function TextOfPlace(const Place: TEpubPlace): string;
begin
  Result := Format('%d:%d:%d', [Place.Chapter, Place.Block, Place.Offset]);
end;

function PlaceOfText(const Text: string): TEpubPlace;
var
  Parts: TStringArray;
begin
  Result := EpubPlace(0, 0, 0);
  Parts := Text.Split([':']);
  if Length(Parts) = 3 then
    Result := EpubPlace(Max(0, StrToIntDef(Parts[0], 0)), Max(0, StrToIntDef(Parts[1], 0)),
      Max(0, StrToIntDef(Parts[2], 0)));
end;

{ TEpubToc }

procedure TEpubToc.ShowView(AView: TEpubView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

function TEpubToc.Heading: string;
begin
  Result := '차례';
end;

function TEpubToc.EmptyText: string;
begin
  Result := '차례가 없습니다';
end;

function TEpubToc.ListHeadings: Boolean;
var
  I: Integer;
begin
  Result := FView <> nil;
  if not Result then Exit;
  for I := 0 to FView.Book.TocCount - 1 do
    AddLine(FView.Book.Toc[I].Title, Min(FView.Book.Toc[I].Depth, 8), I);
  if FView.Book.TocCount = 0 then
    for I := 0 to FView.Book.ChapterCount - 1 do
      AddLine(Format('%d장', [I + 1]), 1, I);
end;

procedure TEpubToc.GoToHeading(Place: Integer);
begin
  if FView.Book.TocCount = 0 then
    FView.GoToTarget(Place, '')
  else if Place < FView.Book.TocCount then
    FView.GoToTarget(FView.Book.Toc[Place].Chapter, FView.Book.Toc[Place].Fragment);
  if FView.CanFocus then
    FView.SetFocus;
end;

{ TEpubFindBar }

function TEpubFindBar.SelectedText: string;
begin
  Result := TEpubView(View).SelectedText;
end;

function TEpubFindBar.Search(const Text: string; Backward: Boolean): Boolean;
var
  Hits: TEpubHits;
  First, Last: TEpubPlace;
  I, Best: Integer;

  { Below zero when the hit is before the place }
  function Compare(const Hit: TEpubHit; const Place: TEpubPlace): Integer;
  begin
    Result := Hit.Chapter - Place.Chapter;
    if Result = 0 then
      Result := Hit.Block - Place.Block;
    if Result = 0 then
      Result := Hit.Offset - Place.Offset;
  end;

begin
  Hits := TEpubView(View).Book.Find(Text, MatchCase, False, MaxInt);
  First := TEpubView(View).Caret;
  Last := First;
  if TEpubView(View).HasSelection then
    TEpubView(View).Selection(First, Last);
  Best := -1;
  for I := 0 to High(Hits) do
    { What is not in a paragraph cannot be shown. }
    if Hits[I].Block >= 0 then
      if Backward then
      begin
        if Compare(Hits[I], First) < 0 then
          Best := I;
      end
      else if (Best < 0) and (Compare(Hits[I], Last) >= 0) then
        Best := I;
  { Around the end of the book }
  if Best < 0 then
    for I := 0 to High(Hits) do
      if (Hits[I].Block >= 0) and (Backward or (Best < 0)) then
        Best := I;
  Result := Best >= 0;
  if Result then
    TEpubView(View).ShowHit(Hits[Best]);
end;

function TEpubFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := TEpubView(View).Book.ReplaceAll(Text, Replacement, MatchCase, False);
end;

procedure TEpubFindBar.ReplaceFound(const Text, Replacement: string);
var
  Selected: string;
begin
  Selected := SelectedText;
  if (Selected = '') or (Selected <> Text) and
    (MatchCase or not UnicodeSameText(UTF8Decode(Selected), UTF8Decode(Text))) then Exit;
  if Replacement = '' then
    TEpubView(View).DeleteSelection
  else
    TEpubView(View).InsertText(Replacement);
end;

{ TEpubPage }

procedure TEpubPage.MakeView;
begin
  FView := TEpubView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OnChange := StateChanged;
  FView.OnPage := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
  FView.OnRefuse := ViewRefuse;
end;

procedure TEpubPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnPage := nil;
  FView.OnZoom := nil;
end;

function TEpubPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TEpubPage.GetModified: Boolean;
begin
  Result := FView.Book.Modified;
end;

procedure TEpubPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TEpubPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TEpubPage.Kind: string;
begin
  Result := 'epub';
end;

class function TEpubPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.epub');
end;

class function TEpubPage.ProblemOf(E: Exception): string;
begin
  Result := '';
  if E is EEpubRefused then
    Result := RefusalText(EEpubRefused(E).Reason);
end;

procedure TEpubPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '전자책|*.epub';
  Dialog.DefaultExt := 'epub';
end;

function TEpubPage.CanUndo: Boolean;
begin
  Result := FView.Book.CanUndo;
end;

function TEpubPage.CanRedo: Boolean;
begin
  Result := FView.Book.CanRedo;
end;

procedure TEpubPage.Undo;
begin
  FView.Undo;
end;

procedure TEpubPage.Redo;
begin
  FView.Redo;
end;

function TEpubPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TEpubPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Zoom(Factor);
end;

{ TEpubCommands }

constructor TEpubCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu, AEditor.ZoomInItem,
    AEditor.ZoomOutItem, AEditor.ZoomResetItem);
  OnShow := AEditor.PartChanged;
  FOutline.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  Host := AEditor;
end;

class function TEpubCommands.PageClass: TDocumentPageClass;
begin
  Result := TEpubPage;
end;

class function TEpubCommands.NewName: string;
begin
  Result := '전자책';
end;

class function TEpubCommands.NewCaption: string;
begin
  Result := '새 전자책';
end;

class function TEpubCommands.Masks: string;
begin
  Result := '*.epub';
end;

class function TEpubCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure TEpubCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(CountText);
end;

{ The pages reach to the edges, but not a panel at the left. }
function TEpubCommands.Space: TRect;
begin
  Result := Rect(0, 0, 0, 0);
  if FOutline.Visible then
    Result := Rect(12, 10, 0, 0);
end;

constructor TEpubCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem);
var
  I: Integer;
  Device: TEpubDevice;
  Theme: TEpubTheme;

  procedure Line(Parent: TMenuItem);
  begin
    Parent.Add(NewItem('-', scNone, nil, Self));
  end;

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FShowsOutline := True;
  FBookMenu := TMenuItem.Create(Self);
  FBookMenu.Caption := '책';
  FBookMenu.Visible := False;
  Menu.Items.Insert(Menu.Items.IndexOf(Before), FBookMenu);
  Add(FBookMenu, 'Bold', '굵게', MarkClick, 1, scCtrl + Ord('B'));
  Add(FBookMenu, 'Italic', '기울임', MarkClick, 0, scCtrl + Ord('I'));
  Line(FBookMenu);
  Add(FBookMenu, 'Before', '이전 장', ChapterClick, -1);
  Add(FBookMenu, 'Next', '다음 장', ChapterClick, 1);
  Line(FBookMenu);
  Add(FBookMenu, 'Preview', '미리보기', PreviewClick, 0, scCtrl + scShift + Ord('P'));
  FDeviceMenu := Add(FBookMenu, 'Device', '기기', nil);
  for Device := Low(Device) to High(Device) do
    Add(FDeviceMenu, 'Device' + IntToStr(Ord(Device)), DeviceNames[Device], DeviceClick,
      Ord(Device)).RadioItem := True;
  FThemeMenu := Add(FBookMenu, 'Theme', '배경', nil);
  for Theme := Low(Theme) to High(Theme) do
    Add(FThemeMenu, 'Theme' + IntToStr(Ord(Theme)), ThemeNames[Theme], ThemeClick,
      Ord(Theme)).RadioItem := True;
  FLetterMenu := Add(FBookMenu, 'Letters', '글자 크기', nil);
  for I := 0 to High(LetterScales) do
    Add(FLetterMenu, 'Letters' + IntToStr(I), Format('%.0f%%', [LetterScales[I] * 100]),
      LetterClick, I).RadioItem := True;
  FLineMenu := Add(FBookMenu, 'Lines', '줄 간격', nil);
  Add(FLineMenu, 'Lines0', '책 그대로', LineClick, 0).RadioItem := True;
  for I := 1 to High(LineHeights) do
    Add(FLineMenu, 'Lines' + IntToStr(I), Format('%.0f%%', [LineHeights[I] * 100]), LineClick,
      I).RadioItem := True;
  Line(FBookMenu);
  Add(FBookMenu, 'Info', '책 정보...', InfoClick);

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'Cut', '오려두기', ClipClick, 0);
  Add(FPopup.Items, 'Copy', '복사', ClipClick, 1);
  Add(FPopup.Items, 'Paste', '붙여넣기', ClipClick, 2);
  Add(FPopup.Items, 'SelectAll', '모두 선택', ClipClick, 3);

  FFindBar := TEpubFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FOutline := TEpubToc.Create(Self);
  FOutline.Visible := False;
  FOutline.Align := alLeft;
end;

destructor TEpubCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TEpubCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Ep' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TEpubCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TEpubCommands.GetView: TEpubView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TEpubPage(FPage).View;
end;

procedure TEpubCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
  ZoomReset: TMenuItem);
begin
  FRibbon := Ribbon;
  EditMenu.Add(NewItem('-', scNone, nil, Self));
  Add(EditMenu, 'Find', '찾기와 바꾸기...', FindClick, 0, scCtrl + Ord('F'));
  ViewMenu.Add(NewItem('-', scNone, nil, Self));
  Add(ViewMenu, 'Outline', '차례', OutlineClick);
  Ribbon.BeginTools('epub');
  Ribbon.BeginPage('홈');
  Ribbon.AddLarge('Paste', Items['Paste']);
  Ribbon.AddGap;
  Ribbon.AddTool('Cut', Items['Cut']);
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddRow;
  Ribbon.AddTool('Copy', Items['Copy']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Search', Items['Find']);
  Ribbon.AddLarge('Outline', Items['Outline']);
  Ribbon.AddLarge('Earlier', Items['Before']);
  Ribbon.AddLarge('Later', Items['Next']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Book', Items['Preview']);
  Ribbon.AddLarge('Properties', Items['Info']);
  Ribbon.BeginPage('보기');
  Ribbon.AddLarge('Book', Items['Preview']);
  Ribbon.AddLarge('PageSize', FDeviceMenu);
  Ribbon.AddLarge('Theme', FThemeMenu);
  Ribbon.AddLarge('TextFormat', FLetterMenu);
  Ribbon.AddLarge('LineSpacing', FLineMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Outline', Items['Outline']);
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('Fit', ZoomReset);
end;

procedure TEpubCommands.FocusView;
begin
  if (View <> nil) and View.CanFocus then
    View.SetFocus;
end;

procedure TEpubCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
begin
  if (APage <> nil) and not (APage is TEpubPage) then
    APage := nil;
  FPage := APage;
  FBookMenu.Visible := APage <> nil;
  Items['Find'].Visible := APage <> nil;
  Items['Outline'].Visible := APage <> nil;
  Items['Outline'].Checked := FShowsOutline;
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
  if View = nil then Exit;
  View.PopupMenu := FPopup;
  if FHasPrefs then
    View.Prefs := FPrefs
  else
    FPrefs := View.Prefs;
  FHasPrefs := True;
  ShowLook;
end;

procedure TEpubCommands.ShowLook;
var
  I: Integer;
  MayEdit: Boolean;
begin
  MayEdit := not View.IsPreview and not View.ReadOnly and
    (View.Book.WhyLocked(View.Chapter) = '');
  Items['Bold'].Enabled := MayEdit and View.HasSelection;
  Items['Italic'].Enabled := MayEdit and View.HasSelection;
  Items['Cut'].Enabled := MayEdit and View.HasSelection;
  Items['Copy'].Enabled := View.HasSelection;
  Items['Paste'].Enabled := MayEdit;
  Items['Before'].Enabled := View.Chapter > 0;
  Items['Next'].Enabled := View.Chapter < View.Book.ChapterCount - 1;
  Items['Preview'].Checked := View.IsPreview;
  for I := 0 to FDeviceMenu.Count - 1 do
    FDeviceMenu[I].Checked := I = Ord(View.Device);
  for I := 0 to FThemeMenu.Count - 1 do
    FThemeMenu[I].Checked := I = Ord(View.Prefs.Theme);
  for I := 0 to FLetterMenu.Count - 1 do
    FLetterMenu[I].Checked := Abs(View.Prefs.FontScale - LetterScales[I]) < 0.001;
  for I := 0 to FLineMenu.Count - 1 do
    FLineMenu[I].Checked := Abs(View.Prefs.LineHeight - LineHeights[I]) < 0.001;
end;

function TEpubCommands.CountText: string;
begin
  Result := Format('%d/%d장', [View.Chapter + 1, View.Book.ChapterCount]);
  if View.IsPreview then
    Result := Result + Format(' · %d/%d쪽', [View.Page + 1, View.PageCount]);
  if View.Book.WhyLocked(View.Chapter) <> '' then
    Result := Result + ' · 보기만 할 수 있는 장';
end;

{ Commands }

procedure TEpubCommands.ClipClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.CutToClipboard;
    1: View.CopyToClipboard;
    2: View.PasteFromClipboard;
    3: View.SelectAll;
  end;
  FocusView;
end;

procedure TEpubCommands.MarkClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.ToggleMark(TMenuItem(Sender).Tag = 1);
  FocusView;
end;

procedure TEpubCommands.ChapterClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.GoToTarget(EnsureRange(View.Chapter + TMenuItem(Sender).Tag, 0,
    View.Book.ChapterCount - 1), '');
  FocusView;
end;

procedure TEpubCommands.PreviewClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.IsPreview := not View.IsPreview;
  FocusView;
end;

procedure TEpubCommands.DeviceClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.Device := TEpubDevice(TMenuItem(Sender).Tag);
  { It is only seen there. }
  View.IsPreview := True;
  ShowLook;
  FocusView;
end;

procedure TEpubCommands.ThemeClick(Sender: TObject);
begin
  if View = nil then Exit;
  FPrefs := View.Prefs;
  FPrefs.Theme := TEpubTheme(TMenuItem(Sender).Tag);
  View.Prefs := FPrefs;
  View.IsPreview := True;
  ShowLook;
  FocusView;
end;

procedure TEpubCommands.LetterClick(Sender: TObject);
begin
  if View = nil then Exit;
  FPrefs := View.Prefs;
  FPrefs.FontScale := LetterScales[TMenuItem(Sender).Tag];
  View.Prefs := FPrefs;
  View.IsPreview := True;
  ShowLook;
  FocusView;
end;

procedure TEpubCommands.LineClick(Sender: TObject);
begin
  if View = nil then Exit;
  FPrefs := View.Prefs;
  FPrefs.LineHeight := LineHeights[TMenuItem(Sender).Tag];
  View.Prefs := FPrefs;
  ShowLook;
  FocusView;
end;

procedure TEpubCommands.InfoClick(Sender: TObject);
var
  Text: string;

  procedure Say(const Name, Value: string);
  begin
    if Value <> '' then
      Text := Text + Name + ': ' + Value + #10;
  end;

begin
  if View = nil then Exit;
  Text := '';
  Say('제목', View.Book.Title);
  Say('지은이', View.Book.Creator);
  Say('언어', View.Book.Language);
  Say('EPUB 버전', View.Book.Version);
  Say('장', IntToStr(View.Book.ChapterCount));
  Say('식별자', View.Book.Identifier);
  MessageDlg(TrimRight(Text), mtInformation, [mbOK], 0);
  FocusView;
end;

procedure TEpubCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure TEpubCommands.OutlineClick(Sender: TObject);
begin
  FShowsOutline := not FShowsOutline;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TEpubCommands.Print;
var
  I, Count: Integer;
  Size: Double;
begin
  if View = nil then Exit;
  Printer.Title := ChangeFileExt(FPage.Title, '');
  Printer.ShowDialog := True;
  Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    { Pixels of the printer for each of the page }
    Size := Printer.PixelsPerInch / 96;
    Count := View.PreparePrint(Printer.PageWidth / Size, Printer.PageHeight / Size);
    try
      for I := 0 to Count - 1 do
      begin
        if I > 0 then
          Printer.NewPage;
        View.PrintPage(Printer.Canvas, I, 0, 0, Size);
      end;
    finally
      View.EndPrint;
    end;
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

{ TOfficeEpub }

constructor TOfficeEpub.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TEpubCommands(AddFormat(TEpubCommands));
end;

function TOfficeEpub.GetView: TEpubView;
begin
  Result := FTools.View;
end;

end.
