{ What the components for editing documents have in common. A page holds one document, the
  commands of its format bring the menus, tools and panels for it, and the editor puts them
  together. The units for the formats, such as Office.SheetEditor, have a component of their own
  each. Office.Desk has one for all of them. }
unit Office.Editor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, Contnrs, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.ComCtrls, Vcl.Dialogs,
  Vcl.ExtCtrls, Vcl.Forms, Vcl.Menus, Vcl.StdCtrls, Office.Ui, Office.Chrome;

type
  TOfficeEditor = class;

  TFileEvent = procedure(Sender: TObject; const FileName: string) of object;

  { One open document. Each format has a class of its own, which holds the control for it. }
  TDocumentPage = class(TTabSheet)
  private
    FFileName, FTitle: string;
    { Its control tells of things already while it is being made. }
    FIsMade: Boolean;
    FOnStateChange, FOnZoom: TNotifyEvent;
    function IsModified: Boolean;
  protected
    { What the user has agreed to go without in the file }
    Agreed: string;
    { Makes the control, with an empty document in it }
    procedure MakeView; virtual; abstract;
    { The control tells of changes also while it goes. Its events end here. }
    procedure Silence; virtual; abstract;
    function GetControl: TWinControl; virtual; abstract;
    function GetModified: Boolean; virtual; abstract;
    procedure DoLoad(const AFileName, Password: string); virtual; abstract;
    procedure DoSave(const AFileName: string); virtual; abstract;
    { For the events of the control }
    procedure StateChanged(Sender: TObject);
    procedure ViewZoom(Sender: TObject);
    procedure ViewLink(Sender: TObject; const Link: string); virtual;
    procedure ViewRefuse(Sender: TObject; const Text: string);
    { A file that was only read. The document is a new one. }
    procedure ForgetFile(const ATitle: string);
  public
    constructor CreatePage(AOwner: TPageControl; const ATitle: string);
    destructor Destroy; override;
    { The name of the format: 'mindmap', 'markdown', 'diagram', 'board', 'image', 'html', 'sheet',
      'word', 'hwp', 'pdf', 'epub', 'slide' or 'text' }
    class function Kind: string; virtual; abstract;
    { Whether a file with this name is of the format }
    class function Reads(const AFileName: string): Boolean; virtual; abstract;
    { Why a file was not read, in words for the user. Empty when it is no failure of this format. }
    class function ProblemOf(E: Exception): string; virtual;
    { Whether the file can be read with a password }
    class function NeedsPassword(E: Exception): Boolean; virtual;
    { Raises an exception when the file cannot be read. }
    procedure Load(const AFileName: string; const Password: string = ''); virtual;
    procedure Save(const AFileName: string);
    { The kinds of files in the dialog for saving. Name is the file from before, or ''. }
    procedure SetUpDialog(Dialog: TSaveDialog; const Name: string); virtual; abstract;
    { The name of a file as the dialog wants it, without what the dialog adds }
    function PlainName(const Name: string): string; virtual;
    { The other way round, for what the dialog does not know }
    function FullName(const Name: string): string; virtual;
    { What this file would not have of the document, in words for the user. Empty when it has all
      of it, or when the user has agreed. }
    function LossesIn(const AFileName: string): string; virtual;
    function LossQuestion(const AFileName, Losses: string): string; virtual;
    { The user agrees to go without it from now on. }
    procedure AgreeToLosses(const AFileName: string); virtual;
    { Takes what is being typed }
    procedure EndEdit; virtual;
    { Something is being typed that is not in the document yet. }
    function IsTyping: Boolean; virtual;
    { Whether it may be saved without asking the user }
    function CanAutoSave: Boolean; virtual;
    { False while something is typed that the document cannot take }
    function CanLeave: Boolean; virtual;
    procedure FocusEditor; virtual;
    function CanUndo: Boolean; virtual; abstract;
    function CanRedo: Boolean; virtual; abstract;
    procedure Undo; virtual; abstract;
    procedure Redo; virtual; abstract;
    { How large it is shown, or 0 when that cannot be changed }
    function Percent: Integer; virtual;
    { Larger by a factor, or 0 for the real size }
    procedure ZoomBy(Factor: Double); virtual;
    function CanFit: Boolean; virtual;
    procedure ZoomToFit; virtual;
    property FileName: string read FFileName;
    { The name for the tab and for questions }
    property Title: string read FTitle write FTitle;
    property Modified: Boolean read IsModified;
    { What the document is edited in }
    property Control: TWinControl read GetControl;
    { The document was changed or saved, or something else is selected }
    property OnStateChange: TNotifyEvent read FOnStateChange write FOnStateChange;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

  TDocumentPageClass = class of TDocumentPage;
  TPageEvent = procedure(Sender: TObject; APage: TDocumentPage) of object;

  { Something that works on the document in front }
  TEditorPart = class(TComponent)
  private
    FHost: TOfficeEditor;
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
    procedure SetHost(Value: TOfficeEditor); virtual;
  public
    destructor Destroy; override;
    { The document in front, or nil. It can be of any format. }
    procedure ShowPage(APage: TDocumentPage); virtual; abstract;
    { Takes what was typed next to the document over to it }
    procedure Commit; virtual;
    { The document is about to be closed. }
    procedure Forget(APage: TDocumentPage); virtual;
    { Changes the document just now, so that it is not to be saved }
    function IsBusy(APage: TDocumentPage): Boolean; virtual;
    property Host: TOfficeEditor read FHost write SetHost;
  end;

  { The menus, tools and panels for one format }
  TOfficeCommands = class(TEditorPart)
  public
    { Puts all of them into the editor }
    constructor CreateIn(AEditor: TOfficeEditor); virtual;
    class function PageClass: TDocumentPageClass; virtual; abstract;
    { What a new document is called, as in "스프레드시트 1" }
    class function NewName: string; virtual;
    { The item for a new document in the menu "파일", or '' for none }
    class function NewCaption: string; virtual;
    class function NewKeys: TShortCut; virtual;
    { The files that can be opened, such as "*.xlsx;*.xlsm" }
    class function Masks: string; virtual; abstract;
    { Which of the common items of the menu "파일" it can do }
    class function MakesSvg: Boolean; virtual;
    class function MakesPng: Boolean; virtual;
    class function Prints: Boolean; virtual;
    procedure NewDocument; virtual;
    { Asks for the name of the file when there is none, or when AskName is set. Name is the one
      from before. False when the user cancels. }
    function AskFile(APage: TDocumentPage; AskName: Boolean; var Name: string): Boolean; virtual;
    { The set of tools for the ribbon }
    function ToolSet: string; virtual;
    { What the bar at the bottom shows besides the size }
    procedure ShowBar(Bar: TSheetBar); virtual;
    { What is to be said about the document at the end of the ribbon }
    function StatusText: string; virtual;
    { What stays free around the document }
    function Space: TRect; virtual;
    { The sheets or pages of the bar at the bottom }
    procedure SelectSheet(Index: Integer); virtual;
    procedure AddSheet; virtual;
    procedure RenameSheet; virtual;
    procedure DeleteSheet; virtual;
    function ToSvg: string; virtual;
    function ToPng: TBytes; virtual;
    procedure Print; virtual;
  end;

  TOfficeCommandsClass = class of TOfficeCommands;

  { The ribbon, the document and the bar below it, with menus of its own }
  TOfficeEditor = class(TCustomPanel)
  private
    FActive: Boolean;
    FAutoSaveItem, FCloseItem, FExportPngItem, FExportSvgItem, FNewLine, FOpenItem, FPrintItem,
      FRedoItem, FSaveAsItem, FSaveItem, FUndoItem, FZoomFitItem, FZoomInItem, FZoomOutItem,
      FZoomResetItem: TMenuItem;
    FEditMenu, FFileMenu, FViewMenu: TMenuItem;
    FColorDialog: TColorDialog;
    { For each format }
    FCommands: TObjectList;
    FIsBuilding: Boolean;
    { Those that show the state of the editor }
    FListeners: array of TNotifyEvent;
    FMenuBar: TMainMenu;
    FNewCount: Integer;
    { The items of the menu "파일" with the names of their formats }
    FNewItems: TStringList;
    FOneDocument: Boolean;
    FOnAutoSave, FOnStateChange: TNotifyEvent;
    FOnClosePage, FOnOpenPage, FOnSavePage: TPageEvent;
    FOnOpenOther: TFileEvent;
    FOpenDialog: TOpenDialog;
    FPages: TPageControl;
    { All that hears of the document in front: the commands and other parts }
    FParts: TObjectList;
    FRibbon: TRibbon;
    FSaveDialog: TSaveDialog;
    FSheetBar: TSheetBar;
    FStage: TPanel;
    FTimer: TTimer;
    procedure AutoSaveClick(Sender: TObject);
    procedure BarAdd(Sender: TObject);
    procedure BarDelete(Sender: TObject; Index: Integer);
    procedure BarRename(Sender: TObject; Index: Integer);
    procedure BarSelect(Sender: TObject; Index: Integer);
    procedure CloseClick(Sender: TObject);
    procedure CommitParts;
    procedure ExportPngClick(Sender: TObject);
    procedure ExportSvgClick(Sender: TObject);
    function FieldInUse: TCustomEdit;
    procedure FreePage(APage: TDocumentPage);
    function GetAutoSave: Boolean;
    function GetCommands: TOfficeCommands;
    function GetNewItem(const Kind: string): TMenuItem;
    function GetPage: TDocumentPage;
    function GetPageCount: Integer;
    function GetPageAt(Index: Integer): TDocumentPage;
    procedure Idle(Sender: TObject; var Done: Boolean);
    procedure LoadPage(APage: TDocumentPage; const FileName: string);
    function MakeItem(Menu: TMenuItem; const Caption: string; Keys: TShortCut;
      Click: TNotifyEvent): TMenuItem;
    function MakeMenu(const Caption: string): TMenuItem;
    procedure NewClick(Sender: TObject);
    procedure OpenClick(Sender: TObject);
    procedure PageZoomed(Sender: TObject);
    procedure PrintClick(Sender: TObject);
    procedure RedoClick(Sender: TObject);
    procedure SaveAsClick(Sender: TObject);
    procedure SaveClick(Sender: TObject);
    procedure SetActive(Value: Boolean);
    procedure SetAutoSave(Value: Boolean);
    procedure SetOneDocument(Value: Boolean);
    procedure SetStatus(const Value: string);
    function GetStatus: string;
    procedure TimerTick(Sender: TObject);
    procedure UndoClick(Sender: TObject);
    procedure UpdateUndo;
    procedure ZoomFitClick(Sender: TObject);
    procedure ZoomInClick(Sender: TObject);
    procedure ZoomOutClick(Sender: TObject);
    procedure ZoomResetClick(Sender: TObject);
  protected
    procedure Loaded; override;
    { When the window opens, the document has the keys, and not a field of the ribbon. }
    procedure TakeKeys;
    { Which files can be opened, for the user }
    function OpenHint: string; virtual;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Lets the editor open another format, and returns its commands. The first format that reads
      a file gets it. }
    function AddFormat(AClass: TOfficeCommandsClass): TOfficeCommands;
    procedure AddPart(Part: TEditorPart);
    procedure RemovePart(Part: TEditorPart);
    { The listener is called whenever something about the documents has changed. }
    procedure Listen(Listener: TNotifyEvent);
    procedure Unlisten(Listener: TNotifyEvent);
    { The commands for a format, or nil }
    function FindFormat(const Kind: string): TOfficeCommands;
    { The commands for the file, or nil when it cannot be opened }
    function FormatOf(const FileName: string): TOfficeCommands;
    function CanOpen(const FileName: string): Boolean;
    { A tab with an empty document. Without a title it gets the next number. Returns nil when the
      user wants to keep the document from before, see OneDocument. }
    function NewPage(AClass: TDocumentPageClass; const Title: string = ''): TDocumentPage;
    { As the item in the menu does it }
    procedure NewDocument(const Kind: string = '');
    function OpenFile(const FileName: string): Boolean;
    { Puts another file into the tab }
    procedure ReplaceFile(APage: TDocumentPage; const FileName: string);
    { For a file that was made from the document, or a picture of it: opens it next to the
      document where that is possible. }
    procedure OpenOther(const FileName: string);
    { The tab with the file, or nil }
    function FindPage(const FileName: string): TDocumentPage;
    procedure ShowPage(APage: TDocumentPage);
    { These return False when the user has canceled, or when it failed. }
    function SavePage(APage: TDocumentPage; AskName: Boolean): Boolean;
    function ClosePage(APage: TDocumentPage): Boolean;
    { Saves the documents that have a file and can be saved without asking }
    procedure SaveAll;
    { Asks what to do with changes that are not saved }
    function MayClose(APage: TDocumentPage): Boolean;
    { The same for all documents, before the window closes }
    function MayCloseAll: Boolean;
    { Asks where to, and writes the text }
    procedure ExportText(const Filter, Extension, Text: string);
    procedure ShowProblem(const What, Why: string);
    { Yes is the word on the button that goes on. }
    function Asks(const Question, Yes: string): Boolean;
    { Shows the state of the document in front anew }
    procedure UpdateCommands;
    { The same as an event for parts }
    procedure PartChanged(Sender: TObject);
    { Puts the items for new documents into this order }
    procedure SortNewItems(const Kinds: array of string);
    { Whether the item makes a new document }
    function IsNewItem(Item: TMenuItem): Boolean;
    { The menus. They become those of the form when it has none. }
    property MenuBar: TMainMenu read FMenuBar;
    property FileMenu: TMenuItem read FFileMenu;
    property EditMenu: TMenuItem read FEditMenu;
    property ViewMenu: TMenuItem read FViewMenu;
    property NewItems[const Kind: string]: TMenuItem read GetNewItem;
    property OpenItem: TMenuItem read FOpenItem;
    property SaveItem: TMenuItem read FSaveItem;
    property SaveAsItem: TMenuItem read FSaveAsItem;
    property AutoSaveItem: TMenuItem read FAutoSaveItem;
    property ExportSvgItem: TMenuItem read FExportSvgItem;
    property ExportPngItem: TMenuItem read FExportPngItem;
    property PrintItem: TMenuItem read FPrintItem;
    property CloseItem: TMenuItem read FCloseItem;
    property UndoItem: TMenuItem read FUndoItem;
    property RedoItem: TMenuItem read FRedoItem;
    property ZoomInItem: TMenuItem read FZoomInItem;
    property ZoomOutItem: TMenuItem read FZoomOutItem;
    property ZoomResetItem: TMenuItem read FZoomResetItem;
    property ZoomFitItem: TMenuItem read FZoomFitItem;
    property OpenDialog: TOpenDialog read FOpenDialog;
    property SaveDialog: TSaveDialog read FSaveDialog;
    property ColorDialog: TColorDialog read FColorDialog;
    property Ribbon: TRibbon read FRibbon;
    property SheetBar: TSheetBar read FSheetBar;
    { The gray ground that the document lies on, with the panels next to it }
    property Stage: TPanel read FStage;
    property Pages: TPageControl read FPages;
    property PageCount: Integer read GetPageCount;
    property PageAt[Index: Integer]: TDocumentPage read GetPageAt;
    { The document in front, or nil }
    property Page: TDocumentPage read GetPage;
    { The commands for it, or nil }
    property Commands: TOfficeCommands read GetCommands;
    { False while something else than the documents is in front, such as a start page }
    property Active: Boolean read FActive write SetActive;
    { What happened last, next to the buttons }
    property Status: string read GetStatus write SetStatus;
  published
    property Align;
    property Anchors;
    { Saves changes to files without being asked }
    property AutoSave: Boolean read GetAutoSave write SetAutoSave default False;
    { Another document takes the place of the one from before. Without it, each document has a
      tab, for which there is TOfficeTabs. }
    property OneDocument: Boolean read FOneDocument write SetOneDocument default True;
    property Enabled;
    property TabOrder;
    property Visible;
    { Automatic saving was switched on or off. }
    property OnAutoSave: TNotifyEvent read FOnAutoSave write FOnAutoSave;
    { A file was opened. }
    property OnOpenPage: TPageEvent read FOnOpenPage write FOnOpenPage;
    { A file was saved, but not by itself. }
    property OnSavePage: TPageEvent read FOnSavePage write FOnSavePage;
    { A document is about to go. }
    property OnClosePage: TPageEvent read FOnClosePage write FOnClosePage;
    { A file that belongs next to this document. See OpenOther. }
    property OnOpenOther: TFileEvent read FOnOpenOther write FOnOpenOther;
    { Another document is in front, or something about it has changed. }
    property OnStateChange: TNotifyEvent read FOnStateChange write FOnStateChange;
  end;

{ Takes the keyboard from a control that is about to go, and from all in it. A form does not notice
  by itself that they are gone. }
procedure LeaveControl(Control: TWinControl);

implementation

uses
  Math, System.UITypes, Vcl.Backend, Office.Json, Office.Xmind.Types, Office.ZipGate,
  Office.Drawio.Xml,
  Office.FieldUndo, Office.Prompt;

procedure LeaveControl(Control: TWinControl);
var
  Form: TCustomForm;
begin
  Form := GetParentForm(Control);
  if (Form <> nil) and (Form.ActiveControl <> nil) and
    not (csDestroying in Form.ComponentState) and
    ((Form.ActiveControl = Control) or Control.ContainsControl(Form.ActiveControl)) then
    Form.ActiveControl := nil;
end;

{ TDocumentPage }

constructor TDocumentPage.CreatePage(AOwner: TPageControl; const ATitle: string);
begin
  inherited Create(AOwner);
  FTitle := ATitle;
  PageControl := AOwner;
  { The window shows the tabs itself. }
  TabVisible := False;
  MakeView;
  FIsMade := True;
end;

destructor TDocumentPage.Destroy;
begin
  FOnStateChange := nil;
  FOnZoom := nil;
  Silence;
  inherited Destroy;
end;

function TDocumentPage.IsModified: Boolean;
begin
  Result := FIsMade and GetModified;
end;

class function TDocumentPage.ProblemOf(E: Exception): string;
begin
  Result := '';
end;

class function TDocumentPage.NeedsPassword(E: Exception): Boolean;
begin
  Result := False;
end;

procedure TDocumentPage.StateChanged(Sender: TObject);
begin
  if Assigned(FOnStateChange) then
    FOnStateChange(Self);
end;

procedure TDocumentPage.ViewZoom(Sender: TObject);
begin
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TDocumentPage.ViewRefuse(Sender: TObject; const Text: string);
begin
  MessageDlg(Text, mtInformation, [mbOK], 0);
end;

procedure TDocumentPage.ViewLink(Sender: TObject; const Link: string);
begin
  { Only what a browser or a mail program opens. A link in a file is not to start
    anything else. }
  if not IsWebLink(Link) then
  begin
    MessageDlg('이 링크는 열 수 없습니다.', mtInformation, [mbOK], 0);
    Exit;
  end;
{$ifdef DARWIN}
  SysUtils.ExecuteProcess('/usr/bin/open', [Link]);
{$endif}
end;

procedure TDocumentPage.ForgetFile(const ATitle: string);
begin
  FFileName := '';
  FTitle := ATitle;
end;

procedure TDocumentPage.Load(const AFileName, Password: string);
begin
  DoLoad(AFileName, Password);
  FFileName := AFileName;
  FTitle := ExtractFileName(AFileName);
end;

procedure TDocumentPage.Save(const AFileName: string);
begin
  EndEdit;
  DoSave(AFileName);
  FFileName := AFileName;
  FTitle := ExtractFileName(AFileName);
  StateChanged(Self);
end;

function TDocumentPage.PlainName(const Name: string): string;
begin
  Result := ChangeFileExt(Name, '');
end;

function TDocumentPage.FullName(const Name: string): string;
begin
  Result := Name;
end;

function TDocumentPage.LossesIn(const AFileName: string): string;
begin
  Result := '';
end;

function TDocumentPage.LossQuestion(const AFileName, Losses: string): string;
begin
  Result := Format('"%s" 파일에는 이 문서의 일부를 담을 수 없습니다.'#10#10'%s'#10#10 +
    '그래도 저장할까요?', [ExtractFileName(AFileName), Losses]);
end;

procedure TDocumentPage.AgreeToLosses(const AFileName: string);
begin
end;

procedure TDocumentPage.EndEdit;
begin
end;

function TDocumentPage.IsTyping: Boolean;
begin
  Result := False;
end;

function TDocumentPage.CanAutoSave: Boolean;
begin
  Result := not IsTyping;
end;

function TDocumentPage.CanLeave: Boolean;
begin
  Result := True;
end;

procedure TDocumentPage.FocusEditor;
begin
  if Control.CanFocus then
    Control.SetFocus;
end;

function TDocumentPage.Percent: Integer;
begin
  Result := 0;
end;

procedure TDocumentPage.ZoomBy(Factor: Double);
begin
end;

function TDocumentPage.CanFit: Boolean;
begin
  Result := False;
end;

procedure TDocumentPage.ZoomToFit;
begin
end;

{ TEditorPart }

destructor TEditorPart.Destroy;
begin
  if FHost <> nil then
    FHost.RemovePart(Self);
  inherited Destroy;
end;

procedure TEditorPart.SetHost(Value: TOfficeEditor);
begin
  if Value = FHost then Exit;
  if FHost <> nil then
    FHost.RemovePart(Self);
  FHost := Value;
  if Value <> nil then
  begin
    Value.FreeNotification(Self);
    Value.AddPart(Self);
  end;
end;

procedure TEditorPart.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FHost) then
    FHost := nil;
end;

procedure TEditorPart.Commit;
begin
end;

procedure TEditorPart.Forget(APage: TDocumentPage);
begin
end;

function TEditorPart.IsBusy(APage: TDocumentPage): Boolean;
begin
  Result := False;
end;

{ TOfficeCommands }

constructor TOfficeCommands.CreateIn(AEditor: TOfficeEditor);
begin
  inherited Create(AEditor);
  Host := AEditor;
end;

class function TOfficeCommands.NewName: string;
begin
  Result := '문서';
end;

class function TOfficeCommands.NewCaption: string;
begin
  Result := '';
end;

class function TOfficeCommands.NewKeys: TShortCut;
begin
  Result := scNone;
end;

class function TOfficeCommands.MakesSvg: Boolean;
begin
  Result := False;
end;

class function TOfficeCommands.MakesPng: Boolean;
begin
  Result := False;
end;

class function TOfficeCommands.Prints: Boolean;
begin
  Result := False;
end;

procedure TOfficeCommands.NewDocument;
var
  Fresh: TDocumentPage;
begin
  Fresh := Host.NewPage(PageClass);
  if Fresh <> nil then
    Fresh.FocusEditor;
end;

function TOfficeCommands.AskFile(APage: TDocumentPage; AskName: Boolean; var Name: string): Boolean;
var
  Dialog: TSaveDialog;
begin
  Result := True;
  if not AskName and (Name <> '') then Exit;
  Dialog := Host.SaveDialog;
  Dialog.FilterIndex := 1;
  APage.SetUpDialog(Dialog, Name);
  if Name = '' then
    Dialog.FileName := APage.Title
  else
    Dialog.FileName := APage.PlainName(Name);
  if not Dialog.Execute then Exit(False);
  Name := APage.FullName(Dialog.FileName);
  { The dialog has not asked about this one. }
  if (Name <> Dialog.FileName) and FileExists(Name) then
    Result := Host.Asks(Format('"%s" 파일이 이미 있습니다. 바꿀까요?', [ExtractFileName(Name)]),
      '바꾸기');
end;

function TOfficeCommands.ToolSet: string;
begin
  Result := PageClass.Kind;
end;

procedure TOfficeCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText('');
end;

function TOfficeCommands.StatusText: string;
begin
  Result := '';
end;

function TOfficeCommands.Space: TRect;
begin
  Result := Rect(12, 10, 12, 10);
end;

procedure TOfficeCommands.SelectSheet(Index: Integer);
begin
end;

procedure TOfficeCommands.AddSheet;
begin
end;

procedure TOfficeCommands.RenameSheet;
begin
end;

procedure TOfficeCommands.DeleteSheet;
begin
end;

function TOfficeCommands.ToSvg: string;
begin
  Result := '';
end;

function TOfficeCommands.ToPng: TBytes;
begin
  Result := nil;
end;

procedure TOfficeCommands.Print;
begin
end;

{ TOfficeEditor }

constructor TOfficeEditor.Create(AOwner: TComponent);
begin
  FCommands := TObjectList.Create(False);
  FParts := TObjectList.Create(False);
  FNewItems := TStringList.Create;
  FIsBuilding := True;
  inherited Create(AOwner);
  ControlStyle := ControlStyle - [csAcceptsControls];
  BevelOuter := bvNone;
  ShowCaption := False;
  Color := UiCanvas;
  Width := 720;
  Height := 480;
  FOneDocument := True;

  FMenuBar := TMainMenu.Create(Self);
  FOpenDialog := TOpenDialog.Create(Self);
  FSaveDialog := TSaveDialog.Create(Self);
  FSaveDialog.Options := [ofOverwritePrompt];
  FColorDialog := TColorDialog.Create(Self);

  FFileMenu := MakeMenu('파일');
  FOpenItem := MakeItem(FFileMenu, '열기...', scCtrl + Ord('O'), OpenClick);
  FNewLine := MakeItem(FFileMenu, '-', scNone, nil);
  FSaveItem := MakeItem(FFileMenu, '저장', scCtrl + Ord('S'), SaveClick);
  FSaveAsItem := MakeItem(FFileMenu, '다른 이름으로 저장...', scCtrl + scShift + Ord('S'),
    SaveAsClick);
  FAutoSaveItem := MakeItem(FFileMenu, '자동 저장', scNone, AutoSaveClick);
  MakeItem(FFileMenu, '-', scNone, nil);
  FExportSvgItem := MakeItem(FFileMenu, '이미지(SVG)로 내보내기...', scNone, ExportSvgClick);
  FExportPngItem := MakeItem(FFileMenu, '이미지(PNG)로 내보내기...', scNone, ExportPngClick);
  FExportSvgItem.Visible := False;
  FExportPngItem.Visible := False;
  FPrintItem := MakeItem(FFileMenu, '인쇄...', scCtrl + Ord('P'), PrintClick);
  FPrintItem.Visible := False;
  MakeItem(FFileMenu, '-', scNone, nil);
  FCloseItem := MakeItem(FFileMenu, '닫기', scCtrl + Ord('W'), CloseClick);

  FEditMenu := MakeMenu('편집');
  FUndoItem := MakeItem(FEditMenu, '실행 취소', scCtrl + Ord('Z'), UndoClick);
  FRedoItem := MakeItem(FEditMenu, '다시 실행', scCtrl + scShift + Ord('Z'), RedoClick);

  FViewMenu := MakeMenu('보기');
  FZoomInItem := MakeItem(FViewMenu, '확대', scCtrl + $BB, ZoomInClick);
  FZoomOutItem := MakeItem(FViewMenu, '축소', scCtrl + $BD, ZoomOutClick);
  FZoomResetItem := MakeItem(FViewMenu, '원래 크기', scCtrl + Ord('0'), ZoomResetClick);
  FZoomFitItem := MakeItem(FViewMenu, '창에 맞춤', scCtrl + Ord('9'), ZoomFitClick);

  FRibbon := TRibbon.Create(Self);
  FRibbon.Parent := Self;
  FRibbon.Align := alTop;
  FRibbon.SetItems(FSaveItem, FSaveAsItem, FUndoItem, FRedoItem, FAutoSaveItem);

  FSheetBar := TSheetBar.Create(Self);
  FSheetBar.Parent := Self;
  FSheetBar.Align := alBottom;
  FSheetBar.OnSelect := BarSelect;
  FSheetBar.OnDelete := BarDelete;
  FSheetBar.OnRename := BarRename;
  FSheetBar.OnAdd := BarAdd;
  FSheetBar.OnZoomReset := ZoomResetClick;

  FStage := TPanel.Create(Self);
  FStage.Parent := Self;
  FStage.Align := alClient;
  FStage.BevelOuter := bvNone;
  FStage.Color := UiCanvas;
  FStage.Padding.SetBounds(12, 10, 12, 10);

  FPages := TPageControl.Create(Self);
  FPages.Parent := FStage;
  FPages.Align := alClient;
  { With a color, the pages have no frame. }
  FPages.StripColor := UiCanvas;

  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 30000;
  FTimer.OnTimer := TimerTick;
  FCloseItem.Visible := False;
  FIsBuilding := False;
  UpdateCommands;
end;

destructor TOfficeEditor.Destroy;
var
  I: Integer;
begin
  { What others have put into the editor leaves it in one piece. }
  for I := FParts.Count - 1 downto 0 do
    if TEditorPart(FParts[I]).Owner <> Self then
      TEditorPart(FParts[I]).Host := nil;
  Destroying;
  LeaveControl(Self);
  if (Application <> nil) and (TMethod(Application.OnIdle).Data = Self) then
    Application.OnIdle := nil;
  FTimer.Enabled := False;
  { Nothing hears of the documents while they go. }
  for I := 0 to PageCount - 1 do
  begin
    PageAt[I].OnStateChange := nil;
    PageAt[I].OnZoom := nil;
  end;
  for I := FParts.Count - 1 downto 0 do
    TEditorPart(FParts[I]).Forget(nil);
  FListeners := nil;
  inherited Destroy;
  FCommands.Free;
  FParts.Free;
  FNewItems.Free;
end;

procedure TOfficeEditor.Loaded;
var
  Form: TCustomForm;
begin
  inherited Loaded;
  if csDesigning in ComponentState then Exit;
  { Without a form that has its own menus, those of the editor are there at once, and with them
    their keys. }
  Form := GetParentForm(Self);
  if (Form <> nil) and (Form.Menu = nil) then
    Form.Menu := FMenuBar;
  if not Assigned(Application.OnIdle) then
    Application.OnIdle := Idle;
  if FOneDocument and (PageCount = 0) and (FNewItems.Count > 0) then
    NewDocument;
  TakeKeys;
end;

procedure TOfficeEditor.TakeKeys;
var
  Form: TCustomForm;
begin
  Form := GetParentForm(Self);
  if (Form <> nil) and (Form.ActiveControl = nil) and (Page <> nil) then
    Form.ActiveControl := Page.Control;
end;

function TOfficeEditor.MakeMenu(const Caption: string): TMenuItem;
begin
  Result := TMenuItem.Create(Self);
  Result.Caption := Caption;
  FMenuBar.Items.Add(Result);
end;

function TOfficeEditor.MakeItem(Menu: TMenuItem; const Caption: string; Keys: TShortCut;
  Click: TNotifyEvent): TMenuItem;
begin
  Result := NewItem(Caption, Keys, Click, Self);
  Menu.Add(Result);
end;

{ Formats and parts }

function TOfficeEditor.AddFormat(AClass: TOfficeCommandsClass): TOfficeCommands;
var
  Item: TMenuItem;
  Filter, Each: string;
  I: Integer;
begin
  FIsBuilding := True;
  try
    Result := AClass.CreateIn(Self);
  finally
    FIsBuilding := False;
  end;
  FCommands.Add(Result);
  if AClass.NewCaption <> '' then
  begin
    Item := NewItem(AClass.NewCaption, AClass.NewKeys, NewClick, Self);
    Item.Tag := FCommands.Count - 1;
    FFileMenu.Insert(FFileMenu.IndexOf(FOpenItem), Item);
    FNewItems.AddObject(AClass.PageClass.Kind, Item);
  end;
  if AClass.MakesSvg then
    FExportSvgItem.Visible := True;
  if AClass.MakesPng then
    FExportPngItem.Visible := True;
  if AClass.Prints then
    FPrintItem.Visible := True;
  Filter := '';
  for I := 0 to FCommands.Count - 1 do
  begin
    Each := TOfficeCommands(FCommands[I]).Masks;
    if Filter <> '' then
      Filter := Filter + ';';
    Filter := Filter + Each;
  end;
  FOpenDialog.Filter := '열 수 있는 문서|' + Filter + '|모든 파일|*.*';
  UpdateCommands;
end;

procedure TOfficeEditor.AddPart(Part: TEditorPart);
begin
  if FParts.IndexOf(Part) < 0 then
    FParts.Add(Part);
end;

procedure TOfficeEditor.RemovePart(Part: TEditorPart);
begin
  FParts.Remove(Part);
  FCommands.Remove(Part);
end;

procedure TOfficeEditor.Listen(Listener: TNotifyEvent);
begin
  SetLength(FListeners, Length(FListeners) + 1);
  FListeners[High(FListeners)] := Listener;
end;

procedure TOfficeEditor.Unlisten(Listener: TNotifyEvent);
var
  I, J: Integer;
begin
  for I := High(FListeners) downto 0 do
    if (TMethod(FListeners[I]).Code = TMethod(Listener).Code) and
      (TMethod(FListeners[I]).Data = TMethod(Listener).Data) then
    begin
      for J := I to High(FListeners) - 1 do
        FListeners[J] := FListeners[J + 1];
      SetLength(FListeners, Length(FListeners) - 1);
    end;
end;

function TOfficeEditor.FindFormat(const Kind: string): TOfficeCommands;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to FCommands.Count - 1 do
    if TOfficeCommands(FCommands[I]).PageClass.Kind = Kind then
      Exit(TOfficeCommands(FCommands[I]));
end;

function TOfficeEditor.FormatOf(const FileName: string): TOfficeCommands;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to FCommands.Count - 1 do
    if TOfficeCommands(FCommands[I]).PageClass.Reads(FileName) then
      Exit(TOfficeCommands(FCommands[I]));
end;

function TOfficeEditor.CanOpen(const FileName: string): Boolean;
begin
  Result := FormatOf(FileName) <> nil;
end;

function TOfficeEditor.GetCommands: TOfficeCommands;
begin
  Result := nil;
  if Page <> nil then
    Result := FindFormat(Page.Kind);
end;

function TOfficeEditor.GetNewItem(const Kind: string): TMenuItem;
begin
  Result := nil;
  if FNewItems.IndexOf(Kind) >= 0 then
    Result := TMenuItem(FNewItems.Objects[FNewItems.IndexOf(Kind)]);
end;

procedure TOfficeEditor.SortNewItems(const Kinds: array of string);
var
  Kind: string;
  Item: TMenuItem;
begin
  for Kind in Kinds do
  begin
    Item := NewItems[Kind];
    if Item = nil then Continue;
    FFileMenu.Remove(Item);
    FFileMenu.Insert(FFileMenu.IndexOf(FOpenItem), Item);
  end;
end;

function TOfficeEditor.IsNewItem(Item: TMenuItem): Boolean;
begin
  Result := FNewItems.IndexOfObject(Item) >= 0;
end;

{ Documents }

function TOfficeEditor.GetPage: TDocumentPage;
begin
  Result := nil;
  if FActive then
    Result := TDocumentPage(FPages.ActivePage);
  if (Result <> nil) and not Result.FIsMade then
    Result := nil;
end;

function TOfficeEditor.GetPageCount: Integer;
begin
  Result := FPages.PageCount;
end;

function TOfficeEditor.GetPageAt(Index: Integer): TDocumentPage;
begin
  Result := TDocumentPage(FPages.Pages[Index]);
end;

function TOfficeEditor.FindPage(const FileName: string): TDocumentPage;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to PageCount - 1 do
    if PageAt[I].FileName = FileName then
      Exit(PageAt[I]);
end;

procedure TOfficeEditor.CommitParts;
var
  I: Integer;
begin
  for I := 0 to FParts.Count - 1 do
    TEditorPart(FParts[I]).Commit;
end;

procedure TOfficeEditor.SetActive(Value: Boolean);
begin
  if Value and (PageCount = 0) then Exit;
  CommitParts;
  FActive := Value;
  UpdateCommands;
end;

procedure TOfficeEditor.SetOneDocument(Value: Boolean);
begin
  FOneDocument := Value;
  { One document goes with the window. }
  FCloseItem.Visible := not Value;
end;

procedure TOfficeEditor.ShowPage(APage: TDocumentPage);
begin
  FPages.ActivePage := APage;
  Active := True;
  APage.FocusEditor;
end;

function TOfficeEditor.NewPage(AClass: TDocumentPageClass; const Title: string): TDocumentPage;
var
  Old: TDocumentPage;
  Name: string;
begin
  Old := nil;
  if FOneDocument then
    Old := Page;
  if (Old <> nil) and not MayClose(Old) then Exit(nil);
  Name := Title;
  if Name = '' then
  begin
    Inc(FNewCount);
    Name := Format('%s %d', [FindFormat(AClass.Kind).NewName, FNewCount]);
  end;
  Result := AClass.CreatePage(FPages, Name);
  Result.OnStateChange := PartChanged;
  Result.OnZoom := PageZoomed;
  FPages.ActivePage := Result;
  Active := True;
  if Old <> nil then
    FreePage(Old);
end;

procedure TOfficeEditor.NewDocument(const Kind: string);
begin
  if Kind <> '' then
    FindFormat(Kind).NewDocument
  else
    TOfficeCommands(FCommands[0]).NewDocument;
end;

procedure TOfficeEditor.LoadPage(APage: TDocumentPage; const FileName: string);
var
  Password, Hint: string;
begin
  Password := '';
  Hint := Format('"%s" 파일을 여는 암호를 적습니다', [ExtractFileName(FileName)]);
  while True do
    try
      APage.Load(FileName, Password);
      Exit;
    except
      on E: Exception do
      begin
        if not APage.NeedsPassword(E) then
          raise;
        if Password <> '' then
          Hint := '암호가 맞지 않습니다. 다시 적어 주세요';
        Password := '';
        if not AskPassword('암호', Hint, Password) or (Password = '') then
          raise;
      end;
    end;
end;

{ Why a file was not opened, for the user }
function ProblemWith(APage: TDocumentPage; E: Exception): string;
begin
  Result := APage.ProblemOf(E);
  if Result <> '' then Exit;
  if (E is EZipError) or (E is EXmlError) then
    Result := '파일이 손상되었거나 이 형식의 파일이 아닙니다.'
  else
    Result := E.Message;
end;

function TOfficeEditor.OpenHint: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to FCommands.Count - 1 do
    Result := Result + ', ' + TOfficeCommands(FCommands[I]).Masks;
  Result := '여기서 여는 파일: ' + StringReplace(StringReplace(Copy(Result, 3, MaxInt), ';', ', ',
    [rfReplaceAll]), '*', '', [rfReplaceAll]);
end;

function TOfficeEditor.OpenFile(const FileName: string): Boolean;
var
  Old, Fresh: TDocumentPage;
  Format_: TOfficeCommands;
  Why: string;
begin
  Fresh := FindPage(FileName);
  if Fresh <> nil then
  begin
    ShowPage(Fresh);
    Exit(True);
  end;
  Format_ := FormatOf(FileName);
  if Format_ = nil then
  begin
    ShowProblem(Format('"%s" 파일은 이 버전에서 열 수 없습니다.', [ExtractFileName(FileName)]),
      OpenHint);
    Exit(False);
  end;
  Old := Page;
  if FOneDocument and (Old <> nil) and not MayClose(Old) then Exit(False);
  Fresh := Format_.PageClass.CreatePage(FPages, ExtractFileName(FileName));
  Fresh.OnStateChange := PartChanged;
  Fresh.OnZoom := PageZoomed;
  FPages.ActivePage := Fresh;
  Active := True;
  try
    LoadPage(Fresh, FileName);
  except
    on E: Exception do
    begin
      Why := ProblemWith(Fresh, E);
      { Gone before the message, so that no empty document stands behind it }
      FreePage(Fresh);
      if Old <> nil then
        ShowPage(Old)
      else
        Active := False;
      ShowProblem(Format('"%s" 파일을 열지 못했습니다.', [ExtractFileName(FileName)]), Why);
      Exit(False);
    end;
  end;
  if FOneDocument and (Old <> nil) then
    FreePage(Old);
  if Assigned(FOnOpenPage) then
    FOnOpenPage(Self, Fresh);
  Fresh.FocusEditor;
  UpdateCommands;
  Result := True;
end;

procedure TOfficeEditor.ReplaceFile(APage: TDocumentPage; const FileName: string);
begin
  if FindPage(FileName) <> nil then
  begin
    ShowPage(FindPage(FileName));
    Exit;
  end;
  if not MayClose(APage) then Exit;
  try
    APage.Load(FileName);
  except
    on E: Exception do
      ShowProblem(Format('"%s" 파일을 열지 못했습니다.', [ExtractFileName(FileName)]),
        ProblemWith(APage, E));
  end;
  APage.FocusEditor;
  UpdateCommands;
end;

procedure TOfficeEditor.OpenOther(const FileName: string);
begin
  if Assigned(FOnOpenOther) then
    FOnOpenOther(Self, FileName)
  else if not FOneDocument and CanOpen(FileName) then
    OpenFile(FileName)
  else
    Status := '파일이 있는 곳: ' + FileName;
end;

procedure TOfficeEditor.FreePage(APage: TDocumentPage);
var
  Index, I: Integer;
  WasActive: Boolean;
  Form: TCustomForm;
begin
  for I := 0 to FParts.Count - 1 do
    TEditorPart(FParts[I]).Forget(APage);
  if Assigned(FOnClosePage) then
    FOnClosePage(Self, APage);
  Index := APage.PageIndex;
  WasActive := FPages.ActivePage = APage;
  APage.Free;
  if PageCount = 0 then
    FActive := False
  else if WasActive then
    FPages.ActivePageIndex := Min(Index, PageCount - 1);
  UpdateCommands;
  Form := GetParentForm(Self);
  if (Page <> nil) and (Form <> nil) and Form.Visible then
    Page.FocusEditor;
end;

procedure TOfficeEditor.ShowProblem(const What, Why: string);
begin
  MessageDlg(What + #10#10 + Why, mtError, [mbOK], 0);
end;

function TOfficeEditor.Asks(const Question, Yes: string): Boolean;
begin
  Result := Backend.MessageBox(Application.Title, Question, mtConfirmation, [Yes, '취소'], 0, 1) = 0;
end;

function TOfficeEditor.SavePage(APage: TDocumentPage; AskName: Boolean): Boolean;
var
  Name, Losses: string;
begin
  Result := False;
  CommitParts;
  Name := APage.FileName;
  if not FindFormat(APage.Kind).AskFile(APage, AskName, Name) then Exit;
  try
    Losses := APage.LossesIn(Name);
    if Losses <> '' then
    begin
      if not Asks(APage.LossQuestion(Name, Losses), '저장') then Exit;
      APage.AgreeToLosses(Name);
    end;
    APage.Save(Name);
  except
    on E: Exception do
    begin
      ShowProblem(Format('"%s" 파일을 저장하지 못했습니다.', [ExtractFileName(Name)]), E.Message);
      Exit;
    end;
  end;
  if Assigned(FOnSavePage) then
    FOnSavePage(Self, APage);
  UpdateCommands;
  FRibbon.Status := '저장됨';
  Result := True;
end;

procedure TOfficeEditor.SaveAll;
var
  Each: TDocumentPage;
  I: Integer;
  Status: string;

  function IsBusy: Boolean;
  var
    J: Integer;
  begin
    Result := False;
    for J := 0 to FParts.Count - 1 do
      if TEditorPart(FParts[J]).IsBusy(Each) then
        Result := True;
  end;

begin
  Status := '';
  for I := 0 to PageCount - 1 do
  begin
    Each := PageAt[I];
    { A title that is being typed is not taken away from the user. }
    if (Each.FileName = '') or not Each.Modified or IsBusy or not Each.CanAutoSave then
      Continue;
    try
      { The user is asked about these when saving by hand. }
      if Each.LossesIn(Each.FileName) <> '' then
      begin
        Status := '자동 저장 안 함: 저장하기 전에 확인할 것이 있음';
        Continue;
      end;
      Each.Save(Each.FileName);
      Status := '저장됨';
    except
      { Without a dialog, which would come up again and again }
      on E: Exception do
      begin
        FRibbon.Status := '저장 실패: ' + E.Message;
        Exit;
      end;
    end;
  end;
  if Status <> '' then
    FRibbon.Status := Status;
end;

function TOfficeEditor.MayClose(APage: TDocumentPage): Boolean;
begin
  { What is being typed counts as a change. }
  CommitParts;
  APage.EndEdit;
  { There was a message about what is wrong with it. }
  if not APage.CanLeave then Exit(False);
  if not APage.Modified then Exit(True);
  ShowPage(APage);
  case Backend.MessageBox(Application.Title, Format('"%s"의 바뀐 내용을 저장할까요?',
    [APage.Title]), mtConfirmation, ['저장', '취소', '저장 안 함'], 0, 1) of
    0: Result := SavePage(APage, False);
    2: Result := True;
  else
    Result := False;
  end;
end;

function TOfficeEditor.MayCloseAll: Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to PageCount - 1 do
    if not MayClose(PageAt[I]) then Exit;
  Result := True;
end;

function TOfficeEditor.ClosePage(APage: TDocumentPage): Boolean;
begin
  Result := MayClose(APage);
  if Result then
    FreePage(APage);
end;

procedure TOfficeEditor.ExportText(const Filter, Extension, Text: string);
var
  Stream: TFileStream;
begin
  FSaveDialog.Filter := Filter;
  FSaveDialog.DefaultExt := Extension;
  { The dialog adds the extension. }
  FSaveDialog.FilterIndex := 1;
  FSaveDialog.FileName := Page.PlainName(Page.Title);
  if not FSaveDialog.Execute then Exit;
  try
    Stream := TFileStream.Create(FSaveDialog.FileName, fmCreate);
    try
      if Text <> '' then
        Stream.WriteBuffer(Text[1], Length(Text));
    finally
      Stream.Free;
    end;
    FRibbon.Status := '내보냈습니다: ' + FSaveDialog.FileName;
  except
    on E: Exception do
      ShowProblem('내보내지 못했습니다.', E.Message);
  end;
end;

{ What can be done now }

procedure TOfficeEditor.PartChanged(Sender: TObject);
begin
  UpdateCommands;
end;

procedure TOfficeEditor.PageZoomed(Sender: TObject);
begin
  if (Page <> nil) and (Page.Percent > 0) then
    FSheetBar.SetPercent(Page.Percent);
end;

{ A field that has the keyboard undoes its own text. }
function TOfficeEditor.FieldInUse: TCustomEdit;
var
  Form: TCustomForm;
begin
  Result := nil;
  Form := GetParentForm(Self);
  if (Form <> nil) and (Form.ActiveControl is TCustomEdit) then
    Result := TCustomEdit(Form.ActiveControl);
end;

procedure TOfficeEditor.UpdateUndo;
var
  InField: Boolean;
begin
  InField := FieldInUse <> nil;
  FUndoItem.Enabled := (Page <> nil) and (InField or Page.CanUndo);
  FRedoItem.Enabled := (Page <> nil) and (InField or Page.CanRedo);
end;

procedure TOfficeEditor.Idle(Sender: TObject; var Done: Boolean);
var
  Form: TCustomForm;
begin
  Form := GetParentForm(Self);
  if (Form <> nil) and FieldTurn(Form.ActiveControl) then
    UpdateUndo;
end;

procedure TOfficeEditor.UpdateCommands;
var
  I: Integer;
  Mine: TOfficeCommands;
  CanZoom: Boolean;
  Place: TRect;
begin
  { Pages tell of changes while they are made. }
  if (csDestroying in ComponentState) or FIsBuilding then Exit;
  Mine := Commands;
  FSaveItem.Enabled := Page <> nil;
  FSaveAsItem.Enabled := Page <> nil;
  FCloseItem.Enabled := Page <> nil;
  FExportSvgItem.Enabled := (Mine <> nil) and Mine.MakesSvg;
  FExportPngItem.Enabled := (Mine <> nil) and Mine.MakesPng;
  FPrintItem.Enabled := (Mine <> nil) and Mine.Prints;
  UpdateUndo;
  for I := 0 to FParts.Count - 1 do
    TEditorPart(FParts[I]).ShowPage(Page);
  CanZoom := (Page <> nil) and (Page.Percent > 0);
  FZoomInItem.Enabled := CanZoom;
  FZoomOutItem.Enabled := CanZoom;
  FZoomResetItem.Enabled := CanZoom;
  FZoomFitItem.Enabled := (Page <> nil) and Page.CanFit;
  FSheetBar.SetNote('');
  FRibbon.Status := '';
  if Mine = nil then
    FRibbon.ToolSet := ''
  else
  begin
    Place := Mine.Space;
    FStage.Padding.SetBounds(Place.Left, Place.Top, Place.Right, Place.Bottom);
    if CanZoom then
    begin
      Mine.ShowBar(FSheetBar);
      FSheetBar.SetPercent(Page.Percent);
    end;
    FRibbon.ToolSet := Mine.ToolSet;
    FRibbon.Status := Mine.StatusText;
  end;
  FRibbon.Visible := FActive;
  FSheetBar.Visible := CanZoom;
  FStage.Visible := FActive;
  FRibbon.Renew;
  for I := 0 to High(FListeners) do
    FListeners[I](Self);
  if Assigned(FOnStateChange) then
    FOnStateChange(Self);
end;

function TOfficeEditor.GetStatus: string;
begin
  Result := FRibbon.Status;
end;

procedure TOfficeEditor.SetStatus(const Value: string);
begin
  FRibbon.Status := Value;
end;

{ The bar at the bottom }

procedure TOfficeEditor.BarSelect(Sender: TObject; Index: Integer);
begin
  if Commands = nil then Exit;
  CommitParts;
  Commands.SelectSheet(Index);
  Page.FocusEditor;
end;

procedure TOfficeEditor.BarAdd(Sender: TObject);
begin
  if Commands <> nil then
    Commands.AddSheet;
end;

procedure TOfficeEditor.BarDelete(Sender: TObject; Index: Integer);
begin
  BarSelect(Sender, Index);
  if Commands <> nil then
    Commands.DeleteSheet;
end;

procedure TOfficeEditor.BarRename(Sender: TObject; Index: Integer);
begin
  BarSelect(Sender, Index);
  if Commands <> nil then
    Commands.RenameSheet;
end;

{ Menus }

procedure TOfficeEditor.NewClick(Sender: TObject);
begin
  TOfficeCommands(FCommands[TMenuItem(Sender).Tag]).NewDocument;
end;

procedure TOfficeEditor.OpenClick(Sender: TObject);
begin
  if FOpenDialog.Execute then
    OpenFile(FOpenDialog.FileName);
end;

procedure TOfficeEditor.SaveClick(Sender: TObject);
begin
  if Page <> nil then
    SavePage(Page, False);
end;

procedure TOfficeEditor.SaveAsClick(Sender: TObject);
begin
  if Page <> nil then
    SavePage(Page, True);
end;

procedure TOfficeEditor.CloseClick(Sender: TObject);
begin
  if Page <> nil then
    ClosePage(Page);
end;

function TOfficeEditor.GetAutoSave: Boolean;
begin
  Result := FAutoSaveItem.Checked;
end;

procedure TOfficeEditor.SetAutoSave(Value: Boolean);
begin
  if Value = AutoSave then Exit;
  FAutoSaveItem.Checked := Value;
  FTimer.Enabled := Value and not (csDesigning in ComponentState);
  FRibbon.Renew;
end;

procedure TOfficeEditor.AutoSaveClick(Sender: TObject);
begin
  AutoSave := not AutoSave;
  if Assigned(FOnAutoSave) then
    FOnAutoSave(Self);
end;

procedure TOfficeEditor.TimerTick(Sender: TObject);
begin
  if AutoSave then
    SaveAll;
end;

procedure TOfficeEditor.ExportSvgClick(Sender: TObject);
begin
  if (Commands <> nil) and Commands.MakesSvg then
    ExportText('SVG 그림|*.svg', 'svg', Commands.ToSvg);
end;

procedure TOfficeEditor.ExportPngClick(Sender: TObject);
var
  Data: TBytes;
  Text: string;
begin
  if (Commands = nil) or not Commands.MakesPng then Exit;
  Data := Commands.ToPng;
  SetLength(Text, Length(Data));
  if Data <> nil then
    Move(Data[0], Text[1], Length(Data));
  ExportText('PNG 그림|*.png', 'png', Text);
end;

procedure TOfficeEditor.PrintClick(Sender: TObject);
begin
  if Commands = nil then Exit;
  try
    Commands.Print;
  except
    on E: Exception do
      ShowProblem('인쇄하지 못했습니다.', E.Message);
  end;
end;

procedure TOfficeEditor.UndoClick(Sender: TObject);
begin
  if FieldInUse <> nil then
    UndoField(FieldInUse)
  else if Page <> nil then
    Page.Undo;
end;

procedure TOfficeEditor.RedoClick(Sender: TObject);
begin
  if FieldInUse <> nil then
    RedoField(FieldInUse)
  else if Page <> nil then
    Page.Redo;
end;

procedure TOfficeEditor.ZoomInClick(Sender: TObject);
begin
  if Page <> nil then
    Page.ZoomBy(1.25);
end;

procedure TOfficeEditor.ZoomOutClick(Sender: TObject);
begin
  if Page <> nil then
    Page.ZoomBy(1 / 1.25);
end;

procedure TOfficeEditor.ZoomResetClick(Sender: TObject);
begin
  if Page <> nil then
    Page.ZoomBy(0);
end;

procedure TOfficeEditor.ZoomFitClick(Sender: TObject);
begin
  if (Page <> nil) and Page.CanFit then
    Page.ZoomToFit;
end;

end.
