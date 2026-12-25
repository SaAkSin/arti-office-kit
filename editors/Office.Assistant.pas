{ The menu "AI": the helper next to the document, books in another language, pages that are only
  pictures, the agent and the settings for all of it. As a component, it brings the helper into
  an editor. It knows all formats, so that a program with it holds all of them. }
unit Office.Assistant;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, Contnrs, SysUtils, System.UITypes, Vcl.Controls, Vcl.Forms, Vcl.Menus,
  Vcl.Dialogs, Office.Epub.Book, Office.Pdf.Document, Office.Pdf.Notes, Office.PdfView,
  Office.EpubView, Office.Ai.Hub, Office.Ai.Jobs, Office.Ai.Epubs, Office.Ai.Pdfs,
  Office.Ai.Translate, Office.Ai.Scans, Office.Editor, Office.Desk, Office.Prompt, Office.Ai.Files,
  Office.Ai.Talk, Office.Ai.Panel, Office.Ai.JobWindow;

type
  { What is known of the pages of one PDF. It goes with the conversation. }
  TPageReader = class(TComponent)
  private
    FPage: TDocumentPage;
    FStore: TAiStore;
    function ReadingOf(Page: Integer): string;
  end;

  TOfficeAssistant = class(TEditorPart)
  private
    FHub: TAiHub;
    FStore: TAiStore;
    FPanel: TAiPanel;
    FPage: TDocumentPage;
    FTalks: TObjectList;
    FItems: TStringList;
    FMenu: TMenuItem;
    FFolder: string;
    FIsOpen: Boolean;
    FOnAgent, FOnSettings: TNotifyEvent;
    function Add(const Name, Caption: string; Click: TNotifyEvent;
      ShortCut: TShortCut = 0): TMenuItem;
    procedure AttachClick(Sender: TObject);
    procedure AgentClick(Sender: TObject);
    procedure BookClick(Sender: TObject);
    procedure BookMade(Sender: TObject; const FileName: string);
    procedure ClosePanel(Sender: TObject);
    function GetEditor: TOfficeEditor;
    function GetItem(const Name: string): TMenuItem;
    procedure HubChanged(Sender: TObject);
    procedure PanelClick(Sender: TObject);
    procedure ReadPages(Sender: TObject; const Pages: TIntegers);
    function PageOf(Skill: TObject): TDocumentPage;
    procedure PlacePanel;
    procedure ScanClick(Sender: TObject);
    procedure ScanText(Sender: TObject; const Title, Text: string);
    procedure SettingsClick(Sender: TObject);
    procedure SetFolder(const Value: string);
    procedure SetIsOpen(Value: Boolean);
    function TalkOf(APage: TDocumentPage): TAiTalk;
    procedure Start;
    procedure Tell(const Text: string);
    procedure TranslateAsked(Sender: TObject; const Language: string; const Chapters: TAiNumbers);
  protected
    procedure Loaded; override;
    procedure SetHost(Value: TOfficeEditor); override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure ShowPage(APage: TDocumentPage); override;
    procedure Forget(APage: TDocumentPage); override;
    { A request changes the document just now. }
    function IsBusy(APage: TDocumentPage): Boolean; override;
    { Shows what is asked before a book is translated, or pages are read }
    procedure TranslateBook(APage: TDocumentPage; const Language: string;
      const Chapters: TAiNumbers);
    procedure ReadScans(APage: TDocumentPage; const Pages: TAiNumbers);
    { These are nil without a folder. }
    property Hub: TAiHub read FHub;
    property Store: TAiStore read FStore;
    property Panel: TAiPanel read FPanel;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property IsOpen: Boolean read FIsOpen write SetIsOpen;
  published
    property Editor: TOfficeEditor read GetEditor write SetHost;
    { Where the settings and the results are kept, such as "~/Documents/Helper". Without it there
      is no helper. }
    property Folder: string read FFolder write SetFolder;
    { Without these there are no items for them in the menu. }
    property OnAgent: TNotifyEvent read FOnAgent write FOnAgent;
    property OnSettings: TNotifyEvent read FOnSettings write FOnSettings;
  end;

{ "1-3, 5" as numbers from 0, or nil when it is nothing of the kind }
function ReadNumbers(const Text: string; Count: Integer): TAiNumbers;
{ The other way round }
function WriteNumbers(const Numbers: TAiNumbers): string;

implementation

uses
  Math, DateUtils, Office.FieldUndo, Office.MarkdownEditor;

function ReadNumbers(const Text: string; Count: Integer): TAiNumbers;
var
  Part: string;
  First, Last, P, I: Integer;
  Taken: array of Boolean;
begin
  Result := nil;
  Taken := nil;
  SetLength(Taken, Count);
  for Part in Text.Split([',']) do
  begin
    if Trim(Part) = '' then Continue;
    P := Pos('-', Part);
    if P = 0 then
      P := Pos('~', Part);
    if P > 0 then
    begin
      First := StrToIntDef(Trim(Copy(Part, 1, P - 1)), 0);
      Last := StrToIntDef(Trim(Copy(Part, P + 1, MaxInt)), 0);
    end
    else
    begin
      First := StrToIntDef(Trim(Part), 0);
      Last := First;
    end;
    if (First < 1) or (Last < First) or (Last > Count) then Exit;
    for I := First to Last do
      Taken[I - 1] := True;
  end;
  for I := 0 to High(Taken) do
    if Taken[I] then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := I;
    end;
end;

function WriteNumbers(const Numbers: TAiNumbers): string;
var
  I, First: Integer;
begin
  Result := '';
  I := 0;
  while I <= High(Numbers) do
  begin
    First := I;
    while (I < High(Numbers)) and (Numbers[I + 1] = Numbers[I] + 1) do
      Inc(I);
    if Result <> '' then
      Result := Result + ', ';
    Result := Result + IntToStr(Numbers[First] + 1);
    if I > First then
      Result := Result + '-' + IntToStr(Numbers[I] + 1);
    Inc(I);
  end;
end;

constructor TOfficeAssistant.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTalks := TObjectList.Create(True);
  FItems := TStringList.Create;
  FMenu := TMenuItem.Create(Self);
  FMenu.Caption := 'AI';
  FMenu.Visible := False;
  Add('Panel', 'AI 도우미', PanelClick, scCtrl + scShift + Ord('I'));
  Add('Attach', '질문에 파일 첨부...', AttachClick);
  FMenu.Add(NewItem('-', scNone, nil, Self));
  Add('Book', '책 번역...', BookClick);
  Add('Scan', '스캔 글자 인식...', ScanClick);
  FMenu.Add(NewItem('-', scNone, nil, Self));
  Add('Agent', '에이전트 모드...', AgentClick);
  Add('Settings', 'AI 설정...', SettingsClick);
end;

destructor TOfficeAssistant.Destroy;
var
  I: Integer;
begin
  { Its menu goes, and the ribbon has a button for it. }
  Host := nil;
  { The windows of jobs use the store. }
  for I := ComponentCount - 1 downto 0 do
    if Components[I] is TJobForm then
      Components[I].Free;
  if FHub <> nil then
  begin
    FHub.Unlisten(HubChanged);
    FPanel.Talk := nil;
  end;
  { Requests that are still running end here, and their programs with them. }
  FTalks.Free;
  FItems.Free;
  { It hears of the hub until the end. }
  FreeAndNil(FPanel);
  FStore.Free;
  inherited Destroy;
end;

function TOfficeAssistant.GetEditor: TOfficeEditor;
begin
  Result := Host;
end;

procedure TOfficeAssistant.SetHost(Value: TOfficeEditor);
begin
  if Value = Host then Exit;
  if Host <> nil then
  begin
    Host.MenuBar.Items.Remove(FMenu);
    Host.Ribbon.AiItem := nil;
    Host.Ribbon.Renew;
    if FPanel <> nil then
    begin
      LeaveControl(FPanel);
      FPanel.Parent := nil;
    end;
  end;
  inherited SetHost(Value);
  if Value = nil then Exit;
  Value.MenuBar.Items.Insert(Value.MenuBar.Items.IndexOf(Value.ViewMenu), FMenu);
  Value.Ribbon.AiItem := Items['Panel'];
  PlacePanel;
  Value.UpdateCommands;
end;

{ At the very edge, and the panels of the document next to it }
procedure TOfficeAssistant.PlacePanel;
begin
  if (FPanel = nil) or (Host = nil) then Exit;
  FPanel.Parent := Host.Stage;
  FPanel.SendToBack;
end;

procedure TOfficeAssistant.SetFolder(const Value: string);
begin
  if (FHub <> nil) and (Value <> FFolder) then
    raise Exception.Create('The helper works with its folder already');
  FFolder := Value;
  if not (csLoading in ComponentState) then
    Start;
end;

procedure TOfficeAssistant.Loaded;
begin
  inherited Loaded;
  Start;
end;

procedure TOfficeAssistant.Start;
var
  Place: string;
begin
  { In the IDE, no program is asked for anything. }
  if (FFolder = '') or (FHub <> nil) or (csDesigning in ComponentState) then Exit;
  Place := FFolder;
  if Copy(Place, 1, 2) = '~/' then
    Place := GetUserDir + Copy(Place, 3, MaxInt);
  Place := IncludeTrailingPathDelimiter(Place);
  FHub := TAiHub.Create(Self, Place + 'ai.json');
  FStore := TAiStore.Create(Place + 'ai-results');
  FPanel := TAiPanel.Create(Self, FHub);
  FPanel.Visible := False;
  FPanel.Align := alRight;
  FPanel.OnClose := ClosePanel;
  FPanel.OnSettings := SettingsClick;
  FPanel.OnAttach := AttachClick;
  FHub.Listen(HubChanged);
  PlacePanel;
  if Host <> nil then
    Host.UpdateCommands;
end;

function TOfficeAssistant.Add(const Name, Caption: string; Click: TNotifyEvent;
  ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, ShortCut, Click, Self);
  Result.Name := 'Ai' + Name;
  FItems.AddObject(Name, Result);
  FMenu.Add(Result);
end;

function TOfficeAssistant.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOf(Name)]);
end;

function TOfficeAssistant.TalkOf(APage: TDocumentPage): TAiTalk;
var
  I: Integer;
  Reader: TPageReader;
begin
  for I := 0 to FTalks.Count - 1 do
    if TAiTalk(FTalks[I]).Page = APage then
      Exit(TAiTalk(FTalks[I]));
  Result := TAiTalk.Create(APage, FHub);
  FTalks.Add(Result);
  if Result.Skill is TEpubSkill then
    TEpubSkill(Result.Skill).OnTranslate := TranslateAsked;
  if Result.Skill is TPdfSkill then
  begin
    TPdfSkill(Result.Skill).OnReadPages := ReadPages;
    Reader := TPageReader.Create(Result);
    Reader.FPage := APage;
    Reader.FStore := FStore;
    TPdfSkill(Result.Skill).OnReading := Reader.ReadingOf;
  end;
end;

procedure TOfficeAssistant.ShowPage(APage: TDocumentPage);
var
  IsOn: Boolean;
  Space: TRect;
begin
  FPage := APage;
  { Without a folder there is nothing at all. }
  FMenu.Visible := FHub <> nil;
  IsOn := (FHub <> nil) and not FHub.IsAiOff;
  Items['Panel'].Visible := IsOn;
  Items['Panel'].Enabled := APage <> nil;
  Items['Panel'].Checked := FIsOpen and (APage <> nil);
  Items['Attach'].Visible := IsOn;
  Items['Attach'].Enabled := APage <> nil;
  Items['Book'].Visible := IsOn;
  Items['Book'].Enabled := (APage <> nil) and (APage.Epub <> nil);
  Items['Scan'].Visible := IsOn;
  Items['Scan'].Enabled := (APage <> nil) and (APage.Pdf <> nil);
  Items['Agent'].Visible := IsOn and Assigned(FOnAgent);
  Items['Settings'].Visible := Assigned(FOnSettings);
  if FPanel = nil then Exit;
  if IsOn and FIsOpen and (APage <> nil) then
  begin
    FPanel.Talk := TalkOf(APage);
    { It is a card, and stands away from the edges everywhere, also where the document does not. }
    Space := Host.Commands.Space;
    FPanel.Margins.SetBounds(0, 10 - Space.Top, 12 - Space.Right, 10 - Space.Bottom);
    FPanel.AlignWithMargins := True;
    FPanel.Visible := True;
  end
  else
  begin
    FPanel.Visible := False;
    if APage = nil then
      FPanel.Talk := nil;
  end;
end;

procedure TOfficeAssistant.Forget(APage: TDocumentPage);
var
  I: Integer;
begin
  { nil stands for all of them. }
  for I := FTalks.Count - 1 downto 0 do
    if (APage = nil) or (TAiTalk(FTalks[I]).Page = APage) then
    begin
      if FPanel.Talk = FTalks[I] then
        FPanel.Talk := nil;
      FTalks.Delete(I);
    end;
  if (APage = nil) or (FPage = APage) then
    FPage := nil;
end;

function TOfficeAssistant.IsBusy(APage: TDocumentPage): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to FTalks.Count - 1 do
    if TAiTalk(FTalks[I]).Page = APage then
      Result := TAiTalk(FTalks[I]).IsRunning;
end;

procedure TOfficeAssistant.SetIsOpen(Value: Boolean);
begin
  if (Value = FIsOpen) or (FHub = nil) then Exit;
  FIsOpen := Value;
  { Programs are only asked for when somebody wants to use them. }
  if Value then
    FHub.Refresh;
  if Host <> nil then
  begin
    { The keys go back to the document with the panel, and with them what can be undone. }
    if not Value then
    begin
      LeaveControl(FPanel);
      if (Host.Page <> nil) and (GetParentForm(Host).ActiveControl = nil) then
        Host.Page.FocusEditor;
    end;
    Host.UpdateCommands;
  end;
  if Value and FPanel.Visible and FPanel.Input.CanFocus then
    FPanel.Input.SetFocus;
end;

procedure TOfficeAssistant.PanelClick(Sender: TObject);
begin
  IsOpen := not IsOpen;
end;

procedure TOfficeAssistant.ClosePanel(Sender: TObject);
begin
  IsOpen := False;
end;

procedure TOfficeAssistant.HubChanged(Sender: TObject);
begin
  { The whole of it can have been switched off or on. }
  if Items['Panel'].Visible = FHub.IsAiOff then
    if Host <> nil then
      Host.UpdateCommands;
end;

procedure TOfficeAssistant.SettingsClick(Sender: TObject);
begin
  if Assigned(FOnSettings) then
    FOnSettings(Self);
end;

procedure TOfficeAssistant.AgentClick(Sender: TObject);
begin
  if Assigned(FOnAgent) then
    FOnAgent(Self);
end;

function NumbersNeeded(const What: string; Count: Integer): string;
begin
  if Count = 1 then
    Result := What + ' 하나뿐입니다. 1로 적어 주세요.'
  else
    Result := Format('%s 1부터 %d까지의 숫자로 적어 주세요. 예: 1-%d', [What, Count, Min(Count, 3)]);
end;

procedure TOfficeAssistant.Tell(const Text: string);
begin
  MessageDlg(Text, mtInformation, [mbOK], 0);
end;

procedure TOfficeAssistant.AttachClick(Sender: TObject);
var
  Dialog: TOpenDialog;
  Name: string;
begin
  if FPage = nil then Exit;
  IsOpen := True;
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Title := '첨부할 파일';
    Dialog.Options := Dialog.Options + [ofAllowMultiSelect, ofFileMustExist];
    if Dialog.Execute then
      for Name in Dialog.Files do
        { The model would read something else than the user sees. }
        if (Host.FindPage(Name) <> nil) and Host.FindPage(Name).Modified then
          FPanel.ShowProblem(ExtractFileName(Name) +
            ': 이 앱에서 열려 있고 저장하지 않은 변경이 있습니다. 저장한 뒤 첨부해 주세요.')
        else
          FPanel.Attach(Name);
  finally
    Dialog.Free;
  end;
end;

{ Books }

procedure TOfficeAssistant.BookClick(Sender: TObject);
begin
  TranslateBook(FPage, '', nil);
end;

procedure TOfficeAssistant.TranslateAsked(Sender: TObject; const Language: string;
  const Chapters: TAiNumbers);
begin
  TranslateBook(PageOf(Sender), Language, Chapters);
end;

procedure TOfficeAssistant.TranslateBook(APage: TDocumentPage; const Language: string;
  const Chapters: TAiNumbers);
var
  Book: TEpubBook;
  Values: TStringArray;
  Fields: array[0..4] of string;
  I: Integer;
  List: TAiNumbers;
  Form: TBookForm;
begin
  if (APage = nil) or (APage.Epub = nil) then Exit;
  APage.EndEdit;
  Book := APage.Epub.Book;
  if Book.IsFixed then
  begin
    Tell('쪽 배치가 고정된 책은 번역할 수 없습니다.');
    Exit;
  end;
  Fields[0] := 'list:언어';
  for I := 0 to BookLanguageCount - 1 do
    Fields[0] := Fields[0] + '|' + BookLanguage(I).Title;
  Fields[1] := 'list:새 책|번역만|원문과 번역을 함께';
  Fields[2] := Format('text:장 (1-%d)', [Book.ChapterCount]);
  Fields[3] := 'check:쉬운 말로 풀어쓰기';
  Fields[4] := 'check:전에 옮겨 둔 것도 다시';
  Values := TStringArray.Create('0', '0', '', '0', '0');
  I := FindBookLanguage(UsualLanguage(Book));
  if Language <> '' then
    I := FindBookLanguage(Language);
  Values[0] := IntToStr(I);
  if Chapters <> nil then
    Values[2] := WriteNumbers(Chapters);
  if not AskValues('책 번역', '지금 책은 그대로 두고 새 책을 만듭니다. 장을 비워 두면 책 전체를 옮깁니다.',
    Fields, Values) then Exit;
  List := nil;
  if Trim(Values[2]) <> '' then
  begin
    List := ReadNumbers(Values[2], Book.ChapterCount);
    if List = nil then
    begin
      Tell(NumbersNeeded('장은', Book.ChapterCount));
      Exit;
    end;
  end;
  Form := TBookForm.CreateBook(Self, FHub, FStore, Book.Save(LocalTimeToUniversal(Now)),
    ChangeFileExt(APage.Title, ''), ExtractFilePath(APage.FileName),
    BookLanguage(StrToInt(Values[0])).Code, Values[1] = '1', Values[3] = '1', List,
    Values[4] <> '1');
  Form.OnMade := BookMade;
  FHub.Refresh;
  Form.Show;
end;

procedure TOfficeAssistant.BookMade(Sender: TObject; const FileName: string);
begin
  if Host <> nil then
    Host.OpenOther(FileName);
end;

{ Scans }

function TPageReader.ReadingOf(Page: Integer): string;
begin
  Result := KnownReading(FStore, FPage.Pdf.Document, Page);
end;

function TOfficeAssistant.PageOf(Skill: TObject): TDocumentPage;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to FTalks.Count - 1 do
    if TAiTalk(FTalks[I]).Skill = Skill then
      Result := TAiTalk(FTalks[I]).Page;
end;

procedure TOfficeAssistant.ReadPages(Sender: TObject; const Pages: TIntegers);
var
  List: TAiNumbers;
  I: Integer;
begin
  List := nil;
  SetLength(List, Length(Pages));
  for I := 0 to High(Pages) do
    List[I] := Pages[I];
  ReadScans(PageOf(Sender), List);
end;

procedure TOfficeAssistant.ScanClick(Sender: TObject);
begin
  ReadScans(FPage, nil);
end;

procedure TOfficeAssistant.ReadScans(APage: TDocumentPage; const Pages: TAiNumbers);
var
  Source, Doc: TPdfDocument;
  Values: TStringArray;
  List: TAiNumbers;
  I: Integer;
  Hint: string;
  Form: TScanForm;
begin
  if (APage = nil) or (APage.Pdf = nil) then Exit;
  { A page goes as a picture, so that what is to be blacked out would go too. }
  if HasHidden(APage) then
  begin
    Tell('가리기로 표시한 곳이 있는 PDF는 AI에 보내지 않습니다. 가리기를 적용해 저장한 뒤 다시 해 주세요.');
    Exit;
  end;
  Source := APage.Pdf.Document;
  List := Copy(Pages);
  Hint := '쪽 그림을 AI에 보내 글자를 읽습니다. ';
  if List = nil then
  begin
    for I := 0 to Source.PageCount - 1 do
      if IsScannedPage(Source, I) then
      begin
        SetLength(List, Length(List) + 1);
        List[High(List)] := I;
      end;
    if List = nil then
      Hint := Hint + '글자가 없는 쪽은 찾지 못했습니다.'
    else
      Hint := Hint + '글자가 없는 쪽을 골라 두었습니다.';
  end;
  Values := TStringArray.Create(WriteNumbers(List), '0');
  if not AskValues('스캔 글자 인식', Hint, [Format('text:쪽 (1-%d)', [Source.PageCount]),
    'check:전에 읽어 둔 것도 다시'], Values) then Exit;
  List := ReadNumbers(Values[0], Source.PageCount);
  if List = nil then
  begin
    Tell(NumbersNeeded('쪽은', Source.PageCount));
    Exit;
  end;
  { A copy, so that the document can be changed or closed in the meantime }
  try
    Doc := TPdfDocument.Create(Source.Save);
  except
    on E: Exception do
    begin
      Tell('이 PDF의 쪽을 읽지 못했습니다. 암호가 있는 파일이면 암호를 푼 뒤 다시 해 주세요.');
      Exit;
    end;
  end;
  Form := TScanForm.CreateScan(Self, FHub, FStore, Doc, ChangeFileExt(APage.Title, ''), List,
    Values[1] <> '1');
  Form.OnText := ScanText;
  FHub.Refresh;
  Form.Show;
end;

procedure TOfficeAssistant.ScanText(Sender: TObject; const Title, Text: string);
var
  Fresh: TDocumentPage;
begin
  if Host = nil then Exit;
  Fresh := nil;
  if Host.FindFormat('markdown') <> nil then
    Fresh := Host.NewPage(TMarkdownPage, Title);
  if Fresh = nil then Exit;
  Fresh.Markdown.Load(Text);
  Fresh.FocusEditor;
  Host.UpdateCommands;
end;

end.
