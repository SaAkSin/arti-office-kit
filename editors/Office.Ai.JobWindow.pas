{ The window of a job that takes many requests: what it will ask for, how far it is, and what came
  of it. The user can go on working in the meantime. }
unit Office.Ai.JobWindow;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, System.UITypes, Vcl.Controls, Vcl.Forms, Vcl.Graphics, Vcl.Dialogs,
  Vcl.VectorGraphics, Office.Ui, Office.Editor, Office.Epub.Book, Office.Pdf.Document,
  Office.Ai.Types, Office.Ai.Hub, Office.Ai.Jobs, Office.Ai.Epubs, Office.Ai.Translate,
  Office.Ai.Scans;

type
  TTextEvent = procedure(Sender: TObject; const Title, Text: string) of object;

  TJobForm = class(TForm)
  private
    FHub: TAiHub;
    FJob: TAiJob;
    FProvider: string;
    FSurface: TOfficeSurface;
    FProblem: string;
    procedure CloseClick(Sender: TObject);
    procedure FormClosed(Sender: TObject; var Action: TCloseAction);
    procedure HubChanged(Sender: TObject);
    procedure JobChanged(Sender: TObject);
    procedure MainClick(Sender: TObject);
    procedure StartClick(Sender: TObject);
    procedure StopClick(Sender: TObject);
  protected
    function DoShortCut(Key: Word; Shift: TShiftState): Boolean; override;
    { Every request of a job goes to the same provider. Another one is a decision of the user. }
    function MakeTurn(Owner: TComponent; Request: TAiRequest): TAiTurn;
    procedure SetJob(AJob: TAiJob);
    { What the job is about, in a few lines }
    function Facts: TStringArray; virtual; abstract;
    { What there is until now }
    function ResultText: string; virtual; abstract;
    function HasResult: Boolean; virtual; abstract;
    function MainCaption: string; virtual; abstract;
    { Returns False when the user has thought again. }
    function TakeResult: Boolean; virtual; abstract;
  public
    constructor CreateFor(AOwner: TComponent; AHub: TAiHub; const ATitle: string);
    destructor Destroy; override;
    property Job: TAiJob read FJob;
    property Surface: TOfficeSurface read FSurface;
  end;

  TBookForm = class(TJobForm)
  private
    FBook: TBookTranslation;
    FIsBilingual: Boolean;
    FTitle: string;
    FFolder: string;
    FOnMade: TFileEvent;
  protected
    function Facts: TStringArray; override;
    function ResultText: string; override;
    function HasResult: Boolean; override;
    function MainCaption: string; override;
    function TakeResult: Boolean; override;
  public
    { Raises EEpubRefused }
    constructor CreateBook(AOwner: TComponent; AHub: TAiHub; Store: TAiStore;
      const Bytes: TBytes; const ATitle, Folder, Language: string; IsBilingual, IsEasy: Boolean;
      const Chapters: TAiNumbers; FromStore: Boolean);
    { Writes the new book. For the button, and for tests }
    procedure SaveAs(const FileName: string);
    property Book: TBookTranslation read FBook;
    { The new book was written. }
    property OnMade: TFileEvent read FOnMade write FOnMade;
  end;

  TScanForm = class(TJobForm)
  private
    FScan: TScanReading;
    FDoc: TPdfDocument;
    FTitle: string;
    FOnText: TTextEvent;
  protected
    function Facts: TStringArray; override;
    function ResultText: string; override;
    function HasResult: Boolean; override;
    function MainCaption: string; override;
    function TakeResult: Boolean; override;
  public
    { Takes Doc over }
    constructor CreateScan(AOwner: TComponent; AHub: TAiHub; Store: TAiStore; Doc: TPdfDocument;
      const ATitle: string; const Pages: TAiNumbers; FromStore: Boolean);
    destructor Destroy; override;
    property Scan: TScanReading read FScan;
    { The text is to be opened as a document. }
    property OnText: TTextEvent read FOnText write FOnText;
  end;

implementation

uses
  DateUtils, Math, Office.Ai.Talk, Office.Ai.Panel;

const
  FormWidth = 460;

type
  TJobSurface = class(TOfficeSurface)
  protected
    procedure Arrange; override;
    procedure DrawBar(ACanvas: TVectorCanvas; Part: TUiPart);
  end;

procedure TJobSurface.DrawBar(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 3, UiHoverStrong);
  if Part.Value > 0 then
    DrawBox(ACanvas, Part.X, Part.Y, Max(6, Part.Width * Part.Value), Part.Height, 3, UiAccent);
end;

procedure TJobSurface.Arrange;
var
  Form: TJobForm;
  Job: TAiJob;
  Y, Right: Double;
  Line: string;
  Part: TUiPart;
  Choice: TAiChoice;

  procedure Button(const Caption: string; Click: TNotifyEvent; IsMain: Boolean);
  begin
    if IsMain then
      Part := AddPart(upFilled, 0, 0, Max(72, WidthOf(Caption, 13) + 32), 32, Caption)
    else
      Part := AddPart(upOutline, 0, 0, Max(72, WidthOf(Caption, 13) + 32), 32, Caption);
    Part.OnClick := Click;
    Part.X := Right - Part.Width;
    Part.Y := Y;
    Right := Part.X - 8;
  end;

begin
  Form := TJobForm(Owner);
  Job := Form.FJob;
  if Job = nil then Exit;
  Y := 24;
  for Line in Form.Facts do
    Y := AddWrapped(24, Y, Width - 48, Line, 13, UiText) + 6;
  Choice := Form.FHub.Choose;
  if Job.State in [jsReady, jsStopped] then
  begin
    if Choice.Blocker in [abNone, abNotice] then
      Line := ProviderTitle(Choice.Provider) + '에 보냅니다.'
    else
      Line := '지금은 쓸 수 있는 AI가 없습니다. AI 설정에서 연결해 주세요.';
    if Choice.IsMetered then
      Line := Line + ' 구독이 아니라 쓴 만큼 요금이 나갑니다.';
    Y := AddWrapped(24, Y, Width - 48, Line, 13, UiSecondary) + 6;
    { The first time, all that is to be known. With the button the user agrees. }
    if Choice.Blocker = abNotice then
      for Line in NoticeText(Choice.Provider) do
        Y := AddWrapped(24, Y, Width - 48, Line, 12, UiSecondary) + 6;
  end;
  Y := Y + 6;
  if Job.State <> jsReady then
  begin
    Part := AddPart(upCustom, 24, Y, Width - 48, 6);
    Part.OnDraw := DrawBar;
    Part.Value := 1;
    if Job.Count > 0 then
      Part.Value := (Job.DoneCount + Job.BadCount) / Job.Count;
    Y := Y + 16;
    Line := Format('요청 %d번 가운데 %d번 끝남', [Job.Count, Job.DoneCount + Job.BadCount]);
    if Job.State = jsDone then
      Line := Form.ResultText
    else if Job.State = jsStopped then
      Line := Line + ' · 멈춤';
    Y := AddWrapped(24, Y, Width - 48, Line, 13, UiText) + 6;
    if (Job.State = jsStopped) and (Job.Failure <> '') then
      Y := AddWrapped(24, Y, Width - 48, FailureText(Form.FProvider, Job.FailureKind,
        Job.ResetsAt, Job.Failure), 13, UiDanger) + 6;
    if Job.State = jsRunning then
      Y := AddWrapped(24, Y, Width - 48, '이 창을 열어 둔 채로 다른 일을 해도 됩니다. 멈춰도 지금까지 ' +
        '받은 것은 남습니다.', 12, UiSecondary) + 6;
  end;
  if Form.FProblem <> '' then
    Y := AddWrapped(24, Y, Width - 48, Form.FProblem, 13, UiDanger) + 6;
  Y := Y + 12;
  Right := Width - 24;
  case Job.State of
    jsReady:
      begin
        Line := '시작';
        if Choice.Blocker = abNotice then
          Line := '동의하고 시작';
        Button(Line, Form.StartClick, True);
        Part.Enabled := Choice.Blocker in [abNone, abNotice];
        Button('취소', Form.CloseClick, False);
      end;
    jsRunning: Button('멈춤', Form.StopClick, False);
    jsStopped:
      begin
        Button('이어서 하기', Form.StartClick, True);
        Part.Enabled := Choice.Blocker in [abNone, abNotice];
        if Form.HasResult then
          Button(Form.MainCaption, Form.MainClick, False);
        Button('닫기', Form.CloseClick, False);
      end;
    jsDone:
      begin
        if Form.HasResult then
          Button(Form.MainCaption, Form.MainClick, True);
        if Job.BadCount > 0 then
          Button('빠진 것 다시', Form.StartClick, False);
        Button('닫기', Form.CloseClick, False);
      end;
  end;
  ContentHeight := Y + 32 + 24;
end;

{ TJobForm }

constructor TJobForm.CreateFor(AOwner: TComponent; AHub: TAiHub; const ATitle: string);
begin
  CreateNew(AOwner);
  Caption := ATitle;
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  OnClose := FormClosed;
  FHub := AHub;
  FHub.Listen(HubChanged);
  FSurface := TJobSurface.Create(Self);
  FSurface.Background := UiSurface;
  ClientWidth := FormWidth;
  ClientHeight := 200;
  FSurface.Parent := Self;
  FSurface.Align := alClient;
end;

{ The menu of the main window would close the document behind. }
function TJobForm.DoShortCut(Key: Word; Shift: TShiftState): Boolean;
begin
  { The command key of a Mac is ssMeta. }
  Shift := Shift * [ssShift, ssAlt, ssCtrl, ssMeta];
  if ((Shift = [ssCtrl]) or (Shift = [ssMeta])) and (Key = Ord('W')) then
  begin
    Close;
    Exit(True);
  end;
  Result := inherited DoShortCut(Key, Shift);
end;

destructor TJobForm.Destroy;
begin
  if FHub <> nil then
    FHub.Unlisten(HubChanged);
  FreeAndNil(FJob);
  inherited;
end;

procedure TJobForm.SetJob(AJob: TAiJob);
begin
  FJob := AJob;
  FJob.OnChange := JobChanged;
  JobChanged(nil);
end;

procedure TJobForm.JobChanged(Sender: TObject);
begin
  FSurface.Renew;
  if ClientHeight <> Round(FSurface.ContentHeight) then
    ClientHeight := Round(FSurface.ContentHeight);
end;

procedure TJobForm.HubChanged(Sender: TObject);
begin
  if FJob <> nil then
    JobChanged(nil);
end;

function TJobForm.MakeTurn(Owner: TComponent; Request: TAiRequest): TAiTurn;
begin
  if FHub.Choose.Provider <> FProvider then
    raise EAiFailure.Create(afOff, 'The provider has changed');
  Result := FHub.MakeTurn(Owner, Request);
end;

procedure TJobForm.StartClick(Sender: TObject);
begin
  FProblem := '';
  { The window has said where the text goes. }
  if FHub.Choose.Blocker = abNotice then
    FHub.NoticeSeen := True;
  FProvider := FHub.Choose.Provider;
  FJob.Start;
end;

procedure TJobForm.StopClick(Sender: TObject);
begin
  FJob.Stop;
end;

procedure TJobForm.CloseClick(Sender: TObject);
begin
  Close;
end;

procedure TJobForm.FormClosed(Sender: TObject; var Action: TCloseAction);
begin
  if FJob <> nil then
    FJob.Stop;
  Action := caFree;
end;

procedure TJobForm.MainClick(Sender: TObject);
begin
  FProblem := '';
  try
    if TakeResult then
      Close
    else
      JobChanged(nil);
  except
    on E: Exception do
    begin
      FProblem := '만들지 못했습니다. ' + E.Message;
      JobChanged(nil);
    end;
  end;
end;

{ TBookForm }

constructor TBookForm.CreateBook(AOwner: TComponent; AHub: TAiHub; Store: TAiStore;
  const Bytes: TBytes; const ATitle, Folder, Language: string; IsBilingual, IsEasy: Boolean;
  const Chapters: TAiNumbers; FromStore: Boolean);
begin
  CreateFor(AOwner, AHub, '책 번역');
  FTitle := ATitle;
  FFolder := Folder;
  FIsBilingual := IsBilingual;
  FBook := TBookTranslation.Create(nil, MakeTurn, Store, Bytes, Language, IsEasy, Chapters,
    FromStore);
  SetJob(FBook);
end;

function TBookForm.Facts: TStringArray;
var
  Line: string;
begin
  Line := FTitle + ' · ' + FBook.Language.Title;
  if FBook.IsEasy then
    Line := Line + ' 쉬운 풀이';
  if FIsBilingual then
    Line := Line + ' · 원문과 함께';
  Result := TStringArray.Create(Line);
  if FBook.State = jsReady then
  begin
    Line := Format('글 조각 %d개를 요청 약 %d번으로 옮깁니다.', [FBook.UnitCount - FBook.KnownCount,
      FBook.Count]);
    if FBook.Count = 0 then
      Line := '모두 전에 옮겨 둔 것이라 AI에 보낼 것이 없습니다.'
    else if FBook.KnownCount > 0 then
      Line := Line + Format(' %d개는 전에 옮겨 둔 것을 씁니다.', [FBook.KnownCount]);
    Result := Concat(Result, TStringArray.Create(Line));
  end;
  if FBook.LockedCount > 0 then
    Result := Concat(Result, TStringArray.Create(Format('고칠 수 없는 장 %d개는 원문 그대로 둡니다.',
      [FBook.LockedCount])));
end;

function TBookForm.ResultText: string;
begin
  Result := Format('글 조각 %d개를 옮겼습니다.', [FBook.AnswerCount]);
  if FBook.AnswerCount < FBook.UnitCount then
    Result := Result + Format(' %d개는 답이 맞지 않아 원문 그대로 둡니다.', [FBook.UnitCount -
      FBook.AnswerCount]);
end;

function TBookForm.HasResult: Boolean;
begin
  Result := FBook.AnswerCount > 0;
end;

function TBookForm.MainCaption: string;
begin
  Result := '새 책으로 저장…';
end;

procedure TBookForm.SaveAs(const FileName: string);
var
  Bytes: TBytes;
  F: TFileStream;
begin
  Bytes := FBook.Build(FIsBilingual, LocalTimeToUniversal(Now));
  F := TFileStream.Create(FileName, fmCreate);
  try
    F.WriteBuffer(Bytes[0], Length(Bytes));
  finally
    F.Free;
  end;
  if Assigned(FOnMade) then
    FOnMade(Self, FileName);
end;

function TBookForm.TakeResult: Boolean;
var
  Dialog: TSaveDialog;
begin
  Dialog := TSaveDialog.Create(nil);
  try
    Dialog.Filter := '전자책 (*.epub)|*.epub';
    Dialog.DefaultExt := 'epub';
    Dialog.InitialDir := FFolder;
    Dialog.FileName := FTitle + ' (' + FBook.Language.Title + ').epub';
    Dialog.Options := Dialog.Options + [ofOverwritePrompt];
    Result := Dialog.Execute;
    if Result then
      SaveAs(Dialog.FileName);
  finally
    Dialog.Free;
  end;
end;

{ TScanForm }

constructor TScanForm.CreateScan(AOwner: TComponent; AHub: TAiHub; Store: TAiStore;
  Doc: TPdfDocument; const ATitle: string; const Pages: TAiNumbers; FromStore: Boolean);
begin
  CreateFor(AOwner, AHub, '스캔 글자 인식');
  FDoc := Doc;
  FTitle := ATitle;
  FScan := TScanReading.Create(nil, MakeTurn, Store, Doc, Pages, FromStore);
  SetJob(FScan);
end;

destructor TScanForm.Destroy;
begin
  inherited;
  FDoc.Free;
end;

function TScanForm.Facts: TStringArray;
var
  Line: string;
begin
  Result := TStringArray.Create(Format('%s · %d쪽', [FTitle, FScan.PageCount]));
  if FScan.State <> jsReady then Exit;
  Line := Format('쪽 그림을 한 장씩, 요청 약 %d번으로 보내 글자를 읽습니다.', [FScan.Count]);
  if FScan.Count = 0 then
    Line := '모두 전에 읽어 둔 쪽이라 AI에 보낼 것이 없습니다.'
  else if FScan.KnownCount > 0 then
    Line := Line + Format(' %d쪽은 전에 읽어 둔 것을 씁니다.', [FScan.KnownCount]);
  Result := Concat(Result, TStringArray.Create(Line, 'PDF 파일은 바뀌지 않습니다. 읽은 글은 새 ' +
    '마크다운 문서로 엽니다.'));
end;

function TScanForm.ResultText: string;
begin
  Result := Format('%d쪽을 읽었습니다.', [FScan.ReadCount]);
  if FScan.ReadCount < FScan.PageCount then
    Result := Result + Format(' %d쪽은 읽지 못했습니다.', [FScan.PageCount - FScan.ReadCount]);
  Result := Result + ' AI가 읽은 글에는 틀린 곳이 있을 수 있습니다.';
end;

function TScanForm.HasResult: Boolean;
begin
  Result := FScan.Text <> '';
end;

function TScanForm.MainCaption: string;
begin
  Result := '문서로 열기';
end;

function TScanForm.TakeResult: Boolean;
begin
  if Assigned(FOnText) then
    FOnText(Self, FTitle, FScan.Text);
  Result := True;
end;

end.
