{ The conversation about one document: what was asked and answered, and what the model has done
  to the document. There is one for each tab, and it goes with the tab. The panel shows it. }
unit Office.Ai.Talk;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, DateUtils, StrUtils, Vcl.CodeEditor, Office.Json, Office.Ai.Types,
  Office.Ai.Loop, Office.Ai.Editor, Office.Ai.Hub, Office.Ai.MindMaps, Office.Ai.Diagrams,
  Office.Ai.Boards, Office.Ai.Images, Office.Ai.Htmls, Office.Ai.Markdown, Office.Ai.Sheets,
  Office.Ai.Words, Office.Ai.Slides, Office.Ai.Hwps, Office.Ai.Pdfs, Office.Ai.Epubs,
  Office.Editor, Office.Desk, Office.Ai.Files;

type
  { A plain text, or one in some notation that the program does not know }
  TSourceSkill = class(TAiEditorSkill)
  private
    FEditor: TCodeEditor;
    procedure Put(const Text: string);
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(Editor: TCodeEditor);
    function Prompt: string; override;
    function Context: string; override;
  end;

  TAiEntryKind = (ekUser, ekReply, ekSteps, ekChange, ekNote, ekProblem);

  { One thing in the conversation }
  TAiEntry = class
  public
    Kind: TAiEntryKind;
    Text: string;
    { The names of what was attached, or the steps. A step that went wrong has an object. }
    Lines: TStringList;
    { All steps show, and not only how many there were. }
    IsOpen: Boolean;
    { The change was taken back. }
    IsUndone: Boolean;
    constructor Create(AKind: TAiEntryKind; const AText: string = '');
    destructor Destroy; override;
  end;

  TAiFiles = array of TAiAttachment;

  TAiTalk = class(TComponent)
  private
    FPage: TDocumentPage;
    FHub: TAiHub;
    FSkill: TAiEditorSkill;
    FChat: TAiChat;
    FEntries: TObjectList;
    FReply: TAiEntry;
    FThought, FProvider: string;
    { To send it again with another provider }
    FLastText: string;
    FLastImages: TAiImages;
    FOnChange: TNotifyEvent;
    procedure Add(Kind: TAiEntryKind; const Text: string = '');
    procedure Changed;
    procedure ChatFinish(Sender: TObject);
    procedure ChatStep(Sender: TObject; const Tool: string; const Answer: TAiToolAnswer);
    procedure ChatText(Sender: TObject; const Text: string);
    procedure ChatThought(Sender: TObject; const Text: string);
    procedure ChatTurn(Sender: TObject);
    function GetEntry(Index: Integer): TAiEntry;
    function GetEntryCount: Integer;
    procedure Start(const Text: string; const Images: TAiImages);
  public
    Draft: string;
    Files: TAiFiles;
    constructor Create(APage: TDocumentPage; AHub: TAiHub); reintroduce;
    destructor Destroy; override;
    { Sends what there is to somebody who can answer. The hub has said that it may go. }
    procedure Ask(const Text: string; const AFiles: TAiFiles);
    { Goes on with the last request, which has failed }
    procedure GoOn;
    procedure Stop;
    { Begins a new conversation }
    procedure Clear;
    function IsRunning: Boolean;
    { The last request has changed the document, and nobody else since. }
    function CanTakeBack: Boolean;
    procedure TakeBack;
    { The last request has failed in a way that another provider may not. }
    function CanGoOn: Boolean;
    { What the model does now, for a line below the conversation }
    function Doing: string;
    property Page: TDocumentPage read FPage;
    property Skill: TAiEditorSkill read FSkill;
    property Chat: TAiChat read FChat;
    property Entries[Index: Integer]: TAiEntry read GetEntry;
    property EntryCount: Integer read GetEntryCount;
    { Who has the request, or had the last one }
    property Provider: string read FProvider;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

{ In words for the user }
function FailureText(const Provider: string; Kind: TAiFailureKind; ResetsAt: Int64;
  const Detail: string): string;
{ "3:20", or with the day when it is not today }
function ClockText(Seconds: Int64): string;
{ Beginnings for a question: what the button says, a tab, and what it writes }
function StartersFor(const Kind: string): TStringArray;

implementation

const
  ResumeText = 'Go on with my last request from where it stopped. What you had already done is ' +
    'in the document: read it first, and do only what is missing.';

function ClockText(Seconds: Int64): string;
var
  Time: TDateTime;
begin
  Time := UniversalTimeToLocal(UnixToDateTime(Seconds));
  Result := FormatDateTime('h:nn', Time);
  if Trunc(Time) <> Trunc(Now) then
    Result := FormatDateTime('m"월" d"일" ', Time) + Result;
end;

function FailureText(const Provider: string; Kind: TAiFailureKind; ResetsAt: Int64;
  const Detail: string): string;
var
  Name: string;
begin
  Name := ProviderTitle(Provider);
  if Name = '' then
    Name := 'AI';
  case Kind of
    afSignedOut:
      if IsSubscription(Provider) then
        Result := Name + ' 로그인이 풀렸습니다. 다시 로그인한 뒤 계속하세요.'
      else
        Result := Name + '에서 API 키를 받아 주지 않았습니다. 설정에서 키를 확인하세요.';
    afRateLimit:
      if Provider = ChatGptId then
        { OpenAI does not say which limit it is, or when it ends. }
        Result := 'ChatGPT에서 이 앱이 쓸 수 있는 사용량을 다 썼습니다. 요금제 전체의 한도이거나 ' +
          '이 앱에 정해 둔 한도일 수 있습니다. ChatGPT 설정의 사용량에서 확인하세요.'
      else if not IsSubscription(Provider) then
        Result := Name + '의 사용 한도에 걸렸습니다. 잠시 뒤 다시 보내 보세요.'
      else if ResetsAt > 0 then
        Result := Format('%s 구독 한도를 모두 썼습니다. %s에 초기화됩니다.', [Name,
          ClockText(ResetsAt)])
      else
        Result := Name + ' 구독 한도를 모두 썼습니다.';
    afOverloaded: Result := Name + '에 요청이 몰려 답을 받지 못했습니다. 잠시 뒤 다시 보내 보세요.';
    afNetwork: Result := Name + '에 연결하지 못했습니다. 인터넷 연결을 확인하세요.';
    afTimeout: Result := Name + '에서 제때 답이 오지 않아 멈췄습니다.';
    afNeedsUpdate:
      Result := Name + ' 프로그램 버전이 낮아 이 기능을 쓸 수 없습니다. 업데이트한 뒤 다시 시도하세요.';
    afNotInstalled: Result := '이 컴퓨터에서 ' + Name + ' 프로그램을 찾지 못했습니다.';
    afUnsafeTools:
      Result := Name + ' 프로그램이 자체 도구를 켠 채로 시작되어, 안전을 위해 실행을 멈췄습니다.';
    afMetered:
      Result := Name + ' 연결은 쓴 만큼 요금이 나가는 로그인인데 아직 허용하지 않았습니다. ' +
        '설정에서 "그래도 사용"을 눌러야 쓸 수 있습니다.';
    afOff:
      Result := Name + ' 프로그램을 이 앱에서 꺼 두어 실행하지 않았습니다. 설정에서 다시 쓸 수 있습니다.';
  else
    if Pos('input of the tools was unusable', Detail) > 0 then
      Result := 'AI가 보낸 편집 내용을 여러 번 연달아 읽지 못해 작업을 멈췄습니다.'
    else if Pos('Every tool call failed', Detail) > 0 then
      Result := 'AI의 편집이 계속 실패해 작업을 멈췄습니다.'
    else if Pos('kept repeating', Detail) > 0 then
      Result := 'AI가 같은 동작만 되풀이해 작업을 멈췄습니다.'
    else
    begin
      Result := '답을 받지 못했습니다.';
      if Detail <> '' then
        Result := Result + ' ' + ShortLine(Detail, 300);
    end;
  end;
end;

function StartersFor(const Kind: string): TStringArray;
begin
  if Kind = 'word' then
    Result := TStringArray.Create('문서 요약'#9'이 문서의 요점을 요약해 줘.',
      '전체 다듬기'#9'전체 문서를 더 전문적인 어조로 다듬어 줘.',
      '이어서 쓰기'#9'지금 내용에 이어서 계속 써 줘.')
  else if Kind = 'hwp' then
    Result := TStringArray.Create('문서 요약'#9'이 문서를 핵심만 간단히 요약해 줘.',
      '맞춤법·띄어쓰기 고치기'#9'이 문서에서 맞춤법과 띄어쓰기가 틀린 곳을 찾아 고쳐 줘.')
  else if Kind = 'sheet' then
    Result := TStringArray.Create('이 표 설명'#9'이 시트에 무엇이 들어 있는지 짧게 설명해 줘.',
      '합계 넣기'#9'숫자가 있는 열마다 맨 아래에 합계를 수식으로 넣어 줘.',
      '보기 좋게 꾸미기'#9'이 표의 머리글과 숫자 형식을 보기 좋게 다듬어 줘. 값은 바꾸지 마.')
  else if Kind = 'slide' then
    Result := TStringArray.Create('발표 요약'#9'이 발표의 흐름을 몇 문장으로 요약해 줘.',
      '슬라이드 만들기'#9'다음 주제로 슬라이드를 다섯 장 만들어 줘: ',
      '글 줄이기'#9'지금 슬라이드의 글을 발표에 맞게 짧게 줄여 줘.')
  else if Kind = 'pdf' then
    Result := TStringArray.Create('PDF 요약'#9'이 PDF의 요점을 요약해 줘.',
      '중요한 곳 표시'#9'이 PDF에서 중요한 문장에 형광펜을 칠해 줘.')
  else if Kind = 'epub' then
    Result := TStringArray.Create('이 장 요약하기'#9'지금 보이는 장을 몇 문장으로 요약해 줘.',
      '이 장 교정하기'#9'지금 보이는 장의 오타와 맞춤법 실수를 고쳐 줘. 다른 것은 바꾸지 마.',
      '책 번역하기'#9'이 책을 다음 언어로 번역해 줘: ')
  else if Kind = 'mindmap' then
    Result := TStringArray.Create('마인드맵 만들기'#9'다음 주제로 마인드맵을 만들어 줘: ',
      '가지 더하기'#9'선택한 토픽 아래에 떠오르는 생각을 다섯 개 더해 줘.')
  else if Kind = 'markdown' then
    Result := TStringArray.Create('문서 요약'#9'이 문서의 요점을 요약해 줘.',
      '글 쓰기'#9'다음 주제로 글을 써 줘: ',
      '맞춤법 고치기'#9'이 문서의 맞춤법과 띄어쓰기를 고쳐 줘. 다른 것은 바꾸지 마.')
  else if Kind = 'diagram' then
    Result := TStringArray.Create('…의 순서도'#9'다음 과정을 순서도로 그려 줘: ',
      '이 다이어그램 설명'#9'이 다이어그램이 무엇을 나타내는지 몇 문장으로 설명해 줘.',
      '배치 정리'#9'이 쪽의 도형을 가지런히 맞추고 간격을 고르게 해 줘. 아무것도 지우지 마.')
  else if Kind = 'board' then
    Result := TStringArray.Create('아이디어 모으기'#9'다음 주제의 아이디어를 접착 메모로 붙여 줘: ',
      '메모 묶기'#9'이 보드의 메모를 비슷한 것끼리 묶어 가지런히 놓아 줘.')
  else if Kind = 'image' then
    Result := TStringArray.Create('보기 좋게 보정'#9'이 사진의 밝기와 색을 자연스럽게 보정해 줘.',
      '얼굴 가리기'#9'이 사진에 나온 얼굴을 모두 모자이크로 가려 줘.')
  else if Kind = 'html' then
    Result := TStringArray.Create('제품 페이지 만들기'#9'제품 소개 페이지를 만들어 줘. 제품은: ',
      '보고서 페이지 만들기'#9'데이터 보고서 페이지를 만들어 줘. 주제와 핵심 수치는: ',
      '새 배색으로 바꾸기'#9'글과 구조는 그대로 두고 이 페이지의 배색을 새로 바꿔 줘.')
  else
    Result := TStringArray.Create('글 요약'#9'이 글의 요점을 요약해 줘.');
end;

{ TSourceSkill }

constructor TSourceSkill.Create(Editor: TCodeEditor);
begin
  inherited Create;
  FEditor := Editor;
  AddTool('read_text', 'Reads lines of the file, with their numbers. The first is 1.',
    Fields(['from int The first line', 'to int The last line']));
  AddTool('replace_text', 'Replaces a piece of the text that occurs exactly once, or every ' +
    'occurrence with all = true. The new text can be empty.',
    Fields(['*find text The text as it stands in the file, without line numbers',
    '*replace text What comes in its place', 'all bool Every occurrence']));
  AddTool('write_text', 'Replaces the whole file. Only for a new text or when the user wants ' +
    'everything to be another one.', Fields(['*text text The whole new text']));
end;

function TSourceSkill.Prompt: string;
begin
  Result := 'You are the assistant in the text editor of Arti Office. The user has a text file ' +
    'open, which you read and change with your tools.'#10 +
    '- Read before you change. Keep the notation, the indentation and the ends of lines.'#10 +
    '- Prefer replace_text for small changes.'#10 + DataRule + #10 + EditRule + #10 + TalkRule;
end;

function TSourceSkill.Context: string;
begin
  Result := Format('File: %s'#10'%d lines. The caret is in line %d.', [FileName,
    FEditor.LineCount, FEditor.Caret.Line + 1]);
  if FEditor.HasSelection then
    Result := Result + #10 + Quoted('selection', CutText(FEditor.SelText, 4000));
end;

function TSourceSkill.Mark: string;
begin
  Result := IntToStr(FEditor.ChangeCount);
end;

procedure TSourceSkill.UndoStep;
begin
  FEditor.Undo;
end;

procedure TSourceSkill.Put(const Text: string);
begin
  if Text = FEditor.Text then
    raise EAiTool.Create('That is what the file has already.');
  FEditor.ReplaceAllText(Text);
  Stepped;
end;

procedure TSourceSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  First, Last, I, At, Count: Integer;
  Text, Find: string;
begin
  if Name = 'read_text' then
  begin
    First := IntArg(Input, 'from', 1);
    Last := IntArg(Input, 'to', FEditor.LineCount);
    if First < 1 then
      First := 1;
    if Last > FEditor.LineCount then
      Last := FEditor.LineCount;
    Text := '';
    I := First;
    while (I <= Last) and (Length(Text) < 60000) do
    begin
      Text := Text + IntToStr(I) + '| ' + CutText(FEditor.Lines[I - 1], 4000) + #10;
      Inc(I);
    end;
    Answer.Output := Quoted('text', Text);
    if I <= Last then
      Answer.Output := Answer.Output + Format(#10'This is a part: go on with from = %d.', [I]);
    Answer.Summary := '글 읽기';
  end
  else if Name = 'replace_text' then
  begin
    Text := FEditor.Text;
    Find := NeedText(Input, 'find');
    Count := 0;
    At := Pos(Find, Text);
    while At > 0 do
    begin
      Inc(Count);
      At := PosEx(Find, Text, At + Length(Find));
    end;
    if Count = 0 then
      raise EAiTool.Create('The text was not found. Read the lines again.');
    if (Count > 1) and not BoolArg(Input, 'all') then
      raise EAiTool.CreateFmt('The text occurs %d times. Give more of it, or set all.', [Count]);
    Put(StringReplace(Text, Find, TextArg(Input, 'replace'), [rfReplaceAll]));
    Answer.Output := Format('Replaced %d.', [Count]);
    Answer.Summary := Format('글 %d곳 고침', [Count]);
  end
  else
  begin
    Put(NeedText(Input, 'text'));
    Answer.Output := 'The file has the new text.';
    Answer.Summary := '글 전체를 새로 씀';
  end;
end;

{ TAiEntry }

constructor TAiEntry.Create(AKind: TAiEntryKind; const AText: string);
begin
  inherited Create;
  Kind := AKind;
  Text := AText;
  Lines := TStringList.Create;
end;

destructor TAiEntry.Destroy;
begin
  Lines.Free;
  inherited Destroy;
end;

{ TAiTalk }

constructor TAiTalk.Create(APage: TDocumentPage; AHub: TAiHub);
begin
  inherited Create(nil);
  FPage := APage;
  FHub := AHub;
  FEntries := TObjectList.Create(True);
  if APage.Map <> nil then
    FSkill := TMindMapSkill.Create(APage.Map)
  else if APage.Diagram <> nil then
    FSkill := TDiagramSkill.Create(APage.Diagram)
  else if APage.Board <> nil then
    FSkill := TBoardSkill.Create(APage.Board)
  else if APage.Picture <> nil then
    FSkill := TImageSkill.Create(APage.Picture)
  else if APage.Html <> nil then
    FSkill := THtmlSkill.Create(APage.Html)
  else if APage.Markdown <> nil then
    FSkill := TMarkdownSkill.Create(APage.Markdown)
  else if APage.Sheet <> nil then
    FSkill := TSheetSkill.Create(APage.Sheet)
  else if APage.Word <> nil then
    FSkill := TWordSkill.Create(APage.Word)
  else if APage.Slides <> nil then
    FSkill := TSlideSkill.Create(APage.Slides)
  else if APage.Hwp <> nil then
    FSkill := THwpSkill.Create(APage.Hwp)
  else if APage.Pdf <> nil then
    FSkill := TPdfSkill.Create(APage.Pdf)
  else if APage.Epub <> nil then
    FSkill := TEpubSkill.Create(APage.Epub)
  else
    FSkill := TSourceSkill.Create(APage.TextEditor);
  FChat := TAiChat.Create(Self, FSkill, AHub.MakeTurn);
  FChat.OnText := ChatText;
  FChat.OnThought := ChatThought;
  FChat.OnTurn := ChatTurn;
  FChat.OnStep := ChatStep;
  FChat.OnFinish := ChatFinish;
end;

destructor TAiTalk.Destroy;
begin
  FOnChange := nil;
  FChat.OnFinish := nil;
  FChat.OnText := nil;
  if FChat.IsRunning then
    FChat.Stop;
  FreeAndNil(FChat);
  FSkill.Free;
  FEntries.Free;
  inherited Destroy;
end;

procedure TAiTalk.Changed;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

function TAiTalk.GetEntry(Index: Integer): TAiEntry;
begin
  Result := TAiEntry(FEntries[Index]);
end;

function TAiTalk.GetEntryCount: Integer;
begin
  Result := FEntries.Count;
end;

procedure TAiTalk.Add(Kind: TAiEntryKind; const Text: string);
begin
  FEntries.Add(TAiEntry.Create(Kind, Text));
end;

function TAiTalk.IsRunning: Boolean;
begin
  Result := FChat.IsRunning;
end;

function TAiTalk.CanTakeBack: Boolean;
begin
  Result := not IsRunning and FSkill.CanTakeBack;
end;

procedure TAiTalk.TakeBack;
var
  I: Integer;
begin
  if not CanTakeBack then
    Exit;
  FSkill.TakeBack;
  for I := FEntries.Count - 1 downto 0 do
    if Entries[I].Kind = ekChange then
    begin
      Entries[I].IsUndone := True;
      Break;
    end;
  Changed;
end;

procedure TAiTalk.Start(const Text: string; const Images: TAiImages);
begin
  FReply := nil;
  FThought := '';
  FProvider := FHub.Choose.Provider;
  if FPage.FileName <> '' then
    FSkill.FileName := ExtractFileName(FPage.FileName)
  else if FPage.Map <> nil then
    { A map without a name is a new one, which the model may write as a whole. }
    FSkill.FileName := ''
  else
    FSkill.FileName := FPage.Title;
  FChat.Send(Text, Images);
  Changed;
end;

procedure TAiTalk.Ask(const Text: string; const AFiles: TAiFiles);
var
  I, Room: Integer;
  Part: string;
  Entry: TAiEntry;
  Shown: TAiImages;
begin
  if IsRunning then
    Exit;
  { What is being typed belongs to the document that the model gets to see. }
  FPage.EndEdit;
  if FPage.ShowsSource then
    FPage.ShowsSource := False;
  Entry := TAiEntry.Create(ekUser, Text);
  FEntries.Add(Entry);
  FLastText := Text;
  Shown := FSkill.Pictures;
  FLastImages := Copy(Shown);
  Room := MaxAttachedTexts;
  for I := 0 to High(AFiles) do
  begin
    Entry.Lines.Add(AFiles[I].Name);
    if AFiles[I].Image.Base64 <> '' then
    begin
      SetLength(FLastImages, Length(FLastImages) + 1);
      FLastImages[High(FLastImages)] := AFiles[I].Image;
      FLastText := FLastText + Format(#10#10'Picture %d of this message is the attached file "%s".',
        [Length(FLastImages), AFiles[I].Name]);
      Continue;
    end;
    Part := CutText(AFiles[I].Text, Room);
    Dec(Room, Length(Part));
    FLastText := FLastText + #10#10'Attached file "' + AFiles[I].Name + '"';
    if AFiles[I].IsCut or (Length(Part) < Length(AFiles[I].Text)) then
    begin
      FLastText := FLastText + ' (only its beginning)';
      Entry.Lines.Objects[Entry.Lines.Count - 1] := Entry;
    end;
    FLastText := FLastText + ':'#10 + Quoted('attachment', Part);
  end;
  Start(FLastText, FLastImages);
end;

function TAiTalk.CanGoOn: Boolean;
begin
  Result := not IsRunning and (FEntries.Count > 0) and
    (Entries[FEntries.Count - 1].Kind = ekProblem);
end;

procedure TAiTalk.GoOn;
begin
  if IsRunning then
    Exit;
  Add(ekUser, '이어서 하기');
  { A request that has done nothing is no longer in the conversation. }
  if FChat.HasChanged then
    Start(ResumeText, FSkill.Pictures)
  else
    Start(FLastText, FLastImages);
end;

procedure TAiTalk.Stop;
begin
  if IsRunning then
    FChat.Stop;
end;

procedure TAiTalk.Clear;
begin
  Stop;
  FChat.Clear;
  FReply := nil;
  FEntries.Clear;
  Changed;
end;

function TAiTalk.Doing: string;
begin
  Result := '';
  if not IsRunning then
    Exit;
  Result := '작업 중…';
  if FThought <> '' then
    Result := '생각하는 중…';
  if FReply <> nil then
    Result := '답을 쓰는 중…';
end;

procedure TAiTalk.ChatTurn(Sender: TObject);
begin
  FReply := nil;
  FThought := '';
  Changed;
end;

procedure TAiTalk.ChatThought(Sender: TObject; const Text: string);
begin
  FThought := Text;
  Changed;
end;

procedure TAiTalk.ChatText(Sender: TObject; const Text: string);
begin
  if Trim(Text) = '' then
    Exit;
  if FReply = nil then
  begin
    FReply := TAiEntry.Create(ekReply);
    FEntries.Add(FReply);
  end;
  FReply.Text := Text;
  Changed;
end;

procedure TAiTalk.ChatStep(Sender: TObject; const Tool: string; const Answer: TAiToolAnswer);
var
  Entry: TAiEntry;
  Text: string;
begin
  Entry := nil;
  if FEntries.Count > 0 then
    Entry := Entries[FEntries.Count - 1];
  if (Entry = nil) or (Entry.Kind <> ekSteps) then
  begin
    Entry := TAiEntry.Create(ekSteps);
    FEntries.Add(Entry);
  end;
  Text := Answer.Summary;
  if Text = '' then
    Text := Tool;
  if Answer.IsError then
    Entry.Lines.AddObject(Text, Entry)
  else
    Entry.Lines.Add(Text);
  FThought := '';
  Changed;
end;

procedure TAiTalk.ChatFinish(Sender: TObject);
begin
  if (FChat.RunEnd = reAnswered) and (FReply = nil) then
    Add(ekReply, '요청한 일을 마쳤습니다.');
  FReply := nil;
  FThought := '';
  if (FChat.RunEnd = reAnswered) and (FChat.Failure = 'max_tokens') then
    Add(ekNote, '답이 너무 길어 중간에 잘렸습니다.');
  if FChat.RunEnd = reStopped then
    Add(ekNote, '멈췄습니다.');
  if FChat.HasChanged and (FSkill.Steps > 0) then
    Add(ekChange);
  if FChat.RunEnd = reFailed then
  begin
    Add(ekProblem, FailureText(FProvider, FChat.FailureKind, FChat.ResetsAt, FChat.Failure));
    { The state of the connection is another one than the hub knows. }
    if FChat.FailureKind in [afSignedOut, afNotInstalled, afNeedsUpdate, afMetered] then
      FHub.Refresh;
  end;
  Changed;
end;

end.
