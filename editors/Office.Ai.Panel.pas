{ The panel at the right of a document in which the user talks with a model about it. It shows
  the conversation of the tab in front, and asks for what a request still needs: a connection,
  or that the user has read where the text goes. }
unit Office.Ai.Panel;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Math, Types, System.UITypes, Vcl.Graphics, Vcl.Controls,
  Vcl.StdCtrls, Vcl.ExtCtrls, Vcl.Menus, Vcl.Dialogs, Vcl.Clipbrd, Vcl.VectorGraphics, Office.Ui,
  Office.FieldUndo, Office.Markdown.Types, Office.Markdown.Blocks, Office.Markdown.Layout,
  Office.MarkdownView, Office.Ai.Types, Office.Ai.Programs, Office.Ai.Keys, Office.Ai.ChatGpt,
  Office.Ai.Hub, Office.Editor, Office.Desk, Office.Ai.Files, Office.Ai.Talk;

const
  { With the gap to the document }
  AiPanelWidth = 372;

type
  { A text in the notation of Markdown, as it is drawn in the panel }
  TAiText = class
  private
    FBoxes: TObjectList;
    FLayout: TMdLayout;
    FRoot: TMdNode;
    FHeight: Double;
  public
    Text: string;
    Width: Double;
    { Layout belongs to the caller. A plain text shows as it is. }
    constructor Create(Layout: TMdLayout; const AText: string; AWidth: Double; IsPlain: Boolean);
    destructor Destroy; override;
    procedure Draw(Canvas: TVectorCanvas; X, Y: Double);
    { The places of the links, and where they go }
    procedure AddLinks(Surface: TOfficeSurface; X, Y: Double; Click: TNotifyEvent);
    property Height: Double read FHeight;
  end;

  TAiPanel = class(TOfficeSurface)
  private
    FHub: TAiHub;
    FTalk: TAiTalk;
    FInput: TMemo;
    FLayout: TMdLayout;
    { How the entries look, by their place }
    FTexts: TObjectList;
    FRefresh: TTimer;
    FPopup: TPopupMenu;
    { What was sent waits for an answer about the connection. It goes when the text is still
      the same then. }
    FHeld: string;
    FBlocker: TAiBlocker;
    { The document has places that are hidden from models. }
    FIsHiddenDocument: Boolean;
    FProblem: string;
    FInputTop, FInputHeight: Double;
    FIsPutting: Boolean;
    FAtEnd: Boolean;
    FOnClose, FOnSettings, FOnAttach: TNotifyEvent;
    procedure AttachClick(Sender: TObject);
    procedure ChangeClick(Sender: TObject);
    procedure CloseClick(Sender: TObject);
    procedure ConnectClick(Sender: TObject);
    procedure CopyClick(Sender: TObject);
    procedure DrawBubble(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawInput(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawText(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawRowMark(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure FileClick(Sender: TObject);
    procedure GoOnClick(Sender: TObject);
    procedure HubChanged(Sender: TObject);
    procedure InputChange(Sender: TObject);
    procedure InputFocus(Sender: TObject);
    procedure InputKey(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure LinkClick(Sender: TObject);
    procedure MeteredClick(Sender: TObject);
    procedure ModelClick(Sender: TObject);
    procedure ModelPick(Sender: TObject);
    procedure NewClick(Sender: TObject);
    procedure NoticeClick(Sender: TObject);
    procedure RefreshTick(Sender: TObject);
    procedure SendClick(Sender: TObject);
    procedure SettingsClick(Sender: TObject);
    procedure StarterClick(Sender: TObject);
    procedure StepsClick(Sender: TObject);
    procedure StopClick(Sender: TObject);
    procedure TalkChanged(Sender: TObject);
    procedure SetTalk(Value: TAiTalk);
    function TextFor(Index: Integer; const Text: string; Wide: Double; IsPlain: Boolean): TAiText;
    function AddEntries(Left, Top, Wide: Double): Double;
    function AddEmpty(Left, Top, Wide: Double): Double;
    function AddCard(Left, Top, Wide: Double): Double;
    procedure AddInput;
    procedure PutInput(const Text: string);
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure DrawFixed(ACanvas: TVectorCanvas); override;
  public
    constructor Create(AOwner: TComponent; AHub: TAiHub); reintroduce;
    destructor Destroy; override;
    { As with the button next to the input }
    procedure Send;
    { Adds a file to the next question. What is wrong with it shows in the panel. }
    procedure Attach(const FileName: string);
    procedure ShowProblem(const Text: string);
    { The conversation of the document in front, or nil }
    property Talk: TAiTalk read FTalk write SetTalk;
    property Input: TMemo read FInput;
    property OnClose: TNotifyEvent read FOnClose write FOnClose;
    { The settings for the connections are asked for. }
    property OnSettings: TNotifyEvent read FOnSettings write FOnSettings;
    { Files are to be chosen. }
    property OnAttach: TNotifyEvent read FOnAttach write FOnAttach;
  end;

{ What is said before the first request over a subscription }
function NoticeText(const Provider: string): TStringArray;
{ "자동 · Claude" }
function ProviderLine(Hub: TAiHub): string;
{ Opens a page in the browser when it is one }
procedure OpenPage(const Url: string);

implementation

const
  Gap = 12;
  HeadHeight = 40;
  Edge = 16;
  TextScale = 13 / MdBodySize;

function NoticeText(const Provider: string): TStringArray;
begin
  Result := TStringArray.Create(
    '문서 내용과 대화는 사용자 본인 계정으로 Anthropic 또는 OpenAI에 전송됩니다.',
    '그 내용이 AI 학습에 쓰이는지는 해당 회사의 사용자 계정 설정에 따라 정해집니다.',
    'PDF에서는 글자 인식 때 페이지 그림이, 책 번역 때 책 전체의 글이 보내질 수 있습니다.');
  if Provider = CodexId then
  begin
    SetLength(Result, 5);
    Result[3] := '이 앱은 Codex의 대화 기록 저장을 꺼 둡니다. 다만 Codex가 자체 진단 로그를 이 ' +
      '컴퓨터에 남길 수 있습니다.';
    Result[4] := '앱에서 Codex 구독을 쓰는 것은 OpenAI가 공식 권장하는 방식이 아닙니다.';
  end;
end;

function ProviderLine(Hub: TAiHub): string;
var
  Choice: TAiChoice;
begin
  Choice := Hub.Choose;
  Result := ProviderTitle(Hub.Provider);
  if (Hub.Provider = AutoProvider) and (Choice.Provider <> '') then
    Result := Result + ' · ' + ProviderTitle(Choice.Provider);
  if (Choice.Provider = '') and (Choice.Blocker <> abChecking) then
    Result := 'AI 연결'
  else if Choice.IsMetered then
    Result := Result + ' · 유료';
end;

procedure OpenPage(const Url: string);
begin
  if (Pos('https://', LowerCase(Url)) = 1) or (Pos('http://', LowerCase(Url)) = 1) then
    OpenAddress(Url);
end;

{ TAiText }

constructor TAiText.Create(Layout: TMdLayout; const AText: string; AWidth: Double;
  IsPlain: Boolean);
var
  I: Integer;
  Y, Margin: Double;
  Box: TMdBox;
  Line: string;
  Node: TMdNode;
begin
  inherited Create;
  Text := AText;
  Width := AWidth;
  FLayout := Layout;
  FBoxes := TObjectList.Create(True);
  if IsPlain then
  begin
    FRoot := TMdNode.Create(nkDocument);
    Node := FRoot.Add(TMdNode.Create(nkParagraph));
    for Line in string(AText).Split([#10]) do
    begin
      if Node.Spans <> nil then
        AddSpan(Node.Spans, ThingSpan(skBreak));
      AddSpan(Node.Spans, TextSpan(Line));
    end;
  end
  else
    FRoot := ParseMarkdown(StringReplace(AText, #13, '', [rfReplaceAll]));
  Y := 0;
  Margin := 0;
  for I := 0 to FRoot.Count - 1 do
  begin
    { The panel is no page, so that no heading needs to be that large. }
    if FRoot[I].Kind = nkHeading then
      FRoot[I].Level := Max(4, FRoot[I].Level);
    Box := Layout.Place(FRoot[I], AWidth / TextScale);
    FBoxes.Add(Box);
    if I > 0 then
      Y := Y + Max(Margin, Box.MarginTop);
    Box.Top := Y;
    Y := Y + Box.Height;
    Margin := Box.MarginBottom;
  end;
  FHeight := Y * TextScale;
end;

destructor TAiText.Destroy;
begin
  FBoxes.Free;
  FRoot.Free;
  inherited Destroy;
end;

procedure TAiText.Draw(Canvas: TVectorCanvas; X, Y: Double);
var
  OldX, OldY, OldScale: Double;
  I, J: Integer;
  Box: TMdBox;
begin
  OldX := Canvas.OffsetX;
  OldY := Canvas.OffsetY;
  OldScale := Canvas.Scale;
  X := Canvas.MapX(X);
  Y := Canvas.MapY(Y);
  Canvas.Scale := OldScale * TextScale;
  Canvas.OffsetX := X;
  Canvas.OffsetY := Y;
  try
    for I := 0 to FBoxes.Count - 1 do
    begin
      Box := TMdBox(FBoxes[I]);
      for J := 0 to Box.ShapeCount - 1 do
        DrawMdShape(Canvas, Box, Box.Shapes[J]);
      for J := 0 to Box.LineCount - 1 do
        DrawMdLine(Canvas, FLayout, Box, Box.Lines[J]);
    end;
  finally
    Canvas.Scale := OldScale;
    Canvas.OffsetX := OldX;
    Canvas.OffsetY := OldY;
  end;
end;

procedure TAiText.AddLinks(Surface: TOfficeSurface; X, Y: Double; Click: TNotifyEvent);
var
  I, J, K: Integer;
  Box: TMdBox;
  Part: TUiPart;
begin
  for I := 0 to FBoxes.Count - 1 do
  begin
    Box := TMdBox(FBoxes[I]);
    for J := 0 to Box.LineCount - 1 do
      for K := 0 to High(Box.Lines[J].Pieces) do
        with Box.Lines[J].Pieces[K] do
          if Pos('http', LowerCase(Link)) = 1 then
          begin
            Part := Surface.AddPart(upCustom, 0, 0, 0, 0);
            Part.X := X + Box.Lines[J].Pieces[K].X * TextScale;
            Part.Y := Y + (Box.Top + Box.Lines[J].Top) * TextScale;
            Part.Width := Box.Lines[J].Pieces[K].Width * TextScale;
            Part.Height := Box.Lines[J].Height * TextScale;
            Part.Data := Link;
            Part.Hint := Link;
            Part.OnClick := Click;
          end;
  end;
end;

{ TAiPanel }

constructor TAiPanel.Create(AOwner: TComponent; AHub: TAiHub);
begin
  FTexts := TObjectList.Create(True);
  FLayout := TMdLayout.Create;
  FHub := AHub;
  FAtEnd := True;
  FInput := TMemo.Create(Self);
  inherited Create(AOwner);
  Background := UiCanvas;
  Width := AiPanelWidth;
  FixedHeight := HeadHeight + 1;
  FInput.Parent := Self;
  FInput.BorderStyle := bsNone;
  FInput.ParentFont := False;
  FInput.Font.Height := -13;
  FInput.Font.Color := UiText;
  FInput.Color := UiSurface;
  FInput.TextHint := '문서에 대해 묻거나 고칠 일을 시켜 보세요';
  FInput.OnChange := InputChange;
  FInput.OnKeyDown := InputKey;
  FInput.OnEnter := InputFocus;
  FInput.OnExit := InputFocus;
  FPopup := TPopupMenu.Create(Self);
  FRefresh := TTimer.Create(Self);
  FRefresh.Enabled := False;
  FRefresh.Interval := 60;
  FRefresh.OnTimer := RefreshTick;
  FHub.Listen(HubChanged);
end;

destructor TAiPanel.Destroy;
begin
  FHub.Unlisten(HubChanged);
  Talk := nil;
  FTexts.Free;
  FLayout.Free;
  inherited Destroy;
end;

procedure TAiPanel.SetTalk(Value: TAiTalk);
begin
  if Value = FTalk then
    Exit;
  if FTalk <> nil then
  begin
    FTalk.OnChange := nil;
    FTalk.Draft := FInput.Text;
  end;
  FTalk := Value;
  FTexts.Clear;
  FHeld := '';
  FBlocker := abNone;
  FIsHiddenDocument := False;
  FProblem := '';
  FAtEnd := True;
  if FTalk <> nil then
  begin
    FTalk.OnChange := TalkChanged;
    PutInput(FTalk.Draft);
    Renew;
    Scroll := ContentHeight;
  end;
end;

procedure TAiPanel.PutInput(const Text: string);
begin
  FIsPutting := True;
  try
    SetFieldText(FInput, Text);
  finally
    FIsPutting := False;
  end;
end;

{ Words come faster than they need to be drawn. }
procedure TAiPanel.TalkChanged(Sender: TObject);
begin
  FRefresh.Enabled := True;
end;

procedure TAiPanel.RefreshTick(Sender: TObject);
begin
  FRefresh.Enabled := False;
  FAtEnd := Scroll + Height >= ContentHeight - 40;
  Renew;
  if FAtEnd and (Scroll + Height < ContentHeight) then
    Scroll := ContentHeight;
end;

procedure TAiPanel.HubChanged(Sender: TObject);
begin
  if csDestroying in ComponentState then
    Exit;
  if (FHeld <> '') and (FTalk <> nil) then
    if FHeld = FInput.Text then
      Send
    else
      FHeld := ''
  { The card goes when what it asks for is there. }
  else if (FBlocker <> abNone) and (FHub.Choose.Blocker in [abNone, abNotice]) then
    FBlocker := abNone;
  Renew;
end;

procedure TAiPanel.Send;
var
  Text: string;
  Files: TAiFiles;
begin
  if (FTalk = nil) or FTalk.IsRunning then
    Exit;
  Text := Trim(FInput.Text);
  FProblem := '';
  if Text = '' then
    Exit;
  FTalk.Page.EndEdit;
  FIsHiddenDocument := HasHidden(FTalk.Page);
  FBlocker := FHub.Choose.Blocker;
  FHeld := '';
  if not FIsHiddenDocument then
    case FBlocker of
      abNone:
        begin
          Files := FTalk.Files;
          FTalk.Files := nil;
          PutInput('');
          FAtEnd := True;
          FTalk.Ask(Text, Files);
          Renew;
          Scroll := ContentHeight;
          Exit;
        end;
      { Nothing has to be pressed again. }
      abChecking, abNotice: FHeld := FInput.Text;
    end;
  Renew;
  Scroll := ContentHeight;
end;

procedure TAiPanel.Attach(const FileName: string);
begin
  if FTalk = nil then
    Exit;
  FProblem := '';
  if Length(FTalk.Files) >= MaxAttachments then
    FProblem := Format('파일은 %d개까지 첨부할 수 있습니다.', [MaxAttachments])
  else
    try
      SetLength(FTalk.Files, Length(FTalk.Files) + 1);
      FTalk.Files[High(FTalk.Files)] := ReadAttachment(FileName);
    except
      on E: Exception do
      begin
        SetLength(FTalk.Files, Length(FTalk.Files) - 1);
        FProblem := ExtractFileName(FileName) + ': ' + E.Message;
      end;
    end;
  Renew;
end;

procedure TAiPanel.ShowProblem(const Text: string);
begin
  FProblem := Text;
  Renew;
end;

procedure TAiPanel.InputChange(Sender: TObject);
begin
  if FIsPutting then
    Exit;
  FHeld := '';
  Renew;
end;

procedure TAiPanel.InputFocus(Sender: TObject);
begin
  Invalidate;
end;

{ The keys of a word that is still being put together do not come here. }
procedure TAiPanel.InputKey(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Key = vkReturn) and not (ssShift in Shift) then
  begin
    Key := 0;
    Send;
  end
  else if (Key = vkEscape) and (FTalk <> nil) and FTalk.IsRunning then
  begin
    Key := 0;
    FTalk.Stop;
  end;
end;

function TAiPanel.TextFor(Index: Integer; const Text: string; Wide: Double;
  IsPlain: Boolean): TAiText;
begin
  while FTexts.Count <= Index do
    FTexts.Add(nil);
  Result := TAiText(FTexts[Index]);
  if (Result = nil) or (Result.Text <> Text) or (Abs(Result.Width - Wide) > 0.5) then
  begin
    Result := TAiText.Create(FLayout, Text, Wide, IsPlain);
    FTexts[Index] := Result;
  end;
end;

{ Drawing }

procedure TAiPanel.DrawBack(ACanvas: TVectorCanvas);
begin
  inherited DrawBack(ACanvas);
  DrawBox(ACanvas, Gap, 0, Width - Gap, Height, 10, UiSurface);
end;

procedure TAiPanel.DrawFixed(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, Gap, 0, Width - Gap, HeadHeight, 0, UiSurface);
  DrawBox(ACanvas, Gap, HeadHeight, Width - Gap, 1, 0, UiBorderSubtle);
  DrawBox(ACanvas, Gap, FInputTop - 8, Width - Gap, Height - FInputTop + 8, 0, UiSurface);
  DrawCorners(ACanvas, Gap, 0, Width - Gap, Height, 10, UiCanvas, UiBorder);
end;

procedure TAiPanel.DrawText(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  TAiText(FTexts[Part.Tag]).Draw(ACanvas, Part.X, Part.Y);
end;

procedure TAiPanel.DrawBubble(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 12, UiHover);
  TAiText(FTexts[Part.Tag]).Draw(ACanvas, Part.X + 12, Part.Y + 8);
end;

procedure TAiPanel.DrawInput(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if FInput.Focused then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 12, UiSurface, UiAccent, 2)
  else
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 12, UiSurface, UiBorderStrong);
end;

{ A line of a list that goes somewhere }
procedure TAiPanel.DrawRowMark(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if Part.IsHot then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, Part.Width - 2, Part.Height - 2, 7, UiHover);
  DrawLabel(ACanvas, Part.X + 12, Part.Y + Part.Height / 2, Part.Caption, 13, UiText);
  DrawIcon(ACanvas, 'Right', Part.X + Part.Width - 26, Part.Y + Part.Height / 2 -
    IconSize('Right') / 2, UiTertiary);
end;

{ The parts }

function TAiPanel.AddEmpty(Left, Top, Wide: Double): Double;
var
  Starter: string;
  Part: TUiPart;
  Row: Double;
  Starters: TStringArray;
begin
  Result := Top + 16;
  AddText(Left, Result, Wide, 'AI에게 맡겨 보세요', 17, UiText, True);
  Result := AddWrapped(Left, Result + 32, Wide,
    '문서를 읽고 질문에 답하거나 직접 고칩니다. 고친 것은 한 번에 되돌릴 수 있습니다.', 13,
    UiSecondary) + 16;
  Starters := StartersFor(FTalk.Page.Kind);
  AddPart(upFrame, Left, Result, Wide, 36 * Length(Starters));
  Row := Result;
  for Starter in Starters do
  begin
    if Row > Result then
      AddPart(upLine, Left + 1, Row, Wide - 2, 1).Color := UiBorderSubtle;
    Part := AddPart(upCustom, Left, Row, Wide, 36, Copy(Starter, 1, Pos(#9, Starter) - 1));
    Part.Data := Copy(Starter, Pos(#9, Starter) + 1, MaxInt);
    Part.OnClick := StarterClick;
    Part.OnDraw := DrawRowMark;
    Row := Row + 36;
  end;
  Result := Row + 16;
end;

function TAiPanel.AddEntries(Left, Top, Wide: Double): Double;
var
  I, J, LastReply: Integer;
  Entry: TAiEntry;
  View: TAiText;
  Part: TUiPart;
  Caption: string;
  X, Room: Double;
  Id: string;

  procedure Button(const Caption, Data: string; Click: TNotifyEvent; IsFilled: Boolean = False);
  var
    Need: Double;
  begin
    Need := Ceil(WidthOf(Caption, 13)) + 24;
    if X + Need > Left + Wide then
    begin
      X := Left;
      Result := Result + 36;
    end;
    if IsFilled then
      Part := AddPart(upFilled, X, Result, Need, 28, Caption)
    else
      Part := AddPart(upOutline, X, Result, Need, 28, Caption);
    Part.Data := Data;
    Part.OnClick := Click;
    X := X + Need + 8;
  end;

begin
  Result := Top;
  LastReply := -1;
  for I := 0 to FTalk.EntryCount - 1 do
    if FTalk.Entries[I].Kind = ekReply then
      LastReply := I;
  for I := 0 to FTalk.EntryCount - 1 do
  begin
    Entry := FTalk.Entries[I];
    case Entry.Kind of
      ekUser:
        begin
          Result := Result + 8;
          View := TextFor(I, Entry.Text, Wide - 32 - 24, True);
          Part := AddPart(upCustom, Left + 32, Result, Wide - 32, View.Height + 16);
          Part.Tag := I;
          Part.OnDraw := DrawBubble;
          Result := Result + Part.Height + 4;
          for J := 0 to Entry.Lines.Count - 1 do
          begin
            Caption := Entry.Lines[J];
            if Entry.Lines.Objects[J] <> nil then
              Caption := Caption + ' (앞부분만)';
            Part := AddText(Left + 32, Result, Wide - 32, Caption, 12, UiSecondary);
            Part.Icon := 'Attach';
            Result := Result + 20;
          end;
          Result := Result + 8;
        end;
      ekReply:
        begin
          View := TextFor(I, Entry.Text, Wide, False);
          Part := AddPart(upCustom, Left, Result, Wide, View.Height);
          Part.Tag := I;
          Part.OnDraw := DrawText;
          View.AddLinks(Self, Left, Result, LinkClick);
          Result := Result + View.Height + 6;
          if (I = LastReply) and not FTalk.IsRunning then
          begin
            Part := AddPart(upIcon, Left - 4, Result, 24, 24);
            Part.Icon := 'Copy';
            Part.Color := UiSecondary;
            Part.Hint := '답변 복사';
            Part.Tag := I;
            Part.OnClick := CopyClick;
            Result := Result + 28;
          end
          else
            Result := Result + 4;
        end;
      ekSteps:
        begin
          Caption := Format('작업 과정 %d단계', [Entry.Lines.Count]);
          { While it works, the step that was done last }
          if FTalk.IsRunning and (I = FTalk.EntryCount - 1) then
            Caption := Entry.Lines[Entry.Lines.Count - 1];
          Part := AddPart(upCustom, Left, Result, Wide, 24, Caption);
          Part.Tag := I;
          Part.Icon := 'Right';
          if Entry.IsOpen then
            Part.Icon := 'Down';
          Part.Kind := upText;
          Part.Color := UiSecondary;
          Part.Size := 12;
          Part.OnClick := StepsClick;
          Result := Result + 24;
          if Entry.IsOpen then
            for J := 0 to Entry.Lines.Count - 1 do
            begin
              Caption := Fit(Entry.Lines[J], Wide - 20, 12);
              if Entry.Lines.Objects[J] <> nil then
                Caption := Fit(Entry.Lines[J] + ' (안 됨)', Wide - 20, 12);
              AddText(Left + 18, Result, Wide - 18, Caption, 12, UiTertiary);
              Result := Result + 20;
            end;
          Result := Result + 4;
        end;
      ekChange:
        begin
          Caption := '문서를 고쳤습니다';
          if Entry.IsUndone then
            Caption := '되돌렸습니다';
          Part := AddPart(upFrame, Left, Result, Wide, 40);
          AddText(Left + 12, Result + 11, Wide - 110, Caption, 13);
          { Only what was done last can be taken back as a whole. }
          if not Entry.IsUndone and FTalk.CanTakeBack then
          begin
            for J := I + 1 to FTalk.EntryCount - 1 do
              if FTalk.Entries[J].Kind in [ekChange, ekUser] then
                Break;
            if (I = FTalk.EntryCount - 1) or (J = FTalk.EntryCount - 1) and
              not (FTalk.Entries[J].Kind in [ekChange, ekUser]) then
            begin
              Part := AddPart(upOutline, Left + Wide - 84, Result + 6, 76, 28, '되돌리기');
              Part.Hint := 'AI가 이 차례에 고친 것을 모두 되돌립니다';
              Part.OnClick := ChangeClick;
            end;
          end;
          Result := Result + 52;
        end;
      ekNote: Result := AddWrapped(Left, Result, Wide, Entry.Text, 12, UiSecondary) + 8;
      ekProblem:
        begin
          Result := AddWrapped(Left, Result, Wide, Entry.Text, 13, UiText) + 4;
          if FTalk.Chat.HasChanged and (I = FTalk.EntryCount - 1) then
            Result := AddWrapped(Left, Result, Wide,
              '여기까지 고친 내용은 문서에 남아 있습니다.', 12, UiSecondary) + 4;
          Result := Result + 4;
          if (I = FTalk.EntryCount - 1) and FTalk.CanGoOn then
          begin
            X := Left;
            Button('이어서 하기', '', GoOnClick);
            { Another one that the user pays for already, and never one that costs money }
            for Id in [ClaudeCodeId, ChatGptId, CodexId] do
              if (Id <> FTalk.Provider) and FHub.IsReady(Id) then
                Button(ProviderTitle(Id) + '로 계속', Id, GoOnClick);
            if FTalk.Chat.FailureKind in [afSignedOut, afNotInstalled, afNeedsUpdate, afMetered,
              afOff] then
              Button('설정 열기', '', SettingsClick);
            Result := Result + 40;
          end;
        end;
    end;
  end;
  if FTalk.IsRunning then
  begin
    Room := Wide;
    AddText(Left, Result, Room, FTalk.Doing, 12, UiSecondary);
    Result := Result + 24;
  end;
end;

{ What a request still needs }
function TAiPanel.AddCard(Left, Top, Wide: Double): Double;
var
  Lines: TStringArray;
  Line, Title: string;
  Part: TUiPart;
  Kind: TAiProgram;

  procedure Row(const Caption, Data: string);
  begin
    if Data <> 'claude' then
      AddPart(upLine, Left + 1, Result, Wide - 2, 1).Color := UiBorderSubtle;
    Part := AddPart(upCustom, Left, Result, Wide, 36, Caption);
    Part.Data := Data;
    Part.OnClick := ConnectClick;
    Part.OnDraw := DrawRowMark;
    Result := Result + 36;
  end;

begin
  Result := Top;
  if FIsHiddenDocument then
  begin
    AddText(Left, Result, Wide, '이 문서는 AI에 보내지 않습니다', 14, UiText, True);
    Exit(AddWrapped(Left, Result + 24, Wide, '이 문서에는 가리기 표시가 있습니다. 가린 내용이 ' +
      '새지 않도록 이 앱은 문서 전체를 AI가 읽지 못하게 합니다. 가리기를 지우면 다시 쓸 수 있습니다.',
      13, UiSecondary) + 16);
  end;
  if FBlocker = abNone then
    Exit;
  if FBlocker = abChecking then
    Exit(AddWrapped(Left, Result, Wide, 'AI 연결을 확인하고 있습니다. 끝나면 입력한 요청을 보냅니다. ' +
      '글을 고치면 저절로 보내지 않습니다.', 13, UiSecondary) + 16);
  Result := Result + 8;
  case FBlocker of
    abNotice:
      begin
        AddText(Left, Result, Wide, '구독으로 AI를 쓰기 전에', 14, UiText, True);
        Result := Result + 28;
        Lines := NoticeText(FHub.Choose.Provider);
        for Line in Lines do
          Result := AddWrapped(Left, Result, Wide, Line, 13, UiSecondary) + 6;
        Part := AddPart(upFilled, Left, Result + 6, 120, 32, '확인하고 보내기');
        Part.OnClick := NoticeClick;
        Result := Result + 54;
      end;
    abMetered, abOff:
      if ProgramOf(FHub.Provider, Kind) then
        if FBlocker = abMetered then
        begin
          AddText(Left, Result, Wide, '구독이 아니라 쓴 만큼 요금이 나갑니다', 14, UiText, True);
          Result := AddWrapped(Left, Result + 24, Wide, ProviderTitle(FHub.Provider) +
            ' 프로그램이 API 키나 종량제 계정으로 로그인되어 있거나, 로그인 방식을 확인하지 ' +
            '못했습니다. "그래도 사용"을 누르면 요청할 때마다 그 계정에 요금이 청구됩니다.', 13,
            UiSecondary) + 10;
          Part := AddPart(upOutline, Left, Result, 92, 28, '그래도 사용');
          Part.Tag := Ord(Kind);
          Part.OnClick := MeteredClick;
          Part := AddPart(upOutline, Left + 100, Result, 84, 28, '설정 열기');
          Part.OnClick := SettingsClick;
          Result := Result + 44;
        end
        else
        begin
          AddText(Left, Result, Wide, ProviderTitle(FHub.Provider) + ' 연결을 이 앱에서 꺼 두었습니다',
            14, UiText, True);
          Result := AddWrapped(Left, Result + 24, Wide,
            '설정에서 "다시 쓰기"를 누르거나 다른 AI를 고르세요.', 13, UiSecondary) + 10;
          Part := AddPart(upOutline, Left, Result, 84, 28, '설정 열기');
          Part.OnClick := SettingsClick;
          Result := Result + 44;
        end;
  else
    Title := 'AI를 쓰려면 먼저 연결하세요';
    if FHub.Provider <> AutoProvider then
      Title := ProviderTitle(FHub.Provider) + ' 연결을 지금 쓸 수 없습니다';
    AddText(Left, Result, Wide, Title, 14, UiText, True);
    Result := AddWrapped(Left, Result + 24, Wide, '이미 쓰고 있는 Claude나 ChatGPT 구독으로 AI를 ' +
      '씁니다. API 키는 필요 없습니다. 입력한 글은 그대로 남아 있습니다.', 13, UiSecondary) + 10;
    AddPart(upFrame, Left, Result, Wide, 3 * 36);
    Row('Claude 구독으로 연결', 'claude');
    if FHub.ChatGpt.IsSigningIn then
      Row('ChatGPT 로그인 중… (브라우저에서 허용하세요)', 'settings')
    else
      Row('ChatGPT로 계속', 'chatgpt');
    Row('API 키로 연결', 'settings');
    Result := Result + 16;
  end;
end;

procedure TAiPanel.AddInput;
var
  Left, Wide, X, Bottom, Need: Double;
  I, Lines: Integer;
  Part: TUiPart;
  Shown: string;
  CanSend: Boolean;

  function CountLines: Integer;
  var
    Line: string;
  begin
    Result := 0;
    for Line in string(FInput.Text).Split([#10]) do
      Inc(Result, Max(1, Ceil(WidthOf(Line, 13) / (Wide - 32))));
    Result := EnsureRange(Result, 2, 7);
  end;

begin
  Left := Gap + 10;
  Wide := Width - Gap - 20;
  Lines := 2;
  if FInput.Text <> '' then
    Lines := CountLines;
  Bottom := Height - 10;
  FInputHeight := 12 + Lines * 18 + 8 + 28 + 8;
  { The files stand above what is typed. }
  if (FTalk <> nil) and (FTalk.Files <> nil) then
    FInputHeight := FInputHeight + 26 * Length(FTalk.Files);
  FInputTop := Bottom - FInputHeight;
  Part := AddPart(upCustom, Left, FInputTop, Wide, FInputHeight);
  Part.Fixed := True;
  Part.OnDraw := DrawInput;
  X := FInputTop + 8;
  if FTalk <> nil then
    for I := 0 to High(FTalk.Files) do
    begin
      Shown := FTalk.Files[I].Name;
      if FTalk.Files[I].IsCut then
        Shown := Shown + ' (앞부분만)';
      Part := AddPart(upText, Left + 10, X, Wide - 48, 22, Shown);
      Part.Icon := 'Attach';
      Part.Size := 12;
      Part.Color := UiSecondary;
      Part.Fixed := True;
      Part := AddPart(upIcon, Left + Wide - 32, X, 22, 22);
      Part.Icon := 'Close';
      Part.Color := UiSecondary;
      Part.Hint := '첨부 빼기';
      Part.Tag := I;
      Part.Fixed := True;
      Part.OnClick := FileClick;
      X := X + 26;
    end;
  FInput.SetBounds(Round(Left) + 12, Round(X) + 2, Round(Wide) - 24, Lines * 18 + 4);
  if Lines = 7 then
    FInput.ScrollBars := ssVertical
  else
    FInput.ScrollBars := ssNone;
  X := Bottom - 36;
  Part := AddPart(upIcon, Left + 6, X, 28, 28);
  Part.Icon := 'Attach';
  Part.Color := UiSecondary;
  Part.Hint := '파일 첨부';
  Part.Fixed := True;
  Part.OnClick := AttachClick;
  Shown := Fit(ProviderLine(FHub), Wide - 120, 12);
  Need := Ceil(WidthOf(Shown, 12)) + 36;
  Part := AddPart(upQuick, Left + 38, X, Need, 28, Shown);
  Part.Size := 12;
  Part.Color := UiSecondary;
  Part.Data := 'model';
  Part.Hint := 'AI와 모델 고르기';
  Part.Fixed := True;
  Part.OnClick := ModelClick;
  Part := AddPart(upText, Left + 38 + Need - 16, X, 12, 28);
  Part.Icon := 'Down';
  Part.Color := UiSecondary;
  Part.Fixed := True;
  CanSend := (FTalk <> nil) and (Trim(FInput.Text) <> '');
  if (FTalk <> nil) and FTalk.IsRunning then
  begin
    Part := AddPart(upFilled, Left + Wide - 36, X, 28, 28);
    Part.Icon := 'Stop';
    Part.Color := clWhite;
    Part.Hint := '멈추기 (Esc)';
    Part.OnClick := StopClick;
  end
  else
  begin
    Part := AddPart(upFilled, Left + Wide - 36, X, 28, 28);
    Part.Icon := 'Send';
    Part.Hint := '보내기 (Enter)';
    Part.Enabled := CanSend;
    if not CanSend then
      { A filled button that does nothing is not black. }
      Part.Kind := upIcon;
    Part.Color := UiTertiary;
    Part.OnClick := SendClick;
  end;
  Part.Fixed := True;
end;

procedure TAiPanel.Arrange;
var
  Part: TUiPart;
  Left, Top, Wide: Double;

  procedure HeadButton(Place: Integer; const Icon, Hint: string; Click: TNotifyEvent);
  begin
    Part := AddPart(upIcon, Width - 8 - 28 * Place, 8, 24, 24);
    Part.Icon := Icon;
    Part.Color := UiSecondary;
    Part.Hint := Hint;
    Part.Fixed := True;
    Part.OnClick := Click;
  end;

begin
  if FTalk = nil then
    Exit;
  Left := Gap + Edge;
  Wide := Width - Gap - 2 * Edge;
  Top := HeadHeight + 12;
  if FTalk.EntryCount = 0 then
    Top := AddEmpty(Left, Top, Wide)
  else
    Top := AddEntries(Left, Top, Wide);
  if not FTalk.IsRunning then
    Top := AddCard(Left, Top, Wide);
  if FProblem <> '' then
    Top := AddWrapped(Left, Top, Wide, FProblem, 13, TColor($3834D1)) + 8;
  Part := AddText(Left, 11, 180, 'AI 도우미', 13, UiText, True);
  Part.Fixed := True;
  HeadButton(1, 'Close', '닫기', CloseClick);
  HeadButton(2, 'HtmlSliders', '설정', SettingsClick);
  HeadButton(3, 'Plus', '새 대화', NewClick);
  Part.Enabled := FTalk.EntryCount > 0;
  AddInput;
  FixedBottom := Height - FInputTop + 8;
  ContentHeight := Top + FixedBottom + 4;
end;

{ Clicks }

procedure TAiPanel.CloseClick(Sender: TObject);
begin
  if Assigned(FOnClose) then
    FOnClose(Self);
end;

procedure TAiPanel.SettingsClick(Sender: TObject);
begin
  if Assigned(FOnSettings) then
    FOnSettings(Self);
end;

procedure TAiPanel.AttachClick(Sender: TObject);
begin
  if Assigned(FOnAttach) then
    FOnAttach(Self);
end;

procedure TAiPanel.FileClick(Sender: TObject);
var
  I: Integer;
begin
  for I := TUiPart(Sender).Tag to High(FTalk.Files) - 1 do
    FTalk.Files[I] := FTalk.Files[I + 1];
  SetLength(FTalk.Files, Length(FTalk.Files) - 1);
  Renew;
end;

procedure TAiPanel.NewClick(Sender: TObject);
begin
  FTexts.Clear;
  FTalk.Clear;
  FBlocker := abNone;
  FProblem := '';
  FIsHiddenDocument := False;
  Renew;
end;

procedure TAiPanel.SendClick(Sender: TObject);
begin
  Send;
end;

procedure TAiPanel.StopClick(Sender: TObject);
begin
  FTalk.Stop;
end;

procedure TAiPanel.StarterClick(Sender: TObject);
begin
  PutInput(TUiPart(Sender).Data);
  FHeld := '';
  Renew;
  if FInput.CanFocus then
    FInput.SetFocus;
  FInput.SelStart := MaxInt;
end;

procedure TAiPanel.StepsClick(Sender: TObject);
begin
  with FTalk.Entries[TUiPart(Sender).Tag] do
    IsOpen := not IsOpen;
  Renew;
end;

procedure TAiPanel.CopyClick(Sender: TObject);
begin
  Clipboard.AsText := FTalk.Entries[TUiPart(Sender).Tag].Text;
end;

procedure TAiPanel.LinkClick(Sender: TObject);
begin
  OpenPage(TUiPart(Sender).Data);
end;

procedure TAiPanel.ChangeClick(Sender: TObject);
begin
  FTalk.TakeBack;
  Renew;
end;

procedure TAiPanel.GoOnClick(Sender: TObject);
begin
  if TUiPart(Sender).Data <> '' then
    FHub.Provider := TUiPart(Sender).Data;
  FIsHiddenDocument := HasHidden(FTalk.Page);
  FBlocker := FHub.Choose.Blocker;
  if (FBlocker = abNone) and not FIsHiddenDocument then
    FTalk.GoOn;
  Renew;
  Scroll := ContentHeight;
end;

procedure TAiPanel.NoticeClick(Sender: TObject);
begin
  { This sends what is held. }
  FHub.NoticeSeen := True;
end;

procedure TAiPanel.MeteredClick(Sender: TObject);
begin
  FHub.AcceptMetered(TAiProgram(TUiPart(Sender).Tag));
end;

procedure TAiPanel.ConnectClick(Sender: TObject);
begin
  if TUiPart(Sender).Data = 'chatgpt' then
  begin
    { What the user has chosen here is what is used. }
    if FHub.Provider <> AutoProvider then
      FHub.Provider := ChatGptId;
    FHub.ChatGpt.SignIn;
    Renew;
  end
  else
    SettingsClick(Sender);
end;

{ "provider:x", "model:x" and "effort:x" stand in the hints of the menu. }
procedure TAiPanel.ModelPick(Sender: TObject);
var
  What, Value, Provider: string;
begin
  What := TMenuItem(Sender).Hint;
  Value := Copy(What, Pos(':', What) + 1, MaxInt);
  What := Copy(What, 1, Pos(':', What) - 1);
  Provider := FHub.Choose.Provider;
  if Provider = '' then
    Provider := FHub.Provider;
  FBlocker := abNone;
  FHeld := '';
  if What = 'provider' then
    FHub.Provider := Value
  else if What = 'model' then
    FHub.SetModel(Provider, Value)
  else if What = 'effort' then
    FHub.SetEffort(Provider, Value)
  else
    SettingsClick(Sender);
  Renew;
end;

procedure TAiPanel.ModelClick(Sender: TObject);
const
  Efforts: array[0..5] of string = ('', 'low', 'medium', 'high', 'xhigh', 'max');
  EffortNames: array[0..5] of string = ('기본', '낮음', '보통', '높음', '아주 높음', '최대');
var
  Provider, Id, Line, Caption: string;
  I: Integer;
  Models, Menu: TMenuItem;
  Lines: TStringList;

  function Add(Parent: TMenuItem; const Caption, Hint: string; IsChecked: Boolean): TMenuItem;
  begin
    Result := TMenuItem.Create(FPopup);
    Result.Caption := StringReplace(Caption, '&', '&&', [rfReplaceAll]);
    Result.Hint := Hint;
    Result.Checked := IsChecked;
    if Hint <> '' then
      Result.OnClick := ModelPick;
    Parent.Add(Result);
  end;

begin
  FPopup.Items.Clear;
  Provider := FHub.Choose.Provider;
  if Provider = '' then
    Provider := FHub.Provider;
  Add(FPopup.Items, '자동 (구독 먼저)', 'provider:' + AutoProvider, FHub.Provider = AutoProvider);
  for Id in [ClaudeCodeId, ChatGptId, CodexId] do
    if FHub.IsReady(Id) or (FHub.Provider = Id) then
      Add(FPopup.Items, ProviderTitle(Id), 'provider:' + Id, FHub.Provider = Id);
  for I := 0 to High(AiPresets) do
    if FHub.IsReady(AiPresets[I].Id) then
      Add(FPopup.Items, AiPresets[I].Title + ' (쓴 만큼 요금)', 'provider:' + AiPresets[I].Id,
        FHub.Provider = AiPresets[I].Id);
  Add(FPopup.Items, '-', '', False);
  if Provider <> AutoProvider then
  begin
    Models := Add(FPopup.Items, '모델', '', False);
    Add(Models, '기본 모델', 'model:', FHub.ModelOf(Provider) = '');
    Lines := TStringList.Create;
    try
      Lines.Text := FHub.ModelsOf(Provider);
      for Line in Lines do
      begin
        Id := Line;
        Caption := Line;
        if Pos(#9, Line) > 0 then
        begin
          Id := Copy(Line, 1, Pos(#9, Line) - 1);
          Caption := Copy(Line, Pos(#9, Line) + 1, MaxInt);
        end;
        Add(Models, Caption, 'model:' + Id, FHub.ModelOf(Provider) = Id);
      end;
    finally
      Lines.Free;
    end;
    { For the next time, when the list is not there yet }
    FHub.WantModels(Provider);
    Menu := Add(FPopup.Items, '생각하는 정도', '', False);
    for I := 0 to High(Efforts) do
      Add(Menu, EffortNames[I], 'effort:' + Efforts[I], FHub.EffortOf(Provider) = Efforts[I]);
    Add(FPopup.Items, '-', '', False);
  end;
  Add(FPopup.Items, '연결 설정…', 'settings:', False);
  FPopup.PopupAt(Self, Round(TUiPart(Sender).X), Round(TUiPart(Sender).Y));
end;

end.
