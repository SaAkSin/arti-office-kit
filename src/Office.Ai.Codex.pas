{ A turn of Codex, the program of OpenAI on this computer, with the login that it has.

  It is the "app-server" of the program, which talks JSON-RPC in lines. Codex cannot give all of
  its tools up, so they are shut in: it can read an empty folder and change nothing, nobody is
  asked for more, and it is ended when a server with tools shows up. Each turn has a program of
  its own. From codex-app-server.ts of packages/ai-provider. }
unit Office.Ai.Codex;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Vcl.LineProcess, Office.Json, Office.Ai.Types, Office.Ai.Turn;

type
  { With IsModels set it only asks for the models, as TAiClaudeTurn does. }
  TAiCodexTurn = class(TAiTurn)
  private
    FPath, FFolder: string;
    FIsModels, FIsPlain, FAllowsMetered: Boolean;
    FProcess: TLineProcess;
    FTools: TAiTools;
    FStep: (cxInitialize, cxAccount, cxConfig, cxThread, cxServers, cxTurn, cxModels);
    FNextId, FWaitingFor: Integer;
    FThread, FTurn: string;
    { What turn/start is told, but for the name of the thread }
    FInput, FSchema: TJson;
    FModel, FEffort: string;
    FAnswer, FErrors, FLines: string;
    FResets: Int64;
    procedure Ask(const Method: string; Params: TJson);
    procedure Tell(const Method: string);
    procedure AskThread(Config: TJson);
    procedure AskTurn;
    procedure ErrorLine(Sender: TObject; const Line: string);
    procedure ProcessExit(Sender: TObject);
    procedure ProcessLine(Sender: TObject; const Line: string);
    procedure ReadAnswer(Answer: TJson);
    procedure ReadError(Error: TJson);
    procedure ReadLimits(Limits: TJson);
    procedure ReadModels(List: TJson);
    procedure ReadNotice(const Method: string; Params: TJson);
    procedure ReadTurnEnd(Turn: TJson);
    procedure WriteInput(Request: TAiRequest);
  protected
    procedure Halt_(IsDone: Boolean); override;
  public
    constructor Create(AOwner: TComponent; const Path: string); reintroduce;
    destructor Destroy; override;
    procedure Start(Request: TAiRequest); override;
    property IsModels: Boolean read FIsModels write FIsModels;
    { The user has agreed to a login that costs money for each request. }
    property AllowsMetered: Boolean read FAllowsMetered write FAllowsMetered;
  end;

{ What the app-server is started with }
procedure CodexParameters(Parameters: TStrings);
{ The conversation as Codex gets it. Pictures are named by their number. }
function CodexPrompt(Request: TAiRequest): string;

implementation

uses
  Office.Ai.Programs, Paravel.Crypto;

const
  Profile = 'genoffice';
  Features: array[0..4] of string = ('hooks', 'plugins', 'apps', 'memories', 'image_generation');
  BaseInstructions =
    'You are the language-model backend embedded in an office application. Never inspect or ' +
    'modify local files, run shell commands, browse, call MCP, use apps, or invoke any built-in ' +
    'Codex tool. ';

procedure CodexParameters(Parameters: TStrings);
var
  Text: string;
begin
  Parameters.Add('app-server');
  for Text in Features do
  begin
    Parameters.Add('-c');
    Parameters.Add('features.' + Text + '=false');
  end;
  { The address is that of OpenAI, whatever a file of settings says. }
  for Text in ['notify=[]', 'history.persistence="none"', 'model_provider="openai"',
    'openai_base_url=""', 'skills.include_instructions=false', 'web_search="disabled"'] do
  begin
    Parameters.Add('-c');
    Parameters.Add(Text);
  end;
  Parameters.Add('--listen');
  Parameters.Add('stdio://');
end;

function CodexPrompt(Request: TAiRequest): string;
var
  Payload, List, Item, Names, Entry: TJson;
  I, J, Number: Integer;
begin
  Payload := TJson.CreateObject;
  try
    Payload.Put('system', Request.System);
    List := TJson.CreateArray;
    Payload.Put('conversation', List);
    Number := 0;
    for I := 0 to Request.Messages.Count - 1 do
      with Request.Messages[I] do
      begin
        Item := TJson.CreateObject;
        List.Add(Item);
        case Role of
          arUser: Item.Put('role', 'user');
          arAssistant: Item.Put('role', 'assistant');
        else
          Item.Put('role', 'tool');
        end;
        if Role = arTool then
        begin
          Names := TJson.CreateArray;
          Item.Put('results', Names);
          for J := 0 to High(Results) do
          begin
            Entry := TJson.CreateObject;
            Entry.Put('id', Results[J].Id);
            Entry.Put('name', Results[J].Name);
            Entry.Put('output', Results[J].Output);
            if Results[J].IsError then
              Entry.Put('isError', True);
            Names.Add(Entry);
          end;
          Continue;
        end;
        Item.Put('text', Text);
        if Length(Request.Messages[I].Images) > 0 then
        begin
          Names := TJson.CreateArray;
          Item.Put('attachedImages', Names);
          for J := 0 to High(Request.Messages[I].Images) do
          begin
            Inc(Number);
            Names.Add(TJson.CreateString('image-' + IntToStr(Number)));
          end;
        end;
        if Calls.Count > 0 then
        begin
          Names := TJson.CreateArray;
          Item.Put('toolCalls', Names);
          for J := 0 to Calls.Count - 1 do
          begin
            Entry := TJson.CreateObject;
            Entry.Put('id', Calls[J].Id);
            Entry.Put('name', Calls[J].Name);
            Entry.Put('input', Calls[J].Input.Clone);
            Names.Add(Entry);
          end;
        end;
      end;
    if Request.IsPlain then
      Result := 'Follow the system instruction of the payload below and answer its conversation. ' +
        'Do not use Codex tools. Write the answer and nothing else.'
    else
    begin
      Payload.Put('tools', ToolList(Request.Tools));
      Result := 'Treat the payload below as the new conversation events for this turn and follow ' +
        'its system instruction.'#10 +
        'Do not use Codex tools. The application will execute only the tool calls returned in ' +
        'the required response schema.'#10 +
        'Put user-visible prose in text. Put requested application tool calls in toolCalls; ' +
        'inputJson must be a JSON-encoded object matching the listed inputSchema. Use only ' +
        'listed tool names. If no tool is needed, return an empty toolCalls array.'#10 +
        Format('Keep this one-turn response within roughly %d output tokens.',
          [Request.MaxTokens]);
    end;
    Result := Result + #10'<app_payload>'#10 + Payload.ToText + #10'</app_payload>';
  finally
    Payload.Free;
  end;
end;

{ TAiCodexTurn }

constructor TAiCodexTurn.Create(AOwner: TComponent; const Path: string);
begin
  inherited Create(AOwner);
  FPath := Path;
  FTools := TAiTools.Create(True);
end;

destructor TAiCodexTurn.Destroy;
begin
  inherited Destroy;
  RemoveWorkFolder(FFolder);
  FTools.Free;
  FInput.Free;
  FSchema.Free;
end;

procedure TAiCodexTurn.Start(Request: TAiRequest);
var
  Params, Item: TJson;
  I: Integer;
begin
  try
    if Request <> nil then
    begin
      FModel := Trim(Request.Model);
      if (FModel <> '') and not IsModelName(FModel) then
        raise EAiFailure.Create(afOther, 'Invalid Codex model name');
      if IsEffort(Request.Effort) then
        FEffort := Request.Effort;
      FIsPlain := Request.IsPlain;
      if Request.Tools <> nil then
        for I := 0 to Request.Tools.Count - 1 do
          FTools.AddTool(Request.Tools[I].Name, '', Request.Tools[I].Schema.ToText);
    end;
    FFolder := MakeWorkFolder('arti-office-codex');
    if Request <> nil then
      WriteInput(Request);
    FProcess := TLineProcess.Create(Self);
    FProcess.OnLine := ProcessLine;
    FProcess.OnErrorLine := ErrorLine;
    FProcess.OnExit := ProcessExit;
    PrepareProgram(FProcess, FPath, FFolder);
    CodexParameters(FProcess.Parameters);
    if FIsModels then
      Watch(20000)
    else
      Watch(180000);
    try
      StartProgram(FProcess);
    except
      on Exception do
        raise EAiFailure.Create(afNotInstalled, 'Codex could not be started');
    end;
    Params := TJson.CreateObject;
    Item := TJson.CreateObject;
    Item.Put('name', 'artioffice');
    Item.Put('title', 'Arti Office');
    Item.Put('version', '1.0');
    Params.Put('clientInfo', Item);
    Item := TJson.CreateObject;
    Item.Put('experimentalApi', False);
    Item.Put('requestAttestation', False);
    Params.Put('capabilities', Item);
    FStep := cxInitialize;
    Ask('initialize', Params);
  except
    on E: Exception do FailWith(E);
  end;
end;

{ Codex reads pictures from files. They are in the folder that ends with the turn. }
procedure TAiCodexTurn.WriteInput(Request: TAiRequest);
var
  Item: TJson;
  I, J, Count: Integer;
  Name, Data: string;
  Stream: TFileStream;
begin
  FInput := TJson.CreateArray;
  Item := TJson.CreateObject;
  Item.Put('type', 'text');
  Item.Put('text', CodexPrompt(Request));
  Item.Put('text_elements', TJson.CreateArray);
  FInput.Add(Item);
  Count := 0;
  for I := 0 to Request.Messages.Count - 1 do
    for J := 0 to High(Request.Messages[I].Images) do
    begin
      Inc(Count);
      Name := FFolder + '/image-' + IntToStr(Count) + '.png';
      if Request.Messages[I].Images[J].Mime = 'image/jpeg' then
        Name := ChangeFileExt(Name, '.jpg')
      else if Request.Messages[I].Images[J].Mime = 'image/webp' then
        Name := ChangeFileExt(Name, '.webp');
      Data := FromBase64(Request.Messages[I].Images[J].Base64);
      Stream := TFileStream.Create(Name, fmCreate, &600);
      try
        if Data <> '' then
          Stream.WriteBuffer(Data[1], Length(Data));
      finally
        Stream.Free;
      end;
      Item := TJson.CreateObject;
      Item.Put('type', 'localImage');
      Item.Put('path', Name);
      FInput.Add(Item);
    end;
  if not FIsPlain then
    FSchema := TurnSchema(Request.Tools, True);
end;

procedure TAiCodexTurn.Halt_(IsDone: Boolean);
begin
  if FProcess = nil then Exit;
  if FProcess.Running then
    FProcess.Stop
  else
    RemoveWorkFolder(FFolder);
end;

procedure TAiCodexTurn.Ask(const Method: string; Params: TJson);
var
  Message: TJson;
begin
  Inc(FNextId);
  FWaitingFor := FNextId;
  Message := TJson.CreateObject;
  try
    Message.Put('id', FNextId * 1.0);
    Message.Put('method', Method);
    Message.Put('params', Params);
    FProcess.Send(Message.ToText);
  finally
    Message.Free;
  end;
end;

procedure TAiCodexTurn.Tell(const Method: string);
var
  Message: TJson;
begin
  Message := TJson.CreateObject;
  try
    Message.Put('method', Method);
    FProcess.Send(Message.ToText);
  finally
    Message.Free;
  end;
end;

procedure TAiCodexTurn.ErrorLine(Sender: TObject; const Line: string);
begin
  if Length(FErrors) < 4000 then
    FErrors := FErrors + Line + #10;
end;

procedure TAiCodexTurn.ProcessExit(Sender: TObject);
var
  Text: string;
begin
  RemoveWorkFolder(FFolder);
  if IsDone then Exit;
  Text := LowerCase(FErrors);
  if (Pos('unrecognized subcommand', Text) > 0) or (Pos('unexpected argument', Text) > 0) or
    (Pos('unknown option', Text) > 0) then
    Fail(afNeedsUpdate, 'Codex is too old for this app')
  else if Pos('not logged in', Text) > 0 then
    Fail(afSignedOut, 'Codex is not signed in')
  else
    Fail(afOther, Format('Codex exited (%d) before answering', [FProcess.ExitCode]));
end;

procedure TAiCodexTurn.ProcessLine(Sender: TObject; const Line: string);
var
  Message, Id, Answer, Error: TJson;
begin
  if IsDone then Exit;
  Touch;
  Message := ParseAll(Line);
  if Message = nil then Exit;
  try
    try
      Id := Member(Message, 'id');
      if IsText(Member(Message, 'method')) then
      begin
        if Id = nil then
        begin
          ReadNotice(Message.Find('method').AsString, Message.Find('params'));
          Exit;
        end;
        { It asks for something: to run a command, to change a file. Nothing is granted. }
        Answer := TJson.CreateObject;
        try
          Answer.Put('id', Id.Clone);
          Error := TJson.CreateObject;
          Error.Put('code', -32601.0);
          Error.Put('message', 'Not supported');
          Answer.Put('error', Error);
          FProcess.Send(Answer.ToText);
        finally
          Answer.Free;
        end;
        Exit;
      end;
      if not IsNumber(Id) or (Round(Id.AsNumber) <> FWaitingFor) then Exit;
      FWaitingFor := 0;
      if Message.Find('error') <> nil then
      begin
        if (FStep in [cxInitialize, cxConfig, cxServers]) then
          Fail(afNeedsUpdate, 'Codex did not accept the setup of this app; it may be too old')
        else
          ReadError(Message.Find('error'));
        Exit;
      end;
      ReadAnswer(Message.Find('result'));
    except
      on E: Exception do FailWith(E);
    end;
  finally
    Message.Free;
  end;
end;

procedure TAiCodexTurn.ReadAnswer(Answer: TJson);
var
  Params, List, Item: TJson;
  I: Integer;
  Text: string;
begin
  Params := TJson.CreateObject;
  case FStep of
    cxInitialize:
      begin
        Tell('initialized');
        FStep := cxAccount;
        Params.Put('refreshToken', False);
        Ask('account/read', Params);
      end;
    cxAccount:
      begin
        Item := Member(Answer, 'account');
        if not IsRecord(Item) then
        begin
          Params.Free;
          Fail(afSignedOut, 'Codex is not signed in');
          Exit;
        end;
        { The login may have changed since the last check. No turn is paid for by accident. }
        if not FAllowsMetered and (TextOf(Item.Find('type')) <> 'chatgpt') then
        begin
          Text := 'Codex is signed in with something that is not a ChatGPT plan';
          Params.Free;
          Fail(afMetered, Text);
          Exit;
        end;
        if FIsModels then
        begin
          FStep := cxModels;
          Params.Put('limit', 100.0);
          Params.Put('includeHidden', False);
          Ask('model/list', Params);
          Exit;
        end;
        FStep := cxConfig;
        Params.Put('includeLayers', False);
        Params.Put('cwd', FFolder);
        Ask('config/read', Params);
      end;
    cxModels:
      begin
        Params.Free;
        ReadModels(Member(Answer, 'data'));
        Finish;
      end;
    cxConfig:
      begin
        Params.Free;
        AskThread(Member(Answer, 'config'));
      end;
    cxThread:
      begin
        FThread := TextOf(Member(Member(Answer, 'thread'), 'id'));
        if (FThread = '') or
          (TextOf(Member(Member(Answer, 'activePermissionProfile'), 'id')) <> Profile) then
        begin
          Params.Free;
          Fail(afNeedsUpdate, 'Codex did not confirm that it can only read; it may be too old');
          Exit;
        end;
        FStep := cxServers;
        Params.Put('threadId', FThread);
        Params.Put('detail', 'toolsAndAuthOnly');
        Params.Put('limit', 100.0);
        Ask('mcpServerStatus/list', Params);
      end;
    cxServers:
      begin
        List := Member(Answer, 'data');
        if not IsList(List) then
        begin
          Params.Free;
          Fail(afUnsafeTools, 'Codex did not report its MCP servers; the run was stopped');
          Exit;
        end;
        for I := 0 to List.Count - 1 do
        begin
          Item := Member(List[I], 'tools');
          Text := TextOf(Member(List[I], 'runtimeStatus'));
          if ((Text <> '') and (Text <> 'disabled')) or
            ((IsRecord(Item) or IsList(Item)) and (Item.Count > 0)) then
          begin
            Params.Free;
            Fail(afUnsafeTools, 'Codex started with an MCP server attached; the run was stopped');
            Exit;
          end;
        end;
        if IsText(Member(Answer, 'nextCursor')) and (Answer.Find('nextCursor').AsString <> '') then
        begin
          Params.Put('threadId', FThread);
          Params.Put('detail', 'toolsAndAuthOnly');
          Params.Put('limit', 100.0);
          Params.Put('cursor', Answer.Find('nextCursor').AsString);
          Ask('mcpServerStatus/list', Params);
          Exit;
        end;
        Params.Free;
        AskTurn;
      end;
  else
    Params.Free;
    FTurn := TextOf(Member(Member(Answer, 'turn'), 'id'));
  end;
end;

{ Its own servers are switched off by name, and whatever else it can do with this thread. }
procedure TAiCodexTurn.AskThread(Config: TJson);
var
  Params, Settings, Servers, Table, Item, Own: TJson;
  Text: string;
  I: Integer;
begin
  Params := TJson.CreateObject;
  if FModel <> '' then
    Params.Put('model', FModel);
  Params.Put('cwd', FFolder);
  Params.Put('approvalPolicy', 'never');
  Params.Put('serviceName', 'artioffice');
  Text := BaseInstructions;
  if FIsPlain then
    Text := Text + 'Answer the request directly.'
  else
    Text := Text + 'The caller supplies the complete relevant conversation and a JSON Schema. ' +
      'Return exactly one assistant response matching that schema; the application itself ' +
      'executes document tools.';
  Params.Put('baseInstructions', Text);
  Params.Put('ephemeral', True);
  Settings := TJson.CreateObject;
  Params.Put('config', Settings);
  Settings.Put('default_permissions', Profile);
  Item := TJson.CreateObject;
  Item.Put(':minimal', 'read');
  Item.Put(FFolder, 'read');
  Table := TJson.CreateObject;
  Table.Put('filesystem', Item);
  Item := TJson.CreateObject;
  Item.Put(Profile, Table);
  Settings.Put('permissions', Item);
  Servers := TJson.CreateObject;
  Settings.Put('mcp_servers', Servers);
  Own := Member(Config, 'mcp_servers');
  if IsRecord(Own) then
    for I := 0 to Own.Count - 1 do
    begin
      Item := TJson.CreateObject;
      Item.Put('enabled', False);
      Servers.Put(Own.Keys[I], Item);
    end;
  Table := TJson.CreateObject;
  for Text in Features do
    Table.Put(Text, False);
  Settings.Put('features', Table);
  FStep := cxThread;
  Ask('thread/start', Params);
end;

procedure TAiCodexTurn.AskTurn;
var
  Params: TJson;
begin
  Params := TJson.CreateObject;
  Params.Put('threadId', FThread);
  Params.Put('input', FInput);
  FInput := nil;
  if FSchema <> nil then
    Params.Put('outputSchema', FSchema);
  FSchema := nil;
  if FEffort <> '' then
    Params.Put('effort', FEffort);
  FStep := cxTurn;
  Ask('turn/start', Params);
end;

procedure TAiCodexTurn.ReadModels(List: TJson);
var
  I: Integer;
  Name: string;
begin
  if not IsList(List) then Exit;
  for I := 0 to List.Count - 1 do
  begin
    Name := TextOf(Member(List[I], 'model'), TextOf(Member(List[I], 'id')));
    if IsModelName(Name) then
      FLines := FLines + Name + #9 +
        CutText(TextOf(Member(List[I], 'displayName'), Name).Replace(#10, ' '), 80) + #10;
  end;
  TellText(FLines);
end;

procedure TAiCodexTurn.ReadLimits(Limits: TJson);
var
  Name: string;
  Window: TJson;
begin
  for Name in ['primary', 'secondary'] do
  begin
    Window := Member(Limits, Name);
    if IsNumber(Member(Window, 'usedPercent')) and
      (Window.Find('usedPercent').AsNumber >= 100) and IsNumber(Window.Find('resetsAt')) and
      (Round(Window.Find('resetsAt').AsNumber) > FResets) then
      FResets := Round(Window.Find('resetsAt').AsNumber);
  end;
end;

procedure TAiCodexTurn.ReadError(Error: TJson);
var
  Text, Kind: string;
  Info: TJson;
begin
  Text := CutText(TextOf(Member(Error, 'message'), 'Codex reported an error'), 500);
  Info := Member(Error, 'codexErrorInfo');
  Kind := TextOf(Info);
  if IsRecord(Info) and (Info.Count > 0) then
    Kind := Info.Keys[0];
  if (Kind = 'usageLimitExceeded') or (Pos('usage limit', LowerCase(Text)) > 0) then
    Fail(afRateLimit, Text, FResets)
  else if (Kind = 'unauthorized') or (Pos('401', Text) > 0) or
    (Pos('not logged in', LowerCase(Text)) > 0) then
    Fail(afSignedOut, 'Codex is not signed in')
  else if Kind = 'serverOverloaded' then
    Fail(afOverloaded, Text)
  else if (Kind = 'httpConnectionFailed') or (Kind = 'responseStreamConnectionFailed') then
    Fail(afNetwork, Text)
  else
    Fail(afOther, Text);
end;

procedure TAiCodexTurn.ReadNotice(const Method: string; Params: TJson);
var
  Item, Flag: TJson;
  Status: string;
begin
  if Method = 'mcpServer/startupStatus/updated' then
  begin
    Status := TextOf(Member(Params, 'status'));
    if (Status = 'starting') or (Status = 'ready') then
      Fail(afUnsafeTools, 'Codex started an MCP server; the run was stopped');
  end
  else if Method = 'account/rateLimits/updated' then
    ReadLimits(Member(Params, 'rateLimits'))
  else if Method = 'error' then
  begin
    Flag := Member(Params, 'willRetry');
    if (Flag = nil) or not Flag.AsBoolean then
      ReadError(Member(Params, 'error'));
  end
  else if Method = 'item/reasoning/summaryTextDelta' then
    TellThought(TextOf(Member(Params, 'delta')))
  else if Method = 'item/completed' then
  begin
    Item := Member(Params, 'item');
    { The last message is the answer. Those before it tell what the model is about to do. }
    if TextOf(Member(Item, 'type')) = 'agentMessage' then
      FAnswer := TextOf(Item.Find('text'));
  end
  else if Method = 'turn/completed' then
    ReadTurnEnd(Member(Params, 'turn'));
end;

procedure TAiCodexTurn.ReadTurnEnd(Turn: TJson);
var
  Status, Text: string;
begin
  Status := TextOf(Member(Turn, 'status'));
  if Status = 'failed' then
  begin
    ReadError(Turn.Find('error'));
    Exit;
  end;
  if Status <> 'completed' then
  begin
    Fail(afOther, 'Codex did not complete the turn');
    Exit;
  end;
  if Trim(FAnswer) = '' then
  begin
    Fail(afOther, 'Codex returned no content ' + EmptyStreamMark);
    Exit;
  end;
  if FIsPlain then
    TellText(FAnswer)
  else
  begin
    try
      Text := ReadTurn(FAnswer, FTools, Calls, 'codex');
    except
      on E: EAiStructure do
      begin
        Calls.Clear;
        Fail(afOther, 'Codex returned an invalid structured response: ' + E.Message + ' ' +
          EmptyStreamMark);
        Exit;
      end;
    end;
    TellText(Text);
  end;
  Finish;
end;

end.
