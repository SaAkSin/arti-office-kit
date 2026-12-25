{ A turn of Claude Code, the program of Anthropic on this computer, with the login that it has.

  It is started for each turn, without a shell, in an empty folder, with all of its tools, its
  settings, servers and skills switched off. That is not taken for granted: what the program
  says about its tools before it answers must be exactly what was asked for, or it is ended at
  once. From claude-code-cli.ts of packages/ai-provider. }
unit Office.Ai.Claude;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Vcl.ExtCtrls, Vcl.LineProcess, Office.Json, Office.Ai.Types, Office.Ai.Turn;

type
  { With IsModels set, it only asks for the models: Text is then a line for each with its name, a
    tab and what people call it. Nothing goes to a model. }
  TAiClaudeTurn = class(TAiTurn)
  private
    FPath: string;
    FIsModels: Boolean;
    FProcess: TLineProcess;
    FGrace: TTimer;
    FFolder: string;
    FUserLine: string;
    FIsPlain, FInitialized, FVerified: Boolean;
    FTools: TAiTools;
    FScanner: TTurnTextScanner;
    { The answer as it comes, and as the program told it at the end of a message }
    FRaw, FWhole, FErrors: string;
    FEmitted: string;
    { So much of an answer that begins again was told already }
    FSkip: Integer;
    FStructuredBlocks, FAppBlocks, FStructuredIds, FAppIds: TStringList;
    FFailureCode, FFailureText: string;
    FRejectedUntil: Int64;
    procedure CheckTools(Event: TJson);
    procedure Deliver(Piece: string);
    procedure DeliverRest(const Whole: string);
    procedure DeliverTurn(const Answer, Reason: string);
    procedure ErrorLine(Sender: TObject; const Line: string);
    procedure GraceTick(Sender: TObject);
    function IsAppTool(Block: TJson): Boolean;
    procedure ProcessExit(Sender: TObject);
    procedure ProcessLine(Sender: TObject; const Line: string);
    procedure ReadAssistant(Event: TJson);
    procedure ReadControl(Event: TJson);
    procedure ReadModels(Answer: TJson);
    procedure ReadResult(Event: TJson);
    procedure ReadStream(Event: TJson);
    procedure ReadUser(Event: TJson);
    procedure Refuse(const Reason: string);
    procedure TakeDirect(Content: TJson);
    procedure TakeTokens(Usage: TJson);
  protected
    procedure Halt_(IsDone: Boolean); override;
  public
    { Path is the program that a check has found. }
    constructor Create(AOwner: TComponent; const Path: string); reintroduce;
    destructor Destroy; override;
    procedure Start(Request: TAiRequest); override;
    property IsModels: Boolean read FIsModels write FIsModels;
  end;

{ What it is started with }
procedure ClaudeParameters(Request: TAiRequest; Parameters: TStrings);
{ The failure that the program has told. Code is its own word, Status that of the server. }
function ClaudeFailure(const Code: string; Status: Integer; const Text: string;
  ResetsAt: Int64): EAiFailure;
{ The program has ended without an answer. Its words are only looked at. }
function ClaudeExitFailure(Code: Integer; const Errors: string): EAiFailure;
{ The input of a tool that was called without the form that was asked for. Lists and the like that
  came as texts are read. Changes Input }
procedure MendDirectInput(Tool: TAiTool; var Input: TJson);

implementation

uses
  Office.Ai.Programs;

const
  IdleTime = 180000;

procedure ClaudeParameters(Request: TAiRequest; Parameters: TStrings);
var
  Schema: TJson;
  Name: string;
begin
  { "--tools=" and not "--tools" and '': TProcess of Free Pascal ends the list of parameters at an
    empty one, and all that follows would be lost, the restrictions too. }
  for Name in ['-p', '--input-format', 'stream-json', '--output-format', 'stream-json', '--verbose',
    '--include-partial-messages', '--tools=', '--restricted', '--strict-mcp-config',
    '--setting-sources=', '--disable-slash-commands', '--no-session-persistence'] do
    Parameters.Add(Name);
  if Request = nil then Exit;
  Name := Trim(Request.Model);
  if Name <> '' then
  begin
    if not IsModelName(Name) then
      raise EAiFailure.Create(afOther, 'Invalid Claude Code model name');
    Parameters.Add('--model');
    Parameters.Add(Name);
  end;
  if IsEffort(Request.Effort) then
  begin
    Parameters.Add('--effort');
    Parameters.Add(Request.Effort);
  end;
  if Request.IsPlain then Exit;
  Schema := TurnSchema(Request.Tools);
  try
    Parameters.Add('--json-schema');
    Parameters.Add(Schema.ToText);
  finally
    Schema.Free;
  end;
end;

function HasAny(const Text: string; const Words: array of string): Boolean;
var
  Word_, Lower: string;
begin
  Lower := LowerCase(Text);
  for Word_ in Words do
    if Pos(Word_, Lower) > 0 then Exit(True);
  Result := False;
end;

function IsSignedOutText(const Text: string): Boolean;
begin
  Result := HasAny(Text, ['not logged in', 'please run /login', 'invalid api key',
    'authentication']);
end;

function ClaudeFailure(const Code: string; Status: Integer; const Text: string;
  ResetsAt: Int64): EAiFailure;
var
  Kind: TAiFailureKind;
  Message: string;
begin
  Message := Trim(Text);
  if Message = '' then
    Message := 'Claude Code reported an error';
  Kind := afOther;
  if (Code = 'authentication_failed') or (Status = 401) then
    Kind := afSignedOut
  else if (Code = 'rate_limit') or (Status = 429) then
    Kind := afRateLimit
  else if (Code = 'overloaded') or (Status = 529) or (Status = 503) then
    Kind := afOverloaded
  else if HasAny(Message, ['connection error', 'unable to connect', 'econnre', 'enotfound',
    'network error', 'fetch failed']) then
    Kind := afNetwork
  else if HasAny(Message, ['timed out', 'timeout']) then
    Kind := afTimeout
  else if ((Code = '') or (Code = 'unknown')) and IsSignedOutText(Message) then
    Kind := afSignedOut;
  if Kind <> afRateLimit then
    ResetsAt := 0;
  Result := EAiFailure.Create(Kind, Message, ResetsAt);
end;

function ClaudeExitFailure(Code: Integer; const Errors: string): EAiFailure;
begin
  if HasAny(Errors, ['unknown option', 'unknown argument', 'unrecognized option']) then
    Result := EAiFailure.Create(afNeedsUpdate,
      'Claude Code is too old for this app: it does not know an option it is started with')
  else if IsSignedOutText(Errors) then
    Result := EAiFailure.Create(afSignedOut, 'Claude Code is not signed in')
  else
    Result := EAiFailure.Create(afOther, Format('Claude Code exited (%d) before answering', [Code]));
end;

procedure MendDirectInput(Tool: TAiTool; var Input: TJson);
var
  Fields, Kind, Value: TJson;
  I, J: Integer;
  Name, Problem: string;

  function Allows(const Wanted: string): Boolean;
  var
    K: Integer;
  begin
    if IsText(Kind) then Exit(Kind.AsString = Wanted);
    Result := False;
    if IsList(Kind) then
      for K := 0 to Kind.Count - 1 do
        if TextOf(Kind[K]) = Wanted then
          Result := True;
  end;

begin
  if not IsRecord(Input) then
  begin
    Input.Free;
    Input := TJson.CreateObject;
    Exit;
  end;
  if (Input.Count = 1) and (Input.Keys[0] = 'inputJson') and IsText(Input[0]) then
  begin
    Value := ParseToolInput(Input[0].AsString, Problem);
    Input.Free;
    Input := Value;
    Exit;
  end;
  if Tool = nil then Exit;
  Fields := Member(Tool.Schema, 'properties');
  if not IsRecord(Fields) then Exit;
  for I := 0 to Fields.Count - 1 do
  begin
    Name := Fields.Keys[I];
    J := Input.IndexOfKey(Name);
    if (J < 0) or not IsText(Input[J]) then Continue;
    Kind := Member(Fields[I], 'type');
    if Allows('string') then Continue;
    Value := ParseAll(Input[J].AsString);
    if Value = nil then Continue;
    if Allows('array') and IsList(Value) or Allows('object') and IsRecord(Value) or
      Allows('boolean') and (Value.Kind = jkBoolean) then
      Input.Put(Name, Value)
    else
      Value.Free;
  end;
end;

{ TAiClaudeTurn }

constructor TAiClaudeTurn.Create(AOwner: TComponent; const Path: string);
begin
  inherited Create(AOwner);
  FPath := Path;
  FScanner := TTurnTextScanner.Create;
  FStructuredBlocks := TStringList.Create;
  FAppBlocks := TStringList.Create;
  FStructuredIds := TStringList.Create;
  FAppIds := TStringList.Create;
  FTools := TAiTools.Create(True);
end;

destructor TAiClaudeTurn.Destroy;
begin
  inherited Destroy;
  RemoveWorkFolder(FFolder);
  FScanner.Free;
  FStructuredBlocks.Free;
  FAppBlocks.Free;
  FStructuredIds.Free;
  FAppIds.Free;
  FTools.Free;
end;

procedure TAiClaudeTurn.Start(Request: TAiRequest);
var
  First, Inner, List, Message: TJson;
  Instructions: string;
  I: Integer;

  procedure Say(const Text: string);
  begin
    if Trim(Text) <> '' then
      List.Add(TJson.CreateString(Text));
  end;

begin
  try
    FProcess := TLineProcess.Create(Self);
    FProcess.OnLine := ProcessLine;
    FProcess.OnErrorLine := ErrorLine;
    FProcess.OnExit := ProcessExit;
    FFolder := MakeWorkFolder('arti-office-claude');
    PrepareProgram(FProcess, FPath, FFolder);
    { A turn has no use for them, and an update could be cut off with it. }
    FProcess.Environment.Add('DISABLE_AUTOUPDATER=1');
    FProcess.Environment.Add('DISABLE_TELEMETRY=1');
    ClaudeParameters(Request, FProcess.Parameters);
    First := TJson.CreateObject;
    try
      First.Put('type', 'control_request');
      First.Put('request_id', 'initialize');
      Inner := TJson.CreateObject;
      First.Put('request', Inner);
      Inner.Put('subtype', 'initialize');
      List := TJson.CreateArray;
      Inner.Put('systemPrompt', List);
      if FIsModels then
        Say(NoToolsInstructions)
      else
      begin
        FIsPlain := Request.IsPlain;
        Instructions := StructuredInstructions;
        if FIsPlain then
          Instructions := PlainInstructions;
        Say(Request.System);
        Say(Instructions);
        if Request.Tools <> nil then
          for I := 0 to Request.Tools.Count - 1 do
            FTools.AddTool(Request.Tools[I].Name, '', Request.Tools[I].Schema.ToText);
        Message := TJson.CreateObject;
        try
          Message.Put('type', 'user');
          Inner := TJson.CreateObject;
          Message.Put('message', Inner);
          Inner.Put('role', 'user');
          if FIsPlain then
            Inner.Put('content', PlainContent(Request))
          else
            Inner.Put('content', TurnContent(Request));
          FUserLine := Message.ToText;
        finally
          Message.Free;
        end;
      end;
      if FIsModels then
        Watch(15000)
      else
        Watch(IdleTime);
      try
        StartProgram(FProcess);
      except
        on Exception do
          raise EAiFailure.Create(afNotInstalled, 'Claude Code could not be started');
      end;
      FProcess.Send(First.ToText);
    finally
      First.Free;
    end;
  except
    on E: Exception do FailWith(E);
  end;
end;

procedure TAiClaudeTurn.Halt_(IsDone: Boolean);
begin
  if FProcess = nil then Exit;
  if not FProcess.Running then
    RemoveWorkFolder(FFolder)
  else if IsDone then
  begin
    { It leaves by itself when nothing more comes. If not, it is ended. }
    FProcess.CloseInput;
    FGrace := TTimer.Create(Self);
    FGrace.Interval := 5000;
    FGrace.OnTimer := GraceTick;
  end
  else
    FProcess.Stop;
end;

procedure TAiClaudeTurn.GraceTick(Sender: TObject);
begin
  FGrace.Enabled := False;
  if FProcess.Running then
    FProcess.Stop;
end;

procedure TAiClaudeTurn.Refuse(const Reason: string);
begin
  Fail(afUnsafeTools, Reason + '; the run was stopped');
end;

procedure TAiClaudeTurn.ErrorLine(Sender: TObject; const Line: string);
begin
  if Length(FErrors) < 4000 then
    FErrors := FErrors + Line + #10;
end;

procedure TAiClaudeTurn.ProcessExit(Sender: TObject);
var
  E: EAiFailure;
begin
  RemoveWorkFolder(FFolder);
  if IsDone then Exit;
  if FFailureCode <> '' then
    E := ClaudeFailure(FFailureCode, 0, FFailureText, FRejectedUntil)
  else
    E := ClaudeExitFailure(FProcess.ExitCode, FErrors);
  try
    FailWith(E);
  finally
    E.Free;
  end;
end;

procedure TAiClaudeTurn.ProcessLine(Sender: TObject; const Line: string);
var
  Event, Info: TJson;
  Kind: string;
begin
  if IsDone then Exit;
  Touch;
  Event := ParseAll(Line);
  if Event = nil then Exit;
  try
    try
      Kind := TextOf(Member(Event, 'type'));
      if FIsModels then
      begin
        if Kind = 'control_response' then
          ReadControl(Event)
        else if (Kind = 'control_request') or (Kind = 'stream_event') or (Kind = 'assistant') or
          (Kind = 'user') or (Kind = 'result') then
          Fail(afOther, 'Claude Code did more than list its models; it was stopped');
        Exit;
      end;
      if (Kind = 'control_response') or (Kind = 'control_request') then
        ReadControl(Event)
      else if (Kind = 'system') and (TextOf(Member(Event, 'subtype')) = 'init') then
        CheckTools(Event)
      else if Kind = 'rate_limit_event' then
      begin
        Info := Member(Event, 'rate_limit_info');
        FRejectedUntil := 0;
        if (TextOf(Member(Info, 'status')) = 'rejected') and IsNumber(Member(Info, 'resetsAt')) then
          FRejectedUntil := Round(Info.Find('resetsAt').AsNumber);
      end
      else if Kind = 'stream_event' then
        ReadStream(Member(Event, 'event'))
      else if Kind = 'assistant' then
        ReadAssistant(Event)
      else if Kind = 'user' then
        ReadUser(Event)
      else if Kind = 'result' then
        ReadResult(Event);
    except
      on E: Exception do FailWith(E);
    end;
  finally
    Event.Free;
  end;
end;

procedure TAiClaudeTurn.ReadControl(Event: TJson);
var
  Answer, Response: TJson;
  Subtype: string;
begin
  if TextOf(Event.Find('type')) = 'control_response' then
  begin
    Response := Event.Find('response');
    if (TextOf(Member(Response, 'request_id')) <> 'initialize') or FInitialized then Exit;
    if FIsModels then
    begin
      if TextOf(Member(Response, 'subtype')) = 'success' then
        ReadModels(Member(Response, 'response'));
      Finish;
      Exit;
    end;
    if TextOf(Member(Response, 'subtype')) <> 'success' then
    begin
      Fail(afNeedsUpdate, 'Claude Code did not accept the setup request of this app; it may be too old');
      Exit;
    end;
    { Only now the conversation leaves the program: the instructions are in place. }
    FInitialized := True;
    FProcess.Send(FUserLine);
    FUserLine := '';
    Exit;
  end;
  Subtype := TextOf(Member(Event.Find('request'), 'subtype'));
  if Subtype = 'can_use_tool' then
  begin
    Refuse('Claude Code asked for permission to use a tool');
    Exit;
  end;
  Answer := TJson.CreateObject;
  try
    Answer.Put('type', 'control_response');
    Response := TJson.CreateObject;
    Answer.Put('response', Response);
    Response.Put('subtype', 'error');
    Response.Put('request_id', TextOf(Event.Find('request_id')));
    Response.Put('error', 'Unsupported request');
    FProcess.Send(Answer.ToText);
  finally
    Answer.Free;
  end;
end;

procedure TAiClaudeTurn.ReadModels(Answer: TJson);
var
  List, Item: TJson;
  Name, Shown, Lines: string;
  I: Integer;
begin
  List := Member(Answer, 'models');
  if not IsList(List) then Exit;
  Lines := '';
  for I := 0 to List.Count - 1 do
  begin
    Item := List[I];
    Name := Trim(TextOf(Member(Item, 'value')));
    if not IsModelName(Name) or (Name = 'default') then Continue;
    Shown := Trim(TextOf(Member(Item, 'displayName'), Name));
    Lines := Lines + Name + #9 + CutText(Shown.Replace(#10, ' '), 80) + #10;
  end;
  TellText(Lines);
end;

procedure TAiClaudeTurn.CheckTools(Event: TJson);
var
  List, Servers: TJson;
  Wanted: Integer;
begin
  List := Event.Find('tools');
  if not IsList(List) then
  begin
    Refuse('Claude Code did not report its tool list');
    Exit;
  end;
  Wanted := 1;
  if FIsPlain then
    Wanted := 0;
  if (List.Count <> Wanted) or (Wanted = 1) and (TextOf(List[0]) <> StructuredOutputTool) then
  begin
    Refuse(Format('Claude Code started with %d tool(s) available that were not asked for',
      [List.Count]));
    Exit;
  end;
  Servers := Event.Find('mcp_servers');
  if (Servers <> nil) and (Servers.Kind <> jkNull) and
    (not IsList(Servers) or (Servers.Count > 0)) then
  begin
    Refuse('Claude Code started with an MCP server attached');
    Exit;
  end;
  FVerified := True;
end;

procedure TAiClaudeTurn.Deliver(Piece: string);
var
  Count: Integer;
begin
  if FSkip > 0 then
  begin
    Count := FSkip;
    if Count > Length(Piece) then
      Count := Length(Piece);
    Dec(FSkip, Count);
    Delete(Piece, 1, Count);
  end;
  if Piece = '' then Exit;
  FEmitted := FEmitted + Piece;
  TellText(Piece);
end;

procedure TAiClaudeTurn.DeliverRest(const Whole: string);
begin
  if (Length(Whole) > Length(FEmitted)) and
    (Copy(Whole, 1, Length(FEmitted)) = FEmitted) then
  begin
    FSkip := 0;
    Deliver(Copy(Whole, Length(FEmitted) + 1, MaxInt));
  end;
end;

function IsToolBlock(Block: TJson): Boolean;
var
  Kind: string;
begin
  Kind := TextOf(Member(Block, 'type'));
  Result := (Pos('tool_use', Kind) > 0) or (Pos('tool_result', Kind) > 0);
end;

function IsStructured(Block: TJson): Boolean;
begin
  Result := (TextOf(Member(Block, 'type')) = 'tool_use') and
    (TextOf(Member(Block, 'name')) = StructuredOutputTool);
end;

function TAiClaudeTurn.IsAppTool(Block: TJson): Boolean;
begin
  Result := not FIsPlain and (TextOf(Member(Block, 'type')) = 'tool_use') and
    (FTools.Find(TextOf(Member(Block, 'name'))) <> nil);
end;

procedure TAiClaudeTurn.ReadStream(Event: TJson);
var
  Kind, Index: string;
  Block, Delta: TJson;
begin
  if not FVerified then
  begin
    Refuse('Claude Code started answering before it reported its tool list');
    Exit;
  end;
  Kind := TextOf(Member(Event, 'type'));
  Index := '';
  if IsNumber(Member(Event, 'index')) then
    Index := IntToStr(Round(Event.Find('index').AsNumber));
  if Kind = 'content_block_start' then
  begin
    Block := Event.Find('content_block');
    if not FIsPlain and IsStructured(Block) then
    begin
      FStructuredBlocks.Add(Index);
      FStructuredIds.Add(TextOf(Member(Block, 'id')));
    end
    else if IsAppTool(Block) then
    begin
      FAppBlocks.Add(Index);
      FAppIds.Add(TextOf(Member(Block, 'id')));
    end
    else if IsToolBlock(Block) then
      Refuse('Claude Code started to call a tool');
  end
  else if Kind = 'message_start' then
  begin
    FStructuredBlocks.Clear;
    FAppBlocks.Clear;
    if FRaw <> '' then
    begin
      { The answer comes again, after a request that failed. What was told already is skipped. }
      FRaw := '';
      FWhole := '';
      FSkip := Length(FEmitted);
      FScanner.Free;
      FScanner := TTurnTextScanner.Create;
    end;
  end
  else if Kind = 'content_block_delta' then
  begin
    Delta := Event.Find('delta');
    Kind := TextOf(Member(Delta, 'type'));
    if Kind = 'text_delta' then
    begin
      { Words next to the form are not the answer. }
      if FIsPlain then
      begin
        FRaw := FRaw + TextOf(Delta.Find('text'));
        Deliver(TextOf(Delta.Find('text')));
      end;
    end
    else if Kind = 'thinking_delta' then
      TellThought(TextOf(Delta.Find('thinking')))
    else if Kind = 'input_json_delta' then
    begin
      if FAppBlocks.IndexOf(Index) >= 0 then Exit;
      if FStructuredBlocks.IndexOf(Index) < 0 then
      begin
        Refuse('Claude Code started to call a tool');
        Exit;
      end;
      FRaw := FRaw + TextOf(Delta.Find('partial_json'));
      Deliver(FScanner.Push(TextOf(Delta.Find('partial_json'))));
    end;
  end;
end;

function ContentText(Content: TJson): string;
var
  I: Integer;
begin
  Result := '';
  if IsList(Content) then
    for I := 0 to Content.Count - 1 do
      if TextOf(Member(Content[I], 'type')) = 'text' then
        Result := Result + TextOf(Member(Content[I], 'text'));
end;

procedure TAiClaudeTurn.ReadAssistant(Event: TJson);
var
  Content, Block: TJson;
  I: Integer;
  IsAnswered, IsDirect: Boolean;
begin
  Content := Member(Event.Find('message'), 'content');
  if IsText(Event.Find('error')) then
  begin
    FFailureCode := Event.Find('error').AsString;
    FFailureText := ContentText(Content);
    Exit;
  end;
  if not FVerified then
  begin
    Refuse('Claude Code answered before it reported its tool list');
    Exit;
  end;
  if not IsList(Content) then Exit;
  IsAnswered := False;
  IsDirect := False;
  for I := 0 to Content.Count - 1 do
  begin
    Block := Content[I];
    if not FIsPlain and IsStructured(Block) then
    begin
      IsAnswered := True;
      FStructuredIds.Add(TextOf(Block.Find('id')));
      if IsRecord(Block.Find('input')) then
        FWhole := Block.Find('input').ToText;
    end
    else if IsAppTool(Block) then
    begin
      IsDirect := True;
      FAppIds.Add(TextOf(Block.Find('id')));
    end
    else if IsToolBlock(Block) then
    begin
      Refuse('Claude Code called a tool');
      Exit;
    end;
  end;
  if FIsPlain then
    FWhole := FWhole + ContentText(Content);
  if IsDirect and not IsAnswered then
  begin
    TakeTokens(Member(Event.Find('message'), 'usage'));
    TakeDirect(Content);
  end;
end;

{ The model has called tools of the app as if they were its own. The program does not have them and
  would say so. They are taken as they were meant, before it does. }
procedure TAiClaudeTurn.TakeDirect(Content: TJson);
var
  Call: TAiCall;
  I: Integer;
begin
  DeliverRest(Trim(ContentText(Content)));
  for I := 0 to Content.Count - 1 do
    if IsAppTool(Content[I]) then
    begin
      Call := TAiCall.Create(NewAiId('claude'), TextOf(Content[I].Find('name')));
      Calls.Add(Call);
      if Content[I].Find('input') <> nil then
      begin
        Call.Input.Free;
        Call.Input := Content[I].Find('input').Clone;
        MendDirectInput(FTools.Find(Call.Name), Call.Input);
      end;
    end;
  Finish;
  FProcess.Stop;
end;

{ The only results that may come: that of the form, and the error for a tool of the app }
procedure TAiClaudeTurn.ReadUser(Event: TJson);
var
  Content, Block, IsError: TJson;
  Id: string;
  I: Integer;
begin
  Content := Member(Event.Find('message'), 'content');
  if not IsList(Content) then Exit;
  for I := 0 to Content.Count - 1 do
  begin
    Block := Content[I];
    if not IsToolBlock(Block) then Continue;
    Id := TextOf(Member(Block, 'tool_use_id'));
    IsError := Member(Block, 'is_error');
    if FIsPlain or (TextOf(Block.Find('type')) <> 'tool_result') or (Id = '') or
      (FStructuredIds.IndexOf(Id) < 0) and
      ((FAppIds.IndexOf(Id) < 0) or (IsError = nil) or not IsError.AsBoolean) then
    begin
      Refuse('Claude Code ran a tool');
      Exit;
    end;
  end;
end;

procedure TAiClaudeTurn.TakeTokens(Usage: TJson);
var
  Name: string;
  Input: Int64;
begin
  if not IsRecord(Usage) then Exit;
  Input := 0;
  for Name in ['input_tokens', 'cache_creation_input_tokens', 'cache_read_input_tokens'] do
    if IsNumber(Usage.Find(Name)) then
      Inc(Input, Round(Usage.Find(Name).AsNumber));
  if IsNumber(Usage.Find('output_tokens')) then
    SetTokens(Input, Round(Usage.Find('output_tokens').AsNumber));
end;

procedure TAiClaudeTurn.ReadResult(Event: TJson);
var
  Text, Reason, Answer, Subtype: string;
  Output, Item: TJson;
  Status, I: Integer;
  E: EAiFailure;
begin
  Text := TextOf(Event.Find('result'));
  Subtype := TextOf(Event.Find('subtype'));
  Item := Event.Find('is_error');
  if (Item <> nil) and Item.AsBoolean or (Subtype <> 'success') then
  begin
    if Text = '' then
      Text := FFailureText;
    if (Text = '') and IsList(Event.Find('errors')) then
      for I := 0 to Event.Find('errors').Count - 1 do
        Text := Text + TextOf(Event.Find('errors')[I]) + ' ';
    Status := 0;
    if IsNumber(Event.Find('api_error_status')) then
      Status := Round(Event.Find('api_error_status').AsNumber);
    E := ClaudeFailure(FFailureCode, Status, Text, FRejectedUntil);
    try
      FailWith(E);
    finally
      E.Free;
    end;
    Exit;
  end;
  if not FVerified then
  begin
    Refuse('Claude Code answered before it reported its tool list');
    Exit;
  end;
  Reason := TextOf(Event.Find('stop_reason'));
  TakeTokens(Event.Find('usage'));
  Answer := FRaw;
  if Answer = '' then
    Answer := FWhole;
  if FIsPlain then
  begin
    if Answer = '' then
      Answer := Text;
    DeliverRest(Answer);
    if Self.Text = '' then
    begin
      Fail(afOther, 'Claude Code returned no content ' + EmptyStreamMark);
      Exit;
    end;
  end
  else
  begin
    Output := Event.Find('structured_output');
    if IsRecord(Output) then
    begin
      Answer := Output.ToText;
      if Reason = 'tool_use' then
        Reason := 'end_turn';
    end;
    DeliverTurn(Answer, Reason);
    if IsDone then Exit;
  end;
  SetStopReason(Reason);
  Finish;
end;

procedure TAiClaudeTurn.DeliverTurn(const Answer, Reason: string);
var
  Scanner: TTurnTextScanner;
  Text, Name: string;
  I, Last: Integer;
  Call: TAiCall;
begin
  try
    DeliverRest(ReadTurn(Answer, FTools, Calls, 'claude'));
    Exit;
  except
    on E: EAiStructure do
      Text := E.Message;
  end;
  Calls.Clear;
  Scanner := TTurnTextScanner.Create;
  try
    if Reason = 'max_tokens' then
    begin
      Name := Scanner.Push(Answer);
      if Scanner.Started then
      begin
        { Cut off by the limit. What there is stands, and a call that was begun is told as such. }
        DeliverRest(Name);
        if not Scanner.Complete then Exit;
        Last := 0;
        repeat
          I := Pos('"name"', Answer, Last + 1);
          if I > 0 then
            Last := I;
        until I = 0;
        Name := '';
        if Last > 0 then
        begin
          I := Pos('"', Answer, Last + 6);
          if I > 0 then
            Name := Copy(Answer, I + 1, Pos('"', Answer, I + 1) - I - 1);
        end;
        if FTools.Find(Name) = nil then
          raise EAiFailure.Create(afOther, 'Claude Code reached the output limit before its tool ' +
            'calls were complete. Ask for the output in several smaller parts.');
        Call := TAiCall.Create(NewAiId('claude'), Name);
        Call.Truncated := True;
        Calls.Add(Call);
        Exit;
      end;
    end;
  finally
    Scanner.Free;
  end;
  if FEmitted <> '' then
    raise EAiFailure.Create(afOther, 'Claude Code returned a structured response that broke off ' +
      ArgumentsDropMark + ': ' + Text);
  raise EAiFailure.Create(afOther, 'Claude Code returned an invalid structured response: ' + Text +
    ' ' + EmptyStreamMark);
end;

end.
