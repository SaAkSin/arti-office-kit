{ Turns with a key of the user: Anthropic, Google, OpenAI, and all that understand the "chat
  completions" of OpenAI. They cost money for each request, so they are only asked when the user
  has chosen them. From packages/ai-provider/src/protocols and registry.ts. }
unit Office.Ai.Keys;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Json, Office.Ai.Types, Office.Ai.Http;

type
  TAiPreset = record
    Id, Title: string;
    Kind: TAiProvider;
    TakesImages: Boolean;
    BaseUrl, Model, Models: string;
  end;

  { Common to them: where it goes, and with which key }
  TAiKeyTurn = class(TAiHttpTurn)
  private
    FBaseUrl, FKey: string;
    FHasEnded, FTakesImages: Boolean;
    FInput, FOutput: Int64;
    function ImagesOf(Message: TAiMessage): TAiImages;
    procedure EndWithCalls(IsCut: Boolean);
    procedure ServerFailed(Error: TJson);
    procedure TakeCount(Value: TJson; var Count: Int64);
  protected
    procedure HandleEnd; override;
    function Body(Request: TAiRequest): TJson; virtual; abstract;
    function Address(Request: TAiRequest): string; virtual; abstract;
    procedure AddKey(Headers: TStrings); virtual;
  public
    procedure Start(Request: TAiRequest); override;
    function CanRepeat: Boolean; override;
    property BaseUrl: string read FBaseUrl write FBaseUrl;
    property Key: string read FKey write FKey;
    property TakesImages: Boolean read FTakesImages write FTakesImages;
  end;

  TAiAnthropicTurn = class(TAiKeyTurn)
  private
    { The input of the call that comes, and whether it was closed }
    FJson: string;
    FIsOpen: Boolean;
    FReason: string;
  protected
    function Body(Request: TAiRequest): TJson; override;
    function Address(Request: TAiRequest): string; override;
    procedure AddKey(Headers: TStrings); override;
    procedure HandleEvent(Event: TJson); override;
  end;

  TAiGeminiTurn = class(TAiKeyTurn)
  private
    FReason: string;
  protected
    function Body(Request: TAiRequest): TJson; override;
    function Address(Request: TAiRequest): string; override;
    procedure AddKey(Headers: TStrings); override;
    procedure HandleEvent(Event: TJson); override;
    procedure HandleEnd; override;
  end;

  { The "responses" of OpenAI, for its newer models }
  TAiResponsesTurn = class(TAiKeyTurn)
  private
    FReasoning: string;
  protected
    function Body(Request: TAiRequest): TJson; override;
    function Address(Request: TAiRequest): string; override;
    procedure HandleEvent(Event: TJson); override;
  end;

  TAiChatTurn = class(TAiKeyTurn)
  private
    FArguments: TStringList;
    FReason: string;
    FIsOpenAi: Boolean;
  protected
    function Body(Request: TAiRequest): TJson; override;
    function Address(Request: TAiRequest): string; override;
    procedure HandleEvent(Event: TJson); override;
    procedure HandleDone; override;
    procedure HandleEnd; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { OpenAI itself has another name for the limit. }
    property IsOpenAi: Boolean read FIsOpenAi write FIsOpenAi;
  end;

const
  AiPresets: array[0..27] of TAiPreset = (
    (Id: 'anthropic'; Title: 'Claude'; Kind: apAnthropic; TakesImages: True;
      BaseUrl: 'https://api.anthropic.com';
      Model: 'claude-sonnet-5-5';
      Models: 'claude-opus-5-6 claude-sonnet-5-6 claude-opus-5-5 claude-sonnet-5-5 claude-fable-5-2 ' +
      'claude-haiku-5-5 claude-fable-5-1 claude-sonnet-5 claude-opus-5 claude-fable-5 ' +
      'claude-sonnet-4-6'),
    (Id: 'gemini'; Title: 'Gemini'; Kind: apGemini; TakesImages: True;
      BaseUrl: 'https://generativelanguage.googleapis.com/v1beta';
      Model: 'gemini-3.8-flash';
      Models: 'gemini-3.8-flash gemini-4-argon gemini-3.1-pro-preview gemini-3.6-flash ' +
      'gemini-3.5-flash-lite gemini-3.1-flash-lite'),
    (Id: 'deepseek'; Title: 'DeepSeek'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.deepseek.com/v1';
      Model: 'deepseek-v4-pro';
      Models: 'deepseek-v4-pro deep-seek-v4.1-flash'),
    (Id: 'openai'; Title: 'OpenAI'; Kind: apOpenAi; TakesImages: True;
      BaseUrl: 'https://api.openai.com/v1';
      Model: 'gpt-6.1-terra';
      Models: 'gpt-6.1-terra gpt-6.1-sol gpt-6-astra gpt-6-sol gpt-6-luna gpt-5.6-sol gpt-5.6-terra ' +
      'gpt-5.6-luna gpt-5.5 gpt-5.4 gpt-5.4-mini'),
    (Id: 'kimi'; Title: 'Kimi'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.moonshot.ai/v1';
      Model: 'kimi-k3.1-pro';
      Models: 'kimi-k3.1-pro kimi-k3'),
    (Id: 'glm'; Title: 'GLM'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://open.bigmodel.cn/api/paas/v4';
      Model: 'glm-5.3';
      Models: 'glm-5.3 glm-5.3-flash glm-5.2'),
    (Id: 'qwen'; Title: 'Qwen'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1';
      Model: 'qwen3.8-max';
      Models: 'qwen3.8-max qwen3.8-flash qwen3.7-plus qwen3.7-flash'),
    (Id: 'doubao'; Title: 'Doubao'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://ark.cn-beijing.volces.com/api/v3';
      Model: 'doubao-seed-2-1-pro-260628';
      Models: 'doubao-seed-2-1-pro-260628 doubao-seed-2-1-turbo-260628'),
    (Id: 'mimo'; Title: 'MiMo'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.xiaomimimo.com/v1';
      Model: 'mimo-v2.6-pro';
      Models: 'mimo-v2.6-pro mimo-v2.6-flash'),
    (Id: 'hunyuan'; Title: 'Hunyuan'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://tokenhub.tencentcloudmaas.com/v1';
      Model: 'hy4-preview';
      Models: 'hy4-preview hy3'),
    (Id: 'ling'; Title: 'Ling'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.ant-ling.com/v1';
      Model: 'Ling-3.0-flash';
      Models: 'Ling-3.0-flash Ling-3.0-flash-VL Ling-3.0-tiny Ling-2.6-1T Ring-2.6-1T ' +
      'Ling-2.6-flash'),
    (Id: 'spark'; Title: 'Spark'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://maas-api.cn-huabei-1.xf-yun.com/v2';
      Model: 'spark-x2.5';
      Models: 'spark-x2.5'),
    (Id: 'longcat'; Title: 'LongCat'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.longcat.chat/openai/v1';
      Model: 'LongCat-2.0';
      Models: 'LongCat-2.5-Preview LongCat-2.0'),
    (Id: 'minimax'; Title: 'MiniMax'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.minimax.io/v1';
      Model: 'MiniMax-M3';
      Models: 'MiniMax-M3 MiniMax-M2.7'),
    (Id: 'xai'; Title: 'Grok'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.x.ai/v1';
      Model: 'grok-4.6';
      Models: 'grok-4.7 grok-4.6 grok-4.5'),
    (Id: 'mistral'; Title: 'Mistral'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://api.mistral.ai/v1';
      Model: 'mistral-medium-latest';
      Models: 'mistral-medium-latest mistral-large-latest mistral-small-latest'),
    (Id: 'upstage'; Title: 'Upstage Solar'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://api.upstage.ai/v1';
      Model: 'solar-pro4';
      Models: 'solar-pro4 solar-pro3 solar-mini-4-5 solar-mini4'),
    (Id: 'exaone'; Title: 'EXAONE'; Kind: apCompatible; TakesImages: False;
      BaseUrl: 'https://api.exaone.ai/v1';
      Model: 'k-exaone_v2.5';
      Models: 'k-exaone_v2.5'),
    (Id: 'openrouter'; Title: 'OpenRouter'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://openrouter.ai/api/v1';
      Model: 'openrouter/auto';
      Models: 'openrouter/auto anthropic/claude-opus-5.5 anthropic/claude-fable-5.2 ' +
      'anthropic/claude-sonnet-5 openai/gpt-6-astra openai/gpt-6-sol openai/gpt-6-luna ' +
      'openai/gpt-5.6-sol moonshotai/kimi-k3.1-pro moonshotai/kimi-k3'),
    (Id: 'requesty'; Title: 'Requesty'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://router.requesty.ai/v1';
      Model: 'claude-sonnet-5';
      Models: 'claude-sonnet-5 claude-opus-5-5 claude-opus-4-8 gpt-6-sol gpt-6-luna gpt-5.6-sol ' +
      'gpt-5.6-terra gemini-3.7-flash deepseek-v4-pro kimi-k3'),
    (Id: 'opper'; Title: 'Opper'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.opper.ai/v3/compat';
      Model: 'claude-sonnet-4-6';
      Models: 'claude-sonnet-4-6 claude-opus-5 gpt-5.5 gpt-5.4-mini gemini-3.8-flash ' +
      'deepseek-v4-pro kimi-k3 mistral-large-2512'),
    (Id: 'cheaperinference'; Title: 'Cheaper Inference'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.cheaperinference.com/v1';
      Model: 'gpt-5.4-mini';
      Models: 'gpt-5.4-mini gpt-5.4 claude-sonnet-5 gemini-3.1-pro'),
    (Id: 'atlascloud'; Title: 'Atlas Cloud'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.atlascloud.ai/v1';
      Model: 'deepseek-ai/deepseek-v4-pro';
      Models: 'deepseek-ai/deepseek-v4-pro deepseek-ai/deepseek-v4-flash moonshotai/kimi-k3 ' +
      'moonshotai/kimi-k2.6 zai-org/glm-5.3 zai-org/glm-5.3-flash qwen/qwen3.8-max ' +
      'qwen/qwen3.5-flash minimaxai/minimax-m3 minimaxai/minimax-m2.5'),
    (Id: 'runcrate'; Title: 'Runcrate'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.runcrate.ai/v1';
      Model: 'deepseek-ai/DeepSeek-V4.1-Flash';
      Models: 'deepseek-ai/DeepSeek-V4.1-Flash deepseek-ai/DeepSeek-V4.1-Flash-1017 zai-org/GLM-5.3 ' +
      'zai-org/GLM-5.3-Flash moonshotai/Kimi-K2.6 Qwen/Qwen3.8-Flash openai/gpt-oss-120b'),
    (Id: 'cloudgpu'; Title: 'CloudGPU'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://cloudgpu.app/v1';
      Model: 'deepseek-v4.1-flash';
      Models: 'deepseek-v4.1-flash deepseek-v4-pro glm-5.3-flash kimi-k2.6 minimax-m3'),
    (Id: 'siliconflow'; Title: 'SiliconFlow'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.siliconflow.cn/v1';
      Model: 'deepseek-ai/DeepSeek-V4-Pro';
      Models: 'deepseek-ai/DeepSeek-V4.1-Flash deepseek-ai/DeepSeek-V4-Pro deepseek- ' +
      'ai/DeepSeek-V3.2 zai-org/GLM-5.3 zai-org/GLM-5.3-Flash moonshotai/Kimi-K2.7-Code ' +
      'Qwen/Qwen3.8-27B'),
    (Id: 'ppio'; Title: 'PPIO'; Kind: apCompatible; TakesImages: True;
      BaseUrl: 'https://api.ppio.com/openai/v1';
      Model: 'deepseek/deepseek-v4.1-flash';
      Models: 'deepseek/deepseek-v4.1-flash deepseek/deepseek-v4-pro moonshotai/kimi-k3 zai- ' +
      'org/glm-5.3 qwen/qwen3.8-max minimax/minimax-m3.1-flash'),
    (Id: 'custom'; Title: '직접 입력'; Kind: apCompatible; TakesImages: True;
      BaseUrl: '';
      Model: '';
      Models: ''));

{ Its place in AiPresets, or -1 }
function FindPreset(const Id: string): Integer;
{ The turn for a preset. BaseUrl and Model can be '' for its own. }
function CreateKeyTurn(AOwner: TComponent; const Id, Key, BaseUrl, Model: string): TAiTurn;
{ Https, or http for a server on this computer or the network. Nothing with a name and password }
function IsBaseUrl(const Url: string): Boolean;
{ A schema as Google takes it }
function GeminiSchema(Schema: TJson): TJson;
{ Models that OpenAI answers for with "responses" }
function UsesResponses(const Model: string): Boolean;

implementation

const
  ReasoningMark = 'oai-rs:';
  { Google wants something to come back with the first call, also where it had not sent it. }
  NoSignature = 'skip_thought_signature_validator';

function FindPreset(const Id: string): Integer;
begin
  for Result := 0 to High(AiPresets) do
    if AiPresets[Result].Id = Id then Exit;
  Result := -1;
end;

function IsBaseUrl(const Url: string): Boolean;
var
  Rest: string;
  I: Integer;
begin
  if Pos('https://', Url) = 1 then
    Rest := Copy(Url, 9, MaxInt)
  else if Pos('http://', Url) = 1 then
    Rest := Copy(Url, 8, MaxInt)
  else
    Exit(False);
  I := Pos('/', Rest);
  if I > 0 then
    Rest := Copy(Rest, 1, I - 1);
  Result := (Rest <> '') and (Pos('@', Rest) = 0) and (Length(Url) <= 2048);
  for I := 1 to Length(Url) do
    if Url[I] <= ' ' then
      Result := False;
end;

function UsesResponses(const Model: string): Boolean;
begin
  Result := (Copy(Model, 1, 5) = 'gpt-6') or
    (Copy(Model, 1, 6) = 'gpt-5.') and (StrToIntDef(Copy(Model, 7, 1), 0) >= 4);
end;

function CreateKeyTurn(AOwner: TComponent; const Id, Key, BaseUrl, Model: string): TAiTurn;
var
  Index: Integer;
  Turn: TAiKeyTurn;
  Name: string;
begin
  Index := FindPreset(Id);
  if Index < 0 then
    raise EAiFailure.Create(afOther, 'Unknown provider');
  Name := Model;
  if Name = '' then
    Name := AiPresets[Index].Model;
  case AiPresets[Index].Kind of
    apAnthropic: Turn := TAiAnthropicTurn.Create(AOwner);
    apGemini: Turn := TAiGeminiTurn.Create(AOwner);
    apOpenAi:
      if UsesResponses(Name) then
        Turn := TAiResponsesTurn.Create(AOwner)
      else
      begin
        Turn := TAiChatTurn.Create(AOwner);
        TAiChatTurn(Turn).IsOpenAi := True;
      end;
  else
    Turn := TAiChatTurn.Create(AOwner);
  end;
  Turn.Key := Key;
  Turn.TakesImages := AiPresets[Index].TakesImages;
  Turn.BaseUrl := BaseUrl;
  if BaseUrl = '' then
    Turn.BaseUrl := AiPresets[Index].BaseUrl;
  Result := Turn;
end;

{ The path goes before the question mark that some addresses have. }
function Join(const Base, Path: string): string;
var
  I: Integer;
  Query: string;
begin
  Result := Base;
  I := Pos('#', Result);
  if I > 0 then
    Result := Copy(Result, 1, I - 1);
  Query := '';
  I := Pos('?', Result);
  if I > 0 then
  begin
    Query := Copy(Result, I, MaxInt);
    Result := Copy(Result, 1, I - 1);
  end;
  while (Result <> '') and (Result[Length(Result)] = '/') do
    SetLength(Result, Length(Result) - 1);
  Result := Result + Path + Query;
end;

function NewObject(const Values: array of string): TJson;
var
  I: Integer;
begin
  Result := TJson.CreateObject;
  I := 0;
  while I < High(Values) do
  begin
    Result.Put(Values[I], Values[I + 1]);
    Inc(I, 2);
  end;
end;

{ TAiKeyTurn }

procedure TAiKeyTurn.Start(Request: TAiRequest);
var
  Headers: TStringList;
  Data: TJson;
begin
  Headers := TStringList.Create;
  Data := nil;
  try
    try
      if not IsBaseUrl(FBaseUrl) then
        raise EAiFailure.Create(afOther, 'The address of the provider is not valid');
      if (Trim(Request.Model) = '') then
        raise EAiFailure.Create(afOther, 'No model is chosen');
      if (FKey <> '') and ((Pos(#10, FKey) > 0) or (Pos(#13, FKey) > 0)) then
        raise EAiFailure.Create(afSignedOut, 'The key is not valid');
      Data := Body(Request);
      AddKey(Headers);
      Send(Address(Request), Data.ToText, Headers);
    except
      on E: Exception do FailWith(E);
    end;
  finally
    Data.Free;
    Headers.Free;
  end;
end;

function TAiKeyTurn.CanRepeat: Boolean;
begin
  Result := (FailureKind in [afOverloaded, afRateLimit]) and (Text = '') and (Calls.Count = 0);
end;

procedure TAiKeyTurn.AddKey(Headers: TStrings);
begin
  if FKey <> '' then
    Headers.Add('Authorization: Bearer ' + FKey);
end;

function TAiKeyTurn.ImagesOf(Message: TAiMessage): TAiImages;
begin
  Result := nil;
  if FTakesImages then
    Result := Message.Images;
end;

procedure TAiKeyTurn.TakeCount(Value: TJson; var Count: Int64);
begin
  if IsNumber(Value) then
    Count := Round(Value.AsNumber);
end;

procedure TAiKeyTurn.ServerFailed(Error: TJson);
var
  Text: string;
  Kind: TAiFailureKind;
begin
  Text := HideSecrets(CutText(TextOf(Member(Error, 'message'), TextOf(Error, 'Model error')), 500));
  Kind := afOther;
  if (Pos('overloaded', LowerCase(Text)) > 0) or
    (TextOf(Member(Error, 'type')) = 'overloaded_error') then
    Kind := afOverloaded
  else if Pos('rate limit', LowerCase(Text)) > 0 then
    Kind := afRateLimit;
  Fail(Kind, Text);
end;

procedure TAiKeyTurn.EndWithCalls(IsCut: Boolean);
begin
  if (Text = '') and (Calls.Count = 0) then
  begin
    Fail(afOther, 'The model returned no content ' + EmptyStreamMark);
    Exit;
  end;
  if IsCut then
  begin
    SetStopReason('max_tokens');
    if Calls.Count > 0 then
      Calls[Calls.Count - 1].Truncated := True;
  end;
  SetTokens(FInput, FOutput);
  Finish;
end;

procedure TAiKeyTurn.HandleEnd;
begin
  { None of them ends without having said so. }
  if Calls.Count > 0 then
    Fail(afOther, 'The connection broke off ' + ArgumentsDropMark)
  else if Text = '' then
    Fail(afOther, 'The model returned no content ' + EmptyStreamMark)
  else
    Fail(afNetwork, 'The connection broke off');
end;

{ TAiAnthropicTurn }

function CacheMark: TJson;
begin
  Result := NewObject(['type', 'ephemeral']);
end;

function TAiAnthropicTurn.Address(Request: TAiRequest): string;
begin
  Result := Join(FBaseUrl, '/v1/messages');
end;

procedure TAiAnthropicTurn.AddKey(Headers: TStrings);
begin
  Headers.Add('x-api-key: ' + FKey);
  Headers.Add('anthropic-version: 2023-06-01');
end;

function TAiAnthropicTurn.Body(Request: TAiRequest): TJson;
var
  List, Item, Content, Block, Source: TJson;
  I, J: Integer;
  Caches: Boolean;
begin
  { Other servers may not know of it. }
  Caches := Pos('https://api.anthropic.com', FBaseUrl) = 1;
  Result := NewObject(['model', Request.Model]);
  Result.Put('max_tokens', Request.MaxTokens * 1.0);
  Result.Put('stream', True);
  if IsEffort(Request.Effort) then
    Result.Put('output_config', NewObject(['effort', Request.Effort]));
  if Request.System <> '' then
  begin
    List := TJson.CreateArray;
    Block := NewObject(['type', 'text', 'text', Request.System]);
    if Caches then
      Block.Put('cache_control', CacheMark);
    List.Add(Block);
    Result.Put('system', List);
  end;
  List := TJson.CreateArray;
  Result.Put('messages', List);
  for I := 0 to Request.Messages.Count - 1 do
  begin
    Item := TJson.CreateObject;
    List.Add(Item);
    Content := TJson.CreateArray;
    with Request.Messages[I] do
    begin
      if Role = arAssistant then
        Item.Put('role', 'assistant')
      else
        Item.Put('role', 'user');
      if (Role <> arTool) and (Text <> '') then
        Content.Add(NewObject(['type', 'text', 'text', Text]));
      if Role = arUser then
        for J := 0 to High(Images) do
        begin
          Block := NewObject(['type', 'image']);
          Source := NewObject(['type', 'base64', 'media_type', Images[J].Mime, 'data',
            Images[J].Base64]);
          Block.Put('source', Source);
          Content.Add(Block);
        end;
      if Role = arAssistant then
        for J := 0 to Calls.Count - 1 do
        begin
          Block := NewObject(['type', 'tool_use', 'id', Calls[J].Id, 'name', Calls[J].Name]);
          Block.Put('input', Calls[J].Input.Clone);
          Content.Add(Block);
        end;
      for J := 0 to High(Results) do
      begin
        Block := NewObject(['type', 'tool_result', 'tool_use_id', Results[J].Id]);
        if Results[J].Output <> '' then
          Block.Put('content', Results[J].Output);
        if Results[J].IsError then
          Block.Put('is_error', True);
        Content.Add(Block);
      end;
      if Content.Count = 0 then
        Content.Add(NewObject(['type', 'text', 'text', '(no content)']));
    end;
    if Caches and (I >= Request.Messages.Count - 2) then
      Content[Content.Count - 1].Put('cache_control', CacheMark);
    Item.Put('content', Content);
  end;
  if (Request.Tools <> nil) and (Request.Tools.Count > 0) then
  begin
    List := TJson.CreateArray;
    Result.Put('tools', List);
    for I := 0 to Request.Tools.Count - 1 do
    begin
      Item := NewObject(['name', Request.Tools[I].Name, 'description',
        Request.Tools[I].Description]);
      Item.Put('input_schema', Request.Tools[I].Schema.Clone);
      List.Add(Item);
    end;
  end;
end;

procedure TAiAnthropicTurn.HandleEvent(Event: TJson);
var
  Kind: string;
  Part, Usage: TJson;
  Call: TAiCall;
  Count: Int64;
  Name: string;
begin
  Kind := TextOf(Event.Find('type'));
  if Kind = 'error' then
    ServerFailed(Event.Find('error'))
  else if Kind = 'message_start' then
  begin
    Usage := Member(Event.Find('message'), 'usage');
    for Name in ['input_tokens', 'cache_creation_input_tokens', 'cache_read_input_tokens'] do
    begin
      Count := 0;
      TakeCount(Member(Usage, Name), Count);
      Inc(FInput, Count);
    end;
  end
  else if Kind = 'content_block_start' then
  begin
    Part := Event.Find('content_block');
    if TextOf(Member(Part, 'type')) = 'tool_use' then
    begin
      Calls.Add(TAiCall.Create(TextOf(Part.Find('id')), TextOf(Part.Find('name'))));
      FJson := '';
      FIsOpen := True;
    end;
  end
  else if Kind = 'content_block_delta' then
  begin
    Part := Event.Find('delta');
    Kind := TextOf(Member(Part, 'type'));
    if Kind = 'text_delta' then
      TellText(TextOf(Part.Find('text')))
    else if Kind = 'thinking_delta' then
      TellThought(TextOf(Part.Find('thinking')))
    else if Kind = 'input_json_delta' then
      FJson := FJson + TextOf(Part.Find('partial_json'));
    if Length(FJson) > MaxToolJson then
      Fail(afOther, 'The input of a tool is too long');
  end
  else if (Kind = 'content_block_stop') and FIsOpen then
  begin
    Call := Calls[Calls.Count - 1];
    Call.Input.Free;
    Call.Input := nil;
    Call.Input := ParseToolInput(FJson, Call.InputError);
    FIsOpen := False;
  end
  else if Kind = 'message_delta' then
  begin
    FReason := TextOf(Member(Event.Find('delta'), 'stop_reason'), FReason);
    TakeCount(Member(Event.Find('usage'), 'output_tokens'), FOutput);
  end
  else if Kind = 'message_stop' then
    if FReason = 'refusal' then
      Fail(afOther, 'The model declined this request')
    else if FIsOpen and (FReason <> 'max_tokens') then
      Fail(afOther, 'The connection broke off ' + ArgumentsDropMark)
    else
      EndWithCalls(FReason = 'max_tokens');
end;

{ TAiGeminiTurn }

function Resolve(Root: TJson; const Ref: string): TJson;
var
  Part: string;
begin
  Result := nil;
  if Copy(Ref, 1, 2) <> '#/' then Exit;
  Result := Root;
  for Part in Copy(Ref, 3, MaxInt).Split(['/']) do
    Result := Member(Result, Part.Replace('~1', '/').Replace('~0', '~'));
  if not IsRecord(Result) then
    Result := nil;
end;

function ConvertSchema(Schema, Root: TJson; Depth: Integer): TJson;
const
  Known: array[0..21] of string = ('type', 'format', 'title', 'description', 'nullable', 'enum',
    'items', 'properties', 'required', 'anyOf', 'minimum', 'maximum', 'minItems', 'maxItems',
    'minLength', 'maxLength', 'minProperties', 'maxProperties', 'pattern', 'default', 'example',
    'propertyOrdering');
var
  I, Count: Integer;
  Name: string;
  Value, List, Item, Target: TJson;

  procedure Convert(const Name: string);
  var
    K: Integer;
  begin
    Value := Result.Find(Name);
    if IsList(Value) then
    begin
      List := TJson.CreateArray;
      for K := 0 to Value.Count - 1 do
        List.Add(ConvertSchema(Value[K], Root, Depth + 1));
      Result.Put(Name, List);
    end;
  end;

begin
  Result := TJson.CreateObject;
  { Also ends one that names itself }
  if not IsRecord(Schema) or (Depth > 12) then Exit;
  if IsText(Schema.Find('$ref')) then
  begin
    Target := Resolve(Root, Schema.Find('$ref').AsString);
    if Target = nil then Exit;
    Result.Free;
    Item := Target.Clone;
    try
      for I := 0 to Schema.Count - 1 do
        if Schema.Keys[I] <> '$ref' then
          Item.Put(Schema.Keys[I], Schema[I].Clone);
      Result := ConvertSchema(Item, Root, Depth + 1);
    finally
      Item.Free;
    end;
    Exit;
  end;
  for Name in Known do
    if Schema.Find(Name) <> nil then
      Result.Put(Name, Schema.Find(Name).Clone);
  Value := Schema.Find('type');
  if IsList(Value) then
  begin
    Result.Remove('type');
    List := TJson.CreateArray;
    for I := 0 to Value.Count - 1 do
      if TextOf(Value[I]) = 'null' then
        Result.Put('nullable', True)
      else
        List.Add(NewObject(['type', TextOf(Value[I])]));
    Count := List.Count;
    if Count = 1 then
      Result.Put('type', TextOf(List[0].Find('type')));
    if (Count > 1) and (Result.Find('anyOf') = nil) then
      Result.Put('anyOf', List)
    else
      List.Free;
  end;
  if IsList(Schema.Find('oneOf')) and (Result.Find('anyOf') = nil) then
    Result.Put('anyOf', Schema.Find('oneOf').Clone);
  if (Schema.Find('const') <> nil) and (Result.Find('enum') = nil) then
  begin
    List := TJson.CreateArray;
    List.Add(Schema.Find('const').Clone);
    Result.Put('enum', List);
  end;
  Value := Result.Find('enum');
  if IsList(Value) then
  begin
    List := TJson.CreateArray;
    for I := 0 to Value.Count - 1 do
      if IsText(Value[I]) then
        List.Add(Value[I].Clone)
      else
        List.Add(TJson.CreateString(Value[I].ToText));
    Result.Put('enum', List);
  end;
  Value := Result.Find('properties');
  if IsRecord(Value) then
  begin
    Item := TJson.CreateObject;
    for I := 0 to Value.Count - 1 do
      Item.Put(Value.Keys[I], ConvertSchema(Value[I], Root, Depth + 1));
    Result.Put('properties', Item);
  end;
  Value := Result.Find('items');
  if IsList(Value) then
  begin
    Item := TJson.CreateObject;
    List := TJson.CreateArray;
    for I := 0 to Value.Count - 1 do
      List.Add(ConvertSchema(Value[I], Root, Depth + 1));
    Item.Put('anyOf', List);
    Result.Put('items', Item);
  end
  else if Value <> nil then
    Result.Put('items', ConvertSchema(Value, Root, Depth + 1))
  else if TextOf(Result.Find('type')) = 'array' then
    Result.Put('items', NewObject(['type', 'object']));
  Convert('anyOf');
end;

function GeminiSchema(Schema: TJson): TJson;
begin
  Result := ConvertSchema(Schema, Schema, 0);
end;

function TAiGeminiTurn.Address(Request: TAiRequest): string;
begin
  if not IsModelName(Request.Model) then
    raise EAiFailure.Create(afOther, 'Invalid model name');
  Result := Join(FBaseUrl, '/models/' + Request.Model + ':streamGenerateContent?alt=sse');
end;

procedure TAiGeminiTurn.AddKey(Headers: TStrings);
begin
  Headers.Add('x-goog-api-key: ' + FKey);
end;

function TAiGeminiTurn.Body(Request: TAiRequest): TJson;
var
  List, Item, Parts, Part, Inner: TJson;
  I, J: Integer;
  Signature: string;
begin
  Result := TJson.CreateObject;
  Item := TJson.CreateObject;
  Parts := TJson.CreateArray;
  Parts.Add(NewObject(['text', Request.System]));
  Item.Put('parts', Parts);
  Result.Put('systemInstruction', Item);
  List := TJson.CreateArray;
  Result.Put('contents', List);
  for I := 0 to Request.Messages.Count - 1 do
  begin
    Item := TJson.CreateObject;
    List.Add(Item);
    Parts := TJson.CreateArray;
    with Request.Messages[I] do
    begin
      if Role = arAssistant then
        Item.Put('role', 'model')
      else
        Item.Put('role', 'user');
      if (Role <> arTool) and (Text <> '') then
        Parts.Add(NewObject(['text', Text]));
      for J := 0 to High(Images) do
      begin
        Part := TJson.CreateObject;
        Part.Put('inlineData', NewObject(['mimeType', Images[J].Mime, 'data', Images[J].Base64]));
        Parts.Add(Part);
      end;
      for J := 0 to Calls.Count - 1 do
      begin
        Part := TJson.CreateObject;
        Inner := NewObject(['name', Calls[J].Name]);
        Inner.Put('args', Calls[J].Input.Clone);
        Part.Put('functionCall', Inner);
        Signature := Calls[J].Signature;
        if (Signature = '') and (J = 0) then
          Signature := NoSignature;
        if Signature <> '' then
          Part.Put('thoughtSignature', Signature);
        Parts.Add(Part);
      end;
      for J := 0 to High(Results) do
      begin
        Part := TJson.CreateObject;
        Inner := NewObject(['name', Results[J].Name]);
        if Results[J].IsError then
          Inner.Put('response', NewObject(['error', Results[J].Output]))
        else
          Inner.Put('response', NewObject(['result', Results[J].Output]));
        Part.Put('functionResponse', Inner);
        Parts.Add(Part);
      end;
    end;
    if Parts.Count = 0 then
      Parts.Add(NewObject(['text', '(no content)']));
    Item.Put('parts', Parts);
  end;
  if (Request.Tools <> nil) and (Request.Tools.Count > 0) then
  begin
    Parts := TJson.CreateArray;
    for I := 0 to Request.Tools.Count - 1 do
    begin
      Item := NewObject(['name', Request.Tools[I].Name, 'description',
        Request.Tools[I].Description]);
      Item.Put('parameters', GeminiSchema(Request.Tools[I].Schema));
      Parts.Add(Item);
    end;
    Item := TJson.CreateObject;
    Item.Put('functionDeclarations', Parts);
    List := TJson.CreateArray;
    List.Add(Item);
    Result.Put('tools', List);
  end;
  Item := TJson.CreateObject;
  Item.Put('maxOutputTokens', Request.MaxTokens * 1.0);
  Result.Put('generationConfig', Item);
end;

procedure TAiGeminiTurn.HandleEvent(Event: TJson);
var
  First, Parts, Part, Flag: TJson;
  I: Integer;
  Call: TAiCall;
begin
  if Event.Find('error') <> nil then
  begin
    ServerFailed(Event.Find('error'));
    Exit;
  end;
  if IsText(Member(Event.Find('promptFeedback'), 'blockReason')) then
  begin
    Fail(afOther, 'The model declined this request');
    Exit;
  end;
  TakeCount(Member(Event.Find('usageMetadata'), 'promptTokenCount'), FInput);
  TakeCount(Member(Event.Find('usageMetadata'), 'candidatesTokenCount'), FOutput);
  First := Event.Find('candidates');
  if not IsList(First) or (First.Count = 0) then Exit;
  First := First[0];
  Parts := Member(Member(First, 'content'), 'parts');
  if IsList(Parts) then
    for I := 0 to Parts.Count - 1 do
    begin
      Part := Parts[I];
      if IsText(Member(Part, 'text')) then
      begin
        Flag := Part.Find('thought');
        if (Flag <> nil) and (Flag.Kind = jkBoolean) and Flag.AsBoolean then
          TellThought(Part.Find('text').AsString)
        else
          TellText(Part.Find('text').AsString);
      end;
      if IsRecord(Member(Part, 'functionCall')) then
      begin
        Call := TAiCall.Create(NewAiId('gemini'), TextOf(Part.Find('functionCall').Find('name')));
        Calls.Add(Call);
        if IsRecord(Part.Find('functionCall').Find('args')) then
        begin
          Call.Input.Free;
          Call.Input := Part.Find('functionCall').Find('args').Clone;
        end;
        Call.Signature := TextOf(Part.Find('thoughtSignature'));
      end;
    end;
  FReason := TextOf(Member(First, 'finishReason'), FReason);
end;

procedure TAiGeminiTurn.HandleEnd;
begin
  if FReason = '' then
    inherited HandleEnd
  else if (FReason <> 'STOP') and (FReason <> 'MAX_TOKENS') and (Text = '') and
    (Calls.Count = 0) then
    Fail(afOther, 'The model returned no content (' + CutText(FReason, 60) + ')')
  else
    { Its calls come whole, so that the last one is not cut either. }
    if (FReason = 'MAX_TOKENS') and (Calls.Count = 0) then
      EndWithCalls(True)
    else
      EndWithCalls(False);
end;

{ TAiResponsesTurn }

function TAiResponsesTurn.Address(Request: TAiRequest): string;
begin
  Result := Join(FBaseUrl, '/responses');
end;

function TAiResponsesTurn.Body(Request: TAiRequest): TJson;
var
  List, Item, Parts, Part: TJson;
  I, J: Integer;
begin
  Result := NewObject(['model', Request.Model, 'instructions', Request.System]);
  List := TJson.CreateArray;
  Result.Put('input', List);
  for I := 0 to Request.Messages.Count - 1 do
    with Request.Messages[I] do
      case Role of
        arUser:
          begin
            Item := NewObject(['role', 'user']);
            Parts := TJson.CreateArray;
            if (Text <> '') or (Length(Images) = 0) then
              Parts.Add(NewObject(['type', 'input_text', 'text', Text]));
            for J := 0 to High(Images) do
              Parts.Add(NewObject(['type', 'input_image', 'image_url', 'data:' + Images[J].Mime +
                ';base64,' + Images[J].Base64, 'detail', 'auto']));
            Item.Put('content', Parts);
            List.Add(Item);
          end;
        arAssistant:
          begin
            if (Calls.Count > 0) and (Pos(ReasoningMark, Calls[0].Signature) = 1) then
            begin
              Part := ParseToolInput(Copy(Calls[0].Signature, Length(ReasoningMark) + 1, MaxInt),
                Calls[0].InputError);
              if Part.Count > 0 then
                List.Add(Part)
              else
                Part.Free;
            end;
            if (Text <> '') or (Calls.Count = 0) then
            begin
              Item := NewObject(['role', 'assistant']);
              Parts := TJson.CreateArray;
              if Text <> '' then
                Parts.Add(NewObject(['type', 'output_text', 'text', Text]))
              else
                Parts.Add(NewObject(['type', 'output_text', 'text', '(no content)']));
              Item.Put('content', Parts);
              List.Add(Item);
            end;
            for J := 0 to Calls.Count - 1 do
              List.Add(NewObject(['type', 'function_call', 'call_id', Calls[J].Id, 'name',
                Calls[J].Name, 'arguments', Calls[J].Input.ToText]));
          end;
      else
        for J := 0 to High(Results) do
          if Results[J].IsError then
            List.Add(NewObject(['type', 'function_call_output', 'call_id', Results[J].Id,
              'output', 'Error: ' + Results[J].Output]))
          else
            List.Add(NewObject(['type', 'function_call_output', 'call_id', Results[J].Id,
              'output', Results[J].Output]));
      end;
  if (Request.Tools <> nil) and (Request.Tools.Count > 0) then
  begin
    List := TJson.CreateArray;
    Result.Put('tools', List);
    for I := 0 to Request.Tools.Count - 1 do
    begin
      Item := NewObject(['type', 'function', 'name', Request.Tools[I].Name, 'description',
        Request.Tools[I].Description]);
      Item.Put('parameters', Request.Tools[I].Schema.Clone);
      Item.Put('strict', False);
      List.Add(Item);
    end;
  end;
  Result.Put('max_output_tokens', Request.MaxTokens * 1.0);
  Result.Put('store', False);
  List := TJson.CreateArray;
  List.Add(TJson.CreateString('reasoning.encrypted_content'));
  Result.Put('include', List);
  Item := NewObject(['summary', 'auto']);
  if IsEffort(Request.Effort) then
    Item.Put('effort', Request.Effort);
  Result.Put('reasoning', Item);
  Result.Put('stream', True);
end;

procedure TAiResponsesTurn.HandleEvent(Event: TJson);
var
  Kind, Id: string;
  Item: TJson;
  Call: TAiCall;
begin
  Kind := TextOf(Event.Find('type'));
  if Kind = 'response.output_text.delta' then
    TellText(TextOf(Event.Find('delta')))
  else if Kind = 'response.reasoning_summary_text.delta' then
    TellThought(TextOf(Event.Find('delta')))
  else if Kind = 'response.output_item.done' then
  begin
    Item := Event.Find('item');
    Id := TextOf(Member(Item, 'type'));
    if (Id = 'reasoning') and IsText(Item.Find('encrypted_content')) then
    begin
      Item := NewObject(['type', 'reasoning', 'id', TextOf(Item.Find('id')), 'encrypted_content',
        TextOf(Item.Find('encrypted_content'))]);
      Item.Put('summary', TJson.CreateArray);
      FReasoning := ReasoningMark + Item.ToText;
      Item.Free;
    end
    else if Id = 'function_call' then
    begin
      Call := TAiCall.Create(TextOf(Item.Find('call_id'), TextOf(Item.Find('id'))),
        TextOf(Item.Find('name')));
      Calls.Add(Call);
      Call.Input.Free;
      Call.Input := nil;
      Call.Input := ParseToolInput(TextOf(Item.Find('arguments')), Call.InputError);
    end;
  end
  else if (Kind = 'response.completed') or (Kind = 'response.incomplete') then
  begin
    Item := Event.Find('response');
    TakeCount(Member(Member(Item, 'usage'), 'input_tokens'), FInput);
    TakeCount(Member(Member(Item, 'usage'), 'output_tokens'), FOutput);
    if (Calls.Count > 0) and (FReasoning <> '') then
      Calls[0].Signature := FReasoning;
    EndWithCalls(TextOf(Member(Member(Item, 'incomplete_details'), 'reason')) =
      'max_output_tokens');
  end
  else if Kind = 'response.failed' then
    ServerFailed(Member(Event.Find('response'), 'error'))
  else if Kind = 'error' then
    if IsRecord(Event.Find('error')) then
      ServerFailed(Event.Find('error'))
    else
      ServerFailed(Event);
end;

{ TAiChatTurn }

constructor TAiChatTurn.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FArguments := TStringList.Create;
end;

destructor TAiChatTurn.Destroy;
begin
  inherited Destroy;
  FArguments.Free;
end;

function TAiChatTurn.Address(Request: TAiRequest): string;
begin
  Result := Join(FBaseUrl, '/chat/completions');
end;

{ These want to see again what they had thought before a call. }
function EchoesReasoning(const Model: string): Boolean;
var
  Name: string;
begin
  Name := LowerCase(Copy(Model, LastDelimiter('/', Model) + 1, MaxInt));
  Result := (Pos('deepseek-v4', Name) = 1) or (Pos('deep-seek-v4', Name) = 1) or
    (Pos('minimax-m', Name) = 1) or (Pos('hy3', Name) = 1) or (Pos('hy4', Name) = 1);
end;

function TAiChatTurn.Body(Request: TAiRequest): TJson;
var
  List, Item, Parts, Part, Inner: TJson;
  I, J: Integer;
  Shown: TAiImages;
begin
  Result := NewObject(['model', Request.Model]);
  List := TJson.CreateArray;
  Result.Put('messages', List);
  if Request.System <> '' then
    List.Add(NewObject(['role', 'system', 'content', Request.System]));
  for I := 0 to Request.Messages.Count - 1 do
    with Request.Messages[I] do
      case Role of
        arUser:
          begin
            Shown := ImagesOf(Request.Messages[I]);
            Item := NewObject(['role', 'user', 'content', Text]);
            if Length(Shown) > 0 then
            begin
              Parts := TJson.CreateArray;
              if Text <> '' then
                Parts.Add(NewObject(['type', 'text', 'text', Text]));
              for J := 0 to High(Shown) do
              begin
                Part := NewObject(['type', 'image_url']);
                Part.Put('image_url', NewObject(['url', 'data:' + Shown[J].Mime + ';base64,' +
                  Shown[J].Base64]));
                Parts.Add(Part);
              end;
              Item.Put('content', Parts);
            end;
            List.Add(Item);
          end;
        arAssistant:
          begin
            Item := NewObject(['role', 'assistant', 'content', Text]);
            if (Text = '') and (Calls.Count = 0) then
              Item.Put('content', '(no content)');
            if (Reasoning <> '') and EchoesReasoning(Request.Model) then
              Item.Put('reasoning_content', Reasoning);
            if Calls.Count > 0 then
            begin
              Parts := TJson.CreateArray;
              for J := 0 to Calls.Count - 1 do
              begin
                Part := NewObject(['id', Calls[J].Id, 'type', 'function']);
                Inner := NewObject(['name', Calls[J].Name, 'arguments', Calls[J].Input.ToText]);
                Part.Put('function', Inner);
                Parts.Add(Part);
              end;
              Item.Put('tool_calls', Parts);
            end;
            List.Add(Item);
          end;
      else
        for J := 0 to High(Results) do
          if Results[J].IsError then
            List.Add(NewObject(['role', 'tool', 'tool_call_id', Results[J].Id, 'content',
              'Error: ' + Results[J].Output]))
          else
            List.Add(NewObject(['role', 'tool', 'tool_call_id', Results[J].Id, 'content',
              Results[J].Output]));
      end;
  if (Request.Tools <> nil) and (Request.Tools.Count > 0) then
  begin
    List := TJson.CreateArray;
    Result.Put('tools', List);
    for I := 0 to Request.Tools.Count - 1 do
    begin
      Item := NewObject(['type', 'function']);
      Inner := NewObject(['name', Request.Tools[I].Name, 'description',
        Request.Tools[I].Description]);
      Inner.Put('parameters', Request.Tools[I].Schema.Clone);
      Item.Put('function', Inner);
      List.Add(Item);
    end;
  end;
  if FIsOpenAi then
    Result.Put('max_completion_tokens', Request.MaxTokens * 1.0)
  else
    Result.Put('max_tokens', Request.MaxTokens * 1.0);
  Result.Put('stream', True);
end;

procedure TAiChatTurn.HandleEvent(Event: TJson);
var
  First, Delta, List, Item: TJson;
  I, Index: Integer;
  Name, Id: string;
begin
  if (Event.Find('error') <> nil) and (Event.Find('error').Kind <> jkNull) then
  begin
    ServerFailed(Event.Find('error'));
    Exit;
  end;
  TakeCount(Member(Event.Find('usage'), 'prompt_tokens'), FInput);
  TakeCount(Member(Event.Find('usage'), 'completion_tokens'), FOutput);
  First := Event.Find('choices');
  if not IsList(First) or (First.Count = 0) then Exit;
  First := First[0];
  Delta := Member(First, 'delta');
  TellThought(TextOf(Member(Delta, 'reasoning_content'), TextOf(Member(Delta, 'reasoning'))));
  TellText(TextOf(Member(Delta, 'content')));
  List := Member(Delta, 'tool_calls');
  if IsList(List) then
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Index := I;
      if IsNumber(Member(Item, 'index')) then
        Index := Round(Item.Find('index').AsNumber);
      { Some count from one, or leave numbers out. }
      if (Index < 0) or (Index > Calls.Count) then
        Index := Calls.Count;
      if Index >= MaxTurnCalls then
      begin
        Fail(afOther, 'The model asked for too many tools at once');
        Exit;
      end;
      Name := TextOf(Member(Member(Item, 'function'), 'name'));
      Id := TextOf(Member(Item, 'id'));
      if Index = Calls.Count then
      begin
        if Id = '' then
          Id := NewAiId('call');
        Calls.Add(TAiCall.Create(Id, Name));
        FArguments.Add('');
      end
      else if (Name <> '') and (Calls[Index].Name <> Name) then
        { The name can come in parts too, and some send it with every part. }
        Calls[Index].Name := Calls[Index].Name + Name;
      FArguments[Index] := FArguments[Index] +
        TextOf(Member(Member(Item, 'function'), 'arguments'));
      if Length(FArguments[Index]) > MaxToolJson then
      begin
        Fail(afOther, 'The input of a tool is too long');
        Exit;
      end;
    end;
  FReason := TextOf(Member(First, 'finish_reason'), FReason);
end;

procedure TAiChatTurn.HandleDone;
begin
  FHasEnded := True;
  HandleEnd;
end;

procedure TAiChatTurn.HandleEnd;
var
  I: Integer;
begin
  if not FHasEnded and (FReason = '') then
  begin
    inherited HandleEnd;
    Exit;
  end;
  for I := 0 to Calls.Count - 1 do
  begin
    Calls[I].Input.Free;
    Calls[I].Input := nil;
    Calls[I].Input := ParseToolInput(FArguments[I], Calls[I].InputError);
  end;
  EndWithCalls(FReason = 'length');
end;

end.
