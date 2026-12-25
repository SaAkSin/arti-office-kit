{ Tests of the ways to a model, and of the conversation with tools. The programs of the
  subscriptions are shell scripts here, and no request leaves the computer. Build with
  VCL_HEADLESS defined; see run.sh. The first parameter is the folder of the tests. }
program AiTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, BaseUnix, Vcl.Backend, Vcl.Backend.Headless, TimerPump, Paravel.Support,
  Paravel.HttpClient, Office.Json, Office.Ai.Types, Office.Ai.Turn, Office.Ai.Programs,
  Office.Ai.Claude, Office.Ai.Codex, Office.Ai.Http, Office.Ai.Keys, Office.Ai.Secrets,
  Office.Ai.ChatGpt, Office.Ai.Loop, Office.Ai.Hub;

type
  TLetters = class(TAiSkill)
  public
    Text: string;
    Steps, Undo: Integer;
    constructor Create;
    function Prompt: string; override;
    function Run(Call: TAiCall): TAiToolAnswer; override;
    function State: string; override;
    procedure BeginChanges; override;
  end;

  { A turn that says what the test has written down }
  TScripted = class(TAiTurn)
  protected
    procedure Halt_(IsDone: Boolean); override;
  public
    procedure Start(Request: TAiRequest); override;
  end;

  TWatcher = class
  public
    Ends, Steps: Integer;
    Opened: string;
    function Make(Owner: TComponent; Request: TAiRequest): TAiTurn;
    procedure Finished(Sender: TObject);
    procedure Step(Sender: TObject; const Tool: string; const Answer: TAiToolAnswer);
  end;

var
  Checks, Failures: Integer;
  Folder, Tests: string;
  Watcher: TWatcher;
  { What the turns say: text, or name + '=' + input of a tool, or '!' and an error }
  Script: TStringList;
  Sent: TStringList;
  Secrets: TStringList;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected, Actual]));
end;

procedure WaitFor(Count: Integer);
var
  Start: QWord;
begin
  Start := GetTickCount64;
  while (Watcher.Ends < Count) and (GetTickCount64 - Start < 6000) do
    PumpTimers;
  Check(Watcher.Ends >= Count, 'an answer in time');
end;

function ReadText(const Name: string): string;
var
  Text: TStringStream;
begin
  Text := TStringStream.Create('');
  try
    if FileExists(Name) then
      Text.LoadFromFile(Name);
    Result := Text.DataString;
  finally
    Text.Free;
  end;
end;

{ A program of the user, written as a script }
function WriteProgram(const Name, Script: string): string;
var
  Text: TStringStream;
begin
  Result := Folder + '/' + Name;
  Text := TStringStream.Create('#!/bin/sh'#10 + Script);
  try
    Text.SaveToFile(Result);
  finally
    Text.Free;
  end;
  FpChmod(Result, &755);
end;

{ TLetters }

constructor TLetters.Create;
begin
  inherited Create;
  AddTool('add', 'Adds a text', '{"type":"object","properties":{"text":{"type":"string"},' +
    '"times":{"type":"integer","minimum":1,"maximum":3}},"required":["text"]}');
  AddTool('read_all', 'Reads', '{"type":"object","properties":{}}');
end;

function TLetters.Prompt: string;
begin
  Result := 'You write letters.';
end;

function TLetters.State: string;
begin
  Result := Text + '.';
end;

procedure TLetters.BeginChanges;
begin
  Inc(Undo);
end;

function TLetters.Run(Call: TAiCall): TAiToolAnswer;
var
  I, Times: Integer;
begin
  Inc(Steps);
  if Call.Name = 'read_all' then Exit(Answered('It says: ' + Text, '읽음'));
  Times := 1;
  if Call.Input.Find('times') <> nil then
    Times := Round(Call.Input.Find('times').AsNumber);
  if TextOf(Call.Input.Find('text')) = 'boom' then
    raise Exception.Create('no such letter');
  for I := 1 to Times do
    Text := Text + TextOf(Call.Input.Find('text'));
  Result := Answered('Done', '추가', True);
end;

{ TScripted }

procedure TScripted.Halt_(IsDone: Boolean);
begin
end;

procedure TScripted.Start(Request: TAiRequest);
var
  Line, Part: string;
  I: Integer;
  Problem: string;
begin
  Line := '';
  if Request.IsPlain then
    Sent.Add('plain')
  else
    Sent.Add(IntToStr(Request.Tools.Count) + ':' + IntToStr(Request.Messages.Count));
  if Script.Count > 0 then
  begin
    Line := Script[0];
    if Line <> '*' then
      Script.Delete(0)
    else
      Line := 'read_all={}';
  end;
  if Copy(Line, 1, 1) = '!' then
  begin
    Fail(afOther, Copy(Line, 2, MaxInt));
    Exit;
  end;
  if Pos('={', Line) = 0 then
    TellText(Line)
  else
    for Part in Line.Split(['|']) do
    begin
      I := Pos('=', Part);
      Calls.Add(TAiCall.Create(NewAiId('t'), Copy(Part, 1, I - 1),
        ParseToolInput(Copy(Part, I + 1, MaxInt), Problem)));
      Calls[Calls.Count - 1].InputError := Problem;
    end;
  Finish;
end;

{ TWatcher }

function TWatcher.Make(Owner: TComponent; Request: TAiRequest): TAiTurn;
begin
  Result := TScripted.Create(Owner);
end;

procedure TWatcher.Finished(Sender: TObject);
begin
  Inc(Ends);
end;

procedure TWatcher.Step(Sender: TObject; const Tool: string; const Answer: TAiToolAnswer);
begin
  Inc(Steps);
end;

{ Runs a turn until it ends }
procedure Finish(Turn: TAiTurn; const Text: string; IsPlain: Boolean = False);
var
  Request: TAiRequest;
  Messages: TAiMessages;
  Skill: TLetters;
begin
  Skill := TLetters.Create;
  Messages := TAiMessages.Create(True);
  Request := TAiRequest.Create;
  try
    Messages.AddText(arUser, Text);
    Request.System := 'Be kind.';
    Request.Messages := Messages;
    Request.Tools := Skill.Tools;
    Request.IsPlain := IsPlain;
    Request.Model := 'some-model';
    Request.Effort := 'low';
    Turn.OnFinish := Watcher.Finished;
    Watcher.Ends := 0;
    Turn.Start(Request);
    WaitFor(1);
  finally
    Request.Free;
    Messages.Free;
    Skill.Free;
  end;
end;

procedure TestPieces;
var
  Problem: string;
  Input, Schema: TJson;
  Skill: TLetters;
begin
  CheckText('2.1.300', VersionOf('2.1.300 (Claude Code)'), 'a version');
  Check(IsVersionAtLeast('2.10.0', '2.9.9') and not IsVersionAtLeast('2.1.247', '2.1.248'),
    'versions are numbers');
  CheckText('key [REDACTED_API_KEY] end', HideSecrets('key sk-abcdefghijklmnop1234 end'),
    'a key is hidden');
  Input := ParseToolInput('{"text":"he said "hi" twice"}', Problem);
  CheckText('he said "hi" twice', TextOf(Input.Find('text')), 'quotes are mended');
  Input.Free;
  Schema := TJson.Parse('{"type":"object","additionalProperties":false,"properties":{"a":' +
    '{"type":["number","null"]},"b":{"type":"array"},"c":{"$ref":"#/$defs/x"},"d":{"enum":[1]}},' +
    '"$defs":{"x":{"const":"y","description":"z"}}}');
  Input := GeminiSchema(Schema);
  CheckText('{"type":"object","properties":{"a":{"nullable":true,"type":"number"},' +
    '"b":{"type":"array","items":{"type":"object"}},"c":{"description":"z","enum":["y"]},' +
    '"d":{"enum":["1"]}}}', Input.ToText, 'a schema for Google');
  Input.Free;
  Schema.Free;
  Skill := TLetters.Create;
  Input := TJson.Parse('{"text":"a","times":"9"}');
  MendInput(Skill.Tools[0], Input);
  CheckText('{"text":"a","times":3}', Input.ToText, 'numbers are mended');
  Input.Remove('text');
  Check(Pos('missing the required argument(s) "text"', InputProblem(Skill.Tools[0], Input)) > 0,
    'what is missing is said');
  Input.Free;
  Skill.Free;
  Check(IsBaseUrl('http://localhost:11434/v1') and not IsBaseUrl('ftp://a') and
    not IsBaseUrl('https://user:pw@host/v1'), 'addresses');
  Check(UsesResponses('gpt-5.4') and UsesResponses('gpt-6-sol') and not UsesResponses('gpt-5.1') and
    not UsesResponses('gpt-4o'), 'models of "responses"');
end;

procedure TestLogins;
var
  Connection: TAiConnection;
begin
  Connection := Default(TAiConnection);
  Check(ReadClaudeLogin('{"loggedIn":true,"authMethod":"claude.ai","apiProvider":"firstParty",' +
    '"email":"a@b.co","subscriptionType":"max"}', Connection), 'a login is read');
  Check((Connection.State = asReady) and (Connection.Plan = 'max') and
    (Connection.Account = 'a@b.co'), 'a subscription is ready');
  Connection := Default(TAiConnection);
  ReadClaudeLogin('{"loggedIn":true,"authMethod":"api_key","apiProvider":"firstParty"}', Connection);
  Check(Connection.State = asMetered, 'a key costs money');
  Connection := Default(TAiConnection);
  ReadClaudeLogin('{"loggedIn":true,"authMethod":"new","apiProvider":"firstParty",' +
    '"subscriptionType":"max"}', Connection);
  Check(Connection.State = asMetered, 'what is not known may cost money');
  Connection := Default(TAiConnection);
  ReadCodexLogin('Logged in using ChatGPT', Connection);
  Check(Connection.State = asReady, 'Codex with a plan');
  ReadCodexLogin('Logged in using an API key - sk-***', Connection);
  Check((Connection.State = asMetered) and (Connection.LoginKind = 'api-key'), 'Codex with a key');
  ReadCodexLogin('Not logged in', Connection);
  Check(Connection.State = asSignedOut, 'Codex without a login');
end;

const
  ClaudeBegin = 'printf ''%s\n'' "$@" > "$0.args"; env > "$0.env"; pwd > "$0.dir"'#10 +
    'read first; echo "$first" > "$0.first"'#10 +
    'echo ''{"type":"control_response","response":{"subtype":"success","request_id":"initialize",' +
    '"response":{"models":[{"value":"default","displayName":"D"},{"value":"opus","displayName":' +
    '"Opus"}]}}}'''#10'read second; echo "$second" > "$0.second"'#10;
  ClaudeInit = 'echo ''{"type":"system","subtype":"init","tools":["StructuredOutput"],' +
    '"mcp_servers":[]}'''#10;

procedure TestClaude;
var
  Path, Args: string;
  Turn: TAiClaudeTurn;
begin
  Path := WriteProgram('claude-good', ClaudeBegin + ClaudeInit +
    'echo ''{"type":"stream_event","event":{"type":"message_start"}}'''#10 +
    'echo ''{"type":"stream_event","event":{"type":"content_block_start","index":0,' +
    '"content_block":{"type":"tool_use","id":"s1","name":"StructuredOutput"}}}'''#10 +
    'echo ''{"type":"stream_event","event":{"type":"content_block_delta","index":0,' +
    '"delta":{"type":"input_json_delta","partial_json":"{\"text\": \"Hel"}}}'''#10 +
    'echo ''{"type":"stream_event","event":{"type":"content_block_delta","index":0,' +
    '"delta":{"type":"input_json_delta","partial_json":"lo\", \"toolCalls\": []}"}}}'''#10 +
    'echo ''{"type":"result","subtype":"success","is_error":false,"stop_reason":"tool_use",' +
    '"usage":{"input_tokens":5,"output_tokens":7},"structured_output":{"text":"Hello",' +
    '"toolCalls":[{"name":"add","inputJson":"{\"text\":\"x\"}"}]}}'''#10'cat > /dev/null');
  Turn := TAiClaudeTurn.Create(nil, Path);
  Finish(Turn, 'Hi there');
  CheckText('', Turn.Failure, 'Claude answers');
  CheckText('Hello', Turn.Text, 'the text of Claude');
  Check((Turn.Calls.Count = 1) and (TextOf(Turn.Calls[0].Input.Find('text')) = 'x'),
    'the tool of Claude');
  Check((Turn.InputTokens = 5) and (Turn.OutputTokens = 7), 'the tokens of Claude');
  Args := ReadText(Path + '.args');
  Check(Pos('--tools='#10'--restricted'#10'--strict-mcp-config'#10'--setting-sources='#10, Args)
    > 0, 'Claude has no tools and settings');
  Check(Pos('--model'#10'some-model'#10'--effort'#10'low'#10'--json-schema'#10, Args) > 0,
    'the model and the form');
  Check(Pos('Hi there', Args) = 0, 'the conversation is not in the parameters');
  Check(Pos('Hi there', ReadText(Path + '.second')) > 0, 'the conversation goes to its input');
  Check((Pos('ANTHROPIC_API_KEY', ReadText(Path + '.env')) = 0) and
    (Pos('DISABLE_TELEMETRY=1', ReadText(Path + '.env')) > 0), 'the environment of Claude');
  Args := Trim(ReadText(Path + '.dir'));
  Turn.Free;
  Check((Pos('arti-office-claude', Args) > 0) and not DirectoryExists(Args),
    'the folder of a turn is gone');

  Path := WriteProgram('claude-tools', ClaudeBegin +
    'echo ''{"type":"system","subtype":"init","tools":["Bash","StructuredOutput"]}'''#10 +
    'sleep 30 & echo $! > "$0.child"'#10'cat > /dev/null; wait');
  Turn := TAiClaudeTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afUnsafeTools, 'Claude with a tool is stopped');
  Turn.Free;
  { One that nobody has asked after yet is still in the list, as a zombie. }
  Check(ExecuteProcess('/bin/sh', ['-c', 'sleep 0.2; case "$(ps -o stat= -p $(cat ' + Path +
    '.child))" in ""|Z*) exit 0;; *) exit 1;; esac']) = 0,
    'what it had started is stopped too');

  Path := WriteProgram('claude-early', ClaudeBegin +
    'echo ''{"type":"stream_event","event":{"type":"message_start"}}'''#10'cat > /dev/null');
  Turn := TAiClaudeTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afUnsafeTools, 'an answer before the list of tools is not taken');
  Turn.Free;

  Path := WriteProgram('claude-limit', ClaudeBegin + ClaudeInit +
    'echo ''{"type":"rate_limit_event","rate_limit_info":{"status":"rejected","resetsAt":1234}}'''#10 +
    'echo ''{"type":"result","subtype":"success","is_error":true,"api_error_status":429,' +
    '"result":"Limit reached"}'''#10);
  Turn := TAiClaudeTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check((Turn.FailureKind = afRateLimit) and (Turn.ResetsAt = 1234), 'a limit and its end');
  Turn.Free;

  Path := WriteProgram('claude-direct', ClaudeBegin + ClaudeInit +
    'echo ''{"type":"assistant","message":{"content":[{"type":"tool_use","id":"d","name":"add",' +
    '"input":{"inputJson":"{\"text\":\"y\"}"}}]}}'''#10'cat > /dev/null');
  Turn := TAiClaudeTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check((Turn.Failure = '') and (Turn.Calls.Count = 1) and
    (TextOf(Turn.Calls[0].Input.Find('text')) = 'y'), 'a tool that was called directly');
  Turn.Free;

  Path := WriteProgram('claude-old', 'echo "error: unknown option ''--restricted''" >&2; exit 1');
  Turn := TAiClaudeTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afNeedsUpdate, 'an old Claude');
  Turn.Free;

  Path := WriteProgram('claude-models', ClaudeBegin);
  Turn := TAiClaudeTurn.Create(nil, Path);
  Turn.IsModels := True;
  Turn.OnFinish := Watcher.Finished;
  Watcher.Ends := 0;
  Turn.Start(nil);
  WaitFor(1);
  CheckText('opus'#9'Opus'#10, Turn.Text, 'the models of Claude');
  Turn.Free;
end;

const
  CodexBegin = 'printf ''%%s\n'' "$@" > "$0.args"'#10 +
    'read a; echo ''{"id":1,"result":{}}'''#10'read b; read c'#10 +
    'echo ''{"id":2,"result":{"account":{"type":"%s","planType":"plus"}}}'''#10'read d'#10 +
    'echo ''{"id":3,"result":{"config":{"mcp_servers":{"mine":{"command":"x"}}}}}'''#10 +
    'read e; echo "$e" > "$0.thread"'#10 +
    'echo ''{"id":4,"result":{"thread":{"id":"t1"},"activePermissionProfile":{"id":"%s"}}}'''#10 +
    'read f; echo ''{"id":5,"result":{"data":[%s]}}'''#10'read g; echo "$g" > "$0.turn"'#10 +
    'echo ''{"id":6,"result":{"turn":{"id":"u1"}}}'''#10;

procedure TestCodex;
var
  Path: string;
  Turn: TAiCodexTurn;
begin
  Path := WriteProgram('codex-good', Format(CodexBegin, ['chatgpt', 'genoffice', '']) +
    'echo ''{"id":77,"method":"item/commandExecution/requestApproval","params":{}}'''#10 +
    'read h; echo "$h" > "$0.refused"'#10 +
    'echo ''{"method":"item/completed","params":{"item":{"type":"agentMessage","text":' +
    '"{\"text\":\"Hallo\",\"toolCalls\":[{\"id\":\"1\",\"name\":\"read_all\",\"inputJson\":\"{}\"}]}"' +
    '}}}'''#10'echo ''{"method":"turn/completed","params":{"turn":{"status":"completed"}}}'''#10 +
    'cat > /dev/null');
  Turn := TAiCodexTurn.Create(nil, Path);
  Finish(Turn, 'Hi there');
  CheckText('', Turn.Failure, 'Codex answers');
  CheckText('Hallo', Turn.Text, 'the text of Codex');
  Check((Turn.Calls.Count = 1) and (Turn.Calls[0].Name = 'read_all'), 'the tool of Codex');
  Check(Pos('"mine":{"enabled":false}', ReadText(Path + '.thread')) > 0,
    'servers of the user are off');
  Check(Pos('"approvalPolicy":"never"', ReadText(Path + '.thread')) > 0, 'nobody is asked');
  Check(Pos('-32601', ReadText(Path + '.refused')) > 0, 'Codex gets no permission');
  Check(Pos('features.apps=false', ReadText(Path + '.args')) > 0, 'its features are off');
  Check(Pos('Hi there', ReadText(Path + '.turn')) > 0, 'the conversation');
  Turn.Free;

  Path := WriteProgram('codex-key', Format(CodexBegin, ['apiKey', 'genoffice', '']) +
    'cat > /dev/null');
  Turn := TAiCodexTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afMetered, 'a key is not used by accident');
  Turn.Free;

  Path := WriteProgram('codex-open', Format(CodexBegin, ['chatgpt', 'default', '']) +
    'cat > /dev/null');
  Turn := TAiCodexTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afNeedsUpdate, 'Codex must be shut in');
  Turn.Free;

  Path := WriteProgram('codex-server', Format(CodexBegin, ['chatgpt', 'genoffice',
    '{"name":"x","tools":{"y":{}}}']) + 'cat > /dev/null');
  Turn := TAiCodexTurn.Create(nil, Path);
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afUnsafeTools, 'Codex with a server is stopped');
  Turn.Free;
end;

function LastBody: string;
begin
  Result := Http.Recorded.At(Http.Recorded.Count - 1)['body'].AsString;
end;

procedure TestKeys;
var
  Turn: TAiTurn;
begin
  Http.Fake('https://api.anthropic.com/v1/messages',
    'data: {"type":"message_start","message":{"usage":{"input_tokens":3}}}'#10#10 +
    'data: {"type":"content_block_start","index":0,"content_block":{"type":"text"}}'#10#10 +
    'data: {"type":"content_block_delta","delta":{"type":"text_delta","text":"안녕"}}'#10#10 +
    'data: {"type":"content_block_stop"}'#10#10 +
    'data: {"type":"content_block_start","content_block":{"type":"tool_use","id":"q","name":"add"}}'#10 +
    'data: {"type":"content_block_delta","delta":{"type":"input_json_delta","partial_json":' +
    '"{\"text\":\"z\"}"}}'#10'data: {"type":"content_block_stop"}'#10 +
    'data: {"type":"message_delta","delta":{"stop_reason":"tool_use"},"usage":{"output_tokens":4}}'#10 +
    'data: {"type":"message_stop"}'#10);
  Turn := CreateKeyTurn(nil, 'anthropic', 'key-1', '', '');
  Finish(Turn, 'Hi');
  CheckText('', Turn.Failure, 'Anthropic answers');
  CheckText('안녕', Turn.Text, 'the text of Anthropic');
  Check((Turn.Calls.Count = 1) and (TextOf(Turn.Calls[0].Input.Find('text')) = 'z') and
    (Turn.InputTokens = 3) and (Turn.OutputTokens = 4), 'the tool and tokens of Anthropic');
  Check((Pos('"output_config":{"effort":"low"}', LastBody) > 0) and
    (Pos('temperature', LastBody) = 0), 'the request to Anthropic');
  Turn.Free;

  Http.StopFaking;
  Http.Fake('https://api.anthropic.com/v1/messages',
    '{"type":"error","error":{"type":"authentication_error","message":"bad key"}}', 401);
  Turn := CreateKeyTurn(nil, 'anthropic', 'key-1', '', '');
  Finish(Turn, 'Hi');
  Check((Turn.FailureKind = afSignedOut) and (Pos('bad key', Turn.Failure) > 0), 'a wrong key');
  Turn.Free;

  Http.Fake('https://generativelanguage.googleapis.com/*',
    'data: {"candidates":[{"content":{"parts":[{"text":"hm","thought":true},{"text":"Ja"},' +
    '{"functionCall":{"name":"add","args":{"text":"g"}},"thoughtSignature":"sig"}]},' +
    '"finishReason":"STOP"}],"usageMetadata":{"promptTokenCount":2,"candidatesTokenCount":1}}'#13#10);
  Turn := CreateKeyTurn(nil, 'gemini', 'key-2', '', '');
  Finish(Turn, 'Hi');
  Check((Turn.Failure = '') and (Turn.Text = 'Ja') and (Turn.Calls.Count = 1) and
    (Turn.Calls[0].Signature = 'sig'), 'Google answers');
  Turn.Free;

  Http.Fake('https://api.openai.com/v1/responses',
    'data: {"type":"response.output_text.delta","delta":"Yes"}'#10 +
    'data: {"type":"response.output_item.done","item":{"type":"reasoning","id":"r","encrypted_content":"e"}}'#10 +
    'data: {"type":"response.output_item.done","item":{"type":"function_call","call_id":"c",' +
    '"name":"read_all","arguments":"{}"}}'#10 +
    'data: {"type":"response.completed","response":{"usage":{"input_tokens":1,"output_tokens":2}}}'#10);
  Turn := CreateKeyTurn(nil, 'openai', 'key-3', '', '');
  Finish(Turn, 'Hi');
  Check((Turn.Failure = '') and (Turn.Text = 'Yes') and (Turn.Calls.Count = 1) and
    (Pos('"encrypted_content":"e"', Turn.Calls[0].Signature) > 0), 'OpenAI answers');
  Check(Pos('"store":false', LastBody) > 0, 'OpenAI keeps nothing');
  Turn.Free;

  Http.Fake('http://localhost:1234/v1/chat/completions',
    'data: {"choices":[{"delta":{"content":"Oui"}}]}'#10 +
    'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"k","function":{"name":"add",' +
    '"arguments":"{\"te"}}]}}]}'#10 +
    'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"arguments":"xt\":\"o\"}"}}]},' +
    '"finish_reason":"tool_calls"}]}'#10'data: [DONE]'#10);
  Turn := CreateKeyTurn(nil, 'custom', '', 'http://localhost:1234/v1', 'm');
  Finish(Turn, 'Hi');
  Check((Turn.Failure = '') and (Turn.Text = 'Oui') and (Turn.Calls.Count = 1) and
    (TextOf(Turn.Calls[0].Input.Find('text')) = 'o'), 'a server of one''s own answers');
  Turn.Free;

  Http.StopFaking;
  Http.Fake('http://localhost:1234/v1/chat/completions',
    'data: {"choices":[{"delta":{"content":"Ou"}}]}'#10);
  Turn := CreateKeyTurn(nil, 'custom', '', 'http://localhost:1234/v1', 'm');
  Finish(Turn, 'Hi');
  Check(Turn.FailureKind = afNetwork, 'an answer that broke off');
  Turn.Free;
end;

procedure OpenFake(const Url: string);
begin
  Watcher.Opened := Url;
end;

function ReadFake(const Name: string): string;
begin
  Result := Secrets.Values[Name];
end;

procedure WriteFake(const Name, Value: string);
begin
  Secrets.Values[Name] := Value;
end;

procedure TestChatGpt;
var
  Lines: TStringList;
  Keys, Claims: TJson;
  Connection: TAiChatGpt;
  Turn: TAiChatGptTurn;
  State, Port, Text: string;
  I: Integer;

  function Part(const Name: string): string;
  begin
    Result := Copy(Watcher.Opened, Pos('&' + Name + '=', Watcher.Opened) + Length(Name) + 2,
      MaxInt);
    Result := Copy(Result, 1, Pos('&', Result + '&') - 1);
  end;

begin
  Lines := TStringList.Create;
  Lines.LoadFromFile(Tests + '/ai-token.txt');
  Keys := TJson.Parse(Lines[0]);
  Claims := CheckIdToken(Lines[1], 'client-1', 'n-1', Keys.Find('keys'), 1800000000);
  CheckText('user-1', TextOf(Member(Claims, 'sub')), 'an ID token with a right signature');
  Claims.Free;
  Check(CheckIdToken(Lines[1], 'client-2', 'n-1', Keys.Find('keys'), 1800000000) = nil,
    'a token for another program');
  Check(CheckIdToken(Lines[1], 'client-1', 'n-2', Keys.Find('keys'), 1800000000) = nil,
    'a token of another sign-in');
  Check(CheckIdToken(Lines[1], 'client-1', 'n-1', Keys.Find('keys'), 4202444800) = nil,
    'a token that is too old');
  Text := Lines[1];
  I := Length(Text) - 20;
  if Text[I] = 'A' then Text[I] := 'B' else Text[I] := 'A';
  Check(CheckIdToken(Text, 'client-1', 'n-1', Keys.Find('keys'), 1800000000) = nil,
    'a token that was changed');

  { The way through the browser, up to the exchange, which OpenAI refuses here }
  Http.Fake('https://auth.openai.com/api/accounts/oauth/token', '{"error":"access_denied"}', 403);
  Connection := TAiChatGpt.Create(nil);
  Connection.OnSignedIn := Watcher.Finished;
  Watcher.Ends := 0;
  Connection.SignIn;
  Check(Pos('https://auth.openai.com/api/accounts/authorize?client_id=dynamic_agent_client&',
    Watcher.Opened) = 1, 'the page of OpenAI is opened');
  Check(Pos('code_challenge_method=S256', Watcher.Opened) > 0, 'with a challenge');
  State := Part('state');
  Port := Part('redirect_uri');
  Port := Copy(Port, Pos('127.0.0.1%3A', Port) + 12, MaxInt);
  Port := Copy(Port, 1, Pos('%2F', Port) - 1);
  ExecuteProcess('/bin/sh', ['-c', Format('(curl -s -o /dev/null --noproxy "*" ' +
    '"http://127.0.0.1:%s/auth/callback?state=wrong&code=x"; curl -s --noproxy "*" ' +
    '"http://127.0.0.1:%0:s/auth/callback?state=%1:s&code=secret&client_id=client-1" > %2:s/page) &',
    [Port, State, Folder])]);
  WaitFor(1);
  Check(Connection.SignInResult = srDenied, 'OpenAI has refused');
  Check((Pos('"', LastBody) = 0) and (Pos('code=secret', LastBody) > 0) and
    (Pos('code_verifier=', LastBody) > 0), 'the code is exchanged');
  Check(not Connection.IsSignedIn, 'nobody is signed in');

  { A connection of before, whose token has to be renewed }
  Connection.Free;
  Secrets.Values['chatgpt'] := '{"hostId":"urn:uuid:x","clientId":"client-1","callbackPath":' +
    '"/auth/callback","accessToken":"old","refreshToken":"r1","expiresAt":5}';
  Connection := TAiChatGpt.Create(nil);
  Http.StopFaking;
  Http.Fake('https://auth.openai.com/api/accounts/oauth/token',
    '{"access_token":"new","refresh_token":"r2","expires_in":3600}');
  Http.Fake('https://api.openai.com/v1/models',
    '{"models":[{"slug":"hidden","visibility":"hide"},{"slug":"gpt-x","display_name":"X"}]}');
  Http.Fake('https://api.openai.com/v1/responses',
    'data: {"type":"response.output_text.delta","delta":"{\"text\":\"Hi"}'#10 +
    'data: {"type":"response.output_text.delta","delta":"!\",\"toolCalls\":[]}"}'#10 +
    'data: {"type":"response.completed","response":{}}'#10);
  Turn := TAiChatGptTurn.Create(nil, Connection);
  Finish(Turn, 'Hello');
  CheckText('', Turn.Failure, 'ChatGPT answers');
  CheckText('Hi!', Turn.Text, 'the text of ChatGPT');
  CheckText('gpt-x', Connection.FirstModel, 'its first model');
  Check(Pos('"refreshToken":"r2"', Secrets.Values['chatgpt']) > 0, 'the new token is kept');
  Check(Pos('"store":false', LastBody) > 0, 'nothing is stored');
  Turn.Free;
  Http.StopFaking;
  Http.Fake('https://api.openai.com/v1/responses',
    '{"error":{"code":"subscription_sharing_invalid_user"}}', 403);
  Turn := TAiChatGptTurn.Create(nil, Connection);
  Finish(Turn, 'Hello');
  Check((Turn.FailureKind = afSignedOut) and not Connection.IsSignedIn,
    'a connection that was ended elsewhere');
  Turn.Free;
  Connection.Free;
  Keys.Free;
  Lines.Free;
end;

procedure TestChat;
var
  Skill: TLetters;
  Chat: TAiChat;
  I: Integer;

  procedure Ask(const Text: string; const Lines: array of string);
  var
    Line: string;
  begin
    Script.Clear;
    Sent.Clear;
    for Line in Lines do
      Script.Add(Line);
    Watcher.Ends := 0;
    Chat.Send(Text);
    WaitFor(1);
  end;

begin
  Skill := TLetters.Create;
  Chat := TAiChat.Create(nil, Skill, Watcher.Make);
  Chat.OnFinish := Watcher.Finished;
  Chat.OnStep := Watcher.Step;
  Ask('Go', ['add={"text":"a"}|add={"text":"b","times":"2"}', 'read_all={}', 'Finished']);
  CheckText('abb', Skill.Text, 'the tools have run');
  Check((Chat.RunEnd = reAnswered) and Chat.HasChanged and (Chat.History.Count = 6),
    'the conversation is kept');
  Check(Skill.Undo = 1, 'one step takes a request back');

  Ask('Go', ['add={"text":"boom"}', 'add={}', 'Sorry']);
  Check((Chat.RunEnd = reAnswered) and not Chat.HasChanged, 'errors of tools go to the model');
  Check(Pos('no such letter', Chat.History[8].Results[0].Output) > 0, 'with what went wrong');

  Ask('Go', ['!nothing ' + EmptyStreamMark, 'Again']);
  Check(Chat.RunEnd = reAnswered, 'an empty answer is asked for again');

  I := Chat.History.Count;
  Ask('Go', ['!no way']);
  Check((Chat.RunEnd = reFailed) and (Chat.Failure = 'no way') and (Chat.History.Count = I),
    'a request that failed is taken back');

  Ask('Go', ['*']);
  Check((Chat.RunEnd = reFailed) and (Sent.Count < 8), 'a model that goes round in circles');

  Ask('Go', ['add={"text":"c"}', '', 'It is done']);
  CheckText('It is done', Chat.History[Chat.History.Count - 1].Text, 'a silent model is asked');
  Check(Copy(Sent[2], 1, 2) = '0:', 'without tools');

  { A long conversation }
  Chat.Clear;
  Ask(StringOfChar('x', 200000), ['one']);
  Ask(StringOfChar('y', 100000), ['short words', 'two']);
  CheckText('plain', Sent[0], 'a long conversation is summed up');
  Check((Chat.History.Count = 4) and (Pos('short words', Chat.History[0].Text) > 0),
    'and goes on with the summary');

  { Stopped within the tools }
  Script.Clear;
  Script.Add('add={"text":"1"}|add={"text":"2"}');
  Watcher.Ends := 0;
  Watcher.Steps := 0;
  Chat.Send('Go');
  while Watcher.Steps = 0 do
    PumpTimers;
  Chat.Stop;
  Check((Chat.RunEnd = reStopped) and
    (Length(Chat.History[Chat.History.Count - 2].Results) = 2), 'every tool has a result');
  Chat.Free;
  Skill.Free;
end;

procedure TestHub;
var
  Hub: TAiHub;
  Turn: TAiTurn;
  Request: TAiRequest;

  procedure Settle;
  var
    Start: QWord;
  begin
    Start := GetTickCount64;
    while ((Hub.Connections[pkClaude].State = asChecking) or
      (Hub.Connections[pkCodex].State = asChecking)) and (GetTickCount64 - Start < 15000) do
      PumpTimers;
  end;

begin
  Secrets.Clear;
  ProgramFolders := Folder + '/bin';
  ForceDirectories(ProgramFolders);
  WriteProgram('bin/claude', 'if [ "$1" = --version ]; then echo "2.1.300 (Claude Code)"; else ' +
    'echo ''{"loggedIn":true,"authMethod":"api_key","apiProvider":"firstParty"}''; fi');
  WriteProgram('bin/codex', 'echo run >> "$0.runs"; if [ "$1" = --version ]; then echo "codex-cli ' +
    '0.170.0"; else echo "Logged in using ChatGPT" >&2; fi');
  Hub := TAiHub.Create(nil, Folder + '/ai.json');
  Check(Hub.Choose.Blocker = abChecking, 'it is not known yet');
  Hub.Refresh;
  Settle;
  Check(Hub.Connections[pkClaude].State = asMetered, 'Claude with a key');
  Check((Hub.Choose.Provider = CodexId) and (Hub.Choose.Blocker = abNotice),
    'the subscription is taken, after the notice');
  Hub.NoticeSeen := True;
  Check(Hub.Choose.Blocker = abNone, 'the notice was read');
  Hub.SetKey('anthropic', 'k');
  Check(Hub.Choose.Provider = CodexId, 'a key is not taken by itself');
  Hub.SetOff(pkCodex, True);
  Check((Hub.Choose.Provider = '') and (Hub.Choose.Blocker = abNotConnected),
    'neither a key nor a paid login is taken by itself');
  DeleteFile(Folder + '/bin/codex.runs');
  Hub.Refresh;
  Settle;
  Check(not FileExists(Folder + '/bin/codex.runs'), 'a program that is off is not started');
  Hub.Provider := CodexId;
  Check(Hub.Choose.Blocker = abOff, 'one that was chosen is not replaced');
  Hub.Provider := ClaudeCodeId;
  Check(Hub.Choose.Blocker = abMetered, 'a paid login needs a yes');
  Hub.AcceptMetered(pkClaude);
  Check((Hub.Choose.Provider = ClaudeCodeId) and Hub.Choose.IsMetered, 'and works with it');
  Hub.Provider := 'anthropic';
  Request := TAiRequest.Create;
  Turn := Hub.MakeTurn(nil, Request);
  Check((Turn is TAiAnthropicTurn) and (Request.Model <> ''), 'a key that was chosen');
  Turn.Free;
  Request.Free;
  Hub.Free;
  Hub := TAiHub.Create(nil, Folder + '/ai.json');
  Check((Hub.Provider = 'anthropic') and Hub.HasKey('anthropic') and Hub.IsOff(pkCodex) and
    Hub.NoticeSeen, 'the choices are kept');
  Check(Pos('"k"', ReadText(Folder + '/ai.json')) = 0, 'the key is not in the file');
  Hub.IsAiOff := True;
  Check(Hub.Choose.Blocker = abAiOff, 'everything is off');
  Hub.Free;
end;

begin
  Tests := ParamStr(1);
  Folder := GetTempDir(False) + 'arti-ai-tests-' + IntToStr(GetProcessID);
  ForceDirectories(Folder);
  Watcher := TWatcher.Create;
  Script := TStringList.Create;
  Sent := TStringList.Create;
  Secrets := TStringList.Create;
  OpenAddress := OpenFake;
  ReadSecret := ReadFake;
  WriteSecret := WriteFake;
  TestPieces;
  TestLogins;
  TestClaude;
  TestCodex;
  TestKeys;
  TestChatGpt;
  TestChat;
  TestHub;
  Http.StopFaking;
  RemoveWorkFolder(Folder);
  WriteLn(Format('%d checks, %d failed', [Checks, Failures]));
  if Failures > 0 then
    Halt(1);
end.
