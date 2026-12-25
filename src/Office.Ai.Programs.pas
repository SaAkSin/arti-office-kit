{ The programs of the subscriptions that people have on their computer: where they are, what they
  say about their login, and how they are started.

  Their logins are not touched. Nothing here reads a file of theirs: only what the programs say
  themselves counts, and of that only values that are listed here, a plan and an address of
  e-mail. From packages/ai-provider/src/subscription. }
unit Office.Ai.Programs;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Vcl.ExtCtrls, Vcl.LineProcess, Office.Ai.Types;

type
  TAiProgram = (pkClaude, pkCodex);

  TAiState = (asChecking, asNotInstalled, asSignedOut, asReady, asMetered, asError, asNeedsUpdate,
    asOff);

  { What is known about a way to a model }
  TAiConnection = record
    State: TAiState;
    { The program that was asked, and is started for turns }
    Path, Version: string;
    { For the settings alone. The address is not kept anywhere. }
    Plan, Account: string;
    { Which kind of login it is, from a fixed list. That it costs money is accepted for one kind. }
    LoginKind: string;
    { English, and never what a program said }
    Problem: string;
  end;

  { Asks a program about its login, without a question to a model }
  TAiProgramCheck = class(TComponent)
  private
    FFound: TStringList;
    FIndex: Integer;
    FIsDone: Boolean;
    FKind: TAiProgram;
    FOutput, FErrors: string;
    FProcess: TLineProcess;
    FStep: (csVersion, csLogin);
    FTimer: TTimer;
    FConnection: TAiConnection;
    FOnDone: TNotifyEvent;
    procedure Ask(const Parameters: array of string);
    procedure Done(State: TAiState; const Problem: string = '');
    procedure ProcessError(Sender: TObject; const Line: string);
    procedure ProcessExit(Sender: TObject);
    procedure ProcessLine(Sender: TObject; const Line: string);
    procedure ReadLogin;
    procedure ReadVersion;
    procedure TimerTick(Sender: TObject);
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Path is one that the user has chosen, or ''. OnDone can come at once. }
    procedure Start(Kind: TAiProgram; const Path: string);
    property IsDone: Boolean read FIsDone;
    property Kind: TAiProgram read FKind;
    property Connection: TAiConnection read FConnection;
    { Do not free the check in it. }
    property OnDone: TNotifyEvent read FOnDone write FOnDone;
  end;

  { "claude auth login" and the like. The program opens the browser itself. }
  TAiProgramCommand = class(TComponent)
  private
    FProcess: TLineProcess;
    FTimer: TTimer;
    FIsDone: Boolean;
    FOnDone: TNotifyEvent;
    procedure Done(Sender: TObject);
  public
    procedure Login(Kind: TAiProgram; const Path: string);
    procedure Logout(Kind: TAiProgram; const Path: string);
    procedure Stop;
    property IsDone: Boolean read FIsDone;
    { It has ended, however. A new check tells what came of it. }
    property OnDone: TNotifyEvent read FOnDone write FOnDone;
  private
    procedure Run(const Path: string; const Parameters: array of string);
  end;

const
  { The whole environment without these. Each one leads the program away from the subscription to
    another way of paying. }
  StrippedVariables: array[0..23] of string = ('ANTHROPIC_API_KEY', 'ANTHROPIC_AUTH_TOKEN',
    'ANTHROPIC_BASE_URL', 'OPENAI_API_KEY', 'OPENAI_BASE_URL', 'CLAUDE_CODE_USE_BEDROCK',
    'CLAUDE_CODE_USE_VERTEX', 'CLAUDE_CODE_USE_FOUNDRY', 'CLAUDE_CODE_USE_MANTLE',
    'CLAUDE_CODE_USE_ANTHROPIC_AWS', 'CLAUDE_CODE_USE_ANTHROPIC_GOOGLE_CLOUD',
    'ANTHROPIC_CUSTOM_HEADERS', 'ANTHROPIC_PROFILE', 'ANTHROPIC_FEDERATION_RULE_ID',
    'CODEX_API_KEY', 'CODEX_ACCESS_TOKEN', 'GEMINI_API_KEY', 'GOOGLE_API_KEY',
    'GOOGLE_GEMINI_BASE_URL', 'AGY_ADC_AUTH', 'GOOGLE_CLOUD_PROJECT', 'GOOGLE_CLOUD_QUOTA_PROJECT',
    'GOOGLE_CLOUD_LOCATION', 'GOOGLE_GENAI_USE_VERTEXAI');

  ProgramNames: array[TAiProgram] of string = ('Claude Code', 'Codex');
  ClaudeMinVersion = '2.1.248';

var
  { Tests search nowhere but here. }
  ProgramFolders: string = '';

{ Fills Found with the programs, the first one first }
procedure FindPrograms(Kind: TAiProgram; const Chosen: string; Found: TStrings);
{ Sets the program, its folder and its environment. No shell is between. }
procedure PrepareProgram(Process: TLineProcess; const Path, Folder: string);
{ Starts it. Refuses when a parameter would not arrive }
procedure StartProgram(Process: TLineProcess);
function VersionOf(const Text: string): string;
function IsVersionAtLeast(const Version, Minimum: string): Boolean;
{ What "claude auth status --json" says }
function ReadClaudeLogin(const Output: string; var Connection: TAiConnection): Boolean;
{ The line of "codex login status" }
function ReadCodexLogin(const Output: string; var Connection: TAiConnection): Boolean;
{ A new empty folder of this program, and its end }
function MakeWorkFolder(const Prefix: string): string;
procedure RemoveWorkFolder(var Folder: string);

implementation

uses
  BaseUnix, Office.Json, Paravel.Crypto;

procedure FindPrograms(Kind: TAiProgram; const Chosen: string; Found: TStrings);
const
  Names: array[TAiProgram] of string = ('claude', 'codex');
var
  Home, Folder: string;
  Folders: TStringList;
  Item: TSearchRec;
  I: Integer;

  procedure Take(const Path: string);
  var
    Info: stat;
  begin
    if (Copy(Path, 1, 1) = '/') and (Found.IndexOf(Path) < 0) and (FpStat(Path, Info) = 0) and
      FpS_ISREG(Info.st_mode) and (FpAccess(Path, X_OK) = 0) then
      Found.Add(Path);
  end;

begin
  if Chosen <> '' then
  begin
    { Only this one, so that a wrong path is not hidden by another copy }
    Take(Chosen);
    Exit;
  end;
  Folders := TStringList.Create;
  try
    Folders.StrictDelimiter := True;
    Folders.Delimiter := ':';
    if ProgramFolders <> '' then
      Folders.DelimitedText := ProgramFolders
    else
    begin
      Folders.DelimitedText := GetEnvironmentVariable('PATH');
      Home := ExcludeTrailingPathDelimiter(GetUserDir);
      { A program that Finder has started gets nearly nothing in PATH. }
      Folders.Add('/opt/homebrew/bin');
      Folders.Add('/usr/local/bin');
      Folders.Add('/opt/local/bin');
      for Folder in ['/.local/bin', '/.claude/local', '/.npm-global/bin', '/.volta/bin', '/.bun/bin',
        '/.yarn/bin', '/.asdf/shims', '/.local/share/mise/shims', '/Library/pnpm',
        '/.local/share/pnpm'] do
        Folders.Add(Home + Folder);
      if FindFirst(Home + '/.nvm/versions/node/*', faDirectory, Item) = 0 then
      begin
        repeat
          if Item.Name[1] <> '.' then
            Folders.Add(Home + '/.nvm/versions/node/' + Item.Name + '/bin');
        until FindNext(Item) <> 0;
        FindClose(Item);
      end;
    end;
    for I := 0 to Folders.Count - 1 do
      if Folders[I] <> '' then
        Take(IncludeTrailingPathDelimiter(Folders[I]) + Names[Kind]);
    if (Kind = pkCodex) and (ProgramFolders = '') then
    begin
      Take('/Applications/Codex.app/Contents/Resources/codex');
      Take('/Applications/ChatGPT.app/Contents/Resources/codex');
    end;
  finally
    Folders.Free;
  end;
end;

procedure PrepareProgram(Process: TLineProcess; const Path, Folder: string);
var
  Name: string;
begin
  Process.Executable := Path;
  Process.Directory := Folder;
  Process.Environment.Clear;
  for Name in StrippedVariables do
    Process.Environment.Add(Name + '=');
  { Programs of Node find theirs next to them. }
  Process.Environment.Add('PATH=' + ExtractFileDir(Path) + ':' + GetEnvironmentVariable('PATH'));
end;

{ TProcess ends the list at an empty parameter. What a program must not do is in that list. }
procedure StartProgram(Process: TLineProcess);
var
  I: Integer;
begin
  for I := 0 to Process.Parameters.Count - 1 do
    if Process.Parameters[I] = '' then
      raise EAiFailure.Create(afOther, 'A parameter of the program is empty');
  Process.Start;
end;

function MakeWorkFolder(const Prefix: string): string;
begin
  Result := IncludeTrailingPathDelimiter(GetTempDir(False)) + Prefix + '-' + ToHex(RandomBytes(8));
  if FpMkdir(Result, &700) <> 0 then
    raise EAiFailure.Create(afOther, 'A folder for temporary files could not be made');
end;

procedure RemoveWorkFolder(var Folder: string);

  procedure Clear(const Path: string);
  var
    Item: TSearchRec;
  begin
    if FindFirst(Path + '/*', faAnyFile or faSymLink, Item) = 0 then
    begin
      repeat
        if (Item.Name = '.') or (Item.Name = '..') then Continue;
        if (Item.Attr and faDirectory <> 0) and (Item.Attr and faSymLink = 0) then
          Clear(Path + '/' + Item.Name)
        else
          DeleteFile(Path + '/' + Item.Name);
      until FindNext(Item) <> 0;
      FindClose(Item);
    end;
    RemoveDir(Path);
  end;

begin
  if Folder <> '' then
    Clear(Folder);
  Folder := '';
end;

function VersionOf(const Text: string): string;
var
  I, J, Dots: Integer;
begin
  I := 1;
  while I <= Length(Text) do
  begin
    if Text[I] in ['0'..'9'] then
    begin
      J := I;
      Dots := 0;
      while (J <= Length(Text)) and ((Text[J] in ['0'..'9']) or (Text[J] = '.') and
        (J < Length(Text)) and (Text[J + 1] in ['0'..'9'])) do
      begin
        if Text[J] = '.' then
          Inc(Dots);
        Inc(J);
      end;
      if (Dots >= 2) and (J - I <= 32) then Exit(Copy(Text, I, J - I));
      I := J;
    end;
    Inc(I);
  end;
  Result := '';
end;

function IsVersionAtLeast(const Version, Minimum: string): Boolean;
var
  A, B: TStringArray;
  I, X, Y: Integer;
begin
  A := Version.Split(['.']);
  B := Minimum.Split(['.']);
  for I := 0 to 2 do
  begin
    X := 0;
    Y := 0;
    if I <= High(A) then
      X := StrToIntDef(A[I], 0);
    if I <= High(B) then
      Y := StrToIntDef(B[I], 0);
    if X <> Y then Exit(X > Y);
  end;
  Result := True;
end;

function Listed(const Value: string; const Values: array of string): string;
var
  Item: string;
begin
  for Item in Values do
    if Item = Value then Exit(Item);
  Result := 'unknown';
end;

function IsAddress(const Text: string): Boolean;
var
  I, At: Integer;
begin
  At := Pos('@', Text);
  Result := (At > 1) and (Length(Text) <= 254) and (Pos('@', Text, At + 1) = 0) and
    (Pos('.', Text, At + 2) > 0);
  for I := 1 to Length(Text) do
    if Text[I] in [#0..' ', '<', '>', '"', '''', #127..#255] then Exit(False);
end;

function IsPlan(const Text: string): Boolean;
var
  I: Integer;
begin
  Result := (Length(Text) in [1..32]) and (Text[1] in ['a'..'z', 'A'..'Z']);
  for I := 1 to Length(Text) do
    if not (Text[I] in ['a'..'z', 'A'..'Z', '0'..'9', '_', '-']) then Exit(False);
end;

function ReadClaudeLogin(const Output: string; var Connection: TAiConnection): Boolean;
var
  Answer: TJson;
  Method, Server, Plan: string;
begin
  Answer := FindJsonObject(Output);
  Result := (Answer <> nil) and (Answer.Find('loggedIn') <> nil) and
    (Answer.Find('loggedIn').Kind = jkBoolean);
  try
    if not Result then Exit;
    if not Answer.Find('loggedIn').AsBoolean then
    begin
      Connection.State := asSignedOut;
      Exit;
    end;
    Method := Listed(TextOf(Answer.Find('authMethod')), ['claude.ai', 'api_key', 'api_key_helper',
      'third_party', 'oauth_token']);
    Server := Listed(TextOf(Answer.Find('apiProvider')), ['firstParty', 'bedrock', 'vertex',
      'foundry', 'anthropicAws', 'anthropicGoogleCloud', 'mantle', 'gateway']);
    Plan := TextOf(Answer.Find('subscriptionType'));
    Connection.LoginKind := Method + '/' + Server;
    if IsAddress(TextOf(Answer.Find('email'))) then
      Connection.Account := TextOf(Answer.Find('email'));
    { Whatever is not certainly the subscription may cost money. }
    if (Method = 'claude.ai') and (Server = 'firstParty') and IsPlan(Plan) then
    begin
      Connection.State := asReady;
      Connection.Plan := Plan;
    end
    else
      Connection.State := asMetered;
  finally
    Answer.Free;
  end;
end;

function ReadCodexLogin(const Output: string; var Connection: TAiConnection): Boolean;
const
  Beginnings: array[0..6, 0..1] of string = (('chatgpt', 'chatgpt'), ('an api key', 'api-key'),
    ('api key', 'api-key'), ('amazon bedrock', 'bedrock'), ('workload identity',
    'workload-identity'), ('access token', 'access-token'), ('personal access token',
    'personal-access-token'));
var
  Text: string;
  I: Integer;
begin
  Text := LowerCase(Output);
  if Pos('not logged in', Text) > 0 then
  begin
    Connection.State := asSignedOut;
    Exit(True);
  end;
  I := Pos('logged in using ', Text);
  Result := I > 0;
  if not Result then Exit;
  Text := Copy(Text, I + 16, 60);
  Connection.LoginKind := 'unknown';
  for I := 0 to High(Beginnings) do
    if Copy(Text, 1, Length(Beginnings[I, 0])) = Beginnings[I, 0] then
      Connection.LoginKind := Beginnings[I, 1];
  if Connection.LoginKind = 'chatgpt' then
    Connection.State := asReady
  else
    Connection.State := asMetered;
end;

{ TAiProgramCheck }

constructor TAiProgramCheck.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FFound := TStringList.Create;
  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 20000;
  FTimer.OnTimer := TimerTick;
end;

destructor TAiProgramCheck.Destroy;
begin
  if FProcess <> nil then
    FProcess.Kill;
  FFound.Free;
  inherited Destroy;
end;

procedure TAiProgramCheck.Start(Kind: TAiProgram; const Path: string);
begin
  FKind := Kind;
  FConnection := Default(TAiConnection);
  FFound.Clear;
  FIndex := 0;
  FIsDone := False;
  FindPrograms(Kind, Path, FFound);
  if FFound.Count = 0 then
  begin
    Done(asNotInstalled);
    Exit;
  end;
  FTimer.Enabled := True;
  FStep := csVersion;
  Ask(['--version']);
end;

procedure TAiProgramCheck.Ask(const Parameters: array of string);
var
  Text: string;
  Old: TLineProcess;
begin
  FOutput := '';
  FErrors := '';
  Old := FProcess;
  FProcess := TLineProcess.Create(Self);
  { It may be the one whose event this is. }
  if Old <> nil then
    Old.OnExit := nil;
  FProcess.OnLine := ProcessLine;
  FProcess.OnErrorLine := ProcessError;
  FProcess.OnExit := ProcessExit;
  PrepareProgram(FProcess, FFound[FIndex], GetTempDir(False));
  for Text in Parameters do
    FProcess.Parameters.Add(Text);
  try
    StartProgram(FProcess);
    FProcess.CloseInput;
  except
    on Exception do
      Done(asError, ProgramNames[FKind] + ' could not be run');
  end;
end;

procedure TAiProgramCheck.Done(State: TAiState; const Problem: string);
begin
  if FIsDone then Exit;
  FIsDone := True;
  FTimer.Enabled := False;
  FConnection.State := State;
  FConnection.Problem := Problem;
  if (FProcess <> nil) and FProcess.Running then
  begin
    FProcess.OnExit := nil;
    FProcess.Stop;
  end;
  if Assigned(FOnDone) then
    FOnDone(Self);
end;

procedure TAiProgramCheck.TimerTick(Sender: TObject);
begin
  Done(asError, ProgramNames[FKind] + ' did not answer within 20 seconds');
end;

procedure TAiProgramCheck.ProcessLine(Sender: TObject; const Line: string);
begin
  if Length(FOutput) < 65536 then
    FOutput := FOutput + Line + #10;
end;

procedure TAiProgramCheck.ProcessError(Sender: TObject; const Line: string);
begin
  if Length(FErrors) < 65536 then
    FErrors := FErrors + Line + #10;
end;

procedure TAiProgramCheck.ProcessExit(Sender: TObject);
begin
  if FIsDone then Exit;
  if FStep = csVersion then
    ReadVersion
  else
    ReadLogin;
end;

procedure TAiProgramCheck.ReadVersion;
begin
  FConnection.Path := FFound[FIndex];
  FConnection.Version := VersionOf(FOutput);
  if (FKind = pkClaude) and ((FConnection.Version = '') or
    not IsVersionAtLeast(FConnection.Version, ClaudeMinVersion)) then
  begin
    { Another copy may be newer. }
    if FIndex + 1 < FFound.Count then
    begin
      Inc(FIndex);
      Ask(['--version']);
    end
    else if FConnection.Version = '' then
      Done(asError, 'Claude Code did not report its version')
    else
      Done(asNeedsUpdate, Format('Claude Code %s is too old; version %s or newer is required',
        [FConnection.Version, ClaudeMinVersion]));
    Exit;
  end;
  FStep := csLogin;
  if FKind = pkClaude then
    Ask(['auth', 'status', '--json'])
  else
    Ask(['login', 'status']);
end;

procedure TAiProgramCheck.ReadLogin;
var
  IsRead: Boolean;
  Text: string;
begin
  if FKind = pkClaude then
    IsRead := ReadClaudeLogin(FOutput, FConnection)
  else
    IsRead := ReadCodexLogin(FErrors + FOutput, FConnection);
  if IsRead then
  begin
    Done(FConnection.State);
    Exit;
  end;
  Text := LowerCase(FErrors + FOutput);
  if ((Pos('unknown command', Text) > 0) or (Pos('unknown option', Text) > 0) or
    (Pos('unrecognized', Text) > 0) or (Pos('unexpected argument', Text) > 0)) and
    (FConnection.Version <> '') then
    Done(asNeedsUpdate, ProgramNames[FKind] + ' is too old to report its login status')
  else
    Done(asError, Format('%s did not report its login status (exit code %d)',
      [ProgramNames[FKind], FProcess.ExitCode]));
end;

{ TAiProgramCommand }

procedure TAiProgramCommand.Run(const Path: string; const Parameters: array of string);
var
  Text: string;
begin
  FProcess := TLineProcess.Create(Self);
  FProcess.OnExit := Done;
  PrepareProgram(FProcess, Path, GetTempDir(False));
  for Text in Parameters do
    FProcess.Parameters.Add(Text);
  { People take a while in the browser, but not for ever. }
  FTimer := TTimer.Create(Self);
  FTimer.Interval := 10 * 60000;
  FTimer.OnTimer := Done;
  StartProgram(FProcess);
end;

procedure TAiProgramCommand.Login(Kind: TAiProgram; const Path: string);
begin
  if Kind = pkClaude then
    Run(Path, ['auth', 'login'])
  else
    Run(Path, ['login']);
end;

procedure TAiProgramCommand.Logout(Kind: TAiProgram; const Path: string);
begin
  if Kind = pkClaude then
    Run(Path, ['auth', 'logout'])
  else
    Run(Path, ['logout']);
end;

procedure TAiProgramCommand.Stop;
begin
  Done(nil);
end;

procedure TAiProgramCommand.Done(Sender: TObject);
begin
  if FIsDone then Exit;
  FIsDone := True;
  if FTimer <> nil then
    FTimer.Enabled := False;
  if (FProcess <> nil) and FProcess.Running then
    FProcess.Stop;
  if Assigned(FOnDone) then
    FOnDone(Self);
end;

end.
