{ What a conversation with a model is made of, for all of the ways to reach one.

  A turn is one question to a model and its answer. It runs beside the window: it is begun, tells
  what comes by events in the main thread, and ends with OnFinish. The ways themselves are in
  Office.Ai.Claude, Office.Ai.Codex, Office.Ai.ChatGpt and Office.Ai.Keys. }
unit Office.Ai.Types;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Vcl.ExtCtrls, Office.Json;

type
  TAiProvider = (apNone, apClaudeCode, apChatGpt, apCodex, apAnthropic, apOpenAi, apGemini,
    apCompatible);

  { Why a turn has failed, as far as the window has something to say about it }
  TAiFailureKind = (afOther, afSignedOut, afRateLimit, afOverloaded, afNetwork, afTimeout,
    afNeedsUpdate, afNotInstalled, afUnsafeTools, afMetered, afOff);

  EAiFailure = class(Exception)
  private
    FKind: TAiFailureKind;
    FResetsAt: Int64;
  public
    constructor Create(AKind: TAiFailureKind; const Text: string; AResetsAt: Int64 = 0);
    property Kind: TAiFailureKind read FKind;
    { When a limit ends, in seconds since 1970, or 0 }
    property ResetsAt: Int64 read FResetsAt;
  end;

  TAiImage = record
    Base64, Mime: string;
  end;
  TAiImages = array of TAiImage;

  { A tool that the model wants to have run }
  TAiCall = class
  public
    Id, Name: string;
    { Never nil }
    Input: TJson;
    { Why the input could not be read, or '' }
    InputError: string;
    { The answer was cut off within the input. }
    Truncated: Boolean;
    { Something of the provider that has to go back with the call }
    Signature: string;
    { Takes AInput over. Without one, the input is empty. }
    constructor Create(const AId, AName: string; AInput: TJson = nil);
    destructor Destroy; override;
    function Clone: TAiCall;
  end;

  TAiCalls = class(TObjectList)
  private
    function GetCall(Index: Integer): TAiCall;
  public
    property Calls[Index: Integer]: TAiCall read GetCall; default;
  end;

  TAiToolResult = record
    Id, Name, Output: string;
    IsError: Boolean;
  end;

  TAiRole = (arUser, arAssistant, arTool);

  TAiMessage = class
  private
    FCalls: TAiCalls;
  public
    Role: TAiRole;
    Text: string;
    Images: TAiImages;
    { What a model thought, for those that want it back }
    Reasoning: string;
    Results: array of TAiToolResult;
    constructor Create(ARole: TAiRole; const AText: string = '');
    destructor Destroy; override;
    procedure AddResult(const Id, Name, Output: string; IsError: Boolean);
    { Bytes, more or less }
    function Size: Integer;
    property Calls: TAiCalls read FCalls;
  end;

  TAiMessages = class(TObjectList)
  private
    function GetMessage(Index: Integer): TAiMessage;
  public
    function AddText(Role: TAiRole; const Text: string): TAiMessage;
    function Size: Integer;
    property Messages[Index: Integer]: TAiMessage read GetMessage; default;
  end;

  { A tool as the model gets to know it. Schema is a JSON Schema of an object. }
  TAiTool = class
  public
    Name, Description: string;
    Schema: TJson;
    { Schema is the text of the JSON. }
    constructor Create(const AName, ADescription, ASchema: string);
    destructor Destroy; override;
  end;

  TAiTools = class(TObjectList)
  private
    function GetTool(Index: Integer): TAiTool;
  public
    procedure AddTool(const Name, Description, Schema: string);
    function Find(const Name: string): TAiTool;
    { "name, name" }
    function Names: string;
    property Tools[Index: Integer]: TAiTool read GetTool; default;
  end;

  TAiRequest = class
  public
    System: string;
    { Both belong to the caller and are only read while the turn begins. Tools can be nil. }
    Messages: TAiMessages;
    Tools: TAiTools;
    { Empty is what the provider takes by itself. }
    Model, Effort: string;
    MaxTokens: Integer;
    { Only a text is asked for: a translation, a summary. The answer is that text and no more. }
    IsPlain: Boolean;
    constructor Create;
  end;

  TAiTextEvent = procedure(Sender: TObject; const Text: string) of object;

  TAiTurn = class(TComponent)
  private
    FCalls: TAiCalls;
    FText, FStopReason, FFailure: string;
    FFailureKind: TAiFailureKind;
    FResetsAt: Int64;
    FInputTokens, FOutputTokens: Int64;
    FIsDone: Boolean;
    FWatch: TTimer;
    FLastSign: QWord;
    FPatience: Cardinal;
    FOnText, FOnThought: TAiTextEvent;
    FOnFinish: TNotifyEvent;
    procedure WatchTick(Sender: TObject);
  protected
    { Gives up when nothing has come for this long. Touch tells that something has. }
    procedure Watch(Milliseconds: Cardinal);
    procedure Touch;
    { Something went wrong, or all has come. Only the first one counts. }
    procedure Fail(Kind: TAiFailureKind; const Text: string; AResetsAt: Int64 = 0);
    procedure FailWith(E: Exception);
    procedure Finish;
    { Stops what is running. Called once, whatever has ended the turn }
    procedure Halt_(IsDone: Boolean); virtual; abstract;
    procedure TellText(const Delta: string);
    procedure TellThought(const Delta: string);
    procedure SetStopReason(const Value: string);
    procedure SetTokens(Input, Output: Int64);
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Everything that goes wrong is told by OnFinish, also at once. }
    procedure Start(Request: TAiRequest); virtual; abstract;
    { Ends it without another event }
    procedure Cancel;
    { A server that is busy can be asked again. Programs do that by themselves. }
    function CanRepeat: Boolean; virtual;
    property IsDone: Boolean read FIsDone;
    { All of the text until now }
    property Text: string read FText;
    { Belong to the turn. There are none before it has finished. }
    property Calls: TAiCalls read FCalls;
    { "max_tokens" when the answer was cut off }
    property StopReason: string read FStopReason;
    { '' when it went well. English, with nothing that belongs into a window }
    property Failure: string read FFailure;
    property FailureKind: TAiFailureKind read FFailureKind;
    property ResetsAt: Int64 read FResetsAt;
    { -1 when nobody said }
    property InputTokens: Int64 read FInputTokens;
    property OutputTokens: Int64 read FOutputTokens;
    property OnText: TAiTextEvent read FOnText write FOnText;
    property OnThought: TAiTextEvent read FOnThought write FOnThought;
    { It can come from within Start. Do not free the turn in it. }
    property OnFinish: TNotifyEvent read FOnFinish write FOnFinish;
  end;

const
  { A run tells these by the text of a failure, and tries the turn again. }
  EmptyStreamMark = '(empty stream)';
  ArgumentsDropMark = 'while sending tool arguments';

  MaxToolJson = 512000;
  MaxTurnCalls = 100;

{ A new name for a call and the like }
function NewAiId(const Prefix: string): string;
{ At most this many bytes, and no half letter at the end }
function CutText(const Text: string; Bytes: Integer): string;
{ The input of a tool. Quotes that were not escaped are mended. The result is never nil. }
function ParseToolInput(const Json: string; out Problem: string): TJson;
{ The first object in a text that may have other words around it, or nil }
function FindJsonObject(const Text: string): TJson;
{ Keys and passwords that somebody has pasted by accident do not leave the computer. }
function HideSecrets(const Text: string): string;
{ A name of a model that can be a parameter of a program and a part of an address }
function IsModelName(const Name: string): Boolean;
function IsEffort(const Name: string): Boolean;

implementation

uses
  Paravel.Crypto;

function NewAiId(const Prefix: string): string;
begin
  Result := Prefix + '-' + ToHex(RandomBytes(12));
end;

function CutText(const Text: string; Bytes: Integer): string;
begin
  if Length(Text) <= Bytes then Exit(Text);
  while (Bytes > 0) and (Ord(Text[Bytes + 1]) and $C0 = $80) do
    Dec(Bytes);
  Result := Copy(Text, 1, Bytes);
end;

{ A quote within a text that nothing of JSON follows was meant to be a letter. }
function MendQuotes(const Json: string): string;
var
  I, J: Integer;
  InText: Boolean;
begin
  Result := '';
  InText := False;
  I := 1;
  while I <= Length(Json) do
  begin
    if InText and (Json[I] = '\') then
    begin
      Result := Result + Copy(Json, I, 2);
      Inc(I, 2);
      Continue;
    end;
    if Json[I] = '"' then
      if not InText then
        InText := True
      else
      begin
        J := I + 1;
        while (J <= Length(Json)) and (Json[J] in [' ', #9, #10, #13]) do
          Inc(J);
        if (J > Length(Json)) or (Json[J] in [',', '}', ']', ':']) then
          InText := False
        else
          Result := Result + '\';
      end;
    Result := Result + Json[I];
    Inc(I);
  end;
end;

function ParseToolInput(const Json: string; out Problem: string): TJson;
var
  Text: string;
begin
  Problem := '';
  if Trim(Json) = '' then Exit(TJson.CreateObject);
  Result := nil;
  try
    Result := TJson.Parse(Json);
  except
    on E: EJsonError do
    begin
      Text := E.Message;
      try
        Result := TJson.Parse(MendQuotes(Json));
      except
        on EJsonError do
          Problem := Text + '; raw: ' + CutText(Json, 500);
      end;
    end;
  end;
  if (Result <> nil) and not IsRecord(Result) then
  begin
    FreeAndNil(Result);
    Problem := 'tool input must be a JSON object; raw: ' + CutText(Json, 500);
  end;
  if Result = nil then
    Result := TJson.CreateObject;
end;

function FindJsonObject(const Text: string): TJson;
var
  First, Last: Integer;
begin
  Result := nil;
  First := Pos('{', Text);
  Last := Length(Text);
  while (Last > 0) and (Text[Last] <> '}') do
    Dec(Last);
  if (First = 0) or (Last < First) then Exit;
  try
    Result := TJson.Parse(Copy(Text, First, Last - First + 1));
  except
    on EJsonError do Result := nil;
  end;
  if (Result <> nil) and not IsRecord(Result) then
    FreeAndNil(Result);
end;

function HideSecrets(const Text: string): string;
const
  Word_ = ['A'..'Z', 'a'..'z', '0'..'9', '_'];
  Prefixes: array[0..11] of string = ('sk-', 'AIza', 'ghp_', 'secret_', 'xoxa-', 'xoxb-', 'xoxe-',
    'xoxo-', 'xoxp-', 'xoxr-', 'xoxs-', 'github_pat_');
  Names: array[0..3] of string = ('password', 'passwd', 'secret_key', 'private_key');
var
  Lower: string;

  procedure HideKeys;
  var
    First, Last, I: Integer;
  begin
    repeat
      First := Pos('-----BEGIN ', Result);
      while (First > 0) and (Pos('PRIVATE KEY-----', Copy(Result, First, 60)) = 0) do
        First := Pos('-----BEGIN ', Result, First + 5);
      if First = 0 then Exit;
      Last := Pos('-----END ', Result, First);
      if Last > 0 then
      begin
        I := Pos('PRIVATE KEY-----', Result, Last);
        if I > 0 then
          Last := I + 16
        else
          Last := 0;
      end;
      if Last = 0 then
      begin
        { The end is missing: all lines that look like a part of it }
        Last := Pos('PRIVATE KEY-----', Result, First) + 16;
        while (Last <= Length(Result)) and
          (Result[Last] in ['A'..'Z', 'a'..'z', '0'..'9', '+', '/', '=', #10, #13]) do
          Inc(Last);
      end;
      Result := Copy(Result, 1, First - 1) + '[REDACTED_PRIVATE_KEY]' + Copy(Result, Last, MaxInt);
    until False;
  end;

  procedure HideTokens;
  var
    I, First, Last: Integer;
  begin
    for I := 0 to High(Prefixes) do
    begin
      First := Pos(Prefixes[I], Result);
      while First > 0 do
      begin
        Last := First + Length(Prefixes[I]);
        while (Last <= Length(Result)) and (Result[Last] in Word_ + ['-']) do
          Inc(Last);
        if ((First = 1) or not (Result[First - 1] in Word_)) and
          (Last - First - Length(Prefixes[I]) >= 16) then
        begin
          Result := Copy(Result, 1, First - 1) + '[REDACTED_API_KEY]' + Copy(Result, Last, MaxInt);
          Last := First + 18;
        end;
        First := Pos(Prefixes[I], Result, Last);
      end;
    end;
    for I := 0 to 1 do
    begin
      First := Pos(Copy('AKIAASIA', I * 4 + 1, 4), Result);
      while First > 0 do
      begin
        Last := First + 4;
        while (Last <= Length(Result)) and (Result[Last] in ['A'..'Z', '0'..'9']) do
          Inc(Last);
        if (Last - First = 20) and ((First = 1) or not (Result[First - 1] in Word_)) and
          ((Last > Length(Result)) or not (Result[Last] in Word_)) then
          Result := Copy(Result, 1, First - 1) + '[REDACTED_API_KEY]' + Copy(Result, Last, MaxInt);
        First := Pos(Copy('AKIAASIA', I * 4 + 1, 4), Result, First + 4);
      end;
    end;
  end;

  { scheme://user:password@host }
  procedure HideAddresses;
  var
    First, Colon, Last: Integer;
  begin
    First := Pos('://', Result);
    while First > 0 do
    begin
      Colon := 0;
      Last := First + 3;
      while (Last <= Length(Result)) and not (Result[Last] in [#0..' ', '/', '@']) do
      begin
        if (Result[Last] = ':') and (Colon = 0) then
          Colon := Last;
        Inc(Last);
      end;
      if (Colon > First + 3) and (Last <= Length(Result)) and (Result[Last] = '@') and
        (Last > Colon + 1) then
        Result := Copy(Result, 1, Colon) + '[REDACTED_CREDENTIALS]' + Copy(Result, Last, MaxInt);
      First := Pos('://', Result, First + 3);
    end;
  end;

  { password = "..." and password: abc123 }
  procedure HidePasswords;
  var
    I, First, Start, Last, J: Integer;
    Quote: Char;
    IsPlainWord: Boolean;
  begin
    for I := 0 to High(Names) do
    begin
      Lower := LowerCase(Result);
      First := Pos(Names[I], Lower);
      while First > 0 do
      begin
        Start := First + Length(Names[I]);
        J := Start;
        while (J <= Length(Result)) and (Result[J] in [' ', #9, #10, #13]) do
          Inc(J);
        if (J <= Length(Result)) and (Result[J] in [':', '=']) then
        begin
          Inc(J);
          while (J <= Length(Result)) and (Result[J] in [' ', #9, #10, #13]) do
            Inc(J);
          Last := 0;
          if (J <= Length(Result)) and (Result[J] in ['"', '''']) then
          begin
            Quote := Result[J];
            Last := Pos(Quote, Result, J + 1);
            if Last <= J + 1 then
              Last := 0
            else
              Inc(Last);
          end
          else if (First = 1) or (Result[First - 1] <> '/') then
          begin
            Last := J;
            IsPlainWord := True;
            while (Last <= Length(Result)) and not (Result[Last] in [#0..' ', '"', '''', ',', ';']) do
            begin
              if not (Result[Last] in ['A'..'Z', 'a'..'z']) then
                IsPlainWord := False;
              Inc(Last);
            end;
            if (Last - J < 6) or IsPlainWord or (Copy(Result, J, 10) = '[REDACTED_') then
              Last := 0;
          end;
          if Last > 0 then
          begin
            Result := Copy(Result, 1, J - 1) + '[REDACTED_SECURE_TOKEN]' + Copy(Result, Last, MaxInt);
            Lower := LowerCase(Result);
            Start := J + 23;
          end;
        end;
        First := Pos(Names[I], Lower, Start);
      end;
    end;
  end;

begin
  Result := Text;
  HideKeys;
  HideTokens;
  HideAddresses;
  HidePasswords;
end;

function IsModelName(const Name: string): Boolean;
var
  I: Integer;
begin
  Result := (Length(Name) in [1..128]) and (Name[1] in ['A'..'Z', 'a'..'z', '0'..'9']);
  for I := 2 to Length(Name) do
    if not (Name[I] in ['A'..'Z', 'a'..'z', '0'..'9', '.', '_', ':', '[', ']', '-', '/', '@']) then
      Exit(False);
  if Pos('..', Name) > 0 then
    Result := False;
end;

function IsEffort(const Name: string): Boolean;
begin
  Result := (Name = 'low') or (Name = 'medium') or (Name = 'high') or (Name = 'xhigh') or
    (Name = 'max');
end;

{ EAiFailure }

constructor EAiFailure.Create(AKind: TAiFailureKind; const Text: string; AResetsAt: Int64);
begin
  inherited Create(Text);
  FKind := AKind;
  FResetsAt := AResetsAt;
end;

{ TAiCall }

constructor TAiCall.Create(const AId, AName: string; AInput: TJson);
begin
  inherited Create;
  Id := AId;
  Name := AName;
  Input := AInput;
  if Input = nil then
    Input := TJson.CreateObject;
end;

destructor TAiCall.Destroy;
begin
  Input.Free;
  inherited Destroy;
end;

function TAiCall.Clone: TAiCall;
begin
  Result := TAiCall.Create(Id, Name, Input.Clone);
  Result.InputError := InputError;
  Result.Truncated := Truncated;
  Result.Signature := Signature;
end;

function TAiCalls.GetCall(Index: Integer): TAiCall;
begin
  Result := TAiCall(Items[Index]);
end;

{ TAiMessage }

constructor TAiMessage.Create(ARole: TAiRole; const AText: string);
begin
  inherited Create;
  FCalls := TAiCalls.Create(True);
  Role := ARole;
  Text := AText;
end;

destructor TAiMessage.Destroy;
begin
  FCalls.Free;
  inherited Destroy;
end;

procedure TAiMessage.AddResult(const Id, Name, Output: string; IsError: Boolean);
var
  I: Integer;
begin
  I := Length(Results);
  SetLength(Results, I + 1);
  Results[I].Id := Id;
  Results[I].Name := Name;
  Results[I].Output := Output;
  Results[I].IsError := IsError;
end;

function TAiMessage.Size: Integer;
var
  I: Integer;
begin
  Result := Length(Text);
  for I := 0 to High(Results) do
    Inc(Result, Length(Results[I].Output) + 40);
  for I := 0 to High(Images) do
    Inc(Result, Length(Images[I].Base64));
  for I := 0 to Calls.Count - 1 do
    Inc(Result, Length(Calls[I].Input.ToText) + 40);
end;

function TAiMessages.GetMessage(Index: Integer): TAiMessage;
begin
  Result := TAiMessage(Items[Index]);
end;

function TAiMessages.AddText(Role: TAiRole; const Text: string): TAiMessage;
begin
  Result := TAiMessage.Create(Role, Text);
  Add(Result);
end;

function TAiMessages.Size: Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to Count - 1 do
    Inc(Result, Messages[I].Size);
end;

{ TAiTool }

constructor TAiTool.Create(const AName, ADescription, ASchema: string);
begin
  inherited Create;
  Name := AName;
  Description := ADescription;
  Schema := TJson.Parse(ASchema);
end;

destructor TAiTool.Destroy;
begin
  Schema.Free;
  inherited Destroy;
end;

function TAiTools.GetTool(Index: Integer): TAiTool;
begin
  Result := TAiTool(Items[Index]);
end;

procedure TAiTools.AddTool(const Name, Description, Schema: string);
begin
  if Find(Name) <> nil then
    raise Exception.Create('There is already a tool ' + Name);
  Add(TAiTool.Create(Name, Description, Schema));
end;

function TAiTools.Find(const Name: string): TAiTool;
var
  I: Integer;
begin
  for I := 0 to Count - 1 do
    if Tools[I].Name = Name then Exit(Tools[I]);
  Result := nil;
end;

function TAiTools.Names: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Count - 1 do
  begin
    if I > 0 then
      Result := Result + ', ';
    Result := Result + Tools[I].Name;
  end;
end;

constructor TAiRequest.Create;
begin
  inherited Create;
  MaxTokens := 32000;
end;

{ TAiTurn }

constructor TAiTurn.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FCalls := TAiCalls.Create(True);
  FInputTokens := -1;
  FOutputTokens := -1;
end;

destructor TAiTurn.Destroy;
begin
  Cancel;
  FCalls.Free;
  inherited Destroy;
end;

function TAiTurn.CanRepeat: Boolean;
begin
  Result := False;
end;

procedure TAiTurn.Watch(Milliseconds: Cardinal);
begin
  FPatience := Milliseconds;
  Touch;
  if FWatch = nil then
  begin
    FWatch := TTimer.Create(Self);
    FWatch.Interval := 500;
    FWatch.OnTimer := WatchTick;
  end;
end;

procedure TAiTurn.Touch;
begin
  FLastSign := GetTickCount64;
end;

procedure TAiTurn.WatchTick(Sender: TObject);
begin
  if FIsDone then
    FWatch.Enabled := False
  else if GetTickCount64 - FLastSign > FPatience then
    Fail(afTimeout, Format('The model sent nothing for %d seconds', [FPatience div 1000]));
end;

procedure TAiTurn.Fail(Kind: TAiFailureKind; const Text: string; AResetsAt: Int64);
begin
  if FIsDone then Exit;
  FIsDone := True;
  FFailure := Text;
  if FFailure = '' then
    FFailure := 'The model did not answer';
  FFailureKind := Kind;
  FResetsAt := AResetsAt;
  FCalls.Clear;
  Halt_(False);
  if Assigned(FOnFinish) then
    FOnFinish(Self);
end;

procedure TAiTurn.FailWith(E: Exception);
begin
  if E is EAiFailure then
    Fail(EAiFailure(E).Kind, E.Message, EAiFailure(E).ResetsAt)
  else
    Fail(afOther, E.Message);
end;

procedure TAiTurn.Finish;
begin
  if FIsDone then Exit;
  FIsDone := True;
  Halt_(True);
  if Assigned(FOnFinish) then
    FOnFinish(Self);
end;

procedure TAiTurn.Cancel;
begin
  if FIsDone then Exit;
  FIsDone := True;
  Halt_(False);
end;

procedure TAiTurn.TellText(const Delta: string);
begin
  if FIsDone or (Delta = '') then Exit;
  FText := FText + Delta;
  if Assigned(FOnText) then
    FOnText(Self, Delta);
end;

procedure TAiTurn.TellThought(const Delta: string);
begin
  if FIsDone or (Delta = '') then Exit;
  if Assigned(FOnThought) then
    FOnThought(Self, Delta);
end;

procedure TAiTurn.SetStopReason(const Value: string);
begin
  FStopReason := Value;
end;

procedure TAiTurn.SetTokens(Input, Output: Int64);
begin
  if Input >= 0 then
    FInputTokens := Input;
  if Output >= 0 then
    FOutputTokens := Output;
end;

end.
