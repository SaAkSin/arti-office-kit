{ Which ways to a model there are, and which one a request goes.

  The user chooses, or leaves it to the program ("auto"). By itself the program only takes a
  subscription, never a key or a login that costs money for each request; and one that was chosen
  and does not work is not replaced by another one. From packages/ai-provider and
  docs/business-rules.md. }
unit Office.Ai.Hub;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Json, Office.Ai.Types, Office.Ai.Programs,
  Office.Ai.ChatGpt, Office.Ai.Keys;

const
  AutoProvider = 'auto';
  ClaudeCodeId = 'claude-code';
  ChatGptId = 'chatgpt';
  CodexId = 'codex';

type
  { Why a request cannot go }
  TAiBlocker = (abNone, abChecking, abNotConnected, abMetered, abOff, abNotice, abAiOff);

  TAiChoice = record
    { '' when there is none }
    Provider: string;
    Blocker: TAiBlocker;
    { It costs money for each request. }
    IsMetered: Boolean;
  end;

  TAiHub = class(TComponent)
  private
    FFileName: string;
    FProvider: string;
    FValues: TStringList;
    FKeys: TStringList;
    FIsAiOff, FNoticeSeen: Boolean;
    FConnections: array[TAiProgram] of TAiConnection;
    FChecks: array[TAiProgram] of TAiProgramCheck;
    FLogins: array[TAiProgram] of TAiProgramCommand;
    FIsLoggingOut: array[TAiProgram] of Boolean;
    FLoginFailed: array[TAiProgram] of Boolean;
    FChatGpt: TAiChatGpt;
    FListing: TAiTurn;
    FListingOf: string;
    FListeners: array of TNotifyEvent;
    FOld: TObjectList;
    procedure CheckDone(Sender: TObject);
    procedure Discard(Item: TComponent);
    function GetConnection(Kind: TAiProgram): TAiConnection;
    function GetValue(const Name: string): string;
    procedure Listed(Sender: TObject);
    procedure LoginDone(Sender: TObject);
    procedure Save;
    procedure SetAiOff(Value: Boolean);
    procedure SetNoticeSeen(Value: Boolean);
    procedure SetProvider(const Value: string);
    procedure SetValue(const Name, Value: string);
    procedure SourceChanged(Sender: TObject);
    procedure Tell;
  public
    { FileName is where the choices are kept. Keys are in the keychain. }
    constructor Create(AOwner: TComponent; const FileName: string); reintroduce;
    destructor Destroy; override;

    { Asks the programs that are not switched off }
    procedure Refresh; overload;
    procedure Refresh(Kind: TAiProgram); overload;
    procedure Login(Kind: TAiProgram);
    procedure CancelLogin(Kind: TAiProgram);
    { For the whole computer, not this program alone }
    procedure Logout(Kind: TAiProgram);
    function IsLoggingIn(Kind: TAiProgram): Boolean;
    { It is over, and there still is no login. }
    function LoginFailed(Kind: TAiProgram): Boolean;
    { A program that is off is not started for anything. }
    function IsOff(Kind: TAiProgram): Boolean;
    procedure SetOff(Kind: TAiProgram; Value: Boolean);
    { The login costs money for each request, and the user has agreed to this kind of it. }
    function IsMeteredAccepted(Kind: TAiProgram): Boolean;
    procedure AcceptMetered(Kind: TAiProgram);

    function HasKey(const Preset: string): Boolean;
    { '' takes it away. Raises EPasswordStore }
    procedure SetKey(const Preset, Key: string);
    { A key provider that has all that it needs }
    function IsReady(const Provider: string): Boolean;

    { Where a request would go now. Batch is for work of many requests. }
    function Choose: TAiChoice;
    { For TAiChat and the jobs }
    function MakeTurn(Owner: TComponent; Request: TAiRequest): TAiTurn;
    { Asks for the models of a provider, unless they are known. The listeners are told. }
    procedure WantModels(const Provider: string);
    { Lines with a name, a tab and what people call it }
    function ModelsOf(const Provider: string): string;
    { The model that a request takes, or '' for that of the provider }
    function ModelOf(const Provider: string): string;
    procedure SetModel(const Provider, Model: string);
    function EffortOf(const Provider: string): string;
    procedure SetEffort(const Provider, Effort: string);
    function AddressOf(const Preset: string): string;
    procedure SetAddress(const Preset, Url: string);

    { Something may be different. }
    procedure Listen(Event: TNotifyEvent);
    procedure Unlisten(Event: TNotifyEvent);

    { 'auto', one of the subscriptions or the name of a preset }
    property Provider: string read FProvider write SetProvider;
    property Connections[Kind: TAiProgram]: TAiConnection read GetConnection;
    property ChatGpt: TAiChatGpt read FChatGpt;
    { No part of the program that asks a model shows. }
    property IsAiOff: Boolean read FIsAiOff write SetAiOff;
    { Whether the user has read where the text of documents goes }
    property NoticeSeen: Boolean read FNoticeSeen write SetNoticeSeen;
  end;

function ProgramOf(const Provider: string; out Kind: TAiProgram): Boolean;
function IsSubscription(const Provider: string): Boolean;
{ What people call it }
function ProviderTitle(const Provider: string): string;

implementation

uses
  Vcl.PasswordStore, Office.Ai.Claude, Office.Ai.Codex, Office.Ai.Secrets;

const
  ProgramIds: array[TAiProgram] of string = (ClaudeCodeId, CodexId);

function ProgramOf(const Provider: string; out Kind: TAiProgram): Boolean;
begin
  Result := (Provider = ClaudeCodeId) or (Provider = CodexId);
  Kind := pkClaude;
  if Provider = CodexId then
    Kind := pkCodex;
end;

function IsSubscription(const Provider: string): Boolean;
begin
  Result := (Provider = ClaudeCodeId) or (Provider = ChatGptId) or (Provider = CodexId);
end;

function ProviderTitle(const Provider: string): string;
begin
  if Provider = AutoProvider then Exit('자동');
  if Provider = ClaudeCodeId then Exit('Claude');
  if Provider = ChatGptId then Exit('ChatGPT');
  if Provider = CodexId then Exit('Codex');
  if FindPreset(Provider) >= 0 then Exit(AiPresets[FindPreset(Provider)].Title);
  Result := '';
end;

constructor TAiHub.Create(AOwner: TComponent; const FileName: string);
var
  Data, List: TJson;
  Text: TStringStream;
  I: Integer;
begin
  inherited Create(AOwner);
  FFileName := FileName;
  FProvider := AutoProvider;
  FValues := TStringList.Create;
  FKeys := TStringList.Create;
  FOld := TObjectList.Create(True);
  Text := TStringStream.Create('');
  Data := nil;
  try
    try
      if FileExists(FileName) then
        Text.LoadFromFile(FileName);
      Data := FindJsonObject(Text.DataString);
    except
      on Exception do Data := nil;
    end;
    if (TextOf(Member(Data, 'provider')) <> '') and
      (ProviderTitle(TextOf(Member(Data, 'provider'))) <> '') then
      FProvider := TextOf(Data.Find('provider'));
    List := Member(Data, 'values');
    if IsRecord(List) then
      for I := 0 to List.Count - 1 do
        if IsText(List[I]) then
          FValues.Values[List.Keys[I]] := List[I].AsString;
    List := Member(Data, 'keys');
    if IsList(List) then
      for I := 0 to List.Count - 1 do
        if FindPreset(TextOf(List[I])) >= 0 then
          FKeys.Add(TextOf(List[I]));
  finally
    Data.Free;
    Text.Free;
  end;
  FIsAiOff := GetValue('aiOff') = '1';
  FNoticeSeen := GetValue('notice') = '1';
  FChatGpt := TAiChatGpt.Create(Self);
  FChatGpt.OnChange := SourceChanged;
end;

destructor TAiHub.Destroy;
begin
  FListeners := nil;
  FValues.Free;
  FKeys.Free;
  inherited Destroy;
  FOld.Free;
end;

{ Something that may still be within its own event }
procedure TAiHub.Discard(Item: TComponent);
begin
  if Item = nil then Exit;
  { Those of before are surely done with theirs. }
  FOld.Clear;
  RemoveComponent(Item);
  FOld.Add(Item);
end;

procedure TAiHub.Save;
var
  Data, List: TJson;
  Text: TStringStream;
  I: Integer;
begin
  Data := TJson.CreateObject;
  Text := nil;
  try
    Data.Put('provider', FProvider);
    List := TJson.CreateObject;
    { Lists of models change from one day to the next. }
    for I := 0 to FValues.Count - 1 do
      if Pos('models.', FValues.Names[I]) <> 1 then
        List.Put(FValues.Names[I], FValues.ValueFromIndex[I]);
    Data.Put('values', List);
    List := TJson.CreateArray;
    for I := 0 to FKeys.Count - 1 do
      List.Add(TJson.CreateString(FKeys[I]));
    Data.Put('keys', List);
    Text := TStringStream.Create(Data.ToText);
    try
      ForceDirectories(ExtractFileDir(FFileName));
      Text.SaveToFile(FFileName + '.new');
      if not RenameFile(FFileName + '.new', FFileName) then
        DeleteFile(FFileName + '.new');
    except
      { The choice holds until the program ends. }
      on Exception do;
    end;
  finally
    Text.Free;
    Data.Free;
  end;
end;

function TAiHub.GetValue(const Name: string): string;
begin
  Result := FValues.Values[Name];
end;

procedure TAiHub.SetValue(const Name, Value: string);
begin
  if GetValue(Name) = Value then Exit;
  FValues.Values[Name] := Value;
  Save;
end;

procedure TAiHub.Tell;
var
  List: array of TNotifyEvent;
  I: Integer;
begin
  List := Copy(FListeners);
  for I := 0 to High(List) do
    List[I](Self);
end;

procedure TAiHub.Listen(Event: TNotifyEvent);
begin
  SetLength(FListeners, Length(FListeners) + 1);
  FListeners[High(FListeners)] := Event;
end;

procedure TAiHub.Unlisten(Event: TNotifyEvent);
var
  I, J: Integer;
begin
  J := 0;
  for I := 0 to High(FListeners) do
    if (TMethod(FListeners[I]).Data <> TMethod(Event).Data) or
      (TMethod(FListeners[I]).Code <> TMethod(Event).Code) then
    begin
      FListeners[J] := FListeners[I];
      Inc(J);
    end;
  SetLength(FListeners, J);
end;

procedure TAiHub.SourceChanged(Sender: TObject);
begin
  FValues.Values['models.' + ChatGptId] := '';
  Tell;
end;

procedure TAiHub.SetProvider(const Value: string);
begin
  if (Value = FProvider) or (ProviderTitle(Value) = '') then Exit;
  FProvider := Value;
  Save;
  Tell;
end;

procedure TAiHub.SetAiOff(Value: Boolean);
var
  Kind: TAiProgram;
begin
  if Value = FIsAiOff then Exit;
  FIsAiOff := Value;
  if Value then
  begin
    SetValue('aiOff', '1');
    for Kind := Low(TAiProgram) to High(TAiProgram) do
      CancelLogin(Kind);
    FChatGpt.CancelSignIn;
  end
  else
  begin
    SetValue('aiOff', '');
    Refresh;
  end;
  Tell;
end;

procedure TAiHub.SetNoticeSeen(Value: Boolean);
begin
  FNoticeSeen := Value;
  if Value then
    SetValue('notice', '1')
  else
    SetValue('notice', '');
  Tell;
end;

function TAiHub.GetConnection(Kind: TAiProgram): TAiConnection;
begin
  Result := FConnections[Kind];
  if IsOff(Kind) then
    Result.State := asOff;
end;

function TAiHub.IsOff(Kind: TAiProgram): Boolean;
begin
  Result := GetValue('off.' + ProgramIds[Kind]) = '1';
end;

procedure TAiHub.SetOff(Kind: TAiProgram; Value: Boolean);
begin
  if Value = IsOff(Kind) then Exit;
  if Value then
  begin
    SetValue('off.' + ProgramIds[Kind], '1');
    CancelLogin(Kind);
    if FChecks[Kind] <> nil then
    begin
      FChecks[Kind].OnDone := nil;
      FreeAndNil(FChecks[Kind]);
    end;
  end
  else
  begin
    SetValue('off.' + ProgramIds[Kind], '');
    Refresh(Kind);
  end;
  Tell;
end;

procedure TAiHub.Refresh;
var
  Kind: TAiProgram;
begin
  for Kind := Low(TAiProgram) to High(TAiProgram) do
    Refresh(Kind);
end;

procedure TAiHub.Refresh(Kind: TAiProgram);
begin
  if IsOff(Kind) or FIsAiOff or (FChecks[Kind] <> nil) then Exit;
  FConnections[Kind].State := asChecking;
  FChecks[Kind] := TAiProgramCheck.Create(Self);
  FChecks[Kind].OnDone := CheckDone;
  FChecks[Kind].Start(Kind, GetValue('path.' + ProgramIds[Kind]));
  Tell;
end;

procedure TAiHub.CheckDone(Sender: TObject);
var
  Kind: TAiProgram;
  Check: TAiProgramCheck;
begin
  Check := Sender as TAiProgramCheck;
  Kind := Check.Kind;
  FConnections[Kind] := Check.Connection;
  FChecks[Kind] := nil;
  Discard(Check);
  if FConnections[Kind].State in [asReady, asMetered] then
    FLoginFailed[Kind] := False;
  { It was agreed to for another kind of login. }
  if (FConnections[Kind].State in [asReady, asMetered, asSignedOut]) and
    (GetValue('metered.' + ProgramIds[Kind]) <> FConnections[Kind].LoginKind) then
    SetValue('metered.' + ProgramIds[Kind], '');
  Tell;
end;

function TAiHub.IsMeteredAccepted(Kind: TAiProgram): Boolean;
begin
  Result := (FConnections[Kind].LoginKind <> '') and
    (GetValue('metered.' + ProgramIds[Kind]) = FConnections[Kind].LoginKind);
end;

procedure TAiHub.AcceptMetered(Kind: TAiProgram);
begin
  if FConnections[Kind].State <> asMetered then Exit;
  SetValue('metered.' + ProgramIds[Kind], FConnections[Kind].LoginKind);
  Tell;
end;

procedure TAiHub.Login(Kind: TAiProgram);
begin
  if IsOff(Kind) or (FConnections[Kind].Path = '') then Exit;
  CancelLogin(Kind);
  { It may become another account. }
  SetValue('metered.' + ProgramIds[Kind], '');
  FLoginFailed[Kind] := False;
  FIsLoggingOut[Kind] := False;
  FLogins[Kind] := TAiProgramCommand.Create(Self);
  FLogins[Kind].OnDone := LoginDone;
  try
    FLogins[Kind].Login(Kind, FConnections[Kind].Path);
  except
    on Exception do LoginDone(FLogins[Kind]);
  end;
  Tell;
end;

procedure TAiHub.Logout(Kind: TAiProgram);
begin
  if IsOff(Kind) or (FConnections[Kind].Path = '') then Exit;
  CancelLogin(Kind);
  SetValue('metered.' + ProgramIds[Kind], '');
  FIsLoggingOut[Kind] := True;
  FConnections[Kind].State := asChecking;
  FLogins[Kind] := TAiProgramCommand.Create(Self);
  FLogins[Kind].OnDone := LoginDone;
  try
    FLogins[Kind].Logout(Kind, FConnections[Kind].Path);
  except
    on Exception do LoginDone(FLogins[Kind]);
  end;
  Tell;
end;

procedure TAiHub.LoginDone(Sender: TObject);
var
  Kind: TAiProgram;
begin
  for Kind := Low(TAiProgram) to High(TAiProgram) do
    if (FLogins[Kind] <> nil) and (FLogins[Kind] = Sender) then
    begin
      FLoginFailed[Kind] := not FIsLoggingOut[Kind];
      Discard(FLogins[Kind]);
      FLogins[Kind] := nil;
      SetValue('models.' + ProgramIds[Kind], '');
      Refresh(Kind);
    end;
end;

procedure TAiHub.CancelLogin(Kind: TAiProgram);
var
  Command: TAiProgramCommand;
begin
  Command := FLogins[Kind];
  if Command = nil then Exit;
  FLogins[Kind] := nil;
  Command.OnDone := nil;
  Command.Free;
  Refresh(Kind);
  Tell;
end;

function TAiHub.IsLoggingIn(Kind: TAiProgram): Boolean;
begin
  Result := (FLogins[Kind] <> nil) and not FIsLoggingOut[Kind];
end;

function TAiHub.LoginFailed(Kind: TAiProgram): Boolean;
begin
  Result := FLoginFailed[Kind] and (FConnections[Kind].State = asSignedOut);
end;

function TAiHub.HasKey(const Preset: string): Boolean;
begin
  Result := FKeys.IndexOf(Preset) >= 0;
end;

procedure TAiHub.SetKey(const Preset, Key: string);
begin
  if FindPreset(Preset) < 0 then Exit;
  WriteSecret('key-' + Preset, Trim(Key));
  if FKeys.IndexOf(Preset) >= 0 then
    FKeys.Delete(FKeys.IndexOf(Preset));
  if Trim(Key) <> '' then
    FKeys.Add(Preset);
  Save;
  Tell;
end;

function TAiHub.AddressOf(const Preset: string): string;
begin
  Result := GetValue('address.' + Preset);
end;

procedure TAiHub.SetAddress(const Preset, Url: string);
begin
  if (Url <> '') and not IsBaseUrl(Url) then
    raise EAiFailure.Create(afOther, 'The address of the provider is not valid');
  SetValue('address.' + Preset, Url);
  Tell;
end;

function TAiHub.IsReady(const Provider: string): Boolean;
var
  Kind: TAiProgram;
  Index: Integer;
begin
  if ProgramOf(Provider, Kind) then
    Exit(Connections[Kind].State = asReady);
  if Provider = ChatGptId then Exit(FChatGpt.IsSignedIn);
  Index := FindPreset(Provider);
  if Index < 0 then Exit(False);
  { A server of one's own often has no key. }
  if AiPresets[Index].BaseUrl = '' then
    Result := (AddressOf(Provider) <> '') and (ModelOf(Provider) <> '')
  else
    Result := HasKey(Provider);
end;

function TAiHub.Choose: TAiChoice;
var
  Kind: TAiProgram;
  Id: string;
begin
  Result.Provider := '';
  Result.Blocker := abNotConnected;
  Result.IsMetered := False;
  if FIsAiOff then
  begin
    Result.Blocker := abAiOff;
    Exit;
  end;
  if FProvider = AutoProvider then
  begin
    for Id in [ClaudeCodeId, ChatGptId, CodexId] do
      if IsReady(Id) then
      begin
        Result.Provider := Id;
        Break;
      end
      { Its turn comes first, so that the answer is waited for. }
      else if ProgramOf(Id, Kind) and (Connections[Kind].State = asChecking) then
      begin
        Result.Blocker := abChecking;
        Exit;
      end;
    if Result.Provider = '' then Exit;
  end
  else
  begin
    if ProgramOf(FProvider, Kind) then
      case Connections[Kind].State of
        asReady: Result.Provider := FProvider;
        asChecking: Result.Blocker := abChecking;
        asOff: Result.Blocker := abOff;
        asMetered:
          if IsMeteredAccepted(Kind) then
          begin
            Result.Provider := FProvider;
            Result.IsMetered := True;
          end
          else
            Result.Blocker := abMetered;
      end
    else if IsReady(FProvider) then
    begin
      Result.Provider := FProvider;
      Result.IsMetered := FProvider <> ChatGptId;
    end;
    if Result.Provider = '' then Exit;
  end;
  Result.Blocker := abNone;
  if IsSubscription(Result.Provider) and not FNoticeSeen then
    Result.Blocker := abNotice;
end;

function TAiHub.ModelOf(const Provider: string): string;
begin
  Result := GetValue('model.' + Provider);
  if (Result = '') and (FindPreset(Provider) >= 0) then
    Result := AiPresets[FindPreset(Provider)].Model;
end;

procedure TAiHub.SetModel(const Provider, Model: string);
begin
  SetValue('model.' + Provider, Trim(Model));
  Tell;
end;

function TAiHub.EffortOf(const Provider: string): string;
begin
  Result := GetValue('effort.' + Provider);
end;

procedure TAiHub.SetEffort(const Provider, Effort: string);
begin
  if (Effort = '') or IsEffort(Effort) then
    SetValue('effort.' + Provider, Effort);
  Tell;
end;

function TAiHub.MakeTurn(Owner: TComponent; Request: TAiRequest): TAiTurn;
var
  Choice: TAiChoice;
  Id: string;
begin
  Choice := Choose;
  case Choice.Blocker of
    abChecking, abNotConnected: raise EAiFailure.Create(afSignedOut, 'No AI is connected');
    abMetered: raise EAiFailure.Create(afMetered, 'The login costs money for each request');
    abOff, abAiOff: raise EAiFailure.Create(afOff, 'The program is switched off in this app');
    abNotice: raise EAiFailure.Create(afOther, 'The notice was not read yet');
  end;
  Id := Choice.Provider;
  if Request.Model = '' then
    Request.Model := ModelOf(Id);
  if Request.Effort = '' then
    Request.Effort := EffortOf(Id);
  if Id = ClaudeCodeId then
    Result := TAiClaudeTurn.Create(Owner, FConnections[pkClaude].Path)
  else if Id = CodexId then
  begin
    Result := TAiCodexTurn.Create(Owner, FConnections[pkCodex].Path);
    TAiCodexTurn(Result).AllowsMetered := Choice.IsMetered;
  end
  else if Id = ChatGptId then
    Result := TAiChatGptTurn.Create(Owner, FChatGpt)
  else
    Result := CreateKeyTurn(Owner, Id, ReadSecret('key-' + Id), AddressOf(Id), Request.Model);
end;

function TAiHub.ModelsOf(const Provider: string): string;
var
  Name: string;
begin
  if Provider = ChatGptId then Exit(FChatGpt.Models);
  Result := GetValue('models.' + Provider).Replace('|', #10).Replace('=', #9);
  if (Result = '') and (FindPreset(Provider) >= 0) then
    for Name in AiPresets[FindPreset(Provider)].Models.Split([' ']) do
      if Name <> '' then
        Result := Result + Name + #9 + Name + #10;
end;

procedure TAiHub.WantModels(const Provider: string);
var
  Kind: TAiProgram;
begin
  if FIsAiOff then Exit;
  if Provider = ChatGptId then
  begin
    if FChatGpt.IsSignedIn and (FChatGpt.Models = '') then
      FChatGpt.Prepare(Listed);
    Exit;
  end;
  if not ProgramOf(Provider, Kind) or (FListing <> nil) or (GetValue('models.' + Provider) <> '') or
    not (Connections[Kind].State in [asReady]) then Exit;
  if Kind = pkClaude then
  begin
    FListing := TAiClaudeTurn.Create(Self, FConnections[Kind].Path);
    TAiClaudeTurn(FListing).IsModels := True;
  end
  else
  begin
    FListing := TAiCodexTurn.Create(Self, FConnections[Kind].Path);
    TAiCodexTurn(FListing).IsModels := True;
  end;
  FListingOf := Provider;
  FListing.OnFinish := Listed;
  FListing.Start(nil);
end;

procedure TAiHub.Listed(Sender: TObject);
var
  Turn: TAiTurn;
begin
  if (FListing <> nil) and (Sender = FListing) then
  begin
    Turn := FListing;
    FListing := nil;
    if Turn.Failure = '' then
      FValues.Values['models.' + FListingOf] :=
        Trim(Turn.Text).Replace('=', '-').Replace(#9, '=').Replace(#10, '|');
    Discard(Turn);
  end;
  Tell;
end;

end.
