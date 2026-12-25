{ ChatGPT without a program of OpenAI: this program has registered itself with "Sign in with
  ChatGPT" and got tokens of its own, which draw on the plan of the account.

  The page to sign in is that of OpenAI, in the browser of the system; no password is ever seen
  here. The tokens are in the keychain and go to OpenAI alone. From
  packages/ai-provider/src/chatgpt (decision 0081). }
unit Office.Ai.ChatGpt;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Vcl.ExtCtrls, Office.Json, Office.Ai.Types, Office.Ai.Turn, Office.Ai.Http;

type
  TAiSignInResult = (srDone, srCancelled, srTimeout, srDenied, srNoPlan, srNetwork);

  TAiChatGpt = class;

  { Waits on 127.0.0.1 for the browser to come back }
  TAiLoopback = class(TComponent)
  private
    FSocket: LongInt;
    FClients: array of record
      Socket: LongInt;
      Data: string;
      Since: QWord;
    end;
    FPort: Word;
    FPath: string;
    FState: string;
    FTimer: TTimer;
    FQuery: TStringList;
    FOnArrive: TNotifyEvent;
    procedure TimerTick(Sender: TObject);
    function Answer(const Head: string): string;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Nothing but the path with this state is taken. }
    procedure Listen(const Path, State: string);
    procedure Close;
    property Port: Word read FPort;
    { What came behind the question mark }
    property Query: TStringList read FQuery;
    property OnArrive: TNotifyEvent read FOnArrive write FOnArrive;
  end;

  TAiChatGpt = class(TComponent)
  private
    { The record of the keychain }
    FHostId, FClientId, FCallback, FSubject, FAccess, FRefresh, FIdToken: string;
    FExpires: Int64;
    FIsLoaded: Boolean;
    FAccount, FFirstModel, FModels: string;
    FCall: TAiHttpCall;
    FLoopback: TAiLoopback;
    FTimer: TTimer;
    { Of a sign-in that runs }
    FVerifier, FNonce, FCode, FNewClient, FNewCallback: string;
    FNewTokens: TJson;
    FIsSecondTry, FIsSigningIn: Boolean;
    { Those that wait for a token }
    FWaiting: array of TNotifyEvent;
    FRefreshing: TAiHttpCall;
    FListing: TAiHttpCall;
    FProblem: EAiFailure;
    FOnChange: TNotifyEvent;
    FOnSignedIn: TNotifyEvent;
    FResult: TAiSignInResult;
    FAgentName: string;
    procedure Authorize;
    procedure CallbackArrived(Sender: TObject);
    procedure EndSignIn(Value: TAiSignInResult);
    procedure ExchangeCode;
    procedure Exchanged(Sender: TObject);
    procedure KeysCame(Sender: TObject);
    procedure ListCame(Sender: TObject);
    procedure Load;
    procedure Refreshed(Sender: TObject);
    procedure Save;
    procedure SignInTimeout(Sender: TObject);
    procedure TakeSession(Tokens: TJson);
    procedure TellWaiting;
    procedure WantModels;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { Opens the browser. OnSignedIn tells how it went. }
    procedure SignIn;
    procedure CancelSignIn;
    { Tells OpenAI too, when it can be reached }
    procedure SignOut;
    { OpenAI does not take the token any more. }
    procedure DropSession;
    function IsSignedIn: Boolean;
    { Ready is called when there is a token and a list of models, or a problem; also at once. }
    procedure Prepare(Ready: TNotifyEvent);
    procedure Forget(Ready: TNotifyEvent);
    property Token: string read FAccess;
    { nil when Prepare went well }
    property Problem: EAiFailure read FProblem;
    { The first model of the plan }
    property FirstModel: string read FFirstModel;
    { Lines with a name, a tab and what people call it }
    property Models: string read FModels;
    property IsSigningIn: Boolean read FIsSigningIn;
    { The address, to be shown. It is in no file. }
    property Account: string read FAccount;
    property SignInResult: TAiSignInResult read FResult;
    { The name that people see on the page of OpenAI }
    property AgentName: string read FAgentName write FAgentName;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnSignedIn: TNotifyEvent read FOnSignedIn write FOnSignedIn;
  end;

  TAiChatGptTurn = class(TAiHttpTurn)
  private
    FConnection: TAiChatGpt;
    FIsPlain, FIsAsked: Boolean;
    FModel: string;
    FInput: TJson;
    FTools: TAiTools;
    FScanner: TTurnTextScanner;
    FRaw: string;
    procedure ConnectionReady(Sender: TObject);
    procedure ServerFailed(Status: Integer; Error: TJson);
  protected
    procedure Halt_(IsDone: Boolean); override;
    procedure HandleEvent(Event: TJson); override;
    procedure HandleEnd; override;
    procedure HandleRefusal(Status: Integer; const Body: string); override;
    procedure EndTurn(IsCut: Boolean);
  public
    constructor Create(AOwner: TComponent; Connection: TAiChatGpt); reintroduce;
    destructor Destroy; override;
    procedure Start(Request: TAiRequest); override;
  end;

  TOpenAddress = procedure(const Url: string);

const
  ChatGptIssuer = 'https://auth.openai.com';
  ChatGptTokenUrl = ChatGptIssuer + '/api/accounts/oauth/token';
  ChatGptKeysUrl = ChatGptIssuer + '/.well-known/jwks.json';
  ChatGptApi = 'https://api.openai.com/v1';
  { The use of the plan has to be allowed on the page. }
  ChatGptPlanScope = 'chatgpt.tokens.use.direct';

var
  { Opens a page in the browser. Tests put another one here. }
  OpenAddress: TOpenAddress;

{ The words of an ID token when it was signed by one of Keys (RS256), is of OpenAI, for this
  client, not too old and of this sign-in. Otherwise nil }
function CheckIdToken(const Token, ClientId, Nonce: string; Keys: TJson; Now_: Int64): TJson;
{ A list of models as the server gives it, as lines }
function ChatGptModels(const Body: string): string;

implementation

uses
  BaseUnix, Sockets, DateUtils, Paravel.Crypto, Office.Ai.Secrets;

const
  SecretName = 'chatgpt';
  CallbackPath = '/auth/callback';
  Scopes = 'openid profile email offline_access resource.invoke ' + ChatGptPlanScope;

function UnixNow: Int64;
begin
  Result := DateTimeToUnix(LocalTimeToUniversal(Now));
end;

function Encoded(const Text: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Text) do
    if Text[I] in ['A'..'Z', 'a'..'z', '0'..'9', '-', '.', '_', '~'] then
      Result := Result + Text[I]
    else
      Result := Result + '%' + IntToHex(Ord(Text[I]), 2);
end;

function Decoded(const Text: string): string;
var
  I, Code: Integer;
begin
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    if (Text[I] = '%') and (I + 2 <= Length(Text)) then
    begin
      Code := StrToIntDef('$' + Copy(Text, I + 1, 2), -1);
      if Code >= 0 then
      begin
        Result := Result + Chr(Code);
        Inc(I, 3);
        Continue;
      end;
    end;
    if Text[I] = '+' then
      Result := Result + ' '
    else
      Result := Result + Text[I];
    Inc(I);
  end;
end;

function Form(const Values: array of string): string;
var
  I: Integer;
begin
  Result := '';
  I := 0;
  while I < High(Values) do
  begin
    if Result <> '' then
      Result := Result + '&';
    Result := Result + Values[I] + '=' + Encoded(Values[I + 1]);
    Inc(I, 2);
  end;
end;

function ToUrl64(const Bytes: string): string;
begin
  Result := ToBase64(Bytes).Replace('+', '-').Replace('/', '_').Replace('=', '');
end;

function FromUrl64(const Text: string): string;
begin
  Result := Text.Replace('-', '+').Replace('_', '/');
  while Length(Result) mod 4 <> 0 do
    Result := Result + '=';
  Result := FromBase64(Result);
end;

procedure OpenInBrowser(const Url: string);
begin
  if Pos('https://', Url) <> 1 then Exit;
{$ifdef Darwin}
  SysUtils.ExecuteProcess('/usr/bin/open', [Url]);
{$else}
  SysUtils.ExecuteProcess('/usr/bin/xdg-open', [Url]);
{$endif}
end;

{ RSA, to check signatures only. Numbers are lists of 32 bits, the lowest first. }
type
  TBig = array of Cardinal;

function BigOf(const Bytes: string; Size: Integer): TBig;
var
  I, Place: Integer;
begin
  Result := nil;
  SetLength(Result, Size);
  for I := 0 to Length(Bytes) - 1 do
  begin
    Place := Length(Bytes) - 1 - I;
    if I div 4 < Size then
      Result[I div 4] := Result[I div 4] or (Cardinal(Ord(Bytes[Place + 1])) shl (I mod 4 * 8));
  end;
end;

function BigCompare(const A, B: TBig): Integer;
var
  I: Integer;
begin
  for I := High(A) downto 0 do
    if A[I] <> B[I] then
      if A[I] > B[I] then Exit(1) else Exit(-1);
  Result := 0;
end;

procedure BigSubtract(var A: TBig; const B: TBig);
var
  I: Integer;
  Value: Int64;
  Borrow: Int64;
begin
  Borrow := 0;
  for I := 0 to High(A) do
  begin
    Value := Int64(A[I]) - B[I] - Borrow;
    Borrow := Ord(Value < 0);
    A[I] := Cardinal(Value and $FFFFFFFF);
  end;
end;

{ A := A * 2 + B, without what is more than N. A and B are less than N, whose highest word is 0. }
procedure BigStep(var A: TBig; const B, N: TBig; Add: Boolean);
var
  I: Integer;
  Value, Carry: QWord;
begin
  Carry := 0;
  for I := 0 to High(A) do
  begin
    Value := QWord(A[I]) * 2 + Carry;
    A[I] := Cardinal(Value and $FFFFFFFF);
    Carry := Value shr 32;
  end;
  if BigCompare(A, N) >= 0 then
    BigSubtract(A, N);
  if not Add then Exit;
  Carry := 0;
  for I := 0 to High(A) do
  begin
    Value := QWord(A[I]) + B[I] + Carry;
    A[I] := Cardinal(Value and $FFFFFFFF);
    Carry := Value shr 32;
  end;
  if BigCompare(A, N) >= 0 then
    BigSubtract(A, N);
end;

function BigMultiply(const A, B, N: TBig): TBig;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Length(N));
  for I := Length(B) * 32 - 1 downto 0 do
    BigStep(Result, A, N, (B[I div 32] shr (I mod 32)) and 1 = 1);
end;

function IsSignedBy(const Data, Signature, Modulus, Exponent: string): Boolean;
const
  { "This is SHA-256", as the standard writes it }
  Prefix = #$30#$31#$30#$0D#$06#$09#$60#$86#$48#$01#$65#$03#$04#$02#$01#$05#$00#$04#$20;
var
  N, Base, Value, Wanted: TBig;
  Size, I: Integer;
  Text: RawByteString;
begin
  Result := False;
  { Only the usual exponent, and nothing shorter than what is safe today }
  if (Exponent <> #1#0#1) or (Length(Modulus) < 256) or (Length(Modulus) > 1024) or
    (Length(Signature) <> Length(Modulus)) then Exit;
  Size := (Length(Modulus) + 3) div 4 + 1;
  N := BigOf(Modulus, Size);
  Base := BigOf(Signature, Size);
  if BigCompare(Base, N) >= 0 then Exit;
  Value := Copy(Base);
  for I := 1 to 16 do
    Value := BigMultiply(Value, Value, N);
  Value := BigMultiply(Value, Base, N);
  Text := Prefix;
  Text := #0#1 + StringOfChar(#$FF, Length(Modulus) - 3 - Length(Text) - 32) + #0 + Text +
    Sha256(Data);
  Wanted := BigOf(Text, Size);
  Result := BigCompare(Value, Wanted) = 0;
end;

function CheckIdToken(const Token, ClientId, Nonce: string; Keys: TJson; Now_: Int64): TJson;
var
  Parts: TStringArray;
  Head, Claims, Audience: TJson;
  Signature: string;
  I: Integer;
  IsRight: Boolean;
begin
  Result := nil;
  Parts := Token.Split(['.']);
  if (Length(Parts) <> 3) or not IsList(Keys) then Exit;
  Head := ParseAll(FromUrl64(Parts[0]));
  Claims := ParseAll(FromUrl64(Parts[1]));
  Signature := FromUrl64(Parts[2]);
  try
    if not IsRecord(Head) or not IsRecord(Claims) or (TextOf(Head.Find('alg')) <> 'RS256') then Exit;
    IsRight := False;
    for I := 0 to Keys.Count - 1 do
      if not IsRight and (TextOf(Member(Keys[I], 'kty')) = 'RSA') and
        ((TextOf(Head.Find('kid')) = '') or
        (TextOf(Keys[I].Find('kid')) = TextOf(Head.Find('kid')))) then
        IsRight := IsSignedBy(Parts[0] + '.' + Parts[1], Signature,
          FromUrl64(TextOf(Keys[I].Find('n'))), FromUrl64(TextOf(Keys[I].Find('e'))));
    if not IsRight or (TextOf(Claims.Find('iss')) <> ChatGptIssuer) then Exit;
    Audience := Claims.Find('aud');
    IsRight := TextOf(Audience) = ClientId;
    if IsList(Audience) then
      for I := 0 to Audience.Count - 1 do
        if TextOf(Audience[I]) = ClientId then
          IsRight := True;
    { Clocks may be some minutes slow. }
    if not IsRight or (ClientId = '') or not IsNumber(Claims.Find('exp')) or
      (Claims.Find('exp').AsNumber + 300 < Now_) then Exit;
    if (Nonce <> '') and (TextOf(Claims.Find('nonce')) <> Nonce) then Exit;
    if TextOf(Claims.Find('sub')) = '' then Exit;
    Result := Claims;
    Claims := nil;
  finally
    Head.Free;
    Claims.Free;
  end;
end;

function ChatGptModels(const Body: string): string;
var
  Answer, List: TJson;
  I: Integer;
  Name, Seen: string;
begin
  Result := '';
  Answer := FindJsonObject(Body);
  if Answer = nil then Exit;
  try
    List := Answer.Find('models');
    if not IsList(List) then
      List := Answer.Find('data');
    if not IsList(List) then Exit;
    for I := 0 to List.Count - 1 do
    begin
      Seen := TextOf(Member(List[I], 'visibility'), 'list');
      Name := TextOf(Member(List[I], 'slug'), TextOf(Member(List[I], 'id')));
      if (Seen = 'list') and IsModelName(Name) then
        Result := Result + Name + #9 + CutText(TextOf(List[I].Find('display_name'), Name)
          .Replace(#10, ' '), 80) + #10;
    end;
  finally
    Answer.Free;
  end;
end;

{ TAiLoopback }

constructor TAiLoopback.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FSocket := -1;
  FQuery := TStringList.Create;
end;

destructor TAiLoopback.Destroy;
begin
  Close;
  FQuery.Free;
  inherited Destroy;
end;

procedure TAiLoopback.Listen(const Path, State: string);
var
  Address: TInetSockAddr;
  Size: TSockLen;
begin
  Close;
  FPath := Path;
  FState := State;
  FSocket := fpSocket(AF_INET, SOCK_STREAM, 0);
  if FSocket < 0 then
    raise EAiFailure.Create(afOther, 'No port could be opened for the browser');
  FillChar(Address, SizeOf(Address), 0);
  Address.sin_family := AF_INET;
  { This computer alone. Nobody in the network reaches it. }
  Address.sin_addr := StrToNetAddr('127.0.0.1');
  Size := SizeOf(Address);
  if (fpBind(FSocket, @Address, Size) <> 0) or (fpListen(FSocket, 8) <> 0) or
    (fpGetSockName(FSocket, @Address, @Size) <> 0) then
  begin
    Close;
    raise EAiFailure.Create(afOther, 'No port could be opened for the browser');
  end;
  FpFcntl(FSocket, F_SETFL, FpFcntl(FSocket, F_GETFL) or O_NONBLOCK);
  FpFcntl(FSocket, F_SETFD, 1);
  FPort := ntohs(Address.sin_port);
  if FTimer = nil then
  begin
    FTimer := TTimer.Create(Self);
    FTimer.Interval := 50;
    FTimer.OnTimer := TimerTick;
  end;
  FTimer.Enabled := True;
end;

procedure TAiLoopback.Close;
var
  I: Integer;
begin
  if FTimer <> nil then
    FTimer.Enabled := False;
  for I := 0 to High(FClients) do
    CloseSocket(FClients[I].Socket);
  FClients := nil;
  if FSocket >= 0 then
    CloseSocket(FSocket);
  FSocket := -1;
end;

{ The page that is left in the browser. '' is for anything that is not what is waited for. }
function TAiLoopback.Answer(const Head: string): string;
var
  Target, Part, Text: string;
  I: Integer;
begin
  Result := '';
  if Copy(Head, 1, 4) <> 'GET ' then Exit;
  Target := Copy(Head, 5, Pos(' ', Head, 5) - 5);
  I := Pos('?', Target);
  if (I = 0) or (Copy(Target, 1, I - 1) <> FPath) then Exit;
  FQuery.Clear;
  for Part in Copy(Target, I + 1, MaxInt).Split(['&']) do
    FQuery.Values[Copy(Part, 1, Pos('=', Part) - 1)] :=
      Decoded(Copy(Part, Pos('=', Part) + 1, MaxInt));
  if (FState = '') or (FQuery.Values['state'] <> FState) then Exit;
  Text := '연결을 마무리하고 있습니다. 이 창을 닫고 아띠 오피스로 돌아가세요.';
  if FQuery.Values['error'] <> '' then
    Text := '연결하지 못했습니다. 이 창을 닫고 아띠 오피스에서 다시 시도하세요.';
  Result := '<!doctype html><html lang="ko"><meta charset="utf-8"><title>아띠 오피스</title>' +
    '<body style="font:16px sans-serif;margin:15vh auto;max-width:30em;text-align:center">' +
    Text + '</body></html>';
end;

procedure TAiLoopback.TimerTick(Sender: TObject);
var
  I, Count, Client: LongInt;
  Buffer: array[0..4095] of Char;
  Page, Reply: string;
  HasArrived, IsOver: Boolean;
begin
  repeat
    Client := fpAccept(FSocket, nil, nil);
    if Client >= 0 then
    begin
      FpFcntl(Client, F_SETFL, FpFcntl(Client, F_GETFL) or O_NONBLOCK);
      SetLength(FClients, Length(FClients) + 1);
      FClients[High(FClients)].Socket := Client;
      FClients[High(FClients)].Since := GetTickCount64;
    end;
  until Client < 0;
  HasArrived := False;
  for I := High(FClients) downto 0 do
  begin
    Count := fpRecv(FClients[I].Socket, @Buffer, SizeOf(Buffer), 0);
    if Count > 0 then
    begin
      SetString(Page, PChar(@Buffer), Count);
      FClients[I].Data := FClients[I].Data + Page;
    end;
    IsOver := (Count = 0) or (Length(FClients[I].Data) > 32768) or
      (GetTickCount64 - FClients[I].Since > 5000);
    if (Pos(#13#10#13#10, FClients[I].Data) > 0) and not HasArrived then
    begin
      Page := Answer(FClients[I].Data);
      HasArrived := Page <> '';
      if HasArrived then
        Reply := 'HTTP/1.1 200 OK'#13#10'Content-Type: text/html; charset=utf-8'#13#10 +
          'Content-Security-Policy: default-src ''none''; style-src ''unsafe-inline'''#13#10
      else
        Reply := 'HTTP/1.1 404 Not Found'#13#10;
      Reply := Reply + 'Cache-Control: no-store'#13#10'Connection: close'#13#10 +
        Format('Content-Length: %d'#13#10#13#10, [Length(Page)]) + Page;
      fpSend(FClients[I].Socket, @Reply[1], Length(Reply), 0);
      IsOver := True;
    end;
    if IsOver then
    begin
      CloseSocket(FClients[I].Socket);
      FClients[I] := FClients[High(FClients)];
      SetLength(FClients, Length(FClients) - 1);
    end;
  end;
  if HasArrived then
  begin
    Close;
    if Assigned(FOnArrive) then
      FOnArrive(Self);
  end;
end;

{ TAiChatGpt }

constructor TAiChatGpt.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FAgentName := 'Arti Office';
  FLoopback := TAiLoopback.Create(Self);
  FLoopback.OnArrive := CallbackArrived;
  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 10 * 60000;
  FTimer.OnTimer := SignInTimeout;
end;

destructor TAiChatGpt.Destroy;
begin
  FNewTokens.Free;
  FProblem.Free;
  inherited Destroy;
end;

procedure TAiChatGpt.Load;
var
  Data: TJson;
  Text: string;
begin
  if FIsLoaded then Exit;
  FIsLoaded := True;
  Data := FindJsonObject(ReadSecret(SecretName));
  try
    FHostId := TextOf(Member(Data, 'hostId'));
    FClientId := TextOf(Member(Data, 'clientId'));
    FCallback := TextOf(Member(Data, 'callbackPath'));
    FSubject := TextOf(Member(Data, 'subject'));
    FAccess := TextOf(Member(Data, 'accessToken'));
    FRefresh := TextOf(Member(Data, 'refreshToken'));
    FIdToken := TextOf(Member(Data, 'idToken'));
    if IsNumber(Member(Data, 'expiresAt')) then
      FExpires := Round(Data.Find('expiresAt').AsNumber);
  finally
    Data.Free;
  end;
  if FHostId = '' then
  begin
    { It names this computer to OpenAI, and says nothing else about it. }
    Text := ToHex(RandomBytes(16));
    Text[13] := '4';
    Text[17] := '8';
    FHostId := 'urn:uuid:' + Copy(Text, 1, 8) + '-' + Copy(Text, 9, 4) + '-' + Copy(Text, 13, 4) +
      '-' + Copy(Text, 17, 4) + '-' + Copy(Text, 21, 12);
  end;
end;

procedure TAiChatGpt.Save;
var
  Data: TJson;
begin
  Data := TJson.CreateObject;
  try
    Data.Put('hostId', FHostId);
    Data.Put('clientId', FClientId);
    Data.Put('callbackPath', FCallback);
    Data.Put('subject', FSubject);
    Data.Put('accessToken', FAccess);
    Data.Put('refreshToken', FRefresh);
    Data.Put('idToken', FIdToken);
    Data.Put('expiresAt', FExpires * 1.0);
    WriteSecret(SecretName, Data.ToText);
  finally
    Data.Free;
  end;
end;

function TAiChatGpt.IsSignedIn: Boolean;
begin
  Load;
  Result := (FRefresh <> '') and (FClientId <> '');
end;

procedure TAiChatGpt.SignIn;
begin
  Load;
  if FIsSigningIn then Exit;
  Save;
  FIsSigningIn := True;
  FIsSecondTry := False;
  FNewClient := FClientId;
  FNewCallback := FCallback;
  if (FNewClient = '') or (FNewCallback = '') then
    FNewCallback := CallbackPath;
  FTimer.Enabled := True;
  Authorize;
end;

procedure TAiChatGpt.Authorize;
var
  State, Url: string;
begin
  FVerifier := ToUrl64(RandomBytes(32));
  FNonce := ToUrl64(RandomBytes(32));
  State := ToUrl64(RandomBytes(32));
  try
    FLoopback.Listen(FNewCallback, State);
    Url := FNewClient;
    if Url = '' then
      Url := 'dynamic_agent_client';
    Url := ChatGptIssuer + '/api/accounts/authorize?' + Form(['client_id', Url,
      'ext_agent_host_id', FHostId, 'response_type', 'code',
      'redirect_uri', Format('http://127.0.0.1:%d%s', [FLoopback.Port, FNewCallback]),
      'scope', Scopes, 'resource', ChatGptApi, 'state', State, 'nonce', FNonce,
      'code_challenge_method', 'S256', 'code_challenge', ToUrl64(Sha256(FVerifier))]);
    if FNewClient = '' then
      Url := Url + '&' + Form(['agent_name_hint', FAgentName]);
    OpenAddress(Url);
  except
    on Exception do EndSignIn(srNetwork);
  end;
end;

procedure TAiChatGpt.CallbackArrived(Sender: TObject);
var
  Named: string;
begin
  FCode := FLoopback.Query.Values['code'];
  Named := FLoopback.Query.Values['client_id'];
  if (FLoopback.Query.Values['error'] <> '') or (FCode = '') or
    ((Named = '') and (FNewClient = '')) or
    ((Named <> '') and (FNewClient <> '') and (Named <> FNewClient)) then
  begin
    EndSignIn(srDenied);
    Exit;
  end;
  if Named <> '' then
    FNewClient := Named;
  ExchangeCode;
end;

procedure TAiChatGpt.ExchangeCode;
begin
  FreeAndNil(FCall);
  FCall := TAiHttpCall.Create(Self);
  FCall.OnDone := Exchanged;
  FCall.Post(ChatGptTokenUrl, Form(['grant_type', 'authorization_code', 'code', FCode,
    'client_id', FNewClient, 'code_verifier', FVerifier, 'redirect_uri',
    Format('http://127.0.0.1:%d%s', [FLoopback.Port, FNewCallback]), 'resource', ChatGptApi]),
    'application/x-www-form-urlencoded');
  FCode := '';
end;

function HasTokens(Data: TJson): Boolean;
begin
  Result := (TextOf(Member(Data, 'access_token')) <> '') and
    (TextOf(Member(Data, 'refresh_token')) <> '');
end;

procedure TAiChatGpt.Exchanged(Sender: TObject);
var
  Data: TJson;
begin
  if FCall.Status = 0 then
  begin
    EndSignIn(srNetwork);
    Exit;
  end;
  Data := FindJsonObject(FCall.Body);
  if (FCall.Status = 200) and HasTokens(Data) then
  begin
    FNewTokens.Free;
    FNewTokens := Data;
    FCall.OnDone := KeysCame;
    FCall.Get(ChatGptKeysUrl);
    Exit;
  end;
  try
    if TextOf(Member(Data, 'error')) = 'invalid_grant' then
    begin
      { OpenAI asks to begin again once, with the name it has given. }
      if not FIsSecondTry then
      begin
        FIsSecondTry := True;
        Authorize;
        Exit;
      end;
      if FRefresh = '' then
      begin
        FClientId := '';
        FCallback := '';
        Save;
      end;
    end;
  finally
    Data.Free;
  end;
  if (FCall.Status = 400) or (FCall.Status = 401) or (FCall.Status = 403) then
    EndSignIn(srDenied)
  else
    EndSignIn(srNetwork);
end;

procedure TAiChatGpt.KeysCame(Sender: TObject);
var
  Data, Claims: TJson;
begin
  if FCall.Status <> 200 then
  begin
    EndSignIn(srNetwork);
    Exit;
  end;
  Data := FindJsonObject(FCall.Body);
  Claims := nil;
  try
    Claims := CheckIdToken(TextOf(FNewTokens.Find('id_token')), FNewClient, FNonce,
      Member(Data, 'keys'), UnixNow);
    if Claims = nil then
    begin
      EndSignIn(srDenied);
      Exit;
    end;
    if Pos(' ' + ChatGptPlanScope + ' ', ' ' + TextOf(FNewTokens.Find('scope')) + ' ') = 0 then
    begin
      EndSignIn(srNoPlan);
      Exit;
    end;
    FClientId := FNewClient;
    FCallback := FNewCallback;
    FSubject := TextOf(Claims.Find('sub'));
    FAccount := TextOf(Claims.Find('email'));
    FModels := '';
    FFirstModel := '';
    TakeSession(FNewTokens);
  finally
    Claims.Free;
    Data.Free;
  end;
  EndSignIn(srDone);
end;

procedure TAiChatGpt.TakeSession(Tokens: TJson);
var
  Seconds: Double;
begin
  FAccess := TextOf(Tokens.Find('access_token'));
  FRefresh := TextOf(Tokens.Find('refresh_token'));
  FIdToken := TextOf(Tokens.Find('id_token'), FIdToken);
  Seconds := 3600;
  if IsNumber(Tokens.Find('expires_in')) and (Tokens.Find('expires_in').AsNumber > 0) then
    Seconds := Tokens.Find('expires_in').AsNumber;
  FExpires := UnixNow + Round(Seconds);
  Save;
end;

procedure TAiChatGpt.EndSignIn(Value: TAiSignInResult);
begin
  if not FIsSigningIn then Exit;
  FIsSigningIn := False;
  FTimer.Enabled := False;
  FLoopback.Close;
  FreeAndNil(FNewTokens);
  FVerifier := '';
  FNonce := '';
  FResult := Value;
  if (Value = srDone) and Assigned(FOnChange) then
    FOnChange(Self);
  if Assigned(FOnSignedIn) then
    FOnSignedIn(Self);
end;

procedure TAiChatGpt.SignInTimeout(Sender: TObject);
begin
  EndSignIn(srTimeout);
end;

procedure TAiChatGpt.CancelSignIn;
begin
  if FCall <> nil then
    FCall.Cancel;
  EndSignIn(srCancelled);
end;

type
  { Goes on when the connection has forgotten the tokens already, and frees itself }
  TRevocation = class(TAiHttpCall)
  private
    FForm: string;
    procedure ConfigCame(Sender: TObject);
    procedure Ended(Sender: TObject);
  end;

procedure TRevocation.ConfigCame(Sender: TObject);
var
  Data: TJson;
  Url: string;
begin
  Data := FindJsonObject(Body);
  Url := TextOf(Member(Data, 'revocation_endpoint'));
  Data.Free;
  { The address came from the network. The token goes to OpenAI and nowhere else. }
  if Pos(ChatGptIssuer + '/', Url) <> 1 then
  begin
    Free;
    Exit;
  end;
  OnDone := Ended;
  Post(Url, FForm, 'application/x-www-form-urlencoded');
end;

procedure TRevocation.Ended(Sender: TObject);
begin
  Free;
end;

procedure TAiChatGpt.SignOut;
var
  Call: TRevocation;
begin
  Load;
  if IsSignedIn then
  begin
    Call := TRevocation.Create(nil);
    Call.FForm := Form(['token', FRefresh, 'token_type_hint', 'refresh_token', 'client_id',
      FClientId]);
    Call.OnDone := Call.ConfigCame;
    Call.Get(ChatGptIssuer + '/.well-known/openid-configuration');
  end;
  FClientId := '';
  FCallback := '';
  FSubject := '';
  DropSession;
end;

procedure TAiChatGpt.DropSession;
begin
  Load;
  FAccess := '';
  FRefresh := '';
  FIdToken := '';
  FExpires := 0;
  FAccount := '';
  FModels := '';
  FFirstModel := '';
  Save;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TAiChatGpt.Prepare(Ready: TNotifyEvent);
begin
  Load;
  FreeAndNil(FProblem);
  SetLength(FWaiting, Length(FWaiting) + 1);
  FWaiting[High(FWaiting)] := Ready;
  if (FRefreshing <> nil) or (FListing <> nil) then Exit;
  if not IsSignedIn then
  begin
    FProblem := EAiFailure.Create(afSignedOut, 'ChatGPT is not connected');
    TellWaiting;
  end
  else if FExpires - UnixNow > 60 then
    WantModels
  else
  begin
    FRefreshing := TAiHttpCall.Create(Self);
    FRefreshing.OnDone := Refreshed;
    FRefreshing.Post(ChatGptTokenUrl, Form(['grant_type', 'refresh_token', 'client_id', FClientId,
      'refresh_token', FRefresh, 'resource', ChatGptApi]), 'application/x-www-form-urlencoded');
  end;
end;

procedure TAiChatGpt.Forget(Ready: TNotifyEvent);
var
  I: Integer;
begin
  for I := 0 to High(FWaiting) do
    if (TMethod(FWaiting[I]).Data = TMethod(Ready).Data) then
      FWaiting[I] := nil;
end;

procedure TAiChatGpt.TellWaiting;
var
  List: array of TNotifyEvent;
  I: Integer;
begin
  List := FWaiting;
  FWaiting := nil;
  for I := 0 to High(List) do
    if Assigned(List[I]) then
      List[I](Self);
end;

procedure TAiChatGpt.Refreshed(Sender: TObject);
const
  { After these the tokens are of no use any more. }
  Lost = ' invalid_grant invalid_refresh_token token_expired refresh_token_expired ' +
    'refresh_token_invalidated refresh_token_reused ';
var
  Data: TJson;
  Status: Integer;
  Error: string;
begin
  Status := FRefreshing.Status;
  Data := FindJsonObject(FRefreshing.Body);
  FreeAndNil(FRefreshing);
  try
    if (Status = 200) and HasTokens(Data) and (FRefresh <> '') then
    begin
      TakeSession(Data);
      WantModels;
      Exit;
    end;
    Error := TextOf(Member(Data, 'error'));
    if (Status = 401) or (Status >= 400) and (Status < 500) and (Error <> '') and
      (Pos(' ' + Error + ' ', Lost) > 0) then
    begin
      FProblem := EAiFailure.Create(afSignedOut, 'ChatGPT signed this app out');
      DropSession;
    end
    else if FExpires > UnixNow then
    begin
      WantModels;
      Exit;
    end
    else
      FProblem := EAiFailure.Create(afNetwork,
        'ChatGPT could not be reached to renew the sign-in');
  finally
    Data.Free;
  end;
  TellWaiting;
end;

procedure TAiChatGpt.WantModels;
begin
  if FModels <> '' then
  begin
    TellWaiting;
    Exit;
  end;
  FListing := TAiHttpCall.Create(Self);
  FListing.Headers.Add('Authorization: Bearer ' + FAccess);
  FListing.OnDone := ListCame;
  FListing.Get(ChatGptApi + '/models', 15);
end;

procedure TAiChatGpt.ListCame(Sender: TObject);
var
  Status: Integer;
begin
  Status := FListing.Status;
  if Status = 200 then
    FModels := ChatGptModels(FListing.Body);
  FreeAndNil(FListing);
  FFirstModel := Copy(FModels, 1, Pos(#9, FModels) - 1);
  if Status = 401 then
  begin
    FProblem := EAiFailure.Create(afSignedOut, 'ChatGPT signed this app out');
    DropSession;
  end;
  { Without a list, a model that was chosen before still works. }
  TellWaiting;
end;

{ TAiChatGptTurn }

constructor TAiChatGptTurn.Create(AOwner: TComponent; Connection: TAiChatGpt);
begin
  inherited Create(AOwner);
  FConnection := Connection;
  FTools := TAiTools.Create(True);
  FScanner := TTurnTextScanner.Create;
end;

destructor TAiChatGptTurn.Destroy;
begin
  inherited Destroy;
  FTools.Free;
  FScanner.Free;
  FInput.Free;
end;

procedure TAiChatGptTurn.Start(Request: TAiRequest);
var
  Content, Part: TJson;
  Text: string;
  I: Integer;

  procedure Say(const Text: string);
  begin
    Part := TJson.CreateObject;
    Part.Put('type', 'input_text');
    Part.Put('text', Text);
    FInput.Add(Part);
  end;

begin
  try
    FModel := Trim(Request.Model);
    if (FModel <> '') and not IsModelName(FModel) then
      raise EAiFailure.Create(afOther, 'Invalid ChatGPT model name');
    FIsPlain := Request.IsPlain;
    if Request.Tools <> nil then
      for I := 0 to Request.Tools.Count - 1 do
        FTools.AddTool(Request.Tools[I].Name, '', Request.Tools[I].Schema.ToText);
    FInput := TJson.CreateArray;
    if FIsPlain then
    begin
      Text := PlainInstructions;
      Content := PlainContent(Request);
    end
    else
    begin
      Text := StructuredInstructions;
      Content := TurnContent(Request);
    end;
    try
      if Trim(Request.System) <> '' then
        Text := Request.System + #10#10 + Text;
      Say('<instructions>'#10 + Text + #10'</instructions>');
      for I := 0 to Content.Count - 1 do
        if TextOf(Content[I].Find('type')) = 'text' then
          Say(TextOf(Content[I].Find('text')))
        else
        begin
          Part := TJson.CreateObject;
          Part.Put('type', 'input_image');
          Part.Put('image_url', 'data:' + TextOf(Member(Content[I].Find('source'),
            'media_type')) + ';base64,' + TextOf(Member(Content[I].Find('source'), 'data')));
          FInput.Add(Part);
        end;
    finally
      Content.Free;
    end;
    FIsAsked := True;
    FConnection.Prepare(ConnectionReady);
  except
    on E: Exception do FailWith(E);
  end;
end;

procedure TAiChatGptTurn.ConnectionReady(Sender: TObject);
var
  Body, List, Item: TJson;
  Headers: TStringList;
begin
  FIsAsked := False;
  if IsDone then Exit;
  if FConnection.Problem <> nil then
  begin
    FailWith(FConnection.Problem);
    Exit;
  end;
  if FModel = '' then
    FModel := FConnection.FirstModel;
  if FModel = '' then
  begin
    Fail(afOther, 'ChatGPT listed no model this plan can use');
    Exit;
  end;
  Body := TJson.CreateObject;
  Headers := TStringList.Create;
  try
    Body.Put('model', FModel);
    Item := TJson.CreateObject;
    Item.Put('role', 'user');
    Item.Put('content', FInput);
    FInput := nil;
    List := TJson.CreateArray;
    List.Add(Item);
    Body.Put('input', List);
    Body.Put('store', False);
    Body.Put('stream', True);
    Headers.Add('Authorization: Bearer ' + FConnection.Token);
    Send(ChatGptApi + '/responses', Body.ToText, Headers);
  finally
    Headers.Free;
    Body.Free;
  end;
end;

procedure TAiChatGptTurn.Halt_(IsDone: Boolean);
begin
  if FIsAsked then
    FConnection.Forget(ConnectionReady);
  FIsAsked := False;
  inherited Halt_(IsDone);
end;

procedure TAiChatGptTurn.ServerFailed(Status: Integer; Error: TJson);
var
  Code, Text: string;
  Kind: TAiFailureKind;
begin
  Code := TextOf(Member(Error, 'code'));
  Text := CutText(TextOf(Member(Error, 'message'), Code), 500);
  if Text = '' then
    Text := 'request failed';
  if Code = 'subscription_sharing_usage_limit_exceeded' then
    Fail(afRateLimit, 'The ChatGPT plan has reached its usage limit for this app')
  else if (Status = 401) or (Code = 'subscription_sharing_invalid_user') then
  begin
    FConnection.DropSession;
    Fail(afSignedOut, 'ChatGPT signed this app out');
  end
  else if Code = 'subscription_sharing_user_not_eligible' then
    Fail(afOther, 'This ChatGPT account cannot use its plan in other apps')
  else if Code = 'subscription_sharing_unsupported_capability' then
    Fail(afOther, 'ChatGPT does not accept this kind of input on the plan')
  else
  begin
    Kind := StatusFailure(Status);
    if Status = 403 then
      Kind := afOther;
    if Status = 200 then
    begin
      if FRaw = '' then
        Text := Text + ' ' + EmptyStreamMark;
      Fail(afOther, 'ChatGPT: ' + Text);
    end
    else
      Fail(Kind, Format('ChatGPT HTTP %d: %s', [Status, Text]));
  end;
end;

procedure TAiChatGptTurn.HandleRefusal(Status: Integer; const Body: string);
var
  Data: TJson;
begin
  Data := FindJsonObject(Body);
  try
    if IsRecord(Member(Data, 'error')) then
      ServerFailed(Status, Data.Find('error'))
    else
      ServerFailed(Status, nil);
  finally
    Data.Free;
  end;
end;

procedure TAiChatGptTurn.HandleEvent(Event: TJson);
var
  Kind, Delta: string;
  Answer, Usage: TJson;
begin
  Kind := TextOf(Event.Find('type'));
  if Kind = 'response.output_text.delta' then
  begin
    Delta := TextOf(Event.Find('delta'));
    FRaw := FRaw + Delta;
    if FIsPlain then
      TellText(Delta)
    else
      TellText(FScanner.Push(Delta));
  end
  else if (Kind = 'response.completed') or (Kind = 'response.incomplete') then
  begin
    Answer := Event.Find('response');
    Usage := Member(Answer, 'usage');
    if IsNumber(Member(Usage, 'input_tokens')) and IsNumber(Member(Usage, 'output_tokens')) then
      SetTokens(Round(Usage.Find('input_tokens').AsNumber),
        Round(Usage.Find('output_tokens').AsNumber));
    EndTurn(TextOf(Member(Member(Answer, 'incomplete_details'), 'reason')) = 'max_output_tokens');
  end
  else if Kind = 'response.failed' then
    ServerFailed(200, Member(Event.Find('response'), 'error'))
  else if Kind = 'error' then
    if IsRecord(Event.Find('error')) then
      ServerFailed(200, Event.Find('error'))
    else
      ServerFailed(200, Event);
end;

procedure TAiChatGptTurn.EndTurn(IsCut: Boolean);
var
  Whole: string;
begin
  if IsCut then
    SetStopReason('max_tokens');
  if Trim(FRaw) = '' then
  begin
    Fail(afOther, 'ChatGPT returned no content ' + EmptyStreamMark);
    Exit;
  end;
  if not FIsPlain then
    try
      Whole := ReadTurn(FRaw, FTools, Calls, 'chatgpt');
      if Copy(Whole, 1, Length(Text)) = Text then
        TellText(Copy(Whole, Length(Text) + 1, MaxInt));
    except
      on E: EAiStructure do
      begin
        Calls.Clear;
        if Text <> '' then
          Fail(afOther, 'ChatGPT returned a structured response that broke off ' +
            ArgumentsDropMark + ': ' + E.Message)
        else
          Fail(afOther, 'ChatGPT returned an invalid structured response: ' + E.Message + ' ' +
            EmptyStreamMark);
        Exit;
      end;
    end;
  Finish;
end;

procedure TAiChatGptTurn.HandleEnd;
begin
  if FRaw <> '' then
    Fail(afOther, 'ChatGPT stopped ' + ArgumentsDropMark + ': the stream ended early')
  else
    Fail(afOther, 'ChatGPT returned no content ' + EmptyStreamMark);
end;

initialization
  OpenAddress := OpenInBrowser;
end.
