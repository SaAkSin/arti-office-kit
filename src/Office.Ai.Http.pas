{ Requests to servers beside the window. A thread waits for the server, and a timer in the main
  thread hands over what has come, so that nothing else has to know of threads.

  A request that nobody wants any more ends with the next bytes, or when the server has been
  silent for too long. Until then only its thread knows of it. }
unit Office.Ai.Http;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, SyncObjs, Vcl.ExtCtrls, Office.Json, Office.Ai.Types;

type
  { One request. Both the thread and the main thread have it, and the last one frees it. }
  IAiExchange = interface
    { What came since the last time }
    function Take: string;
    procedure Drop;
    function IsDone: Boolean;
    function Status: Integer;
    function Body: string;
    { There was no answer }
    function Problem: string;
    function RetryAfter: Integer;
  end;

  { A request with an answer that is wanted whole }
  TAiHttpCall = class(TComponent)
  private
    FExchange: IAiExchange;
    FHeaders: TStringList;
    FTimer: TTimer;
    FStatus: Integer;
    FBody, FProblem: string;
    FOnDone: TNotifyEvent;
    procedure TimerTick(Sender: TObject);
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure Get(const Url: string; Seconds: Integer = 20);
    procedure Post(const Url, Body, ContentType: string; Seconds: Integer = 20);
    procedure Cancel;
    { "Name: value" }
    property Headers: TStringList read FHeaders;
    { 0 when there was no answer }
    property Status: Integer read FStatus;
    property Body: string read FBody;
    property Problem: string read FProblem;
    { The call can be freed in it. }
    property OnDone: TNotifyEvent read FOnDone write FOnDone;
  end;

  { A turn whose answer comes as events of a server, each with JSON behind "data:" }
  TAiHttpTurn = class(TAiTurn)
  private
    FExchange: IAiExchange;
    FPending: string;
    FTimer: TTimer;
    procedure TimerTick(Sender: TObject);
    procedure ReadLines(IsLast: Boolean);
  protected
    procedure Halt_(IsDone: Boolean); override;
    { Headers as "Name: value" }
    procedure Send(const Url, Body: string; Headers: TStrings);
    procedure HandleEvent(Event: TJson); virtual; abstract;
    { "data: [DONE]" }
    procedure HandleDone; virtual;
    { All has come. A turn that has not finished yet broke off. }
    procedure HandleEnd; virtual; abstract;
    { An answer with an error. By itself the usual meaning of the status }
    procedure HandleRefusal(Status: Integer; const Body: string); virtual;
  end;

{ The words of an error of a server, as all of them write it, or '' }
function ServerMessage(const Body: string): string;
function StatusFailure(Status: Integer): TAiFailureKind;

implementation

uses
  Paravel.HttpClient;

type
  TExchange = class(TInterfacedObject, IAiExchange)
  private
    FLock: TCriticalSection;
    FParts, FBody, FProblem: string;
    FIsDone, FIsDropped: Boolean;
    FStatus, FRetryAfter: Integer;
    { For the thread alone }
    FMethod, FUrl, FContent, FContentType: string;
    FHeaders: TStringList;
    FSeconds: Integer;
    FIsStream: Boolean;
    function Receive(const Part: string): Boolean;
    procedure Run;
  public
    constructor Create;
    destructor Destroy; override;
    function Take: string;
    procedure Drop;
    function IsDone: Boolean;
    function Status: Integer;
    function Body: string;
    function Problem: string;
    function RetryAfter: Integer;
  end;

  TExchangeThread = class(TThread)
  private
    { Holds it, as FExchange is of the class }
    FKeeper: IAiExchange;
    FExchange: TExchange;
  protected
    procedure Execute; override;
  end;

function ServerMessage(const Body: string): string;
var
  Answer, Error: TJson;
begin
  Answer := FindJsonObject(Body);
  if Answer = nil then Exit('');
  try
    Error := Answer.Find('error');
    Result := TextOf(Member(Error, 'message'), TextOf(Error, TextOf(Answer.Find('message'),
      TextOf(Answer.Find('detail')))));
    Result := HideSecrets(CutText(Result, 500));
  finally
    Answer.Free;
  end;
end;

function StatusFailure(Status: Integer): TAiFailureKind;
begin
  case Status of
    401, 403: Result := afSignedOut;
    429: Result := afRateLimit;
    408, 504: Result := afTimeout;
    500, 502, 503, 529: Result := afOverloaded;
  else
    Result := afOther;
  end;
end;

{ TExchange }

constructor TExchange.Create;
begin
  inherited Create;
  FLock := TCriticalSection.Create;
  FHeaders := TStringList.Create;
end;

destructor TExchange.Destroy;
begin
  FHeaders.Free;
  FLock.Free;
  inherited Destroy;
end;

function TExchange.Receive(const Part: string): Boolean;
begin
  FLock.Enter;
  try
    Result := not FIsDropped;
    if Result then
      FParts := FParts + Part;
    { Strings are counted, and both threads look at this one. }
    UniqueString(FParts);
  finally
    FLock.Leave;
  end;
end;

procedure TExchange.Run;
var
  Request: IHttpRequest;
  Answer: IHttpResponse;
  Text, Error: string;
  I, Colon, Code, Wait: Integer;
begin
  Text := '';
  Error := '';
  Code := 0;
  Wait := 0;
  try
    { A redirect would take the key along to another server. }
    Request := Http.Request.WithUserAgent('ArtiOffice').ConnectTimeout(60).Timeout(FSeconds)
      .WithoutRedirecting;
    for I := 0 to FHeaders.Count - 1 do
    begin
      Colon := Pos(':', FHeaders[I]);
      Request := Request.WithHeader(Copy(FHeaders[I], 1, Colon - 1),
        Trim(Copy(FHeaders[I], Colon + 1, MaxInt)));
    end;
    if FMethod = 'POST' then
      Request := Request.WithBody(FContent, FContentType);
    if FIsStream then
      Request := Request.Receive(Receive);
    Answer := Request.Send(FMethod, FUrl);
    Code := Answer.Status;
    Text := Answer.Body;
    Wait := StrToIntDef(Answer.Header('retry-after'), 0);
    Answer := nil;
  except
    on E: Exception do
      Error := 'The server could not be reached';
  end;
  FLock.Enter;
  try
    FStatus := Code;
    FBody := Text;
    UniqueString(FBody);
    FProblem := Error;
    UniqueString(FProblem);
    FRetryAfter := Wait;
    FIsDone := True;
  finally
    FLock.Leave;
  end;
end;

function TExchange.Take: string;
begin
  FLock.Enter;
  try
    Result := FParts;
    UniqueString(Result);
    FParts := '';
  finally
    FLock.Leave;
  end;
end;

procedure TExchange.Drop;
begin
  FLock.Enter;
  FIsDropped := True;
  FLock.Leave;
end;

function TExchange.IsDone: Boolean;
begin
  FLock.Enter;
  Result := FIsDone;
  FLock.Leave;
end;

{ These are asked only when it is done, and nobody writes any more. }
function TExchange.Status: Integer;
begin
  Result := FStatus;
end;

function TExchange.Body: string;
begin
  Result := FBody;
end;

function TExchange.Problem: string;
begin
  Result := FProblem;
end;

function TExchange.RetryAfter: Integer;
begin
  Result := FRetryAfter;
end;

procedure TExchangeThread.Execute;
begin
  FExchange.Run;
  FKeeper := nil;
end;

function StartExchange(const Method, Url, Body, ContentType: string; Headers: TStrings;
  Seconds: Integer; IsStream: Boolean): IAiExchange;
var
  Exchange: TExchange;
  Thread: TExchangeThread;
begin
  Exchange := TExchange.Create;
  Result := Exchange;
  Exchange.FMethod := Method;
  Exchange.FUrl := Url;
  Exchange.FContent := Body;
  Exchange.FContentType := ContentType;
  Exchange.FHeaders.Assign(Headers);
  Exchange.FSeconds := Seconds;
  Exchange.FIsStream := IsStream;
  Thread := TExchangeThread.Create(True);
  Thread.FKeeper := Exchange;
  Thread.FExchange := Exchange;
  Thread.FreeOnTerminate := True;
  Thread.Start;
end;

{ TAiHttpCall }

constructor TAiHttpCall.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FHeaders := TStringList.Create;
  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 30;
  FTimer.OnTimer := TimerTick;
end;

destructor TAiHttpCall.Destroy;
begin
  Cancel;
  FHeaders.Free;
  inherited Destroy;
end;

procedure TAiHttpCall.Cancel;
begin
  FTimer.Enabled := False;
  if FExchange <> nil then
    FExchange.Drop;
  FExchange := nil;
end;

procedure TAiHttpCall.Get(const Url: string; Seconds: Integer);
begin
  Cancel;
  FExchange := StartExchange('GET', Url, '', '', FHeaders, Seconds, False);
  FTimer.Enabled := True;
end;

procedure TAiHttpCall.Post(const Url, Body, ContentType: string; Seconds: Integer);
begin
  Cancel;
  FExchange := StartExchange('POST', Url, Body, ContentType, FHeaders, Seconds, False);
  FTimer.Enabled := True;
end;

procedure TAiHttpCall.TimerTick(Sender: TObject);
begin
  if (FExchange = nil) or not FExchange.IsDone then Exit;
  FTimer.Enabled := False;
  FStatus := FExchange.Status;
  FBody := FExchange.Body;
  FProblem := FExchange.Problem;
  FExchange := nil;
  if Assigned(FOnDone) then
    FOnDone(Self);
end;

{ TAiHttpTurn }

procedure TAiHttpTurn.Send(const Url, Body: string; Headers: TStrings);
begin
  Headers.Add('Accept: text/event-stream');
  FExchange := StartExchange('POST', Url, Body, 'application/json', Headers, 180, True);
  if FTimer = nil then
  begin
    FTimer := TTimer.Create(Self);
    FTimer.Interval := 30;
    FTimer.OnTimer := TimerTick;
  end;
  FTimer.Enabled := True;
  Watch(240000);
end;

procedure TAiHttpTurn.Halt_(IsDone: Boolean);
begin
  if FTimer <> nil then
    FTimer.Enabled := False;
  if FExchange <> nil then
    FExchange.Drop;
  FExchange := nil;
end;

procedure TAiHttpTurn.HandleDone;
begin
end;

procedure TAiHttpTurn.TimerTick(Sender: TObject);
var
  Exchange: IAiExchange;
  IsLast: Boolean;
  Part: string;
begin
  if IsDone or (FExchange = nil) then Exit;
  Exchange := FExchange;
  { Asked first: what comes in between is there with the next look. }
  IsLast := Exchange.IsDone;
  Part := Exchange.Take;
  if (Part = '') and not IsLast then Exit;
  Touch;
  FPending := FPending + Part;
  try
    ReadLines(IsLast);
    if IsDone or not IsLast then Exit;
    FTimer.Enabled := False;
    if Exchange.Problem <> '' then
      Fail(afNetwork, Exchange.Problem)
    else if (Exchange.Status < 200) or (Exchange.Status > 299) then
      HandleRefusal(Exchange.Status, Exchange.Body)
    else
      HandleEnd;
  except
    on E: Exception do FailWith(E);
  end;
end;

procedure TAiHttpTurn.ReadLines(IsLast: Boolean);
var
  Event: TJson;
  First, Last: Integer;
  Line: string;
begin
  First := 1;
  repeat
    Last := Pos(#10, FPending, First);
    if Last = 0 then
      if IsLast and (First <= Length(FPending)) then
        Last := Length(FPending) + 1
      else
        Break;
    Line := TrimRight(Copy(FPending, First, Last - First));
    First := Last + 1;
    if Copy(Line, 1, 5) <> 'data:' then Continue;
    Line := Trim(Copy(Line, 6, MaxInt));
    if Line = '[DONE]' then
      HandleDone
    else
    begin
      Event := FindJsonObject(Line);
      if Event <> nil then
        try
          HandleEvent(Event);
        finally
          Event.Free;
        end;
    end;
  until IsDone;
  Delete(FPending, 1, First - 1);
end;

procedure TAiHttpTurn.HandleRefusal(Status: Integer; const Body: string);
var
  Text: string;
begin
  Text := ServerMessage(Body);
  if Text = '' then
    Text := 'request failed';
  Fail(StatusFailure(Status), Format('HTTP %d: %s', [Status, Text]));
end;

end.
