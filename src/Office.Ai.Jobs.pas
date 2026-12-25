{ Work of many requests: a book in another language, the pages of a scanned file.

  The units of a job are asked one after the other, two at a time. What comes back is kept in a
  store at once, so that a job that was stopped, by the user or by a limit, goes on where it was.
  A job never changes to another provider by itself. }
unit Office.Ai.Jobs;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Vcl.ExtCtrls, Office.Ai.Types, Office.Ai.Loop;

type
  { Answers of a model, by what was asked. Files in a folder of their own }
  TAiStore = class
  private
    FFolder: string;
    function PathOf(const Key: string): string;
  public
    constructor Create(const Folder: string);
    function Read(const Key: string; out Text: string): Boolean;
    { What cannot be written is only not there the next time. }
    procedure Write(const Key, Text: string);
    { In bytes }
    function Size: Int64;
    procedure Clear;
    property Folder: string read FFolder;
  end;

  TAiJobState = (jsReady, jsRunning, jsStopped, jsDone);

  { What an answer was: good, to be asked again, or given up }
  TAiVerdict = (avGood, avAgain, avBad);

  TAiJob = class(TComponent)
  private type
    TUnitState = (usWaiting, usRunning, usDone, usBad);
    TRun = class
      Index, Attempt, Retries: Integer;
      Turn: TAiTurn;
      HasFinished: Boolean;
      { Not before this time, for one that has to wait }
      Due: QWord;
    end;
  private
    FMakeTurn: TAiMakeTurn;
    FUnits: array of TUnitState;
    FRuns: TObjectList;
    FNext: TTimer;
    FState: TAiJobState;
    FBadInARow: Integer;
    FFailure: string;
    FFailureKind: TAiFailureKind;
    FResetsAt: Int64;
    FOnChange: TNotifyEvent;
    procedure Begin_(Run: TRun);
    procedure EndRuns;
    function CountOf(State: TUnitState): Integer;
    procedure Harvest(Run: TRun);
    procedure NextTick(Sender: TObject);
    procedure StopFor(Kind: TAiFailureKind; const Text: string; ResetsAt: Int64);
    procedure Tell;
    procedure TurnFinished(Sender: TObject);
  protected
    { Tells how many units there are. Before Start }
    procedure SetUnits(Count: Integer);
    { Fills in the request. Attempt counts from 0. }
    procedure Ask(Index, Attempt: Integer; Request: TAiRequest); virtual; abstract;
    { Reads the answer and keeps what is good. WasCut: it was longer than an answer can be. }
    function Take(Index, Attempt: Integer; const Answer: string;
      WasCut: Boolean): TAiVerdict; virtual; abstract;
  public
    constructor Create(AOwner: TComponent; MakeTurn: TAiMakeTurn); reintroduce;
    destructor Destroy; override;
    { Also goes on after a stop. Units that went wrong are asked again. }
    procedure Start;
    { What was not answered yet is asked again by the next start. }
    procedure Stop;
    { The number of requests, as long as every answer is good }
    function Count: Integer;
    function DoneCount: Integer;
    function BadCount: Integer;
    property State: TAiJobState read FState;
    { Why it has stopped by itself, or '' }
    property Failure: string read FFailure;
    property FailureKind: TAiFailureKind read FFailureKind;
    property ResetsAt: Int64 read FResetsAt;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

{ How long a text is for a model, more or less }
function EstimateTokens(const Text: string): Integer;

implementation

uses
  Math, sha1;

const
  AtOnce = 2;
  { Something is wrong with more than one answer. }
  BadLimit = 3;

function EstimateTokens(const Text: string): Integer;
var
  I, Ascii, Asian, Other: Integer;
begin
  Ascii := 0;
  Asian := 0;
  Other := 0;
  for I := 1 to Length(Text) do
    case Ord(Text[I]) of
      0..$7F: Inc(Ascii);
      { Three bytes from U+3000 on: Hangul, Han and Kana }
      $E3..$ED: Inc(Asian);
      $C0..$E2, $EE..$FF: Inc(Other);
    end;
  Result := Ceil(Asian + Other / 2 + Ascii / 4);
end;

{ TAiStore }

constructor TAiStore.Create(const Folder: string);
begin
  inherited Create;
  FFolder := IncludeTrailingPathDelimiter(Folder);
end;

function TAiStore.PathOf(const Key: string): string;
begin
  Result := FFolder + SHA1Print(SHA1String(Key)) + '.txt';
end;

function TAiStore.Read(const Key: string; out Text: string): Boolean;
var
  F: TFileStream;
begin
  Text := '';
  Result := FileExists(PathOf(Key));
  if not Result then Exit;
  try
    F := TFileStream.Create(PathOf(Key), fmOpenRead or fmShareDenyNone);
    try
      SetLength(Text, F.Size);
      if Text <> '' then
        F.ReadBuffer(Text[1], Length(Text));
    finally
      F.Free;
    end;
  except
    on E: Exception do
      Result := False;
  end;
end;

procedure TAiStore.Write(const Key, Text: string);
var
  F: TFileStream;
  Part: string;
begin
  Part := PathOf(Key) + '.part';
  try
    ForceDirectories(FFolder);
    F := TFileStream.Create(Part, fmCreate);
    try
      if Text <> '' then
        F.WriteBuffer(Text[1], Length(Text));
    finally
      F.Free;
    end;
    SysUtils.DeleteFile(PathOf(Key));
    RenameFile(Part, PathOf(Key));
  except
    on E: EStreamError do
      SysUtils.DeleteFile(Part);
    on E: EInOutError do ;
  end;
end;

function TAiStore.Size: Int64;
var
  Found: TSearchRec;
begin
  Result := 0;
  if FindFirst(FFolder + '*.txt', faAnyFile, Found) = 0 then
  begin
    repeat
      Inc(Result, Found.Size);
    until FindNext(Found) <> 0;
    SysUtils.FindClose(Found);
  end;
end;

procedure TAiStore.Clear;
var
  Found: TSearchRec;
  Names: TStringList;
  Name: string;
begin
  Names := TStringList.Create;
  try
    if FindFirst(FFolder + '*.txt', faAnyFile, Found) = 0 then
    begin
      repeat
        Names.Add(FFolder + Found.Name);
      until FindNext(Found) <> 0;
      SysUtils.FindClose(Found);
    end;
    for Name in Names do
      SysUtils.DeleteFile(Name);
  finally
    Names.Free;
  end;
end;

{ TAiJob }

constructor TAiJob.Create(AOwner: TComponent; MakeTurn: TAiMakeTurn);
begin
  inherited Create(AOwner);
  FMakeTurn := MakeTurn;
  FRuns := TObjectList.Create(True);
  FNext := TTimer.Create(Self);
  FNext.Enabled := False;
  FNext.Interval := 10;
  FNext.OnTimer := NextTick;
end;

destructor TAiJob.Destroy;
begin
  FOnChange := nil;
  if FRuns <> nil then
    EndRuns;
  FRuns.Free;
  inherited;
end;

procedure TAiJob.SetUnits(Count: Integer);
begin
  FUnits := nil;
  SetLength(FUnits, Count);
end;

procedure TAiJob.Tell;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

function TAiJob.CountOf(State: TUnitState): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to High(FUnits) do
    if FUnits[I] = State then
      Inc(Result);
end;

function TAiJob.Count: Integer;
begin
  Result := Length(FUnits);
end;

function TAiJob.DoneCount: Integer;
begin
  Result := CountOf(usDone);
end;

function TAiJob.BadCount: Integer;
begin
  Result := CountOf(usBad);
end;

procedure TAiJob.EndRuns;
var
  I: Integer;
  Run: TRun;
begin
  for I := FRuns.Count - 1 downto 0 do
  begin
    Run := TRun(FRuns[I]);
    if Run.Turn <> nil then
    begin
      Run.Turn.OnFinish := nil;
      Run.Turn.Cancel;
      Run.Turn.Free;
    end;
    FUnits[Run.Index] := usWaiting;
  end;
  FRuns.Clear;
end;

procedure TAiJob.Start;
var
  I: Integer;
begin
  if FState = jsRunning then Exit;
  for I := 0 to High(FUnits) do
    if FUnits[I] = usBad then
      FUnits[I] := usWaiting;
  FFailure := '';
  FFailureKind := afOther;
  FResetsAt := 0;
  FBadInARow := 0;
  FState := jsRunning;
  FNext.Interval := 10;
  FNext.Enabled := True;
  Tell;
end;

procedure TAiJob.Stop;
begin
  if FState <> jsRunning then Exit;
  FNext.Enabled := False;
  EndRuns;
  FState := jsStopped;
  Tell;
end;

procedure TAiJob.StopFor(Kind: TAiFailureKind; const Text: string; ResetsAt: Int64);
begin
  FFailureKind := Kind;
  FFailure := Text;
  FResetsAt := ResetsAt;
  FNext.Enabled := False;
  EndRuns;
  FState := jsStopped;
end;

procedure TAiJob.TurnFinished(Sender: TObject);
var
  I: Integer;
begin
  { It may have come from within Start, and a turn is not freed in its own event. }
  for I := 0 to FRuns.Count - 1 do
    if TRun(FRuns[I]).Turn = Sender then
      TRun(FRuns[I]).HasFinished := True;
  FNext.Interval := 10;
  FNext.Enabled := True;
end;

procedure TAiJob.Begin_(Run: TRun);
var
  Request: TAiRequest;
begin
  Run.HasFinished := False;
  Run.Due := 0;
  Request := TAiRequest.Create;
  try
    Request.IsPlain := True;
    Request.Messages := TAiMessages.Create(True);
    try
      Ask(Run.Index, Run.Attempt, Request);
      Run.Turn := FMakeTurn(Self, Request);
      Run.Turn.OnFinish := TurnFinished;
      Run.Turn.Start(Request);
    finally
      Request.Messages.Free;
    end;
  finally
    Request.Free;
  end;
end;

procedure TAiJob.Harvest(Run: TRun);
var
  Turn: TAiTurn;
  Verdict: TAiVerdict;
begin
  Turn := Run.Turn;
  Run.Turn := nil;
  Run.HasFinished := False;
  try
    if Turn.Failure <> '' then
    begin
      if Turn.CanRepeat and (Run.Retries < 2) then
      begin
        Run.Due := GetTickCount64 + 2000 + QWord(Run.Retries) * 3000;
        Inc(Run.Retries);
        Exit;
      end;
      if (Turn.FailureKind <> afOther) or (FBadInARow + 1 >= BadLimit) then
      begin
        StopFor(Turn.FailureKind, Turn.Failure, Turn.ResetsAt);
        Exit;
      end;
      Verdict := avBad;
    end
    else
      Verdict := Take(Run.Index, Run.Attempt, Turn.Text, Turn.StopReason = 'max_tokens');
  finally
    Turn.Free;
  end;
  if Verdict = avAgain then
  begin
    Inc(Run.Attempt);
    Run.Due := 1;
    Exit;
  end;
  if Verdict = avGood then
  begin
    FBadInARow := 0;
    FUnits[Run.Index] := usDone;
  end
  else
  begin
    Inc(FBadInARow);
    FUnits[Run.Index] := usBad;
  end;
  FRuns.Remove(Run);
end;

procedure TAiJob.NextTick(Sender: TObject);
var
  I: Integer;
  Run: TRun;
  Waits: Boolean;
begin
  FNext.Enabled := False;
  if FState <> jsRunning then Exit;
  try
    for I := FRuns.Count - 1 downto 0 do
      if (FState = jsRunning) and TRun(FRuns[I]).HasFinished then
        Harvest(TRun(FRuns[I]));
    if FState = jsRunning then
      for I := 0 to FRuns.Count - 1 do
      begin
        Run := TRun(FRuns[I]);
        if (Run.Turn = nil) and (GetTickCount64 >= Run.Due) then
          Begin_(Run);
      end;
    if FState = jsRunning then
      for I := 0 to High(FUnits) do
      begin
        if FRuns.Count >= AtOnce then Break;
        if FUnits[I] <> usWaiting then Continue;
        Run := TRun.Create;
        Run.Index := I;
        FRuns.Add(Run);
        FUnits[I] := usRunning;
        Begin_(Run);
      end;
  except
    on E: EAiFailure do
      StopFor(E.Kind, E.Message, E.ResetsAt);
    { A page that cannot be drawn, a disk that is full }
    on E: Exception do
      StopFor(afOther, E.Message, 0);
  end;
  if FState = jsRunning then
    if FRuns.Count = 0 then
      FState := jsDone
    else
    begin
      Waits := False;
      for I := 0 to FRuns.Count - 1 do
      begin
        if TRun(FRuns[I]).HasFinished then
        begin
          FNext.Interval := 10;
          FNext.Enabled := True;
        end;
        if TRun(FRuns[I]).Turn = nil then
          Waits := True;
      end;
      if Waits and not FNext.Enabled then
      begin
        FNext.Interval := 200;
        FNext.Enabled := True;
      end;
    end;
  Tell;
end;

end.
