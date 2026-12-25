{ One open picture: the steps so far and the way back. From session.rs of packages/image-engine.

  A step is kept as its commands, not as its points. Undo goes to the nearest state that is still
  kept and takes the steps up to the wanted one again. So a large photo needs no whole copy for each
  step, and no step is ever lost. }
unit Office.Image.Session;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Json, Office.Image.Bitmap, Office.Image.Document, Office.Image.Codec;

type
  TImageStep = class
  public
    Id: Integer;
    Text: string;
    Commands: TJson;
    destructor Destroy; override;
  end;

  TImageSession = class
  private type
    TKept = record
      Position: Integer;
      Doc: TImageDocument;
    end;
  private
    FSource: TImageSource;
    FBase, FCurrent: TImageDocument;
    FSteps: TList;
    { How many of the steps are in effect }
    FPosition, FNextStep, FNextResource: Integer;
    FResources: TImageResources;
    { Handed over, but not used by a step yet }
    FPending: array of Integer;
    FKept: array of TKept;
    FKeptBytes: Int64;
    { The current state in small for previews, with what it was made from }
    FSmall: TImageDocument;
    FSmallHead, FSmallSide: Integer;
    FSmallScale: Double;
    procedure Start(const Bitmap: TBitmapData);
    function GetStep(Index: Integer): TImageStep;
    function GetStepCount: Integer;
    procedure Run(var Doc: TImageDocument; Commands: TJson; Scale: Double);
    procedure Keep(Position: Integer; const Doc: TImageDocument);
    procedure Trim;
    procedure DropResources;
    procedure SetKeptBytes(Value: Int64);
  public
    { Raise EImageError }
    constructor Open(const Data: TBytes);
    constructor CreateFrom(const Bitmap: TBitmapData);
    destructor Destroy; override;
    { For the steps that lay a picture on the photo }
    function AddResource(const Bitmap: TBitmapData): Integer;
    { One step, which takes the list over. All of its commands take effect, or none. }
    procedure Apply(const Text: string; Commands: TJson); overload;
    procedure Apply(const Text, Commands: string); overload;
    function Undo: Boolean;
    function Redo: Boolean;
    procedure GoToStep(Position: Integer);
    { The number of the last step in effect, or 0. The same head means the same picture. }
    function Head: Integer;
    function Composite: TBitmapData;
    { The picture as the commands would leave it, in small. Nothing changes. The list stays with the
      caller. }
    function Preview(Commands: TJson; MaxSide: Integer): TBitmapData;
    function Encode(Format: TImageFormat; Quality: Integer = 92;
      KeepsMetadata: Boolean = True): TBytes;
    function EncodeWithin(Format: TImageFormat; MaxBytes: Integer;
      KeepsMetadata: Boolean = True): TFittedImage;
    { From now on without the camera data }
    procedure ForgetMetadata;
    property Source: TImageSource read FSource;
    property Document: TImageDocument read FCurrent;
    property StepCount: Integer read GetStepCount;
    property Steps[Index: Integer]: TImageStep read GetStep;
    property Position: Integer read FPosition;
    { How many bytes the states before may take. With less, undo gets slower but never shorter. }
    property KeptBytes: Int64 read FKeptBytes write SetKeptBytes;
  end;

implementation

uses
  Math;

destructor TImageStep.Destroy;
begin
  Commands.Free;
  inherited;
end;

{ TImageSession }

constructor TImageSession.Open(const Data: TBytes);
begin
  inherited Create;
  Start(DecodeImage(Data, FSource));
end;

constructor TImageSession.CreateFrom(const Bitmap: TBitmapData);
begin
  inherited Create;
  Start(Bitmap);
end;

procedure TImageSession.Start(const Bitmap: TBitmapData);
begin
  FSteps := TList.Create;
  FBase := NewDocument(Bitmap);
  FCurrent := FBase.Clone;
  FNextStep := 1;
  FNextResource := 1;
  FKeptBytes := 256 * 1024 * 1024;
  FSmallHead := -1;
end;

destructor TImageSession.Destroy;
var
  I: Integer;
begin
  if FSteps <> nil then
    for I := 0 to FSteps.Count - 1 do
      Steps[I].Free;
  FSteps.Free;
  inherited;
end;

function TImageSession.GetStep(Index: Integer): TImageStep;
begin
  Result := TImageStep(FSteps[Index]);
end;

function TImageSession.GetStepCount: Integer;
begin
  Result := FSteps.Count;
end;

function TImageSession.AddResource(const Bitmap: TBitmapData): Integer;
begin
  Result := FNextResource;
  Inc(FNextResource);
  SetLength(FResources, Length(FResources) + 1);
  FResources[High(FResources)].Id := Result;
  FResources[High(FResources)].Bitmap := Bitmap;
  SetLength(FPending, Length(FPending) + 1);
  FPending[High(FPending)] := Result;
end;

procedure TImageSession.Run(var Doc: TImageDocument; Commands: TJson; Scale: Double);
var
  Context: TImageContext;
  I: Integer;
begin
  Context.Resources := FResources;
  Context.Scale := Scale;
  for I := 0 to Commands.Count - 1 do
    try
      ApplyCommand(Doc, Commands[I], Context);
    except
      on E: EImageError do
      begin
        E.Index := I;
        raise;
      end;
    end;
end;

procedure TImageSession.Apply(const Text: string; Commands: TJson);
var
  Next: TImageDocument;
  Step: TImageStep;
  I, J, N, Id: Integer;
begin
  Step := TImageStep.Create;
  try
    Step.Commands := Commands;
    Step.Text := Text;
    if not IsList(Commands) or (Commands.Count = 0) then
      raise EImageError.Create(ieInvalidCommand, 'the list of commands is empty');
    Next := FCurrent.Clone;
    Run(Next, Commands, 1);
  except
    Step.Free;
    raise;
  end;
  while FSteps.Count > FPosition do
  begin
    Steps[FSteps.Count - 1].Free;
    FSteps.Delete(FSteps.Count - 1);
  end;
  N := 0;
  for I := 0 to High(FKept) do
    if FKept[I].Position <= FPosition then
    begin
      FKept[N] := FKept[I];
      Inc(N);
    end;
  SetLength(FKept, N);
  Keep(FPosition, FCurrent);
  FCurrent := Next;
  for I := 0 to Commands.Count - 1 do
  begin
    Id := ResourceOf(Commands[I]);
    N := 0;
    for J := 0 to High(FPending) do
      if FPending[J] <> Id then
      begin
        FPending[N] := FPending[J];
        Inc(N);
      end;
    SetLength(FPending, N);
  end;
  Step.Id := FNextStep;
  Inc(FNextStep);
  FSteps.Add(Step);
  Inc(FPosition);
  DropResources;
  Trim;
end;

procedure TImageSession.Apply(const Text, Commands: string);
var
  List: TJson;
begin
  try
    List := TJson.Parse(Commands);
  except
    on E: EJsonError do
      raise EImageError.Create(ieInvalidCommand, E.Message);
  end;
  Apply(Text, List);
end;

function TImageSession.Undo: Boolean;
begin
  Result := FPosition > 0;
  if Result then
    GoToStep(FPosition - 1);
end;

function TImageSession.Redo: Boolean;
begin
  Result := FPosition < FSteps.Count;
  if Result then
    GoToStep(FPosition + 1);
end;

procedure TImageSession.GoToStep(Position: Integer);
var
  From, I: Integer;
  Doc: TImageDocument;
begin
  if (Position < 0) or (Position > FSteps.Count) then
    raise EImageError.Create(ieOutOfRange, Format('position is %d; there are %d steps', [Position,
      FSteps.Count]));
  if Position = FPosition then Exit;
  From := 0;
  Doc := FBase;
  for I := 0 to High(FKept) do
    if (FKept[I].Position <= Position) and (FKept[I].Position > From) then
    begin
      From := FKept[I].Position;
      Doc := FKept[I].Doc;
    end;
  if (FPosition <= Position) and (FPosition > From) then
  begin
    From := FPosition;
    Doc := FCurrent;
  end;
  Doc := Doc.Clone;
  for I := From to Position - 1 do
    Run(Doc, Steps[I].Commands, 1);
  Keep(FPosition, FCurrent);
  FCurrent := Doc;
  FPosition := Position;
  Trim;
end;

procedure TImageSession.Keep(Position: Integer; const Doc: TImageDocument);
var
  I: Integer;
begin
  for I := 0 to High(FKept) do
    if FKept[I].Position = Position then Exit;
  SetLength(FKept, Length(FKept) + 1);
  FKept[High(FKept)].Position := Position;
  FKept[High(FKept)].Doc := Doc;
end;

procedure TImageSession.SetKeptBytes(Value: Int64);
begin
  FKeptBytes := Value;
  Trim;
end;

{ Lets go of the states that are farthest from the current one }
procedure TImageSession.Trim;
var
  Seen: TList;
  I, Far: Integer;

  { The bytes that this document adds to those already seen }
  function Take(const Doc: TImageDocument): Int64;
  var
    L: Integer;
  begin
    Result := 0;
    for L := 0 to High(Doc.Layers) do
      if Seen.IndexOf(Pointer(Doc.Layers[L].Bitmap.Px)) < 0 then
      begin
        Seen.Add(Pointer(Doc.Layers[L].Bitmap.Px));
        Inc(Result, Length(Doc.Layers[L].Bitmap.Px));
      end;
  end;

  function Bytes: Int64;
  var
    I: Integer;
  begin
    Seen.Clear;
    Take(FBase);
    Take(FCurrent);
    for I := 0 to High(FResources) do
      Seen.Add(Pointer(FResources[I].Bitmap.Px));
    Result := 0;
    for I := 0 to High(FKept) do
      Inc(Result, Take(FKept[I].Doc));
  end;

begin
  Seen := TList.Create;
  try
    while (FKept <> nil) and (Bytes > FKeptBytes) do
    begin
      Far := 0;
      for I := 1 to High(FKept) do
        if Abs(FKept[I].Position - FPosition) > Abs(FKept[Far].Position - FPosition) then
          Far := I;
      FKept[Far] := FKept[High(FKept)];
      SetLength(FKept, High(FKept));
    end;
  finally
    Seen.Free;
  end;
end;

procedure TImageSession.DropResources;
var
  I, J, K, N: Integer;
  IsUsed: Boolean;
begin
  N := 0;
  for I := 0 to High(FResources) do
  begin
    IsUsed := False;
    for J := 0 to High(FPending) do
      IsUsed := IsUsed or (FPending[J] = FResources[I].Id);
    for J := 0 to FSteps.Count - 1 do
      for K := 0 to Steps[J].Commands.Count - 1 do
        IsUsed := IsUsed or (ResourceOf(Steps[J].Commands[K]) = FResources[I].Id);
    if IsUsed then
    begin
      FResources[N] := FResources[I];
      Inc(N);
    end;
  end;
  SetLength(FResources, N);
end;

function TImageSession.Head: Integer;
begin
  Result := 0;
  if FPosition > 0 then
    Result := Steps[FPosition - 1].Id;
end;

function TImageSession.Composite: TBitmapData;
begin
  Result := FCurrent.Composite;
end;

function TImageSession.Preview(Commands: TJson; MaxSide: Integer): TBitmapData;
var
  Doc: TImageDocument;
begin
  if (FSmallHead <> Head) or (FSmallSide <> MaxSide) then
  begin
    FSmall := FCurrent.Clone;
    { Min would round this to a single here. }
    FSmallScale := 1.0;
    if MaxSide < Max(FSmall.Width, FSmall.Height) then
      FSmallScale := Max(MaxSide, 1) / Max(FSmall.Width, FSmall.Height);
    if FSmallScale < 1 then
      ResizeDocument(FSmall, Max(RoundAway(FSmall.Width * FSmallScale), 1),
        Max(RoundAway(FSmall.Height * FSmallScale), 1));
    FSmallHead := Head;
    FSmallSide := MaxSide;
  end;
  Doc := FSmall.Clone;
  if Commands <> nil then
    Run(Doc, Commands, FSmallScale);
  Result := Doc.Composite;
end;

function TImageSession.Encode(Format: TImageFormat; Quality: Integer;
  KeepsMetadata: Boolean): TBytes;
begin
  Result := EncodeImage(Composite, Format, Quality, FSource, KeepsMetadata);
end;

function TImageSession.EncodeWithin(Format: TImageFormat; MaxBytes: Integer;
  KeepsMetadata: Boolean): TFittedImage;
begin
  Result := Office.Image.Codec.EncodeWithin(Composite, Format, MaxBytes, FSource, KeepsMetadata);
end;

procedure TImageSession.ForgetMetadata;
begin
  FSource.Exif := nil;
end;

end.
