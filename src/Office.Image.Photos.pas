{ Many photo files in a row: looked at one after the other, and written anew into a new folder, or
  put together into one picture. Nothing here writes over a file. From photo-list.ts, convert.ts,
  stitch.ts and face-photos.ts of apps/image/src/renderer, and photos-main.ts of its main side. }
unit Office.Image.Photos;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Math, Office.Json, Office.Image.Bitmap, Office.Image.Codec,
  Office.Image.Document, Office.Image.Session, Office.Image.Faces, Office.Image.Notes;

type
  TPhotoState = (psWaiting, psReading, psReady, psUnreadable, psMoving);

  TPhoto = class
  public
    FileName: string;
    State: TPhotoState;
    { Of the file that was looked at }
    Version: string;
    Width, Height: Integer;
    Format: TImageFormat;
    Thumb: TBitmapData;
    { Its faces, when they are looked for }
    Marks: TFaceMarks;
    { The user has had it in view since it was looked at. }
    Seen: Boolean;
    { What the window made of the small picture. It goes with the photo. }
    Shown: TObject;
    destructor Destroy; override;
  end;

  TPhotoSize = (pzKeep, pzLongest, pzPercent);

  { What happens to each photo. ifNone leaves the format as it is where that can be written. }
  TPhotoJob = record
    Covers: Boolean;
    Cover: TFaceCover;
    Size: TPhotoSize;
    { Points of the longest side, or percent }
    SizeValue: Integer;
    Format: TImageFormat;
    Quality, MostBytes: Integer;
    KeepsMetadata: Boolean;
  end;

  TStitchPlan = record
    { Below each other, else side by side }
    Down: Boolean;
    { Between two photos, in points of the result }
    Gap: Integer;
    GapColor: string;
  end;
  TStitchPlaces = array of TImageRect;

  { One piece of work next to the window }
  TPhotoThread = class(TThread)
  private
    FWork: TThreadMethod;
    FProblem: Exception;
  protected
    procedure Execute; override;
  public
    constructor Create(Work: TThreadMethod);
    destructor Destroy; override;
    property Problem: Exception read FProblem;
  end;

  { Call Step again and again, from a timer. It starts what is next and takes in what is done. }
  TPhotoList = class
  private
    FPhotos: TObjectList;
    FThread: TPhotoThread;
    { What the thread works on, and what comes out of it }
    FCurrent, FFound: TPhoto;
    FFolder, FWritten: string;
    FFindsFaces, FIsSaving, FStops: Boolean;
    FJob: TPhotoJob;
    FPlan: TStitchPlan;
    FNext, FSaved: Integer;
    FFailed: TStringList;
    FResult: TBitmapData;
    FIsStitching: Boolean;
    FThumbSide: Integer;
    function GetCount: Integer;
    function GetPhoto(Index: Integer): TPhoto;
    procedure LookWork;
    procedure SaveWork;
    procedure StitchWork;
    procedure Take;
  public
    constructor Create(FindsFaces: Boolean; ThumbSide: Integer = 192);
    { Waits for the photo that is being worked on }
    destructor Destroy; override;
    { Those that are there already, and what is no picture, are left out. Returns how many came. }
    function Add(const FileNames: array of string): Integer;
    procedure Remove(Index: Integer);
    procedure Move(Index, NewIndex: Integer);
    procedure SetMarks(Index: Integer; const Marks: TFaceMarks);
    { True when something has changed that should be seen }
    function Step: Boolean;
    { Until nothing is left to do }
    procedure Finish;
    function IsBusy: Boolean;
    function ReadyCount: Integer;
    { Every photo that can be used becomes a file in a folder with this name inside Parent, in their
      order. The name gets a number when it is taken. }
    procedure StartSaving(const Parent, Name: string; const Job: TPhotoJob);
    procedure StopSaving;
    { All of them in one picture. Result is empty until it is done, and when it failed. }
    procedure StartStitching(const Plan: TStitchPlan);
    property Count: Integer read GetCount;
    property Photos[Index: Integer]: TPhoto read GetPhoto; default;
    property IsSaving: Boolean read FIsSaving;
    property IsStitching: Boolean read FIsStitching;
    { Of the last saving }
    property Folder: string read FFolder;
    property Done: Integer read FNext;
    property Saved: Integer read FSaved;
    { The names of the files that were not written }
    property Failed: TStringList read FFailed;
    property Result: TBitmapData read FResult;
  end;

{ The names of the pictures in a folder, in the order in which a file window shows them }
procedure PicturesIn(const Folder: string; Names: TStrings);
{ Below 0 when A comes first. 2 comes before 10. }
function CompareNaturally(const A, B: string): Integer;
{ The path, or with " (2)" and so on behind the name when that is taken }
function FreePath(const Folder, Name: string; const Extension: string = ''): string;
{ The format in which a photo is written: its own where that can be written }
function OwnFormat(Format: TImageFormat): TImageFormat;
function ExtensionOf(Format: TImageFormat): string;
function PhotoJob: TPhotoJob;
{ A photo that is small enough is not blown up to the length asked for. }
procedure SizeAfter(Width, Height: Integer; const Job: TPhotoJob; out W, H: Integer);
{ Nothing happens to the photo, so the file is copied and keeps its quality. }
function IsCopied(Photo: TPhoto; const Job: TPhotoJob): Boolean;
{ All photos get the width of the widest, or the height of the highest. A result that would grow too
  large is made smaller as a whole. }
function StitchLayout(const Widths, Heights: array of Integer; const Plan: TStitchPlan;
  out Width, Height: Integer): TStitchPlaces;

implementation

uses
  StrUtils;

const
  LongestResult = 16384;
  MostResultPixels = 50000000;

{ Files }

function CompareNaturally(const A, B: string): Integer;
var
  I, J, FromI, FromJ: Integer;
  U, V: UnicodeString;
  First, Second: string;

  function IsDigit(C: WideChar): Boolean;
  begin
    Result := (C >= '0') and (C <= '9');
  end;

begin
  U := UnicodeLowerCase(UTF8Decode(A));
  V := UnicodeLowerCase(UTF8Decode(B));
  I := 1;
  J := 1;
  while (I <= Length(U)) and (J <= Length(V)) do
  begin
    if IsDigit(U[I]) and IsDigit(V[J]) then
    begin
      while (I < Length(U)) and (U[I] = '0') and IsDigit(U[I + 1]) do
        Inc(I);
      while (J < Length(V)) and (V[J] = '0') and IsDigit(V[J + 1]) do
        Inc(J);
      FromI := I;
      FromJ := J;
      while (I <= Length(U)) and IsDigit(U[I]) do
        Inc(I);
      while (J <= Length(V)) and IsDigit(V[J]) do
        Inc(J);
      Result := (I - FromI) - (J - FromJ);
      if Result <> 0 then Exit;
      First := string(Copy(U, FromI, I - FromI));
      Second := string(Copy(V, FromJ, J - FromJ));
      Result := CompareStr(First, Second);
      if Result <> 0 then Exit;
    end
    else
    begin
      Result := Ord(U[I]) - Ord(V[J]);
      if Result <> 0 then Exit;
      Inc(I);
      Inc(J);
    end;
  end;
  Result := (Length(U) - I) - (Length(V) - J);
  if Result = 0 then
    Result := CompareStr(A, B);
end;

function InOrder(List: TStringList; I, J: Integer): Integer;
begin
  Result := CompareNaturally(List[I], List[J]);
end;

function IsPictureName(const Name: string): Boolean;
begin
  Result := MatchText(ExtractFileExt(Name), ['.png', '.jpg', '.jpeg', '.jfif', '.webp', '.gif',
    '.bmp']) and not EndsText('.drawio.png', Name) and not EndsText('.excalidraw.png', Name);
end;

procedure PicturesIn(const Folder: string; Names: TStrings);
var
  Found: TSearchRec;
  List: TStringList;
begin
  Names.Clear;
  List := TStringList.Create;
  try
    if FindFirst(IncludeTrailingPathDelimiter(Folder) + '*', faAnyFile, Found) = 0 then
      try
        repeat
          if (Found.Attr and faDirectory = 0) and (Found.Name[1] <> '.') and
            IsPictureName(Found.Name) then
            List.Add(Found.Name);
        until FindNext(Found) <> 0;
      finally
        FindClose(Found);
      end;
    List.CustomSort(InOrder);
    Names.Assign(List);
  finally
    List.Free;
  end;
end;

function FreePath(const Folder, Name, Extension: string): string;
var
  Number: Integer;
begin
  Result := IncludeTrailingPathDelimiter(Folder) + Name + Extension;
  Number := 1;
  while FileExists(Result) or DirectoryExists(Result) do
  begin
    Inc(Number);
    Result := Format('%s%s (%d)%s', [IncludeTrailingPathDelimiter(Folder), Name, Number,
      Extension]);
  end;
end;

function ReadFile(const FileName: string): TBytes;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Result, Stream.Size);
    if Result <> nil then
      Stream.ReadBuffer(Result[0], Length(Result));
  finally
    Stream.Free;
  end;
end;

function VersionOf(const FileName: string): string;
var
  Found: TSearchRec;
begin
  Result := '';
  if FindFirst(FileName, faAnyFile, Found) = 0 then
    Result := Format('%d:%d', [Round(Found.TimeStamp * SecsPerDay), Found.Size]);
  FindClose(Found);
end;

function OwnFormat(Format: TImageFormat): TImageFormat;
begin
  Result := Format;
  if not (Format in [ifJpeg, ifWebp]) then
    Result := ifPng;
end;

function ExtensionOf(Format: TImageFormat): string;
begin
  case Format of
    ifJpeg: Result := '.jpg';
    ifWebp: Result := '.webp';
    ifGif: Result := '.gif';
    ifBmp: Result := '.bmp';
  else
    Result := '.png';
  end;
end;

{ The job }

function PhotoJob: TPhotoJob;
begin
  Result := Default(TPhotoJob);
  Result.Quality := 92;
  Result.KeepsMetadata := True;
end;

procedure SizeAfter(Width, Height: Integer; const Job: TPhotoJob; out W, H: Integer);
var
  Scale: Double;
begin
  Scale := 1;
  if Job.Size = pzPercent then
    Scale := Job.SizeValue / 100
  else if (Job.Size = pzLongest) and (Job.SizeValue < Max(Width, Height)) then
    Scale := Job.SizeValue / Max(Width, Height);
  W := Max(1, RoundAway(Width * Scale));
  H := Max(1, RoundAway(Height * Scale));
end;

function IsCopied(Photo: TPhoto; const Job: TPhotoJob): Boolean;
var
  W, H: Integer;
begin
  Result := Job.KeepsMetadata and (Job.MostBytes = 0) and not (Job.Covers and
    (CoveredCount(Photo.Marks) > 0));
  { A photo without faces stays as it is, whatever its format is. }
  if not Result or Job.Covers then Exit;
  SizeAfter(Photo.Width, Photo.Height, Job, W, H);
  Result := (W = Photo.Width) and (H = Photo.Height) and (Job.Format in [Photo.Format,
    ifNone]) and ((Job.Format <> ifNone) or (OwnFormat(Photo.Format) = Photo.Format));
end;

function StitchLayout(const Widths, Heights: array of Integer; const Plan: TStitchPlan;
  out Width, Height: Integer): TStitchPlaces;
var
  Lengths: array of Double;
  I, Across, Thick, Between, Finish, Start: Integer;
  Whole, Scale: Double;

  function Side(Value: Double): Integer;
  begin
    Result := Max(1, Floor(Value * Scale));
  end;

begin
  Result := nil;
  Width := 0;
  Height := 0;
  if Length(Widths) = 0 then Exit;
  SetLength(Lengths, Length(Widths));
  Across := 0;
  for I := 0 to High(Widths) do
    if Plan.Down then
      Across := Max(Across, Widths[I])
    else
      Across := Max(Across, Heights[I]);
  Whole := 0;
  for I := 0 to High(Widths) do
  begin
    if Plan.Down then
      Lengths[I] := Heights[I] / Widths[I] * Across
    else
      Lengths[I] := Widths[I] / Heights[I] * Across;
    Whole := Whole + Lengths[I];
  end;
  Whole := Whole + Plan.Gap * High(Widths);
  Scale := Sqrt(MostResultPixels / (Across * Whole));
  if Scale > 1 then
    Scale := 1;
  if LongestResult < Scale * Whole then
    Scale := LongestResult / Whole;
  if LongestResult < Scale * Across then
    Scale := LongestResult / Across;
  Thick := Side(Across);
  Between := Floor(Plan.Gap * Scale);
  Finish := -Between;
  SetLength(Result, Length(Widths));
  for I := 0 to High(Widths) do
  begin
    Start := Finish + Between;
    Finish := Start + Side(Lengths[I]);
    if Plan.Down then
      Result[I] := ImageRect(0, Start, Thick, Finish - Start)
    else
      Result[I] := ImageRect(Start, 0, Finish - Start, Thick);
  end;
  Width := Finish;
  Height := Thick;
  if Plan.Down then
  begin
    Width := Thick;
    Height := Finish;
  end;
end;

{ TPhoto }

destructor TPhoto.Destroy;
begin
  Shown.Free;
  inherited Destroy;
end;

{ TPhotoThread }

constructor TPhotoThread.Create(Work: TThreadMethod);
begin
  FWork := Work;
  inherited Create(False);
end;

destructor TPhotoThread.Destroy;
begin
  inherited Destroy;
  FProblem.Free;
end;

procedure TPhotoThread.Execute;
begin
  try
    FWork;
  except
    FProblem := Exception(AcquireExceptionObject);
  end;
end;

{ TPhotoList }

constructor TPhotoList.Create(FindsFaces: Boolean; ThumbSide: Integer);
begin
  inherited Create;
  FPhotos := TObjectList.Create;
  FFailed := TStringList.Create;
  FFindsFaces := FindsFaces;
  FThumbSide := ThumbSide;
end;

destructor TPhotoList.Destroy;
begin
  { It waits until the thread is through. }
  FThread.Free;
  FFound.Free;
  FPhotos.Free;
  FFailed.Free;
  inherited Destroy;
end;

function TPhotoList.GetCount: Integer;
begin
  Result := FPhotos.Count;
end;

function TPhotoList.GetPhoto(Index: Integer): TPhoto;
begin
  Result := TPhoto(FPhotos[Index]);
end;

function TPhotoList.Add(const FileNames: array of string): Integer;
var
  I, J: Integer;
  IsKnown: Boolean;
  Photo: TPhoto;
begin
  Result := 0;
  for I := 0 to High(FileNames) do
  begin
    IsKnown := not IsPictureName(FileNames[I]);
    for J := 0 to Count - 1 do
      IsKnown := IsKnown or (Photos[J].FileName = FileNames[I]);
    if IsKnown then Continue;
    Photo := TPhoto.Create;
    Photo.FileName := FileNames[I];
    FPhotos.Add(Photo);
    Inc(Result);
  end;
end;

procedure TPhotoList.Remove(Index: Integer);
begin
  if FIsSaving or FIsStitching then Exit;
  { What is found out about it is dropped. }
  if Photos[Index] = FCurrent then
    FCurrent := nil;
  FPhotos.Delete(Index);
end;

procedure TPhotoList.Move(Index, NewIndex: Integer);
begin
  if not FIsSaving and not FIsStitching and (NewIndex >= 0) and (NewIndex < Count) then
    FPhotos.Move(Index, NewIndex);
end;

procedure TPhotoList.SetMarks(Index: Integer; const Marks: TFaceMarks);
begin
  if not FIsSaving then
    Photos[Index].Marks := Marks;
end;

function TPhotoList.ReadyCount: Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to Count - 1 do
    Inc(Result, Ord(Photos[I].State = psReady));
end;

{ Fills FFound, which only the thread touches until it is through }
procedure TPhotoList.LookWork;
var
  Source: TImageSource;
  Picture: TBitmapData;
  Session: TImageSession;
begin
  FFound.Version := VersionOf(FFound.FileName);
  Session := TImageSession.Open(ReadFile(FFound.FileName));
  try
    Source := Session.Source;
    Picture := Session.Composite;
    FFound.Width := Picture.Width;
    FFound.Height := Picture.Height;
    FFound.Format := Source.Format;
    FFound.Thumb := Session.Preview(nil, FThumbSide);
    FFound.State := psReady;
    { Only its first frame could be worked on, and what is in the others would go unseen. }
    if Source.IsAnimated then
      FFound.State := psMoving
    else if FFindsFaces then
      FFound.Marks := MarksOfFaces(FindFaces(Picture), Picture.Width, Picture.Height);
  finally
    Session.Free;
  end;
end;

procedure WriteNew(const FileName: string; const Data: TBytes);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName + '.part', fmCreate);
  try
    if Data <> nil then
      Stream.WriteBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
  if not RenameFile(FileName + '.part', FileName) then
  begin
    SysUtils.DeleteFile(FileName + '.part');
    raise EFCreateError.CreateFmt('Cannot write %s', [FileName]);
  end;
end;

procedure TPhotoList.SaveWork;
var
  Data: TBytes;
  Session: TImageSession;
  Commands, Step: TJson;
  Target: TImageFormat;
  Extension: string;
  W, H: Integer;
begin
  FWritten := '';
  Data := ReadFile(FCurrent.FileName);
  if VersionOf(FCurrent.FileName) <> FCurrent.Version then
    raise EFOpenError.Create('The photo is another one now');
  Extension := ExtractFileExt(FCurrent.FileName);
  if not IsCopied(FCurrent, FJob) then
  begin
    Target := FJob.Format;
    if Target = ifNone then
      Target := OwnFormat(FCurrent.Format);
    Session := TImageSession.Open(Data);
    try
      if FJob.Covers then
        Commands := CoverCommands(Session, FCurrent.Marks, FJob.Cover)
      else
      begin
        Commands := TJson.CreateArray;
        SizeAfter(FCurrent.Width, FCurrent.Height, FJob, W, H);
        if (W <> FCurrent.Width) or (H <> FCurrent.Height) then
        begin
          Step := Commands.Add(TJson.CreateObject);
          Step.Put('op', 'resize');
          Step.Put('width', W);
          Step.Put('height', H);
        end;
      end;
      if Commands.Count > 0 then
        Session.Apply('', Commands)
      else
        Commands.Free;
      if FJob.MostBytes > 0 then
        Data := Session.EncodeWithin(Target, FJob.MostBytes, FJob.KeepsMetadata).Data
      else
        Data := Session.Encode(Target, FJob.Quality, FJob.KeepsMetadata);
    finally
      Session.Free;
    end;
    Extension := ExtensionOf(Target);
  end;
  FWritten := FreePath(FFolder, ChangeFileExt(ExtractFileName(FCurrent.FileName), ''), Extension);
  WriteNew(FWritten, Data);
end;

procedure TPhotoList.StitchWork;
var
  Widths, Heights: array of Integer;
  Places: TStitchPlaces;
  Files: array of TPhoto;
  Whole, Part: TBitmapData;
  Source: TImageSource;
  I, W, H: Integer;
  Ink: Cardinal;
  P: PByte;
begin
  for I := 0 to Count - 1 do
    if Photos[I].State = psReady then
    begin
      SetLength(Files, Length(Files) + 1);
      Files[High(Files)] := Photos[I];
      SetLength(Widths, Length(Files));
      Widths[High(Files)] := Photos[I].Width;
      SetLength(Heights, Length(Files));
      Heights[High(Files)] := Photos[I].Height;
    end;
  Places := StitchLayout(Widths, Heights, FPlan, W, H);
  Whole := NewBitmap(W, H);
  Ink := InkOf(FPlan.GapColor);
  P := @Whole.Px[0];
  for I := 1 to W * H do
  begin
    P[0] := Ink shr 16 and 255;
    P[1] := Ink shr 8 and 255;
    P[2] := Ink and 255;
    P[3] := 255;
    Inc(P, 4);
  end;
  { One photo at a time is in memory. }
  for I := 0 to High(Files) do
  begin
    if VersionOf(Files[I].FileName) <> Files[I].Version then
      raise EFOpenError.Create('A photo is another one now');
    Part := DecodeImage(ReadFile(Files[I].FileName), Source);
    if (Part.Width <> Places[I].Width) or (Part.Height <> Places[I].Height) then
      Part := Resized(Part, Places[I].Width, Places[I].Height);
    DrawOver(Whole, Part, Places[I].X, Places[I].Y, 1);
    FNext := I + 1;
  end;
  FResult := Whole;
end;

{ The thread is through. }
procedure TPhotoList.Take;
var
  IsGood: Boolean;
begin
  FThread.WaitFor;
  IsGood := FThread.Problem = nil;
  FreeAndNil(FThread);
  if FIsStitching then
  begin
    FIsStitching := False;
    if not IsGood then
      FResult := Default(TBitmapData);
  end
  else if FIsSaving then
  begin
    if IsGood then
      Inc(FSaved)
    else
      FFailed.Add(ExtractFileName(FCurrent.FileName));
    FCurrent := nil;
    Inc(FNext);
  end
  else
  begin
    if FCurrent <> nil then
      if IsGood then
      begin
        FCurrent.State := FFound.State;
        FCurrent.Version := FFound.Version;
        FCurrent.Width := FFound.Width;
        FCurrent.Height := FFound.Height;
        FCurrent.Format := FFound.Format;
        FCurrent.Thumb := FFound.Thumb;
        FCurrent.Marks := FFound.Marks;
      end
      else
        FCurrent.State := psUnreadable;
    FCurrent := nil;
    FreeAndNil(FFound);
  end;
end;

function TPhotoList.Step: Boolean;
var
  I, Ready: Integer;
begin
  Result := False;
  if FThread <> nil then
  begin
    if not FThread.Finished then Exit;
    Take;
    Result := True;
  end;
  if FIsSaving then
  begin
    { The one after those that are done }
    Ready := 0;
    if not FStops then
      for I := 0 to Count - 1 do
        if Photos[I].State = psReady then
        begin
          if Ready = FNext then
          begin
            FCurrent := Photos[I];
            FThread := TPhotoThread.Create(SaveWork);
            Exit(True);
          end;
          Inc(Ready);
        end;
    FIsSaving := False;
    Exit(True);
  end;
  if FIsStitching then Exit;
  for I := 0 to Count - 1 do
    if Photos[I].State = psWaiting then
    begin
      FCurrent := Photos[I];
      FCurrent.State := psReading;
      FFound := TPhoto.Create;
      FFound.FileName := FCurrent.FileName;
      FThread := TPhotoThread.Create(LookWork);
      Exit(True);
    end;
end;

function TPhotoList.IsBusy: Boolean;
var
  I: Integer;
begin
  Result := (FThread <> nil) or FIsSaving or FIsStitching;
  for I := 0 to Count - 1 do
    Result := Result or (Photos[I].State in [psWaiting, psReading]);
end;

procedure TPhotoList.Finish;
begin
  while IsBusy do
  begin
    if FThread <> nil then
      FThread.WaitFor;
    Step;
  end;
end;

procedure TPhotoList.StartSaving(const Parent, Name: string; const Job: TPhotoJob);
begin
  if IsBusy then Exit;
  FFolder := FreePath(Parent, Name);
  if not CreateDir(FFolder) then
    raise EFCreateError.CreateFmt('Cannot make %s', [FFolder]);
  FJob := Job;
  FNext := 0;
  FSaved := 0;
  FFailed.Clear;
  FStops := False;
  FIsSaving := True;
end;

procedure TPhotoList.StopSaving;
begin
  FStops := True;
end;

procedure TPhotoList.StartStitching(const Plan: TStitchPlan);
begin
  if IsBusy or (ReadyCount = 0) then Exit;
  FPlan := Plan;
  FNext := 0;
  FResult := Default(TBitmapData);
  FIsStitching := True;
  FThread := TPhotoThread.Create(StitchWork);
end;

end.
