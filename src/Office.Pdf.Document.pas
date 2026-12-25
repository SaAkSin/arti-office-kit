{ A PDF file that is worked on: its pages in their order, what can be done with them, its outline
  and its properties, with steps that can be taken back, and saving. }
unit Office.Pdf.Document;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Content;

type
  TPdfPlace = record
    { -1 when it leads nowhere }
    Page: Integer;
    { In the space of the page. HasTop tells whether Y is given. }
    X, Y: Double;
    HasTop: Boolean;
  end;

  TPdfOutlineItem = class
  private
    FItems: TFPObjectList;
    function GetItem(Index: Integer): TPdfOutlineItem;
  public
    Title: string;
    Place: TPdfPlace;
    Uri: string;
    IsOpen, IsBold, IsItalic: Boolean;
    constructor Create;
    destructor Destroy; override;
    function Add(const ATitle: string; APage: Integer): TPdfOutlineItem;
    function Count: Integer;
    property Items[Index: Integer]: TPdfOutlineItem read GetItem; default;
    property List: TFPObjectList read FItems;
  end;

  TPdfInfo = record
    Title, Author, Subject, Keywords, Creator, Producer, Created, Changed: string;
  end;

  TIntegers = array of Integer;

  TPdfStep = record
    Changes: TPdfChanges;
    { The numbers of the pages that look different }
    Pages: TIntegers;
    { The order or the count of pages changed. }
    IsOrder: Boolean;
    Name: string;
    { The state after it, to know whether the file is as it was saved }
    Stamp, Before: Integer;
    WasNew: Boolean;
    { And after it }
    IsNew: Boolean;
  end;

  TPdfDocument = class
  private
    FPages: array of Integer;
    FSteps: array of TPdfStep;
    FStepCount, FStepAt: Integer;
    FDepth: Integer;
    FStep: TPdfStep;
    FStamp, FLastStamp, FSavedStamp: Integer;
    FStamps: TFPHashList;
    FOnChange: TNotifyEvent;
    FNewCrypt: TObject;
    FChangesCrypt, FCryptSaved, FMustBeNew: Boolean;
    FIsFresh: Boolean;
    procedure ReadPages;
    procedure WritePages(const Order: TIntegers);
    function GetPage(Index: Integer): TPdfObj;
    function CopyPage(From: TPdfDocument; Index: Integer; Map: TFPHashList): Integer;
    procedure CopyFields(From: TPdfDocument; const List: TIntegers; Map: TFPHashList);
    procedure CopyLayers(From: TPdfDocument; Map: TFPHashList);
    procedure SetUp;
    procedure Restamp(const Step: TPdfStep);
  public
    Pdf: TPdfFile;
    Store: TPdfStore;
    { Raises EPdfPassword or EPdfFile }
    constructor Create(const Bytes: TBytes; const Password: string = '');
    { With one empty page }
    constructor CreateNew(Width: Double = 595.28; Height: Double = 841.89);
    destructor Destroy; override;

    { Steps may be within each other. The outer one counts. }
    procedure BeginStep(const Name: string);
    procedure EndStep;
    { Forgets what was done since BeginStep }
    procedure DropStep;
    { The page looks different after this step. }
    procedure Touch(Index: Integer);
    { After something that must not be found in the file any more }
    procedure MustBeNew;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    procedure Undo;
    procedure Redo;
    function UndoName: string;
    function Modified: Boolean;

    function PageCount: Integer;
    function PageNumber(Index: Integer): Integer;
    function IndexOfPage(Num: Integer): Integer;
    { Grows with every change of the page }
    function PageStamp(Index: Integer): Integer;
    { As it is shown }
    procedure PageSize(Index: Integer; out Width, Height: Double);
    { The page itself, to be changed }
    function EditPage(Index: Integer): TPdfObj;
    { The resources of the page as an object of its own that can be changed, and one of their
      lists }
    function EditResources(Index: Integer): TPdfObj;
    function EditResourceList(Index: Integer; const Name: string): TPdfObj;
    { A name that is still free in a list of the resources, and puts the value there }
    function AddResource(Index: Integer; const List, Prefix: string; Value: TPdfObj): string;
    { More to draw above or under what the page has. Mark tells what it is, to find it again. }
    procedure AddContents(Index: Integer; const Ops: string; Above: Boolean;
      const Mark: string = '');
    { Takes parts with this mark away. False when there are none. }
    function RemoveContents(Index: Integer; const Mark: string): Boolean;
    { What the page has without the parts with marks. Offset is a place in all of its contents, and
      then the same place in the result. }
    function OwnContents(Index: Integer; var Offset: Integer): TBytes;
    { Takes the place of those. The parts with marks stay above or under it. }
    procedure SetContents(Index: Integer; const Data: TBytes);

    procedure RotatePages(const List: TIntegers; Angle: Integer);
    procedure DeletePages(const List: TIntegers);
    { To in front of the page At }
    procedure MovePages(const List: TIntegers; At: Integer);
    procedure ReversePages;
    procedure InsertBlank(At: Integer; Width, Height: Double);
    procedure CopyPages(const List: TIntegers; At: Integer);
    { All pages when the list is empty }
    procedure InsertFrom(Other: TPdfDocument; const List: TIntegers; At: Integer);
    { The box is as the page is shown, with its first corner in the upper left. }
    procedure CropPages(const List: TIntegers; X, Y, W, H: Double);
    procedure UncropPages(const List: TIntegers);
    { Gives pages another size, with what is on them fitted into the middle }
    procedure ResizePages(const List: TIntegers; Width, Height: Double);
    { A new file with some of the pages }
    function Extract(const List: TIntegers): TBytes;

    { The place that a destination or an action leads to }
    function PlaceOf(Dest: TPdfObj): TPdfPlace;
    function PlaceOfAction(Holder: TPdfObj; out Uri: string): TPdfPlace;
    function NewDest(const Place: TPdfPlace): TPdfObj;
    { Owned by the caller }
    function ReadOutline: TPdfOutlineItem;
    procedure WriteOutline(Root: TPdfOutlineItem);
    function Info: TPdfInfo;
    procedure SetInfo(const Value: TPdfInfo);
    function IsEncrypted: Boolean;
    { Whether something may be changed with the password that was given }
    function MayChange: Boolean;
    { Both empty takes the password away. It counts from the next save on. }
    procedure SetPasswords(const User, Owner: string; Permissions: LongInt = -4);
    function ChangesPassword: Boolean;
    function IsSigned: Boolean;
    function Save: TBytes;
    procedure Saved;
    { Whether it was made here and never saved }
    property IsFresh: Boolean read FIsFresh;
    property Pages[Index: Integer]: TPdfObj read GetPage; default;
    { The pages may have changed. }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

function AllPages(Count: Integer): TIntegers;
{ Such as "1-3, 5, 8-". Raises an exception when it cannot be read. }
function PagesOfText(const Text: string; Count: Integer): TIntegers;
function TextOfPages(const List: TIntegers): string;
function PdfDateNow: string;
{ 2026-12-25 07:30 for the dates of PDF files, or the text as it is }
function ReadableDate(const Date: string): string;

implementation

uses
  Math, DateUtils, Office.Pdf.Crypt, Office.Pdf.Paint;

function AllPages(Count: Integer): TIntegers;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Count);
  for I := 0 to Count - 1 do
    Result[I] := I;
end;

function PagesOfText(const Text: string; Count: Integer): TIntegers;
var
  Part: string;
  P, A, B, I: Integer;
begin
  Result := nil;
  for Part in Text.Split([',', ' ']) do
  begin
    if Trim(Part) = '' then Continue;
    P := Pos('-', Part);
    if P = 0 then
    begin
      A := StrToIntDef(Part, 0);
      B := A;
    end
    else
    begin
      A := StrToIntDef(Copy(Part, 1, P - 1), 1);
      B := StrToIntDef(Copy(Part, P + 1, 10), Count);
    end;
    if (A < 1) or (B < A) or (A > Count) then
      raise Exception.Create('쪽 번호를 읽지 못했습니다: ' + Part);
    for I := A to Min(B, Count) do
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := I - 1;
    end;
  end;
end;

function TextOfPages(const List: TIntegers): string;
var
  I, From: Integer;
begin
  Result := '';
  I := 0;
  while I <= High(List) do
  begin
    From := I;
    while (I < High(List)) and (List[I + 1] = List[I] + 1) do
      Inc(I);
    if Result <> '' then
      Result := Result + ', ';
    Result := Result + IntToStr(List[From] + 1);
    if I > From then
      Result := Result + '-' + IntToStr(List[I] + 1);
    Inc(I);
  end;
end;

function PdfDateNow: string;
var
  Offset: Integer;
begin
  Offset := -GetLocalTimeOffset;
  Result := 'D:' + FormatDateTime('yyyymmddhhnnss', Now);
  if Offset < 0 then
    Result := Result + '-'
  else
    Result := Result + '+';
  Result := Result + Format('%.2d''%.2d''', [Abs(Offset) div 60, Abs(Offset) mod 60]);
end;

function ReadableDate(const Date: string): string;
var
  S: string;
  I: Integer;
begin
  S := Date;
  if Copy(S, 1, 2) = 'D:' then
    S := Copy(S, 3, 100);
  for I := 1 to 8 do
    if (I > Length(S)) or not (S[I] in ['0'..'9']) then Exit(Date);
  Result := Copy(S, 1, 4) + '-' + Copy(S, 5, 2) + '-' + Copy(S, 7, 2);
  if Length(S) >= 12 then
    Result := Result + ' ' + Copy(S, 9, 2) + ':' + Copy(S, 11, 2);
end;

function IsIn(const List: TIntegers; Value: Integer): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(List) do
    if List[I] = Value then Exit(True);
end;

{ TPdfOutlineItem }

constructor TPdfOutlineItem.Create;
begin
  inherited;
  FItems := TFPObjectList.Create(True);
  Place.Page := -1;
end;

destructor TPdfOutlineItem.Destroy;
begin
  FItems.Free;
  inherited;
end;

function TPdfOutlineItem.GetItem(Index: Integer): TPdfOutlineItem;
begin
  Result := TPdfOutlineItem(FItems[Index]);
end;

function TPdfOutlineItem.Count: Integer;
begin
  Result := FItems.Count;
end;

function TPdfOutlineItem.Add(const ATitle: string; APage: Integer): TPdfOutlineItem;
begin
  Result := TPdfOutlineItem.Create;
  Result.Title := ATitle;
  Result.Place.Page := APage;
  FItems.Add(Result);
end;

{ TPdfDocument }

constructor TPdfDocument.Create(const Bytes: TBytes; const Password: string);
begin
  inherited Create;
  Pdf := TPdfFile.Create(Bytes, Password);
  SetUp;
  if PageCount = 0 then
    raise EPdfFile.Create('쪽이 없는 PDF입니다');
end;

constructor TPdfDocument.CreateNew(Width, Height: Double);
var
  Root, Tree, Page: TPdfObj;
begin
  inherited Create;
  Pdf := TPdfFile.CreateEmpty;
  Tree := Pdf.NewDict('Pages');
  Tree.Put('Kids', Pdf.NewArray);
  Tree.PutInt('Count', 1);
  Tree := Pdf.AddObject(Tree);
  Page := Pdf.NewDict('Page');
  Page.Put('Parent', Tree);
  Page.Put('MediaBox', Pdf.NewNumbers([0, 0, Width, Height]));
  Page.Put('Resources', Pdf.NewDict);
  Pdf.Resolve(Tree).Get('Kids').Add(Pdf.AddObject(Page));
  Root := Pdf.NewDict('Catalog');
  Root.Put('Pages', Tree);
  Pdf.Trailer.Put('Root', Pdf.AddObject(Root));
  FIsFresh := True;
  FMustBeNew := True;
  SetUp;
end;

procedure TPdfDocument.SetUp;
begin
  Store := TPdfStore.Create(Pdf);
  FStamps := TFPHashList.Create;
  ReadPages;
end;

destructor TPdfDocument.Destroy;
begin
  FNewCrypt.Free;
  FStamps.Free;
  Store.Free;
  Pdf.Free;
  inherited;
end;

procedure TPdfDocument.ReadPages;
var
  N, Next: Integer;
  Seen: array of Boolean;

  procedure Visit(Holder: TPdfObj; Index, Depth: Integer);
  var
    Raw, Node: TPdfObj;
    K: Integer;
  begin
    Raw := Holder.Items[Index];
    Node := Pdf.Resolve(Raw);
    if not Node.IsDict or (Depth > 60) then Exit;
    if Raw.Kind = pkRef then
    begin
      if (Raw.Int >= Length(Seen)) or Seen[Raw.Int] and Node.Has('Kids') then Exit;
      Seen[Raw.Int] := True;
    end;
    if Node.Get('Kids').Kind = pkArray then
    begin
      for K := 0 to Node.Get('Kids').Count - 1 do
        Visit(Node.Get('Kids'), K, Depth + 1);
      Exit;
    end;
    if Node.Get('Type').Str = 'Pages' then Exit;
    if N = Length(FPages) then
      SetLength(FPages, N * 2 + 16);
    if Raw.Kind = pkRef then
      FPages[N] := Raw.Int
    else
    begin
      { Pages need a number to be told apart. }
      Raw := Pdf.AddObject(Node);
      FPages[N] := Raw.Int;
      Holder.Delete(Index);
      Holder.Insert(Index, Raw);
    end;
    Inc(N);
  end;

var
  List: TPdfObj;
begin
  N := 0;
  FPages := nil;
  SetLength(Seen, Pdf.Count);
  List := Pdf.NewArray;
  List.Add(Pdf.Trailer.Get('Root').Raw('Pages'));
  Visit(List, 0, 0);
  { Some files lost their tree, but not the pages. }
  if N = 0 then
    for Next := 1 to Pdf.Count - 1 do
      if Pdf.Load(Next).Get('Type').IsName('Page') then
      begin
        SetLength(FPages, N + 1);
        FPages[N] := Next;
        Inc(N);
        FMustBeNew := True;
      end;
  SetLength(FPages, N);
end;

function TPdfDocument.GetPage(Index: Integer): TPdfObj;
begin
  Result := Pdf.Load(FPages[Index]);
end;

function TPdfDocument.PageCount: Integer;
begin
  Result := Length(FPages);
end;

function TPdfDocument.PageNumber(Index: Integer): Integer;
begin
  Result := FPages[Index];
end;

function TPdfDocument.IndexOfPage(Num: Integer): Integer;
var
  I: Integer;
begin
  for I := 0 to High(FPages) do
    if FPages[I] = Num then Exit(I);
  Result := -1;
end;

function TPdfDocument.PageStamp(Index: Integer): Integer;
begin
  Result := PtrInt(FStamps.Find(IntToStr(FPages[Index])));
end;

procedure TPdfDocument.PageSize(Index: Integer; out Width, Height: Double);
begin
  PageMatrix(Pages[Index], 1, Width, Height);
end;

procedure TPdfDocument.Touch(Index: Integer);
begin
  if IsIn(FStep.Pages, FPages[Index]) then Exit;
  SetLength(FStep.Pages, Length(FStep.Pages) + 1);
  FStep.Pages[High(FStep.Pages)] := FPages[Index];
end;

procedure TPdfDocument.MustBeNew;
begin
  FMustBeNew := True;
end;

procedure TPdfDocument.BeginStep(const Name: string);
begin
  Inc(FDepth);
  if FDepth > 1 then Exit;
  FStep := Default(TPdfStep);
  FStep.Name := Name;
  FStep.WasNew := FMustBeNew;
  Pdf.BeginStep;
end;

procedure TPdfDocument.Restamp(const Step: TPdfStep);
var
  I, K: Integer;
  Name: string;
begin
  for I := 0 to High(Step.Pages) do
  begin
    Name := IntToStr(Step.Pages[I]);
    Inc(FLastStamp);
    K := FStamps.FindIndexOf(Name);
    if K >= 0 then
      FStamps[K] := Pointer(PtrInt(FLastStamp))
    else
      FStamps.Add(Name, Pointer(PtrInt(FLastStamp)));
  end;
  if Step.IsOrder then
    ReadPages;
  Store.ForgetLayers;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TPdfDocument.EndStep;
begin
  Dec(FDepth);
  if FDepth > 0 then Exit;
  FStep.Changes := Pdf.EndStep;
  if FStep.Changes = nil then Exit;
  Inc(FLastStamp);
  FStep.Before := FStamp;
  FStamp := FLastStamp;
  FStep.Stamp := FStamp;
  FStep.IsNew := FMustBeNew;
  { What was taken back cannot come again now. }
  FStepCount := FStepAt;
  if FStepCount = Length(FSteps) then
    SetLength(FSteps, FStepCount * 2 + 16);
  FSteps[FStepCount] := FStep;
  Inc(FStepCount);
  FStepAt := FStepCount;
  Restamp(FStep);
end;

procedure TPdfDocument.DropStep;
begin
  Dec(FDepth);
  if FDepth > 0 then Exit;
  Pdf.TakeBack(Pdf.EndStep);
  FMustBeNew := FStep.WasNew;
  ReadPages;
end;

function TPdfDocument.CanUndo: Boolean;
begin
  Result := FStepAt > 0;
end;

function TPdfDocument.CanRedo: Boolean;
begin
  Result := FStepAt < FStepCount;
end;

function TPdfDocument.UndoName: string;
begin
  Result := '';
  if CanUndo then
    Result := FSteps[FStepAt - 1].Name;
end;

procedure TPdfDocument.Undo;
begin
  if not CanUndo then Exit;
  Dec(FStepAt);
  Pdf.TakeBack(FSteps[FStepAt].Changes);
  FStamp := FSteps[FStepAt].Before;
  FMustBeNew := FMustBeNew and FSteps[FStepAt].WasNew;
  Restamp(FSteps[FStepAt]);
end;

procedure TPdfDocument.Redo;
begin
  if not CanRedo then Exit;
  Pdf.DoAgain(FSteps[FStepAt].Changes);
  FStamp := FSteps[FStepAt].Stamp;
  FMustBeNew := FMustBeNew or FSteps[FStepAt].IsNew;
  Inc(FStepAt);
  Restamp(FSteps[FStepAt - 1]);
end;

function TPdfDocument.Modified: Boolean;
begin
  Result := (FStamp <> FSavedStamp) or FChangesCrypt and not FCryptSaved;
end;

{ Changing pages }

function TPdfDocument.EditPage(Index: Integer): TPdfObj;
begin
  Touch(Index);
  Result := Pdf.Edit(FPages[Index]);
end;

function TPdfDocument.EditResources(Index: Integer): TPdfObj;
var
  Page, Raw: TPdfObj;
begin
  Page := EditPage(Index);
  Raw := Page.Raw('Resources');
  { Others may use the same resources, so that this page gets its own. }
  if (Raw.Kind = pkRef) or not Raw.IsDict then
  begin
    Raw := PageValue(Page, 'Resources');
    if Raw.IsDict then
      Raw := Pdf.Clone(Raw)
    else
      Raw := Pdf.NewDict;
    Page.Put('Resources', Raw);
  end;
  Result := Raw;
end;

function TPdfDocument.EditResourceList(Index: Integer; const Name: string): TPdfObj;
var
  Res, Raw: TPdfObj;
begin
  Res := EditResources(Index);
  Raw := Res.Raw(Name);
  if (Raw.Kind = pkRef) or not Raw.IsDict then
  begin
    Raw := Res.Get(Name);
    if Raw.IsDict then
      Raw := Pdf.Clone(Raw)
    else
      Raw := Pdf.NewDict;
    Res.Put(Name, Raw);
  end;
  Result := Raw;
end;

function TPdfDocument.AddResource(Index: Integer; const List, Prefix: string;
  Value: TPdfObj): string;
var
  Dict: TPdfObj;
  N: Integer;
begin
  Dict := EditResourceList(Index, List);
  N := 1;
  while Dict.Has(Prefix + IntToStr(N)) do
    Inc(N);
  Result := Prefix + IntToStr(N);
  Dict.Put(Result, Value);
end;

procedure TPdfDocument.AddContents(Index: Integer; const Ops: string; Above: Boolean;
  const Mark: string);
var
  Page, Old, List, Part: TPdfObj;
  I: Integer;
  Lead: string;
begin
  Page := EditPage(Index);
  Old := Page.Raw('Contents');
  List := Pdf.NewArray;
  if Pdf.Resolve(Old).Kind = pkArray then
  begin
    for I := 0 to Pdf.Resolve(Old).Count - 1 do
      List.Add(Pdf.Resolve(Old).Items[I]);
  end
  else if not Old.IsNull then
    List.Add(Old);
  { What the page does to the matrix must not reach the new part. }
  Lead := 'q'#10;
  if Above and (List.Count > 0) and (List[0].Get('AOLead').AsInt = 0) then
  begin
    Part := Pdf.NewStream(TextToBytes(Lead));
    Part.PutInt('AOLead', 1);
    List.Insert(0, Pdf.AddObject(Part));
    Part := Pdf.NewStream(TextToBytes(#10'Q'#10));
    Part.PutInt('AOLead', 2);
    List.Add(Pdf.AddObject(Part));
  end;
  Part := Pdf.NewStream(TextToBytes('q'#10 + Ops + #10'Q'#10));
  if Mark <> '' then
    Part.PutName('AOMark', Mark);
  if Above then
    List.Add(Pdf.AddObject(Part))
  else
    List.Insert(0, Pdf.AddObject(Part));
  { With something under it, the first part is not the lead any more. }
  Page.Put('Contents', List);
end;

function TPdfDocument.RemoveContents(Index: Integer; const Mark: string): Boolean;
var
  Old, List: TPdfObj;
  I: Integer;
begin
  Old := Pages[Index].Get('Contents');
  Result := False;
  if Old.Kind <> pkArray then Exit;
  List := Pdf.NewArray;
  for I := 0 to Old.Count - 1 do
    if Old[I].Get('AOMark').Str = Mark then
      Result := True
    else
      List.Add(Old.Items[I]);
  if Result then
    EditPage(Index).Put('Contents', List);
end;

function TPdfDocument.OwnContents(Index: Integer; var Offset: Integer): TBytes;
var
  All_: TPdfObj;
  Part: TBytes;
  I, N, From, At: Integer;
begin
  All_ := Pages[Index].Get('Contents');
  if All_.Kind <> pkArray then Exit(PageContents(Pages[Index]));
  Result := nil;
  From := 0;
  At := Offset;
  for I := 0 to All_.Count - 1 do
  begin
    if All_[I].Kind <> pkStream then Continue;
    Part := Pdf.Decode(All_[I]);
    if All_[I].Has('AOMark') then
    begin
      if At > From then
        Dec(Offset, Length(Part) + 1);
      Inc(From, Length(Part) + 1);
      Continue;
    end;
    Inc(From, Length(Part) + 1);
    N := Length(Result);
    SetLength(Result, N + Length(Part) + 1);
    if Part <> nil then
      Move(Part[0], Result[N], Length(Part));
    Result[High(Result)] := 10;
  end;
end;

procedure TPdfDocument.SetContents(Index: Integer; const Data: TBytes);
var
  Old, List, New_: TPdfObj;
  I: Integer;
  IsDone: Boolean;
begin
  Old := Pages[Index].Get('Contents');
  New_ := Pdf.AddObject(Pdf.NewStream(Data));
  List := New_;
  if Old.Kind = pkArray then
  begin
    List := Pdf.NewArray;
    IsDone := False;
    for I := 0 to Old.Count - 1 do
      if Old[I].Has('AOMark') then
        List.Add(Old.Items[I])
      else if not IsDone then
      begin
        List.Add(New_);
        IsDone := True;
      end;
    if not IsDone then
      List.Add(New_);
  end;
  EditPage(Index).Put('Contents', List);
end;

const
  Inherited_: array[0..3] of string = ('Resources', 'MediaBox', 'CropBox', 'Rotate');

{ All pages under one node, which is what makes any order easy }
procedure TPdfDocument.WritePages(const Order: TIntegers);
var
  Root, Tree, Kids, Page, Value: TPdfObj;
  I, K, TreeNum: Integer;
begin
  Root := Pdf.Trailer.Get('Root');
  if (Root.Raw('Pages').Kind <> pkRef) or not Root.Get('Pages').IsDict then
  begin
    Root := Pdf.Edit(Pdf.Trailer.Raw('Root').Int);
    Root.Put('Pages', Pdf.AddObject(Pdf.NewDict('Pages')));
  end;
  TreeNum := Root.Raw('Pages').Int;
  Kids := Pdf.NewArray;
  for I := 0 to High(Order) do
  begin
    Page := Pdf.Load(Order[I]);
    if (Page.Raw('Parent').Kind <> pkRef) or (Page.Raw('Parent').Int <> TreeNum) then
    begin
      Page := Pdf.Edit(Order[I]);
      for K := 0 to High(Inherited_) do
        if Page.Get(Inherited_[K]).IsNull then
        begin
          Value := PageValue(Page, Inherited_[K]);
          if not Value.IsNull then
            Page.Put(Inherited_[K], Pdf.Clone(Value));
        end;
      Page.Put('Parent', Pdf.NewRef(TreeNum));
    end;
    Kids.Add(Pdf.NewRef(Order[I]));
  end;
  Tree := Pdf.Edit(TreeNum);
  Tree.Put('Kids', Kids);
  Tree.PutInt('Count', Length(Order));
  { Labels for pages go by their old places. }
  if Pdf.Trailer.Get('Root').Has('PageLabels') then
    Pdf.Edit(Pdf.Trailer.Raw('Root').Int).Remove('PageLabels');
  FStep.IsOrder := True;
  FPages := Copy(Order);
end;

procedure TPdfDocument.RotatePages(const List: TIntegers; Angle: Integer);
var
  I: Integer;
begin
  BeginStep('회전');
  for I := 0 to High(List) do
    EditPage(List[I]).PutInt('Rotate', ((PageRotation(Pages[List[I]]) + Angle) mod 360 + 360)
      mod 360);
  EndStep;
end;

procedure TPdfDocument.DeletePages(const List: TIntegers);
var
  Order: TIntegers;
  I, N: Integer;
begin
  Order := nil;
  SetLength(Order, PageCount);
  N := 0;
  for I := 0 to PageCount - 1 do
    if not IsIn(List, I) then
    begin
      Order[N] := FPages[I];
      Inc(N);
    end;
  if N = 0 then
    raise Exception.Create('모든 쪽을 지울 수는 없습니다');
  SetLength(Order, N);
  BeginStep('페이지 삭제');
  WritePages(Order);
  { Pages that were taken away should not stay in the file. }
  FMustBeNew := True;
  EndStep;
end;

procedure TPdfDocument.MovePages(const List: TIntegers; At: Integer);
var
  Order: TIntegers;
  I, N: Integer;

  procedure Put(Index: Integer);
  begin
    Order[N] := FPages[Index];
    Inc(N);
  end;

begin
  Order := nil;
  SetLength(Order, PageCount);
  N := 0;
  for I := 0 to At - 1 do
    if not IsIn(List, I) then
      Put(I);
  for I := 0 to High(List) do
    Put(List[I]);
  for I := At to PageCount - 1 do
    if not IsIn(List, I) then
      Put(I);
  BeginStep('페이지 옮기기');
  WritePages(Order);
  EndStep;
end;

procedure TPdfDocument.ReversePages;
var
  Order: TIntegers;
  I: Integer;
begin
  Order := nil;
  SetLength(Order, PageCount);
  for I := 0 to High(Order) do
    Order[I] := FPages[High(Order) - I];
  BeginStep('역순 정렬');
  WritePages(Order);
  EndStep;
end;

procedure TPdfDocument.InsertBlank(At: Integer; Width, Height: Double);
var
  Page: TPdfObj;
  Order: TIntegers;
begin
  BeginStep('빈 페이지 삽입');
  Page := Pdf.NewDict('Page');
  Page.Put('MediaBox', Pdf.NewNumbers([0, 0, Width, Height]));
  Page.Put('Resources', Pdf.NewDict);
  Order := Copy(FPages);
  Insert(Integer(Pdf.AddObject(Page).Int), Order, At);
  WritePages(Order);
  EndStep;
end;

{ Fields that several pages share are taken along with the first of them. }
function TPdfDocument.CopyPage(From: TPdfDocument; Index: Integer; Map: TFPHashList): Integer;
var
  Old, Page, Value, Notes, Note: TPdfObj;
  I: Integer;
begin
  Old := From.Pages[Index];
  Page := Pdf.NewObj(pkDict);
  for I := 0 to Old.Count - 1 do
    if (Old.Keys[I] <> 'Parent') and (Old.Keys[I] <> 'StructParents') and
      (Old.Keys[I] <> 'Annots') and (Old.Keys[I] <> 'B') then
      Page.Put(Old.Keys[I], Pdf.Import(Old.Items[I], Map));
  for I := 0 to High(Inherited_) do
    if not Old.Has(Inherited_[I]) then
    begin
      Value := PageValue(Old, Inherited_[I]);
      if not Value.IsNull then
        Page.Put(Inherited_[I], Pdf.Import(Value, Map));
    end;
  if Old.Get('Annots').Count > 0 then
  begin
    Notes := Pdf.NewArray;
    for I := 0 to Old.Get('Annots').Count - 1 do
    begin
      Note := Old.Get('Annots').Items[I];
      if not From.Pdf.Resolve(Note).IsDict then Continue;
      Notes.Add(Pdf.Import(Note, Map));
    end;
    Page.Put('Annots', Notes);
  end;
  Result := PtrInt(Map.Find(IntToStr(From.FPages[Index])));
  Pdf.Replace(Result, Page);
end;

{ The form gets the fields of the pages that came. }
procedure TPdfDocument.CopyFields(From: TPdfDocument; const List: TIntegers; Map: TFPHashList);
var
  Root, Form, Fields, Notes, Field, Old, Res, Target, Names: TPdfObj;
  I, K, J, Num, Guard, N: Integer;
  Done: TIntegers;
  FieldName: string;

  function IsTaken(const Name: string): Boolean;
  var
    F: Integer;
  begin
    Result := False;
    for F := 0 to Fields.Count - 1 do
      if Fields[F].Get('T').Text = Name then Exit(True);
  end;

begin
  Old := From.Pdf.Trailer.Get('Root').Get('AcroForm');
  if not Old.IsDict then Exit;
  Done := nil;
  Form := nil;
  Fields := nil;
  for I := 0 to High(List) do
  begin
    Num := PtrInt(Map.Find(IntToStr(From.FPages[List[I]])));
    Notes := Pdf.Load(Num).Get('Annots');
    for K := 0 to Notes.Count - 1 do
    begin
      if not Notes[K].Get('Subtype').IsName('Widget') or (Notes.Items[K].Kind <> pkRef) then
        Continue;
      Field := Notes.Items[K];
      Guard := 0;
      while (Pdf.Resolve(Field).Raw('Parent').Kind = pkRef) and
        Pdf.Resolve(Field).Get('Parent').IsDict and (Guard < 40) do
      begin
        Field := Pdf.Resolve(Field).Raw('Parent');
        Inc(Guard);
      end;
      if IsIn(Done, Field.Int) then Continue;
      SetLength(Done, Length(Done) + 1);
      Done[High(Done)] := Field.Int;
      if Form = nil then
      begin
        Root := Pdf.Edit(Pdf.Trailer.Raw('Root').Int);
        Form := Pdf.EditInside(Root, 'AcroForm', pkDict);
        Fields := Pdf.EditInside(Form, 'Fields', pkArray);
        if not Form.Has('DA') and Old.Has('DA') then
          Form.Put('DA', Pdf.Import(Old.Raw('DA'), Map));
        Res := Pdf.EditInside(Form, 'DR', pkDict);
        for J := 0 to Old.Get('DR').Count - 1 do
        begin
          Target := Pdf.EditInside(Res, Old.Get('DR').Keys[J], pkDict);
          Names := Old.Get('DR')[J];
          if Names.IsDict and Target.IsDict then
            for N := 0 to Names.Count - 1 do
              if not Target.Has(Names.Keys[N]) then
                Target.Put(Names.Keys[N], Pdf.Import(Names.Items[N], Map));
        end;
      end;
      { Two fields with one name would have one value. }
      FieldName := Pdf.Resolve(Field).Get('T').Text;
      if IsTaken(FieldName) then
      begin
        N := 2;
        while IsTaken(FieldName + '_' + IntToStr(N)) do
          Inc(N);
        Pdf.Edit(Field.Int).PutText('T', FieldName + '_' + IntToStr(N));
      end;
      Fields.Add(Pdf.NewRef(Field.Int));
    end;
  end;
end;

{ Without the settings of its layers, a page would show what is hidden. }
procedure TPdfDocument.CopyLayers(From: TPdfDocument; Map: TFPHashList);
var
  Old, Root, Mine, Setup, List: TPdfObj;
  I, K: Integer;
const
  Lists: array[0..4] of string = ('ON', 'OFF', 'Order', 'Locked', 'AS');
begin
  Old := From.Pdf.Trailer.Get('Root').Get('OCProperties');
  if not Old.IsDict or (Old.Get('OCGs').Count = 0) then Exit;
  Root := Pdf.Edit(Pdf.Trailer.Raw('Root').Int);
  if not Root.Get('OCProperties').IsDict then
  begin
    Root.Put('OCProperties', Pdf.Import(Old, Map));
    Exit;
  end;
  Mine := Pdf.EditInside(Root, 'OCProperties', pkDict);
  List := Pdf.EditInside(Mine, 'OCGs', pkArray);
  for I := 0 to Old.Get('OCGs').Count - 1 do
    List.Add(Pdf.Import(Old.Get('OCGs').Items[I], Map));
  Setup := Pdf.EditInside(Mine, 'D', pkDict);
  for K := 0 to High(Lists) do
    if Old.Get('D').Get(Lists[K]).Count > 0 then
    begin
      List := Pdf.EditInside(Setup, Lists[K], pkArray);
      for I := 0 to Old.Get('D').Get(Lists[K]).Count - 1 do
        List.Add(Pdf.Import(Old.Get('D').Get(Lists[K]).Items[I], Map));
    end;
end;

procedure TPdfDocument.InsertFrom(Other: TPdfDocument; const List: TIntegers; At: Integer);
var
  Map: TFPHashList;
  I, Num: Integer;
  Order, Chosen: TIntegers;
  Nothing: TPdfObj;
begin
  Chosen := List;
  if Chosen = nil then
    Chosen := AllPages(Other.PageCount);
  BeginStep('페이지 가져오기');
  Map := TFPHashList.Create;
  try
    { What leads to pages that do not come along leads to nothing. }
    Nothing := Pdf.AddObject(Pdf.Null);
    for I := 0 to Other.PageCount - 1 do
      if IsIn(Chosen, I) then
        Map.Add(IntToStr(Other.FPages[I]), Pointer(PtrInt(Pdf.AddObject(Pdf.Null).Int)))
      else
        Map.Add(IntToStr(Other.FPages[I]), Pointer(PtrInt(Nothing.Int)));
    Order := Copy(FPages);
    for I := 0 to High(Chosen) do
    begin
      Num := CopyPage(Other, Chosen[I], Map);
      Insert(Num, Order, At + I);
    end;
    CopyFields(Other, Chosen, Map);
    CopyLayers(Other, Map);
    WritePages(Order);
  finally
    Map.Free;
  end;
  EndStep;
end;

procedure TPdfDocument.CopyPages(const List: TIntegers; At: Integer);
var
  Bytes: TBytes;
  Other: TPdfDocument;
begin
  Bytes := Extract(List);
  Other := TPdfDocument.Create(Bytes);
  try
    InsertFrom(Other, nil, At);
  finally
    Other.Free;
  end;
end;

function TPdfDocument.Extract(const List: TIntegers): TBytes;
var
  New_: TPdfDocument;
begin
  New_ := TPdfDocument.CreateNew;
  try
    New_.InsertFrom(Self, List, 0);
    New_.DeletePages(TIntegers.Create(New_.PageCount - 1));
    Result := New_.Pdf.SaveNew(nil);
  finally
    New_.Free;
  end;
end;

procedure TPdfDocument.CropPages(const List: TIntegers; X, Y, W, H: Double);
var
  I: Integer;
  M: TPdfMatrix;
  PW, PH, X1, Y1, X2, Y2: Double;
begin
  BeginStep('페이지 자르기');
  for I := 0 to High(List) do
  begin
    M := PageMatrix(Pages[List[I]], 1, PW, PH).Inverse;
    M.Apply(Max(0, X), Max(0, Y), X1, Y1);
    M.Apply(Min(PW, X + W), Min(PH, Y + H), X2, Y2);
    if (Abs(X2 - X1) < 4) or (Abs(Y2 - Y1) < 4) then Continue;
    EditPage(List[I]).Put('CropBox', Pdf.NewNumbers([Min(X1, X2), Min(Y1, Y2), Max(X1, X2),
      Max(Y1, Y2)]));
  end;
  EndStep;
end;

procedure TPdfDocument.UncropPages(const List: TIntegers);
var
  I: Integer;
begin
  BeginStep('자르기 되돌리기');
  for I := 0 to High(List) do
    if not PageValue(Pages[List[I]], 'CropBox').IsNull then
      EditPage(List[I]).Put('CropBox', Pdf.Clone(PageValue(Pages[List[I]], 'MediaBox')));
  EndStep;
end;

procedure TPdfDocument.ResizePages(const List: TIntegers; Width, Height: Double);
var
  I, K, J, Turn: Integer;
  X1, Y1, X2, Y2, W, H, S: Double;
  M: TPdfMatrix;
  Old: string;
  Page, Notes, Note, Values: TPdfObj;
const
  Places: array[0..5] of string = ('Rect', 'QuadPoints', 'Vertices', 'L', 'CL', 'InkList');

  { Moves the points of an annotation }
  procedure Turn_(Holder: TPdfObj; const Key: string; List: TPdfObj);
  var
    N: TPdfNumbers;
    P: Integer;
    Made: TPdfObj;
  begin
    N := List.Numbers;
    P := 0;
    while P < High(N) do
    begin
      M.Apply(N[P], N[P + 1], N[P], N[P + 1]);
      Inc(P, 2);
    end;
    Made := Pdf.NewNumbers(N);
    if Key <> '' then
      Holder.Put(Key, Made)
    else
      Holder.Add(Made);
  end;

begin
  BeginStep('페이지 크기');
  for I := 0 to High(List) do
  begin
    PageBox(Pages[List[I]], X1, Y1, X2, Y2);
    W := Width;
    H := Height;
    Turn := PageRotation(Pages[List[I]]);
    if Turn mod 180 <> 0 then
    begin
      W := Height;
      H := Width;
    end;
    S := Min(W / (X2 - X1), H / (Y2 - Y1));
    M := Matrix(S, 0, 0, S, (W - (X2 - X1) * S) / 2 - X1 * S, (H - (Y2 - Y1) * S) / 2 - Y1 * S);
    Page := EditPage(List[I]);
    Old := BytesToText(PageContents(Page));
    Page.Put('Contents', Pdf.Null);
    SetContents(List[I], TextToBytes('q'#10 + PdfNumber(M.A) + ' 0 0 ' + PdfNumber(M.D) + ' ' +
      PdfNumber(M.E) + ' ' + PdfNumber(M.F) + ' cm'#10 +
      { What was cut off stays so. }
      PdfNumber(X1) + ' ' + PdfNumber(Y1) + ' ' + PdfNumber(X2 - X1) + ' ' +
      PdfNumber(Y2 - Y1) + ' re W n'#10 + Old + #10'Q'#10));
    Page.Put('MediaBox', Pdf.NewNumbers([0, 0, W, H]));
    if not PageValue(Page, 'CropBox').IsNull then
      Page.Put('CropBox', Pdf.NewNumbers([0, 0, W, H]));
    Notes := Page.Get('Annots');
    for K := 0 to Notes.Count - 1 do
    begin
      if (Notes.Items[K].Kind <> pkRef) or not Notes[K].IsDict then Continue;
      Note := Pdf.Edit(Notes.Items[K].Int);
      for J := 0 to High(Places) do
      begin
        Values := Note.Get(Places[J]);
        if Values.Kind <> pkArray then Continue;
        if Places[J] = 'InkList' then
        begin
          Note.Put('InkList', Pdf.NewArray);
          for Turn := 0 to Values.Count - 1 do
            Turn_(Note.Get('InkList'), '', Values[Turn]);
        end
        else
          Turn_(Note, Places[J], Values);
      end;
    end;
  end;
  EndStep;
end;

{ Outline and links }

function NamedDest(Pdf: TPdfFile; const Name: string): TPdfObj;

  function Search(Node: TPdfObj; Depth: Integer): TPdfObj;
  var
    I: Integer;
    List: TPdfObj;
  begin
    Result := Pdf.Null;
    if Depth > 30 then Exit;
    List := Node.Get('Names');
    I := 0;
    while I + 1 < List.Count do
    begin
      if List[I].Str = Name then Exit(List[I + 1]);
      Inc(I, 2);
    end;
    List := Node.Get('Kids');
    for I := 0 to List.Count - 1 do
    begin
      if (List[I].Get('Limits').Count = 2) and ((Name < List[I].Get('Limits')[0].Str) or
        (Name > List[I].Get('Limits')[1].Str)) then Continue;
      Result := Search(List[I], Depth + 1);
      if not Result.IsNull then Exit;
    end;
  end;

var
  Root: TPdfObj;
begin
  Root := Pdf.Trailer.Get('Root');
  Result := Root.Get('Dests').Get(Name);
  if Result.IsNull then
    Result := Search(Root.Get('Names').Get('Dests'), 0);
end;

function TPdfDocument.PlaceOf(Dest: TPdfObj): TPdfPlace;
var
  Kind: string;
  X1, Y1, X2, Y2: Double;
begin
  Result.Page := -1;
  Result.X := 0;
  Result.Y := 0;
  Result.HasTop := False;
  if Dest.Kind in [pkString, pkName] then
    Dest := NamedDest(Pdf, Dest.Str);
  if Dest.IsDict then
    Dest := Dest.Get('D');
  if (Dest.Kind <> pkArray) or (Dest.Count = 0) then Exit;
  if Dest.Items[0].Kind = pkRef then
    Result.Page := IndexOfPage(Dest.Items[0].Int)
  else if Dest[0].IsNum then
    { Some files count the pages. }
    Result.Page := Dest[0].AsInt;
  if (Result.Page < 0) or (Result.Page >= PageCount) then
  begin
    Result.Page := -1;
    Exit;
  end;
  Kind := Dest[1].Str;
  if (Kind = 'XYZ') and (Dest.Count > 3) then
  begin
    Result.HasTop := Dest[3].IsNum;
    Result.X := Dest[2].Num;
    Result.Y := Dest[3].Num;
  end
  else if ((Kind = 'FitH') or (Kind = 'FitBH')) and (Dest.Count > 2) then
  begin
    Result.HasTop := Dest[2].IsNum;
    Result.Y := Dest[2].Num;
  end
  else if (Kind = 'FitR') and (Dest.Count > 5) then
  begin
    Result.HasTop := True;
    Result.X := Dest[2].Num;
    Result.Y := Dest[5].Num;
  end;
  if Result.HasTop then
  begin
    { A page cannot be shown above its top. }
    PageBox(Pages[Result.Page], X1, Y1, X2, Y2);
    if PageRotation(Pages[Result.Page]) = 0 then
      Result.Y := EnsureRange(Result.Y, Y1, Y2);
  end;
end;

function TPdfDocument.PlaceOfAction(Holder: TPdfObj; out Uri: string): TPdfPlace;
var
  Action: TPdfObj;
begin
  Uri := '';
  if Holder.Has('Dest') then Exit(PlaceOf(Holder.Get('Dest')));
  Action := Holder.Get('A');
  if Action.Get('S').IsName('URI') then
    Uri := Action.Get('URI').Str;
  if Action.Get('S').IsName('GoTo') then
    Result := PlaceOf(Action.Get('D'))
  else
    Result := PlaceOf(Pdf.Null);
end;

function TPdfDocument.NewDest(const Place: TPdfPlace): TPdfObj;
begin
  Result := Pdf.NewArray;
  Result.Add(Pdf.NewRef(FPages[Place.Page]));
  Result.Add(Pdf.NewName('XYZ'));
  if Place.HasTop then
  begin
    Result.Add(Place.X);
    Result.Add(Place.Y);
  end
  else
  begin
    Result.Add(Pdf.Null);
    Result.Add(Pdf.Null);
  end;
  Result.Add(Pdf.Null);
end;

function TPdfDocument.ReadOutline: TPdfOutlineItem;
var
  Total: Integer;

  procedure Read(Node: TPdfObj; Item: TPdfOutlineItem; Depth: Integer);
  var
    Child: TPdfObj;
    New_: TPdfOutlineItem;
    Guard: Integer;
  begin
    Child := Node.Get('First');
    Guard := 0;
    while Child.IsDict and (Depth < 40) and (Guard < 20000) and (Total < 100000) do
    begin
      New_ := Item.Add(Child.Get('Title').Text, -1);
      New_.Place := PlaceOfAction(Child, New_.Uri);
      New_.IsOpen := Child.Get('Count').Num > 0;
      New_.IsItalic := Child.Get('F').AsInt and 1 <> 0;
      New_.IsBold := Child.Get('F').AsInt and 2 <> 0;
      Inc(Guard);
      Inc(Total);
      Read(Child, New_, Depth + 1);
      Child := Child.Get('Next');
    end;
  end;

begin
  Result := TPdfOutlineItem.Create;
  Total := 0;
  Read(Pdf.Trailer.Get('Root').Get('Outlines'), Result, 0);
end;

procedure TPdfDocument.WriteOutline(Root: TPdfOutlineItem);

  { The number of the items that are shown when it is open }
  function Write(Item: TPdfOutlineItem; Dict, Ref: TPdfObj): Integer;
  var
    I, N: Integer;
    Refs: array of TPdfObj;
    Child, Action: TPdfObj;
  begin
    Result := 0;
    if Item.Count = 0 then Exit;
    SetLength(Refs, Item.Count);
    for I := 0 to High(Refs) do
      Refs[I] := Pdf.AddObject(Pdf.NewDict);
    for I := 0 to High(Refs) do
    begin
      Child := Pdf.Resolve(Refs[I]);
      Child.PutText('Title', Item[I].Title);
      Child.Put('Parent', Ref);
      if I > 0 then
        Child.Put('Prev', Refs[I - 1]);
      if I < High(Refs) then
        Child.Put('Next', Refs[I + 1]);
      if Item[I].Place.Page >= 0 then
        Child.Put('Dest', NewDest(Item[I].Place))
      else if Item[I].Uri <> '' then
      begin
        Action := Pdf.NewDict('Action');
        Action.PutName('S', 'URI');
        Action.Put('URI', Pdf.NewString(Item[I].Uri));
        Child.Put('A', Action);
      end;
      if Item[I].IsBold or Item[I].IsItalic then
        Child.PutInt('F', Ord(Item[I].IsItalic) + 2 * Ord(Item[I].IsBold));
      N := Write(Item[I], Child, Refs[I]);
      Inc(Result);
      if N > 0 then
        if Item[I].IsOpen then
        begin
          Child.PutInt('Count', N);
          Inc(Result, N);
        end
        else
          Child.PutInt('Count', -N);
    end;
    Dict.Put('First', Refs[0]);
    Dict.Put('Last', Refs[High(Refs)]);
  end;

var
  Catalog, Ref: TPdfObj;
  N: Integer;
begin
  BeginStep('책갈피');
  Catalog := Pdf.Edit(Pdf.Trailer.Raw('Root').Int);
  if Root.Count = 0 then
    Catalog.Remove('Outlines')
  else
  begin
    Ref := Pdf.AddObject(Pdf.NewDict('Outlines'));
    N := Write(Root, Pdf.Resolve(Ref), Ref);
    Pdf.Resolve(Ref).PutInt('Count', N);
    Catalog.Put('Outlines', Ref);
  end;
  EndStep;
end;

{ Properties }

function TPdfDocument.Info: TPdfInfo;
var
  Dict: TPdfObj;
begin
  Dict := Pdf.Trailer.Get('Info');
  Result.Title := Dict.Get('Title').Text;
  Result.Author := Dict.Get('Author').Text;
  Result.Subject := Dict.Get('Subject').Text;
  Result.Keywords := Dict.Get('Keywords').Text;
  Result.Creator := Dict.Get('Creator').Text;
  Result.Producer := Dict.Get('Producer').Text;
  Result.Created := Dict.Get('CreationDate').Text;
  Result.Changed := Dict.Get('ModDate').Text;
end;

function XmlText(const Text: string): string;
begin
  Result := StringReplace(Text, '&', '&amp;', [rfReplaceAll]);
  Result := StringReplace(Result, '<', '&lt;', [rfReplaceAll]);
end;

procedure TPdfDocument.SetInfo(const Value: TPdfInfo);
var
  Dict, Data, New_: TPdfObj;
  Xml: string;

  procedure Put(const Key, Text: string);
  begin
    if Text = '' then
      Dict.Remove(Key)
    else
      Dict.PutText(Key, Text);
  end;

  { The same value is a second time in the file, as XML, and some programs only read that. }
  procedure InXml(const Tag, Text: string);
  var
    A, B, C: Integer;
  begin
    A := Pos('<' + Tag, Xml);
    if A = 0 then Exit;
    B := Pos('</' + Tag + '>', Xml, A);
    if B = 0 then Exit;
    C := Pos('<rdf:li', Xml, A);
    if (C > 0) and (C < B) then
    begin
      A := C;
      B := Pos('</rdf:li>', Xml, A);
      if B = 0 then Exit;
    end;
    A := Pos('>', Xml, A);
    if (A = 0) or (A > B) then Exit;
    Xml := Copy(Xml, 1, A) + XmlText(Text) + Copy(Xml, B, MaxInt);
  end;

begin
  BeginStep('문서 속성');
  { The trailer is not part of steps, so that an empty dictionary stays when this is taken back. }
  if Pdf.Trailer.Raw('Info').Kind <> pkRef then
    Pdf.Trailer.Put('Info', Pdf.AddObject(Pdf.NewDict));
  Dict := Pdf.Edit(Pdf.Trailer.Raw('Info').Int);
  if not Dict.IsDict then
  begin
    Dict := Pdf.NewDict;
    Pdf.Replace(Pdf.Trailer.Raw('Info').Int, Dict);
  end;
  Put('Title', Value.Title);
  Put('Author', Value.Author);
  Put('Subject', Value.Subject);
  Put('Keywords', Value.Keywords);
  Dict.Put('ModDate', Pdf.NewString(PdfDateNow));
  Data := Pdf.Trailer.Get('Root').Get('Metadata');
  if Data.Kind = pkStream then
  begin
    Xml := BytesToText(Pdf.Decode(Data));
    InXml('dc:title', Value.Title);
    InXml('dc:creator', Value.Author);
    InXml('dc:description', Value.Subject);
    InXml('pdf:Keywords', Value.Keywords);
    New_ := Pdf.NewStream(TextToBytes(Xml));
    New_.PutName('Type', 'Metadata');
    New_.PutName('Subtype', 'XML');
    Pdf.Edit(Pdf.Trailer.Raw('Root').Int).Put('Metadata', Pdf.AddObject(New_));
  end;
  EndStep;
end;

function TPdfDocument.IsEncrypted: Boolean;
begin
  if FChangesCrypt then
    Result := FNewCrypt <> nil
  else
    Result := Pdf.Crypt <> nil;
end;

function TPdfDocument.MayChange: Boolean;
begin
  Result := (Pdf.Crypt = nil) or Pdf.Crypt.IsOwner or (Pdf.Crypt.Setup.P and 8 <> 0);
end;

procedure TPdfDocument.SetPasswords(const User, Owner: string; Permissions: LongInt);
begin
  FreeAndNil(FNewCrypt);
  if (User <> '') or (Owner <> '') then
    FNewCrypt := TPdfCrypt.CreateNew(User, Owner, Permissions);
  FCryptSaved := False;
  FChangesCrypt := (FNewCrypt <> nil) or (Pdf.Crypt <> nil);
end;

function TPdfDocument.ChangesPassword: Boolean;
begin
  Result := FChangesCrypt;
end;

function TPdfDocument.IsSigned: Boolean;
begin
  Result := Pdf.Trailer.Get('Root').Get('AcroForm').Get('SigFlags').AsInt and 1 <> 0;
end;

function TPdfDocument.Save: TBytes;
begin
  if FChangesCrypt then
    Result := Pdf.SaveNew(TPdfCrypt(FNewCrypt))
  else if FMustBeNew then
    Result := Pdf.SaveNew(Pdf.Crypt, Pdf.Crypt <> nil)
  else
    Result := Pdf.SaveChanges;
end;

procedure TPdfDocument.Saved;
begin
  FSavedStamp := FStamp;
  FIsFresh := False;
  FCryptSaved := True;
end;

end.
