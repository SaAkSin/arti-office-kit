{ A whiteboard that is open: its document, the page that is shown, what is selected, and the steps
  that can be taken back. From document/session.ts and canvas/geometry.ts of apps/whiteboard. }
unit Office.Board.Session;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Contnrs, Math, Office.Json, Office.Board.Model, Office.Board.Archive,
  Office.Board.Edit, Office.Board.Shapes, Office.Slide.Shapes;

type
  TBoardSide = (bsLeft, bsCenter, bsRight, bsTop, bsMiddle, bsBottom);
  TBoardLayer = (blFront, blForward, blBackward, blBack);

  TBoardHit = record
    PageId, ObjectId, Snippet: string;
  end;
  TBoardHits = array of TBoardHit;

  { A side of an object that a connector can hold on to }
  TBoardAnchor = record
    ObjectId: string;
    X, Y: Double;
    Place: TBoardPoint;
  end;

  { A line that shows what a moved object is in line with }
  TBoardGuide = record
    Upright: Boolean;
    Value, First, Last: Double;
  end;
  TBoardGuides = array of TBoardGuide;

  TBoardSession = class
  private
    FArchive: TBoardArchive;
    FUndo, FRedo: TObjectList;
    FPageId: string;
    FSelection: TStringList;
    FRevision, FNextRevision, FSavedRevision: Integer;
    FSkipped: Integer;
    FOnChange, FOnSelect: TNotifyEvent;
    procedure Adopt(Archive: TBoardArchive; IsNew: Boolean);
    procedure Travel(Source, Target: TObjectList; IsUndo: Boolean);
    procedure SetPageId(const Value: string);
    function GetDoc: TJson;
    procedure Changed;
    function IsMovable(Item: TJson): Boolean;
    function MoveAll(Items: TList; const Places: TBoardPoints): Boolean;
  public
    constructor Create;
    destructor Destroy; override;
    procedure NewBoard(const Title: string);
    { A .whiteboard, or a drawing of Excalidraw by its name. Raises EBoardError and leaves the board
      that is open. }
    procedure Load(const FileName: string; const Data: TBytes);
    { The thumbnail is a PNG of the first page, or nothing. }
    function Save(const Thumbnail: TBytes): TBytes;
    procedure MarkSaved;
    function IsModified: Boolean;
    { Takes the document over as one step that can be taken back }
    procedure Commit(Doc: TJson; const PageId: string = '');
    { Carries out steps on the page that is shown, as one step. Takes the steps over. Returns what
      went wrong, or nothing. Created gets the names of what was added. }
    function Run(Steps: TJson; Created: TStrings = nil): string;
    function RunOne(const Steps: string): string;
    procedure Undo;
    procedure Redo;
    function CanUndo: Boolean;
    function CanRedo: Boolean;

    { Objects }
    function Find(const Id: string): TJson;
    { The only object that is selected, or nil }
    function Selected: TJson;
    function IsSelected(const Id: string): Boolean;
    procedure Select(const Ids: array of string);
    procedure SelectList(Ids: TStrings);
    procedure SelectAll;
    { Everything that is in one group with one of these }
    procedure AddGroups(Ids: TStrings);
    { Adds an object and selects it }
    function Add(Step: TJson): string;
    procedure DeleteSelected;
    { Gives Changes, as the engine takes them, to every selected object of the kind, or to all }
    procedure Change(Changes: TJson; const Kind: string = '');
    procedure ChangeProps(const Name: string; Value: TJson; const Kind: string = '');
    procedure ChangeTable(const Id: string; Patch: TJson);
    procedure ToggleLock;
    procedure Group;
    procedure Ungroup;
    procedure Order(Layer: TBoardLayer);
    procedure Align(Side: TBoardSide);
    procedure Distribute(Upright: Boolean);
    function SelectionText: string;
    { Clones of the objects of a list. Returns whether there was something. }
    function Paste(Sources: TJson; DX, DY: Double): Boolean;
    procedure Duplicate(DX: Double = 28; DY: Double = 28);
    { Selects it. Raises EBoardError for what is no picture. }
    function AddImage(const Data: TBytes; const Alt: string): string; overload;
    function AddImage(const Data: TBytes; const Alt: string; X, Y: Double): string; overload;
    { Puts a picture into the file. The document knows it after the next step. }
    function StorePicture(const Data: TBytes): string;
    procedure ApplyTemplate(Template: TJson);

    { Pages }
    function Page: TJson;
    function PageIndex: Integer;
    function PageCount: Integer;
    { Whether anything lies on the page that is shown }
    function HasObjects: Boolean;
    function PageTitle(Index: Integer): string;
    procedure AddPage(const Format: string);
    procedure DuplicatePage;
    procedure DeletePage;
    procedure RenamePage(const Title: string);
    procedure MovePage(Index: Integer);
    procedure SetPageFormat(const Format: string);
    { "dot", "line" or "blank" }
    procedure SetGrid(const Mode: string);
    function Grid: string;
    procedure SetPaper(const Color: string);
    { A page with a picture behind it, such as a page of a PDF. One step for all until Commit. }
    procedure AddPictureTo(Doc: TJson; const Title: string; const Png: TBytes; Width,
      Height: Double; var FirstPage: string);
    { Those with all of these words, the page that is shown first }
    function Search(const Text: string): TBoardHits;

    { Where things are }
    function BoundsOf(Item: TJson): TBoardRect;
    function SelectionBounds(out Box: TBoardRect): Boolean;
    function Hits(Item: TJson; const Point: TBoardPoint; Tolerance: Double): Boolean;
    function Meets(Item: TJson; const Box: TBoardRect): Boolean;
    { The highest object at a point }
    function ItemAt(const Point: TBoardPoint; Tolerance: Double): TJson;
    function AnchorAt(const Point: TBoardPoint; Tolerance: Double; const Without: string;
      HasOther: Boolean; const Other: TBoardPoint; out Anchor: TBoardAnchor): Boolean;

    property Archive: TBoardArchive read FArchive;
    property Doc: TJson read GetDoc;
    property PageId: string read FPageId write SetPageId;
    { Names of objects }
    property Selection: TStringList read FSelection;
    { The parts of a drawing of Excalidraw that were left out }
    property Skipped: Integer read FSkipped;
    { The document is another one }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    { Something else is selected, or another page is shown }
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
  end;

function IsLocked(Item: TJson): Boolean;
function NewId(const Kind: string): string;
function IsExcalidrawName(const FileName: string): Boolean;
{ How far a box goes to be in line with others, and the lines that show it }
function SnapGuides(const Box: TBoardRect; const Others: TBoardRects; Near: Double;
  out DX, DY: Double): TBoardGuides;
{ A box that is dragged at a handle: the letters of "nw", "n", "ne", "e", "se", "s", "sw", "w" }
function ResizedBox(const Box: TBoardRect; const Handle: string; DX, DY: Double; KeepShape: Boolean;
  LeastW: Double = 32; LeastH: Double = 24): TBoardRect;
{ The angle of a turning handle above the middle }
function TurnedTo(const Center, Pointer: TBoardPoint; InSteps: Boolean): Double;
function SearchTextOf(Item: TJson): string;

implementation

uses
  Office.Board.Excalidraw;

const
  MostSteps = 100;

type
  TPastBoard = class
    Doc: TJson;
    PageId: string;
    Before, After: Integer;
    destructor Destroy; override;
  end;

destructor TPastBoard.Destroy;
begin
  Doc.Free;
  inherited;
end;

function IsLocked(Item: TJson): Boolean;
begin
  Result := FlagIn(Item, 'locked');
end;

function NewId(const Kind: string): string;
var
  Id: TGUID;
begin
  CreateGUID(Id);
  Result := LowerCase(GUIDToString(Id));
  if Kind = '' then
    Result := Copy(Result, 2, 36)
  else
    Result := Kind + '-' + Copy(Result, 2, 8);
end;

function IsExcalidrawName(const FileName: string): Boolean;
var
  Name: string;
begin
  Name := LowerCase(FileName);
  Result := Name.EndsWith('.excalidraw') or Name.EndsWith('.excalidraw.png') or
    Name.EndsWith('.excalidraw.svg');
end;

function SnapGuides(const Box: TBoardRect; const Others: TBoardRects; Near: Double;
  out DX, DY: Double): TBoardGuides;
var
  I, A, B, PeerX, PeerY: Integer;
  AtX, AtY, Gap: Double;

  function Part(const Frame: TBoardRect; Index: Integer; Upright: Boolean): Double;
  begin
    if Upright then
      Result := Frame.Y + Frame.H * Index / 2
    else
      Result := Frame.X + Frame.W * Index / 2;
  end;

begin
  Result := nil;
  DX := 0;
  DY := 0;
  if Near <= 0 then
    Exit;
  PeerX := -1;
  PeerY := -1;
  AtX := 0;
  AtY := 0;
  for I := 0 to High(Others) do
    for A := 0 to 2 do
      for B := 0 to 2 do
      begin
        Gap := Part(Others[I], B, False) - Part(Box, A, False);
        if (Abs(Gap) <= Near) and ((PeerX < 0) or (Abs(Gap) < Abs(DX))) then
        begin
          DX := Gap;
          PeerX := I;
          AtX := Part(Others[I], B, False);
        end;
        Gap := Part(Others[I], B, True) - Part(Box, A, True);
        if (Abs(Gap) <= Near) and ((PeerY < 0) or (Abs(Gap) < Abs(DY))) then
        begin
          DY := Gap;
          PeerY := I;
          AtY := Part(Others[I], B, True);
        end;
      end;
  if PeerX >= 0 then
  begin
    SetLength(Result, 1);
    Result[0].Upright := True;
    Result[0].Value := AtX;
    Result[0].First := Min(Box.Y + DY, Others[PeerX].Y) - 18;
    Result[0].Last := Max(Box.Bottom + DY, Others[PeerX].Bottom) + 18;
  end;
  if PeerY >= 0 then
  begin
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)].Upright := False;
    Result[High(Result)].Value := AtY;
    Result[High(Result)].First := Min(Box.X + DX, Others[PeerY].X) - 18;
    Result[High(Result)].Last := Max(Box.Right + DX, Others[PeerY].Right) + 18;
  end;
end;

function ResizedBox(const Box: TBoardRect; const Handle: string; DX, DY: Double;
  KeepShape: Boolean; LeastW, LeastH: Double): TBoardRect;
var
  IsW, IsE, IsN, IsS: Boolean;
  Ratio, Other: Double;
begin
  Result := Box;
  IsW := Pos('w', Handle) > 0;
  IsE := Pos('e', Handle) > 0;
  IsN := Pos('n', Handle) > 0;
  IsS := Pos('s', Handle) > 0;
  if IsE then
    Result.W := Max(LeastW, Box.W + DX)
  else if IsW then
  begin
    DX := Min(DX, Box.W - LeastW);
    Result.X := Box.X + DX;
    Result.W := Box.W - DX;
  end;
  if IsS then
    Result.H := Max(LeastH, Box.H + DY)
  else if IsN then
  begin
    DY := Min(DY, Box.H - LeastH);
    Result.Y := Box.Y + DY;
    Result.H := Box.H - DY;
  end;
  if not KeepShape or not (IsW or IsE) or not (IsN or IsS) or (Box.W <= 0) or (Box.H <= 0) then
    Exit;
  Ratio := Box.W / Box.H;
  if Abs(Result.W / Box.W - 1) >= Abs(Result.H / Box.H - 1) then
  begin
    Other := Max(LeastH, Result.W / Ratio);
    if IsN then
      Result.Y := Box.Bottom - Other;
    Result.H := Other;
  end
  else
  begin
    Other := Max(LeastW, Result.H * Ratio);
    if IsW then
      Result.X := Box.Right - Other;
    Result.W := Other;
  end;
end;

function TurnedTo(const Center, Pointer: TBoardPoint; InSteps: Boolean): Double;
var
  I: Integer;
begin
  Result := ArcTan2(Pointer.Y - Center.Y, Pointer.X - Center.X) * 180 / Pi + 90;
  if Result < 0 then
    Result := Result + 360;
  if InSteps then
    Result := Floor(Result / 15 + 0.5) * 15
  else
    for I := 0 to 4 do
      if Abs(Result - I * 90) <= 3 then
        Result := I * 90;
  Result := Floor(Result + 0.5) mod 360;
end;

function SearchTextOf(Item: TJson): string;
var
  Kind, Text: string;
  Props, Cells: TJson;
  I: Integer;
begin
  Result := '';
  Kind := TextIn(Item, 'kind');
  Props := Item.Find('props');
  if (Kind = 'sticky') or (Kind = 'text') or (Kind = 'shape') then
    Result := RichToPlain(Props.Find('text'))
  else if Kind = 'connector' then
    Result := RichToPlain(Props.Find('label'))
  else if Kind = 'link' then
    Result := Trim(TextIn(Props, 'title') + ' ' + TextIn(Props, 'description') + ' ' +
      TextIn(Props, 'url'))
  else if Kind = 'table' then
  begin
    Cells := Props.Find('cells');
    for I := 0 to Cells.Count - 1 do
    begin
      Text := RichToPlain(Cells[I]);
      if Text <> '' then
        Result := Result + ' ' + Text;
    end;
    Result := Trim(Result);
  end;
end;

{ TBoardSession }

constructor TBoardSession.Create;
begin
  inherited Create;
  FUndo := TObjectList.Create(True);
  FRedo := TObjectList.Create(True);
  FSelection := TStringList.Create;
  FSelection.CaseSensitive := True;
  NewBoard('');
end;

destructor TBoardSession.Destroy;
begin
  FSelection.Free;
  FUndo.Free;
  FRedo.Free;
  FArchive.Free;
  inherited;
end;

procedure TBoardSession.Adopt(Archive: TBoardArchive; IsNew: Boolean);
begin
  FArchive.Free;
  FArchive := Archive;
  FUndo.Clear;
  FRedo.Clear;
  FSelection.Clear;
  FPageId := TextIn(BoardPages(Doc)[0], 'id');
  FRevision := 0;
  FNextRevision := 0;
  FSavedRevision := 0;
  if IsNew then
    FSavedRevision := -1;
  Changed;
end;

procedure TBoardSession.NewBoard(const Title: string);
begin
  FSkipped := 0;
  Adopt(TBoardArchive.CreateNew(Office.Board.Model.NewBoard(NewId(''), NewId('page'), Title)),
    False);
end;

procedure TBoardSession.Load(const FileName: string; const Data: TBytes);
var
  Archive: TBoardArchive;
  Left: Integer;
  Name: string;
begin
  Left := 0;
  if IsExcalidrawName(FileName) then
  begin
    Name := ExtractFileName(FileName);
    Name := Copy(Name, 1, Pos('.excalidraw', LowerCase(Name)) - 1);
    Archive := ImportExcalidraw(Data, ExtractFileName(FileName), NewId(''), NewId('page'), Name,
      Left);
    FSkipped := Left;
    Adopt(Archive, True);
    Exit;
  end;
  Archive := TBoardArchive.Open(Data);
  FSkipped := 0;
  Adopt(Archive, False);
end;

function TBoardSession.Save(const Thumbnail: TBytes): TBytes;
begin
  if (Thumbnail <> nil) and IsModified then
    FArchive.SetThumbnail(Thumbnail);
  Result := FArchive.Save(Now + GetLocalTimeOffset / 1440);
end;

procedure TBoardSession.MarkSaved;
begin
  FSavedRevision := FRevision;
end;

function TBoardSession.IsModified: Boolean;
begin
  Result := FRevision <> FSavedRevision;
end;

function TBoardSession.GetDoc: TJson;
begin
  Result := FArchive.Doc;
end;

procedure TBoardSession.Changed;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TBoardSession.SetPageId(const Value: string);
begin
  if (FPageId = Value) or (FindPage(Doc, Value) = nil) then
    Exit;
  FPageId := Value;
  FSelection.Clear;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

procedure TBoardSession.Commit(Doc: TJson; const PageId: string);
var
  Past: TPastBoard;
  I: Integer;
begin
  Past := TPastBoard.Create;
  Past.Doc := Self.Doc.Clone;
  Past.PageId := FPageId;
  Past.Before := FRevision;
  try
    FArchive.SetDocument(Doc);
  except
    Past.Free;
    raise;
  end;
  if (PageId <> '') and (FindPage(Self.Doc, PageId) <> nil) then
    FPageId := PageId
  else if FindPage(Self.Doc, FPageId) = nil then
    FPageId := TextIn(BoardPages(Self.Doc)[0], 'id');
  for I := FSelection.Count - 1 downto 0 do
    if (Find(FSelection[I]) = nil) or (TextIn(Find(FSelection[I]), 'pageId') <> FPageId) then
      FSelection.Delete(I);
  Inc(FNextRevision);
  FRevision := FNextRevision;
  Past.After := FRevision;
  FUndo.Add(Past);
  if FUndo.Count > MostSteps then
    FUndo.Delete(0);
  FRedo.Clear;
  Changed;
end;

procedure TBoardSession.Travel(Source, Target: TObjectList; IsUndo: Boolean);
var
  Past, Other: TPastBoard;
begin
  if Source.Count = 0 then
    Exit;
  Past := TPastBoard(Source.Last);
  Other := TPastBoard.Create;
  Other.Doc := Doc.Clone;
  Other.PageId := FPageId;
  Other.Before := Past.Before;
  Other.After := Past.After;
  Target.Add(Other);
  FArchive.SetDocument(Past.Doc);
  Past.Doc := nil;
  FPageId := Past.PageId;
  FSelection.Clear;
  if IsUndo then
    FRevision := Past.Before
  else
    FRevision := Past.After;
  Source.Delete(Source.Count - 1);
  Changed;
end;

procedure TBoardSession.Undo;
begin
  Travel(FUndo, FRedo, True);
end;

procedure TBoardSession.Redo;
begin
  Travel(FRedo, FUndo, False);
end;

function TBoardSession.CanUndo: Boolean;
begin
  Result := FUndo.Count > 0;
end;

function TBoardSession.CanRedo: Boolean;
begin
  Result := FRedo.Count > 0;
end;

function TBoardSession.Run(Steps: TJson; Created: TStrings): string;
var
  Plan: TBoardPlan;
  I: Integer;
begin
  Result := '';
  try
    Plan := PlanBoardEdit(Doc, Steps, FPageId);
  finally
    Steps.Free;
  end;
  if not Plan.Ok or not Plan.Changed then
  begin
    if Plan.Steps <> nil then
      Result := Plan.Steps[High(Plan.Steps)].Message;
    Plan.Doc.Free;
    Exit;
  end;
  if Created <> nil then
    for I := 0 to High(Plan.Steps) do
      if Plan.Steps[I].Created <> '' then
        Created.Add(Plan.Steps[I].Created);
  Commit(Plan.Doc);
end;

function TBoardSession.RunOne(const Steps: string): string;
begin
  Result := Run(TJson.Parse(Steps));
end;

{ Objects }

function TBoardSession.Find(const Id: string): TJson;
begin
  Result := FindObject(Doc, Id);
end;

function TBoardSession.Selected: TJson;
begin
  Result := nil;
  if FSelection.Count = 1 then
    Result := Find(FSelection[0]);
end;

function TBoardSession.IsSelected(const Id: string): Boolean;
begin
  Result := FSelection.IndexOf(Id) >= 0;
end;

procedure TBoardSession.SelectList(Ids: TStrings);
var
  I: Integer;
  Wanted: TStringList;
begin
  Wanted := TStringList.Create;
  try
    Wanted.CaseSensitive := True;
    if Ids <> nil then
      for I := 0 to Ids.Count - 1 do
        if (Wanted.IndexOf(Ids[I]) < 0) and (Find(Ids[I]) <> nil) and
          (TextIn(Find(Ids[I]), 'pageId') = FPageId) then
          Wanted.Add(Ids[I]);
    if Wanted.Text = FSelection.Text then
      Exit;
    FSelection.Assign(Wanted);
  finally
    Wanted.Free;
  end;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

procedure TBoardSession.Select(const Ids: array of string);
var
  List: TStringList;
  Id: string;
begin
  List := TStringList.Create;
  try
    for Id in Ids do
      List.Add(Id);
    SelectList(List);
  finally
    List.Free;
  end;
end;

procedure TBoardSession.SelectAll;
var
  List: TList;
  Ids: TStringList;
  I: Integer;
begin
  List := PageObjects(Doc, FPageId);
  Ids := TStringList.Create;
  try
    for I := 0 to List.Count - 1 do
      if not IsLocked(TJson(List[I])) then
        Ids.Add(TextIn(TJson(List[I]), 'id'));
    SelectList(Ids);
  finally
    Ids.Free;
    List.Free;
  end;
end;

procedure TBoardSession.AddGroups(Ids: TStrings);
var
  Groups: TStringList;
  I: Integer;
  Item: TJson;
  Name: string;
begin
  Groups := TStringList.Create;
  try
    Groups.CaseSensitive := True;
    for I := 0 to Ids.Count - 1 do
    begin
      Name := TextIn(Find(Ids[I]), 'groupId');
      if Name <> '' then
        Groups.Add(Name);
    end;
    if Groups.Count = 0 then
      Exit;
    for I := 0 to BoardObjects(Doc).Count - 1 do
    begin
      Item := BoardObjects(Doc)[I];
      if (TextIn(Item, 'pageId') = FPageId) and (TextIn(Item, 'groupId') <> '') and
        (Groups.IndexOf(TextIn(Item, 'groupId')) >= 0) and (Ids.IndexOf(TextIn(Item, 'id')) < 0) then
        Ids.Add(TextIn(Item, 'id'));
    end;
  finally
    Groups.Free;
  end;
end;

function TBoardSession.Add(Step: TJson): string;
var
  Steps: TJson;
  Created: TStringList;
begin
  Result := '';
  Step.Put('op', 'add');
  Steps := TJson.CreateArray;
  Steps.Add(Step);
  Created := TStringList.Create;
  try
    Run(Steps, Created);
    if Created.Count = 0 then
      Exit;
    Result := Created[0];
    SelectList(Created);
  finally
    Created.Free;
  end;
end;

function StepFor(Steps: TJson; const Op, Id: string): TJson;
begin
  Result := Steps.Add(TJson.CreateObject);
  Result.Put('op', Op);
  Result.Put('id', Id);
end;

procedure TBoardSession.DeleteSelected;
var
  Steps: TJson;
  I: Integer;
begin
  Steps := TJson.CreateArray;
  for I := 0 to FSelection.Count - 1 do
    if not IsLocked(Find(FSelection[I])) then
      StepFor(Steps, 'delete', FSelection[I]);
  Run(Steps);
end;

procedure TBoardSession.Change(Changes: TJson; const Kind: string);
var
  Steps, Step: TJson;
  I, J: Integer;
begin
  Steps := TJson.CreateArray;
  try
    for I := 0 to FSelection.Count - 1 do
    begin
      if (Kind <> '') and (TextIn(Find(FSelection[I]), 'kind') <> Kind) or
        IsLocked(Find(FSelection[I])) then
        Continue;
      Step := StepFor(Steps, 'update', FSelection[I]);
      for J := 0 to Changes.Count - 1 do
        Step.Put(Changes.Keys[J], Changes[J].Clone);
    end;
  finally
    Changes.Free;
  end;
  Run(Steps);
end;

procedure TBoardSession.ChangeProps(const Name: string; Value: TJson; const Kind: string);
var
  Changes, Props: TJson;
begin
  Props := TJson.CreateObject;
  Props.Put(Name, Value);
  Changes := TJson.CreateObject;
  Changes.Put('props', Props);
  Change(Changes, Kind);
end;

procedure TBoardSession.ChangeTable(const Id: string; Patch: TJson);
var
  Steps: TJson;
begin
  Steps := TJson.CreateArray;
  StepFor(Steps, 'update', Id).Put('tablePatch', Patch);
  Run(Steps);
end;

procedure TBoardSession.ToggleLock;
var
  Next, Item: TJson;
  I: Integer;
  AllLocked: Boolean;
begin
  if FSelection.Count = 0 then
    Exit;
  AllLocked := True;
  for I := 0 to FSelection.Count - 1 do
    AllLocked := AllLocked and IsLocked(Find(FSelection[I]));
  Next := Doc.Clone;
  for I := 0 to FSelection.Count - 1 do
  begin
    Item := FindObject(Next, FSelection[I]);
    if AllLocked then
      Item.Remove('locked')
    else
      Item.Put('locked', True);
  end;
  Commit(Next);
end;

procedure TBoardSession.Group;
var
  Steps: TJson;
  I: Integer;
  Name: string;
begin
  if FSelection.Count < 2 then
    Exit;
  Name := NewId('grp');
  Steps := TJson.CreateArray;
  for I := 0 to FSelection.Count - 1 do
    StepFor(Steps, 'update', FSelection[I]).Put('groupId', Name);
  Run(Steps);
end;

procedure TBoardSession.Ungroup;
var
  Steps: TJson;
  I: Integer;
begin
  Steps := TJson.CreateArray;
  for I := 0 to FSelection.Count - 1 do
    if TextIn(Find(FSelection[I]), 'groupId') <> '' then
      StepFor(Steps, 'update', FSelection[I]).Put('groupId', TJson.CreateNull);
  Run(Steps);
end;

procedure TBoardSession.Order(Layer: TBoardLayer);
var
  List, Next: TList;
  I: Integer;
  Copy: TJson;
  Key: string;
  Same: Boolean;

  function Mine(Index: Integer): Boolean;
  begin
    Result := IsSelected(TextIn(TJson(Next[Index]), 'id'));
  end;

  procedure Take(Selected: Boolean);
  var
    J: Integer;
  begin
    for J := 0 to List.Count - 1 do
      if IsSelected(TextIn(TJson(List[J]), 'id')) = Selected then
        Next.Add(List[J]);
  end;

begin
  List := PageObjects(Doc, FPageId);
  Next := TList.Create;
  try
    if (FSelection.Count = 0) or (FSelection.Count >= List.Count) then
      Exit;
    case Layer of
      blFront, blBack:
        begin
          Take(Layer = blBack);
          Take(Layer = blFront);
        end;
      blForward:
        begin
          Next.Assign(List);
          for I := Next.Count - 2 downto 0 do
            if Mine(I) and not Mine(I + 1) then
              Next.Exchange(I, I + 1);
        end;
      blBackward:
        begin
          Next.Assign(List);
          for I := 1 to Next.Count - 1 do
            if Mine(I) and not Mine(I - 1) then
              Next.Exchange(I, I - 1);
        end;
    end;
    Same := True;
    for I := 0 to List.Count - 1 do
      Same := Same and (List[I] = Next[I]);
    if Same then
      Exit;
    Copy := Doc.Clone;
    Key := '';
    for I := 0 to Next.Count - 1 do
    begin
      Key := OrderBetween(Key, '');
      FindObject(Copy, TextIn(TJson(Next[I]), 'id')).Put('orderKey', Key);
    end;
  finally
    Next.Free;
    List.Free;
  end;
  Commit(Copy);
end;

function TBoardSession.IsMovable(Item: TJson): Boolean;
begin
  Result := (TextIn(Item, 'kind') <> 'connector') and not IsLocked(Item);
end;

function TBoardSession.MoveAll(Items: TList; const Places: TBoardPoints): Boolean;
var
  Steps, Step: TJson;
  I: Integer;
  Frame: TBoardRect;
begin
  Steps := TJson.CreateArray;
  for I := 0 to Items.Count - 1 do
  begin
    Frame := FrameOf(TJson(Items[I]));
    if (Abs(Frame.X - Places[I].X) <= 0.5) and (Abs(Frame.Y - Places[I].Y) <= 0.5) then
      Continue;
    Step := StepFor(Steps, 'update', TextIn(TJson(Items[I]), 'id'));
    Step.Put('x', Places[I].X);
    Step.Put('y', Places[I].Y);
  end;
  Result := Steps.Count > 0;
  Run(Steps);
end;

function Rounded(Value: Double): Double;
begin
  Result := Floor(Value + 0.5);
end;

procedure TBoardSession.Align(Side: TBoardSide);
var
  Items: TList;
  I: Integer;
  Places: TBoardPoints;
  Frame, All: TBoardRect;
begin
  Items := TList.Create;
  try
    for I := 0 to FSelection.Count - 1 do
      if IsMovable(Find(FSelection[I])) then
        Items.Add(Find(FSelection[I]));
    if Items.Count < 2 then
      Exit;
    All := FrameOf(TJson(Items[0]));
    for I := 1 to Items.Count - 1 do
      All := UnionRect(All, FrameOf(TJson(Items[I])));
    SetLength(Places, Items.Count);
    for I := 0 to Items.Count - 1 do
    begin
      Frame := FrameOf(TJson(Items[I]));
      Places[I] := BoardPoint(Frame.X, Frame.Y);
      case Side of
        bsLeft: Places[I].X := All.X;
        bsCenter: Places[I].X := Rounded(All.Center.X - Frame.W / 2);
        bsRight: Places[I].X := Rounded(All.Right - Frame.W);
        bsTop: Places[I].Y := All.Y;
        bsMiddle: Places[I].Y := Rounded(All.Center.Y - Frame.H / 2);
        bsBottom: Places[I].Y := Rounded(All.Bottom - Frame.H);
      end;
    end;
    MoveAll(Items, Places);
  finally
    Items.Free;
  end;
end;

function ByLeft(A, B: Pointer): Integer;
begin
  Result := CompareValue(FrameOf(TJson(A)).X, FrameOf(TJson(B)).X);
end;

function ByTop(A, B: Pointer): Integer;
begin
  Result := CompareValue(FrameOf(TJson(A)).Y, FrameOf(TJson(B)).Y);
end;

procedure TBoardSession.Distribute(Upright: Boolean);
var
  Items: TList;
  I: Integer;
  Places: TBoardPoints;
  Frame, First, Last: TBoardRect;
  Gap, At, Used: Double;
begin
  Items := TList.Create;
  try
    for I := 0 to FSelection.Count - 1 do
      if IsMovable(Find(FSelection[I])) then
        Items.Add(Find(FSelection[I]));
    if Items.Count < 3 then
      Exit;
    if Upright then
      Items.Sort(@ByTop)
    else
      Items.Sort(@ByLeft);
    First := FrameOf(TJson(Items.First));
    Last := FrameOf(TJson(Items.Last));
    Used := 0;
    for I := 0 to Items.Count - 1 do
    begin
      Frame := FrameOf(TJson(Items[I]));
      if Upright then
        Used := Used + Frame.H
      else
        Used := Used + Frame.W;
    end;
    if Upright then
    begin
      Gap := (Last.Bottom - First.Y - Used) / (Items.Count - 1);
      At := First.Y;
    end
    else
    begin
      Gap := (Last.Right - First.X - Used) / (Items.Count - 1);
      At := First.X;
    end;
    SetLength(Places, Items.Count);
    for I := 0 to Items.Count - 1 do
    begin
      Frame := FrameOf(TJson(Items[I]));
      if Upright then
      begin
        Places[I] := BoardPoint(Frame.X, Rounded(At));
        At := At + Frame.H + Gap;
      end
      else
      begin
        Places[I] := BoardPoint(Rounded(At), Frame.Y);
        At := At + Frame.W + Gap;
      end;
    end;
    MoveAll(Items, Places);
  finally
    Items.Free;
  end;
end;

function TBoardSession.SelectionText: string;
var
  List: TList;
  All: TJson;
  I: Integer;
begin
  Result := '';
  if FSelection.Count = 0 then
    Exit;
  List := PageObjects(Doc, FPageId);
  All := TJson.CreateArray;
  try
    for I := 0 to List.Count - 1 do
      if IsSelected(TextIn(TJson(List[I]), 'id')) then
        All.Add(TJson(List[I]).Clone);
    Result := All.ToText;
  finally
    All.Free;
    List.Free;
  end;
end;

function TBoardSession.Paste(Sources: TJson; DX, DY: Double): Boolean;
var
  Next, Clone, Props, Ways: TJson;
  Names, Groups, Created: TStringList;
  I, J: Integer;
  Key: string;
  List: TList;

  function IsGood(Item: TJson): Boolean;
  begin
    Result := IsRecord(Item) and IsRecord(Item.Find('props')) and ((TextIn(Item, 'kind') <> 'image') or
      (Member(Next.Find('resources'), TextIn(Item.Find('props'), 'resourceId')) <> nil));
  end;

  function Moved(X, Y: Double): TJson;
  begin
    Result := TJson.CreateObject;
    Result.Put('x', X + DX);
    Result.Put('y', Y + DY);
  end;

  procedure MoveEnd(const Which: string);
  var
    AnEnd, Target: TJson;
    Id: string;
    Frame: TBoardRect;
  begin
    AnEnd := Props.Find(Which);
    Id := TextIn(AnEnd, 'objectId');
    if Id = '' then
      Props.Put(Which, Moved(NumberOf(AnEnd, 'x'), NumberOf(AnEnd, 'y')))
    else if Names.Values[Id] <> '' then
      AnEnd.Put('objectId', Names.Values[Id])
    else
    begin
      Target := Find(Id);
      if (Target = nil) or (TextIn(Target, 'pageId') <> FPageId) then
      begin
        Props.Put(Which, Moved(0, 0));
        Exit;
      end;
      Frame := FrameOf(Target);
      Props.Put(Which, Moved(Rounded(Frame.X + Frame.W * NumberOf(AnEnd, 'anchorX', 0.5)),
        Rounded(Frame.Y + Frame.H * NumberOf(AnEnd, 'anchorY', 0.5))));
    end;
  end;

begin
  Result := False;
  if not IsList(Sources) then
    Exit;
  Next := Doc.Clone;
  Names := TStringList.Create;
  Groups := TStringList.Create;
  Created := TStringList.Create;
  try
    Names.CaseSensitive := True;
    Groups.CaseSensitive := True;
    for I := 0 to Sources.Count - 1 do
      if IsGood(Sources[I]) then
      begin
        Names.Values[TextIn(Sources[I], 'id')] := NewId('obj');
        Key := TextIn(Sources[I], 'groupId');
        if (Key <> '') and (Groups.Values[Key] = '') then
          Groups.Values[Key] := NewId('grp');
      end;
    Key := '';
    List := PageObjects(Doc, FPageId);
    if List.Count > 0 then
      Key := TextIn(TJson(List.Last), 'orderKey');
    List.Free;
    for I := 0 to Sources.Count - 1 do
    begin
      if not IsGood(Sources[I]) then
        Continue;
      Clone := BoardObjects(Next).Add(Sources[I].Clone);
      Key := OrderBetween(Key, '');
      Clone.Put('id', Names.Values[TextIn(Sources[I], 'id')]);
      Clone.Put('pageId', FPageId);
      Clone.Put('orderKey', Key);
      Clone.Remove('locked');
      if TextIn(Clone, 'groupId') <> '' then
        Clone.Put('groupId', Groups.Values[TextIn(Clone, 'groupId')]);
      Created.Add(TextIn(Clone, 'id'));
      Props := Clone.Find('props');
      if TextIn(Clone, 'kind') = 'connector' then
      begin
        MoveEnd('start');
        MoveEnd('end');
        Ways := Props.Find('waypoints');
        if IsList(Ways) then
          for J := 0 to Ways.Count - 1 do
          begin
            Ways[J].Put('x', NumberOf(Ways[J], 'x') + DX);
            Ways[J].Put('y', NumberOf(Ways[J], 'y') + DY);
          end;
      end
      else
      begin
        Clone.Put('x', Rounded(NumberOf(Clone, 'x') + DX));
        Clone.Put('y', Rounded(NumberOf(Clone, 'y') + DY));
      end;
    end;
    if Created.Count = 0 then
      Exit;
    try
      { What another program put on the clipboard can be anything. }
      ValidateBoard(Next);
    except
      on EBoardError do Exit;
    end;
    Commit(Next);
    Next := nil;
    SelectList(Created);
    Result := True;
  finally
    Next.Free;
    Names.Free;
    Groups.Free;
    Created.Free;
  end;
end;

procedure TBoardSession.Duplicate(DX, DY: Double);
var
  Sources: TJson;
begin
  if FSelection.Count = 0 then
    Exit;
  Sources := TJson.Parse(SelectionText);
  try
    Paste(Sources, DX, DY);
  finally
    Sources.Free;
  end;
end;

function TBoardSession.StorePicture(const Data: TBytes): string;
begin
  Result := NewId('img');
  FArchive.AddImage(Result, Data);
end;

function TBoardSession.AddImage(const Data: TBytes; const Alt: string): string;
begin
  Result := AddImage(Data, Alt, NaN, NaN);
end;

function TBoardSession.AddImage(const Data: TBytes; const Alt: string; X, Y: Double): string;
const
  Widest = 480;
var
  Header: TImageHeader;
  Scale: Double;
  Step: TJson;
  Id: string;
begin
  Id := NewId('img');
  Header := FArchive.AddImage(Id, Data);
  Scale := Min(1, Widest / Header.Width);
  Step := TJson.CreateObject;
  Step.Put('kind', 'image');
  Step.Put('resourceId', Id);
  Step.Put('width', Max(80, Rounded(Header.Width * Scale)));
  Step.Put('height', Max(60, Rounded(Header.Height * Scale)));
  if Alt <> '' then
    Step.Put('alt', Alt);
  if not IsNan(X) then
  begin
    { The point is the middle of the picture. }
    Step.Put('x', Rounded(X - NumberOf(Step, 'width') / 2));
    Step.Put('y', Rounded(Y - NumberOf(Step, 'height') / 2));
  end;
  Result := Add(Step);
end;

procedure TBoardSession.ApplyTemplate(Template: TJson);
var
  Next: TJson;
  NewPage: string;
begin
  try
    Next := BoardWithTemplate(Doc, Template, FPageId, NewPage);
  finally
    Template.Free;
  end;
  Commit(Next, NewPage);
end;

{ Pages }

function TBoardSession.Page: TJson;
begin
  Result := FindPage(Doc, FPageId);
end;

function TBoardSession.PageIndex: Integer;
begin
  Result := IndexById(BoardPages(Doc), FPageId);
end;

function TBoardSession.HasObjects: Boolean;
var
  List: TList;
begin
  List := PageObjects(Doc, FPageId);
  try
    Result := List.Count > 0;
  finally
    List.Free;
  end;
end;

function TBoardSession.PageCount: Integer;
begin
  Result := BoardPages(Doc).Count;
end;

function TBoardSession.PageTitle(Index: Integer): string;
begin
  Result := TextIn(BoardPages(Doc)[Index], 'title');
  if Result = '' then
    Result := Format('%d쪽', [Index + 1]);
end;

procedure TBoardSession.AddPage(const Format: string);
var
  Plan: TBoardPlan;
  Steps, Step: TJson;
begin
  Steps := TJson.CreateArray;
  try
    Step := Steps.Add(TJson.CreateObject);
    Step.Put('op', 'add_page');
    Step.Put('format', Format);
    Step.Put('afterPageId', FPageId);
    Plan := PlanBoardEdit(Doc, Steps, FPageId);
  finally
    Steps.Free;
  end;
  if Plan.Ok then
    Commit(Plan.Doc, Plan.Steps[0].Created)
  else
    Plan.Doc.Free;
end;

procedure TBoardSession.DuplicatePage;
var
  Next, Source, Clone, Item: TJson;
  At, I, Count: Integer;
  After, Id, Group: string;
  Names: TStringList;

  procedure Rename(AnEnd: TJson);
  begin
    if Names.Values[TextIn(AnEnd, 'objectId')] <> '' then
      AnEnd.Put('objectId', Names.Values[TextIn(AnEnd, 'objectId')]);
  end;

begin
  Next := Doc.Clone;
  Names := TStringList.Create;
  try
    Names.CaseSensitive := True;
    At := PageIndex;
    Source := BoardPages(Next)[At];
    After := '';
    if At + 1 < BoardPages(Next).Count then
      After := TextIn(BoardPages(Next)[At + 1], 'orderKey');
    Id := NewId('page');
    Clone := Source.Clone;
    Clone.Put('id', Id);
    if TextIn(Source, 'title') <> '' then
      Clone.Put('title', TextIn(Source, 'title') + ' (2)');
    Clone.Put('orderKey', OrderBetween(TextIn(Source, 'orderKey'), After));
    BoardPages(Next).Insert(At + 1, Clone);
    Count := BoardObjects(Next).Count;
    for I := 0 to Count - 1 do
    begin
      Item := BoardObjects(Next)[I];
      if TextIn(Item, 'pageId') <> FPageId then
        Continue;
      Names.Values[TextIn(Item, 'id')] := NewId('obj');
      Group := TextIn(Item, 'groupId');
      if (Group <> '') and (Names.Values['group ' + Group] = '') then
        Names.Values['group ' + Group] := NewId('grp');
    end;
    for I := 0 to Count - 1 do
    begin
      if TextIn(BoardObjects(Next)[I], 'pageId') <> FPageId then
        Continue;
      Item := BoardObjects(Next).Add(BoardObjects(Next)[I].Clone);
      Item.Put('id', Names.Values[TextIn(Item, 'id')]);
      Item.Put('pageId', Id);
      if TextIn(Item, 'groupId') <> '' then
        Item.Put('groupId', Names.Values['group ' + TextIn(Item, 'groupId')]);
      if TextIn(Item, 'kind') = 'connector' then
      begin
        Rename(Item.Find('props').Find('start'));
        Rename(Item.Find('props').Find('end'));
      end;
    end;
  finally
    Names.Free;
  end;
  Commit(Next, Id);
end;

procedure TBoardSession.DeletePage;
begin
  RunOne('[{"op":"delete_page","pageId":' + QuoteJson(FPageId) + '}]');
end;

procedure TBoardSession.RenamePage(const Title: string);
begin
  if Title <> TextIn(Page, 'title') then
    RunOne('[{"op":"rename_page","title":' + QuoteJson(Title) + '}]');
end;

procedure TBoardSession.MovePage(Index: Integer);
var
  Next, Moving: TJson;
  From, I: Integer;
  Key: string;
begin
  From := PageIndex;
  Index := EnsureRange(Index, 0, PageCount - 1);
  if Index = From then
    Exit;
  Next := Doc.Clone;
  Moving := BoardPages(Next).Extract(From);
  BoardPages(Next).Insert(Index, Moving);
  Key := '';
  for I := 0 to BoardPages(Next).Count - 1 do
  begin
    Key := OrderBetween(Key, '');
    BoardPages(Next)[I].Put('orderKey', Key);
  end;
  Commit(Next);
end;

procedure TBoardSession.SetPageFormat(const Format: string);
begin
  RunOne('[{"op":"set_page_format","format":' + QuoteJson(Format) + '}]');
end;

function TBoardSession.Grid: string;
var
  Ground: TJson;
begin
  Ground := Page.Find('background');
  if TextIn(Ground, 'kind') = 'grid' then
    Result := TextIn(Ground, 'pattern')
  else if (TextIn(Ground, 'kind') = 'solid') and not FlagIn(Page, 'gridHidden') and
    (TextIn(Page, 'format') = 'freeform') then
    { A free page shows its dots until they are put away. }
    Result := 'dot'
  else
    Result := 'blank';
end;

procedure TBoardSession.SetGrid(const Mode: string);
var
  Next, Target, Ground: TJson;
begin
  if TextIn(Page.Find('background'), 'kind') = 'image' then
    Exit;
  Next := Doc.Clone;
  Target := FindPage(Next, FPageId);
  Ground := TJson.CreateObject;
  if Mode = 'blank' then
    Ground.Put('kind', 'solid')
  else
    Ground.Put('kind', 'grid');
  Ground.Put('color', TextIn(Target.Find('background'), 'color', '#FFFFFF'));
  if Mode = 'blank' then
    Target.Put('gridHidden', True)
  else
  begin
    Ground.Put('pattern', Mode);
    Target.Remove('gridHidden');
  end;
  Target.Put('background', Ground);
  Commit(Next);
end;

procedure TBoardSession.SetPaper(const Color: string);
var
  Next, Ground: TJson;
begin
  Ground := Page.Find('background');
  if (TextIn(Ground, 'kind') = 'image') or (TextIn(Ground, 'color') = Color) then
    Exit;
  Next := Doc.Clone;
  FindPage(Next, FPageId).Find('background').Put('color', Color);
  Commit(Next);
end;

procedure TBoardSession.AddPictureTo(Doc: TJson; const Title: string; const Png: TBytes; Width,
  Height: Double; var FirstPage: string);
var
  Id, PageId: string;
  Page, Ground, Pages: TJson;
begin
  Id := StorePicture(Png);
  Doc.Find('resources').Put(Id, Self.Doc.Find('resources').Find(Id).Clone);
  Pages := BoardPages(Doc);
  PageId := NewId('page');
  Page := TJson.CreateObject;
  Page.Put('id', PageId);
  Page.Put('title', Title);
  Page.Put('orderKey', OrderBetween(TextIn(Pages[Pages.Count - 1], 'orderKey'), ''));
  Page.Put('format', 'custom');
  Page.Put('width', Width);
  Page.Put('height', Height);
  Ground := TJson.CreateObject;
  Ground.Put('kind', 'image');
  Ground.Put('resourceId', Id);
  Ground.Put('width', Width);
  Ground.Put('height', Height);
  Page.Put('background', Ground);
  Pages.Add(Page);
  if FirstPage = '' then
    FirstPage := PageId;
end;

function TBoardSession.Search(const Text: string): TBoardHits;
var
  Needle: UnicodeString;
  Turn, I: Integer;
  Which: string;

  procedure Look(const Id: string);
  var
    List: TList;
    J, At: Integer;
    Whole: UnicodeString;
    Snippet: string;
  begin
    List := PageObjects(Doc, Id);
    try
      for J := 0 to List.Count - 1 do
      begin
        Whole := UTF8Decode(SearchTextOf(TJson(List[J])));
        At := Pos(Needle, UnicodeLowerCase(Whole));
        if At = 0 then
          Continue;
        Snippet := Trim(UTF8Encode(Copy(Whole, Max(1, At - 16), 56)));
        Snippet := StringReplace(Snippet, #10, ' ', [rfReplaceAll]);
        SetLength(Result, Length(Result) + 1);
        Result[High(Result)].PageId := Id;
        Result[High(Result)].ObjectId := TextIn(TJson(List[J]), 'id');
        Result[High(Result)].Snippet := Snippet;
      end;
    finally
      List.Free;
    end;
  end;

begin
  Result := nil;
  Needle := UnicodeLowerCase(UTF8Decode(Trim(Text)));
  if Needle = '' then
    Exit;
  for Turn := 0 to 1 do
    for I := 0 to PageCount - 1 do
    begin
      Which := TextIn(BoardPages(Doc)[I], 'id');
      if (Which = FPageId) = (Turn = 0) then
        Look(Which);
    end;
end;

{ Where things are }

{ The ends and the points between of a connector }
function LineOf(Doc, Item: TJson): TBoardPoints;
var
  Ways: TBoardPoints;
  I: Integer;
  Point: TBoardPoint;
begin
  Ways := WaypointsOf(Item.Find('props'));
  SetLength(Result, Length(Ways) + 2);
  Point := BoardPoint(0, 0);
  EndPoint(Doc, Item.Find('props').Find('start'), Point);
  Result[0] := Point;
  for I := 0 to High(Ways) do
    Result[I + 1] := Ways[I];
  Point := BoardPoint(0, 0);
  EndPoint(Doc, Item.Find('props').Find('end'), Point);
  Result[High(Result)] := Point;
end;

function TBoardSession.BoundsOf(Item: TJson): TBoardRect;
var
  Line: TBoardPoints;
  I: Integer;
begin
  if TextIn(Item, 'kind') = 'connector' then
  begin
    Line := LineOf(Doc, Item);
    Result := BoardRect(Line[0].X, Line[0].Y, 0, 0);
    for I := 1 to High(Line) do
      Result := UnionRect(Result, BoardRect(Line[I].X, Line[I].Y, 0, 0));
  end
  else
    Result := FrameOf(Item);
  Result.W := Max(Result.W, 24);
  Result.H := Max(Result.H, 24);
end;

function TBoardSession.SelectionBounds(out Box: TBoardRect): Boolean;
var
  I: Integer;
begin
  Result := FSelection.Count > 0;
  Box := BoardRect(0, 0, 0, 0);
  for I := 0 to FSelection.Count - 1 do
    if I = 0 then
      Box := BoundsOf(Find(FSelection[I]))
    else
      Box := UnionRect(Box, BoundsOf(Find(FSelection[I])));
end;

function DistanceTo(const P, A, B: TBoardPoint): Double;
var
  DX, DY, T: Double;
begin
  DX := B.X - A.X;
  DY := B.Y - A.Y;
  T := 0;
  if DX * DX + DY * DY > 1e-6 then
    T := EnsureRange(((P.X - A.X) * DX + (P.Y - A.Y) * DY) / (DX * DX + DY * DY), 0, 1);
  Result := Hypot(P.X - A.X - T * DX, P.Y - A.Y - T * DY);
end;

function TBoardSession.Hits(Item: TJson; const Point: TBoardPoint; Tolerance: Double): Boolean;
var
  Look: TConnectorLook;
  Parts: TDoublesList;
  Frame: TBoardRect;
  I, J: Integer;
  Angle, S, C: Double;
  Middle, Turned: TBoardPoint;
begin
  Result := False;
  if TextIn(Item, 'kind') = 'connector' then
  begin
    { The line as it is drawn, which can be bent }
    Look := ConnectorLookOf(Doc, Item);
    Parts := Look.Full.Flatten;
    for I := 0 to High(Parts) do
      for J := 0 to Length(Parts[I]) div 2 - 2 do
        if DistanceTo(Point, BoardPoint(Parts[I][J * 2], Parts[I][J * 2 + 1]),
          BoardPoint(Parts[I][J * 2 + 2], Parts[I][J * 2 + 3])) <= Tolerance +
          NumberOf(Item.Find('props'), 'strokeWidth', 2) then
          Exit(True);
    { The words on it }
    if Trim(RichToPlain(Item.Find('props').Find('label'))) <> '' then
      Result := (Abs(Point.X - Look.Middle.X) <= 30) and (Abs(Point.Y - Look.Middle.Y) <= 12);
    Exit;
  end;
  Frame := BoundsOf(Item);
  Turned := Point;
  Angle := NumberOf(Item, 'rotation');
  if Angle <> 0 then
  begin
    Middle := Frame.Center;
    SinCos(-Angle * Pi / 180, S, C);
    Turned.X := Middle.X + (Point.X - Middle.X) * C - (Point.Y - Middle.Y) * S;
    Turned.Y := Middle.Y + (Point.X - Middle.X) * S + (Point.Y - Middle.Y) * C;
  end;
  Result := (Turned.X >= Frame.X - Tolerance) and (Turned.X <= Frame.Right + Tolerance) and
    (Turned.Y >= Frame.Y - Tolerance) and (Turned.Y <= Frame.Bottom + Tolerance);
end;

function TBoardSession.Meets(Item: TJson; const Box: TBoardRect): Boolean;
var
  Line: TBoardPoints;
  I: Integer;
  Frame: TBoardRect;

  { Cuts the line down to what is in the box }
  function Crosses(const A, B: TBoardPoint): Boolean;
  var
    First, Last: Double;

    function Clip(Start, Way, Low, High: Double): Boolean;
    var
      T1, T2: Double;
    begin
      if Abs(Way) < 1e-9 then
        Exit((Start >= Low) and (Start <= High));
      T1 := (Low - Start) / Way;
      T2 := (High - Start) / Way;
      First := Max(First, Min(T1, T2));
      Last := Min(Last, Max(T1, T2));
      Result := First <= Last;
    end;

  begin
    First := 0;
    Last := 1;
    Result := Clip(A.X, B.X - A.X, Box.X, Box.Right) and Clip(A.Y, B.Y - A.Y, Box.Y, Box.Bottom);
  end;

begin
  if TextIn(Item, 'kind') = 'connector' then
  begin
    Line := LineOf(Doc, Item);
    for I := 0 to High(Line) - 1 do
      if Crosses(Line[I], Line[I + 1]) then
        Exit(True);
    Exit(False);
  end;
  Frame := BoundsOf(Item);
  Result := (Box.X <= Frame.Right) and (Box.Right >= Frame.X) and (Box.Y <= Frame.Bottom) and
    (Box.Bottom >= Frame.Y);
end;

function TBoardSession.ItemAt(const Point: TBoardPoint; Tolerance: Double): TJson;
var
  List: TList;
  I: Integer;
  Reach: Double;
begin
  Result := nil;
  List := PageObjects(Doc, FPageId);
  try
    for I := List.Count - 1 downto 0 do
    begin
      Reach := 0;
      if TextIn(TJson(List[I]), 'kind') = 'connector' then
        Reach := Tolerance;
      if Hits(TJson(List[I]), Point, Reach) then
        Exit(TJson(List[I]));
    end;
  finally
    List.Free;
  end;
end;

function TBoardSession.AnchorAt(const Point: TBoardPoint; Tolerance: Double;
  const Without: string; HasOther: Boolean; const Other: TBoardPoint;
  out Anchor: TBoardAnchor): Boolean;
const
  SideX: array[0..3] of Double = (0.5, 1, 0.5, 0);
  SideY: array[0..3] of Double = (0, 0.5, 1, 0.5);
var
  List: TList;
  I, Side, Best: Integer;
  Frame: TBoardRect;
  Kind: string;
  From: TBoardPoint;
  Far, Nearest: Double;
begin
  Result := False;
  Anchor := Default(TBoardAnchor);
  List := PageObjects(Doc, FPageId);
  try
    for I := List.Count - 1 downto 0 do
    begin
      Kind := TextIn(TJson(List[I]), 'kind');
      Frame := FrameOf(TJson(List[I]));
      if (Kind = 'connector') or (Kind = 'stroke') or (TextIn(TJson(List[I]), 'id') = Without) or
        (Point.X < Frame.X - Tolerance) or (Point.Y < Frame.Y - Tolerance) or
        (Point.X > Frame.Right + Tolerance) or (Point.Y > Frame.Bottom + Tolerance) then
        Continue;
      From := Point;
      if HasOther then
        From := Other;
      Best := 0;
      Nearest := 1e18;
      for Side := 0 to 3 do
      begin
        Far := Hypot(From.X - Frame.X - Frame.W * SideX[Side],
          From.Y - Frame.Y - Frame.H * SideY[Side]);
        if Far < Nearest then
        begin
          Nearest := Far;
          Best := Side;
        end;
      end;
      Anchor.ObjectId := TextIn(TJson(List[I]), 'id');
      Anchor.X := SideX[Best];
      Anchor.Y := SideY[Best];
      Anchor.Place := BoardPoint(Frame.X + Frame.W * Anchor.X, Frame.Y + Frame.H * Anchor.Y);
      Exit(True);
    end;
  finally
    List.Free;
  end;
end;

end.
