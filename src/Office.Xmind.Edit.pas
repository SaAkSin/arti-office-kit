{ Editing a map, with undo. The original gets the whole state of its editor and works out
  what has changed (reconcile*.ts of packages/xmind-engine). Here each edit goes into the
  source tree itself, and leaves the same tree behind:

  - what is moved goes with every key that it has, known or not;
  - summaries and boundaries follow the topics that they cover, and go with the last one;
  - a line between topics goes with the topic at either end;
  - an edited note is written as plain text only, and an edited title without its parts,
    because the program that the format comes from would show the old ones. }
unit Office.Xmind.Edit;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Json, Office.Xmind.Types, Office.Xmind.Document;

type
  TMapChange = record
    Sheet: Integer;
    { The sheet before the edit, or after it }
    Text: string;
    { The topic that the edit was about, or '' for the whole sheet }
    TopicId: string;
  end;

  TMapEditor = class
  private
    FBefore: string;
    FDocument: TXmindDocument;
    FGroup: Integer;
    FProblem: string;
    FSheetIndex: Integer;
    FUndo, FRedo: array of TMapChange;
    FOnChange: TNotifyEvent;
    procedure SetSheetIndex(Value: Integer);
    procedure BeginEdit;
    { Keeps the edit when it has changed something. Returns False when it had to be taken
      back; Problem then says why. }
    function EndEdit(const TopicId: string): Boolean;
    function GetCanUndo: Boolean;
    function GetCanRedo: Boolean;
    function Root: TJson;
    function Step(FromUndo: Boolean; out TopicId: string): Boolean;
    procedure MoveBranch(Topic, Parent, Target: TJson; Index: Integer);
    procedure WriteStyle(Holder: TJson; const Name, Value: string);
  public
    constructor Create(ADocument: TXmindDocument);

    { A branch with this id, or nil. The central topic has no parent. }
    function FindTopic(const Id: string; out Parent: TJson; out Index: Integer): TJson; overload;
    function FindTopic(const Id: string): TJson; overload;

    { New topics. These return the id, or '' when it was not possible. An index of -1 is the
      last place. }
    function AddChild(const ParentId, Title: string; Index: Integer = -1): string;
    function AddSibling(const Id, Title: string; After: Boolean = True): string;
    { Deletes a branch or a summary topic. The central topic stays. }
    function Delete(const Id: string): Boolean;
    { Index is the place among the branches of the target once the topic is gone from
      where it was. }
    function Move(const Id, TargetId: string; Index: Integer = -1): Boolean;

    { Id can be that of a topic or of a summary topic. }
    function Rename(const Id, Title: string): Boolean;
    function SetFolded(const Id: string; Value: Boolean): Boolean;
    { Folds every topic that has branches, or opens all of them, as one edit }
    function FoldAll(Value: Boolean): Boolean;
    function SetNote(const Id, Note: string): Boolean;
    function SetLabels(const Id: string; const Values: array of string): Boolean;
    { An empty link removes it. A link into the file stays unless RemoveHidden. }
    function SetLink(const Id, Link: string; RemoveHidden: Boolean = False): Boolean;
    { Name is the one of the file, such as "fo:color". An empty value removes it. Returns
      False for a value that is not written. }
    function SetStyle(const Id, Name, Value: string): Boolean;
    { Takes away everything that SetStyle can set }
    function ClearStyle(const Id: string): Boolean;

    function AddRelationship(const FromId, ToId, Title: string): string;
    function RenameRelationship(const Id, Title: string): Boolean;
    function DeleteRelationship(const Id: string): Boolean;
    { Around the branches First to Last of a topic }
    function AddSummary(const OwnerId: string; First, Last: Integer; const Title: string): string;
    function AddBoundary(const OwnerId: string; First, Last: Integer; const Title: string): string;
    function DeleteBoundary(const Id: string): Boolean;

    function SetLayout(Layout: TMapLayout): Boolean;
    function SetTheme(const ThemeId: string): Boolean;
    function SetTapered(Value: Boolean): Boolean;
    function SetRainbow(Value: Boolean): Boolean;

    function Undo(out TopicId: string): Boolean;
    function Redo(out TopicId: string): Boolean;
    procedure ClearUndo;
    { The edits of one sheet between these two become one step. }
    procedure BeginGroup;
    procedure EndGroup;
    { Takes another content for the sheet, as one edit. Text is its JSON. }
    function ReplaceSheet(const Text: string): Boolean;
    property CanUndo: Boolean read GetCanUndo;
    property CanRedo: Boolean read GetCanRedo;
    property Document: TXmindDocument read FDocument;
    { Why the last edit was not made, in English }
    property Problem: string read FProblem;
    property SheetIndex: Integer read FSheetIndex write SetSheetIndex;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

{ Whether the engine writes this value under this name of the file }
function IsWritableStyle(const Name, Value: string): Boolean;

implementation

uses
  Office.Numbers, Office.Xmind.Theme, Office.Xmind.View;

const
  UndoLimit = 200;

type
  EMapRefusal = class(Exception);

  { A summary or a boundary, and the branches that it covers }
  TCover = record
    Owner, Item: TJson;
    Key: string;
    First, Last: Integer;
    Covered: array of string;
  end;
  TCovers = array of TCover;

{ Values }

function OneOf(const Value: string; const Words: array of string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Words) do
    if Words[I] = Value then Exit(True);
  Result := False;
end;

function IsColor(const Value: string; WithAlpha: Boolean): Boolean;
var
  I: Integer;
begin
  Result := (Length(Value) = 7) or (WithAlpha and (Length(Value) = 9));
  if not Result or (Value[1] <> '#') then Exit(False);
  for I := 2 to Length(Value) do
    if not (Value[I] in ['0'..'9', 'a'..'f', 'A'..'F']) then Exit(False);
end;

{ Points with at most Decimals digits after the point }
function IsPoints(const Value: string; Decimals: Integer; Smallest, Largest: Double): Boolean;
var
  Number: string;
  I, Point: Integer;
  Points: Double;
begin
  Result := False;
  if not Value.EndsWith('pt') then Exit;
  Number := Copy(Value, 1, Length(Value) - 2);
  Point := Pos('.', Number);
  if (Point > 0) and ((Point = Length(Number)) or (Length(Number) - Point > Decimals)) then Exit;
  if Point = 0 then
    Point := Length(Number) + 1;
  if (Point < 2) or (Point > 4) then Exit;
  for I := 1 to Length(Number) do
    if not (Number[I] in ['0'..'9']) and (I <> Point) then Exit;
  Points := JsonTextToDouble(Number);
  Result := (Points >= Smallest) and (Points <= Largest);
end;

{ One name, with nothing that could end it }
function IsFamily(const Value: string): Boolean;
var
  I, Count: Integer;
begin
  Result := False;
  Count := 0;
  for I := 1 to Length(Value) do
  begin
    if Value[I] in [#0..#31, #127, '"', '''', '`', ';', ':', ',', '{', '}', '(', ')', '<', '>',
      '\', '[', ']', '=', '@', '/', '*', '!'] then Exit;
    if Ord(Value[I]) and $C0 <> $80 then
      Inc(Count);
  end;
  Result := (Count >= 1) and (Count <= 100) and (TrimBlanks(Value) = Value);
end;

function IsWritableStyle(const Name, Value: string): Boolean;
begin
  if Name = 'fo:color' then
    Result := IsColor(Value, True)
  else if Name = 'svg:fill' then
    Result := (Value = 'none') or IsColor(Value, False)
  else if Name = 'fo:font-weight' then
    Result := (Length(Value) = 3) and (Value[1] in ['1'..'9']) and (Copy(Value, 2, 2) = '00')
  else if Name = 'fo:font-size' then
    Result := IsPoints(Value, 2, 1, 400)
  else if Name = 'fo:font-family' then
    Result := IsFamily(Value)
  else if Name = 'fo:font-style' then
    Result := OneOf(Value, ['normal', 'italic'])
  else if Name = 'fo:text-decoration' then
    Result := OneOf(Value, ['none', 'underline', 'line-through', 'underline line-through'])
  else if Name = 'fo:text-align' then
    Result := OneOf(Value, ['left', 'center', 'right'])
  else if Name = 'fo:text-transform' then
    Result := OneOf(Value, ['manual', 'uppercase', 'lowercase', 'capitalize'])
  else if Name = 'line-class' then
    Result := OneOf(ClassWord(Value, BranchLinePrefix),
      ['curve', 'straight', 'elbow', 'roundedElbow', 'arrowedCurve', 'none'])
  else if Name = 'line-width' then
    Result := IsPoints(Value, 0, 1, 20) and (Value[1] <> '0')
  else if Name = 'line-color' then
    Result := IsColor(Value, False)
  else if Name = 'line-pattern' then
    Result := OneOf(Value, ['solid', 'dash', 'dot', 'dash-dot', 'dash-dot-dot', 'round-dot'])
  else
    Result := False;
end;

{ The tree }

{ The list of a kind below a topic, which is made when it is missing }
function NeedList(Topic: TJson; const Kind: string): TJson;
var
  Children: TJson;
begin
  Children := Topic.Find('children');
  if Children = nil then
  begin
    Children := TJson.CreateObject;
    Topic.Put('children', Children);
  end;
  Result := Children.Find(Kind);
  if Result = nil then
  begin
    Result := TJson.CreateArray;
    Children.Put(Kind, Result);
  end;
end;

{ The format writes no empty lists. }
procedure DropEmptyList(Topic: TJson; const Kind: string);
var
  Children: TJson;
begin
  Children := Topic.Find('children');
  if not IsRecord(Children) or (Children.Find(Kind) = nil) or
    (Children.Find(Kind).Count > 0) then Exit;
  Children.Remove(Kind);
  if Children.Count = 0 then
    Topic.Remove('children');
end;

function FindBranch(Topic: TJson; const Id: string; var Parent: TJson;
  var Index: Integer): TJson;
var
  List: TJson;
  I: Integer;
begin
  List := Attached(Topic);
  if List <> nil then
    for I := 0 to List.Count - 1 do
    begin
      if TopicId(List[I]) = Id then
      begin
        Parent := Topic;
        Index := I;
        Exit(List[I]);
      end;
      Result := FindBranch(List[I], Id, Parent, Index);
      if Result <> nil then Exit;
    end;
  Result := nil;
end;

{ The summary topic with this id that hangs on a branch, with its owner }
function FindSummary(Topic: TJson; const Id: string; out Owner: TJson): TJson;
var
  List: TJson;
  I: Integer;
begin
  Owner := Topic;
  Result := FindSummaryTopic(Topic, Id);
  if Result <> nil then Exit;
  List := Attached(Topic);
  if List <> nil then
    for I := 0 to List.Count - 1 do
    begin
      Result := FindSummary(List[I], Id, Owner);
      if Result <> nil then Exit;
    end;
  Owner := nil;
end;

procedure CollectIds(Topic: TJson; List: TStrings);
var
  Children: TJson;
  I, J: Integer;
begin
  List.Add(TopicId(Topic));
  Children := Topic.Find('children');
  if not IsRecord(Children) then Exit;
  for I := 0 to Children.Count - 1 do
    if IsList(Children[I]) then
      for J := 0 to Children[I].Count - 1 do
        if IsTopic(Children[I][J]) then
          CollectIds(Children[I][J], List);
end;

{ Removes one record from a list on a topic, and returns it. An empty list goes too. }
function TakeRecord(Owner: TJson; const Key: string; Item: TJson): TJson;
var
  List: TJson;
begin
  List := Owner.Find(Key);
  Result := List.Extract(List.IndexOf(Item));
  if List.Count = 0 then
    Owner.Remove(Key);
end;

{ How many summaries of a topic name the same summary topic }
function CountNamed(Owner: TJson; const TopicId: string): Integer;
var
  List: TJson;
  I: Integer;
begin
  Result := 0;
  List := Owner.Find('summaries');
  if IsList(List) then
    for I := 0 to List.Count - 1 do
      if TextOf(Member(List[I], 'topicId')) = TopicId then
        Inc(Result);
end;

{ Takes a summary off a topic: its record, and its topic unless another one names it.
  The caller owns what is returned. }
procedure TakeSummary(Owner, Item: TJson; out Topic: TJson);
var
  Id: string;
  List: TJson;
begin
  Topic := nil;
  Id := TextOf(Item.Find('topicId'));
  TakeRecord(Owner, 'summaries', Item);
  if CountNamed(Owner, Id) > 0 then Exit;
  Topic := FindSummaryTopic(Owner, Id);
  if Topic = nil then Exit;
  List := ChildList(Owner, 'summary');
  List.Extract(List.IndexOf(Topic));
  DropEmptyList(Owner, 'summary');
end;

procedure RemoveSummary(Owner, Item: TJson);
var
  Topic: TJson;
begin
  TakeSummary(Owner, Item, Topic);
  Topic.Free;
  Item.Free;
end;

{ Covers }

procedure AddCovers(var Covers: TCovers; Owner: TJson);
const
  Keys: array[0..1] of string = ('summaries', 'boundaries');
var
  List: TJson;
  I, J, K, N, First, Last: Integer;
begin
  for I := 0 to High(Covers) do
    if Covers[I].Owner = Owner then Exit;
  for K := 0 to 1 do
  begin
    List := Owner.Find(Keys[K]);
    if not IsList(List) then Continue;
    for I := 0 to List.Count - 1 do
    begin
      if not ParseRange(Member(List[I], 'range'), First, Last) or
        (Last >= AttachedCount(Owner)) then Continue;
      SetLength(Covers, Length(Covers) + 1);
      N := High(Covers);
      Covers[N].Owner := Owner;
      Covers[N].Item := List[I];
      Covers[N].Key := Keys[K];
      Covers[N].First := First;
      Covers[N].Last := Last;
      SetLength(Covers[N].Covered, Last - First + 1);
      for J := First to Last do
        Covers[N].Covered[J - First] := TopicId(Attached(Owner)[J]);
    end;
  end;
end;

{ Takes a record to the topic that its first covered branch is on now }
procedure MoveCover(var Cover: TCover; Target: TJson);
var
  List, Summary: TJson;
  Id: string;
begin
  List := Target.Find(Cover.Key);
  if (List <> nil) and not IsList(List) then
    raise EMapRefusal.CreateFmt('topic %s holds something that is not a list under %s',
      [TopicId(Target), Cover.Key]);
  if Cover.Key = 'summaries' then
  begin
    Id := TextOf(Cover.Item.Find('topicId'));
    if (FindSummaryTopic(Cover.Owner, Id) <> nil) and (CountNamed(Cover.Owner, Id) > 1) then
      raise EMapRefusal.CreateFmt(
        'summary topic %s is named by two records that would come apart', [Id]);
    TakeSummary(Cover.Owner, Cover.Item, Summary);
    if Summary <> nil then
      NeedList(Target, 'summary').Add(Summary);
  end
  else
    TakeRecord(Cover.Owner, Cover.Key, Cover.Item);
  if List = nil then
  begin
    List := TJson.CreateArray;
    Target.Put(Cover.Key, List);
  end;
  List.Add(Cover.Item);
end;

{ Places every record again, now that the branches are where they belong }
procedure FollowCovers(var Covers: TCovers; Root: TJson);
var
  I, J, First, Last, Index: Integer;
  Home, Branches: TJson;

  function IsCovered(const Id: string): Boolean;
  begin
    Result := OneOf(Id, Covers[I].Covered);
  end;

begin
  for I := 0 to High(Covers) do
  begin
    Home := nil;
    Index := 0;
    for J := 0 to High(Covers[I].Covered) do
      if FindBranch(Root, Covers[I].Covered[J], Home, Index) <> nil then Break;
    if Home = nil then
    begin
      if Covers[I].Key = 'summaries' then
        RemoveSummary(Covers[I].Owner, Covers[I].Item)
      else
        TakeRecord(Covers[I].Owner, Covers[I].Key, Covers[I].Item).Free;
      Continue;
    end;
    if Home <> Covers[I].Owner then
      MoveCover(Covers[I], Home);
    { The unbroken run of covered branches around the first one }
    Branches := Attached(Home);
    First := Index;
    Last := Index;
    while (First > 0) and IsCovered(TopicId(Branches[First - 1])) do
      Dec(First);
    while (Last < Branches.Count - 1) and IsCovered(TopicId(Branches[Last + 1])) do
      Inc(Last);
    if (First <> Covers[I].First) or (Last <> Covers[I].Last) then
      Covers[I].Item.Put('range', FormatRange(First, Last));
  end;
end;

{ TMapEditor }

constructor TMapEditor.Create(ADocument: TXmindDocument);
begin
  inherited Create;
  FDocument := ADocument;
end;

procedure TMapEditor.SetSheetIndex(Value: Integer);
begin
  { Raises an exception when there is no such sheet }
  FDocument.Sheets[Value];
  FSheetIndex := Value;
end;

function TMapEditor.Root: TJson;
begin
  Result := FDocument[FSheetIndex].Find('rootTopic');
end;

function TMapEditor.FindTopic(const Id: string; out Parent: TJson; out Index: Integer): TJson;
begin
  Parent := nil;
  Index := -1;
  Result := Root;
  if TopicId(Result) <> Id then
    Result := FindBranch(Root, Id, Parent, Index);
end;

function TMapEditor.FindTopic(const Id: string): TJson;
var
  Parent: TJson;
  Index: Integer;
begin
  Result := FindTopic(Id, Parent, Index);
end;

procedure TMapEditor.BeginEdit;
begin
  FProblem := '';
  FBefore := FDocument[FSheetIndex].ToText;
end;

function TMapEditor.EndEdit(const TopicId: string): Boolean;
var
  List: TJson;
begin
  if FProblem = '' then
  begin
    if FDocument[FSheetIndex].ToText = FBefore then Exit(True);
    { What a moved topic carries along can be nested too deep. }
    List := TJson.CreateArray;
    try
      List.Add(FDocument[FSheetIndex].Clone);
      FProblem := ContentProblem(List);
    finally
      List.Free;
    end;
  end;
  Result := FProblem = '';
  if not Result then
  begin
    FDocument.RestoreSheet(FSheetIndex, FBefore);
    Exit;
  end;
  if FGroup > 0 then
  begin
    Inc(FGroup);
    { The first edit of the group has kept the sheet as it was. }
    if FGroup > 2 then
    begin
      FUndo[High(FUndo)].TopicId := TopicId;
      if Assigned(FOnChange) then
        FOnChange(Self);
      Exit;
    end;
  end;
  if Length(FUndo) = UndoLimit then
    System.Delete(FUndo, 0, 1);
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)].Sheet := FSheetIndex;
  FUndo[High(FUndo)].Text := FBefore;
  FUndo[High(FUndo)].TopicId := TopicId;
  FRedo := nil;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

function TMapEditor.GetCanUndo: Boolean;
begin
  Result := FUndo <> nil;
end;

function TMapEditor.GetCanRedo: Boolean;
begin
  Result := FRedo <> nil;
end;

procedure TMapEditor.BeginGroup;
begin
  FGroup := 1;
end;

procedure TMapEditor.EndGroup;
begin
  FGroup := 0;
end;

function TMapEditor.ReplaceSheet(const Text: string): Boolean;
begin
  BeginEdit;
  FDocument.RestoreSheet(FSheetIndex, Text);
  Result := EndEdit('');
end;

procedure TMapEditor.ClearUndo;
begin
  FUndo := nil;
  FRedo := nil;
end;

function TMapEditor.Step(FromUndo: Boolean; out TopicId: string): Boolean;
var
  Change, Opposite: TMapChange;
begin
  TopicId := '';
  if FromUndo then
    Result := CanUndo
  else
    Result := CanRedo;
  if not Result then Exit;
  if FromUndo then
  begin
    Change := FUndo[High(FUndo)];
    SetLength(FUndo, High(FUndo));
  end
  else
  begin
    Change := FRedo[High(FRedo)];
    SetLength(FRedo, High(FRedo));
  end;
  Opposite := Change;
  Opposite.Text := FDocument[Change.Sheet].ToText;
  if FromUndo then
  begin
    SetLength(FRedo, Length(FRedo) + 1);
    FRedo[High(FRedo)] := Opposite;
  end
  else
  begin
    SetLength(FUndo, Length(FUndo) + 1);
    FUndo[High(FUndo)] := Opposite;
  end;
  FSheetIndex := Change.Sheet;
  FDocument.RestoreSheet(FSheetIndex, Change.Text);
  TopicId := Change.TopicId;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

function TMapEditor.Undo(out TopicId: string): Boolean;
begin
  Result := Step(True, TopicId);
end;

function TMapEditor.Redo(out TopicId: string): Boolean;
begin
  Result := Step(False, TopicId);
end;

{ Puts a topic under a target. The caller frees Topic when Target is nil, which deletes it.
  Parent is nil for a new topic. }
procedure TMapEditor.MoveBranch(Topic, Parent, Target: TJson; Index: Integer);
var
  Covers: TCovers;
  List, Lines: TJson;
  Before, After: TStringList;
  I: Integer;

  function IsGone(const Id: string): Boolean;
  begin
    Result := (Id <> '') and (Before.IndexOf(Id) >= 0) and (After.IndexOf(Id) < 0);
  end;

begin
  Covers := nil;
  Before := TStringList.Create;
  After := TStringList.Create;
  try
    Before.CaseSensitive := True;
    Before.UseLocale := False;
    After.CaseSensitive := True;
    After.UseLocale := False;
    CollectIds(Root, Before);
    Before.Sorted := True;
    if Parent <> nil then
      AddCovers(Covers, Parent);
    if Target <> nil then
      AddCovers(Covers, Target);
    if Parent <> nil then
    begin
      List := Attached(Parent);
      List.Extract(List.IndexOf(Topic));
    end;
    if Target <> nil then
    begin
      List := NeedList(Target, 'attached');
      if (Index < 0) or (Index > List.Count) then
        Index := List.Count;
      List.Insert(Index, Topic);
    end;
    if Parent <> nil then
      DropEmptyList(Parent, 'attached');
    try
      FollowCovers(Covers, Root);
    except
      on E: EMapRefusal do
      begin
        FProblem := E.Message;
        Exit;
      end;
    end;
    { A line must not outlive a topic that it ends on. }
    Lines := FDocument[FSheetIndex].Find('relationships');
    if not IsList(Lines) or (Lines.Count = 0) then Exit;
    CollectIds(Root, After);
    After.Sorted := True;
    for I := Lines.Count - 1 downto 0 do
      if IsGone(TextOf(Member(Lines[I], 'end1Id'))) or
        IsGone(TextOf(Member(Lines[I], 'end2Id'))) then
        Lines.Delete(I);
    if Lines.Count = 0 then
      FDocument[FSheetIndex].Remove('relationships');
  finally
    After.Free;
    Before.Free;
  end;
end;

function TMapEditor.AddChild(const ParentId, Title: string; Index: Integer): string;
var
  Target, Topic: TJson;
begin
  Result := '';
  BeginEdit;
  Target := FindTopic(ParentId);
  if Target = nil then Exit;
  Topic := NewTopic(Title);
  Result := TopicId(Topic);
  MoveBranch(Topic, nil, Target, Index);
  if not EndEdit(Result) then
    Result := '';
end;

function TMapEditor.AddSibling(const Id, Title: string; After: Boolean): string;
var
  Parent: TJson;
  Index: Integer;
begin
  if (FindTopic(Id, Parent, Index) = nil) or (Parent = nil) then Exit('');
  Result := AddChild(TopicId(Parent), Title, Index + Ord(After));
end;

function TMapEditor.Delete(const Id: string): Boolean;
var
  Topic, Parent, List: TJson;
  Index, I: Integer;
begin
  Result := False;
  BeginEdit;
  Topic := FindTopic(Id, Parent, Index);
  if Topic <> nil then
  begin
    if Parent = nil then Exit;
    MoveBranch(Topic, Parent, nil, -1);
    Topic.Free;
    Exit(EndEdit(TopicId(Parent)));
  end;
  if FindSummary(Root, Id, Parent) = nil then Exit;
  { The records go first: the topic goes with the last one that names it. }
  List := Parent.Find('summaries');
  if IsList(List) then
    for I := List.Count - 1 downto 0 do
      if TextOf(Member(List[I], 'topicId')) = Id then
      begin
        RemoveSummary(Parent, List[I]);
        List := Parent.Find('summaries');
        if List = nil then Break;
      end;
  List := FDocument[FSheetIndex].Find('relationships');
  if IsList(List) then
  begin
    for I := List.Count - 1 downto 0 do
      if (TextOf(Member(List[I], 'end1Id')) = Id) or (TextOf(Member(List[I], 'end2Id')) = Id) then
        List.Delete(I);
    if List.Count = 0 then
      FDocument[FSheetIndex].Remove('relationships');
  end;
  Result := EndEdit(TopicId(Parent));
end;

function TMapEditor.Move(const Id, TargetId: string; Index: Integer): Boolean;
var
  Topic, Parent, Target, Unused: TJson;
  Place: Integer;
begin
  Result := False;
  BeginEdit;
  Topic := FindTopic(Id, Parent, Place);
  Target := FindTopic(TargetId);
  if (Topic = nil) or (Parent = nil) or (Target = nil) or (Target = Topic) then Exit;
  { A topic cannot go below itself. }
  if FindBranch(Topic, TargetId, Unused, Place) <> nil then Exit;
  MoveBranch(Topic, Parent, Target, Index);
  Result := EndEdit(Id);
end;

function TMapEditor.Rename(const Id, Title: string): Boolean;
var
  Topic, Owner: TJson;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if Topic = nil then
    Topic := FindSummary(Root, Id, Owner);
  if Topic = nil then Exit(False);
  if TextOf(Topic.Find('title')) <> Title then
  begin
    Topic.Put('title', Title);
    Topic.Remove('attributedTitle');
  end;
  Result := EndEdit(Id);
end;

function TMapEditor.SetFolded(const Id: string; Value: Boolean): Boolean;
var
  Topic: TJson;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if Topic = nil then Exit(False);
  if Value <> (TextOf(Topic.Find('branch')) = 'folded') then
    if Value then
      Topic.Put('branch', 'folded')
    else
      Topic.Remove('branch');
  Result := EndEdit(Id);
end;

function TMapEditor.FoldAll(Value: Boolean): Boolean;

  procedure Visit(Topic: TJson);
  var
    List: TJson;
    I: Integer;
  begin
    List := Member(Member(Topic, 'children'), 'attached');
    if IsList(List) then
      for I := 0 to List.Count - 1 do
        if IsRecord(List[I]) then
          Visit(List[I]);
    if Topic = Root then Exit;
    if Value and IsList(List) and (List.Count > 0) then
      Topic.Put('branch', 'folded')
    else
      Topic.Remove('branch');
  end;

begin
  BeginEdit;
  Visit(Root);
  Result := EndEdit('');
end;

function TMapEditor.SetNote(const Id, Note: string): Boolean;
var
  Topic, Notes, Plain: TJson;
  Current: string;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if Topic = nil then Exit(False);
  NoteText(Topic.Find('notes'), Current);
  if Current <> Note then
    if Note = '' then
      Topic.Remove('notes')
    else
    begin
      Plain := TJson.CreateObject;
      Plain.Put('content', Note);
      Notes := TJson.CreateObject;
      Notes.Put('plain', Plain);
      Topic.Put('notes', Notes);
    end;
  Result := EndEdit(Id);
end;

function TMapEditor.SetLabels(const Id: string; const Values: array of string): Boolean;
var
  Topic, List, Current: TJson;
  I, Count: Integer;
  Same: Boolean;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if Topic = nil then Exit(False);
  Count := 0;
  Same := True;
  Current := Topic.Find('labels');
  if IsList(Current) then
    for I := 0 to Current.Count - 1 do
      if IsText(Current[I]) then
      begin
        if (Count > High(Values)) or (Values[Count] <> Current[I].AsString) then
          Same := False;
        Inc(Count);
      end;
  if not Same or (Count <> Length(Values)) then
    if Length(Values) = 0 then
      Topic.Remove('labels')
    else
    begin
      List := TJson.CreateArray;
      for I := 0 to High(Values) do
        List.Add(TJson.CreateString(Values[I]));
      Topic.Put('labels', List);
    end;
  Result := EndEdit(Id);
end;

function TMapEditor.SetLink(const Id, Link: string; RemoveHidden: Boolean): Boolean;
var
  Topic: TJson;
  Current: string;
  IsShown: Boolean;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if Topic = nil then Exit(False);
  Current := TextOf(Topic.Find('href'));
  IsShown := IsShownLink(Current);
  if Link <> '' then
  begin
    if not IsShown or (Current <> Link) then
      Topic.Put('href', Link);
  end
  else if IsShown or (RemoveHidden and IsInternalLink(Current)) then
    Topic.Remove('href');
  Result := EndEdit(Id);
end;

{ Changes one property. A style that held nothing else goes with it. }
procedure TMapEditor.WriteStyle(Holder: TJson; const Name, Value: string);
var
  Style, Properties: TJson;
  I: Integer;
begin
  Style := Holder.Find('style');
  Properties := Member(Style, 'properties');
  if not IsRecord(Properties) then
    Properties := nil;
  if Value <> '' then
  begin
    if Properties = nil then
    begin
      Properties := TJson.CreateObject;
      if not IsRecord(Style) then
      begin
        Style := TJson.CreateObject;
        Style.Put('id', NewXmindId);
        Holder.Put('style', Style);
      end;
      Style.Put('properties', Properties);
    end;
    if not IsText(Properties.Find(Name)) or (Properties.Find(Name).AsString <> Value) then
      Properties.Put(Name, Value);
    Exit;
  end;
  if (Properties = nil) or not IsText(Properties.Find(Name)) then Exit;
  Properties.Remove(Name);
  if Properties.Count > 0 then Exit;
  for I := 0 to Style.Count - 1 do
    if (Style.Keys[I] <> 'id') and (Style.Keys[I] <> 'properties') then Exit;
  Holder.Remove('style');
end;

function TMapEditor.SetStyle(const Id, Name, Value: string): Boolean;
var
  Topic: TJson;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if (Topic = nil) or ((Value <> '') and not IsWritableStyle(Name, Value)) then Exit(False);
  WriteStyle(Topic, Name, Value);
  { Parts that are not shown would show an old title, or old text, elsewhere. }
  if (Copy(Name, 1, 3) = 'fo:') and not HasTitleRuns(Topic) then
    Topic.Remove('attributedTitle');
  Result := EndEdit(Id);
end;

function TMapEditor.ClearStyle(const Id: string): Boolean;
const
  Names: array[0..12] of string = ('fo:color', 'svg:fill', 'fo:font-weight', 'fo:font-size',
    'fo:font-family', 'fo:font-style', 'fo:text-decoration', 'fo:text-align',
    'fo:text-transform', 'line-class', 'line-width', 'line-color', 'line-pattern');
var
  Topic: TJson;
  Name: string;
begin
  BeginEdit;
  Topic := FindTopic(Id);
  if Topic = nil then Exit(False);
  for Name in Names do
    WriteStyle(Topic, Name, '');
  if not HasTitleRuns(Topic) then
    Topic.Remove('attributedTitle');
  Result := EndEdit(Id);
end;

function FindRecord(List: TJson; const Id: string): Integer;
begin
  if IsList(List) then
    for Result := 0 to List.Count - 1 do
      if TextOf(Member(List[Result], 'id')) = Id then Exit;
  Result := -1;
end;

function TMapEditor.AddRelationship(const FromId, ToId, Title: string): string;
var
  Sheet, List, Line, Owner: TJson;
begin
  Result := '';
  BeginEdit;
  if FromId = ToId then Exit;
  if (FindTopic(FromId) = nil) and (FindSummary(Root, FromId, Owner) = nil) then Exit;
  if (FindTopic(ToId) = nil) and (FindSummary(Root, ToId, Owner) = nil) then Exit;
  Sheet := FDocument[FSheetIndex];
  List := Sheet.Find('relationships');
  if not IsList(List) then
  begin
    List := TJson.CreateArray;
    Sheet.Put('relationships', List);
  end;
  Result := NewXmindId;
  Line := List.Add(TJson.CreateObject);
  Line.Put('id', Result);
  Line.Put('end1Id', FromId);
  Line.Put('end2Id', ToId);
  if Title <> '' then
    Line.Put('title', Title);
  if not EndEdit(FromId) then
    Result := '';
end;

function TMapEditor.RenameRelationship(const Id, Title: string): Boolean;
var
  List: TJson;
  Index: Integer;
begin
  BeginEdit;
  List := FDocument[FSheetIndex].Find('relationships');
  Index := FindRecord(List, Id);
  if Index < 0 then Exit(False);
  if TextOf(List[Index].Find('title')) <> Title then
  begin
    List[Index].Put('title', Title);
    List[Index].Remove('attributedTitle');
  end;
  Result := EndEdit(TextOf(List[Index].Find('end1Id')));
end;

function TMapEditor.DeleteRelationship(const Id: string): Boolean;
var
  List: TJson;
  Index: Integer;
  Start: string;
begin
  BeginEdit;
  List := FDocument[FSheetIndex].Find('relationships');
  Index := FindRecord(List, Id);
  if Index < 0 then Exit(False);
  Start := TextOf(List[Index].Find('end1Id'));
  List.Delete(Index);
  if List.Count = 0 then
    FDocument[FSheetIndex].Remove('relationships');
  Result := EndEdit(Start);
end;

function TMapEditor.AddSummary(const OwnerId: string; First, Last: Integer;
  const Title: string): string;
var
  Owner, List, Item, Topic: TJson;
begin
  Result := '';
  BeginEdit;
  Owner := FindTopic(OwnerId);
  if (Owner = nil) or (First < 0) or (Last < First) or (Last >= AttachedCount(Owner)) then Exit;
  Result := NewXmindId;
  Item := TJson.CreateObject;
  Item.Put('id', NewXmindId);
  Item.Put('range', FormatRange(First, Last));
  Item.Put('topicId', Result);
  Topic := TJson.CreateObject;
  Topic.Put('id', Result);
  Topic.Put('title', Title);
  List := Owner.Find('summaries');
  if not IsList(List) then
  begin
    List := TJson.CreateArray;
    Owner.Put('summaries', List);
  end;
  List.Add(Item);
  NeedList(Owner, 'summary').Add(Topic);
  if not EndEdit(Result) then
    Result := '';
end;

function TMapEditor.AddBoundary(const OwnerId: string; First, Last: Integer;
  const Title: string): string;
var
  Owner, List, Item: TJson;
begin
  Result := '';
  BeginEdit;
  Owner := FindTopic(OwnerId);
  if (Owner = nil) or (First < 0) or (Last < First) or (Last >= AttachedCount(Owner)) then Exit;
  List := Owner.Find('boundaries');
  if (List <> nil) and not IsList(List) then Exit;
  if List = nil then
  begin
    List := TJson.CreateArray;
    Owner.Put('boundaries', List);
  end;
  Result := NewXmindId;
  Item := List.Add(TJson.CreateObject);
  Item.Put('id', Result);
  Item.Put('range', FormatRange(First, Last));
  if Title <> '' then
    Item.Put('title', Title);
  if not EndEdit(OwnerId) then
    Result := '';
end;

{ The first boundary with this id, on a topic or below it }
function FindBoundary(Topic: TJson; const Id: string; out Owner: TJson): TJson;
var
  List: TJson;
  I: Integer;
begin
  Owner := Topic;
  List := Topic.Find('boundaries');
  I := FindRecord(List, Id);
  if I >= 0 then Exit(List[I]);
  List := Attached(Topic);
  if List <> nil then
    for I := 0 to List.Count - 1 do
    begin
      Result := FindBoundary(List[I], Id, Owner);
      if Result <> nil then Exit;
    end;
  Owner := nil;
  Result := nil;
end;

function TMapEditor.DeleteBoundary(const Id: string): Boolean;
var
  Item, Owner: TJson;
begin
  BeginEdit;
  Item := FindBoundary(Root, Id, Owner);
  if Item = nil then Exit(False);
  TakeRecord(Owner, 'boundaries', Item).Free;
  Result := EndEdit(TopicId(Owner));
end;

function TMapEditor.SetLayout(Layout: TMapLayout): Boolean;
var
  Exact: Boolean;
begin
  BeginEdit;
  if (LayoutFromStructureClass(Root.Find('structureClass'), Exact) <> Layout) or not Exact then
    Root.Put('structureClass', StructureClassForLayout(Layout));
  Result := EndEdit('');
end;

function TMapEditor.SetTheme(const ThemeId: string): Boolean;
begin
  BeginEdit;
  if RecognizeTheme(FDocument[FSheetIndex].Find('theme')) <> ThemeId then
    WriteSheetTheme(FDocument[FSheetIndex], ThemeId);
  Result := EndEdit('');
end;

function TMapEditor.SetTapered(Value: Boolean): Boolean;
begin
  BeginEdit;
  WriteSheetTapered(FDocument[FSheetIndex], Value);
  Result := EndEdit('');
end;

function TMapEditor.SetRainbow(Value: Boolean): Boolean;
begin
  BeginEdit;
  WriteSheetRainbow(FDocument[FSheetIndex], Value);
  Result := EndEdit('');
end;

end.
