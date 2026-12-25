{ Changes a Markdown document as an editor does: the text at the caret, the look of what is
  selected, lists, quotes and tables. Every change can be undone. There is no screen here. }
unit Office.Markdown.Edit;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, Math, SysUtils, StrUtils, Office.Markdown.Types, Office.Markdown.Style,
  Office.Markdown.Inline, Office.Markdown.Blocks, Office.Markdown.Writer;

type
  { A place in the text. A leaf is a block with a text of its own, and the offset counts the bytes
    of PlainOf before the place. }
  TMdPlace = record
    Leaf, Offset: Integer;
  end;

  TMdHeading = record
    Leaf, Level: Integer;
    Text: string;
  end;
  TMdHeadings = array of TMdHeading;

  { What a change replaced: some blocks at the top, and how many are there now }
  TMdStep = class
  public
    First, Count: Integer;
    Old: TObjectList;
    Anchor, Caret, NewAnchor, NewCaret: TMdPlace;
    { Typed text goes on with the last step. }
    IsTyping: Boolean;
    Properties: string;
    { When the whole document was replaced: the other one }
    Source: TMdFile;
    constructor Create;
    destructor Destroy; override;
  end;

  TMdEditor = class
  private
    FFile: TMdFile;
    FLeaves: TList;
    FAnchor, FCaret: TMdPlace;
    FUndo, FRedo: TObjectList;
    FSaved: Integer;
    FStep: TMdStep;
    FCountBefore, FDepth: Integer;
    { What the next typed text looks like, when it was chosen }
    FTyping: TMdMarks;
    FHasTyping: Boolean;
    { The last copied blocks, with the text that the clipboard got }
    FClip: TMdNode;
    FClipText: string;
    FOnChange: TNotifyEvent;
    { The words are counted anew only after a change of the text. }
    FCounted: Boolean;
    FWords, FCharacters: Integer;
    function GetLeaf(Index: Integer): TMdNode;
    function GetLeafCount: Integer;
    function GetModified: Boolean;
    function GetRoot: TMdNode;
    procedure CollectLeaves;
    procedure BeginStep(IsTyping: Boolean = False);
    procedure EndStep;
    procedure Restore(From, Target: TObjectList; IsUndo: Boolean);
    procedure SetCaretAt(Node: TMdNode; Offset: Integer);
    procedure RemoveNode(Node: TMdNode);
    procedure CutRange(const First, Last: TMdPlace);
    procedure JoinLeaves(Before, Behind: TMdNode);
    procedure LiftItem(Item: TMdNode);
    procedure LiftFrom(Container, Child: TMdNode);
    procedure SinkItem(Item: TMdNode);
    function SpanLookAt(Node: TMdNode; Offset: Integer): TMdSpan;
    procedure ApplyRules(const Typed: string);
    procedure ApplyBlockRule;
    function ApplyMarkRule(const Sign: string; Mark: TMdMark): Boolean;
    procedure ApplyThingRule(Opener: Char);
    procedure ReplaceBlocks(Leaf: TMdNode; Blocks: TMdNode);
    procedure SelectedBlocks(out Parent: TMdNode; out First, Last: Integer);
    function Fragment: TMdNode;
    procedure WrapInList(Kind: TMdKind);
    procedure InsertSpan(const Span: TMdSpan);
    procedure Edited;
  public
    constructor Create;
    destructor Destroy; override;
    procedure Load(const Text: string);
    { Takes another text for the whole document, as one step that can be undone }
    procedure ReplaceDocument(const Text: string);
    { The text of the file }
    function Save: string;
    { The document is now as it is on the disk. }
    procedure MarkSaved;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    procedure Undo;
    procedure Redo;

    { Places }
    function LeafLength(Leaf: Integer): Integer;
    function Plain(Leaf: Integer): string;
    function NextPlace(const Place: TMdPlace): TMdPlace;
    function PreviousPlace(const Place: TMdPlace): TMdPlace;
    function WordPlace(const Place: TMdPlace; Forwards: Boolean): TMdPlace;
    function FirstPlace: TMdPlace;
    function LastPlace: TMdPlace;
    procedure MoveTo(const Place: TMdPlace; Selecting: Boolean = False);
    procedure Select(const AAnchor, ACaret: TMdPlace);
    procedure SelectAll;
    procedure SelectWord(const Place: TMdPlace);
    function HasSelection: Boolean;
    procedure GetSelection(out First, Last: TMdPlace);

    { Text }
    procedure InsertText(const Text: string);
    { The Enter key }
    procedure Split;
    procedure InsertBreak;
    procedure DeleteBackward(WholeWord: Boolean = False);
    procedure DeleteForward(WholeWord: Boolean = False);
    procedure DeleteSelection;
    { The Tab key. Returns False when it has no meaning here. }
    function Indent: Boolean;
    function Outdent: Boolean;

    { Looks }
    function HasMark(Mark: TMdMark): Boolean;
    procedure ToggleMark(Mark: TMdMark);
    procedure ClearMarks;
    { The link at the caret or of the selected text, or '' }
    function CurrentLink: string;
    { Without an address the link goes away. }
    procedure SetLink(const Address: string);
    { 0 is a paragraph. -1 when the selected blocks are different }
    function HeadingLevel: Integer;
    procedure SetHeading(Level: Integer);
    function IsInside(Kind: TMdKind): Boolean;
    procedure ToggleList(Kind: TMdKind);
    procedure ToggleQuote;
    procedure ToggleCode;
    procedure SetCodeLanguage(Leaf: Integer; const Language: string);
    procedure ToggleTask(Leaf: Integer);
    procedure MoveBlock(Down: Boolean);

    { An empty paragraph below everything, when the last block is something else }
    procedure AddLineAtEnd;

    { Things }
    procedure InsertRule;
    procedure InsertImage(const Source, Text: string);
    procedure InsertFormula(const Latex: string);
    procedure InsertFormulaBlock(const Latex: string);
    procedure InsertFootnote;
    { Replaces the thing that begins at a place }
    procedure ReplaceThing(const Place: TMdPlace; const Span: TMdSpan);
    function ThingAt(const Place: TMdPlace; out Span: TMdSpan): Boolean;
    procedure SetLeafText(Leaf: Integer; const Text: string);

    { Tables }
    procedure InsertTable(Rows, Columns: Integer);
    procedure AddRow(Below: Boolean);
    procedure AddColumn(Behind: Boolean);
    procedure DeleteRow;
    procedure DeleteColumn;
    procedure DeleteTable;
    procedure AlignColumn(Align: TMdAlign);

    { The clipboard and searching }
    function SelectedText: string;
    procedure Paste(const Text: string);
    procedure PasteMarkdown(const Text: string);
    { Whether this is what was copied here last }
    function IsClip(const Text: string): Boolean;
    procedure ForgetClip;
    function Find(const What: string; MatchCase: Boolean; Backward: Boolean = False): Boolean;
    function ReplaceAll(const What, By: string; MatchCase: Boolean): Integer;

    function Headings: TMdHeadings;
    procedure CountWords(out Words, Characters: Integer);
    { The YAML at the top, without its lines of --- }
    function PropertiesText: string;
    procedure SetPropertiesText(const Text: string);
    { The block at the top that a leaf is in }
    function TopIndex(Leaf: Integer): Integer;
    function IndexOfLeaf(Node: TMdNode): Integer;

    property Root: TMdNode read GetRoot;
    property Leaves[Index: Integer]: TMdNode read GetLeaf;
    property LeafCount: Integer read GetLeafCount;
    property Anchor: TMdPlace read FAnchor;
    property Caret: TMdPlace read FCaret;
    property Modified: Boolean read GetModified;
    { After each change of the text or of what is selected }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

function MdPlace(Leaf, Offset: Integer): TMdPlace;
function ComparePlaces(const A, B: TMdPlace): Integer;
{ The spans between two offsets }
function SliceSpans(const Spans: TMdSpans; First, Behind: Integer): TMdSpans;
{ The text in small letters, for searching. Only letters that keep their length are changed. }
function FoldCase(const Text: string): string;

implementation

function MdPlace(Leaf, Offset: Integer): TMdPlace;
begin
  Result.Leaf := Leaf;
  Result.Offset := Offset;
end;

function ComparePlaces(const A, B: TMdPlace): Integer;
begin
  Result := A.Leaf - B.Leaf;
  if Result = 0 then
    Result := A.Offset - B.Offset;
end;

function SpanLength(const Span: TMdSpan): Integer;
begin
  if Span.Kind = skText then
    Result := Length(Span.Text)
  else
    Result := Length(ThingSign);
end;

function SliceSpans(const Spans: TMdSpans; First, Behind: Integer): TMdSpans;
var
  I, At, Size, From, Till: Integer;
  Span: TMdSpan;
begin
  Result := nil;
  At := 0;
  for I := 0 to High(Spans) do
  begin
    Size := SpanLength(Spans[I]);
    From := Max(First, At);
    Till := Min(Behind, At + Size);
    if Till > From then
    begin
      Span := Spans[I];
      if Span.Kind = skText then
        Span.Text := Copy(Span.Text, From - At + 1, Till - From);
      AddSpan(Result, Span);
    end;
    Inc(At, Size);
  end;
end;

function JoinSpans(const A, B: TMdSpans): TMdSpans;
var
  I: Integer;
begin
  Result := Copy(A, 0, Length(A));
  for I := 0 to High(B) do
    AddSpan(Result, B[I]);
  Result := Merged(Result);
end;

function FoldCase(const Text: string): string;
var
  I: Integer;
begin
  Result := LowerCase(Text);
  for I := 1 to Length(Result) - 1 do
    if (Result[I] = #$C3) and (Result[I + 1] in [#$80..#$9E]) and (Result[I + 1] <> #$97) then
      Inc(Result[I + 1], 32)
    else if (Result[I] = #$D0) and (Result[I + 1] in [#$90..#$9F]) then
      Inc(Result[I + 1], 32);
end;

function LengthOf(Node: TMdNode): Integer;
var
  I: Integer;
begin
  if Node.Kind in PlainKinds then
    Exit(Length(Node.Text));
  Result := 0;
  for I := 0 to High(Node.Spans) do
    Inc(Result, SpanLength(Node.Spans[I]));
end;

function PlainText(Node: TMdNode): string;
begin
  if Node.Kind in PlainKinds then
    Result := Node.Text
  else
    Result := PlainOf(Node.Spans);
end;

function FirstLeaf(Node: TMdNode): TMdNode;
begin
  Result := Node;
  while (Result <> nil) and not (Result.Kind in LeafKinds) do
    if Result.Count = 0 then
      Result := nil
    else
      Result := Result[0];
end;

{ The closest block around a node with one of these kinds, or the node itself }
function Around(Node: TMdNode; Kinds: TMdKinds): TMdNode;
begin
  Result := Node;
  while (Result <> nil) and not (Result.Kind in Kinds) do
    Result := Result.Parent;
end;

procedure MoveNodes(Source: TMdNode; First, Count: Integer; Target: TMdNode; At: Integer);
var
  I: Integer;
begin
  for I := 0 to Count - 1 do
    Target.Insert(At + I, Source.Extract(First));
end;

{ TMdStep }

constructor TMdStep.Create;
begin
  inherited Create;
  Old := TObjectList.Create(True);
end;

destructor TMdStep.Destroy;
begin
  Source.Free;
  Old.Free;
  inherited Destroy;
end;

{ TMdEditor }

constructor TMdEditor.Create;
begin
  inherited Create;
  FFile := TMdFile.Create;
  FLeaves := TList.Create;
  FUndo := TObjectList.Create(True);
  FRedo := TObjectList.Create(True);
  CollectLeaves;
end;

destructor TMdEditor.Destroy;
begin
  FClip.Free;
  FStep.Free;
  FRedo.Free;
  FUndo.Free;
  FLeaves.Free;
  FFile.Free;
  inherited Destroy;
end;

procedure TMdEditor.Load(const Text: string);
begin
  FUndo.Clear;
  FRedo.Clear;
  FSaved := 0;
  FFile.Load(Text);
  FCounted := False;
  CollectLeaves;
  FAnchor := MdPlace(0, 0);
  FCaret := FAnchor;
  FHasTyping := False;
  Edited;
end;

procedure TMdEditor.ReplaceDocument(const Text: string);
var
  Step: TMdStep;
begin
  Step := TMdStep.Create;
  Step.Source := FFile;
  Step.Anchor := FAnchor;
  Step.Caret := FCaret;
  FFile := TMdFile.Create;
  FFile.Load(Text);
  FCounted := False;
  CollectLeaves;
  FAnchor := MdPlace(0, 0);
  FCaret := FAnchor;
  FHasTyping := False;
  FCounted := False;
  Step.NewAnchor := FAnchor;
  Step.NewCaret := FCaret;
  if FSaved > FUndo.Count then
    FSaved := -1;
  FRedo.Clear;
  FUndo.Add(Step);
  Edited;
end;

function TMdEditor.Save: string;
begin
  Result := FFile.Save;
end;

procedure TMdEditor.MarkSaved;
begin
  FSaved := FUndo.Count;
  if FUndo.Count > 0 then
    TMdStep(FUndo.Last).IsTyping := False;
end;

function TMdEditor.GetModified: Boolean;
begin
  Result := FSaved <> FUndo.Count;
end;

function TMdEditor.GetRoot: TMdNode;
begin
  Result := FFile.Root;
end;

function TMdEditor.GetLeaf(Index: Integer): TMdNode;
begin
  Result := TMdNode(FLeaves[Index]);
end;

function TMdEditor.GetLeafCount: Integer;
begin
  Result := FLeaves.Count;
end;

function TMdEditor.IndexOfLeaf(Node: TMdNode): Integer;
begin
  Result := FLeaves.IndexOf(Node);
end;

procedure TMdEditor.Edited;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TMdEditor.CollectLeaves;

  procedure Collect(Node: TMdNode);
  var
    I: Integer;
  begin
    if Node.Kind in LeafKinds then
      FLeaves.Add(Node)
    else
      for I := 0 to Node.Count - 1 do
        Collect(Node[I]);
  end;

begin
  FLeaves.Clear;
  Collect(Root);
  if FLeaves.Count = 0 then
  begin
    Root.Clear;
    FLeaves.Add(Root.Add(TMdNode.Create(nkParagraph)));
  end;
end;

function TMdEditor.TopIndex(Leaf: Integer): Integer;
var
  Node: TMdNode;
begin
  Node := Leaves[Leaf];
  while Node.Parent <> Root do
    Node := Node.Parent;
  Result := Root.IndexOf(Node);
end;

{ Undoing }

{ The blocks at the top that a change around the selection can reach: also the one before it and
  the one behind it }
procedure TMdEditor.BeginStep(IsTyping: Boolean);
var
  A, B, I: Integer;
  Last: TMdStep;
begin
  Inc(FDepth);
  if FDepth > 1 then
    Exit;
  FCountBefore := Root.Count;
  if IsTyping and (FUndo.Count > 0) and (FRedo.Count = 0) and (FSaved <> FUndo.Count) then
  begin
    Last := TMdStep(FUndo.Last);
    if Last.IsTyping and (ComparePlaces(FAnchor, FCaret) = 0) and
      (ComparePlaces(Last.NewCaret, FCaret) = 0) then
      Exit;
  end;
  A := TopIndex(Min(FAnchor.Leaf, FCaret.Leaf));
  B := TopIndex(Max(FAnchor.Leaf, FCaret.Leaf));
  A := Max(0, A - 1);
  B := Min(Root.Count - 1, B + 1);
  FStep := TMdStep.Create;
  FStep.First := A;
  FStep.Count := B - A + 1;
  FStep.Anchor := FAnchor;
  FStep.Caret := FCaret;
  FStep.IsTyping := IsTyping;
  FStep.Properties := FFile.Properties;
  for I := A to B do
    FStep.Old.Add(Root[I].Clone);
end;

procedure TMdEditor.EndStep;
var
  I: Integer;
  Step: TMdStep;
begin
  Dec(FDepth);
  if FDepth > 0 then
    Exit;
  if FStep <> nil then
  begin
    if FSaved > FUndo.Count then
      FSaved := -1;
    FRedo.Clear;
    FUndo.Add(FStep);
    FStep := nil;
  end;
  FCounted := False;
  Step := TMdStep(FUndo.Last);
  Inc(Step.Count, Root.Count - FCountBefore);
  Step.NewAnchor := FAnchor;
  Step.NewCaret := FCaret;
  for I := Step.First to Step.First + Step.Count - 1 do
    if (I >= 0) and (I < Root.Count) then
      Touch(Root[I]);
  Edited;
end;

procedure TMdEditor.Restore(From, Target: TObjectList; IsUndo: Boolean);
var
  Step: TMdStep;
  Other: TObjectList;
  Source: TMdFile;
  I, Count: Integer;
  Text: string;
begin
  if From.Count = 0 then
    Exit;
  From.OwnsObjects := False;
  Step := TMdStep(From.Last);
  From.Delete(From.Count - 1);
  From.OwnsObjects := True;
  Step.IsTyping := False;
  FCounted := False;
  if Step.Source <> nil then
  begin
    Source := FFile;
    FFile := Step.Source;
    Step.Source := Source;
  end;
  { The blocks of the step and those of the document change places. }
  Other := TObjectList.Create(True);
  Count := Step.Old.Count;
  for I := 1 to Step.Count do
    Other.Add(Root.Extract(Step.First));
  Step.Old.OwnsObjects := False;
  for I := 0 to Count - 1 do
    Root.Insert(Step.First + I, TMdNode(Step.Old[I]));
  Step.Old.Free;
  Step.Old := Other;
  Step.Count := Count;
  if Step.Source = nil then
  begin
    Text := FFile.Properties;
    FFile.Properties := Step.Properties;
    Step.Properties := Text;
  end;
  CollectLeaves;
  if IsUndo then
    Select(Step.Anchor, Step.Caret)
  else
    Select(Step.NewAnchor, Step.NewCaret);
  Target.Add(Step);
  FHasTyping := False;
  Edited;
end;

function TMdEditor.CanUndo: Boolean;
begin
  Result := FUndo.Count > 0;
end;

function TMdEditor.CanRedo: Boolean;
begin
  Result := FRedo.Count > 0;
end;

procedure TMdEditor.Undo;
begin
  Restore(FUndo, FRedo, True);
end;

procedure TMdEditor.Redo;
begin
  Restore(FRedo, FUndo, False);
end;

{ Places }

function TMdEditor.LeafLength(Leaf: Integer): Integer;
begin
  Result := LengthOf(Leaves[Leaf]);
end;

function TMdEditor.Plain(Leaf: Integer): string;
begin
  Result := PlainText(Leaves[Leaf]);
end;

function TMdEditor.FirstPlace: TMdPlace;
begin
  Result := MdPlace(0, 0);
end;

function TMdEditor.LastPlace: TMdPlace;
begin
  Result := MdPlace(LeafCount - 1, LeafLength(LeafCount - 1));
end;

{ Signs that belong to the character before them }
function IsJoined(Code: Cardinal): Boolean;
begin
  case Code of
    $300..$36F, $1160..$11FF, $200D, $20D0..$20FF, $FE00..$FE0F, $1F3FB..$1F3FF, $E0020..$E007F:
      Result := True;
  else
    Result := False;
  end;
end;

function TMdEditor.NextPlace(const Place: TMdPlace): TMdPlace;
var
  Text: string;
  Size: Integer;
  Code: Cardinal;
begin
  Result := Place;
  Text := Plain(Place.Leaf);
  if Place.Offset >= Length(Text) then
  begin
    if Place.Leaf < LeafCount - 1 then
      Result := MdPlace(Place.Leaf + 1, 0);
    Exit;
  end;
  repeat
    Code := CodeAt(Text, Result.Offset + 1, Size);
    Inc(Result.Offset, Size);
  until (Result.Offset >= Length(Text)) or ((Code <> $200D) and
    not IsJoined(CodeAt(Text, Result.Offset + 1, Size)));
end;

function TMdEditor.PreviousPlace(const Place: TMdPlace): TMdPlace;
var
  Text: string;
  Size: Integer;
begin
  Result := Place;
  if Place.Offset = 0 then
  begin
    if Place.Leaf > 0 then
      Result := MdPlace(Place.Leaf - 1, LeafLength(Place.Leaf - 1));
    Exit;
  end;
  Text := Plain(Place.Leaf);
  repeat
    Dec(Result.Offset);
    while (Result.Offset > 0) and (Ord(Text[Result.Offset + 1]) and $C0 = $80) do
      Dec(Result.Offset);
  until (Result.Offset = 0) or (not IsJoined(CodeAt(Text, Result.Offset + 1, Size)) and
    (CodeBefore(Text, Result.Offset + 1) <> $200D));
end;

function TMdEditor.WordPlace(const Place: TMdPlace; Forwards: Boolean): TMdPlace;
var
  Text: string;
  Size: Integer;
begin
  Text := Plain(Place.Leaf);
  if Forwards then
  begin
    Result := NextPlace(Place);
    if Result.Leaf <> Place.Leaf then
      Exit;
    while (Result.Offset < Length(Text)) and IsWordCode(CodeAt(Text, Result.Offset + 1, Size)) do
      Result := NextPlace(Result);
  end
  else
  begin
    Result := PreviousPlace(Place);
    if Result.Leaf <> Place.Leaf then
      Exit;
    while (Result.Offset > 0) and not IsWordCode(CodeAt(Text, Result.Offset + 1, Size)) do
      Result := PreviousPlace(Result);
    while (Result.Offset > 0) and IsWordCode(CodeBefore(Text, Result.Offset + 1)) do
      Result := PreviousPlace(Result);
  end;
end;

procedure TMdEditor.MoveTo(const Place: TMdPlace; Selecting: Boolean);
begin
  if Selecting then
    Select(FAnchor, Place)
  else
    Select(Place, Place);
end;

procedure TMdEditor.Select(const AAnchor, ACaret: TMdPlace);

  function Fitted(const Place: TMdPlace): TMdPlace;
  begin
    Result.Leaf := EnsureRange(Place.Leaf, 0, LeafCount - 1);
    Result.Offset := EnsureRange(Place.Offset, 0, LeafLength(Result.Leaf));
  end;

begin
  if (ComparePlaces(ACaret, FCaret) <> 0) or (ComparePlaces(AAnchor, FAnchor) <> 0) then
    FHasTyping := False;
  FAnchor := Fitted(AAnchor);
  FCaret := Fitted(ACaret);
  if FDepth = 0 then
    Edited;
end;

procedure TMdEditor.SelectAll;
begin
  Select(FirstPlace, LastPlace);
end;

procedure TMdEditor.SelectWord(const Place: TMdPlace);
var
  First, Last: TMdPlace;
  Text: string;
  Size: Integer;
begin
  Text := Plain(Place.Leaf);
  First := Place;
  Last := Place;
  while (First.Offset > 0) and IsWordCode(CodeBefore(Text, First.Offset + 1)) do
    First := PreviousPlace(First);
  while (Last.Offset < Length(Text)) and IsWordCode(CodeAt(Text, Last.Offset + 1, Size)) do
    Last := NextPlace(Last);
  if (ComparePlaces(First, Last) = 0) and (Last.Offset < Length(Text)) then
    Last := NextPlace(Last);
  Select(First, Last);
end;

function TMdEditor.HasSelection: Boolean;
begin
  Result := ComparePlaces(FAnchor, FCaret) <> 0;
end;

procedure TMdEditor.GetSelection(out First, Last: TMdPlace);
begin
  First := FAnchor;
  Last := FCaret;
  if ComparePlaces(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
end;

procedure TMdEditor.SetCaretAt(Node: TMdNode; Offset: Integer);
begin
  CollectLeaves;
  FCaret.Leaf := Max(0, IndexOfLeaf(Node));
  FCaret.Offset := EnsureRange(Offset, 0, LeafLength(FCaret.Leaf));
  FAnchor := FCaret;
end;

{ Changing the tree }

{ Takes a block out, and what is empty without it. A table loses its cells only as a whole. }
procedure TMdEditor.RemoveNode(Node: TMdNode);
var
  Parent: TMdNode;
begin
  while (Node <> Root) and (Node.Parent <> nil) do
  begin
    Parent := Node.Parent;
    Parent.Delete(Parent.IndexOf(Node));
    if (Parent.Count > 0) or (Parent = Root) then
      Break;
    Node := Parent;
  end;
end;

{ Puts the text of a block behind that of another one. What stood below it in its item goes with
  it. }
procedure TMdEditor.JoinLeaves(Before, Behind: TMdNode);
var
  Parent: TMdNode;
  At, Index: Integer;
begin
  Before.Spans := JoinSpans(Before.Spans, Behind.Spans);
  Parent := Behind.Parent;
  if (Parent.Kind = nkItem) and (Behind.Index = 0) and (Parent.Count > 1) and
    (Around(Before, [nkItem]) <> Parent) then
  begin
    Index := Before.Index + 1;
    At := Parent.Count - 1;
    MoveNodes(Parent, 1, At, Before.Parent, Index);
  end;
  RemoveNode(Behind);
end;

procedure TMdEditor.CutRange(const First, Last: TMdPlace);
var
  A, B, Node, Table: TMdNode;
  I: Integer;
  Inner: TList;

  { A table that is selected with all its cells goes as a whole. }
  function IsWhole(Table: TMdNode): Boolean;
  var
    LastRow: TMdNode;
  begin
    LastRow := Table[Table.Count - 1];
    Result := (IndexOfLeaf(FirstLeaf(Table)) > First.Leaf) and
      (IndexOfLeaf(LastRow[LastRow.Count - 1]) < Last.Leaf);
  end;

  procedure CutText(Node: TMdNode; From, Till: Integer);
  begin
    if Node.Kind in PlainKinds then
      System.Delete(Node.Text, From + 1, Till - From)
    else
      Node.Spans := JoinSpans(SliceSpans(Node.Spans, 0, From),
        SliceSpans(Node.Spans, Till, LengthOf(Node)));
  end;

begin
  A := Leaves[First.Leaf];
  if First.Leaf = Last.Leaf then
  begin
    CutText(A, First.Offset, Last.Offset);
    SetCaretAt(A, First.Offset);
    Exit;
  end;
  B := Leaves[Last.Leaf];
  Inner := TList.Create;
  try
    for I := First.Leaf + 1 to Last.Leaf - 1 do
    begin
      Node := Leaves[I];
      if Node.Kind = nkCell then
      begin
        Table := Around(Node, [nkTable]);
        if not IsWhole(Table) then
        begin
          Node.Spans := nil;
          Continue;
        end;
        Node := Table;
      end;
      if Inner.IndexOf(Node) < 0 then
        Inner.Add(Node);
    end;
    if A.Kind <> nkRule then
      CutText(A, First.Offset, LengthOf(A));
    if B.Kind <> nkRule then
      CutText(B, 0, Last.Offset);
    for I := 0 to Inner.Count - 1 do
      RemoveNode(TMdNode(Inner[I]));
  finally
    Inner.Free;
  end;
  if (A.Kind in [nkParagraph, nkHeading]) and (B.Kind in [nkParagraph, nkHeading]) then
    JoinLeaves(A, B)
  else if (B.Kind in PlainKinds + [nkRule]) and (LengthOf(B) = 0) then
    RemoveNode(B);
  SetCaretAt(A, First.Offset);
end;

{ The children of a container from one on leave it. What is behind the child stays in a container
  of the same kind. }
procedure TMdEditor.LiftFrom(Container, Child: TMdNode);
var
  Parent, Rest: TMdNode;
  Index, At: Integer;
begin
  Parent := Container.Parent;
  At := Parent.IndexOf(Container);
  Index := Container.IndexOf(Child);
  if Index < Container.Count - 1 then
  begin
    Rest := Container.CloneShallow;
    MoveNodes(Container, Index + 1, Container.Count - Index - 1, Rest, 0);
    Parent.Insert(At + 1, Rest);
  end;
  Parent.Insert(At + 1, Container.Extract(Index));
  if Container.Count = 0 then
    Parent.Delete(At);
end;

{ An item goes one level out, and becomes text where there is no other list around it. }
procedure TMdEditor.LiftItem(Item: TMdNode);
var
  List, Outer, Rest: TMdNode;
  Index, At, Count: Integer;
begin
  List := Item.Parent;
  Index := List.IndexOf(Item);
  Outer := List.Parent;
  if Outer.Kind = nkItem then
  begin
    { The items behind it become its own. }
    if Index < List.Count - 1 then
    begin
      Rest := List.CloneShallow;
      MoveNodes(List, Index + 1, List.Count - Index - 1, Rest, 0);
      Item.Add(Rest);
    end;
    At := Outer.IndexOf(List);
    { So do the blocks below the list. }
    MoveNodes(Outer, At + 1, Outer.Count - At - 1, Item, Item.Count);
    Outer.Parent.Insert(Outer.Index + 1, List.Extract(Index));
    if List.Count = 0 then
      Outer.Delete(At);
    { An item may hold nothing but the list. }
    if Outer.Count = 0 then
      Outer.Parent.Delete(Outer.Index);
    Exit;
  end;
  At := Outer.IndexOf(List);
  Count := Item.Count;
  if Index < List.Count - 1 then
  begin
    Rest := List.CloneShallow;
    if List.Kind = nkNumbers then
      Rest.Start := 1;
    MoveNodes(List, Index + 1, List.Count - Index - 1, Rest, 0);
    Outer.Insert(At + 1, Rest);
  end;
  MoveNodes(Item, 0, Count, Outer, At + 1);
  List.Delete(Index);
  if List.Count = 0 then
    Outer.Delete(At);
end;

{ An item becomes one of the item before it. }
procedure TMdEditor.SinkItem(Item: TMdNode);
var
  List, Before, Inner: TMdNode;
  Index: Integer;
begin
  List := Item.Parent;
  Index := List.IndexOf(Item);
  if Index = 0 then
    Exit;
  Before := List[Index - 1];
  Inner := Before[Before.Count - 1];
  if Inner.Kind <> List.Kind then
  begin
    Inner := TMdNode.Create(List.Kind);
    Inner.Loose := List.Loose;
    Before.Add(Inner);
  end;
  Inner.Add(List.Extract(Index));
end;

{ Text }

{ What a text looks like that is typed at a place }
function TMdEditor.SpanLookAt(Node: TMdNode; Offset: Integer): TMdSpan;
const
  { They end where their text ends. }
  Closed = [mmHighlight, mmRedact, mmWiki];
var
  Before, Behind: TMdSpans;
  HasBefore, HasBehind: Boolean;
begin
  Result := TextSpan('');
  Before := SliceSpans(Node.Spans, Max(0, Offset - 1), Offset);
  if (Before = nil) and (Offset > 0) then
    Before := SliceSpans(Node.Spans, 0, Offset);
  Behind := SliceSpans(Node.Spans, Offset, MaxInt);
  HasBefore := (Length(Before) > 0) and (Before[High(Before)].Kind = skText);
  HasBehind := (Length(Behind) > 0) and (Behind[0].Kind = skText);
  if HasBefore then
    Result := Before[High(Before)]
  else if HasBehind and (Offset = 0) then
    Result := Behind[0];
  Result.Text := '';
  if not (HasBefore and HasBehind) or not SameLook(Before[High(Before)], Behind[0]) then
  begin
    if not (HasBefore and HasBehind and
      (Closed * Result.Marks <= Behind[0].Marks)) then
      Result.Marks := Result.Marks - Closed;
    if not (HasBefore and HasBehind and SameLink(Before[High(Before)], Behind[0])) then
      Result.IsLink := False;
  end;
  if FHasTyping then
    Result.Marks := FTyping;
end;

procedure TMdEditor.InsertText(const Text: string);
var
  Node, Next: TMdNode;
  Span: TMdSpan;
  Added: TMdSpans;
  At: Integer;
begin
  if Text = '' then
    Exit;
  BeginStep(not HasSelection);
  try
    if HasSelection then
      DeleteSelection;
    Node := Leaves[FCaret.Leaf];
    At := FCaret.Offset;
    if Node.Kind = nkRule then
    begin
      Next := TMdNode.Create(nkParagraph);
      Node.Parent.Insert(Node.Index + 1, Next);
      Node := Next;
      At := 0;
    end;
    if Node.Kind in PlainKinds then
      System.Insert(Text, Node.Text, At + 1)
    else
    begin
      Span := SpanLookAt(Node, At);
      Span.Text := Text;
      Added := nil;
      AddSpan(Added, Span);
      Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, At), Added),
        SliceSpans(Node.Spans, At, MaxInt));
    end;
    if IndexOfLeaf(Node) < 0 then
      SetCaretAt(Node, Length(Text))
    else
    begin
      FCaret := MdPlace(IndexOfLeaf(Node), At + Length(Text));
      FAnchor := FCaret;
    end;
    FHasTyping := False;
  finally
    EndStep;
  end;
  ApplyRules(Text);
end;

{ Signs of Markdown that are typed become what they mean. This is a step of its own, so that
  undoing it brings the signs back. }
procedure TMdEditor.ApplyRules(const Typed: string);
var
  Node: TMdNode;
begin
  Node := Leaves[FCaret.Leaf];
  if not (Node.Kind in SpanKinds) or (Typed = '') then
    Exit;
  if mmCode in SpanLookAt(Node, FCaret.Offset).Marks then
    Exit;
  case Typed[Length(Typed)] of
    ' ', '-':
      if Node.Kind = nkParagraph then
        ApplyBlockRule;
    '*':
      if not ApplyMarkRule('**', mmBold) then
        ApplyMarkRule('*', mmItalic);
    '_':
      if not ApplyMarkRule('__', mmBold) then
        ApplyMarkRule('_', mmItalic);
    '`': ApplyMarkRule('`', mmCode);
    '~': ApplyMarkRule('~~', mmStrike);
    '=': ApplyMarkRule('==', mmHighlight);
    ']': ApplyThingRule('[');
    '$': ApplyThingRule('$');
  end;
end;

procedure TMdEditor.ApplyBlockRule;
var
  Node, Item: TMdNode;
  Mark: string;
  Number, I: Integer;
  Kind: TMdKind;

  procedure Take;
  begin
    BeginStep;
    Node.Spans := SliceSpans(Node.Spans, FCaret.Offset, MaxInt);
    FCaret.Offset := 0;
    FAnchor := FCaret;
  end;

begin
  Node := Leaves[FCaret.Leaf];
  Mark := Copy(Plain(FCaret.Leaf), 1, FCaret.Offset);
  if Mark = '---' then
  begin
    if (Node.Parent.Kind <> nkItem) and (LengthOf(Node) = 3) then
    begin
      Take;
      InsertRule;
      EndStep;
    end;
    Exit;
  end;
  if (Mark = '') or (Mark[Length(Mark)] <> ' ') then
    Exit;
  SetLength(Mark, Length(Mark) - 1);
  if (Length(Mark) in [1..6]) and (Mark = StringOfChar('#', Length(Mark))) then
  begin
    I := Length(Mark);
    Take;
    Node.Kind := nkHeading;
    Node.Level := I;
    EndStep;
    Exit;
  end;
  if Mark = '>' then
  begin
    Take;
    ToggleQuote;
    EndStep;
    Exit;
  end;
  Item := Around(Node, [nkItem]);
  Kind := nkDocument;
  if (Mark = '-') or (Mark = '*') or (Mark = '+') then
    Kind := nkBullets
  else if (Mark = '[ ]') or (Mark = '[]') or (LowerCase(Mark) = '[x]') then
    Kind := nkTasks
  else if (Length(Mark) > 1) and (Mark[Length(Mark)] in ['.', ')']) then
  begin
    Number := StrToIntDef(Copy(Mark, 1, Length(Mark) - 1), -1);
    if (Number >= 0) and (Number < 1000) then
      Kind := nkNumbers;
  end;
  if (Kind = nkDocument) or ((Node.Parent.Kind = nkItem) and (Node.Index = 0)) then
    Exit;
  Take;
  WrapInList(Kind);
  Item := Around(Leaves[FCaret.Leaf], [nkItem]);
  if (Kind = nkNumbers) and (Item.Parent.Count = 1) then
    Item.Parent.Start := Number;
  if Kind = nkTasks then
    Item.Checked := LowerCase(Mark) = '[x]';
  EndStep;
end;

{ **text** and the like, when its last sign was typed }
function TMdEditor.ApplyMarkRule(const Sign: string; Mark: TMdMark): Boolean;
var
  Text: string;
  First, Last, I: Integer;
  Node: TMdNode;
  Inner: TMdSpans;
begin
  Result := False;
  Node := Leaves[FCaret.Leaf];
  Text := Copy(Plain(FCaret.Leaf), 1, FCaret.Offset);
  Last := Length(Text) - Length(Sign);
  if (Last < 1) or (Copy(Text, Last + 1, MaxInt) <> Sign) or (Text[Last] in [' ', Sign[1]]) then
    Exit;
  First := RPosEx(Sign, Text, Last);
  if (First = 0) or (First + Length(Sign) > Last) or (Text[First + Length(Sign)] = ' ') then
    Exit;
  { The sign begins a word. }
  if (First > 1) and (IsWordCode(CodeBefore(Text, First)) or (Text[First - 1] = Sign[1])) then
    Exit;
  BeginStep;
  Inner := SliceSpans(Node.Spans, First + Length(Sign) - 1, Last);
  for I := 0 to High(Inner) do
    Include(Inner[I].Marks, Mark);
  First := First - 1;
  Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, First), Inner),
    SliceSpans(Node.Spans, Length(Text), MaxInt));
  FCaret.Offset := Last - Length(Sign);
  FAnchor := FCaret;
  EndStep;
  FHasTyping := True;
  FTyping := SpanLookAt(Node, FCaret.Offset).Marks - [Mark];
  Result := True;
end;

{ [[note]], [^1] and $x$, when the last sign was typed }
procedure TMdEditor.ApplyThingRule(Opener: Char);
var
  Text: string;
  First: Integer;
  Spans: TMdSpans;
  Node: TMdNode;
begin
  Node := Leaves[FCaret.Leaf];
  Text := Copy(Plain(FCaret.Leaf), 1, FCaret.Offset);
  First := RPosEx(Opener, Text, Length(Text) - 1);
  if First = 0 then
    Exit;
  if (Opener = '[') and (First > 1) and (Text[First - 1] = '[') then
    Dec(First);
  if (Opener = '[') and (First > 1) and (Text[First - 1] = '!') then
    Dec(First);
  Spans := ParseSpans(Copy(Text, First, MaxInt));
  if (Length(Spans) <> 1) or ((Spans[0].Kind = skText) and not (mmWiki in Spans[0].Marks)) then
    Exit;
  BeginStep;
  Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, First - 1), Spans),
    SliceSpans(Node.Spans, Length(Text), MaxInt));
  FCaret.Offset := First - 1 + SpanLength(Spans[0]);
  FAnchor := FCaret;
  EndStep;
end;

procedure TMdEditor.Split;
var
  Node, Item, Rest, List: TMdNode;
  At, Index, Count: Integer;
begin
  BeginStep;
  try
    if HasSelection then
      DeleteSelection;
    Node := Leaves[FCaret.Leaf];
    At := FCaret.Offset;
    if Node.Kind = nkCell then
    begin
      InsertBreak;
      Exit;
    end;
    if (Node.Kind = nkParagraph) and StartsStr('```', PlainText(Node)) and
      (At = LengthOf(Node)) and (Pos('`', PlainText(Node), 4) = 0) then
    begin
      Node.Name := Trim(Copy(PlainText(Node), 4, MaxInt));
      Node.Kind := nkCode;
      Node.Spans := nil;
      SetCaretAt(Node, 0);
      Exit;
    end;
    if Node.Kind in PlainKinds then
    begin
      { Enter in an empty last line leaves the code. }
      if (At = Length(Node.Text)) and (At > 0) and (Node.Text[At] = #10) then
      begin
        SetLength(Node.Text, At - 1);
        Rest := TMdNode.Create(nkParagraph);
        Node.Parent.Insert(Node.Index + 1, Rest);
        SetCaretAt(Rest, 0);
        Exit;
      end;
      { The new line begins below the old one. }
      Index := At;
      while (Index > 0) and (Node.Text[Index] <> #10) do
        Dec(Index);
      Count := 0;
      while (Index + Count < At) and (Node.Text[Index + Count + 1] in [' ', #9]) do
        Inc(Count);
      InsertText(#10 + Copy(Node.Text, Index + 1, Count));
      Exit;
    end;
    Item := Node.Parent;
    if (LengthOf(Node) = 0) and (Node.Kind <> nkRule) then
      if (Item.Kind = nkItem) and (Item.Count = 1) then
      begin
        LiftItem(Item);
        SetCaretAt(Node, 0);
        Exit;
      end
      else if (Item.Kind in [nkQuote, nkFootnote]) and (Item.Count > 1) and
        (Node.Index = Item.Count - 1) then
      begin
        LiftFrom(Item, Node);
        SetCaretAt(Node, 0);
        Exit;
      end;
    Rest := TMdNode.Create(nkParagraph);
    if (Node.Kind = nkHeading) and (At < LengthOf(Node)) then
    begin
      Rest.Kind := nkHeading;
      Rest.Level := Node.Level;
      { At the start the new line above is text. }
      if At = 0 then
        Node.Kind := nkParagraph;
    end;
    if Node.Kind <> nkRule then
    begin
      Rest.Spans := SliceSpans(Node.Spans, At, MaxInt);
      Node.Spans := SliceSpans(Node.Spans, 0, At);
    end;
    if (Item.Kind = nkItem) and (Node.Index = 0) then
    begin
      { The new item gets everything that stood below the caret. }
      List := TMdNode.Create(nkItem);
      List.Add(Rest);
      MoveNodes(Item, 1, Item.Count - 1, List, 1);
      Item.Parent.Insert(Item.Index + 1, List);
    end
    else
      Node.Parent.Insert(Node.Index + 1, Rest);
    SetCaretAt(Rest, 0);
  finally
    EndStep;
  end;
end;

procedure TMdEditor.InsertBreak;
begin
  BeginStep;
  DeleteSelection;
  case Leaves[FCaret.Leaf].Kind of
    nkCode, nkMath, nkHtml: InsertText(#10);
    nkRule: Split;
  else
    InsertSpan(ThingSpan(skBreak));
  end;
  EndStep;
end;

{ Puts a thing at the caret, which stands behind it afterwards }
procedure TMdEditor.InsertSpan(const Span: TMdSpan);
var
  Node: TMdNode;
begin
  Node := Leaves[FCaret.Leaf];
  if not (Node.Kind in SpanKinds) then
    Exit;
  Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, FCaret.Offset), [Span]),
    SliceSpans(Node.Spans, FCaret.Offset, MaxInt));
  Inc(FCaret.Offset, SpanLength(Span));
  FAnchor := FCaret;
end;

procedure TMdEditor.DeleteSelection;
var
  First, Last: TMdPlace;
begin
  if not HasSelection then
    Exit;
  BeginStep;
  try
    GetSelection(First, Last);
    CutRange(First, Last);
  finally
    EndStep;
  end;
end;

procedure TMdEditor.DeleteBackward(WholeWord: Boolean);
var
  Node, Before, Item: TMdNode;
  Place: TMdPlace;
begin
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  Node := Leaves[FCaret.Leaf];
  if FCaret.Offset > 0 then
  begin
    if WholeWord then
      Place := WordPlace(FCaret, False)
    else
      Place := PreviousPlace(FCaret);
    BeginStep(True);
    CutRange(Place, FCaret);
    EndStep;
    Exit;
  end;
  if Node.Kind = nkCell then
    Exit;
  Item := Node.Parent;
  if (Node.Kind = nkHeading) or ((Node.Kind in PlainKinds) and (Node.Text = '')) then
  begin
    BeginStep;
    Node.Kind := nkParagraph;
    EndStep;
    Exit;
  end;
  if (Node.Index = 0) and (Item.Kind in [nkItem, nkQuote]) then
  begin
    BeginStep;
    if Item.Kind = nkItem then
      LiftItem(Item)
    else
      LiftFrom(Item, Node);
    SetCaretAt(Node, 0);
    EndStep;
    Exit;
  end;
  if (FCaret.Leaf = 0) or ((Node.Index = 0) and (Item.Kind = nkFootnote)) then
  begin
    if (LengthOf(Node) = 0) and (Item.Kind = nkFootnote) and (Item.Count = 1) then
    begin
      BeginStep;
      Before := Item;
      if FCaret.Leaf > 0 then
        Before := Leaves[FCaret.Leaf - 1];
      RemoveNode(Node);
      SetCaretAt(Before, MaxInt);
      EndStep;
    end;
    Exit;
  end;
  Before := Leaves[FCaret.Leaf - 1];
  BeginStep;
  try
    Place.Offset := LengthOf(Before);
    if Before.Kind = nkRule then
    begin
      RemoveNode(Before);
      SetCaretAt(Node, 0);
      Exit;
    end;
    if (Before.Kind in [nkParagraph, nkHeading]) and (Node.Kind = nkParagraph) then
    begin
      { An empty line takes the look of the one below it. }
      if (Place.Offset = 0) and (Before.Parent = Node.Parent) then
      begin
        RemoveNode(Before);
        SetCaretAt(Node, 0);
        Exit;
      end;
      JoinLeaves(Before, Node);
    end
    else if LengthOf(Node) = 0 then
      RemoveNode(Node);
    SetCaretAt(Before, Place.Offset);
  finally
    EndStep;
  end;
end;

procedure TMdEditor.DeleteForward(WholeWord: Boolean);
var
  Node, Next: TMdNode;
  Place: TMdPlace;
begin
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  Node := Leaves[FCaret.Leaf];
  if FCaret.Offset < LengthOf(Node) then
  begin
    if WholeWord then
      Place := WordPlace(FCaret, True)
    else
      Place := NextPlace(FCaret);
    BeginStep;
    CutRange(FCaret, Place);
    EndStep;
    Exit;
  end;
  if Node.Kind = nkRule then
  begin
    BeginStep;
    Next := Node;
    if FCaret.Leaf < LeafCount - 1 then
      Next := Leaves[FCaret.Leaf + 1]
    else if FCaret.Leaf > 0 then
      Next := Leaves[FCaret.Leaf - 1];
    RemoveNode(Node);
    SetCaretAt(Next, 0);
    EndStep;
    Exit;
  end;
  if (Node.Kind = nkCell) or (FCaret.Leaf = LeafCount - 1) then
    Exit;
  Next := Leaves[FCaret.Leaf + 1];
  if Next.Kind = nkCell then
    Exit;
  Place.Offset := FCaret.Offset;
  BeginStep;
  try
    if Next.Kind = nkRule then
      RemoveNode(Next)
    else if (LengthOf(Node) = 0) and (Node.Parent = Next.Parent) then
    begin
      RemoveNode(Node);
      Node := Next;
    end
    else if (Node.Kind in [nkParagraph, nkHeading]) and (Next.Kind in [nkParagraph, nkHeading]) then
      JoinLeaves(Node, Next)
    else if LengthOf(Next) = 0 then
      RemoveNode(Next);
    SetCaretAt(Node, Place.Offset);
  finally
    EndStep;
  end;
end;

function TMdEditor.Indent: Boolean;
var
  Node, Item: TMdNode;
  First, Last: TMdPlace;
  A, C: TMdNode;
  I: Integer;
  Row: TMdNode;
begin
  Node := Leaves[FCaret.Leaf];
  Result := True;
  if Node.Kind = nkCell then
  begin
    { The next cell, and a new row behind the last one }
    Row := Node.Parent;
    if (Node.Index = Row.Count - 1) and (Row.Index = Row.Parent.Count - 1) then
    begin
      AddRow(True);
      Row := Around(Leaves[FCaret.Leaf], [nkRow]);
      MoveTo(MdPlace(IndexOfLeaf(Row[0]), 0));
      Exit;
    end;
    I := FCaret.Leaf + 1;
    Select(MdPlace(I, 0), MdPlace(I, LeafLength(I)));
    Exit;
  end;
  if Node.Kind in PlainKinds then
  begin
    InsertText('  ');
    Exit;
  end;
  Item := Around(Node, [nkItem]);
  Result := (Item <> nil) and (Item.Index > 0);
  if not Result then
  begin
    { Tab does not leave a list. }
    Result := Item <> nil;
    Exit;
  end;
  GetSelection(First, Last);
  A := Leaves[FAnchor.Leaf];
  C := Leaves[FCaret.Leaf];
  BeginStep;
  { All selected items of this list go together. }
  Item := Around(Leaves[First.Leaf], [nkItem]);
  I := Last.Leaf;
  while (Item <> nil) and (Item.Index > 0) do
  begin
    Row := nil;
    if Item.Index < Item.Parent.Count - 1 then
      Row := Item.Parent[Item.Index + 1];
    SinkItem(Item);
    if (Row = nil) or (IndexOfLeaf(FirstLeaf(Row)) > I) then
      Break;
    Item := Row;
  end;
  CollectLeaves;
  FAnchor.Leaf := IndexOfLeaf(A);
  FCaret.Leaf := IndexOfLeaf(C);
  EndStep;
end;

function TMdEditor.Outdent: Boolean;
var
  Node, Item, A, C, List: TMdNode;
  First, Last: TMdPlace;
  I: Integer;
  Items: TList;
begin
  Node := Leaves[FCaret.Leaf];
  Result := True;
  if Node.Kind = nkCell then
  begin
    if (FCaret.Leaf > 0) and (Leaves[FCaret.Leaf - 1].Kind = nkCell) then
      Select(MdPlace(FCaret.Leaf - 1, 0), MdPlace(FCaret.Leaf - 1, LeafLength(FCaret.Leaf - 1)));
    Exit;
  end;
  if Node.Kind in PlainKinds then
  begin
    I := FCaret.Offset;
    while (I > 0) and (Node.Text[I] <> #10) do
      Dec(I);
    Last := MdPlace(FCaret.Leaf, I);
    while (Last.Offset - I < 2) and (Last.Offset < Length(Node.Text)) and
      (Node.Text[Last.Offset + 1] = ' ') do
      Inc(Last.Offset);
    if Last.Offset > I then
    begin
      BeginStep;
      First := FCaret;
      CutRange(MdPlace(FCaret.Leaf, I), Last);
      SetCaretAt(Node, Max(I, First.Offset - (Last.Offset - I)));
      EndStep;
    end;
    Exit;
  end;
  Item := Around(Node, [nkItem]);
  Result := Item <> nil;
  if not Result then
    Exit;
  GetSelection(First, Last);
  A := Leaves[FAnchor.Leaf];
  C := Leaves[FCaret.Leaf];
  Items := TList.Create;
  BeginStep;
  try
    Item := Around(Leaves[First.Leaf], [nkItem]);
    if Item <> nil then
    begin
      List := Item.Parent;
      for I := Item.Index to List.Count - 1 do
        if IndexOfLeaf(FirstLeaf(List[I])) <= Last.Leaf then
          Items.Add(List[I]);
      for I := Items.Count - 1 downto 0 do
        LiftItem(TMdNode(Items[I]));
    end;
    CollectLeaves;
    FAnchor.Leaf := Max(0, IndexOfLeaf(A));
    FCaret.Leaf := Max(0, IndexOfLeaf(C));
  finally
    EndStep;
    Items.Free;
  end;
end;

{ Looks }

function TMdEditor.HasMark(Mark: TMdMark): Boolean;
var
  First, Last: TMdPlace;
  I, J, Till: Integer;
  Spans: TMdSpans;
  Found: Boolean;
begin
  if not HasSelection then
    Exit((Leaves[FCaret.Leaf].Kind in SpanKinds) and
      (Mark in SpanLookAt(Leaves[FCaret.Leaf], FCaret.Offset).Marks));
  GetSelection(First, Last);
  Found := False;
  for I := First.Leaf to Last.Leaf do
    if Leaves[I].Kind in SpanKinds then
    begin
      Till := LeafLength(I);
      if I = Last.Leaf then
        Till := Last.Offset;
      Spans := SliceSpans(Leaves[I].Spans, First.Offset * Ord(I = First.Leaf), Till);
      for J := 0 to High(Spans) do
        if Spans[J].Kind = skText then
        begin
          Found := True;
          if not (Mark in Spans[J].Marks) then
            Exit(False);
        end;
    end;
  Result := Found;
end;

procedure TMdEditor.ToggleMark(Mark: TMdMark);
var
  First, Last: TMdPlace;
  I, J, From, Till: Integer;
  Inner: TMdSpans;
  Node: TMdNode;
  Remove: Boolean;
begin
  Remove := HasMark(Mark);
  if not HasSelection then
  begin
    if not (Leaves[FCaret.Leaf].Kind in SpanKinds) then
      Exit;
    FTyping := SpanLookAt(Leaves[FCaret.Leaf], FCaret.Offset).Marks;
    FHasTyping := True;
    if Remove then
      Exclude(FTyping, Mark)
    else
      Include(FTyping, Mark);
    Edited;
    Exit;
  end;
  GetSelection(First, Last);
  BeginStep;
  for I := First.Leaf to Last.Leaf do
  begin
    Node := Leaves[I];
    if not (Node.Kind in SpanKinds) then
      Continue;
    From := 0;
    if I = First.Leaf then
      From := First.Offset;
    Till := LengthOf(Node);
    if I = Last.Leaf then
      Till := Last.Offset;
    Inner := SliceSpans(Node.Spans, From, Till);
    for J := 0 to High(Inner) do
      if Remove then
        Exclude(Inner[J].Marks, Mark)
      else
      begin
        Include(Inner[J].Marks, Mark);
        if Mark = mmRedact then
          Inner[J].Reason := 'private';
      end;
    Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, From), Inner),
      SliceSpans(Node.Spans, Till, MaxInt));
  end;
  EndStep;
end;

procedure TMdEditor.ClearMarks;
var
  Mark: TMdMark;
begin
  if not HasSelection then
    Exit;
  BeginStep;
  for Mark := mmBold to mmHighlight do
  begin
    if not HasMark(Mark) then
      ToggleMark(Mark);
    ToggleMark(Mark);
  end;
  EndStep;
end;

function TMdEditor.CurrentLink: string;
var
  First, Last: TMdPlace;
  Spans: TMdSpans;
  I: Integer;
begin
  Result := '';
  GetSelection(First, Last);
  if not (Leaves[First.Leaf].Kind in SpanKinds) then
    Exit;
  if HasSelection then
  begin
    if Last.Leaf > First.Leaf then
      Last.Offset := MaxInt;
    Spans := SliceSpans(Leaves[First.Leaf].Spans, First.Offset, Last.Offset);
  end
  else
    Spans := SliceSpans(Leaves[First.Leaf].Spans, Max(0, First.Offset - 1), First.Offset + 1);
  for I := 0 to High(Spans) do
    if Spans[I].IsLink then
      Exit(Spans[I].Link);
end;

procedure TMdEditor.SetLink(const Address: string);
var
  First, Last: TMdPlace;
  I, J, From, Till, At: Integer;
  Inner: TMdSpans;
  Node: TMdNode;
  Span: TMdSpan;
begin
  GetSelection(First, Last);
  Node := Leaves[First.Leaf];
  BeginStep;
  try
    if not HasSelection and (Node.Kind in SpanKinds) then
    begin
      { The whole link at the caret }
      At := 0;
      for I := 0 to High(Node.Spans) do
      begin
        if Node.Spans[I].IsLink and (Node.Spans[I].Link = CurrentLink) and
          (First.Offset >= At) and (First.Offset <= At + SpanLength(Node.Spans[I])) then
        begin
          First.Offset := At;
          Last.Offset := At + SpanLength(Node.Spans[I]);
          Break;
        end;
        Inc(At, SpanLength(Node.Spans[I]));
      end;
      if First.Offset = Last.Offset then
      begin
        { Without a text the address is the text. }
        if Address = '' then
          Exit;
        Span := TextSpan(Address);
        Span.IsLink := True;
        Span.Link := Address;
        Inner := nil;
        AddSpan(Inner, Span);
        Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, First.Offset), Inner),
          SliceSpans(Node.Spans, First.Offset, MaxInt));
        Inc(FCaret.Offset, Length(Address));
        FAnchor := FCaret;
        Exit;
      end;
    end;
    for I := First.Leaf to Last.Leaf do
    begin
      Node := Leaves[I];
      if not (Node.Kind in SpanKinds) then
        Continue;
      From := 0;
      if I = First.Leaf then
        From := First.Offset;
      Till := LengthOf(Node);
      if I = Last.Leaf then
        Till := Last.Offset;
      Inner := SliceSpans(Node.Spans, From, Till);
      for J := 0 to High(Inner) do
      begin
        Inner[J].IsLink := Address <> '';
        Inner[J].Link := Address;
      end;
      Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, From), Inner),
        SliceSpans(Node.Spans, Till, MaxInt));
    end;
  finally
    EndStep;
  end;
end;

function TMdEditor.HeadingLevel: Integer;
var
  First, Last: TMdPlace;
  I, Level: Integer;
begin
  GetSelection(First, Last);
  Result := -2;
  for I := First.Leaf to Last.Leaf do
  begin
    Level := -1;
    if Leaves[I].Kind = nkHeading then
      Level := Leaves[I].Level
    else if Leaves[I].Kind = nkParagraph then
      Level := 0;
    if Result = -2 then
      Result := Level
    else if Result <> Level then
      Exit(-1);
  end;
end;

procedure TMdEditor.SetHeading(Level: Integer);
var
  First, Last: TMdPlace;
  I: Integer;
  Node: TMdNode;
begin
  GetSelection(First, Last);
  BeginStep;
  for I := First.Leaf to Last.Leaf do
  begin
    Node := Leaves[I];
    if Node.Kind = nkCode then
    begin
      Node.Spans := nil;
      AddSpan(Node.Spans, TextSpan(Node.Text));
      Node.Spans := Merged(Node.Spans);
      Node.Text := '';
      Node.Name := '';
      Node.Kind := nkParagraph;
    end;
    if not (Node.Kind in [nkParagraph, nkHeading]) then
      Continue;
    if Level = 0 then
      Node.Kind := nkParagraph
    else
    begin
      Node.Kind := nkHeading;
      Node.Level := Level;
    end;
  end;
  EndStep;
end;

function TMdEditor.IsInside(Kind: TMdKind): Boolean;
var
  Node: TMdNode;
begin
  Node := Leaves[FCaret.Leaf];
  if Kind in ListKinds then
  begin
    Node := Around(Node, ListKinds);
    Result := (Node <> nil) and (Node.Kind = Kind);
  end
  else
    Result := Around(Node, [Kind]) <> nil;
end;

{ The blocks after each other in one parent that hold everything selected }
procedure TMdEditor.SelectedBlocks(out Parent: TMdNode; out First, Last: Integer);
var
  A, B: TMdPlace;
  FirstNode, LastNode, Node: TMdNode;

  function HasInside(Outer, Inner: TMdNode): Boolean;
  begin
    while (Inner <> nil) and (Inner <> Outer) do
      Inner := Inner.Parent;
    Result := Inner = Outer;
  end;

begin
  GetSelection(A, B);
  FirstNode := Leaves[A.Leaf];
  LastNode := Leaves[B.Leaf];
  Parent := FirstNode.Parent;
  while not HasInside(Parent, LastNode) or (Parent.Kind in [nkRow, nkTable] + ListKinds) do
    Parent := Parent.Parent;
  Node := FirstNode;
  while Node.Parent <> Parent do
    Node := Node.Parent;
  First := Parent.IndexOf(Node);
  Node := LastNode;
  while Node.Parent <> Parent do
    Node := Node.Parent;
  Last := Parent.IndexOf(Node);
  { Notes stay at the end of the document. }
  while (Last > First) and (Parent[Last].Kind = nkFootnote) do
    Dec(Last);
end;

{ The selected blocks become the items of a list. }
procedure TMdEditor.WrapInList(Kind: TMdKind);
var
  Parent, List, Item, A, C, Child: TMdNode;
  First, Last, I: Integer;
begin
  A := Leaves[FAnchor.Leaf];
  C := Leaves[FCaret.Leaf];
  BeginStep;
  SelectedBlocks(Parent, First, Last);
  { Blocks are taken from the place behind the new list. }
  List := TMdNode.Create(Kind);
  Parent.Insert(First, List);
  for I := First to Last do
  begin
    Child := Parent.Extract(First + 1);
    if Child.Kind in ListKinds then
    begin
      MoveNodes(Child, 0, Child.Count, List, List.Count);
      Child.Free;
      Continue;
    end;
    if Child.Kind = nkHeading then
      Child.Kind := nkParagraph;
    Item := List.Add(TMdNode.Create(nkItem));
    Item.Add(Child);
  end;
  { It goes on with a list of the same kind before it. }
  if (First > 0) and (Parent[First - 1].Kind = Kind) and not HasSelection then
  begin
    MoveNodes(List, 0, List.Count, Parent[First - 1], Parent[First - 1].Count);
    Parent.Delete(First);
  end;
  CollectLeaves;
  FAnchor.Leaf := Max(0, IndexOfLeaf(A));
  FCaret.Leaf := Max(0, IndexOfLeaf(C));
  EndStep;
end;

procedure TMdEditor.ToggleList(Kind: TMdKind);
var
  Node, Item, A, C: TMdNode;
  I: Integer;
  From, Till: TMdPlace;
  Selected: TList;
begin
  A := Leaves[FAnchor.Leaf];
  C := Leaves[FCaret.Leaf];
  Node := Around(C, ListKinds);
  BeginStep;
  try
    if (Node <> nil) and (Around(A, ListKinds) <> nil) then
    begin
      if Node.Kind = Kind then
      begin
        { Out of the list, over all levels }
        GetSelection(From, Till);
        Selected := TList.Create;
        try
          for I := From.Leaf to Till.Leaf do
            Selected.Add(Leaves[I]);
          for I := 0 to Selected.Count - 1 do
            repeat
              Item := Around(TMdNode(Selected[I]), [nkItem]);
              if (Item = nil) or (Item.Parent.Kind <> Kind) then
                Break;
              LiftItem(Item);
            until False;
        finally
          Selected.Free;
        end;
        CollectLeaves;
        FAnchor.Leaf := Max(0, IndexOfLeaf(A));
        FCaret.Leaf := Max(0, IndexOfLeaf(C));
      end
      else
      begin
        Node.Kind := Kind;
        Node.Start := 1;
      end;
      Exit;
    end;
    WrapInList(Kind);
  finally
    EndStep;
  end;
end;

procedure TMdEditor.ToggleQuote;
var
  Quote, Parent, A, C: TMdNode;
  First, Last, I: Integer;
begin
  A := Leaves[FAnchor.Leaf];
  C := Leaves[FCaret.Leaf];
  BeginStep;
  Quote := Around(C, [nkQuote]);
  if Quote <> nil then
  begin
    Parent := Quote.Parent;
    First := Quote.Index;
    MoveNodes(Quote, 0, Quote.Count, Parent, First + 1);
    Parent.Delete(First);
  end
  else
  begin
    SelectedBlocks(Parent, First, Last);
    Quote := TMdNode.Create(nkQuote);
    for I := First to Last do
      Quote.Add(Parent.Extract(First));
    Parent.Insert(First, Quote);
  end;
  CollectLeaves;
  FAnchor.Leaf := Max(0, IndexOfLeaf(A));
  FCaret.Leaf := Max(0, IndexOfLeaf(C));
  EndStep;
end;

procedure TMdEditor.ToggleCode;
var
  Parent, Code: TMdNode;
  First, Last, I: Integer;
  Text: string;
begin
  if Leaves[FCaret.Leaf].Kind = nkCode then
  begin
    SetHeading(0);
    Exit;
  end;
  if Leaves[FCaret.Leaf].Kind = nkCell then
    Exit;
  BeginStep;
  SelectedBlocks(Parent, First, Last);
  Text := '';
  for I := First to Last do
  begin
    if I > First then
      Text := Text + #10;
    Text := Text + WordsOfNode(Parent[First]);
    Parent.Delete(First);
  end;
  Code := TMdNode.Create(nkCode);
  Code.Text := Text;
  Parent.Insert(First, Code);
  SetCaretAt(Code, MaxInt);
  EndStep;
end;

procedure TMdEditor.SetCodeLanguage(Leaf: Integer; const Language: string);
begin
  if (Leaves[Leaf].Kind <> nkCode) or (Leaves[Leaf].Name = Language) then
    Exit;
  Select(MdPlace(Leaf, FCaret.Offset), MdPlace(Leaf, FCaret.Offset));
  BeginStep;
  Leaves[Leaf].Name := Trim(Language);
  EndStep;
end;

procedure TMdEditor.ToggleTask(Leaf: Integer);
var
  Item: TMdNode;
  Old: TMdPlace;
begin
  Item := Around(Leaves[Leaf], [nkItem]);
  if (Item = nil) or (Item.Parent.Kind <> nkTasks) then
    Exit;
  Old := FCaret;
  FCaret := MdPlace(Leaf, 0);
  FAnchor := FCaret;
  BeginStep;
  Item.Checked := not Item.Checked;
  FCaret := Old;
  FAnchor := Old;
  EndStep;
end;

procedure TMdEditor.MoveBlock(Down: Boolean);
var
  Parent, A, C, Node: TMdNode;
  First, Last: Integer;
begin
  A := Leaves[FAnchor.Leaf];
  C := Leaves[FCaret.Leaf];
  if C.Kind = nkCell then
    Exit;
  SelectedBlocks(Parent, First, Last);
  { An item moves in its list. }
  if (Parent.Kind = nkItem) and (First = 0) then
  begin
    First := Parent.Index;
    Last := First;
    Parent := Parent.Parent;
  end;
  if (Down and (Last = Parent.Count - 1)) or (not Down and (First = 0)) then
    Exit;
  BeginStep;
  if Down then
  begin
    Node := Parent.Extract(Last + 1);
    Parent.Insert(First, Node);
  end
  else
  begin
    Node := Parent.Extract(First - 1);
    Parent.Insert(Last, Node);
  end;
  CollectLeaves;
  FAnchor.Leaf := IndexOfLeaf(A);
  FCaret.Leaf := IndexOfLeaf(C);
  EndStep;
end;

procedure TMdEditor.AddLineAtEnd;
var
  Line: TMdNode;
begin
  if Root[Root.Count - 1].Kind in [nkParagraph, nkHeading] then
  begin
    MoveTo(LastPlace);
    Exit;
  end;
  MoveTo(LastPlace);
  BeginStep;
  Line := Root.Add(TMdNode.Create(nkParagraph));
  SetCaretAt(Line, 0);
  EndStep;
end;

{ Things }

{ Puts blocks at the caret. A text before and behind it stays in paragraphs of its own. The blocks
  are the children of the given node, which is freed. }
procedure TMdEditor.ReplaceBlocks(Leaf: TMdNode; Blocks: TMdNode);
var
  Parent, Rest, Last: TMdNode;
  At, Offset: Integer;
begin
  Offset := FCaret.Offset;
  { No block fits into a cell. }
  while Leaf.Kind in [nkCell, nkRow] do
    Leaf := Leaf.Parent;
  Parent := Leaf.Parent;
  At := Leaf.Index + 1;
  Rest := nil;
  if Leaf.Kind in [nkParagraph, nkHeading] then
  begin
    if Offset < LengthOf(Leaf) then
    begin
      Rest := Leaf.CloneShallow;
      Rest.Spans := SliceSpans(Leaf.Spans, Offset, MaxInt);
      Leaf.Spans := SliceSpans(Leaf.Spans, 0, Offset);
    end;
    if Length(Leaf.Spans) = 0 then
    begin
      Dec(At);
      Parent.Delete(At);
    end;
  end;
  Offset := Blocks.Count;
  MoveNodes(Blocks, 0, Offset, Parent, At);
  Blocks.Free;
  Inc(At, Offset);
  if Rest <> nil then
    Parent.Insert(At, Rest);
  Last := Parent[At - 1];
  { Behind a rule or a table the caret needs a line. }
  if (Last.Kind in [nkRule, nkTable, nkMath, nkHtml]) then
  begin
    if (At > Parent.Count - 1) or not (Parent[At].Kind in [nkParagraph, nkHeading]) then
      Parent.Insert(At, TMdNode.Create(nkParagraph));
    SetCaretAt(FirstLeaf(Parent[At]), 0);
    Exit;
  end;
  CollectLeaves;
  while not (Last.Kind in LeafKinds) do
    Last := Last[Last.Count - 1];
  SetCaretAt(Last, MaxInt);
end;

procedure TMdEditor.InsertRule;
var
  Blocks: TMdNode;
begin
  BeginStep;
  DeleteSelection;
  Blocks := TMdNode.Create(nkDocument);
  Blocks.Add(TMdNode.Create(nkRule));
  ReplaceBlocks(Leaves[FCaret.Leaf], Blocks);
  EndStep;
end;

procedure TMdEditor.InsertFormulaBlock(const Latex: string);
var
  Blocks: TMdNode;
begin
  if Trim(Latex) = '' then
    Exit;
  BeginStep;
  DeleteSelection;
  Blocks := TMdNode.Create(nkDocument);
  Blocks.Add(TMdNode.Create(nkMath)).Text := Trim(Latex);
  ReplaceBlocks(Leaves[FCaret.Leaf], Blocks);
  EndStep;
end;

procedure TMdEditor.ReplaceThing(const Place: TMdPlace; const Span: TMdSpan);
var
  Node: TMdNode;
  Added: TMdSpans;
  Old: TMdSpan;
  Size: Integer;
begin
  Node := Leaves[Place.Leaf];
  if not (Node.Kind in SpanKinds) then
    Exit;
  Size := 0;
  if ThingAt(Place, Old) then
    Size := Length(ThingSign);
  Select(Place, Place);
  BeginStep;
  Added := nil;
  AddSpan(Added, Span);
  Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, Place.Offset), Added),
    SliceSpans(Node.Spans, Place.Offset + Size, MaxInt));
  FCaret.Offset := Place.Offset + SpanLength(Span);
  FAnchor := FCaret;
  EndStep;
end;

function TMdEditor.ThingAt(const Place: TMdPlace; out Span: TMdSpan): Boolean;
var
  Spans: TMdSpans;
begin
  Spans := SliceSpans(Leaves[Place.Leaf].Spans, Place.Offset, Place.Offset + 1);
  Result := (Length(Spans) > 0) and (Spans[0].Kind <> skText);
  if Result then
    Span := Spans[0];
end;

procedure TMdEditor.InsertImage(const Source, Text: string);
var
  Span: TMdSpan;
begin
  BeginStep;
  DeleteSelection;
  if not (Leaves[FCaret.Leaf].Kind in SpanKinds) then
    Split;
  Span := ThingSpan(skImage, Text);
  Span.Source := Source;
  InsertSpan(Span);
  EndStep;
end;

procedure TMdEditor.InsertFormula(const Latex: string);
begin
  if Trim(Latex) = '' then
    Exit;
  BeginStep;
  DeleteSelection;
  InsertSpan(ThingSpan(skMath, Trim(Latex)));
  EndStep;
end;

{ A note at the caret, and its text at the end of the document }
procedure TMdEditor.InsertFootnote;
var
  Number, I, J, Old: Integer;
  Note, Node: TMdNode;
  IsFree: Boolean;
begin
  Node := Leaves[FCaret.Leaf];
  if not (Node.Kind in SpanKinds) then
    Exit;
  Number := 0;
  repeat
    Inc(Number);
    IsFree := True;
    for I := 0 to Root.Count - 1 do
      if (Root[I].Kind = nkFootnote) and (Root[I].Name = IntToStr(Number)) then
        IsFree := False;
    for I := 0 to LeafCount - 1 do
      for J := 0 to High(Leaves[I].Spans) do
        if (Leaves[I].Spans[J].Kind = skFootnote) and
          (Leaves[I].Spans[J].Text = IntToStr(Number)) then
          IsFree := False;
  until IsFree;
  Old := FCaret.Offset;
  GetSelection(FAnchor, FCaret);
  Old := FCaret.Offset;
  { The step reaches to the end. }
  FAnchor := FCaret;
  FCaret := LastPlace;
  BeginStep;
  FCaret := FAnchor;
  Node := Leaves[FCaret.Leaf];
  Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, Old),
    [ThingSpan(skFootnote, IntToStr(Number))]), SliceSpans(Node.Spans, Old, MaxInt));
  Note := Root.Add(TMdNode.Create(nkFootnote));
  Note.Name := IntToStr(Number);
  Note.Add(TMdNode.Create(nkParagraph));
  SetCaretAt(Note[0], 0);
  EndStep;
end;

procedure TMdEditor.SetLeafText(Leaf: Integer; const Text: string);
begin
  if not (Leaves[Leaf].Kind in PlainKinds) then
    Exit;
  Select(MdPlace(Leaf, 0), MdPlace(Leaf, 0));
  BeginStep;
  Leaves[Leaf].Text := Text;
  EndStep;
end;

{ Tables }

procedure TMdEditor.InsertTable(Rows, Columns: Integer);
var
  Blocks, Table, Row: TMdNode;
  I, J: Integer;
begin
  BeginStep;
  DeleteSelection;
  Blocks := TMdNode.Create(nkDocument);
  Table := Blocks.Add(TMdNode.Create(nkTable));
  for I := 1 to Rows do
  begin
    Row := Table.Add(TMdNode.Create(nkRow));
    for J := 1 to Columns do
      Row.Add(TMdNode.Create(nkCell)).IsHeader := I = 1;
  end;
  ReplaceBlocks(Leaves[FCaret.Leaf], Blocks);
  SetCaretAt(FirstLeaf(Table), 0);
  EndStep;
end;

procedure TMdEditor.AddRow(Below: Boolean);
var
  Row, Added, Cell: TMdNode;
  I, Column: Integer;
begin
  Row := Around(Leaves[FCaret.Leaf], [nkRow]);
  if Row = nil then
    Exit;
  Column := Around(Leaves[FCaret.Leaf], [nkCell]).Index;
  BeginStep;
  Added := TMdNode.Create(nkRow);
  for I := 0 to Row.Count - 1 do
  begin
    Cell := Added.Add(TMdNode.Create(nkCell));
    Cell.Align := Row[I].Align;
  end;
  { Only the first row has titles, and there is always one. }
  if not Below and (Row.Index = 0) then
    for I := 0 to Row.Count - 1 do
    begin
      Added[I].IsHeader := True;
      Row[I].IsHeader := False;
    end;
  Row.Parent.Insert(Row.Index + Ord(Below), Added);
  SetCaretAt(Added[Column], 0);
  EndStep;
end;

procedure TMdEditor.AddColumn(Behind: Boolean);
var
  Cell, Table, Added: TMdNode;
  I, Column, Line: Integer;
begin
  Cell := Leaves[FCaret.Leaf];
  if Cell.Kind <> nkCell then
    Exit;
  Table := Around(Cell, [nkTable]);
  Column := Cell.Index + Ord(Behind);
  Line := Cell.Parent.Index;
  BeginStep;
  for I := 0 to Table.Count - 1 do
  begin
    Added := TMdNode.Create(nkCell);
    Added.IsHeader := I = 0;
    Table[I].Insert(Min(Column, Table[I].Count), Added);
  end;
  SetCaretAt(Table[Line][Column], 0);
  EndStep;
end;

procedure TMdEditor.DeleteRow;
var
  Row, Table: TMdNode;
  I, Line, Column: Integer;
begin
  Row := Around(Leaves[FCaret.Leaf], [nkRow]);
  if Row = nil then
    Exit;
  Table := Row.Parent;
  if Table.Count = 1 then
  begin
    DeleteTable;
    Exit;
  end;
  Line := Row.Index;
  Column := Leaves[FCaret.Leaf].Index;
  BeginStep;
  Table.Delete(Line);
  for I := 0 to Table[0].Count - 1 do
    Table[0][I].IsHeader := True;
  Row := Table[Min(Line, Table.Count - 1)];
  SetCaretAt(Row[Min(Column, Row.Count - 1)], 0);
  EndStep;
end;

procedure TMdEditor.DeleteColumn;
var
  Cell, Table, Row: TMdNode;
  I, Column, Line: Integer;
begin
  Cell := Leaves[FCaret.Leaf];
  if Cell.Kind <> nkCell then
    Exit;
  Table := Around(Cell, [nkTable]);
  if Cell.Parent.Count = 1 then
  begin
    DeleteTable;
    Exit;
  end;
  Column := Cell.Index;
  Line := Cell.Parent.Index;
  BeginStep;
  for I := 0 to Table.Count - 1 do
    if Column < Table[I].Count then
      Table[I].Delete(Column);
  Row := Table[Line];
  SetCaretAt(Row[Min(Column, Row.Count - 1)], 0);
  EndStep;
end;

procedure TMdEditor.DeleteTable;
var
  Table, Parent, Line: TMdNode;
  At: Integer;
begin
  Table := Around(Leaves[FCaret.Leaf], [nkTable]);
  if Table = nil then
    Exit;
  BeginStep;
  Parent := Table.Parent;
  At := Table.Index;
  Parent.Delete(At);
  Line := TMdNode.Create(nkParagraph);
  Parent.Insert(At, Line);
  SetCaretAt(Line, 0);
  EndStep;
end;

procedure TMdEditor.AlignColumn(Align: TMdAlign);
var
  Cell, Table: TMdNode;
  I: Integer;
begin
  Cell := Leaves[FCaret.Leaf];
  if Cell.Kind <> nkCell then
    Exit;
  Table := Around(Cell, [nkTable]);
  if Cell.Align = Align then
    Align := maNone;
  BeginStep;
  for I := 0 to Table.Count - 1 do
    if Cell.Index < Table[I].Count then
      Table[I][Cell.Index].Align := Align;
  EndStep;
end;

{ The clipboard }

{ A copy of what is selected, with the lists and quotes around it }
function TMdEditor.Fragment: TMdNode;
var
  First, Last: TMdPlace;

  { nil when nothing of the node is selected }
  function CopyNode(Node: TMdNode): TMdNode;
  var
    I, Leaf, From, Till: Integer;
    Child: TMdNode;
  begin
    Result := nil;
    if Node.Kind in LeafKinds then
    begin
      Leaf := IndexOfLeaf(Node);
      if (Leaf < First.Leaf) or (Leaf > Last.Leaf) then
        Exit;
      From := 0;
      if Leaf = First.Leaf then
        From := First.Offset;
      Till := LengthOf(Node);
      if Leaf = Last.Leaf then
        Till := Last.Offset;
      Result := Node.CloneShallow;
      if Node.Kind in PlainKinds then
        Result.Text := Copy(Node.Text, From + 1, Till - From)
      else
        Result.Spans := SliceSpans(Node.Spans, From, Till);
      Exit;
    end;
    for I := 0 to Node.Count - 1 do
    begin
      Child := CopyNode(Node[I]);
      if Child = nil then
      begin
        { The cells of a row keep their places. }
        if Node.Kind <> nkRow then
          Continue;
        Child := Node[I].CloneShallow;
        Child.Spans := nil;
      end;
      if Result = nil then
        Result := Node.CloneShallow;
      Result.Add(Child);
    end;
    if (Node.Kind = nkRow) and (Result <> nil) and
      ((IndexOfLeaf(Node[0]) > Last.Leaf) or
      (IndexOfLeaf(Node[Node.Count - 1]) < First.Leaf)) then
      FreeAndNil(Result);
  end;

begin
  GetSelection(First, Last);
  { One text without what is around it }
  if (First.Leaf = Last.Leaf) and (Leaves[First.Leaf].Kind in SpanKinds) then
  begin
    Result := TMdNode.Create(nkDocument);
    Result.Add(TMdNode.Create(nkParagraph)).Spans :=
      SliceSpans(Leaves[First.Leaf].Spans, First.Offset, Last.Offset);
    Exit;
  end;
  Result := CopyNode(Root);
  if Result = nil then
    Result := TMdNode.Create(nkDocument);
end;

function TMdEditor.SelectedText: string;
begin
  Result := '';
  if not HasSelection then
    Exit;
  FreeAndNil(FClip);
  FClip := Fragment;
  if (FClip.Count = 1) and (FClip[0].Kind in PlainKinds) then
    Result := FClip[0].Text
  else if (FClip.Count = 1) and (FClip[0].Kind = nkParagraph) then
    Result := WordsOf(FClip[0].Spans)
  else
    Result := WriteNode(FClip);
  FClipText := Result;
end;

procedure TMdEditor.Paste(const Text: string);
var
  Lines: TStringArray;
  Blocks: TMdNode;
  Line, Clean: string;
begin
  Clean := StringReplace(Text, #13#10, #10, [rfReplaceAll]);
  Clean := StringReplace(Clean, #13, #10, [rfReplaceAll]);
  if Clean = '' then
    Exit;
  if Leaves[FCaret.Leaf].Kind in PlainKinds then
  begin
    InsertText(Clean);
    Exit;
  end;
  if (FClip <> nil) and (Clean = FClipText) then
    Blocks := FClip.Clone
  else
  begin
    Blocks := TMdNode.Create(nkDocument);
    Lines := Clean.Split([#10]);
    for Line in Lines do
      if (Trim(Line) <> '') or (Length(Lines) = 1) then
      begin
        Blocks.Add(TMdNode.Create(nkParagraph));
        AddSpan(Blocks[Blocks.Count - 1].Spans, TextSpan(Line));
      end;
  end;
  BeginStep;
  try
    DeleteSelection;
    if (Blocks.Count = 0) then
    begin
      Blocks.Free;
      Exit;
    end;
    { One line goes into the line at the caret, and so does everything in a cell. }
    if (Leaves[FCaret.Leaf].Kind = nkCell) or
      ((Blocks.Count = 1) and (Blocks[0].Kind = nkParagraph) and
      (Leaves[FCaret.Leaf].Kind in SpanKinds)) then
    begin
      while Blocks.Count > 1 do
      begin
        if Blocks[0].Kind = nkParagraph then
        begin
          AddSpan(Blocks[0].Spans, ThingSpan(skBreak));
          if Blocks[1].Kind = nkParagraph then
            Blocks[0].Spans := JoinSpans(Blocks[0].Spans, Blocks[1].Spans)
          else
            AddSpan(Blocks[0].Spans, TextSpan(WordsOfNode(Blocks[1])));
        end
        else
        begin
          Blocks.Insert(0, TMdNode.Create(nkParagraph));
          AddSpan(Blocks[0].Spans, TextSpan(WordsOfNode(Blocks[1])));
        end;
        Blocks.Delete(1);
      end;
      if Blocks[0].Kind <> nkParagraph then
      begin
        Line := WordsOfNode(Blocks[0]);
        Blocks[0].Spans := nil;
        AddSpan(Blocks[0].Spans, TextSpan(Line));
      end;
      with Leaves[FCaret.Leaf] do
      begin
        Spans := JoinSpans(JoinSpans(SliceSpans(Spans, 0, FCaret.Offset), Blocks[0].Spans),
          SliceSpans(Spans, FCaret.Offset, MaxInt));
        Inc(FCaret.Offset, LengthOf(Blocks[0]));
        FAnchor := FCaret;
      end;
      Blocks.Free;
      Exit;
    end;
    ReplaceBlocks(Leaves[FCaret.Leaf], Blocks);
  finally
    EndStep;
  end;
end;

procedure TMdEditor.PasteMarkdown(const Text: string);
begin
  FreeAndNil(FClip);
  FClip := ParseMarkdown(StringReplace(Text, #13#10, #10, [rfReplaceAll]));
  FClipText := StringReplace(Text, #13#10, #10, [rfReplaceAll]);
  Paste(Text);
end;

function TMdEditor.IsClip(const Text: string): Boolean;
begin
  Result := (FClip <> nil) and
    (FClipText = StringReplace(Text, #13#10, #10, [rfReplaceAll]));
end;

procedure TMdEditor.ForgetClip;
begin
  FreeAndNil(FClip);
end;

{ Searching }

function TMdEditor.Find(const What: string; MatchCase: Boolean; Backward: Boolean): Boolean;
var
  First, Last: TMdPlace;
  Needle, Text: string;
  I, Leaf, At: Integer;

  function LastBefore(const Text: string; Behind: Integer): Integer;
  var
    K: Integer;
  begin
    Result := 0;
    K := Pos(Needle, Text);
    while (K > 0) and (K + Length(Needle) - 1 <= Behind) do
    begin
      Result := K;
      K := PosEx(Needle, Text, K + 1);
    end;
  end;

begin
  Result := False;
  if What = '' then
    Exit;
  Needle := What;
  if not MatchCase then
    Needle := FoldCase(What);
  GetSelection(First, Last);
  { Over all blocks, and at the end those of the first one that were left out }
  for I := 0 to LeafCount do
  begin
    if Backward then
      Leaf := (First.Leaf - I + 2 * LeafCount) mod LeafCount
    else
      Leaf := (Last.Leaf + I) mod LeafCount;
    Text := Plain(Leaf);
    if not MatchCase then
      Text := FoldCase(Text);
    if not Backward then
    begin
      At := 1;
      if I = 0 then
        At := Last.Offset + 1;
      At := PosEx(Needle, Text, At);
    end
    else if I = 0 then
      At := LastBefore(Text, First.Offset)
    else
      At := LastBefore(Text, MaxInt);
    if At > 0 then
    begin
      Select(MdPlace(Leaf, At - 1), MdPlace(Leaf, At - 1 + Length(Needle)));
      Exit(True);
    end;
  end;
end;

function TMdEditor.ReplaceAll(const What, By: string; MatchCase: Boolean): Integer;
var
  Leaf, At: Integer;
  Needle, Text: string;
  Node: TMdNode;
  Span: TMdSpan;
begin
  Result := 0;
  if What = '' then
    Exit;
  Needle := What;
  if not MatchCase then
    Needle := FoldCase(What);
  SelectAll;
  BeginStep;
  for Leaf := 0 to LeafCount - 1 do
  begin
    Node := Leaves[Leaf];
    At := 1;
    repeat
      Text := PlainText(Node);
      if not MatchCase then
        Text := FoldCase(Text);
      At := PosEx(Needle, Text, At);
      if At = 0 then
        Break;
      Inc(Result);
      if Node.Kind in PlainKinds then
      begin
        System.Delete(Node.Text, At, Length(Needle));
        System.Insert(By, Node.Text, At);
      end
      else
      begin
        Span := SliceSpans(Node.Spans, At - 1, At)[0];
        Span.Kind := skText;
        Span.Text := By;
        Node.Spans := JoinSpans(JoinSpans(SliceSpans(Node.Spans, 0, At - 1), [Span]),
          SliceSpans(Node.Spans, At - 1 + Length(Needle), MaxInt));
      end;
      Inc(At, Length(By));
    until False;
  end;
  SetCaretAt(Leaves[0], 0);
  EndStep;
  if Result = 0 then
  begin
    { Nothing was changed, so there is nothing to undo. }
    FUndo.Delete(FUndo.Count - 1);
    Edited;
  end;
end;

function TMdEditor.Headings: TMdHeadings;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to LeafCount - 1 do
    if Leaves[I].Kind = nkHeading then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)].Leaf := I;
      Result[High(Result)].Level := Leaves[I].Level;
      Result[High(Result)].Text := WordsOf(Leaves[I].Spans);
    end;
end;

procedure TMdEditor.CountWords(out Words, Characters: Integer);
var
  I, J, Size: Integer;
  Text: string;
  Code: Cardinal;
  InWord: Boolean;
begin
  Words := FWords;
  Characters := FCharacters;
  if FCounted then
    Exit;
  Words := 0;
  Characters := 0;
  for I := 0 to LeafCount - 1 do
  begin
    Text := WordsOfNode(Leaves[I]);
    InWord := False;
    J := 1;
    while J <= Length(Text) do
    begin
      Code := CodeAt(Text, J, Size);
      Inc(J, Size);
      if Code <> 10 then
        Inc(Characters);
      if IsSpaceCode(Code) then
        InWord := False
      else if not InWord then
      begin
        InWord := True;
        Inc(Words);
      end;
    end;
  end;
  FWords := Words;
  FCharacters := Characters;
  FCounted := True;
end;

function TMdEditor.PropertiesText: string;
begin
  Result := FFile.Properties;
  if Result = '' then
    Exit;
  System.Delete(Result, 1, 4);
  while EndsStr(#10, Result) do
    SetLength(Result, Length(Result) - 1);
  if Result = '---' then
    Exit('');
  if EndsStr(#10'---', Result) then
    SetLength(Result, Length(Result) - 4);
end;

procedure TMdEditor.SetPropertiesText(const Text: string);
var
  Clean: string;
begin
  Clean := StringReplace(Text, #13#10, #10, [rfReplaceAll]);
  while StartsStr(#10, Clean) do
    System.Delete(Clean, 1, 1);
  while EndsStr(#10, Clean) do
    SetLength(Clean, Length(Clean) - 1);
  if Clean = PropertiesText then
    Exit;
  BeginStep;
  if Clean = '' then
    FFile.Properties := ''
  else
    FFile.Properties := '---'#10 + Clean + #10'---'#10#10;
  EndStep;
end;

end.
