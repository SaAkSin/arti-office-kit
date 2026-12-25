{ Changes to the elements of a slide: where children stand, and the letters of a paragraph with
  their looks. The nodes that are given here belong to the change that is being made; what is
  below them is copied before it is changed. }
unit Office.Slide.Nodes;

{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Math, Office.Drawio.Xml, Office.Slide.Theme, Office.Slide.Reader;

type
  TRunSwitch = (rsBold, rsItalic, rsUnderline, rsStrike);
  { What is changed about letters. What is not said stays. }
  TRunChange = record
    Switches: array[TRunSwitch] of TTriState;
    { Points, or 0 }
    Size: Double;
    { How many steps larger or smaller every size gets }
    Step: Integer;
    Color, Highlight: TSlideColor;
    HasHighlight: Boolean;
    Font: string;
    { Percent }
    Baseline: Double;
    HasBaseline: Boolean;
    { Takes away what the letters say about themselves }
    Clear: Boolean;
    function IsEmpty: Boolean;
    procedure Add(const Other: TRunChange);
  end;

  TParaChange = record
    Align: TSlideAlign;
    { Percent of a line, or 0 }
    LinePercent: Double;
    { Points }
    Before, After: Double;
    HasBefore, HasAfter: Boolean;
    LevelStep: Integer;
    { bkUnset leaves the bullet as it is. }
    Bullet: TBulletKind;
    BulletText, Scheme: string;
  end;

  { Changes the text in one p:txBody or a:txBody }
  TBodyEditor = class
  private
    FPool: TXmlPool;
    FStep: Int64;
    FNumber: Integer;
    { The size of the letters at an offset }
    function SizeAt(const Look: TSlideBody; Para, Offset: Integer): Double;
    procedure ApplySize(Props: TXmlNode; Size: Double);
    procedure Apply(Props: TXmlNode; const Change: TRunChange; Size: Double);
    { The look that letters get that are typed at this place }
    function NewLook(Para: TXmlNode; Index: Integer): TXmlNode;
    { The place for something new at an offset }
    function PlaceFor(Para: TXmlNode; Offset: Integer): Integer;
  public
    { Number is that of the slide, which some fields show. }
    constructor Create(APool: TXmlPool; AStep: Int64; ANumber: Integer);
    { The child at a place, or the first with a name, as one that can be changed }
    function Own(Parent: TXmlNode; Index: Integer): TXmlNode; overload;
    function Own(Parent: TXmlNode; const Name: string): TXmlNode; overload;
    { The same, but the child is made when there is none }
    function Need(Parent: TXmlNode; const Name: string): TXmlNode;
    { A copy with everything below }
    function CopyAll(Node: TXmlNode): TXmlNode;
    { An element from its text, as one that can be changed }
    function Make(const Xml: string): TXmlNode;
    function Para(Body: TXmlNode; Index: Integer): TXmlNode;
    function LengthOf(Node: TXmlNode): Integer;
    { Makes an edge at the offset, and returns the place of what begins there. Fields and
      formulas stay whole. }
    function Split(APara: TXmlNode; Offset: Integer): Integer;
    procedure Remove(APara: TXmlNode; From, Upto: Integer);
    { From the first place to the second, over paragraphs too }
    procedure Erase(Body: TXmlNode; Para1, Offset1, Para2, Offset2: Integer);
    { Everything but the first paragraph with its look }
    procedure Clear(Body: TXmlNode);
    procedure PutText(APara: TXmlNode; Offset: Integer; const Letters: string;
      const Change: TRunChange);
    procedure PutBreak(APara: TXmlNode; Offset: Integer);
    procedure PutParagraph(Body: TXmlNode; Index, Offset: Integer);
    { Returns False when there is no letter with a look to take over }
    function Replace(APara: TXmlNode; Offset, Count: Integer; const Letters: string): Boolean;
    { Look is the text as it was read. }
    procedure ChangeRuns(Body: TXmlNode; Para1, Offset1, Para2, Offset2: Integer;
      const Change: TRunChange; const Look: TSlideBody);
    procedure ChangeParas(Body: TXmlNode; Para1, Para2: Integer; const Change: TParaChange;
      const Look: TSlideBody);
    property Step: Int64 read FStep write FStep;
    property Number: Integer read FNumber write FNumber;
  end;

const
  { The order in which the files want the children }
  RunOrder: array[0..20] of string = ('a:ln', 'a:noFill', 'a:solidFill', 'a:gradFill',
    'a:blipFill', 'a:pattFill', 'a:grpFill', 'a:effectLst', 'a:effectDag', 'a:highlight',
    'a:uLnTx', 'a:uLn', 'a:uFillTx', 'a:uFill', 'a:latin', 'a:ea', 'a:cs', 'a:sym',
    'a:hlinkClick', 'a:hlinkMouseOver', 'a:extLst');
  ParaOrder: array[0..16] of string = ('a:lnSpc', 'a:spcBef', 'a:spcAft', 'a:buClrTx', 'a:buClr',
    'a:buSzTx', 'a:buSzPct', 'a:buSzPts', 'a:buFontTx', 'a:buFont', 'a:buNone', 'a:buAutoNum',
    'a:buChar', 'a:buBlip', 'a:tabLst', 'a:defRPr', 'a:extLst');
  LookOrder: array[0..14] of string = ('a:xfrm', 'a:custGeom', 'a:prstGeom', 'a:noFill',
    'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill', 'a:ln', 'a:effectLst',
    'a:effectDag', 'a:scene3d', 'a:sp3d', 'a:extLst');
  LineOrder: array[0..11] of string = ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:pattFill',
    'a:prstDash', 'a:custDash', 'a:round', 'a:bevel', 'a:miter', 'a:headEnd', 'a:tailEnd',
    'a:extLst');
  CellOrder: array[0..14] of string = ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB', 'a:lnTlToBr',
    'a:lnBlToTr', 'a:cell3D', 'a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill',
    'a:grpFill', 'a:headers', 'a:extLst');
  TableOrder: array[0..10] of string = ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill',
    'a:pattFill', 'a:grpFill', 'a:effectLst', 'a:effectDag', 'a:tableStyle', 'a:tableStyleId',
    'a:extLst');
  FillNames: array[0..5] of string = ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill',
    'a:pattFill', 'a:grpFill');

function NoRunChange: TRunChange;
function NoParaChange: TParaChange;
{ Puts a child where it belongs. It takes the place of one with the same name. }
procedure PutChild(Node, New: TXmlNode; const Order: array of string);
procedure DropChildren(Node: TXmlNode; const Names: array of string);
procedure SetValue(Node: TXmlNode; const Name, Value: string);
{ The place of a child among all, counted by those with its name. -1 when there is none. }
function NthChild(Node: TXmlNode; const Name: string; Index: Integer): Integer;
function CountOf(Node: TXmlNode; const Name: string): Integer;
{ A number as the files write it }
function Whole(Value: Double): string;
function ColorXml(Color: TSlideColor): string;
function FrameXml(const Name: string; X, Y, W, H: Double; FlipH: Boolean = False;
  FlipV: Boolean = False): string;
function IsRunName(const Name: string): Boolean;
{ The next size in the list that the buttons step through }
function NextSize(Size: Double; Up: Boolean): Double;

implementation

function NoRunChange: TRunChange;
begin
  Result := Default(TRunChange);
end;

function NoParaChange: TParaChange;
begin
  Result := Default(TParaChange);
end;

function TRunChange.IsEmpty: Boolean;
var
  S: TRunSwitch;
begin
  Result := (Size = 0) and (Step = 0) and (Color = NoColor) and not HasHighlight and
    (Font = '') and not HasBaseline and not Clear;
  for S := Low(TRunSwitch) to High(TRunSwitch) do
    Result := Result and (Switches[S] = tsUnset);
end;

procedure TRunChange.Add(const Other: TRunChange);
var
  S: TRunSwitch;
begin
  if Other.Clear then
    Self := Other;
  for S := Low(TRunSwitch) to High(TRunSwitch) do
    if Other.Switches[S] <> tsUnset then
      Switches[S] := Other.Switches[S];
  if Other.Size > 0 then
  begin
    Size := Other.Size;
    Step := 0;
  end;
  if not Other.Clear then
    Step := Step + Other.Step;
  if Other.Color <> NoColor then
    Color := Other.Color;
  if Other.HasHighlight then
  begin
    HasHighlight := True;
    Highlight := Other.Highlight;
  end;
  if Other.Font <> '' then
    Font := Other.Font;
  if Other.HasBaseline then
  begin
    HasBaseline := True;
    Baseline := Other.Baseline;
  end;
end;

function Whole(Value: Double): string;
begin
  { The largest place that the format allows }
  Result := IntToStr(Round(EnsureRange(Value, -27273042316900.0, 27273042316900.0)));
end;

procedure PutChild(Node, New: TXmlNode; const Order: array of string);
var
  I, At: Integer;

  function Rank(const Name: string): Integer;
  var
    K: Integer;
  begin
    for K := 0 to High(Order) do
      if Order[K] = Name then
        Exit(K);
    Result := High(Order);
  end;

begin
  Node.ItemsChanged := True;
  for I := 0 to High(Node.Items) do
    if Node.Items[I].Name = New.Name then
    begin
      Node.Items[I] := New;
      Exit;
    end;
  At := Length(Node.Items);
  for I := High(Node.Items) downto 0 do
    if (Node.Items[I].Kind = xnElement) and (Rank(Node.Items[I].Name) > Rank(New.Name)) then
      At := I;
  InsertNode(Node.Items, At, New);
end;

procedure DropChildren(Node: TXmlNode; const Names: array of string);
var
  I: Integer;
  Name: string;
begin
  for I := High(Node.Items) downto 0 do
    for Name in Names do
      if Node.Items[I].Name = Name then
      begin
        RemoveNodes(Node.Items, I, 1);
        Node.ItemsChanged := True;
        Break;
      end;
end;

procedure SetValue(Node: TXmlNode; const Name, Value: string);
begin
  if not Node.Has(Name) or (Node.Attribute(Name) <> Value) then
    Node.SetAttribute(Name, Value);
end;

function NthChild(Node: TXmlNode; const Name: string; Index: Integer): Integer;
var
  I: Integer;
begin
  for I := 0 to High(Node.Items) do
    if Node.Items[I].Name = Name then
    begin
      if Index = 0 then
        Exit(I);
      Dec(Index);
    end;
  Result := -1;
end;

function CountOf(Node: TXmlNode; const Name: string): Integer;
var
  Item: TXmlNode;
begin
  Result := 0;
  for Item in Node.Items do
    if Item.Name = Name then
      Inc(Result);
end;

function ColorXml(Color: TSlideColor): string;
var
  Alpha: Integer;
begin
  Alpha := Round((Color shr 24) * 100000 / 255);
  Result := '<a:srgbClr val="' + IntToHex(Color and $FFFFFF, 6) + '"';
  if Alpha < 100000 then
    Result := Result + '><a:alpha val="' + IntToStr(Alpha) + '"/></a:srgbClr>'
  else
    Result := Result + '/>';
end;

function FrameXml(const Name: string; X, Y, W, H: Double; FlipH, FlipV: Boolean): string;
begin
  Result := '<' + Name;
  if FlipH then
    Result := Result + ' flipH="1"';
  if FlipV then
    Result := Result + ' flipV="1"';
  Result := Result + '><a:off x="' + Whole(X) + '" y="' + Whole(Y) + '"/><a:ext cx="' +
    Whole(Max(W, 0)) + '" cy="' + Whole(Max(H, 0)) + '"/></' + Name + '>';
end;

function IsRunName(const Name: string): Boolean;
begin
  case Name of
    'a:r', 'a:br', 'a:fld', 'mc:AlternateContent', 'a14:m': Result := True;
  else
    Result := False;
  end;
end;

function NextSize(Size: Double; Up: Boolean): Double;
const
  Sizes: array[0..23] of Double = (8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44,
    48, 54, 60, 66, 72, 80, 88, 96);
var
  I: Integer;
begin
  if Up then
  begin
    for I := 0 to High(Sizes) do
      if Sizes[I] > Size + 0.01 then
        Exit(Sizes[I]);
    Exit(Min(Size + 10, 4000));
  end;
  if Size > Sizes[High(Sizes)] + 10 then
    Exit(Size - 10);
  for I := High(Sizes) downto 0 do
    if Sizes[I] < Size - 0.01 then
      Exit(Sizes[I]);
  Result := Max(Size - 1, 1);
end;

{ TBodyEditor }

constructor TBodyEditor.Create(APool: TXmlPool; AStep: Int64; ANumber: Integer);
begin
  inherited Create;
  FPool := APool;
  FStep := AStep;
  FNumber := ANumber;
end;

function TBodyEditor.Own(Parent: TXmlNode; Index: Integer): TXmlNode;
begin
  Result := Parent.Items[Index];
  if Result.Stamp = FStep then Exit;
  Result := FPool.Copy(Result);
  Result.Stamp := FStep;
  Parent.Items[Index] := Result;
  Parent.ItemsChanged := True;
end;

function TBodyEditor.Own(Parent: TXmlNode; const Name: string): TXmlNode;
var
  I: Integer;
begin
  I := NthChild(Parent, Name, 0);
  if I < 0 then
    Result := nil
  else
    Result := Own(Parent, I);
end;

function TBodyEditor.Need(Parent: TXmlNode; const Name: string): TXmlNode;
var
  I: Integer;
begin
  Result := Own(Parent, Name);
  if Result <> nil then Exit;
  Result := FPool.NewElement(Name, []);
  Result.Stamp := FStep;
  { Looks come first, but for the mark at the end and the look of a cell. }
  I := 0;
  if (Name = 'a:endParaRPr') or (Name = 'a:tcPr') then
    I := Length(Parent.Items);
  InsertNode(Parent.Items, I, Result);
  Parent.ItemsChanged := True;
end;

function TBodyEditor.CopyAll(Node: TXmlNode): TXmlNode;
var
  I: Integer;
begin
  Result := FPool.Copy(Node);
  Result.Stamp := FStep;
  for I := 0 to High(Result.Items) do
    if Result.Items[I].Kind = xnElement then
      Result.Items[I] := CopyAll(Result.Items[I]);
  Result.ItemsChanged := True;
end;

function TBodyEditor.Make(const Xml: string): TXmlNode;
begin
  Result := CopyAll(FPool.Parse(Xml));
end;

function TBodyEditor.Para(Body: TXmlNode; Index: Integer): TXmlNode;
begin
  Result := Own(Body, NthChild(Body, 'a:p', Index));
end;

function TBodyEditor.LengthOf(Node: TXmlNode): Integer;
begin
  case Node.Name of
    'a:r': Result := Length(LettersOf(Node.Child('a:t')));
    'a:fld':
      if Node.Attribute('type') = 'slidenum' then
        Result := Length(IntToStr(FNumber))
      else
        Result := Length(LettersOf(Node.Child('a:t')));
    'a:br': Result := 1;
    'mc:AlternateContent', 'a14:m': Result := Length(RawLetters(Node));
  else
    Result := 0;
  end;
end;

procedure SetLetters(Pool: TXmlPool; Run: TXmlNode; const Text: string);
var
  Node: TXmlNode;
  I: Integer;
begin
  Node := Pool.NewElement('a:t', []);
  AddNode(Node.Items, Pool.NewRaw(EscapeAttribute(Text)));
  Node.ItemsChanged := True;
  Run.ItemsChanged := True;
  I := NthChild(Run, 'a:t', 0);
  if I >= 0 then
    Run.Items[I] := Node
  else
    AddNode(Run.Items, Node);
end;

function TBodyEditor.Split(APara: TXmlNode; Offset: Integer): Integer;
var
  I, Size: Integer;
  Text: string;
  First, Second: TXmlNode;
begin
  for I := 0 to High(APara.Items) do
    if IsRunName(APara.Items[I].Name) then
    begin
      if Offset <= 0 then
        Exit(I);
      Size := LengthOf(APara.Items[I]);
      if (Offset < Size) and (APara.Items[I].Name = 'a:r') then
      begin
        Text := LettersOf(APara.Items[I].Child('a:t'));
        First := Own(APara, I);
        Second := FPool.Copy(First);
        Second.Stamp := FStep;
        { Both change their look on their own from now on. }
        if Second.Child('a:rPr') <> nil then
          Second.Items[Second.IndexOf(Second.Child('a:rPr'))] := CopyAll(Second.Child('a:rPr'));
        SetLetters(FPool, First, Copy(Text, 1, Offset));
        SetLetters(FPool, Second, Copy(Text, Offset + 1, MaxInt));
        InsertNode(APara.Items, I + 1, Second);
        APara.ItemsChanged := True;
        Exit(I + 1);
      end;
      Dec(Offset, Size);
    end
    else if APara.Items[I].Name = 'a:endParaRPr' then
      Exit(I);
  Result := Length(APara.Items);
end;

procedure TBodyEditor.Remove(APara: TXmlNode; From, Upto: Integer);
var
  I, Last: Integer;
begin
  if Upto <= From then Exit;
  Split(APara, From);
  Last := Split(APara, Upto);
  I := Split(APara, From);
  while I < Last do
    if IsRunName(APara.Items[I].Name) then
    begin
      RemoveNodes(APara.Items, I, 1);
      Dec(Last);
      APara.ItemsChanged := True;
    end
    else
      Inc(I);
end;

procedure TBodyEditor.Erase(Body: TXmlNode; Para1, Offset1, Para2, Offset2: Integer);
var
  First, Last: TXmlNode;
  I, At: Integer;
begin
  First := Para(Body, Para1);
  if Para1 = Para2 then
  begin
    Remove(First, Offset1, Offset2);
    Exit;
  end;
  Remove(First, Offset1, MaxInt);
  Last := Para(Body, Para2);
  Remove(Last, 0, Offset2);
  At := PlaceFor(First, MaxInt);
  for I := 0 to High(Last.Items) do
    if IsRunName(Last.Items[I].Name) then
    begin
      InsertNode(First.Items, At, Last.Items[I]);
      Inc(At);
    end;
  First.ItemsChanged := True;
  for I := Para2 downto Para1 + 1 do
    RemoveNodes(Body.Items, NthChild(Body, 'a:p', I), 1);
  Body.ItemsChanged := True;
end;

procedure TBodyEditor.Clear(Body: TXmlNode);
var
  I: Integer;
begin
  for I := CountOf(Body, 'a:p') - 1 downto 1 do
    RemoveNodes(Body.Items, NthChild(Body, 'a:p', I), 1);
  Body.ItemsChanged := True;
  if CountOf(Body, 'a:p') = 0 then
    AddNode(Body.Items, FPool.NewElement('a:p', []))
  else
    Remove(Para(Body, 0), 0, MaxInt);
end;

function TBodyEditor.NewLook(Para: TXmlNode; Index: Integer): TXmlNode;
var
  K: Integer;
  Found: TXmlNode;
begin
  Found := nil;
  for K := Index - 1 downto 0 do
    if (Para.Items[K].Name = 'a:r') or (Para.Items[K].Name = 'a:fld') then
    begin
      Found := Para.Items[K].Child('a:rPr');
      Break;
    end;
  if Found = nil then
    for K := Index to High(Para.Items) do
      if (Para.Items[K].Name = 'a:r') or (Para.Items[K].Name = 'a:fld') then
      begin
        Found := Para.Items[K].Child('a:rPr');
        Break;
      end;
  if Found = nil then
    Found := Para.Child('a:endParaRPr');
  if Found = nil then
    Result := FPool.NewElement('a:rPr', [])
  else
    Result := CopyAll(Found);
  Result.Stamp := FStep;
  if Result.Name <> 'a:rPr' then
  begin
    Result.Name := 'a:rPr';
    { Without the text it was read from, both of its tags are written with the new name. }
    Result.Source := nil;
  end;
  { A link ends where its letters end. }
  DropChildren(Result, ['a:hlinkClick', 'a:hlinkMouseOver']);
end;

function TBodyEditor.PlaceFor(Para: TXmlNode; Offset: Integer): Integer;
begin
  Result := Split(Para, Offset);
  { The paragraph says first how it looks. }
  while (Result < Length(Para.Items)) and (Para.Items[Result].Name = 'a:pPr') do
    Inc(Result);
end;

procedure TBodyEditor.PutText(APara: TXmlNode; Offset: Integer; const Letters: string;
  const Change: TRunChange);
var
  I, At, Size: Integer;
  Run, Look: TXmlNode;
  Text: string;
begin
  if Letters = '' then Exit;
  if Change.IsEmpty then
  begin
    { Into the letters that are there }
    At := Offset;
    for I := 0 to High(APara.Items) do
      if IsRunName(APara.Items[I].Name) then
      begin
        Size := LengthOf(APara.Items[I]);
        if (APara.Items[I].Name = 'a:r') and (At <= Size) and
          ((At < Size) or (NodeAt(APara.Items[I], 'a:rPr/a:hlinkClick') = nil)) then
        begin
          Run := Own(APara, I);
          Text := LettersOf(Run.Child('a:t'));
          Insert(Letters, Text, At + 1);
          SetLetters(FPool, Run, Text);
          Exit;
        end;
        Dec(At, Size);
        if At < 0 then Break;
      end;
  end;
  I := PlaceFor(APara, Offset);
  Look := NewLook(APara, I);
  if not Change.IsEmpty then
    Apply(Look, Change, EmuOf(Look, 'sz', 1800) / 100);
  Run := FPool.NewElement('a:r', []);
  Run.Stamp := FStep;
  AddNode(Run.Items, Look);
  SetLetters(FPool, Run, Letters);
  InsertNode(APara.Items, I, Run);
  APara.ItemsChanged := True;
end;

procedure TBodyEditor.PutBreak(APara: TXmlNode; Offset: Integer);
var
  I: Integer;
  Run: TXmlNode;
begin
  I := PlaceFor(APara, Offset);
  Run := FPool.NewElement('a:br', []);
  Run.Stamp := FStep;
  AddNode(Run.Items, NewLook(APara, I));
  Run.ItemsChanged := True;
  InsertNode(APara.Items, I, Run);
  APara.ItemsChanged := True;
end;

procedure TBodyEditor.PutParagraph(Body: TXmlNode; Index, Offset: Integer);
var
  First, Second, Look: TXmlNode;
  I, K: Integer;
  HasLetters: Boolean;
begin
  First := Para(Body, Index);
  I := PlaceFor(First, Offset);
  Look := NewLook(First, I);
  Second := FPool.Copy(First);
  Second.Stamp := FStep;
  if Second.Child('a:pPr') <> nil then
    Second.Items[Second.IndexOf(Second.Child('a:pPr'))] := CopyAll(Second.Child('a:pPr'));
  HasLetters := False;
  for K := High(Second.Items) downto 0 do
    if IsRunName(Second.Items[K].Name) then
      if K < I then
        RemoveNodes(Second.Items, K, 1)
      else
        HasLetters := True;
  for K := High(First.Items) downto I do
    if IsRunName(First.Items[K].Name) then
      RemoveNodes(First.Items, K, 1);
  if not HasLetters then
  begin
    { An empty paragraph remembers how its letters will look. }
    DropChildren(Second, ['a:endParaRPr']);
    Look.Name := 'a:endParaRPr';
    Look.Source := nil;
    { The web version passes over one that says nothing, and the line would lose its size. }
    if (Look.Attributes = nil) and (Look.Items = nil) then
      Look.SetAttribute('lang', 'ko-KR');
    AddNode(Second.Items, Look);
  end;
  First.ItemsChanged := True;
  Second.ItemsChanged := True;
  InsertNode(Body.Items, NthChild(Body, 'a:p', Index) + 1, Second);
  Body.ItemsChanged := True;
end;

function TBodyEditor.Replace(APara: TXmlNode; Offset, Count: Integer;
  const Letters: string): Boolean;
var
  I: Integer;
  Run: TXmlNode;
begin
  I := Split(APara, Offset);
  { The new letters look like the first one of the old ones. }
  Result := (I <= High(APara.Items)) and (APara.Items[I].Name = 'a:r');
  if not Result then Exit;
  Run := FPool.Copy(APara.Items[I]);
  Run.Stamp := FStep;
  SetLetters(FPool, Run, Letters);
  Remove(APara, Offset, Offset + Count);
  if Letters <> '' then
    InsertNode(APara.Items, PlaceFor(APara, Offset), Run);
  APara.ItemsChanged := True;
end;

procedure TBodyEditor.ApplySize(Props: TXmlNode; Size: Double);
begin
  Props.SetAttribute('sz', IntToStr(Round(EnsureRange(Size, 1, 4000) * 100)));
end;

procedure TBodyEditor.Apply(Props: TXmlNode; const Change: TRunChange; Size: Double);
const
  Names: array[TRunSwitch] of string = ('b', 'i', 'u', 'strike');
  OnValues: array[TRunSwitch] of string = ('1', '1', 'sng', 'sngStrike');
  OffValues: array[TRunSwitch] of string = ('0', '0', 'none', 'noStrike');
var
  S: TRunSwitch;
  I: Integer;
  Name: string;
begin
  if Change.Clear then
  begin
    for I := High(Props.Attributes) downto 0 do
      case Props.Attributes[I].Name of
        'lang', 'altLang', 'dirty', 'err', 'smtClean', 'noProof': ;
      else
        Props.RemoveAttribute(Props.Attributes[I].Name);
      end;
    for I := High(Props.Items) downto 0 do
      if (Props.Items[I].Name <> 'a:hlinkClick') and (Props.Items[I].Name <> 'a:extLst') then
      begin
        RemoveNodes(Props.Items, I, 1);
        Props.ItemsChanged := True;
      end;
  end;
  for S := Low(TRunSwitch) to High(TRunSwitch) do
    case Change.Switches[S] of
      tsYes: Props.SetAttribute(Names[S], OnValues[S]);
      tsNo: Props.SetAttribute(Names[S], OffValues[S]);
    end;
  if Change.Size > 0 then
    ApplySize(Props, Change.Size)
  else if Change.Step <> 0 then
  begin
    if Size = 0 then
      Size := 18;
    for I := 1 to Abs(Change.Step) do
      Size := NextSize(Size, Change.Step > 0);
    ApplySize(Props, Size);
  end;
  if Change.HasBaseline then
    if Change.Baseline = 0 then
      Props.RemoveAttribute('baseline')
    else
      Props.SetAttribute('baseline', IntToStr(Round(Change.Baseline * 1000)));
  if Change.Color <> NoColor then
  begin
    DropChildren(Props, FillNames);
    PutChild(Props, Make('<a:solidFill>' + ColorXml(Change.Color) + '</a:solidFill>'), RunOrder);
  end;
  if Change.HasHighlight then
    if Change.Highlight = NoColor then
      DropChildren(Props, ['a:highlight'])
    else
      PutChild(Props, Make('<a:highlight>' + ColorXml(Change.Highlight) + '</a:highlight>'),
        RunOrder);
  if Change.Font <> '' then
    for Name in TStringArray.Create('a:latin', 'a:ea', 'a:cs') do
      PutChild(Props, FPool.NewElement(Name, ['typeface', Change.Font]), RunOrder);
end;

function TBodyEditor.SizeAt(const Look: TSlideBody; Para, Offset: Integer): Double;
var
  K: Integer;
begin
  Result := 0;
  if Para > High(Look.Paragraphs) then Exit;
  Result := Look.Paragraphs[Para].Look.Size;
  for K := 0 to High(Look.Paragraphs[Para].Runs) do
  begin
    Result := Look.Paragraphs[Para].Runs[K].Size;
    Dec(Offset, Length(Look.Paragraphs[Para].Runs[K].Text));
    if Offset < 0 then Exit;
  end;
end;

procedure TBodyEditor.ChangeRuns(Body: TXmlNode; Para1, Offset1, Para2, Offset2: Integer;
  const Change: TRunChange; const Look: TSlideBody);
var
  P, I, At, First, Last, Size, Total: Integer;
  APara: TXmlNode;
begin
  for P := Para1 to Min(Para2, CountOf(Body, 'a:p') - 1) do
  begin
    APara := Para(Body, P);
    Total := 0;
    for I := 0 to High(APara.Items) do
      Inc(Total, LengthOf(APara.Items[I]));
    First := 0;
    if P = Para1 then
      First := Offset1;
    Last := Total;
    if P = Para2 then
      Last := Min(Offset2, Total);
    if Last > First then
    begin
      Split(APara, First);
      Split(APara, Last);
      At := 0;
      for I := 0 to High(APara.Items) do
        if IsRunName(APara.Items[I].Name) then
        begin
          Size := LengthOf(APara.Items[I]);
          if (At >= First) and (At + Size <= Last) and (APara.Items[I].Name <> 'a14:m') and
            (APara.Items[I].Name <> 'mc:AlternateContent') then
            Apply(Need(Own(APara, I), 'a:rPr'), Change, SizeAt(Look, P, At));
          Inc(At, Size);
        end;
    end;
    { The mark at the end goes with the last letters. }
    if (Last = Total) and ((Total = 0) or (Last > First) and
      (APara.Child('a:endParaRPr') <> nil)) then
      Apply(Need(APara, 'a:endParaRPr'), Change, SizeAt(Look, P, Total));
  end;
end;

procedure TBodyEditor.ChangeParas(Body: TXmlNode; Para1, Para2: Integer;
  const Change: TParaChange; const Look: TSlideBody);
const
  AlignNames: array[TSlideAlign] of string = ('', 'l', 'ctr', 'r', 'just');
var
  P, Level: Integer;
  Props: TXmlNode;

  procedure Space(const Name, Kind: string; Value: Double);
  begin
    PutChild(Props, Make('<' + Name + '><' + Kind + ' val="' + Whole(Value) + '"/></' + Name +
      '>'), ParaOrder);
  end;

  { Room for the sign, when there is none }
  procedure Hang;
  begin
    if (P <= High(Look.Paragraphs)) and (Look.Paragraphs[P].Look.Indent <> Unset) and
      (Look.Paragraphs[P].Look.Indent < 0) then
      Exit;
    Props.SetAttribute('marL', IntToStr(342900 + Level * 457200));
    Props.SetAttribute('indent', '-342900');
  end;

begin
  for P := Para1 to Min(Para2, CountOf(Body, 'a:p') - 1) do
  begin
    Props := Need(Para(Body, P), 'a:pPr');
    if Change.Align <> saUnset then
      Props.SetAttribute('algn', AlignNames[Change.Align]);
    if Change.LinePercent > 0 then
      Space('a:lnSpc', 'a:spcPct', Change.LinePercent * 1000);
    if Change.HasBefore then
      Space('a:spcBef', 'a:spcPts', EnsureRange(Change.Before, 0, 1584) * 100);
    if Change.HasAfter then
      Space('a:spcAft', 'a:spcPts', EnsureRange(Change.After, 0, 1584) * 100);
    Level := EnsureRange(Round(EmuOf(Props, 'lvl', 0)) + Change.LevelStep, 0, 8);
    if Change.LevelStep <> 0 then
    begin
      if Level = 0 then
        Props.RemoveAttribute('lvl')
      else
        Props.SetAttribute('lvl', IntToStr(Level));
      { What it said about its place was for the old level. }
      Props.RemoveAttribute('marL');
      Props.RemoveAttribute('indent');
    end;
    if Change.Bullet = bkUnset then Continue;
    DropChildren(Props, ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip']);
    if Change.Bullet = bkNone then
    begin
      PutChild(Props, FPool.NewElement('a:buNone', []), ParaOrder);
      Props.SetAttribute('marL', IntToStr(Level * 457200));
      Props.SetAttribute('indent', '0');
      Continue;
    end;
    DropChildren(Props, ['a:buFont', 'a:buFontTx']);
    if Change.Bullet = bkNumber then
    begin
      PutChild(Props, FPool.NewElement('a:buFont', ['typeface', '+mj-lt']), ParaOrder);
      PutChild(Props, FPool.NewElement('a:buAutoNum', ['type', Change.Scheme]), ParaOrder);
    end
    else
    begin
      PutChild(Props, FPool.NewElement('a:buFont', ['typeface', 'Arial']), ParaOrder);
      PutChild(Props, FPool.NewElement('a:buChar', ['char', Change.BulletText]), ParaOrder);
    end;
    Hang;
  end;
end;

end.
