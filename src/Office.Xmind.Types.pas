{ What a mind map file is made of: the source tree of content.json, kept whole as TJson.
  From types.ts, ids.ts, structure-check.ts, layout.ts, notes.ts, resource-entry.ts and the
  small readers of view.ts in packages/xmind-engine.

  The names and the "org.xmind" values are those of the file format. }
unit Office.Xmind.Types;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Json;

const
  ContentEntry = 'content.json';
  LegacyContentEntry = 'content.xml';
  ManifestEntry = 'manifest.json';
  MetadataEntry = 'metadata.json';
  ThumbnailEntry = 'Thumbnails/thumbnail.png';
  ResourceFolder = 'resources/';

  { How deep below the central topic a topic may sit. What walks the tree calls itself. }
  MaxTopicDepth = 256;

type
  { The six arrangements that can be drawn. In mlTree the topics are listed below their
    parent; in mlTimeline the main topics stand in a row after the central topic. }
  TMapLayout = (mlRight, mlLeft, mlBoth, mlDown, mlTree, mlTimeline);

  { Fills in 16 random bytes }
  TRandomBytes = procedure(out Bytes: TGUID);

const
  MapLayoutNames: array[TMapLayout] of string =
    ('right', 'left', 'both', 'down', 'tree', 'timeline');

var
  { Where new ids come from. The tests set their own. }
  XmindRandom: TRandomBytes;

{ A new id for a sheet, a topic, a summary, a boundary or a relationship }
function NewXmindId: string;

{ What is wrong with the contents of a file, or '' }
function ContentProblem(Content: TJson): string;

{ Exact is False when the layout stands in for one that cannot be drawn. The file then
  keeps its own value until the user picks a layout. }
function LayoutFromStructureClass(Value: TJson; out Exact: Boolean): TMapLayout;
function StructureClassForLayout(Layout: TMapLayout): string;

{ A note as plain text. False for a topic without one. }
function NoteText(Notes: TJson; out Text: string): Boolean;
function HtmlToPlainText(const Html: string): string;

{ "(start,end)": positions among the branches of the topic, from 0, the end included }
function ParseRange(Value: TJson; out First, Last: Integer): Boolean;
function FormatRange(First, Last: Integer): string;

{ http, https and mailto }
function IsWebLink(const Link: string): Boolean;
{ A link to another topic or to an attachment, which is not shown }
function IsInternalLink(const Link: string): Boolean;
{ Any text that is not a link into the file. Showing it is not opening it. }
function IsShownLink(const Link: string): Boolean;
{ A plain file below resources/ }
function IsResourceEntry(const Name: string): Boolean;
{ The width given to the box of a topic, or 0 }
function TopicWidth(Topic: TJson): Double;

{ The topics of a kind below a topic ("attached", "summary"...), or nil }
function ChildList(Topic: TJson; const Kind: string): TJson;
{ The branches of a topic, or nil }
function Attached(Topic: TJson): TJson;
function AttachedCount(Topic: TJson): Integer;
function IsTopic(Value: TJson): Boolean;
function TopicId(Topic: TJson): string;

{ Blanks as JavaScript sees them. Size is the number of bytes of the character at At. }
function IsBlankAt(const Text: string; At: Integer; out Size: Integer): Boolean;
function TrimBlanks(const Text: string): string;
function TrimBlanksRight(const Text: string): string;

implementation

procedure DefaultRandom(out Bytes: TGUID);
begin
  if CreateGUID(Bytes) <> 0 then
    raise Exception.Create('xmind: no new id can be made');
end;

function NewXmindId: string;
var
  Id: TGUID;
  Bytes: array[0..15] of Byte absolute Id;
  I: Integer;
begin
  XmindRandom(Id);
  Bytes[6] := (Bytes[6] and $0F) or $40;
  Bytes[8] := (Bytes[8] and $3F) or $80;
  Result := '';
  for I := 0 to 15 do
  begin
    if I in [4, 6, 8, 10] then
      Result := Result + '-';
    Result := Result + LowerCase(IntToHex(Bytes[I], 2));
  end;
end;

{ Blanks }

function IsBlankAt(const Text: string; At: Integer; out Size: Integer): Boolean;
var
  Code: Integer;
begin
  Size := 1;
  if (At < 1) or (At > Length(Text)) then Exit(False);
  case Text[At] of
    #9..#13, ' ':
      Exit(True);
    #$C2:
      begin
        Size := 2;
        Exit((At < Length(Text)) and (Text[At + 1] = #$A0));
      end;
    #$E1..#$E3, #$EF:
      if At + 2 <= Length(Text) then
      begin
        Size := 3;
        Code := ((Ord(Text[At]) and $F) shl 12) or ((Ord(Text[At + 1]) and $3F) shl 6) or
          (Ord(Text[At + 2]) and $3F);
        case Code of
          $1680, $2000..$200A, $2028, $2029, $202F, $205F, $3000, $FEFF: Exit(True);
        end;
      end;
  end;
  Result := False;
end;

function TrimBlanksRight(const Text: string): string;
var
  Last, Start, Size: Integer;
begin
  Last := Length(Text);
  while Last > 0 do
  begin
    Start := Last;
    while (Start > 1) and (Ord(Text[Start]) and $C0 = $80) do
      Dec(Start);
    if not IsBlankAt(Text, Start, Size) or (Start + Size - 1 <> Last) then Break;
    Last := Start - 1;
  end;
  Result := Copy(Text, 1, Last);
end;

function TrimBlanks(const Text: string): string;
var
  First, Size: Integer;
begin
  First := 1;
  while IsBlankAt(Text, First, Size) do
    Inc(First, Size);
  Result := TrimBlanksRight(Copy(Text, First, MaxInt));
end;

{ Topics }

function IsTopic(Value: TJson): Boolean;
begin
  Result := IsRecord(Value) and (TextOf(Value.Find('id')) <> '');
end;

function TopicId(Topic: TJson): string;
begin
  Result := TextOf(Member(Topic, 'id'));
end;

function ChildList(Topic: TJson; const Kind: string): TJson;
begin
  Result := Member(Member(Topic, 'children'), Kind);
  if not IsList(Result) then
    Result := nil;
end;

function Attached(Topic: TJson): TJson;
begin
  Result := ChildList(Topic, 'attached');
end;

function AttachedCount(Topic: TJson): Integer;
var
  List: TJson;
begin
  List := Attached(Topic);
  if List = nil then Exit(0);
  Result := List.Count;
end;

{ The check of the structure }

type
  { The ids that were seen, in a table with open places }
  TIdSet = class
  private
    FItems: array of string;
    FCount: Integer;
    function Place(const Id: string): Integer;
  public
    { Returns False when the id is there already }
    function Add(const Id: string): Boolean;
  end;

function TIdSet.Place(const Id: string): Integer;
var
  Hash: LongWord;
  I: Integer;
begin
  Hash := 2166136261;
  for I := 1 to Length(Id) do
    Hash := LongWord((QWord(Hash xor Ord(Id[I])) * 16777619) and $FFFFFFFF);
  Result := Hash and (Length(FItems) - 1);
  while (FItems[Result] <> '') and (FItems[Result] <> Id) do
    Result := (Result + 1) and (Length(FItems) - 1);
end;

function TIdSet.Add(const Id: string): Boolean;
var
  Old: array of string;
  I, At: Integer;
begin
  if (FCount + 1) * 2 > Length(FItems) then
  begin
    Old := FItems;
    FItems := nil;
    SetLength(FItems, Length(Old) * 2 + 64 * Ord(Old = nil));
    for I := 0 to High(Old) do
      if Old[I] <> '' then
        FItems[Place(Old[I])] := Old[I];
  end;
  At := Place(Id);
  Result := FItems[At] = '';
  if not Result then Exit;
  FItems[At] := Id;
  Inc(FCount);
end;

function IsKnownKind(const Kind: string): Boolean;
begin
  Result := (Kind = 'attached') or (Kind = 'detached') or (Kind = 'summary') or
    (Kind = 'callout');
end;

function TopicProblem(Topic: TJson; Depth: Integer; Seen: TIdSet): string;
var
  Id: string;
  Children, List: TJson;
  Known: Boolean;
  I, J: Integer;
begin
  if not IsRecord(Topic) then Exit('a topic is not an object');
  Id := TopicId(Topic);
  if Id = '' then Exit('a topic has no id');
  if not Seen.Add(Id) then Exit(Format('topic id %s is used more than once', [Id]));
  Children := Topic.Find('children');
  if Children = nil then Exit('');
  if not IsRecord(Children) then
    Exit(Format('the children of topic %s are not an object', [Id]));
  for I := 0 to Children.Count - 1 do
  begin
    List := Children[I];
    Known := IsKnownKind(Children.Keys[I]);
    if not IsList(List) then
    begin
      if Known then
        Exit(Format('children.%s of topic %s is not a list', [Children.Keys[I], Id]));
      Continue;
    end;
    { A kind of a later version of the format counts where it holds topics. }
    for J := 0 to List.Count - 1 do
      if Known or IsTopic(List[J]) then
      begin
        if Depth + 1 > MaxTopicDepth then
          Exit(Format('topics are nested deeper than %d levels', [MaxTopicDepth]));
        Result := TopicProblem(List[J], Depth + 1, Seen);
        if Result <> '' then Exit;
      end;
  end;
  Result := '';
end;

function ContentProblem(Content: TJson): string;
var
  I: Integer;
  Seen: TIdSet;
begin
  if not IsList(Content) then Exit('the top level is not a list of sheets');
  if Content.Count = 0 then Exit('the file has no sheet');
  for I := 0 to Content.Count - 1 do
  begin
    if not IsRecord(Content[I]) then Exit(Format('sheet %d is not an object', [I]));
    if Content[I].Find('rootTopic') = nil then
      Exit(Format('sheet %d: no central topic', [I]));
    Seen := TIdSet.Create;
    try
      Result := TopicProblem(Content[I].Find('rootTopic'), 0, Seen);
    finally
      Seen.Free;
    end;
    if Result <> '' then Exit(Format('sheet %d: %s', [I, Result]));
  end;
  Result := '';
end;

{ Layouts }

function LayoutFromStructureClass(Value: TJson; out Exact: Boolean): TMapLayout;
const
  Names: array[0..8] of string = ('org.xmind.ui.logic.right', 'org.xmind.ui.logic.left',
    'org.xmind.ui.map', 'org.xmind.ui.map.unbalanced', 'org.xmind.ui.map.clockwise',
    'org.xmind.ui.map.anticlockwise', 'org.xmind.ui.org-chart.down', 'org.xmind.ui.tree.right',
    'org.xmind.ui.timeline.horizontal');
  Layouts: array[0..8] of TMapLayout = (mlRight, mlLeft, mlBoth, mlBoth, mlBoth, mlBoth,
    mlDown, mlTree, mlTimeline);
var
  I: Integer;
begin
  Exact := True;
  if Value = nil then Exit(mlBoth);
  for I := 0 to High(Names) do
    if IsText(Value) and (Value.AsString = Names[I]) then Exit(Layouts[I]);
  Exact := False;
  if TextOf(Value).EndsWith('.right') then Exit(mlRight);
  Result := mlBoth;
end;

function StructureClassForLayout(Layout: TMapLayout): string;
const
  Written: array[TMapLayout] of string = ('org.xmind.ui.logic.right',
    'org.xmind.ui.logic.left', 'org.xmind.ui.map.clockwise', 'org.xmind.ui.org-chart.down',
    'org.xmind.ui.tree.right', 'org.xmind.ui.timeline.horizontal');
begin
  Result := Written[Layout];
end;

{ Notes }

{ The text of a structured note: one line for each paragraph }
function SpansText(Spans: TJson): string;
var
  I: Integer;
begin
  Result := '';
  if not IsList(Spans) then Exit;
  for I := 0 to Spans.Count - 1 do
    if IsText(Member(Spans[I], 'text')) then
      Result := Result + Member(Spans[I], 'text').AsString
    else
      Result := Result + SpansText(Member(Spans[I], 'spans'));
end;

function NoteText(Notes: TJson; out Text: string): Boolean;
var
  Form: TJson;
  I: Integer;
begin
  Text := '';
  Result := True;
  Form := Member(Member(Notes, 'plain'), 'content');
  if IsText(Form) then
  begin
    Text := Form.AsString;
    Exit;
  end;
  Form := Member(Member(Notes, 'realHTML'), 'content');
  if IsText(Form) then
  begin
    Text := HtmlToPlainText(Form.AsString);
    Exit;
  end;
  Result := False;
  Form := Member(Member(Member(Notes, 'html'), 'content'), 'paragraphs');
  if not IsList(Form) then Exit;
  for I := 0 to Form.Count - 1 do
    if IsRecord(Form[I]) then
    begin
      Result := True;
      Text := Text + SpansText(Form[I].Find('spans')) + #10;
    end;
end;

{ Reads "<br>" or "</name>" at a place. Next is the place after it. }
function ReadBreak(const Html: string; At: Integer; out Next: Integer): Boolean;
var
  Size: Integer;
begin
  Result := False;
  if not SameText(Copy(Html, At, 3), '<br') then Exit;
  Next := At + 3;
  while IsBlankAt(Html, Next, Size) do
    Inc(Next, Size);
  if (Next <= Length(Html)) and (Html[Next] = '/') then
    Inc(Next);
  Result := (Next <= Length(Html)) and (Html[Next] = '>');
  Inc(Next);
end;

function ReadBlockEnd(const Html: string; At: Integer; const Names: array of string;
  out Next: Integer): Boolean;
var
  I, Size: Integer;
begin
  Result := False;
  Next := At;
  if Copy(Html, At, 2) <> '</' then Exit;
  for I := 0 to High(Names) do
    if SameText(Copy(Html, At + 2, Length(Names[I])), Names[I]) then
    begin
      Next := At + 2 + Length(Names[I]);
      while IsBlankAt(Html, Next, Size) do
        Inc(Next, Size);
      if (Next <= Length(Html)) and (Html[Next] = '>') then
      begin
        Inc(Next);
        Exit(True);
      end;
    end;
end;

{ The character of "&name;" at a place, or '' }
function ReadEntity(const Text: string; At: Integer; out Next: Integer): string;
var
  Name: string;
  Code: Int64;
  I, Digit: Integer;
  Hex: Boolean;
begin
  Result := '';
  Next := At + 1;
  while (Next <= Length(Text)) and (Text[Next] in ['#', '0'..'9', 'a'..'z', 'A'..'Z']) do
    Inc(Next);
  if (Next > Length(Text)) or (Text[Next] <> ';') then Exit;
  Name := LowerCase(Copy(Text, At + 1, Next - At - 1));
  Inc(Next);
  if Name = 'nbsp' then Exit(' ');
  if Name = 'lt' then Exit('<');
  if Name = 'gt' then Exit('>');
  if Name = 'amp' then Exit('&');
  if Name = 'quot' then Exit('"');
  if Name = 'apos' then Exit('''');
  if (Length(Name) < 2) or (Name[1] <> '#') then Exit;
  Hex := Name[2] = 'x';
  if Hex and (Length(Name) < 3) then Exit;
  Code := 0;
  for I := 2 + Ord(Hex) to Length(Name) do
  begin
    case Name[I] of
      '0'..'9': Digit := Ord(Name[I]) - Ord('0');
      'a'..'f': Digit := Ord(Name[I]) - Ord('a') + 10;
    else
      Exit;
    end;
    if not Hex and (Digit > 9) then Exit;
    if Hex then
      Code := Code * 16 + Digit
    else
      Code := Code * 10 + Digit;
    if Code > $10FFFF then Exit;
  end;
  if Code > 0 then
    Result := Utf8Char(Code);
end;

function HtmlToPlainText(const Html: string): string;
var
  Text, Mark: string;
  At, Next, After, Size: Integer;
begin
  { Breaks become line ends first, except one that only holds an empty block open. }
  Text := '';
  At := 1;
  while At <= Length(Html) do
  begin
    if Html[At] = '<' then
    begin
      if ReadBreak(Html, At, Next) then
      begin
        After := Next;
        while IsBlankAt(Html, After, Size) do
          Inc(After, Size);
        if not ReadBlockEnd(Html, After, ['div', 'p', 'li'], Size) then
          Text := Text + #10;
        At := Next;
        Continue;
      end;
      if ReadBlockEnd(Html, At, ['div', 'p', 'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'tr'],
        Next) then
      begin
        Text := Text + #10;
        At := Next;
        Continue;
      end;
    end;
    Text := Text + Html[At];
    Inc(At);
  end;
  { Other tags go. A "<" that nothing closes stays. }
  Result := '';
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] = '<' then
    begin
      Next := At + 1;
      while (Next <= Length(Text)) and (Text[Next] <> '>') do
        Inc(Next);
      if Next <= Length(Text) then
      begin
        At := Next + 1;
        Continue;
      end;
      Result := Result + Copy(Text, At, MaxInt);
      Break;
    end;
    Result := Result + Text[At];
    Inc(At);
  end;
  Text := Result;
  Result := '';
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] = '&' then
    begin
      Mark := ReadEntity(Text, At, Next);
      if Mark <> '' then
      begin
        Result := Result + Mark;
        At := Next;
        Continue;
      end;
    end;
    Result := Result + Text[At];
    Inc(At);
  end;
end;

{ Ranges, links and widths }

function ParseRange(Value: TJson; out First, Last: Integer): Boolean;
var
  Text: string;
  At: Integer;

  procedure SkipBlanks;
  var
    Size: Integer;
  begin
    while IsBlankAt(Text, At, Size) do
      Inc(At, Size);
  end;

  function Take(Mark: Char): Boolean;
  begin
    SkipBlanks;
    Result := (At <= Length(Text)) and (Text[At] = Mark);
    Inc(At);
  end;

  { Numbers too large for any list are the same as the largest one. }
  function ReadNumber(out Number: Integer): Boolean;
  var
    Sum: Int64;
  begin
    SkipBlanks;
    Result := False;
    Sum := 0;
    while (At <= Length(Text)) and (Text[At] in ['0'..'9']) do
    begin
      Result := True;
      Sum := Sum * 10 + Ord(Text[At]) - Ord('0');
      if Sum > MaxInt then
        Sum := MaxInt;
      Inc(At);
    end;
    Number := Sum;
  end;

begin
  First := 0;
  Last := 0;
  Text := TextOf(Value);
  At := 1;
  Result := Take('(') and ReadNumber(First) and Take(',') and ReadNumber(Last) and Take(')');
  if not Result then Exit;
  SkipBlanks;
  Result := (At > Length(Text)) and (First <= Last);
end;

function FormatRange(First, Last: Integer): string;
begin
  Result := Format('(%d,%d)', [First, Last]);
end;

function StartsText(const Start, Text: string): Boolean;
begin
  Result := SameText(Copy(Text, 1, Length(Start)), Start);
end;

function IsWebLink(const Link: string): Boolean;
begin
  Result := StartsText('http://', Link) or StartsText('https://', Link) or
    StartsText('mailto:', Link);
end;

function IsInternalLink(const Link: string): Boolean;
var
  Text: string;
begin
  Text := TrimBlanks(Link);
  Result := StartsText('xmind:', Text) or StartsText('xap:', Text);
end;

function IsShownLink(const Link: string): Boolean;
begin
  Result := (TrimBlanks(Link) <> '') and not IsInternalLink(Link);
end;

function IsResourceEntry(const Name: string): Boolean;
var
  Rest: string;
  I: Integer;
begin
  Result := False;
  if Copy(Name, 1, Length(ResourceFolder)) <> ResourceFolder then Exit;
  Rest := Copy(Name, Length(ResourceFolder) + 1, MaxInt);
  if Rest = '' then Exit;
  for I := 1 to Length(Rest) do
    if (Rest[I] < ' ') or (Rest[I] in ['\', ':']) then Exit;
  Rest := '/' + Rest + '/';
  Result := (Pos('//', Rest) = 0) and (Pos('/./', Rest) = 0) and (Pos('/../', Rest) = 0);
end;

function TopicWidth(Topic: TJson): Double;
var
  Value: TJson;
begin
  Result := 0;
  Value := Member(Topic, 'customWidth');
  if IsNumber(Value) and (Value.AsNumber > 0) and (Value.AsNumber < 1E300) then
    Result := Value.AsNumber;
end;

initialization
  XmindRandom := DefaultRandom;
end.
