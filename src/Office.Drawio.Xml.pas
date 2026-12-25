{ A small XML tree that keeps places, for the files of diagrams. From xml-tree.ts and codec.ts of
  packages/drawio-model.

  Every node knows where it stands in the text that it was read from, so that a writer can copy
  what nobody touched byte for byte and makes only the rest anew. Nodes are not changed after they
  are read or made: an edit makes a copy, and what was there before stays for undoing. }
unit Office.Drawio.Xml;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs;

type
  EXmlError = class(Exception);

  TXmlAttribute = record
    Name, Value: string;
  end;

  TXmlNode = class;
  TXmlNodes = array of TXmlNode;

  { The text that nodes were read from }
  TXmlSource = class
    Text: string;
  end;

  TXmlNodeKind = (xnElement, xnText, xnMarkup);

  { An element, or anything else as it is written: text, comments, CDATA and so on }
  TXmlNode = class
  public
    Kind: TXmlNodeKind;
    Name: string;
    Attributes: array of TXmlAttribute;
    Items: TXmlNodes;
    { What is written, for all but elements }
    Raw: string;
    { Where it was read, or nil for an element that was made here. The numbers count from 1,
      and an end is the first place behind. }
    Source: TXmlSource;
    Start, StartTagEnd, EndTagStart, Finish: Integer;
    SelfClosing: Boolean;
    { The start tag, or what is inside, is no longer as it was read. }
    TagChanged, ItemsChanged: Boolean;
    { Something that belongs to the node and goes with it }
    Extra: TObject;
    { For who changes nodes: the change that this one was made in }
    Stamp: Int64;
    destructor Destroy; override;
    function Has(const AName: string): Boolean;
    function Attribute(const AName: string): string; overload;
    function Attribute(const AName, Default: string): string; overload;
    { An empty value is a value. Remove takes the attribute away. }
    procedure SetAttribute(const AName, Value: string);
    procedure RemoveAttribute(const AName: string);
    { The first element inside with this name, or nil. No name finds any element. }
    function Child(const AName: string = ''): TXmlNode;
    function IndexOf(Node: TXmlNode): Integer;
    { The text inside, without the space around it }
    function Text: string;
    { As written before, or anew where it was changed }
    function Write: string;
  end;

  { Owns the nodes }
  TXmlPool = class
  private
    FNodes, FSources: TObjectList;
  public
    constructor Create;
    destructor Destroy; override;
    { Raises EXmlError when the text is not well-formed. The result is the root element;
      Nodes is everything at the top. }
    function Parse(const Text: string; out Nodes: TXmlNodes): TXmlNode; overload;
    function Parse(const Text: string): TXmlNode; overload;
    function NewElement(const Name: string; const NamesAndValues: array of string): TXmlNode;
    function NewRaw(const Raw: string; Kind: TXmlNodeKind = xnText): TXmlNode;
    { A copy that can be changed. It has the same nodes inside. }
    function Copy(Node: TXmlNode): TXmlNode;
  end;

procedure AddNode(var Nodes: TXmlNodes; Node: TXmlNode);
procedure InsertNode(var Nodes: TXmlNodes; Index: Integer; Node: TXmlNode);
procedure RemoveNodes(var Nodes: TXmlNodes; Index, Count: Integer);
function IndexOfNode(const Nodes: TXmlNodes; Node: TXmlNode): Integer;
function LastElement(const Nodes: TXmlNodes): Integer;
function WriteNodes(const Nodes: TXmlNodes): string;
{ The space before a node, from the last line feed on. Empty when it follows on the same line. }
function SpaceBefore(const Nodes: TXmlNodes; Index: Integer): string;
{ Adds an element after the last one, with the same space before it. Where there is none,
  Space goes before the element, and an end tag comes on its own line. }
procedure AppendElement(Pool: TXmlPool; var Nodes: TXmlNodes; Node: TXmlNode;
  const Space: string = '');
{ With the space before it }
procedure RemoveElement(var Nodes: TXmlNodes; Node: TXmlNode);

function EscapeAttribute(const Text: string): string;
function DecodeXmlText(const Text: string): string;
function CodePointToUtf8(Code: LongWord): string;
function IsValidUtf8(const Text: string): Boolean;

{ The form in which the files hold packed pages: base64 of the deflated, escaped XML }
function EncodeBase64(const Data: TBytes): string;
{ Leaves out space. Returns False for what is no base64. }
function DecodeBase64(const Text: string; out Data: TBytes): Boolean;
{ encodeURIComponent and decodeURIComponent. The latter raises EXmlError. }
function EncodeUri(const Text: string): string;
function DecodeUri(const Text: string): string;
function PackPage(const Xml: string): string;
{ Raises EXmlError }
function UnpackPage(const Text: string): string;

implementation

uses
  Office.ZipGate, Office.ZipArchive;

const
  { A packed page can say that it is much larger than it is. }
  LargestPage = 512 * 1024 * 1024;

{ TXmlNode }

destructor TXmlNode.Destroy;
begin
  Extra.Free;
  inherited Destroy;
end;

function TXmlNode.Has(const AName: string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Attributes) do
    if Attributes[I].Name = AName then Exit(True);
  Result := False;
end;

function TXmlNode.Attribute(const AName, Default: string): string;
var
  I: Integer;
begin
  for I := 0 to High(Attributes) do
    if Attributes[I].Name = AName then Exit(Attributes[I].Value);
  Result := Default;
end;

function TXmlNode.Attribute(const AName: string): string;
begin
  Result := Attribute(AName, '');
end;

procedure TXmlNode.SetAttribute(const AName, Value: string);
var
  I: Integer;
begin
  for I := 0 to High(Attributes) do
    if Attributes[I].Name = AName then
    begin
      if Attributes[I].Value = Value then Exit;
      Attributes[I].Value := Value;
      TagChanged := True;
      Exit;
    end;
  SetLength(Attributes, Length(Attributes) + 1);
  Attributes[High(Attributes)].Name := AName;
  Attributes[High(Attributes)].Value := Value;
  TagChanged := True;
end;

procedure TXmlNode.RemoveAttribute(const AName: string);
var
  I, J: Integer;
begin
  for I := 0 to High(Attributes) do
    if Attributes[I].Name = AName then
    begin
      for J := I to High(Attributes) - 1 do
        Attributes[J] := Attributes[J + 1];
      SetLength(Attributes, Length(Attributes) - 1);
      TagChanged := True;
      Exit;
    end;
end;

function TXmlNode.Child(const AName: string): TXmlNode;
var
  I: Integer;
begin
  for I := 0 to High(Items) do
    if (Items[I].Kind = xnElement) and ((AName = '') or (Items[I].Name = AName)) then
      Exit(Items[I]);
  Result := nil;
end;

function TXmlNode.IndexOf(Node: TXmlNode): Integer;
begin
  Result := IndexOfNode(Items, Node);
end;

function TXmlNode.Text: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Items) do
    if Items[I].Kind = xnText then
      Result := Result + DecodeXmlText(Items[I].Raw);
  Result := Trim(Result);
end;

function TXmlNode.Write: string;

  function StartTag(Ends: Boolean): string;
  var
    I: Integer;
  begin
    Result := '<' + Name;
    for I := 0 to High(Attributes) do
      Result := Result + ' ' + Attributes[I].Name + '="' +
        EscapeAttribute(Attributes[I].Value) + '"';
    if Ends then
      Result := Result + ' />'
    else
      Result := Result + '>';
  end;

var
  Anew: Boolean;
begin
  if Kind <> xnElement then Exit(Raw);
  if (Source <> nil) and not TagChanged and not ItemsChanged then
    Exit(System.Copy(Source.Text, Start, Finish - Start));
  Anew := (Source = nil) or TagChanged or SelfClosing and (Length(Items) > 0);
  if Length(Items) = 0 then
  begin
    if Anew then Exit(StartTag(True));
    if SelfClosing then Exit(System.Copy(Source.Text, Start, Finish - Start));
  end;
  if Anew then
    Result := StartTag(False)
  else
    Result := System.Copy(Source.Text, Start, StartTagEnd - Start);
  Result := Result + WriteNodes(Items);
  if (Source = nil) or SelfClosing then
    Result := Result + '</' + Name + '>'
  else
    Result := Result + System.Copy(Source.Text, EndTagStart, Finish - EndTagStart);
end;

{ Lists }

procedure AddNode(var Nodes: TXmlNodes; Node: TXmlNode);
begin
  InsertNode(Nodes, Length(Nodes), Node);
end;

procedure InsertNode(var Nodes: TXmlNodes; Index: Integer; Node: TXmlNode);
var
  I: Integer;
begin
  { This also makes the list one of its own when others have it too. }
  SetLength(Nodes, Length(Nodes) + 1);
  for I := High(Nodes) downto Index + 1 do
    Nodes[I] := Nodes[I - 1];
  Nodes[Index] := Node;
end;

procedure RemoveNodes(var Nodes: TXmlNodes; Index, Count: Integer);
var
  I: Integer;
begin
  Nodes := System.Copy(Nodes);
  for I := Index to High(Nodes) - Count do
    Nodes[I] := Nodes[I + Count];
  SetLength(Nodes, Length(Nodes) - Count);
end;

function IndexOfNode(const Nodes: TXmlNodes; Node: TXmlNode): Integer;
begin
  for Result := 0 to High(Nodes) do
    if Nodes[Result] = Node then Exit;
  Result := -1;
end;

function LastElement(const Nodes: TXmlNodes): Integer;
begin
  for Result := High(Nodes) downto 0 do
    if Nodes[Result].Kind = xnElement then Exit;
  Result := -1;
end;

function WriteNodes(const Nodes: TXmlNodes): string;
var
  Parts: array of string;
  I, Size, At: Integer;
begin
  SetLength(Parts, Length(Nodes));
  Size := 0;
  for I := 0 to High(Nodes) do
  begin
    Parts[I] := Nodes[I].Write;
    Inc(Size, Length(Parts[I]));
  end;
  SetLength(Result, Size);
  At := 1;
  for I := 0 to High(Parts) do
    if Parts[I] <> '' then
    begin
      Move(Parts[I][1], Result[At], Length(Parts[I]));
      Inc(At, Length(Parts[I]));
    end;
end;

function IsSpace(Node: TXmlNode): Boolean;
begin
  Result := (Node.Kind = xnText) and (Trim(Node.Raw) = '');
end;

function SpaceBefore(const Nodes: TXmlNodes; Index: Integer): string;
var
  At: Integer;
begin
  Result := '';
  if (Index < 1) or not IsSpace(Nodes[Index - 1]) then Exit;
  At := LastDelimiter(#10, Nodes[Index - 1].Raw);
  if At > 0 then
    Result := System.Copy(Nodes[Index - 1].Raw, At, MaxInt);
end;

procedure AppendElement(Pool: TXmlPool; var Nodes: TXmlNodes; Node: TXmlNode;
  const Space: string);
var
  Last, I: Integer;
  Before, After: string;
  HasText: Boolean;
begin
  Last := LastElement(Nodes);
  Before := Space;
  if Last >= 0 then
    Before := SpaceBefore(Nodes, Last);
  if Before = '' then
  begin
    InsertNode(Nodes, Last + 1, Node);
    Exit;
  end;
  HasText := False;
  for I := 0 to High(Nodes) do
    if Nodes[I].Kind = xnText then
      HasText := True;
  InsertNode(Nodes, Last + 1, Pool.NewRaw(Before));
  InsertNode(Nodes, Last + 2, Node);
  if (Last < 0) and not HasText then
  begin
    After := #10;
    if Length(Before) > 2 then
      After := System.Copy(Before, 1, Length(Before) - 2);
    InsertNode(Nodes, 2, Pool.NewRaw(After));
  end;
end;

procedure RemoveElement(var Nodes: TXmlNodes; Node: TXmlNode);
var
  Index: Integer;
begin
  Index := IndexOfNode(Nodes, Node);
  if Index < 0 then Exit;
  if (Index > 0) and IsSpace(Nodes[Index - 1]) then
    RemoveNodes(Nodes, Index - 1, 2)
  else
    RemoveNodes(Nodes, Index, 1);
end;

{ TXmlPool }

constructor TXmlPool.Create;
begin
  inherited Create;
  FNodes := TObjectList.Create(True);
  FSources := TObjectList.Create(True);
end;

destructor TXmlPool.Destroy;
begin
  FNodes.Free;
  FSources.Free;
  inherited Destroy;
end;

function TXmlPool.NewElement(const Name: string;
  const NamesAndValues: array of string): TXmlNode;
var
  I: Integer;
begin
  Result := TXmlNode.Create;
  FNodes.Add(Result);
  Result.Kind := xnElement;
  Result.Name := Name;
  for I := 0 to Length(NamesAndValues) div 2 - 1 do
    Result.SetAttribute(NamesAndValues[I * 2], NamesAndValues[I * 2 + 1]);
end;

function TXmlPool.NewRaw(const Raw: string; Kind: TXmlNodeKind): TXmlNode;
begin
  Result := TXmlNode.Create;
  FNodes.Add(Result);
  Result.Kind := Kind;
  Result.Raw := Raw;
end;

function TXmlPool.Copy(Node: TXmlNode): TXmlNode;
begin
  Result := TXmlNode.Create;
  FNodes.Add(Result);
  Result.Kind := Node.Kind;
  Result.Name := Node.Name;
  Result.Attributes := System.Copy(Node.Attributes);
  Result.Items := System.Copy(Node.Items);
  Result.Raw := Node.Raw;
  Result.Source := Node.Source;
  Result.Start := Node.Start;
  Result.StartTagEnd := Node.StartTagEnd;
  Result.EndTagStart := Node.EndTagStart;
  Result.Finish := Node.Finish;
  Result.SelfClosing := Node.SelfClosing;
  Result.TagChanged := Node.TagChanged;
  Result.ItemsChanged := Node.ItemsChanged;
end;

function TXmlPool.Parse(const Text: string): TXmlNode;
var
  Nodes: TXmlNodes;
begin
  Result := Parse(Text, Nodes);
end;

const
  Spaces = [#9, #10, #13, ' '];
  NameStarts = ['A'..'Z', 'a'..'z', '_', ':', #$80..#$FF];
  NameLetters = NameStarts + ['0'..'9', '-', '.'];

type
  { An element that is still open, and how many nodes it has. A list that grows by one each time
    would take long for a page with many cells. }
  TOpenElement = record
    Node: TXmlNode;
    Count: Integer;
  end;

function TXmlPool.Parse(const Text: string; out Nodes: TXmlNodes): TXmlNode;
var
  Source: TXmlSource;
  { The first one is no element, and holds what is at the top. }
  Open: array of TOpenElement;
  Depth, At, Size, First: Integer;
  Root: TXmlNode;
  SeenDoctype: Boolean;

  procedure Fail(const Why: string);
  var
    Line, I: Integer;
  begin
    Line := 1;
    for I := 1 to At - 1 do
      if (I <= Size) and (Text[I] = #10) then
        Inc(Line);
    raise EXmlError.CreateFmt('%d: %s', [Line, Why]);
  end;

  procedure Put(Node: TXmlNode);
  var
    Parent: TXmlNode;
  begin
    Parent := Open[Depth].Node;
    if Open[Depth].Count = Length(Parent.Items) then
      SetLength(Parent.Items, Open[Depth].Count * 2 + 4);
    Parent.Items[Open[Depth].Count] := Node;
    Inc(Open[Depth].Count);
  end;

  function Follows(const What: string): Boolean;
  begin
    Result := CompareByte(Text[At], What[1], Length(What)) = 0;
  end;

  { The place behind What }
  function PlaceAfter(const What: string; From: Integer): Integer;
  begin
    Result := Pos(What, Text, From);
    if Result = 0 then
      Fail('something is not closed');
    Inc(Result, Length(What));
  end;

  function ReadName: string;
  var
    Begins: Integer;
  begin
    Begins := At;
    if (At > Size) or not (Text[At] in NameStarts) then
      Fail('a name is missing');
    while (At <= Size) and (Text[At] in NameLetters) do
      Inc(At);
    Result := System.Copy(Text, Begins, At - Begins);
  end;

  procedure SkipSpace;
  begin
    while (At <= Size) and (Text[At] in Spaces) do
      Inc(At);
  end;

  { Text between tags: only its references are checked. }
  procedure CheckText(From, Behind: Integer);
  var
    I, Ends: Integer;
    Name: string;
  begin
    I := From;
    while I < Behind do
    begin
      case Text[I] of
        #0..#8, #11, #12, #14..#31: Fail('a sign that is not allowed');
        '&':
          begin
            Ends := Pos(';', Text, I);
            if (Ends = 0) or (Ends >= Behind) then
              Fail('an entity is not closed');
            Name := System.Copy(Text, I, Ends - I + 1);
            if DecodeXmlText(Name) = Name then
              Fail('an entity that is not known: ' + Name);
            I := Ends;
          end;
        ']':
          if (I + 2 < Behind) and (Text[I + 1] = ']') and (Text[I + 2] = '>') then
            Fail(']]> in the text');
      end;
      Inc(I);
    end;
  end;

  { A value: line feeds and tabs become blanks unless they are written as references. }
  function ReadValue: string;
  var
    Quote: Char;
    Begins, I: Integer;
  begin
    if (At > Size) or not (Text[At] in ['"', '''']) then
      Fail('a value is not in quotes');
    Quote := Text[At];
    Inc(At);
    Begins := At;
    while (At <= Size) and (Text[At] <> Quote) do
    begin
      if Text[At] = '<' then
        Fail('< in a value');
      Inc(At);
    end;
    if At > Size then
      Fail('a value is not closed');
    CheckText(Begins, At);
    Result := System.Copy(Text, Begins, At - Begins);
    if Pos(#13#10, Result) > 0 then
      Result := StringReplace(Result, #13#10, ' ', [rfReplaceAll]);
    for I := 1 to Length(Result) do
      if Result[I] in [#9, #10, #13] then
        Result[I] := ' ';
    if Pos('&', Result) > 0 then
      Result := DecodeXmlText(Result);
    Inc(At);
  end;

  procedure ReadStartTag;
  var
    Node: TXmlNode;
    Spaced: Boolean;
    Name: string;
  begin
    if (Depth = 0) and (Root <> nil) then
      Fail('a second element at the top');
    Node := TXmlNode.Create;
    FNodes.Add(Node);
    Node.Source := Source;
    Node.Start := At;
    Inc(At);
    Node.Name := ReadName;
    repeat
      Spaced := (At <= Size) and (Text[At] in Spaces);
      SkipSpace;
      if At > Size then
        Fail('a tag is not closed');
      if Text[At] = '>' then
      begin
        Inc(At);
        Break;
      end;
      if (Text[At] = '/') and (At < Size) and (Text[At + 1] = '>') then
      begin
        Node.SelfClosing := True;
        Inc(At, 2);
        Break;
      end;
      if not Spaced then
        Fail('no space before an attribute');
      Name := ReadName;
      if Node.Has(Name) then
        Fail('an attribute is there twice: ' + Name);
      SkipSpace;
      if (At > Size) or (Text[At] <> '=') then
        Fail('an attribute has no value: ' + Name);
      Inc(At);
      SkipSpace;
      Node.SetAttribute(Name, ReadValue);
    until False;
    Node.TagChanged := False;
    Node.StartTagEnd := At;
    Node.EndTagStart := At;
    Node.Finish := At;
    Put(Node);
    if Depth = 0 then
      Root := Node;
    if Node.SelfClosing then Exit;
    Inc(Depth);
    if Depth > High(Open) then
      SetLength(Open, Depth * 2 + 1);
    Open[Depth].Node := Node;
    Open[Depth].Count := 0;
  end;

  procedure ReadEndTag;
  var
    Begins: Integer;
    Name: string;
  begin
    Begins := At;
    Inc(At, 2);
    Name := ReadName;
    SkipSpace;
    if (At > Size) or (Text[At] <> '>') then
      Fail('an end tag is not closed');
    Inc(At);
    if (Depth = 0) or (Open[Depth].Node.Name <> Name) then
      Fail('an end tag that nothing begins: ' + Name);
    with Open[Depth].Node do
    begin
      SetLength(Items, Open[Depth].Count);
      EndTagStart := Begins;
      Finish := At;
    end;
    Dec(Depth);
  end;

var
  Top: TXmlNode;
begin
  Source := TXmlSource.Create;
  FSources.Add(Source);
  Source.Text := Text;
  Size := Length(Text);
  Root := nil;
  Top := TXmlNode.Create;
  FNodes.Add(Top);
  SetLength(Open, 16);
  Open[0].Node := Top;
  Open[0].Count := 0;
  Depth := 0;
  At := 1;
  SeenDoctype := False;
  while At <= Size do
  begin
    First := At;
    if Text[At] <> '<' then
    begin
      At := Pos('<', Text, At);
      if At = 0 then
        At := Size + 1;
      CheckText(First, At);
      if (Depth = 0) and (Trim(System.Copy(Text, First, At - First)) <> '') then
        Fail('text outside of the root element');
      Put(NewRaw(System.Copy(Text, First, At - First)));
    end
    else if Follows('</') then
      ReadEndTag
    else if Follows('<!--') then
    begin
      At := PlaceAfter('--', At + 4);
      if (At > Size) or (Text[At] <> '>') then
        Fail('-- in a comment');
      Inc(At);
      Put(NewRaw(System.Copy(Text, First, At - First), xnMarkup));
    end
    else if Follows('<![CDATA[') then
    begin
      if Depth = 0 then
        Fail('text outside of the root element');
      At := PlaceAfter(']]>', At);
      Put(NewRaw(System.Copy(Text, First, At - First), xnMarkup));
    end
    else if Follows('<?') then
    begin
      if Follows('<?xml ') and (At > 1) then
        Fail('the declaration does not come first');
      At := PlaceAfter('?>', At);
      Put(NewRaw(System.Copy(Text, First, At - First), xnMarkup));
    end
    else if Follows('<!DOCTYPE') then
    begin
      if SeenDoctype or (Root <> nil) then
        Fail('a doctype in a wrong place');
      SeenDoctype := True;
      while (At <= Size) and (Text[At] <> '>') do
      begin
        if Text[At] = '[' then
          At := PlaceAfter(']', At)
        else
          Inc(At);
      end;
      if At > Size then
        Fail('the doctype is not closed');
      Inc(At);
      Put(NewRaw(System.Copy(Text, First, At - First), xnMarkup));
    end
    else
      ReadStartTag;
  end;
  if Depth > 0 then
    Fail('an element is not closed: ' + Open[Depth].Node.Name);
  if Root = nil then
    Fail('no root element');
  SetLength(Top.Items, Open[0].Count);
  Nodes := Top.Items;
  Result := Root;
end;

{ Text }

function CodePointToUtf8(Code: LongWord): string;
begin
  if Code < $80 then
    Result := Chr(Code)
  else if Code < $800 then
    Result := Chr($C0 or (Code shr 6)) + Chr($80 or (Code and $3F))
  else if Code < $10000 then
    Result := Chr($E0 or (Code shr 12)) + Chr($80 or ((Code shr 6) and $3F)) +
      Chr($80 or (Code and $3F))
  else
    Result := Chr($F0 or (Code shr 18)) + Chr($80 or ((Code shr 12) and $3F)) +
      Chr($80 or ((Code shr 6) and $3F)) + Chr($80 or (Code and $3F));
end;

{ How many bytes the sign at this place has, or 0 when it is broken }
function Utf8Length(const Text: string; At: Integer): Integer;
var
  I: Integer;
begin
  case Text[At] of
    #0..#$7F: Exit(1);
    #$C2..#$DF: Result := 2;
    #$E0..#$EF: Result := 3;
    #$F0..#$F4: Result := 4;
  else
    Exit(0);
  end;
  if At + Result - 1 > Length(Text) then Exit(0);
  for I := At + 1 to At + Result - 1 do
    if (Ord(Text[I]) and $C0) <> $80 then Exit(0);
  { Written longer than needed, half of a pair, or beyond the last sign }
  case Text[At] of
    #$E0: if Text[At + 1] < #$A0 then Result := 0;
    #$ED: if Text[At + 1] > #$9F then Result := 0;
    #$F0: if Text[At + 1] < #$90 then Result := 0;
    #$F4: if Text[At + 1] > #$8F then Result := 0;
  end;
end;

function IsValidUtf8(const Text: string): Boolean;
var
  At, Size: Integer;
begin
  At := 1;
  while At <= Length(Text) do
  begin
    Size := Utf8Length(Text, At);
    if Size = 0 then Exit(False);
    Inc(At, Size);
  end;
  Result := True;
end;

function EscapeAttribute(const Text: string): string;
var
  I, Size: Integer;
begin
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    Size := 1;
    case Text[I] of
      '&': Result := Result + '&amp;';
      '<': Result := Result + '&lt;';
      '>': Result := Result + '&gt;';
      '"': Result := Result + '&quot;';
      #10: Result := Result + '&#xa;';
      #13: Result := Result + '&#xd;';
      #9: Result := Result + '&#x9;';
      { What XML does not allow is left out. }
      #0..#8, #11, #12, #14..#31: ;
      #$80..#$FF:
        begin
          Size := Utf8Length(Text, I);
          if Size = 0 then
            Size := 1
          else if (Text[I] <> #$EF) or (Text[I + 1] <> #$BF) or not (Text[I + 2] in [#$BE, #$BF]) then
            Result := Result + System.Copy(Text, I, Size);
        end;
    else
      Result := Result + Text[I];
    end;
    Inc(I, Size);
  end;
end;

function DecodeXmlText(const Text: string): string;
var
  I, Ends, Code: Integer;
  Name: string;

  function DecodeName(out Sign: string): Boolean;
  var
    J: Integer;
  begin
    Result := True;
    if Name = 'amp' then Sign := '&'
    else if Name = 'lt' then Sign := '<'
    else if Name = 'gt' then Sign := '>'
    else if Name = 'quot' then Sign := '"'
    else if Name = 'apos' then Sign := ''''
    else
    begin
      Result := False;
      if (Length(Name) < 2) or (Length(Name) > 10) or (Name[1] <> '#') then Exit;
      if Name[2] = 'x' then
      begin
        for J := 3 to Length(Name) do
          if not (Name[J] in ['0'..'9', 'a'..'f', 'A'..'F']) then Exit;
        Result := TryStrToInt('$' + System.Copy(Name, 3, 20), Code);
      end
      else
      begin
        for J := 2 to Length(Name) do
          if not (Name[J] in ['0'..'9']) then Exit;
        Result := TryStrToInt(System.Copy(Name, 2, 20), Code);
      end;
      Result := Result and (Code > 0) and (Code <= $10FFFF) and
        ((Code < $D800) or (Code > $DFFF));
      if Result then
        Sign := CodePointToUtf8(Code);
    end;
  end;

var
  Sign: string;
begin
  if Pos('&', Text) = 0 then Exit(Text);
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    if Text[I] = '&' then
    begin
      Ends := Pos(';', Text, I);
      Name := '';
      if (Ends > 0) and (Ends - I < 13) then
        Name := System.Copy(Text, I + 1, Ends - I - 1);
      if (Name <> '') and DecodeName(Sign) then
      begin
        Result := Result + Sign;
        I := Ends + 1;
        Continue;
      end;
    end;
    Result := Result + Text[I];
    Inc(I);
  end;
end;

{ Packed pages }

const
  Letters: string = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function EncodeBase64(const Data: TBytes): string;
var
  I, At, Rest: Integer;
  Value: LongWord;
begin
  SetLength(Result, (Length(Data) + 2) div 3 * 4);
  At := 1;
  I := 0;
  while I < Length(Data) do
  begin
    Rest := Length(Data) - I;
    Value := Data[I] shl 16;
    if Rest > 1 then
      Value := Value or (Data[I + 1] shl 8);
    if Rest > 2 then
      Value := Value or Data[I + 2];
    Result[At] := Letters[Value shr 18 + 1];
    Result[At + 1] := Letters[Value shr 12 and 63 + 1];
    Result[At + 2] := '=';
    Result[At + 3] := '=';
    if Rest > 1 then
      Result[At + 2] := Letters[Value shr 6 and 63 + 1];
    if Rest > 2 then
      Result[At + 3] := Letters[Value and 63 + 1];
    Inc(At, 4);
    Inc(I, 3);
  end;
end;

function DecodeBase64(const Text: string; out Data: TBytes): Boolean;
var
  I, Count, Used, Ends, Bits, Digit: Integer;
  Value: LongWord;
begin
  Result := False;
  Data := nil;
  Ends := Length(Text);
  while (Ends > 0) and (Text[Ends] in Spaces + ['=']) do
    Dec(Ends);
  SetLength(Data, Ends div 4 * 3 + 3);
  Count := 0;
  Used := 0;
  Bits := 0;
  Value := 0;
  for I := 1 to Ends do
  begin
    case Text[I] of
      'A'..'Z': Digit := Ord(Text[I]) - Ord('A');
      'a'..'z': Digit := Ord(Text[I]) - Ord('a') + 26;
      '0'..'9': Digit := Ord(Text[I]) - Ord('0') + 52;
      '+': Digit := 62;
      '/': Digit := 63;
      #9..#13, ' ': Continue;
    else
      Data := nil;
      Exit;
    end;
    Inc(Used);
    Value := (Value shl 6 or LongWord(Digit)) and $FFFF;
    Inc(Bits, 6);
    if Bits >= 8 then
    begin
      Dec(Bits, 8);
      Data[Count] := Value shr Bits and $FF;
      Inc(Count);
    end;
  end;
  SetLength(Data, Count);
  Result := Used mod 4 <> 1;
end;

function EncodeUri(const Text: string): string;
const
  Hex: string = '0123456789ABCDEF';
var
  I, At: Integer;
begin
  SetLength(Result, Length(Text) * 3);
  At := 1;
  for I := 1 to Length(Text) do
    if Text[I] in ['A'..'Z', 'a'..'z', '0'..'9', '-', '_', '.', '!', '~', '*', '''', '(', ')'] then
    begin
      Result[At] := Text[I];
      Inc(At);
    end
    else
    begin
      Result[At] := '%';
      Result[At + 1] := Hex[Ord(Text[I]) shr 4 + 1];
      Result[At + 2] := Hex[Ord(Text[I]) and 15 + 1];
      Inc(At, 3);
    end;
  SetLength(Result, At - 1);
end;

function DecodeUri(const Text: string): string;
var
  I, At, Code: Integer;
begin
  SetLength(Result, Length(Text));
  I := 1;
  At := 1;
  while I <= Length(Text) do
  begin
    Result[At] := Text[I];
    if Text[I] = '%' then
    begin
      if (I + 2 > Length(Text)) or not (Text[I + 1] in ['0'..'9', 'a'..'f', 'A'..'F']) or
        not TryStrToInt('$' + System.Copy(Text, I + 1, 2), Code) then
        raise EXmlError.Create('URI malformed');
      Result[At] := Chr(Code);
      Inc(I, 2);
    end;
    Inc(I);
    Inc(At);
  end;
  SetLength(Result, At - 1);
  if not IsValidUtf8(Result) then
    raise EXmlError.Create('URI malformed');
end;

function PackPage(const Xml: string): string;
begin
  Result := EncodeBase64(DeflateRaw(BytesOfText(EncodeUri(Xml))));
end;

function UnpackPage(const Text: string): string;
var
  Bytes, Data: TBytes;
  Seen: Int64;
  Crc: LongWord;
begin
  if not DecodeBase64(Text, Bytes) or (Length(Bytes) = 0) then
    raise EXmlError.Create('the page is not base64');
  if InflateRaw(@Bytes[0], Length(Bytes), LargestPage, True, Data, Seen, Crc) <> irOk then
    raise EXmlError.Create('the page is broken');
  Result := DecodeUri(TextOfBytes(Data));
end;

end.
