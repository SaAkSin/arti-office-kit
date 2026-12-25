{ One chapter of a book: which pieces of it can be edited, what they say, and the edits. From
  blocks.ts, notation.ts, marks.ts, edits.ts, ranges.ts and text.ts of packages/epub-engine.

  A block is an element for text, such as p or td, that has nothing but text and elements within
  a line. Every edit replaces pieces of the source, so that all the rest stays byte for byte.

  In the notation of a block, bold is <b>, italic is <i> and an end of a line is <br/>. Any other
  element is a numbered placeholder, <x1>...</x1> or <x1/>, that is put back as it was. }
unit Office.Epub.Chapter;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Epub.Xml;

type
  EEpubEdit = class(Exception);

  { Places count from 1, and Finish is the first one behind. }
  TEpubRange = record
    Start, Finish: Integer;
    Text: string;
  end;
  TEpubRanges = array of TEpubRange;

  TEpubBlock = record
    Node: TEpubNode;
    { The local name: p, h1, li, td and so on }
    Kind: string;
    { It can be split, merged, added and deleted. The others only take text. }
    IsFlowing: Boolean;
    { What is between the tags }
    From, Till: Integer;
  end;

  TNoteKind = (ntText, ntBold, ntItalic, ntBreak, ntHole);

  { Text with bold, italic, ends of lines and holes for all else }
  TNoteNode = class
  public
    Kind: TNoteKind;
    Text: string;
    { Which of the marks in the source this is, from 0, or -1 for a new one. For holes, the number }
    Number: Integer;
    { A hole without anything inside }
    IsEmpty: Boolean;
    Items: TFPObjectList;
    constructor Create(AKind: TNoteKind);
    destructor Destroy; override;
    function Add(AKind: TNoteKind): TNoteNode;
    procedure AddText(const AText: string);
  end;

  TEpubMark = record
    StartTag, EndTag: string;
    { Of holes: all of it, and whether nothing is inside }
    Outer: string;
    IsEmpty: Boolean;
  end;

  { What stands behind the notation of a block }
  TEpubMarks = record
    Holes, Bold, Italic: array of TEpubMark;
    Breaks: array of string;
  end;

  TEpubChapter = class
  private
    FSource: string;
    FRoot: TEpubNode;
    FHasDoctype, FIsBroken: Boolean;
    FProblem: string;
    procedure Collect(Node: TEpubNode);
    function Encode(Node: TEpubNode; DropRuby: Boolean; var Marks: TEpubMarks): TNoteNode;
    function Sibling(Index: Integer; Step: Integer; SkipsOthers: Boolean): Integer;
    procedure Locate(Index, Offset: Integer; CountsBreaks: Boolean; out Place: Integer;
      out Open: TEpubNodes; out InCData: Boolean);
    function InnerRange(Index: Integer; const Markup: string): TEpubRanges;
  public
    Blocks: array of TEpubBlock;
    constructor Create(const Source: string);
    destructor Destroy; override;
    { With a number for each hole that is in the text }
    function Notation(Index: Integer; out Marks: TEpubMarks; DropRuby: Boolean = False): string;
      overload;
    function Notation(Index: Integer): string; overload;
    { The letters that offsets count, from 0. Breaks count one when CountsBreaks is set, as
      cursors do; so do pictures and other things that are no text. }
    function PlainText(Index: Integer; CountsBreaks: Boolean = False): string;
    { Edits. Each gives the pieces to replace, and raises EEpubEdit when it cannot be. }
    function Replace(Index: Integer; const Notation: string;
      DropRuby: Boolean = False): TEpubRanges;
    function InsertAfter(Index: Integer; const Notation: string): TEpubRanges;
    function Delete(Index: Integer): TEpubRanges;
    function Split(Index, Offset: Integer; CountsBreaks: Boolean = False): TEpubRanges;
    function MergeNext(Index: Integer): TEpubRanges;
    function MergePrevious(Index: Integer): TEpubRanges;
    { The block that MergeNext or MergePrevious would take, or -1 }
    function Neighbour(Index, Step: Integer): Integer;
    function LineBreak(Index, Offset: Integer; CountsBreaks: Boolean = False): TEpubRanges;
    function ToggleMark(Index: Integer; IsBold: Boolean; Start, Finish: Integer): TEpubRanges;
    { For writing: letters at a place, and a piece without its letters. Offsets count breaks. }
    function TypeText(Index, Offset: Integer; const Text: string): TEpubRanges;
    { With KeepsTags the elements stay though nothing is left in them. }
    function Erase(Index, Start, Finish: Integer; KeepsTags: Boolean = False): TEpubRanges;
    { The number of the block that is this element, or -1 }
    function IndexOf(Node: TEpubNode): Integer;
    property Source: string read FSource;
    { Also of a broken chapter, read as browsers do }
    property Root: TEpubNode read FRoot;
    { It is no XML, and is only shown. }
    property IsBroken: Boolean read FIsBroken;
    property Problem: string read FProblem;
  end;

function ApplyRanges(const Source: string; const Ranges: TEpubRanges): string;
{ Whether an answer that is written in the notation fits. Problem says why not. }
function CheckNotation(const Text: string; const Marks: TEpubMarks; out Problem: string): Boolean;
{ In the order of reading: headings with #, blocks with an empty line between, cells with tabs }
function ChapterText(const Source: string): string;
{ Elements that are no text: pictures, formulas and code }
function IsOpaque(const Name: string): Boolean;
function IsBlockLevel(const Name: string): Boolean;
function EscapeText(const Text: string): string;
{ The same without the signs that XML does not have }
function EscapeXml(const Text: string): string;

implementation

uses
  Math;

const
  FlowingKinds = ' p h1 h2 h3 h4 h5 h6 li blockquote div ';
  FixedKinds = ' td th figcaption dt dd ';
  BlockNames = ' address article aside blockquote body caption center col colgroup dd details ' +
    'dialog dir div dl dt fieldset figcaption figure footer form h1 h2 h3 h4 h5 h6 head header ' +
    'hgroup hr html legend li main menu nav ol p pre section summary table tbody td tfoot th ' +
    'thead tr ul ';
  OpaqueNames = ' svg math script style template ';

function InList(const Name, List: string): Boolean;
begin
  Result := (Name <> '') and (Pos(' ' + Name + ' ', List) > 0);
end;

function IsOpaque(const Name: string): Boolean;
begin
  Result := InList(Name, OpaqueNames);
end;

function IsBlockLevel(const Name: string): Boolean;
begin
  Result := InList(Name, BlockNames);
end;

function EscapeText(const Text: string): string;
begin
  Result := StringReplace(StringReplace(StringReplace(Text, '&', '&amp;', [rfReplaceAll]), '<',
    '&lt;', [rfReplaceAll]), '>', '&gt;', [rfReplaceAll]);
end;

function EscapeXml(const Text: string): string;
var
  I, N: Integer;
begin
  SetLength(Result, Length(Text));
  N := 0;
  for I := 1 to Length(Text) do
    if not (Text[I] in [#0..#8, #11, #12, #14..#31]) then
    begin
      Inc(N);
      Result[N] := Text[I];
    end;
  SetLength(Result, N);
  Result := StringReplace(StringReplace(Result, #$EF#$BF#$BE, '', [rfReplaceAll]),
    #$EF#$BF#$BF, '', [rfReplaceAll]);
  Result := EscapeText(Result);
end;

function OneRange(Start, Finish: Integer; const Text: string): TEpubRange;
begin
  Result.Start := Start;
  Result.Finish := Finish;
  Result.Text := Text;
end;

procedure AddRange(var Ranges: TEpubRanges; Start, Finish: Integer; const Text: string);
begin
  SetLength(Ranges, Length(Ranges) + 1);
  Ranges[High(Ranges)] := OneRange(Start, Finish, Text);
end;

function ApplyRanges(const Source: string; const Ranges: TEpubRanges): string;
var
  List: TEpubRanges;
  I, K, P: Integer;
  R: TEpubRange;
begin
  List := Copy(Ranges);
  for I := 1 to High(List) do
  begin
    R := List[I];
    K := I - 1;
    while (K >= 0) and ((List[K].Start > R.Start) or (List[K].Start = R.Start) and
      (List[K].Finish > R.Finish)) do
    begin
      List[K + 1] := List[K];
      Dec(K);
    end;
    List[K + 1] := R;
  end;
  Result := '';
  P := 1;
  for I := 0 to High(List) do
  begin
    if (List[I].Start < P) or (List[I].Finish < List[I].Start) or
      (List[I].Finish > Length(Source) + 1) then
      raise EEpubEdit.Create('ranges overlap or are out of bounds');
    Result := Result + Copy(Source, P, List[I].Start - P) + List[I].Text;
    P := List[I].Finish;
  end;
  Result := Result + Copy(Source, P, MaxInt);
end;

{ TNoteNode }

constructor TNoteNode.Create(AKind: TNoteKind);
begin
  inherited Create;
  Kind := AKind;
  Number := -1;
  Items := TFPObjectList.Create(True);
end;

destructor TNoteNode.Destroy;
begin
  Items.Free;
  inherited;
end;

function TNoteNode.Add(AKind: TNoteKind): TNoteNode;
begin
  Result := TNoteNode.Create(AKind);
  Items.Add(Result);
end;

procedure TNoteNode.AddText(const AText: string);
begin
  if AText = '' then Exit;
  if (Items.Count > 0) and (TNoteNode(Items.Last).Kind = ntText) then
    TNoteNode(Items.Last).Text := TNoteNode(Items.Last).Text + AText
  else
    Add(ntText).Text := AText;
end;

function NotationOf(Node: TNoteNode): string;
var
  I: Integer;
  Item: TNoteNode;
begin
  Result := '';
  for I := 0 to Node.Items.Count - 1 do
  begin
    Item := TNoteNode(Node.Items[I]);
    case Item.Kind of
      ntText: Result := Result + EscapeText(Item.Text);
      ntBreak: Result := Result + '<br/>';
      ntBold: Result := Result + '<b>' + NotationOf(Item) + '</b>';
      ntItalic: Result := Result + '<i>' + NotationOf(Item) + '</i>';
      ntHole:
        if Item.IsEmpty then
          Result := Result + '<x' + IntToStr(Item.Number) + '/>'
        else
          Result := Result + '<x' + IntToStr(Item.Number) + '>' + NotationOf(Item) + '</x' +
            IntToStr(Item.Number) + '>';
    end;
  end;
end;

function MarkupOf(Node: TNoteNode; const Marks: TEpubMarks): string;
var
  I: Integer;
  Item: TNoteNode;
begin
  Result := '';
  for I := 0 to Node.Items.Count - 1 do
  begin
    Item := TNoteNode(Node.Items[I]);
    case Item.Kind of
      ntText: Result := Result + EscapeXml(Item.Text);
      ntBreak:
        if Item.Number < 0 then
          Result := Result + '<br/>'
        else
          Result := Result + Marks.Breaks[Item.Number];
      ntBold:
        if Item.Number < 0 then
          Result := Result + '<strong>' + MarkupOf(Item, Marks) + '</strong>'
        else
          Result := Result + Marks.Bold[Item.Number].StartTag + MarkupOf(Item, Marks) +
            Marks.Bold[Item.Number].EndTag;
      ntItalic:
        if Item.Number < 0 then
          Result := Result + '<em>' + MarkupOf(Item, Marks) + '</em>'
        else
          Result := Result + Marks.Italic[Item.Number].StartTag + MarkupOf(Item, Marks) +
            Marks.Italic[Item.Number].EndTag;
      ntHole:
        if Item.IsEmpty then
          Result := Result + Marks.Holes[Item.Number - 1].Outer
        else
          Result := Result + Marks.Holes[Item.Number - 1].StartTag + MarkupOf(Item, Marks) +
            Marks.Holes[Item.Number - 1].EndTag;
    end;
  end;
end;

{ Reads the notation. Problem is empty when it is right. }
function ReadNotation(const Text: string; AllowsHoles: Boolean; out Problem: string): TNoteNode;
var
  P, E: Integer;
  Stack: array of TNoteNode;
  Pending, Tag, Name: string;
  Node: TNoteNode;

  function Top: TNoteNode;
  begin
    Result := Stack[High(Stack)];
  end;

  procedure Flush;
  begin
    Top.AddText(Pending);
    Pending := '';
  end;

  function NameOf(Node: TNoteNode): string;
  begin
    case Node.Kind of
      ntBold: Result := 'b';
      ntItalic: Result := 'i';
    else
      Result := 'x' + IntToStr(Node.Number);
    end;
  end;

  { x and a number without a zero in front }
  function IsHole(const Name: string): Boolean;
  var
    I: Integer;
  begin
    Result := (Length(Name) > 1) and (Length(Name) < 9) and (Name[1] = 'x') and
      (Name[2] in ['1'..'9']);
    for I := 3 to Length(Name) do
      Result := Result and (Name[I] in ['0'..'9']);
  end;

  procedure Open(Kind: TNoteKind);
  begin
    Node := Top.Add(Kind);
    SetLength(Stack, Length(Stack) + 1);
    Stack[High(Stack)] := Node;
  end;

begin
  Problem := '';
  Result := TNoteNode.Create(ntText);
  SetLength(Stack, 1);
  Stack[0] := Result;
  P := 1;
  Pending := '';
  while P <= Length(Text) do
  begin
    if Text[P] = '&' then
    begin
      E := P + 1;
      while (E <= Length(Text)) and (Text[E] in ['a'..'z', 'A'..'Z', '0'..'9', '#']) do
        Inc(E);
      Name := '';
      if (E <= Length(Text)) and (Text[E] = ';') then
        Name := EntityText(Copy(Text, P + 1, E - P - 1), False);
      if Name = '' then
      begin
        Name := '&';
        E := P;
      end;
      Pending := Pending + Name;
      P := E + 1;
      Continue;
    end;
    if Text[P] <> '<' then
    begin
      Pending := Pending + Text[P];
      Inc(P);
      Continue;
    end;
    E := Pos('>', Text, P);
    Tag := '';
    if E > 0 then
      Tag := Copy(Text, P + 1, E - P - 1);
    if (Tag <> '') and (Tag[1] in ['a'..'z', '/']) then
    begin
      Name := TrimRight(Tag);
      if (Name = 'br') or (Name[Length(Name)] = '/') and
        (TrimRight(Copy(Name, 1, Length(Name) - 1)) = 'br') then
      begin
        Flush;
        Top.Add(ntBreak);
        P := E + 1;
        Continue;
      end;
      if (Tag = 'b') or (Tag = 'i') then
      begin
        Flush;
        if Tag = 'b' then
          Open(ntBold)
        else
          Open(ntItalic);
        P := E + 1;
        Continue;
      end;
      if Tag[Length(Tag)] = '/' then
        Name := TrimRight(Copy(Tag, 1, Length(Tag) - 1))
      else
        Name := Tag;
      if Tag[1] = '/' then
        Name := Copy(Tag, 2, MaxInt);
      if IsHole(Name) and ((Tag[1] = '/') or (Tag[Length(Tag)] = '/') or (Name = Tag)) or
        (Tag = '/b') or (Tag = '/i') then
      begin
        Flush;
        if IsHole(Name) and not AllowsHoles then
        begin
          Problem := 'placeholder <' + Tag + '> is not allowed in a new block';
          Exit;
        end;
        if Tag[1] = '/' then
        begin
          if Length(Stack) = 1 then
            Problem := 'closing </' + Name + '> has no opening tag'
          else if NameOf(Top) <> Name then
            Problem := '</' + Name + '> closes <' + NameOf(Top) + '>; tags must nest';
          if Problem <> '' then Exit;
          SetLength(Stack, High(Stack));
        end
        else if Tag[Length(Tag)] = '/' then
        begin
          Node := Top.Add(ntHole);
          Node.Number := StrToInt(Copy(Name, 2, 9));
          Node.IsEmpty := True;
        end
        else
        begin
          Open(ntHole);
          Node.Number := StrToInt(Copy(Name, 2, 9));
        end;
        P := E + 1;
        Continue;
      end;
    end;
    E := P + 1;
    if (E <= Length(Text)) and (Text[E] = '/') then
      Inc(E);
    if (E <= Length(Text)) and (Text[E] in ['a'..'z', 'A'..'Z']) then
    begin
      E := Pos('>', Text, P);
      if E = 0 then
        E := Length(Text);
      Problem := 'unknown tag ' + Copy(Text, P, E - P + 1);
      Exit;
    end;
    Pending := Pending + '<';
    Inc(P);
  end;
  Flush;
  if Length(Stack) > 1 then
    Problem := '<' + NameOf(Top) + '> is not closed';
end;

procedure CollectNotes(Node: TNoteNode; Kind: TNoteKind; List: TFPList);
var
  I: Integer;
begin
  for I := 0 to Node.Items.Count - 1 do
  begin
    if TNoteNode(Node.Items[I]).Kind = Kind then
      List.Add(Node.Items[I]);
    CollectNotes(TNoteNode(Node.Items[I]), Kind, List);
  end;
end;

function CheckNotes(Node: TNoteNode; const Marks: TEpubMarks): string;
var
  List: TFPList;
  Seen: array of Boolean;
  I, N: Integer;
  Missing: string;
begin
  Result := '';
  Seen := nil;
  SetLength(Seen, Length(Marks.Holes));
  List := TFPList.Create;
  try
    CollectNotes(Node, ntHole, List);
    for I := 0 to List.Count - 1 do
      with TNoteNode(List[I]) do
      begin
        N := Number - 1;
        if N > High(Seen) then
          Exit(Format('placeholder x%d does not exist in this block', [Number]));
        if Seen[N] then
          Exit(Format('placeholder x%d appears more than once', [Number]));
        Seen[N] := True;
        if Marks.Holes[N].IsEmpty and not IsEmpty then
          Exit(Format('placeholder x%d must be written <x%0:d/>', [Number]));
        if not Marks.Holes[N].IsEmpty and IsEmpty then
          Exit(Format('placeholder x%d must be written <x%0:d>…</x%0:d>', [Number]));
      end;
    Missing := '';
    for I := 0 to High(Seen) do
      if not Seen[I] then
        Missing := Missing + ', x' + IntToStr(I + 1);
    if Missing <> '' then
      Result := 'placeholders missing: ' + Copy(Missing, 3, MaxInt);
  finally
    List.Free;
  end;
end;

{ As many marks as before are taken for the same ones, and written as they were. }
procedure AssignNotes(Node: TNoteNode; const Marks: TEpubMarks);

  procedure Assign_(Kind: TNoteKind; Count: Integer);
  var
    List: TFPList;
    I: Integer;
  begin
    List := TFPList.Create;
    CollectNotes(Node, Kind, List);
    if List.Count = Count then
      for I := 0 to List.Count - 1 do
        TNoteNode(List[I]).Number := I;
    List.Free;
  end;

begin
  Assign_(ntBold, Length(Marks.Bold));
  Assign_(ntItalic, Length(Marks.Italic));
  Assign_(ntBreak, Length(Marks.Breaks));
end;

function CheckNotation(const Text: string; const Marks: TEpubMarks; out Problem: string): Boolean;
var
  Node: TNoteNode;
begin
  Node := ReadNotation(Text, True, Problem);
  if Problem = '' then
    Problem := CheckNotes(Node, Marks);
  Node.Free;
  Result := Problem = '';
end;

{ TEpubChapter }

constructor TEpubChapter.Create(const Source: string);
begin
  inherited Create;
  FSource := Source;
  try
    FRoot := ParseEpubXml(Source, FHasDoctype);
    Collect(FRoot);
  except
    on E: EEpubXml do
    begin
      FIsBroken := True;
      FProblem := E.Message;
      FRoot := ParseEpubHtml(Source);
    end;
  end;
end;

destructor TEpubChapter.Destroy;
begin
  FRoot.Free;
  inherited;
end;

procedure TEpubChapter.Collect(Node: TEpubNode);

  function IsInline(Node: TEpubNode): Boolean;
  var
    I: Integer;
  begin
    for I := 0 to High(Node.Items) do
      if Node.Items[I].Kind = nkElement then
      begin
        if IsBlockLevel(Node.Items[I].Local) then Exit(False);
        if not IsOpaque(Node.Items[I].Local) and not IsInline(Node.Items[I]) then Exit(False);
      end;
    Result := True;
  end;

  function HasText(Node: TEpubNode): Boolean;
  var
    I: Integer;
  begin
    for I := 0 to High(Node.Items) do
      if (Node.Items[I].Kind = nkText) and (Trim(Node.Items[I].Value) <> '') or
        (Node.Items[I].Kind = nkElement) and not IsOpaque(Node.Items[I].Local) and
        HasText(Node.Items[I]) then Exit(True);
    Result := False;
  end;

var
  I: Integer;
begin
  if (Node.Local = 'head') or IsOpaque(Node.Local) then Exit;
  if (InList(Node.Local, FlowingKinds) or InList(Node.Local, FixedKinds)) and IsInline(Node) and
    ((Node.Local <> 'div') or HasText(Node)) then
  begin
    SetLength(Blocks, Length(Blocks) + 1);
    Blocks[High(Blocks)].Kind := Node.Local;
    Blocks[High(Blocks)].IsFlowing := InList(Node.Local, FlowingKinds);
    Blocks[High(Blocks)].From := Node.StartTagEnd;
    Blocks[High(Blocks)].Till := Node.EndTagStart;
    if Node.IsSelfClosing then
    begin
      Blocks[High(Blocks)].From := Node.Finish - 2;
      Blocks[High(Blocks)].Till := Node.Finish - 2;
    end;
    Blocks[High(Blocks)].Node := Node;
    Exit;
  end;
  for I := 0 to High(Node.Items) do
    if Node.Items[I].Kind = nkElement then
      Collect(Node.Items[I]);
end;

function TEpubChapter.IndexOf(Node: TEpubNode): Integer;
begin
  for Result := 0 to High(Blocks) do
    if Blocks[Result].Node = Node then Exit;
  Result := -1;
end;

function HasContent(Node: TEpubNode): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Node.Items) do
    if Node.Items[I].Kind <> nkOther then Exit(True);
  Result := False;
end;

function TEpubChapter.Encode(Node: TEpubNode; DropRuby: Boolean;
  var Marks: TEpubMarks): TNoteNode;

  function MarkOf(Item: TEpubNode): TEpubMark;
  begin
    Result.StartTag := Copy(FSource, Item.Start, Item.StartTagEnd - Item.Start);
    Result.EndTag := Copy(FSource, Item.EndTagStart, Item.Finish - Item.EndTagStart);
    Result.Outer := Copy(FSource, Item.Start, Item.Finish - Item.Start);
    Result.IsEmpty := IsOpaque(Item.Local) or not HasContent(Item);
  end;

  procedure Walk(Node: TEpubNode; Target: TNoteNode);
  var
    I: Integer;
    Item: TEpubNode;
    Mark: TEpubMark;
    Note: TNoteNode;
  begin
    for I := 0 to High(Node.Items) do
    begin
      Item := Node.Items[I];
      if Item.Kind = nkText then
        Target.AddText(Item.Value);
      if Item.Kind <> nkElement then Continue;
      if DropRuby and ((Item.Local = 'rt') or (Item.Local = 'rp')) then Continue;
      Mark := MarkOf(Item);
      if (Item.Attributes = nil) and (Item.Local = 'br') and not HasContent(Item) then
      begin
        SetLength(Marks.Breaks, Length(Marks.Breaks) + 1);
        Marks.Breaks[High(Marks.Breaks)] := Mark.Outer;
        Target.Add(ntBreak).Number := High(Marks.Breaks);
      end
      else if not Mark.IsEmpty and (Item.Attributes = nil) and InList(Item.Local,
        ' strong b ') then
      begin
        SetLength(Marks.Bold, Length(Marks.Bold) + 1);
        Marks.Bold[High(Marks.Bold)] := Mark;
        Note := Target.Add(ntBold);
        Note.Number := High(Marks.Bold);
        Walk(Item, Note);
      end
      else if not Mark.IsEmpty and (Item.Attributes = nil) and InList(Item.Local, ' em i ') then
      begin
        SetLength(Marks.Italic, Length(Marks.Italic) + 1);
        Marks.Italic[High(Marks.Italic)] := Mark;
        Note := Target.Add(ntItalic);
        Note.Number := High(Marks.Italic);
        Walk(Item, Note);
      end
      else
      begin
        SetLength(Marks.Holes, Length(Marks.Holes) + 1);
        Marks.Holes[High(Marks.Holes)] := Mark;
        Note := Target.Add(ntHole);
        Note.Number := Length(Marks.Holes);
        Note.IsEmpty := Mark.IsEmpty;
        if not Mark.IsEmpty then
          Walk(Item, Note);
      end;
    end;
  end;

begin
  Marks := Default(TEpubMarks);
  Result := TNoteNode.Create(ntText);
  Walk(Node, Result);
end;

function TEpubChapter.Notation(Index: Integer; out Marks: TEpubMarks; DropRuby: Boolean): string;
var
  Tree: TNoteNode;
begin
  Tree := Encode(Blocks[Index].Node, DropRuby, Marks);
  Result := NotationOf(Tree);
  Tree.Free;
end;

function TEpubChapter.Notation(Index: Integer): string;
var
  Marks: TEpubMarks;
begin
  Result := Notation(Index, Marks);
end;

{ What counts one for cursors though it has no letters }
function IsThing(Node: TEpubNode): Boolean;
begin
  Result := (Node.Local = 'br') or (Node.Local = 'img') or IsOpaque(Node.Local);
end;

function TEpubChapter.PlainText(Index: Integer; CountsBreaks: Boolean): string;

  function Walk(Node: TEpubNode): string;
  var
    I: Integer;
  begin
    Result := '';
    for I := 0 to High(Node.Items) do
      if Node.Items[I].Kind = nkText then
        Result := Result + Node.Items[I].Value
      else if Node.Items[I].Kind = nkElement then
        if CountsBreaks and IsThing(Node.Items[I]) then
        begin
          if Node.Items[I].Local = 'br' then
            Result := Result + #10
          else
            Result := Result + #1;
        end
        else if not IsOpaque(Node.Items[I].Local) then
          Result := Result + Walk(Node.Items[I]);
  end;

begin
  Result := Walk(Blocks[Index].Node);
end;

{ Among the places with so many letters before them, the one within the fewest elements, and the
  first of these. So a cut at the end of a link is behind it, and one before a break leaves the
  break to the second part. }
procedure TEpubChapter.Locate(Index, Offset: Integer; CountsBreaks: Boolean; out Place: Integer;
  out Open: TEpubNodes; out InCData: Boolean);
var
  Count: Integer;
  Found: Boolean;
  Path: TEpubNodes;

  procedure Consider(At: Integer);
  begin
    if (Count = Offset) and (not Found or (Length(Path) < Length(Open))) then
    begin
      Found := True;
      Place := At;
      Open := Copy(Path);
      InCData := False;
    end;
  end;

  procedure Walk(Node: TEpubNode; Till: Integer);
  var
    I: Integer;
    Item: TEpubNode;
  begin
    for I := 0 to High(Node.Items) do
    begin
      Item := Node.Items[I];
      Consider(Item.Start);
      if Item.Kind = nkText then
      begin
        if (Count < Offset) and (Offset < Count + Length(Item.Value)) then
        begin
          Found := True;
          Place := RawPlace(FSource, Item, Offset - Count, FHasDoctype);
          Open := Copy(Path);
          InCData := Item.IsCData;
        end;
        Inc(Count, Length(Item.Value));
      end
      else if Item.Kind = nkElement then
        if CountsBreaks and IsThing(Item) then
          Inc(Count)
        else if not Item.IsSelfClosing and not IsOpaque(Item.Local) then
        begin
          SetLength(Path, Length(Path) + 1);
          Path[High(Path)] := Item;
          Consider(Item.StartTagEnd);
          Walk(Item, Item.EndTagStart);
          SetLength(Path, High(Path));
        end;
    end;
    Consider(Till);
  end;

begin
  Count := 0;
  Found := False;
  Path := nil;
  Open := nil;
  InCData := False;
  Place := Blocks[Index].From;
  Consider(Place);
  if not Blocks[Index].Node.IsSelfClosing then
    Walk(Blocks[Index].Node, Blocks[Index].Till);
  if not Found or (Offset < 0) then
    raise EEpubEdit.CreateFmt('offset %d is outside the block text', [Offset]);
end;

function IdPlace(const Tag: string; From: Integer; OnlyPlain: Boolean; out Till: Integer): Integer;
var
  P, E: Integer;
begin
  Result := From;
  while Result < Length(Tag) do
  begin
    if Tag[Result] in [#9, #10, #13, ' '] then
    begin
      P := Result;
      while (P <= Length(Tag)) and (Tag[P] in [#9, #10, #13, ' ']) do
        Inc(P);
      if not OnlyPlain and (Copy(Tag, P, 4) = 'xml:') then
        Inc(P, 4);
      if Copy(Tag, P, 2) = 'id' then
      begin
        E := P + 2;
        while (E <= Length(Tag)) and (Tag[E] in [#9, #10, #13, ' ']) do
          Inc(E);
        if Copy(Tag, E, 1) = '=' then
        begin
          Inc(E);
          while (E <= Length(Tag)) and (Tag[E] in [#9, #10, #13, ' ']) do
            Inc(E);
          Till := Pos(Tag[E], Tag, E + 1) + 1;
          if OnlyPlain then
            Result := P;
          Exit;
        end;
      end;
    end
    else if Tag[Result] in ['"', ''''] then
      { Over values, which can have anything in them }
      Result := Pos(Tag[Result], Tag, Result + 1);
    Inc(Result);
  end;
  Result := 0;
  Till := 0;
end;

function OpenTag(const Source: string; Node: TEpubNode): string;
begin
  if not Node.IsSelfClosing then
    Result := Copy(Source, Node.Start, Node.StartTagEnd - Node.Start)
  else
    Result := TrimRight(Copy(Source, Node.Start, Node.Finish - 2 - Node.Start)) + '>';
end;

function OpenTagWithoutId(const Source: string; Node: TEpubNode): string;
var
  A, B: Integer;
begin
  Result := OpenTag(Source, Node);
  repeat
    A := IdPlace(Result, 1, False, B);
    if A > 0 then
      System.Delete(Result, A, B - A);
  until A = 0;
end;

function CloseTag(const Source: string; Node: TEpubNode): string;
begin
  if Node.IsSelfClosing then
    Result := '</' + Node.Name + '>'
  else
    Result := Copy(Source, Node.EndTagStart, Node.Finish - Node.EndTagStart);
end;

{ Links to a block that goes away still have to lead somewhere. }
function AnchorOf(const Source: string; Node: TEpubNode): string;
var
  Tag: string;
  A, B: Integer;
begin
  Tag := OpenTag(Source, Node);
  A := IdPlace(Tag, 1, True, B);
  Result := '';
  if A > 0 then
    Result := '<span ' + Copy(Tag, A, B - A) + '></span>';
end;

function LeadingSpace(const Source: string; At: Integer): Integer;
begin
  Result := At;
  while (Result > 1) and (Source[Result - 1] in [#9, #10, #13, ' ']) do
    Dec(Result);
end;

function TEpubChapter.InnerRange(Index: Integer; const Markup: string): TEpubRanges;
begin
  Result := nil;
  with Blocks[Index] do
    if Node.IsSelfClosing then
    begin
      if Markup <> '' then
        AddRange(Result, Node.Finish - 2, Node.Finish, '>' + Markup + '</' + Node.Name + '>');
    end
    else if Copy(FSource, From, Till - From) <> Markup then
      AddRange(Result, From, Till, Markup);
end;

function TEpubChapter.Replace(Index: Integer; const Notation: string;
  DropRuby: Boolean): TEpubRanges;
var
  Marks: TEpubMarks;
  Tree: TNoteNode;
  Problem: string;
begin
  Result := nil;
  if Self.Notation(Index, Marks, DropRuby) = Notation then Exit;
  Tree := ReadNotation(Notation, True, Problem);
  try
    if Problem = '' then
      Problem := CheckNotes(Tree, Marks);
    if Problem <> '' then
      raise EEpubEdit.Create(Problem);
    AssignNotes(Tree, Marks);
    Result := InnerRange(Index, MarkupOf(Tree, Marks));
  finally
    Tree.Free;
  end;
end;

procedure MustFlow(const Block: TEpubBlock);
begin
  if not Block.IsFlowing then
    raise EEpubEdit.Create(Block.Kind + ' blocks only take text');
end;

function TEpubChapter.InsertAfter(Index: Integer; const Notation: string): TEpubRanges;
var
  Tree: TNoteNode;
  Problem, Space: string;
  Node: TEpubNode;
begin
  Result := nil;
  MustFlow(Blocks[Index]);
  Tree := ReadNotation(Notation, False, Problem);
  try
    if Problem <> '' then
      raise EEpubEdit.Create(Problem);
    Node := Blocks[Index].Node;
    Problem := MarkupOf(Tree, Default(TEpubMarks));
    Space := Copy(FSource, LeadingSpace(FSource, Node.Start), Node.Start -
      LeadingSpace(FSource, Node.Start));
    AddRange(Result, Node.Finish, Node.Finish, Space + OpenTagWithoutId(FSource, Node) +
      Problem + '</' + Node.Name + '>');
  finally
    Tree.Free;
  end;
end;

function TEpubChapter.Sibling(Index: Integer; Step: Integer; SkipsOthers: Boolean): Integer;
var
  Parent, Node: TEpubNode;
  I: Integer;
begin
  Result := -1;
  Parent := Blocks[Index].Node.Parent;
  if Parent = nil then Exit;
  I := 0;
  while Parent.Items[I] <> Blocks[Index].Node do
    Inc(I);
  Inc(I, Step);
  while (I >= 0) and (I <= High(Parent.Items)) do
  begin
    Node := Parent.Items[I];
    if Node.Kind = nkElement then
    begin
      Result := IndexOf(Node);
      if not SkipsOthers or (Result >= 0) and Blocks[Result].IsFlowing then Exit;
      Result := -1;
    end
    else if not SkipsOthers and ((Node.Kind <> nkText) or Node.IsCData or
      (Trim(Node.Value) <> '')) then Exit;
    Inc(I, Step);
  end;
end;

function TEpubChapter.Neighbour(Index, Step: Integer): Integer;
begin
  Result := -1;
  if not Blocks[Index].IsFlowing then Exit;
  Result := Sibling(Index, Step, False);
  if (Result >= 0) and not Blocks[Result].IsFlowing then
    Result := -1;
end;

function TEpubChapter.Delete(Index: Integer): TEpubRanges;
var
  Node: TEpubNode;
  Anchor: string;
  Host: Integer;

  procedure Put(AtEnd: Boolean);
  begin
    with Blocks[Host] do
      if Node.IsSelfClosing then
        AddRange(Result, Node.Finish - 2, Node.Finish, '>' + Anchor + '</' + Node.Name + '>')
      else if AtEnd then
        AddRange(Result, Till, Till, Anchor)
      else
        AddRange(Result, From, From, Anchor);
  end;

begin
  Result := nil;
  MustFlow(Blocks[Index]);
  Node := Blocks[Index].Node;
  Anchor := AnchorOf(FSource, Node);
  if Anchor <> '' then
  begin
    Host := Sibling(Index, -1, True);
    if Host >= 0 then
      Put(True)
    else
    begin
      Host := Sibling(Index, 1, True);
      if Host < 0 then
        raise EEpubEdit.Create('the block has an id and no flowing sibling to keep it');
      Put(False);
    end;
  end;
  AddRange(Result, LeadingSpace(FSource, Node.Start), Node.Finish, '');
end;

function TEpubChapter.Split(Index, Offset: Integer; CountsBreaks: Boolean): TEpubRanges;
var
  Node: TEpubNode;
  Space, S: string;
  Place, I: Integer;
  Open: TEpubNodes;
  InCData: Boolean;
begin
  Result := nil;
  MustFlow(Blocks[Index]);
  Locate(Index, Offset, CountsBreaks, Place, Open, InCData);
  Node := Blocks[Index].Node;
  Space := Copy(FSource, LeadingSpace(FSource, Node.Start), Node.Start - LeadingSpace(FSource,
    Node.Start));
  if Node.IsSelfClosing then
  begin
    AddRange(Result, Node.Finish - 2, Node.Finish, '></' + Node.Name + '>' + Space +
      OpenTagWithoutId(FSource, Node) + '</' + Node.Name + '>');
    Exit;
  end;
  S := '';
  if InCData then
    S := ']]>';
  for I := High(Open) downto 0 do
    S := S + '</' + Open[I].Name + '>';
  S := S + CloseTag(FSource, Node) + Space + OpenTagWithoutId(FSource, Node);
  for I := 0 to High(Open) do
    S := S + OpenTagWithoutId(FSource, Open[I]);
  if InCData then
    S := S + '<![CDATA[';
  AddRange(Result, Place, Place, S);
end;

function TEpubChapter.LineBreak(Index, Offset: Integer; CountsBreaks: Boolean): TEpubRanges;
var
  Place: Integer;
  Open: TEpubNodes;
  InCData: Boolean;
begin
  Result := nil;
  Locate(Index, Offset, CountsBreaks, Place, Open, InCData);
  with Blocks[Index] do
    if Node.IsSelfClosing then
      AddRange(Result, Node.Finish - 2, Node.Finish, '><br/></' + Node.Name + '>')
    else if InCData then
      AddRange(Result, Place, Place, ']]><br/><![CDATA[')
    else
      AddRange(Result, Place, Place, '<br/>');
end;

function TEpubChapter.MergePrevious(Index: Integer): TEpubRanges;
var
  Before: Integer;
begin
  MustFlow(Blocks[Index]);
  Before := Sibling(Index, -1, False);
  if Before < 0 then
    raise EEpubEdit.Create('no neighbouring editable block under the same parent');
  Result := MergeNext(Before);
end;

function TEpubChapter.MergeNext(Index: Integer): TEpubRanges;
var
  Next, From: Integer;
  A, B: TEpubNode;
  AEnd, S: string;
begin
  Result := nil;
  MustFlow(Blocks[Index]);
  Next := Sibling(Index, 1, False);
  if Next < 0 then
    raise EEpubEdit.Create('no neighbouring editable block under the same parent');
  MustFlow(Blocks[Next]);
  A := Blocks[Index].Node;
  B := Blocks[Next].Node;
  AEnd := CloseTag(FSource, A);
  S := AnchorOf(FSource, B);
  From := Blocks[Index].Till;
  if A.IsSelfClosing then
    S := '>' + S;
  if B.IsSelfClosing then
    AddRange(Result, From, B.Finish, S + AEnd)
  else
  begin
    AddRange(Result, From, Blocks[Next].From, S);
    if Copy(FSource, B.EndTagStart, B.Finish - B.EndTagStart) <> AEnd then
      AddRange(Result, B.EndTagStart, B.Finish, AEnd);
  end;
end;

{ Letters go where the letter before them is, so that what is typed behind a bold word is bold as
  in any other editor. Only behind a link they go out of it. }
function TEpubChapter.TypeText(Index, Offset: Integer; const Text: string): TEpubRanges;
var
  Count, Place: Integer;
  Found, InCData: Boolean;
  Open: TEpubNodes;

  procedure Walk(Node: TEpubNode; InLink: Boolean);
  var
    I: Integer;
    Item: TEpubNode;
  begin
    for I := 0 to High(Node.Items) do
    begin
      Item := Node.Items[I];
      if Found then Exit;
      if Item.Kind = nkText then
      begin
        if (Offset > Count) and ((Offset < Count + Length(Item.Value)) or not InLink and
          (Offset = Count + Length(Item.Value))) then
        begin
          Found := True;
          Place := RawPlace(FSource, Item, Offset - Count, FHasDoctype);
          InCData := Item.IsCData;
        end;
        Inc(Count, Length(Item.Value));
      end
      else if Item.Kind = nkElement then
        if IsThing(Item) then
          Inc(Count)
        else
          Walk(Item, InLink or InList(Item.Local, ' a rt rp sup sub '));
    end;
  end;

begin
  Result := nil;
  if Text = '' then Exit;
  Count := 0;
  Found := False;
  InCData := False;
  Walk(Blocks[Index].Node, False);
  if not Found then
    Locate(Index, Offset, True, Place, Open, InCData);
  with Blocks[Index] do
    if Node.IsSelfClosing then
      AddRange(Result, Node.Finish - 2, Node.Finish, '>' + EscapeXml(Text) + '</' + Node.Name +
        '>')
    else if InCData then
      AddRange(Result, Place, Place, ']]>' + EscapeXml(Text) + '<![CDATA[')
    else
      AddRange(Result, Place, Place, EscapeXml(Text));
end;

function LengthOf(Node: TEpubNode): Integer;
var
  I: Integer;
begin
  if Node.Kind = nkText then Exit(Length(Node.Value));
  if Node.Kind = nkOther then Exit(0);
  if IsThing(Node) then Exit(1);
  Result := 0;
  for I := 0 to High(Node.Items) do
    Inc(Result, LengthOf(Node.Items[I]));
end;

function HasId(Node: TEpubNode): Boolean;
var
  I: Integer;
begin
  Result := Node.Has('id');
  for I := 0 to High(Node.Items) do
    Result := Result or (Node.Items[I].Kind = nkElement) and HasId(Node.Items[I]);
end;

function TEpubChapter.Erase(Index, Start, Finish: Integer; KeepsTags: Boolean): TEpubRanges;
var
  Count: Integer;

  procedure Walk(Node: TEpubNode; var Ranges: TEpubRanges);
  var
    I, A, B: Integer;
    Item: TEpubNode;
  begin
    for I := 0 to High(Node.Items) do
    begin
      Item := Node.Items[I];
      if Item.Kind = nkText then
      begin
        A := Max(Start - Count, 0);
        B := Min(Finish - Count, Length(Item.Value));
        if A < B then
          AddRange(Ranges, RawPlace(FSource, Item, A, FHasDoctype), RawPlace(FSource, Item, B,
            FHasDoctype), '');
        Inc(Count, Length(Item.Value));
      end
      else if Item.Kind = nkElement then
        if IsThing(Item) then
        begin
          if (Count >= Start) and (Count < Finish) then
            AddRange(Ranges, Item.Start, Item.Finish, '');
          Inc(Count);
        end
        { What has nothing left goes too, unless something could lead to it. }
        else if not KeepsTags and (Count >= Start) and (Count + LengthOf(Item) <= Finish) and
          (LengthOf(Item) > 0) and not HasId(Item) then
        begin
          AddRange(Ranges, Item.Start, Item.Finish, '');
          Inc(Count, LengthOf(Item));
        end
        else
          Walk(Item, Ranges);
    end;
  end;

begin
  Result := nil;
  Count := 0;
  Walk(Blocks[Index].Node, Result);
end;

{ Bold and italic. The tree is taken apart into letters that know their marks and the holes they
  are in, the marks are changed, and it is put together again. }

type
  TOldMark = record
    IsSet: Boolean;
    { Which one of the source, or -1 }
    Number: Integer;
    { How many holes are around it }
    Depth: Integer;
  end;

  TAtom = record
    Kind: TNoteKind;
    { Bytes of one letter }
    Text: string;
    Number: Integer;
    IsEmpty: Boolean;
    Path: array of Integer;
    Marks: array[ntBold..ntItalic] of TOldMark;
    { Which one is outside, when there are both }
    First: TNoteKind;
    Both: Boolean;
  end;
  TAtoms = array of TAtom;

procedure Flatten(Node: TNoteNode; const Around: TAtom; var Atoms: TAtoms);
var
  I, P, E, Before: Integer;
  Item: TNoteNode;
  Atom: TAtom;

  procedure Put;
  begin
    SetLength(Atoms, Length(Atoms) + 1);
    Atoms[High(Atoms)] := Atom;
  end;

begin
  for I := 0 to Node.Items.Count - 1 do
  begin
    Item := TNoteNode(Node.Items[I]);
    Atom := Around;
    { Arrays are shared otherwise. }
    Atom.Path := Copy(Around.Path);
    Atom.Kind := Item.Kind;
    Atom.Number := Item.Number;
    Atom.IsEmpty := Item.IsEmpty;
    case Item.Kind of
      ntText:
      begin
        P := 1;
        while P <= Length(Item.Text) do
        begin
          E := P + 1;
          while (E <= Length(Item.Text)) and (Ord(Item.Text[E]) and $C0 = $80) do
            Inc(E);
          Atom.Text := Copy(Item.Text, P, E - P);
          Put;
          P := E;
        end;
      end;
      ntBreak: Put;
      ntBold, ntItalic:
      begin
        if not Atom.Marks[Item.Kind].IsSet then
        begin
          if not Atom.Marks[ntBold].IsSet and not Atom.Marks[ntItalic].IsSet then
            Atom.First := Item.Kind
          else
            Atom.Both := True;
          Atom.Marks[Item.Kind].IsSet := True;
          Atom.Marks[Item.Kind].Number := Item.Number;
          Atom.Marks[Item.Kind].Depth := Length(Atom.Path);
        end;
        Flatten(Item, Atom, Atoms);
      end;
      ntHole:
        if Item.IsEmpty then
          Put
        else
        begin
          Before := Length(Atoms);
          SetLength(Atom.Path, Length(Atom.Path) + 1);
          Atom.Path[High(Atom.Path)] := Item.Number;
          Flatten(Item, Atom, Atoms);
          if Length(Atoms) = Before then
          begin
            SetLength(Atom.Path, High(Atom.Path));
            Atom.IsEmpty := False;
            Put;
          end;
        end;
    end;
  end;
end;

type
  TUnit = record
    { Atoms of the list }
    From, Till: Integer;
    IsGroup: Boolean;
  end;
  TUnits = array of TUnit;
  TNoteKinds = set of TNoteKind;

procedure Rebuild(const Atoms: TAtoms; From, Till, Depth: Integer; Applied: TNoteKinds;
  Target: TNoteNode); forward;

{ Writes a mark at the outermost place where it goes over whole units, but not further out than
  it was before }
procedure Wrap(const Atoms: TAtoms; const Units: TUnits; const Marks: array of TNoteKind;
  Depth: Integer; Applied: TNoteKinds; Target: TNoteNode);
const
  None = -2;
  Mixed = -3;
  Fresh = -1;
var
  Keys: array of Integer;
  Rest: array of TNoteKind;
  Run: TUnits;
  I, K, J, Only: Integer;
  IsOne: Boolean;
  Mark: TNoteKind;
  Node: TNoteNode;

  function KeyOf(const Atom: TAtom): Integer;
  begin
    if not Atom.Marks[Mark].IsSet then
      Result := None
    else
      Result := Atom.Marks[Mark].Number;
  end;

begin
  if Length(Marks) = 0 then
  begin
    for I := 0 to High(Units) do
      if Units[I].IsGroup then
      begin
        Node := Target.Add(ntHole);
        Node.Number := Atoms[Units[I].From].Path[Depth];
        Rebuild(Atoms, Units[I].From, Units[I].Till, Depth + 1, Applied, Node);
      end
      else if Atoms[Units[I].From].Kind = ntText then
        Target.AddText(Atoms[Units[I].From].Text)
      else
      begin
        Node := Target.Add(Atoms[Units[I].From].Kind);
        Node.Number := Atoms[Units[I].From].Number;
        Node.IsEmpty := Atoms[Units[I].From].IsEmpty;
      end;
    Exit;
  end;
  Mark := Marks[0];
  Rest := nil;
  SetLength(Rest, High(Marks));
  for I := 1 to High(Marks) do
    Rest[I - 1] := Marks[I];
  Keys := nil;
  SetLength(Keys, Length(Units));
  for I := 0 to High(Units) do
  begin
    Keys[I] := KeyOf(Atoms[Units[I].From]);
    for K := Units[I].From to Units[I].Till do
      if (KeyOf(Atoms[K]) <> Keys[I]) or Atoms[K].Marks[Mark].IsSet and
        (Atoms[K].Marks[Mark].Depth > Depth) then
      begin
        Keys[I] := Mixed;
        Break;
      end;
  end;
  { New ones beside a single old one belong to it. }
  I := 0;
  while I <= High(Keys) do
  begin
    if Keys[I] < Fresh then
    begin
      Inc(I);
      Continue;
    end;
    J := I;
    Only := Fresh;
    IsOne := True;
    while (J <= High(Keys)) and (Keys[J] >= Fresh) do
    begin
      if Keys[J] <> Fresh then
      begin
        IsOne := IsOne and ((Only = Fresh) or (Only = Keys[J]));
        Only := Keys[J];
      end;
      Inc(J);
    end;
    if IsOne and (Only <> Fresh) then
      for K := I to J - 1 do
        Keys[K] := Only;
    I := J;
  end;
  I := 0;
  while I <= High(Units) do
  begin
    J := I + 1;
    while (J <= High(Units)) and (Keys[J] = Keys[I]) do
      Inc(J);
    Run := Copy(Units, I, J - I);
    if Keys[I] < Fresh then
      Wrap(Atoms, Run, Rest, Depth, Applied, Target)
    else
    begin
      Node := Target.Add(Mark);
      Node.Number := Keys[I];
      Wrap(Atoms, Run, Rest, Depth, Applied + [Mark], Node);
    end;
    I := J;
  end;
end;

procedure Rebuild(const Atoms: TAtoms; From, Till, Depth: Integer; Applied: TNoteKinds;
  Target: TNoteNode);
var
  Units: TUnits;
  Marks: array of TNoteKind;
  I: Integer;
  First: TNoteKind;

  procedure AddMark(Kind: TNoteKind);
  begin
    if Kind in Applied then Exit;
    SetLength(Marks, Length(Marks) + 1);
    Marks[High(Marks)] := Kind;
  end;

begin
  Units := nil;
  First := ntBold;
  for I := Till downto From do
    if Atoms[I].Both then
      First := Atoms[I].First;
  for I := From to Till do
  begin
    if (Length(Atoms[I].Path) > Depth) and (Units <> nil) and Units[High(Units)].IsGroup and
      (Atoms[Units[High(Units)].From].Path[Depth] = Atoms[I].Path[Depth]) then
    begin
      Units[High(Units)].Till := I;
      Continue;
    end;
    SetLength(Units, Length(Units) + 1);
    Units[High(Units)].From := I;
    Units[High(Units)].Till := I;
    Units[High(Units)].IsGroup := Length(Atoms[I].Path) > Depth;
  end;
  Marks := nil;
  AddMark(First);
  if First = ntBold then
    AddMark(ntItalic)
  else
    AddMark(ntBold);
  Wrap(Atoms, Units, Marks, Depth, Applied, Target);
end;

function TEpubChapter.ToggleMark(Index: Integer; IsBold: Boolean; Start,
  Finish: Integer): TEpubRanges;
var
  Tree, NewTree: TNoteNode;
  Marks: TEpubMarks;
  Atoms: TAtoms;
  I, K, At, First, Last, Common: Integer;
  Kind: TNoteKind;
  IsOn: Boolean;
  Atom: TAtom;
begin
  Result := nil;
  if (Start < 0) or (Finish < Start) or (Finish > Length(PlainText(Index))) then
    raise EEpubEdit.Create('the range is outside the block text');
  Kind := ntItalic;
  if IsBold then
    Kind := ntBold;
  Tree := Encode(Blocks[Index].Node, False, Marks);
  NewTree := TNoteNode.Create(ntText);
  try
    Atoms := nil;
    Atom := Default(TAtom);
    Flatten(Tree, Atom, Atoms);
    First := -1;
    Last := -1;
    IsOn := True;
    At := 0;
    for I := 0 to High(Atoms) do
      if Atoms[I].Kind = ntText then
      begin
        if (At + Length(Atoms[I].Text) > Start) and (At < Finish) then
        begin
          if First < 0 then
            First := I;
          Last := I;
          IsOn := IsOn and Atoms[I].Marks[Kind].IsSet;
        end;
        Inc(At, Length(Atoms[I].Text));
      end;
    if First < 0 then Exit;
    Common := Length(Atoms[First].Path);
    for I := First to Last do
    begin
      K := 0;
      while (K < Common) and (K < Length(Atoms[I].Path)) and (Atoms[I].Path[K] =
        Atoms[First].Path[K]) do
        Inc(K);
      Common := K;
    end;
    for I := First to Last do
      if IsOn then
        Atoms[I].Marks[Kind].IsSet := False
      else if not Atoms[I].Marks[Kind].IsSet then
      begin
        Atoms[I].Both := Atoms[I].Marks[ntBold].IsSet or Atoms[I].Marks[ntItalic].IsSet;
        if not Atoms[I].Both then
          Atoms[I].First := Kind;
        Atoms[I].Marks[Kind].IsSet := True;
        Atoms[I].Marks[Kind].Number := -1;
        Atoms[I].Marks[Kind].Depth := Common;
      end;
    Rebuild(Atoms, 0, High(Atoms), 0, [], NewTree);
    Result := InnerRange(Index, MarkupOf(NewTree, Marks));
  finally
    Tree.Free;
    NewTree.Free;
  end;
end;

function ChapterText(const Source: string): string;
const
  Skipped = ' head script style template rt rp svg math noscript ';
  Ends = ' address article aside blockquote caption dd details dialog div dl dt fieldset ' +
    'figcaption figure footer form header hgroup hr legend li main nav ol p pre section summary ' +
    'table tbody tfoot thead tr ul ';
var
  Root, Body: TEpubNode;
  Current, Text: string;
  Pre: Integer;

  procedure Flush(const Prefix: string);
  var
    Lines: TStringArray;
    I: Integer;
    S: string;
  begin
    S := Current;
    Current := '';
    if Pre = 0 then
    begin
      Lines := S.Split([#10]);
      S := '';
      for I := 0 to High(Lines) do
      begin
        if I > 0 then
          S := S + #10;
        S := S + Lines[I].Trim([' ']);
      end;
    end;
    S := S.Trim([#10]);
    if Trim(S) = '' then Exit;
    if Text <> '' then
      Text := Text + #10#10;
    Text := Text + Prefix + S;
  end;

  function Spaced(const S: string): string;
  var
    I: Integer;
  begin
    Result := '';
    for I := 1 to Length(S) do
      if not (S[I] in [#9, #10, #12, #13, ' ']) then
        Result := Result + S[I]
      else if (I = 1) or not (S[I - 1] in [#9, #10, #12, #13, ' ']) then
        Result := Result + ' ';
  end;

  procedure Walk(Node: TEpubNode);
  var
    I: Integer;
    Item: TEpubNode;
    Name: string;
  begin
    for I := 0 to High(Node.Items) do
    begin
      Item := Node.Items[I];
      if Item.Kind = nkText then
      begin
        if Pre > 0 then
          Current := Current + Item.Value
        else
          Current := Current + Spaced(Item.Value);
        Continue;
      end;
      Name := Item.Local;
      if (Item.Kind = nkOther) or InList(Name, Skipped) then Continue;
      if Name = 'br' then
        Current := Current + #10
      else if (Name = 'td') or (Name = 'th') then
      begin
        if Trim(Current) <> '' then
          Current := Current + #9;
        Walk(Item);
      end
      else if (Length(Name) = 2) and (Name[1] = 'h') and (Name[2] in ['1'..'6']) then
      begin
        Flush('');
        Walk(Item);
        Flush(StringOfChar('#', Ord(Name[2]) - 48) + ' ');
      end
      else if not InList(Name, Ends) then
        Walk(Item)
      else
      begin
        Flush('');
        if Name = 'pre' then
          Inc(Pre);
        Walk(Item);
        Flush('');
        if Name = 'pre' then
          Dec(Pre);
      end;
    end;
  end;

begin
  Text := '';
  Current := '';
  Pre := 0;
  try
    Root := ParseEpubXml(Source);
  except
    on E: EEpubXml do
      Root := ParseEpubHtml(Source);
  end;
  try
    Body := Root.Find('body');
    if Body = nil then
      Body := Root;
    Walk(Body);
    Flush('');
  finally
    Root.Free;
  end;
  Result := Text;
end;

end.
