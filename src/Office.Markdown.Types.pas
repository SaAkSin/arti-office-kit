{ A Markdown document in memory: blocks that hold other blocks, and lines of text that are made of
  spans. Everything the editor of apps/markdown can hold has a place here. }
unit Office.Markdown.Types;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils;

type
  TMdMark = (mmBold, mmItalic, mmStrike, mmCode, mmHighlight, mmRedact, mmWiki);
  TMdMarks = set of TMdMark;

  { Everything but skText is one thing that the caret cannot go into. }
  TMdSpanKind = (skText, skBreak, skImage, skMath, skFootnote, skEmbed, skTag);

  { A piece of a line that looks the same from its first to its last character }
  TMdSpan = record
    Kind: TMdSpanKind;
    { The words. Of a picture what stands for it, of a formula its LaTeX, of a footnote its name,
      and of an embedded note or a tag of HTML what the file says. }
    Text: string;
    Marks: TMdMarks;
    { Where a click goes, when IsLink is set }
    IsLink: Boolean;
    Link, LinkTitle: string;
    { Of a picture. The width and the height are only there when the file has them. }
    Source, Title, Width, Height: string;
    { Why a text is hidden from the AI }
    Reason: string;
  end;
  TMdSpans = array of TMdSpan;

  TMdKind = (nkDocument, nkParagraph, nkHeading, nkQuote, nkBullets, nkNumbers, nkTasks, nkItem,
    nkCode, nkRule, nkTable, nkRow, nkCell, nkFootnote, nkMath, nkHtml);
  TMdKinds = set of TMdKind;

  TMdAlign = (maNone, maLeft, maCenter, maRight);

  TMdNode = class
  private
    FItems: TObjectList;
    FParent: TMdNode;
    function GetCount: Integer;
    function GetItem(Index: Integer): TMdNode;
  public
    Kind: TMdKind;
    { Of a paragraph, a heading and a cell }
    Spans: TMdSpans;
    { Of code, a formula and HTML }
    Text: string;
    { Of code the language, of a footnote its name }
    Name: string;
    { Of a heading, from 1 to 6 }
    Level: Integer;
    { The number of the first item }
    Start: Integer;
    { There are empty lines between the items of the list. }
    Loose: Boolean;
    { Of an item of a task list }
    Checked: Boolean;
    { Of a cell }
    IsHeader: Boolean;
    Align: TMdAlign;
    { Another number for each block and for each change of it, so that what was made of a block
      can be kept }
    Stamp: Int64;
    constructor Create(AKind: TMdKind);
    destructor Destroy; override;
    function Add(Child: TMdNode): TMdNode;
    procedure Insert(Index: Integer; Child: TMdNode);
    procedure Delete(Index: Integer);
    { Takes a child out without freeing it }
    function Extract(Index: Integer): TMdNode;
    function IndexOf(Child: TMdNode): Integer;
    procedure Clear;
    { Without the children }
    function CloneShallow: TMdNode;
    function Clone: TMdNode;
    { The place among the children of its parent, or -1 }
    function Index: Integer;
    property Count: Integer read GetCount;
    property Items[Index: Integer]: TMdNode read GetItem; default;
    property Parent: TMdNode read FParent;
  end;

const
  { Blocks with a text that the caret can be in }
  SpanKinds = [nkParagraph, nkHeading, nkCell];
  PlainKinds = [nkCode, nkMath, nkHtml];
  LeafKinds = SpanKinds + PlainKinds + [nkRule];
  ListKinds = [nkBullets, nkNumbers, nkTasks];
  { Stands for a thing in the plain text of a line }
  ThingSign = #$EF#$BF#$BC;

function TextSpan(const Text: string; Marks: TMdMarks = []): TMdSpan;
function ThingSpan(Kind: TMdSpanKind; const Text: string = ''; Marks: TMdMarks = []): TMdSpan;
procedure AddSpan(var Spans: TMdSpans; const Span: TMdSpan);
{ Same marks and same link }
function SameLook(const A, B: TMdSpan): Boolean;
function SameLink(const A, B: TMdSpan): Boolean;
{ Without empty texts, and with neighbours that look the same in one }
function Merged(const Spans: TMdSpans): TMdSpans;
{ The text with a sign for every thing, also for a line break }
function PlainOf(const Spans: TMdSpans): string;
{ The same for reading: without signs, and with what stands for a picture }
function WordsOf(const Spans: TMdSpans): string;
{ The whole text of a block, with a line for each block in it }
function WordsOfNode(Node: TMdNode): string;
{ Two blocks with the same text here are the same. It is also what the tests compare. }
function Describe(Node: TMdNode): string;

{ Gives a changed block a new number }
procedure Touch(Node: TMdNode);

implementation

var
  LastStamp: Int64;

procedure Touch(Node: TMdNode);
begin
  Inc(LastStamp);
  Node.Stamp := LastStamp;
end;

constructor TMdNode.Create(AKind: TMdKind);
begin
  inherited Create;
  Touch(Self);
  Kind := AKind;
  Level := 1;
  Start := 1;
end;

destructor TMdNode.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TMdNode.GetCount: Integer;
begin
  if FItems = nil then
    Result := 0
  else
    Result := FItems.Count;
end;

function TMdNode.GetItem(Index: Integer): TMdNode;
begin
  Result := TMdNode(FItems[Index]);
end;

function TMdNode.Add(Child: TMdNode): TMdNode;
begin
  Insert(Count, Child);
  Result := Child;
end;

procedure TMdNode.Insert(Index: Integer; Child: TMdNode);
begin
  if FItems = nil then
    FItems := TObjectList.Create(True);
  FItems.Insert(Index, Child);
  Child.FParent := Self;
end;

procedure TMdNode.Delete(Index: Integer);
begin
  FItems.Delete(Index);
end;

function TMdNode.Extract(Index: Integer): TMdNode;
begin
  Result := GetItem(Index);
  FItems.OwnsObjects := False;
  try
    FItems.Delete(Index);
  finally
    FItems.OwnsObjects := True;
  end;
  Result.FParent := nil;
end;

function TMdNode.IndexOf(Child: TMdNode): Integer;
begin
  if FItems = nil then
    Result := -1
  else
    Result := FItems.IndexOf(Child);
end;

procedure TMdNode.Clear;
begin
  if FItems <> nil then
    FItems.Clear;
end;

function TMdNode.CloneShallow: TMdNode;
begin
  Result := TMdNode.Create(Kind);
  Result.Spans := Copy(Spans, 0, Length(Spans));
  Result.Text := Text;
  Result.Name := Name;
  Result.Level := Level;
  Result.Start := Start;
  Result.Loose := Loose;
  Result.Checked := Checked;
  Result.IsHeader := IsHeader;
  Result.Align := Align;
end;

function TMdNode.Clone: TMdNode;
var
  I: Integer;
begin
  Result := CloneShallow;
  for I := 0 to Count - 1 do
    Result.Add(Items[I].Clone);
end;

function TMdNode.Index: Integer;
begin
  if FParent = nil then
    Result := -1
  else
    Result := FParent.IndexOf(Self);
end;

function TextSpan(const Text: string; Marks: TMdMarks): TMdSpan;
begin
  Result := ThingSpan(skText, Text, Marks);
end;

function ThingSpan(Kind: TMdSpanKind; const Text: string; Marks: TMdMarks): TMdSpan;
begin
  Result := Default(TMdSpan);
  Result.Kind := Kind;
  Result.Text := Text;
  Result.Marks := Marks;
end;

procedure AddSpan(var Spans: TMdSpans; const Span: TMdSpan);
begin
  SetLength(Spans, Length(Spans) + 1);
  Spans[High(Spans)] := Span;
end;

function SameLink(const A, B: TMdSpan): Boolean;
begin
  Result := (A.IsLink = B.IsLink) and
    (not A.IsLink or ((A.Link = B.Link) and (A.LinkTitle = B.LinkTitle)));
end;

function SameLook(const A, B: TMdSpan): Boolean;
begin
  Result := (A.Marks = B.Marks) and SameLink(A, B) and
    (not (mmRedact in A.Marks) or (A.Reason = B.Reason));
end;

function Merged(const Spans: TMdSpans): TMdSpans;
var
  I, Count: Integer;
begin
  SetLength(Result, Length(Spans));
  Count := 0;
  for I := 0 to High(Spans) do
  begin
    if (Spans[I].Kind = skText) and (Spans[I].Text = '') then
      Continue;
    if (Count > 0) and (Spans[I].Kind = skText) and (Result[Count - 1].Kind = skText) and
      SameLook(Spans[I], Result[Count - 1]) then
      Result[Count - 1].Text := Result[Count - 1].Text + Spans[I].Text
    else
    begin
      Result[Count] := Spans[I];
      Inc(Count);
    end;
  end;
  SetLength(Result, Count);
end;

function PlainOf(const Spans: TMdSpans): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Spans) do
    if Spans[I].Kind = skText then
      Result := Result + Spans[I].Text
    else
      Result := Result + ThingSign;
end;

function WordsOf(const Spans: TMdSpans): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Spans) do
    case Spans[I].Kind of
      skBreak: Result := Result + #10;
      skFootnote: Result := Result + '[^' + Spans[I].Text + ']';
      skTag: ;
    else
      Result := Result + Spans[I].Text;
    end;
end;

function WordsOfNode(Node: TMdNode): string;
var
  I: Integer;
  Part: string;
begin
  if Node.Kind in SpanKinds then
    Exit(WordsOf(Node.Spans));
  if Node.Kind in PlainKinds then
    Exit(Node.Text);
  Result := '';
  for I := 0 to Node.Count - 1 do
  begin
    Part := WordsOfNode(Node[I]);
    if I > 0 then
      if Node.Kind = nkRow then
        Result := Result + #9
      else
        Result := Result + #10;
    Result := Result + Part;
  end;
end;

{ A text between quotes, on one line }
function Quoted(const Text: string): string;
begin
  Result := StringReplace(Text, '\', '\\', [rfReplaceAll]);
  Result := StringReplace(Result, '"', '\"', [rfReplaceAll]);
  Result := StringReplace(Result, #10, '\n', [rfReplaceAll]);
  Result := StringReplace(Result, #9, '\t', [rfReplaceAll]);
  Result := '"' + Result + '"';
end;

function DescribeSpan(const Span: TMdSpan): string;
const
  Kinds: array[TMdSpanKind] of string = ('', 'br', 'img', 'math', 'note', 'embed', 'tag');
  Signs: array[TMdMark] of Char = ('b', 'i', 's', 'c', 'h', 'r', 'w');
var
  Mark: TMdMark;
begin
  Result := Kinds[Span.Kind];
  if Span.Kind <> skBreak then
    Result := Result + Quoted(Span.Text);
  if Span.Kind = skImage then
  begin
    Result := Result + '<' + Quoted(Span.Source);
    if Span.Title <> '' then
      Result := Result + ' ' + Quoted(Span.Title);
    if (Span.Width <> '') or (Span.Height <> '') then
      Result := Result + ' ' + Span.Width + 'x' + Span.Height;
    Result := Result + '>';
  end;
  if Span.Marks <> [] then
  begin
    Result := Result + ':';
    for Mark := Low(TMdMark) to High(TMdMark) do
      if Mark in Span.Marks then
        Result := Result + Signs[Mark];
    if mmRedact in Span.Marks then
      Result := Result + Quoted(Span.Reason);
  end;
  if Span.IsLink then
  begin
    Result := Result + '@' + Quoted(Span.Link);
    if Span.LinkTitle <> '' then
      Result := Result + Quoted(Span.LinkTitle);
  end;
end;

function Describe(Node: TMdNode): string;
const
  Kinds: array[TMdKind] of string = ('doc', 'p', 'h', 'quote', 'ul', 'ol', 'tasks', 'li', 'code',
    'hr', 'table', 'tr', 'td', 'footnote', 'math', 'html');
  Aligns: array[TMdAlign] of string = ('', ' left', ' center', ' right');
var
  I: Integer;
  Parts: TStringList;
begin
  Result := Kinds[Node.Kind];
  case Node.Kind of
    nkHeading: Result := Result + IntToStr(Node.Level);
    nkCode, nkFootnote: Result := Result + ' ' + Quoted(Node.Name);
    nkNumbers: Result := Result + ' ' + IntToStr(Node.Start);
    nkCell:
      begin
        if Node.IsHeader then
          Result := 'th';
        Result := Result + Aligns[Node.Align];
      end;
  end;
  if (Node.Kind in ListKinds) and Node.Loose then
    Result := Result + ' loose';
  if (Node.Kind = nkItem) and Node.Checked then
    Result := Result + ' done';
  if Node.Kind in PlainKinds then
    Exit(Result + ' ' + Quoted(Node.Text));
  if Node.Kind = nkRule then
    Exit;
  Parts := TStringList.Create;
  try
    if Node.Kind in SpanKinds then
      for I := 0 to High(Node.Spans) do
        Parts.Add(DescribeSpan(Node.Spans[I]))
    else
      for I := 0 to Node.Count - 1 do
        Parts.Add(Describe(Node[I]));
    Result := Result + '(';
    for I := 0 to Parts.Count - 1 do
    begin
      if I > 0 then
        Result := Result + ', ';
      Result := Result + Parts[I];
    end;
    Result := Result + ')';
  finally
    Parts.Free;
  end;
end;

end.
