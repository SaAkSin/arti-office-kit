{ Finds the elements of a page in its text, so that an edit can replace just their characters.
  Ported from apps/html/src/renderer/document/parse-map.ts, patch.ts and deck.ts.
  The numbers of elements stay the same when the text changes. Positions count bytes from 0. }
unit Office.Html.Map;

{$mode delphi}{$H+}

interface

type
  THtmlSpan = record
    First, Last: Integer;
  end;
  THtmlSpans = array of THtmlSpan;

  THtmlElement = class
  public
    Sid: Integer;
    Tag: string;
    { 0: none }
    ParentSid: Integer;
    Depth: Integer;
    { All of it, its start tag, its end tag and what is between them }
    Range, StartTag, EndTag, Inner: THtmlSpan;
    HasEndTag: Boolean;
    { Such as html > body > p:nth-of-type(2) }
    Path: string;
    { The texts that are directly in it }
    Texts: THtmlSpans;
  end;
  THtmlElements = array of THtmlElement;

  THtmlMap = class
  private
    FItems: THtmlElements;
    FBySid: array of THtmlElement;
    FChildren: array of THtmlElements;
    FHasChildren: Boolean;
    FVersion: Integer;
    function GetCount: Integer;
    function GetItem(Index: Integer): THtmlElement;
  public
    { Elements that were in the page before keep their numbers. }
    constructor Create(const Text: string; Version: Integer; Previous: THtmlMap = nil);
    destructor Destroy; override;
    { nil when there is none }
    function Find(Sid: Integer): THtmlElement;
    function FirstOf(const Tag: string): THtmlElement;
    { The smallest one that holds the range }
    function Covering(First, Last: Integer): THtmlElement;
    { From the outermost to the parent }
    function Ancestors(Sid: Integer): THtmlElements;
    function Children(Sid: Integer): THtmlElements;
    function IsInside(Sid, Ancestor: Integer): Boolean;
    property Version: Integer read FVersion;
    property Count: Integer read GetCount;
    property Items[Index: Integer]: THtmlElement read GetItem; default;
  end;

  { Puts a text in the place of a range }
  THtmlPatch = record
    First, Last: Integer;
    Text: string;
  end;
  THtmlPatches = array of THtmlPatch;

  TSids = array of Integer;

function HtmlSpan(First, Last: Integer): THtmlSpan;
function SpanText(const Text: string; const Span: THtmlSpan): string;
function HtmlPatch(First, Last: Integer; const Text: string): THtmlPatch;
{ In the order of their places. Those at the same place stay as they were. }
function SortPatches(const Patches: THtmlPatches): THtmlPatches;
{ False when they reach out of the text or into each other }
function ArePatchesValid(const Patches: THtmlPatches; Length_: Integer): Boolean;
function ApplyPatches(const Text: string; const Patches: THtmlPatches): string;

{ Slides. Their numbers are 0 for slides that a script made. }

{ Which slide is the element or holds it, or -1 }
function SlideOfElement(Map: THtmlMap; const Slides: TSids; Sid: Integer): Integer;
{ Whether all the slides are in the element }
function HoldsSlides(Map: THtmlMap; const Slides: TSids; Sid: Integer): Boolean;
function SlideAtPlace(Map: THtmlMap; const Slides: TSids; Place: Integer): Integer;
{ Where the first difference is, in the new text, or -1 }
function ChangedAt(const Before, After: string): Integer;

implementation

uses
  SysUtils, Classes, Math, Office.Html.Parser;

function HtmlSpan(First, Last: Integer): THtmlSpan;
begin
  Result.First := First;
  Result.Last := Last;
end;

function SpanText(const Text: string; const Span: THtmlSpan): string;
begin
  Result := Copy(Text, Span.First + 1, Span.Last - Span.First);
end;

{ THtmlMap }

type
  { Entries with the same tag and path, in the order of their places }
  TBucket = class
    Items: THtmlElements;
  end;

  TBuilder = class
  private
    FMap: THtmlMap;
    FCount, FNext: Integer;
    { The place of the start tags that are in the map already }
    FSeen: array of Boolean;
    FBuckets: TStringList;
    procedure Walk(Node: THtmlNode; Parent: THtmlElement; Depth: Integer);
    function AddElement(Node: THtmlNode; Parent: THtmlElement; Depth, Nth: Integer): THtmlElement;
    function OldSid(Element: THtmlElement): Integer;
    procedure Remember(Previous: THtmlMap);
  public
    constructor Create(Map: THtmlMap; const Text: string; Previous: THtmlMap);
    destructor Destroy; override;
  end;

constructor TBuilder.Create(Map: THtmlMap; const Text: string; Previous: THtmlMap);
var
  Tree: THtmlTree;
begin
  inherited Create;
  FMap := Map;
  FNext := 1;
  if Previous <> nil then
    Remember(Previous);
  SetLength(FSeen, Length(Text) + 1);
  Tree := THtmlTree.Create(Text);
  try
    Walk(Tree.Root, nil, 0);
  finally
    Tree.Free;
  end;
  SetLength(FMap.FItems, FCount);
end;

destructor TBuilder.Destroy;
var
  I: Integer;
begin
  if FBuckets <> nil then
    for I := 0 to FBuckets.Count - 1 do
      FBuckets.Objects[I].Free;
  FBuckets.Free;
  inherited;
end;

procedure TBuilder.Remember(Previous: THtmlMap);
var
  I, J, At: Integer;
  Bucket: TBucket;
  Element: THtmlElement;
begin
  FBuckets := TStringList.Create;
  FBuckets.CaseSensitive := True;
  FBuckets.UseLocale := False;
  FBuckets.Sorted := True;
  for I := 0 to Previous.Count - 1 do
  begin
    Element := Previous[I];
    FNext := Max(FNext, Element.Sid + 1);
    if not FBuckets.Find(Element.Path, At) then
      At := FBuckets.AddObject(Element.Path, TBucket.Create);
    Bucket := TBucket(FBuckets.Objects[At]);
    J := Length(Bucket.Items);
    while (J > 0) and (Bucket.Items[J - 1].StartTag.First > Element.StartTag.First) do
      Dec(J);
    Insert(Element, Bucket.Items, J);
  end;
end;

{ The number that the nearest element with the same path had. The path ends with the tag. }
function TBuilder.OldSid(Element: THtmlElement): Integer;
var
  At, Low_, High_, Best: Integer;
  Bucket: TBucket;
begin
  Result := 0;
  if (FBuckets = nil) or not FBuckets.Find(Element.Path, At) then
    Exit;
  Bucket := TBucket(FBuckets.Objects[At]);
  Low_ := 0;
  High_ := Length(Bucket.Items);
  while Low_ < High_ do
  begin
    At := (Low_ + High_) div 2;
    if Bucket.Items[At].StartTag.First < Element.StartTag.First then
      Low_ := At + 1
    else
      High_ := At;
  end;
  Best := Low_ - 1;
  if (Low_ < Length(Bucket.Items)) and ((Best < 0) or
    (Abs(Bucket.Items[Low_].StartTag.First - Element.StartTag.First) <
    Abs(Bucket.Items[Best].StartTag.First - Element.StartTag.First))) then
    Best := Low_;
  if Best < 0 then
    Exit;
  Result := Bucket.Items[Best].Sid;
  Delete(Bucket.Items, Best, 1);
end;

function TBuilder.AddElement(Node: THtmlNode; Parent: THtmlElement;
  Depth, Nth: Integer): THtmlElement;
var
  I, Count: Integer;
begin
  Result := THtmlElement.Create;
  if FCount = Length(FMap.FItems) then
    SetLength(FMap.FItems, FCount * 2 + 64);
  FMap.FItems[FCount] := Result;
  Inc(FCount);
  Result.Tag := Node.Name;
  Result.Depth := Depth;
  Result.StartTag := HtmlSpan(Node.Start, Node.StartEnd);
  Result.HasEndTag := Node.HasEndTag;
  Result.Range := HtmlSpan(Node.Start, Node.Finish);
  if Node.HasEndTag then
  begin
    Result.EndTag := HtmlSpan(Node.EndStart, Node.EndEnd);
    Result.Range.Last := Node.EndEnd;
    Result.Inner := HtmlSpan(Node.StartEnd, Node.EndStart);
  end
  else
    Result.Inner := HtmlSpan(Node.StartEnd, Max(Node.StartEnd, Node.Finish));
  Result.Path := Node.Name;
  if (Node.Name <> 'html') and (Node.Name <> 'head') and (Node.Name <> 'body') then
    Result.Path := Result.Path + ':nth-of-type(' + IntToStr(Nth) + ')';
  if Parent <> nil then
  begin
    Result.Path := Parent.Path + ' > ' + Result.Path;
    Result.ParentSid := Parent.Sid;
  end;
  SetLength(Result.Texts, Node.Count);
  Count := 0;
  for I := 0 to Node.Count - 1 do
    if Node[I].Kind = hkText then
    begin
      Result.Texts[Count] := HtmlSpan(Node[I].Start, Node[I].Finish);
      Inc(Count);
    end;
  SetLength(Result.Texts, Count);
  Result.Sid := OldSid(Result);
  if Result.Sid = 0 then
  begin
    Result.Sid := FNext;
    Inc(FNext);
  end;
end;

procedure TBuilder.Walk(Node: THtmlNode; Parent: THtmlElement; Depth: Integer);

  { The children, with how many of the same name each is }
  procedure WalkItems(Holder: THtmlNode; Under: THtmlElement; Level: Integer);
  var
    I, J, Nth: Integer;
    Child: THtmlNode;
    Element: THtmlElement;
    Names: array of string;
    Counts: array of Integer;
  begin
    for I := 0 to Holder.Count - 1 do
    begin
      Child := Holder[I];
      if Child.Kind <> hkElement then
        Continue;
      J := 0;
      while (J < Length(Names)) and (Names[J] <> Child.Name) do
        Inc(J);
      if J = Length(Names) then
      begin
        Insert(Child.Name, Names, J);
        Insert(0, Counts, J);
      end;
      Inc(Counts[J]);
      Nth := Counts[J];
      Element := nil;
      if Child.HasPlace and not FSeen[Child.Start] then
      begin
        FSeen[Child.Start] := True;
        Element := AddElement(Child, Under, Level, Nth);
      end;
      if Element <> nil then
        Walk(Child, Element, Level + 1)
      else
        Walk(Child, Under, Level);
    end;
  end;

begin
  WalkItems(Node, Parent, Depth);
  if Node.Content <> nil then
    WalkItems(Node.Content, Parent, Depth);
end;

constructor THtmlMap.Create(const Text: string; Version: Integer; Previous: THtmlMap);
var
  I, Last: Integer;
begin
  inherited Create;
  FVersion := Version;
  TBuilder.Create(Self, Text, Previous).Free;
  Last := 0;
  for I := 0 to High(FItems) do
    Last := Max(Last, FItems[I].Sid);
  SetLength(FBySid, Last + 1);
  for I := 0 to High(FItems) do
    FBySid[FItems[I].Sid] := FItems[I];
end;

destructor THtmlMap.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    FItems[I].Free;
  inherited;
end;

function THtmlMap.GetCount: Integer;
begin
  Result := Length(FItems);
end;

function THtmlMap.GetItem(Index: Integer): THtmlElement;
begin
  Result := FItems[Index];
end;

function THtmlMap.Find(Sid: Integer): THtmlElement;
begin
  Result := nil;
  if (Sid > 0) and (Sid < Length(FBySid)) then
    Result := FBySid[Sid];
end;

function THtmlMap.FirstOf(const Tag: string): THtmlElement;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    if FItems[I].Tag = Tag then
      Exit(FItems[I]);
  Result := nil;
end;

function THtmlMap.Covering(First, Last: Integer): THtmlElement;
var
  I, Size, Best: Integer;
  IsSorted: Boolean;
begin
  Result := nil;
  Best := MaxInt;
  IsSorted := True;
  for I := 1 to High(FItems) do
    if FItems[I].Range.First < FItems[I - 1].Range.First then
      IsSorted := False;
  for I := 0 to High(FItems) do
    if (FItems[I].Range.First <= First) and (FItems[I].Range.Last >= Last) then
    begin
      Size := FItems[I].Range.Last - FItems[I].Range.First;
      if Size <= Best then
      begin
        Result := FItems[I];
        Best := Size;
      end;
    end
    else if IsSorted and (FItems[I].Range.First > First) then
      Break;
end;

function THtmlMap.Ancestors(Sid: Integer): THtmlElements;
var
  Element: THtmlElement;
begin
  Result := nil;
  Element := Find(Sid);
  if Element <> nil then
    Element := Find(Element.ParentSid);
  while Element <> nil do
  begin
    Insert(Element, Result, 0);
    Element := Find(Element.ParentSid);
  end;
end;

function THtmlMap.Children(Sid: Integer): THtmlElements;
var
  I: Integer;
  Parent: Integer;
begin
  if not FHasChildren then
  begin
    SetLength(FChildren, Length(FBySid));
    for I := 0 to High(FItems) do
    begin
      Parent := FItems[I].ParentSid;
      if Parent > 0 then
        Insert(FItems[I], FChildren[Parent], Length(FChildren[Parent]));
    end;
    FHasChildren := True;
  end;
  Result := nil;
  if (Sid > 0) and (Sid < Length(FChildren)) then
    Result := FChildren[Sid];
end;

function THtmlMap.IsInside(Sid, Ancestor: Integer): Boolean;
var
  Element: THtmlElement;
begin
  Element := Find(Sid);
  while (Element <> nil) and (Element.ParentSid <> Ancestor) do
    Element := Find(Element.ParentSid);
  Result := (Element <> nil) and (Ancestor > 0);
end;

{ Patches }

function HtmlPatch(First, Last: Integer; const Text: string): THtmlPatch;
begin
  Result.First := First;
  Result.Last := Last;
  Result.Text := Text;
end;

function SortPatches(const Patches: THtmlPatches): THtmlPatches;
var
  I, J: Integer;
  Patch: THtmlPatch;
begin
  Result := Copy(Patches);
  for I := 1 to High(Result) do
  begin
    Patch := Result[I];
    J := I;
    while (J > 0) and ((Result[J - 1].First > Patch.First) or
      (Result[J - 1].First = Patch.First) and (Result[J - 1].Last > Patch.Last)) do
    begin
      Result[J] := Result[J - 1];
      Dec(J);
    end;
    Result[J] := Patch;
  end;
end;

function ArePatchesValid(const Patches: THtmlPatches; Length_: Integer): Boolean;
var
  I, Place: Integer;
  Sorted: THtmlPatches;
begin
  Sorted := SortPatches(Patches);
  Place := 0;
  for I := 0 to High(Sorted) do
  begin
    if (Sorted[I].First < Place) or (Sorted[I].Last < Sorted[I].First) or
      (Sorted[I].Last > Length_) then
      Exit(False);
    Place := Sorted[I].Last;
  end;
  Result := True;
end;

function ApplyPatches(const Text: string; const Patches: THtmlPatches): string;
var
  I, Place: Integer;
  Sorted: THtmlPatches;
begin
  Sorted := SortPatches(Patches);
  Result := '';
  Place := 0;
  for I := 0 to High(Sorted) do
  begin
    Result := Result + Copy(Text, Place + 1, Sorted[I].First - Place) + Sorted[I].Text;
    Place := Sorted[I].Last;
  end;
  Result := Result + Copy(Text, Place + 1, MaxInt);
end;

{ Slides }

function SlideOfElement(Map: THtmlMap; const Slides: TSids; Sid: Integer): Integer;
var
  Element: THtmlElement;
  I: Integer;
begin
  Element := Map.Find(Sid);
  while Element <> nil do
  begin
    for I := 0 to High(Slides) do
      if Slides[I] = Element.Sid then
        Exit(I);
    Element := Map.Find(Element.ParentSid);
  end;
  Result := -1;
end;

function HoldsSlides(Map: THtmlMap; const Slides: TSids; Sid: Integer): Boolean;
var
  I: Integer;
begin
  Result := False;
  if Map.Find(Sid) = nil then
    Exit;
  for I := 0 to High(Slides) do
    if Slides[I] > 0 then
    begin
      Result := (Slides[I] = Sid) and (Map.Find(Sid) <> nil) or Map.IsInside(Slides[I], Sid);
      if not Result then
        Exit;
    end;
end;

function SlideAtPlace(Map: THtmlMap; const Slides: TSids; Place: Integer): Integer;
var
  I, Best: Integer;
  Element: THtmlElement;
begin
  Result := -1;
  Best := MaxInt;
  for I := 0 to High(Slides) do
  begin
    Element := Map.Find(Slides[I]);
    if (Element <> nil) and (Place >= Element.Range.First) and (Place < Element.Range.Last) and
      (Element.Range.Last - Element.Range.First < Best) then
    begin
      Result := I;
      Best := Element.Range.Last - Element.Range.First;
    end;
  end;
end;

function ChangedAt(const Before, After: string): Integer;
var
  Limit: Integer;
begin
  if Before = After then
    Exit(-1);
  Limit := Min(Length(Before), Length(After));
  Result := 0;
  while (Result < Limit) and (Before[Result + 1] = After[Result + 1]) do
    Inc(Result);
  { Not in the middle of a character }
  while (Result > 0) and (Result < Length(After)) and
    (Ord(After[Result + 1]) and $C0 = $80) do
    Dec(Result);
end;

end.
