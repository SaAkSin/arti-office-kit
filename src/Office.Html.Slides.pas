{ The slides of a page that is a presentation: new ones, copies, their order, and the notes of the
  speaker. Ported from apps/html/src/renderer/document/slide-ops.ts and slide-notes.ts. Which
  elements are the slides is what the inspector in the preview says. }
unit Office.Html.Slides;

{$mode delphi}{$H+}

interface

uses
  Office.Html.Map, Office.Html.Edit;

type
  TSlideNotePlace = (snNone, snAttribute, snElement);

  TSlideNote = record
    Text: string;
    Place: TSlideNotePlace;
    { The attribute that holds it }
    Name: string;
    { The element that holds it }
    Sid: Integer;
  end;

function ReadSlideNote(const Text: string; Map: THtmlMap; Slide: Integer): TSlideNote;
{ Writes the note the way the other slides have theirs. No commands when nothing changes. }
function SlideNoteOps(const Text: string; Map: THtmlMap; const Slides: TSids; Slide: Integer;
  const Note: string): THtmlOps;

{ These give no commands when it cannot be done. Slides count from 0. }

function DuplicateSlideOps(const Text: string; Map: THtmlMap; const Slides: TSids;
  Index: Integer): THtmlOps;
{ Sizes are for pages whose slides have no heading; 0 leaves them out. }
function AddSlideOps(const Text: string; Map: THtmlMap; const Slides: TSids; After: Integer;
  const Title, Body: string; TitleSize, BodySize: Double): THtmlOps;
function RemoveSlideOps(const Text: string; Map: THtmlMap; const Slides: TSids;
  Index: Integer): THtmlOps;
function MoveSlideOps(Map: THtmlMap; const Slides: TSids; From, Index: Integer): THtmlOps;

implementation

uses
  SysUtils, Classes, Math, Office.Numbers, Office.Html.Parser;

const
  NoteNames: array[0..2] of string = ('data-notes', 'data-note', 'data-speaker-notes');
  { What scripts put on the one slide that they show }
  ShownNames: array[0..13] of string = ('active', 'current', 'present', 'is-active', 'is-current',
    'show', 'shown', 'visible', 'is-shown', 'is-visible', 'swiper-slide-active',
    'remark-visible', 'bespoke-marp-active', 'bespoke-active');
  Blanks = [' ', #9, #10, #11, #12, #13];

function Words(const Text: string): TStringArray;
begin
  Result := Text.Split([' ', #9, #10, #11, #12, #13], TStringSplitOptions.ExcludeEmpty);
end;

function Joined(const List: TStringArray): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(List) do
    Result := Result + Copy(' ', 1, Ord(I > 0)) + List[I];
end;

function HasWord(const List: TStringArray; const Word: string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(List) do
    if List[I] = Word then
      Exit(True);
  Result := False;
end;

{ Notes }

function LineEnds(const Text: string): string;
begin
  Result := AdjustLineBreaks(Text, tlbsLF);
end;

{ The text of an element that holds a note }
function NoteText(const Html: string): string;
var
  Text: string;

  procedure Walk(Node: THtmlNode);
  var
    I: Integer;
  begin
    if Node.Kind = hkText then
      Text := Text + HtmlDecode(Node.Value)
    else if Node.Name = 'br' then
      Text := Text + #10
    else
    begin
      for I := 0 to Node.Count - 1 do
        Walk(Node[I]);
      if Node.Name = 'p' then
        Text := Text + #10;
    end;
  end;

var
  Tree: THtmlTree;
begin
  Text := '';
  Tree := THtmlTree.CreateFragment(Html);
  try
    Walk(Tree.Root);
  finally
    Tree.Free;
  end;
  Result := Trim(LineEnds(Text));
end;

function NoteElement(const Text: string; Map: THtmlMap; Slide: THtmlElement): THtmlElement;
var
  I: Integer;
  Element: THtmlElement;
  Names: TStringArray;
begin
  Result := nil;
  for I := 0 to Map.Count - 1 do
  begin
    Element := Map[I];
    if (Element = Slide) or (Element.Range.First < Slide.Inner.First) or
      (Element.Range.Last > Slide.Inner.Last) or
      (Element.Tag <> 'aside') and (Element.Tag <> 'div') then
      Continue;
    Names := Words(ElementAttr(Text, Element, 'class'));
    if (HasWord(Names, 'notes') or HasWord(Names, 'speaker-notes')) and
      ((Result = nil) or (Element.Range.First < Result.Range.First)) then
      Result := Element;
  end;
end;

function ReadSlideNote(const Text: string; Map: THtmlMap; Slide: Integer): TSlideNote;
var
  Element: THtmlElement;
  Attrs: TTagAttrs;
  I, Found: Integer;
begin
  Result := Default(TSlideNote);
  Element := Map.Find(Slide);
  if Element = nil then
    Exit;
  Attrs := ReadTagAttrs(SpanText(Text, Element.StartTag));
  for I := 0 to High(NoteNames) do
  begin
    Found := FindTagAttr(Attrs, NoteNames[I]);
    if Found >= 0 then
    begin
      Result.Text := AttrText(Attrs[Found]);
      Result.Place := snAttribute;
      Result.Name := NoteNames[I];
      Exit;
    end;
  end;
  Element := NoteElement(Text, Map, Element);
  if Element = nil then
    Exit;
  Result.Text := NoteText(SpanText(Text, Element.Inner));
  Result.Place := snElement;
  Result.Sid := Element.Sid;
end;

function SlideNoteOps(const Text: string; Map: THtmlMap; const Slides: TSids; Slide: Integer;
  const Note: string): THtmlOps;
var
  NewText, Tag, ClassText: string;
  Old, Other: TSlideNote;
  Element: THtmlElement;
  Counts: array[0..2] of Integer;
  I, J, Best, Elements: Integer;
  IsUsed: Boolean;
  Seen: TSids;

  function IsOther(Sid: Integer): Boolean;
  var
    K: Integer;
  begin
    Result := (Sid <> Slide) and (Map.Find(Sid) <> nil);
    for K := 0 to High(Seen) do
      if Seen[K] = Sid then
        Exit(False);
    if Result then
      Insert(Sid, Seen, Length(Seen));
  end;

  function NoteHtml: string;
  begin
    Result := StringReplace(EscapeHtml(NewText), #10, '<br>', [rfReplaceAll]);
  end;

begin
  Result := nil;
  if Map.Find(Slide) = nil then
    Exit;
  NewText := LineEnds(Note);
  Old := ReadSlideNote(Text, Map, Slide);
  if Old.Text = NewText then
    Exit;
  Seen := nil;
  if Old.Place = snElement then
  begin
    AddOp(Result, OpInner(Old.Sid, NoteHtml));
    Exit;
  end;
  if Old.Place = snAttribute then
  begin
    IsUsed := NewText <> '';
    for I := 0 to High(Slides) do
      if IsOther(Slides[I]) and (FindTagAttr(ReadTagAttrs(SpanText(Text,
        Map.Find(Slides[I]).StartTag)), Old.Name) >= 0) then
        IsUsed := True;
    if IsUsed then
      AddOp(Result, OpAttr(Slide, Old.Name, NewText))
    else
      AddOp(Result, OpNoAttr(Slide, Old.Name));
    Exit;
  end;
  { None yet: as most of the others have it }
  FillChar(Counts, SizeOf(Counts), 0);
  Elements := 0;
  Tag := '';
  ClassText := '';
  for I := 0 to High(Slides) do
  begin
    if not IsOther(Slides[I]) then
      Continue;
    Other := ReadSlideNote(Text, Map, Slides[I]);
    if Other.Place = snAttribute then
    begin
      for J := 0 to High(NoteNames) do
        Inc(Counts[J], Ord(NoteNames[J] = Other.Name));
    end
    else if Other.Place = snElement then
    begin
      Inc(Elements);
      if Tag = '' then
      begin
        Element := Map.Find(Other.Sid);
        Tag := Element.Tag;
        ClassText := ElementAttr(Text, Element, 'class');
      end;
    end;
  end;
  Best := 0;
  for J := 1 to High(Counts) do
    if Counts[J] > Counts[Best] then
      Best := J;
  if (Elements > 0) and (Counts[Best] < Elements) then
    AddOp(Result, OpInsertHtml(Slide, hpAppend, '<' + Tag + ' class="' + EscapeAttr(ClassText) +
      '">' + NoteHtml + '</' + Tag + '>'))
  else
    AddOp(Result, OpAttr(Slide, NoteNames[Best], NewText));
end;

{ The state that scripts give to slides }

type
  { A text that may be missing }
  TMaybe = record
    IsThere: Boolean;
    Text: string;
  end;

  TSlideState = record
    Element: THtmlElement;
    Tag: string;
    Classes: TStringArray;
    IsHidden: Boolean;
    Aria, Display: TMaybe;
  end;

  { What the shown slide has different from all others }
  TDeck = record
    Shown: Integer;
    States: array of TSlideState;
    ShownClasses: TStringArray;
    HiddenDiffers, HiddenValue, ShownHidden: Boolean;
    AriaDiffers, DisplayDiffers: Boolean;
    AriaValue, ShownAria, DisplayValue, ShownDisplay: TMaybe;
  end;

  TTagChange = record
    { Classes that go }
    Remove: TStringArray;
    DropNotes: Boolean;
    { Attributes that change }
    Settings: THtmlSettings;
    HasDisplay: Boolean;
    Display: TMaybe;
    { Old=New }
    Ids: TStringList;
  end;

function IsSame(const A, B: TMaybe): Boolean;
begin
  Result := (A.IsThere = B.IsThere) and (A.Text = B.Text);
end;

function ReadDisplay(const Style: string): TMaybe;
var
  Settings: THtmlSettings;
  I: Integer;
  Value: string;
begin
  Result := Default(TMaybe);
  Settings := ReadStyle(Style);
  for I := 0 to High(Settings) do
    if LowerCase(Settings[I].Name) = 'display' then
    begin
      Value := LowerCase(Joined(Words(Settings[I].Value)));
      if Value = '' then
        Continue;
      Result.IsThere := True;
      Result.Text := Value;
    end;
end;

function WriteDisplay(const Style: string; const Display: TMaybe): string;
var
  Parts: TStringArray;
  Part: string;
  I: Integer;
begin
  Result := '';
  Parts := Style.Split([';']);
  for I := 0 to High(Parts) do
  begin
    Part := Trim(Parts[I]);
    if (Part = '') or (Pos(':', Part) > 0) and
      (LowerCase(Trim(Copy(Part, 1, Pos(':', Part) - 1))) = 'display') then
      Continue;
    Result := Result + Copy('; ', 1, 2 * Ord(Result <> '')) + Part;
  end;
  if Display.IsThere then
    Result := Result + Copy('; ', 1, 2 * Ord(Result <> '')) + 'display: ' + Display.Text;
end;

function ReadState(const Text: string; Element: THtmlElement): TSlideState;
var
  Attrs: TTagAttrs;
  I: Integer;
begin
  Result := Default(TSlideState);
  Result.Element := Element;
  if Element = nil then
    Exit;
  Result.Tag := SpanText(Text, Element.StartTag);
  Attrs := ReadTagAttrs(Result.Tag);
  I := FindTagAttr(Attrs, 'class');
  if I >= 0 then
    Result.Classes := Words(AttrText(Attrs[I]));
  Result.IsHidden := FindTagAttr(Attrs, 'hidden') >= 0;
  I := FindTagAttr(Attrs, 'aria-hidden');
  if I >= 0 then
  begin
    Result.Aria.IsThere := True;
    Result.Aria.Text := LowerCase(Trim(AttrText(Attrs[I])));
  end;
  I := FindTagAttr(Attrs, 'style');
  if I >= 0 then
    Result.Display := ReadDisplay(AttrText(Attrs[I]));
end;

{ False when no slide is in the source }
function ReadDeck(const Text: string; Map: THtmlMap; const Slides: TSids; out Deck: TDeck): Boolean;
var
  Real: array of Integer;
  I, J, K, Count, Last: Integer;
  None: TMaybe;
  SameHidden, SameAria, SameDisplay: Boolean;
  First: Integer;
begin
  Deck := Default(TDeck);
  Deck.Shown := -1;
  SetLength(Deck.States, Length(Slides));
  Real := nil;
  for I := 0 to High(Slides) do
  begin
    Deck.States[I] := ReadState(Text, Map.Find(Slides[I]));
    if Deck.States[I].Element <> nil then
      Insert(I, Real, Length(Real));
  end;
  Result := Real <> nil;
  if not Result then
    Exit;
  Last := 0;
  for J := 0 to High(ShownNames) do
  begin
    Count := 0;
    for I := 0 to High(Real) do
      if HasWord(Deck.States[Real[I]].Classes, ShownNames[J]) then
      begin
        Inc(Count);
        Last := Real[I];
      end;
    if Count = 1 then
    begin
      Deck.Shown := Last;
      Break;
    end;
  end;
  if (Deck.Shown < 0) and (Length(Real) >= 2) then
  begin
    Count := 0;
    for I := 0 to High(Real) do
      if not Deck.States[Real[I]].IsHidden then
      begin
        Inc(Count);
        Last := Real[I];
      end;
    if Count = 1 then
      Deck.Shown := Last;
  end;
  if (Deck.Shown < 0) and (Length(Real) >= 2) then
  begin
    Count := 0;
    for I := 0 to High(Real) do
      if Deck.States[Real[I]].Aria.Text <> 'true' then
      begin
        Inc(Count);
        Last := Real[I];
      end;
    if Count = 1 then
      Deck.Shown := Last;
  end;
  if (Deck.Shown < 0) and (Length(Real) >= 2) then
  begin
    { One that is shown among many that are not, or that has another way of being shown }
    None.IsThere := True;
    None.Text := 'none';
    for K := -1 to High(Real) do
    begin
      if K >= 0 then
      begin
        if Length(Real) < 3 then
          Break;
        None := Deck.States[Real[K]].Display;
      end;
      Count := 0;
      for I := 0 to High(Real) do
        if IsSame(Deck.States[Real[I]].Display, None) then
          Inc(Count)
        else
          Last := Real[I];
      if Count = Length(Real) - 1 then
      begin
        Deck.Shown := Last;
        Break;
      end;
    end;
  end;
  if Deck.Shown < 0 then
    Exit;
  for J := 0 to High(ShownNames) do
  begin
    Count := 0;
    for I := 0 to High(Real) do
      Inc(Count, Ord(HasWord(Deck.States[Real[I]].Classes, ShownNames[J])));
    if (Count = 1) and HasWord(Deck.States[Deck.Shown].Classes, ShownNames[J]) then
      Insert(ShownNames[J], Deck.ShownClasses, Length(Deck.ShownClasses));
  end;
  Deck.ShownHidden := Deck.States[Deck.Shown].IsHidden;
  Deck.ShownAria := Deck.States[Deck.Shown].Aria;
  Deck.ShownDisplay := Deck.States[Deck.Shown].Display;
  First := -1;
  SameHidden := True;
  SameAria := True;
  SameDisplay := True;
  for I := 0 to High(Real) do
  begin
    if Real[I] = Deck.Shown then
      Continue;
    if First < 0 then
      First := Real[I];
    SameHidden := SameHidden and (Deck.States[Real[I]].IsHidden = Deck.States[First].IsHidden);
    SameAria := SameAria and IsSame(Deck.States[Real[I]].Aria, Deck.States[First].Aria);
    SameDisplay := SameDisplay and IsSame(Deck.States[Real[I]].Display,
      Deck.States[First].Display);
  end;
  if First < 0 then
    Exit;
  { Only what the hidden slides agree on can be given to another. }
  Deck.HiddenValue := Deck.States[First].IsHidden;
  Deck.HiddenDiffers := SameHidden and (Deck.HiddenValue <> Deck.ShownHidden);
  Deck.AriaValue := Deck.States[First].Aria;
  Deck.AriaDiffers := SameAria and not IsSame(Deck.AriaValue, Deck.ShownAria);
  Deck.DisplayValue := Deck.States[First].Display;
  Deck.DisplayDiffers := SameDisplay and not IsSame(Deck.DisplayValue, Deck.ShownDisplay);
end;

{ What makes a slide like the hidden ones }
function HidingChange(const Deck: TDeck; Index: Integer): TTagChange;
begin
  Result := Default(TTagChange);
  if Deck.HiddenDiffers and (Deck.States[Index].IsHidden <> Deck.HiddenValue) then
    if Deck.HiddenValue then
      AddSetting(Result.Settings, 'hidden', '')
    else
      AddNoSetting(Result.Settings, 'hidden');
  if Deck.AriaDiffers and not IsSame(Deck.States[Index].Aria, Deck.AriaValue) then
    if Deck.AriaValue.IsThere then
      AddSetting(Result.Settings, 'aria-hidden', Deck.AriaValue.Text)
    else
      AddNoSetting(Result.Settings, 'aria-hidden');
  Result.HasDisplay := Deck.DisplayDiffers and
    not IsSame(Deck.States[Index].Display, Deck.DisplayValue);
  Result.Display := Deck.DisplayValue;
  Result.Remove := Deck.ShownClasses;
end;

function ChangeTag(const Tag: string; const Change: TTagChange): string;
type
  TAct = (taKeep, taRemove, taSet);
var
  Attrs: TTagAttrs;
  Patches: THtmlPatches;
  I, J, At: Integer;
  Name, Old, Value, More: string;
  Act: TAct;
  Parts: TStringArray;
  Kept: string;
  IsChanged: Boolean;

  function MappedId(const Id: string; out NewId: string): Boolean;
  var
    K: Integer;
  begin
    K := Change.Ids.IndexOfName(Id);
    Result := (K >= 0) and (Id <> '');
    if Result then
      NewId := Change.Ids.ValueFromIndex[K];
  end;

  procedure MapIds;
  var
    K: Integer;
    NewId: string;
  begin
    if (Name = 'id') or (Name = 'for') or (Pos('data-', Name) = 1) then
    begin
      if MappedId(Old, Value) then
        Act := taSet;
    end
    else if Name = 'href' then
    begin
      if (Copy(Old, 1, 1) = '#') and MappedId(Copy(Old, 2, MaxInt), NewId) then
      begin
        Act := taSet;
        Value := '#' + NewId;
      end;
    end
    else if (Name = 'aria-labelledby') or (Name = 'aria-describedby') or
      (Name = 'aria-controls') then
    begin
      Parts := Words(Old);
      for K := 0 to High(Parts) do
        if MappedId(Parts[K], NewId) then
        begin
          Parts[K] := NewId;
          Act := taSet;
        end;
      Value := Joined(Parts);
    end;
  end;

begin
  Attrs := ReadTagAttrs(Tag);
  Patches := nil;
  for I := 0 to High(Attrs) do
  begin
    Name := LowerCase(Attrs[I].Name);
    Old := AttrText(Attrs[I]);
    Act := taKeep;
    if Change.DropNotes and ((Name = 'id') or (Name = NoteNames[0]) or (Name = NoteNames[1]) or
      (Name = NoteNames[2])) then
      Act := taRemove;
    if (Act = taKeep) and (Change.Ids <> nil) then
      MapIds;
    if (Act = taKeep) and (Name = 'class') and (Change.Remove <> nil) then
    begin
      Parts := Words(Old);
      Kept := '';
      IsChanged := False;
      for J := 0 to High(Parts) do
        if HasWord(Change.Remove, Parts[J]) then
          IsChanged := True
        else
          Kept := Trim(Kept + ' ' + Parts[J]);
      if IsChanged then
      begin
        Value := Kept;
        Act := taSet;
        if Kept = '' then
          Act := taRemove;
      end;
    end;
    if Act = taKeep then
      for J := 0 to High(Change.Settings) do
        if Change.Settings[J].Name = Name then
        begin
          Value := Change.Settings[J].Value;
          Act := taSet;
          if not Change.Settings[J].HasValue then
            Act := taRemove;
        end;
    if (Act = taKeep) and Change.HasDisplay and (Name = 'style') then
    begin
      Value := WriteDisplay(Old, Change.Display);
      if Value = '' then
        Act := taRemove
      else if Value <> Old then
        Act := taSet;
    end;
    if Act = taRemove then
      Insert(HtmlPatch(Attrs[I].First, Attrs[I].Last, ''), Patches, Length(Patches))
    else if Act = taSet then
    begin
      if Attrs[I].Quote = #0 then
        Value := '"' + EscapeAttr(Value) + '"'
      else
        Value := EscapeAttr(Value, Attrs[I].Quote);
      Insert(HtmlPatch(Attrs[I].ValueFirst, Attrs[I].ValueLast, Value), Patches, Length(Patches));
    end;
  end;
  More := '';
  for J := 0 to High(Change.Settings) do
    if Change.Settings[J].HasValue and (FindTagAttr(Attrs, Change.Settings[J].Name) < 0) then
      More := More + ' ' + Change.Settings[J].Name + '="' +
        EscapeAttr(Change.Settings[J].Value) + '"';
  if Change.HasDisplay and Change.Display.IsThere and (FindTagAttr(Attrs, 'style') < 0) then
    More := More + ' style="display: ' + EscapeAttr(Change.Display.Text) + '"';
  At := TagInsertPlace(Tag);
  if More <> '' then
    Insert(HtmlPatch(At, At, More), Patches, Length(Patches));
  Result := ApplyPatches(Tag, Patches);
end;

{ Commands for slides }

{ They must all be in the same element. Those that a script made do not count. }
function HaveSameParent(Map: THtmlMap; const Slides: TSids): Boolean;
var
  I, Parent: Integer;
  Element: THtmlElement;
begin
  Parent := -1;
  for I := 0 to High(Slides) do
  begin
    if Slides[I] <= 0 then
      Continue;
    Element := Map.Find(Slides[I]);
    if (Element = nil) or (Parent >= 0) and (Element.ParentSid <> Parent) then
      Exit(False);
    Parent := Element.ParentSid;
  end;
  Result := Parent >= 0;
end;

function SlideAt(Map: THtmlMap; const Slides: TSids; Index: Integer): THtmlElement;
begin
  Result := nil;
  if (Index >= 0) and (Index < Length(Slides)) then
    Result := Map.Find(Slides[Index]);
end;

type
  TIndent = record
    IsAlone: Boolean;
    Prefix, NewLine: string;
  end;

function IndentOf(const Text: string; Element: THtmlElement): TIndent;
var
  I: Integer;
begin
  I := Element.Range.First;
  while (I > 0) and (Text[I] <> #10) do
    Dec(I);
  Result.Prefix := Copy(Text, I + 1, Element.Range.First - I);
  Result.IsAlone := Trim(StringReplace(Result.Prefix, #13, 'x', [rfReplaceAll])) = '';
  I := Element.Range.Last + 1;
  while (I <= Length(Text)) and (Text[I] in [' ', #9]) do
    Inc(I);
  if Copy(Text, I, 2) = #13#10 then
    Result.NewLine := #13#10
  else if (I <= Length(Text)) and (Text[I] = #10) then
    Result.NewLine := #10
  else
  begin
    Result.IsAlone := Result.IsAlone and (I > Length(Text));
    Result.NewLine := #10;
    if Pos(#13#10, Text) > 0 then
      Result.NewLine := #13#10;
  end;
end;

{ An id that nothing has yet }
function FreeId(Used: TStringList; const Id: string): string;
var
  I: Integer;
begin
  I := 2;
  while Used.IndexOf(Id + '-' + IntToStr(I)) >= 0 do
    Inc(I);
  Result := Id + '-' + IntToStr(I);
  Used.Add(Result);
end;

function NewIdList: TStringList;
begin
  Result := TStringList.Create;
  Result.CaseSensitive := True;
  Result.UseLocale := False;
  Result.Duplicates := dupIgnore;
  Result.Sorted := True;
end;

function DuplicateSlideOps(const Text: string; Map: THtmlMap; const Slides: TSids;
  Index: Integer): THtmlOps;
var
  Slide, Element: THtmlElement;
  Deck: TDeck;
  Change, Plain: TTagChange;
  Used, Ids: TStringList;
  Patches: THtmlPatches;
  I: Integer;
  Id, Tag, NewTag, Html: string;
  Indent: TIndent;
begin
  Result := nil;
  Slide := SlideAt(Map, Slides, Index);
  if (Slide = nil) or not HaveSameParent(Map, Slides) or
    not ReadDeck(Text, Map, Slides, Deck) then
    Exit;
  Used := NewIdList;
  Ids := TStringList.Create;
  try
    Ids.CaseSensitive := True;
    for I := 0 to Map.Count - 1 do
    begin
      Id := ElementAttr(Text, Map[I], 'id');
      if Id <> '' then
        Used.Add(Id);
    end;
    { An id with an equals sign would be cut in the list of pairs. }
    Ids.NameValueSeparator := #1;
    for I := 0 to Map.Count - 1 do
    begin
      Element := Map[I];
      if (Element.Range.First < Slide.Range.First) or (Element.Range.Last > Slide.Range.Last) then
        Continue;
      Id := ElementAttr(Text, Element, 'id');
      if (Id <> '') and (Ids.IndexOfName(Id) < 0) then
        Ids.Add(Id + #1 + FreeId(Used, Id));
    end;
    Plain := Default(TTagChange);
    Plain.Ids := Ids;
    Change := HidingChange(Deck, Index);
    Change.Ids := Ids;
    Patches := nil;
    for I := 0 to Map.Count - 1 do
    begin
      Element := Map[I];
      if (Element.Range.First < Slide.Range.First) or (Element.Range.Last > Slide.Range.Last) then
        Continue;
      Tag := SpanText(Text, Element.StartTag);
      if Element = Slide then
        NewTag := ChangeTag(Tag, Change)
      else
        NewTag := ChangeTag(Tag, Plain);
      if NewTag <> Tag then
        Insert(HtmlPatch(Element.StartTag.First - Slide.Range.First,
          Element.StartTag.Last - Slide.Range.First, NewTag), Patches, Length(Patches));
    end;
  finally
    Ids.Free;
    Used.Free;
  end;
  Html := ApplyPatches(SpanText(Text, Slide.Range), Patches);
  Indent := IndentOf(Text, Slide);
  if Indent.IsAlone then
    Html := Indent.NewLine + Indent.Prefix + Html;
  AddOp(Result, OpInsertHtml(Slide.Sid, hpAfter, Html));
end;

function AddSlideOps(const Text: string; Map: THtmlMap; const Slides: TSids; After: Integer;
  const Title, Body: string; TitleSize, BodySize: Double): THtmlOps;
var
  Slide, Heading, Element: THtmlElement;
  Deck: TDeck;
  Change: TTagChange;
  Attrs: TTagAttrs;
  Indent: TIndent;
  I, J: Integer;
  Tag, HeadingHtml, Words_, Inner, Child, Step, Html: string;

  function SizeText(Size: Double): string;
  begin
    Result := '';
    if Size > 0 then
      Result := ' style="font-size: ' + DoubleToJsonText(Floor(Size * 100 + 0.5) / 100) + 'px"';
  end;

begin
  Result := nil;
  Slide := SlideAt(Map, Slides, After);
  if (Slide = nil) or not Slide.HasEndTag or not HaveSameParent(Map, Slides) or
    not ReadDeck(Text, Map, Slides, Deck) then
    Exit;
  Change := HidingChange(Deck, After);
  Change.DropNotes := True;
  if FindTagAttr(ReadTagAttrs(Deck.States[After].Tag), 'data-title') >= 0 then
    AddSetting(Change.Settings, 'data-title', Title);
  Tag := ChangeTag(Deck.States[After].Tag, Change);
  Heading := nil;
  for I := 0 to Map.Count - 1 do
  begin
    Element := Map[I];
    if (Element <> Slide) and (Element.Range.First >= Slide.Range.First) and
      (Element.Range.Last <= Slide.Range.Last) and
      ((Element.Tag = 'h1') or (Element.Tag = 'h2') or (Element.Tag = 'h3')) and
      ((Heading = nil) or (Element.Range.First < Heading.Range.First)) then
      Heading := Element;
  end;
  HeadingHtml := '';
  if Heading <> nil then
  begin
    Attrs := ReadTagAttrs(SpanText(Text, Heading.StartTag));
    J := FindTagAttr(Attrs, 'class');
    if J >= 0 then
      HeadingHtml := ' class="' + EscapeAttr(AttrText(Attrs[J])) + '"';
    HeadingHtml := '<' + Heading.Tag + HeadingHtml + '>' + EscapeHtml(Title) + '</' +
      Heading.Tag + '>';
  end
  else if TitleSize > 0 then
    HeadingHtml := '<h2' + SizeText(TitleSize) + '>' + EscapeHtml(Title) + '</h2>';
  Words_ := '<p' + SizeText(BodySize) + '>' + EscapeHtml(Body) + '</p>';
  Indent := IndentOf(Text, Slide);
  Inner := SpanText(Text, Slide.Inner);
  { One element around both keeps them together where a slide spreads what is in it. }
  if Indent.IsAlone and (Pos(#10, Inner) > 0) then
  begin
    Child := Indent.Prefix + '  ';
    I := Pos(#10, Inner);
    while I > 0 do
    begin
      J := I + 1;
      while (J <= Length(Inner)) and (Inner[J] in [' ', #9]) do
        Inc(J);
      if (J <= Length(Inner)) and (Inner[J] = '<') then
      begin
        Child := Copy(Inner, I + 1, J - I - 1);
        Break;
      end;
      I := Pos(#10, Inner, I + 1);
    end;
    Step := '  ';
    if (Pos(Indent.Prefix, Child) = 1) or (Indent.Prefix = '') then
      if Length(Child) > Length(Indent.Prefix) then
        Step := Copy(Child, Length(Indent.Prefix) + 1, MaxInt);
    Html := Tag + Indent.NewLine + Child + '<div>';
    if HeadingHtml <> '' then
      Html := Html + Indent.NewLine + Child + Step + HeadingHtml;
    Html := Html + Indent.NewLine + Child + Step + Words_ + Indent.NewLine + Child + '</div>' +
      Indent.NewLine + Indent.Prefix + '</' + Slide.Tag + '>';
  end
  else
    Html := Tag + '<div>' + HeadingHtml + Words_ + '</div></' + Slide.Tag + '>';
  if Indent.IsAlone then
    Html := Indent.NewLine + Indent.Prefix + Html;
  AddOp(Result, OpInsertHtml(Slide.Sid, hpAfter, Html));
end;

function RemoveSlideOps(const Text: string; Map: THtmlMap; const Slides: TSids;
  Index: Integer): THtmlOps;
var
  Slide, Target: THtmlElement;
  Deck: TDeck;
  I, Next: Integer;
  Classes: string;
  Settings: THtmlSettings;
begin
  Result := nil;
  Slide := SlideAt(Map, Slides, Index);
  if (Length(Slides) <= 1) or (Slide = nil) or not HaveSameParent(Map, Slides) or
    not ReadDeck(Text, Map, Slides, Deck) then
    Exit;
  AddOp(Result, OpRemoveElement(Slide.Sid));
  if Deck.Shown <> Index then
    Exit;
  { Another slide is shown in its place. }
  Next := Index + 1;
  if Next > High(Slides) then
    Next := Index - 1;
  Target := SlideAt(Map, Slides, Next);
  if Target = nil then
    Exit(nil);
  Classes := Joined(Deck.States[Next].Classes);
  for I := 0 to High(Deck.ShownClasses) do
    if not HasWord(Deck.States[Next].Classes, Deck.ShownClasses[I]) then
      Classes := Trim(Classes + ' ' + Deck.ShownClasses[I]);
  if Classes <> Joined(Deck.States[Next].Classes) then
    AddOp(Result, OpAttr(Target.Sid, 'class', Classes));
  if Deck.HiddenDiffers and (Deck.States[Next].IsHidden <> Deck.ShownHidden) then
    if Deck.ShownHidden then
      AddOp(Result, OpAttr(Target.Sid, 'hidden', ''))
    else
      AddOp(Result, OpNoAttr(Target.Sid, 'hidden'));
  if Deck.AriaDiffers and not IsSame(Deck.States[Next].Aria, Deck.ShownAria) then
    if Deck.ShownAria.IsThere then
      AddOp(Result, OpAttr(Target.Sid, 'aria-hidden', Deck.ShownAria.Text))
    else
      AddOp(Result, OpNoAttr(Target.Sid, 'aria-hidden'));
  if Deck.DisplayDiffers and not IsSame(Deck.States[Next].Display, Deck.ShownDisplay) then
  begin
    Settings := nil;
    if Deck.ShownDisplay.IsThere then
      AddSetting(Settings, 'display', Deck.ShownDisplay.Text)
    else
      AddNoSetting(Settings, 'display');
    AddOp(Result, OpStyle(Target.Sid, Settings));
  end;
end;

function MoveSlideOps(Map: THtmlMap; const Slides: TSids; From, Index: Integer): THtmlOps;
var
  Slide, Ref: THtmlElement;
  Position: THtmlPosition;
begin
  Result := nil;
  Slide := SlideAt(Map, Slides, From);
  Ref := SlideAt(Map, Slides, Index);
  if (From = Index) or (Slide = nil) or (Ref = nil) or not HaveSameParent(Map, Slides) then
    Exit;
  Position := hpBefore;
  if From < Index then
    Position := hpAfter;
  AddOp(Result, OpMove(Slide.Sid, Position, Ref.Sid));
end;

end.
