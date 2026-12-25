{ The commands that change a page: each becomes a few replacements in its text.
  Ported from apps/html/src/renderer/document/ops.ts, slide-notes.ts (readStartTagAttrs),
  insert-presets.ts, move-target.ts, image-style.ts, background-style.ts and float-position.ts.
  The command that looks for a piece of text is only for the AI and is not here. }
unit Office.Html.Edit;

{$mode delphi}{$H+}

interface

uses
  Office.Html.Map;

type
  { An attribute of a start tag. Places count from the start of the tag. }
  TTagAttr = record
    Name: string;
    { With the space before the name }
    First, Last: Integer;
    Lead: string;
    HasValue: Boolean;
    ValueFirst, ValueLast: Integer;
    { #0 when there is no quotation mark }
    Quote: Char;
    { As the source has it }
    Raw: string;
  end;
  TTagAttrs = array of TTagAttr;

  { A name and a value. Without a value the name goes. }
  THtmlSetting = record
    Name, Value: string;
    HasValue: Boolean;
  end;
  THtmlSettings = array of THtmlSetting;

  THtmlOpKind = (hoReplaceElement, hoSetInner, hoSetText, hoInsert, hoRemove, hoMove, hoSetAttr,
    hoSetStyle, hoSetTag, hoSetTextNode, hoWrapText, hoUnwrap);
  THtmlPosition = (hpBefore, hpAfter, hpPrepend, hpAppend);

  THtmlOp = record
    Kind: THtmlOpKind;
    Sid: Integer;
    { The new text or HTML, or the value of an attribute }
    Text: string;
    { Of the attribute or the new tag }
    Name: string;
    { False removes the attribute. }
    HasValue: Boolean;
    Position: THtmlPosition;
    RefSid: Integer;
    { Which text of the element, and characters of it as the page counts them }
    Index, First, Last: Integer;
    { Styles, or the attributes of a wrapped text }
    Settings: THtmlSettings;
  end;
  THtmlOps = array of THtmlOp;

  THtmlProblem = (hbNone, hbBadArguments, hbNoSuchElement, hbVoid, hbNoChange, hbOverlap);

{ hbNone, or what is wrong with the first command that cannot be carried out. All or nothing. }
function CompileOps(const Text: string; Map: THtmlMap; const Ops: THtmlOps;
  out Patches: THtmlPatches): THtmlProblem;

function OpInner(Sid: Integer; const Html: string): THtmlOp;
function OpText(Sid, Index: Integer; const Text: string): THtmlOp;
function OpInsertHtml(Sid: Integer; Position: THtmlPosition; const Html: string): THtmlOp;
function OpRemoveElement(Sid: Integer): THtmlOp;
function OpMove(Sid: Integer; Position: THtmlPosition; RefSid: Integer): THtmlOp;
function OpAttr(Sid: Integer; const Name, Value: string): THtmlOp;
function OpNoAttr(Sid: Integer; const Name: string): THtmlOp;
function OpStyle(Sid: Integer; const Settings: THtmlSettings): THtmlOp;
function OpTag(Sid: Integer; const Tag: string): THtmlOp;
function OpWrap(Sid, Index, First, Last: Integer; const Tag: string;
  const Settings: THtmlSettings = nil): THtmlOp;
procedure AddOp(var Ops: THtmlOps; const Op: THtmlOp);
procedure AddSetting(var Settings: THtmlSettings; const Name, Value: string);
procedure AddNoSetting(var Settings: THtmlSettings; const Name: string);

function ReadTagAttrs(const StartTag: string): TTagAttrs;
function FindTagAttr(const Attrs: TTagAttrs; const Name: string): Integer;
{ What the value says, with plain line ends }
function AttrText(const Attr: TTagAttr): string;
{ The value of an attribute, or nothing }
function ElementAttr(const Text: string; Element: THtmlElement; const Name: string): string;
{ Before the > or /> of a start tag }
function TagInsertPlace(const StartTag: string): Integer;
function EscapeHtml(const Text: string): string;
function EscapeAttr(const Value: string; Quote: Char = '"'): string;
function IsVoidTag(const Tag: string): Boolean;
{ The parts of a style attribute }
function ReadStyle(const Value: string): THtmlSettings;

{ Places in a text as the file has it, in bytes, and as the page counts it, in UTF-16 units }
function PageToSource(const Raw: string; Units: Integer): Integer;
function SourceToPage(const Raw: string; Place: Integer): Integer;

type
  THtmlInsert = (niHeading, niParagraph, niList, niButton, niImage, niTable, niSection, niDivider);

{ New things to put in. Sizes are for slides: 0 leaves them out. }
function InsertHtml(Kind: THtmlInsert; const Image: string; Rows, Columns: Integer;
  HeadingSize, BodySize: Integer): string;
{ Where it goes: after what is selected, or into the slide that is shown. False when the page has
  no place for it. }
function InsertOp(Map: THtmlMap; Selected: Integer; const Html: string; Slide: Integer;
  out Op: THtmlOp): Boolean;
{ Up is before the element's neighbor, or out of its parent }
function MoveOp(Map: THtmlMap; Sid: Integer; IsDown: Boolean; out Op: THtmlOp): Boolean;
function IsStructural(const Tag: string): Boolean;
function IsListPart(const Tag: string): Boolean;

type
  TImageTurn = record
    { 0, 90, 180 or 270, clockwise }
    Rotate: Integer;
    FlipH, FlipV: Boolean;
  end;

function ReadImageTurn(const Style: string): TImageTurn;
{ Nothing when the picture is as it was }
function ImageTurnText(const Turn: TImageTurn): string;
function TurnedImage(const Turn: TImageTurn; IsRight: Boolean): TImageTurn;
{ As one sees it on the screen }
function FlippedImage(const Turn: TImageTurn; IsHorizontal: Boolean): TImageTurn;
{ -1 left, 0 center, 1 right }
function ImageAlignSettings(Align: Integer): THtmlSettings;
{ 2 when the margins say something else }
function ImageAlignOf(const MarginLeft, MarginRight: string): Integer;
{ A color in the place of a gradient, but behind a picture. An empty color is none. }
function BackgroundSettings(const Color, Image: string): THtmlSettings;
{ What someone typed, such as a: b; c: d }
function ReadDeclarations(const Css: string): THtmlSettings;

implementation

uses
  SysUtils, Math, Office.Html.Parser;

const
  Blanks = [' ', #9, #10, #11, #12, #13];

function IsOneOf(const Tag, Names: string): Boolean;
begin
  Result := Pos(' ' + Tag + ' ', ' ' + Names + ' ') > 0;
end;

function IsVoidTag(const Tag: string): Boolean;
begin
  Result := IsOneOf(Tag, 'area base br col embed hr img input link meta source track wbr');
end;

function IsStructural(const Tag: string): Boolean;
begin
  Result := IsOneOf(Tag, 'html head body');
end;

function IsListPart(const Tag: string): Boolean;
begin
  Result := IsOneOf(Tag,
    'li dt dd tr td th thead tbody tfoot caption colgroup col option optgroup');
end;

function Replaced(const Text, Old, New_: string): string;
begin
  Result := StringReplace(Text, Old, New_, [rfReplaceAll]);
end;

function EscapeHtml(const Text: string): string;
begin
  Result := Replaced(Replaced(Replaced(Text, '&', '&amp;'), '<', '&lt;'), '>', '&gt;');
end;

function EscapeAttr(const Value: string; Quote: Char): string;
begin
  Result := Replaced(Value, '&', '&amp;');
  if Quote = '''' then
    Result := Replaced(Result, '''', '&#39;')
  else
    Result := Replaced(Result, '"', '&quot;');
end;

{ Attributes }

function ReadTagAttrs(const StartTag: string): TTagAttrs;
var
  I, From, Size: Integer;
  Attr: TTagAttr;
  Quote: Char;

  function At(Index: Integer): Char;
  begin
    Result := #0;
    if Index <= Length(StartTag) then
      Result := StartTag[Index];
  end;

begin
  Result := nil;
  I := 2;
  while (I <= Length(StartTag)) and not (StartTag[I] in Blanks + ['/', '>']) do
    Inc(I);
  if I = 2 then
    Exit;
  while True do
  begin
    Attr := Default(TTagAttr);
    Attr.First := I - 1;
    while At(I) in Blanks do
      Inc(I);
    Attr.Lead := Copy(StartTag, Attr.First + 1, I - 1 - Attr.First);
    From := I;
    while (I <= Length(StartTag)) and
      not (StartTag[I] in Blanks + ['"', '''', '<', '>', '/', '=']) do
      Inc(I);
    if (Attr.Lead = '') or (I = From) then
      Exit;
    Attr.Name := Copy(StartTag, From, I - From);
    Attr.Last := I - 1;
    Attr.ValueFirst := I - 1;
    Attr.ValueLast := I - 1;
    From := I;
    while At(From) in Blanks do
      Inc(From);
    if At(From) = '=' then
    begin
      Inc(From);
      while At(From) in Blanks do
        Inc(From);
      Quote := At(From);
      if Quote in ['"', ''''] then
      begin
        Size := Pos(Quote, StartTag, From + 1);
        if Size > 0 then
        begin
          Attr.HasValue := True;
          Attr.Quote := Quote;
          Attr.ValueFirst := From;
          Attr.ValueLast := Size - 1;
          I := Size + 1;
        end;
      end
      else
      begin
        Size := From;
        while (Size <= Length(StartTag)) and
          not (StartTag[Size] in Blanks + ['"', '''', '=', '<', '>', '`']) do
          Inc(Size);
        if Size > From then
        begin
          Attr.HasValue := True;
          Attr.ValueFirst := From - 1;
          Attr.ValueLast := Size - 1;
          I := Size;
        end;
      end;
      Attr.Last := I - 1;
    end;
    Attr.Raw := Copy(StartTag, Attr.ValueFirst + 1, Attr.ValueLast - Attr.ValueFirst);
    Insert(Attr, Result, Length(Result));
  end;
end;

function FindTagAttr(const Attrs: TTagAttrs; const Name: string): Integer;
begin
  for Result := 0 to High(Attrs) do
    if SameText(Attrs[Result].Name, Name) then
      Exit;
  Result := -1;
end;

function AttrText(const Attr: TTagAttr): string;
begin
  Result := AdjustLineBreaks(HtmlDecode(Attr.Raw, True), tlbsLF);
end;

function ElementAttr(const Text: string; Element: THtmlElement; const Name: string): string;
var
  Attrs: TTagAttrs;
  I: Integer;
begin
  Result := '';
  if Element = nil then
    Exit;
  Attrs := ReadTagAttrs(SpanText(Text, Element.StartTag));
  I := FindTagAttr(Attrs, Name);
  if I >= 0 then
    Result := AttrText(Attrs[I]);
end;

function TagInsertPlace(const StartTag: string): Integer;
begin
  Result := Length(StartTag);
  if (Result = 0) or (StartTag[Result] <> '>') then
    Exit;
  Dec(Result);
  if (Result > 0) and (StartTag[Result] = '/') then
    Dec(Result);
  while (Result > 0) and (StartTag[Result] in Blanks) do
    Dec(Result);
end;

function ReadStyle(const Value: string): THtmlSettings;
var
  Parts: TStringArray;
  Part: string;
  I, At: Integer;
begin
  Result := nil;
  Parts := Value.Split([';']);
  for I := 0 to High(Parts) do
  begin
    Part := Trim(Parts[I]);
    if Part = '' then
      Continue;
    At := Pos(':', Part);
    if At = 0 then
      AddSetting(Result, Part, '')
    else
      AddSetting(Result, Trim(Copy(Part, 1, At - 1)), Trim(Copy(Part, At + 1, MaxInt)));
  end;
end;

function StyleText(const Settings: THtmlSettings): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Settings) do
    Result := Result + Copy('; ', 1, 2 * Ord(I > 0)) + Settings[I].Name + ': ' +
      Settings[I].Value;
end;

procedure AddSetting(var Settings: THtmlSettings; const Name, Value: string);
var
  Setting: THtmlSetting;
begin
  Setting.Name := Name;
  Setting.Value := Value;
  Setting.HasValue := True;
  Insert(Setting, Settings, Length(Settings));
end;

procedure AddNoSetting(var Settings: THtmlSettings; const Name: string);
begin
  AddSetting(Settings, Name, '');
  Settings[High(Settings)].HasValue := False;
end;

{ Places }

{ The next character or reference: how many bytes, and how many units it is on the page }
procedure NextUnit(const Raw: string; At: Integer; out Size, Units: Integer);
var
  I, From: Integer;
  Code: Int64;
begin
  Units := 1;
  if Raw[At] = '&' then
  begin
    Code := 0;
    I := At + 1;
    From := I;
    if (I <= Length(Raw)) and (Raw[I] = '#') then
    begin
      Inc(I);
      if (I <= Length(Raw)) and (Raw[I] = 'x') then
      begin
        Inc(I);
        From := I;
        while (I <= Length(Raw)) and (Raw[I] in ['0'..'9', 'a'..'f', 'A'..'F']) do
          Inc(I);
        Code := StrToInt64Def('$' + Copy(Raw, From, Min(I - From, 12)), 0);
      end
      else
      begin
        From := I;
        while (I <= Length(Raw)) and (Raw[I] in ['0'..'9']) do
          Inc(I);
        Code := StrToInt64Def(Copy(Raw, From, Min(I - From, 12)), 0);
      end;
    end
    else if (I <= Length(Raw)) and (Raw[I] in ['a'..'z', 'A'..'Z']) then
      while (I <= Length(Raw)) and (Raw[I] in ['a'..'z', 'A'..'Z', '0'..'9']) do
        Inc(I);
    if (I > From) and (I <= Length(Raw)) and (Raw[I] = ';') then
    begin
      Size := I - At + 1;
      if Code > $FFFF then
        Units := 2;
      Exit;
    end;
  end;
  Size := 1;
  while (At + Size <= Length(Raw)) and (Ord(Raw[At + Size]) and $C0 = $80) do
    Inc(Size);
  if Size = 4 then
    Units := 2;
end;

function PageToSource(const Raw: string; Units: Integer): Integer;
var
  Seen, Size, Step: Integer;
begin
  Result := 0;
  Seen := 0;
  while (Result < Length(Raw)) and (Seen < Units) do
  begin
    NextUnit(Raw, Result + 1, Size, Step);
    Inc(Result, Size);
    Inc(Seen, Step);
  end;
end;

function SourceToPage(const Raw: string; Place: Integer): Integer;
var
  At, Size, Step: Integer;
begin
  Result := 0;
  At := 0;
  while At < Min(Place, Length(Raw)) do
  begin
    NextUnit(Raw, At + 1, Size, Step);
    Inc(At, Size);
    Inc(Result, Step);
  end;
end;

{ Commands }

function NewOp(Kind: THtmlOpKind; Sid: Integer): THtmlOp;
begin
  Result := Default(THtmlOp);
  Result.Kind := Kind;
  Result.Sid := Sid;
end;

function OpInner(Sid: Integer; const Html: string): THtmlOp;
begin
  Result := NewOp(hoSetInner, Sid);
  Result.Text := Html;
end;

function OpText(Sid, Index: Integer; const Text: string): THtmlOp;
begin
  Result := NewOp(hoSetTextNode, Sid);
  Result.Index := Index;
  Result.Text := Text;
end;

function OpInsertHtml(Sid: Integer; Position: THtmlPosition; const Html: string): THtmlOp;
begin
  Result := NewOp(hoInsert, Sid);
  Result.Position := Position;
  Result.Text := Html;
end;

function OpRemoveElement(Sid: Integer): THtmlOp;
begin
  Result := NewOp(hoRemove, Sid);
end;

function OpMove(Sid: Integer; Position: THtmlPosition; RefSid: Integer): THtmlOp;
begin
  Result := NewOp(hoMove, Sid);
  Result.Position := Position;
  Result.RefSid := RefSid;
end;

function OpAttr(Sid: Integer; const Name, Value: string): THtmlOp;
begin
  Result := NewOp(hoSetAttr, Sid);
  Result.Name := Name;
  Result.Text := Value;
  Result.HasValue := True;
end;

function OpNoAttr(Sid: Integer; const Name: string): THtmlOp;
begin
  Result := NewOp(hoSetAttr, Sid);
  Result.Name := Name;
end;

function OpStyle(Sid: Integer; const Settings: THtmlSettings): THtmlOp;
begin
  Result := NewOp(hoSetStyle, Sid);
  Result.Settings := Settings;
end;

function OpTag(Sid: Integer; const Tag: string): THtmlOp;
begin
  Result := NewOp(hoSetTag, Sid);
  Result.Name := Tag;
end;

function OpWrap(Sid, Index, First, Last: Integer; const Tag: string;
  const Settings: THtmlSettings): THtmlOp;
begin
  Result := NewOp(hoWrapText, Sid);
  Result.Index := Index;
  Result.First := First;
  Result.Last := Last;
  Result.Name := Tag;
  Result.Settings := Settings;
end;

procedure AddOp(var Ops: THtmlOps; const Op: THtmlOp);
begin
  Insert(Op, Ops, Length(Ops));
end;

function IsAttrName(const Name: string): Boolean;
var
  I: Integer;
begin
  Result := Name <> '';
  for I := 1 to Length(Name) do
    if Name[I] in Blanks + ['"', '''', '>', '/', '='] then
      Exit(False);
end;

function IsTagName(const Name: string): Boolean;
var
  I: Integer;
begin
  Result := (Name <> '') and (Name[1] in ['a'..'z', 'A'..'Z']);
  for I := 1 to Length(Name) do
    if not (Name[I] in ['a'..'z', 'A'..'Z', '0'..'9', '-']) then
      Exit(False);
end;

function LineStart(const Text: string; Place: Integer): Integer;
begin
  Result := Place;
  while (Result > 0) and (Text[Result] <> #10) do
    Dec(Result);
end;

function IsIndent(const Text: string; First, Last: Integer): Boolean;
var
  I: Integer;
begin
  for I := First + 1 to Last do
    if not (Text[I] in [' ', #9]) then
      Exit(False);
  Result := True;
end;

function IsLineEndAt(const Text: string; Place: Integer): Boolean;
begin
  Result := (Place < Length(Text)) and (Text[Place + 1] = #10);
end;

{ The element, or its whole line when it stands alone on it }
function LineSpan(const Text: string; const Range: THtmlSpan; out IsLine: Boolean): THtmlSpan;
var
  Start: Integer;
begin
  Result := Range;
  Start := LineStart(Text, Range.First);
  IsLine := IsIndent(Text, Start, Range.First) and IsLineEndAt(Text, Range.Last);
  if IsLine then
    Result := HtmlSpan(Start, Range.Last + 1);
end;

function CompileOps(const Text: string; Map: THtmlMap; const Ops: THtmlOps;
  out Patches: THtmlPatches): THtmlProblem;
var
  List: THtmlPatches;
  Element: THtmlElement;
  Op: THtmlOp;

  procedure Put(First, Last: Integer; const NewText: string);
  begin
    Insert(HtmlPatch(First, Last, NewText), List, Length(List));
  end;

  procedure Move;
  var
    Ref: THtmlElement;
    Span: THtmlSpan;
    IsLine: Boolean;
    Chunk: string;
    At: Integer;
  begin
    Ref := Map.Find(Op.RefSid);
    if Ref = nil then
    begin
      Result := hbNoSuchElement;
      Exit;
    end;
    if (Op.Position in [hpPrepend, hpAppend]) or (Element.Range.First <= Ref.Range.First) and
      (Element.Range.Last >= Ref.Range.Last) then
    begin
      Result := hbBadArguments;
      Exit;
    end;
    Span := LineSpan(Text, Element.Range, IsLine);
    Chunk := SpanText(Text, Span);
    Put(Span.First, Span.Last, '');
    if not IsLine then
    begin
      At := Ref.Range.Last;
      if Op.Position = hpBefore then
        At := Ref.Range.First;
    end
    else if Op.Position = hpBefore then
    begin
      At := LineStart(Text, Ref.Range.First);
      if not IsIndent(Text, At, Ref.Range.First) then
        At := Ref.Range.First;
    end
    else
    begin
      At := Ref.Range.Last;
      if IsLineEndAt(Text, At) then
        Inc(At)
      else
        Chunk := #10 + Copy(Chunk, 1, Length(Chunk) - 1);
    end;
    Put(At, At, Chunk);
  end;

  { Writes the value of an attribute that has a quotation mark, or the attribute as new }
  procedure WriteAttr(const Tag: string; const Attrs: TTagAttrs; Found: Integer;
    const Name, Value: string);
  var
    Base, At: Integer;
  begin
    Base := Element.StartTag.First;
    if Found < 0 then
    begin
      At := Base + TagInsertPlace(Tag);
      Put(At, At, ' ' + Name + '="' + EscapeAttr(Value) + '"');
    end
    else if Attrs[Found].Quote <> #0 then
      Put(Base + Attrs[Found].ValueFirst, Base + Attrs[Found].ValueLast,
        EscapeAttr(Value, Attrs[Found].Quote))
    else
      Put(Base + Attrs[Found].First, Base + Attrs[Found].Last,
        Attrs[Found].Lead + Name + '="' + EscapeAttr(Value) + '"');
  end;

  procedure SetAttr;
  var
    Tag: string;
    Attrs: TTagAttrs;
    Found: Integer;
  begin
    if not IsAttrName(Op.Name) then
    begin
      Result := hbBadArguments;
      Exit;
    end;
    Tag := SpanText(Text, Element.StartTag);
    Attrs := ReadTagAttrs(Tag);
    Found := FindTagAttr(Attrs, Op.Name);
    if Op.HasValue then
      WriteAttr(Tag, Attrs, Found, Op.Name, Op.Text)
    else if Found >= 0 then
      Put(Element.StartTag.First + Attrs[Found].First, Element.StartTag.First + Attrs[Found].Last,
        '');
  end;

  procedure SetStyle;
  var
    Tag, Style: string;
    Attrs: TTagAttrs;
    Settings: THtmlSettings;
    Found, I, J: Integer;
  begin
    Tag := SpanText(Text, Element.StartTag);
    Attrs := ReadTagAttrs(Tag);
    Found := FindTagAttr(Attrs, 'style');
    Settings := nil;
    if Found >= 0 then
      Settings := ReadStyle(Attrs[Found].Raw);
    for I := 0 to High(Op.Settings) do
    begin
      J := 0;
      while (J < Length(Settings)) and not SameText(Settings[J].Name, Op.Settings[I].Name) do
        Inc(J);
      if not Op.Settings[I].HasValue then
        Delete(Settings, J, 1)
      else if J < Length(Settings) then
        Settings[J].Value := Op.Settings[I].Value
      else
        AddSetting(Settings, Op.Settings[I].Name, Op.Settings[I].Value);
    end;
    Style := StyleText(Settings);
    if Style <> '' then
      WriteAttr(Tag, Attrs, Found, 'style', Style)
    else if (Found >= 0) and (Attrs[Found].Quote <> #0) then
      Put(Element.StartTag.First + Attrs[Found].First, Element.StartTag.First + Attrs[Found].Last,
        '');
  end;

  procedure SetTag;
  var
    Tag: string;
  begin
    Tag := LowerCase(Op.Name);
    if not IsTagName(Tag) then
      Result := hbBadArguments
    else if Tag = Element.Tag then
      Result := hbNoChange
    else if IsVoidTag(Tag) <> IsVoidTag(Element.Tag) then
      Result := hbBadArguments
    else
    begin
      Put(Element.StartTag.First + 1, Element.StartTag.First + 1 + Length(Element.Tag), Tag);
      if Element.HasEndTag then
        Put(Element.EndTag.First + 2, Element.EndTag.First + 2 + Length(Element.Tag), Tag);
    end;
  end;

  procedure Wrap;
  var
    Raw, Attrs: string;
    First, Last, Base, I: Integer;
  begin
    if (Op.Index < 0) or (Op.Index >= Length(Element.Texts)) or not IsTagName(Op.Name) then
    begin
      Result := hbBadArguments;
      Exit;
    end;
    Base := Element.Texts[Op.Index].First;
    Raw := SpanText(Text, Element.Texts[Op.Index]);
    First := PageToSource(Raw, Op.First);
    Last := PageToSource(Raw, Op.Last);
    if Last <= First then
    begin
      Result := hbBadArguments;
      Exit;
    end;
    Attrs := '';
    for I := 0 to High(Op.Settings) do
      if IsAttrName(Op.Settings[I].Name) then
        Attrs := Attrs + ' ' + Op.Settings[I].Name + '="' + EscapeAttr(Op.Settings[I].Value) +
          '"';
    Put(Base + First, Base + First, '<' + Op.Name + Attrs + '>');
    Put(Base + Last, Base + Last, '</' + Op.Name + '>');
  end;

var
  I, At: Integer;
  Span: THtmlSpan;
  IsLine: Boolean;
  Sorted: THtmlPatches;
begin
  Result := hbNone;
  Patches := nil;
  List := nil;
  for I := 0 to High(Ops) do
  begin
    Op := Ops[I];
    Element := Map.Find(Op.Sid);
    if Element = nil then
      Exit(hbNoSuchElement);
    case Op.Kind of
      hoReplaceElement:
        Put(Element.Range.First, Element.Range.Last, Op.Text);
      hoSetInner, hoSetText:
        if IsVoidTag(Element.Tag) then
          Result := hbVoid
        else if Op.Kind = hoSetText then
          Put(Element.Inner.First, Element.Inner.Last, EscapeHtml(Op.Text))
        else
          Put(Element.Inner.First, Element.Inner.Last, Op.Text);
      hoInsert:
        begin
          case Op.Position of
            hpBefore: At := Element.Range.First;
            hpAfter: At := Element.Range.Last;
            hpPrepend: At := Element.Inner.First;
          else
            At := Element.Inner.Last;
          end;
          if (Op.Position in [hpPrepend, hpAppend]) and IsVoidTag(Element.Tag) then
            Result := hbVoid
          else
            Put(At, At, Op.Text);
        end;
      hoRemove:
        begin
          Span := LineSpan(Text, Element.Range, IsLine);
          Put(Span.First, Span.Last, '');
        end;
      hoMove: Move;
      hoSetAttr: SetAttr;
      hoSetStyle: SetStyle;
      hoSetTag: SetTag;
      hoSetTextNode:
        if (Op.Index < 0) or (Op.Index >= Length(Element.Texts)) then
          Result := hbBadArguments
        else
          Put(Element.Texts[Op.Index].First, Element.Texts[Op.Index].Last, EscapeHtml(Op.Text));
      hoWrapText: Wrap;
      hoUnwrap:
        if not Element.HasEndTag then
          Result := hbVoid
        else
        begin
          Put(Element.StartTag.First, Element.StartTag.Last, '');
          Put(Element.EndTag.First, Element.EndTag.Last, '');
        end;
    end;
    if Result <> hbNone then
      Exit;
  end;
  Sorted := SortPatches(List);
  for I := 1 to High(Sorted) do
    if Sorted[I].First < Sorted[I - 1].Last then
      Exit(hbOverlap);
  Patches := List;
end;

{ New things }

function InsertHtml(Kind: THtmlInsert; const Image: string; Rows, Columns: Integer;
  HeadingSize, BodySize: Integer): string;
const
  Cell = 'style="border: 1px solid #d0d5dd; padding: 8px; text-align: left;"';
  Heading = '새 제목';
  Words = '여기에 텍스트를 입력하세요.';

  function SizeStyle(Size: Integer): string;
  begin
    Result := '';
    if Size > 0 then
      Result := Format(' style="font-size: %dpx;"', [Size]);
  end;

var
  I: Integer;
  Head, Row, Size: string;
begin
  Size := '';
  if BodySize > 0 then
    Size := Format(' font-size: %dpx;', [BodySize]);
  case Kind of
    niHeading:
      Result := '<h2' + SizeStyle(HeadingSize) + '>' + Heading + '</h2>';
    niParagraph:
      Result := '<p' + SizeStyle(BodySize) + '>' + Words + '</p>';
    niList:
      begin
        Result := '<ul' + SizeStyle(BodySize) + '>'#10;
        for I := 1 to 3 do
          Result := Result + '  <li>목록 항목</li>'#10;
        Result := Result + '</ul>';
      end;
    niButton:
      Result := '<button type="button"' + SizeStyle(BodySize) + '>버튼</button>';
    niImage:
      Result := '<img src="' + Replaced(EscapeAttr(Image), '<', '&lt;') +
        '" alt="" style="max-width: 100%;">';
    niTable:
      begin
        Head := '';
        Row := '';
        for I := 1 to Max(1, Columns) do
        begin
          Head := Head + '<th ' + Cell + '>머리글 ' + IntToStr(I) + '</th>';
          Row := Row + '<td ' + Cell + '>셀</td>';
        end;
        Result := '<table style="width: 100%; border-collapse: collapse;' + Size + '">'#10 +
          '  <thead>'#10'    <tr>' + Head + '</tr>'#10'  </thead>'#10'  <tbody>'#10;
        for I := 1 to Max(1, Rows - 1) do
          Result := Result + '    <tr>' + Row + '</tr>'#10;
        Result := Result + '  </tbody>'#10'</table>';
      end;
    niSection:
      Result := '<section style="padding: 32px 24px;' + Size + '">'#10'  <h2' +
        SizeStyle(HeadingSize) + '>' + Heading + '</h2>'#10'  <p' + SizeStyle(BodySize) + '>' +
        Words + '</p>'#10'</section>';
  else
    Result := '<hr>';
  end;
end;

function InsertOp(Map: THtmlMap; Selected: Integer; const Html: string; Slide: Integer;
  out Op: THtmlOp): Boolean;
var
  Element, Parent, Last: THtmlElement;
  I, Depth: Integer;

  function IsContent(Item: THtmlElement): Boolean;
  var
    Above: THtmlElement;
  begin
    Result := not IsStructural(Item.Tag) and
      not IsOneOf(Item.Tag, 'title meta link style script base noscript');
    Above := Item;
    while Result and (Above <> nil) do
    begin
      Result := Above.Tag <> 'head';
      Above := Map.Find(Above.ParentSid);
    end;
  end;

begin
  Result := True;
  Element := Map.Find(Selected);
  if (Map.Find(Slide) <> nil) and ((Element = nil) or (Selected = Slide) or
    Map.IsInside(Slide, Selected)) then
  begin
    Op := OpInsertHtml(Slide, hpAppend, Html + #10);
    Exit;
  end;
  if (Element <> nil) and not IsStructural(Element.Tag) then
  begin
    { Between the items of a list or the cells of a table it would be thrown out. }
    while IsListPart(Element.Tag) do
    begin
      Parent := Map.Find(Element.ParentSid);
      if (Parent = nil) or IsStructural(Parent.Tag) then
        Break;
      Element := Parent;
    end;
    Op := OpInsertHtml(Element.Sid, hpAfter, #10 + Html);
    Exit;
  end;
  Element := Map.FirstOf('main');
  if Element = nil then
    Element := Map.FirstOf('body');
  if Element <> nil then
  begin
    Op := OpInsertHtml(Element.Sid, hpAppend, Html + #10);
    Exit;
  end;
  { A page that does not name its body }
  Depth := MaxInt;
  Last := nil;
  for I := 0 to Map.Count - 1 do
    if (Map[I].Depth <= Depth) and IsContent(Map[I]) then
    begin
      Depth := Map[I].Depth;
      Last := Map[I];
    end;
  if Last = nil then
    Last := Map.FirstOf('head');
  Result := Last <> nil;
  if Result then
    Op := OpInsertHtml(Last.Sid, hpAfter, #10 + Html);
end;

function MoveOp(Map: THtmlMap; Sid: Integer; IsDown: Boolean; out Op: THtmlOp): Boolean;
var
  Element, Parent, Above: THtmlElement;
  Siblings: THtmlElements;
  I: Integer;
  Position: THtmlPosition;
begin
  Result := False;
  Element := Map.Find(Sid);
  if (Element = nil) or (Element.ParentSid = 0) then
    Exit;
  Position := hpBefore;
  if IsDown then
    Position := hpAfter;
  Siblings := Map.Children(Element.ParentSid);
  I := 0;
  while (I < High(Siblings)) and (Siblings[I] <> Element) do
    Inc(I);
  if IsDown then
    Inc(I)
  else
    Dec(I);
  if (I >= 0) and (I < Length(Siblings)) then
  begin
    Op := OpMove(Sid, Position, Siblings[I].Sid);
    Exit(True);
  end;
  if IsListPart(Element.Tag) then
    Exit;
  Parent := Map.Find(Element.ParentSid);
  if (Parent = nil) or IsStructural(Parent.Tag) then
    Exit;
  Above := Map.Find(Parent.ParentSid);
  if (Above = nil) or (Above.Tag = 'html') or (Above.Tag = 'head') then
    Exit;
  Op := OpMove(Sid, Position, Parent.Sid);
  Result := True;
end;

{ Pictures }

function ReadImageTurn(const Style: string): TImageTurn;
var
  At, Next: Integer;
  Value: Double;
  Parts: TStringArray;
  Settings: TFormatSettings;
begin
  Result := Default(TImageTurn);
  Settings := DefaultFormatSettings;
  Settings.DecimalSeparator := '.';
  At := Pos('rotate(', Style);
  if At > 0 then
  begin
    Next := Pos('deg)', Style, At);
    if (Next > 0) and TryStrToFloat(Copy(Style, At + 7, Next - At - 7), Value, Settings) then
      Result.Rotate := ((Floor(Value + 0.5) mod 360) + 360) mod 360;
  end;
  At := Pos('scale(', Style);
  if At > 0 then
  begin
    Parts := Copy(Style, At + 6, Max(0, Pos(')', Style, At) - At - 6)).Split([',']);
    if (Length(Parts) = 2) and ((Parts[0] = '1') or (Parts[0] = '-1')) and
      ((Trim(Parts[1]) = '1') or (Trim(Parts[1]) = '-1')) then
    begin
      Result.FlipH := Parts[0] = '-1';
      Result.FlipV := Trim(Parts[1]) = '-1';
      Exit;
    end;
  end;
  Result.FlipH := Pos('scaleX(-1)', Style) > 0;
  Result.FlipV := Pos('scaleY(-1)', Style) > 0;
end;

function ImageTurnText(const Turn: TImageTurn): string;
begin
  Result := '';
  if Turn.Rotate <> 0 then
    Result := Format('rotate(%ddeg)', [Turn.Rotate]);
  if Turn.FlipH or Turn.FlipV then
    Result := Trim(Result + Format(' scale(%d, %d)', [1 - 2 * Ord(Turn.FlipH),
      1 - 2 * Ord(Turn.FlipV)]));
end;

function TurnedImage(const Turn: TImageTurn; IsRight: Boolean): TImageTurn;
begin
  Result := Turn;
  Result.Rotate := (Turn.Rotate + 270 - 180 * Ord(IsRight)) mod 360;
end;

function FlippedImage(const Turn: TImageTurn; IsHorizontal: Boolean): TImageTurn;
begin
  Result := Turn;
  Result.Rotate := (360 - Turn.Rotate) mod 360;
  if IsHorizontal then
    Result.FlipH := not Turn.FlipH
  else
    Result.FlipV := not Turn.FlipV;
end;

function ImageAlignSettings(Align: Integer): THtmlSettings;
const
  Margins: array[Boolean] of string = ('auto', '0');
begin
  Result := nil;
  AddSetting(Result, 'display', 'block');
  AddSetting(Result, 'margin-left', Margins[Align < 0]);
  AddSetting(Result, 'margin-right', Margins[Align > 0]);
end;

function ImageAlignOf(const MarginLeft, MarginRight: string): Integer;
var
  Left, Right: string;
begin
  Left := Trim(MarginLeft);
  Right := Trim(MarginRight);
  Result := 2;
  if (Left = 'auto') and (Right = 'auto') then
    Result := 0
  else if (Left = 'auto') and (Right <> '') then
    Result := 1
  else if (Right = 'auto') and (Left <> '') then
    Result := -1;
end;

function BackgroundSettings(const Color, Image: string): THtmlSettings;
begin
  Result := nil;
  if (Pos('gradient(', LowerCase(Image)) > 0) and (Pos('url(', LowerCase(Image)) = 0) then
    AddSetting(Result, 'background-image', 'none');
  if Color = '' then
    AddSetting(Result, 'background-color', 'transparent')
  else
    AddSetting(Result, 'background-color', Color);
end;

function ReadDeclarations(const Css: string): THtmlSettings;
var
  Parts: TStringArray;
  I, J, At: Integer;
  Name, Value: string;
  IsGood: Boolean;
begin
  Result := nil;
  Parts := Css.Split([';']);
  for I := 0 to High(Parts) do
  begin
    At := Pos(':', Parts[I]);
    if At = 0 then
      Continue;
    Name := LowerCase(Trim(Copy(Parts[I], 1, At - 1)));
    Value := Trim(Copy(Parts[I], At + 1, MaxInt));
    J := 1 + Ord(Copy(Name, 1, 1) = '-');
    IsGood := (Value <> '') and (J <= Length(Name)) and (Name[J] in ['a'..'z']);
    for J := J to Length(Name) do
      if not (Name[J] in ['a'..'z', '0'..'9', '-']) then
        IsGood := False;
    if not IsGood then
      Continue;
    J := 0;
    while (J < Length(Result)) and (Result[J].Name <> Name) do
      Inc(J);
    if J < Length(Result) then
      Result[J].Value := Value
    else
      AddSetting(Result, Name, Value);
  end;
end;

end.
