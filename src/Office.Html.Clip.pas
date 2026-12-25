{ Copies elements of a page and puts them in again, also what was copied in a browser. Scripts and
  the like of others stay out. Ported from apps/html/src/renderer/document/element-clipboard.ts. }
unit Office.Html.Clip;

{$mode delphi}{$H+}

interface

uses
  Office.Html.Map, Office.Html.Edit;

{ The source of the elements, in the order of the page, and what one can read in them. False when
  there is nothing. }
function CopyElements(const Text: string; Map: THtmlMap; const Sids: TSids;
  out Html, Plain: string): Boolean;
{ What to put in for a copy that this app made: ids that the page has already get new names }
function OwnHtml(const Page, Html: string): string;
{ What to put in for a copy from elsewhere, or nothing }
function ForeignHtml(const Html, Plain: string): string;
{ A paragraph for each line }
function TextToParagraphs(const Text: string): string;
{ After what is selected. Rows and items of lists can stand next to their like. }
function PasteOp(Map: THtmlMap; Selected: Integer; const Html: string; Slide: Integer;
  out Op: THtmlOp): Boolean;

implementation

uses
  SysUtils, Classes, Office.Html.Parser;

const
  Blanks = [' ', #9, #10, #11, #12, #13];

function IsOneOf(const Name, Names: string): Boolean;
begin
  Result := (Name <> '') and (Pos(' ' + Name + ' ', ' ' + Names + ' ') > 0);
end;

{ Lines without space around them, and without the empty ones }
function CleanLines(const Text: string; IsNarrow: Boolean): TStringArray;
var
  Lines: TStringArray;
  I: Integer;
  Line: string;
begin
  Result := nil;
  Lines := AdjustLineBreaks(Text, tlbsLF).Split([#10]);
  for I := 0 to High(Lines) do
  begin
    Line := Lines[I];
    if IsNarrow then
    begin
      Line := StringReplace(Line, #$C2#$A0, ' ', [rfReplaceAll]);
      Line := StringReplace(Line, #9, ' ', [rfReplaceAll]);
      while Pos('  ', Line) > 0 do
        Line := StringReplace(Line, '  ', ' ', [rfReplaceAll]);
    end;
    Line := Trim(Line);
    if Line <> '' then
      Insert(Line, Result, Length(Result));
  end;
end;

function JoinLines(const Lines: TStringArray): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Lines) do
    Result := Result + Copy(#10, 1, Ord(I > 0)) + Lines[I];
end;

function VisibleText(const Html: string): string;
var
  Whole: string;

  procedure Walk(Node: THtmlNode);
  var
    I: Integer;
    IsBlock: Boolean;
  begin
    if Node.Kind = hkText then
      Whole := Whole + HtmlDecode(Node.Value);
    if not (Node.Kind in [hkElement, hkFragment]) or
      IsOneOf(Node.Name, 'script style template noscript title') then
      Exit;
    if Node.Name = 'br' then
    begin
      Whole := Whole + #10;
      Exit;
    end;
    IsBlock := IsOneOf(Node.Name, 'address article aside blockquote dd div dl dt fieldset ' +
      'figcaption figure footer form h1 h2 h3 h4 h5 h6 header hr li main nav ol p pre section ' +
      'table tbody td tfoot th thead tr ul');
    if IsBlock then
      Whole := Whole + #10;
    for I := 0 to Node.Count - 1 do
      Walk(Node[I]);
    if (Node.Name = 'td') or (Node.Name = 'th') then
      Whole := Whole + #9;
    if IsBlock then
      Whole := Whole + #10;
  end;

var
  Tree: THtmlTree;
begin
  Whole := '';
  Tree := THtmlTree.CreateFragment(Html);
  try
    Walk(Tree.Root);
  finally
    Tree.Free;
  end;
  Result := JoinLines(CleanLines(Whole, True));
end;

function CopyElements(const Text: string; Map: THtmlMap; const Sids: TSids;
  out Html, Plain: string): Boolean;
var
  Parts: THtmlElements;
  Element: THtmlElement;
  I, J, Last: Integer;
begin
  Html := '';
  Plain := '';
  Parts := nil;
  for I := 0 to High(Sids) do
  begin
    Element := Map.Find(Sids[I]);
    if Element = nil then
      Continue;
    J := Length(Parts);
    while (J > 0) and ((Parts[J - 1].Range.First > Element.Range.First) or
      (Parts[J - 1].Range.First = Element.Range.First) and
      (Parts[J - 1].Range.Last > Element.Range.Last)) do
      Dec(J);
    Insert(Element, Parts, J);
  end;
  Last := -1;
  for I := 0 to High(Parts) do
  begin
    { Those inside another come with it. }
    if Parts[I].Range.Last <= Last then
      Continue;
    if Last >= 0 then
      Html := Html + #10;
    Html := Html + SpanText(Text, Parts[I].Range);
    Last := Parts[I].Range.Last;
  end;
  Result := Html <> '';
  if Result then
    Plain := VisibleText(Html);
end;

{ New ids }

procedure AddIds(Node: THtmlNode; Ids: TStrings);
var
  I: Integer;
  Id: string;
begin
  if Node = nil then
    Exit;
  for I := 0 to High(Node.Attrs) do
    if Node.Attrs[I].Name = 'id' then
    begin
      Id := HtmlDecode(Node.Attrs[I].Value, True);
      if (Id <> '') and (Ids.IndexOf(Id) < 0) then
        Ids.Add(Id);
    end;
  AddIds(Node.Content, Ids);
  for I := 0 to Node.Count - 1 do
    AddIds(Node[I], Ids);
end;

function OwnHtml(const Page, Html: string): string;
var
  Old, Ids, Used, NewNames: TStringList;
  Patches: THtmlPatches;

  { The new name, or nothing }
  function NewName(const Id: string): string;
  var
    I: Integer;
  begin
    Result := '';
    I := Ids.IndexOf(Id);
    if I >= 0 then
      Result := NewNames[I];
  end;

  { Names in url(#name) }
  function RenameUrls(const Value: string): string;
  var
    Lower, Id, Name: string;
    At, First, Last: Integer;
    Quote: string;
  begin
    Result := Value;
    Lower := LowerCase(Result);
    At := Pos('url(', Lower);
    while At > 0 do
    begin
      First := At + 4;
      while (First <= Length(Result)) and (Result[First] in Blanks) do
        Inc(First);
      Quote := '';
      if (First <= Length(Result)) and (Result[First] in ['''', '"']) then
      begin
        Quote := Result[First];
        Inc(First);
      end;
      Last := First + 1;
      while (Last <= Length(Result)) and not (Result[Last] in Blanks + ['''', '"', ')']) do
        Inc(Last);
      if (First <= Length(Result)) and (Result[First] = '#') and (Last > First + 1) then
      begin
        Id := Copy(Result, First + 1, Last - First - 1);
        Name := NewName(Id);
        First := Last;
        if (Quote <> '') and (Copy(Result, Last, 1) = Quote) then
          Inc(Last)
        else if Quote <> '' then
          Name := '';
        while (Last <= Length(Result)) and (Result[Last] in Blanks) do
          Inc(Last);
        if (Name <> '') and (Copy(Result, Last, 1) = ')') then
        begin
          Name := 'url(' + Quote + '#' + Name + Quote + ')';
          Result := Copy(Result, 1, At - 1) + Name + Copy(Result, Last + 1, MaxInt);
          Lower := LowerCase(Result);
          Inc(At, Length(Name) - 4);
        end;
      end;
      At := Pos('url(', Lower, At + 4);
    end;
  end;

  function RenameWords(const Value: string): string;
  var
    I, Start: Integer;
    Name: string;
  begin
    Result := '';
    I := 1;
    while I <= Length(Value) do
    begin
      Start := I;
      while (I <= Length(Value)) and not (Value[I] in Blanks) do
        Inc(I);
      Name := NewName(Copy(Value, Start, I - Start));
      if Name = '' then
        Name := Copy(Value, Start, I - Start);
      Result := Result + Name;
      Start := I;
      while (I <= Length(Value)) and (Value[I] in Blanks) do
        Inc(I);
      Result := Result + Copy(Value, Start, I - Start);
    end;
  end;

  procedure Rename(const Attr: THtmlAttr);
  var
    Value, Wanted: string;
    First, Last: Integer;
  begin
    Value := HtmlDecode(Attr.Value, True);
    Wanted := Value;
    if Attr.Name = 'id' then
      Wanted := NewName(Value)
    else if IsOneOf(Attr.Name, 'href usemap xlink:href') then
    begin
      Wanted := '';
      if Copy(Value, 1, 1) = '#' then
        Wanted := NewName(Copy(Value, 2, MaxInt));
      if Wanted <> '' then
        Wanted := '#' + Wanted;
    end
    else if IsOneOf(Attr.Name, 'aria-activedescendant aria-controls aria-describedby ' +
      'aria-details aria-errormessage aria-flowto aria-labelledby aria-owns for form headers ' +
      'list popovertarget') then
      Wanted := RenameWords(Value)
    else if IsOneOf(Attr.Name, 'clip-path cursor fill filter marker-end marker-mid ' +
      'marker-start mask stroke style') then
      Wanted := RenameUrls(Value);
    if (Wanted = '') or (Wanted = Value) then
      Exit;
    First := Pos('=', Html, Attr.First + 1);
    if (First = 0) or (First > Attr.Last) then
      Exit;
    while (First < Attr.Last) and (Html[First + 1] in Blanks) do
      Inc(First);
    Last := Attr.Last;
    if (First < Last) and (Html[First + 1] in ['"', '''']) then
    begin
      Inc(First);
      Dec(Last);
    end;
    Wanted := EscapeHtml(Wanted);
    Wanted := StringReplace(Wanted, '"', '&quot;', [rfReplaceAll]);
    Wanted := StringReplace(Wanted, '''', '&#39;', [rfReplaceAll]);
    Insert(HtmlPatch(First, Last, Wanted), Patches, Length(Patches));
  end;

  procedure Walk(Node: THtmlNode);
  var
    I: Integer;
  begin
    if Node = nil then
      Exit;
    if Node.HasPlace then
      for I := 0 to High(Node.Attrs) do
        Rename(Node.Attrs[I]);
    Walk(Node.Content);
    for I := 0 to Node.Count - 1 do
      Walk(Node[I]);
  end;

var
  Tree, PageTree: THtmlTree;
  I, Number: Integer;
  Name: string;
begin
  Result := Html;
  Old := TStringList.Create;
  Ids := TStringList.Create;
  Used := TStringList.Create;
  NewNames := TStringList.Create;
  PageTree := THtmlTree.Create(Page);
  Tree := THtmlTree.CreateFragment(Html);
  try
    Old.CaseSensitive := True;
    Ids.CaseSensitive := True;
    Used.CaseSensitive := True;
    AddIds(PageTree.Root, Old);
    AddIds(Tree.Root, Ids);
    Used.AddStrings(Old);
    Used.AddStrings(Ids);
    for I := 0 to Ids.Count - 1 do
    begin
      Name := '';
      if Old.IndexOf(Ids[I]) >= 0 then
      begin
        Name := Ids[I] + '-copy';
        Number := 1;
        while Used.IndexOf(Name) >= 0 do
        begin
          Inc(Number);
          Name := Ids[I] + '-copy-' + IntToStr(Number);
        end;
        Used.Add(Name);
      end;
      NewNames.Add(Name);
    end;
    Patches := nil;
    Walk(Tree.Root);
    Result := ApplyPatches(Html, Patches);
  finally
    Tree.Free;
    PageTree.Free;
    NewNames.Free;
    Used.Free;
    Ids.Free;
    Old.Free;
  end;
end;

{ What comes from elsewhere }

{ The part of what other programs copy that they mean }
function CopiedPart(const Html: string): string;
const
  Opening = '<!--StartFragment-->';
  Closing = '<!--EndFragment-->';
var
  First, Last, Next: Integer;
begin
  First := Pos(Opening, Html);
  if First > 0 then
  begin
    Inc(First, Length(Opening));
    Last := 0;
    Next := Pos(Closing, Html, First);
    while Next > 0 do
    begin
      Last := Next;
      Next := Pos(Closing, Html, Next + 1);
    end;
    if Last = 0 then
      Last := Length(Html) + 1;
    Exit(Copy(Html, First, Last - First));
  end;
  Result := Html;
  if Pos('Version:', TrimLeft(Html)) <> 1 then
    Exit;
  for First := 1 to Length(Html) - 1 do
    if (Html[First] = '<') and (Html[First + 1] in ['a'..'z', 'A'..'Z', '!']) then
      Exit(Copy(Html, First, MaxInt));
end;

{ As browsers read an address: without the signs that they skip }
function BareUrl(const Value: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Value) do
    if not (Value[I] in [#0..' ', #127]) then
      Result := Result + Value[I];
  Result := LowerCase(Result);
end;

function IsBadUrl(const Value: string): Boolean;
var
  Url: string;
begin
  Url := BareUrl(Value);
  Result := (Pos('javascript:', Url) = 1) or (Pos('vbscript:', Url) = 1) or
    (Pos('data:text', Url) = 1);
end;

function IsBadAttr(const Name, Value: string): Boolean;
var
  Parts: TStringArray;
  I: Integer;
  Url: string;
begin
  Result := True;
  if Pos('on', Copy(Name, Pos(':', Name) + 1, 2)) = 1 then
    Exit;
  if Pos('on', Name) = 1 then
    Exit;
  if Name = 'style' then
  begin
    Url := BareUrl(Value);
    Exit((Pos('javascript:', Url) > 0) or (Pos('vbscript:', Url) > 0) or
      (Pos('data:text', Url) > 0));
  end;
  if IsOneOf(Name, 'srcset ping') then
  begin
    if Name = 'ping' then
      Parts := Value.Split([' ', #9, #10, #12, #13])
    else
      Parts := Value.Split([',']);
    for I := 0 to High(Parts) do
      if IsBadUrl(Parts[I]) then
        Exit;
    Exit(False);
  end;
  Result := IsOneOf(Name, 'action archive background cite codebase data dynsrc formaction href ' +
    'icon longdesc lowsrc manifest poster profile src usemap xlink:href') and IsBadUrl(Value);
end;

function SafeHtml(const Html: string; out HasElements: Boolean; out Plain: string): string;
var
  Found: Boolean;
  Whole, Texts: string;

  function Escaped(const Text: string): string;
  begin
    Result := StringReplace(EscapeHtml(Text), #$C2#$A0, '&nbsp;', [rfReplaceAll]);
  end;

  procedure Walk(Node: THtmlNode);
  var
    I: Integer;
    Name, Value: string;
  begin
    case Node.Kind of
      hkText:
        begin
          Value := HtmlDecode(Node.Value);
          Texts := Texts + Value;
          { These keep their text as it is. }
          if (Node.Parent <> nil) and (Node.Parent.Space = hsHtml) and
            IsOneOf(Node.Parent.Name, 'xmp noembed noframes plaintext noscript') then
            Whole := Whole + Node.Value
          else
            Whole := Whole + Escaped(Value);
        end;
      hkElement:
        begin
          if IsOneOf(LowerCase(Node.Name), 'embed iframe link meta object script style') then
            Exit;
          Found := True;
          Whole := Whole + '<' + Node.Name;
          for I := 0 to High(Node.Attrs) do
          begin
            Name := Node.Attrs[I].Name;
            Value := AdjustLineBreaks(HtmlDecode(Node.Attrs[I].Value, True), tlbsLF);
            if IsBadAttr(Name, Value) then
              Continue;
            { Drawings care for capitals in names. }
            if Node.Space <> hsHtml then
              Name := Copy(Html, Node.Attrs[I].First + 1, Length(Name));
            Whole := Whole + ' ' + Name + '="' +
              StringReplace(Escaped(Value), '"', '&quot;', [rfReplaceAll]) + '"';
          end;
          Whole := Whole + '>';
          if (Node.Space = hsHtml) and IsOneOf(Node.Name, 'area base basefont bgsound br col ' +
            'embed frame hr img input keygen link meta param source track wbr') then
            Exit;
          if Node.Content <> nil then
            for I := 0 to Node.Content.Count - 1 do
              Walk(Node.Content[I]);
          for I := 0 to Node.Count - 1 do
            Walk(Node[I]);
          Whole := Whole + '</' + Node.Name + '>';
        end;
    end;
  end;

  function Child(Node: THtmlNode; const Name: string): THtmlNode;
  var
    I: Integer;
  begin
    Result := nil;
    if Node <> nil then
      for I := 0 to Node.Count - 1 do
        if (Node[I].Kind = hkElement) and (Node[I].Name = Name) then
          Exit(Node[I]);
  end;

var
  Tree: THtmlTree;
  Body: THtmlNode;
  I: Integer;
begin
  Found := False;
  Whole := '';
  Texts := '';
  Tree := THtmlTree.Create(Html);
  try
    Body := Child(Child(Tree.Root, 'html'), 'body');
    if Body <> nil then
      for I := 0 to Body.Count - 1 do
        Walk(Body[I]);
  finally
    Tree.Free;
  end;
  HasElements := Found;
  Plain := Texts;
  Result := Trim(Whole);
end;

function TextToParagraphs(const Text: string): string;
var
  Lines: TStringArray;
  I: Integer;
begin
  Lines := CleanLines(Text, False);
  for I := 0 to High(Lines) do
    Lines[I] := '<p>' + EscapeHtml(Lines[I]) + '</p>';
  Result := JoinLines(Lines);
end;

function ForeignHtml(const Html, Plain: string): string;
var
  HasElements: Boolean;
  Words: string;
begin
  Result := '';
  if Trim(Html) <> '' then
  begin
    Result := SafeHtml(CopiedPart(Html), HasElements, Words);
    if not HasElements then
      Result := TextToParagraphs(Words);
  end;
  if Result = '' then
    Result := TextToParagraphs(Plain);
end;

{ Which parts of lists and tables fit in the place of each other }
function PartKind(const Tag: string): Integer;
begin
  Result := 0;
  if IsOneOf(Tag, 'dd dt li') then
    Result := 1
  else if IsOneOf(Tag, 'td th') then
    Result := 2
  else if Tag = 'tr' then
    Result := 3;
end;

{ What all the elements of a piece are, or 0 }
function HtmlPartKind(const Html: string): Integer;
var
  Tree: THtmlTree;
  I, Kind: Integer;
begin
  Result := 0;
  Tree := THtmlTree.CreateFragment(Html);
  try
    for I := 0 to Tree.Root.Count - 1 do
    begin
      if Tree.Root[I].Kind = hkElement then
      begin
        Kind := PartKind(Tree.Root[I].Name);
        if (Kind = 0) or (Result <> 0) and (Result <> Kind) then
          Exit(0);
        Result := Kind;
      end
      else if (Tree.Root[I].Kind = hkText) and (Trim(HtmlDecode(Tree.Root[I].Value)) <> '') then
        Exit(0);
    end;
  finally
    Tree.Free;
  end;
end;

function PasteOp(Map: THtmlMap; Selected: Integer; const Html: string; Slide: Integer;
  out Op: THtmlOp): Boolean;
var
  Kind: Integer;
begin
  if Trim(Html) = '' then
    Exit(False);
  if Map.Find(Selected) <> nil then
  begin
    Kind := PartKind(Map.Find(Selected).Tag);
    if (Kind > 0) and (Kind = HtmlPartKind(Html)) then
    begin
      Op := OpInsertHtml(Selected, hpAfter, #10 + Html);
      Exit(True);
    end;
  end;
  Result := InsertOp(Map, Selected, Html, Slide, Op);
end;

end.
