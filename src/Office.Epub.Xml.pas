{ Chapters of a book as a tree that knows where everything stands in the text. From
  xml-positions.ts and encoding.ts of packages/epub-engine.

  An edit replaces a piece of the text of a chapter and nothing else, so each node has its first
  place and the first one behind it. Places are bytes of UTF-8 and count from 1. }
unit Office.Epub.Xml;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes;

type
  TEpubNodeKind = (nkElement, nkText, nkOther);

  TEpubNode = class;
  TEpubNodes = array of TEpubNode;

  TEpubAttribute = record
    Name, Value: string;
  end;

  TEpubNode = class
  public
    Kind: TEpubNodeKind;
    { With the prefix, and without }
    Name, Local: string;
    Attributes: array of TEpubAttribute;
    Start, StartTagEnd, EndTagStart, Finish: Integer;
    IsSelfClosing: Boolean;
    { What a text says, without its references }
    Value: string;
    IsCData: Boolean;
    Items: TEpubNodes;
    Parent: TEpubNode;
    { For who shows the chapter }
    Tag: Integer;
    destructor Destroy; override;
    { Without regard to the prefix when the name has none }
    function Attribute(const AName: string): string;
    function Has(const AName: string): Boolean;
    { The first element below with this local name, or nil }
    function Find(const ALocal: string): TEpubNode;
    { The elements right below with this local name }
    function Children(const ALocal: string = ''): TEpubNodes;
    { All that is written below. Readings of ruby can be left out. }
    function Text(WithRuby: Boolean = True): string;
  end;

  EEpubXml = class(Exception)
    Offset: Integer;
  end;

{ Raises EEpubXml when the text is not well-formed. The names of characters in HTML are only known
  behind a DOCTYPE. The result owns everything below. HasDoctype tells what references mean. }
function ParseEpubXml(const Text: string; out HasDoctype: Boolean): TEpubNode; overload;
function ParseEpubXml(const Text: string): TEpubNode; overload;
{ As browsers do: takes everything. The result is an element without a name around it all. }
function ParseEpubHtml(const Text: string): TEpubNode;
function IsWellFormed(const Text: string; out Problem: string): Boolean;
{ The place in the source behind so many bytes of what a text node says }
function RawPlace(const Source: string; Node: TEpubNode; Count: Integer;
  HasDoctype: Boolean): Integer;
{ Space at both ends goes, and any other becomes one. }
function CollapseSpace(const Text: string): string;
function LocalName(const Name: string): string;
{ What a reference like nbsp or #160 stands for, or nothing }
function EntityText(const Name: string; WithHtml: Boolean): string;

type
  TEpubEncoding = (eeUtf8, eeUtf16LE, eeUtf16BE);

{ A mark at the beginning stays in the text, so that the same bytes can be written again. }
function DecodeChapter(const Data: TBytes; out Encoding: TEpubEncoding;
  out IsValid: Boolean): string;
function EncodeChapter(const Text: string; Encoding: TEpubEncoding): TBytes;

implementation

uses
  Office.ZipArchive, Office.Drawio.Xml, Office.Markdown.Inline;

destructor TEpubNode.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Items) do
    Items[I].Free;
  inherited;
end;

function TEpubNode.Has(const AName: string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Attributes) do
    if (Attributes[I].Name = AName) or (Pos(':', AName) = 0) and
      (LocalName(Attributes[I].Name) = AName) then Exit(True);
  Result := False;
end;

function TEpubNode.Attribute(const AName: string): string;
var
  I: Integer;
begin
  for I := 0 to High(Attributes) do
    if Attributes[I].Name = AName then Exit(Attributes[I].Value);
  if Pos(':', AName) = 0 then
    for I := 0 to High(Attributes) do
      if (LocalName(Attributes[I].Name) = AName) and (Pos('xmlns', Attributes[I].Name) <> 1) then
        Exit(Attributes[I].Value);
  Result := '';
end;

function TEpubNode.Find(const ALocal: string): TEpubNode;
var
  I: Integer;
begin
  for I := 0 to High(Items) do
    if Items[I].Kind = nkElement then
    begin
      if SameText(Items[I].Local, ALocal) then Exit(Items[I]);
      Result := Items[I].Find(ALocal);
      if Result <> nil then Exit;
    end;
  Result := nil;
end;

function TEpubNode.Children(const ALocal: string): TEpubNodes;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to High(Items) do
    if (Items[I].Kind = nkElement) and ((ALocal = '') or SameText(Items[I].Local, ALocal)) then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := Items[I];
    end;
end;

function TEpubNode.Text(WithRuby: Boolean): string;
var
  I: Integer;
begin
  Result := '';
  if Kind = nkText then Exit(Value);
  if not WithRuby and ((Local = 'rt') or (Local = 'rp')) then Exit;
  for I := 0 to High(Items) do
    if Items[I].Kind <> nkOther then
      Result := Result + Items[I].Text(WithRuby);
end;

function LocalName(const Name: string): string;
begin
  Result := Copy(Name, Pos(':', Name) + 1, MaxInt);
end;

function CollapseSpace(const Text: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Text) do
    if not (Text[I] in [#9, #10, #12, #13, ' ']) then
      Result := Result + Text[I]
    else if (Result <> '') and (Result[Length(Result)] <> ' ') then
      Result := Result + ' ';
  Result := TrimRight(Result);
end;

function HtmlEntity(const Name: string): string;
begin
  Result := DecodeEntities('&' + Name + ';');
  if Result = '&' + Name + ';' then
    Result := '';
end;

function EntityText(const Name: string; WithHtml: Boolean): string;
var
  Code: Int64;
  S: string;
begin
  Result := '';
  if Name = '' then Exit;
  if Name[1] = '#' then
  begin
    S := Copy(Name, 2, 12);
    if (S <> '') and (S[1] in ['x', 'X']) then
      S[1] := '$'
    else if (S = '') or not (S[1] in ['0'..'9']) then Exit;
    if TryStrToInt64(S, Code) and ((Code in [9, 10, 13]) or (Code >= 32) and (Code < $D800) or
      (Code >= $E000) and (Code <= $10FFFF) and (Code <> $FFFE) and (Code <> $FFFF)) then
      Result := CodePointToUtf8(Code);
    Exit;
  end;
  if Name = 'amp' then Exit('&');
  if Name = 'lt' then Exit('<');
  if Name = 'gt' then Exit('>');
  if Name = 'quot' then Exit('"');
  if Name = 'apos' then Exit('''');
  if WithHtml then
    Result := HtmlEntity(Name);
end;

{ References and ends of lines. Fails for what is no reference unless IsLoose. }
function DecodeText(const Text: string; WithHtml, IsLoose, IsAttribute: Boolean;
  out Problem: Integer): string;
var
  I, E, N: Integer;
  S: string;
begin
  Problem := 0;
  if (Pos('&', Text) = 0) and (Pos(#13, Text) = 0) and not IsAttribute then Exit(Text);
  SetLength(Result, Length(Text) * 2);
  N := 0;
  I := 1;
  while I <= Length(Text) do
  begin
    if Text[I] = '&' then
    begin
      E := I + 1;
      while (E <= Length(Text)) and (E - I < 40) and (Text[E] in ['a'..'z', 'A'..'Z', '0'..'9',
        '#']) do
        Inc(E);
      S := '';
      if (E <= Length(Text)) and (Text[E] = ';') then
        S := EntityText(Copy(Text, I + 1, E - I - 1), WithHtml);
      if S = '' then
      begin
        if not IsLoose then
        begin
          Problem := I;
          Exit('');
        end;
        S := '&';
        E := I;
      end;
      if N + Length(S) + Length(Text) - E > Length(Result) then
        SetLength(Result, Length(Result) * 2 + 16);
      Move(S[1], Result[N + 1], Length(S));
      Inc(N, Length(S));
      I := E + 1;
      Continue;
    end;
    Inc(N);
    Result[N] := Text[I];
    if Text[I] = #13 then
    begin
      Result[N] := #10;
      if (I < Length(Text)) and (Text[I + 1] = #10) then
        Inc(I);
    end;
    if IsAttribute and (Result[N] in [#9, #10]) then
      Result[N] := ' ';
    Inc(I);
  end;
  SetLength(Result, N);
end;

procedure Append(Parent, Node: TEpubNode);
begin
  Node.Parent := Parent;
  SetLength(Parent.Items, Length(Parent.Items) + 1);
  Parent.Items[High(Parent.Items)] := Node;
end;

const
  NameStart = ['a'..'z', 'A'..'Z', '_', ':', #$80..#$FF];
  NameChars = NameStart + ['0'..'9', '-', '.'];
  Blanks = [#9, #10, #13, ' '];

function PlaceOf(const What, Text: string; From: Integer): Integer;
begin
  Result := Pos(What, Text, From);
end;

function ParseEpubXml(const Text: string; out HasDoctype: Boolean): TEpubNode;
var
  P, From, E, Bad: Integer;
  Top, Node: TEpubNode;
  Root: TEpubNode;

  procedure Fail(const Message: string; At: Integer);
  var
    Error: EEpubXml;
    I, Line: Integer;
  begin
    Line := 1;
    for I := 1 to At - 1 do
      if (I <= Length(Text)) and (Text[I] = #10) then
        Inc(Line);
    Error := EEpubXml.Create(IntToStr(Line) + ': ' + Message);
    Error.Offset := At;
    raise Error;
  end;

  procedure AddText(From, Till: Integer);
  var
    Raw: string;
    I: Integer;
  begin
    if Till <= From then Exit;
    Raw := Copy(Text, From, Till - From);
    if Top = nil then
    begin
      for I := 1 to Length(Raw) do
        if not (Raw[I] in Blanks) and not ((From = 1) and (I <= 3) and
          (Copy(Raw, 1, 3) = #$EF#$BB#$BF)) then
          Fail('text data outside of root node', From + I - 1);
      Exit;
    end;
    I := Pos(']]>', Raw);
    if I > 0 then
      Fail('the string "]]>" is disallowed in char data', From + I - 1);
    Node := TEpubNode.Create;
    Append(Top, Node);
    Node.Kind := nkText;
    Node.Start := From;
    Node.Finish := Till;
    Node.Value := DecodeText(Raw, HasDoctype, False, False, Bad);
    if Bad > 0 then
      Fail('undefined entity', From + Bad - 1);
  end;

  procedure AddOther(From, Till: Integer);
  begin
    if Top = nil then Exit;
    Node := TEpubNode.Create;
    Append(Top, Node);
    Node.Kind := nkOther;
    Node.Start := From;
    Node.Finish := Till;
  end;

  function ReadName: string;
  var
    S: Integer;
  begin
    S := P;
    if (P <= Length(Text)) and (Text[P] in NameStart) then
      while (P <= Length(Text)) and (Text[P] in NameChars) do
        Inc(P);
    Result := Copy(Text, S, P - S);
    if Result = '' then
      Fail('disallowed character in tag name', P);
  end;

  procedure SkipBlanks;
  begin
    while (P <= Length(Text)) and (Text[P] in Blanks) do
      Inc(P);
  end;

  procedure ReadStartTag;
  var
    A, V, I: Integer;
    Name: string;
    Quote: Char;
    HadBlank: Boolean;
  begin
    From := P;
    Inc(P);
    Node := TEpubNode.Create;
    try
      Node.Name := ReadName;
      Node.Local := LocalName(Node.Name);
      Node.Start := From;
      repeat
        HadBlank := (P <= Length(Text)) and (Text[P] in Blanks);
        SkipBlanks;
        if P > Length(Text) then
          Fail('unclosed tag: ' + Node.Name, From);
        if Text[P] = '>' then
        begin
          Inc(P);
          Break;
        end;
        if Text[P] = '/' then
        begin
          if Copy(Text, P, 2) <> '/>' then
            Fail('forward-slash in opening tag not followed by >', P);
          Inc(P, 2);
          Node.IsSelfClosing := True;
          Break;
        end;
        if not HadBlank then
          Fail('no whitespace between attributes', P);
        A := P;
        Name := ReadName;
        SkipBlanks;
        if Copy(Text, P, 1) <> '=' then
          Fail('attribute without value', A);
        Inc(P);
        SkipBlanks;
        Quote := #0;
        if P <= Length(Text) then
          Quote := Text[P];
        if not (Quote in ['"', '''']) then
          Fail('unquoted attribute value', P);
        V := P + 1;
        Inc(P);
        while (P <= Length(Text)) and (Text[P] <> Quote) do
        begin
          if Text[P] = '<' then
            Fail('disallowed character', P);
          Inc(P);
        end;
        if P > Length(Text) then
          Fail('unclosed attribute value', V);
        for I := 0 to High(Node.Attributes) do
          if Node.Attributes[I].Name = Name then
            Fail('duplicate attribute: ' + Name, A);
        SetLength(Node.Attributes, Length(Node.Attributes) + 1);
        Node.Attributes[High(Node.Attributes)].Name := Name;
        Node.Attributes[High(Node.Attributes)].Value := DecodeText(Copy(Text, V, P - V),
          HasDoctype, False, True, Bad);
        if Bad > 0 then
          Fail('undefined entity', V + Bad - 1);
        Inc(P);
      until False;
    except
      Node.Free;
      raise;
    end;
    Node.StartTagEnd := P;
    Node.EndTagStart := P;
    Node.Finish := P;
    if Top <> nil then
      Append(Top, Node)
    else if Root <> nil then
    begin
      Node.Free;
      Fail('documents may contain only one root', From);
    end
    else
      Root := Node;
    if not Node.IsSelfClosing then
      Top := Node;
  end;

  procedure SkipDoctype;
  var
    Depth: Integer;
    Quote: Char;
  begin
    Depth := 0;
    Quote := #0;
    while P <= Length(Text) do
    begin
      if Quote <> #0 then
      begin
        if Text[P] = Quote then
          Quote := #0;
      end
      else if Text[P] in ['"', ''''] then
        Quote := Text[P]
      else if Text[P] = '[' then
        Inc(Depth)
      else if Text[P] = ']' then
        Dec(Depth)
      else if (Text[P] = '>') and (Depth <= 0) then
      begin
        Inc(P);
        Exit;
      end;
      Inc(P);
    end;
    Fail('unexpected end', P);
  end;

var
  I: Integer;
begin
  HasDoctype := False;
  Root := nil;
  Top := nil;
  P := 1;
  { Signs that XML does not have, wherever they are }
  for I := 1 to Length(Text) do
    if Text[I] in [#0..#8, #11, #12, #14..#31] then
      Fail('disallowed character', I);
  try
    while P <= Length(Text) do
    begin
      E := PlaceOf('<', Text, P);
      if E = 0 then
        E := Length(Text) + 1;
      AddText(P, E);
      P := E;
      if P > Length(Text) then Break;
      if Copy(Text, P, 4) = '<!--' then
      begin
        E := PlaceOf('--', Text, P + 4);
        if (E = 0) or (Copy(Text, E + 2, 1) <> '>') then
          Fail('malformed comment', P);
        AddOther(P, E + 3);
        P := E + 3;
      end
      else if Copy(Text, P, 9) = '<![CDATA[' then
      begin
        E := PlaceOf(']]>', Text, P + 9);
        if (E = 0) or (Top = nil) then
          Fail('unclosed CDATA', P);
        Node := TEpubNode.Create;
        Append(Top, Node);
        Node.Kind := nkText;
        Node.IsCData := True;
        Node.Start := P;
        Node.Finish := E + 3;
        Node.Value := StringReplace(StringReplace(Copy(Text, P + 9, E - P - 9), #13#10, #10,
          [rfReplaceAll]), #13, #10, [rfReplaceAll]);
        P := E + 3;
      end
      else if Copy(Text, P, 2) = '<!' then
      begin
        if (Copy(Text, P, 9) <> '<!DOCTYPE') or (Root <> nil) then
          Fail('inappropriately located doctype declaration', P);
        SkipDoctype;
        HasDoctype := True;
      end
      else if Copy(Text, P, 2) = '<?' then
      begin
        E := PlaceOf('?>', Text, P);
        if E = 0 then
          Fail('unclosed processing instruction', P);
        AddOther(P, E + 2);
        P := E + 2;
      end
      else if Copy(Text, P, 2) = '</' then
      begin
        From := P;
        Inc(P, 2);
        if Top = nil then
          Fail('unmatched closing tag', From);
        if ReadName <> Top.Name then
          Fail('unexpected close tag', From);
        SkipBlanks;
        if Copy(Text, P, 1) <> '>' then
          Fail('disallowed character in closing tag', P);
        Inc(P);
        Top.EndTagStart := From;
        Top.Finish := P;
        Top := Top.Parent;
      end
      else
        ReadStartTag;
    end;
    if Top <> nil then
      Fail('unclosed tag: ' + Top.Name, Top.Start);
    if Root = nil then
      Fail('document must contain a root element', 1);
  except
    Root.Free;
    raise;
  end;
  Result := Root;
end;

function ParseEpubXml(const Text: string): TEpubNode;
var
  HasDoctype: Boolean;
begin
  Result := ParseEpubXml(Text, HasDoctype);
end;

function IsWellFormed(const Text: string; out Problem: string): Boolean;
begin
  Problem := '';
  try
    ParseEpubXml(Text).Free;
    Result := True;
  except
    on E: EEpubXml do
    begin
      Problem := E.Message;
      Result := False;
    end;
  end;
end;

function ParseEpubHtml(const Text: string): TEpubNode;
const
  Voids = ' area base br col embed hr img input link meta source track wbr ';
  { What a new one of these ends }
  Blocks = ' address article aside blockquote div dl fieldset figure footer form h1 h2 h3 h4 h5 ' +
    'h6 header hr main nav ol p pre section table ul ';
var
  P, E, S, Bad: Integer;
  Top, Node, N: TEpubNode;
  Name: string;
  Ends: Boolean;
  Quote: Char;

  function InList(const Name, List: string): Boolean;
  begin
    Result := Pos(' ' + Name + ' ', List) > 0;
  end;

  procedure CloseTo(Which: TEpubNode; At: Integer);
  begin
    while Top <> Which.Parent do
    begin
      Top.EndTagStart := At;
      Top.Finish := At;
      Top := Top.Parent;
    end;
  end;

  { Ends an open element unless one of Walls is between }
  procedure CloseOpen(const Names, Walls: string);
  var
    M: TEpubNode;
  begin
    M := Top;
    while (M.Parent <> nil) and not InList(M.Local, Walls) do
    begin
      if InList(M.Local, Names) then
      begin
        CloseTo(M, P);
        Exit;
      end;
      M := M.Parent;
    end;
  end;

  procedure AddText(From, Till: Integer);
  begin
    if Till <= From then Exit;
    Node := TEpubNode.Create;
    Append(Top, Node);
    Node.Kind := nkText;
    Node.Start := From;
    Node.Finish := Till;
    Node.Value := DecodeText(Copy(Text, From, Till - From), True, True, False, Bad);
  end;

begin
  Result := TEpubNode.Create;
  Result.Start := 1;
  Result.StartTagEnd := 1;
  Top := Result;
  P := 1;
  if Copy(Text, 1, 3) = #$EF#$BB#$BF then
    P := 4;
  while P <= Length(Text) do
  begin
    E := P;
    { A sign that opens no tag is text. }
    repeat
      E := PlaceOf('<', Text, E);
      if (E = 0) or (E < Length(Text)) and (Text[E + 1] in ['a'..'z', 'A'..'Z', '/', '!', '?'])
        then Break;
      Inc(E);
    until False;
    if E = 0 then
      E := Length(Text) + 1;
    AddText(P, E);
    P := E;
    if P > Length(Text) then Break;
    if Copy(Text, P, 4) = '<!--' then
    begin
      E := PlaceOf('-->', Text, P + 4);
      if E = 0 then Break;
      P := E + 3;
      Continue;
    end;
    if Text[P + 1] in ['!', '?'] then
    begin
      E := PlaceOf('>', Text, P);
      if E = 0 then Break;
      P := E + 1;
      Continue;
    end;
    Ends := Text[P + 1] = '/';
    S := P;
    Inc(P, 1 + Ord(Ends));
    E := P;
    while (P <= Length(Text)) and not (Text[P] in Blanks + ['/', '>']) do
      Inc(P);
    Name := LowerCase(Copy(Text, E, P - E));
    if Ends then
    begin
      E := PlaceOf('>', Text, P);
      if E = 0 then Break;
      N := Top;
      while (N.Parent <> nil) and (N.Name <> Name) do
        N := N.Parent;
      if N.Parent <> nil then
      begin
        CloseTo(N, S);
        N.Finish := E + 1;
      end;
      P := E + 1;
      Continue;
    end;
    if InList(Name, Blocks) then
      CloseOpen(' p ', ' table td th div section body li ')
    else if Name = 'li' then
      CloseOpen(' li ', ' ul ol ')
    else if (Name = 'dt') or (Name = 'dd') then
      CloseOpen(' dt dd ', ' dl ')
    else if (Name = 'td') or (Name = 'th') then
      CloseOpen(' td th ', ' tr table ')
    else if Name = 'tr' then
      CloseOpen(' tr ', ' table ');
    Node := TEpubNode.Create;
    Append(Top, Node);
    Node.Name := Name;
    Node.Local := LocalName(Name);
    Node.Start := S;
    while P <= Length(Text) do
    begin
      while (P <= Length(Text)) and (Text[P] in Blanks + ['/']) do
      begin
        Node.IsSelfClosing := Text[P] = '/';
        Inc(P);
      end;
      if (P > Length(Text)) or (Text[P] = '>') then Break;
      Node.IsSelfClosing := False;
      E := P;
      while (P <= Length(Text)) and not (Text[P] in Blanks + ['/', '>', '=']) do
        Inc(P);
      if P = E then
        Inc(P);
      SetLength(Node.Attributes, Length(Node.Attributes) + 1);
      Node.Attributes[High(Node.Attributes)].Name := LowerCase(Copy(Text, E, P - E));
      while (P <= Length(Text)) and (Text[P] in Blanks) do
        Inc(P);
      if (P > Length(Text)) or (Text[P] <> '=') then Continue;
      Inc(P);
      while (P <= Length(Text)) and (Text[P] in Blanks) do
        Inc(P);
      if P > Length(Text) then Break;
      Quote := Text[P];
      E := P;
      if Quote in ['"', ''''] then
      begin
        Inc(E);
        Inc(P);
        while (P <= Length(Text)) and (Text[P] <> Quote) do
          Inc(P);
      end
      else
        while (P <= Length(Text)) and not (Text[P] in Blanks + ['>']) do
          Inc(P);
      Node.Attributes[High(Node.Attributes)].Value := DecodeText(Copy(Text, E, P - E), True,
        True, True, Bad);
      if Quote in ['"', ''''] then
        Inc(P);
    end;
    Inc(P);
    Node.StartTagEnd := P;
    Node.EndTagStart := P;
    Node.Finish := P;
    if (Name = 'script') or (Name = 'style') then
    begin
      E := PlaceOf('</' + Name, LowerCase(Text), P);
      if E = 0 then
        E := Length(Text) + 1;
      if (E > P) and not Node.IsSelfClosing then
      begin
        Top := Node;
        AddText(P, E);
        Node := Top;
        Top := Node.Parent;
        Node.EndTagStart := E;
        P := PlaceOf('>', Text, E) + 1;
        if P = 1 then
          P := Length(Text) + 1;
        Node.Finish := P;
      end;
      Continue;
    end;
    if not InList(Name, Voids) and not (Node.IsSelfClosing and (Pos(':', Name) +
      Ord(InList(Name, ' path rect line circle use image ')) > 0)) then
      Top := Node;
  end;
  if Top <> Result then
  begin
    P := Length(Text) + 1;
    CloseTo(Result.Items[High(Result.Items)], P);
  end;
  Result.EndTagStart := Length(Text) + 1;
  Result.Finish := Length(Text) + 1;
end;

function RawPlace(const Source: string; Node: TEpubNode; Count: Integer;
  HasDoctype: Boolean): Integer;
var
  Till, E, N: Integer;
begin
  Result := Node.Start;
  Till := Node.Finish;
  if Node.IsCData then
  begin
    Inc(Result, 9);
    Dec(Till, 3);
  end;
  N := 0;
  while (Result < Till) and (N < Count) do
    if (Source[Result] = #13) and (Source[Result + 1] = #10) then
    begin
      Inc(Result, 2);
      Inc(N);
    end
    else if (Source[Result] = '&') and not Node.IsCData then
    begin
      E := PlaceOf(';', Source, Result);
      Inc(N, Length(EntityText(Copy(Source, Result + 1, E - Result - 1), HasDoctype)));
      Result := E + 1;
    end
    else
    begin
      Inc(Result);
      Inc(N);
    end;
end;

function DecodeChapter(const Data: TBytes; out Encoding: TEpubEncoding;
  out IsValid: Boolean): string;
var
  Wide: UnicodeString;
  I: Integer;
begin
  Encoding := eeUtf8;
  if (Length(Data) > 1) and (Data[0] = $FF) and (Data[1] = $FE) then
    Encoding := eeUtf16LE
  else if (Length(Data) > 1) and (Data[0] = $FE) and (Data[1] = $FF) then
    Encoding := eeUtf16BE;
  if Encoding = eeUtf8 then
  begin
    Result := TextOfBytes(Data);
    IsValid := IsValidUtf8(Result);
    if not IsValid then
      Result := UTF8Encode(UTF8Decode(Result));
    Exit;
  end;
  SetLength(Wide, Length(Data) div 2);
  for I := 0 to Length(Wide) - 1 do
    if Encoding = eeUtf16LE then
      Wide[I + 1] := WideChar(Data[I * 2] or Data[I * 2 + 1] shl 8)
    else
      Wide[I + 1] := WideChar(Data[I * 2 + 1] or Data[I * 2] shl 8);
  Result := UTF8Encode(Wide);
  IsValid := not Odd(Length(Data)) and (UTF8Decode(Result) = Wide);
end;

function EncodeChapter(const Text: string; Encoding: TEpubEncoding): TBytes;
var
  Wide: UnicodeString;
  I: Integer;
begin
  if Encoding = eeUtf8 then Exit(BytesOfText(Text));
  Wide := UTF8Decode(Text);
  SetLength(Result, Length(Wide) * 2);
  for I := 0 to Length(Wide) - 1 do
    if Encoding = eeUtf16LE then
    begin
      Result[I * 2] := Ord(Wide[I + 1]) and $FF;
      Result[I * 2 + 1] := Ord(Wide[I + 1]) shr 8;
    end
    else
    begin
      Result[I * 2 + 1] := Ord(Wide[I + 1]) and $FF;
      Result[I * 2] := Ord(Wide[I + 1]) shr 8;
    end;
end;

end.
