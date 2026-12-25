{ The XML of a spreadsheet as text.

  A worksheet can hold millions of cells, and what this program does not know has to stay
  in it to the letter. So parts are not turned into trees: they are read tag by tag, and
  changed by replacing the letters of the tags that change, as the original engine does. }
unit Office.Sheet.Xml;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  { Text that grows at the end }
  TTextOut = record
  private
    FText: string;
    FLength: Integer;
  public
    procedure Init(Capacity: Integer);
    procedure Add(const Text: string);
    procedure AddPart(const Text: string; Start, Count: Integer);
    function Text: string;
    property Length: Integer read FLength;
  end;

  { Where an element is in a text. Positions start at 1, and ends are behind the last letter. }
  TElement = record
    Start, TagEnd, CloseStart, Finish: Integer;
    { <a/> }
    Empty: Boolean;
  end;

  TTagKind = (tkOpen, tkEmpty, tkClose);

  { Reads the tags of a text one after another }
  TTagReader = record
  private
    FText: string;
    FAt: Integer;
  public
    Kind: TTagKind;
    { Without the prefix }
    Name: string;
    { Where the tag starts, and where it ends }
    Start, Finish: Integer;
    procedure Init(const Text: string; From: Integer = 1);
    function Next: Boolean;
    { Behind the end of the element that Next has just opened }
    procedure Skip;
    { The value of an attribute, decoded }
    function Attribute(const AName: string): string; overload;
    function Attribute(const AName: string; out Value: string): Boolean; overload;
    { The id of a relation, whatever the file calls that namespace }
    function RelationId: string;
    function Number(const AName: string; Default: Double): Double;
    function Whole(const AName: string; Default: Integer): Integer;
    { XML writes true as "1" or "true" }
    function Flag(const AName: string; Default: Boolean): Boolean;
    { The text between this tag and the next one, decoded }
    function Text: string;
  end;

{ The first element with this name from From on. Names have to match with their prefix. }
function FindElement(const Text, Name: string; From: Integer; out Element: TElement): Boolean;
{ The first tag that opens the element, without looking for its end }
function FindTag(const Text, Name: string; From: Integer; out Start, TagEnd: Integer): Boolean;
function ElementText(const Text: string; const Element: TElement): string;
function ElementInner(const Text: string; const Element: TElement): string;
function ElementTag(const Text: string; const Element: TElement): string;

{ These work on one tag, or on its attributes }
function TagAttribute(const Tag, Name: string; out Value: string): Boolean; overload;
function TagAttribute(const Tag, Name: string): string; overload;
function SetTagAttribute(const Tag, Name, Value: string): string;
{ Without the blanks in front of it too }
function DropTagAttribute(const Tag, Name: string): string;
{ Behind the name of the tag }
function AddTagAttribute(const Tag, Name, Value: string): string;

function PosFrom(const Part, Text: string; From: Integer): Integer;
function LastPos(const Part, Text: string): Integer;
function Splice(const Text: string; Start, Finish: Integer; const Replacement: string): string;

{ Decodes the entities of XML }
function DecodeXml(const Text: string): string;
{ & < > }
function EscapeXml(const Text: string): string;
{ & < > " }
function EscapeXmlAttribute(const Text: string): string;
{ Text of cells: what XML cannot hold is written as _x0001_ and so on }
function DecodeCellText(const Text: string): string;
function EscapeCellText(const Text: string): string;

{ Some programs give the elements of spreadsheets a prefix (<x:row>). The text comes back
  without it, or as it was when that is not safe. }
function WithoutMainPrefix(const Text: string): string;

implementation

const
  SpreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  RelationshipsNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
  ContentTypesNamespace = 'http://schemas.openxmlformats.org/package/2006/content-types';
  OfficeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

{ TTextOut }

procedure TTextOut.Init(Capacity: Integer);
begin
  FText := '';
  if Capacity < 64 then
    Capacity := 64;
  SetLength(FText, Capacity);
  FLength := 0;
end;

procedure TTextOut.AddPart(const Text: string; Start, Count: Integer);
begin
  if Count <= 0 then
    Exit;
  if FLength + Count > System.Length(FText) then
    SetLength(FText, (FLength + Count) * 3 div 2 + 64);
  Move(Text[Start], FText[FLength + 1], Count);
  Inc(FLength, Count);
end;

procedure TTextOut.Add(const Text: string);
begin
  AddPart(Text, 1, System.Length(Text));
end;

function TTextOut.Text: string;
begin
  Result := Copy(FText, 1, FLength);
end;

{ Searching }

function PosFrom(const Part, Text: string; From: Integer): Integer;
var
  Last, Count, At: Integer;
  First: PChar;
  Found: SizeInt;
begin
  Result := 0;
  Count := Length(Part);
  if From < 1 then
    From := 1;
  Last := Length(Text) - Count + 1;
  if (Count = 0) or (From > Last) then
    Exit;
  At := From;
  First := PChar(Text);
  while At <= Last do
  begin
    Found := IndexByte(First[At - 1], Last - At + 1, Ord(Part[1]));
    if Found < 0 then
      Exit;
    Inc(At, Found);
    if CompareByte(First[At - 1], Part[1], Count) = 0 then
      Exit(At);
    Inc(At);
  end;
end;

function LastPos(const Part, Text: string): Integer;
var
  At: Integer;
begin
  Result := 0;
  if Part = '' then
    Exit;
  for At := Length(Text) - Length(Part) + 1 downto 1 do
    if (Text[At] = Part[1]) and (CompareByte(Text[At], Part[1], Length(Part)) = 0) then
      Exit(At);
end;

function Splice(const Text: string; Start, Finish: Integer; const Replacement: string): string;
begin
  SetLength(Result, Length(Text) - (Finish - Start) + Length(Replacement));
  if Start > 1 then
    Move(Text[1], Result[1], Start - 1);
  if Replacement <> '' then
    Move(Replacement[1], Result[Start], Length(Replacement));
  if Finish <= Length(Text) then
    Move(Text[Finish], Result[Start + Length(Replacement)], Length(Text) - Finish + 1);
end;

{ Behind the > that closes the tag. A > can stand in the quotes of an attribute. }
function EndOfTag(const Text: string; At: Integer): Integer;
var
  Quote: Char;
begin
  Quote := #0;
  while At <= Length(Text) do
  begin
    if Quote <> #0 then
    begin
      if Text[At] = Quote then
        Quote := #0;
    end
    else if Text[At] in ['"', ''''] then
      Quote := Text[At]
    else if Text[At] = '>' then
      Exit(At + 1);
    Inc(At);
  end;
  Result := 0;
end;

function FindTag(const Text, Name: string; From: Integer; out Start, TagEnd: Integer): Boolean;
var
  Open: string;
  Next: Integer;
begin
  Open := '<' + Name;
  Start := PosFrom(Open, Text, From);
  while Start > 0 do
  begin
    Next := Start + Length(Open);
    if (Next <= Length(Text)) and (Text[Next] in [' ', '/', '>', #9, #10, #13]) then
    begin
      TagEnd := EndOfTag(Text, Next);
      Exit(TagEnd > 0);
    end;
    Start := PosFrom(Open, Text, Next);
  end;
  TagEnd := 0;
  Result := False;
end;

function FindElement(const Text, Name: string; From: Integer; out Element: TElement): Boolean;
var
  Close: string;
  Depth, At, InnerStart, InnerEnd: Integer;
begin
  FillChar(Element, SizeOf(Element), 0);
  Result := FindTag(Text, Name, From, Element.Start, Element.TagEnd);
  if not Result then
    Exit;
  Element.Empty := Text[Element.TagEnd - 2] = '/';
  if Element.Empty then
  begin
    Element.CloseStart := Element.TagEnd;
    Element.Finish := Element.TagEnd;
    Exit;
  end;
  Close := '</' + Name + '>';
  Depth := 1;
  At := Element.TagEnd;
  repeat
    Element.CloseStart := PosFrom(Close, Text, At);
    if Element.CloseStart = 0 then
      Exit(False);
    { An element with the same name can stand inside }
    while FindTag(Text, Name, At, InnerStart, InnerEnd) and (InnerStart < Element.CloseStart) do
    begin
      if Text[InnerEnd - 2] <> '/' then
        Inc(Depth);
      At := InnerEnd;
    end;
    Dec(Depth);
    At := Element.CloseStart + Length(Close);
  until Depth = 0;
  Element.Finish := At;
end;

function ElementText(const Text: string; const Element: TElement): string;
begin
  Result := Copy(Text, Element.Start, Element.Finish - Element.Start);
end;

function ElementInner(const Text: string; const Element: TElement): string;
begin
  Result := Copy(Text, Element.TagEnd, Element.CloseStart - Element.TagEnd);
end;

function ElementTag(const Text: string; const Element: TElement): string;
begin
  Result := Copy(Text, Element.Start, Element.TagEnd - Element.Start);
end;

{ Attributes }

{ Where the attribute starts (its name), and where its value starts and ends }
function LocateAttribute(const Tag, Name: string; Last: Integer; out Start, ValueStart,
  ValueEnd: Integer; First: Integer = 1): Boolean;
var
  At, NameLength, After: Integer;
  Quote: Char;
begin
  Result := False;
  NameLength := Length(Name);
  At := First;
  while At <= Last do
  begin
    if Tag[At] in ['"', ''''] then
    begin
      Quote := Tag[At];
      Inc(At);
      while (At <= Last) and (Tag[At] <> Quote) do
        Inc(At);
    end
    else if (Tag[At] = Name[1]) and (At + NameLength <= Last) and
      ((At = First) or (Tag[At - 1] in [' ', #9, #10, #13])) and
      (CompareByte(Tag[At], Name[1], NameLength) = 0) then
    begin
      After := At + NameLength;
      while (After <= Last) and (Tag[After] in [' ', #9, #10, #13]) do
        Inc(After);
      if (After <= Last) and (Tag[After] = '=') then
      begin
        Inc(After);
        while (After <= Last) and (Tag[After] in [' ', #9, #10, #13]) do
          Inc(After);
        if (After <= Last) and (Tag[After] in ['"', '''']) then
        begin
          Quote := Tag[After];
          Start := At;
          ValueStart := After + 1;
          ValueEnd := ValueStart;
          while (ValueEnd <= Last) and (Tag[ValueEnd] <> Quote) do
            Inc(ValueEnd);
          Exit(True);
        end;
      end;
    end;
    Inc(At);
  end;
end;

function TagAttribute(const Tag, Name: string; out Value: string): Boolean;
var
  Start, ValueStart, ValueEnd: Integer;
begin
  Result := LocateAttribute(Tag, Name, Length(Tag), Start, ValueStart, ValueEnd);
  if Result then
    Value := Copy(Tag, ValueStart, ValueEnd - ValueStart)
  else
    Value := '';
end;

function TagAttribute(const Tag, Name: string): string;
begin
  TagAttribute(Tag, Name, Result);
end;

function AddTagAttribute(const Tag, Name, Value: string): string;
var
  At: Integer;
begin
  At := 1;
  if (Tag <> '') and (Tag[1] = '<') then
  begin
    Inc(At);
    while (At <= Length(Tag)) and not (Tag[At] in [' ', #9, #10, #13, '/', '>']) do
      Inc(At);
  end;
  Result := Copy(Tag, 1, At - 1) + ' ' + Name + '="' + Value + '"' + Copy(Tag, At, MaxInt);
end;

function SetTagAttribute(const Tag, Name, Value: string): string;
var
  Start, ValueStart, ValueEnd: Integer;
begin
  if LocateAttribute(Tag, Name, Length(Tag), Start, ValueStart, ValueEnd) then
    Result := Splice(Tag, ValueStart, ValueEnd, Value)
  else
    Result := AddTagAttribute(Tag, Name, Value);
end;

function DropTagAttribute(const Tag, Name: string): string;
var
  Start, ValueStart, ValueEnd: Integer;
begin
  Result := Tag;
  if not LocateAttribute(Tag, Name, Length(Tag), Start, ValueStart, ValueEnd) then
    Exit;
  while (Start > 1) and (Tag[Start - 1] in [' ', #9, #10, #13]) do
    Dec(Start);
  Result := Splice(Tag, Start, ValueEnd + 1, '');
end;

{ Entities }

function Utf8OfCode(Code: LongWord): string;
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

function DecodeXml(const Text: string): string;
var
  Output: TTextOut;
  At, Finish, Code: Integer;
  Name, Value: string;
begin
  if Pos('&', Text) = 0 then
    Exit(Text);
  Output.Init(Length(Text));
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] = '&' then
    begin
      Finish := At + 1;
      while (Finish <= Length(Text)) and (Finish - At < 12) and (Text[Finish] <> ';') do
        Inc(Finish);
      Value := '';
      if (Finish <= Length(Text)) and (Text[Finish] = ';') then
      begin
        Name := Copy(Text, At + 1, Finish - At - 1);
        if Name = 'amp' then
          Value := '&'
        else if Name = 'lt' then
          Value := '<'
        else if Name = 'gt' then
          Value := '>'
        else if Name = 'quot' then
          Value := '"'
        else if Name = 'apos' then
          Value := ''''
        else if (Length(Name) > 1) and (Name[1] = '#') then
        begin
          if Name[2] in ['x', 'X'] then
            Code := StrToIntDef('$' + Copy(Name, 3, MaxInt), -1)
          else
            Code := StrToIntDef(Copy(Name, 2, MaxInt), -1);
          if (Code > 0) and (Code <= $10FFFF) and ((Code < $D800) or (Code > $DFFF)) then
            Value := Utf8OfCode(Code);
        end;
      end;
      if Value <> '' then
      begin
        Output.Add(Value);
        At := Finish + 1;
        Continue;
      end;
    end;
    Output.AddPart(Text, At, 1);
    Inc(At);
  end;
  Result := Output.Text;
end;

function EscapeSet(const Text: string; Quote: Boolean): string;
var
  Output: TTextOut;
  At, From: Integer;
  Value: string;
begin
  Output.Init(Length(Text) + 16);
  From := 1;
  for At := 1 to Length(Text) do
  begin
    case Text[At] of
      '&': Value := '&amp;';
      '<': Value := '&lt;';
      '>': Value := '&gt;';
      '"':
        if Quote then
          Value := '&quot;'
        else
          Continue;
    else
      Continue;
    end;
    Output.AddPart(Text, From, At - From);
    Output.Add(Value);
    From := At + 1;
  end;
  Output.AddPart(Text, From, Length(Text) - From + 1);
  Result := Output.Text;
end;

function EscapeXml(const Text: string): string;
begin
  Result := EscapeSet(Text, False);
end;

function EscapeXmlAttribute(const Text: string): string;
begin
  Result := EscapeSet(Text, True);
end;

{ _xHHHH_ at this place }
function IsHexEscape(const Text: string; At: Integer): Boolean;
var
  I: Integer;
begin
  Result := (At + 6 <= Length(Text)) and (Text[At] = '_') and
    (Text[At + 1] = 'x') and (Text[At + 6] = '_');
  for I := At + 2 to At + 5 do
    Result := Result and (Text[I] in ['0'..'9', 'a'..'f', 'A'..'F']);
end;

function DecodeCellText(const Text: string): string;
var
  Plain: string;
  Output: TTextOut;
  At: Integer;
  Code: LongWord;
begin
  Plain := DecodeXml(Text);
  if Pos('_x', Plain) = 0 then
    Exit(Plain);
  Output.Init(Length(Plain));
  At := 1;
  while At <= Length(Plain) do
  begin
    Code := $D800;
    if IsHexEscape(Plain, At) then
      Code := StrToInt('$' + Copy(Plain, At + 2, 4));
    { Half a letter means nothing and stays as it is written }
    if (Code >= $D800) and (Code < $E000) then
    begin
      Output.AddPart(Plain, At, 1);
      Inc(At);
    end
    else
    begin
      Output.Add(Utf8OfCode(Code));
      Inc(At, 7);
    end;
  end;
  Result := Output.Text;
end;

function EscapeCellText(const Text: string): string;
var
  Output: TTextOut;
  At, From: Integer;
  Value: string;
begin
  Output.Init(Length(Text) + 16);
  From := 1;
  for At := 1 to Length(Text) do
  begin
    case Text[At] of
      '&': Value := '&amp;';
      '<': Value := '&lt;';
      '>': Value := '&gt;';
      #0..#8, #11..#31: Value := '_x' + IntToHex(Ord(Text[At]), 4) + '_';
      '_':
        { Text that only looks like one of these codes }
        if IsHexEscape(Text, At) then
          Value := '_x005F_'
        else
          Continue;
    else
      Continue;
    end;
    Output.AddPart(Text, From, At - From);
    Output.Add(Value);
    From := At + 1;
  end;
  Output.AddPart(Text, From, Length(Text) - From + 1);
  Result := Output.Text;
end;

{ TTagReader }

procedure TTagReader.Init(const Text: string; From: Integer);
begin
  FText := Text;
  FAt := From;
  Name := '';
  Start := From;
  Finish := From;
end;

function TTagReader.Next: Boolean;
var
  At, NameEnd, Colon, I: Integer;
  Found: SizeInt;
begin
  Result := False;
  while FAt <= Length(FText) do
  begin
    Found := IndexByte(FText[FAt], Length(FText) - FAt + 1, Ord('<'));
    if Found < 0 then
      Exit;
    At := FAt + Found;
    if At >= Length(FText) then
      Exit;
    if FText[At + 1] = '!' then
    begin
      if Copy(FText, At, 4) = '<!--' then
      begin
        FAt := PosFrom('-->', FText, At + 4);
        if FAt = 0 then
          Exit;
        Inc(FAt, 3);
      end
      else if Copy(FText, At, 9) = '<![CDATA[' then
      begin
        FAt := PosFrom(']]>', FText, At + 9);
        if FAt = 0 then
          Exit;
        Inc(FAt, 3);
      end
      else
      begin
        FAt := EndOfTag(FText, At);
        if FAt = 0 then
          Exit;
      end;
      Continue;
    end;
    if FText[At + 1] = '?' then
    begin
      FAt := PosFrom('?>', FText, At);
      if FAt = 0 then
        Exit;
      Inc(FAt, 2);
      Continue;
    end;
    Start := At;
    Finish := EndOfTag(FText, At);
    if Finish = 0 then
      Exit;
    FAt := Finish;
    Inc(At);
    Kind := tkOpen;
    if FText[At] = '/' then
    begin
      Kind := tkClose;
      Inc(At);
    end
    else if FText[Finish - 2] = '/' then
      Kind := tkEmpty;
    NameEnd := At;
    Colon := 0;
    while not (FText[NameEnd] in [' ', '/', '>', #9, #10, #13]) do
    begin
      if FText[NameEnd] = ':' then
        Colon := NameEnd;
      Inc(NameEnd);
    end;
    if Colon > 0 then
      At := Colon + 1;
    { The same name comes again and again, and a string that stays costs nothing }
    if Length(Name) = NameEnd - At then
    begin
      I := 1;
      while (I <= Length(Name)) and (Name[I] = FText[At + I - 1]) do
        Inc(I);
      if I <= Length(Name) then
        Name := Copy(FText, At, NameEnd - At);
    end
    else
      Name := Copy(FText, At, NameEnd - At);
    Exit(True);
  end;
end;

procedure TTagReader.Skip;
var
  Depth: Integer;
begin
  if Kind <> tkOpen then
    Exit;
  Depth := 1;
  while (Depth > 0) and Next do
    if Kind = tkOpen then
      Inc(Depth)
    else if Kind = tkClose then
      Dec(Depth);
end;

function TTagReader.Attribute(const AName: string; out Value: string): Boolean;
var
  At, ValueStart, ValueEnd: Integer;
begin
  Result := LocateAttribute(FText, AName, Finish - 1, At, ValueStart, ValueEnd, Start);
  if Result then
    Value := DecodeXml(Copy(FText, ValueStart, ValueEnd - ValueStart))
  else
    Value := '';
end;

function TTagReader.Attribute(const AName: string): string;
begin
  Attribute(AName, Result);
end;

function TTagReader.RelationId: string;
var
  At, NameStart: Integer;
begin
  if Attribute('r:id', Result) then
    Exit;
  At := PosFrom(':id="', FText, Start);
  if (At = 0) or (At >= Finish) then
    Exit;
  NameStart := At;
  while (NameStart > Start) and not (FText[NameStart - 1] in [' ', #9, #10, #13]) do
    Dec(NameStart);
  Attribute(Copy(FText, NameStart, At + 3 - NameStart), Result);
end;

function TTagReader.Number(const AName: string; Default: Double): Double;
var
  Value: string;
  Code: Integer;
begin
  Result := Default;
  if Attribute(AName, Value) then
  begin
    Val(Trim(Value), Result, Code);
    if Code <> 0 then
      Result := Default;
  end;
end;

function TTagReader.Whole(const AName: string; Default: Integer): Integer;
var
  Value: string;
begin
  Result := Default;
  if Attribute(AName, Value) then
    Result := StrToIntDef(Trim(Value), Default);
end;

function TTagReader.Flag(const AName: string; Default: Boolean): Boolean;
var
  Value: string;
begin
  Result := Default;
  if Attribute(AName, Value) then
    Result := (Value = '1') or SameText(Value, 'true') or SameText(Value, 'on');
end;

function TTagReader.Text: string;
var
  At, Stop: Integer;
begin
  Result := '';
  if Kind = tkEmpty then
    Exit;
  At := Finish;
  while At <= Length(FText) do
  begin
    Stop := PosFrom('<', FText, At);
    if Stop = 0 then
      Exit;
    Result := Result + DecodeXml(Copy(FText, At, Stop - At));
    if Copy(FText, Stop, 9) <> '<![CDATA[' then
      Exit;
    At := PosFrom(']]>', FText, Stop);
    if At = 0 then
      Exit;
    Result := Result + Copy(FText, Stop + 9, At - Stop - 9);
    Inc(At, 3);
  end;
end;

function WithoutMainPrefix(const Text: string): string;
var
  Reader: TTagReader;
  Tag, Prefix, Space, Bound: string;
  Colon: Integer;
begin
  Result := Text;
  Reader.Init(Text);
  if not Reader.Next then
    Exit;
  Tag := Copy(Text, Reader.Start, Reader.Finish - Reader.Start);
  Colon := Pos(':', Tag);
  if (Colon = 0) or (PosFrom(Reader.Name, Tag, 1) <> Colon + 1) then
    Exit;
  Prefix := Copy(Tag, 2, Colon - 2);
  Space := TagAttribute(Tag, 'xmlns:' + Prefix);
  if (Space <> SpreadsheetNamespace) and (Space <> RelationshipsNamespace) and
    (Space <> ContentTypesNamespace) then
    Exit;
  { Text that only looks like a tag, and another namespace without a prefix }
  if (Pos('<![CDATA[', Text) > 0) or (Pos('<!--', Text) > 0) or (Pos(' xmlns=', Text) > 0) then
    Exit;
  Result := StringReplace(Text, '<' + Prefix + ':', '<', [rfReplaceAll]);
  Result := StringReplace(Result, '</' + Prefix + ':', '</', [rfReplaceAll]);
  Bound := 'xmlns="' + Space + '"';
  if Pos(' ' + Prefix + ':', Result) > 0 then
    Bound := Bound + ' xmlns:' + Prefix + '="' + Space + '"';
  if (Space = SpreadsheetNamespace) and (Pos(' xmlns:r=', Tag) = 0) then
    Bound := Bound + ' xmlns:r="' + OfficeRelationships + '"';
  Result := StringReplace(Result, 'xmlns:' + Prefix + '="' + Space + '"', Bound, []);
end;

end.
