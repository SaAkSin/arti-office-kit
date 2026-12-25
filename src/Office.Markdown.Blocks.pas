{ Splits Markdown into its blocks: headings, lists, quotes, code, tables, formulas and notes. The
  pieces of the file stay with the blocks that were made of them, because a file is only written
  anew where something was changed. }
unit Office.Markdown.Blocks;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, StrUtils, Office.Markdown.Types, Office.Markdown.Style,
  Office.Markdown.Inline;

type
  TMdTokenKind = (tkSpace, tkDefinition, tkBlock);

  { A part of the file. All of them after each other are the whole file. }
  TMdToken = class
  public
    Kind: TMdTokenKind;
    Raw: string;
    { What it became. A list with and without boxes becomes more than one. }
    Nodes: TObjectList;
    Votes: TMdVotes;
    constructor Create(AKind: TMdTokenKind; const ARaw: string);
    destructor Destroy; override;
  end;

{ Lines end with #10. The nodes belong to the tokens. }
function ParseBlocks(const Text: string): TObjectList;
{ Only the nodes, as the children of a document }
function ParseMarkdown(const Text: string): TMdNode;

{ A line that Markdown would begin a list with, but that is a date: 2026. 3. 2. }
function StartsWithKoreanDate(const Line: string): Boolean;

implementation

type
  { Where a block is: at the top or in a quote, or in the item of a list, where each line can begin
    a block }
  TPlace = (plTop, plItem);

  TBlockParser = class
  private
    S: string;
    FPos: Integer;
    FPlace: TPlace;
    FTokens: TObjectList;
    FReferences: TMdReferences;
    FVotes: TMdVotes;
    function LineAt(Position: Integer): string;
    { Behind the end of the line that a place is in, with its line break }
    function NextLine(Position: Integer): Integer;
    function AddToken(Kind: TMdTokenKind; Behind: Integer): TMdToken;
    procedure AddBlock(Node: TMdNode; Behind: Integer);
    { Behind the empty line breaks that follow }
    function SkipBreaks(Position: Integer): Integer;
    { Returns whether there is an empty line between two of the blocks }
    function AddChildren(Parent: TMdNode; const Text: string; Place: TPlace): Boolean;
    function ReadSpace: Boolean;
    function ReadIndentedCode: Boolean;
    function ReadFence: Boolean;
    function ReadHeading: Boolean;
    function ReadRule: Boolean;
    function ReadQuote: Boolean;
    function ReadList: Boolean;
    function ReadHtml: Boolean;
    function ReadDefinition: Boolean;
    function ReadFootnote: Boolean;
    function ReadTable: Boolean;
    function ReadFormula: Boolean;
    procedure ReadParagraph;
    function Interrupts(Position: Integer): Boolean;
    procedure SplitBreaks;
  public
    constructor Create(const Text: string; Place: TPlace; Tokens: TObjectList;
      References: TMdReferences; Votes: TMdVotes);
    procedure Parse;
  end;

{ TMdToken }

constructor TMdToken.Create(AKind: TMdTokenKind; const ARaw: string);
begin
  inherited Create;
  Kind := AKind;
  Raw := ARaw;
  Nodes := TObjectList.Create(True);
  Votes := TMdVotes.Create;
end;

destructor TMdToken.Destroy;
begin
  Votes.Free;
  Nodes.Free;
  inherited Destroy;
end;

{ Lines }

const
  Digits = ['0'..'9'];
  Letters = ['A'..'Z', 'a'..'z'];

function IndentOf(const Line: string): Integer;
begin
  Result := 0;
  while (Result < Length(Line)) and (Line[Result + 1] = ' ') do
    Inc(Result);
end;

{ How many columns of spaces are at the start. A tab goes to the next stop of four. }
function ColumnsOf(const Line: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  I := 1;
  while (I <= Length(Line)) and (Line[I] in [' ', #9]) do
  begin
    if Line[I] = #9 then
      Result := (Result div 4 + 1) * 4
    else
      Inc(Result);
    Inc(I);
  end;
end;

function IsBlank(const Line: string): Boolean;
var
  I: Integer;
begin
  for I := 1 to Length(Line) do
    if not (Line[I] in [' ', #9, #10]) then
      Exit(False);
  Result := True;
end;

function TrimBreaks(const Text: string): string;
var
  Last: Integer;
begin
  Last := Length(Text);
  while (Last > 0) and (Text[Last] = #10) do
    Dec(Last);
  Result := Copy(Text, 1, Last);
end;

function IsRuleLine(const Line: string): Boolean;
var
  I, Count: Integer;
  Sign: Char;
begin
  Result := False;
  I := IndentOf(Line) + 1;
  if (I > 4) or (I > Length(Line)) or not (Line[I] in ['-', '_', '*']) then
    Exit;
  Sign := Line[I];
  Count := 0;
  while I <= Length(Line) do
  begin
    if Line[I] = Sign then
      Inc(Count)
    else if not (Line[I] in [' ', #9]) then
      Exit;
    Inc(I);
  end;
  Result := Count > 2;
end;

{ The level of a heading that begins with #, or 0 }
function HeadingLevel(const Line: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  I := IndentOf(Line) + 1;
  if I > 4 then
    Exit;
  while (I <= Length(Line)) and (Line[I] = '#') do
  begin
    Inc(I);
    Inc(Result);
  end;
  if (Result > 6) or ((I <= Length(Line)) and not (Line[I] in [' ', #9])) then
    Result := 0;
end;

{ The length of the run of ` or ~ that begins a block of code, or 0 }
function FenceLength(const Line: string): Integer;
var
  First, I: Integer;
begin
  Result := 0;
  First := IndentOf(Line) + 1;
  if (First > 4) or (First > Length(Line)) or not (Line[First] in ['`', '~']) then
    Exit;
  I := First;
  while (I <= Length(Line)) and (Line[I] = Line[First]) do
    Inc(I);
  if (I - First > 2) and ((Line[First] = '~') or (PosEx('`', Line, I) = 0)) then
    Result := I - First;
end;

function IsQuoteLine(const Line: string): Boolean;
var
  Indent: Integer;
begin
  Indent := IndentOf(Line);
  Result := (Indent < 4) and (Copy(Line, Indent + 1, 1) = '>');
end;

{ The sign of a list item with the spaces before it: "- ", "12)". '' for other lines }
function ItemMark(const Line: string): string;
var
  I, First: Integer;
begin
  Result := '';
  First := IndentOf(Line) + 1;
  if (First > 4) or (First > Length(Line)) then
    Exit;
  I := First;
  if Line[I] in ['-', '+', '*'] then
    Inc(I)
  else
  begin
    while (I <= Length(Line)) and (Line[I] in Digits) and (I - First < 9) do
      Inc(I);
    if (I = First) or (I > Length(Line)) or not (Line[I] in ['.', ')']) then
      Exit;
    Inc(I);
  end;
  if (I > Length(Line)) or (Line[I] in [' ', #9]) then
    Result := Copy(Line, 1, I - 1);
end;

{ Moves I behind a number with a point after it. 0 when there is none }
function DatePart(const Line: string; var I: Integer; Longest: Integer): Integer;
var
  First: Integer;
begin
  First := I;
  Result := 0;
  while (I <= Length(Line)) and (Line[I] in Digits) and (I - First < Longest) do
  begin
    Result := Result * 10 + Ord(Line[I]) - Ord('0');
    Inc(I);
  end;
  if (I = First) or (Copy(Line, I, 1) <> '.') then
    Exit(0);
  Inc(I);
end;

function SkipSpaces(const Line: string; var I: Integer): Boolean;
begin
  Result := (I <= Length(Line)) and (Line[I] in [' ', #9]);
  while (I <= Length(Line)) and (Line[I] in [' ', #9]) do
    Inc(I);
end;

{ 2026. 3. or 26. 3. 2., which no list begins with }
function IsFullDate(const Line: string): Boolean;
var
  I, Number, First, Month, Day: Integer;
begin
  I := IndentOf(Line) + 1;
  Result := False;
  if I > 4 then
    Exit;
  First := I;
  Number := DatePart(Line, I, 4);
  if Number = 0 then
    Exit;
  First := I - First - 1;
  if not SkipSpaces(Line, I) then
    Exit;
  Month := DatePart(Line, I, 2);
  if not (Month in [1..12]) then
    Exit;
  if First = 4 then
    Exit(True);
  if (First <> 2) or (Number < 13) or not SkipSpaces(Line, I) then
    Exit;
  Day := DatePart(Line, I, 2);
  Result := Day in [1..31];
end;

function StartsWithKoreanDate(const Line: string): Boolean;
var
  I, J, Size: Integer;
begin
  if IsFullDate(Line) then
    Exit(True);
  Result := False;
  I := IndentOf(Line) + 1;
  if (I > 4) or not (DatePart(Line, I, 2) in [1..12]) or not SkipSpaces(Line, I) or
    not (DatePart(Line, I, 2) in [1..31]) then
    Exit;
  J := I;
  if SkipSpaces(Line, J) and (DatePart(Line, J, 2) > 0) then
    Exit;
  case CodeAt(Line, I, Size) of
    0, 9, 32, Ord('('), Ord('~'), Ord(','), Ord('-'), $223C, $301C, $FF5E, $2013: Result := True;
  else
    Result := (Copy(Line, I, 6) = '까지') or (Copy(Line, I, 6) = '부터');
  end;
end;

const
  { Tags that a block of HTML begins with }
  BlockTags = ' address article aside base basefont blockquote body caption center col colgroup ' +
    'dd details dialog dir div dl dt fieldset figcaption figure footer form frame frameset h1 ' +
    'h2 h3 h4 h5 h6 head header hr html iframe legend li link main menu menuitem meta nav ' +
    'noframes ol optgroup option p param search section summary table tbody td tfoot th thead ' +
    'title tr track ul ';
  { Those whose text is not read }
  RawTags = ' script pre style textarea ';
  { Those that stand in a line of text, even alone }
  LineTags = ' a b br code del em i img s span strike strong ';

type
  THtmlKind = (hkNone, hkRaw, hkComment, hkInstruction, hkDeclaration, hkData, hkTag, hkAny);

function HtmlKind(const Line: string; out Name: string): THtmlKind;
var
  I, Size: Integer;
  Rest: string;
begin
  Result := hkNone;
  Name := '';
  I := IndentOf(Line) + 1;
  if (I > 4) or (Copy(Line, I, 1) <> '<') then
    Exit;
  Rest := Copy(Line, I, MaxInt);
  if StartsStr('<!--', Rest) then
    Exit(hkComment);
  if StartsStr('<?', Rest) then
    Exit(hkInstruction);
  if StartsStr('<![CDATA[', Rest) then
    Exit(hkData);
  if (Copy(Rest, 1, 2) = '<!') and (Length(Rest) > 2) and (Rest[3] in Letters) then
    Exit(hkDeclaration);
  Name := TagName(Rest);
  if Name = '' then
    Exit;
  Size := Length(Name) + 2 + Ord(Rest[2] = '/');
  if Pos(' ' + Name + ' ', RawTags) > 0 then
  begin
    if (Rest[2] <> '/') and ((Size > Length(Rest)) or (Rest[Size] in [' ', #9, '>'])) then
      Result := hkRaw;
    Exit;
  end;
  if (Pos(' ' + Name + ' ', BlockTags) > 0) and ((Size > Length(Rest)) or
    (Rest[Size] in [' ', #9, '>']) or (Copy(Rest, Size, 2) = '/>')) then
    Exit(hkTag);
  if Pos(' ' + Name + ' ', LineTags) > 0 then
    Exit;
  Size := MatchTag(Rest, 1);
  if (Size > 0) and IsBlank(Copy(Rest, Size + 1, MaxInt)) then
    Result := hkAny;
end;

{ The cells of a line of a table. Bars that are escaped or in code do not end one. }
procedure ReadCells(const Line: string; Cells: TStringList);
var
  I, J, Run, Size: Integer;
  Text, Cell: string;
begin
  Cells.Clear;
  Text := Trim(Line);
  if Copy(Text, 1, 1) = '|' then
    System.Delete(Text, 1, 1);
  if (Copy(Text, Length(Text), 1) = '|') and (Copy(Text, Length(Text) - 1, 1) <> '\') then
    SetLength(Text, Length(Text) - 1);
  Cell := '';
  I := 1;
  while I <= Length(Text) do
  begin
    case Text[I] of
      '\':
        begin
          if Copy(Text, I + 1, 1) <> '|' then
            Cell := Cell + '\';
          Cell := Cell + Copy(Text, I + 1, 1);
          Inc(I);
        end;
      '`':
        begin
          Size := 0;
          while (I + Size <= Length(Text)) and (Text[I + Size] = '`') do
            Inc(Size);
          J := I + Size;
          Run := 0;
          while (J <= Length(Text)) and (Run <> Size) do
          begin
            Run := 0;
            while (J <= Length(Text)) and (Text[J] <> '`') do
              Inc(J);
            while (J <= Length(Text)) and (Text[J] = '`') do
            begin
              Inc(J);
              Inc(Run);
            end;
          end;
          if Run <> Size then
            J := I + Size;
          Cell := Cell + StringReplace(Copy(Text, I, J - I), '\|', '|', [rfReplaceAll]);
          I := J - 1;
        end;
      '|':
        begin
          Cells.Add(Trim(Cell));
          Cell := '';
        end;
    else
      Cell := Cell + Text[I];
    end;
    Inc(I);
  end;
  Cells.Add(Trim(Cell));
end;

{ The line below the titles of a table }
function ReadAligns(const Line: string; Cells: TStringList): Boolean;
var
  I, J: Integer;
  Cell: string;
begin
  Result := False;
  if (Pos('|', Line) = 0) or (Pos('-', Line) = 0) then
    Exit;
  for I := 1 to Length(Line) do
    if not (Line[I] in ['|', '-', ':', ' ', #9]) then
      Exit;
  ReadCells(Line, Cells);
  for I := 0 to Cells.Count - 1 do
  begin
    Cell := Cells[I];
    for J := 1 to Length(Cell) do
      if (Cell[J] <> '-') and not ((Cell[J] = ':') and ((J = 1) or (J = Length(Cell)))) then
        Exit;
    if Pos('-', Cell) = 0 then
      Exit;
  end;
  Result := True;
end;

{ TBlockParser }

constructor TBlockParser.Create(const Text: string; Place: TPlace; Tokens: TObjectList;
  References: TMdReferences; Votes: TMdVotes);
begin
  inherited Create;
  S := Text;
  FPos := 1;
  FPlace := Place;
  FTokens := Tokens;
  FReferences := References;
  FVotes := Votes;
end;

function TBlockParser.NextLine(Position: Integer): Integer;
begin
  Result := PosEx(#10, S, Position);
  if Result = 0 then
    Result := Length(S);
  Inc(Result);
end;

function TBlockParser.LineAt(Position: Integer): string;
begin
  Result := Copy(S, Position, NextLine(Position) - Position);
  if (Result <> '') and (Result[Length(Result)] = #10) then
    SetLength(Result, Length(Result) - 1);
end;

function TBlockParser.AddToken(Kind: TMdTokenKind; Behind: Integer): TMdToken;
begin
  Result := TMdToken.Create(Kind, Copy(S, FPos, Behind - FPos));
  FTokens.Add(Result);
  FPos := Behind;
end;

procedure TBlockParser.AddBlock(Node: TMdNode; Behind: Integer);
begin
  AddToken(tkBlock, Behind).Nodes.Add(Node);
end;

function TBlockParser.SkipBreaks(Position: Integer): Integer;
begin
  while (Position <= Length(S)) and (S[Position] = #10) do
    Inc(Position);
  Result := Position;
end;

{ Reads the text of a quote, an item or a note }
function TBlockParser.AddChildren(Parent: TMdNode; const Text: string; Place: TPlace): Boolean;
var
  Tokens: TObjectList;
  Parser: TBlockParser;
  I, J, Spaces: Integer;
  Token: TMdToken;

  { More than one empty line between two blocks makes empty paragraphs. }
  procedure AddEmpty(const Raw: string; IsBetween: Boolean);
  var
    K, Count: Integer;
  begin
    Count := 0;
    K := 1;
    repeat
      K := PosEx(#10#10, Raw, K);
      if K = 0 then
        Break;
      Inc(Count);
      Inc(K, 2);
    until False;
    if IsBetween then
      Dec(Count);
    for K := 1 to Count do
      Parent.Add(TMdNode.Create(nkParagraph));
  end;

begin
  Result := False;
  Tokens := TObjectList.Create(True);
  Parser := TBlockParser.Create(Text, Place, Tokens, FReferences, FVotes);
  try
    Parser.Parse;
    Spaces := 0;
    for I := 0 to Tokens.Count - 1 do
      if TMdToken(Tokens[I]).Kind <> tkSpace then
        Spaces := I;
    for I := 0 to Tokens.Count - 1 do
    begin
      Token := TMdToken(Tokens[I]);
      if Token.Kind = tkSpace then
      begin
        AddEmpty(Token.Raw, (I > 0) and (I < Spaces));
        Result := Result or ((I > 0) and (I < Spaces));
      end;
      for J := 0 to Token.Nodes.Count - 1 do
        Parent.Add(TMdNode(Token.Nodes[J]));
      Token.Nodes.OwnsObjects := False;
    end;
  finally
    Parser.Free;
    Tokens.Free;
  end;
  if (Parent.Count = 0) and (Parent.Kind <> nkDocument) then
    Parent.Add(TMdNode.Create(nkParagraph));
end;

function TBlockParser.ReadSpace: Boolean;
var
  Position: Integer;
  Last: TMdToken;
begin
  Position := FPos;
  while (Position <= Length(S)) and IsBlank(LineAt(Position)) do
    Position := NextLine(Position);
  if Position > Length(S) + 1 then
    Position := Length(S) + 1;
  Result := Position > FPos;
  if not Result then
    Exit;
  if (Position = FPos + 1) and (FTokens.Count > 0) then
  begin
    { One line break only ends the block before it. }
    Last := TMdToken(FTokens.Last);
    Last.Raw := Last.Raw + S[FPos];
    FPos := Position;
  end
  else
    AddToken(tkSpace, Position);
end;

function TBlockParser.ReadIndentedCode: Boolean;
var
  Position, Behind: Integer;
  Line, Text: string;
  Node: TMdNode;
begin
  Result := ColumnsOf(LineAt(FPos)) >= 4;
  if not Result then
    Exit;
  Text := '';
  Position := FPos;
  Behind := FPos;
  while Position <= Length(S) do
  begin
    Line := LineAt(Position);
    if not IsBlank(Line) and (ColumnsOf(Line) < 4) then
      Break;
    if Line <> '' then
      if Line[1] = #9 then
        System.Delete(Line, 1, 1)
      else if (IndentOf(Line) < 4) and (Copy(Line, IndentOf(Line) + 1, 1) = #9) then
        System.Delete(Line, 1, IndentOf(Line) + 1)
      else
        System.Delete(Line, 1, 4);
    Text := Text + Line + #10;
    Position := NextLine(Position);
    Behind := Position;
  end;
  if Behind > Length(S) + 1 then
    Behind := Length(S) + 1;
  Node := TMdNode.Create(nkCode);
  Text := TrimBreaks(Text);
  while (Text <> '') and IsBlank(Copy(Text, RPos(#10, Text) + 1, MaxInt)) do
    Text := Copy(Text, 1, RPos(#10, Text) - 1);
  Node.Text := Text;
  AddBlock(Node, Behind);
end;

function TBlockParser.ReadFence: Boolean;
var
  Line, Text: string;
  Size, Indent, Position, Start: Integer;
  Sign: Char;
  Node: TMdNode;
  IsClosed: Boolean;

  function Closes(const Line: string): Boolean;
  var
    I, Run: Integer;
  begin
    I := IndentOf(Line) + 1;
    Run := 0;
    if I < 5 then
      while (I <= Length(Line)) and (Line[I] = Sign) do
      begin
        Inc(I);
        Inc(Run);
      end;
    Result := (Run >= Size) and IsBlank(Copy(Line, I, MaxInt));
  end;

begin
  Line := LineAt(FPos);
  Size := FenceLength(Line);
  Result := Size > 0;
  if not Result then
    Exit;
  Indent := IndentOf(Line);
  Sign := Line[Indent + 1];
  FVotes.Vote(mhFence, Sign);
  Node := TMdNode.Create(nkCode);
  Node.Name := Unescaped(Trim(Copy(Line, Indent + Size + 1, MaxInt)));
  Text := '';
  Position := NextLine(FPos);
  IsClosed := False;
  while Position <= Length(S) do
  begin
    Line := LineAt(Position);
    if Closes(Line) then
    begin
      Position := Position + Length(Line);
      IsClosed := True;
      Break;
    end;
    Start := IndentOf(Line);
    if Start > Indent then
      Start := Indent;
    Text := Text + Copy(Line, Start + 1, MaxInt) + #10;
    Position := NextLine(Position);
  end;
  if not IsClosed or (Position > Length(S)) then
    Position := Length(S) + 1;
  if Text <> '' then
    SetLength(Text, Length(Text) - 1);
  Node.Text := Text;
  AddBlock(Node, Position);
end;

function TBlockParser.ReadHeading: Boolean;
var
  Line, Text: string;
  Level, Last: Integer;
  Node: TMdNode;
begin
  Line := LineAt(FPos);
  Level := HeadingLevel(Line);
  Result := Level > 0;
  if not Result then
    Exit;
  Text := Trim(Copy(Line, IndentOf(Line) + Level + 1, MaxInt));
  { The signs at the end belong to those at the start. }
  Last := Length(Text);
  while (Last > 0) and (Text[Last] = '#') do
    Dec(Last);
  if (Last = 0) or (Text[Last] in [' ', #9]) then
    Text := Trim(Copy(Text, 1, Last));
  Node := TMdNode.Create(nkHeading);
  Node.Level := Level;
  Node.Text := Text;
  if Level < 3 then
    FVotes.VoteFlag(mhUnderline, False);
  AddBlock(Node, SkipBreaks(FPos + Length(Line)));
end;

function TBlockParser.ReadRule: Boolean;
var
  Line: string;
begin
  Line := LineAt(FPos);
  Result := IsRuleLine(Line);
  if not Result then
    Exit;
  FVotes.Vote(mhRule, Trim(Line));
  AddBlock(TMdNode.Create(nkRule), SkipBreaks(FPos + Length(Line)));
end;

{ Whether a line of text ends before this line, because another block begins here }
function TBlockParser.Interrupts(Position: Integer): Boolean;
var
  Line, Mark, Name: string;
  Kind: THtmlKind;
  Behind: Integer;
  Titles, Cells: TStringList;
begin
  Line := LineAt(Position);
  Result := IsBlank(Line) or IsRuleLine(Line) or (HeadingLevel(Line) > 0) or IsQuoteLine(Line) or
    (FenceLength(Line) > 0);
  if Result then
    Exit;
  Mark := ItemMark(Line);
  if Mark <> '' then
    if FPlace = plItem then
      Exit(not StartsWithKoreanDate(Line))
    else if (Length(Line) > Length(Mark)) and ((Trim(Mark)[1] in ['-', '+', '*']) or
      (Trim(Mark) = '1.') or (Trim(Mark) = '1)')) then
      Exit(True);
  Kind := HtmlKind(Line, Name);
  if (Kind in [hkRaw, hkComment, hkTag]) or ((Kind <> hkNone) and (FPlace = plItem)) then
    Exit(True);
  if StartsStr('[^', TrimLeft(Line)) and (IndentOf(Line) < 4) and
    (Pos(']:', Line) > IndentOf(Line) + 3) then
    Exit(True);
  Behind := NextLine(Position);
  if (Pos('|', Line) > 0) and (Behind <= Length(S)) then
  begin
    Titles := TStringList.Create;
    Cells := TStringList.Create;
    try
      if ReadAligns(LineAt(Behind), Cells) then
      begin
        ReadCells(Line, Titles);
        Result := Titles.Count = Cells.Count;
      end;
    finally
      Titles.Free;
      Cells.Free;
    end;
  end;
end;

function TBlockParser.ReadQuote: Boolean;
var
  Position: Integer;
  Line, Text, Inner: string;
  Node: TMdNode;
  { The last line is text that can go on without the sign. }
  IsOpen, IsCode: Boolean;
begin
  Result := IsQuoteLine(LineAt(FPos));
  if not Result then
    Exit;
  Text := '';
  Position := FPos;
  IsOpen := False;
  IsCode := False;
  while Position <= Length(S) do
  begin
    Line := LineAt(Position);
    if IsQuoteLine(Line) then
    begin
      System.Delete(Line, 1, IndentOf(Line) + 1);
      if Copy(Line, 1, 1) = ' ' then
        System.Delete(Line, 1, 1);
      Inner := Line;
      while IsQuoteLine(Inner) do
        Inner := TrimLeft(Copy(Inner, IndentOf(Inner) + 2, MaxInt));
      if FenceLength(Inner) > 0 then
        IsCode := not IsCode;
      IsOpen := not IsCode and not IsBlank(Inner) and (FenceLength(Inner) = 0) and
        (HeadingLevel(Inner) = 0) and not IsRuleLine(Inner) and (ColumnsOf(Inner) < 4);
    end
    else if not IsOpen or Interrupts(Position) then
      Break;
    if Text <> '' then
      Text := Text + #10;
    Text := Text + Line;
    if Position = FPos then
      Text := Line;
    Position := NextLine(Position);
  end;
  Node := TMdNode.Create(nkQuote);
  AddChildren(Node, Text, plTop);
  { The last line break is not a part of it. }
  if Position > Length(S) then
    Position := Length(S) + 1;
  if (Position > FPos) and (S[Position - 1] = #10) then
    Dec(Position);
  AddBlock(Node, Position);
end;

function ExpandTabs(const Line: string; Column: Integer): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Line) do
    if Line[I] = #9 then
      repeat
        Result := Result + ' ';
        Inc(Column);
      until Column mod 4 = 0
    else
    begin
      Result := Result + Line[I];
      Inc(Column);
    end;
end;

function TBlockParser.ReadList: Boolean;
var
  Position, Behind, Indent, I: Integer;
  Line, Mark, Sign, Text, Rest, Next: string;
  IsNumbered, IsBroken, WasBlank, IsLoose, StartsEmpty: Boolean;
  Texts, Raws: TStringList;
  Token: TMdToken;
  List, Item: TMdNode;
  Kind: TMdKind;
  State: Integer;

  { A line that begins another block even inside of an item, when it is not indented so far }
  function Ends(const Line: string): Boolean;
  var
    Name: string;
  begin
    Result := (FenceLength(Line) > 0) or (HeadingLevel(Line) > 0) or IsRuleLine(Line);
    if not Result then
      Result := (ItemMark(Line) <> '') or IsQuoteLine(Line) or
        (HtmlKind(Line, Name) <> hkNone);
  end;

  { -1 for an item without a box, and 0 or 1 for one with an empty or a full box }
  function BoxOf(const Text: string): Integer;
  begin
    Result := -1;
    if (Copy(Text, 1, 1) = '[') and (Copy(Text, 3, 1) = ']') and
      ((Length(Text) = 3) or (Text[4] in [' ', #9, #10])) then
      case Text[2] of
        ' ': Result := 0;
        'x', 'X': Result := 1;
      end;
  end;

begin
  Result := False;
  Line := LineAt(FPos);
  Mark := ItemMark(Line);
  if (Mark = '') or IsRuleLine(Line) then
    Exit;
  Sign := Mark[Length(Mark)];
  IsNumbered := Sign[1] in ['.', ')'];
  if IsNumbered and StartsWithKoreanDate(Line) then
    Exit;
  Result := True;
  Texts := TStringList.Create;
  Raws := TStringList.Create;
  Token := nil;
  try
    Position := FPos;
    Behind := FPos;
    IsLoose := False;
    WasBlank := False;
    while Position <= Length(S) do
    begin
      Line := LineAt(Position);
      Mark := ItemMark(Line);
      if (Mark = '') or (Mark[Length(Mark)] <> Sign[1]) or IsRuleLine(Line) or
        (IsNumbered <> (Mark[Length(Mark)] in ['.', ')'])) or
        (IsNumbered and (Texts.Count > 0) and IsFullDate(Line)) then
        Break;
      { An empty line between two items }
      if WasBlank then
        IsLoose := True;
      Rest := ExpandTabs(Copy(Line, Length(Mark) + 1, MaxInt), Length(Mark));
      StartsEmpty := IsBlank(Rest);
      Indent := IndentOf(Rest);
      if StartsEmpty or (Indent > 4) then
        Indent := 1;
      Text := Copy(Rest, Indent + 1, MaxInt);
      if StartsEmpty then
        Text := '';
      Inc(Indent, Length(Mark));
      Behind := Position + Length(Line);
      Position := NextLine(Position);
      WasBlank := False;
      Rest := Text;
      while Position <= Length(S) do
      begin
        Line := LineAt(Position);
        if IsBlank(Line) then
        begin
          { An item can begin with only one empty line. }
          if StartsEmpty and (Text = '') then
          begin
            WasBlank := True;
            Position := NextLine(Position);
            Break;
          end;
          Text := Text + #10;
          WasBlank := True;
          Position := NextLine(Position);
          Continue;
        end;
        if IsNumbered and IsFullDate(Line) then
          Break;
        Next := ExpandTabs(Line, 0);
        if IndentOf(Next) >= Indent then
          Next := Copy(Next, Indent + 1, MaxInt)
        else
        begin
          { The line goes on with the text before it, or it does not belong to the item. }
          IsBroken := WasBlank or Ends(Line) or (IndentOf(Rest) >= 4) or
            (FenceLength(Rest) > 0) or (HeadingLevel(Rest) > 0) or IsRuleLine(Rest);
          if IsBroken then
            Break;
          Next := Line;
        end;
        Text := Text + #10 + Next;
        Rest := Next;
        WasBlank := False;
        Behind := Position + Length(Line);
        Position := NextLine(Position);
      end;
      Texts.Add(TrimRight(Text));
      Raws.Add(Trim(Mark));
    end;
    Token := TMdToken.Create(tkBlock, Copy(S, FPos, Behind - FPos));
    { Its habits }
    if IsNumbered then
    begin
      FVotes.Vote(mhDelimiter, Sign);
      if Raws.Count > 1 then
      begin
        IsBroken := False;
        for I := 1 to Raws.Count - 1 do
          if Raws[I] <> Raws[0] then
            IsBroken := True;
        FVotes.VoteFlag(mhRepeat, not IsBroken);
      end;
    end
    else
      FVotes.Vote(mhBullet, Sign);
    List := nil;
    for I := 0 to Texts.Count - 1 do
    begin
      Text := Texts[I];
      State := -1;
      if not IsNumbered then
        State := BoxOf(Text);
      if IsNumbered then
        Kind := nkNumbers
      else if State >= 0 then
        Kind := nkTasks
      else
        Kind := nkBullets;
      if (List = nil) or (List.Kind <> Kind) then
      begin
        List := TMdNode.Create(Kind);
        if IsNumbered then
          List.Start := StrToIntDef(Copy(Raws[0], 1, Length(Raws[0]) - 1), 1);
        Token.Nodes.Add(List);
      end;
      Item := List.Add(TMdNode.Create(nkItem));
      if State >= 0 then
      begin
        Item.Checked := State = 1;
        Text := TrimLeft(Copy(Text, 4, MaxInt));
      end;
      if AddChildren(Item, Text, plItem) then
        IsLoose := True;
    end;
    for I := 0 to Token.Nodes.Count - 1 do
      TMdNode(Token.Nodes[I]).Loose := IsLoose;
    FTokens.Add(Token);
    Token := nil;
    FPos := Behind;
  finally
    Token.Free;
    Texts.Free;
    Raws.Free;
  end;
end;

function TBlockParser.ReadHtml: Boolean;
var
  Kind: THtmlKind;
  Name: string;
  Behind: Integer;
  Node: TMdNode;

  { Behind a mark, and the line that it is in when WholeLine is set. The whole text without it }
  function Till(const Mark: string; WholeLine: Boolean): Integer;
  begin
    Result := PosEx(Mark, LowerCase(S), FPos);
    if Result = 0 then
      Exit(Length(S) + 1);
    Inc(Result, Length(Mark));
    if WholeLine then
      Result := Result + Length(LineAt(Result));
  end;

begin
  Kind := HtmlKind(LineAt(FPos), Name);
  Result := Kind <> hkNone;
  if not Result then
    Exit;
  case Kind of
    hkRaw: Behind := Till('</' + Name + '>', True);
    hkComment: Behind := Till('-->', True);
    hkInstruction: Behind := Till('?>', False);
    hkDeclaration: Behind := Till('>', False);
    hkData: Behind := Till(']]>', False);
  else
    Behind := FPos;
    while (Behind <= Length(S)) and not IsBlank(LineAt(Behind)) do
      Behind := NextLine(Behind);
    if Behind > Length(S) then
      Behind := Length(S) + 1;
  end;
  Behind := SkipBreaks(Behind);
  Node := TMdNode.Create(nkHtml);
  Node.Text := TrimBreaks(Copy(S, FPos, Behind - FPos));
  AddBlock(Node, Behind);
end;

function TBlockParser.ReadDefinition: Boolean;
var
  Line, Name, Link, Title: string;
  First, Last: Integer;
begin
  Result := False;
  Line := LineAt(FPos);
  if (IndentOf(Line) > 3) or (Copy(Line, IndentOf(Line) + 1, 1) <> '[') then
    Exit;
  First := FPos + IndentOf(Line);
  Last := ClosingBracket(S, First);
  if (Last = 0) or (Copy(S, Last + 1, 1) <> ':') then
    Exit;
  Name := Copy(S, First + 1, Last - First - 1);
  if IsBlank(Name) or (Pos('[', Name) > 0) then
    Exit;
  Last := Last + 2;
  { The address is on this line or on the next one. }
  if IsBlank(LineAt(Last)) and ((NextLine(Last) > Length(S)) or IsBlank(LineAt(NextLine(Last))))
  then
    Exit;
  if not ReadTarget(S, Last, False, Link, Title) then
    Exit;
  Result := True;
  FReferences.Add(Name, Link, Title);
  AddToken(tkDefinition, SkipBreaks(Last));
end;

{ [^1]: with the lines that belong to it }
function TBlockParser.ReadFootnote: Boolean;
var
  Line, Text, Empty: string;
  I, Last, Position, Behind: Integer;
  Node: TMdNode;

  { Behind the colon, or 0 when it is no note }
  function NoteStart(const Line: string): Integer;
  var
    J, First: Integer;
  begin
    Result := 0;
    First := IndentOf(Line) + 1;
    if (First > 4) or (Copy(Line, First, 2) <> '[^') then
      Exit;
    J := First + 2;
    while (J <= Length(Line)) and not (Line[J] in ['[', ']', '^', #0..' ']) do
      Inc(J);
    if (J > First + 2) and (Copy(Line, J, 2) = ']:') then
      Result := J + 2;
  end;

begin
  Line := LineAt(FPos);
  Last := NoteStart(Line);
  Result := Last > 0;
  if not Result then
    Exit;
  Node := TMdNode.Create(nkFootnote);
  I := IndentOf(Line);
  Node.Name := Copy(Line, I + 3, Last - I - 5);
  Text := TrimLeft(Copy(Line, Last, MaxInt));
  Empty := '';
  Behind := FPos + Length(Line);
  Position := NextLine(FPos);
  while Position <= Length(S) do
  begin
    Line := LineAt(Position);
    if IsBlank(Line) then
      Empty := Empty + #10
    else
    begin
      if Copy(Line, 1, 1) = #9 then
        Line := Copy(Line, 2, MaxInt)
      else if IndentOf(Line) >= 4 then
        Line := Copy(Line, 5, MaxInt)
      else if (Empty <> '') or (NoteStart(Line) > 0) or (ItemMark(Line) <> '') or
        Interrupts(Position) then
        Break;
      Text := Text + Empty + #10 + Line;
      Empty := '';
      Behind := Position + Length(LineAt(Position));
    end;
    Position := NextLine(Position);
  end;
  AddChildren(Node, Text, plTop);
  AddBlock(Node, Behind);
end;

function TBlockParser.ReadTable: Boolean;
var
  Position, I, Behind: Integer;
  Line, First: string;
  Titles, Aligns: TStringList;
  Table: TMdNode;
  AreEven: Boolean;

  procedure AddRow(Cells: TStringList; IsHeader: Boolean);
  var
    K: Integer;
    Row, Cell: TMdNode;
  begin
    Row := Table.Add(TMdNode.Create(nkRow));
    for K := 0 to Aligns.Count - 1 do
    begin
      Cell := Row.Add(TMdNode.Create(nkCell));
      if K < Cells.Count then
        Cell.Text := Cells[K];
      Cell.IsHeader := IsHeader;
      if Copy(Aligns[K], 1, 1) = ':' then
        Cell.Align := maLeft;
      if Copy(Aligns[K], Length(Aligns[K]), 1) = ':' then
        if Cell.Align = maLeft then
          Cell.Align := maCenter
        else
          Cell.Align := maRight;
    end;
  end;

begin
  Result := False;
  First := LineAt(FPos);
  Position := NextLine(FPos);
  if (Pos('|', First) = 0) or (Position > Length(S)) then
    Exit;
  Titles := TStringList.Create;
  Aligns := TStringList.Create;
  try
    if not ReadAligns(LineAt(Position), Aligns) then
      Exit;
    ReadCells(First, Titles);
    if Titles.Count <> Aligns.Count then
      Exit;
    Result := True;
    Table := TMdNode.Create(nkTable);
    AddRow(Titles, True);
    First := TrimRight(First);
    AreEven := Length(UTF8Decode(TrimRight(LineAt(Position)))) = Length(UTF8Decode(First));
    Behind := Position + Length(LineAt(Position));
    Position := NextLine(Position);
    while Position <= Length(S) do
    begin
      Line := LineAt(Position);
      I := FPos;
      { A table does not begin in a table. }
      if IsBlank(Line) or (ColumnsOf(Line) > 3) or
        ((Pos('|', Line) = 0) and Interrupts(Position)) or IsQuoteLine(Line) or
        (HeadingLevel(Line) > 0) or (FenceLength(Line) > 0) or (ItemMark(Line) <> '') then
        Break;
      FPos := I;
      ReadCells(Line, Titles);
      AddRow(Titles, False);
      if Length(UTF8Decode(TrimRight(Line))) <> Length(UTF8Decode(First)) then
        AreEven := False;
      Behind := Position + Length(Line);
      Position := NextLine(Position);
    end;
    FVotes.VoteFlag(mhAligned, AreEven);
    AddBlock(Table, SkipBreaks(Behind));
  finally
    Titles.Free;
    Aligns.Free;
  end;
end;

{ How long a formula between $$ is that begins here, or 0 }
function BlockFormula(const S: string; Position: Integer): Integer;
var
  Last: Integer;
begin
  Result := 0;
  if Copy(S, Position, 2) <> '$$' then
    Exit;
  Last := PosEx('$', S, Position + 2);
  if (Last > Position + 2) and (Copy(S, Last, 2) = '$$') then
    Result := Last + 2 - Position;
end;

function TBlockParser.ReadFormula: Boolean;
var
  Size: Integer;
  Node: TMdNode;
begin
  Size := BlockFormula(S, FPos);
  Result := Size > 0;
  if not Result then
    Exit;
  Node := TMdNode.Create(nkMath);
  Node.Text := Trim(Copy(S, FPos + 2, Size - 4));
  AddBlock(Node, FPos + Size);
end;

{ Text, or a heading with a line of = or - below it }
procedure TBlockParser.ReadParagraph;
var
  Position, Behind, Level, At, From: Integer;
  Line: string;
  CanBeHeading: Boolean;
  Node: TMdNode;

  function Underlines(const Line: string): Integer;
  var
    I, First: Integer;
  begin
    Result := 0;
    First := IndentOf(Line) + 1;
    if (First > 4) or (First > Length(Line)) or not (Line[First] in ['=', '-']) then
      Exit;
    I := First;
    while (I <= Length(Line)) and (Line[I] = Line[First]) do
      Inc(I);
    if Trim(Copy(Line, I, MaxInt)) <> '' then
      Exit;
    Result := 1 + Ord(Line[First] = '-');
  end;

begin
  Position := FPos;
  Behind := FPos;
  Level := 0;
  CanBeHeading := True;
  repeat
    Line := LineAt(Position);
    if Position > FPos then
    begin
      if CanBeHeading then
        Level := Underlines(Line);
      if (Level > 0) or Interrupts(Position) then
        Break;
    end;
    { A formula between $$ always is a block. }
    From := Position;
    if Position = FPos then
      Inc(From);
    repeat
      At := PosEx('$$', S, From);
      if (At = 0) or (At >= Position + Length(Line)) then
        At := 0
      else if BlockFormula(S, At) > 0 then
      begin
        Behind := At;
        Break;
      end
      else
        From := At + 1;
    until At = 0;
    if At > 0 then
      Break;
    if (ItemMark(Line) <> '') or (ColumnsOf(Line) > 3) then
      CanBeHeading := False;
    Behind := Position + Length(Line);
    Position := NextLine(Position);
  until Position > Length(S);
  if Level > 0 then
  begin
    Node := TMdNode.Create(nkHeading);
    Node.Level := Level;
    Node.Text := Trim(Copy(S, FPos, Behind - FPos));
    FVotes.VoteFlag(mhUnderline, True);
    AddBlock(Node, SkipBreaks(Position + Length(Line)));
    Exit;
  end;
  Node := TMdNode.Create(nkParagraph);
  Node.Text := Copy(S, FPos, Behind - FPos);
  AddBlock(Node, Behind);
end;

{ Empty lines at the end of a block become a part of their own. }
procedure TBlockParser.SplitBreaks;
var
  I, Last, Behind: Integer;
  Token: TMdToken;
begin
  for I := FTokens.Count - 1 downto 0 do
  begin
    Token := TMdToken(FTokens[I]);
    if (Token.Kind = tkSpace) or
      ((I < FTokens.Count - 1) and (TMdToken(FTokens[I + 1]).Kind = tkSpace)) then
      Continue;
    Last := Length(Token.Raw);
    Behind := 0;
    while (Last > 0) and (Token.Raw[Last] in [' ', #9, #10]) do
    begin
      if Token.Raw[Last] = #10 then
        Inc(Behind);
      Dec(Last);
    end;
    if Behind < 2 then
      Continue;
    while Token.Raw[Last + 1] <> #10 do
      Inc(Last);
    FTokens.Insert(I + 1, TMdToken.Create(tkSpace, Copy(Token.Raw, Last + 1, MaxInt)));
    SetLength(Token.Raw, Last);
  end;
end;

procedure TBlockParser.Parse;
var
  First, I: Integer;
  Outer: TMdVotes;
begin
  Outer := FVotes;
  while FPos <= Length(S) do
  begin
    First := FTokens.Count;
    FVotes := TMdVotes.Create;
    try
      if not (ReadSpace or ReadFormula or ReadFootnote or ReadTable or ReadIndentedCode or
        ReadFence or ReadHeading or ReadRule or ReadQuote or ReadList or ReadHtml or
        ReadDefinition) then
        ReadParagraph;
      for I := First to FTokens.Count - 1 do
        TMdToken(FTokens[I]).Votes.AddVotes(FVotes);
      if Outer <> nil then
        Outer.AddVotes(FVotes);
    finally
      FVotes.Free;
      FVotes := Outer;
    end;
  end;
  SplitBreaks;
end;

{ Reads the lines of text, when all addresses are known }
procedure FillSpans(Node: TMdNode; References: TMdReferences; Votes: TMdVotes);
var
  I: Integer;
begin
  if Node.Kind in SpanKinds then
  begin
    if (Node.Kind = nkParagraph) and ((Node.Text = '&nbsp;') or (Node.Text = #$C2#$A0)) then
      Node.Text := '';
    Node.Spans := ParseSpans(Node.Text, References, Votes);
    Node.Text := '';
  end;
  for I := 0 to Node.Count - 1 do
    FillSpans(Node[I], References, Votes);
end;

function ParseBlocks(const Text: string): TObjectList;
var
  Parser: TBlockParser;
  References: TMdReferences;
  I, J: Integer;
  Token: TMdToken;
begin
  Result := TObjectList.Create(True);
  References := TMdReferences.Create;
  Parser := TBlockParser.Create(Text, plTop, Result, References, nil);
  try
    Parser.Parse;
    for I := 0 to Result.Count - 1 do
    begin
      Token := TMdToken(Result[I]);
      for J := 0 to Token.Nodes.Count - 1 do
        FillSpans(TMdNode(Token.Nodes[J]), References, Token.Votes);
    end;
  finally
    Parser.Free;
    References.Free;
  end;
end;

function ParseMarkdown(const Text: string): TMdNode;
var
  Parser: TBlockParser;
  References: TMdReferences;
  Votes: TMdVotes;
begin
  Result := TMdNode.Create(nkDocument);
  References := TMdReferences.Create;
  Votes := TMdVotes.Create;
  Parser := TBlockParser.Create(Text, plTop, nil, References, Votes);
  try
    Parser.AddChildren(Result, Text, plTop);
    FillSpans(Result, References, Votes);
  finally
    Parser.Free;
    Votes.Free;
    References.Free;
  end;
end;

end.
