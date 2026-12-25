{ Writes blocks as Markdown, with the habits of the author, and keeps a whole file. A block that was
  not changed is written as the file had it, to the byte. }
unit Office.Markdown.Writer;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, Math, SysUtils, StrUtils, Office.Markdown.Types, Office.Markdown.Style,
  Office.Markdown.Inline, Office.Markdown.Blocks;

{ Some blocks after each other. Habits that are not known are the standard ones. }
function WriteNodes(const Nodes: array of TMdNode; const Habits: TMdHabits): string;
function WriteNode(Node: TMdNode): string;
function WriteSpans(const Spans: TMdSpans): string;

type
  { What belongs to the file but not to its text: the block of properties at the top, how lines
    end, and the mark at the beginning }
  TMdEnvelope = record
    Properties, Body: string;
    HasCrLf, EndsWithBreak, HasBom: Boolean;
  end;

  TMdFile = class
  private
    FEnvelope: TMdEnvelope;
    FKeys: TStringList;
    FRaw: string;
    FRoot: TMdNode;
    FHabits: TMdHabits;
    { The parts of the file, as they were read }
    FUnits: TObjectList;
    procedure ReadUnits;
    function WriteBody: string;
  public
    constructor Create;
    destructor Destroy; override;
    { The text of a file, in UTF-8 }
    procedure Load(const Text: string);
    function Save: string;
    property Root: TMdNode read FRoot;
    { The YAML at the top with its lines of ---, or '' }
    property Properties: string read FEnvelope.Properties write FEnvelope.Properties;
  end;

function SplitEnvelope(const Text: string): TMdEnvelope;
function JoinEnvelope(const Envelope: TMdEnvelope; const Body: string): string;

implementation

type
  TNodeArray = array of TMdNode;

  TWriter = class
  private
    FHabits: TMdHabits;
    { A line break and a bar have to be written in another way in a table. }
    FInTable: Boolean;
    { The text of a heading stays on one line. }
    FInLine: Boolean;
    function Escaped(const Text: string): string;
    function CodeOf(const Text: string): string;
    function ImageOf(const Span: TMdSpan): string;
    function ThingOf(const Span: TMdSpan): string;
    function Spans(const Source: TMdSpans): string;
    function Paragraph(Node, Previous: TMdNode): string;
    function Heading(Node: TMdNode): string;
    function Quote(Node: TMdNode): string;
    function List(Node: TMdNode): string;
    function Item(Node: TMdNode; const Prefix: string; Loose: Boolean; Column: Integer): string;
    function Table(Node: TMdNode): string;
    function Code(Node: TMdNode): string;
    function Block(Node, Previous: TMdNode): string;
  end;

function Repeated(const Text: string; Count: Integer): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Count do
    Result := Result + Text;
end;

function Lines(const Text: string): TStringArray;
begin
  Result := Text.Split([#10]);
  if Length(Result) = 0 then
  begin
    SetLength(Result, 1);
    Result[0] := '';
  end;
end;

{ How many units of UTF-16 a text has, which is what the original counts }
function WidthOf(const Text: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to Length(Text) do
    if Ord(Text[I]) and $C0 <> $80 then
      Inc(Result, 1 + Ord(Ord(Text[I]) >= $F0));
end;

{ The longest run of a sign }
function LongestRun(const Text: string; Sign: Char): Integer;
var
  I, Run: Integer;
begin
  Result := 0;
  Run := 0;
  for I := 1 to Length(Text) do
    if Text[I] = Sign then
    begin
      Inc(Run);
      Result := Max(Result, Run);
    end
    else
      Run := 0;
end;

{ Text }

{ [ and ] are only a risk where they would make a link, a box or an address. }
function AreBracketsRisky(const Text: string): Boolean;
var
  Start: string;
  Last: Integer;
begin
  { A link, or the name of a note }
  Result := (Pos('](', Text) > 0) or ((Pos('[^', Text) > 0) and (Pos(']', Text) > 0)) or
    ((Pos('[[', Text) > 0) and (PosEx(']]', Text, Pos('[[', Text)) > Pos('[[', Text) + 2));
  if Result then
    Exit;
  Start := TrimLeft(Text);
  if Copy(Start, 1, 1) <> '[' then
    Exit;
  if (Copy(Start, 3, 1) = ']') and (Start[2] in [' ', 'x', 'X']) then
    Exit(True);
  Last := Pos(']', Start);
  Result := (Last > 2) and (Copy(Start, Last + 1, 1) = ':');
end;

function TWriter.Escaped(const Text: string): string;
var
  I: Integer;
  Risky, Formula: Boolean;
begin
  Result := '';
  Risky := AreBracketsRisky(Text);
  Formula := HasFormula(Text);
  for I := 1 to Length(Text) do
    case Text[I] of
      '&': Result := Result + '&amp;';
      '<': Result := Result + '&lt;';
      '>': Result := Result + '&gt;';
      '\', '`', '*', '_', '~': Result := Result + '\' + Text[I];
      '[', ']':
        if Risky then
          Result := Result + '\' + Text[I]
        else
          Result := Result + Text[I];
      '$':
        if Formula then
          Result := Result + '\$'
        else
          Result := Result + '$';
      '|':
        if FInTable then
          Result := Result + '\|'
        else
          Result := Result + '|';
    else
      Result := Result + Text[I];
    end;
  Result := StringReplace(Result, #$C2#$A0, '&nbsp;', [rfReplaceAll]);
end;

function TWriter.CodeOf(const Text: string): string;
var
  Fence, Space: string;
  I, Run: Integer;
begin
  Run := LongestRun(Text, '`');
  if Run > 0 then
    Inc(Run)
  else
    Run := 1;
  Fence := StringOfChar('`', Run);
  Space := '';
  I := Length(Text);
  if (I > 0) and ((Text[1] = '`') or (Text[I] = '`') or
    ((I > 1) and (Text[1] = ' ') and (Text[I] = ' ') and (Trim(Text) <> ''))) then
    Space := ' ';
  Result := Fence + Space + Text + Space + Fence;
  if FInTable then
  begin
    Result := StringReplace(Result, '\|', '|', [rfReplaceAll]);
    Result := StringReplace(Result, '|', '\|', [rfReplaceAll]);
  end;
end;

function AttributeText(const Text: string): string;
begin
  Result := StringReplace(Text, '&', '&amp;', [rfReplaceAll]);
  Result := StringReplace(Result, '"', '&quot;', [rfReplaceAll]);
  Result := StringReplace(Result, '<', '&lt;', [rfReplaceAll]);
  Result := StringReplace(Result, '>', '&gt;', [rfReplaceAll]);
end;

function WithSlashes(const Text: string; Signs: TSysCharSet): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Text) do
  begin
    if Text[I] in Signs then
      Result := Result + '\';
    Result := Result + Text[I];
  end;
end;

function TWriter.ImageOf(const Span: TMdSpan): string;
var
  I: Integer;
  Address: string;

  procedure Add(const Name, Value: string);
  begin
    if Value <> '' then
      Result := Result + ' ' + Name + '="' + AttributeText(Value) + '"';
  end;

begin
  { Markdown has no size for a picture. }
  if (Span.Width <> '') or (Span.Height <> '') then
  begin
    Result := '<img src="' + AttributeText(Span.Source) + '"';
    Add('alt', Span.Text);
    Add('title', Span.Title);
    Add('width', Span.Width);
    Add('height', Span.Height);
    Exit(Result + ' />');
  end;
  Address := Span.Source;
  for I := 1 to Length(Span.Source) do
    if Span.Source[I] in [#0..' ', '(', ')', '<', '>', '\', '"'] then
    begin
      Address := '<' + WithSlashes(Span.Source, ['\', '<', '>']) + '>';
      Break;
    end;
  Result := '![' + WithSlashes(Span.Text, ['\', '[', ']']) + '](' + Address;
  if Span.Title <> '' then
    Result := Result + ' "' + WithSlashes(Span.Title, ['\', '"']) + '"';
  Result := Result + ')';
end;

{ The end of a link }
function LinkEnd(const Span: TMdSpan): string;
begin
  Result := '](' + Span.Link;
  if Span.LinkTitle <> '' then
    Result := Result + ' "' + Span.LinkTitle + '"';
  Result := Result + ')';
end;

function TWriter.ThingOf(const Span: TMdSpan): string;
begin
  case Span.Kind of
    skBreak:
      if FInTable then
        Result := '<br>'
      else if FHabits[mhBreak] = 'backslash' then
        Result := '\'#10
      else if FHabits[mhBreak] = 'html' then
        Result := '<br>'#10
      else
        Result := '  '#10;
    skImage:
      begin
        Result := ImageOf(Span);
        if Span.IsLink then
          Result := '[' + Result + LinkEnd(Span);
      end;
    skMath: Result := '$' + Span.Text + '$';
    skFootnote: Result := '[^' + Span.Text + ']';
  else
    Result := Span.Text;
  end;
end;

type
  { What can be around a text, from the outside to the inside. Code is not among them, because its
    signs depend on the text. }
  TWrap = (wrLink, wrStrike, wrBold, wrItalic, wrHighlight, wrRedact, wrWiki);
  TWraps = set of TWrap;

const
  WrapMarks: array[wrStrike..wrWiki] of TMdMark = (mmStrike, mmBold, mmItalic, mmHighlight,
    mmRedact, mmWiki);

function WrapsOf(const Span: TMdSpan): TWraps;
var
  Wrap: TWrap;
begin
  Result := [];
  if Span.Kind <> skText then
    Exit;
  if Span.IsLink then
    Include(Result, wrLink);
  for Wrap := wrStrike to wrWiki do
    if WrapMarks[Wrap] in Span.Marks then
      Include(Result, Wrap);
end;

{ Writes the text of a line with the signs around it. Where the marks of two neighbours cross each
  other, the inner ones are closed and opened again. }
function TWriter.Spans(const Source: TMdSpans): string;
var
  { The marks that are open, the outermost first }
  Open: array of TWrap;
  OpenSpans: array[TWrap] of TMdSpan;
  { Opened again as HTML, because Markdown cannot begin a mark in the middle of a word }
  ReopenHtml, IsHtml: TWraps;

  function IsOpen(Wrap: TWrap): Boolean;
  var
    I: Integer;
  begin
    for I := 0 to High(Open) do
      if Open[I] = Wrap then
        Exit(True);
    Result := False;
  end;

  procedure Remove(Wrap: TWrap);
  var
    I, J: Integer;
  begin
    for I := High(Open) downto 0 do
      if Open[I] = Wrap then
      begin
        for J := I to High(Open) - 1 do
          Open[J] := Open[J + 1];
        SetLength(Open, Length(Open) - 1);
      end;
    Exclude(IsHtml, Wrap);
  end;

  function SameWrap(Wrap: TWrap; const A, B: TMdSpan): Boolean;
  begin
    case Wrap of
      wrLink: Result := SameLink(A, B);
      wrRedact: Result := A.Reason = B.Reason;
    else
      Result := True;
    end;
  end;

  function Continues(Wrap: TWrap; const Span: TMdSpan; Next: Integer): Boolean;
  begin
    Result := (Next <= High(Source)) and ((Wrap in WrapsOf(Source[Next])) or
      ((Wrap = wrLink) and Source[Next].IsLink and (Source[Next].Kind = skImage))) and
      SameWrap(Wrap, Span, Source[Next]);
  end;

  function Signs(Wrap: TWrap; const Span: TMdSpan; IsEnd: Boolean): string;
  begin
    if Wrap in IsHtml then
    begin
      Result := 'em>';
      if Wrap = wrBold then
        Result := 'strong>';
      if IsEnd then
        Exit('</' + Result);
      Exit('<' + Result);
    end;
    case Wrap of
      wrLink:
        if IsEnd then
          Result := LinkEnd(Span)
        else
          Result := '[';
      wrStrike: Result := '~~';
      wrBold: Result := FHabits[mhBold];
      wrItalic: Result := FHabits[mhItalic];
      wrHighlight: Result := '==';
      wrRedact:
        if IsEnd then
          Result := '</span>'
        else
          Result := '<span class="redact-span" data-redaction="" data-label="' +
            StringReplace(Span.Reason, '"', '&quot;', [rfReplaceAll]) + '">';
    else
      Result := '';
    end;
  end;

  procedure SplitEnd(var Text, Space: string);
  var
    Last: Integer;
  begin
    Last := Length(Text);
    while (Last > 0) and (Text[Last] in [' ', #9, #10]) do
      Dec(Last);
    Space := Copy(Text, Last + 1, MaxInt) + Space;
    SetLength(Text, Last);
  end;

var
  I, J, First: Integer;
  Span: TMdSpan;
  Text, Before, After: string;
  Wanted, Opening, Closing: TWraps;
  Order: array of TWrap;
  Wrap: TWrap;
  Crossed: Boolean;

  procedure AddOrder(Wrap: TWrap);
  begin
    SetLength(Order, Length(Order) + 1);
    Order[High(Order)] := Wrap;
  end;

  procedure FindChanges;
  var
    W: TWrap;
  begin
    Opening := [];
    Closing := [];
    for W := Low(TWrap) to High(TWrap) do
      if W in Wanted then
      begin
        if not IsOpen(W) or not SameWrap(W, OpenSpans[W], Span) then
          Include(Opening, W);
        if not Continues(W, Span, I + 1) then
          Include(Closing, W);
      end;
  end;

begin
  Result := '';
  Open := nil;
  ReopenHtml := [];
  IsHtml := [];
  for I := 0 to High(Source) do
  begin
    Span := Source[I];
    if Span.Kind <> skText then
    begin
      { Nothing goes on over a thing. }
      for J := High(Open) downto 0 do
        Result := Result + Signs(Open[J], OpenSpans[Open[J]], True);
      Open := nil;
      IsHtml := [];
      { A line break is only seen between two texts, and in one line it has to be a tag. }
      if (Span.Kind = skBreak) and (FInLine or (I = 0) or (I = High(Source)) or
        (Source[I - 1].Kind = skBreak)) then
        Result := Result + '<br>'
      else
        Result := Result + ThingOf(Span);
      Continue;
    end;
    if mmCode in Span.Marks then
      Text := CodeOf(Span.Text)
    else if mmWiki in Span.Marks then
      Text := Span.Text
    else
      Text := Escaped(Span.Text);
    Wanted := WrapsOf(Span);
    FindChanges;
    { Marks around nothing but spaces are left out. }
    if Trim(Text) = '' then
    begin
      for Wrap := Low(TWrap) to High(TWrap) do
        if (Wrap in Closing) and not IsOpen(Wrap) then
          Exclude(Wanted, Wrap);
      FindChanges;
    end;
    Before := '';
    After := '';
    Crossed := False;
    for J := 0 to High(Open) do
      if (Open[J] in Closing) and (Opening <> []) then
        Crossed := True;
    { Signs touch the words: "**text** ", not "**text **". }
    if (Closing <> []) or Crossed then
      SplitEnd(Text, After);
    if Opening <> [] then
    begin
      First := 1;
      while (First <= Length(Text)) and (Text[First] in [' ', #9, #10]) do
        Inc(First);
      Before := Copy(Text, 1, First - 1);
      System.Delete(Text, 1, First - 1);
    end;
    { The first to open is the outermost: what goes on, and of these the links. }
    Order := nil;
    for Wrap := Low(TWrap) to High(TWrap) do
      if (Wrap in Opening) and not (Wrap in Closing) then
        AddOrder(Wrap);
    for Wrap := Low(TWrap) to High(TWrap) do
      if (Wrap in Opening) and (Wrap in Closing) then
        AddOrder(Wrap);
    First := Length(Open);
    Result := Result + Before;
    for J := 0 to High(Order) do
    begin
      if (Order[J] in ReopenHtml) and (Order[J] in [wrBold, wrItalic]) then
        Include(IsHtml, Order[J]);
      Exclude(ReopenHtml, Order[J]);
      Result := Result + Signs(Order[J], Span, False);
      OpenSpans[Order[J]] := Span;
      SetLength(Open, Length(Open) + 1);
      Open[High(Open)] := Order[J];
    end;
    Result := Result + Text;
    { From the inside to the outside. What was opened inside of a mark that ends here has to end
      with it, and goes on after it. }
    for J := High(Open) downto 0 do
    begin
      Wrap := Open[J];
      if (Wrap in Closing) or (Crossed and (J >= First)) then
      begin
        Result := Result + Signs(Wrap, OpenSpans[Wrap], True);
        if not (Wrap in Closing) then
          Include(ReopenHtml, Wrap);
        Remove(Wrap);
      end;
    end;
    Result := Result + After;
  end;
end;

{ Blocks }

{ Whether a line would begin another block. The text already has its other signs escaped. }
function EscapedStart(const Line: string; IsFirst: Boolean): string;
var
  I, First: Integer;
  Rest: string;

  function IsEndAt(Position: Integer): Boolean;
  begin
    Result := (Position > Length(Rest)) or (Rest[Position] in [' ', #9]);
  end;

  function OnlyHas(Signs: TSysCharSet): Boolean;
  var
    J: Integer;
  begin
    Result := Rest <> '';
    for J := 1 to Length(Rest) do
      if not (Rest[J] in Signs) then
        Result := False;
  end;

begin
  Result := Line;
  First := 1;
  while (First <= Length(Line)) and (Line[First] in [' ', #9]) do
    Inc(First);
  Rest := Copy(Line, First, MaxInt);
  if Rest = '' then
    Exit;
  { The line below the titles of a table }
  if not IsFirst and (Pos('|', Rest) > 0) and (Pos('-', Rest) > 0) and
    OnlyHas(['|', ':', '-', ' ', #9]) then
    Exit(Copy(Line, 1, First - 1) + '\' + Rest);
  if First > 4 then
    Exit;
  Rest := TrimRight(Rest);
  if not IsFirst and (OnlyHas(['-']) or OnlyHas(['='])) then
    Exit(Copy(Line, 1, First - 1) + '\' + Copy(Line, First, MaxInt));
  Rest := Copy(Line, First, MaxInt);
  { A tag alone with a break after it would begin HTML. }
  if IsFirst and (Rest[1] = '<') and (Length(Rest) - Length(TrimRight(Rest)) > 1) and
    (MatchTag(Rest, 1) = Length(TrimRight(Rest))) then
    Exit(TrimRight(Line) + ' \');
  I := 1;
  while (I <= Length(Rest)) and (I < 10) and (Rest[I] in ['0'..'9']) do
    Inc(I);
  if (I > 1) and (I <= Length(Rest)) and (Rest[I] in ['.', ')']) and IsEndAt(I + 1) then
    Exit(Copy(Line, 1, First + I - 2) + '\' + Copy(Rest, I, MaxInt));
  if Copy(Rest, 1, 4) = '&gt;' then
    Exit(Copy(Line, 1, First - 1) + '\>' + Copy(Rest, 5, MaxInt));
  I := 1;
  while (I <= Length(Rest)) and (Rest[I] = '#') do
    Inc(I);
  if ((I > 1) and (I < 8) and IsEndAt(I)) or ((Rest[1] in ['-', '+', '*']) and IsEndAt(2)) or
    ((Copy(Rest, 1, 3) = '---') and (Trim(StringReplace(Rest, '-', '', [rfReplaceAll])) = ''))
  then
    Result := Copy(Line, 1, First - 1) + '\' + Rest;
end;

function TWriter.Paragraph(Node, Previous: TMdNode): string;
var
  Parts: TStringArray;
  I: Integer;
begin
  if Length(Node.Spans) = 0 then
  begin
    { Two empty paragraphs after each other need something to be seen. }
    if (Previous <> nil) and (Previous.Kind = nkParagraph) and (Length(Previous.Spans) = 0) then
      Exit('&nbsp;');
    Exit('');
  end;
  Parts := Lines(Spans(Node.Spans));
  for I := 0 to High(Parts) do
    Parts[I] := EscapedStart(Parts[I], I = 0);
  Result := string.Join(#10, Parts);
end;

{ Only simple lines can be a heading with a line below it. }
function CanUnderline(const Text: string): Boolean;
var
  Part, Rest: string;
  First: Integer;
begin
  Result := Trim(Text) <> '';
  for Part in Lines(Text) do
  begin
    Rest := TrimLeft(Part);
    First := Length(Part) - Length(Rest);
    if (Rest = '') or (First > 3) or (Rest[1] in ['>', '#']) or (EscapedStart(Part, False) <> Part)
      or StartsStr('```', Rest) or StartsStr('~~~', Rest) then
      Exit(False);
    Rest := StringReplace(Rest, ' ', '', [rfReplaceAll]);
    if (Length(Rest) > 2) and (Rest[1] in ['-', '*', '_']) and
      (StringReplace(Rest, Rest[1], '', [rfReplaceAll]) = '') then
      Exit(False);
  end;
end;

function TWriter.Heading(Node: TMdNode): string;
var
  Part: string;
  Width: Integer;
begin
  if Length(Node.Spans) = 0 then
    Exit(StringOfChar('#', Node.Level));
  if (FHabits[mhUnderline] = '1') and (Node.Level < 3) then
    Result := Spans(Node.Spans)
  else
    Result := '';
  if CanUnderline(Result) then
  begin
    Width := 3;
    for Part in Lines(Result) do
      Width := Max(Width, WidthOf(Part));
    if Node.Level = 1 then
      Exit(Result + #10 + StringOfChar('=', Width));
    Exit(Result + #10 + StringOfChar('-', Width));
  end;
  FInLine := True;
  Result := StringReplace(Spans(Node.Spans), #10, ' ', [rfReplaceAll]);
  FInLine := False;
  Result := StringOfChar('#', Node.Level) + ' ' + Result;
end;

function TWriter.Quote(Node: TMdNode): string;
var
  I, J: Integer;
  Parts: TStringArray;
  Previous: TMdNode;
begin
  Result := '';
  Previous := nil;
  for I := 0 to Node.Count - 1 do
  begin
    Parts := Lines(Block(Node[I], Previous));
    for J := 0 to High(Parts) do
      if Trim(Parts[J]) = '' then
        Parts[J] := '>'
      else
        Parts[J] := '> ' + Parts[J];
    if I > 0 then
      Result := Result + #10'>'#10;
    Result := Result + string.Join(#10, Parts);
    Previous := Node[I];
  end;
end;

{ Its other lines stand below its text. }
function TWriter.Item(Node: TMdNode; const Prefix: string; Loose: Boolean;
  Column: Integer): string;
var
  I: Integer;
  Previous: TMdNode;

  function Indented(const Text: string; First: Integer): string;
  var
    Parts: TStringArray;
    J: Integer;
  begin
    Parts := Lines(Text);
    for J := First to High(Parts) do
      if Parts[J] <> '' then
        Parts[J] := StringOfChar(' ', Column) + Parts[J];
    Result := string.Join(#10, Parts);
  end;

begin
  Result := Prefix;
  Previous := nil;
  for I := 0 to Node.Count - 1 do
  begin
    if I = 0 then
      Result := Result + Indented(Block(Node[I], nil), 1)
    else
    begin
      Result := Result + #10;
      if Loose or not (Node[I].Kind in ListKinds + [nkCode, nkHeading, nkRule, nkQuote]) then
        Result := Result + #10;
      Result := Result + Indented(Block(Node[I], Previous), 0);
    end;
    Previous := Node[I];
  end;
end;

function TWriter.List(Node: TMdNode): string;
var
  I, Number: Integer;
  Prefix: string;
begin
  Result := '';
  for I := 0 to Node.Count - 1 do
  begin
    Prefix := FHabits[mhBullet] + ' ';
    if Node.Kind = nkNumbers then
    begin
      Number := Node.Start;
      if FHabits[mhRepeat] <> '1' then
        Inc(Number, I);
      Prefix := IntToStr(Number) + FHabits[mhDelimiter] + ' ';
    end;
    if I > 0 then
    begin
      Result := Result + #10;
      if Node.Loose then
        Result := Result + #10;
    end;
    if Node.Kind <> nkTasks then
      Result := Result + Item(Node[I], Prefix, Node.Loose, Length(Prefix))
    else if Node[I].Checked then
      Result := Result + Item(Node[I], Prefix + '[x] ', Node.Loose, 2)
    else
      Result := Result + Item(Node[I], Prefix + '[ ] ', Node.Loose, 2);
  end;
end;

function TWriter.Table(Node: TMdNode): string;
var
  Cells: array of array of string;
  Widths: array of Integer;
  Aligns: array of TMdAlign;
  Row, Column, Columns: Integer;
  HasTitles, IsEven: Boolean;

  { On one line, and with one space in place of many }
  function CellText(Cell: TMdNode): string;
  var
    Text: string;
    I: Integer;
  begin
    Text := Spans(Cell.Spans);
    Text := StringReplace(Text, #9, ' ', [rfReplaceAll]);
    Result := '';
    for I := 1 to Length(Text) do
      if Text[I] = #10 then
        Result := TrimRight(Result) + '<br>'
      else if (Text[I] = ' ') and ((Result = '') or EndsStr(' ', Result) or
        ((I > 1) and EndsStr('<br>', Result) and (Pos(#10, Copy(Text, 1, I - 1)) > 0) and
        (TrimRight(Copy(Text, 1, I - 1)) <> Copy(Text, 1, I - 1)))) then
        Continue
      else
        Result := Result + Text[I];
    Result := TrimRight(Result);
  end;

  procedure AddLine(const Texts: array of string);
  var
    I: Integer;
    Text: string;
  begin
    if Result <> '' then
      Result := Result + #10;
    Result := Result + '|';
    for I := 0 to Columns - 1 do
    begin
      Text := '';
      if I <= High(Texts) then
        Text := Texts[I];
      Result := Result + ' ' + Text;
      if IsEven then
        Result := Result + StringOfChar(' ', Max(0, Widths[I] - WidthOf(Text)));
      if IsEven or (Text <> '') then
        Result := Result + ' ';
      Result := Result + '|';
    end;
  end;

var
  Titles, Dashes: array of string;
begin
  Result := '';
  FInTable := True;
  try
    IsEven := FHabits[mhAligned] <> '0';
    Columns := 0;
    SetLength(Cells, Node.Count);
    for Row := 0 to Node.Count - 1 do
    begin
      Columns := Max(Columns, Node[Row].Count);
      SetLength(Cells[Row], Node[Row].Count);
      for Column := 0 to Node[Row].Count - 1 do
        Cells[Row][Column] := CellText(Node[Row][Column]);
    end;
    if Columns = 0 then
      Exit;
    SetLength(Widths, Columns);
    SetLength(Aligns, Columns);
    for Column := 0 to Columns - 1 do
    begin
      Widths[Column] := 3;
      Aligns[Column] := maNone;
      for Row := 0 to High(Cells) do
        if Column <= High(Cells[Row]) then
        begin
          Widths[Column] := Max(Widths[Column], WidthOf(Cells[Row][Column]));
          if Aligns[Column] = maNone then
            Aligns[Column] := Node[Row][Column].Align;
        end;
    end;
    HasTitles := False;
    for Column := 0 to Node[0].Count - 1 do
      if Node[0][Column].IsHeader then
        HasTitles := True;
    Titles := nil;
    if HasTitles then
      Titles := Cells[0];
    AddLine(Titles);
    SetLength(Dashes, Columns);
    for Column := 0 to Columns - 1 do
    begin
      Dashes[Column] := '---';
      if IsEven then
        Dashes[Column] := StringOfChar('-', Widths[Column]);
      if Aligns[Column] in [maLeft, maCenter] then
        Dashes[Column] := ':' + Dashes[Column];
      if Aligns[Column] in [maRight, maCenter] then
        Dashes[Column] := Dashes[Column] + ':';
    end;
    AddLine(Dashes);
    for Row := Ord(HasTitles) to High(Cells) do
      AddLine(Cells[Row]);
  finally
    FInTable := False;
  end;
end;

function TWriter.Code(Node: TMdNode): string;
var
  Fence: string;
begin
  Fence := StringOfChar(FHabits[mhFence][1], Max(3, LongestRun(Node.Text, FHabits[mhFence][1]) + 1));
  Result := Fence + Node.Name + #10 + Node.Text + #10 + Fence;
end;

function TWriter.Block(Node, Previous: TMdNode): string;
begin
  case Node.Kind of
    nkParagraph: Result := Paragraph(Node, Previous);
    nkHeading: Result := Heading(Node);
    nkQuote: Result := Quote(Node);
    nkBullets, nkNumbers, nkTasks: Result := List(Node);
    nkCode: Result := Code(Node);
    nkRule: Result := FHabits[mhRule];
    nkTable: Result := Table(Node);
    nkFootnote: Result := Item(Node, '[^' + Node.Name + ']: ', True, 4);
    nkMath: Result := '$$'#10 + Node.Text + #10'$$';
    nkHtml: Result := Node.Text;
  else
    Result := '';
  end;
end;

function WriteNodes(const Nodes: array of TMdNode; const Habits: TMdHabits): string;
var
  Writer: TWriter;
  I: Integer;
  Previous: TMdNode;
begin
  Result := '';
  Writer := TWriter.Create;
  try
    Writer.FHabits := JoinHabits(Habits, StandardHabits);
    Previous := nil;
    for I := 0 to High(Nodes) do
    begin
      if I > 0 then
        Result := Result + #10#10;
      { Items with and without boxes are one list in the file. }
      if (Previous <> nil) and (Previous.Kind in [nkBullets, nkTasks]) and not Previous.Loose and
        (Nodes[I].Kind in [nkBullets, nkTasks] - [Previous.Kind]) then
        SetLength(Result, Length(Result) - 1);
      Result := Result + Writer.Block(Nodes[I], Previous);
      Previous := Nodes[I];
    end;
  finally
    Writer.Free;
  end;
  if Trim(StringReplace(Result, '&nbsp;', '', [rfReplaceAll])) = '' then
    Result := '';
end;

function WriteNode(Node: TMdNode): string;
var
  Children: TNodeArray;
  I: Integer;
begin
  if Node.Kind <> nkDocument then
    Exit(WriteNodes([Node], StandardHabits));
  SetLength(Children, Node.Count);
  for I := 0 to Node.Count - 1 do
    Children[I] := Node[I];
  Result := WriteNodes(Children, StandardHabits);
end;

function WriteSpans(const Spans: TMdSpans): string;
var
  Writer: TWriter;
begin
  Writer := TWriter.Create;
  try
    Writer.FHabits := StandardHabits;
    Result := Writer.Spans(Spans);
  finally
    Writer.Free;
  end;
end;

{ The envelope }

const
  Bom = #$EF#$BB#$BF;

function SplitEnvelope(const Text: string): TMdEnvelope;
var
  First, Last: Integer;
begin
  Result.HasBom := StartsStr(Bom, Text);
  Result.Body := Text;
  if Result.HasBom then
    System.Delete(Result.Body, 1, Length(Bom));
  Result.HasCrLf := Pos(#13#10, Result.Body) > 0;
  Result.Body := StringReplace(Result.Body, #13#10, #10, [rfReplaceAll]);
  Result.EndsWithBreak := (Result.Body = '') or EndsStr(#10, Result.Body);
  Result.Properties := '';
  if not StartsStr('---'#10, Result.Body) then
    Exit;
  First := 3;
  repeat
    Last := PosEx(#10'---', Result.Body, First + 1);
    if Last = 0 then
      Exit;
    First := Last;
    Inc(Last, 4);
    if (Last > Length(Result.Body)) or (Result.Body[Last] = #10) then
    begin
      while (Last <= Length(Result.Body)) and (Result.Body[Last] = #10) do
        Inc(Last);
      Result.Properties := Copy(Result.Body, 1, Last - 1);
      System.Delete(Result.Body, 1, Last - 1);
      Exit;
    end;
  until False;
end;

function JoinEnvelope(const Envelope: TMdEnvelope; const Body: string): string;
begin
  Result := Envelope.Properties + Body;
  if Envelope.EndsWithBreak then
  begin
    if (Result <> '') and not EndsStr(#10, Result) then
      Result := Result + #10;
  end
  else
    while EndsStr(#10, Result) do
      SetLength(Result, Length(Result) - 1);
  if Envelope.HasCrLf then
    Result := StringReplace(Result, #10, #13#10, [rfReplaceAll]);
  if Envelope.HasBom then
    Result := Bom + Result;
end;

{ TMdFile }

type
  { A part of the file with the blocks that it became }
  TMdUnit = class
  public
    Core: string;
    { Empty lines and addresses up to the next part }
    Glue: string;
    { Empty lines that became empty paragraphs }
    IsSpace: Boolean;
    First, Count: Integer;
    Habits: TMdHabits;
  end;

constructor TMdFile.Create;
begin
  inherited Create;
  FKeys := TStringList.Create;
  FUnits := TObjectList.Create(True);
  Load('');
end;

destructor TMdFile.Destroy;
begin
  FRoot.Free;
  FUnits.Free;
  FKeys.Free;
  inherited Destroy;
end;

procedure TMdFile.Load(const Text: string);
begin
  FRaw := Text;
  FEnvelope := SplitEnvelope(Text);
  FreeAndNil(FRoot);
  FRoot := TMdNode.Create(nkDocument);
  FUnits.Clear;
  FKeys.Clear;
  ReadUnits;
  if FRoot.Count = 0 then
    FRoot.Add(TMdNode.Create(nkParagraph));
end;

procedure TMdFile.ReadUnits;
var
  Tokens: TObjectList;
  Votes: TMdVotes;
  I, J, LastBlock, Count: Integer;
  Token: TMdToken;
  Part: TMdUnit;
begin
  Tokens := ParseBlocks(FEnvelope.Body);
  Votes := TMdVotes.Create;
  try
    LastBlock := -1;
    for I := 0 to Tokens.Count - 1 do
    begin
      if TMdToken(Tokens[I]).Kind <> tkSpace then
        LastBlock := I;
      Votes.AddVotes(TMdToken(Tokens[I]).Votes);
    end;
    FHabits := Votes.Habits;
    { What stands before the first block }
    Part := TMdUnit.Create;
    FUnits.Add(Part);
    for I := 0 to Tokens.Count - 1 do
    begin
      Token := TMdToken(Tokens[I]);
      Count := Token.Nodes.Count;
      if Token.Kind = tkSpace then
      begin
        J := 1;
        repeat
          J := PosEx(#10#10, Token.Raw, J);
          if J = 0 then
            Break;
          Inc(Count);
          Inc(J, 2);
        until False;
        if (I > 0) and (I < LastBlock) and (Count > 0) then
          Dec(Count);
        for J := 1 to Count do
          Token.Nodes.Add(TMdNode.Create(nkParagraph));
      end;
      if Count = 0 then
      begin
        Part.Glue := Part.Glue + Token.Raw;
        Continue;
      end;
      Part := TMdUnit.Create;
      FUnits.Add(Part);
      Part.Core := Token.Raw;
      Part.IsSpace := Token.Kind = tkSpace;
      Part.First := FRoot.Count;
      Part.Count := Count;
      Part.Habits := Token.Votes.Habits;
      for J := 0 to Count - 1 do
      begin
        FRoot.Add(TMdNode(Token.Nodes[J]));
        FKeys.Add(Describe(TMdNode(Token.Nodes[J])));
      end;
      Token.Nodes.OwnsObjects := False;
    end;
  finally
    Votes.Free;
    Tokens.Free;
  end;
end;

type
  TPlaces = array of Integer;

{ The first word of a description, which is the kind of the block }
function KindOf(const Key: string): string;
var
  I: Integer;
begin
  I := 1;
  while (I <= Length(Key)) and (Key[I] in ['a'..'z']) do
    Inc(I);
  Result := Copy(Key, 1, I - 1);
end;

{ For each old block the place of the same one among the new ones, or -1 }
function MatchKeys(Old, New: TStringList): TPlaces;
var
  First, Behind, Rows, Columns, I, J: Integer;
  Table: array of array of Integer;
begin
  Result := nil;
  SetLength(Result, Old.Count);
  for I := 0 to High(Result) do
    Result[I] := -1;
  First := 0;
  while (First < Old.Count) and (First < New.Count) and (Old[First] = New[First]) do
  begin
    Result[First] := First;
    Inc(First);
  end;
  Behind := 0;
  while (Behind < Old.Count - First) and (Behind < New.Count - First) and
    (Old[Old.Count - 1 - Behind] = New[New.Count - 1 - Behind]) do
  begin
    Result[Old.Count - 1 - Behind] := New.Count - 1 - Behind;
    Inc(Behind);
  end;
  Rows := Old.Count - First - Behind;
  Columns := New.Count - First - Behind;
  if (Rows = 0) or (Columns = 0) or (Int64(Rows) * Columns > 4000000) then
    Exit;
  { The longest row of blocks that both have }
  SetLength(Table, Rows + 1, Columns + 1);
  for I := Rows - 1 downto 0 do
    for J := Columns - 1 downto 0 do
      if Old[First + I] = New[First + J] then
        Table[I][J] := Table[I + 1][J + 1] + 1
      else
        Table[I][J] := Max(Table[I + 1][J], Table[I][J + 1]);
  I := 0;
  J := 0;
  while (I < Rows) and (J < Columns) do
    if Old[First + I] = New[First + J] then
    begin
      Result[First + I] := First + J;
      Inc(I);
      Inc(J);
    end
    else if Table[I + 1][J] >= Table[I][J + 1] then
      Inc(I)
    else
      Inc(J);
end;

function TMdFile.WriteBody: string;
var
  Keys, PendingGlue: TStringList;
  Pending, PendingUnits: TList;
  Match: TPlaces;
  NeedsSpace: Boolean;
  I, Next, Target: Integer;
  Part: TMdUnit;

  procedure Separate;
  begin
    if (Result = '') or EndsStr(#10#10, Result) then
      Exit;
    if not EndsStr(#10, Result) then
      Result := Result + #10;
    Result := Result + #10;
  end;

  function KeptAt(Part: TMdUnit): Integer;
  var
    K: Integer;
  begin
    Result := Match[Part.First];
    if Result < 0 then
      Exit;
    for K := 1 to Part.Count - 1 do
      if Match[Part.First + K] <> Result + K then
        Exit(-1);
  end;

  function WriteRun(First, Count: Integer; const Habits: TMdHabits): string;
  var
    Nodes: TNodeArray;
    K: Integer;
  begin
    SetLength(Nodes, Count);
    for K := 0 to Count - 1 do
      Nodes[K] := TMdNode(Pending[First + K]);
    Result := WriteNodes(Nodes, JoinHabits(Habits, FHabits));
  end;

  { When a changed block stands where an old one of the same kind was, it is written like that
    one. Otherwise all of them share the habits of the old ones. }
  function WritePending: string;
  var
    K, L, Place: Integer;
    Habits: TMdHabits;
    Fits: Boolean;
  begin
    Place := 0;
    Fits := PendingUnits.Count > 1;
    for K := 0 to PendingUnits.Count - 1 do
    begin
      Part := TMdUnit(PendingUnits[K]);
      for L := 0 to Part.Count - 1 do
        if (Place + L >= Pending.Count) or
          (KindOf(FKeys[Part.First + L]) <> KindOf(Describe(TMdNode(Pending[Place + L])))) then
          Fits := False;
      Inc(Place, Part.Count);
    end;
    Fits := Fits and (Place = Pending.Count);
    if not Fits then
    begin
      Habits := Default(TMdHabits);
      for K := 0 to PendingUnits.Count - 1 do
        Habits := JoinHabits(Habits, TMdUnit(PendingUnits[K]).Habits);
      Exit(WriteRun(0, Pending.Count, Habits));
    end;
    Result := '';
    Place := 0;
    for K := 0 to PendingUnits.Count - 1 do
    begin
      if K > 0 then
        Result := Result + #10#10;
      Result := Result + WriteRun(Place, TMdUnit(PendingUnits[K]).Count,
        TMdUnit(PendingUnits[K]).Habits);
      Inc(Place, TMdUnit(PendingUnits[K]).Count);
    end;
  end;

  procedure Flush;
  var
    Text: string;
  begin
    if Pending.Count > 0 then
    begin
      Text := WritePending;
      if Text <> '' then
      begin
        Separate;
        Result := Result + Text;
        NeedsSpace := True;
      end;
      Pending.Clear;
    end;
    PendingUnits.Clear;
    for Text in PendingGlue do
    begin
      Separate;
      Result := Result + Text;
      NeedsSpace := True;
    end;
    PendingGlue.Clear;
  end;

var
  Glue: string;
begin
  Result := '';
  Keys := TStringList.Create;
  PendingGlue := TStringList.Create;
  Pending := TList.Create;
  PendingUnits := TList.Create;
  try
    for I := 0 to FRoot.Count - 1 do
      Keys.Add(Describe(FRoot[I]));
    Match := MatchKeys(FKeys, Keys);
    NeedsSpace := False;
    Next := 0;
    for I := 0 to FUnits.Count - 1 do
    begin
      Part := TMdUnit(FUnits[I]);
      if Part.Count = 0 then
      begin
        Result := Result + Part.Glue;
        Continue;
      end;
      Target := KeptAt(Part);
      if Target < 0 then
      begin
        { The empty lines of a block that is gone go with it. Addresses stay. }
        if Trim(Part.Glue) <> '' then
        begin
          Glue := Part.Glue;
          while StartsStr(#10, Glue) do
            System.Delete(Glue, 1, 1);
          PendingGlue.Add(Glue);
        end;
        PendingUnits.Add(Part);
        NeedsSpace := True;
        Continue;
      end;
      while Next < Target do
      begin
        Pending.Add(FRoot[Next]);
        Inc(Next);
      end;
      Flush;
      Part := TMdUnit(FUnits[I]);
      if NeedsSpace and not Part.IsSpace then
        Separate;
      Result := Result + Part.Core + Part.Glue;
      NeedsSpace := False;
      Next := Target + Part.Count;
    end;
    while Next < FRoot.Count do
    begin
      Pending.Add(FRoot[Next]);
      Inc(Next);
    end;
    { The empty paragraph at the end is only there for the caret. }
    while (Pending.Count > 0) and (TMdNode(Pending.Last).Kind = nkParagraph) and
      (Length(TMdNode(Pending.Last).Spans) = 0) do
      Pending.Delete(Pending.Count - 1);
    Flush;
    if FEnvelope.EndsWithBreak and (Result <> '') and not EndsStr(#10, Result) then
      Result := Result + #10;
    { The empty lines behind a moved block. After a deletion they stay, as in the original. }
    if (FRoot.Count >= FKeys.Count) and not EndsStr(#10#10, FEnvelope.Body) then
      while EndsStr(#10#10, Result) do
        SetLength(Result, Length(Result) - 1);
  finally
    PendingUnits.Free;
    Pending.Free;
    PendingGlue.Free;
    Keys.Free;
  end;
end;

function TMdFile.Save: string;
begin
  Result := JoinEnvelope(FEnvelope, WriteBody);
end;

end.
