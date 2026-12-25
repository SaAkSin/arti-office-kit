{ A map as outline text, and outline text as a map. From outline.ts, outline-marks.ts and
  outline-parse.ts of packages/xmind-engine, whose text it writes to the letter.

      # Title of the sheet

      - Central topic
        - Branch [label one, label two] <https://example.com>
          > a line of the note
          - Topic below

  Ordinary Markdown is read too: headings and list items are topics, and all other text is
  the note of the topic above it. }
unit Office.Xmind.Outline;

{$mode delphi}{$H+}

interface

uses
  Office.Json;

type
  TOutlineOptions = record
    { Writes the id of every topic, and the lines and boundaries by their ids }
    Ids: Boolean;
    { Folds what is below this level, or -1. The central topic is level 0. }
    FoldBelow: Integer;
    { Folds only a sheet with more topics than this, or -1 }
    FoldAboveTopics: Integer;
    { Only the branch of the topic with this id, or '' }
    Branch: string;
  end;

const
  PlainOutline: TOutlineOptions = (Ids: False; FoldBelow: -1; FoldAboveTopics: -1; Branch: '');
  { What an assistant reads }
  ReadingOutline: TOutlineOptions = (Ids: True; FoldBelow: 3; FoldAboveTopics: 300; Branch: '');

{ Sheets is the list of all sheets. }
function SheetsToOutline(Sheets: TJson; const Options: TOutlineOptions): string;
function SheetToOutline(Sheet: TJson; const Options: TOutlineOptions): string;
{ The topics of a sheet, of every kind }
function CountTopics(Topic: TJson): Integer;

{ The sheets that a text describes, always at least one. The caller frees the list.
  Untitled names a sheet and a central topic that have no name of their own. }
function OutlineToSheets(const Text, Untitled: string): TJson;

implementation

uses
  Classes, Contnrs, Generics.Collections, SysUtils, Office.Xmind.Types, Office.Xmind.View,
  Office.Xmind.Document;

const
  KindMarks: array[0..5] of string = ('(summary)', '(callout)', '(floating)', '(other)',
    '(boundary)', '(relationship)');

type
  { Text for the id of a topic. Several lines are joined with line ends. }
  TTextMap = TDictionary<string, string>;

{ Parts of lines }

function IsSpace(const Text: string; At: Integer): Boolean; inline;
begin
  Result := (At >= 1) and (At <= Length(Text)) and (Text[At] in [' ', #9]);
end;

{ Whether a blank or the end is at a place }
function EndsAt(const Text: string; At: Integer): Boolean; inline;
begin
  Result := (At > Length(Text)) or (Text[At] in [' ', #9]);
end;

{ How many times a character stands at the start }
function RunLength(const Text: string; Mark: Char; From: Integer = 1): Integer;
begin
  Result := 0;
  while (From + Result <= Length(Text)) and (Text[From + Result] = Mark) do
    Inc(Result);
end;

{ The length of a mark of a kind at the start, with the blanks after it }
function KindMarkLength(const Text: string): Integer;
var
  I: Integer;
begin
  for I := 0 to High(KindMarks) do
    if Copy(Text, 1, Length(KindMarks[I])) = KindMarks[I] then
    begin
      Result := Length(KindMarks[I]);
      if not EndsAt(Text, Result + 1) then Exit(0);
      while IsSpace(Text, Result + 1) do
        Inc(Result);
      Exit;
    end;
  Result := 0;
end;

{ Three or more of the same *, - or _, with blanks between them }
function IsRule(const Text: string): Boolean;
var
  I, Count: Integer;
begin
  Result := False;
  if (Text = '') or not (Text[1] in ['*', '-', '_']) then Exit;
  Count := 0;
  for I := 1 to Length(Text) do
    if Text[I] = Text[1] then
      Inc(Count)
    else if not IsSpace(Text, I) then
      Exit;
  Result := Count >= 3;
end;

{ The digits of "1." or "1)" at the start, or 0 }
function OrderedLength(const Text: string): Integer;
begin
  Result := 0;
  while (Result < Length(Text)) and (Text[Result + 1] in ['0'..'9']) do
    Inc(Result);
  if (Result < 1) or (Result > 9) or (Result >= Length(Text)) or
    not (Text[Result + 1] in ['.', ')']) or not EndsAt(Text, Result + 2) then
    Result := 0;
end;

{ A value of the file as one line. All that a reader could take for a line end is one. }
function OneLine(Value: TJson): string;
var
  Text, Line: string;
  At, Start: Integer;

  procedure AddLine(Last: Integer);
  begin
    Line := TrimBlanks(Copy(Text, Start, Last - Start + 1));
    if Line = '' then Exit;
    if Result <> '' then
      Result := Result + ' ';
    Result := Result + Line;
  end;

begin
  Result := '';
  Text := TextOf(Value);
  Start := 1;
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] in [#10..#13] then
    begin
      AddLine(At - 1);
      Start := At + 1;
    end
    else if (Text[At] = #$C2) and (Copy(Text, At, 2) = #$C2#$85) then
    begin
      AddLine(At - 1);
      Start := At + 2;
      Inc(At);
    end
    else if (Text[At] = #$E2) and
      ((Copy(Text, At, 3) = #$E2#$80#$A8) or (Copy(Text, At, 3) = #$E2#$80#$A9)) then
    begin
      AddLine(At - 1);
      Start := At + 3;
      Inc(At, 2);
    end;
    Inc(At);
  end;
  AddLine(Length(Text));
end;

function EscapeInline(const Text: string; IsLabel: Boolean = False): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Text) do
  begin
    if (Text[I] in ['\', '[', ']']) or (IsLabel and (Text[I] = ',')) or
      ((Text[I] = '<') and (I < Length(Text)) and
      (Text[I + 1] in ['A'..'Z', 'a'..'z', '/', '!', '?'])) then
      Result := Result + '\';
    Result := Result + Text[I];
  end;
end;

{ A title must not begin like something else of a list. }
function EscapeTitle(const Title: string): string;
var
  Hashes, Digits: Integer;
begin
  Result := EscapeInline(Title);
  if Result = '' then Exit;
  Digits := OrderedLength(Result);
  if Digits > 0 then
    Exit(Copy(Result, 1, Digits) + '\' + Copy(Result, Digits + 1, MaxInt));
  Hashes := RunLength(Result, '#');
  if ((Result[1] in ['-', '+', '*']) and EndsAt(Result, 2)) or
    ((Hashes in [1..6]) and EndsAt(Result, Hashes + 1)) or (Result[1] = '>') or
    (RunLength(Result, '`') >= 3) or (RunLength(Result, '~') >= 3) or IsRule('- ' + Result) or
    IsRule(Result) or (KindMarkLength(Result) > 0) then
    Result := '\' + Result;
end;

{ Hashes at the end would close a heading. }
function EscapeHeading(const Title: string): string;
var
  Start: Integer;
begin
  Result := EscapeInline(Title);
  Start := Length(Result);
  while (Start > 0) and (Result[Start] = '#') do
    Dec(Start);
  if (Start < Length(Result)) and ((Start = 0) or IsSpace(Result, Start)) then
    Result := Copy(Result, 1, Start) + '\' + Copy(Result, Start + 1, MaxInt);
end;

function EncodeLink(const Link: string): string;
var
  At, Size, I: Integer;
begin
  Result := '';
  At := 1;
  while At <= Length(Link) do
  begin
    if not IsBlankAt(Link, At, Size) then
    begin
      Size := 1;
      if not (Link[At] in ['<', '>']) then
      begin
        Result := Result + Link[At];
        Inc(At);
        Continue;
      end;
    end;
    for I := At to At + Size - 1 do
      Result := Result + '%' + IntToHex(Ord(Link[I]), 2);
    Inc(At, Size);
  end;
end;

{ An id that is no plain word is written as a string of JSON. }
function IdTag(const Id: string): string;
var
  I: Integer;
begin
  Result := '{#' + Id + '}';
  for I := 1 to Length(Id) do
    if not (Id[I] in ['0'..'9', 'A'..'Z', 'a'..'z', '_', '.', ':', '-']) then
      Exit('{#' + QuoteJson(Id) + '}');
end;

procedure SplitLines(const Text: string; List: TStrings);
var
  At, Start: Integer;
begin
  Start := 1;
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] in [#10, #13] then
    begin
      List.Add(Copy(Text, Start, At - Start));
      if (Text[At] = #13) and (At < Length(Text)) and (Text[At + 1] = #10) then
        Inc(At);
      Start := At + 1;
    end;
    Inc(At);
  end;
  List.Add(Copy(Text, Start, MaxInt));
end;

function JoinLines(List: TStrings; First, Last: Integer): string;
var
  I: Integer;
begin
  Result := '';
  for I := First to Last do
  begin
    if I > First then
      Result := Result + #10;
    Result := Result + List[I];
  end;
end;

{ Styles in words }

function IsWord(const Text: string; const First, Others: TSysCharSet): Boolean;
var
  I: Integer;
begin
  Result := (Text <> '') and (Text[1] in First);
  for I := 2 to Length(Text) do
    if not (Text[I] in Others) then Exit(False);
end;

function ColorWord(const Value: string): string;
begin
  Result := LowerCase(Value);
  if not ((Length(Result) = 7) and (Result[1] = '#') and
    IsWord(Copy(Result, 2, 6), ['0'..'9', 'a'..'f'], ['0'..'9', 'a'..'f'])) then
    Result := 'other';
end;

{ Points without their unit, pixels with it }
function WidthWord(const Value: string): string;
var
  Text, UnitName: string;
  At, Digits, Size: Integer;
begin
  Text := TrimBlanks(Value);
  Result := 'other';
  At := 1;
  while (At <= Length(Text)) and (Text[At] in ['0'..'9']) do
    Inc(At);
  if At = 1 then Exit;
  if (At < Length(Text)) and (Text[At] = '.') and (Text[At + 1] in ['0'..'9']) then
  begin
    Inc(At);
    while (At <= Length(Text)) and (Text[At] in ['0'..'9']) do
      Inc(At);
  end;
  Digits := At - 1;
  UnitName := LowerCase(Copy(Text, At, MaxInt));
  if (UnitName = '') or (UnitName = 'px') then Exit(Text);
  while IsBlankAt(Text, At, Size) do
    Inc(At, Size);
  if LowerCase(Copy(Text, At, MaxInt)) = 'pt' then
    Result := Copy(Text, 1, Digits);
end;

{ " [lead, key=word]", or '' when there is neither }
function StyleMark(const Lead: string; Style: TJson; const ShapePrefix: string): string;
var
  I: Integer;
  Key, Value, Word: string;
begin
  Result := Lead;
  if Style <> nil then
    for I := 0 to Style.Count - 1 do
    begin
      Key := Style.Keys[I];
      Value := Style[I].AsString;
      if (Key = 'shape') or (Key = 'begin') or (Key = 'end') then
      begin
        if Key = 'shape' then
          Word := ClassWord(Value, ShapePrefix)
        else
          Word := ClassWord(Value, ArrowShapePrefix);
        if not IsWord(Word, ['A'..'Z', 'a'..'z', '0'..'9'],
          ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '-']) then
          Word := 'other';
      end
      else if (Key = 'fill') and (Value = 'none') then
        Word := Value
      else if (Key = 'color') or (Key = 'fill') then
        Word := ColorWord(Value)
      else if Key = 'width' then
        Word := WidthWord(Value)
      else
      begin
        Word := Value;
        if not IsWord(Word, ['A'..'Z', 'a'..'z'], ['A'..'Z', 'a'..'z', '-']) then
          Word := 'other';
      end;
      if Result <> '' then
        Result := Result + ', ';
      Result := Result + Key + '=' + Word;
    end;
  if Result <> '' then
    Result := ' [' + Result + ']';
end;

{ Topics }

{ The topics right below a topic, in the order in which they are written. The objects are
  the topics, and the strings the marks of their kinds. }
procedure TopicsBelow(Topic: TJson; List: TStrings);
const
  Kinds: array[0..3] of string = ('attached', 'summary', 'callout', 'detached');
  Marks: array[0..3] of string = ('', '(summary)', '(callout)', '(floating)');
var
  Children: TJson;
  I: Integer;

  procedure AddAll(Topics: TJson; const Mark: string);
  var
    J: Integer;
  begin
    if not IsList(Topics) then Exit;
    for J := 0 to Topics.Count - 1 do
      if IsTopic(Topics[J]) then
        List.AddObject(Mark, Topics[J]);
  end;

begin
  Children := Topic.Find('children');
  if not IsRecord(Children) then Exit;
  for I := 0 to High(Kinds) do
    AddAll(Children.Find(Kinds[I]), Marks[I]);
  for I := 0 to Children.Count - 1 do
    if (Children.Keys[I] <> Kinds[0]) and (Children.Keys[I] <> Kinds[1]) and
      (Children.Keys[I] <> Kinds[2]) and (Children.Keys[I] <> Kinds[3]) then
      AddAll(Children[I], '(other)');
end;

function CountTopics(Topic: TJson): Integer;
var
  Below: TStringList;
  I: Integer;
begin
  Result := 1;
  Below := TStringList.Create;
  try
    TopicsBelow(Topic, Below);
    for I := 0 to Below.Count - 1 do
      Inc(Result, CountTopics(TJson(Below.Objects[I])));
  finally
    Below.Free;
  end;
end;

function FindTopic(Topic: TJson; const Id: string): TJson;
var
  Below: TStringList;
  I: Integer;
begin
  if TopicId(Topic) = Id then Exit(Topic);
  Result := nil;
  Below := TStringList.Create;
  try
    TopicsBelow(Topic, Below);
    for I := 0 to Below.Count - 1 do
    begin
      Result := FindTopic(TJson(Below.Objects[I]), Id);
      if Result <> nil then Exit;
    end;
  finally
    Below.Free;
  end;
end;

type
  TOutlineWriter = class
  private
    FLines: TStringList;
    FIds: Boolean;
    FFoldBelow: Integer;
    { What follows a topic: its boundaries and the lines that begin there }
    FBoundaries, FRelationships, FSummaries: TTextMap;
    procedure AddTo(Map: TTextMap; const Id, Line: string);
    procedure CollectTitles(Topic: TJson; Titles: TTextMap);
    procedure ReadRelationships(Sheet: TJson);
    procedure ReadMarks(Sheet: TJson);
    procedure WriteAbout(Map: TTextMap; const Id, Indent: string);
    procedure WriteTopic(Topic: TJson; Level: Integer; const Mark: string);
  public
    constructor Create;
    destructor Destroy; override;
  end;

constructor TOutlineWriter.Create;
begin
  inherited Create;
  FLines := TStringList.Create;
  FBoundaries := TTextMap.Create;
  FRelationships := TTextMap.Create;
  FSummaries := TTextMap.Create;
end;

destructor TOutlineWriter.Destroy;
begin
  FSummaries.Free;
  FRelationships.Free;
  FBoundaries.Free;
  FLines.Free;
  inherited Destroy;
end;

procedure TOutlineWriter.AddTo(Map: TTextMap; const Id, Line: string);
var
  Lines: string;
begin
  if Map.TryGetValue(Id, Lines) then
    Map[Id] := Lines + #10 + Line
  else
    Map.Add(Id, Line);
end;

procedure TOutlineWriter.CollectTitles(Topic: TJson; Titles: TTextMap);
var
  Below: TStringList;
  I: Integer;
begin
  Titles.AddOrSetValue(TopicId(Topic), OneLine(Topic.Find('title')));
  Below := TStringList.Create;
  try
    TopicsBelow(Topic, Below);
    for I := 0 to Below.Count - 1 do
      CollectTitles(TJson(Below.Objects[I]), Titles);
  finally
    Below.Free;
  end;
end;

{ The text of every line that has one, for the topic where it begins }
procedure TOutlineWriter.ReadRelationships(Sheet: TJson);
var
  List: TJson;
  Titles: TTextMap;
  Text, Start, Target: string;
  I: Integer;
begin
  List := Sheet.Find('relationships');
  if not IsList(List) or (List.Count = 0) then Exit;
  Titles := TTextMap.Create;
  try
    CollectTitles(Sheet.Find('rootTopic'), Titles);
    for I := 0 to List.Count - 1 do
    begin
      if not IsRecord(List[I]) then Continue;
      Text := OneLine(List[I].Find('title'));
      if Text = '' then Continue;
      Start := TextOf(List[I].Find('end1Id'));
      if not Titles.ContainsKey(Start) then
        Start := TopicId(Sheet.Find('rootTopic'));
      if Titles.TryGetValue(TextOf(List[I].Find('end2Id')), Target) and (Target <> '') then
        Text := Text + ' -> ' + Target;
      AddTo(FRelationships, Start, EscapeTitle(Text));
    end;
  finally
    Titles.Free;
  end;
end;

{ What is drawn besides the topics, with ids }
procedure TOutlineWriter.ReadMarks(Sheet: TJson);
var
  View, List, Item, Range, Topic: TJson;
  Titles: TTextMap;
  Topics: TDictionary<string, TJson>;
  Text, Title: string;
  I: Integer;

  function BranchRange(Owner: TJson; First, Last: Integer): string;
  var
    Branches: TJson;
  begin
    Branches := Owner.Find('children');
    Result := IdTag(TopicId(Branches[First])) + '..' + IdTag(TopicId(Branches[Last]));
  end;

  procedure Collect(ATopic: TJson);
  var
    J: Integer;
    Summary: TJson;
  begin
    Titles.AddOrSetValue(TopicId(ATopic), OneLine(ATopic.Find('title')));
    Topics.AddOrSetValue(TopicId(ATopic), ATopic);
    for J := 0 to ATopic.Find('summaries').Count - 1 do
    begin
      Summary := ATopic.Find('summaries')[J];
      Titles.AddOrSetValue(Summary.Find('topicId').AsString, OneLine(Summary.Find('title')));
      FSummaries.AddOrSetValue(Summary.Find('topicId').AsString,
        StyleMark('over ' + BranchRange(ATopic, Trunc(Summary.Find('start').AsNumber),
        Trunc(Summary.Find('end').AsNumber)), Summary.Find('style'), SummaryShapePrefix));
    end;
    for J := 0 to ATopic.Find('children').Count - 1 do
      Collect(ATopic.Find('children')[J]);
  end;

  function Named(const Id: string): string;
  begin
    Result := EscapeInline(Titles[Id]);
    if Result <> '' then
      Result := Result + ' ';
    Result := Result + IdTag(Id);
  end;

begin
  Titles := TTextMap.Create;
  Topics := TDictionary<string, TJson>.Create;
  View := SheetToView(Sheet, 0);
  try
    Collect(View.Find('root'));
    List := View.Find('boundaries');
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Topic := Topics[Item.Find('topicId').AsString];
      Range := Item.Find('range');
      if IsText(Range) then
        Text := IdTag(TopicId(Topic))
      else
        Text := BranchRange(Topic, Trunc(Range.Find('start').AsNumber),
          Trunc(Range.Find('end').AsNumber));
      Title := EscapeInline(OneLine(Item.Find('title')));
      if Title <> '' then
        Title := ' ' + Title;
      AddTo(FBoundaries, TopicId(Topic), '(boundary) ' + IdTag(TopicId(Item)) + Title +
        StyleMark('around ' + Text, Item.Find('style'), BoundaryShapePrefix));
    end;
    List := View.Find('relationships');
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Title := EscapeInline(OneLine(Item.Find('title')));
      if Title <> '' then
        Title := ': ' + Title;
      AddTo(FRelationships, Item.Find('fromId').AsString, '(relationship) ' +
        IdTag(TopicId(Item)) + ' ' + Named(Item.Find('fromId').AsString) + ' -> ' +
        Named(Item.Find('toId').AsString) + Title +
        StyleMark('', Item.Find('style'), RelationshipShapePrefix));
    end;
  finally
    View.Free;
    Topics.Free;
    Titles.Free;
  end;
end;

procedure TOutlineWriter.WriteAbout(Map: TTextMap; const Id, Indent: string);
var
  Text: string;
  Lines: TStringList;
  I: Integer;
begin
  if not Map.TryGetValue(Id, Text) then Exit;
  Lines := TStringList.Create;
  try
    SplitLines(Text, Lines);
    for I := 0 to Lines.Count - 1 do
      if FIds then
        FLines.Add(Indent + '- ' + Lines[I])
      else
        FLines.Add(Indent + '- (relationship) ' + Lines[I]);
  finally
    Lines.Free;
  end;
end;

procedure TOutlineWriter.WriteTopic(Topic: TJson; Level: Integer; const Mark: string);
var
  Indent, Text, Part, Tags: string;
  List: TJson;
  Lines: TStringList;
  I, Last: Integer;

  procedure AddPart(const APart: string);
  begin
    if APart <> '' then
      Text := Text + ' ' + APart;
  end;

begin
  Indent := StringOfChar(' ', Level * 2);
  Text := '';
  AddPart(Mark);
  AddPart(EscapeTitle(OneLine(Topic.Find('title'))));
  List := Topic.Find('labels');
  Tags := '';
  if IsList(List) then
    for I := 0 to List.Count - 1 do
    begin
      Part := EscapeInline(OneLine(List[I]), True);
      if Part = '' then Continue;
      if Tags <> '' then
        Tags := Tags + ', ';
      Tags := Tags + Part;
    end;
  if Tags <> '' then
    AddPart('[' + Tags + ']');
  Part := TextOf(Topic.Find('href'));
  if IsWebLink(Part) then
    AddPart('<' + EncodeLink(Part) + '>');
  if FIds then
    AddPart(IdTag(TopicId(Topic)));
  if (Mark = '(summary)') and FSummaries.TryGetValue(TopicId(Topic), Part) then
    Text := Text + Part;
  FLines.Add(Indent + '-' + Text);
  Indent := Indent + '  ';

  Lines := TStringList.Create;
  try
    if NoteText(Topic.Find('notes'), Text) then
    begin
      SplitLines(Text, Lines);
      Last := Lines.Count - 1;
      while (Last >= 0) and (TrimBlanks(Lines[Last]) = '') do
        Dec(Last);
      for I := 0 to Last do
        if Lines[I] = '' then
          FLines.Add(Indent + '>')
        else
          FLines.Add(Indent + '> ' + Lines[I]);
      Lines.Clear;
    end;
    if (FFoldBelow >= 0) and (Level >= FFoldBelow) then
    begin
      I := CountTopics(Topic) - 1;
      if I > 0 then
        FLines.Add(Format('%s- (+%d more)', [Indent, I]));
    end
    else
    begin
      TopicsBelow(Topic, Lines);
      for I := 0 to Lines.Count - 1 do
        WriteTopic(TJson(Lines.Objects[I]), Level + 1, Lines[I]);
    end;
  finally
    Lines.Free;
  end;

  { These are about this topic, so they stay when what is below is folded. }
  if FIds then
    WriteAbout(FBoundaries, TopicId(Topic), Indent)
  else
  begin
    List := Topic.Find('boundaries');
    if IsList(List) then
      for I := 0 to List.Count - 1 do
      begin
        Part := EscapeTitle(OneLine(Member(List[I], 'title')));
        if Part <> '' then
          FLines.Add(Indent + '- (boundary) ' + Part);
      end;
  end;
  WriteAbout(FRelationships, TopicId(Topic), Indent);
end;

function SheetToOutline(Sheet: TJson; const Options: TOutlineOptions): string;
var
  Writer: TOutlineWriter;
  Root: TJson;
  Title: string;
begin
  Writer := TOutlineWriter.Create;
  try
    Title := EscapeHeading(OneLine(Sheet.Find('title')));
    if Title = '' then
      Writer.FLines.Add('#')
    else
      Writer.FLines.Add('# ' + Title);
    Writer.FLines.Add('');
    Root := Sheet.Find('rootTopic');
    if Options.Branch <> '' then
      Root := FindTopic(Root, Options.Branch);
    if Root <> nil then
    begin
      Writer.FIds := Options.Ids;
      Writer.FFoldBelow := -1;
      if (Options.FoldBelow >= 0) and ((Options.FoldAboveTopics < 0) or
        (CountTopics(Root) > Options.FoldAboveTopics)) then
        Writer.FFoldBelow := Options.FoldBelow;
      if Options.Ids then
        Writer.ReadMarks(Sheet)
      else
        Writer.ReadRelationships(Sheet);
      Writer.WriteTopic(Root, 0, '');
    end;
    Result := JoinLines(Writer.FLines, 0, Writer.FLines.Count - 1) + #10;
  finally
    Writer.Free;
  end;
end;

function SheetsToOutline(Sheets: TJson; const Options: TOutlineOptions): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Sheets.Count - 1 do
  begin
    if I > 0 then
      Result := Result + #10;
    Result := Result + SheetToOutline(Sheets[I], Options);
  end;
end;

{ Reading }

type
  { What takes lines of text: a sheet, or a topic }
  TTextHolder = class
    Body: TStringList;
    constructor Create;
    destructor Destroy; override;
  end;

  TDraft = class(TTextHolder)
    Title, Link: string;
    Tags: TStringList;
    { The lines with ">" right below a list item }
    Quoted: TStringList;
    Children: TList;
    Parent: TDraft;
    Depth: Integer;
    { The column of the marker of a list item, and that of its text. The level of a heading
      is in Indent. }
    Indent, Content: Integer;
    constructor Create;
    destructor Destroy; override;
  end;

  { What a heading of the first level covers, or what is before the first one }
  TSection = class(TTextHolder)
    Title: string;
    { How many lines came before the first topic, or -1 while there is none }
    ItemsAt: Integer;
    Outer, Deepest: TList;
    constructor Create;
    destructor Destroy; override;
  end;

  TOutlineReader = class
  private
    { All drafts, which it frees }
    FDrafts: TObjectList;
    FSections: TObjectList;
    FSection: TSection;
    FHeadings, FItems: TList;
    FSink: TTextHolder;
    FDedent: Integer;
    function AddDraft(Parent: TDraft; const Text: string; IsItem: Boolean): TDraft;
    function LastHeading: TDraft;
    function LastItem: TDraft;
    procedure Settle(Column: Integer);
    procedure ReadLines(const Text: string);
    function ToSheet(Section: TSection; const Untitled: string): TJson;
  public
    constructor Create;
    destructor Destroy; override;
  end;

constructor TTextHolder.Create;
begin
  inherited Create;
  Body := TStringList.Create;
end;

destructor TTextHolder.Destroy;
begin
  Body.Free;
  inherited Destroy;
end;

constructor TDraft.Create;
begin
  inherited Create;
  Tags := TStringList.Create;
  Quoted := TStringList.Create;
  Children := TList.Create;
end;

destructor TDraft.Destroy;
begin
  Children.Free;
  Quoted.Free;
  Tags.Free;
  inherited Destroy;
end;

constructor TSection.Create;
begin
  inherited Create;
  ItemsAt := -1;
  Outer := TList.Create;
  Deepest := TList.Create;
end;

destructor TSection.Destroy;
begin
  Deepest.Free;
  Outer.Free;
  inherited Destroy;
end;

constructor TOutlineReader.Create;
begin
  inherited Create;
  FDrafts := TObjectList.Create;
  FSections := TObjectList.Create;
  FHeadings := TList.Create;
  FItems := TList.Create;
end;

destructor TOutlineReader.Destroy;
begin
  FItems.Free;
  FHeadings.Free;
  FSections.Free;
  FDrafts.Free;
  inherited Destroy;
end;

{ A backslash before punctuation goes. }
function Unescape(const Text: string): string;
var
  At: Integer;
begin
  Result := '';
  At := 1;
  while At <= Length(Text) do
  begin
    if (Text[At] = '\') and (At < Length(Text)) and
      (Text[At + 1] in ['!'..'/', ':'..'@', '['..'`', '{'..'~']) then
      Inc(At);
    Result := Result + Text[At];
    Inc(At);
  end;
end;

{ Reads "title [labels] <link>" }
procedure ReadTopicLine(const Text: string; IsItem: Boolean; Draft: TDraft);
var
  Rest, Inner, Part: string;
  Escaped: array of Boolean;
  Open, At, Start, Size: Integer;
  Plain: Boolean;

  function StartsWord(Place: Integer): Boolean;
  begin
    Result := (Place = 1) or IsSpace(Rest, Place - 1);
  end;

begin
  Rest := TrimBlanks(Text);
  if IsItem then
    Rest := Copy(Rest, KindMarkLength(Rest) + 1, MaxInt);

  if Rest.EndsWith('>') then
  begin
    Open := Length(Rest);
    while (Open > 0) and (Rest[Open] <> '<') do
      Dec(Open);
    Inner := Copy(Rest, Open + 1, Length(Rest) - Open - 1);
    Plain := Pos('>', Inner) = 0;
    for At := 1 to Length(Inner) do
      if IsBlankAt(Inner, At, Size) then
        Plain := False;
    if (Open > 0) and StartsWord(Open) and Plain and IsWebLink(Inner) then
    begin
      Draft.Link := Inner;
      Rest := TrimBlanksRight(Copy(Rest, 1, Open - 1));
    end;
  end;

  if Rest.EndsWith(']') then
  begin
    SetLength(Escaped, Length(Rest) + 1);
    At := 1;
    while At < Length(Rest) do
    begin
      if (Rest[At] = '\') and (Rest[At + 1] in ['!'..'/', ':'..'@', '['..'`', '{'..'~']) then
      begin
        Inc(At);
        Escaped[At] := True;
      end;
      Inc(At);
    end;
    Open := 0;
    if not Escaped[Length(Rest)] then
      Open := Length(Rest) - 1;
    while (Open > 0) and (Escaped[Open] or not (Rest[Open] in ['[', ']'])) do
      Dec(Open);
    if (Open > 0) and (Rest[Open] = '[') and StartsWord(Open) then
    begin
      Start := Open + 1;
      for At := Start to Length(Rest) do
        if (At = Length(Rest)) or ((Rest[At] = ',') and not Escaped[At]) then
        begin
          Part := Unescape(TrimBlanks(Copy(Rest, Start, At - Start)));
          if Part <> '' then
            Draft.Tags.Add(Part);
          Start := At + 1;
        end;
      { Brackets around nothing are text. }
      if Draft.Tags.Count > 0 then
        Rest := TrimBlanksRight(Copy(Rest, 1, Open - 1));
    end;
  end;
  Draft.Title := Unescape(Rest);
end;

function TOutlineReader.AddDraft(Parent: TDraft; const Text: string; IsItem: Boolean): TDraft;
begin
  { What would be too deep stands beside the deepest topic. }
  while (Parent <> nil) and (Parent.Depth >= MaxTopicDepth) do
    Parent := Parent.Parent;
  Result := TDraft.Create;
  FDrafts.Add(Result);
  ReadTopicLine(Text, IsItem, Result);
  Result.Parent := Parent;
  if Parent <> nil then
  begin
    Result.Depth := Parent.Depth + 1;
    Parent.Children.Add(Result);
  end
  else
  begin
    if FSection.ItemsAt < 0 then
      FSection.ItemsAt := FSection.Body.Count;
    FSection.Outer.Add(Result);
  end;
  if Result.Depth = MaxTopicDepth then
    FSection.Deepest.Add(Result);
end;

function TOutlineReader.LastHeading: TDraft;
begin
  if FHeadings.Count = 0 then Exit(nil);
  Result := TDraft(FHeadings.Last);
end;

function TOutlineReader.LastItem: TDraft;
begin
  if FItems.Count = 0 then Exit(nil);
  Result := TDraft(FItems.Last);
end;

{ Closes the items that a line at this column is not in }
procedure TOutlineReader.Settle(Column: Integer);
begin
  while (LastItem <> nil) and (Column <= LastItem.Indent) do
    FItems.Delete(FItems.Count - 1);
  FDedent := 0;
  FSink := FSection;
  if LastItem <> nil then
  begin
    FSink := LastItem;
    FDedent := LastItem.Content;
  end
  else if LastHeading <> nil then
    FSink := LastHeading;
end;

const
  TabStop = 4;

{ Column after some characters. A tab goes to the next stop. }
function ColumnAt(const Line: string; Count: Integer): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to Count do
    if Line[I] = #9 then
      Result := Result + TabStop - Result mod TabStop
    else
      Inc(Result);
end;

function WithoutIndent(const Line: string; Columns: Integer): string;
var
  At, Column: Integer;
begin
  At := 1;
  Column := 0;
  while (Column < Columns) and IsSpace(Line, At) do
  begin
    if Line[At] = #9 then
      Column := Column + TabStop - Column mod TabStop
    else
      Inc(Column);
    Inc(At);
  end;
  Result := Copy(Line, At, MaxInt);
end;

function LeadingBlanks(const Line: string): Integer;
begin
  Result := 0;
  while IsSpace(Line, Result + 1) do
    Inc(Result);
end;

{ The length of the marker of a list, or 0 }
function MarkerLength(const Rest: string): Integer;
begin
  if (Rest <> '') and (Rest[1] in ['-', '+', '*']) and EndsAt(Rest, 2) then Exit(1);
  Result := OrderedLength(Rest);
  if Result > 0 then
    Inc(Result);
end;

function WithoutClosingHashes(const Text: string): string;
var
  Start: Integer;
begin
  Result := TrimBlanksRight(Text);
  Start := Length(Result);
  while (Start > 0) and (Result[Start] = '#') do
    Dec(Start);
  if (Start < Length(Result)) and ((Start = 0) or IsSpace(Result, Start)) then
    Result := TrimBlanksRight(Copy(Result, 1, Start));
end;

procedure TOutlineReader.ReadLines(const Text: string);
var
  Lines: TStringList;
  Line, Rest, Title: string;
  I, Blanks, Column, Hashes, Marker, Gap, Fence, FenceFloor, Run: Integer;
  FenceMark: Char;
  Code, Heading, Rule, Opens, AfterBlank: Boolean;
  { The item whose lines with ">" are still its note }
  NoteItem, Draft: TDraft;
begin
  FSection := TSection.Create;
  FSections.Add(FSection);
  FSink := FSection;
  FDedent := 0;
  NoteItem := nil;
  AfterBlank := False;
  Fence := 0;
  FenceFloor := -1;
  FenceMark := #0;
  Lines := TStringList.Create;
  try
    if Copy(Text, 1, 3) = #$EF#$BB#$BF then
      SplitLines(Copy(Text, 4, MaxInt), Lines)
    else
      SplitLines(Text, Lines);
    for I := 0 to Lines.Count - 1 do
    begin
      Line := Lines[I];
      Blanks := LeadingBlanks(Line);
      Column := ColumnAt(Line, Blanks);
      Rest := Copy(Line, Blanks + 1, MaxInt);

      if Fence > 0 then
      begin
        { A line that has left the list item ends the block too. }
        if (Rest = '') or (Column > FenceFloor) then
        begin
          FSink.Body.Add(WithoutIndent(Line, FDedent));
          Run := RunLength(Rest, FenceMark);
          if (Run >= Fence) and (TrimBlanks(Copy(Rest, Run + 1, MaxInt)) = '') then
            Fence := 0;
          AfterBlank := False;
          Continue;
        end;
        Fence := 0;
      end;
      if Rest = '' then
      begin
        FSink.Body.Add('');
        AfterBlank := True;
        NoteItem := nil;
        Continue;
      end;

      Code := (FItems.Count = 0) and (Column >= 4);
      Hashes := RunLength(Rest, '#');
      Heading := (Column <= 3) and (Hashes in [1..6]) and EndsAt(Rest, Hashes + 1);
      Rule := not Code and not Heading and IsRule(Rest);
      Marker := 0;
      if not Code and not Heading and not Rule then
        Marker := MarkerLength(Rest);
      if Heading then
      begin
        Rest := Copy(Rest, Hashes + 1, MaxInt);
        Title := WithoutClosingHashes(Copy(Rest, LeadingBlanks(Rest) + 1, MaxInt));
        FItems.Clear;
        NoteItem := nil;
        FDedent := 0;
        if Hashes = 1 then
        begin
          FSection := TSection.Create;
          FSections.Add(FSection);
          FSection.Title := Unescape(Title);
          FHeadings.Clear;
          FSink := FSection;
        end
        else
        begin
          while (LastHeading <> nil) and (LastHeading.Indent >= Hashes) do
            FHeadings.Delete(FHeadings.Count - 1);
          Draft := AddDraft(LastHeading, Title, False);
          Draft.Indent := Hashes;
          FHeadings.Add(Draft);
          FSink := Draft;
        end;
      end
      else if Marker > 0 then
      begin
        while (LastItem <> nil) and (LastItem.Indent >= Column) do
          FItems.Delete(FItems.Count - 1);
        Draft := LastItem;
        if Draft = nil then
          Draft := LastHeading;
        Rest := Copy(Rest, Marker + 1, MaxInt);
        Gap := LeadingBlanks(Rest);
        Draft := AddDraft(Draft, Copy(Rest, Gap + 1, MaxInt), True);
        Draft.Indent := Column;
        Draft.Content := Column + Marker + 1;
        if Gap in [1..4] then
          Draft.Content := Column + Marker + Gap;
        FItems.Add(Draft);
        FSink := Draft;
        FDedent := Draft.Content;
        NoteItem := Draft;
      end
      else if not Code and (Rest[1] = '>') then
      begin
        Settle(Column);
        if (NoteItem <> nil) and (LastItem = NoteItem) then
        begin
          if Copy(Rest, 2, 1) = ' ' then
            NoteItem.Quoted.Add(Copy(Rest, 3, MaxInt))
          else
            NoteItem.Quoted.Add(Copy(Rest, 2, MaxInt));
        end
        else
        begin
          NoteItem := nil;
          FSink.Body.Add(WithoutIndent(Line, FDedent));
        end;
      end
      else
      begin
        Run := 0;
        if not Code and (Rest[1] in ['`', '~']) then
          Run := RunLength(Rest, Rest[1]);
        { A backtick after those that open a block makes it code within a line. }
        Opens := (Run >= 3) and
          not ((Rest[1] = '`') and (Pos('`', Copy(Rest, Run + 1, MaxInt)) > 0));
        { Text right below a line of an item goes on with it, whatever its indentation. }
        if Opens or Rule or AfterBlank or (FItems.Count = 0) then
          Settle(Column);
        NoteItem := nil;
        FSink.Body.Add(WithoutIndent(Line, FDedent));
        if Opens then
        begin
          Fence := Run;
          FenceMark := Rest[1];
          FenceFloor := -1;
          if LastItem <> nil then
            FenceFloor := LastItem.Indent;
        end;
      end;
      AfterBlank := False;
    end;
  finally
    Lines.Free;
  end;
end;

{ Text without the empty lines at both ends }
function TrimmedText(List: TStrings; First, Last: Integer): string;
begin
  while (First <= Last) and (TrimBlanks(List[First]) = '') do
    Inc(First);
  while (Last >= First) and (TrimBlanks(List[Last]) = '') do
    Dec(Last);
  Result := JoinLines(List, First, Last);
end;

{ Puts what a draft holds besides its title on a topic. Above and After are text of the
  sheet around it. }
procedure Dress(Topic: TJson; Draft: TDraft; const Above: string = '';
  const After: string = '');
var
  Note: string;
  List, Notes: TJson;
  I: Integer;

  procedure AddPart(const Part: string);
  begin
    if Part = '' then Exit;
    if Note <> '' then
      Note := Note + #10#10;
    Note := Note + Part;
  end;

begin
  if Draft.Tags.Count > 0 then
  begin
    List := TJson.CreateArray;
    for I := 0 to Draft.Tags.Count - 1 do
      List.Add(TJson.CreateString(Draft.Tags[I]));
    Topic.Put('labels', List);
  end;
  if Draft.Link <> '' then
    Topic.Put('href', Draft.Link);
  Note := '';
  AddPart(Above);
  AddPart(JoinLines(Draft.Quoted, 0, Draft.Quoted.Count - 1));
  AddPart(TrimmedText(Draft.Body, 0, Draft.Body.Count - 1));
  AddPart(After);
  if Note = '' then Exit;
  List := TJson.CreateObject;
  List.Put('content', Note);
  Notes := TJson.CreateObject;
  Notes.Put('plain', List);
  Topic.Put('notes', Notes);
end;

{ A central topic that is made for several outermost topics puts them one level deeper.
  The deepest ones then move up, to stand after the topic that they were below. }
procedure RaiseDeepest(Section: TSection);
var
  Done, Old: TList;
  Above, Child: TDraft;
  I, J, K: Integer;
begin
  Done := TList.Create;
  Old := TList.Create;
  try
    for I := 0 to Section.Deepest.Count - 1 do
    begin
      Above := TDraft(Section.Deepest[I]).Parent.Parent;
      if (Done.Count > 0) and (Done.IndexOf(Above) >= 0) then Continue;
      Done.Add(Above);
      Old.Assign(Above.Children);
      Above.Children.Clear;
      for J := 0 to Old.Count - 1 do
      begin
        Child := TDraft(Old[J]);
        Above.Children.Add(Child);
        for K := 0 to Child.Children.Count - 1 do
          Above.Children.Add(Child.Children[K]);
        Child.Children.Clear;
      end;
    end;
  finally
    Old.Free;
    Done.Free;
  end;
end;

function TOutlineReader.ToSheet(Section: TSection; const Untitled: string): TJson;
var
  Title: string;
  Root, Draft: TDraft;
  Topic, Children, List: TJson;
  { Drafts, and the topics that were made for them }
  Drafts, Topics: TList;
  I, At: Integer;
begin
  Title := Section.Title;
  if Title = '' then
    Title := Untitled;
  if Section.Outer.Count = 1 then
  begin
    Root := TDraft(Section.Outer[0]);
    Result := NewSheet(Title, Root.Title);
    At := Section.ItemsAt;
    Dress(Result.Find('rootTopic'), Root, TrimmedText(Section.Body, 0, At - 1),
      TrimmedText(Section.Body, At, Section.Body.Count - 1));
  end
  else
  begin
    RaiseDeepest(Section);
    Root := TDraft.Create;
    FDrafts.Add(Root);
    Root.Body.Assign(Section.Body);
    Root.Children.Assign(Section.Outer);
    Result := NewSheet(Title, Title);
    Dress(Result.Find('rootTopic'), Root);
  end;
  Drafts := TList.Create;
  Topics := TList.Create;
  try
    Drafts.Add(Root);
    Topics.Add(Result.Find('rootTopic'));
    while Drafts.Count > 0 do
    begin
      Draft := TDraft(Drafts.Last);
      Topic := TJson(Topics.Last);
      Drafts.Delete(Drafts.Count - 1);
      Topics.Delete(Topics.Count - 1);
      if Draft.Children.Count = 0 then Continue;
      List := TJson.CreateArray;
      for I := 0 to Draft.Children.Count - 1 do
      begin
        List.Add(NewTopic(TDraft(Draft.Children[I]).Title));
        Dress(List[I], TDraft(Draft.Children[I]));
        Drafts.Add(Draft.Children[I]);
        Topics.Add(List[I]);
      end;
      Children := TJson.CreateObject;
      Children.Put('attached', List);
      Topic.Put('children', Children);
    end;
  finally
    Topics.Free;
    Drafts.Free;
  end;
end;

function OutlineToSheets(const Text, Untitled: string): TJson;
var
  Reader: TOutlineReader;
  First, Next: TSection;
  I, Start, Last: Integer;
begin
  Reader := TOutlineReader.Create;
  try
    Reader.ReadLines(Text);
    { Text before the first heading that holds no topic belongs to the sheet after it. }
    First := TSection(Reader.FSections[0]);
    if (Reader.FSections.Count > 1) and (First.Outer.Count = 0) then
    begin
      Next := TSection(Reader.FSections[1]);
      Start := 0;
      Last := First.Body.Count - 1;
      while (Start <= Last) and (TrimBlanks(First.Body[Start]) = '') do
        Inc(Start);
      while (Last >= Start) and (TrimBlanks(First.Body[Last]) = '') do
        Dec(Last);
      if Start <= Last then
      begin
        Next.Body.Insert(0, '');
        for I := Last downto Start do
          Next.Body.Insert(0, First.Body[I]);
        if Next.ItemsAt >= 0 then
          Inc(Next.ItemsAt, Last - Start + 2);
      end;
      Reader.FSections.Delete(0);
    end;
    Result := TJson.CreateArray;
    for I := 0 to Reader.FSections.Count - 1 do
      Result.Add(Reader.ToSheet(TSection(Reader.FSections[I]), Untitled));
  finally
    Reader.Free;
  end;
end;

end.
