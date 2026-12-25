{ What a model can do with a document made of paragraphs. Word and Hangul documents have the same
  tools; how a paragraph is changed is up to them. }
unit Office.Ai.Texts;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Markdown.Types;

type
  TAiTextSkill = class(TAiEditorSkill)
  private
    { Where the paragraphs that the model knows are now: their number, or below 0 when they are
      gone }
    FMap: array of Integer;
    { How many were put behind them in this call }
    FBehind: array of Integer;
    function DoOp(Op: TJson): string;
    function Now_(Para: Integer; const Key: string): Integer;
    procedure Range(Op: TJson; out First, Last: Integer);
    procedure RemoveParas(First, Last: Integer);
    procedure Replace(Op: TJson; out Count: Integer);
    procedure Shift(From, Delta: Integer);
    procedure WriteBlocks(Cur: Integer; Node: TMdNode; Before: Integer);
    procedure WriteSpans(Para: Integer; const Spans: TMdSpans; IsBold: Boolean = False);
    function Line(Para: Integer): string;
  protected
    { All paragraphs in the order of the document, with those in tables }
    function ParaCount: Integer; virtual; abstract;
    function ParaText(Para: Integer): string; virtual; abstract;
    { Such as "heading 1", "list", "table r1c2". Empty for a plain paragraph }
    function ParaNote(Para: Integer): string; virtual; abstract;
    { 0 for text, 1 to 9 for headings }
    function ParaLevel(Para: Integer): Integer; virtual; abstract;
    { The cell that a paragraph is in, or nil }
    function BoxOf(Para: Integer): Pointer; virtual; abstract;
    { The paragraph right behind in the same text, or -1 }
    function NextIn(Para: Integer): Integer; virtual; abstract;
    { The first and the last paragraph of the table around one }
    function TableSpan(Para: Integer; out First, Last: Integer): Boolean; virtual; abstract;
    { Places in a paragraph, in units of the document }
    function StartOf(Para: Integer): Integer; virtual; abstract;
    function EndOf(Para: Integer): Integer; virtual; abstract;
    function UnitsOf(const Text: string): Integer; virtual; abstract;
    function FindIn(Para: Integer; const Text: string; From: Integer; out First,
      Behind: Integer): Boolean; virtual; abstract;

    procedure SelectRange(Para1, Place1, Para2, Place2: Integer); virtual; abstract;
    { These work on what is selected, or at the caret. }
    procedure TypeText(const Text: string); virtual; abstract;
    procedure RemoveText; virtual; abstract;
    procedure Split; virtual; abstract;
    procedure MakeLink(const Address, Text: string); virtual; abstract;
    procedure PageBreak; virtual; abstract;
    { -1 for the title, 0 for text }
    procedure SetLevel(Level: Integer); virtual; abstract;
    procedure SetNamedStyle(const Name: string); virtual; abstract;
    function StyleNames: string; virtual; abstract;
    { 0 for none, 1 for bullets and 2 for numbers. Depth counts from 0. }
    procedure SetListKind(Kind, Depth: Integer); virtual; abstract;
    { The fields of format_text and format_paragraphs }
    procedure FormatLetters(Edit: TJson); virtual; abstract;
    procedure FormatLines(Edit: TJson); virtual; abstract;
    { Remembers how the text around a paragraph looks, and gives it to the selected one }
    procedure KeepBody(Para: Integer); virtual; abstract;
    procedure ApplyBody; virtual; abstract;
    { A table in place of the empty paragraph Cur. Cell is the first paragraph in it. Returns
      True when Cur is an empty paragraph behind the table then. }
    function InsertGrid(Rows, Cols: Integer; var Cur: Integer; out Cell: Integer): Boolean;
      virtual; abstract;
    procedure TableAction(const Action: string; Op: TJson); virtual; abstract;
    { Where the user is. False when nothing is selected }
    function Selected(out First, Last: Integer): Boolean; virtual; abstract;
    function SelectedText: string; virtual; abstract;
    { Every change between these is one step. }
    procedure BeginStep; virtual; abstract;
    procedure EndStep; virtual; abstract;
    { The text of the page, and not a header or a note }
    procedure GoToBody; virtual; abstract;

    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
  public
    constructor Create;
    function Context: string; override;
  end;

const
  { Stands for a picture, a formula and so on in the text that a model reads }
  ThingText = '[object]';
  TableActions = 'add_row_above|add_row_below|add_column_left|add_column_right|delete_row|' +
    'delete_column|delete_table|merge_cells|cell_color';

{ The rules that both kinds of documents share }
function TextRules: string;
{ The switches among the fields: 1 for on, 0 for off and -1 when it is not given }
function SwitchArg(Edit: TJson; const Key: string): Integer;

implementation

uses
  Office.Markdown.Blocks;

const
  OpLimit = 100;
  ReadLimit = 60000;

function TextRules: string;
begin
  Result :=
    '- Every paragraph has a number, from 0, in the order of the document; the paragraphs in ' +
    'the cells of a table count too. Each request carries the headings and what the user has ' +
    'selected. Read what you need with read_paragraphs before you change or judge it.'#10 +
    DataRule + #10 +
    '- When the user has selected something, "polish this", "translate" and the like mean the ' +
    'selected text. Widen it to the document only when the user clearly asks for that.'#10 +
    '- ' + ThingText + ' in a text stands for a picture, a formula, a table or a note. ' +
    'Rewriting such a paragraph as a whole would delete it, so use replace_text there.'#10 +
    '- Prefer replace_text for small changes and set_text for the wording of a paragraph: both ' +
    'keep its look. Use insert with Markdown for new content: headings, lists, tables, **bold** ' +
    'and *italic* become those of the document. Do not type numbers or signs of lists ' +
    'yourself.'#10 +
    '- Numbers in one call mean the paragraphs as they were before the call. After a call that ' +
    'added or removed paragraphs, the numbers are others: the result says how many there are ' +
    'now; read again before you go on.'#10 +
    '- Write a long document section by section in document order, one call for each section.'#10 +
    '- Never invent facts or numbers. In a form, fill in what the user has given, keep the ' +
    'labels, and ask for the rest in one question.'#10 +
    EditRule + #10 + TalkRule;
end;

function SwitchArg(Edit: TJson; const Key: string): Integer;
begin
  if HasArg(Edit, Key) then
    Result := Ord(BoolArg(Edit, Key))
  else
    Result := -1;
end;

constructor TAiTextSkill.Create;
begin
  inherited Create;
  AddTool('read_paragraphs', 'Read paragraphs in full, with their number and kind.',
    Fields(['*first int number of the first paragraph, from 0',
    'last int number of the last one; to the end of what fits when left out']));
  AddTool('find_text', 'Find the paragraphs that have a text.', Fields(['*text text']));
  AddTool('apply_ops', 'Edit the document with a list of operations, in order, as one step. ' +
    'replace_text {find, replace, first?, last?, all?}: inside of paragraphs, keeping the look. ' +
    'set_text {first, text}: the whole text of one paragraph. insert {after or before, ' +
    'markdown}: new paragraphs behind or before this one; after -1 is the start. delete {first, ' +
    'last?}: whole paragraphs. set_style {first, last?, style}: body, title, heading1 to ' +
    'heading6, or the name of a style. format_text {first, last?, find?, bold?, italic?, ' +
    'underline?, strike?, size?, font?, color?, highlight?}: with find only this text in them. ' +
    'format_paragraphs {first, last?, align?, line_spacing?, space_before?, space_after?, ' +
    'indent_left?, first_line?, list?, level?}: spaces in points, line_spacing in per cent. ' +
    'edit_table {first, action, to?, color?}: first is a paragraph in a cell; to is one in ' +
    'another cell, for merge_cells and to color several. page_break {before}.',
    Fields([ListField('*ops', ['*op replace_text|set_text|insert|delete|set_style|format_text|' +
      'format_paragraphs|edit_table|page_break', 'first int', 'last int', 'after int',
      'before int', 'to int', 'find text exactly as in the document', 'replace text',
      'all bool every place, not only the first', 'text text', 'markdown text', 'style text',
      'bold bool', 'italic bool', 'underline bool', 'strike bool', 'size num points',
      'font text', 'color text #RRGGBB', 'highlight text? #RRGGBB, null for none',
      'align left|center|right|justify', 'line_spacing num', 'space_before num',
      'space_after num', 'indent_left num', 'first_line num below 0 for a hanging one',
      'list none|bullets|numbers', 'level int of the list, from 0',
      'action ' + TableActions], OpLimit)]));
end;

function TAiTextSkill.Line(Para: Integer): string;
begin
  Result := ParaNote(Para);
  if Result <> '' then
    Result := ' (' + Result + ')';
  Result := '[' + IntToStr(Para) + ']' + Result + ' ' +
    StringReplace(ParaText(Para), #10, '\n', [rfReplaceAll]);
end;

function TAiTextSkill.Context: string;
var
  I, First, Last, Size: Integer;
  Text: string;
begin
  GoToBody;
  Result := Format('The document has %d paragraphs.', [ParaCount]);
  Text := '';
  Size := 0;
  for I := 0 to ParaCount - 1 do
  begin
    Inc(Size, Length(ParaText(I)) + 12);
    if (ParaLevel(I) > 0) and (Length(Text) < 8000) then
      Text := Text + Line(I) + #10;
  end;
  if Size < 8000 then
  begin
    Text := '';
    for I := 0 to ParaCount - 1 do
      Text := Text + Line(I) + #10;
    Result := Result + #10 + Quoted('document', TrimRight(Text));
  end
  else if Text <> '' then
    Result := Result + #10 + Quoted('headings', TrimRight(Text));
  if Selected(First, Last) then
    Result := Result + Format(#10'The user has selected text in paragraphs %d to %d.'#10,
      [First, Last]) + Quoted('selection', CutText(SelectedText, 6000))
  else if First >= 0 then
    Result := Result + Format(#10'The caret is in paragraph %d.', [First]);
end;

function TAiTextSkill.Now_(Para: Integer; const Key: string): Integer;
begin
  if (Para < 0) or (Para > High(FMap)) then
    raise EAiTool.CreateFmt('%s: there is no paragraph %d; the document had %d, from 0',
      [Key, Para, Length(FMap)]);
  Result := FMap[Para];
  if Result = -1 then
    raise EAiTool.CreateFmt('%s: paragraph %d was removed in this call', [Key, Para]);
  if Result < 0 then
    raise EAiTool.CreateFmt('%s: the table with paragraph %d was changed in this call; read it ' +
      'again and go on in another call', [Key, Para]);
end;

procedure TAiTextSkill.Range(Op: TJson; out First, Last: Integer);
begin
  First := NeedInt(Op, 'first');
  Last := IntArg(Op, 'last', First);
  if Last < First then
    raise EAiTool.Create('last must not be before first');
  First := Now_(First, 'first');
  Last := Now_(Last, 'last');
end;

{ Paragraphs behind From have moved, or some behind it are gone. }
procedure TAiTextSkill.Shift(From, Delta: Integer);
var
  I: Integer;
begin
  for I := 0 to High(FMap) do
    if FMap[I] > From then
      if FMap[I] <= From - Delta then
        FMap[I] := -1
      else
        Inc(FMap[I], Delta);
end;

procedure TAiTextSkill.RemoveParas(First, Last: Integer);
var
  Count, Next, I, Before: Integer;
begin
  if BoxOf(First) <> BoxOf(Last) then
    raise EAiTool.Create('the range begins and ends in different cells, or cuts a table. Use ' +
      'edit_table for tables.');
  Count := ParaCount;
  Next := NextIn(Last);
  Before := First - 1;
  while (Before >= 0) and (NextIn(Before) <> First) do
    Dec(Before);
  if Next >= 0 then
    SelectRange(First, StartOf(First), Next, StartOf(Next))
  else if Before >= 0 then
    SelectRange(Before, EndOf(Before), Last, EndOf(Last))
  else
    SelectRange(First, StartOf(First), Last, EndOf(Last));
  RemoveText;
  Count := Count - ParaCount;
  if Count > 0 then
    if (Next < 0) and (Before >= 0) then
      Shift(Before, -Count)
    else
      Shift(First - 1, -Count);
  for I := 0 to High(FMap) do
    if (FMap[I] = First) and (Next < 0) and (Before < 0) then
      FMap[I] := First;
end;

procedure TAiTextSkill.Replace(Op: TJson; out Count: Integer);
var
  First, Last, I, At, Behind, From: Integer;
  Find, New: string;
begin
  First := 0;
  Last := ParaCount - 1;
  if HasArg(Op, 'first') then
    Range(Op, First, Last);
  Find := NeedText(Op, 'find');
  New := TextArg(Op, 'replace');
  if Pos(#10, New) + Pos(#10, Find) > 0 then
    raise EAiTool.Create('replace_text works inside of one paragraph: no line ends');
  Count := 0;
  for I := First to Last do
  begin
    From := StartOf(I);
    while FindIn(I, Find, From, At, Behind) do
    begin
      SelectRange(I, At, I, Behind);
      if New = '' then
        RemoveText
      else
        TypeText(New);
      Inc(Count);
      if not BoolArg(Op, 'all') then
        Exit;
      From := At + UnitsOf(New);
    end;
  end;
  if Count = 0 then
    raise EAiTool.Create('the text to find is not there. It has to be exactly as in the ' +
      'document, and inside of one paragraph.');
end;

procedure TAiTextSkill.WriteSpans(Para: Integer; const Spans: TMdSpans; IsBold: Boolean);
var
  I, Start: Integer;
  Text: string;
  Edit: TJson;
  Marks: TMdMarks;
  Places: array of Integer;

  function WordsOfSpan(const Span: TMdSpan): string;
  begin
    case Span.Kind of
      skText, skMath: Result := Span.Text;
      skBreak: Result := #11;
      skImage: Result := Span.Text;
      skFootnote: Result := '[' + Span.Text + ']';
    else
      Result := '';
    end;
  end;

begin
  Text := '';
  SetLength(Places, Length(Spans));
  for I := 0 to High(Spans) do
  begin
    Places[I] := UnitsOf(Text);
    Text := Text + WordsOfSpan(Spans[I]);
  end;
  if Text = '' then
    Exit;
  SelectRange(Para, EndOf(Para), Para, EndOf(Para));
  Start := EndOf(Para);
  TypeText(Text);
  { From the last to the first, so that what a link changes does not move the others }
  for I := High(Spans) downto 0 do
  begin
    Text := WordsOfSpan(Spans[I]);
    if Text = '' then
      Continue;
    Marks := Spans[I].Marks;
    Edit := TJson.CreateObject;
    try
      if (mmBold in Marks) or IsBold then
        Edit.Put('bold', True);
      if mmItalic in Marks then
        Edit.Put('italic', True);
      if mmStrike in Marks then
        Edit.Put('strike', True);
      if mmHighlight in Marks then
        Edit.Put('highlight', '#FFFF00');
      if (Edit.Count = 0) and not Spans[I].IsLink then
        Continue;
      SelectRange(Para, Start + Places[I], Para, Start + Places[I] + UnitsOf(Text));
      if Edit.Count > 0 then
        FormatLetters(Edit);
      if Spans[I].IsLink and (Spans[I].Kind = skText) and (Copy(Spans[I].Link, 1, 4) = 'http')
      then
        MakeLink(Spans[I].Link, Text);
    finally
      Edit.Free;
    end;
  end;
end;

{ Writes the blocks into the empty paragraph Cur and new ones behind it. Before says how many
  paragraphs there were. }
procedure TAiTextSkill.WriteBlocks(Cur: Integer; Node: TMdNode; Before: Integer);
var
  IsFree: Boolean;

  { An empty paragraph for the next block }
  procedure Next;
  begin
    if not IsFree then
    begin
      SelectRange(Cur, EndOf(Cur), Cur, EndOf(Cur));
      Split;
      Cur := NextIn(Cur);
    end;
    IsFree := False;
    SelectRange(Cur, StartOf(Cur), Cur, EndOf(Cur));
    ApplyBody;
  end;

  procedure WriteText(const Text: string);
  var
    Spans: TMdSpans;
  begin
    SetLength(Spans, 1);
    Spans[0] := TextSpan(Text);
    WriteSpans(Cur, Spans);
  end;

  procedure WriteLines(const Text: string);
  var
    Lines: TStringList;
    I: Integer;
  begin
    Lines := TStringList.Create;
    try
      Lines.Text := Text;
      for I := 0 to Lines.Count - 1 do
      begin
        Next;
        WriteText(Lines[I]);
      end;
    finally
      Lines.Free;
    end;
  end;

  procedure Write(Block: TMdNode; Depth, List: Integer);
  var
    I, J, Cols, Cell: Integer;
    Child: TMdNode;
  begin
    case Block.Kind of
      nkDocument, nkQuote, nkFootnote:
        for I := 0 to Block.Count - 1 do
          Write(Block[I], Depth, List);
      nkHeading:
        begin
          Next;
          SetLevel(Block.Level);
          WriteSpans(Cur, Block.Spans);
        end;
      nkParagraph:
        begin
          if (Block.Parent <> nil) and (Block.Count = 0) and (Block.Spans = nil) then
            Exit;
          Next;
          if List > 0 then
            SetListKind(List, Depth);
          WriteSpans(Cur, Block.Spans);
        end;
      nkBullets, nkNumbers, nkTasks:
        for I := 0 to Block.Count - 1 do
          for J := 0 to Block[I].Count - 1 do
          begin
            Child := Block[I][J];
            if Child.Kind in ListKinds then
              Write(Child, Depth + 1, 0)
            else if J = 0 then
              Write(Child, Depth, 1 + Ord(Block.Kind = nkNumbers))
            else
              Write(Child, Depth, 0);
          end;
      nkCode, nkMath, nkHtml:
        WriteLines(Block.Text);
      nkRule: ;
      nkTable:
        begin
          Cols := 0;
          for I := 0 to Block.Count - 1 do
            Cols := Max(Cols, Block[I].Count);
          if Cols = 0 then
            Exit;
          Next;
          IsFree := InsertGrid(Block.Count, Cols, Cur, Cell);
          for I := 0 to Block.Count - 1 do
            for J := 0 to Block[I].Count - 1 do
              WriteSpans(Cell + I * Cols + J, Block[I][J].Spans, I = 0);
        end;
    end;
  end;

begin
  IsFree := True;
  Write(Node, 0, 0);
end;

function TAiTextSkill.DoOp(Op: TJson): string;
var
  Name, Text: string;
  First, Last, Count, I, At, Behind, Places, Key: Integer;
  Blocks: TMdNode;
begin
  Result := '';
  Name := NeedText(Op, 'op');
  Count := ParaCount;
  if Name = 'replace_text' then
  begin
    Replace(Op, Places);
    Result := Format('(%d replaced)', [Places]);
  end
  else if Name = 'insert' then
  begin
    Blocks := ParseMarkdown(StringReplace(NeedText(Op, 'markdown'), #13#10, #10,
      [rfReplaceAll]));
    try
      if HasArg(Op, 'before') or (IntArg(Op, 'after', -1) < 0) then
      begin
        First := 0;
        if HasArg(Op, 'before') then
          First := Now_(NeedInt(Op, 'before'), 'before')
        else if not HasArg(Op, 'after') then
          raise EAiTool.Create('insert needs after or before');
        KeepBody(First);
        if (Count = 1) and (ParaText(0) = '') then
          WriteBlocks(0, Blocks, Count)
        else
        begin
          SelectRange(First, StartOf(First), First, StartOf(First));
          Split;
          WriteBlocks(First, Blocks, Count);
          Shift(First - 1, ParaCount - Count);
        end;
      end
      else
      begin
        Key := NeedInt(Op, 'after');
        First := Now_(Key, 'after');
        KeepBody(First);
        { Behind what was put there before in this call }
        for I := 1 to FBehind[Key] do
          if NextIn(First) >= 0 then
            First := NextIn(First);
        if (Count = 1) and (ParaText(0) = '') then
          WriteBlocks(0, Blocks, Count)
        else
        begin
          I := 0;
          At := First;
          while NextIn(At) >= 0 do
          begin
            Inc(I);
            At := NextIn(At);
          end;
          SelectRange(First, EndOf(First), First, EndOf(First));
          Split;
          WriteBlocks(NextIn(First), Blocks, Count);
          Shift(First, ParaCount - Count);
          At := First;
          while NextIn(At) >= 0 do
          begin
            Dec(I);
            At := NextIn(At);
          end;
          Inc(FBehind[Key], -I);
        end;
      end;
    finally
      Blocks.Free;
    end;
  end
  else if Name = 'page_break' then
  begin
    First := Now_(NeedInt(Op, 'before'), 'before');
    SelectRange(First, StartOf(First), First, StartOf(First));
    PageBreak;
    Shift(First - 1, ParaCount - Count);
  end
  else if Name = 'edit_table' then
  begin
    First := Now_(NeedInt(Op, 'first'), 'first');
    if not TableSpan(First, At, Behind) then
      raise EAiTool.CreateFmt('paragraph %d is not in a table', [NeedInt(Op, 'first')]);
    Last := First;
    if HasArg(Op, 'to') then
    begin
      Last := Now_(NeedInt(Op, 'to'), 'to');
      if (Last < At) or (Last > Behind) then
        raise EAiTool.Create('to must be in the same table');
    end;
    SelectRange(First, StartOf(First), Last, EndOf(Last));
    Text := NeedText(Op, 'action');
    TableAction(Text, Op);
    if Text <> 'cell_color' then
      for I := 0 to High(FMap) do
        if FMap[I] > Behind then
          Inc(FMap[I], ParaCount - Count)
        else if FMap[I] >= At then
          FMap[I] := -2;
  end
  else
  begin
    Range(Op, First, Last);
    if Name = 'delete' then
      RemoveParas(First, Last)
    else if Name = 'set_text' then
    begin
      SelectRange(First, StartOf(First), First, EndOf(First));
      Text := StringReplace(TextArg(Op, 'text'), #13, '', [rfReplaceAll]);
      if Pos(ThingText, ParaText(First)) > 0 then
        raise EAiTool.Create('this paragraph has an object that would be deleted. Use ' +
          'replace_text.');
      if Text = '' then
        RemoveText
      else
        TypeText(Text);
      Shift(First, ParaCount - Count);
    end
    else if Name = 'format_text' then
    begin
      Text := TextArg(Op, 'find');
      if Text = '' then
      begin
        SelectRange(First, StartOf(First), Last, EndOf(Last));
        FormatLetters(Op);
      end
      else
      begin
        Places := 0;
        for I := First to Last do
        begin
          Key := StartOf(I);
          while FindIn(I, Text, Key, At, Behind) do
          begin
            SelectRange(I, At, I, Behind);
            FormatLetters(Op);
            Inc(Places);
            Key := Behind;
          end;
        end;
        if Places = 0 then
          raise EAiTool.Create('the text to find is not there');
        Result := Format('(%d places)', [Places]);
      end;
    end
    else if (Name = 'set_style') or (Name = 'format_paragraphs') then
    begin
      SelectRange(First, StartOf(First), Last, EndOf(Last));
      if Name = 'format_paragraphs' then
      begin
        FormatLines(Op);
        if HasArg(Op, 'list') then
        begin
          Text := TextArg(Op, 'list');
          SetListKind(Ord(Text = 'bullets') + 2 * Ord(Text = 'numbers'), IntArg(Op, 'level', 0));
        end;
        Exit;
      end;
      Text := NeedText(Op, 'style');
      if SameText(Text, 'body') then
        SetLevel(0)
      else if SameText(Text, 'title') then
        SetLevel(-1)
      else if (Length(Text) = 8) and SameText(Copy(Text, 1, 7), 'heading') and
        (Text[8] in ['1'..'6']) then
        SetLevel(Ord(Text[8]) - Ord('0'))
      else
        SetNamedStyle(Text);
    end
    else
      raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
  end;
end;

procedure TAiTextSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  I, First, Last, Done, Count: Integer;
  Text, Find, Before: string;
begin
  GoToBody;
  if Name = 'read_paragraphs' then
  begin
    First := NeedInt(Input, 'first');
    Last := Min(IntArg(Input, 'last', MaxInt), ParaCount - 1);
    if (First < 0) or (First > Last) then
      raise EAiTool.CreateFmt('there is no paragraph %d: the document has %d, from 0',
        [First, ParaCount]);
    Text := '';
    for I := First to Last do
    begin
      Text := Text + Line(I) + #10;
      if (Length(Text) > ReadLimit) and (I < Last) then
      begin
        Text := Text + Format('(cut: go on with paragraph %d)', [I + 1]);
        Last := I;
        Break;
      end;
    end;
    Answer.Output := Quoted('document', TrimRight(Text));
    Answer.Summary := Format('본문 읽기 (문단 %d~%d)', [First + 1, Last + 1]);
  end
  else if Name = 'find_text' then
  begin
    Find := AnsiLowerCase(NeedText(Input, 'text'));
    Text := '';
    Count := 0;
    for I := 0 to ParaCount - 1 do
      if Pos(Find, AnsiLowerCase(ParaText(I))) > 0 then
      begin
        Inc(Count);
        if Count <= 100 then
          Text := Text + CutText(Line(I), 400) + #10;
      end;
    Answer.Output := Format('Found in %d paragraphs; the first 100 are listed.'#10, [Count]) +
      Quoted('document', TrimRight(Text));
    Answer.Summary := Format('찾기: 문단 %d개', [Count]);
  end
  else if Name = 'apply_ops' then
  begin
    SetLength(FMap, ParaCount);
    SetLength(FBehind, ParaCount);
    for I := 0 to High(FMap) do
    begin
      FMap[I] := I;
      FBehind[I] := 0;
    end;
    Before := Mark;
    BeginStep;
    try
      Answer := RunEdits(Input, 'ops', OpLimit, DoOp, Done);
    finally
      EndStep;
    end;
    Answer.HasChanged := (Mark <> Before) and (Done > 0);
    if Answer.HasChanged then
      Stepped
    else if Mark <> Before then
      { Otherwise the user would undo a step in which nothing happened. }
      UndoStep;
    Answer.Output := Answer.Output + Format(#10'The document now has %d paragraphs.',
      [ParaCount]);
    Answer.Summary := Format('문서 편집 %d건', [Done]);
  end
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
