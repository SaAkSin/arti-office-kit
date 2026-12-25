{ What a model can do with a document in Markdown. It works on the text of the file, so that the
  blocks that it leaves alone stay as they are written. }
unit Office.Ai.Markdown;

interface

uses
  SysUtils, Classes, Contnrs, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Markdown.Types, Office.Markdown.Blocks, Office.Markdown.Writer, Office.Markdown.Edit,
  Office.MarkdownView;

type
  { The text of a file in pieces: blocks, and what is between them }
  TMarkdownPieces = class
  private
    FEnvelope: TMdEnvelope;
    FTokens: TObjectList;
    FBlocks: array of Integer;
    function GetToken(Index: Integer): TMdToken;
  public
    constructor Create(const Text: string);
    destructor Destroy; override;
    { What a model may see of a block: texts that the user has hidden are only names. }
    function Shown(Index: Integer): string;
    function IsHidden(Index: Integer): Boolean;
    function Raw(Index: Integer): string;
    function Kind(Index: Integer): string;
    function Count: Integer;
    property Envelope: TMdEnvelope read FEnvelope;
  end;

  TMarkdownSkill = class(TAiEditorSkill)
  private
    FView: TOfficeMarkdownView;
    FPieces: TMarkdownPieces;
    { For each block before the call: what stands there now, and what comes before it. The entry
      behind the last is for the end. }
    FTexts, FBefore: array of string;
    FKept: array of Boolean;
    FProperties: string;
    FSetsProperties: Boolean;
    function DoOp(Op: TJson): string;
    procedure Range(Op: TJson; out First, Last: Integer);
    procedure Refuse(First, Last: Integer);
    procedure SelectedBlocks(out First, Last: Integer);
    function Source: string;
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TOfficeMarkdownView);
    destructor Destroy; override;
    function Prompt: string; override;
    function Context: string; override;
  end;

{ The text of a file, with only names for what the user has hidden. Raises EAiTool when it is
  not sure what is hidden. }
function ShownMarkdown(const Text: string): string;

implementation

const
  HiddenMark = 'data-redaction';
  OpLimit = 100;

{ TMarkdownPieces }

constructor TMarkdownPieces.Create(const Text: string);
var
  I: Integer;
begin
  inherited Create;
  FEnvelope := SplitEnvelope(Text);
  FTokens := ParseBlocks(FEnvelope.Body);
  for I := 0 to FTokens.Count - 1 do
    if TMdToken(FTokens[I]).Kind <> tkSpace then
    begin
      SetLength(FBlocks, Length(FBlocks) + 1);
      FBlocks[High(FBlocks)] := I;
    end;
end;

destructor TMarkdownPieces.Destroy;
begin
  FTokens.Free;
  inherited;
end;

function TMarkdownPieces.Count: Integer;
begin
  Result := Length(FBlocks);
end;

function TMarkdownPieces.GetToken(Index: Integer): TMdToken;
begin
  Result := TMdToken(FTokens[FBlocks[Index]]);
end;

function TMarkdownPieces.Raw(Index: Integer): string;
begin
  Result := GetToken(Index).Raw;
end;

function TMarkdownPieces.IsHidden(Index: Integer): Boolean;
begin
  Result := Pos(HiddenMark, LowerCase(Raw(Index))) > 0;
end;

function TMarkdownPieces.Kind(Index: Integer): string;
var
  Node: TMdNode;
begin
  if GetToken(Index).Kind = tkDefinition then
    Exit('definition');
  if GetToken(Index).Nodes.Count = 0 then
    Exit('text');
  Node := TMdNode(GetToken(Index).Nodes[0]);
  case Node.Kind of
    nkHeading: Result := 'heading' + IntToStr(Node.Level);
    nkQuote: Result := 'quote';
    nkBullets: Result := 'bullets';
    nkNumbers: Result := 'numbers';
    nkTasks: Result := 'tasks';
    nkCode: Result := 'code';
    nkRule: Result := 'rule';
    nkTable: Result := 'table';
    nkFootnote: Result := 'footnote';
    nkMath: Result := 'math';
    nkHtml: Result := 'html';
  else
    Result := 'paragraph';
  end;
end;

{ Puts names in place of what is hidden. Returns how many there were. }
function HideIn(Node: TMdNode): Integer;
var
  I, Used: Integer;
  Name: string;
begin
  Result := 0;
  Used := 0;
  Name := '';
  for I := 0 to High(Node.Spans) do
  begin
    if mmRedact in Node.Spans[I].Marks then
    begin
      Inc(Result);
      { Neighbours of the same kind are one hidden text. }
      if (Used > 0) and (Name = Node.Spans[I].Reason) and (Name <> '') then
        Continue;
      Name := Node.Spans[I].Reason;
      Node.Spans[Used] := TextSpan('{{' + Name + '}}');
    end
    else
    begin
      Name := '';
      Node.Spans[Used] := Node.Spans[I];
    end;
    Inc(Used);
  end;
  SetLength(Node.Spans, Used);
  for I := 0 to Node.Count - 1 do
    Inc(Result, HideIn(Node[I]));
end;

function CountText(const Part, Text: string): Integer;
var
  At: Integer;
begin
  Result := 0;
  At := Pos(Part, Text);
  while At > 0 do
  begin
    Inc(Result);
    At := Pos(Part, Text, At + Length(Part));
  end;
end;

function TMarkdownPieces.Shown(Index: Integer): string;
var
  I, Hidden: Integer;
  Node: TMdNode;
begin
  if not IsHidden(Index) then
    Exit(TrimRight(Raw(Index)));
  Result := '';
  Hidden := 0;
  for I := 0 to GetToken(Index).Nodes.Count - 1 do
  begin
    Node := TMdNode(GetToken(Index).Nodes[I]).Clone;
    try
      Inc(Hidden, HideIn(Node));
      if I > 0 then
        Result := Result + #10#10;
      Result := Result + TrimRight(WriteNode(Node));
    finally
      Node.Free;
    end;
  end;
  if (Hidden < CountText(HiddenMark, LowerCase(Raw(Index)))) or
    (Pos(HiddenMark, LowerCase(Result)) > 0) then
    raise EAiTool.Create('This document hides a text in a way that cannot be read safely, so ' +
      'it is not read at all. Tell the user.');
end;

function ShownMarkdown(const Text: string): string;
var
  Pieces: TMarkdownPieces;
  I: Integer;
begin
  if Pos(HiddenMark, LowerCase(Text)) = 0 then
    Exit(Text);
  Pieces := TMarkdownPieces.Create(Text);
  try
    Result := '';
    if Pos(HiddenMark, LowerCase(Pieces.Envelope.Properties)) = 0 then
      Result := Pieces.Envelope.Properties;
    for I := 0 to Pieces.Count - 1 do
      Result := Result + Pieces.Shown(I) + #10#10;
  finally
    Pieces.Free;
  end;
end;

{ TMarkdownSkill }

constructor TMarkdownSkill.Create(View: TOfficeMarkdownView);
begin
  inherited Create;
  FView := View;
  AddTool('get_document_context', 'Read the list of blocks again: number, kind and the first ' +
    'words of each, and what the user has selected.', Fields([]));
  AddTool('read_blocks', 'Read blocks in full, as Markdown.', Fields([
    '*startIndex int number of the first block, from 0',
    'endIndex int number of the last block; the same as the first when left out']));
  AddTool('apply_ops', 'Edit the document with a list of operations, as one step. Every number ' +
    'is that of a block as shown before the call, whatever the operations before did. ' +
    'replace_text {find, replace, first?, last?, all?}: a small change inside blocks that keeps ' +
    'everything around it. replace_blocks {first, last?, markdown}. insert {after, markdown}: ' +
    'behind this block, -1 for the start. delete {first, last?}. move {first, last?, after}. ' +
    'set_frontmatter {text}: the YAML at the top without its --- lines, empty to remove it.',
    Fields([ListField('*ops', [
      '*op replace_text|replace_blocks|insert|delete|move|set_frontmatter',
      'first int', 'last int', 'after int', 'find text exactly as it is in the Markdown',
      'replace text', 'all bool every place, not only the first', 'markdown text',
      'text text'], OpLimit)]));
end;

destructor TMarkdownSkill.Destroy;
begin
  FPieces.Free;
  inherited;
end;

function TMarkdownSkill.Prompt: string;
begin
  Result := 'You are the writing assistant inside Arti Office Markdown, an editor for documents ' +
    'in Markdown. You read and edit the open document with tools that name its blocks by ' +
    'number, from 0.'#10#10 +
    '- Allowed is GitHub Markdown: headings, paragraphs, **bold**, *italic*, ~~strike~~, ' +
    '==highlight==, `code`, links, images, lists, task lists, quotes, fenced code, tables, ' +
    'rules, footnotes with their definition, and math as $…$ and $$…$$. Never write HTML. ' +
    'There are no colors, fonts, sizes or alignment of text; explain that when the user asks ' +
    'for them.'#10 +
    DataRule + #10 +
    '- {{name}} in the text stands for something the user has hidden from you. Do not guess ' +
    'it. Blocks with it cannot be replaced or moved, only changed around it with ' +
    'replace_text.'#10 +
    '- The state before each message lists every block with its first words. Use read_blocks ' +
    'when you need the full text.'#10 +
    '- When the user has selected something, "polish this", "translate" and the like mean the ' +
    'selected blocks. Widen it to the document only when the user clearly asks for that.'#10 +
    '- Prefer replace_text for small changes: it keeps the text around it. Use replace_blocks ' +
    'for a rewrite, and insert for new text. After blocks were added or removed the numbers are ' +
    'others: call get_document_context.'#10 +
    '- Write a long document section by section in document order, one call for each section. ' +
    'One "#" title, "##" sections, tables for comparisons.'#10 +
    '- Never invent facts or numbers. In a form, fill the placeholders that the user has given ' +
    'values for, and ask for the others in one question.'#10 +
    EditRule + #10 + TalkRule;
end;

function TMarkdownSkill.Source: string;
begin
  Result := FView.Editor.Save;
end;

function TMarkdownSkill.Mark: string;
begin
  Result := HashText(Source);
end;

procedure TMarkdownSkill.UndoStep;
begin
  FView.Editor.Undo;
end;

{ The numbers of the pieces that the selection is in. The editor counts a list with several
  nodes as several blocks. }
procedure TMarkdownSkill.SelectedBlocks(out First, Last: Integer);
var
  A, B: TMdPlace;
  Top, Bottom, I, Node, Nodes: Integer;
begin
  First := -1;
  Last := -1;
  FView.Editor.GetSelection(A, B);
  Top := FView.Editor.TopIndex(A.Leaf);
  Bottom := FView.Editor.TopIndex(B.Leaf);
  Node := 0;
  for I := 0 to FPieces.Count - 1 do
  begin
    Nodes := FPieces.GetToken(I).Nodes.Count;
    if (Nodes > 0) and (Node + Nodes > Top) and (Node <= Bottom) then
    begin
      if First < 0 then
        First := I;
      Last := I;
    end;
    Inc(Node, Nodes);
  end;
end;

function TMarkdownSkill.Context: string;
var
  I, First, Last: Integer;
  List: string;
begin
  FreeAndNil(FPieces);
  FPieces := TMarkdownPieces.Create(Source);
  List := '';
  for I := 0 to FPieces.Count - 1 do
  begin
    if I >= 400 then
    begin
      List := List + Format('(+%d more blocks; read them with read_blocks)'#10,
        [FPieces.Count - I]);
      Break;
    end;
    List := List + Format('%d | %s | %s'#10, [I, FPieces.Kind(I), ShortLine(FPieces.Shown(I))]);
  end;
  Result := Format('The document has %d blocks (index | kind | first words).'#10,
    [FPieces.Count]) + Quoted('blocks', TrimRight(List));
  if FPieces.Envelope.Properties <> '' then
    if Pos(HiddenMark, LowerCase(FPieces.Envelope.Properties)) = 0 then
      Result := Result + #10 + Quoted('frontmatter', FView.Editor.PropertiesText);
  SelectedBlocks(First, Last);
  if FView.Editor.HasSelection then
  begin
    Result := Result + Format(#10'The user has selected text in blocks %d to %d.',
      [First, Last]);
    for I := First to Last do
      if (I >= 0) and FPieces.IsHidden(I) then
        Exit;
    Result := Result + #10 + Quoted('selection', CutText(FView.Editor.SelectedText, 6000));
  end
  else if First >= 0 then
    Result := Result + Format(#10'The caret is in block %d.', [First]);
end;

procedure TMarkdownSkill.Range(Op: TJson; out First, Last: Integer);
begin
  First := NeedInt(Op, 'first');
  Last := IntArg(Op, 'last', First);
  if (First < 0) or (Last >= FPieces.Count) or (Last < First) then
    raise EAiTool.CreateFmt('there are no blocks %d to %d: the document had %d, from 0',
      [First, Last, FPieces.Count]);
end;

procedure TMarkdownSkill.Refuse(First, Last: Integer);
var
  I: Integer;
begin
  for I := First to Last do
  begin
    if FPieces.IsHidden(I) then
      raise EAiTool.CreateFmt('block %d has a text that the user has hidden. Only ' +
        'replace_text works there.', [I]);
    if not FKept[I] then
      raise EAiTool.CreateFmt('block %d was already replaced, removed or moved in this call',
        [I]);
  end;
end;

{ Markdown as whole blocks, with an empty line behind }
function AsBlocks(const Text: string): string;
begin
  Result := StringReplace(Text, #13#10, #10, [rfReplaceAll]);
  while (Result <> '') and (Result[1] = #10) do
    Delete(Result, 1, 1);
  Result := TrimRight(Result);
  if Result <> '' then
    Result := Result + #10#10;
end;

function TMarkdownSkill.DoOp(Op: TJson): string;
var
  Name, Find, New, Part: string;
  First, Last, After, I, At, Count: Integer;
begin
  Result := '';
  Name := NeedText(Op, 'op');
  if Name = 'replace_text' then
  begin
    First := 0;
    Last := FPieces.Count - 1;
    if HasArg(Op, 'first') then
      Range(Op, First, Last);
    Find := NeedText(Op, 'find');
    New := TextArg(Op, 'replace');
    if (Pos(HiddenMark, LowerCase(New)) > 0) or (Pos('{{', Find) > 0) and
      (Pos('}}', Find) > 0) and FPieces.IsHidden(First) then
      raise EAiTool.Create('a hidden text cannot be changed');
    Count := 0;
    for I := First to Last do
    begin
      Part := FTexts[I];
      At := Pos(Find, Part);
      while At > 0 do
      begin
        { What is hidden is not even confirmed to be there. }
        if FPieces.IsHidden(I) and (Pos(Find, FPieces.Shown(I)) = 0) then
          Break;
        Part := Copy(Part, 1, At - 1) + New + Copy(Part, At + Length(Find), MaxInt);
        Inc(Count);
        if not BoolArg(Op, 'all') then
          Break;
        At := Pos(Find, Part, At + Length(New));
      end;
      if CountText(HiddenMark, Part) <> CountText(HiddenMark, FTexts[I]) then
        raise EAiTool.Create('a hidden text cannot be changed');
      FTexts[I] := Part;
      if (Count > 0) and not BoolArg(Op, 'all') then
        Break;
    end;
    if Count = 0 then
      raise EAiTool.Create('the text to find is not there. It has to be exactly as in the ' +
        'Markdown that read_blocks shows.');
    Exit(Format('(%d replaced)', [Count]));
  end;
  if Name = 'insert' then
  begin
    After := NeedInt(Op, 'after');
    if (After < -1) or (After >= FPieces.Count) then
      raise EAiTool.CreateFmt('there is no block %d', [After]);
    FBefore[After + 1] := FBefore[After + 1] + AsBlocks(NeedText(Op, 'markdown'));
    Exit;
  end;
  if Name = 'set_frontmatter' then
  begin
    if Pos(HiddenMark, LowerCase(FPieces.Envelope.Properties)) > 0 then
      raise EAiTool.Create('the properties have a hidden text');
    FProperties := TextArg(Op, 'text');
    FSetsProperties := True;
    Exit;
  end;
  Range(Op, First, Last);
  Refuse(First, Last);
  if Name = 'replace_blocks' then
  begin
    FTexts[First] := AsBlocks(NeedText(Op, 'markdown'));
    for I := First + 1 to Last do
      FTexts[I] := '';
  end
  else if Name = 'delete' then
    for I := First to Last do
      FTexts[I] := ''
  else if Name = 'move' then
  begin
    After := NeedInt(Op, 'after');
    if (After < -1) or (After >= FPieces.Count) then
      raise EAiTool.CreateFmt('there is no block %d', [After]);
    if (After >= First - 1) and (After <= Last) then
      raise EAiTool.Create('the blocks are there already');
    Part := '';
    for I := First to Last do
    begin
      Part := Part + AsBlocks(FTexts[I]);
      FTexts[I] := '';
    end;
    FBefore[After + 1] := FBefore[After + 1] + Part;
  end
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
  for I := First to Last do
    FKept[I] := False;
end;

procedure TMarkdownSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  I, First, Last, Done, Block: Integer;
  Before, Body, Text: string;
  Envelope: TMdEnvelope;

  procedure Put(const Part: string);
  begin
    if Part = '' then
      Exit;
    { A block that was the last of the file may have no line end. }
    if (Body <> '') and (Copy(Body, Length(Body) - 1, 2) <> #10#10) and
      ((FBefore[Block] <> '') or not FKept[Block - 1 + Ord(Block = 0)]) then
      Body := TrimRight(Body) + #10#10;
    Body := Body + Part;
  end;

begin
  if Name = 'get_document_context' then
  begin
    Answer.Output := Context;
    Answer.Summary := '문서 구조 읽기';
    Exit;
  end;
  Before := Source;
  FreeAndNil(FPieces);
  FPieces := TMarkdownPieces.Create(Before);
  if Name = 'read_blocks' then
  begin
    First := NeedInt(Input, 'startIndex');
    Last := IntArg(Input, 'endIndex', First);
    if Last >= FPieces.Count then
      Last := FPieces.Count - 1;
    if (First < 0) or (First > Last) then
      raise EAiTool.CreateFmt('there is no block %d: the document has %d, from 0',
        [First, FPieces.Count]);
    Text := '';
    for I := First to Last do
    begin
      Text := Text + Format('[block %d]'#10, [I]) + FPieces.Shown(I) + #10#10;
      if (Length(Text) > 60000) and (I < Last) then
      begin
        Text := Text + Format('(cut: go on with block %d)', [I + 1]);
        Break;
      end;
    end;
    Answer.Output := Quoted('markdown', TrimRight(Text));
    Answer.Summary := Format('본문 읽기 (블록 %d~%d)', [First + 1, Last + 1]);
    Exit;
  end;
  if Name <> 'apply_ops' then
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
  SetLength(FTexts, FPieces.Count + 1);
  SetLength(FBefore, FPieces.Count + 1);
  SetLength(FKept, FPieces.Count + 1);
  for I := 0 to FPieces.Count do
  begin
    FBefore[I] := '';
    FKept[I] := True;
    FTexts[I] := '';
    if I < FPieces.Count then
      FTexts[I] := FPieces.Raw(I);
  end;
  FSetsProperties := False;
  Answer := RunEdits(Input, 'ops', OpLimit, DoOp, Done);
  Answer.Summary := Format('문서 편집 %d건', [Done]);
  Answer.HasChanged := False;
  if Done = 0 then
    Exit;
  Envelope := FPieces.Envelope;
  if FSetsProperties then
  begin
    FProperties := Trim(StringReplace(FProperties, #13#10, #10, [rfReplaceAll]));
    Envelope.Properties := '';
    if FProperties <> '' then
      Envelope.Properties := '---'#10 + FProperties + #10'---'#10#10;
  end;
  Body := '';
  Block := 0;
  for I := 0 to FPieces.FTokens.Count - 1 do
    if TMdToken(FPieces.FTokens[I]).Kind = tkSpace then
    begin
      if (Block = 0) or FKept[Block - 1] or (Copy(Body, Length(Body) - 1, 2) <> #10#10) then
        Body := Body + TMdToken(FPieces.FTokens[I]).Raw;
    end
    else
    begin
      Put(FBefore[Block]);
      Put(FTexts[Block]);
      Inc(Block);
    end;
  Put(FBefore[Block]);
  Text := JoinEnvelope(Envelope, Body);
  if Text <> Before then
  begin
    FView.Editor.ReplaceDocument(Text);
    Stepped;
    Answer.HasChanged := True;
  end;
  FreeAndNil(FPieces);
  FPieces := TMarkdownPieces.Create(Source);
  Answer.Output := Answer.Output + Format(#10'The document now has %d blocks.', [FPieces.Count]);
end;

end.
