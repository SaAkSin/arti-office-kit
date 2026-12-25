{ What a model can do with a book }
unit Office.Ai.Epubs;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Epub.Chapter, Office.Epub.Book, Office.EpubView;

type
  TAiNumbers = array of Integer;

  { The user has asked for a book in another language. Chapters count from 0; none is all. }
  TBookTranslationEvent = procedure(Sender: TObject; const Language: string;
    const Chapters: TAiNumbers) of object;

  TEpubSkill = class(TAiEditorSkill)
  private
    FView: TEpubView;
    FOnTranslate: TBookTranslationEvent;
    function Book: TEpubBook;
    function ChapterArg(Input: TJson): Integer;
    function BlockArg(Input: TJson; Tree: TEpubChapter): Integer;
    function DoOp(Op: TJson): string;
    procedure Edit(Input: TJson; var Answer: TAiToolAnswer);
    procedure ReadChapter(Input: TJson; var Answer: TAiToolAnswer);
    function ReadBook: string;
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TEpubView);
    function Prompt: string; override;
    function Context: string; override;
    { Shows the window for translating. Without it the tool says that it cannot be done. }
    property OnTranslate: TBookTranslationEvent read FOnTranslate write FOnTranslate;
  end;

{ The title of a chapter in the table of contents, or nothing }
function ChapterTitle(Book: TEpubBook; Index: Integer): string;

implementation

const
  OpLimit = 200;
  ChapterChars = 24000;
  HitLimit = 50;

function ChapterTitle(Book: TEpubBook; Index: Integer): string;
var
  I: Integer;
begin
  for I := 0 to Book.TocCount - 1 do
    if Book.Toc[I].Chapter = Index then
      Exit(ShortLine(Book.Toc[I].Title, 200));
  Result := '';
end;

constructor TEpubSkill.Create(View: TEpubView);
begin
  inherited Create;
  FView := View;
  AddTool('read_book', 'Read the title, the language, the chapters with their numbers and ' +
    'lengths, and the table of contents.', Fields([]));
  AddTool('read_chapter', 'Read the blocks of one chapter as "number kind| text", the text in ' +
    'the notation of blocks. A long chapter comes in parts: go on with the "from" that the ' +
    'result gives.', Fields(['*chapter int from 1', 'from int the first block, from 1']));
  AddTool('find_text', 'Find a phrase in the whole book. Case is ignored.',
    Fields(['*query text']));
  AddTool('edit_blocks', 'Change blocks as one step, all or nothing. replace {chapter, block, ' +
    'text}: keep every placeholder of the block. insert_after {chapter, block, text}: a new ' +
    'block of the same kind, with <b>, <i> and <br/> only. delete {chapter, block}. The last ' +
    'two work on p, h1 to h6, li, blockquote and div only. Block numbers are those from before ' +
    'the call for all ops.',
    Fields([ListField('*ops', ['*op replace|insert_after|delete', '*chapter int from 1',
      '*block int from 1, as read_chapter gives it', 'text text'], OpLimit)]));
  AddTool('start_book_translation', 'Open the window for translating the book into a new file. ' +
    'The user confirms there which chapters, which AI and how many calls. Nothing is translated ' +
    'yet when this returns.', Fields(['*lang text code of the language, such as ko, en, ja, ' +
      'zh or zh-TW', 'chapters nums only when the user named some, from 1']));
end;

function TEpubSkill.Book: TEpubBook;
begin
  Result := FView.Book;
end;

function TEpubSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office EPUB, an editor for e-books. The user ' +
    'reads a book and can ask you about it, or have you change its text.'#10#10 +
    '- Chapters are numbered from 1 in the order of reading. A chapter is a list of blocks: ' +
    'paragraphs, headings, items of lists, cells and captions. Call read_book for the list of ' +
    'chapters, read_chapter for the text of one, and find_text to look for a phrase.'#10 +
    DataRule + #10 +
    '- Text of blocks is in a small notation: <b>…</b> is bold, <i>…</i> italic, <br/> a line ' +
    'break. All else, such as links, notes, ruby and pictures, is a numbered placeholder: ' +
    '<xN>…</xN> or <xN/>. The letters &, < and > are written &amp;, &lt; and &gt;.'#10 +
    '- When you replace a text, keep every placeholder of the block: the same numbers and ' +
    'kinds, each once and properly nested. You may change the words within and move them.'#10 +
    '- Read a block before you replace it, and change only what the user asked for.'#10 +
    '- Some chapters cannot be changed; read_book marks them. Tell the user so.'#10 +
    '- Never translate the whole book or much of it in the chat or with edit_blocks. When the ' +
    'user wants that, call start_book_translation. It only opens a window: never say that the ' +
    'book was translated, and never call it unasked. A short passage can be translated in your ' +
    'reply.'#10 + EditRule + #10 + TalkRule;
end;

function TEpubSkill.Context: string;
begin
  Result := Format('The book has %d chapters.', [Book.ChapterCount]);
  if Book.IsFixed then
    Result := Result + ' All pages are laid out by hand, so its text cannot be changed or ' +
      'translated.';
  Result := Result + #10 + Quoted('title', Book.Title);
  if Book.ChapterCount > 0 then
    Result := Result + Format(#10'On the screen: chapter %d, block %d.'#10,
      [FView.Chapter + 1, FView.FrontPlace.Block + 1]) +
      Quoted('chapter_title', ChapterTitle(Book, FView.Chapter));
  if FView.HasSelection then
    Result := Result + #10 + Quoted('selection', CutText(FView.SelectedText, 4000));
end;

function TEpubSkill.Mark: string;
var
  I: Integer;
  Sum: Int64;
begin
  Sum := 0;
  for I := 0 to Book.ChapterCount - 1 do
    Sum := Sum + Book.VersionOf(I);
  Result := IntToStr(Sum) + ' ' + Book.UndoName;
end;

procedure TEpubSkill.UndoStep;
begin
  FView.Undo;
end;

function TEpubSkill.ReadBook: string;
var
  I: Integer;
  Line: string;
begin
  Result := 'title: ' + Book.Title + #10'author: ' + Book.Creator + #10'language: ' +
    Book.Language + #10'chapters:'#10;
  for I := 0 to Book.ChapterCount - 1 do
  begin
    Line := Format('%d. %s (%d letters)', [I + 1, ChapterTitle(Book, I),
      Length(UTF8Decode(ChapterText(Book.SourceOf(I))))]);
    if Book.WhyLocked(I) <> '' then
      Line := Line + ' [cannot be changed]';
    Result := Result + Line + #10;
  end;
  Result := Result + 'contents:'#10;
  for I := 0 to Min(Book.TocCount, 500) - 1 do
    Result := Result + StringOfChar(' ', 2 * Max(0, Book.Toc[I].Depth - 1)) +
      Format('- %s (chapter %d)'#10, [ShortLine(Book.Toc[I].Title, 200),
        Book.Toc[I].Chapter + 1]);
  Result := Quoted('book', TrimRight(Result));
end;

function TEpubSkill.ChapterArg(Input: TJson): Integer;
begin
  Result := NeedInt(Input, 'chapter') - 1;
  if (Result < 0) or (Result >= Book.ChapterCount) then
    raise EAiTool.CreateFmt('there is no chapter %d: there are %d', [Result + 1,
      Book.ChapterCount]);
end;

function TEpubSkill.BlockArg(Input: TJson; Tree: TEpubChapter): Integer;
begin
  Result := NeedInt(Input, 'block') - 1;
  if (Result < 0) or (Result > High(Tree.Blocks)) then
    raise EAiTool.CreateFmt('there is no block %d in this chapter: there are %d',
      [Result + 1, Length(Tree.Blocks)]);
end;

procedure TEpubSkill.ReadChapter(Input: TJson; var Answer: TAiToolAnswer);
var
  Chapter, I, From: Integer;
  Tree: TEpubChapter;
  Text: string;
begin
  Chapter := ChapterArg(Input);
  Tree := Book.Tree(Chapter);
  From := Max(1, IntArg(Input, 'from', 1));
  Text := '';
  I := From - 1;
  while I <= High(Tree.Blocks) do
  begin
    Text := Text + Format('%d %s| %s'#10, [I + 1, Tree.Blocks[I].Kind, Tree.Notation(I)]);
    Inc(I);
    if Length(Text) > ChapterChars then
      Break;
  end;
  Answer.Output := Format('Chapter %d has %d blocks.', [Chapter + 1, Length(Tree.Blocks)]);
  if Book.WhyLocked(Chapter) <> '' then
    Answer.Output := Answer.Output + ' It cannot be changed.';
  if I <= High(Tree.Blocks) then
    Answer.Output := Answer.Output + Format(' This is a part: go on with from = %d.', [I + 1]);
  Answer.Output := Answer.Output + #10 + Quoted('chapter', TrimRight(Text));
  Answer.Summary := Format('%d장 읽기', [Chapter + 1]);
end;

function TEpubSkill.DoOp(Op: TJson): string;
var
  Tree: TEpubChapter;
  Chapter, Block: Integer;
  Name, Text: string;
begin
  Name := NeedText(Op, 'op');
  Chapter := ChapterArg(Op);
  if Book.WhyLocked(Chapter) <> '' then
    raise EAiTool.CreateFmt('chapter %d cannot be changed', [Chapter + 1]);
  Tree := Book.Tree(Chapter);
  Block := BlockArg(Op, Tree);
  Text := TextArg(Op, 'text');
  if (Name <> 'delete') and (Trim(Text) = '') then
    raise EAiTool.Create('text is missing');
  try
    if Name = 'replace' then
      Book.Change(Chapter, Tree.Replace(Block, Text))
    else if Name = 'insert_after' then
      Book.Change(Chapter, Tree.InsertAfter(Block, Text))
    else if Name = 'delete' then
      Book.Change(Chapter, Tree.Delete(Block))
    else
      raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
  except
    on E: EEpubEdit do
      raise EAiTool.Create(E.Message);
  end;
  Result := '';
end;

{ With the numbers from before: the ops of a chapter go from its end to its front, so that none
  moves the blocks of another. Those at one place keep their order. }
procedure TEpubSkill.Edit(Input: TJson; var Answer: TAiToolAnswer);
var
  Ops, Op: TJson;
  Order: array of Integer;
  I, J, Keep, Failed: Integer;
  Problems, Seen, Key: string;

  { Whether op A has to run after op B }
  function IsLater(A, B: Integer): Boolean;
  var
    First, Second: Integer;
  begin
    First := IntArg(Ops[A], 'block', 0);
    Second := IntArg(Ops[B], 'block', 0);
    if First <> Second then
      Exit(First < Second);
    { New blocks come first, the last one of them before the others }
    if (TextArg(Ops[A], 'op') = 'insert_after') <> (TextArg(Ops[B], 'op') = 'insert_after') then
      Exit(TextArg(Ops[A], 'op') <> 'insert_after');
    Result := A < B;
  end;

begin
  Ops := Member(Input, 'ops');
  if not IsList(Ops) or (Ops.Count = 0) or (Ops.Count > OpLimit) then
    raise EAiTool.CreateFmt('ops must be a list of 1 to %d entries', [OpLimit]);
  Problems := '';
  Seen := '|';
  Failed := 0;
  SetLength(Order, Ops.Count);
  for I := 0 to High(Order) do
  begin
    Order[I] := I;
    Op := Ops[I];
    if TextArg(Op, 'op') = 'insert_after' then
      Continue;
    Key := Format('%d.%d|', [IntArg(Op, 'chapter', 0), IntArg(Op, 'block', 0)]);
    if Pos('|' + Key, Seen) > 0 then
    begin
      Inc(Failed);
      Problems := Problems + Format('%d: another op already changes this block'#10, [I + 1]);
    end;
    Seen := Seen + Key;
  end;
  for I := 1 to High(Order) do
  begin
    Keep := Order[I];
    J := I;
    while (J > 0) and IsLater(Order[J - 1], Keep) do
    begin
      Order[J] := Order[J - 1];
      Dec(J);
    end;
    Order[J] := Keep;
  end;
  Book.BeginStep('AI 편집');
  try
    for I := 0 to High(Order) do
      try
        DoOp(Ops[Order[I]]);
      except
        on E: EAiTool do
        begin
          Inc(Failed);
          Problems := Problems + Format('%d: %s'#10, [Order[I] + 1, E.Message]);
        end;
      end;
  except
    Book.DropStep;
    raise;
  end;
  if Failed > 0 then
  begin
    Book.DropStep;
    Answer.Output := 'Refused, and nothing was changed. Send the whole list again with these ' +
      'corrected:'#10 + TrimRight(Problems);
    Answer.IsError := True;
    Answer.Summary := '책 편집 거절됨';
    Exit;
  end;
  Book.EndStep;
  Answer.HasChanged := True;
  Stepped;
  Answer.Output := Format('Done: %d. Blocks behind new or deleted ones have other numbers now.',
    [Ops.Count]);
  Answer.Summary := Format('책 편집 %d건', [Ops.Count]);
end;

procedure TEpubSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Hits: TEpubHits;
  I, Number: Integer;
  Text, Query: string;
  Numbers: TJson;
  Chapters: TAiNumbers;
begin
  if Name = 'read_book' then
  begin
    Answer.Output := ReadBook;
    Answer.Summary := '책 정보 읽기';
  end
  else if Name = 'read_chapter' then
    ReadChapter(Input, Answer)
  else if Name = 'find_text' then
  begin
    Query := NeedText(Input, 'query');
    Hits := Book.Find(Query, False, False, HitLimit + 1);
    Text := '';
    for I := 0 to Min(High(Hits), HitLimit - 1) do
      Text := Text + Format('chapter %d, block %d: %s'#10, [Hits[I].Chapter + 1,
        Hits[I].Block + 1, ShortLine(Hits[I].Around, 200)]);
    if Length(Hits) > HitLimit then
      Text := Text + Format('(only the first %d)', [HitLimit]);
    if Text = '' then
      Answer.Output := 'Not found.'
    else
      Answer.Output := Quoted('found', TrimRight(Text));
    Answer.Summary := Format('책에서 "%s" 찾기', [ShortLine(Query, 30)]);
  end
  else if Name = 'edit_blocks' then
    Edit(Input, Answer)
  else if Name = 'start_book_translation' then
  begin
    if Book.IsFixed then
      raise EAiTool.Create('the pages of this book are laid out by hand; it cannot be translated');
    if not Assigned(FOnTranslate) then
      raise EAiTool.Create('books cannot be translated here');
    Chapters := nil;
    Numbers := Member(Input, 'chapters');
    if IsList(Numbers) then
      for I := 0 to Numbers.Count - 1 do
      begin
        Number := Round(Numbers[I].AsNumber);
        if (Number < 1) or (Number > Book.ChapterCount) then
          raise EAiTool.CreateFmt('there is no chapter %d', [Number]);
        SetLength(Chapters, Length(Chapters) + 1);
        Chapters[High(Chapters)] := Number - 1;
      end;
    FOnTranslate(Self, NeedText(Input, 'lang'), Chapters);
    Answer.Output := 'The window is open. The user decides there whether it begins.';
    Answer.Summary := '책 번역 창 열기';
  end
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
