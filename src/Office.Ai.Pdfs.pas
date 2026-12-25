{ What a model can do with a PDF file. Places are in points from the upper left corner of a page as
  it is shown. }
unit Office.Ai.Pdfs;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Content, Office.Pdf.Text,
  Office.Pdf.Document, Office.Pdf.Notes, Office.Pdf.Edit, Office.PdfView;

type
  { What a model has read from the picture of a page before, or nothing }
  TPageReadingEvent = function(Page: Integer): string of object;
  { The user has asked for scanned pages to be read. None is those without text. }
  TReadPagesEvent = procedure(Sender: TObject; const Pages: TIntegers) of object;

  TPdfSkill = class(TAiEditorSkill)
  private
    FView: TPdfView;
    FOnReading: TPageReadingEvent;
    FOnReadPages: TReadPagesEvent;
    function Doc: TPdfDocument;
    function PageArg(Op: TJson; const Key: string = 'page'): Integer;
    function PagesArg(Op: TJson): TIntegers;
    procedure ShownToPage(Page: Integer; X, Y: Double; out PX, PY: Double);
    function FindOnce(Text: TPdfPageText; const What: string): TPdfFound;
    function LookArg(Op: TJson; const Base: TPdfTextLook): TPdfTextLook;
    function NoteArg(Op: TJson): TPdfNote;
    procedure MarkText(Op: TJson; var Made: string);
    procedure ReplaceText(Op: TJson);
    procedure RewriteBlock(Op: TJson);
    procedure FillField(Op: TJson);
    procedure HeadFoot(Op: TJson);
    procedure SetInfo(Op: TJson);
    function DoOp(Op: TJson): string;
    procedure ReadPages(Input: TJson; var Answer: TAiToolAnswer);
    procedure FindText(Input: TJson; var Answer: TAiToolAnswer);
    procedure ReadNotesOf(Input: TJson; var Answer: TAiToolAnswer);
    procedure ReadForm(var Answer: TAiToolAnswer);
    procedure ReadContents(var Answer: TAiToolAnswer);
    procedure Edit(Input: TJson; var Answer: TAiToolAnswer);
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TPdfView);
    function Prompt: string; override;
    function Context: string; override;
    property OnReading: TPageReadingEvent read FOnReading write FOnReading;
    property OnReadPages: TReadPagesEvent read FOnReadPages write FOnReadPages;
  end;

{ The text of a page in the order of its lines }
function PageAsText(Doc: TPdfDocument; Page: Integer): string;
{ A page that is a picture: there is hardly any text on it. }
function IsScannedPage(Doc: TPdfDocument; Page: Integer): Boolean;

implementation

uses
  Office.Pdf.Paint;

const
  OpLimit = 100;
  ReadLimit = 60000;

function TextOf(Doc: TPdfDocument; Page: Integer): TPdfPageText;
begin
  Result := TPdfPageText.Create(Doc.Store, Doc[Page]);
end;

function PageAsText(Doc: TPdfDocument; Page: Integer): string;
var
  Text: TPdfPageText;
begin
  Text := TextOf(Doc, Page);
  try
    Result := TrimRight(Text.TextOf(0, High(Text.Letters)));
  finally
    Text.Free;
  end;
end;

function IsScannedPage(Doc: TPdfDocument; Page: Integer): Boolean;
var
  Text: TPdfPageText;
  I, Count: Integer;
begin
  Text := TextOf(Doc, Page);
  try
    Count := 0;
    for I := 0 to High(Text.Letters) do
      if Trim(Text.Letters[I].Text) <> '' then
        Inc(Count);
    Result := (Count < 12) and (Length(Text.Pictures) > 0);
  finally
    Text.Free;
  end;
end;

constructor TPdfSkill.Create(View: TPdfView);
begin
  inherited Create;
  FView := View;
  AddTool('read_pages', 'Read the text of some pages.', Fields(['*first int from 1',
    'last int']));
  AddTool('find_text', 'Find a phrase in the whole file.', Fields(['*query text']));
  AddTool('read_notes', 'Read the notes, marks and text boxes with their ids.',
    Fields(['page int all pages when left out']));
  AddTool('read_form', 'Read the fields of the form: names, kinds, values and what can be ' +
    'chosen.', Fields([]));
  AddTool('read_contents', 'Read the table of contents.', Fields([]));
  AddTool('show_page', 'Show a page to the user.', Fields(['*page int']));
  AddTool('read_scanned_pages', 'Open the window in which a model reads scanned pages from ' +
    'their pictures. The user confirms there which pages, which AI and how many calls. Nothing ' +
    'has been read yet when this returns.', Fields(['pages nums']));
  AddTool('apply_ops', 'Change the file with a list of operations, in order, as one step. ' +
    'mark_text {page, text, kind, color?, comment?}: text exactly as it is on the page. ' +
    'add_note {page, text, near? or x, y}: near is a text on the page. reply_note {id, text}, ' +
    'edit_note {id, text}, delete_note {id}: also for marks. replace_text {page, find, ' +
    'replace, all?}: a few words within one line, in the place of the old ones. rewrite_block ' +
    '{page, find, text}: writes the whole paragraph that has "find" anew, within its width; an ' +
    'empty text deletes it. insert_text {page, x, y, width?, text, size?, color?, bold?, ' +
    'align?}. set_field {name, value}: for boxes true or false. rotate_pages {pages, angle: ' +
    '90|180|270}, delete_pages {pages}, move_pages {pages, before}, insert_blank {before}. ' +
    'set_watermark {text}, empty takes it away. set_header_footer {any of head_left, ' +
    'head_center, head_right, foot_left, foot_center, foot_right}: {n} is the number of the ' +
    'page and {total} how many there are. set_info {title?, author?, subject?, keywords?}.',
    Fields([ListField('*ops', ['*op mark_text|add_note|reply_note|edit_note|delete_note|' +
      'replace_text|rewrite_block|insert_text|set_field|rotate_pages|delete_pages|move_pages|' +
      'insert_blank|set_watermark|set_header_footer|set_info', 'page int from 1', 'pages nums',
      'text text', 'kind highlight|underline|strikeout|squiggly', 'color text #RRGGBB',
      'comment text', 'near text', 'x num', 'y num', 'width num', 'id int', 'find text',
      'replace text', 'all bool', 'size num', 'bold bool', 'align left|center|right',
      'name text', 'value any', 'angle int', 'before int the page behind; one more than the ' +
      'last for the end', 'head_left text', 'head_center text', 'head_right text',
      'foot_left text', 'foot_center text', 'foot_right text', 'title text', 'author text',
      'subject text', 'keywords text'], OpLimit)]));
end;

function TPdfSkill.Doc: TPdfDocument;
begin
  Result := FView.Document;
end;

function TPdfSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office PDF, a reader and editor for PDF ' +
    'files.'#10#10 +
    '- Pages are numbered from 1 as they are now; after deleting, moving or inserting pages ' +
    'the numbers change. Read the pages you talk about or change, and never guess what is on ' +
    'them. For long files find the places with find_text first.'#10 + DataRule + #10 +
    '- When the user has selected text, "this" means the selection.'#10 +
    '- Name the page when you quote or claim something, such as "(3쪽)".'#10 +
    '- Nothing on a page moves by itself. Keep new text about as long as the old one, use ' +
    'replace_text for a few words and rewrite_block for a paragraph, and never cover text with ' +
    'other text.'#10 +
    '- Texts to find must be word for word from the page.'#10 +
    '- A page without text is a scan. Say so, and offer read_scanned_pages when the user needs ' +
    'its text; do not call it unasked. What was read that way comes with read_pages, marked as ' +
    'such, and may have mistakes.'#10 +
    '- Fill only values into a form that the user gave or the file has. Ask for the others in ' +
    'one question. A form without fields can be filled with insert_text next to its labels.'#10 +
    '- When you work through notes, do what a note asks, then reply to it. Never delete notes ' +
    'the user did not name.'#10 +
    '- There are no tools here for pictures, for signing, for hiding text for good and for ' +
    'other files. Say so when the user asks.'#10 + EditRule + #10 + TalkRule;
end;

function TPdfSkill.Context: string;
var
  I, Scans: Integer;
begin
  Result := Format('The file has %d pages. The user sees page %d.', [Doc.PageCount,
    FView.CurrentPage + 1]);
  if Doc.PageCount <= 30 then
  begin
    Scans := 0;
    for I := 0 to Doc.PageCount - 1 do
      if IsScannedPage(Doc, I) then
        Inc(Scans);
    if Scans > 0 then
      Result := Result + Format(' %d of them are pictures without text.', [Scans]);
  end;
  if FView.ReadOnly or not Doc.MayChange then
    Result := Result + ' It is protected: it can be read, but not changed.';
  if Doc.IsSigned then
    Result := Result + ' It is signed; a change makes the signature invalid. Tell the user ' +
      'before you change it.';
  if Trim(Doc.Info.Title) <> '' then
    Result := Result + #10 + Quoted('title', Doc.Info.Title);
  if FView.HasSelection then
    Result := Result + #10 + Quoted('selection', CutText(FView.SelectedText, 12000));
end;

function TPdfSkill.Mark: string;
var
  I: Integer;
  Text: string;
begin
  Text := Doc.UndoName;
  for I := 0 to Doc.PageCount - 1 do
    Text := Text + Format(' %d.%d', [Doc.PageNumber(I), Doc.PageStamp(I)]);
  Result := HashText(Text);
end;

procedure TPdfSkill.UndoStep;
begin
  FView.Undo;
end;

{ Reading }

function TPdfSkill.PageArg(Op: TJson; const Key: string): Integer;
begin
  Result := NeedInt(Op, Key) - 1;
  if (Result < 0) or (Result >= Doc.PageCount) then
    raise EAiTool.CreateFmt('there is no page %d: there are %d', [Result + 1, Doc.PageCount]);
end;

function TPdfSkill.PagesArg(Op: TJson): TIntegers;
var
  List: TJson;
  I, J, Page: Integer;
begin
  List := Member(Op, 'pages');
  if not IsList(List) or (List.Count = 0) then
    raise EAiTool.Create('pages must be a list with at least one number');
  Result := nil;
  for I := 0 to List.Count - 1 do
  begin
    Page := Round(List[I].AsNumber) - 1;
    if (Page < 0) or (Page >= Doc.PageCount) then
      raise EAiTool.CreateFmt('there is no page %d: there are %d', [Page + 1, Doc.PageCount]);
    for J := 0 to High(Result) do
      if Result[J] = Page then
        raise EAiTool.CreateFmt('page %d is there twice', [Page + 1]);
    Insert(Page, Result, Length(Result));
  end;
end;

procedure TPdfSkill.ReadPages(Input: TJson; var Answer: TAiToolAnswer);
var
  I, First, Last: Integer;
  Text, Part: string;
begin
  First := PageArg(Input, 'first');
  Last := Min(IntArg(Input, 'last', First + 1), Doc.PageCount) - 1;
  if Last < First then
    raise EAiTool.Create('last must not be before first');
  Text := '';
  for I := First to Last do
  begin
    Part := '';
    if IsScannedPage(Doc, I) and Assigned(FOnReading) then
    begin
      Part := FOnReading(I);
      if Part <> '' then
        Part := '(read from the picture of the page by a model)'#10 + Part;
    end;
    if Part = '' then
      Part := PageAsText(Doc, I);
    if (Trim(Part) = '') or IsScannedPage(Doc, I) and (Length(Part) < 40) then
      Part := Part + '(no text: the page is a picture or empty)';
    Text := Text + Format('[Page %d]'#10'%s'#10#10, [I + 1, Part]);
    if (Length(Text) > ReadLimit) and (I < Last) then
    begin
      Text := CutText(Text, 2 * ReadLimit) + Format(#10'(cut: go on with page %d)', [I + 2]);
      Last := I;
      Break;
    end;
  end;
  Answer.Output := Quoted('pages', TrimRight(CutText(Text, 2 * ReadLimit)));
  if First = Last then
    Answer.Summary := Format('%d쪽 읽기', [First + 1])
  else
    Answer.Summary := Format('%d~%d쪽 읽기', [First + 1, Last + 1]);
end;

procedure TPdfSkill.FindText(Input: TJson; var Answer: TAiToolAnswer);
const
  Around = 60;
  Limit = 60;
var
  I, Count: Integer;
  Text: TPdfPageText;
  Found: TArray<TPdfFound>;
  Each: TPdfFound;
  Lines, Query: string;
begin
  Query := NeedText(Input, 'query');
  Lines := '';
  Count := 0;
  for I := 0 to Doc.PageCount - 1 do
  begin
    Text := TextOf(Doc, I);
    try
      Found := Text.Find(Query, False, False);
      for Each in Found do
      begin
        Inc(Count);
        if Count <= Limit then
          Lines := Lines + Format('page %d: %s'#10, [I + 1,
            ShortLine(Text.TextOf(Max(0, Each.First - Around), Min(High(Text.Letters),
            Each.Last + Around)), 300)]);
      end;
    finally
      Text.Free;
    end;
  end;
  if Count = 0 then
    Answer.Output := 'Not found.'
  else
    Answer.Output := Format('Found %d times.'#10, [Count]) + Quoted('found', TrimRight(Lines));
  Answer.Summary := Format('"%s" 찾기', [ShortLine(Query, 30)]);
end;

procedure TPdfSkill.ReadNotesOf(Input: TJson; var Answer: TAiToolAnswer);
var
  I, First, Last: Integer;
  Notes: TPdfNotes;
  Note: TPdfNote;
  Lines, Line: string;
  Text: TPdfPageText;
  J, A, B: Integer;
  Quad: TPdfQuad;
begin
  First := 0;
  Last := Doc.PageCount - 1;
  if HasArg(Input, 'page') and not IsNullArg(Input, 'page') then
  begin
    First := PageArg(Input);
    Last := First;
  end;
  Lines := '';
  for I := First to Last do
  begin
    Notes := ReadNotes(Doc, I);
    if Notes = nil then
      Continue;
    Text := TextOf(Doc, I);
    try
      for Note in Notes do
      begin
        if Note.Num = 0 then
          Continue;
        Line := Format('id %d | page %d | %s', [Note.Num, I + 1, Note.Kind]);
        if Note.ReplyTo > 0 then
          Line := Line + Format(' | reply to %d', [Note.ReplyTo]);
        if Note.Author <> '' then
          Line := Line + ' | by ' + ShortLine(Note.Author, 40);
        if Note.Text <> '' then
          Line := Line + ' | ' + ShortLine(Note.Text, 1000);
        { What a mark lies on }
        if (Note.Kind = 'Highlight') or (Note.Kind = 'Underline') or (Note.Kind = 'StrikeOut') or
          (Note.Kind = 'Squiggly') then
        begin
          A := -1;
          B := -1;
          for J := 0 to High(Text.Letters) do
          begin
            Quad := Text.Letters[J].Quad;
            if Note.Rect.Holds((Quad.Left + Quad.Right) / 2, (Quad.Bottom + Quad.Top) / 2) then
            begin
              if A < 0 then
                A := J;
              B := J;
            end;
          end;
          if A >= 0 then
            Line := Line + ' | on: ' + ShortLine(Text.TextOf(A, B), 300);
        end;
        Lines := Lines + Line + #10;
      end;
    finally
      Text.Free;
    end;
  end;
  if Lines = '' then
    Answer.Output := 'There are none.'
  else
    Answer.Output := Quoted('notes', TrimRight(CutText(Lines, ReadLimit)));
  Answer.Summary := '메모 읽기';
end;

procedure TPdfSkill.ReadForm(var Answer: TAiToolAnswer);
const
  Kinds: array[TPdfFieldKind] of string = ('text', 'checkbox', 'radio', 'choice', 'list',
    'button', 'signature');
var
  Each: TPdfField;
  Lines, Line, Option: string;
begin
  Lines := '';
  for Each in FView.Fields do
  begin
    if Each.Kind = fkButton then
      Continue;
    Line := QuoteJson(Each.Name) + ' | ' + Kinds[Each.Kind];
    if Length(Each.Widgets) > 0 then
      Line := Line + Format(' | page %d', [Each.Widgets[0].Page + 1]);
    if Each.IsSecret then
      Line := Line + ' | password, not shown'
    else
      Line := Line + ' | value ' + QuoteJson(Each.Value);
    if Length(Each.Options) > 0 then
    begin
      Line := Line + ' | options:';
      for Option in Each.Options do
        Line := Line + ' ' + QuoteJson(Option);
    end;
    if Each.IsReadOnly then
      Line := Line + ' | cannot be changed';
    if Each.IsRequired then
      Line := Line + ' | required';
    Lines := Lines + Line + #10;
  end;
  if Lines = '' then
    Answer.Output := 'The file has no fields.'
  else
    Answer.Output := Quoted('form', TrimRight(CutText(Lines, ReadLimit)));
  Answer.Summary := '양식 읽기';
end;

procedure TPdfSkill.ReadContents(var Answer: TAiToolAnswer);
var
  Lines: string;

  procedure Put(Item: TPdfOutlineItem; const Before: string);
  var
    I: Integer;
  begin
    for I := 0 to Item.Count - 1 do
    begin
      Lines := Lines + Before + ShortLine(Item[I].Title, 200);
      if Item[I].Place.Page >= 0 then
        Lines := Lines + Format(' (page %d)', [Item[I].Place.Page + 1]);
      Lines := Lines + #10;
      Put(Item[I], Before + '  ');
    end;
  end;

var
  Root: TPdfOutlineItem;
begin
  Lines := '';
  Root := Doc.ReadOutline;
  try
    Put(Root, '');
  finally
    Root.Free;
  end;
  if Lines = '' then
    Answer.Output := 'The file has no table of contents.'
  else
    Answer.Output := Quoted('contents', TrimRight(CutText(Lines, ReadLimit)));
  Answer.Summary := '목차 읽기';
end;

{ Changing }

procedure TPdfSkill.ShownToPage(Page: Integer; X, Y: Double; out PX, PY: Double);
var
  W, H: Double;
begin
  PageMatrix(Doc[Page], 1, W, H).Inverse.Apply(X, Y, PX, PY);
end;

function TPdfSkill.FindOnce(Text: TPdfPageText; const What: string): TPdfFound;
var
  Found: TArray<TPdfFound>;
begin
  Found := Text.Find(What, True, False);
  if Length(Found) = 0 then
    Found := Text.Find(What, False, False);
  if Length(Found) = 0 then
    raise EAiTool.CreateFmt('"%s" is not on this page; read the page again', [ShortLine(What)]);
  if Length(Found) > 1 then
    raise EAiTool.CreateFmt('"%s" is there %d times; take more words around it',
      [ShortLine(What), Length(Found)]);
  Result := Found[0];
end;

function ColorOf(Op: TJson; Default: TRgba): TRgba;
var
  Value: Integer;
begin
  if not HasArg(Op, 'color') or IsNullArg(Op, 'color') then
    Exit(Default);
  Value := StrToInt('$' + ColorArg(Op, 'color'));
  Result := RgbaBytes(Value shr 16, (Value shr 8) and $FF, Value and $FF, 255);
end;

function TPdfSkill.LookArg(Op: TJson; const Base: TPdfTextLook): TPdfTextLook;
var
  Text: string;
begin
  Result := Base;
  if HasArg(Op, 'size') then
    Result.Size := EnsureRange(NumberArg(Op, 'size', Base.Size), 1, 400);
  Result.Color := ColorOf(Op, Base.Color);
  Result.IsBold := BoolArg(Op, 'bold', Base.IsBold);
  Text := TextArg(Op, 'align');
  if Text = 'left' then
    Result.Align := 0
  else if Text = 'center' then
    Result.Align := 1
  else if Text = 'right' then
    Result.Align := 2;
end;

function TPdfSkill.NoteArg(Op: TJson): TPdfNote;
var
  Id, I: Integer;
  Note: TPdfNote;
begin
  Id := NeedInt(Op, 'id');
  for I := 0 to Doc.PageCount - 1 do
    for Note in ReadNotes(Doc, I) do
      if (Note.Num = Id) and (Id > 0) then
        Exit(Note);
  raise EAiTool.CreateFmt('there is no note with the id %d', [Id]);
end;

procedure TPdfSkill.MarkText(Op: TJson; var Made: string);
const
  Names: array[TPdfMark] of string = ('highlight', 'underline', 'strikeout', 'squiggly');
var
  Page: Integer;
  Text: TPdfPageText;
  Found: TPdfFound;
  Kind, Each: TPdfMark;
  Name: string;
  Color: TRgba;
begin
  Page := PageArg(Op);
  Name := TextArg(Op, 'kind', 'highlight');
  Kind := pmHighlight;
  for Each := Low(Each) to High(Each) do
    if Names[Each] = Name then
      Kind := Each;
  if Names[Kind] <> Name then
    raise EAiTool.CreateFmt('unknown kind "%s"', [Name]);
  if Kind = pmHighlight then
    Color := RgbaBytes(255, 220, 80, 255)
  else
    Color := RgbaBytes(220, 50, 50, 255);
  Text := TextOf(Doc, Page);
  try
    Found := FindOnce(Text, NeedText(Op, 'text'));
    Made := 'id ' + IntToStr(AddMark(Doc, Page, Kind, Text.Quads(Found.First, Found.Last),
      ColorOf(Op, Color), TextArg(Op, 'comment')));
  finally
    Text.Free;
  end;
end;

procedure TPdfSkill.ReplaceText(Op: TJson);
var
  Page, I: Integer;
  Text: TPdfPageText;
  Found: TArray<TPdfFound>;
  What: string;
begin
  Page := PageArg(Op);
  What := NeedText(Op, 'find');
  if Pos(#10, TextArg(Op, 'replace')) > 0 then
    raise EAiTool.Create('replace must be one line; use rewrite_block for paragraphs');
  Text := TextOf(Doc, Page);
  try
    if BoolArg(Op, 'all') then
    begin
      Found := Text.Find(What, True, False);
      if Length(Found) = 0 then
        raise EAiTool.CreateFmt('"%s" is not on this page', [ShortLine(What)]);
    end
    else
    begin
      SetLength(Found, 1);
      Found[0] := FindOnce(Text, What);
    end;
    for I := 0 to High(Found) do
      if Text.Letters[Found[I].First].Line <> Text.Letters[Found[I].Last].Line then
        raise EAiTool.Create('the text goes over the end of a line; use rewrite_block');
    ReplaceFound(Doc, Page, Text, Found, TextArg(Op, 'replace'));
  finally
    Text.Free;
  end;
end;

procedure TPdfSkill.RewriteBlock(Op: TJson);
var
  Page: Integer;
  Text: TPdfPageText;
  Found: TPdfFound;
  Quad: TPdfQuad;
  Block: TPdfTextBlock;
begin
  Page := PageArg(Op);
  if not HasArg(Op, 'text') then
    raise EAiTool.Create('text is missing');
  Text := TextOf(Doc, Page);
  try
    Found := FindOnce(Text, NeedText(Op, 'find'));
    Quad := Text.Letters[Found.First].Quad;
    Block := BlockAt(Text, (Quad.Left + Quad.Right) / 2, (Quad.Bottom + Quad.Top) / 2);
    if not Block.IsFound then
      raise EAiTool.Create('this text cannot be edited as a paragraph');
    ReplaceBlock(Doc, Page, Text, Block, TextArg(Op, 'text'), LookArg(Op, Block.Look));
  finally
    Text.Free;
  end;
end;

procedure TPdfSkill.FillField(Op: TJson);
var
  Name, Value: string;
  Given: TJson;
  Each, Field: TPdfField;
  IsFound: Boolean;
  I: Integer;
begin
  Name := NeedText(Op, 'name');
  IsFound := False;
  Field := Default(TPdfField);
  for Each in ReadFields(Doc) do
    if Each.Name = Name then
    begin
      Field := Each;
      IsFound := True;
    end;
  if not IsFound then
    raise EAiTool.CreateFmt('there is no field "%s"', [Name]);
  if Field.IsReadOnly then
    raise EAiTool.CreateFmt('the field "%s" cannot be changed', [Name]);
  if Field.Kind in [fkButton, fkSignature] then
    raise EAiTool.Create('this kind of field cannot be filled');
  Given := Member(Op, 'value');
  if Given = nil then
    raise EAiTool.Create('value is missing');
  if IsText(Given) then
    Value := Given.AsString
  else if Given.Kind = jkNull then
    Value := ''
  else
    Value := Given.ToText;
  if Field.Kind = fkCheck then
  begin
    if (LowerCase(Value) = 'true') or (Value = '1') or (LowerCase(Value) = 'on') or
      (LowerCase(Value) = 'yes') then
    begin
      if Length(Field.Widgets) = 0 then
        raise EAiTool.Create('this box is on no page');
      Value := Field.Widgets[0].OnState;
    end
    else
      Value := 'Off';
  end
  else if (Field.Kind in [fkRadio, fkCombo, fkList]) and not Field.IsOpenList and
    (Value <> '') then
  begin
    IsFound := False;
    for I := 0 to High(Field.Options) do
      if Field.Options[I] = Value then
      begin
        IsFound := True;
        if I <= High(Field.OptionValues) then
          Value := Field.OptionValues[I];
        Break;
      end;
    for I := 0 to High(Field.Widgets) do
      if (Field.Kind = fkRadio) and (Field.Widgets[I].OnState = Value) then
        IsFound := True;
    if not IsFound then
      raise EAiTool.CreateFmt('"%s" cannot be chosen in "%s"', [ShortLine(Value), Name]);
  end;
  SetField(Doc, Field, Value);
end;

procedure TPdfSkill.HeadFoot(Op: TJson);
const
  Keys: array[TPdfStampPlace] of string = ('head_left', 'head_center', 'head_right',
    'foot_left', 'foot_center', 'foot_right');
var
  Value: TPdfHeadFoot;
  Each: TPdfStampPlace;
begin
  for Each := Low(Each) to High(Each) do
    Value.Texts[Each] := StringReplace(TextArg(Op, Keys[Each]), #10, ' ', [rfReplaceAll]);
  Value.StartAt := 1;
  Value.Look := LookArg(Op, TextLook('Helvetica', 10, RgbaBytes(60, 60, 60, 255)));
  SetHeadFoot(Doc, AllPages(Doc.PageCount), Value);
end;

procedure TPdfSkill.SetInfo(Op: TJson);
var
  Info: TPdfInfo;
begin
  Info := Doc.Info;
  Info.Title := TextArg(Op, 'title', Info.Title);
  Info.Author := TextArg(Op, 'author', Info.Author);
  Info.Subject := TextArg(Op, 'subject', Info.Subject);
  Info.Keywords := TextArg(Op, 'keywords', Info.Keywords);
  Doc.SetInfo(Info);
end;

function TPdfSkill.DoOp(Op: TJson): string;
var
  Name: string;
  Page, At: Integer;
  X, Y, W, H: Double;
  Text: TPdfPageText;
  Found: TPdfFound;
  Quads: TPdfQuads;
  Note: TPdfNote;
  List: TIntegers;
begin
  Result := '';
  Name := NeedText(Op, 'op');
  if Name = 'mark_text' then
    MarkText(Op, Result)
  else if Name = 'add_note' then
  begin
    Page := PageArg(Op);
    if TextArg(Op, 'near') <> '' then
    begin
      Text := TextOf(Doc, Page);
      try
        Found := FindOnce(Text, TextArg(Op, 'near'));
        Quads := Text.Quads(Found.First, Found.Last);
        X := Quads[High(Quads)].Right + 4;
        Y := Quads[High(Quads)].Top;
      finally
        Text.Free;
      end;
    end
    else
      ShownToPage(Page, NumberArg(Op, 'x', 36), NumberArg(Op, 'y', 36), X, Y);
    Result := 'id ' + IntToStr(AddNote(Doc, Page, X, Y, NeedText(Op, 'text'),
      ColorOf(Op, RgbaBytes(255, 220, 80, 255))));
  end
  else if Name = 'reply_note' then
  begin
    Note := NoteArg(Op);
    Result := 'id ' + IntToStr(AddReply(Doc, Note.Page, Note.Num, NeedText(Op, 'text')));
  end
  else if Name = 'edit_note' then
  begin
    Note := NoteArg(Op);
    if Note.IsLocked then
      raise EAiTool.Create('this note is locked');
    SetNoteText(Doc, Note.Page, Note.Num, NeedText(Op, 'text'));
  end
  else if Name = 'delete_note' then
  begin
    Note := NoteArg(Op);
    if Note.IsLocked then
      raise EAiTool.Create('this note is locked');
    DeleteNote(Doc, Note.Page, Note.Num);
  end
  else if Name = 'replace_text' then
    ReplaceText(Op)
  else if Name = 'rewrite_block' then
    RewriteBlock(Op)
  else if Name = 'insert_text' then
  begin
    Page := PageArg(Op);
    Doc.PageSize(Page, W, H);
    X := NumberArg(Op, 'x', 72);
    Y := NumberArg(Op, 'y', 72);
    if (X < 0) or (Y < 0) or (X >= W) or (Y >= H) then
      raise EAiTool.CreateFmt('x and y must be on the page, which is %.0f x %.0f', [W, H]);
    W := EnsureRange(NumberArg(Op, 'width', W - X - 36), 20, W - X);
    ShownToPage(Page, X, Y, X, Y);
    InsertText(Doc, Page, X, Y, W, NeedText(Op, 'text'),
      LookArg(Op, TextLook('Helvetica', 11, RgbaBytes(0, 0, 0, 255))));
  end
  else if Name = 'set_field' then
    FillField(Op)
  else if Name = 'rotate_pages' then
  begin
    At := NeedInt(Op, 'angle');
    if (At mod 90 <> 0) or (At = 0) then
      raise EAiTool.Create('angle must be 90, 180 or 270');
    Doc.RotatePages(PagesArg(Op), At);
  end
  else if Name = 'delete_pages' then
  begin
    List := PagesArg(Op);
    if Length(List) >= Doc.PageCount then
      raise EAiTool.Create('one page must stay');
    Doc.DeletePages(List);
  end
  else if (Name = 'move_pages') or (Name = 'insert_blank') then
  begin
    At := NeedInt(Op, 'before') - 1;
    if (At < 0) or (At > Doc.PageCount) then
      raise EAiTool.CreateFmt('before must be from 1 to %d', [Doc.PageCount + 1]);
    if Name = 'move_pages' then
      Doc.MovePages(PagesArg(Op), At)
    else
    begin
      Doc.PageSize(Min(At, Doc.PageCount - 1), W, H);
      Doc.InsertBlank(At, W, H);
    end;
  end
  else if Name = 'set_watermark' then
    SetWatermark(Doc, AllPages(Doc.PageCount), TextArg(Op, 'text'), 45, 0.15, 0.08,
      ColorOf(Op, RgbaBytes(90, 90, 90, 255)))
  else if Name = 'set_header_footer' then
    HeadFoot(Op)
  else if Name = 'set_info' then
    SetInfo(Op)
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
end;

procedure TPdfSkill.Edit(Input: TJson; var Answer: TAiToolAnswer);
var
  Before: string;
  Done: Integer;
begin
  FView.CommitEdit;
  if FView.ReadOnly or not Doc.MayChange then
    raise EAiTool.Create('this file is protected and cannot be changed');
  Before := Mark;
  if not FView.BeginStep('AI 편집') then
    raise EAiTool.Create('this file cannot be changed');
  try
    Answer := RunEdits(Input, 'ops', OpLimit, DoOp, Done);
  except
    Doc.DropStep;
    raise;
  end;
  if Done = 0 then
    Doc.DropStep
  else
    FView.EndStep;
  Answer.HasChanged := (Done > 0) and (Mark <> Before);
  if Answer.HasChanged then
    Stepped;
  Answer.Summary := Format('PDF 편집 %d건', [Done]);
end;

procedure TPdfSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Pages: TIntegers;
begin
  if Name = 'read_pages' then
    ReadPages(Input, Answer)
  else if Name = 'find_text' then
    FindText(Input, Answer)
  else if Name = 'read_notes' then
    ReadNotesOf(Input, Answer)
  else if Name = 'read_form' then
    ReadForm(Answer)
  else if Name = 'read_contents' then
    ReadContents(Answer)
  else if Name = 'show_page' then
  begin
    FView.CurrentPage := PageArg(Input);
    Answer.Output := 'The user sees it now.';
    Answer.Summary := Format('%d쪽 보여주기', [FView.CurrentPage + 1]);
  end
  else if Name = 'read_scanned_pages' then
  begin
    if not Assigned(FOnReadPages) then
      raise EAiTool.Create('scanned pages cannot be read here');
    Pages := nil;
    if IsList(Member(Input, 'pages')) and (Member(Input, 'pages').Count > 0) then
      Pages := PagesArg(Input);
    FOnReadPages(Self, Pages);
    Answer.Output := 'The window is open. The user decides there whether it begins.';
    Answer.Summary := '스캔한 쪽 읽기 창 열기';
  end
  else if Name = 'apply_ops' then
    Edit(Input, Answer)
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
