{ What a model can do with a mind map }
unit Office.Ai.MindMaps;

interface

uses
  SysUtils, Classes, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.MindMapView;

type
  TMindMapSkill = class(TAiEditorSkill)
  private
    FView: TMindMapView;
    FNames: TStringList;
    FAddedSheets, FEditSteps: Integer;
    function EditOne(Edit: TJson): string;
    function IdOf(Edit: TJson; const Key: string): string;
    procedure Check(Success: Boolean);
    procedure GoToSheet(Input: TJson);
    procedure SetFormat(const Id: string; Edit: TJson);
    procedure SetLine(const Id: string; Edit: TJson);
    procedure SetOne(const Id, Name, Value: string);
    procedure WriteMap(const Outline: string; var Answer: TAiToolAnswer);
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TMindMapView);
    destructor Destroy; override;
    procedure BeginChanges; override;
    function Prompt: string; override;
    function Context: string; override;
  end;

implementation

uses
  Office.Xmind.Types, Office.Xmind.Document, Office.Xmind.Edit, Office.Xmind.Outline,
  Office.Xmind.View;

const
  EditLimit = 50;
  SheetLimit = 10;
  SheetField = 'sheet int number of the sheet, from 1. The sheet on screen when left out';
  EditOps = 'add|set_title|move|delete|set_note|set_labels|set_link|fold|unfold|set_format|' +
    'set_line|add_relationship|delete_relationship';

constructor TMindMapSkill.Create(View: TMindMapView);
begin
  inherited Create;
  FView := View;
  FNames := TStringList.Create;
  FNames.CaseSensitive := True;
  AddTool('read_map', 'Read the map as an outline with the id of every topic ({#id}), and the ' +
    'relationships, summaries and boundaries. Without arguments: every sheet. With sheet: that ' +
    'sheet. With topicId: that branch in full, for branches that are folded as "(+N more)".',
    Fields([SheetField, 'topicId text id of the topic whose branch to read']));
  AddTool('read_topic', 'Read one topic: title, note, labels, link, format and how many ' +
    'subtopics it has.', Fields(['*id text id of the topic', SheetField]));
  AddTool('edit_map', 'Change topics of one sheet with up to 50 edits, applied in order as one ' +
    'step. Edits: add {parentId, title, index?, note?, labels?, link?, ref?}; set_title {id, ' +
    'title}; move {id, parentId, index?}; delete {id}; set_note {id, note or null}; set_labels ' +
    '{id, labels}; set_link {id, link or null}; fold {id}; unfold {id}; set_format {id, bold?, ' +
    'italic?, underline?, strike?, color?, fill?, size?, font?, align?, case?, clear?}; set_line ' +
    '{id, shape?, width?, color?, pattern?}; add_relationship {fromId, toId, title?}; ' +
    'delete_relationship {id}.',
    Fields([SheetField, ListField('*edits', ['*op ' + EditOps,
      'id text the topic to change, or a ref of this call',
      'parentId text add, move: the topic to put it under, or a ref of this call',
      'title text', 'index int place among the subtopics, from 0', 'note text?', 'labels texts',
      'link text? a web address',
      'ref text add: a name for the new topic that later edits of this call can use as an id',
      'fromId text', 'toId text', 'bold bool', 'italic bool', 'underline bool', 'strike bool',
      'color text? "#rrggbb"; null is the one of the theme',
      'fill text? set_format: color of the box, or none', 'size num? points',
      'font text?', 'align left|center|right', 'case none|uppercase|lowercase|capitalize',
      'clear bool take every format off first',
      'shape curve|straight|elbow|roundedElbow|arrowedCurve|none',
      'width int? 1 to 20', 'pattern solid|dash|dot|dash-dot|dash-dot-dot|round-dot'],
      EditLimit)]));
  AddTool('write_map', 'Write a whole map from an outline: "# Sheet title", then one "- Central ' +
    'topic" with nested "- " items two spaces deeper per level; "[a, b]" behind a title are ' +
    'labels, "<https://…>" a link, "> " lines below an item its note. Adds a sheet for each ' +
    '"# " heading and never writes over a sheet with content; a new, empty map is filled.',
    Fields(['*outline text the map as outline text']));
end;

destructor TMindMapSkill.Destroy;
begin
  FNames.Free;
  inherited;
end;

function TMindMapSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office Mind Map, an editor for mind maps saved ' +
    'as .xmind files. A map has one or more sheets; each sheet has one central topic with ' +
    'branches below it. A topic has a title and may carry labels, a note and a web link.'#10#10 +
    '- Call read_map before you change a map you have not read in this conversation, and again ' +
    'when the user may have changed it since.'#10 +
    DataRule + #10 +
    '- Use as few edit_map calls as you can. To build a branch in one call, give a new topic a ' +
    '"ref" and use that name as the parentId of later edits.'#10 +
    EditRule + #10 +
    '- You cannot delete a topic that carries boundaries, summaries or parts the editor does ' +
    'not show. The user has to do that; tell them so. You cannot delete sheets, and the central ' +
    'topic cannot be deleted or moved.'#10 +
    '- Titles, labels and notes are plain text: markdown is shown as typed. Keep titles short, ' +
    'and put explanations in the note.'#10 +
    '- For "make a map about …", or to turn an attachment into a map, write the whole map at ' +
    'once with write_map. Exactly one top-level "- " item per sheet: the central topic. Prefer ' +
    '3 to 7 branches per topic and up to 4 levels.'#10 +
    TalkRule;
end;

function TMindMapSkill.Context: string;
var
  Topic: TJson;
begin
  Result := Format('Sheet %d of %d is on screen.', [FView.SheetIndex + 1,
    FView.Document.SheetCount]);
  Topic := FView.Editor.FindTopic(FView.SelectedId);
  if Topic <> nil then
    Result := Result + ' Selected topic: {#' + FView.SelectedId + '} ' +
      QuoteJson(ShortLine(TextOf(Member(Topic, 'title'))));
end;

function TMindMapSkill.Mark: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to FView.Document.SheetCount - 1 do
    Result := Result + HashText(FView.Document[I].ToText);
end;

procedure TMindMapSkill.BeginChanges;
begin
  inherited;
  FAddedSheets := 0;
  FEditSteps := 0;
end;

procedure TMindMapSkill.UndoStep;
begin
  { Deleting a sheet forgets the other steps, so they go first. }
  if FEditSteps > 0 then
  begin
    Dec(FEditSteps);
    FView.Undo;
  end
  else if FAddedSheets > 0 then
  begin
    Dec(FAddedSheets);
    FView.SheetIndex := FView.Document.SheetCount - 1;
    FView.DeleteSheet;
  end;
end;

procedure TMindMapSkill.GoToSheet(Input: TJson);
var
  Index: Integer;
begin
  Index := IntArg(Input, 'sheet', FView.SheetIndex + 1);
  if (Index < 1) or (Index > FView.Document.SheetCount) then
    raise EAiTool.CreateFmt('there is no sheet %d: the map has %d, numbered from 1',
      [Index, FView.Document.SheetCount]);
  FView.SheetIndex := Index - 1;
end;

function TMindMapSkill.IdOf(Edit: TJson; const Key: string): string;
var
  At: Integer;
begin
  Result := NeedText(Edit, Key);
  if Copy(Result, 1, 2) = '{#' then
    Result := Copy(Result, 3, Length(Result) - 3);
  At := FNames.IndexOfName(Result);
  if At >= 0 then
    Result := FNames.ValueFromIndex[At];
end;

procedure TMindMapSkill.Check(Success: Boolean);
begin
  if Success then
    Exit;
  if FView.Editor.Problem <> '' then
    raise EAiTool.Create(FView.Editor.Problem)
  else
    raise EAiTool.Create('this is not possible');
end;

{ Whether deleting a topic would take something that only the user may delete }
function HasMore(Topic: TJson): Boolean;
var
  Children, List: TJson;
  I: Integer;
begin
  for I := 0 to 1 do
  begin
    if I = 0 then
      List := Member(Topic, 'boundaries')
    else
      List := Member(Topic, 'summaries');
    if IsList(List) and (List.Count > 0) then
      Exit(True);
  end;
  Children := Member(Topic, 'children');
  if IsRecord(Children) then
    for I := 0 to Children.Count - 1 do
      if (Children.Keys[I] <> 'attached') and IsList(Children[I]) and
        (Children[I].Count > 0) then
        Exit(True);
  List := Attached(Topic);
  if List <> nil then
    for I := 0 to List.Count - 1 do
      if HasMore(List[I]) then
        Exit(True);
  Result := False;
end;

procedure TMindMapSkill.SetOne(const Id, Name, Value: string);
begin
  if (Value <> '') and not IsWritableStyle(Name, Value) then
    raise EAiTool.CreateFmt('"%s" is not a value for %s', [Value, Name]);
  Check(FView.Editor.SetStyle(Id, Name, Value));
end;

procedure TMindMapSkill.SetFormat(const Id: string; Edit: TJson);
var
  Text: string;
begin
  if BoolArg(Edit, 'clear') then
    Check(FView.Editor.ClearStyle(Id));
  if HasArg(Edit, 'bold') then
    if BoolArg(Edit, 'bold') then
      SetOne(Id, 'fo:font-weight', '700')
    else
      SetOne(Id, 'fo:font-weight', '400');
  if HasArg(Edit, 'italic') then
    if BoolArg(Edit, 'italic') then
      SetOne(Id, 'fo:font-style', 'italic')
    else
      SetOne(Id, 'fo:font-style', 'normal');
  if HasArg(Edit, 'underline') or HasArg(Edit, 'strike') then
  begin
    Text := '';
    if BoolArg(Edit, 'underline') then
      Text := 'underline';
    if BoolArg(Edit, 'strike') then
      Text := Trim(Text + ' line-through');
    if Text = '' then
      Text := 'none';
    SetOne(Id, 'fo:text-decoration', Text);
  end;
  if HasArg(Edit, 'color') then
    if IsNullArg(Edit, 'color') then
      SetOne(Id, 'fo:color', '')
    else
      SetOne(Id, 'fo:color', '#' + ColorArg(Edit, 'color'));
  if HasArg(Edit, 'fill') then
    if IsNullArg(Edit, 'fill') then
      SetOne(Id, 'svg:fill', '')
    else if TextArg(Edit, 'fill') = 'none' then
      SetOne(Id, 'svg:fill', 'none')
    else
      SetOne(Id, 'svg:fill', '#' + ColorArg(Edit, 'fill'));
  if HasArg(Edit, 'size') then
    if IsNullArg(Edit, 'size') then
      SetOne(Id, 'fo:font-size', '')
    else
      SetOne(Id, 'fo:font-size', NumberText(NumberArg(Edit, 'size', 14)) + 'pt');
  if HasArg(Edit, 'font') then
    SetOne(Id, 'fo:font-family', TextArg(Edit, 'font'));
  if HasArg(Edit, 'align') then
    SetOne(Id, 'fo:text-align', TextArg(Edit, 'align'));
  if HasArg(Edit, 'case') then
  begin
    Text := TextArg(Edit, 'case');
    if Text = 'none' then
      Text := 'manual';
    SetOne(Id, 'fo:text-transform', Text);
  end;
end;

procedure TMindMapSkill.SetLine(const Id: string; Edit: TJson);
begin
  if BoolArg(Edit, 'clear') then
  begin
    SetOne(Id, 'line-class', '');
    SetOne(Id, 'line-width', '');
    SetOne(Id, 'line-color', '');
    SetOne(Id, 'line-pattern', '');
  end;
  if HasArg(Edit, 'shape') then
    if IsNullArg(Edit, 'shape') then
      SetOne(Id, 'line-class', '')
    else
      SetOne(Id, 'line-class', BranchLinePrefix + TextArg(Edit, 'shape'));
  if HasArg(Edit, 'width') then
    if IsNullArg(Edit, 'width') then
      SetOne(Id, 'line-width', '')
    else
      SetOne(Id, 'line-width', IntToStr(NeedInt(Edit, 'width')) + 'pt');
  if HasArg(Edit, 'color') then
    if IsNullArg(Edit, 'color') then
      SetOne(Id, 'line-color', '')
    else
      SetOne(Id, 'line-color', '#' + ColorArg(Edit, 'color'));
  if HasArg(Edit, 'pattern') then
    SetOne(Id, 'line-pattern', TextArg(Edit, 'pattern'));
end;

function TMindMapSkill.EditOne(Edit: TJson): string;
var
  Op, Id, Text: string;
  Topic: TJson;
  E: TMapEditor;

  procedure SetExtras(const Topic: string);
  var
    Link: string;
  begin
    if HasArg(Edit, 'note') then
      Check(E.SetNote(Topic, TextArg(Edit, 'note')));
    if HasArg(Edit, 'labels') then
      Check(E.SetLabels(Topic, TextsArg(Edit, 'labels')));
    if HasArg(Edit, 'link') then
    begin
      Link := Trim(TextArg(Edit, 'link'));
      if (Link <> '') and not IsShownLink(Link) then
        raise EAiTool.Create('a link into the file is not accepted; give a web address');
      Check(E.SetLink(Topic, Link));
    end;
  end;

begin
  Result := '';
  E := FView.Editor;
  Op := NeedText(Edit, 'op');
  if Op = 'add' then
  begin
    { Checked before the topic is made, so that a refused edit leaves nothing behind }
    TextsArg(Edit, 'labels');
    TextArg(Edit, 'note');
    Text := Trim(TextArg(Edit, 'link'));
    if (Text <> '') and not IsShownLink(Text) then
      raise EAiTool.Create('a link into the file is not accepted; give a web address');
    Text := TextArg(Edit, 'ref');
    if (Text <> '') and (FNames.IndexOfName(Text) >= 0) then
      raise EAiTool.CreateFmt('ref "%s" is already used in this call', [Text]);
    Id := IdOf(Edit, 'parentId');
    if E.FindTopic(Id) = nil then
      raise EAiTool.CreateFmt('there is no topic with id "%s" on this sheet', [Id]);
    Id := E.AddChild(Id, NeedText(Edit, 'title'), IntArg(Edit, 'index', -1));
    Check(Id <> '');
    if Text <> '' then
      FNames.Values[Text] := Id;
    SetExtras(Id);
    Exit('{#' + Id + '}');
  end;
  if Op = 'add_relationship' then
  begin
    Id := E.AddRelationship(IdOf(Edit, 'fromId'), IdOf(Edit, 'toId'), TextArg(Edit, 'title'));
    Check(Id <> '');
    Exit('{#' + Id + '}');
  end;
  Id := IdOf(Edit, 'id');
  if Op = 'delete_relationship' then
  begin
    if not E.DeleteRelationship(Id) then
      raise EAiTool.CreateFmt('there is no relationship with id "%s" on this sheet', [Id]);
    Exit;
  end;
  Topic := E.FindTopic(Id);
  if Topic = nil then
    raise EAiTool.CreateFmt('there is no topic with id "%s" on this sheet', [Id]);
  if Op = 'set_title' then
    Check(E.Rename(Id, NeedText(Edit, 'title')))
  else if Op = 'move' then
    Check(E.Move(Id, IdOf(Edit, 'parentId'), IntArg(Edit, 'index', -1)))
  else if Op = 'delete' then
  begin
    if HasMore(Topic) then
      raise EAiTool.Create('this topic carries boundaries, summaries or parts that only the ' +
        'user may delete. Tell the user to delete it themselves.');
    if not E.Delete(Id) then
      raise EAiTool.Create('the central topic cannot be deleted');
  end
  else if (Op = 'set_note') or (Op = 'set_labels') or (Op = 'set_link') then
  begin
    if not HasArg(Edit, Copy(Op, 5, 9)) then
      raise EAiTool.Create(Copy(Op, 5, 9) + ' must be given');
    SetExtras(Id);
  end
  else if (Op = 'fold') or (Op = 'unfold') then
    Check(E.SetFolded(Id, Op = 'fold'))
  else if Op = 'set_format' then
    SetFormat(Id, Edit)
  else if Op = 'set_line' then
    SetLine(Id, Edit)
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Op]);
end;

procedure TMindMapSkill.WriteMap(const Outline: string; var Answer: TAiToolAnswer);
var
  Sheets: TJson;
  Document: TXmindDocument;
  I, Total: Integer;
  IsBlank: Boolean;
begin
  Document := FView.Document;
  Sheets := OutlineToSheets(Outline, '제목 없음');
  try
    if Sheets.Count > SheetLimit then
      raise EAiTool.CreateFmt('the outline has %d sheets, and one call makes at most %d',
        [Sheets.Count, SheetLimit]);
    if ContentProblem(Sheets) <> '' then
      raise EAiTool.Create(ContentProblem(Sheets));
    IsBlank := (Document.SheetCount = 1) and not FView.Editor.CanUndo and
      (AttachedCount(Document[0].Find('rootTopic')) = 0) and (FileName = '');
    Total := 0;
    for I := 0 to Sheets.Count - 1 do
    begin
      Inc(Total, CountTopics(Sheets[I].Find('rootTopic')));
      if (I = 0) and IsBlank then
      begin
        Check(FView.Editor.ReplaceSheet(Sheets[I].ToText));
        Inc(FEditSteps);
      end
      else
      begin
        FView.AddSheet(TextOf(Member(Sheets[I], 'title')), '.');
        Document.RestoreSheet(Document.SheetCount - 1, Sheets[I].ToText);
        FView.Editor.OnChange(FView.Editor);
        Inc(FAddedSheets);
      end;
      Stepped;
    end;
    FView.ZoomToFit;
    Answer.Output := Format('Wrote %d sheet(s) with %d topics. The map now has %d sheet(s).',
      [Sheets.Count, Total, Document.SheetCount]);
    Answer.Summary := Format('마인드맵 작성 (주제 %d개)', [Total]);
    Answer.HasChanged := True;
  finally
    Sheets.Free;
  end;
end;

procedure TMindMapSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Options: TOutlineOptions;
  Text, Id: string;
  Topic, Parent: TJson;
  I, Index, Done: Integer;
begin
  FView.EndEdit;
  if Name = 'read_map' then
  begin
    Options := ReadingOutline;
    Id := '';
    if TextArg(Input, 'topicId') <> '' then
      Id := IdOf(Input, 'topicId');
    Text := '';
    if (Id <> '') or HasArg(Input, 'sheet') then
    begin
      I := IntArg(Input, 'sheet', FView.SheetIndex + 1);
      if (I < 1) or (I > FView.Document.SheetCount) then
        raise EAiTool.CreateFmt('there is no sheet %d', [I]);
      Options.Branch := Id;
      if Id <> '' then
        Options.FoldBelow := -1;
      Text := SheetToOutline(FView.Document[I - 1], Options);
      if (Id <> '') and (Pos(Id, Text) = 0) then
        raise EAiTool.CreateFmt('there is no topic with id "%s" on sheet %d', [Id, I]);
    end
    else
      for I := 0 to FView.Document.SheetCount - 1 do
        Text := Text + SheetToOutline(FView.Document[I], Options) + #10;
    Answer.Output := Format('The map has %d sheet(s), numbered from 1; sheet %d is on screen. ' +
      'Every topic ends with its id as {#id}. A sheet with more than 300 topics is folded below ' +
      'level 3 as "(+N more)": read such a branch with topicId.'#10,
      [FView.Document.SheetCount, FView.SheetIndex + 1]) + Quoted('map_outline', Text);
    Answer.Summary := '마인드맵 읽기';
  end
  else if Name = 'read_topic' then
  begin
    GoToSheet(Input);
    Id := IdOf(Input, 'id');
    Topic := FView.Editor.FindTopic(Id, Parent, Index);
    if Topic = nil then
      raise EAiTool.CreateFmt('there is no topic with id "%s" on this sheet', [Id]);
    Answer.Output := 'title: ' + TextOf(Member(Topic, 'title')) + #10;
    if NoteText(Member(Topic, 'notes'), Text) then
      Answer.Output := Answer.Output + 'note: ' + Text + #10;
    if IsList(Member(Topic, 'labels')) then
      Answer.Output := Answer.Output + 'labels: ' + Topic.Find('labels').ToText + #10;
    if TextOf(Member(Topic, 'href')) <> '' then
      Answer.Output := Answer.Output + 'link: ' + TextOf(Topic.Find('href')) + #10;
    if IsRecord(Member(Topic, 'style')) then
      Answer.Output := Answer.Output + 'format: ' + Topic.Find('style').ToText + #10;
    Answer.Output := Quoted('topic', Answer.Output + Format('subtopics: %d'#10'topics in the ' +
      'branch: %d'#10'may be deleted by you: %s', [AttachedCount(Topic), CountTopics(Topic),
      BoolToStr((Parent <> nil) and not HasMore(Topic), 'yes', 'no')]));
    Answer.Summary := '주제 읽기: ' + ShortLine(TextOf(Member(Topic, 'title')), 30);
  end
  else if Name = 'edit_map' then
  begin
    GoToSheet(Input);
    FNames.Clear;
    Text := Mark;
    FView.Editor.BeginGroup;
    try
      Answer := RunEdits(Input, 'edits', EditLimit, EditOne, Done);
    finally
      FView.Editor.EndGroup;
    end;
    Answer.HasChanged := Mark <> Text;
    if Answer.HasChanged then
    begin
      Inc(FEditSteps);
      Stepped;
    end;
    Answer.Summary := Format('마인드맵 편집 %d건', [Done]);
  end
  else if Name = 'write_map' then
    WriteMap(NeedText(Input, 'outline'), Answer)
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
